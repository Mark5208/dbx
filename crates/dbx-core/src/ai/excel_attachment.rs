//! Parse Excel workbooks into bounded tabular text for AI chat attachments.
//!
//! Issue #17801: AI chat can attach `.xlsx` / `.xls`. Cell values, sheet names,
//! and headers are serialized as TSV. Embedded pictures are marked in the grid
//! and, when possible, returned as image payloads. Charts and other drawings
//! are detected and noted; they are not rendered.

use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::Read;
use std::path::Path;

use base64::Engine;
use calamine::{open_workbook_auto, Data, Reader};
use serde::{Deserialize, Serialize};

use crate::table_import::xlsx_cell_label;

pub const AI_EXCEL_ATTACHMENT_MAX_BYTES: u64 = 20 * 1024 * 1024;
pub const AI_EXCEL_ATTACHMENT_MAX_SHEETS: usize = 32;
pub const AI_EXCEL_ATTACHMENT_MAX_ROWS_PER_SHEET: usize = 2_000;
pub const AI_EXCEL_ATTACHMENT_MAX_COLS: usize = 64;
pub const AI_EXCEL_ATTACHMENT_MAX_IMAGES: usize = 4;
pub const AI_EXCEL_ATTACHMENT_MAX_IMAGE_BYTES: usize = 5 * 1024 * 1024;
pub const AI_EXCEL_ATTACHMENT_MAX_IMAGE_TOTAL_BYTES: usize = 12 * 1024 * 1024;
pub const AI_EXCEL_IMAGE_CELL_MARKER: &str = "[image]";
pub const AI_EXCEL_ATTACHMENT_MAX_CHARS: usize = 32_000;
const AI_EXCEL_DRAWING_MAX_BYTES: usize = 2 * 1024 * 1024;

const ZIP_MAGIC: &[u8] = b"PK";
const OLE_MAGIC: &[u8] = &[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AiExcelAttachmentImage {
    pub name: String,
    pub media_type: String,
    pub data: String,
    pub size_bytes: usize,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AiExcelAttachmentParse {
    pub name: String,
    pub content: String,
    pub truncated: bool,
    pub size_bytes: u64,
    pub sheet_names: Vec<String>,
    pub has_pictures: bool,
    pub picture_count: usize,
    pub has_charts: bool,
    pub images: Vec<AiExcelAttachmentImage>,
}

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AiExcelAttachmentParseRequest {
    pub name: String,
    #[serde(default)]
    pub path: Option<String>,
    #[serde(default)]
    pub bytes: Option<Vec<u8>>,
    pub max_chars: usize,
}

pub fn parse_ai_excel_attachment(request: &AiExcelAttachmentParseRequest) -> Result<AiExcelAttachmentParse, String> {
    let name = basename(&request.name);
    if let Some(path) = request.path.as_deref().filter(|path| !path.trim().is_empty()) {
        return parse_ai_excel_attachment_path(path, &name, request.max_chars);
    }
    let bytes = request.bytes.as_deref().ok_or_else(|| "Excel attachment is missing file data".to_string())?;
    parse_ai_excel_attachment_bytes(&name, bytes, request.max_chars)
}

pub fn parse_ai_excel_attachment_path(
    path: &str,
    name: &str,
    max_chars: usize,
) -> Result<AiExcelAttachmentParse, String> {
    let path = Path::new(path);
    let metadata = std::fs::metadata(path).map_err(|_| "Could not read the Excel attachment".to_string())?;
    if !metadata.is_file() {
        return Err("Excel attachment must be a file".to_string());
    }
    if metadata.len() > AI_EXCEL_ATTACHMENT_MAX_BYTES {
        return Err(too_large_error(metadata.len()));
    }
    let bytes = std::fs::read(path).map_err(|_| "Could not read the Excel attachment".to_string())?;
    if bytes.len() as u64 > AI_EXCEL_ATTACHMENT_MAX_BYTES {
        return Err(too_large_error(bytes.len() as u64));
    }
    parse_ai_excel_bytes_at_path(path, name, &bytes, bytes.len() as u64, max_chars)
}

pub fn parse_ai_excel_attachment_bytes(
    name: &str,
    bytes: &[u8],
    max_chars: usize,
) -> Result<AiExcelAttachmentParse, String> {
    if bytes.len() as u64 > AI_EXCEL_ATTACHMENT_MAX_BYTES {
        return Err(too_large_error(bytes.len() as u64));
    }
    let extension = excel_extension(name).ok_or_else(|| "Unsupported Excel attachment type".to_string())?;
    let dir = tempfile::tempdir().map_err(|_| "Could not prepare the Excel attachment".to_string())?;
    let path = dir.path().join(format!("attachment.{extension}"));
    std::fs::write(&path, bytes).map_err(|_| "Could not prepare the Excel attachment".to_string())?;
    parse_ai_excel_bytes_at_path(&path, name, bytes, bytes.len() as u64, max_chars)
}

fn parse_ai_excel_bytes_at_path(
    path: &Path,
    name: &str,
    bytes: &[u8],
    size_bytes: u64,
    max_chars: usize,
) -> Result<AiExcelAttachmentParse, String> {
    let extension = excel_extension(name)
        .or_else(|| excel_extension(&path.to_string_lossy()))
        .ok_or_else(|| "Unsupported Excel attachment type".to_string())?;
    validate_magic(extension, bytes)?;

    let media = if extension == "xlsx" { inspect_xlsx_media(path)? } else { XlsxMedia::default() };
    let mut workbook = open_workbook_auto(path).map_err(|_| "Could not parse the Excel workbook".to_string())?;
    let sheet_names = workbook.sheet_names().to_vec();
    if sheet_names.is_empty() {
        return Err("The Excel workbook has no sheets".to_string());
    }

    let sheet_limit = sheet_names.len().min(AI_EXCEL_ATTACHMENT_MAX_SHEETS);
    let omitted_sheets = sheet_names.len().saturating_sub(sheet_limit);
    let mut sections = Vec::new();
    let mut used_chars = 0usize;
    let mut truncated = omitted_sheets > 0;
    let max_chars = max_chars.clamp(1, AI_EXCEL_ATTACHMENT_MAX_CHARS);
    let mut saw_text = false;

    for (sheet_index, sheet_name) in sheet_names.iter().take(sheet_limit).enumerate() {
        if used_chars >= max_chars {
            truncated = true;
            break;
        }
        let range = workbook.worksheet_range(sheet_name).map_err(|_| format!("Could not read sheet {sheet_name}"))?;
        let (start_row, start_col) = range.start().unwrap_or((0, 0));
        let picture_cells = media.picture_cells.get(&sheet_index).cloned().unwrap_or_default();
        let mut rows = Vec::new();
        let mut sheet_has_text = false;

        for (row_offset, row) in range.rows().enumerate() {
            if row_offset >= AI_EXCEL_ATTACHMENT_MAX_ROWS_PER_SHEET {
                truncated = true;
                break;
            }
            let abs_row = start_row as usize + row_offset;
            let mut cells = Vec::new();
            let col_count = row.len().min(AI_EXCEL_ATTACHMENT_MAX_COLS);
            if row.len() > AI_EXCEL_ATTACHMENT_MAX_COLS {
                truncated = true;
            }
            for col_offset in 0..col_count {
                let abs_col = start_col as usize + col_offset;
                let mut value = row.get(col_offset).map(cell_label).unwrap_or_default();
                if picture_cells.contains(&(abs_row, abs_col)) {
                    value = mark_picture_cell(&value);
                }
                if !value.trim().is_empty() {
                    sheet_has_text = true;
                }
                cells.push(escape_tsv_cell(&value));
            }
            if picture_cells.iter().any(|(picture_row, picture_col)| {
                *picture_row == abs_row && *picture_col >= start_col as usize + col_count
            }) {
                sheet_has_text = true;
            }
            rows.push(cells);
        }

        // Pictures anchored on rows calamine skipped still need a marker row.
        for &(picture_row, picture_col) in &picture_cells {
            if picture_row < start_row as usize {
                continue;
            }
            let row_offset = picture_row - start_row as usize;
            if row_offset >= rows.len() && row_offset < AI_EXCEL_ATTACHMENT_MAX_ROWS_PER_SHEET {
                while rows.len() <= row_offset {
                    rows.push(Vec::new());
                }
            }
            if let Some(row) = rows.get_mut(row_offset) {
                let col_offset = picture_col.saturating_sub(start_col as usize);
                if col_offset >= AI_EXCEL_ATTACHMENT_MAX_COLS {
                    truncated = true;
                    continue;
                }
                while row.len() <= col_offset {
                    row.push(String::new());
                }
                if !row[col_offset].contains(AI_EXCEL_IMAGE_CELL_MARKER) {
                    row[col_offset] = escape_tsv_cell(&mark_picture_cell(&unescape_placeholder(&row[col_offset])));
                    sheet_has_text = true;
                }
            }
        }

        if sheet_has_text {
            saw_text = true;
        }
        let mut section = format!("Sheet: {sheet_name}");
        if rows.iter().all(|row| row.iter().all(|cell| cell.is_empty())) {
            section.push_str("\n(empty sheet)");
        } else {
            for row in rows {
                section.push('\n');
                section.push_str(&row.join("\t"));
            }
        }

        let remaining = max_chars.saturating_sub(used_chars);
        if remaining == 0 {
            truncated = true;
            break;
        }
        if section.chars().count() > remaining {
            section = truncate_chars(&section, remaining);
            truncated = true;
            sections.push(section);
            break;
        }
        used_chars += section.chars().count() + 2;
        sections.push(section);
    }

    if omitted_sheets > 0 {
        sections.push(format!("[{omitted_sheets} additional sheet(s) omitted]"));
    }
    if media.has_charts {
        sections.push("[Workbook contains charts; chart drawings are omitted. Cell values are included.]".to_string());
    }
    if media.picture_count > 0 && media.images.is_empty() {
        sections.push(format!(
            "[Workbook contains {} embedded picture(s) that could not be attached as images.]",
            media.picture_count
        ));
    } else if media.picture_count > media.images.len() {
        sections.push(format!(
            "[{} embedded picture(s) omitted after the image attachment budget.]",
            media.picture_count - media.images.len()
        ));
    }

    let mut content = sections.join("\n\n");
    if content.chars().count() > max_chars {
        content = truncate_chars(&content, max_chars);
        truncated = true;
    }
    if !saw_text && media.picture_count == 0 && !media.has_charts {
        return Err("The Excel workbook is empty".to_string());
    }
    if content.trim().is_empty() {
        return Err("The Excel workbook is empty".to_string());
    }

    Ok(AiExcelAttachmentParse {
        name: basename(name),
        content,
        truncated,
        size_bytes,
        sheet_names,
        has_pictures: media.picture_count > 0,
        picture_count: media.picture_count,
        has_charts: media.has_charts,
        images: media.images,
    })
}

#[derive(Default)]
struct XlsxMedia {
    picture_cells: HashMap<usize, HashSet<(usize, usize)>>,
    picture_count: usize,
    has_charts: bool,
    images: Vec<AiExcelAttachmentImage>,
}

fn inspect_xlsx_media(path: &Path) -> Result<XlsxMedia, String> {
    let file = File::open(path).map_err(|_| "Could not read the Excel attachment".to_string())?;
    let mut zip = zip::ZipArchive::new(file).map_err(|_| "Could not parse the Excel workbook".to_string())?;
    let mut media = XlsxMedia::default();
    let mut image_bytes_total = 0usize;

    let names: Vec<String> =
        (0..zip.len()).filter_map(|index| zip.by_index(index).ok().map(|entry| entry.name().to_string())).collect();
    media.has_charts = names.iter().any(|name| name.starts_with("xl/charts/"));

    let drawing_paths = worksheet_drawing_paths(&mut zip);
    for (sheet_index, drawing_path) in drawing_paths.into_iter().enumerate().take(AI_EXCEL_ATTACHMENT_MAX_SHEETS) {
        let Some(drawing_path) = drawing_path else {
            continue;
        };
        if let Ok(xml) = read_zip_text(&mut zip, &drawing_path) {
            let (cells, has_charts) = parse_drawing_anchors(&xml);
            media.has_charts |= has_charts;
            media.picture_count += cells.len();
            if !cells.is_empty() {
                media.picture_cells.insert(sheet_index, cells);
            }
        }
    }

    let mut media_names: Vec<String> = names.into_iter().filter(|name| name.starts_with("xl/media/")).collect();
    media_names.sort();
    if media.picture_count == 0 {
        media.picture_count = media_names.len();
    }

    for media_name in media_names {
        if media.images.len() >= AI_EXCEL_ATTACHMENT_MAX_IMAGES {
            break;
        }
        let Some(media_type) = image_media_type(&media_name) else {
            continue;
        };
        let Ok(bytes) = read_zip_bytes(&mut zip, &media_name, AI_EXCEL_ATTACHMENT_MAX_IMAGE_BYTES) else {
            continue;
        };
        if bytes.is_empty() {
            continue;
        }
        if image_bytes_total + bytes.len() > AI_EXCEL_ATTACHMENT_MAX_IMAGE_TOTAL_BYTES {
            continue;
        }
        image_bytes_total += bytes.len();
        media.images.push(AiExcelAttachmentImage {
            name: basename(&media_name),
            media_type: media_type.to_string(),
            data: base64::engine::general_purpose::STANDARD.encode(&bytes),
            size_bytes: bytes.len(),
        });
    }

    Ok(media)
}

fn worksheet_drawing_paths(zip: &mut zip::ZipArchive<File>) -> Vec<Option<String>> {
    let Ok(workbook_xml) = read_zip_text(zip, "xl/workbook.xml") else {
        return (1..=AI_EXCEL_ATTACHMENT_MAX_SHEETS)
            .map(|index| Some(format!("xl/drawings/drawing{index}.xml")))
            .collect();
    };
    let workbook_rels = read_zip_text(zip, "xl/_rels/workbook.xml.rels").unwrap_or_default();
    let mut paths = Vec::new();
    for sheet_rid in workbook_sheet_rids(&workbook_xml) {
        let Some(sheet_target) = relationship_target(&workbook_rels, &sheet_rid) else {
            paths.push(None);
            continue;
        };
        let sheet_path = resolve_xl_target("xl", &sheet_target);
        let rels_path = sheet_rels_path(&sheet_path);
        let Ok(sheet_rels) = read_zip_text(zip, &rels_path) else {
            paths.push(None);
            continue;
        };
        paths.push(
            drawing_target_from_rels(&sheet_rels).map(|target| resolve_xl_target(&sheet_dir(&sheet_path), &target)),
        );
    }
    if paths.is_empty() {
        return (1..=AI_EXCEL_ATTACHMENT_MAX_SHEETS)
            .map(|index| Some(format!("xl/drawings/drawing{index}.xml")))
            .collect();
    }
    paths
}

fn workbook_sheet_rids(xml: &str) -> Vec<String> {
    let mut rids = Vec::new();
    let mut search = xml;
    while let Some(at) = search.find("<sheet ") {
        let rest = &search[at..];
        let end = rest.find('>').unwrap_or(rest.len());
        let tag = &rest[..end];
        if let Some(rid) = xml_attr(tag, "r:id").or_else(|| xml_attr(tag, "id")) {
            rids.push(rid);
        }
        search = &rest[end.min(rest.len().saturating_sub(1)) + 1..];
        if rids.len() >= AI_EXCEL_ATTACHMENT_MAX_SHEETS {
            break;
        }
    }
    rids
}

fn relationship_target(rels_xml: &str, rid: &str) -> Option<String> {
    let mut search = rels_xml;
    while let Some(at) = search.find("<Relationship ") {
        let rest = &search[at..];
        let end = rest.find('>').unwrap_or(rest.len());
        let tag = &rest[..end];
        if xml_attr(tag, "Id").as_deref() == Some(rid) {
            return xml_attr(tag, "Target");
        }
        search = &rest[end.min(rest.len().saturating_sub(1)) + 1..];
    }
    None
}

fn drawing_target_from_rels(rels_xml: &str) -> Option<String> {
    let mut search = rels_xml;
    while let Some(at) = search.find("<Relationship ") {
        let rest = &search[at..];
        let end = rest.find('>').unwrap_or(rest.len());
        let tag = &rest[..end];
        if xml_attr(tag, "Type").is_some_and(|value| value.ends_with("/drawing")) {
            return xml_attr(tag, "Target");
        }
        search = &rest[end.min(rest.len().saturating_sub(1)) + 1..];
    }
    None
}

fn xml_attr(tag: &str, name: &str) -> Option<String> {
    let key = format!("{name}=\"");
    let start = tag.find(&key)? + key.len();
    let end = tag[start..].find('"')? + start;
    Some(tag[start..end].to_string())
}

fn sheet_rels_path(sheet_path: &str) -> String {
    match sheet_path.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{sheet_path}.rels"),
    }
}

fn sheet_dir(sheet_path: &str) -> String {
    sheet_path.rsplit_once('/').map(|(dir, _)| dir.to_string()).unwrap_or_else(|| "xl".to_string())
}

fn resolve_xl_target(base_dir: &str, target: &str) -> String {
    let joined = if target.starts_with('/') {
        target.trim_start_matches('/').to_string()
    } else {
        format!("{base_dir}/{target}")
    };
    let mut parts = Vec::new();
    for part in joined.split('/') {
        if part.is_empty() || part == "." {
            continue;
        }
        if part == ".." {
            parts.pop();
        } else {
            parts.push(part);
        }
    }
    parts.join("/")
}

fn parse_drawing_anchors(xml: &str) -> (HashSet<(usize, usize)>, bool) {
    let mut cells = HashSet::new();
    let mut has_charts = xml.contains("<c:chart") || xml.contains("graphicFrame");
    for marker in ["<xdr:oneCellAnchor", "<xdr:twoCellAnchor", "<xdr:absoluteAnchor"] {
        let mut search = xml;
        while let Some(at) = search.find(marker) {
            let rest = &search[at..];
            let end =
                rest.find("</xdr:oneCellAnchor>").or_else(|| rest.find("</xdr:twoCellAnchor>")).unwrap_or(rest.len());
            let block = &rest[..end];
            if block.contains("<xdr:pic") {
                if let Some(from_at) = block.find("<xdr:from>") {
                    let after_from = &block[from_at + "<xdr:from>".len()..];
                    if let Some(from_end) = after_from.find("</xdr:from>") {
                        let from = &after_from[..from_end];
                        if let (Some(col), Some(row)) = (xml_tag_usize(from, "xdr:col"), xml_tag_usize(from, "xdr:row"))
                        {
                            cells.insert((row, col));
                        }
                    }
                }
            }
            if block.contains("graphicFrame") || block.contains("chart") {
                has_charts = true;
            }
            search = &rest[end.min(rest.len().saturating_sub(1)) + 1..];
        }
    }
    (cells, has_charts)
}

fn xml_tag_usize(block: &str, tag: &str) -> Option<usize> {
    let open = format!("<{tag}>");
    let close = format!("</{tag}>");
    let start = block.find(&open)? + open.len();
    let end = block[start..].find(&close)? + start;
    block[start..end].trim().parse().ok()
}

fn read_zip_text(zip: &mut zip::ZipArchive<File>, name: &str) -> Result<String, String> {
    let bytes = read_zip_bytes(zip, name, AI_EXCEL_DRAWING_MAX_BYTES)?;
    String::from_utf8(bytes).map_err(|_| "Excel drawing part is not valid UTF-8".to_string())
}

fn read_zip_bytes(zip: &mut zip::ZipArchive<File>, name: &str, max_bytes: usize) -> Result<Vec<u8>, String> {
    let entry = zip.by_name(name).map_err(|error| error.to_string())?;
    if entry.size() as usize > max_bytes {
        return Err("Excel zip part is too large".to_string());
    }
    let mut bounded = entry.take((max_bytes as u64) + 1);
    let mut bytes = Vec::new();
    bounded.read_to_end(&mut bytes).map_err(|error| error.to_string())?;
    if bytes.len() > max_bytes {
        return Err("Excel zip part is too large".to_string());
    }
    Ok(bytes)
}

fn image_media_type(name: &str) -> Option<&'static str> {
    let lower = name.to_ascii_lowercase();
    if lower.ends_with(".png") {
        Some("image/png")
    } else if lower.ends_with(".jpg") || lower.ends_with(".jpeg") {
        Some("image/jpeg")
    } else if lower.ends_with(".gif") {
        Some("image/gif")
    } else if lower.ends_with(".webp") {
        Some("image/webp")
    } else {
        None
    }
}

fn cell_label(cell: &Data) -> String {
    xlsx_cell_label(cell)
}

fn mark_picture_cell(value: &str) -> String {
    if value.trim().is_empty() {
        AI_EXCEL_IMAGE_CELL_MARKER.to_string()
    } else if value.contains(AI_EXCEL_IMAGE_CELL_MARKER) {
        value.to_string()
    } else {
        format!("{value} {AI_EXCEL_IMAGE_CELL_MARKER}")
    }
}

fn escape_tsv_cell(value: &str) -> String {
    if value.contains(['\t', '\n', '\r', '"']) {
        format!("\"{}\"", value.replace('"', "\"\""))
    } else {
        value.to_string()
    }
}

fn unescape_placeholder(value: &str) -> String {
    value.trim_matches('"').replace("\"\"", "\"")
}

fn truncate_chars(value: &str, max_chars: usize) -> String {
    value.chars().take(max_chars).collect()
}

fn validate_magic(extension: &str, bytes: &[u8]) -> Result<(), String> {
    if extension == "xlsx" {
        if bytes.starts_with(ZIP_MAGIC) {
            return Ok(());
        }
        return Err("The Excel workbook is unreadable or password-protected".to_string());
    }
    if bytes.starts_with(OLE_MAGIC) {
        return Ok(());
    }
    Err("The Excel workbook is unreadable or password-protected".to_string())
}

fn excel_extension(name: &str) -> Option<&'static str> {
    let extension = Path::new(name).extension()?.to_str()?.to_ascii_lowercase();
    match extension.as_str() {
        "xlsx" => Some("xlsx"),
        "xls" => Some("xls"),
        _ => None,
    }
}

fn basename(name: &str) -> String {
    name.rsplit(['/', '\\']).find(|part| !part.is_empty()).unwrap_or(name).to_string()
}

fn too_large_error(size: u64) -> String {
    format!(
        "Excel attachments must be {} MB or smaller (got {size} bytes)",
        AI_EXCEL_ATTACHMENT_MAX_BYTES / (1024 * 1024)
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use dbx_formats::xlsx_export::{build_xlsx_workbook, build_xlsx_workbook_multi, XlsxWorksheetData};
    use serde_json::json;
    use std::path::PathBuf;

    fn worksheet(name: &str, columns: &[&str], rows: Vec<Vec<serde_json::Value>>) -> XlsxWorksheetData {
        XlsxWorksheetData {
            sheet_name: Some(name.to_string()),
            columns: columns.iter().map(|column| column.to_string()).collect(),
            column_types: vec![],
            column_comments: vec![],
            rows,
            numeric_column_right_align: false,
            auto_filter: None,
            header_comment_rows: false,
        }
    }

    fn write_temp(name: &str, bytes: &[u8]) -> (tempfile::TempDir, PathBuf) {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join(name);
        std::fs::write(&path, bytes).unwrap();
        (dir, path)
    }

    #[test]
    fn parses_multi_sheet_headers_and_values() {
        let bytes = build_xlsx_workbook_multi(&[
            worksheet("Orders", &["id", "total"], vec![vec![json!(1), json!(42)]]),
            worksheet("Notes", &["text"], vec![vec![json!("keep header")]]),
        ])
        .unwrap();
        let parsed = parse_ai_excel_attachment_bytes("report.xlsx", &bytes, 12_000).unwrap();
        assert!(parsed.content.contains("Sheet: Orders"));
        assert!(parsed.content.contains("id\ttotal"));
        assert!(parsed.content.contains("1\t42"));
        assert!(parsed.content.contains("Sheet: Notes"));
        assert!(parsed.content.contains("keep header"));
        assert!(!parsed.truncated);
        assert_eq!(parsed.sheet_names, vec!["Orders", "Notes"]);
        assert_eq!(parsed.name, "report.xlsx");
    }

    #[test]
    fn keeps_path_out_of_the_attachment_name() {
        let bytes = build_xlsx_workbook(&worksheet("Sheet1", &["id"], vec![vec![json!(1)]])).unwrap();
        let (_dir, path) = write_temp("secret.xlsx", &bytes);
        let parsed =
            parse_ai_excel_attachment_path(&path.to_string_lossy(), r"C:\Users\me\secret.xlsx", 12_000).unwrap();
        assert_eq!(parsed.name, "secret.xlsx");
        assert!(!parsed.content.contains("Users"));
        assert!(!parsed.name.contains('\\'));
    }

    #[test]
    fn truncates_to_the_character_budget() {
        let rows = (0..200).map(|index| vec![json!(format!("row-{index}-{}", "x".repeat(40)))]).collect();
        let bytes = build_xlsx_workbook(&worksheet("Data", &["value"], rows)).unwrap();
        let parsed = parse_ai_excel_attachment_bytes("big.xlsx", &bytes, 80).unwrap();
        assert!(parsed.truncated);
        assert!(parsed.content.chars().count() <= 80);
    }

    #[test]
    fn rejects_empty_workbook() {
        let bytes = build_xlsx_workbook(&worksheet("Empty", &[], vec![])).unwrap();
        let error = parse_ai_excel_attachment_bytes("empty.xlsx", &bytes, 12_000).unwrap_err();
        assert!(error.contains("empty"));
    }

    #[test]
    fn rejects_corrupt_and_password_like_files() {
        let error = parse_ai_excel_attachment_bytes("bad.xlsx", b"not-a-workbook", 12_000).unwrap_err();
        assert!(error.contains("unreadable") || error.contains("password"));
        let ole = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 1, 2, 3];
        let error = parse_ai_excel_attachment_bytes("locked.xlsx", &ole, 12_000).unwrap_err();
        assert!(error.contains("unreadable") || error.contains("password"));
    }

    #[test]
    fn rejects_oversized_workbook() {
        let bytes = vec![0u8; (AI_EXCEL_ATTACHMENT_MAX_BYTES as usize) + 1];
        let error = parse_ai_excel_attachment_bytes("huge.xlsx", &bytes, 12_000).unwrap_err();
        assert!(error.contains("20 MB"));
    }

    #[test]
    fn escapes_tabs_and_newlines_in_cells() {
        let bytes = build_xlsx_workbook(&worksheet("Sheet1", &["note"], vec![vec![json!("a\tb\nc")]])).unwrap();
        let parsed = parse_ai_excel_attachment_bytes("escape.xlsx", &bytes, 12_000).unwrap();
        assert!(parsed.content.contains("\"a\tb\nc\""));
    }

    #[test]
    fn marks_bytea_png_cells_and_extracts_images() {
        // 1x1 PNG
        let png_hex = concat!(
            "0x89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489",
            "0000000d4944415478da6364f8cf500f00038601805a347d6b0000000049454e44ae426082"
        );
        let bytes = build_xlsx_workbook(&XlsxWorksheetData {
            sheet_name: Some("Images".to_string()),
            columns: vec!["id".to_string(), "photo".to_string()],
            column_types: vec!["int".to_string(), "bytea".to_string()],
            column_comments: vec![],
            rows: vec![vec![json!(1), json!(png_hex)]],
            numeric_column_right_align: false,
            auto_filter: None,
            header_comment_rows: false,
        })
        .unwrap();
        let parsed = parse_ai_excel_attachment_bytes("photos.xlsx", &bytes, 12_000).unwrap();
        assert!(parsed.has_pictures);
        assert!(parsed.picture_count >= 1);
        assert!(parsed.content.contains(AI_EXCEL_IMAGE_CELL_MARKER));
        assert_eq!(parsed.images.len(), 1);
        assert_eq!(parsed.images[0].media_type, "image/png");
        assert!(!parsed.images[0].data.is_empty());
    }

    #[test]
    fn request_prefers_path_and_strips_directories() {
        let bytes = build_xlsx_workbook(&worksheet("Sheet1", &["id"], vec![vec![json!("ok")]])).unwrap();
        let (_dir, path) = write_temp("from-path.xlsx", &bytes);
        let parsed = parse_ai_excel_attachment(&AiExcelAttachmentParseRequest {
            name: "/tmp/from-path.xlsx".to_string(),
            path: Some(path.to_string_lossy().into_owned()),
            bytes: None,
            max_chars: 12_000,
        })
        .unwrap();
        assert_eq!(parsed.name, "from-path.xlsx");
        assert!(parsed.content.contains("ok"));
    }
}
