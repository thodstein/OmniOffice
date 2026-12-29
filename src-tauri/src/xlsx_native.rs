use quick_xml::events::Event;
use quick_xml::Reader;
use serde::{Deserialize, Serialize};
use std::collections::{BTreeMap, HashMap};
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NativeSheetPayload {
    pub id: String,
    pub name: String,
    pub grid: HashMap<String, String>,
}

fn escape_xml(input: &str) -> String {
    let mut out = String::with_capacity(input.len() + 16);
    for ch in input.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            _ => out.push(ch),
        }
    }
    out
}

fn split_cell_ref(cell_ref: &str) -> Option<(usize, usize)> {
    let upper = cell_ref.trim().to_uppercase();
    let split_pos = upper.find(|c: char| c.is_ascii_digit())?;
    let (col_str, row_str) = upper.split_at(split_pos);
    if col_str.is_empty() || !col_str.chars().all(|c| c.is_ascii_alphabetic()) {
        return None;
    }
    let row_num = row_str.parse::<usize>().ok()?;
    let mut col_idx = 0usize;
    for b in col_str.bytes() {
        col_idx = col_idx * 26 + ((b - b'A') as usize + 1);
    }
    Some((col_idx.saturating_sub(1), row_num))
}

fn read_shared_strings(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Vec<String> {
    let mut xml = String::new();
    let Ok(mut file) = archive.by_name("xl/sharedStrings.xml") else {
        return Vec::new();
    };
    if file.read_to_string(&mut xml).is_err() {
        return Vec::new();
    }

    let mut reader = Reader::from_str(&xml);
    reader.config_mut().trim_text(false);
    let mut strings = Vec::new();
    let mut current = String::new();
    let mut in_si = false;
    let mut in_t = false;
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"si" => {
                    in_si = true;
                    current.clear();
                }
                b"t" if in_si => {
                    in_t = true;
                }
                _ => {}
            },
            Ok(Event::Text(e)) if in_t => {
                if let Ok(txt) = e.unescape() {
                    current.push_str(&txt);
                }
            }
            Ok(Event::End(ref e)) => match e.local_name().as_ref() {
                b"t" => in_t = false,
                b"si" => {
                    in_si = false;
                    strings.push(std::mem::take(&mut current));
                }
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    strings
}

fn read_sheet_names(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Vec<String> {
    let mut xml = String::new();
    let Ok(mut file) = archive.by_name("xl/workbook.xml") else {
        return Vec::new();
    };
    if file.read_to_string(&mut xml).is_err() {
        return Vec::new();
    }

    let mut reader = Reader::from_str(&xml);
    let mut names = Vec::new();
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.local_name().as_ref() == b"sheet" {
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == b"name" {
                            if let Ok(val) = attr.unescape_value() {
                                names.push(val.into_owned());
                            }
                        }
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    names
}

/// Streaming low-RAM OpenXML .xlsx parser written in pure Rust.
pub fn parse_xlsx_bytes(bytes: &[u8]) -> Result<Vec<NativeSheetPayload>, String> {
    let cursor = Cursor::new(bytes);
    let mut archive =
        ZipArchive::new(cursor).map_err(|e| format!("Повреждённый архив .xlsx: {e}"))?;

    let shared_strings = read_shared_strings(&mut archive);
    let sheet_names = read_sheet_names(&mut archive);

    let mut worksheet_paths: Vec<(usize, String)> = Vec::new();
    for i in 0..archive.len() {
        if let Ok(f) = archive.by_index(i) {
            let name = f.name().to_string();
            if name.starts_with("xl/worksheets/sheet") && name.ends_with(".xml") {
                let num_part = name
                    .trim_start_matches("xl/worksheets/sheet")
                    .trim_end_matches(".xml");
                if let Ok(idx) = num_part.parse::<usize>() {
                    worksheet_paths.push((idx, name));
                }
            }
        }
    }
    worksheet_paths.sort_by_key(|(idx, _)| *idx);

    let mut result = Vec::new();
    for (pos, (_, path)) in worksheet_paths.iter().enumerate() {
        let mut xml = String::new();
        {
            let mut f = archive
                .by_name(path)
                .map_err(|e| format!("Не удалось открыть лист {path}: {e}"))?;
            f.read_to_string(&mut xml)
                .map_err(|e| format!("Ошибка чтения листа {path}: {e}"))?;
        }

        let mut reader = Reader::from_str(&xml);
        reader.config_mut().trim_text(false);
        let mut grid: HashMap<String, String> = HashMap::new();

        let mut current_ref = String::new();
        let mut current_type = String::new();
        let mut current_formula = String::new();
        let mut current_val = String::new();
        let mut in_f = false;
        let mut in_v = false;
        let mut in_t = false;
        let mut buf = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                    b"c" => {
                        current_ref.clear();
                        current_type.clear();
                        current_formula.clear();
                        current_val.clear();
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"r" => {
                                    if let Ok(v) = attr.unescape_value() {
                                        current_ref = v.to_uppercase();
                                    }
                                }
                                b"t" => {
                                    if let Ok(v) = attr.unescape_value() {
                                        current_type = v.into_owned();
                                    }
                                }
                                _ => {}
                            }
                        }
                    }
                    b"f" => in_f = true,
                    b"v" => in_v = true,
                    b"t" => in_t = true,
                    _ => {}
                },
                Ok(Event::Text(e)) => {
                    if let Ok(txt) = e.unescape() {
                        if in_f {
                            current_formula.push_str(&txt);
                        } else if in_v || in_t {
                            current_val.push_str(&txt);
                        }
                    }
                }
                Ok(Event::End(ref e)) => match e.local_name().as_ref() {
                    b"f" => in_f = false,
                    b"v" => in_v = false,
                    b"t" => in_t = false,
                    b"c" => {
                        if !current_ref.is_empty() {
                            if !current_formula.is_empty() {
                                grid.insert(current_ref.clone(), format!("={current_formula}"));
                            } else if current_type == "s" {
                                if let Ok(ss_idx) = current_val.trim().parse::<usize>() {
                                    if let Some(s) = shared_strings.get(ss_idx) {
                                        grid.insert(current_ref.clone(), s.clone());
                                    }
                                }
                            } else if !current_val.is_empty() {
                                grid.insert(current_ref.clone(), current_val.clone());
                            }
                        }
                    }
                    _ => {}
                },
                Ok(Event::Eof) => break,
                Err(e) => return Err(format!("Ошибка XML в {path}: {e}")),
                _ => {}
            }
            buf.clear();
        }

        let name = sheet_names
            .get(pos)
            .cloned()
            .unwrap_or_else(|| format!("Лист {}", pos + 1));
        result.push(NativeSheetPayload {
            id: format!("rust-sheet-{}", pos + 1),
            name,
            grid,
        });
    }

    if result.is_empty() {
        result.push(NativeSheetPayload {
            id: "rust-sheet-1".to_string(),
            name: "Лист 1".to_string(),
            grid: HashMap::new(),
        });
    }

    Ok(result)
}

/// Streaming low-RAM OpenXML .xlsx generator written in pure Rust.
pub fn build_xlsx_bytes(sheets: &[NativeSheetPayload]) -> Result<Vec<u8>, String> {
    let fallback = vec![NativeSheetPayload {
        id: "sheet-1".to_string(),
        name: "Лист 1".to_string(),
        grid: HashMap::new(),
    }];
    let safe_sheets = if sheets.is_empty() { &fallback } else { sheets };

    let mut cursor = Cursor::new(Vec::new());
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

    {
        let mut zip = ZipWriter::new(&mut cursor);

        let mut overrides = String::new();
        for idx in 0..safe_sheets.len() {
            overrides.push_str(&format!(
                "  <Override PartName=\"/xl/worksheets/sheet{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>\n",
                idx + 1
            ));
        }

        zip.start_file("[Content_Types].xml", options)
            .map_err(|e| e.to_string())?;
        let ct_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
{overrides}</Types>"#
        );
        zip.write_all(ct_xml.as_bytes()).map_err(|e| e.to_string())?;

        zip.start_file("_rels/.rels", options)
            .map_err(|e| e.to_string())?;
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        )
        .map_err(|e| e.to_string())?;

        let mut wb_sheets = String::new();
        let mut wb_rels = String::new();
        for (idx, sh) in safe_sheets.iter().enumerate() {
            let trimmed: String = sh.name.chars().take(31).collect();
            let clean_name = if trimmed.is_empty() {
                format!("Лист {}", idx + 1)
            } else {
                trimmed
            };
            wb_sheets.push_str(&format!(
                "    <sheet name=\"{}\" sheetId=\"{}\" r:id=\"rId{}\"/>\n",
                escape_xml(&clean_name),
                idx + 1,
                idx + 1
            ));
            wb_rels.push_str(&format!(
                "  <Relationship Id=\"rId{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{}.xml\"/>\n",
                idx + 1,
                idx + 1
            ));
        }

        zip.start_file("xl/workbook.xml", options)
            .map_err(|e| e.to_string())?;
        let wb_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
{wb_sheets}  </sheets>
</workbook>"#
        );
        zip.write_all(wb_xml.as_bytes()).map_err(|e| e.to_string())?;

        zip.start_file("xl/_rels/workbook.xml.rels", options)
            .map_err(|e| e.to_string())?;
        let rels_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
{wb_rels}</Relationships>"#
        );
        zip.write_all(rels_xml.as_bytes()).map_err(|e| e.to_string())?;

        for (idx, sheet) in safe_sheets.iter().enumerate() {
            let mut rows: BTreeMap<usize, Vec<(usize, String, String)>> = BTreeMap::new();
            for (cell_ref, raw) in &sheet.grid {
                if raw.is_empty() {
                    continue;
                }
                if let Some((col_idx, row_num)) = split_cell_ref(cell_ref) {
                    rows.entry(row_num)
                        .or_default()
                        .push((col_idx, cell_ref.to_uppercase(), raw.clone()));
                }
            }

            let mut rows_xml = String::new();
            for (row_num, mut cells) in rows {
                cells.sort_by_key(|(col_idx, _, _)| *col_idx);
                rows_xml.push_str(&format!("    <row r=\"{row_num}\">"));
                for (_, cell_ref, raw) in cells {
                    if let Some(formula) = raw.strip_prefix('=') {
                        rows_xml.push_str(&format!(
                            "<c r=\"{cell_ref}\"><f>{}</f></c>",
                            escape_xml(formula)
                        ));
                    } else if raw.trim().parse::<f64>().is_ok() {
                        rows_xml.push_str(&format!("<c r=\"{cell_ref}\"><v>{}</v></c>", raw.trim()));
                    } else {
                        rows_xml.push_str(&format!(
                            "<c r=\"{cell_ref}\" t=\"inlineStr\"><is><t xml:space=\"preserve\">{}</t></is></c>",
                            escape_xml(&raw)
                        ));
                    }
                }
                rows_xml.push_str("</row>\n");
            }

            zip.start_file(format!("xl/worksheets/sheet{}.xml", idx + 1), options)
                .map_err(|e| e.to_string())?;
            let ws_xml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
{rows_xml}  </sheetData>
</worksheet>"#
            );
            zip.write_all(ws_xml.as_bytes()).map_err(|e| e.to_string())?;
        }

        zip.finish().map_err(|e| e.to_string())?;
    }

    Ok(cursor.into_inner())
}
