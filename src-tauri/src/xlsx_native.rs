use calamine::{open_workbook_auto_from_rs, Data, Reader};
use rust_xlsxwriter::{Color, Format, Workbook};
use serde::{Deserialize, Serialize};
use std::collections::{BTreeMap, HashMap};
use std::io::Cursor;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NativeSheetPayload {
    pub id: String,
    pub name: String,
    pub grid: HashMap<String, String>,
}

fn col_index_to_letter(mut idx: usize) -> String {
    let mut chars = Vec::new();
    loop {
        chars.push((b'A' + (idx % 26) as u8) as char);
        if idx < 26 {
            break;
        }
        idx = idx / 26 - 1;
    }
    chars.into_iter().rev().collect()
}

fn split_cell_ref(cell_ref: &str) -> Option<(u16, u32)> {
    let upper = cell_ref.trim().to_uppercase();
    let split_pos = upper.find(|c: char| c.is_ascii_digit())?;
    let (col_str, row_str) = upper.split_at(split_pos);
    if col_str.is_empty() || !col_str.chars().all(|c| c.is_ascii_alphabetic()) {
        return None;
    }
    let row_num = row_str.parse::<u32>().ok()?;
    if row_num == 0 {
        return None;
    }
    let mut col_idx = 0usize;
    for b in col_str.bytes() {
        col_idx = col_idx * 26 + ((b - b'A') as usize + 1);
    }
    let col_u16 = u16::try_from(col_idx.saturating_sub(1)).ok()?;
    Some((col_u16, row_num - 1))
}

fn calamine_cell_to_string(cell: &Data) -> Option<String> {
    match cell {
        Data::Empty => None,
        Data::String(s) => {
            if s.is_empty() {
                None
            } else {
                Some(s.clone())
            }
        }
        Data::Int(v) => Some(v.to_string()),
        Data::Float(v) => {
            if (v.fract()).abs() < 1e-10 && v.abs() < 1e15 {
                Some(format!("{:.0}", v))
            } else {
                Some(v.to_string())
            }
        }
        Data::Bool(b) => Some(if *b { "TRUE".to_string() } else { "FALSE".to_string() }),
        Data::DateTime(dt) => Some(dt.as_f64().to_string()),
        Data::DateTimeIso(s) | Data::DurationIso(s) => Some(s.clone()),
        Data::Error(e) => Some(format!("#{e:?}")),
    }
}

/// High-speed native spreadsheet reader powered by `calamine` (supports .xlsx, .xls, .xlsm, .xlsb, .ods)
/// preserving both original formulas (`=SUM(...)`) and evaluated cell values.
pub fn parse_xlsx_bytes(bytes: &[u8]) -> Result<Vec<NativeSheetPayload>, String> {
    let cursor = Cursor::new(bytes);
    let mut workbook = open_workbook_auto_from_rs(cursor)
        .map_err(|e| format!("Не удалось прочитать книгу таблиц через calamine: {e}"))?;

    let sheet_names = workbook.sheet_names().to_vec();
    let mut result = Vec::with_capacity(sheet_names.len());

    for (pos, name) in sheet_names.iter().enumerate() {
        let mut grid: HashMap<String, String> = HashMap::new();

        if let Ok(range) = workbook.worksheet_range(name) {
            let (start_row, start_col) = range.start().unwrap_or((0, 0));
            for (r_off, row) in range.rows().enumerate() {
                let row_1 = start_row as usize + r_off + 1;
                for (c_off, cell) in row.iter().enumerate() {
                    if let Some(val) = calamine_cell_to_string(cell) {
                        let col_idx = start_col as usize + c_off;
                        let cell_ref = format!("{}{}", col_index_to_letter(col_idx), row_1);
                        grid.insert(cell_ref, val);
                    }
                }
            }
        }

        // Overlay original Excel formulas wherever present
        if let Ok(f_range) = workbook.worksheet_formula(name) {
            let (start_row, start_col) = f_range.start().unwrap_or((0, 0));
            for (r_off, row) in f_range.rows().enumerate() {
                let row_1 = start_row as usize + r_off + 1;
                for (c_off, formula) in row.iter().enumerate() {
                    let trimmed = formula.trim();
                    if !trimmed.is_empty() {
                        let col_idx = start_col as usize + c_off;
                        let cell_ref = format!("{}{}", col_index_to_letter(col_idx), row_1);
                        let normalized = if trimmed.starts_with('=') {
                            trimmed.to_string()
                        } else {
                            format!("={trimmed}")
                        };
                        grid.insert(cell_ref, normalized);
                    }
                }
            }
        }

        result.push(NativeSheetPayload {
            id: format!("rust-sheet-{}", pos + 1),
            name: name.clone(),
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

/// High-speed native .xlsx generator powered by `rust_xlsxwriter` with styled header row,
/// typed numbers/formulas, and automatic column widths.
pub fn build_xlsx_bytes(sheets: &[NativeSheetPayload]) -> Result<Vec<u8>, String> {
    let fallback = vec![NativeSheetPayload {
        id: "sheet-1".to_string(),
        name: "Лист 1".to_string(),
        grid: HashMap::new(),
    }];
    let safe_sheets = if sheets.is_empty() { &fallback } else { sheets };

    let mut workbook = Workbook::new();
    let header_format = Format::new()
        .set_bold()
        .set_background_color(Color::RGB(0xF1F5F9))
        .set_font_color(Color::RGB(0x1E2430));

    for (idx, sheet) in safe_sheets.iter().enumerate() {
        let worksheet = workbook.add_worksheet();
        let trimmed: String = sheet
            .name
            .chars()
            .filter(|c| !matches!(c, '[' | ']' | ':' | '*' | '?' | '/' | '\\'))
            .take(31)
            .collect();
        let clean_name = if trimmed.trim().is_empty() {
            format!("Лист {}", idx + 1)
        } else {
            trimmed
        };
        let _ = worksheet.set_name(&clean_name);

        let mut ordered: BTreeMap<(u32, u16), &str> = BTreeMap::new();
        for (cell_ref, raw) in &sheet.grid {
            if raw.is_empty() {
                continue;
            }
            if let Some((col, row)) = split_cell_ref(cell_ref) {
                ordered.insert((row, col), raw.as_str());
            }
        }

        for ((row, col), raw) in ordered {
            let trimmed_val = raw.trim();
            if trimmed_val.starts_with('=') {
                worksheet
                    .write_formula(row, col, trimmed_val)
                    .map_err(|e| format!("Ошибка записи формулы ({row},{col}): {e}"))?;
            } else if let Ok(num) = trimmed_val.parse::<f64>() {
                if row == 0 {
                    worksheet
                        .write_number_with_format(row, col, num, &header_format)
                        .map_err(|e| e.to_string())?;
                } else {
                    worksheet
                        .write_number(row, col, num)
                        .map_err(|e| e.to_string())?;
                }
            } else if row == 0 {
                worksheet
                    .write_string_with_format(row, col, raw, &header_format)
                    .map_err(|e| e.to_string())?;
            } else {
                worksheet
                    .write_string(row, col, raw)
                    .map_err(|e| e.to_string())?;
            }
        }

        worksheet.autofit();
    }

    workbook
        .save_to_buffer()
        .map_err(|e| format!("Ошибка генерации .xlsx через rust_xlsxwriter: {e}"))
}
