//! Generates local sample workbooks and edge-case fixtures under `../samples/`.
//!
//! Run with:
//!   cargo run --example generate_samples

use std::fs;
use std::path::{Path, PathBuf};

use rust_xlsxwriter::{ExcelDateTime, Format, Formula, Workbook};

const CFB_SECTOR_SIZE: usize = 512;
const FREESECT: u32 = 0xFFFF_FFFF;
const ENDOFCHAIN: u32 = 0xFFFF_FFFE;
const FATSECT: u32 = 0xFFFF_FFFD;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let manifest_dir = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    let samples_dir = manifest_dir
        .parent()
        .expect("src-tauri parent directory")
        .join("samples");
    let edge_dir = samples_dir.join("edge_cases");
    fs::create_dir_all(&edge_dir)?;

    write_sales_report_xlsx(&samples_dir.join("sales_report.xlsx"))?;
    write_macro_budget_xlsm(&samples_dir.join("macro_budget.xlsm"))?;
    write_legacy_inventory_xls(&samples_dir.join("legacy_inventory.xls"))?;

    // Edge cases
    fs::write(edge_dir.join("empty_file.xlsx"), [])?;
    write_empty_sheets_xlsx(&edge_dir.join("empty_sheets.xlsx"))?;
    fs::write(
        edge_dir.join("corrupt_invalid.xlsx"),
        b"This is intentionally not a valid Excel ZIP workbook.",
    )?;
    write_encrypted_ooxml_stub(&edge_dir.join("encrypted_sample.xlsx"))?;
    write_encrypted_legacy_xls(&edge_dir.join("encrypted_legacy.xls"))?;
    fs::write(
        edge_dir.join("unsupported_notes.csv"),
        "Item,Qty,Price\nNotebook,12,4.50\nPen,40,1.25\n",
    )?;

    println!("Generated sample workbooks in {}", samples_dir.display());
    Ok(())
}

fn write_sales_report_xlsx(path: &Path) -> Result<(), Box<dyn std::error::Error>> {
    let mut wb = Workbook::new();
    let header_fmt = Format::new().set_bold();
    let date_fmt = Format::new().set_num_format("yyyy-mm-dd");
    let currency_fmt = Format::new().set_num_format("$#,##0.00");

    // Sheet 1: Sales_Q1
    let ws1 = wb.add_worksheet();
    ws1.set_name("Sales_Q1")?;
    let headers = [
        "Order ID",
        "Order Date",
        "Region",
        "Product",
        "Units",
        "Unit Price",
        "Revenue",
        "Discount Applied",
    ];
    for (col, h) in headers.iter().enumerate() {
        ws1.write_string_with_format(0, col as u16, *h, &header_fmt)?;
    }

    let rows: &[(i64, (u16, u8, u8), &str, &str, i64, f64, bool)] = &[
        (1001, (2026, 1, 5), "North", "Spreadsheet Kit", 12, 49.50, false),
        (1002, (2026, 1, 14), "South", "Analytics Pack", 8, 120.00, true),
        (1003, (2026, 2, 2), "West", "Spreadsheet Kit", 20, 49.50, true),
        (1004, (2026, 2, 19), "East", "Pivot Guide", 15, 35.00, false),
        (1005, (2026, 3, 4), "North", "Analytics Pack", 5, 120.00, false),
        (1006, (2026, 3, 21), "West", "Template Bundle", 10, 75.25, true),
    ];

    let mut total_units: i64 = 0;
    let mut total_revenue: f64 = 0.0;
    let mut price_sum: f64 = 0.0;

    for (idx, &(order_id, (y, m, d), region, product, units, price, discount)) in
        rows.iter().enumerate()
    {
        let r = (idx + 1) as u32;
        let excel_row = r + 1;
        let rev = (units as f64) * price;
        total_units += units;
        total_revenue += rev;
        price_sum += price;

        ws1.write_number(r, 0, order_id as f64)?;
        let dt = ExcelDateTime::from_ymd(y, m, d)?;
        ws1.write_datetime_with_format(r, 1, &dt, &date_fmt)?;
        ws1.write_string(r, 2, region)?;
        ws1.write_string(r, 3, product)?;
        ws1.write_number(r, 4, units as f64)?;
        ws1.write_number_with_format(r, 5, price, &currency_fmt)?;

        let rev_formula = Formula::new(format!("=E{}*F{}", excel_row, excel_row))
            .set_result(format!("{:.2}", rev));
        ws1.write_formula_with_format(r, 6, rev_formula, &currency_fmt)?;
        ws1.write_boolean(r, 7, discount)?;
    }

    // Summary row with aggregate formulas
    ws1.write_string_with_format(7, 3, "Total / Avg", &header_fmt)?;
    ws1.write_formula(
        7,
        4,
        Formula::new("=SUM(E2:E7)").set_result(total_units.to_string()),
    )?;
    ws1.write_formula_with_format(
        7,
        5,
        Formula::new("=AVERAGE(F2:F7)").set_result(format!("{:.2}", price_sum / rows.len() as f64)),
        &currency_fmt,
    )?;
    ws1.write_formula_with_format(
        7,
        6,
        Formula::new("=SUM(G2:G7)").set_result(format!("{:.2}", total_revenue)),
        &currency_fmt,
    )?;

    // Sheet 2: Regional_Summary
    let ws2 = wb.add_worksheet();
    ws2.set_name("Regional_Summary")?;
    ws2.write_string_with_format(0, 0, "Metric", &header_fmt)?;
    ws2.write_string_with_format(0, 1, "Value", &header_fmt)?;
    ws2.write_string_with_format(0, 2, "Source", &header_fmt)?;

    ws2.write_string(1, 0, "Total Units Sold")?;
    ws2.write_formula(
        1,
        1,
        Formula::new("=Sales_Q1!E8").set_result(total_units.to_string()),
    )?;
    ws2.write_string(1, 2, "Cross-sheet reference")?;

    ws2.write_string(2, 0, "Total Q1 Revenue")?;
    ws2.write_formula_with_format(
        2,
        1,
        Formula::new("=Sales_Q1!G8").set_result(format!("{:.2}", total_revenue)),
        &currency_fmt,
    )?;
    ws2.write_string(2, 2, "Cross-sheet reference")?;

    ws2.write_string(3, 0, "Average Order Value")?;
    ws2.write_formula_with_format(
        3,
        1,
        Formula::new("=B3/COUNTA(Sales_Q1!A2:A7)")
            .set_result(format!("{:.2}", total_revenue / rows.len() as f64)),
        &currency_fmt,
    )?;
    ws2.write_string(3, 2, "Calculated KPI")?;

    // Sheet 3: Empty_Notes
    let ws3 = wb.add_worksheet();
    ws3.set_name("Empty_Notes")?;

    wb.save(path)?;
    Ok(())
}

fn write_macro_budget_xlsm(path: &Path) -> Result<(), Box<dyn std::error::Error>> {
    // Save a valid OOXML workbook with .xlsm extension (contains no VBA payload, so calamine
    // exercises the .xlsm code path safely and surfaces the macro warning).
    let mut wb = Workbook::new();
    let header_fmt = Format::new().set_bold();

    let ws = wb.add_worksheet();
    ws.set_name("Budget_2026")?;
    let headers = ["Department", "Planned", "Actual", "Variance"];
    for (c, h) in headers.iter().enumerate() {
        ws.write_string_with_format(0, c as u16, *h, &header_fmt)?;
    }

    let depts = [
        ("Operations", 12000.0, 11450.0),
        ("Engineering", 28000.0, 29100.0),
        ("Training", 6500.0, 6200.0),
    ];
    for (i, &(dept, planned, actual)) in depts.iter().enumerate() {
        let r = (i + 1) as u32;
        ws.write_string(r, 0, dept)?;
        ws.write_number(r, 1, planned)?;
        ws.write_number(r, 2, actual)?;
        ws.write_formula(
            r,
            3,
            Formula::new(format!("=C{}-B{}", r + 1, r + 1))
                .set_result(format!("{:.0}", actual - planned)),
        )?;
    }

    wb.save(path)?;
    Ok(())
}

fn write_empty_sheets_xlsx(path: &Path) -> Result<(), Box<dyn std::error::Error>> {
    let mut wb = Workbook::new();
    let ws1 = wb.add_worksheet();
    ws1.set_name("Sheet1")?;
    let ws2 = wb.add_worksheet();
    ws2.set_name("Sheet2")?;
    wb.save(path)?;
    Ok(())
}

// ---------------------------------------------------------------------------
// Minimal pure-Rust OLE2 CFB & BIFF8 writer for genuine `.xls` and encrypted
// test fixtures. No external dependencies needed.
// ---------------------------------------------------------------------------

fn write_legacy_inventory_xls(path: &Path) -> Result<(), Box<dyn std::error::Error>> {
    let sheet1_records = build_biff8_sheet(&[
        vec![
            BiffCell::Label("SKU"),
            BiffCell::Label("Item"),
            BiffCell::Label("Quantity"),
            BiffCell::Label("Unit Cost"),
            BiffCell::Label("In Stock"),
        ],
        vec![
            BiffCell::Label("INV-01"),
            BiffCell::Label("Thermal Paper"),
            BiffCell::Number(45.0),
            BiffCell::Number(3.25),
            BiffCell::Bool(true),
        ],
        vec![
            BiffCell::Label("INV-02"),
            BiffCell::Label("Barcode Labels"),
            BiffCell::Number(120.0),
            BiffCell::Number(1.5),
            BiffCell::Bool(true),
        ],
        vec![
            BiffCell::Label("INV-03"),
            BiffCell::Label("Scanner Cable"),
            BiffCell::Number(0.0),
            BiffCell::Number(18.75),
            BiffCell::Bool(false),
        ],
    ]);

    let sheet2_records = build_biff8_sheet(&[
        vec![BiffCell::Label("Warehouse"), BiffCell::Label("Capacity")],
        vec![BiffCell::Label("Austin"), BiffCell::Number(1200.0)],
        vec![BiffCell::Label("Chicago"), BiffCell::Number(850.0)],
    ]);

    let workbook_stream = build_biff8_workbook(
        &[("Inventory", sheet1_records), ("Warehouse", sheet2_records)],
        false,
    );

    let cfb = build_cfb_container(&[("Workbook", &workbook_stream)]);
    fs::write(path, cfb)?;
    Ok(())
}

fn write_encrypted_legacy_xls(path: &Path) -> Result<(), Box<dyn std::error::Error>> {
    let sheet_records = build_biff8_sheet(&[vec![BiffCell::Label("Secret")]]);
    let workbook_stream = build_biff8_workbook(&[("Confidential", sheet_records)], true);
    let cfb = build_cfb_container(&[("Workbook", &workbook_stream)]);
    fs::write(path, cfb)?;
    Ok(())
}

fn write_encrypted_ooxml_stub(path: &Path) -> Result<(), Box<dyn std::error::Error>> {
    // Matches the OLE2 CFB layout used by password-protected .xlsx/.xlsm workbooks.
    let encryption_info = vec![0x04, 0x00, 0x04, 0x00, 0x40, 0x00, 0x00, 0x00];
    let encrypted_package = vec![0x00u8; 64];
    let cfb = build_cfb_container(&[
        ("EncryptionInfo", &encryption_info),
        ("EncryptedPackage", &encrypted_package),
    ]);
    fs::write(path, cfb)?;
    Ok(())
}

enum BiffCell<'a> {
    Label(&'a str),
    Number(f64),
    Bool(bool),
}

fn push_biff_record(out: &mut Vec<u8>, opcode: u16, payload: &[u8]) {
    out.extend_from_slice(&opcode.to_le_bytes());
    out.extend_from_slice(&(payload.len() as u16).to_le_bytes());
    out.extend_from_slice(payload);
}

fn encode_biff8_short_string(s: &str) -> Vec<u8> {
    let bytes = s.as_bytes();
    let mut out = Vec::with_capacity(2 + bytes.len());
    out.push(bytes.len() as u8);
    out.push(0x00); // compressed Latin-1
    out.extend_from_slice(bytes);
    out
}

fn build_biff8_sheet(rows: &[Vec<BiffCell<'_>>]) -> Vec<u8> {
    let mut out = Vec::new();
    // BOF (worksheet: 0x0010)
    let mut bof = [0u8; 16];
    bof[0..2].copy_from_slice(&0x0600u16.to_le_bytes());
    bof[2..4].copy_from_slice(&0x0010u16.to_le_bytes());
    push_biff_record(&mut out, 0x0809, &bof);

    let max_cols = rows.iter().map(|r| r.len()).max().unwrap_or(0) as u16;
    // DIMENSIONS (0x0200)
    let mut dims = [0u8; 14];
    dims[0..4].copy_from_slice(&0u32.to_le_bytes()); // first row
    dims[4..8].copy_from_slice(&(rows.len() as u32).to_le_bytes()); // last row + 1
    dims[8..10].copy_from_slice(&0u16.to_le_bytes()); // first col
    dims[10..12].copy_from_slice(&max_cols.to_le_bytes()); // last col + 1
    push_biff_record(&mut out, 0x0200, &dims);

    for (r_idx, row) in rows.iter().enumerate() {
        for (c_idx, cell) in row.iter().enumerate() {
            let r = r_idx as u16;
            let c = c_idx as u16;
            match cell {
                BiffCell::Label(text) => {
                    // LABEL (0x0204)
                    let mut p = Vec::new();
                    p.extend_from_slice(&r.to_le_bytes());
                    p.extend_from_slice(&c.to_le_bytes());
                    p.extend_from_slice(&0u16.to_le_bytes()); // xf index
                    let bytes = text.as_bytes();
                    p.extend_from_slice(&(bytes.len() as u16).to_le_bytes());
                    p.push(0x00); // compressed Latin-1
                    p.extend_from_slice(bytes);
                    push_biff_record(&mut out, 0x0204, &p);
                }
                BiffCell::Number(val) => {
                    // NUMBER (0x0203)
                    let mut p = Vec::with_capacity(14);
                    p.extend_from_slice(&r.to_le_bytes());
                    p.extend_from_slice(&c.to_le_bytes());
                    p.extend_from_slice(&0u16.to_le_bytes());
                    p.extend_from_slice(&val.to_le_bytes());
                    push_biff_record(&mut out, 0x0203, &p);
                }
                BiffCell::Bool(b) => {
                    // BOOLERR (0x0205)
                    let mut p = Vec::with_capacity(8);
                    p.extend_from_slice(&r.to_le_bytes());
                    p.extend_from_slice(&c.to_le_bytes());
                    p.extend_from_slice(&0u16.to_le_bytes());
                    p.push(if *b { 1 } else { 0 });
                    p.push(0x00); // bool, not error
                    push_biff_record(&mut out, 0x0205, &p);
                }
            }
        }
    }

    // EOF (0x000A)
    push_biff_record(&mut out, 0x000A, &[]);
    out
}

fn build_biff8_workbook(sheets: &[(&str, Vec<u8>)], include_filepass: bool) -> Vec<u8> {
    let mut globals = Vec::new();
    // BOF (workbook globals: 0x0005)
    let mut bof = [0u8; 16];
    bof[0..2].copy_from_slice(&0x0600u16.to_le_bytes());
    bof[2..4].copy_from_slice(&0x0005u16.to_le_bytes());
    push_biff_record(&mut globals, 0x0809, &bof);

    if include_filepass {
        // FILEPASS (0x002F): signals password/encryption to BIFF8 readers.
        let filepass_payload = [0x01, 0x00, 0x01, 0x00, 0x01, 0x00];
        push_biff_record(&mut globals, 0x002F, &filepass_payload);
    }

    // CODEPAGE (0x0042): UTF-16LE (1200)
    push_biff_record(&mut globals, 0x0042, &1200u16.to_le_bytes());

    // DATE1904 (0x0022): 0 (1900 date system)
    push_biff_record(&mut globals, 0x0022, &0u16.to_le_bytes());

    // Placeholder BOUNDSHEET records so we can patch exact stream offsets.
    let mut boundsheet_patch_positions = Vec::with_capacity(sheets.len());
    for (name, _) in sheets {
        let mut payload = Vec::new();
        payload.extend_from_slice(&0u32.to_le_bytes()); // offset placeholder
        payload.push(0x00); // visible
        payload.push(0x00); // worksheet
        payload.extend_from_slice(&encode_biff8_short_string(name));
        let offset_pos = globals.len() + 4; // after opcode + length
        boundsheet_patch_positions.push(offset_pos);
        push_biff_record(&mut globals, 0x0085, &payload);
    }

    // EOF for workbook globals
    push_biff_record(&mut globals, 0x000A, &[]);

    let mut workbook = globals;
    for ((_, sheet_bytes), patch_pos) in sheets.iter().zip(boundsheet_patch_positions.iter()) {
        let start_offset = workbook.len() as u32;
        workbook[*patch_pos..*patch_pos + 4].copy_from_slice(&start_offset.to_le_bytes());
        workbook.extend_from_slice(sheet_bytes);
    }
    workbook
}

/// Builds a valid OLE2 Compound File Binary (v3, 512-byte sectors, no mini-stream usage).
fn build_cfb_container(streams: &[(&str, &[u8])]) -> Vec<u8> {
    // Store all stream payloads in regular 512-byte sectors (we set miniStreamCutoffSize to 0
    // or simply pad every stream to >= 4096 bytes so standard readers never touch miniFAT).
    let mut sectors: Vec<u8> = Vec::new();
    let mut fat: Vec<u32> = Vec::new();
    let mut stream_meta: Vec<(&str, u32, usize)> = Vec::with_capacity(streams.len());

    let alloc_chain = |data: &[u8], sectors: &mut Vec<u8>, fat: &mut Vec<u32>| -> u32 {
        let count = data.len().max(1).div_ceil(CFB_SECTOR_SIZE);
        let first_sec = fat.len() as u32;
        for i in 0..count {
            let start = i * CFB_SECTOR_SIZE;
            let end = (start + CFB_SECTOR_SIZE).min(data.len());
            let mut sec = [0u8; CFB_SECTOR_SIZE];
            if start < data.len() {
                sec[..end - start].copy_from_slice(&data[start..end]);
            }
            sectors.extend_from_slice(&sec);
            let next = if i + 1 == count {
                ENDOFCHAIN
            } else {
                first_sec + i as u32 + 1
            };
            fat.push(next);
        }
        first_sec
    };

    for (name, raw_data) in streams {
        let mut padded = raw_data.to_vec();
        // Keep recorded stream size >= 4096 only for non-empty streams if needed? Actually we
        // set header mini_stream_cutoff = 4096 and store payloads >= 4096 bytes? Better:
        // pad buffer inside sectors to 4096? Wait: calamine checks `size < 4096` for miniFAT!
        // So set the logical stream size to at least 4096 bytes only if safe, OR pad BIFF8
        // Workbook / stub streams to 4096 bytes with trailing zeros (BIFF8 stops at EOF).
        if padded.len() < 4096 {
            padded.resize(4096, 0);
        }
        let start_sec = alloc_chain(&padded, &mut sectors, &mut fat);
        stream_meta.push((name, start_sec, padded.len()));
    }

    // Build directory entries (4 entries per 512-byte sector).
    let entry_count = 1 + stream_meta.len(); // Root Entry + streams
    let dir_sectors = entry_count.div_ceil(4);
    let mut dir_bytes = vec![0u8; dir_sectors * CFB_SECTOR_SIZE];

    // Root Entry (index 0)
    write_dir_entry(
        &mut dir_bytes[0..128],
        "Root Entry",
        5, // Root storage
        FREESECT,
        FREESECT,
        if stream_meta.is_empty() { FREESECT } else { 1 },
        ENDOFCHAIN,
        0,
    );

    // Simple left-skewed/right-chained BST for stream entries.
    for (idx, &(name, start_sec, size)) in stream_meta.iter().enumerate() {
        let dir_idx = idx + 1;
        let right = if idx + 1 < stream_meta.len() {
            (dir_idx + 1) as u32
        } else {
            FREESECT
        };
        let off = dir_idx * 128;
        write_dir_entry(
            &mut dir_bytes[off..off + 128],
            name,
            2, // Stream
            FREESECT,
            right,
            FREESECT,
            start_sec,
            size as u32,
        );
    }

    let first_dir_sec = alloc_chain(&dir_bytes, &mut sectors, &mut fat);

    // Allocate FAT sector(s) (each 512-byte FAT sector holds 128 u32 entries).
    let fat_sector_index = fat.len() as u32;
    fat.push(FATSECT);
    let mut fat_bytes = vec![0xFFu8; CFB_SECTOR_SIZE];
    for (i, &entry) in fat.iter().enumerate() {
        let o = i * 4;
        fat_bytes[o..o + 4].copy_from_slice(&entry.to_le_bytes());
    }
    sectors.extend_from_slice(&fat_bytes);

    // Build 512-byte CFB v3 header.
    let mut header = vec![0u8; CFB_SECTOR_SIZE];
    // Magic
    header[0..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    // Minor version = 0x003E, Major version = 0x0003
    header[24..26].copy_from_slice(&0x003Eu16.to_le_bytes());
    header[26..28].copy_from_slice(&0x0003u16.to_le_bytes());
    // Byte order = little-endian
    header[28..30].copy_from_slice(&0xFFFEu16.to_le_bytes());
    // Sector shift = 9 (512 bytes)
    header[30..32].copy_from_slice(&9u16.to_le_bytes());
    // Mini sector shift = 6 (64 bytes)
    header[32..34].copy_from_slice(&6u16.to_le_bytes());
    // Number of FAT sectors = 1
    header[44..48].copy_from_slice(&1u32.to_le_bytes());
    // First directory sector
    header[48..52].copy_from_slice(&first_dir_sec.to_le_bytes());
    // Mini stream cutoff size = 4096
    header[56..60].copy_from_slice(&4096u32.to_le_bytes());
    // First mini FAT sector = ENDOFCHAIN
    header[60..64].copy_from_slice(&ENDOFCHAIN.to_le_bytes());
    // Number of mini FAT sectors = 0
    header[64..68].copy_from_slice(&0u32.to_le_bytes());
    // First DIFAT sector = ENDOFCHAIN
    header[68..72].copy_from_slice(&ENDOFCHAIN.to_le_bytes());
    // Number of DIFAT sectors = 0
    header[72..76].copy_from_slice(&0u32.to_le_bytes());
    // DIFAT array (109 entries, initialized to FREESECT)
    for i in 0..109 {
        let o = 76 + i * 4;
        let val = if i == 0 { fat_sector_index } else { FREESECT };
        header[o..o + 4].copy_from_slice(&val.to_le_bytes());
    }

    let mut result = Vec::with_capacity(header.len() + sectors.len());
    result.extend_from_slice(&header);
    result.extend_from_slice(&sectors);
    result
}

#[allow(clippy::too_many_arguments)]
fn write_dir_entry(
    slot: &mut [u8],
    name: &str,
    object_type: u8,
    left_id: u32,
    right_id: u32,
    child_id: u32,
    start_sector: u32,
    size: u32,
) {
    let utf16: Vec<u16> = name.encode_utf16().chain(std::iter::once(0)).collect();
    for (i, ch) in utf16.iter().enumerate() {
        let o = i * 2;
        if o + 2 <= 64 {
            slot[o..o + 2].copy_from_slice(&ch.to_le_bytes());
        }
    }
    let name_bytes_len = (utf16.len() * 2) as u16;
    slot[64..66].copy_from_slice(&name_bytes_len.to_le_bytes());
    slot[66] = object_type;
    slot[67] = 1; // black node color
    slot[68..72].copy_from_slice(&left_id.to_le_bytes());
    slot[72..76].copy_from_slice(&right_id.to_le_bytes());
    slot[76..80].copy_from_slice(&child_id.to_le_bytes());
    slot[116..120].copy_from_slice(&start_sector.to_le_bytes());
    slot[120..124].copy_from_slice(&size.to_le_bytes());
}
