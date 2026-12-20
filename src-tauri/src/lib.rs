pub mod commands;
pub mod workbook;

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .invoke_handler(tauri::generate_handler![
            commands::workbook::import_workbook,
            commands::workbook::get_supported_formats,
            commands::formula::get_formula_catalog,
            commands::formula::build_formula,
            commands::formula::validate_formula_expression
        ])
        .run(tauri::generate_context!())
        .expect("error while running Excel Learning Agent");
}
