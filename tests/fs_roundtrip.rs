use nsh_xlsx::address::CellAddress;
use nsh_xlsx::editor::WorkbookEditor;
use nsh_xlsx::reader::WorkbookReader;
use nsh_xlsx::style::CellStyle;
use nsh_xlsx::types::CellValue;
use nsh_xlsx::writer::WorkbookWriter;

#[test]
fn writes_edits_and_reads_files_on_disk() {
    let dir = std::env::temp_dir().join(format!("nsh_xlsx_test_{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();

    let file_path = dir.join("report.xlsx");

    let wb = WorkbookWriter::new();
    let ws = wb.add_sheet(Some("Data")).unwrap();
    ws.write_cell(
        CellAddress::parse("A1").unwrap(),
        &CellValue::from("Revenue"),
        Some(&CellStyle {
            bold: Some(true),
            ..Default::default()
        }),
    )
    .unwrap();
    ws.write_cell(CellAddress::parse("B1").unwrap(), &CellValue::from(1000.0), None)
        .unwrap();
    wb.save_path(&file_path).unwrap();

    let mut editor = WorkbookEditor::open_path(&file_path).unwrap();
    editor
        .set_cell("Data", CellAddress::parse("B1").unwrap(), &CellValue::from(2500.0))
        .unwrap();
    editor.save_path(&file_path, None).unwrap();

    let mut reader = WorkbookReader::open_path(&file_path).unwrap();
    assert_eq!(
        reader.read_cell("Data", CellAddress::parse("A1").unwrap()).unwrap(),
        CellValue::String("Revenue".into())
    );
    assert_eq!(
        reader.read_cell("Data", CellAddress::parse("B1").unwrap()).unwrap(),
        CellValue::Number(2500.0)
    );

    let _ = std::fs::remove_dir_all(&dir);
}