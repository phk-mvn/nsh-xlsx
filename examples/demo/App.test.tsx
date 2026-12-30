import { expect, test } from "nsh/test";
import { Workbook, Xlsx, XlsxEditor, XlsxReader } from "nsh-xlsx";

test("nsh-xlsx reports compiled engines", () => {
  const info = Xlsx.info();
  expect(info.canRead).toBe(true);
  expect(info.canWrite).toBe(true);
  expect(info.canEdit).toBe(true);
});

test("Xlsx.fromJsonBytes and Xlsx.toJsonBytes roundtrip", () => {
  const bytes = Xlsx.fromJsonBytes(
    [
      { Name: "Alice", Total: 1200, Paid: true },
      { Name: "Bob", Total: 850.5, Paid: false },
    ],
    { sheetName: "Orders", autoFilter: true, freezeHeader: true, autoFit: true },
  );

  const meta = Xlsx.inspectBytes(bytes);
  expect(meta.format).toBe("xlsx");
  expect(meta.sheetCount).toBe(1);
  expect(meta.sheets[0].name).toBe("Orders");
  expect(meta.sheets[0].rowCount).toBe(3);

  const rows = Xlsx.toJsonBytes(bytes) as Array<{ Name: string; Total: number; Paid: boolean }>;
  expect(rows.length).toBe(2);
  expect(rows[0].Name).toBe("Alice");
  expect(rows[0].Total).toBe(1200);
  expect(rows[1].Paid).toBe(false);
});

test("Workbook, Worksheet, and XlsxReader support full styling, formulas, tables, and charts", () => {
  const wb = new Workbook();
  wb.setProperties({ title: "Sales Report", author: "NSH" });

  const ws = wb.addSheet("Sales");
  ws.writeRow(0, ["Month", "Revenue", "Status"], { bold: true, bgColor: "#E2E8F0" });
  ws.writeRow(1, ["Jan", 1500, "Paid"]);
  ws.writeRow(2, ["Feb", 2100, "Pending"]);
  ws.setCell("A4", "Sum", { bold: true });
  ws.setFormula("B4", "=SUM(B2:B3)", { numFormat: "#,##0.00" });
  ws.addTable("A1:C3", { name: "SalesTbl", style: "medium9" });
  ws.addDataValidation("C2:C3", {
    kind: "list",
    listItems: ["Paid", "Pending"],
  });
  ws.addChart("E2", {
    kind: "column",
    title: "Revenue",
    series: [{ name: "Revenue", categories: "Sales!$A$2:$A$3", values: "Sales!$B$2:$B$3" }],
  });
  ws.autoFit();

  const bytes = wb.toBytes();
  const reader = XlsxReader.openBytes(bytes);
  expect(reader.sheetNames()).toEqual(["Sales"]);
  expect(reader.readCell("Sales", "A4")).toBe("Sum");

  const formulas = reader.readFormulas("Sales");
  expect(formulas.length).toBe(1);
  expect(formulas[0].a1).toBe("B4");
  expect(formulas[0].formula).toBe("SUM(B2:B3)");
});

test("XlsxEditor and Xlsx.fillTemplateBytes render templates and shift footers", () => {
  const tpl = new Workbook();
  const ws = tpl.addSheet("Invoice");
  ws.setCell("A1", "Order #{{orderId}} for {{customer}}", { bold: true });
  ws.writeRow(1, ["{{@number}}", "{{#items.name}}", "{{#items.qty}}", "{{#items.price}}"]);
  ws.setFormula("E2", "=C2*D2");
  ws.setCell("A3", "Footer: {{note}}");

  const tplBytes = tpl.toBytes();
  const editor = XlsxEditor.openBytes(tplBytes);
  expect(editor.inspectPlaceholders()).toEqual(["orderId", "customer", "@number", "items.name", "items.qty", "items.price", "note"]);

  const renderedBytes = Xlsx.fillTemplateBytes(tplBytes, {
    orderId: 77,
    customer: "NSH Studio",
    note: "Thank you",
    items: [
      { name: "Pro License", qty: 2, price: 49 },
      { name: "Support", qty: 1, price: 99 },
    ],
  });

  const reader = XlsxReader.openBytes(renderedBytes);
  expect(reader.readCell("Invoice", "A1")).toBe("Order #77 for NSH Studio");
  expect(reader.readCell("Invoice", "B2")).toBe("Pro License");
  expect(reader.readCell("Invoice", "B3")).toBe("Support");
  expect(reader.readCell("Invoice", "A4")).toBe("Footer: Thank you");

  const formulas = reader.readFormulas("Invoice");
  expect(formulas.length).toBe(2);
  expect(formulas[0].a1).toBe("E2");
  expect(formulas[0].formula).toBe("C2*D2");
  expect(formulas[1].a1).toBe("E3");
  expect(formulas[1].formula).toBe("C3*D3");
});

test("Xlsx.mergeWorkbooksBytes combines workbooks and deduplicates tab names", () => {
  const b1 = Xlsx.fromJsonBytes([{ a: 1 }], { sheetName: "Summary" });
  const b2 = Xlsx.fromJsonBytes([{ b: 2 }], { sheetName: "Summary" });

  const merged = Xlsx.mergeWorkbooksBytes([b1, b2]);
  const meta = Xlsx.inspectBytes(merged);
  expect(meta.sheetCount).toBe(2);
  expect(meta.sheets[0].name).toBe("Summary");
  expect(meta.sheets[1].name).toBe("Summary (2)");
});

test("filesystem methods enforce capabilities.fs sandbox", () => {
  expect(() => Xlsx.inspect("${appData}/blocked.xlsx")).toThrow("ERR_ACCESS_DENIED");
  const wb = new Workbook();
  wb.addSheet("Test");
  expect(() => wb.save("${appData}/blocked.xlsx")).toThrow("ERR_ACCESS_DENIED");
});