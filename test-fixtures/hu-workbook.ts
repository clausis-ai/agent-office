import type { WorkbookSpecInput } from "../packages/office-spec/src/workbook";

// A Hungarian workbook: the locale fixture. It keeps a non-English spec in the
// tests (accented sheet and name references, a suffixed currency format, a
// locale whose separators differ from en-US). Not published.

const months = ["2026. jan.", "2026. febr.", "2026. márc.", "2026. ápr.", "2026. máj.", "2026. jún."];

export const HU_WORKBOOK_SPEC: WorkbookSpecInput = {
  locale: "hu-HU",
  title: "Likviditási terv 2026. I. félév",
  font: { name: "Arial", size: 10 },
  styles: [
    { id: "huf", numFmt: '#,##0 "Ft"' },
    { id: "pct", numFmt: "0.0%" },
    { id: "h1", bold: true, fontSize: 14 },
  ],
  names: [
    { name: "Egysegar", ref: "'Feltevések'!$B$3", comment: "Átlagos nettó egységár" },
    { name: "KoltsegArany", ref: "'Feltevések'!$B$4" },
    { name: "FixKoltseg", ref: "'Feltevések'!$B$5" },
  ],
  sheets: [
    {
      name: "Feltevések",
      tabColor: "1F4E79",
      columns: [
        { col: "A", width: 34 },
        { col: "B", width: 16 },
      ],
      cells: [
        { ref: "A1", value: "Feltevések (kék = bemenet)", style: "h1" },
        { ref: "A3", value: "Egységár", role: "label" },
        { ref: "B3", value: 12_500, role: "input", style: "huf", note: "2025. évi átlagár, árlista szerint" },
        { ref: "A4", value: "Változó költség aránya", role: "label" },
        { ref: "B4", value: 0.42, role: "input", style: "pct" },
        { ref: "A5", value: "Fix költség havonta", role: "label" },
        { ref: "B5", value: 1_800_000, role: "input", style: "huf" },
      ],
      validations: [{ range: "B4", type: "decimal", min: 0, max: 1, error: "0 és 100% közötti érték" }],
    },
    {
      name: "Terv",
      freeze: { rows: 1, cols: 1 },
      tables: [
        {
          name: "HaviTerv",
          at: "A1",
          banded: true,
          totalsRow: true,
          columns: [
            { header: "Hónap", width: 14 },
            { header: "Darab", numFmt: "#,##0", role: "input", total: "sum" },
            { header: "Árbevétel", numFmt: '#,##0 "Ft"', role: "calc", width: 16, total: "sum" },
            { header: "Költség", numFmt: '#,##0 "Ft"', role: "calc", width: 16, total: "sum" },
            { header: "Eredmény", numFmt: '#,##0 "Ft"', role: "calc", width: 16, total: "sum" },
          ],
          rows: months.map((m, i) => {
            const r = i + 2;
            return [
              m,
              300 + i * 25,
              { formula: `B${r}*Egysegar` },
              { formula: `C${r}*KoltsegArany+FixKoltseg` },
              { formula: `C${r}-D${r}` },
            ];
          }),
        },
      ],
      cells: [
        { ref: "G1", value: "Átlagos havi eredmény", role: "label" },
        { ref: "G2", formula: "=AVERAGE(E2:E7)", role: "calc", style: "huf" },
      ],
      conditionalFormats: [
        { range: "E2:E7", rule: { type: "cellIs", operator: "lt", value: 0 }, style: { fontColor: "C00000" } },
      ],
      charts: [
        {
          type: "column",
          title: "Árbevétel és eredmény havonta",
          anchor: "G4",
          widthCols: 8,
          heightRows: 16,
          categories: "Terv!$A$2:$A$7",
          series: [
            { name: "Árbevétel", values: "Terv!$C$2:$C$7", color: "1F4E79" },
            { name: "Eredmény", values: "Terv!$E$2:$E$7", color: "D97706" },
          ],
          yAxis: { numFmt: '#,##0 "Ft"' },
          legend: "bottom",
        },
      ],
    },
  ],
};

