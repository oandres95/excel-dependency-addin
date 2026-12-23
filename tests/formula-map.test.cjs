const assert = require("node:assert/strict");
const { describe, it } = require("node:test");
const { buildFormulaMapPlan } = require("../.test-build/formula-map");

function snapshot() {
  return {
    id: "test",
    capturedAt: "2026-12-23T00:00:00Z",
    activeWorksheet: "Calc",
    worksheets: [
      {
        name: "Calc",
        cells: [
          { worksheet: "Calc", address: "A1", formula: null, value: "Producto", type: "value" },
          { worksheet: "Calc", address: "B2", formula: null, value: 10, type: "value" },
          { worksheet: "Calc", address: "C2", formula: "=B2*3", value: 30, type: "formula" },
          { worksheet: "Calc", address: "D2", formula: "=Inputs!B2*C2", value: 60, type: "formula" },
          { worksheet: "Calc", address: "E2", formula: "='[Other.xlsx]Sheet1'!A1", value: 1, type: "formula" },
          { worksheet: "Calc", address: "F2", formula: "=VLOOKUP(A2,Table1,2,FALSE)", value: 5, type: "formula" },
          { worksheet: "Calc", address: "G2", formula: "=TaxRate*C2", value: 6, type: "formula" },
          { worksheet: "Calc", address: "H2", formula: "=1/0", value: "#DIV/0!", type: "formula" },
          { worksheet: "Calc", address: "I2", formula: null, value: null, type: "blank" }
        ]
      },
      {
        name: "Inputs",
        cells: [{ worksheet: "Inputs", address: "B2", formula: null, value: 2, type: "value" }]
      }
    ],
    names: [{ name: "TaxRate", scope: "workbook", worksheet: "Inputs", address: "Inputs!$B$5" }],
    tables: [
      {
        name: "Table1",
        worksheet: "Data",
        address: "Data!$A$1:$B$4",
        columns: []
      }
    ]
  };
}

describe("FormulaMap", () => {
  it("classifies inputs, text, formulas, links and errors", () => {
    const plan = buildFormulaMapPlan(snapshot());
    const byAddress = new Map(plan.cells.map((cell) => [`${cell.worksheet}!${cell.address}`, cell.category]));

    assert.equal(byAddress.get("Calc!A1"), "text");
    assert.equal(byAddress.get("Calc!B2"), "input");
    assert.equal(byAddress.get("Calc!C2"), "formula");
    assert.equal(byAddress.get("Calc!D2"), "sheet-link");
    assert.equal(byAddress.get("Calc!E2"), "external-link");
    assert.equal(byAddress.get("Calc!H2"), "error");
    assert.equal(byAddress.has("Calc!I2"), false);
    assert.equal(plan.total, 9);
  });

  it("resolves cross-sheet references hidden behind names and tables", () => {
    const plan = buildFormulaMapPlan(snapshot());
    const byAddress = new Map(plan.cells.map((cell) => [cell.address, cell.category]));

    assert.equal(byAddress.get("F2"), "sheet-link");
    assert.equal(byAddress.get("G2"), "sheet-link");
    assert.equal(plan.counts["sheet-link"], 3);
    assert.equal(plan.counts.input, 2);
  });
});
