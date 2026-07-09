const assert = require("node:assert/strict");
const { describe, it } = require("node:test");
const { ExcelFormulaParser } = require("../.test-build/formula-parser");
const { ReferenceResolver } = require("../.test-build/reference-resolver");
const { workbookFixture } = require("./workbook-fixture.cjs");

describe("ReferenceResolver", () => {
  it("resolves named ranges and structured table references to concrete cells", () => {
    const parser = new ExcelFormulaParser();
    const parsed = parser.parse("=SUM(InputRange)+Revenue[Amount]");
    const resolver = new ReferenceResolver(workbookFixture, parser);

    const result = resolver.resolveReferences(parsed.references, {
      worksheet: "Model",
      address: "C1"
    });

    assert.deepEqual(
      result.cells.map((cell) => cell.id).sort(),
      ["Data!A2", "Data!A3", "Model!A1", "Model!A2"]
    );
  });

  it("resolves current-row table references with nested column names", () => {
    const parser = new ExcelFormulaParser();
    const parsed = parser.parse("=[@[Projected Cost]]-[@[Actual Cost]]");
    const resolver = new ReferenceResolver(
      {
        id: "budget",
        capturedAt: "2026-07-08T00:00:00.000Z",
        activeWorksheet: "Sheet1",
        worksheets: [
          {
            name: "Sheet1",
            usedRangeAddress: "Sheet1!B42:E45",
            cells: [
              { worksheet: "Sheet1", address: "C43", formula: null, value: 400, type: "value" },
              { worksheet: "Sheet1", address: "D43", formula: null, value: 0, type: "value" },
              { worksheet: "Sheet1", address: "E43", formula: "=[@[Projected Cost]]-[@[Actual Cost]]", value: 400, type: "formula" }
            ]
          }
        ],
        names: [],
        tables: [
          {
            name: "Budget",
            worksheet: "Sheet1",
            address: "Sheet1!B42:E45",
            headerAddress: "Sheet1!B42:E42",
            dataBodyAddress: "Sheet1!B43:E45",
            columns: [
              {
                name: "Projected Cost",
                index: 1,
                address: "Sheet1!C42:C45",
                headerAddress: "Sheet1!C42",
                dataBodyAddress: "Sheet1!C43:C45"
              },
              {
                name: "Actual Cost",
                index: 2,
                address: "Sheet1!D42:D45",
                headerAddress: "Sheet1!D42",
                dataBodyAddress: "Sheet1!D43:D45"
              },
              {
                name: "Difference",
                index: 3,
                address: "Sheet1!E42:E45",
                headerAddress: "Sheet1!E42",
                dataBodyAddress: "Sheet1!E43:E45"
              }
            ]
          }
        ]
      },
      parser
    );

    const result = resolver.resolveReferences(parsed.references, {
      worksheet: "Sheet1",
      address: "E43"
    });

    assert.deepEqual(
      result.cells.map((cell) => ({ id: cell.id, source: cell.source })),
      [
        { id: "Sheet1!C43", source: "[@[Projected Cost]]" },
        { id: "Sheet1!D43", source: "[@[Actual Cost]]" }
      ]
    );
  });
});
