import type { WorkbookDataProvider, WorkbookSnapshot } from "../types";

export class SampleWorkbookProvider implements WorkbookDataProvider {
  async loadSnapshot(): Promise<WorkbookSnapshot> {
    return {
      id: "sample-workbook",
      capturedAt: new Date().toISOString(),
      activeWorksheet: "Model",
      worksheets: [
        {
          name: "Model",
          usedRangeAddress: "Model!A1:D8",
          cells: [
            { worksheet: "Model", address: "A1", formula: null, value: 10, type: "value" },
            { worksheet: "Model", address: "A2", formula: null, value: 20, type: "value" },
            { worksheet: "Model", address: "B1", formula: "=A1+A2", value: 30, type: "formula" },
            { worksheet: "Model", address: "B2", formula: "=SUM(InputRange)", value: 30, type: "formula" },
            { worksheet: "Model", address: "C1", formula: "=Revenue[Amount]+B1", value: 130, type: "formula" },
            { worksheet: "Model", address: "D1", formula: "=C1", value: 130, type: "formula" }
          ]
        },
        {
          name: "Data",
          usedRangeAddress: "Data!A1:B3",
          cells: [
            { worksheet: "Data", address: "A1", formula: null, value: "Amount", type: "value" },
            { worksheet: "Data", address: "A2", formula: null, value: 40, type: "value" },
            { worksheet: "Data", address: "A3", formula: null, value: 60, type: "value" }
          ]
        }
      ],
      names: [
        {
          name: "InputRange",
          scope: "workbook",
          formula: "=Model!$A$1:$A$2",
          value: "Model!$A$1:$A$2",
          address: "Model!$A$1:$A$2"
        }
      ],
      tables: [
        {
          name: "Revenue",
          worksheet: "Data",
          address: "Data!A1:A3",
          headerAddress: "Data!A1:A1",
          dataBodyAddress: "Data!A2:A3",
          columns: [
            {
              name: "Amount",
              index: 0,
              address: "Data!A1:A3",
              headerAddress: "Data!A1:A1",
              dataBodyAddress: "Data!A2:A3"
            }
          ]
        }
      ]
    };
  }
}

