const workbookFixture = {
  id: "fixture",
  capturedAt: "2026-07-07T00:00:00.000Z",
  activeWorksheet: "Model",
  worksheets: [
    {
      name: "Model",
      usedRangeAddress: "Model!A1:D5",
      cells: [
        { worksheet: "Model", address: "A1", formula: null, value: 10, type: "value" },
        { worksheet: "Model", address: "A2", formula: null, value: 20, type: "value" },
        { worksheet: "Model", address: "B1", formula: "=A1+A2", value: 30, type: "formula" },
        { worksheet: "Model", address: "B2", formula: "=SUM(Data!A2:A3)", value: 100, type: "formula" },
        { worksheet: "Model", address: "C1", formula: "=SUM(InputRange)+Revenue[Amount]", value: 130, type: "formula" },
        { worksheet: "Model", address: "C2", formula: "=D2", value: 0, type: "formula" },
        { worksheet: "Model", address: "D2", formula: "=C2", value: 0, type: "formula" }
      ]
    },
    {
      name: "Data",
      usedRangeAddress: "Data!A1:A3",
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

module.exports = { workbookFixture };

