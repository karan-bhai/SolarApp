import React, { useState } from "react";
import * as XLSX from "xlsx";
import "./excel_maker.css";

function Excel_maker() {

  const [headers, setHeaders] = useState([]);
  const [excelData, setExcelData] = useState([]);
  const [selectedColumns, setSelectedColumns] = useState([]);
  const [columnNames, setColumnNames] = useState({});
  const [showTable, setShowTable] = useState(false);

  // Upload Excel
  const handleFile = (e) => {

    const file = e.target.files[0];

    if (!file) return;

    const reader = new FileReader();

    reader.onload = (event) => {

      const data = new Uint8Array(event.target.result);

      const workbook = XLSX.read(data, {
        type: "array",
      });

      const worksheet =
        workbook.Sheets[workbook.SheetNames[0]];

      const json =
        XLSX.utils.sheet_to_json(worksheet);

      if (json.length === 0) return;

      setExcelData(json);

      const cols = Object.keys(json[0]);

      setHeaders(cols);

      const renameObj = {};

      cols.forEach((col) => {
        renameObj[col] = col;
      });

      setColumnNames(renameObj);

      setSelectedColumns([]);

      setShowTable(false);

    };

    reader.readAsArrayBuffer(file);

  };

  // Checkbox
  const handleCheckbox = (column) => {

    if (selectedColumns.includes(column)) {

      setSelectedColumns(
        selectedColumns.filter((item) => item !== column)
      );

    } else {

      setSelectedColumns([...selectedColumns, column]);

    }

  };

  // Show Table
  const createExcel = () => {

    if (selectedColumns.length === 0) {

      alert("Please select at least one column.");

      return;

    }

    setShowTable(true);

  };

  // Download Excel
  const downloadExcel = () => {

    const downloadData = excelData.map((row) => {

      const obj = {};

      selectedColumns.forEach((col) => {

        obj[columnNames[col]] = row[col];

      });

      return obj;

    });

    const worksheet =
      XLSX.utils.json_to_sheet(downloadData);

    const workbook =
      XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      "Filtered Data"
    );

    XLSX.writeFile(
      workbook,
      "Filtered_Data.xlsx"
    );

  };

  return (

    <div className="container">

      <h1>Excel Column Filter</h1>

      <input
        type="file"
        accept=".xlsx,.xls"
        onChange={handleFile}
      />

      {headers.length > 0 && (

        <div className="checkBoxBox">

          <h2>Select Columns</h2>

          {headers.map((header) => (

            <div
              className="columnRow"
              key={header}
            >

              <label>

                <input
                  type="checkbox"
                  checked={selectedColumns.includes(header)}
                  onChange={() =>
                    handleCheckbox(header)
                  }
                />

                {header}

              </label>

              <input
                type="text"
                value={columnNames[header]}
                onChange={(e) =>
                  setColumnNames({
                    ...columnNames,
                    [header]: e.target.value,
                  })
                }
              />

            </div>

          ))}

          <button
            className="createBtn"
            onClick={createExcel}
          >
            Create Table
          </button>

          <button
            className="downloadBtn"
            onClick={downloadExcel}
            disabled={selectedColumns.length === 0}
          >
            Download Excel
          </button>

        </div>

      )}

      {showTable && (

        <div className="tableWrapper">

          <table>

            <thead>

              <tr>

                {selectedColumns.map((col) => (

                  <th key={col}>

                    {columnNames[col]}

                  </th>

                ))}

              </tr>

            </thead>

            <tbody>

              {excelData.map((row, index) => (

                <tr key={index}>

                  {selectedColumns.map((col) => (

                    <td key={col}>

                      {row[col]}

                    </td>

                  ))}

                </tr>

              ))}

            </tbody>

          </table>

        </div>

      )}

    </div>

  );

}

export default Excel_maker;