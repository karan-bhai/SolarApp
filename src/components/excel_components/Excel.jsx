import React, { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";
import "./Excel.css";

const ERROR_OPTIONS = [
  "Already Done Data",
  "module is not loaded for invoice",
  "dcr certificate error",
  "Panel is not in your stock (not claimed or already sold)",
  "user aknowdgement error",
  "wrong inverter serial no",
  "This Serial Number has been Used"
];

// --- Native IndexedDB Core Engine for High-Capacity Offline Storage ---
const DB_NAME = "ExcelViewerDB";
const STORE_NAME = "stateStore";

const openDB = () => {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = (e) => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    request.onsuccess = (e) => resolve(e.target.result);
    request.onerror = (e) => reject(e.target.error);
  });
};

const getDBData = async (key, defaultValue) => {
  try {
    const db = await openDB();
    return new Promise((resolve) => {
      const transaction = db.transaction(STORE_NAME, "readonly");
      const store = transaction.objectStore(STORE_NAME);
      const request = store.get(key);
      request.onsuccess = () =>
        resolve(request.result !== undefined ? request.result : defaultValue);
      request.onerror = () => resolve(defaultValue);
    });
  } catch (err) {
    return defaultValue;
  }
};

const setDBData = async (key, val) => {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const transaction = db.transaction(STORE_NAME, "readwrite");
      const store = transaction.objectStore(STORE_NAME);
      const request = store.put(val, key);
      request.onsuccess = () => resolve();
      request.onerror = () => reject(request.error);
    });
  } catch (err) {
    console.error("Failed to save to IndexedDB", err);
  }
};

const clearDB = async () => {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const transaction = db.transaction(STORE_NAME, "readwrite");
      const store = transaction.objectStore(STORE_NAME);
      const request = store.clear();
      request.onsuccess = () => resolve();
      request.onerror = () => reject(request.error);
    });
  } catch (err) {
    console.error("Failed to clear IndexedDB", err);
  }
};
// ----------------------------------------------------------------------

export default function ExcelViewer() {
  const [excelData, setExcelData] = useState([]);
  const [rowStatus, setRowStatus] = useState({});
  const [rowErrors, setRowErrors] = useState({});
  const [rowTimestamps, setRowTimestamps] = useState({});
  const [copiedCells, setCopiedCells] = useState(new Set());
  const [lastCopiedCell, setLastCopiedCell] = useState(null);
  const [isLoading, setIsLoading] = useState(true);
  const [currentTime, setCurrentTime] = useState("");
  const [selectedCell, setSelectedCell] = useState({
    row: 0,
    col: 0,
  });
  
  // न्यू स्टेट: सिलेक्टेड कॉलम इंडेक्स को ट्रैक करने के लिए
  const [selectedColumns, setSelectedColumns] = useState({});

  const cellRefs = useRef({});
  // Modal State
  const [showModal, setShowModal] = useState(false);
  const [activeErrorRowIndex, setActiveErrorRowIndex] = useState(null);
  const [selectedDropdownError, setSelectedDropdownError] = useState("");
  const [customErrorText, setCustomErrorText] = useState("");

  useEffect(() => {
    const loadSavedState = async () => {
      const savedData = await getDBData("excelData", []);
      const savedStatus = await getDBData("rowStatus", {});
      const savedErrors = await getDBData("rowErrors", {});
      const savedTimestamps = await getDBData("rowTimestamps", {});
      const savedCopied = await getDBData("copiedCells", []);
      const savedSelectedCols = await getDBData("selectedColumns", {});

      setExcelData(savedData);
      setRowStatus(savedStatus);
      setRowErrors(savedErrors);
      setRowTimestamps(savedTimestamps);
      setCopiedCells(new Set(savedCopied));
      setSelectedColumns(savedSelectedCols);

      setIsLoading(false);
    };

    loadSavedState();
  }, []);

  useEffect(() => {
    const updateClock = () => {
      const now = new Date();

      setCurrentTime(
        now.toLocaleTimeString("en-IN", {
          hour: "numeric",
          minute: "2-digit",
          second: "2-digit",
          hour12: true,
        })
      );
    };

    updateClock();

    const timer = setInterval(updateClock, 1000);

    return () => clearInterval(timer);
  }, []);

  // Save to IndexedDB
  useEffect(() => {
    if (!isLoading) setDBData("excelData", excelData);
  }, [excelData, isLoading]);

  useEffect(() => {
    if (!isLoading) setDBData("rowStatus", rowStatus);
  }, [rowStatus, isLoading]);
  useEffect(() => {
    if (!isLoading) setDBData("rowErrors", rowErrors);
  }, [rowErrors, isLoading]);
  useEffect(() => {
    if (!isLoading) setDBData("rowTimestamps", rowTimestamps);
  }, [rowTimestamps, isLoading]);
  useEffect(() => {
    if (!isLoading) setDBData("copiedCells", Array.from(copiedCells));
  }, [copiedCells, isLoading]);
  useEffect(() => {
    if (!isLoading) setDBData("selectedColumns", selectedColumns);
  }, [selectedColumns, isLoading]);

  // Helper to generate Date & Time
  const getCurrentDateTime = () => {
    const now = new Date();
    const day = String(now.getDate()).padStart(2, "0");
    const month = String(now.getMonth() + 1).padStart(2, "0");
    const year = now.getFullYear();

    let hours = now.getHours();
    const minutes = String(now.getMinutes()).padStart(2, "0");
    const ampm = hours >= 12 ? "PM" : "AM";
    hours = hours % 12;
    hours = hours ? hours : 12;
    const strHours = String(hours).padStart(2, "0");

    const displayFormat = `${day}/${month}/${year}, ${strHours}:${minutes}:${ampm}`;
    const fileFormat = `${day}-${month}-${year}`;

    return { displayFormat, fileFormat };
  };

  const handleFileUpload = (event) => {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();

    reader.onload = (e) => {
      const data = new Uint8Array(e.target.result);

      const workbook = XLSX.read(data, {
        type: "array",
      });

      const sheetName = workbook.SheetNames[0];
      const sheet = workbook.Sheets[sheetName];

      const json = XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        defval: "",
        blankrows: false,
      });

      const filteredData = json.filter((row) =>
        row.some((cell) => String(cell || "").trim() !== ""),
      );

      const finalData = filteredData.slice(0, 5000);

      console.log("Actual Rows:", finalData.length);

      setExcelData(finalData);

      setRowStatus({});
      setRowErrors({});
      setRowTimestamps({});
      setCopiedCells(new Set());
      setLastCopiedCell(null);
      setSelectedColumns({}); // रिसेट कॉलम सिलेक्शन
    };

    reader.readAsArrayBuffer(file);
  };

  const handleCellClick = async (cellValue, rowIndex, colIndex) => {
    if (!cellValue) return;
    try {
      await navigator.clipboard.writeText(cellValue);
      const cellId = `${rowIndex}-${colIndex}`;
      setLastCopiedCell(cellId);

      setCopiedCells((prev) => {
        const newSet = new Set(prev);
        newSet.add(cellId);
        return newSet;
      });
    } catch (err) {
      alert("कॉपी करने में समस्या: " + err);
    }
  };

  const handleKeyDown = async (e) => {
    if (excelData.length <= 1) return;

    let { row, col } = selectedCell;

    switch (e.key) {
      case "ArrowUp":
        e.preventDefault();
        row = Math.max(0, row - 1);
        break;

      case "ArrowDown":
        e.preventDefault();
        row = Math.min(excelData.length - 2, row + 1);
        break;

      case "ArrowLeft":
        e.preventDefault();
        col = Math.max(0, col - 1);
        break;

      case "ArrowRight":
        e.preventDefault();
        col = Math.min(excelData[0].length - 1, col + 1);
        break;

      case "Enter":
        e.preventDefault();
        e.stopPropagation();

        const value = excelData[row + 1]?.[col];

        if (value !== undefined && value !== "") {
          await navigator.clipboard.writeText(String(value));

          const cellId = `${row}-${col}`;
          setLastCopiedCell(cellId);

          setCopiedCells((prev) => {
            const newSet = new Set(prev);
            newSet.add(cellId);
            return newSet;
          });
        }
        break;

      default:
        return;
    }

    setSelectedCell({ row, col });

    const key = `${row}-${col}`;

    if (cellRefs.current[key]) {
      cellRefs.current[key].focus();
      cellRefs.current[key].scrollIntoView({
        block: "nearest",
        behavior: "smooth",
      });
    }
  };

  const handleAction = (rowIndex, status) => {
    if (status === "done") {
      const { displayFormat } = getCurrentDateTime();

      setRowErrors((prev) => {
        const updated = { ...prev };
        delete updated[rowIndex];
        return updated;
      });
      setRowStatus((prev) => ({ ...prev, [rowIndex]: status }));
      setRowTimestamps((prev) => ({ ...prev, [rowIndex]: displayFormat }));
    } else if (status === "error") {
      setActiveErrorRowIndex(rowIndex);
      setSelectedDropdownError("");
      setCustomErrorText(rowErrors[rowIndex] || "");
      setShowModal(true);
    }
  };

  const handleModalSubmit = () => {
    const finalErrorReason = customErrorText.trim() || selectedDropdownError;
    if (!finalErrorReason) {
      alert("कृपया एक एरर सेलेक्ट करें या कस्टम टेक्स्ट बॉक्स में टाइप करें!");
      return;
    }

    const { displayFormat } = getCurrentDateTime();

    setRowStatus((prev) => ({ ...prev, [activeErrorRowIndex]: "error" }));
    setRowErrors((prev) => ({
      ...prev,
      [activeErrorRowIndex]: finalErrorReason,
    }));
    setRowTimestamps((prev) => ({
      ...prev,
      [activeErrorRowIndex]: displayFormat,
    }));

    setShowModal(false);
    setActiveErrorRowIndex(null);
    setSelectedDropdownError("");
    setCustomErrorText("");
  };

  const handleClearAll = async () => {
    if (
      window.confirm(
        "Are you sure you want to clear all uploaded data and progress?",
      )
    ) {
      await clearDB();
      localStorage.clear();
      setExcelData([]);
      setRowStatus({});
      setRowErrors({});
      setRowTimestamps({});
      setCopiedCells(new Set());
      setLastCopiedCell(null);
      setSelectedColumns({});
    }
  };

  const downloadFilteredData = (statusType, baseFileName) => {
    if (excelData.length <= 1) {
      alert("कोई डेटा उपलब्ध नहीं है!");
      return;
    }

    const { fileFormat } = getCurrentDateTime();
    const finalFileName = `${baseFileName}(${fileFormat})`;

    let headers = [...excelData[0]];

    const filteredRows = excelData
      .slice(1)
      .map((row, idx) => {
        if (rowStatus[idx] !== statusType) return null;

        const extendedRow = [...row];
        while (extendedRow.length < excelData[0].length) {
          extendedRow.push("");
        }

        if (statusType === "error") {
          extendedRow.push(rowErrors[idx] || "");
        }

        extendedRow.push(rowTimestamps[idx] || "");

        return extendedRow;
      })
      .filter((row) => row !== null);

    if (filteredRows.length === 0) {
      alert(`"${statusType.toUpperCase()}" मार्क किया हुआ कोई डेटा नहीं मिला!`);
      return;
    }

    if (statusType === "error") {
      headers.push("Error Reason");
    }
    headers.push("Date & Time");

    const newSheetData = [headers, ...filteredRows];
    const worksheet = XLSX.utils.aoa_to_sheet(newSheetData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      `${statusType.toUpperCase()} Data`,
    );
    XLSX.writeFile(workbook, `${finalFileName}.xlsx`);
  };

  const downloadCombinedReport = () => {
    if (excelData.length <= 1) {
      alert("कोई डेटा उपलब्ध नहीं है!");
      return;
    }

    const { fileFormat } = getCurrentDateTime();

    const workbook = XLSX.utils.book_new();

    const firstColumnName = excelData[0][0] || "Service No";

    const doneData = [[firstColumnName, "Date & Time"]];

    excelData.slice(1).forEach((row, idx) => {
      if (rowStatus[idx] === "done") {
        doneData.push([row[0] || "", rowTimestamps[idx] || ""]);
      }
    });

    const doneSheet = XLSX.utils.aoa_to_sheet(doneData);
    XLSX.utils.book_append_sheet(workbook, doneSheet, "DONE DATA");

    const errorData = [[firstColumnName, "Error Reason", "Date & Time"]];

    excelData.slice(1).forEach((row, idx) => {
      if (rowStatus[idx] === "error") {
        errorData.push([
          row[0] || "",
          rowErrors[idx] || "",
          rowTimestamps[idx] || "",
        ]);
      }
    });

    const errorSheet = XLSX.utils.aoa_to_sheet(errorData);
    XLSX.utils.book_append_sheet(workbook, errorSheet, "ERROR DATA");

    XLSX.writeFile(workbook, `Combined-Report-${fileFormat}.xlsx`);
  };

  const sendDoneData = () => {
    const doneRows = excelData
      .slice(1)
      .filter((_, idx) => rowStatus[idx] === "done");

    if (doneRows.length === 0) {
      alert("No Done Data Found!");
      return;
    }

    const { fileFormat } = getCurrentDateTime();

    const firstColumnName = excelData[0][0] || "Service No";

    const sheetData = [[firstColumnName]];

    doneRows.forEach((row) => {
      sheetData.push([row[0] || ""]);
    });

    const worksheet = XLSX.utils.aoa_to_sheet(sheetData);
    const workbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(workbook, worksheet, "Done Data");

    XLSX.writeFile(workbook, `Done-Data-${fileFormat}.xlsx`);

    const doneCount = doneRows.length;

    setTimeout(() => {
      const openWhatsApp = window.confirm(
        `Done Data Downloaded Successfully!\n\nTotal Done : ${doneCount}\n\nReady To Open WhatsApp?`,
      );

      if (openWhatsApp) {
        const message = `Done Data Report\n\nTotal Done : ${doneCount}\n\nExcel Attached.`;

        window.open(
          `https://wa.me/?text=${encodeURIComponent(message)}`,
          "_blank",
        );
      }
    }, 500);
  };

  const sendErrorData = () => {
    const errorRows = excelData
      .slice(1)
      .filter((_, idx) => rowStatus[idx] === "error");

    if (errorRows.length === 0) {
      alert("No Error Data Found!");
      return;
    }

    const { fileFormat = "" } = getCurrentDateTime();

    const firstColumnName = excelData[0][0] || "Service No";

    const sheetData = [[firstColumnName, "Error Reason"]];

    errorRows.forEach((row, idx) => {
      const originalIndex = excelData.slice(1).findIndex((r) => r === row);

      sheetData.push([row[0] || "", rowErrors[originalIndex] || ""]);
    });

    const worksheet = XLSX.utils.aoa_to_sheet(sheetData);

    const workbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(workbook, worksheet, "Error Data");

    XLSX.writeFile(workbook, `Error-Data-${fileFormat}.xlsx`);

    const errorCount = errorRows.length;

    setTimeout(() => {
      const openWhatsApp = window.confirm(
        `Error Data Downloaded Successfully!\n\nTotal Error : ${errorCount}\n\nReady To Open WhatsApp?`,
      );

      if (openWhatsApp) {
        const message = `Error Data Report\n\nTotal Error : ${errorCount}\n\nExcel Attached.`;

        window.open(
          `https://wa.me/?text=${encodeURIComponent(message)}`,
          "_blank",
        );
      }
    }, 500);
  };

  const copyDoneDataAsText = async () => {
    const text = excelData
      .slice(1)
      .filter((_, idx) => rowStatus[idx] === "done")
      .map((row) => row[0])
      .filter(Boolean)
      .join("\n");

    if (!text) {
      alert("No Done Data Found!");
      return;
    }

    try {
      await navigator.clipboard.writeText(text);
      alert("Done Data copied successfully!");
    } catch (err) {
      alert("Failed to copy data.");
    }
  };

  const copyErrorDataAsText = async () => {
    const text = excelData
      .slice(1)
      .filter((_, idx) => rowStatus[idx] === "error")
      .map((row) => row[0])
      .filter(Boolean)
      .join("\n");

    if (!text) {
      alert("No Error Data Found!");
      return;
    }

    try {
      await navigator.clipboard.writeText(text);
      alert("Error Data copied successfully!");
    } catch (err) {
      alert("Failed to copy data.");
    }
  };

  const handleResetRow = (rowIndex) => {
    setRowStatus((prev) => {
      const updated = { ...prev };
      delete updated[rowIndex];
      return updated;
    });
    setRowErrors((prev) => {
      const updated = { ...prev };
      delete updated[rowIndex];
      return updated;
    });
    setRowTimestamps((prev) => {
      const updated = { ...prev };
      delete updated[rowIndex];
      return updated;
    });
  };

  // सिलेक्टेड हेडिंग्स के आधार पर रो डेटा कॉपी करने का लॉजिक
  const handleCopySelected = async (row) => {
    const textToCopy = row
      .map((cell, index) => (selectedColumns[index] ? String(cell || "").trim() : null))
      .filter((cell) => cell !== null && cell !== "")
      .join("\n");

    if (!textToCopy) {
      alert("कॉपी करने के लिए कोई कॉलम सिलेक्ट नहीं है या डेटा खाली है!");
      return;
    }

    try {
      await navigator.clipboard.writeText(textToCopy);
    } catch (err) {
      alert("कॉपी करने में विफल: " + err);
    }
  };

  // हेडर चेकबॉक्स चेंज हैंडलर
  const handleHeaderCheckboxChange = (colIndex) => {
    setSelectedColumns((prev) => ({
      ...prev,
      [colIndex]: !prev[colIndex],
    }));
  };

  const downloadFullTable = () => {
    if (excelData.length <= 1) {
      alert("कोई डेटा उपलब्ध नहीं है!");
      return;
    }

    const { fileFormat } = getCurrentDateTime();
    let headers = [...excelData[0]];
    
    headers.push("Status", "Error Reason", "Date & Time");

    const finalRows = excelData.slice(1).map((row, idx) => {
      const extendedRow = [...row];
      while (extendedRow.length < excelData[0].length) {
        extendedRow.push("");
      }
      extendedRow.push(rowStatus[idx] || "Pending");
      extendedRow.push(rowErrors[idx] || "");
      extendedRow.push(rowTimestamps[idx] || "");
      return extendedRow;
    });

    const newSheetData = [headers, ...finalRows];
    const worksheet = XLSX.utils.aoa_to_sheet(newSheetData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Full Table Data");
    XLSX.writeFile(workbook, `Full-Table-Report-${fileFormat}.xlsx`);
  };

  if (isLoading) {
    return (
      <div style={{ padding: "20px", fontWeight: "bold" }}>
        डेटा लोड हो रहा है...
      </div>
    );
  }

  const totalRows = Math.max(0, excelData.length - 1);
  const doneCount = Object.values(rowStatus).filter(
    (status) => status === "done",
  ).length;
  const errorCount = Object.values(rowStatus).filter(
    (status) => status === "error",
  ).length;

  const remainingCount = totalRows - doneCount - errorCount;

  const donePercentage = totalRows > 0 ? Math.round((doneCount / totalRows) * 100) : 0;
  const errorPercentage = totalRows > 0 ? Math.round((errorCount / totalRows) * 100) : 0;
  const remainingPercentage = totalRows > 0 ? Math.round((remainingCount / totalRows) * 100) : 0;

  return (
    <div className="app-container">
      <div
        style={{
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          marginBottom: "20px",
        }}
      >
        <h2>Excel फाइल अपलोड करें और डेटा देखें</h2>

        <div
          style={{
            fontSize: "24px",
            fontWeight: "bold",
            color: "#0d6efd",
            background: "#eef6ff",
            padding: "8px 18px",
            borderRadius: "10px",
            boxShadow: "0 2px 8px rgba(0,0,0,0.1)"
          }}
        >
          {currentTime}
        </div>
      </div>

      <div
        style={{
          display: "flex",
          gap: "15px",
          alignItems: "center",
          marginBottom: "20px",
        }}
      >
        <input type="file" accept=".xlsx, .xls" onChange={handleFileUpload} />
        <button
          onClick={handleClearAll}
          style={{
            backgroundColor: "#dc3545",
            color: "white",
            padding: "8px 15px",
            border: "none",
            borderRadius: "4px",
            cursor: "pointer",
            fontWeight: "bold",
          }}
        >
          Clear All Data
        </button>
      </div>

      <h3>Loaded Rows: {excelData.length}</h3>

      {excelData.length > 0 && (
        <>
          <div className="stats-container" style={{ display: "flex", flexWrap: "wrap", gap: "15px" }}>
            <div className="stat-card">
              <span className="label">Total Data</span>
              <span className="value value-total">{totalRows}</span>
            </div>
            <div className="stat-card">
              <span className="label">Done Data</span>
              <span className="value value-done">{doneCount}</span>
            </div>
            <div className="stat-card">
              <span className="label">Error Data</span>
              <span className="value value-error">{errorCount}</span>
            </div>
            <div className="stat-card">
              <span className="label">Remaining Data</span>
              <span className="value" style={{ color: "#0d6efd" }}>{remainingCount}</span>
            </div>
            <div className="stat-card">
              <span className="label">Done %</span>
              <span className="value" style={{ color: "#198754" }}>{donePercentage}%</span>
            </div>
            <div className="stat-card">
              <span className="label">Error %</span>
              <span className="value" style={{ color: "#dc3545" }}>{errorPercentage}%</span>
            </div>
            <div className="stat-card">
              <span className="label">Remaining %</span>
              <span className="value" style={{ color: "#0d6efd" }}>{remainingPercentage}%</span>
            </div>
          </div>

          <div className="download-buttons" style={{ marginBottom: "20px" }}>
            <button
              onClick={() => downloadFilteredData("done", "done-data")}
              style={{
                marginRight: "10px",
                backgroundColor: "#28a745",
                color: "white",
                padding: "8px 15px",
                border: "none",
                borderRadius: "4px",
                cursor: "pointer",
                fontWeight: "bold",
              }}
            >
              Download Done Data
            </button>
            <button
              onClick={() => downloadFilteredData("error", "error-data")}
              style={{
                backgroundColor: "#dc3545",
                color: "white",
                padding: "8px 15px",
                border: "none",
                borderRadius: "4px",
                cursor: "pointer",
                fontWeight: "bold",
              }}
            >
              Download Error Data
            </button>
            <button
              onClick={downloadCombinedReport}
              style={{
                marginLeft: "10px",
                backgroundColor: "pink",
                color: "white",
                padding: "8px 15px",
                border: "none",
                borderRadius: "4px",
                cursor: "pointer",
                fontWeight: "bold",
              }}
            >
              Download Combined Report
            </button>
            <button
              onClick={sendDoneData}
              style={{
                background: "#28a745",
                color: "#fff",
                border: "none",
                padding: "8px 15px",
                borderRadius: "5px",
                cursor: "pointer",
                marginRight: "10px",
                marginLeft: "10px",
              }}
            >
              Send Done Data
            </button>
            <button
              onClick={sendErrorData}
              style={{
                background: "#dc3545",
                color: "#fff",
                border: "none",
                padding: "8px 15px",
                borderRadius: "5px",
                cursor: "pointer",
              }}
            >
              Send Error Data
            </button>
            <button
              onClick={copyDoneDataAsText}
              style={{
                background: "#0d6efd",
                color: "#fff",
                border: "none",
                padding: "8px 15px",
                borderRadius: "5px",
                cursor: "pointer",
                marginLeft: "10px",
              }}
            >
              Copy Done Data as Text
            </button>
            <button
              onClick={copyErrorDataAsText}
              style={{
                background: "#6f42c1",
                color: "#fff",
                border: "none",
                padding: "8px 15px",
                borderRadius: "5px",
                cursor: "pointer",
                marginLeft: "10px",
              }}
            >
              Copy Error Data as Text
            </button>
            <button
              onClick={downloadFullTable}
              style={{
                background: "#ffc107",
                color: "#000",
                border: "none",
                padding: "8px 15px",
                borderRadius: "5px",
                cursor: "pointer",
                marginLeft: "10px",
                fontWeight: "bold",
              }}
            >
              Download table as excel
            </button>
          </div>

          <div className="table-container">
            <table>
              <thead>
                <tr>
                  <th>S.No.</th>
                  {(excelData[0] || []).map((header, index) => (
                    <th key={index}>
                      <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: "5px" }}>
                        <input
                          type="checkbox"
                          checked={!!selectedColumns[index]}
                          onChange={() => handleHeaderCheckboxChange(index)}
                          style={{ cursor: "pointer", width: "16px", height: "16px" }}
                        />
                        <span>{header}</span>
                      </div>
                    </th>
                  ))}
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {excelData.slice(1).map((row, rowIndex) => {
                  const currentStatus = rowStatus[rowIndex];
                  let rowClassName = "";

                  if (currentStatus === "done") rowClassName = "done-row";
                  if (currentStatus === "error") rowClassName = "error-row";

                  return (
                    <tr key={rowIndex} className={rowClassName}>
                      <td>{rowIndex + 1}</td>

                      {row.map((cell, colIndex) => {
                        const cellId = `${rowIndex}-${colIndex}`;
                        const isRecentlyCopied = lastCopiedCell === cellId;

                        return (
                          <td
                            key={colIndex}
                            ref={(el) => {
                              cellRefs.current[`${rowIndex}-${colIndex}`] = el;
                            }}
                            tabIndex={0}
                            onKeyDown={handleKeyDown}
                            onClick={() => {
                              setSelectedCell({
                                row: rowIndex,
                                col: colIndex,
                              });
                              handleCellClick(cell, rowIndex, colIndex);
                            }}
                            style={{
                              backgroundColor:
                                isRecentlyCopied
                                  ? "#fbff20"
                                  : selectedCell.row === rowIndex &&
                                    selectedCell.col === colIndex
                                  ? "#d6ecff"
                                  : "transparent",
                              outline:
                                selectedCell.row === rowIndex &&
                                selectedCell.col === colIndex
                                  ? "2px solid #007bff"
                                  : "none",
                            }}
                          >
                            {cell}
                          </td>
                        );
                      })}

                      {Array.from({
                        length: Math.max(0, excelData[0].length - row.length),
                      }).map((_, i) => (
                        <td key={`empty-${i}`}></td>
                      ))}

                      <td>
                        <div style={{ display: "flex", gap: "5px", marginBottom: "5px" }}>
                          <button
                            className="done-btn"
                            onClick={() => handleAction(rowIndex, "done")}
                          >
                            Done
                          </button>
                          <button
                            className="error-btn"
                            onClick={() => handleAction(rowIndex, "error")}
                          >
                            Error
                          </button>
                          <button
                            onClick={() => handleResetRow(rowIndex)}
                            className="reset-btn"
                          >
                            Reset
                          </button>
                        </div>
                        <button
                          onClick={() => handleCopySelected(row)}
                          style={{
                            width: "100%",
                            background: "#17a2b8",
                            color: "white",
                            border: "none",
                            padding: "6px 10px",
                            borderRadius: "4px",
                            cursor: "pointer",
                            fontWeight: "bold",
                            fontSize: "12px"
                          }}
                        >
                          Copy Selected
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </>
      )}

      {showModal && (
        <div
          style={{
            position: "fixed",
            top: 0,
            left: 0,
            right: 0,
            bottom: 0,
            backgroundColor: "rgba(0, 0, 0, 0.6)",
            display: "flex",
            justifyContent: "center",
            alignItems: "center",
            zIndex: 9999,
          }}
        >
          <div
            style={{
              backgroundColor: "white",
              padding: "25px",
              borderRadius: "8px",
              width: "450px",
              boxShadow: "0 4px 15px rgba(0,0,0,0.2)",
              textAlign: "left",
            }}
          >
            <h3 style={{ marginTop: 0, color: "#dc3545" }}>
              Error Type Select Karen
            </h3>
            <p style={{ fontSize: "14px", color: "#666" }}>
              Row #{activeErrorRowIndex + 1} ke liye error select ya type karen:
            </p>

            <label style={{ fontWeight: "bold", display: "block", marginBottom: "5px" }}>
              Dropdown Menu:
            </label>
            <select
              value={selectedDropdownError}
              onChange={(e) => {
                setSelectedDropdownError(e.target.value);
                if (e.target.value) setCustomErrorText("");
              }}
              style={{
                width: "100%",
                padding: "8px",
                marginBottom: "15px",
                borderRadius: "4px",
                border: "1px solid #ccc",
              }}
            >
              <option value="">-- Dropdown option select karen --</option>
              {ERROR_OPTIONS.map((opt, i) => (
                <option key={i} value={opt}>
                  {opt}
                </option>
              ))}
            </select>

            <label style={{ fontWeight: "bold", display: "block", marginBottom: "5px" }}>
              Ya Custom Error Name Type Karen:
            </label>
            <input
              type="text"
              placeholder="Yahan apna custom error likhen..."
              value={customErrorText}
              onChange={(e) => {
                setCustomErrorText(e.target.value);
                if (e.target.value) setSelectedDropdownError("");
              }}
              style={{
                width: "95%",
                padding: "8px",
                marginBottom: "20px",
                borderRadius: "4px",
                border: "1px solid #ccc",
              }}
            />

            <div style={{ display: "flex", justifyContent: "flex-end", gap: "10px" }}>
              <button
                onClick={() => {
                  setShowModal(false);
                  setActiveErrorRowIndex(null);
                }}
                style={{
                  padding: "8px 15px",
                  backgroundColor: "#6c757d",
                  color: "white",
                  border: "none",
                  borderRadius: "4px",
                  cursor: "pointer",
                }}
              >
                Cancel
              </button>
              <button
                onClick={handleModalSubmit}
                style={{
                  padding: "8px 15px",
                  backgroundColor: "#007bff",
                  color: "white",
                  border: "none",
                  borderRadius: "4px",
                  cursor: "pointer",
                  fontWeight: "bold",
                }}
              >
                Submit Error
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}