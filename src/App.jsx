import React, { useState } from "react";
import "./App.css";

import ExcelViewer from "./components/excel_components/Excel";
import ExcelMaintain from "./components/excel_maintain/Excel_maintain";
import Excel_Data from "./components/excel_allData/Excel_Data";
import Excel_maker from "./components/excel_mker/excel_maker";
import Excel_reverse from "./components/excel_ReverData/excel_reverse";

const App = () => {
  const [page, setPage] = useState("");

  const renderPage = () => {
    switch (page) {
      case "viewer":
        return <ExcelViewer />;

      case "data":
        return <Excel_Data />;

      case "maker":
        return <Excel_maker />;

      case "reverse":
        return <Excel_reverse />;

      case "maintain":
        return <ExcelMaintain />;

      default:
        return (
          <div className="card-container">

            <div className="menu-card" onClick={() => setPage("viewer")}>
              <h2>📄 Excel Viewer</h2>
              <p>View Excel Data</p>
            </div>

            <div className="menu-card" onClick={() => setPage("data")}>
              <h2>📊 Excel Data</h2>
              <p>Manage Excel Records</p>
            </div>

            <div className="menu-card" onClick={() => setPage("maker")}>
              <h2>📁 Excel Maker</h2>
              <p>Create Excel File</p>
            </div>

            <div className="menu-card" onClick={() => setPage("reverse")}>
              <h2>🔄 Reverse Coordinates</h2>
              <p>Reverse Lat/Lng</p>
            </div>

            <div className="menu-card" onClick={() => setPage("maintain")}>
              <h2>🛠 Excel Maintain</h2>
              <p>Maintain Excel Files</p>
            </div>

          </div>
        );
    }
  };

  return (
    <>
      {page !== "" && (
        <button
          style={{ margin: "20px" }}
          onClick={() => setPage("")}
        >
          ← Back to Dashboard
        </button>
      )}

      {renderPage()}
    </>
  );
};

export default App;