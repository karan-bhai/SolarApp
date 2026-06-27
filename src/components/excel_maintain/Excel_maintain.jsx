import React, { useState, useEffect } from "react";
import "./Excel_maintain.css";

const ExcelMaintain = () => {
  const [text, setText] = useState("");
  const [search, setSearch] = useState("");

  // Initialize state directly from localStorage so it doesn't vanish on refresh
  const [cards, setCards] = useState(() => {
    const saved = localStorage.getItem("maintainData");
    return saved ? JSON.parse(saved) : [];
  });

  // Save data whenever 'cards' changes
  useEffect(() => {
    localStorage.setItem("maintainData", JSON.stringify(cards));
  }, [cards]);

  // Add new card
  const handleAddData = () => {
    const newData = text
      .split("\n")
      .map((item) => item.trim())
      .filter((item) => item !== "");

    if (newData.length === 0) return;

    const today = new Date();

    const title = `${today.toLocaleString("en-US", {
      month: "long",
    })}-${today.getDate()}-${today.getFullYear()} Data : ${newData.length}`;

    const newCard = {
      id: Date.now(),
      title,
      data: newData,
    };

    setCards((prev) => [newCard, ...prev]);
    setText("");
  };

  // Delete All
  const deleteAll = () => {
    if (window.confirm("Delete all records?")) {
      setCards([]);
      localStorage.removeItem("maintainData");
    }
  };

  // Copy all pure data items to clipboard (no titles)
  const copyToClipboard = () => {
    const pureDataText = cards.flatMap((card) => card.data).join("\n");
    if (!pureDataText) {
      alert("No data available to copy!");
      return;
    }
    navigator.clipboard.writeText(pureDataText)
      .then(() => alert("All data copied to clipboard!"))
      .catch((err) => console.error("Failed to copy data: ", err));
  };

  // Download all pure data items as a .txt file (no titles)
  const downloadAsTxtFile = () => {
    const pureDataText = cards.flatMap((card) => card.data).join("\n");
    if (!pureDataText) {
      alert("No data available to download!");
      return;
    }
    
    const element = document.createElement("a");
    const file = new Blob([pureDataText], { type: "text/plain" });
    element.href = URL.createObjectURL(file);
    element.download = "excel_maintain_data.txt";
    document.body.appendChild(element);
    element.click();
    document.body.removeChild(element);
  };

  // Statistics
  const allData = cards.flatMap((card) => card.data);
  const uniqueData = [...new Set(allData)];
  const repeatedData = allData.length - uniqueData.length;

  return (
    <div className="maintain-container">
      <h2 className="page-title">Excel Maintain</h2>

      <textarea
        className="input-box"
        placeholder="Paste your data here..."
        value={text}
        onChange={(e) => setText(e.target.value)}
      />

      <div className="top-buttons">
        <button className="add-btn" onClick={handleAddData}>
          Add Data
        </button>

        <button className="copy-btn" onClick={copyToClipboard}>
          Copy All
        </button>

        <button className="download-btn" onClick={downloadAsTxtFile}>
          Download TXT
        </button>

        <button className="delete-btn" onClick={deleteAll}>
          Delete All
        </button>
      </div>

      <input
        className="search-box"
        placeholder="Search data..."
        value={search}
        onChange={(e) => setSearch(e.target.value)}
      />

      <div className="summary-card">
        <span>Total Records : {allData.length}</span>
        <span>Unique : {uniqueData.length}</span>
        <span>Repeated : {repeatedData}</span>
      </div>

      {cards.length === 0 ? (
        <div className="data-card">
          <p className="empty-text">No data added.</p>
        </div>
      ) : (
        cards.map((card) => {
          const filtered = card.data.filter((item) =>
            item.toLowerCase().includes(search.toLowerCase())
          );

          if (filtered.length === 0 && search !== "") return null;

          return (
            <div className="data-card" key={card.id}>
              <div className="card-header">
                <span>{card.title}</span>
                <span>Total : {card.data.length}</span>
              </div>

              <div className="card-body">
                {filtered.map((item, index) => (
                  <div key={index} className="data-item">
                    {item}
                  </div>
                ))}
              </div>
            </div>
          );
        })
      )}
    </div>
  );
};

export default ExcelMaintain;