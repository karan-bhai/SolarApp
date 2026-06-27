import React, { useEffect, useState } from "react";
import * as XLSX from "xlsx";
import './Excel_Data.css'

const DB_NAME = "ExcelCardsDB";
const STORE_NAME = "cards";

const Excel_Data = () => {
  const [title, setTitle] = useState("");
  const [data, setData] = useState("");
  const [cards, setCards] = useState([]);

  // Open IndexedDB
  const openDB = () => {
    return new Promise((resolve, reject) => {
      const request = indexedDB.open(DB_NAME, 1);

      request.onupgradeneeded = (event) => {
        const db = event.target.result;

        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME, {
            keyPath: "id",
            autoIncrement: true,
          });
        }
      };

      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
  };

  // Load Cards
  const loadCards = async () => {
    const db = await openDB();

    const tx = db.transaction(STORE_NAME, "readonly");
    const store = tx.objectStore(STORE_NAME);

    const request = store.getAll();

    request.onsuccess = () => {
      setCards(request.result.reverse());
    };
  };

useEffect(() => {
  loadCards();

  cleanupDeletedCards();

  const interval = setInterval(() => {
    cleanupDeletedCards();
  },60000);

  return () => clearInterval(interval);
}, []);




  // Add Card
  const handleAdd = async () => {
    if (!title.trim() || !data.trim()) {
      alert("Title and Data required");
      return;
    }

    const db = await openDB();

    const tx = db.transaction(STORE_NAME, "readwrite");
    const store = tx.objectStore(STORE_NAME);

    store.add({
  title,
  data,
  createdAt: new Date().toLocaleString(),
  pendingDelete: false,
  deleteAt: null,
});

    tx.oncomplete = () => {
      setTitle("");
      setData("");
      loadCards();
    };
  };

  // Copy Data
  const copyData = (text) => {
    navigator.clipboard.writeText(text);
    alert("Copied");
  };


//   Clear all cards:
const clearAllCards = async () => {
  const ok = window.confirm(
    "Are you sure you want to clear all cards?"
  );

  if (!ok) return;

  const db = await openDB();

  const tx = db.transaction(STORE_NAME, "readwrite");

  tx.objectStore(STORE_NAME).clear();

  tx.oncomplete = () => {
    setCards([]);
  };
};

const scheduleDelete = async (id) => {
  const db = await openDB();

  const tx = db.transaction(STORE_NAME, "readwrite");
  const store = tx.objectStore(STORE_NAME);

  const request = store.get(id);

  request.onsuccess = () => {
    const card = request.result;

    card.pendingDelete = true;
    card.deleteAt =
      Date.now() + 3 * 60 * 60 * 1000;

    store.put(card);
    loadCards();
  };
};

const undoDelete = async (id) => {
  const db = await openDB();

  const tx = db.transaction(STORE_NAME, "readwrite");
  const store = tx.objectStore(STORE_NAME);

  const request = store.get(id);

  request.onsuccess = () => {
    const card = request.result;

    card.pendingDelete = false;
    delete card.deleteAt;

    store.put(card);
    loadCards();
  };
};


  // Download Excel
  const downloadExcel = (card) => {
    const rows = card.data
      .split("\n")
      .filter((row) => row.trim())
      .map((item) => ({
        "Service Number": item.trim(),
      }));

    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(wb, ws, "Data");

    XLSX.writeFile(
      wb,
      `${card.title.replace(/\s+/g, "_")}.xlsx`
    );
  };


const cleanupDeletedCards = async () => {
  const db = await openDB();

  const tx = db.transaction(STORE_NAME, "readwrite");
  const store = tx.objectStore(STORE_NAME);

  const request = store.getAll();

  request.onsuccess = () => {
    request.result.forEach((card) => {
      if (
        card.pendingDelete &&
        Date.now() > card.deleteAt
      ) {
        store.delete(card.id);
      }
    });

    loadCards();
  };
};


const totalDataCount = cards.reduce((total, card) => {
  return (
    total +
    card.data
      .split("\n")
      .filter(item => item.trim())
      .length
  );
}, 0);


  return (
  <div className="container">

  <div className="form-card">
    <h2>Create New Card</h2>

<div className="stats-bar">
  <h3>Total Cards : {cards.length}</h3>

  <h3>Total Data : {totalDataCount}</h3>
</div>


{/* title section */}

   <input
  className="input"
  type="text"
  placeholder="Enter Card Title"
  value={title}
  onChange={(e) => setTitle(e.target.value)}
/>

{/* text area section */}
   <textarea
  className="textarea"
  rows="5"
  cols="50"
  placeholder="Paste data here..."
  value={data}
  onChange={(e) => setData(e.target.value)}
/>

    <div style={{ display: "flex", gap: "10px" }}>
  <button
    className="btn btn-add"
    onClick={handleAdd}
  >
    Add Card
  </button>

  <button
    className="btn btn-clear"
    onClick={clearAllCards}
  >
    Clear All
  </button>
</div>



  </div>

  <div className="cards-grid">
    {cards.map((card) => (
      <div className="card" key={card.id}>

        <div className="card-title">
          {card.title}
        </div>

        <div className="card-date">
          {card.createdAt}
        </div>


<div className="card-count">
  Total Data : {
    card.data
      .split("\n")
      .filter(item => item.trim())
      .length
  }
</div>

        <div className="card-data">
          {card.data}
        </div>

      <div className="card-buttons">
  <button
    className="btn btn-copy"
    onClick={() => copyData(card.data)}
  >
    Copy
  </button>

  <button
    className="btn btn-excel"
    onClick={() => downloadExcel(card)}
  >
    Excel
  </button>

  {!card.pendingDelete ? (
    <button
      className="btn btn-delete"
      onClick={() => scheduleDelete(card.id)}
    >
      Delete
    </button>
  ) : (
    <button
      className="btn btn-undo"
      onClick={() => undoDelete(card.id)}
    >
      Undo
    </button>
  )}
</div>

      </div>
    ))}
  </div>

</div>
  );
};

export default Excel_Data;