import React, { useState } from "react";
import "./Excel_reverse.css";

function Excel_reverse() {
  const [inputText, setInputText] = useState("");
  const [outputText, setOutputText] = useState("");

  const reverseCoordinates = () => {
    const lines = inputText
      .trim()
      .split("\n")
      .filter((line) => line.trim() !== "");

    const reversed = lines.map((line) => {
      const parts = line.split(",");

      if (parts.length !== 2) return line;

      const lat = parts[0].trim();
      const lng = parts[1].trim();

      return `${lng},${lat}`;
    });

    setOutputText(reversed.join("\n"));
  };

  const copyOutput = async () => {
    if (!outputText) return;

    await navigator.clipboard.writeText(outputText);

    alert("Copied Successfully!");
  };

  const clearAll = () => {
    setInputText("");
    setOutputText("");
  };

  const totalLines =
    inputText.trim() === ""
      ? 0
      : inputText
          .trim()
          .split("\n")
          .filter((line) => line.trim() !== "").length;

  return (
    <div className="reverseContainer">

      <h1>Reverse Latitude & Longitude</h1>

      <div className="stats">
        Total Coordinates : <b>{totalLines}</b>
      </div>

      <div className="textAreaContainer">

        <div className="box">

          <h3>Input Coordinates</h3>

          <textarea
            placeholder="Paste coordinates here..."
            value={inputText}
            rows={20}

            onChange={(e) => setInputText(e.target.value)}
          />

        </div>

        <div className="box">

          <h3>Output</h3>

          <textarea
           rows={20}
            value={outputText}
            readOnly
          />

        </div>

      </div>

      <div className="buttonContainer">

        <button
          className="reverseBtn"
          onClick={reverseCoordinates}
        >
          Reverse Coordinates
        </button>

        <button
          className="copyBtn"
          onClick={copyOutput}
        >
          Copy Output
        </button>

        <button
          className="clearBtn"
          onClick={clearAll}
        >
          Clear
        </button>

      </div>

    </div>
  );
}

export default Excel_reverse;