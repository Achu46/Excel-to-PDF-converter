import React, { useState } from "react";
import { handleExcelUpload, generateWordDocFromLocalStorage } from "./excelUtils";
import "./ExcelToWord.css";

export default function ExcelToWord() {
    const [file, setFile] = useState(null);

    const onUpload = () => {
        if (!file) return alert("Select an Excel file first");
        handleExcelUpload(file);
    };

    return (
        <div className="container">
            <h3>Excel to Word Exporter</h3>
            <input
                type="file"
                accept=".xlsx, .xls"
                onChange={(e) => setFile(e.target.files[0])}
            />
            <br /><br />
            <button onClick={onUpload}>Upload & Save to localStorage</button>
            <button onClick={generateWordDocFromLocalStorage}>Download Word</button>
        </div>
    );
}
