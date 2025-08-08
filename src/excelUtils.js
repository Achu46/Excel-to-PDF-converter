import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";

// Middleware for fetch values from Excel Sheet
const getValue = (obj, keyName) => {
    const keys = Object.keys(obj);
    const normalizedKeyName = keyName.trim().toUpperCase();

    const matchedKey = keys.find(k => k.trim().toUpperCase() === normalizedKeyName);

    if (!matchedKey) {
        console.warn(`Key "${keyName}" not found!`);
        return "";
    }

    const value = obj[matchedKey];
    if (value === undefined || value === null || value === "") return "0";  // treat empty as zero
    return String(value);
};

// To read the Excel Sheet
export function handleExcelUpload(file) {
    const reader = new FileReader();
    reader.onload = (e) => {

        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: "array" });

        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];

        const rows = XLSX.utils.sheet_to_json(worksheet, {
            header: 1,
            blankrows: false,
            defval: "",
        });

        console.log(" ALL RAW ROWS:", rows);

        const headerRowIndex = rows.findIndex(row =>
            row.some(cell =>
                typeof cell === "string" &&
                cell.toUpperCase().includes("EMPLOYEE NAME")
            )
        );

        if (headerRowIndex === -1) {
            alert("❌ Header row not found!");
            return;
        }

        const headers = rows[headerRowIndex].map((h, i) =>
            typeof h === "string" ? h.trim() : `UNKNOWN_${i}`
        );
        console.log("🧩 HEADERS:", headers);

        const dataRows = rows.slice(headerRowIndex + 1);

        const jsonObjects = dataRows.map((row, idx) => {
            const obj = {};
            headers.forEach((header, i) => {
                const key = header.trim().toUpperCase();
                obj[key] = row[i] !== undefined ? String(row[i]) : "";
            });
            obj["__INDEX__"] = idx + 1;
            return obj;
        });

        console.log("📄 FINAL JSON OBJECTS:", jsonObjects);
        localStorage.setItem("excelData", JSON.stringify(jsonObjects));
        alert(`✅ ${jsonObjects.length} records stored in localStorage`);
    };

    reader.readAsArrayBuffer(file);
}

// Convert the Excel Sheet into PDF
export async function generateWordDocFromLocalStorage() {
    const storedData = localStorage.getItem("excelData");
    if (!storedData) return alert("No Excel data in localStorage");

    const jsonData = JSON.parse(storedData);
    if (!Array.isArray(jsonData) || jsonData.length === 0) return alert("No valid data");

    jsonData.forEach((emp) => {
        const doc = new jsPDF();

        const employeeName = getValue(emp, "EMPLOYEE NAME") || `Employee_${emp["__INDEX__"]}`;
        const department = getValue(emp, "DEPARTMENT");
        const payPeriodSerial = getValue(emp, "Pay Period");

        // Convert Excel serial date to JavaScript Date
        const excelTimeLine = new Date(1899, 11, 30); 
        const payPeriodDate = new Date(excelTimeLine.getTime() + payPeriodSerial * 86400000);// formula to convert into date using time

        // Format the date
        const options = { year: 'numeric', month: 'short' };
        const month = payPeriodDate.toLocaleDateString('en-US', options);

        console.log(month); 

        const designation = getValue(emp, "DESIGNATION");

        // Earning Section Data
        const earnings = [
            ["Basicpay", getValue(emp, "BASIC PAY")],
            ["HRA", getValue(emp, "HRA")],
            ["DA", getValue(emp, "D.A.")],
            ["Grade Pay", getValue(emp, "GRADE PAY")],
            ["Other Allow", getValue(emp, "OTHER ALLOW")],
        ];

        // Deduction Section Data
        const deductions = [
            ["Deductions/Lop", getValue(emp, "LEAVE ON LOSS OF PAY")],
            ["Professional Tax", getValue(emp, "PROFESSIONAL TAX")],
            ["TDS", getValue(emp, "T.D.S.")],
            ["Others", getValue(emp, "OTHERS")],
        ];

        // Import the Annapoorna College LOGO
        const logoIMG = new Image();
        logoIMG.src = "AnnapoornaLOGO.jpg"

        // Header
        doc.addImage(logoIMG, "JPG", 45, 15, 15, 15); // Logo at top-left
        const pageWidth = doc.internal.pageSize.getWidth();

        doc.setFontSize(16);
        doc.text("Annapoorana Engineering College", pageWidth / 2, 25, { align: "center" });

        doc.setFontSize(10);
        doc.text("Autonomous", pageWidth / 2, 32, { align: "center" });

        doc.text("Sankari Main Road, Periya Seeragapadi, Tamil Nadu – 636308.", pageWidth / 2, 40, { align: "center" });

        doc.setFontSize(12);
        doc.text("Pay Slip", pageWidth / 2, 45, { align: "center" });

        // Employee info rows with proper vertical spacing
        const infoRow1Y = 53;
        const infoRow2Y = 60;

        doc.setFontSize(10);

        // First Row
        doc.text(`Employee Name : ${employeeName}`, 15, infoRow1Y);
        doc.text(`Employee Designation : ${designation}`, 105, infoRow1Y);

        // Second Row
        doc.text(`Department : ${department}`, 15, infoRow2Y);
        doc.text(`Pay Period : ${month}`, 105, infoRow2Y);

        // Combined table data
        const maxLength = Math.max(earnings.length, deductions.length);
        const combinedTable = [];

        for (let i = 0; i < maxLength; i++) {
            const earn = earnings[i] || ["", "0"];
            const deduct = deductions[i] || ["", "0"];
            combinedTable.push([earn[0], earn[1], deduct[0], deduct[1]]);
        }

        combinedTable.push([
            "Total Earnings",
            getValue(emp, "TOTAL"),
            "Total Deductions",
            getValue(emp, "TOTAL DEDUCTIONS"),
        ]);

        combinedTable.push([
            { content: "Net Pay", colSpan: 3, styles: { halign: "right" } },
            getValue(emp, "NET AMOUNT"),
        ]);

        // Draw the table starting just below employee info
        autoTable(doc, {
            head: [["Earnings", "Amount (Rs.)", "Deductions", "Amount (Rs.)"]],
            body: combinedTable,
            startY: infoRow2Y + 10,
            theme: "grid",
        });

        doc.setFontSize(9);
        doc.text(
            "This is a system generated payslip hence signature is not required",
            pageWidth / 2,
            doc.lastAutoTable.finalY + 10,
            { align: "center" }
        );
        doc.save(`${employeeName}.pdf`);
    });

    alert("All payslips downloaded as PDFs.");
}
