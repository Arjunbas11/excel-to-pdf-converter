import { useState } from "react";
import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";

function App() {
  const [fileName, setFileName] = useState("");
  const [header, setHeader] = useState("My Report");
  const [tableData, setTableData] = useState([]);

  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    setFileName(file.name);

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target.result;
      const wb = XLSX.read(bstr, { type: "binary" });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
      setTableData(data);
    };
    reader.readAsBinaryString(file);
  };

  // Group data by Location
  const groupByLocation = () => {
    if (tableData.length <= 1) return {};

    const headers = tableData[0];
    const locationIndex = headers.findIndex(
      (h) => h && h.toLowerCase() === "location"
    );
    if (locationIndex === -1) return {};

    const groups = {};
    for (let i = 1; i < tableData.length; i++) {
      const row = tableData[i];
      if (!row || row.every((c) => !c)) continue;

      const loc = row[locationIndex] || "Unknown";
      if (!groups[loc]) groups[loc] = [];

      const normalizedRow = [];
      for (let j = 0; j < headers.length; j++) {
        normalizedRow[j] = row[j] !== undefined ? row[j] : "";
      }

      groups[loc].push(normalizedRow);
    }

    return { headers, groups };
  };

  // Generate PDF with Excel-style design
  const handleGeneratePDF = () => {
    if (!tableData.length) return;

    const { headers, groups } = groupByLocation();
    if (!headers) return;

    const doc = new jsPDF({
      orientation: "landscape",
      unit: "pt",
      format: "a4",
    });

    const rowsPerPage = 40;
    const pageWidth = doc.internal.pageSize.getWidth();

    Object.entries(groups).forEach(([loc, rows], idx) => {
      let startIndex = 0;

      while (startIndex < rows.length) {
        if (idx !== 0 || startIndex !== 0) doc.addPage();

        // Header Title with background
        doc.setFillColor(52, 152, 219); // Blue header background
        doc.rect(0, 0, pageWidth, 40, "F"); // Rectangle bar
        doc.setTextColor(255, 255, 255);
        doc.setFontSize(16);
        const title = `${header} - ${loc}`;
        doc.text(title, pageWidth / 2, 25, { align: "center" });

        // Reset color to black for table
        doc.setTextColor(0, 0, 0);

        // Excel-style table
        autoTable(doc, {
          head: [headers],
          body: rows.slice(startIndex, startIndex + rowsPerPage),
          startY: 60,
          styles: {
            fontSize: 9,
            cellPadding: 4,
            textColor: [0, 0, 0],
            lineColor: [0, 0, 0], // border black
            lineWidth: 0.8, // bold border
          },
          headStyles: {
            fillColor: [220, 230, 241], // Excel light blue
            textColor: [0, 0, 0],
            fontStyle: "bold",
            halign: "center",
            lineWidth: 0.8,
            lineColor: [0, 0, 0],
          },
          bodyStyles: {
            fillColor: [255, 255, 255],
            textColor: [0, 0, 0],
            fontStyle: "normal",
            lineWidth: 0.8,
            lineColor: [0, 0, 0],
          },
          alternateRowStyles: {
            fillColor: [245, 245, 245], // alternate row grey
          },
          theme: "grid", // grid = full table border
        });

        startIndex += rowsPerPage;
      }
    });

    doc.save("report.pdf");
  };

  const grouped = groupByLocation();

  return (
    <div style={{ padding: "20px", textAlign: "center" }}>
      <h1>Excel to PDF Converter</h1>

      {/* File Upload + Button */}
      <div style={{ margin: "20px 0" }}>
        <input
          type="file"
          accept=".xlsx, .xls"
          onChange={handleFileUpload}
          style={{ margin: "10px auto", display: "block" }}
        />
        {fileName && <p>📂 File Selected: {fileName}</p>}

        <input
          type="text"
          placeholder="Enter header title"
          value={header}
          onChange={(e) => setHeader(e.target.value)}
          style={{
            display: "block",
            margin: "10px auto",
            padding: "5px",
            width: "250px",
          }}
        />

        <button
          onClick={handleGeneratePDF}
          style={{
            marginTop: "10px",
            padding: "10px 20px",
            fontWeight: "bold",
            cursor: "pointer",
          }}
        >
          Generate PDF
        </button>
      </div>

      {/* Preview */}
      {grouped.headers && (
        <div id="pdf-content" style={{ marginTop: "20px" }}>
          {Object.entries(grouped.groups).map(([loc, rows], idx) => (
            <div
              key={idx}
              className="page"
              style={{
                textAlign: "center",
                marginBottom: "50px",
              }}
            >
              <h2 style={{ fontWeight: "bold" }}>
                {header} - {loc}
              </h2>
              <div style={{ overflowX: "auto" }}>
                <table
                  border="1"
                  style={{
                    width: "100%",
                    borderCollapse: "collapse",
                    tableLayout: "fixed",
                    background: "white",
                    color: "black",
                  }}
                >
                  <thead>
                    <tr>
                      {grouped.headers.map((h, j) => (
                        <th
                          key={j}
                          style={{
                            padding: "5px",
                            background: "#dce6f1",
                            fontWeight: "bold",
                            border: "2px solid black",
                            textAlign: "center",
                          }}
                        >
                          {h}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {rows.map((row, i) => (
                      <tr key={i}>
                        {grouped.headers.map((_, j) => (
                          <td
                            key={j}
                            style={{
                              padding: "5px",
                              border: "2px solid black",
                              textAlign: "left",
                            }}
                          >
                            {row[j]}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          ))}
        </div>
      )}

      <style>
        {`
          .page {
            page-break-after: always;
          }
        `}
      </style>
    </div>
  );
}

export default App;
