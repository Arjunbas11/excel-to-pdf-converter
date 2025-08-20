import { useState } from "react";
import * as XLSX from "xlsx";
import html2pdf from "html2pdf.js";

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
      // defval: "" ले missing cells पनि खाली string बनाइदिन्छ
      setTableData(data);
    };
    reader.readAsBinaryString(file);
  };

  const handleGeneratePDF = () => {
    if (!tableData.length) return; // blank हुँदा PDF नगर्नु
    const element = document.getElementById("pdf-content");
    const opt = {
      margin: 0.5,
      filename: "report.pdf",
      image: { type: "jpeg", quality: 0.98 },
      html2canvas: { scale: 2 },
      jsPDF: { unit: "in", format: "legal", orientation: "landscape" },
    };
    html2pdf().set(opt).from(element).save();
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
      if (!row || row.every((c) => !c)) continue; // skip fully blank row

      const loc = row[locationIndex] || "Unknown";
      if (!groups[loc]) groups[loc] = [];

      // Normalize row length = headers.length
      const normalizedRow = [];
      for (let j = 0; j < headers.length; j++) {
        normalizedRow[j] = row[j] !== undefined ? row[j] : "";
      }

      groups[loc].push(normalizedRow);
    }

    return { headers, groups };
  };

  const grouped = groupByLocation();

  return (
    <div style={{ padding: "20px", textAlign: "center" }}>
      <h1>Excel to PDF Converter</h1>

      {/* File Upload + Button Centered */}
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

      {/* Show grouped tables only if data */}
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
                  }}
                >
                  <thead>
                    <tr>
                      {grouped.headers.map((h, j) => (
                        <th
                          key={j}
                          style={{
                            padding: "5px",
                            background: "#eee",
                            wordWrap: "break-word",
                            textAlign: "left",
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
                              wordWrap: "break-word",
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
