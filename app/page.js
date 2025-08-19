"use client";

import { useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";

export default function Home() {
  const [rawData, setRawData] = useState([]);
  const [parsedRows, setParsedRows] = useState([]);

  const parseDate = (val) => {
    if (!val) return null;
    let d = new Date(val);
    if (!isNaN(d)) return d;
    const m = val.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
    return null;
  };

  const detectTimeField = (row) => {
    const candidates = [
      "waktu",
      "timestamp",
      "time",
      "date",
      "datetime",
      "tgl",
      "tanggal",
    ];
    for (const k of Object.keys(row)) {
      if (candidates.includes(k.toLowerCase())) return k;
    }
    return null;
  };

  const handleCSV = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    Papa.parse(file, {
      header: true,
      skipEmptyLines: true,
      complete: (results) => {
        setRawData(results.data);
        setParsedRows(results.data);
      },
    });
  };

  const filterByDate = (d) => {
    if (!d) return setParsedRows(rawData);
    const rows = rawData.filter((r) => {
      const k = detectTimeField(r);
      if (!k) return false;
      const dt = parseDate(r[k]);
      if (!dt) return false;
      return dt.toDateString() === d.toDateString();
    });
    setParsedRows(rows);
  };

  const exportExcel = () => {
    const rows = parsedRows && parsedRows.length ? parsedRows : rawData;
    if (!rows || rows.length === 0) {
      alert("⚠️ Data kosong. Upload CSV terlebih dahulu.");
      return;
    }

    const cleanRows = rows.map((r) => {
      const obj = {};
      for (const k in r) {
        obj[k.trim().replace(/_/g, " ").toUpperCase()] = r[k];
      }
      return obj;
    });

    const ws = XLSX.utils.json_to_sheet(cleanRows, { origin: 0 });
    ws["!cols"] = Object.keys(cleanRows[0]).map((key) => ({
      wch:
        Math.max(
          key.length,
          ...cleanRows.map((r) => String(r[key] || "").length)
        ) + 2,
    }));
    const range = XLSX.utils.decode_range(ws["!ref"]);
    ws["!autofilter"] = { ref: XLSX.utils.encode_range(range) };
    ws["!freeze"] = { xSplit: 0, ySplit: 1 };

    Object.keys(cleanRows[0]).forEach((col, i) => {
      const cell = ws[XLSX.utils.encode_cell({ c: i, r: 0 })];
      if (cell)
        cell.s = {
          font: { bold: true },
          fill: { fgColor: { rgb: "FFD966" } },
          alignment: { horizontal: "center", vertical: "center" },
        };
    });

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Data");
    const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([wbout], { type: "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download =
      "Rekap_Ritel_" + new Date().toISOString().slice(0, 10) + ".xlsx";
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="p-6 max-w-6xl mx-auto font-sans bg-gray-50 min-h-screen">
      {/* Header */}
      <header className="flex justify-between items-center p-4 bg-green-600 text-white rounded-b-xl shadow-md">
        <h1 className="text-xl font-bold">
          📊 Dashboard Ritel — Export & Rekap
        </h1>
        <span className="text-sm opacity-80">Versi demo — buka CSV lokal</span>
      </header>

      {/* Input CSV */}
      <section className="mt-6 p-4 bg-white rounded-xl shadow-md">
        <strong>1) Data CSV</strong>
        <input
          type="file"
          accept=".csv"
          onChange={handleCSV}
          className="ml-4 border rounded px-2 py-1"
        />
        <div className="mt-3 flex gap-2 flex-wrap">
          <button
            onClick={() => setParsedRows(rawData)}
            className="bg-green-600 text-white px-3 py-1 rounded-full shadow hover:brightness-110"
          >
            Tampilkan Semua
          </button>
          <button
            onClick={exportExcel}
            className="bg-blue-600 text-white px-3 py-1 rounded-full shadow hover:brightness-110"
          >
            Export Excel
          </button>
          <input
            type="date"
            onChange={(e) => filterByDate(new Date(e.target.value))}
            className="border rounded px-2 py-1"
          />
        </div>
      </section>

      {/* Tabel Data */}
      <section className="mt-6 p-4 bg-white rounded-xl shadow-md">
        <strong>2) Tabel Data</strong>
        <div className="overflow-auto max-h-[420px] mt-3">
          <table className="w-full border-collapse text-sm">
            <thead className="bg-green-200 sticky top-0">
              {parsedRows.length > 0 && (
                <tr>
                  {Object.keys(parsedRows[0]).map((c, i) => (
                    <th
                      key={i}
                      className="px-3 py-2 text-left text-green-900 font-semibold"
                    >
                      {c}
                    </th>
                  ))}
                </tr>
              )}
            </thead>
            <tbody>
              {parsedRows.map((r, i) => (
                <tr key={i} className={i % 2 === 0 ? "bg-green-50" : ""}>
                  {Object.values(r).map((val, j) => (
                    <td key={j} className="px-3 py-2">
                      {val}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
          {parsedRows.length === 0 && (
            <p className="text-center text-gray-400 py-6">
              ⚠️ Belum ada data CSV dimuat
            </p>
          )}
        </div>
      </section>
    </div>
  );
}
