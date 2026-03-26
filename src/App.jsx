import { useState, useRef } from "react";

import * as XLSX from "xlsx";

/* ═══════ HELPERS ═══════ */

function pad2(n) { return String(n).padStart(2, "0"); }

function makeTS() { var d = new Date(); return String(d.getFullYear()) + pad2(d.getMonth() + 1) + pad2(d.getDate()) + pad2(d.getHours()) + pad2(d.getMinutes()); }

function safe(v) { if (v === null || v === undefined) return ""; return String(v).trim(); }

function excelDateToObj(v) {

  if (v instanceof Date) return v;

  if (typeof v === "number" && v > 10000 && v < 200000) {

    return new Date((v - 25569) * 86400000);

  }

  if (typeof v === "string") {

    var d = new Date(v);

    if (!isNaN(d.getTime())) return d;

  }

  return null;

}

function dateToDDMMYYYY(d) {

  if (!d) return "";

  return pad2(d.getDate()) + pad2(d.getMonth() + 1) + d.getFullYear();

}

function dateToDisplay(d) {

  if (!d) return "";

  var months = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"];

  return pad2(d.getDate()) + " " + months[d.getMonth()] + " " + d.getFullYear();

}

function fmtAmt(v, mult) {

  if (v === null || v === undefined || v === "") return "0";

  var n = Number(v);

  if (isNaN(n)) return "0";

  n = n * mult;

  if (Math.abs(n) < 0.005) return "0";

  if (n === Math.floor(n)) return String(Math.floor(n));

  return String(Math.round(n * 100) / 100);

}

var HDR = "Action;Account code;Flow Code;Budget Code;Flow Status;Transaction date;Value Date;Accounting Date;Flow Currency;Flow Amount;Description;Reference;User Zone 1;User Zone 2;User Zone 3;User Zone 4;User Zone 5";

var C = { navy: "#0B1F3A", accent: "#1B6EF3", accentBg: "#EBF2FE", border: "#D8DDE6", borderLight: "#E8ECF1", bg: "#F4F6F9", white: "#FFFFFF", text: "#1A2233", textMid: "#4A5568", textLight: "#8896A6", success: "#0F7B3F", successBg: "#ECFDF3", error: "#C53030", errorBg: "#FFF5F5", opColor: "#0D9488", hcColor: "#7C3AED" };

/* ═══════ MAIN APP ═══════ */

export default function App() {

  var _data = useState(null), data = _data[0], setData = _data[1];

  var _csvLines = useState([]), csvLines = _csvLines[0], setCsvLines = _csvLines[1];

  var _msg = useState(null), msg = _msg[0], setMsg = _msg[1];

  var _fileName = useState(""), fileName = _fileName[0], setFileName = _fileName[1];

  var _fileType = useState(""), fileType = _fileType[0], setFileType = _fileType[1];

  var _ok = useState(false), ok = _ok[0], setOk = _ok[1];

  var _dragging = useState(false), dragging = _dragging[0], setDragging = _dragging[1];

  var _view = useState("summary"), view = _view[0], setView = _view[1];

  var _filter = useState(""), filter = _filter[0], setFilter = _filter[1];

  var fileRef = useRef(null);

  /* ═══════ ETL ═══════ */

  function processFile(file) {

    if (!file) return;

    setMsg(null); setFileName(file.name); setOk(false); setCsvLines([]);

    var reader = new FileReader();

    reader.onload = function (e) {

      try {

        var raw = new Uint8Array(e.target.result);

        var wb = XLSX.read(raw, { type: "array", cellDates: true });

        var sheetName = wb.SheetNames[0];

        var ws = wb.Sheets[sheetName];

        var rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: true });

        var detected = detectFormat(rows, sheetName);

        if (!detected) {

          setMsg({ type: "error", text: "No se pudo detectar el formato del archivo. Se esperaba un archivo Operating (mensual) o Holdco (trimestral)." });

          return;

        }

        setFileType(detected.type);

        var lines = generateCSVLines(rows, detected);

        setCsvLines(lines);

        var uniqueBudgets = {};

        var uniqueAccounts = {};

        lines.forEach(function (l) {

          uniqueBudgets[l.budget] = true;

          uniqueAccounts[l.acct] = true;

        });

        setData({

          sheet: sheetName,

          type: detected.type,

          label: detected.label,

          periods: detected.dates.length,

          budgetCodes: Object.keys(uniqueBudgets).length,

          accountCodes: Object.keys(uniqueAccounts),

          totalLines: lines.length,

          multiplier: detected.mult,

          unit: detected.unit,

        });

        setMsg({

          type: "success",

          text: "Archivo procesado: " + lines.length + " lineas CSV generadas desde " + Object.keys(uniqueBudgets).length + " Budget Codes x " + detected.dates.length + " periodos."

        });

        setView("summary");

      } catch (err) {

        setMsg({ type: "error", text: "Error al procesar: " + err.message });

      }

    };

    reader.readAsArrayBuffer(file);

  }

  function detectFormat(rows, sheetName) {

    // Check for EG format: Operating Monthly

    // Row 12 (index 11) has dates in cols H-S (index 7-18)

    // Row 14 (index 13) has "Account Codes" in col A and "Kyriba Budget Codes" in col B

    if (rows.length > 15) {

      var row12 = rows[11] || [];

      var row14 = rows[13] || [];

      var hasMonthEnd = false;

      var egDates = [];

      for (var c = 7; c < 20 && c < row12.length; c++) {

        var d = excelDateToObj(row12[c]);

        if (d) { egDates.push({ col: c, date: d }); hasMonthEnd = true; }

      }

      if (hasMonthEnd && egDates.length >= 6) {

        return {
          type: "operating", label: "Operating Cashflow (Mensual)", dates: egDates,

          acctCol: 0, budgetCol: 1, conceptCol: 2, dataStartRow: 15, dataEndRow: 89,

          mult: 1000, unit: "$'000", skipNoAcct: true
        };

      }

    }

    // Check for GG format: Holdco Quarterly

    // Row 11 (index 10) has dates in cols M+ (index 12+)

    // Row 26 (index 25) has headers "Budget Code" in col B

    if (rows.length > 30) {

      var row11 = rows[10] || [];

      var ggDates = [];

      for (var c2 = 12; c2 < row11.length; c2++) {

        var d2 = excelDateToObj(row11[c2]);

        if (d2) ggDates.push({ col: c2, date: d2 });

      }

      if (ggDates.length >= 4) {

        return {
          type: "holdco", label: "Holdco CashFlow (Trimestral)", dates: ggDates,

          acctCol: 2, budgetCol: 1, conceptCol: 5, dataStartRow: 27, dataEndRow: 66,

          mult: 1000000, unit: "USD MM", skipNoAcct: true
        };

      }

    }

    return null;

  }

  function generateCSVLines(rows, fmt) {

    var lines = [];

    for (var r = fmt.dataStartRow; r <= Math.min(fmt.dataEndRow, rows.length - 1); r++) {

      var row = rows[r] || [];

      var acct = safe(row[fmt.acctCol]);

      var budget = safe(row[fmt.budgetCol]);

      var concept = safe(row[fmt.conceptCol]);

      if (!budget) continue;

      if (fmt.skipNoAcct && !acct) continue;

      if (acct === "Account Code" || acct === "Company Code") continue;

      // Skip formula/subtotal rows

      if (budget.indexOf("(") >= 0 || budget.indexOf("TOTAL") === 0) continue;

      for (var di = 0; di < fmt.dates.length; di++) {

        var colIdx = fmt.dates[di].col;

        var dt = fmt.dates[di].date;

        var amt = row[colIdx];

        lines.push({

          acct: acct,

          budget: budget,

          desc: concept,

          date: dt,

          dateStr: dateToDDMMYYYY(dt),

          dateDisplay: dateToDisplay(dt),

          amount: fmtAmt(amt, fmt.mult),

          amountRaw: amt,

          csvLine: "C;" + acct + ";+ACH;" + budget + ";CF;" + dateToDDMMYYYY(dt) + ";;;USD;" + fmtAmt(amt, fmt.mult) + ";" + concept + ";;;;;;"

        });

      }

    }

    return lines;

  }

  /* ═══════ DOWNLOAD ═══════ */

  function handleDownload() {

    try {

      var content = HDR + "\n";

      var filtered = getFilteredLines();

      for (var i = 0; i < filtered.length; i++) {

        content += filtered[i].csvLine + "\n";

      }

      var windowsCSV = content.replace(/\n/g, "\r\n");

      var blob = new Blob([windowsCSV], { type: "text/plain;charset=windows-1252" });

      var url = window.URL.createObjectURL(blob);

      var a = document.createElement("a");

      a.href = url;

      a.setAttribute("download", "CASH." + makeTS() + ".CASHFLOW.txt");

      document.body.appendChild(a); a.click(); document.body.removeChild(a);

      window.URL.revokeObjectURL(url);

      setOk(true);

    } catch (err) { alert("Error: " + err.message); }

  }

  function getFilteredLines() {

    if (!filter) return csvLines;

    var q = filter.toLowerCase();

    return csvLines.filter(function (l) {

      return l.acct.toLowerCase().indexOf(q) >= 0 || l.budget.toLowerCase().indexOf(q) >= 0 || l.desc.toLowerCase().indexOf(q) >= 0;

    });

  }

  var filtered = getFilteredLines();

  var inpBase = { background: C.white, border: "1px solid " + C.border, color: C.text, padding: "6px 10px", borderRadius: 6, fontSize: 13, fontFamily: "'Source Sans 3',sans-serif", outline: "none" };

  var typeColor = fileType === "operating" ? C.opColor : C.hcColor;

  return (
    <div style={{ fontFamily: "'Source Sans 3',sans-serif", background: C.bg, minHeight: "100vh", color: C.text }}>
      <link href="https://fonts.googleapis.com/css2?family=Source+Sans+3:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500&display=swap" rel="stylesheet" />


      {/* HEADER */}
      <header style={{ background: C.navy, padding: "0 24px", height: 54, display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{ width: 32, height: 32, borderRadius: 8, background: "linear-gradient(135deg,#1B6EF3,#38BDF8)", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700, fontSize: 14, color: "#fff" }}>K</div>
          <div>
            <div style={{ fontSize: 14, fontWeight: 700, color: "#fff" }}>Kyriba Cash Forecast Generator</div>
            <div style={{ fontSize: 10, color: "#8BACC7" }}>ETL: Operating (mensual) + Holdco (trimestral)</div>
          </div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>

          {data && (
            <div style={{ background: typeColor + "22", border: "1px solid " + typeColor + "44", borderRadius: 6, padding: "4px 10px", fontSize: 11, fontWeight: 600, color: typeColor }}>

              {data.type === "operating" ? "OPERATING" : "HOLDCO"} | {filtered.length} lineas
            </div>

          )}

          {csvLines.length > 0 && (
            <button onClick={handleDownload} style={{ background: "linear-gradient(135deg,#1B6EF3,#2E8BFF)", border: "none", color: "#fff", padding: "7px 18px", borderRadius: 7, cursor: "pointer", fontSize: 12.5, fontWeight: 700, fontFamily: "inherit", boxShadow: "0 2px 10px rgba(27,110,243,0.3)", display: "flex", alignItems: "center", gap: 5 }}>
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4" /><path d="M7 10l5 5 5-5" /><path d="M12 15V3" /></svg>

              Descargar CSV ({filtered.length} lineas)
            </button>

          )}
        </div>
      </header>

      <div style={{ maxWidth: 1200, margin: "0 auto", padding: "20px 24px" }}>

        {/* UPLOAD ZONE */}
        <div

          onDrop={function (e) { e.preventDefault(); setDragging(false); if (e.dataTransfer.files && e.dataTransfer.files[0]) processFile(e.dataTransfer.files[0]); }}

          onDragOver={function (e) { e.preventDefault(); setDragging(true); }}

          onDragLeave={function (e) { e.preventDefault(); setDragging(false); }}

          onClick={function () { fileRef.current.click(); }}

          style={{

            background: dragging ? C.accentBg : C.white,

            border: "2px dashed " + (dragging ? C.accent : data ? C.success : C.border),

            borderRadius: 12, padding: data ? "16px 20px" : "32px 20px",

            cursor: "pointer", transition: "all 0.2s", marginBottom: 16,

          }}>
          <input ref={fileRef} type="file" accept=".xlsx,.xls" onChange={function (e) { if (e.target.files && e.target.files[0]) processFile(e.target.files[0]); }} style={{ display: "none" }} />

          {data ? (
            <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
              <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke={C.success} strokeWidth="2.5"><path d="M22 11.08V12a10 10 0 11-5.93-9.14" /><path d="M22 4L12 14.01l-3-3" /></svg>
              <div style={{ flex: 1 }}>
                <div style={{ fontSize: 14, fontWeight: 700, color: C.success }}>{fileName}</div>
                <div style={{ fontSize: 12, color: C.textMid, marginTop: 2 }}>

                  {data.label} | Hoja: {data.sheet} | {data.periods} periodos | {data.budgetCodes} Budget Codes | Unidad: {data.unit}
                </div>
              </div>
              <div style={{ fontSize: 12, color: C.accent, fontWeight: 600, padding: "5px 12px", background: C.accentBg, borderRadius: 6 }}>Cambiar archivo</div>
            </div>

          ) : (
            <div style={{ textAlign: "center" }}>
              <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke={C.accent} strokeWidth="1.5" style={{ margin: "0 auto 10px" }}><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4" /><path d="M17 8l-5-5-5 5" /><path d="M12 3v12" /></svg>
              <div style={{ fontSize: 15, fontWeight: 700, color: C.navy }}>Subir archivo de Cash Forecast</div>
              <div style={{ fontSize: 12, color: C.textMid, marginTop: 4 }}>Acepta Operating Cashflow (mensual, $'000) o Holdco CashFlow (trimestral, USD MM)</div>
              <div style={{ fontSize: 11, color: C.textLight, marginTop: 6 }}>Arrastra el .xlsx aqui o haz clic para seleccionar</div>
            </div>

          )}
        </div>

        {/* MESSAGES */}

        {msg && msg.type === "error" && (<div style={{ background: C.errorBg, border: "1px solid #FEB2B2", borderRadius: 8, padding: "12px 16px", marginBottom: 14, fontSize: 13, color: "#9B2C2C" }}>{msg.text}</div>)}

        {msg && msg.type === "success" && (<div style={{ background: "#F0F7FF", border: "1px solid #BFDBFE", borderRadius: 8, padding: "12px 16px", marginBottom: 14, fontSize: 13, color: "#163A5F" }}>{msg.text}</div>)}

        {ok && (<div style={{ background: C.successBg, border: "1px solid #A7F3D0", borderRadius: 8, padding: "12px 16px", marginBottom: 14, fontSize: 13, fontWeight: 600, color: C.success }}>CSV descargado exitosamente: CASH.{makeTS()}.CASHFLOW.txt ({filtered.length} registros)</div>)}

        {data && (
          <div>

            {/* SUMMARY CARDS */}
            <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: 16 }}>

              {[

                [data.totalLines, "Lineas CSV", C.accent],

                [data.periods, "Periodos", typeColor],

                [data.budgetCodes, "Budget Codes", "#D97706"],

                [data.accountCodes.length, "Account Codes", "#7C3AED"],

              ].map(function (item, i) {

                return (
                  <div key={i} style={{ background: C.white, border: "1px solid " + C.border, borderRadius: 10, padding: "16px 18px", textAlign: "center" }}>
                    <div style={{ fontSize: 28, fontWeight: 700, color: item[2] }}>{item[0]}</div>
                    <div style={{ fontSize: 12, color: C.textMid, marginTop: 4 }}>{item[1]}</div>
                  </div>

                );

              })}
            </div>

            {/* Account Codes */}
            <div style={{ background: C.white, border: "1px solid " + C.border, borderRadius: 10, padding: "12px 16px", marginBottom: 16, display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap" }}>
              <span style={{ fontSize: 12, fontWeight: 600, color: C.textMid }}>Account Codes:</span>

              {data.accountCodes.map(function (a) {

                return (<span key={a} style={{ background: typeColor + "15", color: typeColor, padding: "3px 10px", borderRadius: 5, fontSize: 12, fontWeight: 600, fontFamily: "'IBM Plex Mono',monospace" }}>{a}</span>);

              })}
              <span style={{ fontSize: 11, color: C.textLight, marginLeft: 8 }}>Multiplicador: x{data.multiplier.toLocaleString()} ({data.unit})</span>
            </div>

            {/* TABS + FILTER */}
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
              <div style={{ display: "flex", gap: 0, borderBottom: "2px solid " + C.borderLight }}>

                {[["summary", "Tabla de Datos"], ["preview", "Vista Previa CSV"]].map(function (it) {

                  return (<button key={it[0]} onClick={function () { setView(it[0]); }} style={{ background: "none", border: "none", borderBottom: view === it[0] ? "2px solid " + typeColor : "2px solid transparent", color: view === it[0] ? typeColor : C.textMid, padding: "7px 18px", marginBottom: -2, cursor: "pointer", fontSize: 12.5, fontWeight: view === it[0] ? 700 : 500, fontFamily: "inherit" }}>{it[1]}</button>);

                })}
              </div>
              <input value={filter} onChange={function (e) { setFilter(e.target.value); }} placeholder="Filtrar por Account, Budget o Description..." style={Object.assign({}, inpBase, { width: 300 })} />
            </div>

            {view === "summary" && (
              <div style={{ background: C.white, borderRadius: 10, border: "1px solid " + C.border, overflow: "hidden" }}>
                <div style={{ overflowX: "auto", maxHeight: 500 }}>
                  <table style={{ width: "100%", borderCollapse: "collapse" }}>
                    <thead>
                      <tr style={{ background: "#F1F5F9", position: "sticky", top: 0, zIndex: 10 }}>

                        {["#", "Account Code", "Budget Code", "Description", "Fecha", "Monto (real)", "Moneda"].map(function (h, i) {

                          return (<th key={i} style={{ padding: "10px 8px", textAlign: i === 5 ? "right" : "left", fontSize: 10, fontWeight: 700, color: C.textLight, textTransform: "uppercase", letterSpacing: "0.4px", borderBottom: "1px solid " + C.border, whiteSpace: "nowrap", background: "#F1F5F9" }}>{h}</th>);

                        })}
                      </tr>
                    </thead>
                    <tbody>

                      {filtered.slice(0, 200).map(function (l, idx) {

                        var bg = idx % 2 === 0 ? C.white : "#F8FAFC";

                        var isZero = l.amount === "0";

                        return (
                          <tr key={idx} style={{ background: bg, borderBottom: "1px solid " + C.borderLight }} onMouseEnter={function (e) { e.currentTarget.style.background = "#F0F4FA"; }} onMouseLeave={function (e) { e.currentTarget.style.background = bg; }}>
                            <td style={{ padding: "6px 8px", fontSize: 11, color: C.textLight }}>{idx + 1}</td>
                            <td style={{ padding: "6px 8px", fontSize: 12, fontFamily: "'IBM Plex Mono',monospace", fontWeight: 600, color: typeColor }}>{l.acct}</td>
                            <td style={{ padding: "6px 8px", fontSize: 12, fontFamily: "'IBM Plex Mono',monospace", fontWeight: 600, color: C.navy }}>{l.budget}</td>
                            <td style={{ padding: "6px 8px", fontSize: 12, color: C.textMid, maxWidth: 250, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{l.desc}</td>
                            <td style={{ padding: "6px 8px", fontSize: 12, color: C.text }}>{l.dateDisplay}</td>
                            <td style={{ padding: "6px 8px", fontSize: 12, fontFamily: "'IBM Plex Mono',monospace", textAlign: "right", color: isZero ? C.textLight : Number(l.amount) < 0 ? C.error : C.success, fontWeight: isZero ? 400 : 600 }}>{Number(l.amount).toLocaleString("en-US")}</td>
                            <td style={{ padding: "6px 8px", fontSize: 12, color: C.textMid }}>USD</td>
                          </tr>

                        );

                      })}
                    </tbody>
                  </table>
                </div>

                {filtered.length > 200 && (
                  <div style={{ padding: "10px 16px", background: "#F8FAFC", borderTop: "1px solid " + C.border, fontSize: 12, color: C.textMid, textAlign: "center" }}>

                    Mostrando 200 de {filtered.length} lineas. El CSV descargado incluye todas.
                  </div>

                )}
              </div>

            )}

            {view === "preview" && (
              <div style={{ background: C.white, borderRadius: 10, border: "1px solid " + C.border, overflow: "hidden" }}>
                <div style={{ background: "#F1F5F9", padding: "10px 16px", borderBottom: "1px solid " + C.border, display: "flex", justifyContent: "space-between" }}>
                  <span style={{ fontSize: 12, fontWeight: 700, color: C.navy }}>CASH.YYYYMMDDHHMM.CASHFLOW.txt</span>
                  <span style={{ fontSize: 10, color: C.textLight }}>Delimitador: ; | ANSI | DDMMYYYY | CRLF</span>
                </div>
                <pre style={{ margin: 0, padding: "14px 16px", fontSize: 11, color: "#163A5F", lineHeight: 1.7, fontFamily: "'IBM Plex Mono',monospace", overflow: "auto", background: "#FAFBFC", whiteSpace: "pre-wrap", wordBreak: "break-all", maxHeight: 500 }}>

                  {HDR + "\n" + filtered.slice(0, 50).map(function (l) { return l.csvLine; }).join("\n") + (filtered.length > 50 ? "\n... (" + (filtered.length - 50) + " lineas mas)" : "")}
                </pre>
              </div>

            )}
          </div>

        )}

        {/* EMPTY STATE */}

        {!data && (
          <div style={{ background: C.white, border: "1px solid " + C.border, borderRadius: 12, padding: "44px 30px", textAlign: "center", marginTop: 20 }}>
            <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke={C.accent} strokeWidth="1.2" style={{ margin: "0 auto 16px", opacity: 0.6 }}><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z" /><path d="M14 2v6h6" /><path d="M8 13h8M8 17h8" /></svg>
            <div style={{ fontSize: 18, fontWeight: 700, color: C.navy, marginBottom: 10 }}>Suba su archivo de forecast para generar el CSV</div>
            <div style={{ fontSize: 13, color: C.textMid, lineHeight: 1.7, maxWidth: 560, margin: "0 auto" }}>

              Esta herramienta lee directamente los archivos de Cash Forecast que ya usan los analistas, detecta automaticamente si es un archivo Operating (mensual) o Holdco (trimestral), extrae todos los Budget Codes con sus montos por periodo, convierte las unidades y genera el archivo CSV listo para importar en Kyriba via SFTP. No requiere modificar el archivo original.
            </div>
            <div style={{ display: "flex", justifyContent: "center", gap: 16, marginTop: 24 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                <div style={{ width: 10, height: 10, borderRadius: "50%", background: C.opColor }}></div>
                <span style={{ fontSize: 12, color: C.textMid, fontWeight: 500 }}>Operating (mensual)</span>
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                <div style={{ width: 10, height: 10, borderRadius: "50%", background: C.hcColor }}></div>
                <span style={{ fontSize: 12, color: C.textMid, fontWeight: 500 }}>Holdco (trimestral)</span>
              </div>
            </div>
          </div>

        )}
      </div>
    </div>

  );

}
