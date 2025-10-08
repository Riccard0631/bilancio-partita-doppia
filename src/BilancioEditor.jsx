import React, { useState, useEffect, useRef } from "react";
import { saveAs } from "file-saver";
import html2canvas from "html2canvas";
import jsPDF from "jspdf";
import * as XLSX from "xlsx";

/**
 * BilancioEditor.jsx
 * - design e struttura come richiesto
 * - PDF + Excel (no Word)
 * - Enter salva/formatta e muove il focus
 * - Calcolatrice con pulsanti, si chiude cliccando fuori
 * - Responsive per iPhone verticale (tabella scrollabile)
 */

export default function BilancioEditor() {
  const descrizioni = [
    "banca c/c",
    "crediti vs clienti",
    "debiti vs fornitori",
    "denaro in cassa",
    "iva ns credito",
    "iva ns debito",
    "materie prime c/acquisti",
    "materie prime c/vendite",
    "merci c/acquisti",
    "merci c/vendite",
    "prodotti finiti c/acquisti",
    "prodotti finiti c/vendite",
    "provvigioni passive",
    "reso su acquisti",
    "resi su vendite",
    "semilavorati c/acquisti",
    "semilavorati c/vendite",
    "sconto attivo",
    "sconto passivo",
    "spese assicurazione",
    "spese di imballaggio",
    "spese di trasporto",
    "spese magazzino",
  ].sort((a, b) => a.localeCompare(b, "it"));

  // stato principale
  const [righe, setRighe] = useState([{ data: "", descrizione: "", dare: "", avere: "" }]);

  // history undo/redo
  const [history, setHistory] = useState([]);
  const [future, setFuture] = useState([]);

  // calcolatrice UI
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [calcMode, setCalcMode] = useState("percentuale"); // 'percentuale' | 'normale'
  const [num, setNum] = useState("");
  const [pct, setPct] = useState("");
  const [calcResult, setCalcResult] = useState(null);
  const [calcDisplay, setCalcDisplay] = useState("");

  // refs
  const tableRef = useRef(null);
  const sidebarRef = useRef(null);

  // -------------------------
  // History (push, undo, redo)
  // -------------------------
  const pushHistory = (prevState) => {
    setHistory((h) => {
      const next = [...h, JSON.parse(JSON.stringify(prevState))];
      if (next.length > 200) next.shift();
      return next;
    });
    setFuture([]); // pulisco redo
  };

  const undo = () => {
    setHistory((h) => {
      if (h.length === 0) return h;
      const prev = h[h.length - 1];
      setFuture((f) => [righe, ...f]);
      setRighe(prev);
      return h.slice(0, -1);
    });
  };

  const redo = () => {
    setFuture((f) => {
      if (f.length === 0) return f;
      const next = f[0];
      setHistory((h) => [...h, righe]);
      setRighe(next);
      return f.slice(1);
    });
  };

  // -------------------------
  // Parsing / formatting numeri
  // -------------------------
  const parseToNumber = (input) => {
    if (input === null || input === undefined) return NaN;
    let s = String(input).trim();
    if (s === "") return NaN;
    s = s.replace(/\s+/g, "").replace(/[^\d.,-]/g, "");
    let negative = false;
    if (s.startsWith("-")) {
      negative = true;
      s = s.slice(1);
    }
    const lastComma = s.lastIndexOf(",");
    const lastDot = s.lastIndexOf(".");
    if (lastComma === -1 && lastDot === -1) return negative ? -Number(s) : Number(s);
    if (lastComma !== -1 && lastDot !== -1) {
      if (lastComma > lastDot) s = s.replace(/\./g, "").replace(",", ".");
      else s = s.replace(/,/g, "");
    } else if (lastComma !== -1) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else if (lastDot !== -1) {
      const parts = s.split(".");
      const lastPart = parts[parts.length - 1];
      if (lastPart.length === 3 && parts.length > 1) s = s.replace(/\./g, "");
      else s = s.replace(",", "");
    }
    const n = Number(s);
    return negative ? -n : n;
  };

  const formattaImporto = (input) => {
    if (input === null || input === undefined || input === "") return "";
    const n = parseToNumber(input);
    if (isNaN(n)) return "";
    return n.toLocaleString("it-IT", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  };

  // -------------------------
  // Totali (UI only)
  // -------------------------
  const parseValForSum = (s) => {
    const n = parseToNumber(s);
    return isNaN(n) ? 0 : n;
  };

  const totaleDare = righe.reduce((acc, r) => acc + parseValForSum(r.dare), 0);
  const totaleAvere = righe.reduce((acc, r) => acc + parseValForSum(r.avere), 0);

  // -------------------------
  // Operazioni sulle righe
  // -------------------------
  const addRow = () => {
    pushHistory(righe);
    setRighe((prev) => [...prev, { data: "", descrizione: "", dare: "", avere: "" }]);
  };

  const deleteRow = (idx) => {
    pushHistory(righe);
    setRighe((prev) => {
      const copy = prev.filter((_, i) => i !== idx);
      return copy.length ? copy : [{ data: "", descrizione: "", dare: "", avere: "" }];
    });
  };

  // cambiamento live (non commit)
  const handleChange = (idx, campo, valore) => {
    setRighe((prev) => {
      const copy = prev.map((r) => ({ ...r }));
      copy[idx][campo] = valore;
      return copy;
    });
  };

  // commit: formatta (se importo) e salva nella history
  const commitField = (idx, campo, valore) => {
    pushHistory(righe);
    setRighe((prev) => {
      const copy = prev.map((r) => ({ ...r }));
      if (campo === "dare" || campo === "avere") {
        copy[idx][campo] = formattaImporto(valore);
      } else {
        copy[idx][campo] = valore;
      }
      return copy;
    });
  };

  // gestione Enter: salva e sposta focus alla cella successiva
  const handleKeyDown = (e, idx, campo) => {
    if (e.key === "Enter") {
      e.preventDefault();
      const val = e.target.value;
      commitField(idx, campo, val);

      // sposta focus al prossimo input della tabella (ordine DOM)
      const inputs = Array.from(document.querySelectorAll("table input"));
      const currentIndex = inputs.indexOf(e.target);
      if (currentIndex >= 0 && currentIndex < inputs.length - 1) {
        const next = inputs[currentIndex + 1];
        next.focus();
        if (next.select) next.select();
      }
    }
  };

  // paste handler (format e salva in storico)
  const handlePaste = (e, idx, campo) => {
    const text = e.clipboardData.getData("text");
    if (!text) return;
    e.preventDefault();
    pushHistory(righe);
    setRighe((prev) => {
      const copy = prev.map((r) => ({ ...r }));
      copy[idx][campo] = campo === "dare" || campo === "avere" ? formattaImporto(text) : text;
      return copy;
    });
  };

  // -------------------------
  // EXPORT EXCEL (no totali / differenza)
  // -------------------------
  const exportExcel = () => {
    const data = [
      ["Data", "Descrizione", "Dare (€)", "Avere (€)"],
      ...righe.map((r, i) => [
        i === 0 ? (r.data || "") : "",
        r.descrizione || "",
        r.dare ? r.dare : "",
        r.avere ? r.avere : "",
      ]),
    ];
    const ws = XLSX.utils.aoa_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Bilancio");
    const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const blob = new Blob([wbout], { type: "application/octet-stream" });
    saveAs(blob, "bilancio.xlsx");
  };

  // -------------------------
  // EXPORT PDF (tabella pulita, senza pulsanti/totali)
  // -------------------------
  const exportPdf = async () => {
    // costruisco tabella DOM pulita
    const tbl = document.createElement("table");
    tbl.style.borderCollapse = "collapse";
    tbl.style.width = "100%";
    tbl.style.fontFamily = "Arial, sans-serif";
    tbl.style.fontSize = "12px";

    // head
    const thead = tbl.createTHead();
    const hrow = thead.insertRow();
    ["Data", "Descrizione", "Dare (€)", "Avere (€)"].forEach((h) => {
      const th = document.createElement("th");
      th.textContent = h;
      th.style.border = "1px solid #ccc";
      th.style.padding = "6px";
      th.style.textAlign = "center";
      th.style.background = "#f1f5f9";
      hrow.appendChild(th);
    });

    // body
    const tbody = tbl.createTBody();
    righe.forEach((r, i) => {
      const row = tbody.insertRow();
      const vals = [i === 0 ? (r.data || "") : "", r.descrizione || "", r.dare ? `${r.dare} €` : "", r.avere ? `${r.avere} €` : ""];
      vals.forEach((v) => {
        const cell = row.insertCell();
        cell.textContent = v;
        cell.style.border = "1px solid #ddd";
        cell.style.padding = "6px";
        cell.style.textAlign = "center";
      });
    });

    document.body.appendChild(tbl);
    const canvas = await html2canvas(tbl, { scale: 2 });
    document.body.removeChild(tbl);

    const imgData = canvas.toDataURL("image/png");
    const pdf = new jsPDF("p", "mm", "a4");
    const pageWidth = pdf.internal.pageSize.getWidth();
    const imgProps = pdf.getImageProperties(imgData);
    const imgWidth = pageWidth - 20;
    const imgHeight = (imgProps.height * imgWidth) / imgProps.width;
    pdf.addImage(imgData, "PNG", 10, 10, imgWidth, imgHeight);
    pdf.save("bilancio.pdf");
  };

  // -------------------------
  // CALCOLATRICE (pulsanti)
  // -------------------------
  const appendCalc = (v) => setCalcDisplay((d) => (d === "Err" ? String(v) : d + v));
  const backspaceCalc = () => setCalcDisplay((d) => d.slice(0, -1));
  const clearCalc = () => setCalcDisplay("");
  const evalCalc = () => {
    try {
      const safe = calcDisplay.replace(/[^0-9+\-*/()., ]/g, "");
      const expr = safe.replace(/,/g, ".");
      // eslint-disable-next-line no-eval
      const res = eval(expr);
      setCalcDisplay(String(res));
    } catch {
      setCalcDisplay("Err");
    }
  };

  const computePercent = (mode) => {
    const n = parseFloat(String(num).replace(",", "."));
    const p = parseFloat(String(pct).replace(",", "."));
    if (isNaN(n) || isNaN(p)) return;
    const result = mode === "sconto" ? n - (n * p) / 100 : (n * p) / 100;
    setCalcResult(result);
  };

  // chiudi sidebar se clicchi fuori o premi ESC
  useEffect(() => {
    const handleClickOutside = (e) => {
      if (sidebarOpen && sidebarRef.current && !sidebarRef.current.contains(e.target)) {
        setSidebarOpen(false);
      }
    };
    const handleEsc = (e) => {
      if (e.key === "Escape") setSidebarOpen(false);
    };
    document.addEventListener("mousedown", handleClickOutside);
    document.addEventListener("keydown", handleEsc);
    return () => {
      document.removeEventListener("mousedown", handleClickOutside);
      document.removeEventListener("keydown", handleEsc);
    };
  }, [sidebarOpen]);

  // -------------------------
  // RENDER
  // -------------------------
  return (
    <div style={styles.app}>
      <h2 style={styles.title}>Bilancio — Partita Doppia</h2>

      <div style={styles.toolbar}>
        <button style={styles.btn} onClick={() => { pushHistory(righe); addRow(); }}>➕ Aggiungi</button>
        <button style={styles.btn} onClick={undo} disabled={history.length === 0}>↩️ Annulla</button>
        <button style={styles.btn} onClick={redo} disabled={future.length === 0}>↪️ Ripristina</button>
        <button style={styles.btnAlt} onClick={() => { pushHistory(righe); setRighe([{ data: "", descrizione: "", dare: "", avere: "" }]); }}>🧹 Reset</button>

        <div style={{ flex: 1 }} />

        <button style={styles.btn} onClick={exportPdf}>📄 PDF</button>
        <button style={styles.btn} onClick={exportExcel}>📊 Excel</button>
        <button style={styles.btnAlt} onClick={() => setSidebarOpen((s) => !s)}>📊 Calcolatrice</button>
      </div>

      <div ref={tableRef} style={styles.card}>
        <div style={styles.tableWrapper}>
          <table style={styles.table}>
            <thead>
              <tr style={styles.headerRow}>
                <th style={styles.th}>Data</th>
                <th style={styles.th}>Descrizione</th>
                <th style={styles.th}>Dare (€)</th>
                <th style={styles.th}>Avere (€)</th>
                <th style={styles.th}></th>
              </tr>
            </thead>
            <tbody>
              {righe.map((r, i) => (
                <tr key={i}>
                  <td style={styles.td}>
                    {i === 0 ? (
                      <input
                        type="date"
                        value={r.data}
                        onChange={(e) => handleChange(i, "data", e.target.value)}
                        onKeyDown={(e) => handleKeyDown(e, i, "data")}
                        onBlur={(e) => commitField(i, "data", e.target.value)}
                        style={styles.input}
                      />
                    ) : (
                      ""
                    )}
                  </td>

                  <td style={styles.td}>
                    <input
                      list="descrizioni"
                      value={r.descrizione}
                      onChange={(e) => handleChange(i, "descrizione", e.target.value)}
                      onKeyDown={(e) => handleKeyDown(e, i, "descrizione")}
                      onBlur={(e) => commitField(i, "descrizione", e.target.value)}
                      style={styles.input}
                      placeholder="Descrizione..."
                    />
                  </td>

                  <td style={styles.td}>
                    <input
                      type="text"
                      value={r.dare}
                      onChange={(e) => handleChange(i, "dare", e.target.value)}
                      onKeyDown={(e) => handleKeyDown(e, i, "dare")}
                      onBlur={(e) => commitField(i, "dare", e.target.value)}
                      onPaste={(e) => handlePaste(e, i, "dare")}
                      style={styles.input}
                      placeholder="€"
                    />
                  </td>

                  <td style={styles.td}>
                    <input
                      type="text"
                      value={r.avere}
                      onChange={(e) => handleChange(i, "avere", e.target.value)}
                      onKeyDown={(e) => handleKeyDown(e, i, "avere")}
                      onBlur={(e) => commitField(i, "avere", e.target.value)}
                      onPaste={(e) => handlePaste(e, i, "avere")}
                      style={styles.input}
                      placeholder="€"
                    />
                  </td>

                  <td style={styles.td}>
                    <button style={styles.delete} onClick={() => deleteRow(i)}>🗑️</button>
                  </td>
                </tr>
              ))}

              <tr style={styles.totalsRow}>
                <td></td>
                <td style={styles.td}><strong>Totali</strong></td>
                <td style={styles.td}><strong>{formattaImporto(totaleDare)} €</strong></td>
                <td style={styles.td}><strong>{formattaImporto(totaleAvere)} €</strong></td>
                <td></td>
              </tr>

              <tr style={styles.totalsRow}>
                <td></td>
                <td style={styles.td}><strong>Differenza (Dare - Avere)</strong></td>
                <td colSpan={2} style={styles.td}><strong>{formattaImporto(totaleDare - totaleAvere)} €</strong></td>
                <td></td>
              </tr>
            </tbody>
          </table>
        </div>

        <datalist id="descrizioni">
          {descrizioni.map((d, idx) => <option key={idx} value={d} />)}
        </datalist>
      </div>

      {sidebarOpen && (
        <div ref={sidebarRef} style={styles.sidebar}>
          <h3 style={{ marginTop: 0 }}>Calcolatrice</h3>

          <label style={styles.label}>Modalità</label>
          <select value={calcMode} onChange={(e) => setCalcMode(e.target.value)} style={styles.input}>
            <option value="percentuale">Sconto / Percentuale</option>
            <option value="normale">Normale</option>
          </select>

          {calcMode === "percentuale" ? (
            <>
              <label style={styles.label}>Numero</label>
              <input type="number" value={num} onChange={(e) => setNum(e.target.value)} style={styles.input} />

              <label style={styles.label}>Percentuale (%)</label>
              <input type="number" value={pct} onChange={(e) => setPct(e.target.value)} style={styles.input} />

              <div style={{ display: "flex", gap: 8, marginTop: 8 }}>
                <button style={styles.btnSmall} onClick={() => computePercent("percentuale")}>Calcola %</button>
                <button style={styles.btnSmall} onClick={() => computePercent("sconto")}>Applica sconto</button>
              </div>

              {calcResult !== null && (
                <div style={{ marginTop: 10 }}>
                  <strong>Risultato: </strong> {formattaImporto(calcResult)} €
                </div>
              )}
            </>
          ) : (
            <>
              <input value={calcDisplay} readOnly style={{ ...styles.input, textAlign: "right", fontWeight: 600 }} />
              <div style={styles.calcGrid}>
                {["7","8","9","/","4","5","6","*","1","2","3","-","0",".","+","="].map((b) => (
                  <button
                    key={b}
                    style={styles.calcBtn}
                    onClick={() => (b === "=" ? evalCalc() : appendCalc(b))}
                  >
                    {b}
                  </button>
                ))}
                <button style={{ ...styles.calcBtn, background: "#f87171" }} onClick={backspaceCalc}>⌫</button>
                <button style={{ ...styles.calcBtn, background: "#94a3b8" }} onClick={clearCalc}>C</button>
              </div>
            </>
          )}
        </div>
      )}
    </div>
  );
}

/* -------------------------
   Styles
   ------------------------- */
const styles = {
  app: { fontFamily: "Inter, system-ui, -apple-system, 'Segoe UI', Roboto, 'Helvetica Neue', Arial", padding: 16, background: "#f6f8fb", minHeight: "100vh" },
  title: { margin: 0, marginBottom: 12, textAlign: "center", color: "#0f172a" },
  toolbar: { display: "flex", gap: 8, alignItems: "center", marginBottom: 14, flexWrap: "wrap" },
  btn: { background: "#2563eb", color: "#fff", border: "none", padding: "8px 12px", borderRadius: 8, cursor: "pointer" },
  btnAlt: { background: "#059669", color: "#fff", border: "none", padding: "8px 12px", borderRadius: 8, cursor: "pointer" },
  btnSmall: { background: "#2563eb", color: "#fff", border: "none", padding: "6px 10px", borderRadius: 6, cursor: "pointer" },
  card: { background: "#fff", padding: 12, borderRadius: 12, boxShadow: "0 6px 18px rgba(16,24,40,0.06)" },
  tableWrapper: { overflowX: "auto" }, // rende responsive su iPhone verticale
  table: { width: "100%", borderCollapse: "collapse", textAlign: "center", minWidth: 720 },
  headerRow: { background: "#eef2ff" },
  th: { padding: "10px 6px", textAlign: "center", borderBottom: "1px solid #e6eef7" },
  td: { padding: "8px 6px", borderBottom: "1px solid #f1f5f9" },
  input: { width: "95%", padding: "8px", border: "1px solid #e2e8f0", borderRadius: 8, textAlign: "center" },
  delete: { background: "transparent", border: "none", cursor: "pointer", fontSize: 16 },
  totalsRow: { background: "#f8fafc" },
  sidebar: { position: "fixed", right: 20, top: 80, width: 320, background: "#fff", padding: 12, borderRadius: 10, boxShadow: "0 6px 20px rgba(2,6,23,0.08)", zIndex: 1000 },
  label: { display: "block", marginTop: 10, marginBottom: 6, color: "#334155", fontSize: 13 },
  calcGrid: { display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 8, marginTop: 10 },
  calcBtn: { padding: 12, borderRadius: 8, border: "none", background: "#e2e8f0", cursor: "pointer" },
};
