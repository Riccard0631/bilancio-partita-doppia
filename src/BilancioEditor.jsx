import React, { useState, useEffect, useRef } from "react";
import { saveAs } from "file-saver";
import { Document, Packer, Paragraph, Table, TableRow, TableCell, TextRun } from "docx";
import html2canvas from "html2canvas";
import jsPDF from "jspdf";

export default function BilancioEditor() {
  // DESCRIZIONI (ordine alfabetico, senza duplicati)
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

  // STATO PRINCIPALE
  const [righe, setRighe] = useState([{ data: "", descrizione: "", dare: "", avere: "" }]);

  // History (undo/redo) con pointer
  const [history, setHistory] = useState([]); // array di JSON-string
  const [historyIndex, setHistoryIndex] = useState(-1);

  // Calcolatrice / UI
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [calcMode, setCalcMode] = useState("normale"); // 'normale' | 'percentuale'
  const [calcDisplay, setCalcDisplay] = useState("");
  const [num, setNum] = useState("");
  const [perc, setPerc] = useState("");
  const [calcResult, setCalcResult] = useState(null);

  const sidebarRef = useRef(null);

  // ------------------------------------------------------------------
  // FUNZIONI UTILI: parsing/formattazione numerica robusta (gestisce 18000)
  // ------------------------------------------------------------------
  const parseToNumber = (input) => {
    if (input === null || input === undefined) return NaN;
    let s = String(input).trim();
    if (s === "") return NaN;
    // remove spaces and currency symbols and letters except . , -
    s = s.replace(/\s+/g, "");
    s = s.replace(/[^\d.,-]/g, "");

    // keep leading minus if present
    let negative = false;
    if (s.startsWith("-")) {
      negative = true;
      s = s.slice(1);
    }

    const lastComma = s.lastIndexOf(",");
    const lastDot = s.lastIndexOf(".");

    // no separators -> integer
    if (lastComma === -1 && lastDot === -1) {
      const n = Number(s);
      return negative ? -n : n;
    }

    // both present -> last one is decimal separator
    if (lastComma !== -1 && lastDot !== -1) {
      if (lastComma > lastDot) {
        // comma is decimal separator; remove dots (thousand seps)
        s = s.replace(/\./g, "");
        s = s.replace(",", ".");
      } else {
        // dot is decimal separator; remove commas
        s = s.replace(/,/g, "");
      }
      const n = Number(s);
      return negative ? -n : n;
    }

    // only comma present -> comma decimal separator
    if (lastComma !== -1) {
      s = s.replace(/\./g, ""); // remove stray dots
      s = s.replace(",", ".");
      const n = Number(s);
      return negative ? -n : n;
    }

    // only dot present -> ambiguous: decide by group length
    if (lastDot !== -1) {
      const parts = s.split(".");
      const lastPart = parts[parts.length - 1];
      // if the part after dot has exactly 3 digits, likely thousand separators -> remove all dots
      if (lastPart.length === 3 && parts.length > 1) {
        s = s.replace(/\./g, "");
        const n = Number(s);
        return negative ? -n : n;
      } else {
        // else treat dot as decimal separator
        s = s.replace(",", ""); // remove stray commas
        // keep dot as decimal separator
        const n = Number(s);
        return negative ? -n : n;
      }
    }

    return NaN;
  };

  const formattaImporto = (input) => {
    const n = parseToNumber(input);
    if (isNaN(n)) return "";
    return n.toLocaleString("it-IT", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  };

  // ------------------------------------------------------------------
  // HISTORY (push, undo, redo)
  // ------------------------------------------------------------------
  const pushHistory = (state) => {
    const snapshot = JSON.stringify(state);
    const cut = history.slice(0, historyIndex + 1);
    cut.push(snapshot);
    // limita
    if (cut.length > 200) cut.shift();
    setHistory(cut);
    setHistoryIndex(cut.length - 1);
  };

  const undo = () => {
    if (historyIndex <= 0) return;
    const newIndex = historyIndex - 1;
    const snap = history[newIndex];
    setRighe(JSON.parse(snap));
    setHistoryIndex(newIndex);
  };

  const redo = () => {
    if (historyIndex >= history.length - 1) return;
    const newIndex = historyIndex + 1;
    const snap = history[newIndex];
    setRighe(JSON.parse(snap));
    setHistoryIndex(newIndex);
  };

  // init history once on mount
  useEffect(() => {
    // salvo stato iniziale
    pushHistory(righe);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []); // only once

  // ------------------------------------------------------------------
  // OPERAZIONI SULLE RIGHE
  // ------------------------------------------------------------------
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

  // live change (non pushHistory)
  const handleChange = (idx, campo, valore) => {
    setRighe((prev) => {
      const copy = prev.map((r) => ({ ...r }));
      copy[idx][campo] = valore;
      return copy;
    });
  };

  // commit on blur or enter => formatta e salva nello storico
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

  // enter handler
  const handleKeyDown = (e, idx, campo) => {
    if (e.key === "Enter") {
      e.preventDefault();
      const val = e.target.value;
      commitField(idx, campo, val);
      e.target.blur();
    }
  };

  // paste handler (format and push)
  const handlePaste = (e, idx, campo) => {
    e.preventDefault();
    const testo = e.clipboardData.getData("text");
    pushHistory(righe);
    setRighe((prev) => {
      const copy = prev.map((r) => ({ ...r }));
      if (campo === "dare" || campo === "avere") copy[idx][campo] = formattaImporto(testo);
      else copy[idx][campo] = testo;
      return copy;
    });
  };

  // ------------------------------------------------------------------
  // TOTALI (solo UI)
  // ------------------------------------------------------------------
  const parseCell = (s) => {
    const n = parseToNumber(s);
    return isNaN(n) ? 0 : n;
  };

  const totaleDare = righe.reduce((acc, r) => acc + parseCell(r.dare), 0);
  const totaleAvere = righe.reduce((acc, r) => acc + parseCell(r.avere), 0);

  // ------------------------------------------------------------------
  // EXPORT DOCX
  // ------------------------------------------------------------------
  const exportDocx = async () => {
    // header
    const header = new TableRow({
      children: [
        new TableCell({ children: [new Paragraph("Data")] }),
        new TableCell({ children: [new Paragraph("Descrizione")] }),
        new TableCell({ children: [new Paragraph("Dare (€)")] }),
        new TableCell({ children: [new Paragraph("Avere (€)")] }),
      ],
    });

    const rows = righe.map((r, i) =>
      new TableRow({
        children: [
          new TableCell({ children: [new Paragraph(i === 0 ? (r.data || "") : "")] }),
          new TableCell({ children: [new Paragraph(r.descrizione || "")] }),
          new TableCell({ children: [new Paragraph(r.dare ? `${r.dare} €` : "")] }),
          new TableCell({ children: [new Paragraph(r.avere ? `${r.avere} €` : "")] }),
        ],
      })
    );

    const doc = new Document({
      sections: [
        {
          children: [
            new Paragraph({ children: [new TextRun({ text: "Bilancio", bold: true })], spacing: { after: 200 } }),
            new Table({ rows: [header, ...rows] }),
          ],
        },
      ],
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, "bilancio.docx");
  };

  // ------------------------------------------------------------------
  // EXPORT PDF (crea tabella DOM, render -> canvas -> PDF)
  // ------------------------------------------------------------------
  const exportPdf = async () => {
    // crea table DOM pulita
    const tbl = document.createElement("table");
    tbl.style.borderCollapse = "collapse";
    tbl.style.width = "100%";
    tbl.style.fontFamily = "Arial, sans-serif";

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

    const tbody = tbl.createTBody();
    righe.forEach((r, i) => {
      const row = tbody.insertRow();
      const vals = [i === 0 ? (r.data || "") : "", r.descrizione || "", r.dare ? `${r.dare} €` : "", r.avere ? `${r.avere} €` : ""];
      vals.forEach((v) => {
        const cell = row.insertCell();
        cell.textContent = v;
        cell.style.border = "1px solid #ddd";
        cell.style.padding = "5px";
        cell.style.textAlign = "center";
      });
    });

    document.body.appendChild(tbl);
    const canvas = await html2canvas(tbl);
    document.body.removeChild(tbl);

    const imgData = canvas.toDataURL("image/png");
    const pdf = new jsPDF("p", "mm", "a4");
    const imgWidth = 190;
    const imgHeight = (canvas.height * imgWidth) / canvas.width;
    pdf.addImage(imgData, "PNG", 10, 10, imgWidth, imgHeight);
    pdf.save("bilancio.pdf");
  };

  // ------------------------------------------------------------------
  // CALCOLATRICE (modalità normale con tasti, e percentuale)
  // ------------------------------------------------------------------
  const appendCalc = (v) => setCalcDisplay((d) => (d === "Err" ? String(v) : d + v));
  const backspaceCalc = () => setCalcDisplay((d) => d.slice(0, -1));
  const clearCalc = () => setCalcDisplay("");
  const evalCalc = () => {
    try {
      // allow digits and + - * / . , ( ) only
      const safe = calcDisplay.replace(/[^0-9+\-*/()., ]/g, "");
      // replace comma with dot to allow decimals
      const expr = safe.replace(/,/g, ".");
      // eslint-disable-next-line no-eval
      const res = eval(expr);
      setCalcDisplay(String(res));
    } catch {
      setCalcDisplay("Err");
    }
  };

  const computePercent = (mode) => {
    const n = parseToNumber(num);
    const p = parseToNumber(perc);
    if (isNaN(n) || isNaN(p)) return;
    const result = mode === "sconto" ? n - (n * p) / 100 : (n * p) / 100;
    setCalcResult(result);
  };

  // chiude sidebar se clicchi fuori + ESC
  useEffect(() => {
    const handleClickOutside = (e) => {
      if (sidebarOpen && sidebarRef.current && !sidebarRef.current.contains(e.target)) {
        setSidebarOpen(false);
      }
    };
    const handleEsc = (e) => { if (e.key === "Escape") setSidebarOpen(false); };
    document.addEventListener("mousedown", handleClickOutside);
    document.addEventListener("keydown", handleEsc);
    return () => {
      document.removeEventListener("mousedown", handleClickOutside);
      document.removeEventListener("keydown", handleEsc);
    };
  }, [sidebarOpen]);

  // ------------------------------------------------------------------
  // RENDER
  // ------------------------------------------------------------------
  return (
    <div style={styles.app}>
      <h2 style={styles.title}>Bilancio — Partita Doppia</h2>

      <div style={styles.toolbar}>
        <button style={styles.btn} onClick={() => { pushHistory && pushHistory(righe); addRow(); }}>➕ Aggiungi</button>
        <button style={styles.btn} onClick={undo} disabled={historyIndex <= 0}>↩️ Annulla</button>
        <button style={styles.btn} onClick={redo} disabled={historyIndex >= history.length - 1}>↪️ Ripristina</button>
        <button style={styles.btnAlt} onClick={() => { pushHistory(righe); setRighe([{ data: "", descrizione: "", dare: "", avere: "" }]); }}>🧹 Reset</button>

        <div style={{ flex: 1 }} />

        <button style={styles.btn} onClick={exportPdf}>📄 PDF</button>
        <button style={styles.btn} onClick={exportDocx}>📝 Word</button>
        <button style={styles.btnAlt} onClick={() => setSidebarOpen((s) => !s)}>📊 Calcolatrice</button>
      </div>

      <div style={styles.card}>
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
              <td style={styles.td}><strong>{formattaImporto(totaleDare)}</strong></td>
              <td style={styles.td}><strong>{formattaImporto(totaleAvere)}</strong></td>
              <td></td>
            </tr>

            <tr style={styles.totalsRow}>
              <td></td>
              <td style={styles.td}><strong>Diferenza (Dare - Avere)</strong></td>
              <td colSpan={2} style={styles.td}><strong>{formattaImporto(totaleDare - totaleAvere)}</strong></td>
              <td></td>
            </tr>
          </tbody>
        </table>

        <datalist id="descrizioni">
          {descrizioni.map((d, idx) => <option key={idx} value={d} />)}
        </datalist>
      </div>

      {sidebarOpen && (
        <div ref={sidebarRef} style={styles.sidebar}>
          <h3 style={{ marginTop: 0 }}>Calcolatrice</h3>

          <label style={styles.label}>Modalità</label>
          <select value={calcMode} onChange={(e) => setCalcMode(e.target.value)} style={styles.input}>
            <option value="normale">Normale</option>
            <option value="percentuale">Sconto / Percentuale</option>
          </select>

          {calcMode === "percentuale" ? (
            <>
              <label style={styles.label}>Numero</label>
              <input type="number" value={num} onChange={(e) => setNum(e.target.value)} style={styles.input} />

              <label style={styles.label}>Percentuale (%)</label>
              <input type="number" value={perc} onChange={(e) => setPerc(e.target.value)} style={styles.input} />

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
                  <button key={b} style={styles.calcBtn} onClick={() => (b === "=" ? evalCalc() : appendCalc(b))}>{b}</button>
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
   Styles (stesso design che volevi)
   ------------------------- */
const styles = {
  app: { fontFamily: "Inter, system-ui, -apple-system, 'Segoe UI', Roboto, 'Helvetica Neue', Arial", padding: 24, background: "#f6f8fb", minHeight: "100vh" },
  title: { margin: 0, marginBottom: 16, textAlign: "center", color: "#0f172a" },
  toolbar: { display: "flex", gap: 8, alignItems: "center", marginBottom: 18 },
  btn: { background: "#2563eb", color: "#fff", border: "none", padding: "8px 12px", borderRadius: 8, cursor: "pointer" },
  btnAlt: { background: "#059669", color: "#fff", border: "none", padding: "8px 12px", borderRadius: 8, cursor: "pointer" },
  btnSmall: { background: "#2563eb", color: "#fff", border: "none", padding: "6px 10px", borderRadius: 6, cursor: "pointer" },
  card: { background: "#fff", padding: 18, borderRadius: 12, boxShadow: "0 6px 18px rgba(16,24,40,0.06)" },
  table: { width: "100%", borderCollapse: "collapse", textAlign: "center" },
  headerRow: { background: "#eef2ff" },
  th: { padding: "10px 6px", textAlign: "center", borderBottom: "1px solid #e6eef7" },
  td: { padding: "8px 6px", borderBottom: "1px solid #f1f5f9" },
  input: { width: "95%", padding: "8px", border: "1px solid #e2e8f0", borderRadius: 8, textAlign: "center" },
  delete: { background: "transparent", border: "none", cursor: "pointer", fontSize: 16 },
  totalsRow: { background: "#f8fafc" },
  sidebar: { position: "fixed", right: 20, top: 80, width: 320, background: "#fff", padding: 16, borderRadius: 10, boxShadow: "0 6px 20px rgba(2,6,23,0.08)" },
  label: { display: "block", marginTop: 10, marginBottom: 6, color: "#334155", fontSize: 13 },
  calcGrid: { display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 8, marginTop: 10 },
  calcBtn: { padding: 12, borderRadius: 8, border: "none", background: "#e2e8f0", cursor: "pointer" },
};
