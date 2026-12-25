import React, { useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import {
  ArrowLeftRight, ArrowRight, Check, CheckCircle2, ChevronDown,
  Download, FileSpreadsheet, FilterX, Info, LoaderCircle, RefreshCw,
  ShieldCheck, Sparkles, Upload, X, AlertTriangle, LayoutDashboard
} from "lucide-react";

const ACCEPT = ".xlsx,.xls,.csv";

function readWorkbook(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error(`Could not read ${file.name}`));
    reader.onload = event => {
      try {
        const wb = XLSX.read(event.target.result, { type: "array", raw: false });
        const sheetName = wb.SheetNames[0];
        if (!sheetName) throw new Error(`${file.name} has no worksheet.`);
        const sheet = wb.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: "", raw: false });
        const columns = rows.length
          ? [...new Set(rows.flatMap(row => Object.keys(row)))]
          : (XLSX.utils.sheet_to_json(sheet, { header: 1 })[0] || []);
        if (!columns.length) throw new Error(`${file.name} is empty or has no header row.`);
        resolve({ name: file.name, rows, columns, sheetName });
      } catch (error) { reject(error); }
    };
    reader.readAsArrayBuffer(file);
  });
}

function normalize(value) {
  return String(value ?? "").trim().replace(/^#/, "").replace(/[\s-]+/g, "").toUpperCase();
}
function exact(value) { return String(value ?? "").trim().replace(/^#/, ""); }

function outputColumnNames(columns1, columns2) {
  const used = new Set(columns1);
  const names = {};
  for (const col of columns2) {
    let name = used.has(col) ? `FILE2_${col}` : col;
    let candidate = name, suffix = 2;
    while (used.has(candidate)) candidate = `${name}_${suffix++}`;
    used.add(candidate);
    names[col] = candidate;
  }
  return names;
}

function SelectField({ label, value, onChange, options, hint }) {
  return <label className="field">
    <span className="field-label">{label}</span>
    <span className="select-wrap">
      <select value={value} onChange={e => onChange(e.target.value)}>
        {options.map(option => <option key={option} value={option}>{option}</option>)}
      </select><ChevronDown size={16}/>
    </span>
    {hint && <span className="field-hint">{hint}</span>}
  </label>;
}

function UploadCard({ title, subtitle, file, onFile, inputRef, number }) {
  return <div className={`upload-card ${file ? "has-file" : ""}`}>
    <div className="upload-card-top"><span className="step-number">{number}</span><span className="file-type">EXCEL / CSV</span></div>
    <div className="upload-icon"><FileSpreadsheet size={25}/></div>
    <div className="upload-title">{title}</div><div className="upload-subtitle">{subtitle}</div>
    <input ref={inputRef} type="file" accept={ACCEPT} hidden onChange={e => onFile(e.target.files?.[0] || null)}/>
    {file ? <div className="selected-file"><FileSpreadsheet size={17}/><span title={file.name}>{file.name}</span>
      <button className="icon-button" onClick={() => { onFile(null); if(inputRef.current) inputRef.current.value=""; }} aria-label="Remove file"><X size={16}/></button>
    </div> : <button className="upload-button" onClick={() => inputRef.current?.click()}><Upload size={16}/> Choose file</button>}
    <div className="file-support">.xlsx, .xls, .csv</div>
  </div>;
}

function App() {
  const [mode, setMode] = useState("map");
  const [files, setFiles] = useState([null, null]);
  const [data, setData] = useState([null, null]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [result, setResult] = useState(null);
  const inputRefs = [useRef(null), useRef(null)];

  // Mapping mode settings
  const [mapKey1, setMapKey1] = useState("");
  const [mapKey2, setMapKey2] = useState("");
  const [fetchColumn, setFetchColumn] = useState("");
  const [matchMode, setMatchMode] = useState("normalized");
  const [duplicateMode, setDuplicateMode] = useState("last");

  // Return-removal mode settings
  const [returnKey, setReturnKey] = useState("");
  const [ordersKey, setOrdersKey] = useState("");

  const ready = Boolean(data[0] && data[1]);

  function resetResult() { setResult(null); setError(""); }

  async function handleFile(index, file) {
    resetResult();
    const nextFiles = [...files]; nextFiles[index] = file; setFiles(nextFiles);
    const nextData = [...data]; nextData[index] = null; setData(nextData);
    if (!file) return;
    setLoading(true);
    try {
      const parsed = await readWorkbook(file);
      nextData[index] = parsed;
      setData([...nextData]);
      const likelyKey = parsed.columns.find(c => /tracking|awb|waybill/i.test(c)) || parsed.columns[0];
      if (index === 0) {
        setMapKey1(likelyKey);
        setReturnKey(parsed.columns.find(c => /refno|ref\s*no|order\s*id|orderid/i.test(c)) || parsed.columns[0]);
      } else {
        setMapKey2(likelyKey);
        setFetchColumn(parsed.columns.find(c => /status/i.test(c)) || parsed.columns[1] || parsed.columns[0]);
        setOrdersKey(parsed.columns.find(c => /^name$/i.test(c)) || parsed.columns.find(c => /order\s*id|orderid/i.test(c)) || parsed.columns[0]);
      }
    } catch (e) {
      setError(e.message);
      const cleared = [...files]; cleared[index] = null; setFiles(cleared);
      const clearedData = [...data]; clearedData[index] = null; setData(clearedData);
    } finally { setLoading(false); }
  }

  function runMapping() {
    if (!ready || !mapKey1 || !mapKey2 || !fetchColumn) return;
    resetResult();
    const lookup = new Map();
    let blankKeyFile2 = 0, duplicateRowsFile2 = 0;
    data[1].rows.forEach(row => {
      const key = matchMode === "normalized" ? normalize(row[mapKey2]) : exact(row[mapKey2]);
      if (!key) { blankKeyFile2++; return; }
      if (lookup.has(key)) duplicateRowsFile2++;
      if (!lookup.has(key) || duplicateMode === "last") lookup.set(key, row);
    });
    const names = outputColumnNames(data[0].columns, data[1].columns);
    const matched = [], unmatched = [];
    let blankKeyFile1 = 0;
    const all = data[0].rows.map(row => {
      const key = matchMode === "normalized" ? normalize(row[mapKey1]) : exact(row[mapKey1]);
      if (!key) blankKeyFile1++;
      const found = key ? lookup.get(key) : undefined;
      const output = { ...row };
      data[1].columns.forEach(col => { output[names[col]] = found ? found[col] : ""; });
      output.MAPPING_STATUS = found ? "MATCHED" : "NOT FOUND";
      if (found) matched.push(output); else unmatched.push(output);
      return output;
    });
    const total = all.length;
    setResult({
      type: "map", all, matched, unmatched, names,
      stats: {
        total1: total, total2: data[1].rows.length, matched: matched.length,
        unmatched: unmatched.length, rate: total ? +(matched.length / total * 100).toFixed(2) : 0,
        duplicateRowsFile2, blankKeyFile1, blankKeyFile2
      }
    });
  }

  function runReturnRemoval() {
    if (!ready || !returnKey || !ordersKey) return;
    resetResult();
    const returnIds = new Set();
    let blankRefRows = 0;
    data[0].rows.forEach(row => {
      const id = normalize(row[returnKey]);
      if (!id) blankRefRows++;
      else returnIds.add(id);
    });

    const removed = [], cleaned = [];
    const matchedIds = new Set();
    let blankOrderNameRows = 0;
    data[1].rows.forEach(row => {
      const raw = String(row[ordersKey] ?? "").trim();
      const id = normalize(raw);
      if (!id) {
        blankOrderNameRows++;
        cleaned.push(row); // Do not delete rows when the order identifier is blank.
      } else if (returnIds.has(id)) {
        removed.push(row);
        matchedIds.add(id);
      } else {
        cleaned.push(row);
      }
    });

    const notFoundIds = [...returnIds].filter(id => !matchedIds.has(id)).sort((a,b) => a.localeCompare(b, undefined, {numeric:true}));
    const stats = {
      returnRows: data[0].rows.length,
      uniqueReturnIds: returnIds.size,
      sourceRows: data[1].rows.length,
      removedRows: removed.length,
      cleanedRows: cleaned.length,
      matchedReturnIds: matchedIds.size,
      notFoundReturnIds: notFoundIds.length,
      blankRefRows,
      blankOrderNameRows
    };
    setResult({ type: "remove", cleaned, removed, notFoundIds, matchedIds: [...matchedIds], stats });
  }

  function exportReport() {
    if (!result) return;
    const wb = XLSX.utils.book_new();
    const addRows = (name, rows, headers) => {
      const ws = rows.length ? XLSX.utils.json_to_sheet(rows, {header: headers}) : XLSX.utils.aoa_to_sheet([headers || []]);
      if (ws["!ref"]) {
        const range = XLSX.utils.decode_range(ws["!ref"]);
        ws["!autofilter"] = { ref: XLSX.utils.encode_range(range) };
        ws["!cols"] = (headers || Object.keys(rows[0] || {})).map(key => ({wch: Math.min(34, Math.max(13, String(key).length + 2))}));
      }
      XLSX.utils.book_append_sheet(wb, ws, name);
    };

    if (result.type === "map") {
      addRows("Matched", result.matched, Object.keys(result.all[0] || {}));
      addRows("Unmatched", result.unmatched, Object.keys(result.all[0] || {}));
      addRows("All Data", result.all, Object.keys(result.all[0] || {}));
      const s = result.stats;
      const summary = [
        ["EXCEL MAPPING REPORT", ""], ["File 1", data[0].name], ["File 2", data[1].name], ["", ""],
        ["MAPPING CONFIGURATION", ""], ["File 1 matching column", mapKey1], ["File 2 matching column", mapKey2],
        ["Fetched File 2 column", fetchColumn], ["Match method", matchMode], ["Duplicate handling", duplicateMode],
        ["", ""], ["RESULT SUMMARY", ""], ["Total File 1 rows", s.total1], ["Total File 2 rows", s.total2],
        ["Matched rows", s.matched], ["Unmatched rows", s.unmatched], ["Match rate", `${s.rate}%`],
        ["", ""], ["DATA QUALITY", ""], ["Duplicate key rows in File 2", s.duplicateRowsFile2],
        ["Blank keys in File 1", s.blankKeyFile1], ["Blank keys in File 2", s.blankKeyFile2]
      ];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summary), "Summary");
      XLSX.writeFile(wb, "ORDERID_STATUS_REPORT.xlsx");
    } else {
      const originalHeaders = data[1].columns;
      addRows("Cleaned Orders", result.cleaned, originalHeaders);
      addRows("Removed Returns", result.removed, originalHeaders);
      addRows("Matched Return IDs", result.matchedIds.map(id => ({Matched_REFNO: id})), ["Matched_REFNO"]);
      addRows("Not Found REFNOs", result.notFoundIds.map(id => ({REFNO: id})), ["REFNO"]);
      const s = result.stats;
      const summary = [
        ["RETURN ORDER REMOVAL REPORT", ""], ["Returns file", data[0].name], ["Shopify orders file", data[1].name],
        ["", ""], ["MAPPING CONFIGURATION", ""], ["Returns matching column", returnKey], ["Shopify order ID column", ordersKey],
        ["Matching method", "Normalized: ignores #, spaces, hyphens and letter case"],
        ["", ""], ["RESULT SUMMARY", ""], ["Rows in returns file", s.returnRows], ["Unique return references", s.uniqueReturnIds],
        ["Rows in Shopify export", s.sourceRows], ["Removed Shopify rows", s.removedRows], ["Remaining clean rows", s.cleanedRows],
        ["Unique return IDs found", s.matchedReturnIds], ["Return IDs not found", s.notFoundReturnIds],
        ["", ""], ["DATA QUALITY", ""], ["Blank REFNO rows", s.blankRefRows], ["Blank Shopify order-name rows kept", s.blankOrderNameRows]
      ];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summary), "Summary");
      XLSX.writeFile(wb, "SHOPIFY_ORDERS_WITHOUT_RETURNS.xlsx");
    }
  }

  function resetAll() {
    setFiles([null,null]); setData([null,null]); setResult(null); setError("");
    inputRefs.forEach(ref => { if(ref.current) ref.current.value = ""; });
  }

  const previewRows = useMemo(() => result?.type === "map" ? result.all.slice(0,5) : result?.cleaned.slice(0,5) || [], [result]);

  return <div className="app-shell">
    <header className="topbar">
      <div className="brand"><div className="brand-mark"><ArrowLeftRight size={19}/></div>
        <div><div className="brand-name">NOISES <span>TOOLS</span></div><div className="brand-caption">DATA WORKSPACE</div></div>
      </div>
      <div className="topbar-right"><span className="secure-dot"></span> Files stay in your browser</div>
    </header>

    <main className="main-content">
      <section className="hero">
        <div className="eyebrow"><Sparkles size={14}/> SIMPLE. FAST. ACCURATE.</div>
        <h1>Your data work,<br/><span>one workspace.</span></h1>
        <p>Map spreadsheets or remove return orders from your Shopify export. Choose a tool to get started.</p>
      </section>

      <section className="tool-switcher">
        <button className={`tool-tab ${mode==="map"?"active":""}`} onClick={()=>{setMode("map");resetResult();}}>
          <ArrowLeftRight size={18}/><span><strong>Excel Mapping</strong><small>Match and fetch data between files</small></span>
        </button>
        <button className={`tool-tab ${mode==="remove"?"active":""}`} onClick={()=>{setMode("remove");resetResult();}}>
          <FilterX size={18}/><span><strong>Remove Return Orders</strong><small>Exclude returns from Shopify orders</small></span>
        </button>
      </section>

      <section className="panel">
        <div className="section-heading">
          <div><div className="section-kicker">STEP 01</div>
            <h2>{mode==="map"?"Upload your mapping files":"Upload your returns and orders files"}</h2>
            <p>{mode==="map"?"File 1 contains the source key. File 2 contains the key and data to fetch.":"File 1 contains return REFNOs. File 2 contains your complete Shopify order export."}</p>
          </div><div className="heading-icon"><FileSpreadsheet size={21}/></div>
        </div>
        <div className="upload-grid">
          <UploadCard number="01" title={mode==="map"?"First file · Source":"First file · Return list"} subtitle={mode==="map"?"For example: Order ID and Tracking":"Contains REFNO values for returned orders"} file={files[0]} onFile={f=>handleFile(0,f)} inputRef={inputRefs[0]}/>
          <UploadCard number="02" title={mode==="map"?"Second file · Lookup":"Second file · Shopify orders"} subtitle={mode==="map"?"For example: Tracking and Status":"Complete Shopify order export with Name and order details"} file={files[1]} onFile={f=>handleFile(1,f)} inputRef={inputRefs[1]}/>
        </div>
        {loading && <div className="inline-status"><LoaderCircle className="spin" size={16}/> Reading spreadsheet…</div>}
        {ready && <div className="file-ready"><CheckCircle2 size={17}/> Both files loaded. {data[0].rows.length.toLocaleString()} rows in File 1 and {data[1].rows.length.toLocaleString()} rows in File 2.</div>}
      </section>

      <section className={`panel ${!ready?"panel-muted":""}`}>
        <div className="section-heading">
          <div><div className="section-kicker">STEP 02</div><h2>{mode==="map"?"Configure column mapping":"Choose the return matching columns"}</h2>
            <p>{mode==="map"?"Select the shared key and the column you want to fetch.":"Select REFNO in File 1 and the order identifier (usually Name) in the Shopify export."}</p>
          </div><div className="heading-icon">{mode==="map"?<ArrowLeftRight size={21}/>:<FilterX size={21}/>}</div>
        </div>
        {!ready ? <div className="empty-state"><Info size={18}/> Upload both files to inspect their headers and choose columns.</div> :
          mode==="map" ? <>
            <div className="mapping-grid">
              <div className="mapping-side"><div className="side-title"><span className="side-dot dot-one"></span> FILE 1 · {data[0].name}</div>
                <SelectField label="Matching column in File 1" value={mapKey1} onChange={setMapKey1} options={data[0].columns}/>
                <div className="column-list"><span>ALL COLUMNS FOUND</span>{data[0].columns.map(c=><div key={c}><span>{c}</span>{c===mapKey1&&<Check size={15}/>}</div>)}</div>
              </div>
              <div className="mapping-connector"><div className="connector-line"></div><div className="connector-icon"><ArrowLeftRight size={18}/></div><div className="connector-label">MATCH</div></div>
              <div className="mapping-side"><div className="side-title"><span className="side-dot dot-two"></span> FILE 2 · {data[1].name}</div>
                <SelectField label="Matching column in File 2" value={mapKey2} onChange={setMapKey2} options={data[1].columns}/>
                <SelectField label="Column to fetch from File 2" value={fetchColumn} onChange={setFetchColumn} options={data[1].columns}/>
                <div className="column-list"><span>ALL COLUMNS FOUND</span>{data[1].columns.map(c=><div key={c}><span>{c}</span>{c===mapKey2&&<small>KEY</small>}</div>)}</div>
              </div>
            </div>
            <div className="options-row">
              <div className="option-block"><div className="option-title">Matching rule</div><div className="radio-options">
                <label><input type="radio" checked={matchMode==="normalized"} onChange={()=>setMatchMode("normalized")}/> Flexible <small>Ignore spaces, hyphens & case</small></label>
                <label><input type="radio" checked={matchMode==="exact"} onChange={()=>setMatchMode("exact")}/> Exact match</label>
              </div></div>
              <div className="option-block"><div className="option-title">Duplicate keys in File 2</div><div className="radio-options">
                <label><input type="radio" checked={duplicateMode==="last"} onChange={()=>setDuplicateMode("last")}/> Use last record</label>
                <label><input type="radio" checked={duplicateMode==="first"} onChange={()=>setDuplicateMode("first")}/> Use first record</label>
              </div></div>
            </div>
            <div className="mapping-note"><Info size={16}/><span>All original columns are retained. File 2 columns are appended to File 1 in the output, with duplicate header names safely renamed.</span></div>
            <button className="primary-button" onClick={runMapping}><Sparkles size={17}/> Run mapping <ArrowRight size={17}/></button>
          </> : <>
            <div className="mapping-grid">
              <div className="mapping-side"><div className="side-title"><span className="side-dot dot-one"></span> FILE 1 · RETURNS</div>
                <SelectField label="Return reference column" value={returnKey} onChange={setReturnKey} options={data[0].columns} hint="Usually REFNO."/>
                <div className="column-list"><span>ALL COLUMNS FOUND</span>{data[0].columns.map(c=><div key={c}><span>{c}</span>{c===returnKey&&<Check size={15}/>}</div>)}</div>
              </div>
              <div className="mapping-connector"><div className="connector-line"></div><div className="connector-icon"><ArrowLeftRight size={18}/></div><div className="connector-label">REMOVE</div></div>
              <div className="mapping-side"><div className="side-title"><span className="side-dot dot-two"></span> FILE 2 · SHOPIFY ORDERS</div>
                <SelectField label="Order ID column" value={ordersKey} onChange={setOrdersKey} options={data[1].columns} hint="Shopify export usually uses Name, e.g. #1234."/>
                <div className="column-list"><span>ALL COLUMNS FOUND</span>{data[1].columns.map(c=><div key={c}><span>{c}</span>{c===ordersKey&&<small>ORDER ID</small>}</div>)}</div>
              </div>
            </div>
            <div className="mapping-note"><Info size={16}/><span>Every Shopify export row whose selected order ID matches a REFNO will be removed. If an order has multiple line-item rows, all rows for that order are removed. Rows with a blank order ID are kept safely.</span></div>
            <button className="primary-button" onClick={runReturnRemoval}><FilterX size={17}/> Remove return orders <ArrowRight size={17}/></button>
          </>
        }
      </section>

      {error&&<div className="error-banner"><AlertTriangle size={17}/>{error}</div>}

      {result&&<section className="panel results-panel">
        <div className="section-heading"><div><div className="section-kicker">STEP 03</div><h2>{result.type==="map"?"Your mapping results":"Return orders removed"}</h2><p>{result.type==="map"?"Review the matches and download your report.":"Review how many Shopify order rows were removed and download the cleaned export."}</p></div><div className="success-mark"><Check size={22}/></div></div>
        {result.type==="map" ? <>
          <div className="stats-grid">
            <div className="stat-card"><span>Total source rows</span><strong>{result.stats.total1.toLocaleString()}</strong><small>File 1</small></div>
            <div className="stat-card stat-green"><span>Matched</span><strong>{result.stats.matched.toLocaleString()}</strong><small>Key found in File 2</small></div>
            <div className="stat-card stat-amber"><span>Not found</span><strong>{result.stats.unmatched.toLocaleString()}</strong><small>No matching key</small></div>
            <div className="stat-card"><span>Match rate</span><strong>{result.stats.rate}%</strong><small>Of File 1 rows</small></div>
          </div>
          <div className="progress-wrap"><div className="progress-label"><span>Matching progress</span><strong>{result.stats.rate}%</strong></div><div className="progress-track"><div className="progress-fill" style={{width:`${result.stats.rate}%`}}/></div></div>
          <div className="quality-row"><div><strong>{result.stats.duplicateRowsFile2}</strong><span>Duplicate keys in File 2</span></div><div><strong>{result.stats.blankKeyFile1}</strong><span>Blank keys in File 1</span></div><div><strong>{result.stats.blankKeyFile2}</strong><span>Blank keys in File 2</span></div></div>
        </> : <>
          <div className="stats-grid">
            <div className="stat-card"><span>Shopify rows</span><strong>{result.stats.sourceRows.toLocaleString()}</strong><small>Original File 2</small></div>
            <div className="stat-card stat-green"><span>Rows removed</span><strong>{result.stats.removedRows.toLocaleString()}</strong><small>Return order rows</small></div>
            <div className="stat-card stat-amber"><span>Clean rows left</span><strong>{result.stats.cleanedRows.toLocaleString()}</strong><small>Retained in export</small></div>
            <div className="stat-card"><span>Return IDs found</span><strong>{result.stats.matchedReturnIds.toLocaleString()}</strong><small>Of {result.stats.uniqueReturnIds} unique IDs</small></div>
          </div>
          <div className="quality-row"><div><strong>{result.stats.notFoundReturnIds}</strong><span>REFNOs not found in Shopify</span></div><div><strong>{result.stats.blankRefRows}</strong><span>Blank REFNO rows</span></div><div><strong>{result.stats.blankOrderNameRows}</strong><span>Blank order IDs kept</span></div></div>
          {result.notFoundIds.length>0&&<div className="not-found-box"><strong>Return references not found in Shopify export</strong><p>{result.notFoundIds.slice(0,20).join(", ")}{result.notFoundIds.length>20?` … and ${result.notFoundIds.length-20} more`:""}</p></div>}
        </>}
        <div className="preview-heading"><div><h3>{result.type==="map"?"Mapped data preview":"Cleaned Shopify orders preview"}</h3><p>First 5 rows of the resulting data.</p></div><span className="preview-count">{previewRows.length} preview rows</span></div>
        <div className="table-scroll"><table><thead><tr>
          {(result.type==="map" ? [...data[0].columns, fetchColumn, "MAPPING_STATUS"].filter((c,i,a)=>a.indexOf(c)===i) : data[1].columns.slice(0,8)).map(c=><th key={c}>{c}</th>)}
        </tr></thead><tbody>{previewRows.map((row,i)=><tr key={i}>
          {(result.type==="map" ? [...data[0].columns, fetchColumn, "MAPPING_STATUS"].filter((c,j,a)=>a.indexOf(c)===j) : data[1].columns.slice(0,8)).map(c=>{
            const value=result.type==="map"?(c==="MAPPING_STATUS"?row[c]:(c===fetchColumn?row[result.names[c]]:row[c])):row[c];
            return <td key={c}>{c==="MAPPING_STATUS"?<span className={`status-pill ${value==="MATCHED"?"matched":"not-found"}`}>{value}</span>:String(value??"")}</td>;
          })}
        </tr>)}</tbody></table></div>
        <div className="download-row"><div className="download-copy"><div className="download-icon"><Download size={20}/></div><div><strong>{result.type==="map"?"Mapping report is ready":"Cleaned Shopify export is ready"}</strong><span>{result.type==="map"?"Matched · Unmatched · All Data · Summary":"Cleaned Orders · Removed Returns · Matched IDs · Not Found IDs · Summary"}</span></div></div>
          <button className="primary-button download-button" onClick={exportReport}><Download size={17}/> Download Excel report</button></div>
        <button className="reset-button" onClick={resetAll}><RefreshCw size={15}/> Start a new task</button>
      </section>}

      <footer><div><ShieldCheck size={15}/> Your spreadsheets are processed locally in this browser. They are not uploaded to a server.</div><span>NOISES TOOLS · DATA WORKSPACE</span></footer>
    </main>
  </div>;
}
export default App;
