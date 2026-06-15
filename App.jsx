import React, { useState, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

/* ------------------------------------------------------------------ *
 *  Flat File Pre-Flight
 *  A bench for inspecting an Amazon Flat File before it crosses a
 *  marketplace border. It does not rewrite the file — the macro-safe
 *  rebuild + enum mapping happens in the Python pipeline. This tool
 *  catches the wrong-template mistake, reads the manifest, and hands
 *  you a clean summary to pass along.
 * ------------------------------------------------------------------ */

const MARKETPLACES = {
  A1PA6795UKMFR9: { country: "Germany", domain: "amazon.de", code: "DE", lang: "de_DE" },
  A1805IZSGTT6HS: { country: "Netherlands", domain: "amazon.nl", code: "NL", lang: "nl_NL" },
  A13V1IB3VIYZZH: { country: "France", domain: "amazon.fr", code: "FR", lang: "fr_FR" },
  APJ6JRA9NG5V4: { country: "Italy", domain: "amazon.it", code: "IT", lang: "it_IT" },
  A1RKKUPIHCS9HS: { country: "Spain", domain: "amazon.es", code: "ES", lang: "es_ES" },
  A2NODRKZP88ZB9: { country: "Sweden", domain: "amazon.se", code: "SE", lang: "sv_SE" },
  A1C3SOZRARQ6R3: { country: "Poland", domain: "amazon.pl", code: "PL", lang: "pl_PL" },
  AMEN7PMS3EDWL: { country: "Belgium", domain: "amazon.com.be", code: "BE", lang: "nl_BE" },
};

const LANG_LABEL = {
  de_DE: "German", nl_NL: "Dutch", nl_BE: "Dutch (BE)", fr_BE: "French (BE)",
  fr_FR: "French", it_IT: "Italian", es_ES: "Spanish", sv_SE: "Swedish",
  pl_PL: "Polish", en_GB: "English", en_US: "English",
};

// Target options keyed to the operator's own country codes
const TARGETS = [
  { id: "DE", mkt: "DE", lang: "de_DE", label: "Germany — German (de_DE)" },
  { id: "NL", mkt: "NL", lang: "nl_NL", label: "Netherlands — Dutch (nl_NL)" },
  { id: "BE_nl", mkt: "BE", lang: "nl_BE", label: "Belgium — Dutch (nl_BE)" },
  { id: "BE_fr", mkt: "BE", lang: "fr_BE", label: "Belgium — French (fr_BE)" },
  { id: "FR", mkt: "FR", lang: "fr_FR", label: "France — French (fr_FR)" },
  { id: "IT", mkt: "IT", lang: "it_IT", label: "Italy — Italian (it_IT)" },
  { id: "ES", mkt: "ES", lang: "es_ES", label: "Spain — Spanish (es_ES)" },
  { id: "SV", mkt: "SE", lang: "sv_SE", label: "Sweden — Swedish (sv_SE)" },
  { id: "PL", mkt: "PL", lang: "pl_PL", label: "Poland — Polish (pl_PL)" },
];

const SRC_LANGS = [
  "German", "Dutch", "French", "Italian", "Spanish", "Swedish", "Polish", "English",
];

// Free-text attribute keys that get translated
const FREE_TEXT_KEYS = [
  "item_name", "product_description", "bullet_point", "generic_keyword",
  "short_product_description", "specific_uses_for_product",
];

// Substrings that mark a dropdown / enum-constrained field
const ENUM_HINTS = [
  "record_action", "parentage_level", "condition_type", "fulfillment_channel_code",
  "country_of_origin", ".unit", "color", "lifestyle", "product_benefit",
  "batteries_required", "batteries_included", "cell_composition", "num_batteries",
  ".type", "packaging", "supplier_declared_dg_hz", "is_heat_sensitive",
  "is_expiration", "hair_type", "power_source", "target_gender", "material_type",
  "variation_theme", "battery_installation", "has_multiple_battery",
  "contains_battery", "has_less_than", "is_assembly_required",
];

// Language sniffer markers
const SNIFF = {
  German: { words: /\b(und|für|mit|der|die|das|nicht|werden|wird|eine|ein|sie|auch|sich)\b/g, dia: /[äöüß]/g },
  Dutch: { words: /\b(en|voor|met|het|een|niet|wordt|zijn|van|op|deze|ook|naar)\b/g, dia: /\bij\b/g },
  French: { words: /\b(et|pour|avec|les|des|une|est|sur|aux|cette|dans|plus)\b/g, dia: /[àâçéèêëîïôûù]/g },
  Italian: { words: /\b(e|per|con|della|delle|che|sono|una|gli|nel|alla|più)\b/g, dia: /[àèéìòù]/g },
  Spanish: { words: /\b(y|para|con|los|las|una|del|que|por|más|este|como)\b/g, dia: /[áíóúñ¿¡]/g },
  Swedish: { words: /\b(och|för|med|den|det|ett|inte|som|till|av|kan|en)\b/g, dia: /[åäö]/g },
  Polish: { words: /\b(i|dla|na|nie|jest|oraz|do|to|się|przez|lub)\b/g, dia: /[ąćęłńóśźż]/g },
  English: { words: /\b(and|for|with|the|of|to|is|are|this|your)\b/g, dia: /zzzzz/g },
};

const cellStr = (ws, r, c) => {
  const addr = XLSX.utils.encode_cell({ r, c });
  const cell = ws[addr];
  if (!cell) return "";
  const v = cell.w != null ? cell.w : cell.v;
  return v == null ? "" : String(v);
};

function analyze(wb) {
  // 1. Find the template sheet — the one carrying the attribute row
  let sheetName = null, attrRow = -1, ws = null;
  for (const name of wb.SheetNames) {
    const s = wb.Sheets[name];
    if (!s["!ref"]) continue;
    const rng = XLSX.utils.decode_range(s["!ref"]);
    const maxC = Math.min(rng.e.c, 80);
    let best = -1, bestScore = 0;
    for (let r = rng.s.r; r <= Math.min(rng.s.r + 6, rng.e.r); r++) {
      let score = 0;
      for (let c = rng.s.c; c <= maxC; c++) {
        const v = cellStr(s, r, c);
        if (/\[marketplace_id=/.test(v)) score++;
        if (/::record_action|_sku#1\.value|#1\.value/.test(v)) score++;
      }
      if (score > bestScore) { bestScore = score; best = r; }
    }
    if (bestScore > 2 && bestScore > 0) { sheetName = name; attrRow = best; ws = s; break; }
  }
  if (!ws) return { ok: false };

  const rng = XLSX.utils.decode_range(ws["!ref"]);
  const headerRow = attrRow - 1; // localized field labels sit one row above

  // 2. Marketplace + language tag from the attribute row
  let mkt = null, langTag = null;
  for (let c = rng.s.c; c <= rng.e.c; c++) {
    const v = cellStr(ws, attrRow, c);
    const m = v.match(/marketplace_id=([A-Z0-9]+)/);
    if (m && !mkt) mkt = m[1];
    const l = v.match(/language_tag=([a-z]{2}_[A-Z]{2})/);
    if (l && !langTag) langTag = l[1];
  }

  // 3. Example row ("ABC123") → data starts the row after it
  let exampleRow = -1;
  for (let r = attrRow; r <= Math.min(attrRow + 3, rng.e.r); r++) {
    if (/ABC123/i.test(cellStr(ws, r, rng.s.c))) { exampleRow = r; break; }
  }
  const dataStart = (exampleRow >= 0 ? exampleRow : attrRow) + 1;

  let dataEnd = dataStart - 1;
  for (let r = dataStart; r <= rng.e.r; r++) {
    if (cellStr(ws, r, rng.s.c).trim() !== "") dataEnd = r; else break;
  }
  const productCount = Math.max(0, dataEnd - dataStart + 1);

  // 4. Classify populated columns across the data rows
  const freeText = [], enums = [], textBlob = [];
  const fieldCounts = {};
  for (let c = rng.s.c; c <= rng.e.c; c++) {
    let populated = false, sample = "";
    for (let r = dataStart; r <= dataEnd; r++) {
      const v = cellStr(ws, r, c);
      if (v.trim() !== "") { populated = true; if (!sample) sample = v; }
    }
    if (!populated) continue;
    const key = cellStr(ws, attrRow, c);
    const label = cellStr(ws, headerRow, c) || key.split("[")[0];
    const baseKey = key.split("[")[0].replace(/#?\d*\.value$/, "");

    const isFree = FREE_TEXT_KEYS.some((k) => key.includes(k));
    const isEnum = !isFree && ENUM_HINTS.some((k) => key.includes(k));

    if (isFree) {
      const root = FREE_TEXT_KEYS.find((k) => key.includes(k));
      fieldCounts[root] = (fieldCounts[root] || 0) + 1;
      freeText.push({ col: c + 1, label, key: root, sample });
      for (let r = dataStart; r <= dataEnd; r++) {
        const v = cellStr(ws, r, c);
        if (v) textBlob.push(v);
      }
    } else if (isEnum) {
      enums.push({ col: c + 1, label, key: baseKey, sample });
    }
  }

  // 5. Sniff the source language from the free-text content
  const blob = textBlob.join(" \n ").toLowerCase().slice(0, 8000);
  let srcGuess = "Unknown", topScore = 0;
  const scores = {};
  for (const [lang, m] of Object.entries(SNIFF)) {
    const w = (blob.match(m.words) || []).length;
    const d = (blob.match(m.dia) || []).length;
    const score = w + d * 2;
    scores[lang] = score;
    if (score > topScore) { topScore = score; srcGuess = lang; }
  }

  return {
    ok: true,
    sheetName, mkt, marketplace: mkt ? MARKETPLACES[mkt] : null,
    langTag, dataStart: dataStart + 1, dataEnd: dataEnd + 1, productCount,
    freeText, enums, fieldCounts, srcGuess, scores,
  };
}

const FT_NAMES = {
  item_name: "Title",
  product_description: "Description",
  bullet_point: "Bullet point",
  generic_keyword: "Search keywords",
  short_product_description: "Short description",
  specific_uses_for_product: "Specific uses",
};

export default function App() {
  const [analysis, setAnalysis] = useState(null);
  const [fileName, setFileName] = useState("");
  const [target, setTarget] = useState("");
  const [srcOverride, setSrcOverride] = useState("");
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState("");
  const [drag, setDrag] = useState(false);
  const [showSummary, setShowSummary] = useState(false);
  const [copied, setCopied] = useState(false);
  const inputRef = useRef(null);

  const handleFile = useCallback((file) => {
    if (!file) return;
    if (!/\.(xlsx|xlsm)$/i.test(file.name)) {
      setErr("That isn't a flat file. Drop an .xlsx or .xlsm template.");
      return;
    }
    setErr(""); setBusy(true); setFileName(file.name); setAnalysis(null); setSrcOverride("");
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
        const res = analyze(wb);
        if (!res.ok) {
          setErr("No template sheet found. This file has no attribute row with a marketplace_id — check it's the real category template.");
          setAnalysis(null);
        } else {
          setAnalysis(res);
        }
      } catch (ex) {
        setErr("Couldn't read that file. It may be corrupt or password-protected.");
      } finally {
        setBusy(false);
      }
    };
    reader.onerror = () => { setErr("The file couldn't be opened."); setBusy(false); };
    reader.readAsArrayBuffer(file);
  }, []);

  const onDrop = (e) => {
    e.preventDefault(); setDrag(false);
    handleFile(e.dataTransfer.files?.[0]);
  };

  // Clearance verdict
  const tgt = TARGETS.find((t) => t.id === target);
  let verdict = null;
  if (analysis && tgt) {
    const fileCode = analysis.marketplace?.code;
    if (!fileCode) {
      verdict = { state: "check", title: "Unrecognised marketplace", detail: `Couldn't match ${analysis.mkt} to a known store. Confirm this is the ${tgt.label.split(" —")[0]} template by hand.` };
    } else if (fileCode !== tgt.mkt) {
      verdict = { state: "hold", title: "Template mismatch", detail: `This is the ${analysis.marketplace.country} template (${analysis.marketplace.domain}). You're translating into ${tgt.label.split(" —")[0]}. Submitting ${tgt.label.split("— ")[1]} data in this template will be rejected — load the ${tgt.label.split(" —")[0]} template instead.` };
    } else {
      verdict = { state: "cleared", title: "Cleared for submission", detail: `Correct ${analysis.marketplace.country} template for your target. Free text gets translated; dropdowns map to this template's own valid values.` };
    }
  }

  const srcLang = srcOverride || analysis?.srcGuess;
  const sameLang = analysis && tgt && LANG_LABEL[tgt.lang]?.split(" ")[0] === srcLang;

  const ftRows = analysis
    ? Object.entries(analysis.fieldCounts).map(([k, n]) => ({
        name: FT_NAMES[k] || k, n,
      }))
    : [];

  const buildSummary = () => {
    if (!analysis) return "";
    const L = [];
    L.push("AMAZON FLAT FILE — TRANSLATION JOB");
    L.push("===================================");
    L.push(`File                 : ${fileName}`);
    if (analysis.marketplace) {
      L.push(`Destination template : ${analysis.marketplace.country} · ${analysis.marketplace.domain} · ${analysis.langTag || analysis.marketplace.lang}`);
    } else {
      L.push(`Destination template : ${analysis.mkt || "unknown"} · ${analysis.langTag || "?"}`);
    }
    L.push(`Template sheet       : ${analysis.sheetName}`);
    L.push(`Source language      : ${srcLang}${srcOverride ? " (set)" : " (detected)"}`);
    L.push(`Target language      : ${tgt ? tgt.label : "— not chosen —"}`);
    if (verdict) L.push(`Status               : ${verdict.state === "cleared" ? "OK — correct template" : verdict.state === "hold" ? "BLOCKED — " + verdict.title : "CHECK — " + verdict.title}`);
    L.push("");
    L.push(`Data rows            : ${analysis.dataStart}-${analysis.dataEnd}  (${analysis.productCount} product${analysis.productCount === 1 ? "" : "s"})`);
    L.push(`Fields to translate  : ${analysis.freeText.length}`);
    ftRows.forEach((f) => L.push(`   • ${f.name}${f.n > 1 ? ` ×${f.n}` : ""}`));
    L.push(`Enum fields to map   : ${analysis.enums.length}  (to this template's valid values)`);
    L.push("");
    L.push("Rules:");
    L.push("   • Preserve macros / formulas / formatting");
    L.push("   • Leave English codes, EANs, URLs, brand names untouched");
    L.push("   • Map dropdowns to target template's own valid values");
    L.push("   • Strip leftover machine-translation credits");
    L.push("   • Verify: no source-language text left + every enum validates");
    return L.join("\n");
  };

  const copySummary = async () => {
    try {
      await navigator.clipboard.writeText(buildSummary());
      setCopied(true); setTimeout(() => setCopied(false), 1800);
    } catch { /* clipboard blocked */ }
  };

  const reset = () => { setAnalysis(null); setFileName(""); setErr(""); setSrcOverride(""); };

  return (
    <div className="ff-root">
      <style>{CSS}</style>

      <div className="ff-banner">
        <strong>Inspection tool.</strong> This reads and checks a flat file in your browser — files are never uploaded anywhere. It does not produce the final translated file; a green “Cleared” means the template is right, not that a translation is done.
      </div>

      <header className="ff-head">
        <div className="ff-mark">
          <span className="ff-mark-glyph">⤧</span>
          <span className="ff-mark-rule" />
        </div>
        <div>
          <h1 className="ff-title">Flat File Pre-Flight</h1>
          <p className="ff-sub">Inspect a flat file before it crosses a marketplace border</p>
        </div>
      </header>

      {/* Language pair bar */}
      <section className="ff-pair">
        <div className="ff-pair-cell">
          <label className="ff-eyebrow">From — source language</label>
          <select
            className="ff-select"
            value={srcOverride}
            onChange={(e) => setSrcOverride(e.target.value)}
          >
            <option value="">
              {analysis ? `Detected: ${analysis.srcGuess}` : "Detected from file"}
            </option>
            {SRC_LANGS.map((l) => <option key={l} value={l}>{l}</option>)}
          </select>
        </div>
        <div className="ff-pair-arrow">→</div>
        <div className="ff-pair-cell">
          <label className="ff-eyebrow">To — target marketplace</label>
          <select
            className="ff-select"
            value={target}
            onChange={(e) => setTarget(e.target.value)}
          >
            <option value="">Choose a target…</option>
            {TARGETS.map((t) => <option key={t.id} value={t.id}>{t.label}</option>)}
          </select>
        </div>
      </section>

      {/* Drop zone */}
      {!analysis && (
        <section
          className={`ff-drop${drag ? " ff-drop-on" : ""}${busy ? " ff-drop-busy" : ""}`}
          onDragOver={(e) => { e.preventDefault(); setDrag(true); }}
          onDragLeave={() => setDrag(false)}
          onDrop={onDrop}
          onClick={() => inputRef.current?.click()}
          role="button"
          tabIndex={0}
          onKeyDown={(e) => (e.key === "Enter" || e.key === " ") && inputRef.current?.click()}
        >
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx,.xlsm"
            style={{ display: "none" }}
            onChange={(e) => handleFile(e.target.files?.[0])}
          />
          {busy ? (
            <div className="ff-scan">
              <span className="ff-scan-bar" />
              <p>Reading manifest…</p>
            </div>
          ) : (
            <>
              <div className="ff-drop-glyph">⌧</div>
              <p className="ff-drop-main">Drop a flat file here</p>
              <p className="ff-drop-hint">.xlsx or .xlsm · or click to browse</p>
            </>
          )}
        </section>
      )}

      {err && <div className="ff-err">{err}</div>}

      {/* Results */}
      {analysis && (
        <section className="ff-results">
          {/* Clearance stamp */}
          {verdict ? (
            <div className={`ff-stamp ff-stamp-${verdict.state}`} key={verdict.state}>
              <div className="ff-stamp-badge">
                {verdict.state === "cleared" ? "CLEARED" : verdict.state === "hold" ? "HOLD" : "CHECK"}
              </div>
              <div className="ff-stamp-body">
                <strong>{verdict.title}</strong>
                <span>{verdict.detail}</span>
              </div>
            </div>
          ) : (
            <div className="ff-stamp ff-stamp-idle">
              <div className="ff-stamp-badge">···</div>
              <div className="ff-stamp-body">
                <strong>Pick a target to run clearance</strong>
                <span>Choose the destination marketplace above and I'll check this is the right template.</span>
              </div>
            </div>
          )}

          {sameLang && (
            <div className="ff-note">
              Heads up — the source content already looks like {srcLang}. If the target is the same language, there's nothing to translate.
            </div>
          )}

          {/* Manifest */}
          <div className="ff-grid">
            <Card label="Destination template">
              {analysis.marketplace ? (
                <>
                  <div className="ff-big">{analysis.marketplace.country}</div>
                  <div className="ff-mono">{analysis.marketplace.domain} · {analysis.langTag || analysis.marketplace.lang}</div>
                </>
              ) : (
                <>
                  <div className="ff-big">Unknown</div>
                  <div className="ff-mono">{analysis.mkt}</div>
                </>
              )}
            </Card>
            <Card label="Template sheet">
              <div className="ff-big">{analysis.sheetName}</div>
              <div className="ff-mono">data rows {analysis.dataStart}–{analysis.dataEnd}</div>
            </Card>
            <Card label="Products">
              <div className="ff-big">{analysis.productCount}</div>
              <div className="ff-mono">{analysis.freeText.length} text · {analysis.enums.length} enum fields</div>
            </Card>
            <Card label="Source language">
              <div className="ff-big">{srcLang}</div>
              <div className="ff-mono">{srcOverride ? "set manually" : "detected from content"}</div>
            </Card>
          </div>

          {/* Field lists */}
          <div className="ff-fields">
            <div className="ff-field-col">
              <h3 className="ff-h3"><span className="ff-dot ff-dot-tr" />Translate — free text</h3>
              <ul className="ff-list">
                {ftRows.length ? ftRows.map((f) => (
                  <li key={f.name}><span>{f.name}</span>{f.n > 1 && <em>×{f.n}</em>}</li>
                )) : <li className="ff-empty">No free-text fields found</li>}
              </ul>
            </div>
            <div className="ff-field-col">
              <h3 className="ff-h3"><span className="ff-dot ff-dot-en" />Map — dropdown values</h3>
              <ul className="ff-list ff-list-mono">
                {analysis.enums.length ? analysis.enums.map((e) => (
                  <li key={e.col}><span>{e.label}</span><em>{e.sample.slice(0, 22)}</em></li>
                )) : <li className="ff-empty">No enum fields detected</li>}
              </ul>
            </div>
          </div>

          <div className="ff-actions">
            <button className="ff-btn ff-btn-primary" onClick={() => setShowSummary(true)}>
              View summary
            </button>
            <button className="ff-btn ff-btn-ghost" onClick={reset}>
              Inspect another file
            </button>
            <span className="ff-filetag">{fileName}</span>
          </div>
        </section>
      )}

      {/* Summary modal */}
      {showSummary && analysis && (
        <div className="ff-modal" onClick={() => setShowSummary(false)}>
          <div className="ff-sheet" onClick={(e) => e.stopPropagation()}>
            <div className="ff-sheet-head">
              <h2>Job summary</h2>
              <button className="ff-x" onClick={() => setShowSummary(false)}>✕</button>
            </div>
            <pre className="ff-summary">{buildSummary()}</pre>
            <div className="ff-sheet-actions">
              <button className="ff-btn ff-btn-primary" onClick={copySummary}>
                {copied ? "Copied" : "Copy summary"}
              </button>
              <span className="ff-hint-sm">Paste this with the file when you send the job over.</span>
            </div>
          </div>
        </div>
      )}

      <footer className="ff-foot">
        This bench reads and checks — it doesn't rewrite the file. The macro-safe rebuild,
        enum mapping, and translation run in the pipeline once you send the file and this summary.
      </footer>
    </div>
  );
}

function Card({ label, children }) {
  return (
    <div className="ff-card">
      <span className="ff-card-label">{label}</span>
      {children}
    </div>
  );
}

const CSS = `
@import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;600;700&family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;500&display=swap');

.ff-root{
  --paper:#EAEDF2; --card:#FCFDFE; --ink:#16203A; --soft:#56607C; --line:#D3D9E3;
  --brand:#2C3FB8; --brand-ink:#1B277A; --cleared:#157A4B; --check:#A96A09; --blocked:#B5332B;
  font-family:'Inter',system-ui,sans-serif; color:var(--ink);
  background:var(--paper); min-height:100%; padding:28px 22px 60px; box-sizing:border-box;
  max-width:920px; margin:0 auto;
}
*,*::before,*::after{box-sizing:border-box;}

.ff-banner{background:#F1F3FB;border:1px solid #C8D0EE;color:#2B3556;border-radius:11px;
  padding:11px 15px;font-size:13px;line-height:1.5;margin-bottom:20px;}
.ff-banner strong{color:var(--brand-ink);}
.ff-head{display:flex;align-items:center;gap:16px;margin-bottom:26px;}
.ff-mark{display:flex;flex-direction:column;align-items:center;gap:5px;}
.ff-mark-glyph{font-size:30px;line-height:1;color:var(--brand);transform:rotate(0deg);}
.ff-mark-rule{width:34px;height:3px;background:var(--ink);border-radius:2px;}
.ff-title{font-family:'Space Grotesk',sans-serif;font-weight:700;font-size:30px;letter-spacing:-.02em;margin:0;line-height:1;}
.ff-sub{margin:5px 0 0;color:var(--soft);font-size:14px;}

.ff-pair{display:grid;grid-template-columns:1fr auto 1fr;align-items:end;gap:14px;
  background:var(--card);border:1px solid var(--line);border-radius:14px;padding:16px 18px;margin-bottom:18px;}
.ff-pair-arrow{font-family:'Space Grotesk';font-size:22px;color:var(--brand);padding-bottom:9px;}
.ff-eyebrow{display:block;font-size:11px;font-weight:600;letter-spacing:.08em;text-transform:uppercase;color:var(--soft);margin-bottom:7px;}
.ff-select{width:100%;font-family:'Inter';font-size:14px;color:var(--ink);background:#fff;
  border:1px solid var(--line);border-radius:9px;padding:10px 11px;appearance:none;cursor:pointer;
  background-image:url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 12 12'><path d='M2 4l4 4 4-4' stroke='%2356607C' stroke-width='1.6' fill='none' stroke-linecap='round'/></svg>");
  background-repeat:no-repeat;background-position:right 11px center;padding-right:30px;}
.ff-select:focus{outline:2px solid var(--brand);outline-offset:1px;border-color:var(--brand);}

.ff-drop{background:var(--card);border:2px dashed var(--line);border-radius:16px;padding:54px 24px;
  text-align:center;cursor:pointer;transition:border-color .15s,background .15s;}
.ff-drop:hover,.ff-drop:focus-visible{border-color:var(--brand);outline:none;}
.ff-drop-on{border-color:var(--brand);background:#F1F3FB;}
.ff-drop-busy{cursor:progress;}
.ff-drop-glyph{font-size:40px;color:var(--brand);line-height:1;margin-bottom:12px;}
.ff-drop-main{font-family:'Space Grotesk';font-weight:600;font-size:19px;margin:0 0 4px;}
.ff-drop-hint{color:var(--soft);font-size:13px;margin:0;}
.ff-scan p{color:var(--soft);font-size:14px;margin:14px 0 0;}
.ff-scan-bar{display:block;width:160px;height:4px;margin:0 auto;border-radius:3px;overflow:hidden;
  background:var(--line);position:relative;}
.ff-scan-bar::after{content:"";position:absolute;left:-40%;top:0;height:100%;width:40%;background:var(--brand);
  animation:ffscan 1s ease-in-out infinite;}
@keyframes ffscan{0%{left:-40%;}100%{left:100%;}}

.ff-err{margin-top:14px;background:#FBEDEC;border:1px solid #E7C4C1;color:var(--blocked);
  border-radius:11px;padding:13px 15px;font-size:14px;font-weight:500;}

.ff-results{margin-top:4px;}
.ff-stamp{display:flex;gap:16px;align-items:center;border-radius:14px;padding:16px 18px;margin-bottom:16px;
  border:1px solid var(--line);background:var(--card);animation:ffthunk .26s cubic-bezier(.2,1.3,.4,1);}
@keyframes ffthunk{0%{transform:scale(.94) rotate(-1.4deg);opacity:0;}100%{transform:scale(1) rotate(0);opacity:1;}}
.ff-stamp-badge{font-family:'Space Grotesk';font-weight:700;font-size:15px;letter-spacing:.12em;
  border:2.5px solid currentColor;border-radius:9px;padding:9px 13px;transform:rotate(-3deg);white-space:nowrap;}
.ff-stamp-body{display:flex;flex-direction:column;gap:3px;}
.ff-stamp-body strong{font-family:'Space Grotesk';font-size:16px;}
.ff-stamp-body span{font-size:13.5px;color:var(--soft);line-height:1.45;}
.ff-stamp-cleared{color:var(--cleared);background:#EEF6F1;border-color:#BFE0CD;}
.ff-stamp-hold{color:var(--blocked);background:#FBEDEC;border-color:#E7C4C1;}
.ff-stamp-check{color:var(--check);background:#FBF3E6;border-color:#EAD6AE;}
.ff-stamp-idle{color:var(--soft);}
.ff-stamp-idle .ff-stamp-badge{color:var(--soft);}
.ff-stamp-cleared .ff-stamp-body strong,.ff-stamp-hold .ff-stamp-body strong,.ff-stamp-check .ff-stamp-body strong{color:var(--ink);}

.ff-note{background:#FBF3E6;border:1px solid #EAD6AE;color:#7A4E08;border-radius:11px;
  padding:11px 14px;font-size:13.5px;margin-bottom:16px;}

.ff-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:18px;}
.ff-card{background:var(--card);border:1px solid var(--line);border-radius:13px;padding:14px 15px;}
.ff-card-label{display:block;font-size:11px;font-weight:600;letter-spacing:.07em;text-transform:uppercase;
  color:var(--soft);margin-bottom:9px;}
.ff-big{font-family:'Space Grotesk';font-weight:700;font-size:21px;line-height:1.1;letter-spacing:-.01em;}
.ff-mono{font-family:'JetBrains Mono',monospace;font-size:11.5px;color:var(--soft);margin-top:5px;word-break:break-word;}

.ff-fields{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-bottom:20px;}
.ff-field-col{background:var(--card);border:1px solid var(--line);border-radius:13px;padding:15px 16px;}
.ff-h3{display:flex;align-items:center;gap:8px;font-family:'Space Grotesk';font-size:14px;font-weight:600;
  margin:0 0 11px;}
.ff-dot{width:9px;height:9px;border-radius:50%;display:inline-block;}
.ff-dot-tr{background:var(--brand);}
.ff-dot-en{background:var(--check);}
.ff-list{list-style:none;margin:0;padding:0;}
.ff-list li{display:flex;justify-content:space-between;gap:10px;align-items:baseline;
  padding:7px 0;border-bottom:1px solid #EDF0F5;font-size:14px;}
.ff-list li:last-child{border-bottom:none;}
.ff-list em{font-style:normal;color:var(--soft);font-size:12px;font-family:'JetBrains Mono',monospace;}
.ff-list-mono span{font-size:13px;}
.ff-empty{color:var(--soft);font-style:italic;}

.ff-actions{display:flex;align-items:center;gap:11px;flex-wrap:wrap;}
.ff-btn{font-family:'Space Grotesk';font-weight:600;font-size:14px;border-radius:10px;padding:11px 18px;
  cursor:pointer;border:1px solid transparent;transition:transform .1s,background .15s;}
.ff-btn:active{transform:translateY(1px);}
.ff-btn-primary{background:var(--brand);color:#fff;}
.ff-btn-primary:hover{background:var(--brand-ink);}
.ff-btn-ghost{background:transparent;color:var(--ink);border-color:var(--line);}
.ff-btn-ghost:hover{border-color:var(--soft);}
.ff-filetag{font-family:'JetBrains Mono',monospace;font-size:12px;color:var(--soft);margin-left:auto;}

.ff-modal{position:fixed;inset:0;background:rgba(16,22,40,.42);display:flex;align-items:center;
  justify-content:center;padding:20px;z-index:50;animation:fffade .15s ease;}
@keyframes fffade{from{opacity:0;}to{opacity:1;}}
.ff-sheet{background:#fff;border-radius:16px;max-width:560px;width:100%;max-height:86vh;overflow:auto;
  box-shadow:0 24px 60px rgba(16,22,40,.28);animation:ffrise .2s cubic-bezier(.2,1,.4,1);}
@keyframes ffrise{from{transform:translateY(12px);opacity:0;}to{transform:translateY(0);opacity:1;}}
.ff-sheet-head{display:flex;justify-content:space-between;align-items:center;padding:18px 20px 0;}
.ff-sheet-head h2{font-family:'Space Grotesk';font-size:18px;margin:0;}
.ff-x{background:none;border:none;font-size:16px;color:var(--soft);cursor:pointer;padding:4px;border-radius:6px;}
.ff-x:hover{background:#F1F3F7;color:var(--ink);}
.ff-summary{font-family:'JetBrains Mono',monospace;font-size:12.5px;line-height:1.65;color:var(--ink);
  background:#F6F8FB;border:1px solid var(--line);border-radius:11px;margin:16px 20px;padding:16px;
  white-space:pre-wrap;word-break:break-word;}
.ff-sheet-actions{display:flex;align-items:center;gap:12px;padding:0 20px 20px;flex-wrap:wrap;}
.ff-hint-sm{font-size:12.5px;color:var(--soft);}

.ff-foot{margin-top:30px;padding-top:16px;border-top:1px solid var(--line);
  font-size:12.5px;color:var(--soft);line-height:1.55;}

@media (max-width:680px){
  .ff-pair{grid-template-columns:1fr;}
  .ff-pair-arrow{display:none;}
  .ff-grid{grid-template-columns:1fr 1fr;}
  .ff-fields{grid-template-columns:1fr;}
}
@media (prefers-reduced-motion:reduce){
  .ff-stamp,.ff-sheet,.ff-modal,.ff-scan-bar::after{animation:none;}
}
`;
