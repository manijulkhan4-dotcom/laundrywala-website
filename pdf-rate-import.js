import { initializeApp, getApps } from "https://www.gstatic.com/firebasejs/11.10.0/firebase-app.js";
import { getAuth, onAuthStateChanged } from "https://www.gstatic.com/firebasejs/11.10.0/firebase-auth.js";
import { getFirestore, doc, getDoc, setDoc } from "https://www.gstatic.com/firebasejs/11.10.0/firebase-firestore.js";
import * as pdfjsLib from "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.min.mjs";
import * as XLSX from "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/+esm";

const firebaseConfig = {
  apiKey: "AIzaSyCJb5pmI_f_vMvF9OCSJnJhIhRveiV-75o",
  authDomain: "laundrywala-4e98a.firebaseapp.com",
  projectId: "laundrywala-4e98a",
  storageBucket: "laundrywala-4e98a.firebasestorage.app",
  messagingSenderId: "302721522136",
  appId: "1:302721522136:web:a29f529faca8686e4f3aad"
};
const OWNER = "laundrywala.hinjawadi@gmail.com";
const app = getApps().find(a => a.name === "[DEFAULT]") || initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);
const catalogRef = doc(db, "catalog", "items");
pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.worker.min.mjs";

const esc = value => String(value == null ? "" : value).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const normalize = value => String(value || "").toLowerCase().normalize("NFKD").replace(/[\u0300-\u036f]/g, "").replace(/&/g, " and ").replace(/[^a-z0-9]/g, "");
let signedOwner = false;
let pendingChanges = [];
let currentFileName = "";

function mount() {
  const tools = document.getElementById("owner-tools");
  const status = document.getElementById("owner-status");
  if (!tools || !status || document.getElementById("lw-pdf-import")) return;
  const panel = document.createElement("section");
  panel.id = "lw-pdf-import";
  panel.style.cssText = "border:1px solid #d9e3ee;border-radius:14px;padding:18px;margin:20px 0;background:#f7f9fc";
  panel.innerHTML = '<h3 style="margin:0 0 6px;color:#082b50">Update prices from a rate card</h3>' +
    '<p style="margin:0 0 14px;color:#63758a">Choose a separate file option. Review extracted prices before approving any change.</p>' +
    '<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:12px">' +
    [['PDF','application/pdf,.pdf'],['Excel','.xlsx,.xls'],['Word','.docx'],['Image','.jpg,.jpeg,.png']].map(([label,accept],i)=>'<div style="background:#fff;border:1px solid #ccd7e2;border-radius:10px;padding:12px"><b>'+label+' Upload</b><input id="lw-rate-file-'+i+'" type="file" accept="'+accept+'" style="display:block;width:100%;margin:10px 0"><button type="button" data-read-format="'+i+'">Read '+label+' & Compare</button></div>').join('') +
    '</div><div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:14px"><button id="lw-approve-pdf" type="button" disabled style="background:#147a43">Approve & Update Website</button></div>' +
    '<p id="lw-pdf-status" role="status" aria-live="polite" style="font-weight:700;margin:12px 0;color:#082b50">Only the authorised owner can use this tool. No changes are published until you approve.</p>' +
    '<div id="lw-pdf-summary"></div><div id="lw-pdf-preview" style="overflow-x:auto"></div>' +
    '<p style="font-size:12px;color:#63758a;margin:12px 0 0">Image OCR may misread text. Check every row carefully before approval.</p>';
  status.insertAdjacentElement("afterend", panel);
  panel.querySelectorAll('[data-read-format]').forEach(button => button.addEventListener("click", () => readRateFile(Number(button.dataset.readFormat))));
  document.getElementById("lw-approve-pdf").addEventListener("click", approveChanges);
}

function setStatus(message, isError) {
  const node = document.getElementById("lw-pdf-status");
  if (node) {
    node.textContent = message;
    node.style.color = isError ? "#a12a32" : "#082b50";
  }
}
function getCatalogItems(data) {
  const raw = data && Array.isArray(data.items) ? data.items : [];
  return raw.map(p => Array.isArray(p) ? p.slice() : [p.category, p.name, Number(p.price), p.unit])
    .filter(p => p.length >= 4 && p[0] && p[1] && Number.isFinite(Number(p[2])));
}
async function extractPdfLines(file) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data: bytes }).promise;
  const allLines = [];
  for (let pageNo = 1; pageNo <= pdf.numPages; pageNo++) {
    const page = await pdf.getPage(pageNo);
    const content = await page.getTextContent();
    const buckets = new Map();
    for (const item of content.items) {
      if (!item.str || !item.str.trim() || !item.transform) continue;
      const y = Math.round(item.transform[5] / 2) * 2;
      if (!buckets.has(y)) buckets.set(y, []);
      buckets.get(y).push({ x: item.transform[4], text: item.str.trim() });
    }
    let lines = [...buckets.entries()].sort((a,b) => b[0] - a[0]).map(([y, parts]) => ({
      page: pageNo, y,
      text: parts.sort((a,b) => a.x - b.x).map(x => x.text).join(" ").replace(/\s+/g, " ").trim()
    })).filter(x => x.text);
    // Text-based rate cards may store the rate as a plain numeric column without ₹.
    // Run OCR only when PDF.js extracts no selectable text from this page.
    if (!lines.length) {
      setStatus("Running OCR on PDF page " + pageNo + " of " + pdf.numPages + "… please wait.");
      const Tesseract = await import("https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.esm.min.js");
      const recognize = Tesseract.recognize || (Tesseract.default && Tesseract.default.recognize);
      if (typeof recognize !== "function") throw new Error("PDF OCR module could not be loaded. Please try a text-based PDF.");
      const viewport = page.getViewport({ scale: 2 });
      const canvas = document.createElement("canvas");
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      const context = canvas.getContext("2d", { willReadFrequently: true });
      await page.render({ canvasContext: context, viewport }).promise;
      const result = await recognize(canvas, "eng");
      const ocrLines = String(result.data.text || "").split(/\r?\n/)
        .map(text => ({ page: pageNo, text: text.trim(), ocr: true, confidence: Number(result.data.confidence || 0) }))
        .filter(x => x.text);
      if (ocrLines.length) lines = ocrLines;
    }
    allLines.push(...lines);
  }

  // This particular Laundrywala PDF stores its actual product categories in
  // pages 8–14, in the same row order/count as the priced rows on pages 1–7.
  const rowPattern = /^(.*?)\s+\d{1,2}\s+\d{1,5}(?:,\d{3})*(?:\.\d{1,2})?\s+(?:DRY\s+CLEAN|LAUNDRY\s+BY\s+KG|IRONING|SHOE\s+CLEANING|SOFA\s+CLEANING|PREMIUM|STARCH|STEAM\s+IRON|DRYCLEAN\s+WITH\s+STARCH|CARPET\s+CLEANING|CURTAIN\s+CLEANING)$/i;
  const categoryLabels = {
    "MEN":"MEN", "WOMEN":"WOMEN", "KIDS":"KIDS", "HOUSEHOLD":"HOUSEHOLD",
    "ACCESSORIES":"ACCESSORIES", "LAUNDRY":"LAUNDRY", "IRON":"IRON",
    "SHOES":"SHOES", "SOFA CLEAN":"SOFA CLEAN", "MEN / WOMEN":"MEN / WOMEN",
    "CARPET":"CARPET", "CURTAIN":"CURTAIN"
  };
  for (let sourcePage = 1; sourcePage <= Math.min(7, pdf.numPages - 7); sourcePage++) {
    const priceRows = allLines.filter(x => x.page === sourcePage && rowPattern.test(x.text));
    const categoryRows = allLines.filter(x => x.page === sourcePage + 7)
      .map(x => String(x.text || "").trim().toUpperCase().replace(/\s+/g, " "))
      .filter(x => Object.prototype.hasOwnProperty.call(categoryLabels, x))
      .map(x => categoryLabels[x]);
    // Only attach positional categories when every row on that page lines up exactly.
    if (priceRows.length && priceRows.length === categoryRows.length) {
      priceRows.forEach((row, index) => { row.catalogCategoryHint = categoryRows[index]; });
    }
  }
  return { pageCount: pdf.numPages, lines: allLines };
}

function panelReadButton(index) { return document.querySelector('[data-read-format="' + index + '"]'); }
async function extractRateFileLines(file, ext) {
  if (ext === "pdf") return extractPdfLines(file);
  if (ext === "xlsx" || ext === "xls") {
    const workbook = XLSX.read(await file.arrayBuffer(), {type:"array"});
    const lines = [];
    for (const sheetName of workbook.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {header:1, raw:false, defval:""});
      for (const row of rows) {
        const cells = row.map(v => String(v ?? "").trim()).filter(Boolean);
        if (!cells.length) continue;
        const last = cells[cells.length - 1];
        const price = /^\d+(?:,\d{3})*(?:\.\d{1,2})?$/.test(last) ? "₹" + last : last;
        lines.push({page:sheetName, text:cells.length > 1 ? cells.slice(0,-1).join(" ") + " " + price : cells[0]});
      }
    }
    return {pageCount:workbook.SheetNames.length, lines};
  }
  if (ext === "docx") {
    const mammoth = await import("https://cdn.jsdelivr.net/npm/mammoth@1.9.0/+esm");
    const result = await mammoth.extractRawText({arrayBuffer:await file.arrayBuffer()});
    return {pageCount:1, lines:result.value.split(/\r?\n/).map(text=>({page:1,text}))};
  }
  if (["jpg","jpeg","png"].includes(ext)) {
    setStatus("Reading image with OCR… please wait.");
    const Tesseract = await import("https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.esm.min.js");
    const result = await Tesseract.recognize(file, "eng");
    return {pageCount:1, lines:result.data.text.split(/\\r?\\n/).map(text=>({page:1,text}))};
  }
  throw new Error("Unsupported file format.");
}

function findPrice(line, isOcr = false) {
  // Never treat arbitrary numbers as prices. OCR must retain an explicit currency marker.
  const matches = [...String(line || "").matchAll(/(?:₹|Rs\.?\s*)\s*(\d{1,5}(?:,\d{3})*(?:\.\d{1,2})?)/gi)];
  if (matches.length !== 1) return null;
  const value = Number(matches[0][1].replace(/,/g, ""));
  if (!Number.isFinite(value) || value <= 0 || value > 100000) return null;
  if (isOcr && value < 5) return null;
  return value;
}

function categoryForHeading(text, catalog) {
  const n = normalize(text);
  const aliases = [
    { test: /^\d*starch$/, category: "Starch" },
    { test: /^\d*drycleaningwomen$/, category: "Women’s Dry Cleaning" },
    { test: /^\d*drycleaningmen$/, category: "Men’s Dry Cleaning" },
    { test: /^\d*drycleaningkids$/, category: "Kids’ Dry Cleaning" },
    { test: /^\d*householddrycleaning$/, category: "Household – Dry Cleaning" },
    { test: /^\d*accessoriesdrycleaning$/, category: "Accessories – Dry Cleaning" },
    { test: /^\d*laundrybykg$/, category: "Laundry – By KG" },
    { test: /^\d*ironing$/, category: "Ironing" },
    { test: /^\d*shoeandhelmetcleaning$/, category: "Shoe & Helmet Cleaning" },
    { test: /^\d*sofacleaning$/, category: "Sofa Cleaning" },
    { test: /^\d*carpetcleaning$/, category: "Carpet Cleaning" },
    { test: /^\d*curtaincleaning$/, category: "Curtain Cleaning" }
  ];
  const found = aliases.find(x => x.test.test(n));
  if (found) {
    const actual = catalog.find(p => normalize(p[0]) === normalize(found.category));
    if (actual) return actual[0];
  }
  return catalog.find(p => normalize(p[0]) === n)?.[0] || "";
}
function parseRateChanges(lines, catalog) {
  const seen = new Map();
  const rows = [];
  const duplicateKeys = new Set();
  let activeCategory = "";
  let activeSubheading = "";
  const names = catalog.map((p,index) => ({ p, index, name: normalize(p[1]) }));
  for (const line of lines) {
    const raw = String(line.text || "").trim();
    if (!raw) continue;

    // Laundrywala source rate-card layout: Name | Pieces | Rate | Catalog Name.
    // Accept a plain numeric rate ONLY when quantity and a known category column are present.
    const tableRow = raw.match(/^(.*?)\s+(\d{1,2})\s+(\d{1,5}(?:,\d{3})*(?:\.\d{1,2})?)\s+(DRY\s+CLEAN|LAUNDRY\s+BY\s+KG|IRONING|SHOE\s+CLEANING|SOFA\s+CLEANING|PREMIUM|STARCH|STEAM\s+IRON|DRYCLEAN\s+WITH\s+STARCH|CARPET\s+CLEANING|CURTAIN\s+CLEANING)$/i);
    if (tableRow) {
      const itemName = tableRow[1].trim();
      const tablePrice = Number(tableRow[3].replace(/,/g, ""));
      const sourceCategory = tableRow[4].replace(/\s+/g, " ").toUpperCase();
      const genderCategoryAliases = {
        "MEN": ["Men’s Dry Cleaning", "Men's Dry Cleaning"],
        "WOMEN": ["Women’s Dry Cleaning", "Women's Dry Cleaning"],
        "KIDS": ["Kids’ Dry Cleaning", "Kids' Dry Cleaning"],
        "HOUSEHOLD": ["Household – Dry Cleaning", "Household Dry Cleaning"],
        "ACCESSORIES": ["Accessories – Dry Cleaning", "Accessories Dry Cleaning"]
      };
      const serviceCategoryAliases = {
        "DRY CLEAN": genderCategoryAliases[line.catalogCategoryHint] || [],
        "LAUNDRY BY KG": ["Laundry – By KG", "Laundry By KG", "Laundry"],
        "IRONING": ["Ironing"],
        "SHOE CLEANING": ["Shoe & Helmet Cleaning", "Shoe Cleaning"],
        "SOFA CLEANING": ["Sofa Cleaning"],
        "PREMIUM": ["Premium"],
        "STARCH": ["Starch"],
        "STEAM IRON": ["Ironing"],
        "DRYCLEAN WITH STARCH": ["Starch"],
        "CARPET CLEANING": ["Carpet Cleaning"],
        "CURTAIN CLEANING": ["Curtain Cleaning"]
      };
      const categoryAliases = serviceCategoryAliases;
      let tableCategory = "";
      for (const option of (categoryAliases[sourceCategory] || [sourceCategory])) {
        const found = catalog.find(p => normalize(p[0]) === normalize(option));
        if (found) { tableCategory = found[0]; break; }
      }
      const itemNorm = normalize(itemName);
      let candidates = names.filter(x => x.name === itemNorm);
      if (tableCategory) candidates = candidates.filter(x => x.p[0] === tableCategory);
      const unique = [...new Map(candidates.map(x => [x.index, x])).values()];
      if (Number.isFinite(tablePrice) && tablePrice > 0 && tablePrice <= 100000) {
        const record = {
          category: tableCategory || (unique.length === 1 ? unique[0].p[0] : ""),
          source: raw, page: line.page, newPrice: tablePrice,
          status: unique.length === 1 ? "Matched" : unique.length > 1 ? "Ambiguous — manual review" : "Unmatched — manual review",
          index: unique.length === 1 ? unique[0].index : null,
          name: unique.length === 1 ? unique[0].p[1] : itemName,
          oldPrice: unique.length === 1 ? Number(unique[0].p[2]) : null,
          unit: unique.length === 1 ? unique[0].p[3] : ""
        };
        rows.push(record);
        if (unique.length === 1) {
          const key = unique[0].index;
          if (!seen.has(key)) seen.set(key, record);
          else {
            duplicateKeys.add(key);
            seen.set(key, { ...record, status: "Duplicate PDF row — manual review", index: null, oldPrice: null });
          }
        }
      }
      continue;
    }

    const category = categoryForHeading(raw, catalog);
    if (category) {
      activeCategory = category;
      activeSubheading = category === "Sofa Cleaning" ? "Sofa Cleaning" : "";
      continue;
    }
    const price = findPrice(raw, Boolean(line.ocr));
    if (price === null) {
      const headingNorm = normalize(raw);
      const groupAliases = {
        "skirtshort":"Short Skirt", "skirtlong":"Long Skirt",
        "towels":"Towel", "covers":"Cover", "cushioncovers":"Cushion Cover",
        "helmetcleaning":"Helmet", "curtainheavydutycleaning":"Heavy Duty"
      };
      const groupName = groupAliases[headingNorm] || raw;
      const groupNorm = normalize(groupName);
      if (headingNorm.length >= 3 && headingNorm.length <= 40 &&
          names.some(x => x.p[0] === activeCategory && x.name.startsWith(groupNorm))) {
        activeSubheading = groupName;
      }
      continue;
    }
    const withoutPrice = raw.replace(/(?:₹|Rs\.?\s*)\s*\d{1,5}(?:,\d{3})*(?:\.\d{1,2})?/i, " ").trim();
    const rowNorm = normalize(withoutPrice);
    const combinedNorm = normalize(activeSubheading + " " + withoutPrice);
    const tokenKey = value => String(value || "").toLowerCase().normalize("NFKD").replace(/[\u0300-\u036f]/g, "").replace(/&/g, " and ").replace(/[^a-z0-9]+/g, " ").trim().split(/\s+/).filter(Boolean).sort().join("|");
    const combinedKey = tokenKey(activeSubheading + " " + withoutPrice);
    const rowKey = tokenKey(withoutPrice);
    const inCategory = names.filter(x => x.p[0] === activeCategory);
    // Prefer exact names first; then allow reordered group/variant labels (e.g. "Quilt / Single Cover").
    let candidates = inCategory.filter(x => x.name === rowNorm || x.name === combinedNorm);
    if (!candidates.length) candidates = inCategory.filter(x => tokenKey(x.p[1]) === combinedKey);
    if (!candidates.length && activeSubheading) {
      const combinedTokens = new Set(combinedKey.split("|"));
      candidates = inCategory.filter(x => {
        const itemTokens = tokenKey(x.p[1]).split("|");
        return itemTokens.length >= 2 && itemTokens.every(token => combinedTokens.has(token));
      });
    }
    if (!candidates.length && !activeSubheading) candidates = inCategory.filter(x => tokenKey(x.p[1]) === rowKey);
    if (!candidates.length && !activeCategory) {
      candidates = names.filter(x => x.name === rowNorm || x.name === combinedNorm);
      if (!candidates.length) candidates = names.filter(x => tokenKey(x.p[1]) === combinedKey);
    }
    const unique = [...new Map(candidates.map(x => [x.index, x])).values()];
    const record = {
      category: activeCategory || (unique.length === 1 ? unique[0].p[0] : ""),
      source: raw, page: line.page, newPrice: price,
      status: unique.length === 1 ? "Matched" : unique.length > 1 ? "Ambiguous — manual review" : "Unmatched — manual review",
      index: unique.length === 1 ? unique[0].index : null,
      name: unique.length === 1 ? unique[0].p[1] : withoutPrice,
      oldPrice: unique.length === 1 ? Number(unique[0].p[2]) : null,
      unit: unique.length === 1 ? unique[0].p[3] : ""
    };
    rows.push(record);
    if (unique.length === 1) {
      const key = unique[0].index;
      if (!seen.has(key)) seen.set(key, record);
      else { duplicateKeys.add(key); seen.set(key, { ...record, status: "Duplicate PDF row — manual review", index: null, oldPrice: null }); }
    }
  }
  for (const row of rows) if (row.index !== null && duplicateKeys.has(row.index)) { row.status = "Duplicate PDF row — manual review"; row.index = null; row.oldPrice = null; }
  const safeRows = [...seen.values()].filter(x => x.index !== null);
  const changes = safeRows.filter(x => x.oldPrice !== x.newPrice).map(x => ({
    index:x.index, category:x.category, name:x.name, oldPrice:x.oldPrice,
    newPrice:x.newPrice, unit:x.unit, page:x.page, source:x.source
  }));
  const unchanged = safeRows.filter(x => x.oldPrice === x.newPrice).length;
  return { changes, unchanged, matched:safeRows.length, total:catalog.length, rows };
}

async function readRateFile(formatIndex) {
  const input = document.getElementById("lw-rate-file-" + formatIndex);
  const file = input && input.files && input.files[0];
  const readButton = panelReadButton(formatIndex);
  const approveButton = document.getElementById("lw-approve-pdf");
  if (!signedOwner) return setStatus("Please sign in with the authorised owner account first.", true);
  if (!file) return setStatus("Please choose a file in the selected upload option.", true);
  const ext = file.name.toLowerCase().split(".").pop();
  if (!["pdf","xlsx","xls","docx","jpg","jpeg","png"].includes(ext)) return setStatus("Choose PDF, Excel, Word or JPG/PNG.", true);
  readButton.disabled = true;
  approveButton.disabled = true;
  pendingChanges = [];
  document.getElementById("lw-pdf-preview").innerHTML = "";
  document.getElementById("lw-pdf-summary").innerHTML = "";
  setStatus("Reading " + ext.toUpperCase() + " file and comparing prices…");
  try {
    const [extracted, snapshot] = await Promise.all([extractRateFileLines(file, ext), getDoc(catalogRef)]);
    if (!snapshot.exists()) throw new Error("The live price catalogue was not found in Firebase.");
    const catalog = getCatalogItems(snapshot.data());
    if (!catalog.length) throw new Error("The current price catalogue is empty.");
    if (!extracted.lines.length) throw new Error("No readable text was found. For scanned documents, try a clear JPG/PNG image.");
    const result = parseRateChanges(extracted.lines, catalog);
    pendingChanges = result.changes;
    currentFileName = file.name;
    const summary = document.getElementById("lw-pdf-summary");
    summary.innerHTML = '<div style="display:flex;gap:10px;flex-wrap:wrap;margin:10px 0">' +
      '<span style="background:#e7f4ec;color:#17633a;padding:7px 10px;border-radius:8px;font-weight:700">' + result.changes.length + ' price changes found</span>' +
      '<span style="background:#eaf1f8;color:#082b50;padding:7px 10px;border-radius:8px;font-weight:700">' + result.unchanged + ' unchanged</span>' +
      '<span style="background:#fff4d6;color:#725000;padding:7px 10px;border-radius:8px;font-weight:700">' + (result.total-result.matched) + ' not matched / review manually</span></div>' +
      '<p style="font-size:13px;color:#63758a">Read ' + extracted.pageCount + ' pages. Only clearly matched existing items are proposed. Unmatched items are not changed automatically.</p>';
    const preview = document.getElementById("lw-pdf-preview");
    const reviewRows = result.rows.map(x => {
      const oldValue = x.oldPrice == null ? "—" : "₹" + Number(x.oldPrice).toLocaleString("en-IN");
      const statusColor = x.status === "Matched" ? "#17633a" : "#9a5b00";
      return '<tr style="border-bottom:1px solid #e1e8ef"><td style="padding:8px">' + esc(x.category || "Section not identified") + '</td><td style="padding:8px">' + esc(x.name) + '</td><td style="padding:8px;text-align:right">' + oldValue + '</td><td style="padding:8px;text-align:right;font-weight:800">₹' + Number(x.newPrice).toLocaleString("en-IN") + '</td><td style="padding:8px">' + x.page + '</td><td style="padding:8px;color:' + statusColor + ';font-weight:700">' + esc(x.status) + '</td></tr>';
    }).join("");
    preview.innerHTML = result.rows.length
      ? '<p style="font-size:13px;color:#63758a">Complete file row review. Only uniquely matched rows with clear prices can be proposed. Unmatched, ambiguous and duplicate rows are never auto-updated.</p><table style="width:100%;border-collapse:collapse;background:white;font-size:13px"><thead><tr style="background:#082b50;color:white"><th style="padding:9px;text-align:left">Category</th><th style="padding:9px;text-align:left">PDF service row</th><th style="padding:9px;text-align:right">Current</th><th style="padding:9px;text-align:right">PDF price</th><th style="padding:9px;text-align:left">Page</th><th style="padding:9px;text-align:left">Review status</th></tr></thead><tbody>' + reviewRows + '</tbody></table>'
      : '<p style="padding:12px;background:#fff4d6;border-radius:8px">No explicit priced rows were detected. Nothing has been changed.</p>';
    if (pendingChanges.length) {
      approveButton.disabled = false;
      setStatus("Review every extracted row. Only matched rows with clear prices can be approved.");
    } else {
      setStatus("No safe price changes are ready. Unmatched rows remain for manual review; nothing has been changed.", true);
    }
  } catch (error) {
    console.error("Laundrywala PDF rate import:", error);
    setStatus(error.message || "Could not read this PDF. Please try another text-based rate card.", true);
  } finally {
    readButton.disabled = false;
  }
}
async function approveChanges() {
  const button = document.getElementById("lw-approve-pdf");
  if (!signedOwner || !auth.currentUser || auth.currentUser.email !== OWNER) return setStatus("Owner sign-in expired. Please sign in again.", true);
  if (!pendingChanges.length) return setStatus("There are no changes to approve.", true);
  if (!window.confirm("Approve " + pendingChanges.length + " price changes from " + currentFileName + " and update the live customer Price Menu and Order Cart?")) return;
  button.disabled = true;
  setStatus("Saving approved prices and rate history…");
  try {
    const snapshot = await getDoc(catalogRef);
    if (!snapshot.exists()) throw new Error("Live catalogue not found. No changes saved.");
    const data = snapshot.data();
    const current = getCatalogItems(data);
    const updated = current.map(p => p.slice());
    const approved = [];
    for (const change of pendingChanges) {
      const index = updated.findIndex(p => p[0] === change.category && p[1] === change.name);
      if (index < 0) continue;
      const oldPrice = Number(updated[index][2]);
      updated[index][2] = Number(change.newPrice);
      approved.push({ category:change.category, name:change.name, unit:change.unit, oldPrice, newPrice:Number(change.newPrice), pdfPage:change.page });
    }
    if (!approved.length) throw new Error("The catalogue changed since the PDF was read. Please read the PDF again.");
    const historyEntry = { fileName:currentFileName, approvedAt:new Date().toISOString(), approvedBy:OWNER, changeCount:approved.length, changes:approved };
    const history = Array.isArray(data.rateHistory) ? data.rateHistory.slice() : [];
    history.unshift(historyEntry);
    await setDoc(catalogRef, { ...data, items:updated.map(p => ({category:p[0],name:p[1],price:Number(p[2]),unit:p[3]})), rateHistory:history.slice(0,10), updatedAt:new Date().toISOString() });
    window.dispatchEvent(new CustomEvent("lw-catalog-updated", { detail:updated }));
    pendingChanges = [];
    document.getElementById("lw-pdf-preview").innerHTML = "";
    document.getElementById("lw-pdf-summary").innerHTML = "";
    setStatus("Approved successfully. Customer Price Menu and Order Cart now use the new prices. A rate-history entry was saved.");
  } catch (error) {
    console.error("Laundrywala PDF rate approval:", error);
    setStatus("Save failed: " + (error.message || "Please try again."), true);
    button.disabled = false;
  }
}

function start() {
  mount();
  const observer = new MutationObserver(mount);
  const tools = document.getElementById("owner-tools");
  if (tools) observer.observe(tools, { childList:true, subtree:true });
  onAuthStateChanged(auth, user => {
    signedOwner = !!(user && user.email === OWNER);
    const panel = document.getElementById("lw-pdf-import");
    if (panel) panel.style.opacity = signedOwner ? "1" : ".65";
  });
}
if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", start);
else start();
