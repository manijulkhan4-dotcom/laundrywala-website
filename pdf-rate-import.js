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
const normalize = value => String(value || "").toLowerCase().normalize("NFKD").replace(/[\u0300-\u036f]/g, "").replace(/&/g, " and ").replace(/[^a-z0-9]/g, "").replace(/^stach$/, "starch");
let signedOwner = false;
let pendingChanges = [];
let pendingNewItems = [];
let pendingReviewRows = [];
let currentCatalogItems = [];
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
    '</div><div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:14px"><button id="lw-approve-pdf" type="button" disabled style="background:#147a43">Approve All & Update Website</button></div>' +
    '<p id="lw-pdf-status" role="status" aria-live="polite" style="font-weight:700;margin:12px 0;color:#082b50">Only the authorised owner can use this tool. No changes are published until you approve.</p>' +
    '<div id="lw-pdf-summary"></div><button id="lw-open-review-fullscreen" type="button" style="display:none;margin:12px 0;padding:12px 18px;background:#082b50;color:white;border:0;border-radius:8px;font-weight:700;cursor:pointer">Open Full Screen Review</button><div id="lw-pdf-preview" style="overflow-x:auto"></div>' +
    '<p style="font-size:12px;color:#63758a;margin:12px 0 0">Image OCR may misread text. Check every row carefully before approval.</p>';
  status.insertAdjacentElement("afterend", panel);
  panel.querySelectorAll('[data-read-format]').forEach(button => button.addEventListener("click", () => readRateFile(Number(button.dataset.readFormat))));
  document.getElementById("lw-approve-pdf").addEventListener("click", approveChanges);
  const preview = document.getElementById("lw-pdf-preview");
  const fullScreenButton = document.getElementById("lw-open-review-fullscreen");
  fullScreenButton.addEventListener("click", () => {
    if (preview.dataset.fullscreen === "true") return;
    preview.dataset.fullscreen = "true";
    preview.dataset.oldStyle = preview.getAttribute("style") || "";
    preview.style.cssText = "position:fixed;inset:0;z-index:2147482000;background:#fff;padding:18px 22px 28px;overflow:auto;box-sizing:border-box;width:100vw;height:100vh;max-width:none;border:0";
    document.body.style.overflow = "hidden";
    const close = document.createElement("div");
    close.id = "lw-review-fullscreen-bar";
    close.style.cssText = "position:sticky;top:-18px;z-index:5;background:#082b50;color:white;padding:12px 14px;margin:-18px -22px 16px;display:flex;align-items:center;justify-content:space-between;gap:12px";
    close.innerHTML = '<strong style="font-size:17px">Laundrywala — Full Screen Review</strong><button type="button" style="background:#f4c542;color:#082b50;border:0;border-radius:8px;padding:10px 18px;font-weight:700;cursor:pointer">Close Full Screen</button>';
    close.querySelector("button").addEventListener("click", closeFullScreenReview);
    preview.prepend(close);
  });
  function closeFullScreenReview() {
    if (preview.dataset.fullscreen !== "true") return;
    const close = document.getElementById("lw-review-fullscreen-bar");
    if (close) close.remove();
    preview.setAttribute("style", preview.dataset.oldStyle || "overflow-x:auto");
    delete preview.dataset.fullscreen;
    delete preview.dataset.oldStyle;
    document.body.style.overflow = "";
  }
  document.addEventListener("keydown", event => { if (event.key === "Escape") closeFullScreenReview(); });

  preview.addEventListener("change", event => {
    const select = event.target.closest("[data-review-category]");
    if (select) {
      const custom = preview.querySelector('[data-custom-category="' + select.dataset.reviewCategory + '"]');
      if (custom) custom.hidden = select.value !== "__new__";
    }
  });
  // Bulk button is rendered later inside preview.innerHTML; delegate on persistent container.
  preview.addEventListener("click", event => {
    const bulkButton = event.target.closest("#lw-approve-all-unmatched");
    if (bulkButton) { approveAllReviewRows(); return; }
    const button = event.target.closest("[data-approve-review]");
    if (button) approveReviewRow(Number(button.dataset.approveReview), button);
  });
}

function setStatus(message, isError) {
  const node = document.getElementById("lw-pdf-status");
  if (node) {
    node.textContent = message;
    node.style.color = isError ? "#a12a32" : "#082b50";
  }
}

function showApprovalMessage(message, isError) {
  let overlay = document.getElementById("lw-approval-fullscreen");
  if (!overlay) {
    overlay = document.createElement("div");
    overlay.id = "lw-approval-fullscreen";
    overlay.style.cssText = "position:fixed;inset:0;z-index:2147483000;background:rgba(4,18,34,.82);display:flex;align-items:center;justify-content:center;padding:24px;box-sizing:border-box";
    overlay.innerHTML = '<section role="dialog" aria-modal="true" aria-labelledby="lw-approval-title" style="width:min(760px,100%);min-height:260px;max-height:90vh;overflow:auto;box-sizing:border-box;background:#fff;border-radius:20px;padding:clamp(24px,5vw,56px);box-shadow:0 24px 80px rgba(0,0,0,.35);display:flex;flex-direction:column;justify-content:center;text-align:center"><div id="lw-approval-symbol" style="font-size:54px;line-height:1.2;margin-bottom:18px">✓</div><h2 id="lw-approval-title" style="font-size:clamp(24px,4vw,36px);color:#082b50;margin:0 0 16px">Approval update</h2><p id="lw-approval-message" style="font-size:clamp(17px,2vw,22px);line-height:1.6;color:#334155;margin:0 0 30px;overflow-wrap:anywhere"></p><button type="button" id="lw-approval-close" style="align-self:center;min-width:180px;padding:14px 28px;border:0;border-radius:10px;background:#082b50;color:#fff;font-size:17px;font-weight:700;cursor:pointer">OK, Close</button></section>';
    document.body.appendChild(overlay);
    overlay.querySelector("#lw-approval-close").addEventListener("click", () => { document.removeEventListener("keydown", overlay._escapeHandler); overlay.remove(); });
    overlay.addEventListener("click", event => { if (event.target === overlay) { document.removeEventListener("keydown", overlay._escapeHandler); overlay.remove(); } });
    overlay._escapeHandler = event => { if (event.key === "Escape") { document.removeEventListener("keydown", overlay._escapeHandler); overlay.remove(); } };
  }
  overlay.querySelector("#lw-approval-message").textContent = message;
  overlay.querySelector("#lw-approval-symbol").textContent = isError ? "!" : "✓";
  overlay.querySelector("#lw-approval-symbol").style.color = isError ? "#b42318" : "#16834a";
  overlay.querySelector("#lw-approval-title").textContent = isError ? "Approval needs attention" : "Approval successful";
  overlay.querySelector("#lw-approval-close").focus();
  document.addEventListener("keydown", overlay._escapeHandler);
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
  const rowPattern = /^(.*?)\s+(?:\d{1,2}\s+)?(?:₹|RS\.?\s*)?\d{1,5}(?:,\d{3})*(?:\.\d{1,2})?\s+(?:DRY\s+CLEAN|LAUNDRY\s+BY\s+KG|IRONING|SHOE\s+CLEANING|SOFA\s+CLEANING|PREMIUM|STARCH|STEAM\s+IRON|DRYCLEAN\s+WITH\s+STARCH|CARPET\s+CLEANING|CURTAIN\s+CLEANING)$/i;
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
    const workbook = XLSX.read(await file.arrayBuffer(), {type:"array", cellDates:true});
    const lines = [];
    let skippedRows = 0;
    for (const sheetName of workbook.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {header:1, raw:true, defval:""});
      const headerIndex = rows.findIndex(row => row.some(v => normalize(v) === "name") && row.some(v => normalize(v) === "rate") && row.some(v => normalize(v) === "catalogname"));
      if (headerIndex < 0) { skippedRows += rows.filter(row => row.some(v => String(v ?? "").trim())).length; continue; }
      const headers = rows[headerIndex].map(v => normalize(v)), column = key => headers.indexOf(key);
      const nameCol=column("name"), qtyCol=column("pices")>=0?column("pices"):column("pieces"), rateCol=column("rate"), catalogCol=column("catalogname"), categoryCol=column("categoryname");
      if ([nameCol,rateCol,catalogCol,categoryCol].some(i=>i<0)) { skippedRows += rows.length-headerIndex-1; continue; }
      for (let rowIndex=headerIndex+1; rowIndex<rows.length; rowIndex++) {
        const row=rows[rowIndex]; if (!row.some(v=>String(v ?? "").trim())) continue;
        const itemName=String(row[nameCol] ?? "").trim(), catalogName=String(row[catalogCol] ?? "").trim().toUpperCase(), sourceCategory=String(row[categoryCol] ?? "").trim().toUpperCase(), rawRate=row[rateCol];
        const priceText=String(rawRate ?? "").replace(/,/g,"").trim(), price=priceText!==""&&Number.isFinite(Number(priceText))?Number(priceText):null;
        lines.push({page:sheetName+" row "+(rowIndex+1),text:[itemName,row[qtyCol] ?? "",rawRate ?? "",catalogName].join(" ").trim(),excelRow:true,itemName,price,sourceCategory:catalogName,catalogCategoryHint:sourceCategory});
      }
    }
    return {pageCount:workbook.SheetNames.length,lines,skippedRows};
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
  const rows = [];
  const byCatalogIndex = new Map();
  const names = catalog.map((p,index) => ({ p, index, name: normalize(p[1]), category: normalize(p[0]) }));
  const categoryAliases = {
    "MEN": ["Men’s Dry Cleaning", "Men's Dry Cleaning"],
    "WOMEN": ["Women’s Dry Cleaning", "Women's Dry Cleaning"],
    "KIDS": ["Kids’ Dry Cleaning", "Kids' Dry Cleaning"],
    "HOUSEHOLD": ["Household Dry Cleaning", "Household – Dry Cleaning"],
    "ACCESSORIES": ["Accessories Dry Cleaning", "Accessories – Dry Cleaning"],
    "LAUNDRY": ["Laundry by KG", "Laundry – By KG"],
    "IRON": ["Ironing"],
    "SHOES": ["Shoe & Helmet Cleaning"],
    "SOFA CLEAN": ["Sofa Cleaning"],
    "CARPET": ["Carpet Cleaning"],
    "CURTAIN": ["Curtain Cleaning"]
  };
  function findCategory(options) {
    for (const option of options || []) {
      const found = catalog.find(p => normalize(p[0]) === normalize(option));
      if (found) return found[0];
    }
    // Preserve recognised canonical categories when the website catalogue is empty.
    return (options || []).find(Boolean) || "";
  }
  function categoryForSource(sourceCategory, hint) {
    const source = String(sourceCategory || "").replace(/\s+/g," ").trim().toUpperCase();
    if (source === "DRY CLEAN") {
      const dryCleanMap = {
        "MEN": ["Men’s Dry Cleaning", "Men's Dry Cleaning"],
        "WOMEN": ["Women’s Dry Cleaning", "Women's Dry Cleaning"],
        "KIDS": ["Kids’ Dry Cleaning", "Kids' Dry Cleaning"],
        "HOUSEHOLD": ["Household – Dry Cleaning", "Household Dry Cleaning"],
        "ACCESSORIES": ["Accessories – Dry Cleaning", "Accessories Dry Cleaning"]
      };
      return findCategory(dryCleanMap[hint] || []);
    }
    const fixed = {
      "LAUNDRY BY KG": ["Laundry – By KG", "Laundry by KG"],
      "IRONING": ["Ironing"],
      "SHOE CLEANING": ["Shoe & Helmet Cleaning"],
      "SOFA CLEANING": ["Sofa Cleaning"],
      "STARCH": ["Starch"],
      "CARPET CLEANING": ["Carpet Cleaning"],
      "CURTAIN CLEANING": ["Curtain Cleaning"]
    };
    // PREMIUM, STEAM IRON and DRYCLEAN WITH STARCH remain manual-review rows.
    return findCategory(fixed[source] || []);
  }
  for (const line of lines) {
    const raw=String(line.text || "").trim(); if(!raw&&!line.excelRow) continue;
    let itemName,price,sourceCategory;
    if(line.excelRow){itemName=String(line.itemName||"").trim();price=line.price;sourceCategory=String(line.sourceCategory||"").replace(/\s+/g," ").trim().toUpperCase();}
    else {
      const m=raw.match(/^(.*?)\s+(?:\d{1,2}\s+)?(?:₹|RS\.?\s*)?(\d{1,5}(?:,\d{3})*(?:\.\d{1,2})?)\s+(DRY\s+CLEAN|LAUNDRY\s+BY\s+KG|IRONING|SHOE\s+CLEANING|SOFA\s+CLEANING|PREMIUM|STARCH|STEAM\s+IRON|DRYCLEAN\s+WITH\s+STARCH|CARPET\s+CLEANING|CURTAIN\s+CLEANING)$/i);
      if(!m) continue; itemName=m[1].trim();price=Number(m[2].replace(/,/g,""));sourceCategory=m[3].replace(/\s+/g," ").toUpperCase();
    }
    const validPrice=Number.isFinite(Number(price))&&Number(price)>0&&Number(price)<=100000;
    const category=categoryForSource(sourceCategory,line.catalogCategoryHint),itemNorm=normalize(itemName);
    const categoryCandidates=category&&itemName?names.filter(x=>x.category===normalize(category)&&x.name===itemNorm):[];
    const nameCandidates=itemName?names.filter(x=>x.name===itemNorm):[];
    function oneEditAway(a,b) {
      if (!a || !b || Math.abs(a.length-b.length)>1) return false;
      let i=0,j=0,edits=0;
      while(i<a.length&&j<b.length) {
        if(a[i]===b[j]) {i++;j++;continue;}
        if(++edits>1) return false;
        if(a.length>b.length)i++; else if(b.length>a.length)j++; else {i++;j++;}
      }
      if(i<a.length||j<b.length) edits++;
      return edits<=1;
    }
    const fuzzyCandidates=!nameCandidates.length&&itemNorm.length>=5
      ?names.filter(x=>x.name.length>=5&&oneEditAway(x.name,itemNorm)):[];
    const candidates=categoryCandidates.length?categoryCandidates:(nameCandidates.length?nameCandidates:(fuzzyCandidates.length===1?fuzzyCandidates:[]));
    const unique=[...new Map(candidates.map(x=>[x.index,x])).values()];
    const resolvedCategory=unique.length===1?unique[0].p[0]:category;
    const record={
      category:resolvedCategory||(sourceCategory==="PREMIUM"?"Premium — manual category review":sourceCategory==="STEAM IRON"?"Steam Iron — manual category review":sourceCategory==="DRYCLEAN WITH STARCH"?"Dryclean With Starch — manual category review":sourceCategory||"Missing category — manual review"),
      source:raw||[itemName,price,sourceCategory].join(" "),page:line.page,newPrice:validPrice?Number(price):null,pdfName:itemName||"(blank item name)",
      status:!itemName?"Missing item name — manual review":!validPrice?"Missing/invalid price — manual review":unique.length===1?"Matched":unique.length>1?"Ambiguous — manual review":"Unmatched — manual review",
      index:validPrice&&unique.length===1?unique[0].index:null,name:validPrice&&unique.length===1?unique[0].p[1]:itemName,
      catalogName:validPrice&&unique.length===1?unique[0].p[1]:"",oldPrice:validPrice&&unique.length===1?Number(unique[0].p[2]):null,unit:validPrice&&unique.length===1?unique[0].p[3]:""
    };
    rows.push(record);
    if (unique.length === 1) {
      const key = unique[0].index;
      if (!byCatalogIndex.has(key)) byCatalogIndex.set(key, [record]);
      else byCatalogIndex.get(key).push(record);
    }
  }
  const duplicateIndexes = new Set([...byCatalogIndex.entries()].filter(([,items]) => items.length > 1).map(([index]) => index));
  for (const row of rows) {
    if (row.index !== null && duplicateIndexes.has(row.index)) {
      row.status = "Duplicate PDF row — manual review";
      row.index = null;
      row.oldPrice = null;
    }
  }
  const safeRows = rows.filter(x => x.status === "Matched" && x.index !== null);
  const changes = safeRows.filter(x => x.oldPrice !== x.newPrice).map(x => ({
    index:x.index, category:x.category, name:x.name, oldPrice:x.oldPrice,
    newPrice:x.newPrice, unit:x.unit, page:x.page, source:x.source
  }));
  const unchanged = safeRows.filter(x => x.oldPrice === x.newPrice).length;
  return { changes, unchanged, matched:safeRows.length, total:rows.length, rows };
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
  pendingNewItems = [];
  document.getElementById("lw-pdf-preview").innerHTML = "";
  document.getElementById("lw-pdf-summary").innerHTML = "";
  setStatus("Reading " + ext.toUpperCase() + " file and comparing prices…");
  try {
    const [extracted, snapshot] = await Promise.all([extractRateFileLines(file, ext), getDoc(catalogRef)]);
    if (!snapshot.exists()) throw new Error("The live price catalogue was not found in Firebase.");
    const catalog = getCatalogItems(snapshot.data());
    currentCatalogItems = catalog.map(p => p.slice());
    // An empty catalogue is valid after the owner clears all items. In that case every extracted PDF row is sent to manual review so the owner can create new categories and items.
    if (!extracted.lines.length) throw new Error("No readable text was found. For scanned documents, try a clear JPG/PNG image.");
    const result = parseRateChanges(extracted.lines, catalog);
    pendingChanges = result.changes;
    const safeCategoryNames = new Set([
      "Men’s Dry Cleaning", "Women's Dry Cleaning", "Women’s Dry Cleaning",
      "Men's Dry Cleaning", "Kids’ Dry Cleaning", "Kids' Dry Cleaning",
      "Household – Dry Cleaning", "Household Dry Cleaning",
      "Accessories – Dry Cleaning", "Accessories Dry Cleaning",
      "Laundry – By KG", "Laundry by KG", "Ironing",
      "Shoe & Helmet Cleaning", "Sofa Cleaning", "Starch",
      "Carpet Cleaning", "Curtain Cleaning"
    ]);
    const pdfNameCounts = new Map();
    for (const row of result.rows) {
      const key = normalize(row.pdfName);
      if (key) pdfNameCounts.set(key, (pdfNameCounts.get(key) || 0) + 1);
    }
    pendingNewItems = result.rows.map((row,rowIndex) => ({row,rowIndex}))
      .filter(({row}) => row.status === "Unmatched — manual review" &&
        row.newPrice != null && row.pdfName && row.pdfName !== "(blank item name)" &&
        safeCategoryNames.has(row.category) &&
        !catalog.some(item => normalize(item[1]) === normalize(row.pdfName)) &&
        pdfNameCounts.get(normalize(row.pdfName)) === 1)
      .map(({row,rowIndex}) => ({
        rowIndex, category:row.category, name:row.pdfName, price:Number(row.newPrice),
        unit: row.category === "Laundry – By KG" || row.category === "Laundry by KG" ? "kg" :
          row.category === "Shoe & Helmet Cleaning" ? "pair" :
          /Sofa Cleaning|Carpet Cleaning|Curtain Cleaning/.test(row.category) ? "service" : "piece",
        page:row.page
      }));
    pendingReviewRows = result.rows;
    currentFileName = file.name;
    const summary = document.getElementById("lw-pdf-summary");
    summary.innerHTML = '<div style="display:flex;gap:10px;flex-wrap:wrap;margin:10px 0">' +
      '<span style="background:#e7f4ec;color:#17633a;padding:7px 10px;border-radius:8px;font-weight:700">' + result.changes.length + ' price changes found</span>' +
      '<span style="background:#eaf1f8;color:#082b50;padding:7px 10px;border-radius:8px;font-weight:700">' + result.unchanged + ' unchanged</span>' +
      '<span style="background:#fff4d6;color:#725000;padding:7px 10px;border-radius:8px;font-weight:700">' + result.rows.filter(x => x.status !== "Matched").length + ' review manually</span></div>' +
      '<p style="font-size:13px;color:#63758a">Read ' + extracted.pageCount + ' pages. Extracted ' + result.rows.length + ' priced rows; ' + result.matched + ' uniquely matched rows are eligible for review. Unmatched, ambiguous, duplicate and unsupported service sections are not changed automatically.</p>';
    const preview = document.getElementById("lw-pdf-preview");
    const matchedRows = result.rows.filter(x => x.status === "Matched");
    const unmatchedRows = result.rows.filter(x => x.status !== "Matched");
    const renderRows = list => list.map(x => {
      const oldValue = x.oldPrice == null ? "—" : "₹" + Number(x.oldPrice).toLocaleString("en-IN");
      const matchedName = x.catalogName ? esc(x.catalogName) : "—";
      const newValue = x.newPrice == null ? "—" : "₹" + Number(x.newPrice).toLocaleString("en-IN");
      return '<tr style="border-bottom:1px solid #e1e8ef"><td style="padding:8px">' + esc(x.category || "Section not identified") + '</td><td style="padding:8px">' + esc(x.pdfName || x.name) + '</td><td style="padding:8px">' + matchedName + '</td><td style="padding:8px;text-align:right">' + oldValue + '</td><td style="padding:8px;text-align:right;font-weight:800">' + newValue + '</td><td style="padding:8px">' + esc(x.page) + '</td><td style="padding:8px;color:' + (x.status === "Matched" ? "#17633a" : "#9a5b00") + ';font-weight:700">' + esc(x.status) + '</td></tr>';
    }).join("");
    const renderReviewRows = list => list.map(x => {
      const index = result.rows.indexOf(x);
      const suggested = x.category && !/manual review|not identified|missing category/i.test(x.category) ? x.category : "";
      const categoryOptions = [...new Set([...catalog.map(p => p[0]), ...[suggested].filter(Boolean)])];
      const categorySelect = '<select data-review-category="' + index + '" style="width:100%;min-width:150px;padding:7px;border:1px solid #cbd5e1;border-radius:7px">' +
        '<option value="">Choose category…</option>' + categoryOptions.map(cat => '<option value="' + esc(cat) + '"' + (normalize(cat) === normalize(suggested) ? ' selected' : '') + '>' + esc(cat) + '</option>').join("") +
        '<option value="__new__">+ Create new category</option></select>' +
        '<input data-custom-category="' + index + '" placeholder="New category name" style="display:none;width:100%;margin-top:6px;padding:7px;border:1px solid #cbd5e1;border-radius:7px">';
      const guessedUnit = /Laundry.*KG/i.test(suggested) ? "kg" : /Shoe/i.test(suggested) ? "pair" : /Sofa|Carpet|Curtain/i.test(suggested) ? "service" : "piece";
      const priceValue = x.newPrice == null ? "" : String(x.newPrice);
      const canApprove = !!x.pdfName && x.pdfName !== "(blank item name)" && x.newPrice != null && Number(x.newPrice) > 0;
      const eligible = pendingNewItems.some(item => item.rowIndex === index);
      return '<tr data-review-row="' + index + '" style="border-bottom:1px solid #e1e8ef;vertical-align:top">' +
        '<td style="padding:9px">' + esc(x.pdfName || "Blank item") + '<div style="font-size:11px;color:#63758a">' + esc(x.page) + '</div></td>' +
        '<td style="padding:9px">' + categorySelect + '<div style="font-size:11px;color:#9a5b00;margin-top:5px">' + esc(x.status) + '</div></td>' +
        '<td style="padding:9px"><input data-review-name="' + index + '" value="' + esc(x.pdfName || "") + '" style="width:100%;min-width:140px;padding:7px;border:1px solid #cbd5e1;border-radius:7px"></td>' +
        '<td style="padding:9px"><input data-review-price="' + index + '" type="number" min="0.01" step="0.01" value="' + esc(priceValue) + '" placeholder="Enter price" style="width:105px;padding:7px;border:1px solid #cbd5e1;border-radius:7px"></td>' +
        '<td style="padding:9px"><select data-review-unit="' + index + '" style="padding:7px;border:1px solid #cbd5e1;border-radius:7px"><option value="piece"' + (guessedUnit === "piece" ? " selected" : "") + '>piece</option><option value="kg"' + (guessedUnit === "kg" ? " selected" : "") + '>kg</option><option value="pair"' + (guessedUnit === "pair" ? " selected" : "") + '>pair</option><option value="service"' + (guessedUnit === "service" ? " selected" : "") + '>service</option></select></td>' +
        '<td style="padding:9px"><button type="button" data-approve-review="' + index + '"' + (canApprove ? "" : " disabled") + ' style="background:#147a43;color:#fff;border:0;border-radius:7px;padding:9px 13px;font-weight:700;cursor:pointer;white-space:nowrap">Approve</button></td></tr>';
    }).join("");
    const reviewHead = '<table style="width:100%;min-width:980px;border-collapse:collapse;background:white;font-size:13px;margin:8px 0 20px"><thead><tr style="background:#082b50;color:white"><th style="padding:9px;text-align:left">PDF item</th><th style="padding:9px;text-align:left">Choose category</th><th style="padding:9px;text-align:left">Item name</th><th style="padding:9px;text-align:left">Price ₹</th><th style="padding:9px;text-align:left">Unit</th><th style="padding:9px;text-align:left">Action</th></tr></thead><tbody>';
    const tableHead = '<table style="width:100%;border-collapse:collapse;background:white;font-size:13px;margin:8px 0 20px"><thead><tr style="background:#082b50;color:white"><th style="padding:9px;text-align:left">Category</th><th style="padding:9px;text-align:left">Source item name</th><th style="padding:9px;text-align:left">Website matched name</th><th style="padding:9px;text-align:right">Website price</th><th style="padding:9px;text-align:right">File price</th><th style="padding:9px;text-align:left">Page / Row</th><th style="padding:9px;text-align:left">Result</th></tr></thead><tbody>';
    const reviewFullscreenButton = document.getElementById("lw-open-review-fullscreen");
    if (reviewFullscreenButton) reviewFullscreenButton.style.display = result.rows.length ? "inline-block" : "none";
    preview.innerHTML = result.rows.length
      ? '<p style="font-size:13px;color:#63758a">All ' + result.rows.length + ' extracted file rows are split below. A row is matched only when its website item is uniquely identified. Same-category exact matches are preferred; a single clear spelling variation may be matched. Ambiguous or duplicate rows remain in manual review. No price is changed until you approve.</p>' +
        '<h3 style="color:#17633a;margin:16px 0 6px">Matched names (' + matchedRows.length + ')</h3>' +
        (matchedRows.length ? tableHead + renderRows(matchedRows) + '</tbody></table>' : '<p>No unique name matches found.</p>') +
        '<div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-top:16px"><h3 style="color:#9a5b00;margin:0">Not matched / needs review (' + unmatchedRows.length + ')</h3><button id="lw-approve-all-unmatched" type="button" style="background:#147a43;color:#fff;border:0;border-radius:8px;padding:11px 16px;font-weight:700;cursor:pointer" ' + (unmatchedRows.length ? "" : "disabled") + '>Approve All Not Matched</button></div>' +
        '<p style="font-size:13px;color:#63758a">প্রতিটি Not Matched row-এর category, item name ও price যাচাই/সংশোধন করে পাশের Approve চাপুন। ভুল বা ফাঁকা price থাকলে আগে price লিখুন। একসঙ্গে eligible item approve করতে উপরের button-টিও ব্যবহার করতে পারবেন।</p>' +
        (unmatchedRows.length ? reviewHead + renderReviewRows(unmatchedRows) + '</tbody></table>' : '<p>All PDF rows matched uniquely.</p>')
      : '<p style="padding:12px;background:#fff4d6;border-radius:8px">No explicit priced rows were detected. Nothing has been changed.</p>';
    if ((pendingChanges.length || pendingNewItems.length) && !(ext === "pdf" && extracted.pageCount === 14 && result.rows.length !== 288)) {
      approveButton.disabled = false;
      setStatus("Ready: " + pendingChanges.length + " existing price changes and " + pendingNewItems.length + " auto-categorised new items. One approval saves all eligible rows.");
    } else if (ext === "pdf" && extracted.pageCount === 14 && result.rows.length !== 288) {
      setStatus("PDF audit incomplete: expected 288 priced rows but extracted " + result.rows.length + ". Approval is disabled; nothing has been changed.", true);
    } else {
      setStatus("No safe price changes are ready. Unmatched rows remain for manual review; nothing has been changed.", true);
    }
  } catch (error) {
    console.error("Laundrywala PDF rate import:", error);
    setStatus(error.message || "Could not read this file. Please check the format and try again.", true);
  } finally {
    readButton.disabled = false;
  }
}
async function approveAllReviewRows() {
  const button = document.getElementById("lw-approve-all-unmatched");
  if (!signedOwner || !auth.currentUser || auth.currentUser.email !== OWNER) return showApprovalMessage("Owner sign-in expired. Please sign in again.", true);
  const rows = pendingReviewRows.map((row, index) => ({row,index,tableRow:document.querySelector('[data-review-row="' + index + '"]')}))
    .filter(x => x.tableRow && x.row && x.row.status !== "Approved");
  if (!rows.length) return showApprovalMessage("There are no unmatched rows waiting for approval.", true);
  const ready = [];
  const invalid = [];
  for (const entry of rows) {
    const tr = entry.tableRow;
    const categorySelect = tr.querySelector("[data-review-category]");
    const customCategory = tr.querySelector("[data-custom-category]");
    const category = categorySelect && categorySelect.value === "__new__" ? (customCategory ? customCategory.value.trim() : "") : (categorySelect ? categorySelect.value.trim() : "");
    const name = (tr.querySelector("[data-review-name]") || {}).value?.trim() || "";
    const price = Number((tr.querySelector("[data-review-price]") || {}).value);
    const unit = (tr.querySelector("[data-review-unit]") || {}).value || "";
    if (!category || !name || !Number.isFinite(price) || price <= 0 || price > 100000 || !unit) { invalid.push(entry.index); continue; }
    ready.push({...entry,category,name,price,unit});
  }
  if (!ready.length) return showApprovalMessage("No unmatched rows have complete category, item name, price and unit details. Please fill them in first.", true);
  if (!window.confirm("Approve " + ready.length + " complete unmatched rows in one operation? Incomplete rows will be skipped. Existing items will only have their price updated; duplicate items will not be created.")) return;
  button.disabled = true;
  setStatus("Approving " + ready.length + " unmatched rows together…");
  try {
    const snapshot = await getDoc(catalogRef);
    if (!snapshot.exists()) throw new Error("Live catalogue not found. Nothing saved.");
    const data = snapshot.data();
    const items = getCatalogItems(data).map(p => p.slice());
    const changes = [];
    const approvedEntries = [];
    const skipped = [];
    for (const entry of ready) {
      const sourceName = entry.row.pdfName && entry.row.pdfName !== "(blank item name)" ? entry.row.pdfName : entry.name;
      const sameName = items.map((p,i)=>({p,i})).filter(x=>normalize(x.p[1])===normalize(sourceName));
      const sameCategory = items.map((p,i)=>({p,i})).filter(x=>normalize(x.p[0])===normalize(entry.category)&&normalize(x.p[1])===normalize(sourceName));
      const existing = sameCategory.length===1 ? sameCategory[0] : (sameName.length===1 ? sameName[0] : null);
      if (sameName.length > 1 && sameCategory.length !== 1) { skipped.push(entry.index); continue; }
      if (existing) {
        const oldPrice = Number(existing.p[2]);
        existing.p[2] = entry.price;
        changes.push({category:existing.p[0],name:existing.p[1],unit:existing.p[3],oldPrice,newPrice:entry.price,sourceItem:entry.row.pdfName,sourcePage:entry.row.page,action:"updated-existing-item-price-only"});
      } else {
        if (items.some(p=>normalize(p[1])===normalize(entry.name))) { skipped.push(entry.index); continue; }
        items.push([entry.category,entry.name,entry.price,entry.unit]);
        changes.push({category:entry.category,name:entry.name,unit:entry.unit,oldPrice:null,newPrice:entry.price,sourceItem:entry.row.pdfName,sourcePage:entry.row.page,action:"created-category-or-item"});
      }
      approvedEntries.push(entry);
    }
    if (!changes.length) throw new Error("No unmatched rows could be safely approved. Check duplicate names or category selections.");
    const history = Array.isArray(data.rateHistory) ? data.rateHistory.slice() : [];
    history.unshift({fileName:currentFileName,approvedAt:new Date().toISOString(),approvedBy:OWNER,changeCount:changes.length,changes});
    await setDoc(catalogRef,{...data,items:items.map(p=>({category:p[0],name:p[1],price:Number(p[2]),unit:p[3]})),rateHistory:history.slice(0,10),updatedAt:new Date().toISOString()});
    currentCatalogItems = items.map(p=>p.slice());
    const done = new Set(approvedEntries.map(x=>x.index));
    for (const entry of approvedEntries) {
      entry.row.status = "Approved";
      entry.tableRow.innerHTML = '<td colspan="7" style="padding:12px;background:#e7f4ec;color:#17633a;font-weight:700">✓ Approved and saved: ' + esc(entry.name) + ' — ₹' + entry.price.toLocaleString("en-IN") + ' / ' + esc(entry.unit) + '</td>';
    }
    pendingNewItems = pendingNewItems.filter(item=>!done.has(item.rowIndex));
    window.dispatchEvent(new CustomEvent("lw-catalog-updated",{detail:items}));
    button.textContent = "Approved " + approvedEntries.length + " Rows";
    button.disabled = true;
    setStatus("Bulk approval complete: " + approvedEntries.length + " unmatched rows saved. " + invalid.length + " incomplete and " + skipped.length + " ambiguous/duplicate rows skipped.");
    showApprovalMessage("Bulk approval successful: " + approvedEntries.length + " unmatched rows saved together. " + (invalid.length + skipped.length) + " rows were skipped because details were incomplete or duplicate/ambiguous.");
  } catch (error) {
    console.error("Laundrywala bulk unmatched approval:",error);
    setStatus("Bulk approval failed: " + (error.message || "Please try again."),true);
    showApprovalMessage("Bulk approval failed: " + (error.message || "Please try again."),true);
    button.disabled = false;
  }
}
async function approveReviewRow(rowIndex, button) {
  if (!signedOwner || !auth.currentUser || auth.currentUser.email !== OWNER) return showApprovalMessage("Owner sign-in expired. Please sign in again.", true);
  const row = pendingReviewRows[rowIndex] || null;
  // The source row index is retained on each control so every approval maps to its exact extracted row.
  const tableRow = document.querySelector('[data-review-row="' + rowIndex + '"]');
  if (!tableRow) return;
  const categorySelect = tableRow.querySelector('[data-review-category]');
  const customCategory = tableRow.querySelector('[data-custom-category]');
  const itemInput = tableRow.querySelector('[data-review-name]');
  const priceInput = tableRow.querySelector('[data-review-price]');
  const unitSelect = tableRow.querySelector('[data-review-unit]');
  const category = categorySelect.value === "__new__" ? customCategory.value.trim() : categorySelect.value.trim();
  const name = itemInput.value.trim();
  const price = Number(priceInput.value);
  const unit = unitSelect.value;
  if (!category) return showApprovalMessage("Choose an existing category or enter a new category name for this row.", true);
  if (!name) return showApprovalMessage("Enter an item name before approving this row.", true);
  if (!Number.isFinite(price) || price <= 0 || price > 100000) return showApprovalMessage("Enter a valid price greater than ₹0 before approving this row.", true);
  if (!unit) return showApprovalMessage("Choose a unit before approving this row.", true);
  button.disabled = true;
  setStatus("Saving approved item: " + name + "…");
  try {
    const snapshot = await getDoc(catalogRef);
    if (!snapshot.exists()) throw new Error("Live catalogue not found. Nothing saved.");
    const data = snapshot.data();
    const items = getCatalogItems(data).map(p => p.slice());
    const norm = value => normalize(value);
    // For a row whose original PDF item name already exists, preserve the website
    // item identity. Update its price only; never overwrite category, name or unit.
    const sourceName = row && row.pdfName && row.pdfName !== "(blank item name)" ? row.pdfName : name;
    const sourceNameMatches = items.map((p,i)=>({p,i})).filter(x=>norm(x.p[1])===norm(sourceName));
    const categoryMatches = items.map((p,i)=>({p,i})).filter(x=>norm(x.p[0])===norm(category)&&norm(x.p[1])===norm(sourceName));
    let existingIndex = categoryMatches.length===1 ? categoryMatches[0].i :
      (sourceNameMatches.length===1 ? sourceNameMatches[0].i : -1);
    if (existingIndex < 0 && sourceNameMatches.length > 1) throw new Error("This item already exists in these categories: " + [...new Set(sourceNameMatches.map(x => x.p[0]))].join(", ") + ". Choose the correct existing category. Only its price will be updated; no duplicate will be created.");
    const savedName = existingIndex >= 0 ? items[existingIndex][1] : name;
    const savedCategory = existingIndex >= 0 ? items[existingIndex][0] : category;
    const savedUnit = existingIndex >= 0 ? items[existingIndex][3] : unit;
    const oldPrice = existingIndex >= 0 ? Number(items[existingIndex][2]) : null;
    if (existingIndex >= 0) {
      items[existingIndex][2] = price;
    } else {
      items.push([category, name, price, unit]);
    }
    const history = Array.isArray(data.rateHistory) ? data.rateHistory.slice() : [];
    history.unshift({
      fileName: currentFileName,
      approvedAt: new Date().toISOString(),
      approvedBy: OWNER,
      changeCount: 1,
      changes: [{category:savedCategory,name:savedName,unit:savedUnit,oldPrice,newPrice:price,sourceItem:row ? row.pdfName : name,sourcePage:row ? row.page : "",action:existingIndex >= 0 ? "updated-existing-item-price-only" : "created-category-or-item"}]
    });
    await setDoc(catalogRef, {
      ...data,
      items: items.map(p => ({category:p[0],name:p[1],price:Number(p[2]),unit:p[3]})),
      rateHistory: history.slice(0,10),
      updatedAt: new Date().toISOString()
    });
    currentCatalogItems = items.map(p => p.slice());
    pendingNewItems = pendingNewItems.filter(item => item.rowIndex !== rowIndex);
    if (row) row.status = "Approved";
    window.dispatchEvent(new CustomEvent("lw-catalog-updated", {detail:items}));
    const newCategoryOption = [...document.querySelectorAll('[data-review-category]')];
    for (const select of newCategoryOption) {
      if (![...select.options].some(option => norm(option.value) === norm(category))) {
        const option = document.createElement("option");
        option.value = category;
        option.textContent = category;
        const addNew = select.querySelector('option[value="__new__"]');
        select.insertBefore(option, addNew || null);
      }
    }
    tableRow.innerHTML = '<td colspan="7" style="padding:12px;background:#e7f4ec;color:#17633a;font-weight:700">✓ Approved and saved: ' + esc(savedCategory) + ' → ' + esc(name) + ' — ₹' + price.toLocaleString("en-IN") + ' / ' + esc(unit) + (existingIndex >= 0 ? ' (existing item price updated)' : ' (new item added)') + '</td>';
    showApprovalMessage(existingIndex >= 0 ? ("Approved: " + savedCategory + " → " + savedName + ". Only the price changed; item name, category and unit were kept unchanged.") : ("Approved and saved: " + savedCategory + " → " + savedName + ". New item added."));
  } catch (error) {
    console.error("Laundrywala unmatched row approval:", error);
    showApprovalMessage("Save failed: " + (error.message || "Please try again."), true);
    button.disabled = false;
  }
}

async function approveChanges() {
  const button = document.getElementById("lw-approve-pdf");
  if (!signedOwner || !auth.currentUser || auth.currentUser.email !== OWNER) return showApprovalMessage("Owner sign-in expired. Please sign in again.", true);
  if (!pendingChanges.length && !pendingNewItems.length) return showApprovalMessage("There are no safe rows ready for approval.", true);
  const total = pendingChanges.length + pendingNewItems.length;
  if (!window.confirm("Approve " + total + " eligible rows from " + currentFileName + "? Existing items will have price changed only. New items will be added under their detected categories. Ambiguous/duplicate/unsupported rows will be skipped.")) return;
  button.disabled = true;
  setStatus("Saving all approved prices and new items…");
  try {
    const snapshot = await getDoc(catalogRef);
    if (!snapshot.exists()) throw new Error("Live catalogue not found. No changes saved.");
    const data = snapshot.data();
    const updated = getCatalogItems(data).map(p => p.slice());
    const approved = [];
    const skipped = [];
    for (const change of pendingChanges) {
      const candidates = updated.map((p,i)=>({p,i})).filter(x =>
        normalize(x.p[0]) === normalize(change.category) && normalize(x.p[1]) === normalize(change.name));
      if (candidates.length !== 1) { skipped.push(change.name); continue; }
      const item = candidates[0].p;
      const oldPrice = Number(item[2]);
      item[2] = Number(change.newPrice);
      approved.push({category:item[0],name:item[1],unit:item[3],oldPrice,newPrice:Number(change.newPrice),pdfPage:change.page,action:"updated-existing-item-price-only"});
    }
    for (const item of pendingNewItems) {
      if (updated.some(p => normalize(p[1]) === normalize(item.name))) { skipped.push(item.name); continue; }
      updated.push([item.category,item.name,item.price,item.unit]);
      approved.push({category:item.category,name:item.name,unit:item.unit,oldPrice:null,newPrice:item.price,pdfPage:item.page,action:"created-new-item"});
    }
    if (!approved.length) throw new Error("No eligible rows could be saved. The live catalogue may have changed; please read the file again.");
    const history = Array.isArray(data.rateHistory) ? data.rateHistory.slice() : [];
    history.unshift({fileName:currentFileName,approvedAt:new Date().toISOString(),approvedBy:OWNER,changeCount:approved.length,changes:approved});
    await setDoc(catalogRef,{...data,items:updated.map(p=>({category:p[0],name:p[1],price:Number(p[2]),unit:p[3]})),rateHistory:history.slice(0,10),updatedAt:new Date().toISOString()});
    window.dispatchEvent(new CustomEvent("lw-catalog-updated",{detail:updated}));
    pendingChanges=[]; pendingNewItems=[]; pendingReviewRows=[];
    document.getElementById("lw-pdf-preview").innerHTML="";
    document.getElementById("lw-pdf-summary").innerHTML="";
    showApprovalMessage("Saved " + approved.length + " rows successfully. Existing items: price changed only. New items: automatically categorised and added. " + skipped.length + " rows skipped because they were no longer unique or safe.");
    setStatus("Approved and saved " + approved.length + " rows. " + skipped.length + " rows skipped for safety.");
  } catch(error) {
    console.error("Laundrywala PDF rate approval:",error);
    showApprovalMessage("Save failed: " + (error.message || "Please try again."),true);
    button.disabled=false;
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
