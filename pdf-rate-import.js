import { initializeApp, getApps } from "https://www.gstatic.com/firebasejs/11.10.0/firebase-app.js";
import { getAuth, onAuthStateChanged } from "https://www.gstatic.com/firebasejs/11.10.0/firebase-auth.js";
import { getFirestore, doc, getDoc, setDoc } from "https://www.gstatic.com/firebasejs/11.10.0/firebase-firestore.js";
import * as pdfjsLib from "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.min.mjs";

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
  panel.innerHTML = '<h3 style="margin:0 0 6px;color:#082b50">Update prices from PDF</h3>' +
    '<p style="margin:0 0 14px;color:#63758a">Upload your latest rate card. The website will read the PDF, compare it with current prices and show a review before anything is saved.</p>' +
    '<label for="lw-rate-pdf" style="display:block;font-weight:700;margin-bottom:7px">Rate card PDF</label>' +
    '<input id="lw-rate-pdf" type="file" accept="application/pdf,.pdf" style="display:block;width:100%;padding:10px;background:#fff;border:1px solid #ccd7e2;border-radius:8px">' +
    '<div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:12px"><button id="lw-read-pdf" type="button">Read PDF & Compare</button><button id="lw-approve-pdf" type="button" disabled style="background:#147a43">Approve & Update Website</button></div>' +
    '<p id="lw-pdf-status" role="status" aria-live="polite" style="font-weight:700;margin:12px 0;color:#082b50">Only the authorised owner can use this tool. No changes are published until you approve.</p>' +
    '<div id="lw-pdf-summary"></div><div id="lw-pdf-preview" style="overflow-x:auto"></div>' +
    '<p style="font-size:12px;color:#63758a;margin:12px 0 0">Note: text-based PDFs are supported. Scanned/image-only PDFs need OCR and will be reported if no readable text is found.</p>';
  status.insertAdjacentElement("afterend", panel);
  document.getElementById("lw-read-pdf").addEventListener("click", readPdf);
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
    const lines = [...buckets.entries()].sort((a,b) => b[0] - a[0]).map(([y, parts]) => ({
      page: pageNo,
      y,
      text: parts.sort((a,b) => a.x - b.x).map(x => x.text).join(" ").replace(/\s+/g, " ").trim()
    })).filter(x => x.text);
    allLines.push(...lines);
  }
  return { pageCount: pdf.numPages, lines: allLines };
}
function findPrice(line) {
  // Never treat an arbitrary number (page number, quantity, garment size) as a price.
  const matches = [...String(line).matchAll(/(?:₹|Rs\.?\s*)\s*(\d{1,5}(?:,\d{3})*(?:\.\d{1,2})?)/gi)];
  if (matches.length !== 1) return null;
  const value = Number(matches[0][1].replace(/,/g, ""));
  return Number.isFinite(value) && value > 0 && value <= 100000 ? value : null;
}

function categoryForHeading(text, catalog) {
  const n = normalize(text);
  const aliases = [
    { test: /starch/, category: "Starch" },
    { test: /drycleaning.*women|women.*drycleaning/, category: "Women’s Dry Cleaning" },
    { test: /drycleaning.*men|men.*drycleaning/, category: "Men’s Dry Cleaning" },
    { test: /drycleaning.*kids|kids.*drycleaning|children.*drycleaning/, category: "Kids’ Dry Cleaning" },
    { test: /householddrycleaning/, category: "Household – Dry Cleaning" },
    { test: /accessoriesdrycleaning/, category: "Accessories – Dry Cleaning" },
    { test: /laundrybykg|bykglaundry/, category: "Laundry – By KG" },
    { test: /ironing/, category: "Ironing" },
    { test: /shoe.*helmet|helmet.*shoe/, category: "Shoe & Helmet Cleaning" },
    { test: /sofacleaning/, category: "Sofa Cleaning" },
    { test: /carpetcleaning/, category: "Carpet Cleaning" },
    { test: /curtaincleaning/, category: "Curtain Cleaning" }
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
    const category = categoryForHeading(raw, catalog);
    if (category) {
      activeCategory = category;
      activeSubheading = category === "Sofa Cleaning" ? "Sofa Cleaning" : "";
      continue;
    }
    const price = findPrice(raw);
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

async function readPdf() {
  const input = document.getElementById("lw-rate-pdf");
  const file = input && input.files && input.files[0];
  const readButton = document.getElementById("lw-read-pdf");
  const approveButton = document.getElementById("lw-approve-pdf");
  if (!signedOwner) return setStatus("Please sign in with the authorised owner account first.", true);
  if (!file) return setStatus("Please choose a PDF rate card first.", true);
  if (file.type !== "application/pdf" && !file.name.toLowerCase().endsWith(".pdf")) return setStatus("Please select a PDF file.", true);
  readButton.disabled = true;
  approveButton.disabled = true;
  pendingChanges = [];
  document.getElementById("lw-pdf-preview").innerHTML = "";
  document.getElementById("lw-pdf-summary").innerHTML = "";
  setStatus("Reading PDF pages and comparing prices…");
  try {
    const [extracted, snapshot] = await Promise.all([extractPdfLines(file), getDoc(catalogRef)]);
    if (!snapshot.exists()) throw new Error("The live price catalogue was not found in Firebase.");
    const catalog = getCatalogItems(snapshot.data());
    if (!catalog.length) throw new Error("The current price catalogue is empty.");
    if (!extracted.lines.length) throw new Error("No selectable text was found. This appears to be a scanned PDF; OCR is required.");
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
      ? '<p style="font-size:13px;color:#63758a">Complete PDF rate-row review. Only uniquely matched rows with explicit ₹/Rs prices can be proposed. Unmatched, ambiguous and duplicate rows are never auto-updated.</p><table style="width:100%;border-collapse:collapse;background:white;font-size:13px"><thead><tr style="background:#082b50;color:white"><th style="padding:9px;text-align:left">Category</th><th style="padding:9px;text-align:left">PDF service row</th><th style="padding:9px;text-align:right">Current</th><th style="padding:9px;text-align:right">PDF price</th><th style="padding:9px;text-align:left">Page</th><th style="padding:9px;text-align:left">Review status</th></tr></thead><tbody>' + reviewRows + '</tbody></table>'
      : '<p style="padding:12px;background:#fff4d6;border-radius:8px">No explicit priced rows were detected. Nothing has been changed.</p>';
    if (pendingChanges.length) {
      approveButton.disabled = false;
      setStatus("Review the full PDF row list. Only the matched price changes below are eligible for approval.");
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
