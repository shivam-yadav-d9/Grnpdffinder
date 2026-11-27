// =====================================================================
// PDF-Finder: bulk-retrieve purchase invoice PDFs for a list of GRNs
// =====================================================================
//
// Usage:
//   node index.js "<PDF folder>" ["<GRN excel file>"]
//
//   node index.js "E:\Invoices"                     -> uses the first Excel/CSV in ./input
//   node index.js "E:\Invoices" ".\input\GRN.xlsx"
//   node index.js "E:\Invoices" --rescan            -> ignore the cached PDF index
//
// Or set PDF_ROOTS / GRN_FILE below and just run: node index.js
// =====================================================================

const XLSX = require("xlsx");
const fs = require("fs-extra");
const path = require("path");

// ---------------- CONFIG ----------------
const PDF_ROOTS = [
    // String.raw`E:\Invoice Backup`,   // more than one folder is allowed
];
const GRN_FILE = "";                    // empty = first .xlsx/.xlsb/.xls/.csv in ./input
const INPUT_FOLDER = "./input";
const OUTPUT_FOLDER = "./output";
const REPORT_FILE = "./report.xlsx";
const INDEX_CACHE = "./pdf-index.json"; // scanning a big drive is slow, so the index is cached
const MIN_GRN_DIGITS = 6;               // number runs this long in a file name count as GRN candidates
// ----------------------------------------

const args = process.argv.slice(2);
const rescan = args.includes("--rescan");
const positional = args.filter(a => !a.startsWith("--"));

const roots = positional[0] ? [positional[0]] : PDF_ROOTS;
if (!roots.length) {
    console.log('Give the PDF folder: node index.js "E:\\Invoices"');
    process.exit(1);
}
for (const r of roots) {
    if (!fs.existsSync(r)) {
        console.log("PDF folder not found:", r);
        process.exit(1);
    }
}

// ===============================
// READ GRN LIST
// ===============================

function pickGrnFile() {
    if (positional[1]) return positional[1];
    if (GRN_FILE) return GRN_FILE;
    fs.ensureDirSync(INPUT_FOLDER);
    const f = fs.readdirSync(INPUT_FOLDER)
        .filter(n => /\.(xlsx|xlsb|xls|xlsm|csv)$/i.test(n) && !n.startsWith("~$"));
    if (!f.length) {
        console.log(`No GRN file found. Put the GRN Excel in ${INPUT_FOLDER} or pass its path.`);
        process.exit(1);
    }
    if (f.length > 1) console.log("Several files in input, using:", f[0]);
    return path.join(INPUT_FOLDER, f[0]);
}

const grnFile = pickGrnFile();
console.log("GRN file:", grnFile);
const workbook = XLSX.readFile(grnFile);

const clean = v => String(v ?? "").trim();
const normGrn = v => clean(v).replace(/\.0+$/, "").replace(/\s+/g, "");

// Find the header row and the GRN / State / FY columns on a sheet.
function findColumns(rows) {
    for (let r = 0; r < Math.min(rows.length, 30); r++) {
        const row = rows[r].map(c => clean(c).toLowerCase());
        const grn = row.findIndex(c => /\bgrn\b|grn\s*no|grn\s*number|mat.*doc|material\s*document/.test(c));
        if (grn === -1) continue;
        return {
            header: r,
            grn,
            state: row.findIndex(c => /state|plant|region/.test(c)),
            fy: row.findIndex(c => /\bfy\b|financial\s*year|fiscal/.test(c)),
        };
    }
    return null;
}

const grnRows = [];   // { grn, state, fy, sheet }
const seen = new Set();

for (const sheetName of workbook.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, defval: "", raw: false });
    if (!rows.length) continue;

    const cols = findColumns(rows);
    if (!cols) {
        console.log(`Sheet "${sheetName}": no GRN column found, skipped. First row:`, rows[0].slice(0, 12));
        continue;
    }

    let count = 0;
    for (let i = cols.header + 1; i < rows.length; i++) {
        const grn = normGrn(rows[i][cols.grn]);
        if (!/^\d+$/.test(grn) || seen.has(grn)) continue;
        seen.add(grn);
        grnRows.push({
            grn,
            // If there is no State column, use the sheet name (e.g. one sheet per state)
            state: cols.state >= 0 ? clean(rows[i][cols.state]) : sheetName,
            fy: cols.fy >= 0 ? clean(rows[i][cols.fy]) : "",
            sheet: sheetName,
        });
        count++;
    }
    console.log(`Sheet "${sheetName}": ${count} GRNs (GRN column "${rows[cols.header][cols.grn]}")`);
}

if (!grnRows.length) {
    console.log("No GRNs read. Check the sheet headers printed above.");
    process.exit(1);
}
console.log("Total unique GRNs:", grnRows.length);

// ===============================
// SCAN PDFS (cached)
// ===============================

let pdfMap = new Map();   // number-in-filename -> [full paths]
let pdfCount = 0;

function addPdf(fullPath) {
    pdfCount++;
    const name = path.basename(fullPath, path.extname(fullPath));
    const nums = new Set(name.match(new RegExp(`\\d{${MIN_GRN_DIGITS},}`, "g")) || []);
    for (const n of nums) {
        if (!pdfMap.has(n)) pdfMap.set(n, []);
        pdfMap.get(n).push(fullPath);
    }
}

function scan(folder) {
    let entries;
    try {
        entries = fs.readdirSync(folder, { withFileTypes: true });
    } catch {
        return;
    }
    for (const e of entries) {
        const full = path.join(folder, e.name);
        if (e.isDirectory()) scan(full);
        else if (e.name.toLowerCase().endsWith(".pdf")) addPdf(full);
    }
    if (pdfCount && pdfCount % 5000 < entries.length) process.stdout.write(`\r  PDFs scanned: ${pdfCount}`);
}

const cacheKey = roots.map(r => path.resolve(r)).join("|");
let cache = null;
if (!rescan && fs.existsSync(INDEX_CACHE)) {
    try { cache = fs.readJsonSync(INDEX_CACHE); } catch { cache = null; }
}

if (cache && cache.key === cacheKey) {
    pdfMap = new Map(cache.entries);
    pdfCount = cache.pdfCount;
    console.log(`\nUsing cached PDF index from ${cache.created} (run with --rescan to refresh)`);
} else {
    console.log("\nScanning PDF folders (first run on a big drive can take a while)...");
    for (const r of roots) scan(r);
    process.stdout.write("\n");
    fs.writeJsonSync(INDEX_CACHE, {
        key: cacheKey,
        created: new Date().toISOString(),
        pdfCount,
        entries: [...pdfMap],
    });
}
console.log("Total PDFs:", pdfCount);
console.log("Unique numbers in file names:", pdfMap.size);

// ===============================
// COPY MATCHES
// ===============================

const safe = s => clean(s).replace(/[<>:"/\\|?*]+/g, "_") || "Unknown";

fs.ensureDirSync(OUTPUT_FOLDER);
const report = [];
const summary = new Map();   // state -> { total, found }
let found = 0;

grnRows.forEach((row, idx) => {
    const files = pdfMap.get(row.grn) || [];
    const destDir = path.join(OUTPUT_FOLDER, safe(row.state), row.fy ? safe(row.fy) : "");
    const copied = [];

    files.forEach((src, k) => {
        fs.ensureDirSync(destDir);
        const dest = path.join(destDir, files.length > 1 ? `${row.grn}_${k + 1}.pdf` : `${row.grn}.pdf`);
        try {
            fs.copyFileSync(src, dest);
            copied.push(src);
        } catch (err) {
            console.log(`Copy failed for ${src}: ${err.message}`);
        }
    });

    const s = summary.get(row.state) || { total: 0, found: 0 };
    s.total++;
    if (copied.length) { s.found++; found++; }
    summary.set(row.state, s);

    report.push({
        Serial: idx + 1,
        Sheet: row.sheet,
        State: row.state,
        FY: row.fy,
        GRN: row.grn,
        Status: copied.length ? "FOUND" : "NOT FOUND",
        PDFsFound: copied.length,
        SourcePaths: copied.join("\n"),
    });

    if ((idx + 1) % 500 === 0) console.log(`  processed ${idx + 1}/${grnRows.length}`);
});

// ===============================
// SAVE REPORT
// ===============================

const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(report), "Report");
XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(
    [...summary].map(([state, s]) => ({ State: state, GRNs: s.total, Found: s.found, NotFound: s.total - s.found }))
), "Summary");
XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(report.filter(r => r.Status === "NOT FOUND")), "Not Found");
XLSX.writeFile(wb, REPORT_FILE);

console.log("\n==============================");
console.log("Finished");
console.log("==============================");
for (const [state, s] of summary) console.log(`${state}: ${s.found}/${s.total} found`);
console.log("Found:", found);
console.log("Not Found:", grnRows.length - found);
console.log("Output folder:", path.resolve(OUTPUT_FOLDER));
console.log("Report:", path.resolve(REPORT_FILE));
