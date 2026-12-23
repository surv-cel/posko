// ================= LINK DATABASE DARI APP.JS LAMA =================
const WORKZONE_SHEET_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vR1zzLfkuctrLA3dvesis1ZJi1-eC8eIQy_h0OV8K5nI6f2dPcOc2g9NC5NUAgQer7i-iM6mqTE_KQv/pub?output=csv";
const NOP_SHEET_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vSTBHJ-S5KYC1Z8zSbgbhIkoIefPRDv3aggjxHO09NyF4nrMmIR2MsTr7DZAYJ8-nf46VQCrKm2aIxg/pub?output=csv";

// ================= STATE =================
const DB_JATIM = new Set();
const DB_BALNUS = new Set();
const DB_REG4 = new Set();
let NOP_DB = {};

let PROCESSED_TICKETS = [];
let ACTIVE_REGION = "ALL";
let LAST_MATRIX_TEXT = "";

// ================= LOAD DATABASE WORKZONE & NOP =================
async function loadDatabases() {
    const statusEl = document.getElementById("dbStatus");
    try {
        const [wzRes, nopRes] = await Promise.all([
            fetch(WORKZONE_SHEET_URL),
            fetch(NOP_SHEET_URL)
        ]);

        // Parse Workzones
        const wzText = await wzRes.text();
        DB_JATIM.clear();
        DB_BALNUS.clear();
        DB_REG4.clear();

        wzText.split(/\r?\n/).filter(l => l.trim()).forEach(line => {
            const cols = line.split(",").map(s => s.trim().toUpperCase());
            if (cols[0] && cols[0] !== "DB_JATIM") DB_JATIM.add(cols[0]);
            if (cols[1] && cols[1] !== "DB_BALNUS") DB_BALNUS.add(cols[1]);
            if (cols[2] && cols[2] !== "REG_4") DB_REG4.add(cols[2]);
        });

        // Parse NOP
        const nopText = await nopRes.text();
        NOP_DB = {};
        nopText.split(/\r?\n/).filter(l => l.trim()).forEach((line, idx) => {
            if (idx === 0) return;
            const cols = line.split(",").map(s => s.trim().toUpperCase());
            if (cols[0] && cols[2]) {
                NOP_DB[cols[0]] = cols[2];
                if (cols[1]) NOP_DB[cols[1]] = cols[2];
            }
        });

        statusEl.textContent = `✅ DB Ready (Jatim: ${DB_JATIM.size}, Balnus: ${DB_BALNUS.size}, Reg4: ${DB_REG4.size}, NOP: ${Object.keys(NOP_DB).length})`;
        statusEl.classList.add("ready");
    } catch (err) {
        console.error(err);
        statusEl.textContent = "⚠️ Gagal memuat database Sheet (cek koneksi/CORS)";
    }
}

// ================= PARSER FILE (.xls / .xlsx / .csv) =================
function readFile(file) {
    const ext = file.name.split(".").pop().toLowerCase();
    const reader = new FileReader();

    reader.onload = (e) => {
        try {
            let rows = [];
            if (ext === "csv") {
                const wb = XLSX.read(e.target.result, { type: "string" });
                rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
            } else {
                const wb = XLSX.read(e.target.result, { type: "array" });
                rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
            }
            processRows(rows);
        } catch (err) {
            console.error(err);
            showToast("❌ Gagal membaca file. Pastikan format .xls/.xlsx/.csv valid.");
        }
    };

    if (ext === "csv") reader.readAsText(file);
    else reader.readAsArrayBuffer(file);
}

// Helper ambil nilai kolom tanpa sensitif huruf besar/kecil
function getCol(row, candidates) {
    const keys = Object.keys(row);
    for (const c of candidates) {
        const found = keys.find(k => k.trim().toUpperCase() === c.toUpperCase());
        if (found) return String(row[found] ?? "").trim();
    }
    return "";
}

// ================= PEMETAAN STATUS KE 4 BUCKET POSKO =================
function mapStatusBucket(rawStatus) {
    const s = (rawStatus || "").toUpperCase();
    if (["NEW", "DRAFT", "OPEN", "QUEUED"].some(k => s.includes(k))) return "OPEN";
    if (["PENDING"].some(k => s.includes(k))) return "PENDING";
    if (["RESOLVED", "CLOSED", "MEDIACARE", "SALAMSIM", "FINALCHECK", "FINISH"].some(k => s.includes(k))) return "CLOSED";
    return "PROGRESS"; // Analysis, Backend, In Progress, dll.
}

function getBucketBadgeClass(bucket) {
    if (bucket === "OPEN") return "b-open";
    if (bucket === "PENDING") return "b-pending";
    if (bucket === "CLOSED") return "b-closed";
    return "b-progress";
}

function getBucketLabel(bucket) {
    if (bucket === "OPEN") return "Open";
    if (bucket === "PENDING") return "Pending";
    if (bucket === "CLOSED") return "Technical Closed";
    return "In Progress";
}

// ================= CARI NOP DARI WORKZONE =================
function findNOP(workzone) {
    const wz = (workzone || "").toUpperCase().trim();
    if (!wz) return "LAINNYA";
    if (NOP_DB[wz]) return NOP_DB[wz];

    for (const [key, val] of Object.entries(NOP_DB)) {
        if (wz.includes(key) || key.includes(wz)) return val;
    }
    return "LAINNYA";
}

// ================= PROSES DATA =================
function processRows(rows) {
    const result = [];

    rows.forEach(row => {
        const regionalRaw = getCol(row, ["REGIONAL", "REGION", "REG"]).toUpperCase().replace(/\s+/g, "");
        const isReg4 = regionalRaw.includes("REG-4") || regionalRaw.includes("REG4") || regionalRaw === "4";
        const isReg5 = regionalRaw.includes("REG-5") || regionalRaw.includes("REG5") || regionalRaw === "5";

        // Hanya ambil REG-4 dan REG-5
        if (!isReg4 && !isReg5) return;

        const workzone = getCol(row, ["WORKZONE", "WZ", "STO"]).toUpperCase();
        const incident = getCol(row, ["INCIDENT", "NO TIKET", "TICKET", "TROUBLE NO"]) || "-";
        const summary = getCol(row, ["SUMMARY", "DESKRIPSI", "HEADLINE", "ISSUE"]) || "-";
        const update = getCol(row, ["LAST_UPDATED_WORK_LOG", "LAST UPDATED WORK LOG", "WORKLOG SUMMARY", "UPDATE", "LAST WORKLOG", "RFO"]) || "-";
        const statusRaw = getCol(row, ["STATUS", "TICKET STATUS"]) || "OPEN";
        const ttr = getCol(row, ["TTR_CUSTOMER", "TTR CUSTOMER", "TTR END TO END", "TTR", "DURASI"]);

        // Tentukan kelompok area (JATIM, JATENG-DIY, BALNUS)
        let area = "";
        if (isReg4 || DB_REG4.has(workzone)) {
            area = "JATENG";
        } else if (DB_BALNUS.has(workzone)) {
            area = "BALNUS";
        } else if (DB_JATIM.has(workzone)) {
            area = "JATIM";
        } else {
            // Fallback jika workzone belum terdaftar di sheet
            area = isReg5 ? "JATIM" : "JATENG";
        }

        result.push({
            incident,
            summary,
            update,
            workzone,
            nop: findNOP(workzone),
            regional: isReg4 ? "REG-4" : "REG-5",
            area,
            statusRaw,
            bucket: mapStatusBucket(statusRaw),
            durasi: formatDurasiCustomer(ttr)
        });
    });

    PROCESSED_TICKETS = result;
    updateMatrixAndStats();
    renderTickets();

    document.getElementById("btnCopyMatrix").disabled = result.length === 0;
    document.getElementById("btnCopyTickets").disabled = result.length === 0;
    showToast(`✅ Berhasil memuat ${result.length} tiket (REG-4 & REG-5)`);
}

function formatDurasiCustomer(ttr) {
    if (ttr === null || ttr === undefined) return "-";
    const raw = String(ttr).trim();
    if (!raw || raw === "-" || raw === "0" || raw === "0.0" || raw === "00:00:00") return "-";

    // Format HH:MM:SS (jaga-jaga jika ada data lama)
    if (raw.includes(":")) {
        const parts = raw.split(":");
        const jam = parseInt(parts[0], 10) || 0;
        const menit = parseInt(parts[1], 10) || 0;
        if (jam > 0 && menit > 0) return `${jam} Jam ${menit} Menit`;
        if (jam > 0) return `${jam} Jam`;
        if (menit > 0) return `${menit} Menit`;
        return "-";
    }

    // Format desimal jam.menit dari TTR_CUSTOMER, misal "8.54" atau "8,54" -> "8 Jam 54 Menit"
    const normalized = raw.replace(",", ".");
    if (/^\d+(\.\d+)?$/.test(normalized)) {
        const [jamStr, menitStr = ""] = normalized.split(".");
        const jam = parseInt(jamStr, 10) || 0;
        const menit = menitStr ? parseInt(menitStr.padEnd(2, "0").slice(0, 2), 10) : 0;

        if (jam > 0 && menit > 0) return `${jam} Jam ${menit} Menit`;
        if (jam > 0) return `${jam} Jam`;
        if (menit > 0) return `${menit} Menit`;
        return "-";
    }

    return raw;
}

// ================= UPDATE MATRIKS & KARTU STATISTIK =================
function updateMatrixAndStats() {
    const counts = {
        JATIM: { OPEN: 0, PROGRESS: 0, PENDING: 0, CLOSED: 0, total: 0 },
        JATENG: { OPEN: 0, PROGRESS: 0, PENDING: 0, CLOSED: 0, total: 0 },
        BALNUS: { OPEN: 0, PROGRESS: 0, PENDING: 0, CLOSED: 0, total: 0 }
    };

    PROCESSED_TICKETS.forEach(t => {
        counts[t.area][t.bucket]++;
        counts[t.area].total++;
    });

    const tot = {
        OPEN: counts.JATIM.OPEN + counts.JATENG.OPEN + counts.BALNUS.OPEN,
        PROGRESS: counts.JATIM.PROGRESS + counts.JATENG.PROGRESS + counts.BALNUS.PROGRESS,
        PENDING: counts.JATIM.PENDING + counts.JATENG.PENDING + counts.BALNUS.PENDING,
        CLOSED: counts.JATIM.CLOSED + counts.JATENG.CLOSED + counts.BALNUS.CLOSED
    };

    document.getElementById("statTotal").textContent = PROCESSED_TICKETS.length;
    document.getElementById("statJatim").textContent = counts.JATIM.total;
    document.getElementById("statJateng").textContent = counts.JATENG.total;
    document.getElementById("statBalnus").textContent = counts.BALNUS.total;

    LAST_MATRIX_TEXT = `[Open | In Progress | Pending | Technical Closed]
1. Jatim : [ ${counts.JATIM.OPEN} | ${counts.JATIM.PROGRESS} | ${counts.JATIM.PENDING} | ${counts.JATIM.CLOSED} ]
2. Jateng-DIY : [ ${counts.JATENG.OPEN} | ${counts.JATENG.PROGRESS} | ${counts.JATENG.PENDING} | ${counts.JATENG.CLOSED} ]
3. Balnus : [ ${counts.BALNUS.OPEN} | ${counts.BALNUS.PROGRESS} | ${counts.BALNUS.PENDING} | ${counts.BALNUS.CLOSED} ]
Total : [ ${tot.OPEN} | ${tot.PROGRESS} | ${tot.PENDING} | ${tot.CLOSED} ]`;

    document.getElementById("matrixOutput").textContent = LAST_MATRIX_TEXT;
}

// ================= FILTER & RENDER PER #NOP =================
function getFilteredTickets() {
    const q = document.getElementById("searchInput").value.trim().toUpperCase();
    return PROCESSED_TICKETS.filter(t => {
        if (ACTIVE_REGION !== "ALL" && t.area !== ACTIVE_REGION) return false;
        if (!q) return true;
        return t.incident.toUpperCase().includes(q) ||
               t.nop.toUpperCase().includes(q) ||
               t.workzone.toUpperCase().includes(q) ||
               t.summary.toUpperCase().includes(q);
    });
}

function groupByNOP(tickets) {
    const grouped = {};
    tickets.forEach(t => {
        if (!grouped[t.nop]) grouped[t.nop] = [];
        grouped[t.nop].push(t);
    });
    return grouped;
}

function renderTickets() {
    const container = document.getElementById("ticketContainer");
    const filtered = getFilteredTickets();

    if (!filtered.length) {
        container.innerHTML = `<div class="empty-state">Tidak ada tiket yang cocok dengan filter.</div>`;
        return;
    }

    const grouped = groupByNOP(filtered);
    const sortedNops = Object.keys(grouped).sort();

    container.innerHTML = sortedNops.map(nop => {
        const items = grouped[nop];
        const cardsHtml = items.map((t, idx) => `
            <div class="ticket-card">
                <div class="ticket-head">
                    <span class="ticket-inc">${idx + 1}. ${t.incident}</span>
                    <div class="badges">
                        <span class="badge b-region">${t.area === "JATENG" ? "JATENG-DIY" : t.area} (${t.regional})</span>
                        <span class="badge b-wz">WZ: ${t.workzone || "-"}</span>
                        <span class="badge ${getBucketBadgeClass(t.bucket)}">${getBucketLabel(t.bucket)}</span>
                    </div>
                </div>
                <div class="ticket-summary">${t.summary}</div>
                <div class="ticket-meta">
                    <span><b>Update :</b> ${t.update}</span>
                    <span><b>⏱️ Durasi :</b> ${t.durasi}</span>
                </div>
            </div>
        `).join("");

        return `
            <div class="nop-group">
                <div class="nop-title">#NOP ${nop} : (${items.length} tiket)</div>
                ${cardsHtml}
            </div>
        `;
    }).join("");
}

// ================= COPY FUNCTIONS =================
function copyMatrix() {
    if (!LAST_MATRIX_TEXT) return;
    navigator.clipboard.writeText(LAST_MATRIX_TEXT)
        .then(() => showToast("📋 Rekap matriks berhasil di-copy!"));
}

function copyTicketList() {
    const filtered = getFilteredTickets();
    if (!filtered.length) return;

    const grouped = groupByNOP(filtered);
    const sortedNops = Object.keys(grouped).sort();

    let text = "";
    sortedNops.forEach(nop => {
        text += `#NOP ${nop} :\n`;
        grouped[nop].forEach((t, idx) => {
            text += `${idx + 1}. ${t.incident}\n${t.summary}\nUpdate : ${t.update}\n⏱️ Durasi : ${t.durasi}\n\n`;
        });
        text += "\n";
    });

    navigator.clipboard.writeText(text.trim())
        .then(() => showToast("📋 Daftar tiket per #NOP berhasil di-copy!"));
}

function showToast(msg) {
    const toast = document.getElementById("toast");
    toast.textContent = msg;
    toast.classList.add("show");
    clearTimeout(window._toastTimer);
    window._toastTimer = setTimeout(() => toast.classList.remove("show"), 2600);
}

// ================= EVENT LISTENERS =================
document.addEventListener("DOMContentLoaded", () => {
    loadDatabases();

    const fileInput = document.getElementById("fileInput");
    const dropZone = document.getElementById("dropZone");

    fileInput.addEventListener("change", e => {
        const file = e.target.files[0];
        if (!file) return;
        document.getElementById("fileName").textContent = `File terpilih: ${file.name}`;
        readFile(file);
    });

    dropZone.addEventListener("dragover", e => {
        e.preventDefault();
        dropZone.classList.add("dragover");
    });

    dropZone.addEventListener("dragleave", () => dropZone.classList.remove("dragover"));

    dropZone.addEventListener("drop", e => {
        e.preventDefault();
        dropZone.classList.remove("dragover");
        const file = e.dataTransfer.files[0];
        if (!file) return;
        document.getElementById("fileName").textContent = `File terpilih: ${file.name}`;
        readFile(file);
    });

    document.querySelectorAll("#regionTabs .tab").forEach(btn => {
        btn.addEventListener("click", () => {
            document.querySelectorAll("#regionTabs .tab").forEach(b => b.classList.remove("active"));
            btn.classList.add("active");
            ACTIVE_REGION = btn.dataset.region;
            renderTickets();
        });
    });

    document.getElementById("searchInput").addEventListener("input", renderTickets);
    document.getElementById("btnCopyMatrix").addEventListener("click", copyMatrix);
    document.getElementById("btnCopyTickets").addEventListener("click", copyTicketList);
});
