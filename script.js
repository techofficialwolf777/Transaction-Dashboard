let originalData = [];
let filteredData = [];

let statusChart = null;
let typeChart = null;
let creditDebitChart = null;
let hourChart = null;


// =============================================
// FILE UPLOAD
// =============================================

const excelFile = document.getElementById("excelFile");

if (excelFile) {
    excelFile.addEventListener("change", handleFile);
}


function handleFile(event) {
    const file = event.target.files?.[0];

    if (!file) return;

    console.log("Excel upload started:", file.name, file.size);

    if (typeof XLSX === "undefined") {
        alert("Error: XLSX library load ആയിട്ടില്ല.");
        console.error("XLSX is undefined. Check SheetJS script.");
        return;
    }

    const reader = new FileReader();

    reader.onerror = function () {
        console.error("FileReader error:", reader.error);
        alert("Excel file വായിക്കാൻ കഴിഞ്ഞില്ല. File വീണ്ടും തിരഞ്ഞെടുക്കുക.");
    };

    reader.onload = function (e) {
        try {
            if (!e.target.result) {
                throw new Error("Excel file is empty.");
            }

            const workbook = XLSX.read(
                e.target.result,
                {
                    type: "array",
                    cellDates: true
                }
            );

            if (!workbook.SheetNames.length) {
                throw new Error("Excel workbook contains no sheets.");
            }

            const sheet =
                workbook.Sheets[workbook.SheetNames[0]];

            const data = XLSX.utils.sheet_to_json(
                sheet,
                { defval: "" }
            );

            if (!data.length) {
                throw new Error(
                    "Selected Excel sheet contains no data rows."
                );
            }

            originalData = data.map(cleanRow);
            filteredData = [...originalData];

            initializeFilters();
            renderDashboard();

            console.log(
                "Excel upload successful:",
                originalData.length,
                "rows"
            );

        } catch (error) {
            console.error("Excel parsing/rendering error:", error);

            alert(
                "Excel Error: " +
                (error?.message || String(error))
            );
        }
    };

    reader.readAsArrayBuffer(file);
}


// =============================================
// CLEAN DATA
// =============================================

function cleanRow(row) {

    const clean = {};

    Object.keys(row).forEach(key => {

        const cleanKey =
            String(key)
                .trim()
                .replace(/\s+/g, " ");

        clean[cleanKey] = row[key];

    });

    return clean;
}


// =============================================
// COLUMN FINDER
// =============================================

function getColumn(row, possibleNames) {

    if (!row) return "";

    const keys = Object.keys(row);

    for (const wanted of possibleNames) {

        const wantedClean =
            String(wanted)
                .toLowerCase()
                .trim()
                .replace(/\s+/g, " ");

        const exact =
            keys.find(key =>
                String(key)
                    .toLowerCase()
                    .trim()
                    .replace(/\s+/g, " ")
                    === wantedClean
            );

        if (exact !== undefined) {
            return row[exact];
        }
    }

    return "";
}


// =============================================
// UTR / TRANSACTION REFERENCE
// =============================================

function getUTR(row) {

    const explicit = String(
        getColumn(row, [
            "UTR",
            "UTR No",
            "UTR Number",
            "UTRNO",
            "Transaction UTR",
            "Transaction ID",
            "Txn ID",
            "Reference",
            "Reference No"
        ]) || ""
    ).trim();

    if (explicit) return explicit;

    return extractTransactionReference(row);
}

// DPB UTR/reference is embedded in the remark, e.g.
// DPB-1821045324-W444-31458593
function extractTransactionReference(row) {
    const text = `${getEntryType(row)} ${getRemark(row)}`;
    const keys = categoryKeys.map(item => String(item.key).trim()).filter(Boolean).sort((a,b) => b.length-a.length);
    for (const key of keys) {
        const match = text.match(new RegExp("\\b" + escapeRegExp(key) + "\\s*-\\s*[A-Z0-9]+(?:-[A-Z0-9]+)*", "i"));
        if (match) return match[0].replace(/\\s+/g, "").toUpperCase();
    }
    return "";
}

// =============================================
// REVD / REV DETECTION
// =============================================

function isREVD(row) {

    const text = `${getEntryType(row)} ${getRemark(row)}`.toUpperCase();

    return (
        /\bREVD\b/.test(text) ||
        /\bREV\b/.test(text) && Boolean(getConfiguredKeyFromText(text)) ||
        text.includes("REVERSE DEBIT") ||
        text.includes("REVERSED DEBIT")
    );
}

// =============================================
// REMARK
// =============================================

function getRemark(row) {

    return String(
        getColumn(row, [
            "Remark",
            "Remarks",
            "Description",
            "Narration",
            "Transaction Remark"
        ]) || ""
    ).trim();
}


// =============================================
// USER / FROM TO
// =============================================

function getUser(row) {

    return String(
        getColumn(row, [
            "Fromto",
            "From / To",
            "From To",
            "From/To",
            "User",
            "Username",
            "User Name",
            "Name"
        ]) || "Unknown"
    ).trim();
}


// =============================================
// CREDIT
// =============================================

function getCredit(row) {

    return Math.abs(
        num(
            getColumn(row, [
                "Credit"
            ])
        )
    );
}


// =============================================
// DEBIT
// =============================================

function getDebit(row) {

    return Math.abs(
        num(
            getColumn(row, [
                "Debit"
            ])
        )
    );
}


// =============================================
// AMOUNT
// CREDIT / DEBIT ONLY
// PTS IS COMPLETELY IGNORED
// =============================================

function getAmount(row) {

    const credit = getCredit(row);
    const debit = getDebit(row);

    // If Credit exists, use Credit
    if (credit > 0) {
        return credit;
    }

    // Otherwise use Debit
    if (debit > 0) {
        return debit;
    }

    return 0;
}


// =============================================
// NUMBER
// =============================================

function num(value) {

    if (
        value === null ||
        value === undefined ||
        value === ""
    ) {
        return 0;
    }

    if (typeof value === "number") {
        return isFinite(value) ? value : 0;
    }

    const cleaned =
        String(value)
            .replace(/,/g, "")
            .replace(/[₹$€£]/g, "")
            .trim();

    return Number(cleaned) || 0;
}


// =============================================
// DATE
// =============================================

function parseDate(value) {

    if (value instanceof Date) {

        if (!isNaN(value.getTime())) {
            return value;
        }

        return null;
    }


    if (typeof value === "number") {

        if (value > 20000) {

            const excelEpoch =
                new Date(
                    Date.UTC(1899, 11, 30)
                );

            const date =
                new Date(
                    excelEpoch.getTime()
                    + value * 86400000
                );

            return isNaN(date.getTime())
                ? null
                : date;
        }
    }


    if (!value) return null;


    const stringValue =
        String(value).trim();


    // DD/MM/YYYY or DD-MM-YYYY
    const dmy =
        stringValue.match(
            /^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})/
        );

    if (dmy) {

        const day = Number(dmy[1]);
        const month = Number(dmy[2]) - 1;
        const year = Number(dmy[3]);

        const date =
            new Date(
                year,
                month,
                day
            );

        return isNaN(date.getTime())
            ? null
            : date;
    }


    const date =
        new Date(stringValue);

    if (!isNaN(date.getTime())) {
        return date;
    }


    return null;
}


function getRowDate(row) {

    return getColumn(row, [
        "Date",
        "Transaction Date",
        "Txn Date",
        "Created Date",
        "Created At",
        "Date Time",
        "Timestamp",
        "Time"
    ]);
}


function formatDateInput(date) {

    if (!date) return "";

    const y =
        date.getFullYear();

    const m =
        String(
            date.getMonth() + 1
        ).padStart(2, "0");

    const d =
        String(
            date.getDate()
        ).padStart(2, "0");

    return `${y}-${m}-${d}`;
}


function formatDate(value) {

    const date =
        parseDate(value);

    if (!date) {
        return value || "";
    }

    return date.toLocaleString(
        "en-IN",
        {
            day: "2-digit",
            month: "2-digit",
            year: "numeric",
            hour: "2-digit",
            minute: "2-digit"
        }
    );
}


// =============================================
// ENTRY TYPE
// =============================================

function getEntryType(row) {

    return String(
        getColumn(row, [
            "Type",
            "Entry Type",
            "Transaction Type",
            "Category"
        ]) || ""
    )
        .trim()
        .toUpperCase();
}


// =============================================
// STATUS
// =============================================

function getStatus(row) {

    const text =
        (
            getRemark(row)
            + " "
            + getEntryType(row)
        )
            .toUpperCase();


    if (
        text.includes("REJECTED") ||
        text.includes("REJECT")
    ) {
        return "Rejected";
    }


    if (
        text.includes("HOLD")
    ) {
        return "Hold";
    }


    if (
        text.includes("SUCCESSFUL") ||
        text.includes("SUCCESS") ||
        text.includes("COMPLETED")
    ) {
        return "Successful";
    }


    return "Other";
}


// =============================================
// NORMAL TYPE
// =============================================

// =============================================
// USER-EDITABLE EXCEL CATEGORY KEYS
// =============================================
const DEFAULT_CATEGORY_KEYS = [
    { name: "DPB", key: "DPB" },
    { name: "ESD", key: "ESD" },
    { name: "GP", key: "GP" },
    { name: "DTD", key: "DTD" },
    { name: "UPD", key: "UPD" },
    { name: "FFPAY", key: "FFPAY" }
];
let categoryKeys = loadCategoryKeys();

function loadCategoryKeys() {
    try {
        const saved = JSON.parse(localStorage.getItem("transactionDashboardCategoryKeys") || "null");
        if (Array.isArray(saved) && saved.length) return saved.filter(x => x && x.name && x.key);
    } catch (e) {}
    return DEFAULT_CATEGORY_KEYS.map(x => ({...x}));
}
function saveCategoryKeys() {
    localStorage.setItem("transactionDashboardCategoryKeys", JSON.stringify(categoryKeys));
    renderCategoryKeySettings();
    renderCategorySection();
}
function escapeRegExp(value) {
    return String(value).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}
function getConfiguredKeyFromText(text) {
    const upper = String(text || "").toUpperCase();
    const sorted = [...categoryKeys].sort((a,b) => String(b.key).length - String(a.key).length);
    for (const item of sorted) {
        const key = String(item.key || "").trim().toUpperCase();
        if (!key) continue;
        // Match code as a token, allow spaces before a hyphen (e.g. EXP -UTR).
        const re = new RegExp("(^|[^A-Z0-9])" + escapeRegExp(key) + "(?=\\s*(?:-|\\b|$))", "i");
        if (re.test(upper)) return key;
    }
    return "";
}
function initializeCategorySettings() {
    const toggle = document.getElementById("toggleCategorySettings");
    const panel = document.getElementById("categorySettings");
    // The modal toggle is handled once by the shared modal controller at the end of this file.
    if (toggle && panel) toggle.setAttribute("aria-controls", "categorySettings");
    const form = document.getElementById("addCategoryKeyForm");
    if (form) form.addEventListener("submit", e => {
        e.preventDefault();
        const name = document.getElementById("newCategoryName").value.trim();
        const key = document.getElementById("newCategoryKey").value.trim().toUpperCase();
        if (!name || !key) return;
        if (categoryKeys.some(x => x.key.toUpperCase() === key)) {
            alert("This Excel key already exists. Please use a unique key.");
            return;
        }
        categoryKeys.push({name, key});
        document.getElementById("newCategoryName").value = "";
        document.getElementById("newCategoryKey").value = "";
        saveCategoryKeys();
    });
    const save = document.getElementById("saveCategorySettings");
    if (save) save.addEventListener("click", () => {
        const rows = [...document.querySelectorAll(".key-editor-row[data-index]")];
        const next = [];
        for (const row of rows) {
            const name = row.querySelector(".key-name").value.trim();
            const key = row.querySelector(".key-code").value.trim().toUpperCase();
            if (!name || !key) { alert("Card name and Excel key cannot be empty."); return; }
            if (next.some(x => x.key === key)) { alert("Duplicate Excel key: " + key); return; }
            next.push({name, key});
        }
        if (!next.length) { alert("Keep at least one Excel key."); return; }
        categoryKeys = next;
        saveCategoryKeys();
    });
    renderCategoryKeySettings();
}
function renderCategoryKeySettings() {
    const host = document.getElementById("categoryKeyRows");
    if (!host) return;
    host.innerHTML = categoryKeys.map((item, i) => `
        <div class="key-editor-row" data-index="${i}">
            <input class="key-name" aria-label="Card name" value="${escapeHTML(item.name)}">
            <input class="key-code" aria-label="Excel key" value="${escapeHTML(item.key)}">
            <button type="button" class="key-remove" data-remove-key="${i}">Remove</button>
        </div>`).join("");
    host.querySelectorAll("[data-remove-key]").forEach(btn => btn.addEventListener("click", () => {
        if (categoryKeys.length <= 1) { alert("At least one key is required."); return; }
        categoryKeys.splice(Number(btn.dataset.removeKey), 1);
        saveCategoryKeys();
    }));
}
function renderDynamicCategoryCards(categories) {
    const grid = document.getElementById("dynamicCategoryGrid");
    if (!grid) return;
    grid.innerHTML = categoryKeys.map((item, i) => {
        const id = "customCategory" + i;
        const count = categories[item.key]?.length || 0;
        const amount = (categories[item.key] || []).reduce((sum, row) => sum + getAmount(row), 0);
        return `<article class="category-card dynamic-category-card category-tone-${i % 6}">
            <span>${escapeHTML(item.name)} <small class="category-key-label">KEY: ${escapeHTML(item.key)}</small></span>
            <div class="summary-value"><strong id="${id}Count">${count.toLocaleString()}</strong>
                <button type="button" class="copy-btn" onclick="copySummaryValue('${id}Count','count')" title="Copy count">⧉</button></div>
            <div class="summary-value"><small id="${id}Amount">NPR ${money(amount)}</small>
                <button type="button" class="copy-btn" onclick="copySummaryValue('${id}Amount','amount')" title="Copy amount">⧉</button></div>
        </article>`;
    }).join("");
}

function getType(row) {
    const text = (getRemark(row) + " " + getEntryType(row)).toUpperCase();
    return getConfiguredKeyFromText(text) || "Other";
}

// =============================================
// FFPAY DETECTION
// =============================================

function isFFPay(row) {

    const text = (
        getEntryType(row) + " " + getRemark(row)
    ).toUpperCase();

    return /\bFFPAY\s*-\s*/.test(text);
}


// =============================================
// FFPAY SUMMARY
// =============================================

function renderFFPaySummary() {

    const rows = filteredData.filter(row =>
        isFFPay(row)
    );

    const count = rows.length;

    const amount = rows.reduce(
        (sum, row) => sum + getAmount(row),
        0
    );

    setText(
        "ffpayCount",
        count.toLocaleString()
    );

    setText(
        "ffpayAmount",
        "₹" + money(amount)
    );
}


// =============================================
// BONUS TYPE
// =============================================

function getBonusType(row) {

    const type =
        getEntryType(row)
            .replace(/\s+/g, " ")
            .trim();


    const remark =
        getRemark(row)
            .toUpperCase()
            .replace(/\s+/g, " ")
            .trim();


    const text =
        `${type} ${remark}`;


    // REVERSE BONUS
    if (
        text.includes("REVB") ||
        text.includes("REVERSE BONUS") ||
        text.includes("REVERSE-BONUS") ||
        text.includes("REVERSE BONUS")
    ) {
        return "REVB - REVERSE BONUS";
    }


    // REFER BONUS
    if (
        text.includes("REFER - BONUS") ||
        text.includes("REFER BONUS") ||
        text.includes("REFER-BONUS") ||
        text.includes("REFFRAL BONUS") ||
        text.includes("REFERRAL BONUS")
    ) {
        return "REFER - BONUS";
    }


    // WELCOME BONUS
    if (
        text.includes("WELCOME BONUS") ||
        text.includes("WELCOME-BONUS")
    ) {
        return "WELCOME BONUS";
    }


    // WEEKLY CASHBACK
    if (
        text.includes("WEEKLY CASHBACK BONUS") ||
        text.includes("WEEKLY CASHBACK")
    ) {
        return "WEEKLY CASHBACK BONUS";
    }


    // NORMAL BONUS
    if (
        text.includes("BONUS:-") ||
        text.includes("BONUS -") ||
        text.includes("BONUS:") ||
        /\bBONUS\b/.test(text)
    ) {
        return "BONUS:-";
    }


    return null;
}


// =============================================
// BONUS DETECTION
// =============================================

function isBonus(row) {

    return getBonusType(row) !== null;
}


// =============================================
// REVERSAL DETECTION
// =============================================

function isReversal(row) {

    const type = getEntryType(row).toUpperCase();
    const remark = getRemark(row).toUpperCase();
    const text = `${type} ${remark}`;

    return (
        isREVD(row) ||
        /\bREVB\b/.test(text) ||
        /\bREV\b/.test(text) ||
        text.includes("REVERSE BONUS") ||
        text.includes("REVERSAL") ||
        text.includes("REVERSED")
    );
}

// =============================================
// ₹1 DETECTION
// =============================================

function isOneRupee(row) {

    const credit = getCredit(row);
    const debit = getDebit(row);

    // A ₹1 transaction is counted once whenever either side of the
    // transaction is exactly ₹1. This avoids missing ₹1 rows when the
    // statement contains a zero/empty opposite column.
    return (
        Math.abs(credit - 1) < 0.000001 ||
        Math.abs(debit - 1) < 0.000001
    );
}


// =============================================
// NORMAL CATEGORY
// =============================================

function getCategory(row) {
    const type = getType(row);
    return categoryKeys.some(item => item.key.toUpperCase() === type.toUpperCase()) ? type : "Other";
}


function classifyRows(rows) {

    const result = {
        normal: [],
        bonus: [],
        reversal: [],
        oneRupee: [],
        revd: []
    };

    // ---------------------------------------------------------
    // REVERSED / DUPLICATE UTR HANDLING
    // ---------------------------------------------------------
    // Some statement files contain a REVD row. Some files contain
    // the reversal credit but the REVD text is missing. In both cases
    // the business rule is the same:
    //
    //   1st debit for that UTR  -> EXCLUDE from main totals
    //   reversal/credit row    -> EXCLUDE from main totals
    //   later debit            -> VALID and COUNT + AMOUNT
    //
    // IMPORTANT: never remove every row sharing the UTR.
    const excludedRows = new Set();
    const rowIndex = new Map();
    originalData.forEach((row, index) => rowIndex.set(row, index));

    const utrGroups = new Map();
    originalData.forEach(row => {
        const utr = getUTR(row);
        if (!utr) return;
        if (!utrGroups.has(utr)) utrGroups.set(utr, []);
        utrGroups.get(utr).push(row);
    });

    utrGroups.forEach(group => {
        const debitRows = group.filter(row => getDebit(row) > 0);
        const creditRows = group.filter(row => getCredit(row) > 0);
        const reversalRows = group.filter(row => isREVD(row) || isReversal(row));

        // Reversal handling is sequence-aware:
        //   DPB-UTR
        //   REVD-DPB-UTR (or another reversal row with the same UTR)
        //   DPB-UTR
        //
        // The original debit and the reversal row are excluded.
        // Only the later normal DPB/ESD/etc. entry remains valid.
        //
        // If there is only a REVD row followed by the valid entry, the
        // valid entry is kept. Never exclude every row sharing the UTR.
        const explicitReversalRows = reversalRows.filter(row => isReversal(row));

        if (explicitReversalRows.length) {
            explicitReversalRows.forEach(row => excludedRows.add(row));

            // Exclude a debit only when it occurred BEFORE the reversal.
            // If the statement contains only REVD + the valid DPB/ESD entry,
            // the normal entry must NOT be excluded.
            const reversalIndex = Math.min(
                ...explicitReversalRows.map(row => rowIndex.get(row))
            );

            const debitBeforeReversal = debitRows
                .filter(row =>
                    !isReversal(row) &&
                    rowIndex.get(row) < reversalIndex
                )
                .sort((a, b) => rowIndex.get(a) - rowIndex.get(b))[0];

            if (debitBeforeReversal) {
                excludedRows.add(debitBeforeReversal);
            }

            // Reversal rows themselves stay out of main totals.
            creditRows.forEach(row => {
                if (isReversal(row)) excludedRows.add(row);
            });

            return;
        }

        // No explicit REVD label: if the same UTR has both debit and credit,
        // treat the credit as the reversal and only exclude the first debit.
        if (debitRows.length && creditRows.length) {
            excludedRows.add(debitRows[0]);
            creditRows.forEach(row => excludedRows.add(row));
        }
    });

    rows.forEach(row => {
        // Bonus is completely separate from main totals.
        if (isBonus(row)) {
            result.bonus.push(row);
            return;
        }

        // ₹1 is completely separate from main totals.
        if (isOneRupee(row)) {
            result.oneRupee.push(row);
            return;
        }

        const utr = getUTR(row);
        const group = utr ? utrGroups.get(utr) || [] : [];
        const hasCreditDebitPair = group.some(r => getCredit(r) > 0) && group.some(r => getDebit(r) > 0);
        const explicitReversal = isReversal(row);

        // Explicit REVD/REV rows always belong to Reversal.
        if (explicitReversal) {
            result.reversal.push(row);
            if (isREVD(row)) result.revd.push(row);
            return;
        }

        // Missing-REVD case: a credit row sharing a UTR with a debit is
        // the reversal credit. Keep it out of main totals and show it in
        // the Reversal section.
        if (hasCreditDebitPair && getCredit(row) > 0) {
            result.reversal.push(row);
            return;
        }

        // First debit of a UTR that has a credit/reversal is excluded.
        if (excludedRows.has(row)) {
            return;
        }

        result.normal.push(row);
    });

    return result;
}


// =============================================
// COPY SUMMARY VALUE
// =============================================

function copySummaryValue(id, mode) {
    const el = document.getElementById(id);
    if (!el) return;

    let value = el.textContent.trim();

    if (mode === "count") {
        // Copy only the number, e.g. "1,234 entries" -> "1234".
        const match = value.replace(/,/g, "").match(/-?\d+(?:\.\d+)?/);
        value = match ? match[0] : "0";
    } else {
        // Copy only the numeric amount, without ₹/$/€ and without commas.
        value = value
            .replace(/[₹$€£]/g, "")
            .replace(/,/g, "")
            .trim();
        const match = value.match(/-?\d+(?:\.\d+)?/);
        value = match ? match[0] : "0";
    }

    navigator.clipboard.writeText(value).then(() => {
        const buttons = document.querySelectorAll(`[data-copy-id="${id}"]`);
        buttons.forEach(btn => {
            const old = btn.textContent;
            btn.textContent = "✓";
            setTimeout(() => btn.textContent = old, 900);
        });
    }).catch(() => {
        const input = document.createElement("textarea");
        input.value = value;
        document.body.appendChild(input);
        input.select();
        document.execCommand("copy");
        input.remove();
    });
}


// =============================================
// FILTER INITIALIZATION
// =============================================

function initializeFilters() {

    const statusSelect =
        document.getElementById("statusFilter");

    const typeSelect =
        document.getElementById("typeFilter");


    if (!statusSelect || !typeSelect)
        return;


    statusSelect.innerHTML =
        `<option value="">All</option>`;


    typeSelect.innerHTML =
        `<option value="">All</option>`;


    const statuses =
        [
            ...new Set(
                originalData.map(
                    row => getStatus(row)
                )
            )
        ];


    const types =
        [
            ...new Set(
                originalData.map(
                    row => getType(row)
                )
            )
        ];


    statuses.forEach(status => {

        statusSelect.innerHTML +=
            `
            <option value="${escapeHTML(status)}">
                ${escapeHTML(status)}
            </option>
            `;

    });


    types.forEach(type => {

        typeSelect.innerHTML +=
            `
            <option value="${escapeHTML(type)}">
                ${escapeHTML(type)}
            </option>
            `;

    });


    const dates =
        originalData
            .map(row =>
                parseDate(
                    getRowDate(row)
                )
            )
            .filter(Boolean);


    if (dates.length) {

        dates.sort(
            (a, b) => a - b
        );


        const fromDate =
            document.getElementById("fromDate");

        const toDate =
            document.getElementById("toDate");


        if (fromDate) {

            fromDate.value =
                formatDateInput(dates[0]);

        }


        if (toDate) {

            toDate.value =
                formatDateInput(
                    dates[dates.length - 1]
                );

        }

    }
}


// =============================================
// FILTER EVENTS
// =============================================

const statusFilter =
    document.getElementById("statusFilter");

if (statusFilter) {

    statusFilter.addEventListener(
        "change",
        applyFilters
    );

}


const typeFilter =
    document.getElementById("typeFilter");

if (typeFilter) {

    typeFilter.addEventListener(
        "change",
        applyFilters
    );

}


const searchFilter =
    document.getElementById("searchFilter");

if (searchFilter) {

    searchFilter.addEventListener(
        "input",
        applyFilters
    );

}


const fromDate =
    document.getElementById("fromDate");

if (fromDate) {

    fromDate.addEventListener(
        "change",
        applyFilters
    );

}


const toDate =
    document.getElementById("toDate");

if (toDate) {

    toDate.addEventListener(
        "change",
        applyFilters
    );

}


// =============================================
// APPLY FILTERS
// =============================================

function applyFilters() {

    const status =
        document.getElementById("statusFilter")?.value || "";


    const type =
        document.getElementById("typeFilter")?.value || "";


    const search =
        (
            document.getElementById("searchFilter")?.value || ""
        )
            .toLowerCase()
            .trim();


    const from =
        document.getElementById("fromDate")?.value || "";


    const to =
        document.getElementById("toDate")?.value || "";


    filteredData =
        originalData.filter(row => {

            const rowDate =
                parseDate(
                    getRowDate(row)
                );


            const rowDateString =
                rowDate
                    ? formatDateInput(rowDate)
                    : "";


            if (
                from &&
                (
                    !rowDateString ||
                    rowDateString < from
                )
            ) {
                return false;
            }


            if (
                to &&
                (
                    !rowDateString ||
                    rowDateString > to
                )
            ) {
                return false;
            }


            if (
                status &&
                getStatus(row) !== status
            ) {
                return false;
            }


            if (
                type &&
                getType(row) !== type
            ) {
                return false;
            }


            if (search) {

                const searchable =
                    Object.values(row)
                        .join(" ")
                        .toLowerCase();


                if (
                    !searchable.includes(search)
                ) {
                    return false;
                }

            }


            return true;

        });


    renderDashboard();
}


// =============================================
// RESET FILTERS
// =============================================

const resetFilters =
    document.getElementById("resetFilters");

if (resetFilters) {

    resetFilters.addEventListener(
        "click",
        () => {

            if (statusFilter)
                statusFilter.value = "";


            if (typeFilter)
                typeFilter.value = "";


            if (searchFilter)
                searchFilter.value = "";


            initializeFilters();


            filteredData =
                [...originalData];


            renderDashboard();

        }
    );

}


// =============================================
// DASHBOARD
// =============================================

function renderDashboard() {

    if (!originalData.length) {
        clearDashboard();
        return;
    }


    updateKPIs();


    renderFFPaySummary();

    renderStatusChart();

    renderTypeChart();

    renderCreditDebitChart();

    renderHourChart();

    renderCreditTable();

    renderDebitTable();

    renderProblemTable();

    renderCategorySection();

    renderWithdrawalSection();

    renderBonusSection();

    renderReversalTable();

    renderOneRupeeTable();

    renderMainTable();
}


// =============================================
// CLEAR DASHBOARD
// =============================================

function clearDashboard() {

    setText("totalCredit", "0.00");
    setText("totalDebit", "0.00");
    setText("netMovement", "0.00");
    setText("transactionCount", "0");
    setText("reversalCount", "0");
    setText("oneRupeeCount", "0");


    setText(
        "mainCategoryCount",
        "0 entries"
    );

    setText(
        "withdrawalCount",
        "0 entries"
    );

    setText("holdCount", "0");
    setText("holdAmount", "₹0.00");
    setText("successfulCount", "0");
    setText("successfulAmount", "₹0.00");

    setText(
        "bonusCount",
        "0 entries"
    );

    setText(
        "reversalCountText",
        "0 entries"
    );

    setText(
        "oneRupeeCountText",
        "0 entries"
    );

    setText(
        "rowCount",
        "0 rows"
    );

    [
        "categoryTable",
        "bonusTable",
        "reversalTable",
        "oneRupeeTable",
        "creditTable",
        "debitTable",
        "problemTable",
        "mainTable"
    ].forEach(id => {

        const element =
            document.getElementById(id);

        if (element) {
            element.innerHTML = "";
        }

    });


    destroyChart(statusChart);
    destroyChart(typeChart);
    destroyChart(creditDebitChart);
    destroyChart(hourChart);


    statusChart = null;
    typeChart = null;
    creditDebitChart = null;
    hourChart = null;
}


// =============================================
// KPI
// =============================================

function updateKPIs() {

    const classified = classifyRows(filteredData);
    const normal = classified.normal;

    // Total Credit must contain only valid ESD / DPB / GP / DTD / UPD
    // category credits. Reversal credits, ₹1 and other rows are excluded.
    const configuredKeys = new Set(categoryKeys.map(item => String(item.key).toUpperCase()));
    const validCategoryRows = normal.filter(row => configuredKeys.has(String(getCategory(row)).toUpperCase()));

    const totalCredit = validCategoryRows.reduce(
        (sum, row) => sum + getAmount(row),
        0
    );

    // Total Debit includes normal bank withdrawals, Crypto USDT, and every
    // user-configured G-column withdrawal category.
    const configuredDebit = Object.values(googleConfiguredWithdrawalTotals)
        .reduce((sum, item) => sum + (Number(item.amount) || 0), 0);
    const totalDebit = (Number(googleTotalAmountValue) || 0)
        + (Number(googleCryptoUsdtAmountValue) || 0)
        + configuredDebit;

    const netMovement = totalCredit - totalDebit;

    setText("totalCredit", money(totalCredit));
    setText("totalDebit", money(totalDebit));
    setText("netMovement", money(netMovement));
    setText("transactionCount", validCategoryRows.length.toLocaleString());
    setText("reversalCount", classified.reversal.length.toLocaleString());
    setText("oneRupeeCount", classified.oneRupee.length.toLocaleString());
}



// =============================================
// NPL DAILY SUMMARY
// =============================================

function nplFormatAmount(value) {
    const amount = Number(value) || 0;
    if (amount <= 0) return "-";
    return amount.toLocaleString("en-IN", {
        minimumFractionDigits: 0,
        maximumFractionDigits: 2
    });
}

function setNplValue(id, value) {
    const el = document.getElementById(id);
    if (el) el.textContent = value;
}

// =============================================
// GOLD PAYOUT - GPW- SUCCESSFUL ONLY
// =============================================

function updateGoldPayoutSummary() {

    const rows = originalData.filter(row => {

        const remark = getRemark(row).toUpperCase();
        const type = getEntryType(row).toUpperCase();

        const text = `${type} ${remark}`;

        return (
            getStatus(row) === "Successful" &&
            /\bGPW-/.test(text)
        );
    });

    goldPayoutCountValue = rows.length;

    goldPayoutAmountValue = rows.reduce(
        (sum, row) => sum + getAmount(row),
        0
    );
}

function renderNplSummary() {

    updateGoldPayoutSummary();

    const date = new Date();
    const day = date.getDate();
    const month = date.toLocaleString("en-US", { month: "short" }).toUpperCase();
    const year = date.getFullYear();

    setNplValue("nplSummaryTitle", `WOLF777 NPL – ${day} ${month} ${year}`);

    const classified = classifyRows(filteredData);
    const normal = classified.normal;

    const categoryRows = {
        DPB: normal.filter(row => getCategory(row) === "DPB"),
        ESD: normal.filter(row => getCategory(row) === "ESD"),
        DTD: normal.filter(row => getCategory(row) === "DTD"),
        GP: normal.filter(row => getCategory(row) === "GP"),
        UPD: normal.filter(row => getCategory(row) === "UPD")
    };

    const stats = {};
    Object.keys(categoryRows).forEach(category => {
        const rows = categoryRows[category];
        stats[category] = {
            amount: rows.reduce((sum, row) => sum + getAmount(row), 0),
            count: rows.length
        };
    });

    setNplValue("nplDpbAmount", nplFormatAmount(stats.DPB.amount));
    setNplValue("nplDpbCount", stats.DPB.count.toLocaleString());
    setNplValue("nplEsdAmount", nplFormatAmount(stats.ESD.amount));
    setNplValue("nplEsdCount", stats.ESD.count.toLocaleString());
    setNplValue("nplDtdAmount", nplFormatAmount(stats.DTD.amount));
    setNplValue("nplDtdCount", stats.DTD.count.toLocaleString());
    setNplValue("nplGpAmount", nplFormatAmount(stats.GP.amount));
    setNplValue("nplGpCount", stats.GP.count.toLocaleString());
    setNplValue("nplUpdAmount", nplFormatAmount(stats.UPD.amount));
    setNplValue("nplUpdCount", stats.UPD.count.toLocaleString());

    const depositTotalAmount = Object.values(stats).reduce((sum, item) => sum + item.amount, 0);
    const depositTotalCount = Object.values(stats).reduce((sum, item) => sum + item.count, 0);

    setNplValue("nplDepositTotalAmount", nplFormatAmount(depositTotalAmount));
    setNplValue("nplDepositTotalCount", depositTotalCount.toLocaleString());

    // Withdrawal Bank is the live Google Sheet total/count.
    const googleAmount = Number(googleTotalAmountValue) || 0;
    const googleCountEl = document.getElementById("googleTransactionCount");
    const googleCount = googleCountEl
        ? (Number(String(googleCountEl.textContent).replace(/,/g, "")) || 0)
        : 0;

    setNplValue("nplGoogleWithdrawalAmount", nplFormatAmount(googleAmount));
    setNplValue("nplGoogleWithdrawalCount", googleCount.toLocaleString());

    // Crypto USDT is read from Google Sheet column G and is shown
    // separately here. It is already excluded from the Bank/Total
    // Google withdrawal figures above.
    setNplValue(
        "nplWithdrawalCryptoAmount",
        nplFormatAmount(googleCryptoUsdtAmountValue)
    );
    setNplValue(
        "nplWithdrawalCryptoCount",
        Number(googleCryptoUsdtCountValue || 0).toLocaleString()
    );

    // Other withdrawal rows remain unchanged.
    [
        ["nplWithdrawalEswaAmount", "nplWithdrawalEswaCount"],
        ["nplWithdrawalDashAmount", "nplWithdrawalDashCount"],
        ["nplWithdrawalDash2Amount", "nplWithdrawalDash2Count"]
    ].forEach(([amountId, countId]) => {
        setNplValue(amountId, "-");
        setNplValue(countId, "0");
    });

    // TOTAL WITHDRAWAL = SUM OF ALL WITHDRAWAL ROWS IN THIS FIGURE.
    // Crypto USDT is shown separately above, but it MUST also be included
    // in the final total amount and total count.
    const cryptoAmount = Number(googleCryptoUsdtAmountValue) || 0;
    const cryptoCount = Number(googleCryptoUsdtCountValue) || 0;

    // IMPORTANT: TOTAL WITHDRAWAL must be the sum of every withdrawal
    // figure shown above, including the separate Crypto USDT figure.
    // Bank = normal Google Sheet amount/count
    // Crypto = Google Sheet G-column "CRYPTO USDT" amount/count

        // GOLD PAYOUT - UPDATE THE CORRECT HTML IDs
    setNplValue(
        "nplWithdrawalGoldPayoutAmount",
        nplFormatAmount(goldPayoutAmountValue)
    );

    setNplValue(
        "nplWithdrawalGoldPayoutCount",
        Number(goldPayoutCountValue || 0).toLocaleString()
    );

    const withdrawalRows = [
    { amount: googleAmount, count: googleCount },
    { amount: cryptoAmount, count: cryptoCount },
    {
        amount: goldPayoutAmountValue,
        count: goldPayoutCountValue
    }
];

    const withdrawalTotalAmount = withdrawalRows.reduce(
        (sum, item) => sum + (Number(item.amount) || 0),
        0
    );

    const withdrawalTotalCount = withdrawalRows.reduce(
        (sum, item) => sum + (Number(item.count) || 0),
        0
    );

    const totalWithdrawalAmountEl = document.getElementById("nplWithdrawalTotalAmount");
    const totalWithdrawalCountEl = document.getElementById("nplWithdrawalTotalCount");

    if (totalWithdrawalAmountEl) {
        totalWithdrawalAmountEl.textContent = nplFormatAmount(withdrawalTotalAmount);
    }
    if (totalWithdrawalCountEl) {
        totalWithdrawalCountEl.textContent = withdrawalTotalCount.toLocaleString();
    }
}

async function copyNplSummaryAsImage() {
    const section = document.getElementById("nplSummarySection");
    const button = document.getElementById("copyNplSummary");
    if (!section || typeof html2canvas === "undefined") return;

    try {
        if (button) {
            button.disabled = true;
            button.textContent = "⏳ Copying...";
        }

        const canvas = await html2canvas(section, {
            backgroundColor: "#ffffff",
            scale: 2,
            useCORS: true,
            ignoreElements: element => element.id === "copyNplSummary"
        });

        const blob = await new Promise(resolve => canvas.toBlob(resolve, "image/png"));
        if (!blob) throw new Error("Image creation failed");

        if (navigator.clipboard && window.ClipboardItem) {
            await navigator.clipboard.write([
                new ClipboardItem({ "image/png": blob })
            ]);
        } else {
            throw new Error("Image clipboard is not supported in this browser.");
        }

        if (button) button.textContent = "✓ Copied Image";
        setTimeout(() => {
            if (button) button.textContent = "📋 Copy Image";
        }, 1800);
    } catch (error) {
        console.error("NPL image copy failed:", error);
        if (button) button.textContent = "❌ Copy Failed";
        setTimeout(() => {
            if (button) button.textContent = "📋 Copy Image";
        }, 1800);
    } finally {
        if (button) button.disabled = false;
    }
}

// =============================================
// CATEGORY SECTION
// =============================================

function renderCategorySection() {
    const normal = classifyRows(filteredData).normal;
    const categories = {};
    categoryKeys.forEach(item => categories[item.key] = []);
    normal.forEach(row => {
        const category = getCategory(row);
        if (categories[category]) categories[category].push(row);
    });
    renderDynamicCategoryCards(categories);
    const allCategoryRows = Object.values(categories).flat();
    setText("mainCategoryCount", `${allCategoryRows.length.toLocaleString()} entries`);
    const table = document.getElementById("categoryTable");
    if (!table) return;
    table.innerHTML = allCategoryRows.length ? allCategoryRows.map(categoryRowHTML).join("") : emptyRow(6);
}

// =============================================
// CATEGORY ROW
// =============================================

function categoryRowHTML(row) {

    return `
        <tr>

            <td>
                ${escapeHTML(
                    formatDate(
                        getRowDate(row)
                    )
                )}
            </td>

            <td>
                ${escapeHTML(
                    getCategory(row)
                )}
            </td>

            <td class="credit">
                ₹${money(
                    getAmount(row)
                )}
            </td>

            <td>
                ${escapeHTML(
                    getRemark(row)
                )}
            </td>

            <td>
                ${escapeHTML(
                    getUser(row)
                )}
            </td>

            <td>
                ${escapeHTML(
                    getUTR(row)
                )}
            </td>

        </tr>
    `;
}


// =============================================
// WITHDRAWAL SECTION
// =============================================

function renderWithdrawalSection() {

    // Withdrawal cards intentionally use the raw filtered rows.
    // Hold and Successful are separate status buckets and do not enter
    // ESD/DPB/UPD/DTD/GP totals.
    const holdRows = filteredData.filter(row => getStatus(row) === "Hold");
    const successfulRows = filteredData.filter(row => getStatus(row) === "Successful");

    const holdAmount = holdRows.reduce(
        (sum, row) => sum + getAmount(row),
        0
    );

    const successfulAmount = successfulRows.reduce(
        (sum, row) => sum + getAmount(row),
        0
    );

    setText("holdCount", holdRows.length.toLocaleString());
    setText("holdAmount", "₹" + money(holdAmount));
    setText("successfulCount", successfulRows.length.toLocaleString());
    setText("successfulAmount", "₹" + money(successfulAmount));
    setText(
        "withdrawalCount",
        `${(holdRows.length + successfulRows.length).toLocaleString()} entries`
    );
}


// =============================================
// BONUS SECTION
// =============================================

function renderBonusSection() {

    const rows =
        classifyRows(filteredData).bonus;


    const bonusTypes = {

        "REFER - BONUS": [],
        "WELCOME BONUS": [],
        "BONUS:-": [],
        "WEEKLY CASHBACK BONUS": [],
        "REVB - REVERSE BONUS": []

    };


    rows.forEach(row => {

        const type =
            getBonusType(row);


        if (bonusTypes[type]) {

            bonusTypes[type].push(row);

        }

    });


    // ---------------------------------------------
    // FIRST BONUS DESIGN IDs
    // ---------------------------------------------

    updateBonusBox(
        bonusTypes["REFER - BONUS"],
        "referBonusCount",
        "referBonusAmount"
    );


    updateBonusBox(
        bonusTypes["WELCOME BONUS"],
        "welcomeBonusCount",
        "welcomeBonusAmount"
    );


    updateBonusBox(
        bonusTypes["BONUS:-"],
        "normalBonusCount",
        "normalBonusAmount"
    );


    updateBonusBox(
        bonusTypes["WEEKLY CASHBACK BONUS"],
        "weeklyCashbackBonusCount",
        "weeklyCashbackBonusAmount"
    );


    // ---------------------------------------------
    // TOTAL
    // ---------------------------------------------

    const totalBonusAmount =
        rows.reduce(
            (sum, row) =>
                sum + getAmount(row),
            0
        );


    setText(
        "bonusCount",
        `${rows.length.toLocaleString()} entries`
    );


    setText(
        "bonusTotalAmount",
        "₹" + money(totalBonusAmount)
    );


    // ---------------------------------------------
    // BONUS TABLE
    // ---------------------------------------------

    const table =
        document.getElementById("bonusTable");


    if (!table) return;


    table.innerHTML =
        rows.length
            ? rows
                .map(row => `

                    <tr>

                        <td>
                            ${escapeHTML(
                                formatDate(
                                    getRowDate(row)
                                )
                            )}
                        </td>

                        <td>
                            ${escapeHTML(
                                getBonusType(row)
                            )}
                        </td>

                        <td class="credit">
                            ₹${money(
                                getAmount(row)
                            )}
                        </td>

                        <td>
                            ${escapeHTML(
                                getRemark(row)
                            )}
                        </td>

                        <td>
                            ${escapeHTML(
                                getUser(row)
                            )}
                        </td>

                        <td>
                            ${escapeHTML(
                                getUTR(row)
                            )}
                        </td>

                    </tr>

                `)
                .join("")
            : emptyRow(6);
}


// =============================================
// BONUS BOX UPDATE
// =============================================

function updateBonusBox(
    rows,
    countId,
    amountId
) {

    const count =
        rows.length;


    const amount =
        rows.reduce(
            (sum, row) =>
                sum + getAmount(row),
            0
        );


    setText(
        countId,
        count.toLocaleString()
    );


    setText(
        amountId,
        "₹" + money(amount)
    );
}


// =============================================
// REVERSAL TABLE
// =============================================

function renderReversalTable() {

    const rows =
        classifyRows(filteredData).reversal;


    setText(
        "reversalCountText",
        `${rows.length.toLocaleString()} entries`
    );

    const totalReversalAmount = rows.reduce(
        (sum, row) => sum + getAmount(row),
        0
    );

    setText(
        "reversalTotalAmount",
        "₹" + money(totalReversalAmount)
    );


    const table =
        document.getElementById("reversalTable");


    if (!table) return;


    table.innerHTML =
        rows.length
            ? rows.map(row => `

                <tr>

                    <td>
                        ${escapeHTML(
                            formatDate(
                                getRowDate(row)
                            )
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getEntryType(row)
                        )}
                    </td>

                    <td class="debit">
                        ₹${money(
                            getAmount(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getRemark(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getUser(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getUTR(row)
                        )}
                    </td>

                </tr>

            `).join("")
            : emptyRow(6);
}


// =============================================
// ₹1 TABLE
// =============================================

function renderOneRupeeTable() {

    const rows =
        classifyRows(filteredData).oneRupee;


    setText(
        "oneRupeeCountText",
        `${rows.length.toLocaleString()} entries`
    );

    const totalOneRupeeAmount = rows.reduce(
        (sum, row) => sum + getAmount(row),
        0
    );

    setText(
        "oneRupeeTotalAmount",
        "₹" + money(totalOneRupeeAmount)
    );


    const table =
        document.getElementById("oneRupeeTable");


    if (!table) return;


    table.innerHTML =
        rows.length
            ? rows.map(row => `

                <tr>

                    <td>
                        ${escapeHTML(
                            formatDate(
                                getRowDate(row)
                            )
                        )}
                    </td>

                    <td class="credit">
                        ₹${money(
                            getAmount(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getRemark(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getUser(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getUTR(row)
                        )}
                    </td>

                </tr>

            `).join("")
            : emptyRow(5);
}


// =============================================
// STATUS CHART
// =============================================

function renderStatusChart() {

    const canvas =
        document.getElementById("statusChart");


    if (!canvas) return;


    const counts = {};


    filteredData.forEach(row => {

        const status =
            getStatus(row);


        counts[status] =
            (counts[status] || 0) + 1;

    });


    destroyChart(statusChart);


    statusChart =
        new Chart(canvas, {

            type: "doughnut",

            data: {

                labels:
                    Object.keys(counts),

                datasets: [{

                    data:
                        Object.values(counts),

                    backgroundColor: [
                        "#22c55e",
                        "#f59e0b",
                        "#ef4444",
                        "#64748b"
                    ]

                }]

            },

            options: {

                responsive: true,

                maintainAspectRatio: false,

                plugins: {

                    legend: {
                        position: "bottom"
                    }

                }

            }

        });
}


// =============================================
// TYPE CHART
// =============================================

function renderTypeChart() {

    const canvas =
        document.getElementById("typeChart");


    if (!canvas) return;


    const counts = {};


    const normal =
        classifyRows(filteredData).normal;


    normal.forEach(row => {

        const type =
            getType(row);


        counts[type] =
            (counts[type] || 0) + 1;

    });


    destroyChart(typeChart);


    typeChart =
        new Chart(canvas, {

            type: "bar",

            data: {

                labels:
                    Object.keys(counts),

                datasets: [{

                    label:
                        "Valid Entries",

                    data:
                        Object.values(counts),

                    backgroundColor:
                        "#2563eb"

                }]

            },

            options: {

                responsive: true,

                maintainAspectRatio: false,

                scales: {

                    y: {
                        beginAtZero: true
                    }

                }

            }

        });
}


// =============================================
// CREDIT / DEBIT CHART
// =============================================

function renderCreditDebitChart() {

    const canvas =
        document.getElementById(
            "creditDebitChart"
        );


    if (!canvas) return;


    const normal =
        classifyRows(filteredData).normal;


    const credit =
        normal.reduce(
            (sum, row) =>
                sum + getCredit(row),
            0
        );


    const debit =
        normal.reduce(
            (sum, row) =>
                sum + getDebit(row),
            0
        );


    destroyChart(
        creditDebitChart
    );


    creditDebitChart =
        new Chart(canvas, {

            type: "bar",

            data: {

                labels: [
                    "Credit",
                    "Debit"
                ],

                datasets: [{

                    data: [
                        credit,
                        debit
                    ],

                    backgroundColor: [
                        "#16a34a",
                        "#dc2626"
                    ]

                }]

            },

            options: {

                responsive: true,

                maintainAspectRatio: false,

                plugins: {

                    legend: {
                        display: false
                    }

                },

                scales: {

                    y: {
                        beginAtZero: true
                    }

                }

            }

        });
}


// =============================================
// HOURLY CHART
// =============================================

function renderHourChart() {

    const canvas =
        document.getElementById("hourChart");


    if (!canvas) return;


    const hours =
        Array(24).fill(0);


    const normal =
        classifyRows(filteredData).normal;


    normal.forEach(row => {

        const date =
            parseDate(
                getRowDate(row)
            );


        if (date) {

            hours[
                date.getHours()
            ]++;

        }

    });


    destroyChart(hourChart);


    hourChart =
        new Chart(canvas, {

            type: "line",

            data: {

                labels:
                    hours.map(
                        (_, i) =>
                            `${String(i).padStart(2, "0")}:00`
                    ),

                datasets: [{

                    label:
                        "Valid Entries",

                    data:
                        hours,

                    borderColor:
                        "#7c3aed",

                    backgroundColor:
                        "rgba(124,58,237,.1)",

                    fill: true,

                    tension: 0.35

                }]

            },

            options: {

                responsive: true,

                maintainAspectRatio: false,

                scales: {

                    y: {
                        beginAtZero: true
                    }

                }

            }

        });
}


// =============================================
// CREDIT TABLE
// =============================================

function renderCreditTable() {

    const table =
        document.getElementById("creditTable");


    if (!table) return;


    const normal =
        classifyRows(filteredData).normal;


    const rows =
        [...normal]
            .filter(
                row =>
                    getCredit(row) > 0
            )
            .sort(
                (a, b) =>
                    getCredit(b) -
                    getCredit(a)
            )
            .slice(0, 10);


    table.innerHTML =
        rows.length
            ? rows.map(row => `

                <tr>

                    <td>
                        ${escapeHTML(
                            formatDate(
                                getRowDate(row)
                            )
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getSerial(row)
                        )}
                    </td>

                    <td class="credit">
                        ₹${money(
                            getCredit(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getRemark(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getUser(row)
                        )}
                    </td>

                </tr>

            `).join("")
            : emptyRow(5);
}


// =============================================
// DEBIT TABLE
// =============================================

function renderDebitTable() {

    const table =
        document.getElementById("debitTable");


    if (!table) return;


    const normal =
        classifyRows(filteredData).normal;


    const rows =
        [...normal]
            .filter(
                row =>
                    getDebit(row) > 0
            )
            .sort(
                (a, b) =>
                    getDebit(b) -
                    getDebit(a)
            )
            .slice(0, 10);


    table.innerHTML =
        rows.length
            ? rows.map(row => `

                <tr>

                    <td>
                        ${escapeHTML(
                            formatDate(
                                getRowDate(row)
                            )
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getSerial(row)
                        )}
                    </td>

                    <td class="debit">
                        ₹${money(
                            getDebit(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getRemark(row)
                        )}
                    </td>

                    <td>
                        ${escapeHTML(
                            getUser(row)
                        )}
                    </td>

                </tr>

            `).join("")
            : emptyRow(5);
}


// =============================================
// SERIAL NUMBER
// =============================================

function getSerial(row) {

    return String(
        getColumn(row, [
            "Sr No",
            "Serial No",
            "S No",
            "S.No",
            "Sr.No"
        ]) || ""
    );
}


// =============================================
// HOLD / REJECTED
// =============================================

function renderProblemTable() {

    const table =
        document.getElementById("problemTable");


    if (!table) return;


    const rows =
        filteredData.filter(row => {

            const status =
                getStatus(row);


            return (
                status === "Hold" ||
                status === "Rejected"
            );

        });


    table.innerHTML =
        rows.length
            ? rows.map(row => {

                const status =
                    getStatus(row);


                const cls =
                    status === "Rejected"
                        ? "status-rejected"
                        : "status-hold";


                return `
                    <tr>

                        <td>
                            ${escapeHTML(
                                formatDate(
                                    getRowDate(row)
                                )
                            )}
                        </td>

                        <td>
                            ${escapeHTML(
                                getSerial(row)
                            )}
                        </td>

                        <td>
                            ₹${money(
                                getAmount(row)
                            )}
                        </td>

                        <td>

                            <span
                                class="status ${cls}"
                            >
                                ${escapeHTML(status)}
                            </span>

                        </td>

                        <td>
                            ${escapeHTML(
                                getRemark(row)
                            )}
                        </td>

                        <td>
                            ${escapeHTML(
                                getUser(row)
                            )}
                        </td>

                    </tr>
                `;

            }).join("")
            : emptyRow(6);
}


// =============================================
// MAIN TABLE
// =============================================

function renderMainTable() {

    const table =
        document.getElementById("mainTable");


    const head =
        document.getElementById("mainHead");


    const count =
        document.getElementById("rowCount");


    if (!table || !head) return;


    const normal =
        classifyRows(filteredData).normal;


    if (!normal.length) {

        head.innerHTML = "";


        table.innerHTML =
            emptyRow(1);


        if (count) {

            count.textContent =
                "0 valid rows";

        }

        return;
    }


    const columns =
        Object.keys(normal[0]);


    head.innerHTML =
        `
        <tr>
            ${columns.map(
                col =>
                    `<th>
                        ${escapeHTML(col)}
                    </th>`
            ).join("")}
        </tr>
        `;


    table.innerHTML =
        normal.map(row => {

            return `
                <tr>

                    ${columns.map(
                        col =>
                            `<td>
                                ${escapeHTML(
                                    row[col]
                                )}
                            </td>`
                    ).join("")}

                </tr>
            `;

        }).join("");


    if (count) {

        count.textContent =
            `${normal.length.toLocaleString()} valid rows`;

    }
}


// =============================================
// EMPTY ROW
// =============================================

function emptyRow(colspan) {

    return `
        <tr>
            <td
                colspan="${colspan}"
                class="empty-message"
            >
                No entries found
            </td>
        </tr>
    `;
}


// =============================================
// CHART DESTROY
// =============================================

function destroyChart(chart) {

    if (chart) {
        chart.destroy();
    }
}


// =============================================
// TEXT
// =============================================

function setText(id, value) {

    const element =
        document.getElementById(id);


    if (element) {
        element.textContent = value;
    }
}


// =============================================
// MONEY
// =============================================

function money(value) {

    return Number(value || 0)
        .toLocaleString(
            "en-IN",
            {
                minimumFractionDigits: 2,
                maximumFractionDigits: 2
            }
        );
}


// =============================================
// HTML SECURITY
// =============================================

function escapeHTML(value) {

    return String(value ?? "")
        .replace(
            /[&<>"']/g,
            char => ({
                "&": "&amp;",
                "<": "&lt;",
                ">": "&gt;",
                '"': "&quot;",
                "'": "&#039;"
            })[char]
        );
}


// =============================================
// DOWNLOAD CSV
// =============================================

const downloadBtn =
    document.getElementById("downloadBtn");


if (downloadBtn) {

    downloadBtn.addEventListener(
        "click",
        downloadCSV
    );

}


function downloadCSV() {

    const normal =
        classifyRows(filteredData).normal;


    if (!normal.length) {

        alert(
            "No valid data to download."
        );

        return;
    }


    const worksheet =
        XLSX.utils.json_to_sheet(
            normal
        );


    const csv =
        XLSX.utils.sheet_to_csv(
            worksheet
        );


    const blob =
        new Blob(
            [csv],
            {
                type:
                    "text/csv;charset=utf-8;"
            }
        );


    const url =
        URL.createObjectURL(blob);


    const link =
        document.createElement("a");


    link.href = url;


    link.download =
        "valid_transactions.csv";


    document.body.appendChild(link);


    link.click();


    document.body.removeChild(link);


    URL.revokeObjectURL(url);
}

// =============================================
// GOOGLE SHEET - READ ONLY LIVE SUMMARY
// LAST SHEET / LAST TAB
// =============================================

const GOOGLE_SHEET_DEFAULT_ID =
    "1Geld8Q9HfLs5KQ1I6drTYLkpGgEGb3m1xQ_1iKa5yaI";

let googleSheetId =
    localStorage.getItem("googleSheetId") ||
    GOOGLE_SHEET_DEFAULT_ID;

const GOOGLE_SHEET_DEFAULT_GID =
    "652254393";

let googleSheetGid =
    localStorage.getItem("googleSheetGid") ||
    GOOGLE_SHEET_DEFAULT_GID;

const GOOGLE_SHEET_REFRESH_MS = 10000;

let googleSheetRefreshTimer = null;

// =============================================
// GOOGLE SHEET TOTAL AMOUNT
// =============================================

let googleTotalAmountValue = 0;
let googleCryptoUsdtAmountValue = 0;
let googleCryptoUsdtCountValue = 0;

// GOLD PAYOUT - GPW-
let goldPayoutAmountValue = 0;
let goldPayoutCountValue = 0;

// Configurable Google Sheet G-column withdrawal categories.
// Users can change these labels from View Google Sheet Settings.
const GOOGLE_WITHDRAWAL_DEFAULTS = ["GPW-GOLD PAYOUT", "FFPAY - PAYOUT"];
let googleWithdrawalCategories = (() => {
    try {
        const saved = JSON.parse(localStorage.getItem("googleWithdrawalCategories") || "null");
        return Array.isArray(saved) && saved.length
            ? saved.map(value => String(value).trim()).filter(Boolean)
            : [...GOOGLE_WITHDRAWAL_DEFAULTS];
    } catch (_) {
        return [...GOOGLE_WITHDRAWAL_DEFAULTS];
    }
})();
let googleConfiguredWithdrawalTotals = {};


// =============================================
// BASIC HELPERS
// =============================================

function googleIsBlank(value) {

    return (
        value === null ||
        value === undefined ||
        String(value).trim() === ""
    );

}


function googleAmount(value) {

    if (
        value === null ||
        value === undefined
    ) {
        return 0;
    }

    if (typeof value === "number") {

        return Number.isFinite(value)
            ? value
            : 0;

    }

    let text =
        String(value)
            .trim();

    if (!text) {
        return 0;
    }

    /*
        Handle formats like:

        ₹1,250.50
        1,250.50
        Rs. 1250.50
        INR 1250.50
        (1,250.50)
    */

    const negative =
        /^\(.*\)$/.test(text);

    text =
        text
            .replace(/[₹$€£]/g, "")
            .replace(/Rs\.?/gi, "")
            .replace(/INR/gi, "")
            .replace(/,/g, "")
            .trim();

    text =
        text.replace(
            /[^0-9.\-]/g,
            ""
        );

    if (!text) {
        return 0;
    }

    let amount =
        Number(text);

    if (!Number.isFinite(amount)) {
        return 0;
    }

    if (negative) {
        amount =
            -Math.abs(amount);
    }

    return amount;
}



function setGoogleSheetStatus(text) {

    setText(
        "googleSheetStatus",
        text
    );

}


// =============================================
// JSONP GVIZ REQUEST
// =============================================

function googleGVizRequest(
    url,
    timeoutMs = 15000
) {

    return new Promise(
        (resolve, reject) => {

            const callbackName =
                "__googleGViz_" +
                Date.now() +
                "_" +
                Math.random()
                    .toString(36)
                    .slice(2);


            const script =
                document.createElement("script");


            let completed = false;


            const timer =
                setTimeout(
                    () => finish(
                        new Error(
                            "Google Sheet request timed out."
                        )
                    ),
                    timeoutMs
                );


            function cleanup() {

                clearTimeout(timer);

                try {
                    delete window[callbackName];
                } catch (_) {
                    window[callbackName] = undefined;
                }

                script.remove();

            }


            function finish(
                error,
                data
            ) {

                if (completed) return;

                completed = true;

                cleanup();

                if (error) {
                    reject(error);
                } else {
                    resolve(data);
                }

            }


            window[callbackName] =
                function(data) {

                    finish(
                        null,
                        data
                    );

                };


            script.onerror =
                function() {

                    finish(
                        new Error(
                            "Google Sheet request failed."
                        )
                    );

                };


            script.src =
                url +
                (url.includes("?") ? "&" : "?") +
                "tqx=" +
                encodeURIComponent(
                    `responseHandler:${callbackName}`
                ) +
                "&cachebust=" +
                Date.now();


            document.head.appendChild(script);

        }
    );

}


// =============================================
// READ A GOOGLE SHEET TAB
// =============================================

// =============================================
// READ GOOGLE SHEET TAB
// B = UNIQUE USERS
// E = AMOUNT
// C = COMPLETELY IGNORED
// =============================================

async function readGoogleSheetTab(gid) {

    /*
        B = User
        E = Amount

        C and D are ignored.

        CSV gives us the real row structure,
        including blank E cells.
    */

    const url =
    "https://docs.google.com/spreadsheets/d/" +
    googleSheetId +
    "/export" +
    "?format=csv" +
    "&gid=" +
    encodeURIComponent(gid) +
    "&cachebust=" +
    Date.now();


    const response =
        await fetch(url);

    if (!response.ok) {

        throw new Error(
            "Google Sheet CSV request failed: " +
            response.status
        );

    }

    const csvText =
        await response.text();

    if (!csvText.trim()) {

        throw new Error(
            "Google Sheet returned empty data."
        );

    }

    /*
        SheetJS is already available in your project
        because you use XLSX for Excel files.

        Parse CSV while preserving empty cells.
    */

    const workbook =
        XLSX.read(
            csvText,
            {
                type: "string",
                raw: true,
                cellDates: false
            }
        );

    const sheet =
        workbook.Sheets[
            workbook.SheetNames[0]
        ];

    const data =
        XLSX.utils.sheet_to_json(
            sheet,
            {
                header: 1,
                defval: "",
                raw: true,
                blankrows: true
            }
        );

    /*
        Convert:

        A = index 0
        B = index 1
        E = index 4
    */

    return data.slice(1).map(row => {

        return {
    date: row[0] ?? "",
    user: row[1] ?? "",
    countValue: row[2] ?? "",
    amount: row[4] ?? "",
    columnG: row[6] ?? ""
};


    });

}



// =============================================
// GOOGLE SHEET CRYPTO USDT DETECTION
// =============================================

function isGoogleCryptoUsdt(row) {
    return String(row?.columnG ?? "")
        .trim()
        .toLowerCase()
        .includes("crypto usdt");
}

function getGoogleWithdrawalCategory(row) {
    const value = String(row?.columnG ?? "").trim().toLowerCase();
    if (!value) return null;
    return googleWithdrawalCategories.find(label =>
        value.includes(String(label).trim().toLowerCase())
    ) || null;
}

function renderGoogleWithdrawalCategoryCards() {
    const grid = document.querySelector(".withdrawal-card-grid");
    if (!grid) return;
    grid.querySelectorAll("[data-configured-withdrawal]").forEach(card => card.remove());

    googleWithdrawalCategories.forEach((label, index) => {
        const key = label.toLowerCase();
        const totals = googleConfiguredWithdrawalTotals[key] || { amount: 0, count: 0 };
        const safeId = `configuredWithdrawal${index}`;
        const card = document.createElement("article");
        card.className = "withdrawal-card configured-withdrawal-card";
        card.dataset.configuredWithdrawal = "true";
        card.innerHTML = `
            <span></span><small>Google Sheet G column</small>
            <strong id="${safeId}Amount">NPR 0.00</strong>
            <button type="button" class="copy-btn" data-copy-id="${safeId}Amount"
                onclick="copySummaryValue('${safeId}Amount','amount')" title="Copy amount">⧉</button>
            <div class="withdrawal-card-footer">
                <span>Count: <b id="${safeId}Count">0</b></span>
                <button type="button" class="copy-btn" data-copy-id="${safeId}Count"
                    onclick="copySummaryValue('${safeId}Count','count')" title="Copy count">⧉</button>
            </div>`;
        card.querySelector("span").textContent = label;
        grid.appendChild(card);
        setText(`${safeId}Amount`, "NPR " + money(totals.amount));
        setText(`${safeId}Count`, Number(totals.count || 0).toLocaleString());
    });
}

function initializeGoogleWithdrawalCategorySettings() {
    const input = document.getElementById("googleWithdrawalCategoryNames");
    const save = document.getElementById("saveGoogleWithdrawalCategories");
    if (!input || !save) return;
    input.value = googleWithdrawalCategories.join("\\n");
    save.addEventListener("click", () => {
        const names = [...new Set(input.value.split(/\\r?\\n/)
            .map(value => value.trim()).filter(Boolean))];
        if (!names.length) {
            alert("Please enter at least one G-column item name.");
            input.focus();
            return;
        }
        googleWithdrawalCategories = names;
        localStorage.setItem("googleWithdrawalCategories", JSON.stringify(names));
        refreshGoogleSheetSummary();
        alert("Google Sheet withdrawal items saved.");
    });
}


// =============================================
// UPDATE SUMMARY
// =============================================

// =============================================
// UPDATE GOOGLE SHEET SUMMARY
// =============================================

function updateGoogleSheetSummary(rows) {

    let transactionCount = 0;
    let totalAmount = 0;

    googleCryptoUsdtAmountValue = 0;
    googleCryptoUsdtCountValue = 0;
    googleConfiguredWithdrawalTotals = {};
    googleWithdrawalCategories.forEach(label => {
        googleConfiguredWithdrawalTotals[label.toLowerCase()] = { amount: 0, count: 0 };
    });

    const users = new Set();


    for (let i = 0; i < rows.length; i++) {

        const row = rows[i];

        const amountValue =
            row.amount;


        /*
            E column blank = STOP.

            First blank E kittiyal
            athinte thazhe onnum read cheyyilla.
        */

        if (googleIsBlank(amountValue)) {

            console.log(
                "Google Sheet stopped at row:",
                i + 1,
                "because E column is blank."
            );

            break;
        }


        const amount =
            googleAmount(amountValue);


        // G column contains "CRYPTO USDT" → keep it OUT of the
        // normal Google withdrawal total and show it separately
        // in the Crypto row of the NPL figure.
        const configuredCategory = getGoogleWithdrawalCategory(row);
        if (isGoogleCryptoUsdt(row)) {
            googleCryptoUsdtCountValue++;
            googleCryptoUsdtAmountValue += amount;
        } else if (configuredCategory) {
            const categoryTotals = googleConfiguredWithdrawalTotals[configuredCategory.toLowerCase()];
            categoryTotals.count++;
            categoryTotals.amount += amount;
        } else {
            if (!googleIsBlank(row.countValue)) {
                transactionCount++;
            }
            totalAmount += amount;
        }



        /*
            B column = Unique Users
        */

        if (!googleIsBlank(row.user)) {

            const user =
                String(row.user)
                    .trim()
                    .toLowerCase();

            if (user) {
                users.add(user);
            }

        }

    }


    setText(
        "googleUniqueUsers",
        users.size.toLocaleString()
    );


    setText(
        "googleTransactionCount",
        transactionCount.toLocaleString()
    );


    setText(
        "googleTotalAmount",
        money(totalAmount)
    );

    googleTotalAmountValue = totalAmount;

    // Dedicated withdrawal cards: Crypto is kept separate from non-Crypto entries.
    setText("withdrawalGoogleAmount", "NPR " + money(googleTotalAmountValue));
    setText("withdrawalGoogleCount", transactionCount.toLocaleString());
    setText("withdrawalCryptoAmount", "NPR " + money(googleCryptoUsdtAmountValue));
    setText("withdrawalCryptoCount", googleCryptoUsdtCountValue.toLocaleString());
    renderGoogleWithdrawalCategoryCards();
    updateKPIs();

    setText(
        "googleSheetRows",
        transactionCount.toLocaleString()
    );

}




// =============================================
// REFRESH
// =============================================

async function refreshGoogleSheetSummary() {

    const refreshButton =
        document.getElementById(
            "googleSheetRefresh"
        );


    if (refreshButton) {

        refreshButton.disabled = true;

        refreshButton.textContent =
            "⏳ Reading...";

    }


    setGoogleSheetStatus(
        "Reading • Read-only..."
    );


    try {

        /*
            IMPORTANT:

            Use the last sheet GID here.

            If your LAST TAB has GID 652254393,
            this will read that tab.
        */

        const gid =
    String(googleSheetGid || "").trim();

if (!gid) {
    throw new Error(
        "Google Sheet GID is missing."
    );
}



        setText(
            "googleSheetName",
            "Last Sheet"
        );


        setGoogleSheetStatus(
            "Connected • Read-only • Last Sheet"
        );


        const rows =
            await readGoogleSheetTab(
                gid
            );


        updateGoogleSheetSummary(
            rows
        );


        const now = new Date();

        const updateTime = now.toLocaleTimeString("en-GB", {
            hour: "2-digit",
            minute: "2-digit",
            second: "2-digit",
            hour12: false
        });

        setGoogleSheetStatus(
        `Connected • Read-only • Last Sheet • Updated ${updateTime}`
        );


    } catch (error) {

        console.error(
            "Google Sheet read error:",
            error
        );


        setGoogleSheetStatus(
            "Unable to read • Check Publish to web"
        );


        setText(
            "googleSheetName",
            "Connection unavailable"
        );


        setText(
            "googleSheetRows",
            "0"
        );


        setText(
            "googleUniqueUsers",
            "0"
        );


        setText(
            "googleTransactionCount",
            "0"
        );


        setText(
            "googleTotalAmount",
            "₹0.00"
        );

        googleTotalAmountValue = 0;
        googleCryptoUsdtAmountValue = 0;
        googleCryptoUsdtCountValue = 0;
    

    } finally {

        if (refreshButton) {

            refreshButton.disabled =
                false;

            refreshButton.textContent =
                "🔄 Refresh Sheet";

        }

    }

}

// =============================================
// GOOGLE SHEET LINK UPDATE
// =============================================

function initializeGoogleSheetLink() {

    const linkInput =
        document.getElementById("googleSheetLink");

    const linkSubmit =
        document.getElementById("googleSheetLinkSubmit");

    if (!linkInput || !linkSubmit) {
        return;
    }


    // -----------------------------------------
    // LOAD SAVED LINK
    // -----------------------------------------

    if (googleSheetId) {

        linkInput.value =
            "https://docs.google.com/spreadsheets/d/" +
            googleSheetId +
            "/edit";

    }


    // -----------------------------------------
    // UPDATE LINK
    // -----------------------------------------

    linkSubmit.addEventListener(
        "click",
        () => {

            const link =
                String(
                    linkInput.value || ""
                ).trim();


            if (!link) {

                alert(
                    "Please enter Google Sheet link."
                );

                return;

            }


            // ---------------------------------
            // EXTRACT SPREADSHEET ID
            // ---------------------------------

            const match =
                link.match(
                    /\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/
                );


            if (!match) {

                alert(
                    "Invalid Google Sheet link."
                );

                return;

            }


            const newSheetId =
                match[1];


            // ---------------------------------
            // UPDATE ID
            // ---------------------------------

            googleSheetId =
                newSheetId;


            // ---------------------------------
            // SAVE ID
            // ---------------------------------

            localStorage.setItem(
                "googleSheetId",
                googleSheetId
            );


            // ---------------------------------
            // REFRESH SHEET
            // ---------------------------------

            refreshGoogleSheetSummary();

        }
    );

}


// =============================================
// NPL SUMMARY COPY BUTTON
// =============================================

const copyNplSummaryButton = document.getElementById("copyNplSummary");
if (copyNplSummaryButton) {
    copyNplSummaryButton.addEventListener("click", copyNplSummaryAsImage);
}


// =============================================
// INITIALIZE
// =============================================

function initializeGoogleSheetSummary() {

    // Initialize Google Sheet Link and configurable G-column categories.
    initializeGoogleSheetLink();
    initializeGoogleWithdrawalCategorySettings();
    renderGoogleWithdrawalCategoryCards();

    const refreshButton =
        document.getElementById(
            "googleSheetRefresh"
        );


    const gidInput =
        document.getElementById(
            "googleSheetGid"
        );

    const gidSubmit =
        document.getElementById(
            "googleSheetGidSubmit"
        );


    // -----------------------------------------
    // REFRESH BUTTON
    // -----------------------------------------

    if (refreshButton) {

        refreshButton.addEventListener(
            "click",
            refreshGoogleSheetSummary
        );

    }


    // -----------------------------------------
    // LOAD SAVED GID
    // -----------------------------------------

    const savedGid =
        localStorage.getItem(
            "googleSheetGid"
        );

    if (savedGid) {

        googleSheetGid =
            savedGid;

    }


    if (gidInput) {

        gidInput.value =
            googleSheetGid;

    }


    // -----------------------------------------
    // GID SUBMIT
    // -----------------------------------------

    if (gidSubmit) {

        gidSubmit.addEventListener(
            "click",
            () => {

                const newGid =
                    String(
                        gidInput?.value || ""
                    ).trim();


                if (!newGid) {

                    alert(
                        "Please enter Google Sheet GID."
                    );

                    return;

                }


                // Numbers only
                if (!/^\d+$/.test(newGid)) {

                    alert(
                        "GID must contain numbers only."
                    );

                    return;

                }


                // Update GID
                googleSheetGid =
                    newGid;


                // Save for next time
                localStorage.setItem(
                    "googleSheetGid",
                    googleSheetGid
                );


                // Read new sheet/tab
                refreshGoogleSheetSummary();

            }
        );

    }


    // -----------------------------------------
    // FIRST LOAD
    // -----------------------------------------

    refreshGoogleSheetSummary();


    // -----------------------------------------
    // AUTO REFRESH
    // -----------------------------------------

    if (
        googleSheetRefreshTimer
    ) {

        clearInterval(
            googleSheetRefreshTimer
        );

    }


    googleSheetRefreshTimer =
        setInterval(
            refreshGoogleSheetSummary,
            GOOGLE_SHEET_REFRESH_MS
        );

}


// =============================================
// START
// =============================================

if (
    document.readyState === "loading"
) {

    document.addEventListener(
        "DOMContentLoaded",
        initializeGoogleSheetSummary
    );

} else {

    initializeGoogleSheetSummary();

}

document.addEventListener("DOMContentLoaded", () => {
    initializeCategorySettings();
    // Render all configured category cards immediately, even before Excel upload.
    try { renderCategorySection(); } catch (e) { console.warn("Initial category card render skipped:", e); }
});

// =============================================
// SHARED SETTINGS MODAL CONTROLLER
// =============================================


document.addEventListener("DOMContentLoaded", () => {
    const sheetToggle = document.getElementById("toggleSheetSettings");
    const sheetPanel = document.getElementById("googleSheetSettingsPanel");

    const keyToggle = document.getElementById("toggleCategorySettings");
    const keyPanel = document.getElementById("categorySettings");

    // Move dialogs outside sticky/scrolling sidebars so they cannot be clipped
    // or hidden behind the page backdrop.
    if (sheetPanel && sheetPanel.parentElement !== document.body) document.body.appendChild(sheetPanel);
    if (keyPanel && keyPanel.parentElement !== document.body) document.body.appendChild(keyPanel);

    const panels = [sheetPanel, keyPanel].filter(Boolean);

    function updateModalState() {
        const anyOpen = panels.some(panel => !panel.hidden);

        document.body.classList.toggle("modal-open", anyOpen);

        if (sheetToggle && sheetPanel) {
            sheetToggle.setAttribute(
                "aria-expanded",
                String(!sheetPanel.hidden)
            );

            sheetToggle.textContent = sheetPanel.hidden
                ? "⚙ View Google Sheet Settings"
                : "✖ Close Google Sheet Settings";
        }

        if (keyToggle && keyPanel) {
            keyToggle.setAttribute(
                "aria-expanded",
                String(!keyPanel.hidden)
            );
        }
    }

    function closeAllPanels() {
        panels.forEach(panel => {
            panel.hidden = true;
        });

        updateModalState();
    }

    function openPanel(target) {
        if (!target) {
            console.error("Settings panel not found.");
            return;
        }

        panels.forEach(panel => {
            panel.hidden = panel !== target;
        });

        updateModalState();

        const input = target.querySelector(
            "input:not([type='hidden']), select, textarea, button"
        );

        if (input) input.focus();
    }

    function togglePanel(panel) {
        if (!panel) return;

        if (panel.hidden) {
            openPanel(panel);
        } else {
            closeAllPanels();
        }
    }

    if (sheetToggle) {
        sheetToggle.addEventListener("click", event => {
            event.preventDefault();
            togglePanel(sheetPanel);
        });
    }

    if (keyToggle) {
        keyToggle.addEventListener("click", event => {
            event.preventDefault();
            togglePanel(keyPanel);
        });
    }

    document.querySelectorAll("[data-close-modal]").forEach(button => {
        button.addEventListener("click", event => {
            event.preventDefault();
            closeAllPanels();
        });
    });

    const saveSheetSettings = document.getElementById("saveGoogleSheetSettings");
    if (saveSheetSettings) {
        saveSheetSettings.addEventListener("click", () => {
            const linkInput = document.getElementById("googleSheetLink");
            const gidInput = document.getElementById("googleSheetGid");
            const link = String(linkInput?.value || "").trim();
            const gid = String(gidInput?.value || "").trim();
            const match = link.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);

            if (!match) {
                alert("Please enter a valid Google Sheet link.");
                linkInput?.focus();
                return;
            }
            if (!/^\d+$/.test(gid)) {
                alert("Sheet GID must contain numbers only.");
                gidInput?.focus();
                return;
            }

            googleSheetId = match[1];
            googleSheetGid = gid;
            localStorage.setItem("googleSheetId", googleSheetId);
            localStorage.setItem("googleSheetGid", googleSheetGid);
            if (linkInput) linkInput.value = link;
            if (gidInput) gidInput.value = gid;
            refreshGoogleSheetSummary();
            closeAllPanels();
        });
    }

    document.addEventListener("keydown", event => {
        if (event.key === "Escape") {
            closeAllPanels();
        }
    });

    // Ensure both popups start closed.
    closeAllPanels();
});
