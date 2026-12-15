/*
=========================================================
Braemar Analytics
IP Session History Analyser

app.js

Application Controller

Version 1.0
=========================================================
*/

"use strict";

// =====================================================
// Global Variables
// =====================================================

let selectedPDF = null;
let sessionData = [];

let occurrenceTable;
let sessionTable;


// =====================================================
// Initialise Application
// =====================================================

document.addEventListener("DOMContentLoaded", initialiseApp);


// =====================================================
// Main Initialiser
// =====================================================

function initialiseApp() {

    initialiseTables();

    initialiseDropZone();

    initialiseFilePicker();

    initialiseButtons();

    initialiseSidebar(); // <-- Added call

    console.log("Application Ready");

}

// =====================================================
// Sidebar Navigation & Handlers
// =====================================================

function initialiseSidebar() {

    const menuButtons = document.querySelectorAll(".sidebar .menu-btn");

    const targets = [
        "section-dashboard",  // Index 0: Dashboard
        "section-occurrence", // Index 1: Order of Occurrence
        "section-sessions",   // Index 2: Session Table
        null,                 // Index 3: Statistics (triggers Modal)
        null                  // Index 4: Export (triggers CSV Download)
    ];

    menuButtons.forEach((btn, index) => {

        btn.addEventListener("click", function () {

            // Handle Statistics Modal Trigger (Index 3)
            if (index === 3) {
                populateAndShowStatsModal();
                return;
            }

            // Handle Export Action (Index 4)
            if (index === 4) {
                exportDataToCSV();
                return;
            }

            // Update Active UI State
            menuButtons.forEach(b => b.classList.remove("active"));
            this.classList.add("active");

            // Scroll to Target Section
            const targetId = targets[index];
            if (targetId) {
                const element = document.getElementById(targetId);
                if (element) {
                    element.scrollIntoView({ behavior: "smooth", block: "start" });
                }
            }

        });

    });

}

// =====================================================
// Statistics Modal Handler
// =====================================================

function populateAndShowStatsModal() {

    if (!sessionData || sessionData.length === 0) {
        alert("Please load and parse a PDF before viewing detailed statistics.");
        return;
    }

    // Retrieve full statistics object from statistics.js
    const stats = buildStatistics();

    // 1. Format First Session (IP, Date, Time, UTC, Port)
    const first = stats.firstSession;
    if (first) {
        const portText = first.port ? ` | Port: ${first.port}` : "";
        document.getElementById("statFirstSession").innerHTML =
            `<strong>${first.ip}</strong> &mdash; ${first.date} at ${first.time} (${first.utc})${portText}`;
    } else {
        document.getElementById("statFirstSession").textContent = "N/A";
    }

    // 2. Format Last Session (IP, Date, Time, UTC, Port)
    const last = stats.lastSession;
    if (last) {
        const portText = last.port ? ` | Port: ${last.port}` : "";
        document.getElementById("statLastSession").innerHTML =
            `<strong>${last.ip}</strong> &mdash; ${last.date} at ${last.time} (${last.utc})${portText}`;
    } else {
        document.getElementById("statLastSession").textContent = "N/A";
    }

    // Format Most Used IP & Port
    document.getElementById("statMostIP").textContent = stats.mostUsedIP.ip
        ? `${stats.mostUsedIP.ip} (${stats.mostUsedIP.count} sessions)`
        : "N/A";

    document.getElementById("statMostPort").textContent = stats.mostUsedPort.port
        ? `${stats.mostUsedPort.port} (${stats.mostUsedPort.count} occurrences)`
        : "N/A";

    // Format Averages & Gaps
    document.getElementById("statAvgSessions").textContent = `${stats.averageSessionsPerDay} / day`;
    document.getElementById("statLongestGap").textContent = stats.longestGap || "N/A";

    // 3. Populate Order of Occurrence Table inside Modal
    populateModalOccurrenceTable();

    // Show Bootstrap Modal
    const statsModal = new bootstrap.Modal(document.getElementById("statisticsModal"));
    statsModal.show();

}

// =====================================================
// Helper: Build Order of Occurrence Rows for Modal
// =====================================================

function populateModalOccurrenceTable() {

    const tbody = document.getElementById("modalOccurrenceBody");
    if (!tbody) return;

    tbody.innerHTML = "";

    const map = new Map();
    let order = 1;

    sessionData.forEach(record => {
        if (!map.has(record.ip)) {
            map.set(record.ip, {
                order: order++,
                first: `${record.date} ${record.time}`,
                last: `${record.date} ${record.time}`,
                count: 1
            });
        } else {
            const item = map.get(record.ip);
            item.last = `${record.date} ${record.time}`;
            item.count++;
        }
    });

    // Convert Map to array and sort by Occurrences (highest first)
    const sortedEntries = Array.from(map.entries()).sort((a, b) => b[1].count - a[1].count);

    sortedEntries.forEach(([ip, value]) => {
        const row = document.createElement("tr");
        row.innerHTML = `
            <td>${value.order}</td>
            <td><strong>${ip}</strong></td>
            <td>${value.first}</td>
            <td>${value.last}</td>
            <td>${value.count}</td>
        `;
        tbody.appendChild(row);
    });

}

// =====================================================
// PDF Export Handler
// =====================================================

function exportModalToPDF() {

    const modalContent = document.querySelector("#statisticsModal .modal-content");
    if (!modalContent) return;

    const footer = modalContent.querySelector(".modal-footer");
    const closeBtn = modalContent.querySelector(".btn-close");
    if (footer) footer.style.display = "none";
    if (closeBtn) closeBtn.style.display = "none";

    // Make ALL table containers visible so nothing gets clipped
    const tableContainers = modalContent.querySelectorAll(".table-responsive");
    tableContainers.forEach(tc => tc.style.overflow = "visible");

    const opt = {
        margin:       [10, 10, 10, 10],
        filename:     'TikTok_IP_Summary_SPoC_Assist_Intel_ONLY.pdf',
        image:        { type: 'jpeg', quality: 0.98 },
        html2canvas:  {
            scale: 2,
            useCORS: true,
            scrollX: 0,
            scrollY: 0,
            windowWidth: document.documentElement.offsetWidth
        },
        jsPDF:        { unit: 'mm', format: 'a4', orientation: 'portrait' },
        pagebreak:    { mode: ['css', 'legacy'], avoid: 'tr' } // Avoids splitting individual rows across pages
    };

    html2pdf().set(opt).from(modalContent).save().then(() => {
        if (footer) footer.style.display = "flex";
        if (closeBtn) closeBtn.style.display = "block";
        tableContainers.forEach(tc => tc.style.overflow = "auto");
    }).catch(err => {
        console.error("PDF Generation Error:", err);
        if (footer) footer.style.display = "flex";
        if (closeBtn) closeBtn.style.display = "block";
        tableContainers.forEach(tc => tc.style.overflow = "auto");
    });

}

// =====================================================
// CSV Export Functionality
// =====================================================

function exportDataToCSV() {

    if (!sessionData || sessionData.length === 0) {
        alert("No session data available to export. Please parse a PDF first.");
        return;
    }

    const headers = ["Date", "Time", "UTC", "IP Address", "Port", "Country"];

    const rows = sessionData.map(r => [
        `"${r.date}"`,
        `"${r.time}"`,
        `"${r.utc}"`,
        `"${r.ip}"`,
        `"${r.port}"`,
        `"${r.country}"`
    ]);

    const csvContent = "data:text/csv;charset=utf-8," 
        + [headers.join(","), ...rows.map(e => e.join(","))].join("\n");

    const encodedUri = encodeURI(csvContent);
    const link = document.createElement("a");
    link.setAttribute("href", encodedUri);
    link.setAttribute("download", "session_history_report.csv");
    document.body.appendChild(link);

    link.click();
    document.body.removeChild(link);

}
// =====================================================
// DataTables
// =====================================================

function initialiseTables() {

    occurrenceTable = new DataTable("#occurrenceTable", {

        paging: true,

        pageLength: 15,

        searching: true,

        ordering: true,

        info: true,

        responsive: true

    });


    sessionTable = new DataTable("#sessionTable", {

        paging: true,

        pageLength: 25,

        searching: true,

        ordering: true,

        info: true,

        responsive: true

    });

}


// =====================================================
// Drag & Drop
// =====================================================

function initialiseDropZone() {

    const dropZone = document.getElementById("dropZone");

    dropZone.addEventListener("dragover", function (e) {

        e.preventDefault();

        dropZone.classList.add("dragover");

    });


    dropZone.addEventListener("dragleave", function () {

        dropZone.classList.remove("dragover");

    });


    dropZone.addEventListener("drop", function (e) {

        e.preventDefault();

        dropZone.classList.remove("dragover");

        if (e.dataTransfer.files.length === 0)
            return;

        const file = e.dataTransfer.files[0];

        processSelectedFile(file);

    });

}


// =====================================================
// Browse Button
// =====================================================

function initialiseFilePicker() {

    document
        .getElementById("pdfFile")
        .addEventListener("change", function () {

            if (this.files.length === 0)
                return;

            processSelectedFile(this.files[0]);

        });

}


// =====================================================
// Parse Button
// =====================================================

function initialiseButtons() {

    document
        .getElementById("parseButton")
        .addEventListener("click", startParsing);

    const pdfBtn = document.getElementById("exportPdfBtn");
    if (pdfBtn) {
        pdfBtn.addEventListener("click", exportModalToPDF);
    }

    // Copy Occurrence Table buttons
    const copyMainBtn = document.getElementById("copyOccurrenceBtn");
    if (copyMainBtn) {
        copyMainBtn.addEventListener("click", () => copyOccurrenceTableToClipboard(copyMainBtn));
    }

    const copyModalBtn = document.getElementById("copyModalOccurrenceBtn");
    if (copyModalBtn) {
        copyModalBtn.addEventListener("click", () => copyOccurrenceTableToClipboard(copyModalBtn));
    }

}

// =====================================================
// File Selected
// =====================================================

function processSelectedFile(file) {

    if (!file.name.toLowerCase().endsWith(".pdf")) {

        alert("Please select a PDF document.");

        return;

    }

    selectedPDF = file;

    document.getElementById("parseButton").disabled = false;

    document.querySelector("#dropZone h4").textContent = file.name;

    console.log("PDF Selected:", file.name);

}


// =====================================================
// Parse Button Clicked
// =====================================================

async function startParsing() {

    if (!selectedPDF)
        return;

    resetApplication();

    showBusy(true);

    try {

        /*
        =============================================

        parser.js will provide this function

        =============================================
        */

        sessionData = await parsePDF(selectedPDF);

        console.log(sessionData);

        buildOccurrenceTable();

        buildSessionTable();

        updateStatistics();

        alert("Parsing Complete");

    }
    catch (err) {

        console.error(err);

        alert("Unable to parse PDF.");

    }

    showBusy(false);

}


// =====================================================
// Reset Existing Data
// =====================================================

function resetApplication() {

    occurrenceTable.clear().draw();

    sessionTable.clear().draw();

    sessionData = [];

    document.getElementById("totalSessions").textContent = "0";

    document.getElementById("uniqueIPs").textContent = "0";

    document.getElementById("uniquePorts").textContent = "0";

    document.getElementById("duplicates").textContent = "0";

}


// =====================================================
// Busy Cursor
// =====================================================

function showBusy(isBusy) {

    document.body.style.cursor = isBusy ? "wait" : "default";

    document.getElementById("parseButton").disabled = isBusy;

}


// =====================================================
// Build Session Table
// =====================================================

function buildSessionTable() {

    sessionData.forEach(record => {

        sessionTable.row.add([

            record.date,

            record.time,

            record.utc,

            record.ip,

            record.port,

            record.country

        ]);

    });

    sessionTable.draw();

}


// =====================================================
// Build Order of Occurrence
// =====================================================

function buildOccurrenceTable() {

    const map = new Map();

    let order = 1;

    sessionData.forEach(record => {

        if (!map.has(record.ip)) {

            map.set(record.ip, {

                order: order++,

                first: record.date + " " + record.time,

                last: record.date + " " + record.time,

                count: 1

            });

        }
        else {

            const item = map.get(record.ip);

            item.last = record.date + " " + record.time;

            item.count++;

        }

    });

    map.forEach((value, ip) => {

        occurrenceTable.row.add([

            value.order,

            ip,

            value.first,

            value.last,

            value.count

        ]);

    });

    occurrenceTable.draw();

}

// =====================================================
// Copy Order of Occurrence Table to Clipboard
// =====================================================

async function copyOccurrenceTableToClipboard(buttonElement) {

    if (!sessionData || sessionData.length === 0) {
        alert("No data available to copy. Please parse a PDF first.");
        return;
    }

    // Build complete occurrence dataset (bypasses DataTables pagination)
    const map = new Map();
    let order = 1;

    sessionData.forEach(record => {
        if (!map.has(record.ip)) {
            map.set(record.ip, {
                order: order++,
                first: `${record.date} ${record.time}`,
                last: `${record.date} ${record.time}`,
                count: 1
            });
        } else {
            const item = map.get(record.ip);
            item.last = `${record.date} ${record.time}`;
            item.count++;
        }
    });

    // Sort highest occurrence first (matches Statistics modal order)
    const sortedEntries = Array.from(map.entries()).sort((a, b) => b[1].count - a[1].count);

    // 1. Build Plain-Text TSV (for Notepad / Excel)
    const tsvRows = ["Order\tIP Address\tFirst Seen\tLast Seen\tOccurrences"];
    sortedEntries.forEach(([ip, val]) => {
        tsvRows.push(`${val.order}\t${ip}\t${val.first}\t${val.last}\t${val.count}`);
    });
    const plainText = tsvRows.join("\n");

    // 2. Build Clean HTML Table (for Microsoft Word / Outlook)
    let htmlTable = `
        <table border="1" cellpadding="6" cellspacing="0" style="border-collapse: collapse; font-family: Arial, sans-serif; font-size: 10pt; width: 100%;">
            <thead>
                <tr style="background-color: #9440b2; color: #ffffff; text-align: left;">
                    <th>Order</th>
                    <th>IP Address</th>
                    <th>First Seen</th>
                    <th>Last Seen</th>
                    <th>Occurrences</th>
                </tr>
            </thead>
            <tbody>
    `;

    sortedEntries.forEach(([ip, val]) => {
        htmlTable += `
            <tr>
                <td>${val.order}</td>
                <td><strong>${ip}</strong></td>
                <td>${val.first}</td>
                <td>${val.last}</td>
                <td>${val.count}</td>
            </tr>
        `;
    });

    htmlTable += `</tbody></table>`;

    // 3. Write both formats to Clipboard
    try {
        const clipboardItem = new ClipboardItem({
            "text/plain": new Blob([plainText], { type: "text/plain" }),
            "text/html": new Blob([htmlTable], { type: "text/html" })
        });
        await navigator.clipboard.write([clipboardItem]);
        showCopySuccess(buttonElement);
    } catch (err) {
        // Fallback for older browsers / non-HTTPS local file restrictions
        try {
            await navigator.clipboard.writeText(plainText);
            showCopySuccess(buttonElement);
        } catch (fallbackErr) {
            console.error("Clipboard copy failed:", fallbackErr);
            alert("Unable to copy automatically. Please check browser clipboard permissions.");
        }
    }

}

function showCopySuccess(btn) {
    if (!btn) return;
    const originalHTML = btn.innerHTML;
    btn.innerHTML = `<i class="bi bi-check2-circle text-success me-1"></i> Copied!`;
    btn.classList.add("border-success");

    setTimeout(() => {
        btn.innerHTML = originalHTML;
        btn.classList.remove("border-success");
    }, 2000);
}


// =====================================================
// Statistics
// =====================================================



