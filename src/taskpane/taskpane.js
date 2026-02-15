/* global document, Excel, Office, URL, Blob, window, fetch */

Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        document.getElementById("find-tables").onclick = refreshTableList;
        
        // Update existing file on server
        document.getElementById("update-html").onclick = () => generateLocalSite(true);
        
        // Download as fresh file
        document.getElementById("convert-to-web").onclick = () => generateLocalSite(false);

        const toggleSwitch = document.querySelector('.theme-switch input[type="checkbox"]');
        toggleSwitch.addEventListener('change', (e) => {
            document.documentElement.setAttribute('data-theme', e.target.checked ? 'dark' : 'light');
        }, false);

        document.getElementById("table-search").onkeyup = (e) => {
            const filter = e.target.value.toUpperCase();
            const items = document.querySelectorAll('.table-item');
            items.forEach(item => {
                const text = item.textContent || item.innerText;
                item.style.display = text.toUpperCase().indexOf(filter) > -1 ? "" : "none";
            });
        };

        document.getElementById("select-all-checkbox").onchange = (e) => {
            const checkboxes = document.querySelectorAll('.tbl-check');
            checkboxes.forEach(cb => {
                if (cb.parentElement.style.display !== "none") cb.checked = e.target.checked;
            });
        };
    }
});

async function refreshTableList() {
    await Excel.run(async (context) => {
        const tables = context.workbook.tables;
        tables.load("items/name");
        await context.sync();

        const listElement = document.getElementById("table-list");
        const selectAllDiv = document.getElementById("select-all-container");
        const searchWrap = document.getElementById("search-bar-wrap");
        
        listElement.innerHTML = "";
        document.getElementById("select-all-checkbox").checked = false;

        if (tables.items.length > 0) {
            selectAllDiv.style.display = "flex";
            searchWrap.style.display = "block";
            tables.items.forEach((table) => {
                const div = document.createElement('div');
                div.className = 'table-item';
                div.innerHTML = `
                    <input type="checkbox" class="tbl-check" id="chk_${table.name}" value="${table.name}">
                    <label for="chk_${table.name}">${table.name}</label>
                `;
                listElement.appendChild(div);
            });
        } else {
            selectAllDiv.style.display = "none";
            searchWrap.style.display = "none";
            listElement.innerHTML = "<p style='color:var(--text-secondary)'>No tables found.</p>";
        }
    });
}

async function generateLocalSite(saveToServer = false) {
    const selected = document.querySelectorAll('.tbl-check:checked');
    if (selected.length === 0) {
        alert("Please select at least one table first!");
        return;
    }

    await Excel.run(async (context) => {
        const THEME_COLOR = '#880055';
        let htmlStart = `<html><head><title>Data Explorer</title>
        <link href="https://fonts.googleapis.com/css2?family=Roboto:wght@300;400;500&display=swap" rel="stylesheet">
        <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
        <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.5.25/jspdf.plugin.autotable.min.js"></script>
        <style>
            :root { --bg: #f8f9fa; --card: #ffffff; --text: #202124; --border: #dadce0; --tab-hover: #f1f3f4; }
            [data-theme="dark"] { --bg: #121212; --card: #1e1e1e; --text: #e8eaed; --border: #333; --tab-hover: #2d2d2d; }
            body { font-family: "Roboto", sans-serif; margin: 0; background: var(--bg); color: var(--text); transition: background 0.3s, color 0.3s; }
            .header { background: ${THEME_COLOR}; color: white; padding: 12px 24px; display: flex; justify-content: space-between; align-items: center; }
            .tab-container { display: flex; background: var(--card); padding: 0 24px; border-bottom: 1px solid var(--border); overflow-x: auto; }
            .tab { padding: 16px 24px; cursor: pointer; border: none; background: none; color: var(--text); font-weight: 500; border-bottom: 3px solid transparent; white-space: nowrap; }
            .tab.active { color: ${THEME_COLOR}; border-bottom: 3px solid ${THEME_COLOR}; }
            .container { padding: 24px; }
            .card { background: var(--card); border-radius: 8px; border: 1px solid var(--border); overflow: hidden; }
            .tab-content { display: none; }
            .tab-content.active { display: block; }
            .content-header { display: flex; justify-content: space-between; align-items: center; padding: 16px; border-bottom: 1px solid var(--border); }
            .badge { background: ${THEME_COLOR}22; color: ${THEME_COLOR}; padding: 4px 12px; border-radius: 12px; font-size: 12px; }
            .table-responsive { width: 100%; overflow-x: auto; }
            table { border-collapse: collapse; width: 100%; font-size: 14px; }
            th { background: var(--bg); padding: 12px 16px; text-align: left; border-bottom: 2px solid var(--border); }
            td { padding: 12px 16px; border-bottom: 1px solid var(--border); }
            tfoot { font-weight: bold; background: var(--bg); }
            .filter-input { width: 100%; padding: 8px; border: 1px solid var(--border); border-radius: 4px; }
            .btn { padding: 8px 16px; border-radius: 4px; cursor: pointer; border: 1px solid var(--border); background: var(--card); color: var(--text); }
            @media print { .header, .tab-container, .filter-input, .btn { display: none !important; } }
        </style></head><body>
        <div class="header"><span>Data Explorer</span><div><button class="btn" onclick="toggleTheme()">🌓 Theme</button></div></div>
        <div class="tab-container" id="tabBar"></div>
        <div class="container"><div class="card" id="contentContainer">`;

        let siteScript = `<script>
            function toggleTheme() { const d = document.documentElement; d.getAttribute("data-theme") === "dark" ? d.removeAttribute("data-theme") : d.setAttribute("data-theme", "dark"); }
            function openTab(evt, tabId) { 
                document.querySelectorAll(".tab-content").forEach(c => c.classList.remove("active"));
                document.querySelectorAll(".tab").forEach(t => t.classList.remove("active"));
                document.getElementById(tabId).classList.add("active");
                evt.currentTarget.classList.add("active");
                updateCalculations(tabId);
            }
            function filterTable(input, colIndex, tableId) {
                const rows = document.querySelectorAll("#" + tableId + " tbody tr");
                rows.forEach(row => {
                    const inputs = document.querySelectorAll("#" + tableId + " .filter-input");
                    let show = true;
                    inputs.forEach((inp, idx) => {
                        const val = inp.value.toUpperCase();
                        const cell = row.cells[idx].innerText.toUpperCase();
                        if(val && cell.indexOf(val) === -1) show = false;
                    });
                    row.style.display = show ? "" : "none";
                });
                updateCalculations(tableId.replace("table_", ""));
            }
            function updateCalculations(tabId) {
                const table = document.getElementById("table_" + tabId);
                const visibleRows = Array.from(table.querySelectorAll("tbody tr")).filter(r => r.style.display !== "none");
                document.getElementById("count_" + tabId).innerText = visibleRows.length + " items";
                const footerCells = table.querySelectorAll("tfoot td");
                const sums = new Array(footerCells.length).fill(0);
                visibleRows.forEach(row => {
                    Array.from(row.cells).forEach((cell, i) => {
                        const val = parseFloat(cell.innerText.replace(/[^0-9.-]+/g, ""));
                        if(!isNaN(val)) sums[i] += val;
                    });
                });
                footerCells.forEach((cell, i) => { if(i > 0 && sums[i] !== 0) cell.innerText = sums[i].toLocaleString(); });
                footerCells[0].innerText = "TOTALS";
            }
            function exportToPDF(tableId, name) {
                const { jsPDF } = window.jspdf; const doc = new jsPDF("l", "mm", "a4");
                const rows = Array.from(document.querySelectorAll("#" + tableId + " tbody tr")).filter(r => r.style.display !== "none").map(r => Array.from(r.cells).map(c => c.innerText));
                const headers = Array.from(document.querySelectorAll("#" + tableId + " thead tr:first-child th")).map(h => h.innerText);
                doc.autoTable({ head: [headers], body: rows }); doc.save(name + ".pdf");
            }
            function exportToExcel(tableId, name) {
                let csv = []; const rows = document.querySelectorAll("#" + tableId + " tr");
                rows.forEach(row => { if(row.style.display !== "none") { const data = Array.from(row.querySelectorAll("th, td")).map(c => '"' + c.innerText + '"'); csv.push(data.join(",")); }});
                const blob = new Blob([csv.join("\\n")], {type: "text/csv"}); const url = window.URL.createObjectURL(blob);
                const a = document.createElement("a"); a.href = url; a.download = name + ".csv"; a.click();
            }
        </script>`;

        let tabButtons = ""; let tabContents = "";

        for (let i = 0; i < selected.length; i++) {
            const table = context.workbook.tables.getItem(selected[i].value);
            const sheet = table.worksheet; sheet.load("name");
            const range = table.getRange(); range.load(["values", "numberFormat"]);
            await context.sync();

            const tid = "tab_" + i; const active = i === 0 ? "active" : "";
            tabButtons += `<button class="tab ${active}" onclick="openTab(event, '${tid}')">${sheet.name}</button>`;
            tabContents += `<div id="${tid}" class="tab-content ${active}">
                <div class="content-header">
                    <div><b>${sheet.name}</b> <span class="badge" id="count_${tid}">${range.values.length - 1} items</span></div>
                    <div>
                        <button class="btn" onclick="exportToPDF('table_${tid}', '${sheet.name}')">PDF</button>
                        <button class="btn" onclick="exportToExcel('table_${tid}', '${sheet.name}')">CSV</button>
                    </div>
                </div>
                <div class="table-responsive"><table id="table_${tid}"><thead><tr>`;
            
            range.values[0].forEach(h => tabContents += `<th>${h || ""}</th>`);
            tabContents += `</tr><tr>`;
            range.values[0].forEach((_, idx) => tabContents += `<th><input type="text" class="filter-input" placeholder="Filter..." onkeyup="filterTable(this, ${idx}, 'table_${tid}')"></th>`);
            tabContents += `</tr></thead><tbody>`;
            
            for (let r = 1; r < range.values.length; r++) {
                tabContents += `<tr>`;
                range.values[r].forEach((v, c) => {
                    let dv = v ?? "";
                    if (typeof v === 'number' && range.numberFormat[r][c].includes('y')) dv = formatExcelDate(v);
                    tabContents += `<td>${dv}</td>`;
                });
                tabContents += `</tr>`;
            }
            tabContents += `</tbody><tfoot><tr>${range.values[0].map(() => '<td></td>').join('')}</tr></tfoot></table></div></div>`;
        }

        const finalHtml = htmlStart + tabButtons + '</div>' + tabContents + '</div></div>' + siteScript + '</body></html>';

        if (saveToServer) {
            const status = document.getElementById("status-msg");
            status.innerText = "⏳ Saving to folder...";
            try {
                const response = await fetch('https://localhost:3000/save-html', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ html: finalHtml })
                });
                if (response.ok) {
                    status.style.color = "#008000";
                    status.innerText = "✅ dashboard.html updated successfully!";
                } else {
                    throw new Error();
                }
            } catch (e) {
                status.style.color = "#ff0000";
                status.innerText = "❌ Error: Python server is not running.";
            }
            setTimeout(() => status.innerText = "", 4000);
        } else {
            downloadFile("exported_data.html", finalHtml);
        }
    });
}

function formatExcelDate(serial) {
    let date = new Date(Math.round((serial - 25569) * 86400 * 1000));
    return date.getDate().toString().padStart(2, '0') + "-" + (date.getMonth() + 1).toString().padStart(2, '0') + "-" + date.getFullYear();
}

function downloadFile(name, text) {
    const blob = new Blob([text], { type: 'text/html' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = name; a.click();
}