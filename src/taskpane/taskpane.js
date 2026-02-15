/* global document, Excel, Office, URL, Blob, window */

Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        document.getElementById("find-tables").onclick = refreshTableList;
        document.getElementById("convert-to-web").onclick = generateLocalSite;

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
        const searchInput = document.getElementById("table-search");

        listElement.innerHTML = "";
        document.getElementById("select-all-checkbox").checked = false;
        searchInput.value = "";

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

async function generateLocalSite() {
    await Excel.run(async (context) => {
        const THEME_COLOR = '#880055';
        const selected = document.querySelectorAll('.tbl-check:checked');
        
        if (selected.length === 0) {
            alert("Please select at least one table.");
            return;
        }

        let htmlStart = `<html><head><title>Data Explorer</title>
        <link href="https://fonts.googleapis.com/css2?family=Roboto:wght@300;400;500&display=swap" rel="stylesheet">
        <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
        <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.5.25/jspdf.plugin.autotable.min.js"></script>
        <style>
            :root { --bg: #f8f9fa; --card: #ffffff; --text: #202124; --border: #dadce0; --tab-hover: #f1f3f4; }
            [data-theme="dark"] { --bg: #121212; --card: #1e1e1e; --text: #e8eaed; --border: #333; --tab-hover: #2d2d2d; }
            body { font-family: "Roboto", sans-serif; margin: 0; background: var(--bg); color: var(--text); transition: background 0.3s, color 0.3s; }
            .header { background: ${THEME_COLOR}; color: white; padding: 12px 24px; box-shadow: 0 2px 4px rgba(0,0,0,0.2); display: flex; justify-content: space-between; align-items: center; }
            .tab-container { display: flex; background: var(--card); padding: 0 24px; border-bottom: 1px solid var(--border); overflow-x: auto; }
            .tab { padding: 16px 24px; cursor: pointer; border: none; background: none; color: var(--text); font-weight: 500; border-bottom: 3px solid transparent; transition: 0.2s; white-space: nowrap; }
            .tab:hover { background: var(--tab-hover); }
            .tab.active { color: ${THEME_COLOR}; border-bottom: 3px solid ${THEME_COLOR}; }
            .container { padding: 24px; }
            .card { background: var(--card); border-radius: 8px; border: 1px solid var(--border); overflow: hidden; box-shadow: 0 1px 3px rgba(0,0,0,0.1); }
            .tab-content { display: none; }
            .tab-content.active { display: block; }
            .content-header { display: flex; justify-content: space-between; align-items: center; padding: 16px; background: var(--card); border-bottom: 1px solid var(--border); flex-wrap: wrap; gap: 10px; color: var(--text); }
            .badge { background: ${THEME_COLOR}22; color: ${THEME_COLOR}; padding: 4px 12px; border-radius: 12px; font-size: 12px; font-weight: bold; }
            .table-responsive { width: 100%; overflow-x: auto; }
            table { border-collapse: collapse; width: 100%; font-size: 14px; min-width: 800px; color: var(--text); }
            th { background: var(--bg); color: var(--text); font-weight: 500; text-align: left; padding: 12px 16px; border-bottom: 2px solid var(--border); }
            td { padding: 12px 16px; border-bottom: 1px solid var(--border); color: inherit; }
            tfoot tr { background: var(--bg); font-weight: bold; color: ${THEME_COLOR}; border-top: 2px solid ${THEME_COLOR}; }
            tr:hover { background: var(--tab-hover); }
            .filter-input { width: 100%; padding: 8px 12px; border: 1px solid var(--border); background: var(--bg); color: var(--text); border-radius: 4px; font-size: 13px; outline: none; }
            .btn { padding: 8px 16px; border-radius: 4px; cursor: pointer; font-weight: 500; font-size: 13px; border: 1px solid var(--border); transition: 0.2s; background: var(--card); color: var(--text); }
            .btn-export { background: ${THEME_COLOR}; color: white; border: none; }
            .btn-pdf { background: #4285f4; color: white; border: none; }
            @media print { .header, .tab-container, .filter-input, .btn, thead tr:nth-child(2) { display: none !important; } }
        </style></head><body>
        <div class="header"><span>Data Explorer</span><div>
        <button class="btn" style="margin-right:8px" onclick="toggleTheme()">🌓 Theme</button>
        <button class="btn" onclick="clearAllFilters()">Clear All Filters</button></div></div>
        <div class="tab-container" id="tabBar"></div>
        <div class="container"><div class="card" id="contentContainer">`;

        // Fixed Script with proper character escaping
        let siteScript = `<script>
            function toggleTheme() { const d = document.documentElement; d.getAttribute("data-theme") === "dark" ? d.removeAttribute("data-theme") : d.setAttribute("data-theme", "dark"); }
            function openTab(evt, tabId) { 
                var contents = document.getElementsByClassName("tab-content"); 
                for (var i=0; i<contents.length; i++) contents[i].classList.remove("active"); 
                var tabs = document.getElementsByClassName("tab"); 
                for (var i=0; i<tabs.length; i++) tabs[i].classList.remove("active"); 
                document.getElementById(tabId).classList.add("active"); 
                evt.currentTarget.classList.add("active"); 
                updateCalculations(tabId); 
            }
            function filterTable(input, colIndex, tableId) { 
                var table = document.getElementById(tableId); 
                var tr = table.getElementsByTagName("tbody")[0].getElementsByTagName("tr"); 
                for (var i=0; i<tr.length; i++) checkRowVisibility(tr[i], tableId); 
                updateCalculations(tableId.replace("table_", "")); 
            }
            function checkRowVisibility(row, tableId) { 
                var table = document.getElementById(tableId); 
                var inputs = table.getElementsByClassName("filter-input"); 
                var shouldShow = true; 
                for (var i = 0; i < inputs.length; i++) { 
                    var filter = inputs[i].value.toUpperCase(); 
                    var td = row.getElementsByTagName("td")[i]; 
                    if (filter !== "" && td) { 
                        if (td.textContent.toUpperCase().indexOf(filter) === -1) { shouldShow = false; break; } 
                    } 
                } 
                row.style.display = shouldShow ? "" : "none"; 
            }
            function updateCalculations(tabId) {
                var table = document.getElementById("table_" + tabId);
                var rows = Array.from(table.getElementsByTagName("tbody")[0].getElementsByTagName("tr"));
                var visibleRows = rows.filter(r => r.style.display !== "none");
                document.getElementById("count_" + tabId).innerText = visibleRows.length + " items visible";
                var footerCells = table.getElementsByTagName("tfoot")[0].getElementsByTagName("td");
                var sums = new Array(footerCells.length).fill(0);
                var isNumericCol = new Array(footerCells.length).fill(true);
                visibleRows.forEach(row => {
                    var cells = row.getElementsByTagName("td");
                    for(var i=0; i<cells.length; i++) {
                        var val = parseFloat(cells[i].innerText.replace(/[^0-9.-]+/g, ""));
                        if(!isNaN(val)) { sums[i] += val; } else if(cells[i].innerText.trim() !== "") { isNumericCol[i] = false; }
                    }
                });
                for(var j=0; j<footerCells.length; j++) {
                    if(j === 0) footerCells[j].innerText = "TOTALS";
                    else if(isNumericCol[j] && sums[j] !== 0) footerCells[j].innerText = sums[j].toLocaleString(undefined, {minimumFractionDigits: 0, maximumFractionDigits: 2});
                    else footerCells[j].innerText = "";
                }
            }
            function exportToPDF(tableId, fileName) {
                const { jsPDF } = window.jspdf;
                const doc = new jsPDF("l", "mm", "a4");
                const table = document.getElementById(tableId);
                const rows = Array.from(table.querySelectorAll("tbody tr")).filter(r => r.style.display !== "none");
                const data = rows.map(r => Array.from(r.querySelectorAll("td")).map(c => c.innerText));
                const footer = Array.from(table.querySelectorAll("tfoot td")).map(f => f.innerText);
                data.push(footer);
                const headers = Array.from(table.querySelectorAll("thead tr:first-child th")).map(h => h.innerText);
                doc.setFontSize(18); doc.setTextColor(136, 0, 85); doc.text(fileName, 14, 15);
                doc.autoTable({
                    head: [headers], body: data, startY: 22, theme: "grid", styles: { fontSize: 8 },
                    headStyles: { fillColor: [136, 0, 85] },
                    didParseCell: function(data) { if(data.row.index === rows.length) { data.cell.styles.fontStyle = "bold"; data.cell.styles.fillColor = [245, 245, 245]; } }
                });
                doc.save(fileName + ".pdf");
            }
            function exportToExcel(tableId, fileName) { 
                var table = document.getElementById(tableId); var rows = table.querySelectorAll("tr"); var csv = []; 
                for (var i=0; i<rows.length; i++) { 
                    if (i===1 || (i > 1 && rows[i].parentElement.tagName === "TBODY" && rows[i].style.display==="none")) continue; 
                    var rd = [], cols = rows[i].querySelectorAll("td, th"); 
                    for (var j = 0; j < cols.length; j++) { var ct = cols[j].innerText.replace(/"/g, '""'); rd.push('"' + ct + '"'); } 
                    csv.push(rd.join(",")); 
                } 
                var blob = new Blob([csv.join("\\n")], {type: "text/csv"}); var link = document.createElement("a"); link.href = window.URL.createObjectURL(blob); link.download = fileName + ".csv"; link.click(); 
            }
            function clearAllFilters() { 
                var inputs = document.getElementsByClassName("filter-input"); for (var i = 0; i < inputs.length; i++) inputs[i].value = ""; 
                var rows = document.querySelectorAll("tbody tr"); for (var j = 0; j < rows.length; j++) rows[j].style.display = ""; 
                var active = document.querySelector(".tab-content.active"); if(active) updateCalculations(active.id); 
            }
        </script>`;

        let tabButtons = ""; 
        let tabContents = "";

        for (let i = 0; i < selected.length; i++) {
            const tableName = selected[i].value;
            const table = context.workbook.tables.getItem(tableName);
            const sheet = table.worksheet;
            sheet.load("name");
            const range = table.getRange();
            range.load(["values", "numberFormat"]);
            await context.sync();

            const tid = "tab_" + i;
            const activeClass = (i === 0) ? "active" : "";
            tabButtons += `<button class="tab ${activeClass}" onclick="openTab(event, '${tid}')">${sheet.name}</button>`;
            
            tabContents += `<div id="${tid}" class="tab-content ${activeClass}">
                <div class="content-header">
                    <div><b>${sheet.name}</b><span class="badge" id="count_${tid}">${range.values.length - 1} items</span></div>
                    <div><button class="btn btn-pdf" style="margin-right:8px" onclick="exportToPDF('table_${tid}', '${sheet.name}')">Export PDF</button>
                    <button class="btn btn-export" onclick="exportToExcel('table_${tid}', '${sheet.name}')">Export CSV</button></div>
                </div>
                <div class="table-responsive"><table id="table_${tid}"><thead><tr>`;
            
            // Headers
            range.values[0].forEach(h => { tabContents += `<th>${h || ""}</th>`; });
            tabContents += `</tr><tr>`;
            // Filter Row
            range.values[0].forEach((h, idx) => { 
                tabContents += `<th><input type="text" class="filter-input" placeholder="Filter..." onkeyup="filterTable(this, ${idx}, 'table_${tid}')"></th>`; 
            });
            tabContents += `</tr></thead><tbody>`;
            
            // Body
            for (let r = 1; r < range.values.length; r++) {
                tabContents += '<tr>';
                range.values[r].forEach((val, cIdx) => {
                    let dv = val ?? ""; 
                    let fmt = range.numberFormat[r][cIdx];
                    if (typeof val === 'number' && (fmt.includes('m') || fmt.includes('d') || fmt.includes('y'))) {
                        dv = formatExcelDate(val);
                    }
                    tabContents += `<td>${dv}</td>`;
                });
                tabContents += '</tr>';
            }
            
            // Footer
            tabContents += `</tbody><tfoot><tr>`;
            range.values[0].forEach(() => { tabContents += `<td></td>`; });
            tabContents += `</tr></tfoot></table></div></div>`;
        }

        const finalHtml = htmlStart + tabButtons + '</div>' + tabContents + '</div></div>' + siteScript + '</body></html>';
        downloadFile("modern_data_site.html", finalHtml);
    });
}

function formatExcelDate(serial) {
   let date = new Date(Math.round((serial - 25569) * 86400 * 1000));
   let mm = (date.getMonth() + 1).toString().padStart(2, '0');
   let dd = date.getDate().toString().padStart(2, '0');
   let yyyy = date.getFullYear();
   return `${dd}-${mm}-${yyyy}`;
}

function downloadFile(name, text) {
  const blob = new Blob([text], { type: 'text/html' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a'); 
  a.href = url; 
  a.download = name; 
  document.body.appendChild(a); 
  a.click(); 
  document.body.removeChild(a); 
  URL.revokeObjectURL(url);
}