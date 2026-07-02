// Application State
const state = {
    tabs: ['overview', 'mtp-expenses', 'mtp-revenue', 'jamjuree-revenue', 'twash-loans', 'pimas-expenses'],
    activeTab: 'overview',
    sheets: {},
    pagination: {
        'mtp-expenses': { currentPage: 1, rowsPerPage: 20, searchQuery: '' },
        'mtp-revenue': { currentPage: 1, rowsPerPage: 20, searchQuery: '' },
        'jamjuree-revenue': { currentPage: 1, rowsPerPage: 20, searchQuery: '' },
        'twash-loans': { currentPage: 1, rowsPerPage: 20, searchQuery: '' },
        'pimas-expenses': { currentPage: 1, rowsPerPage: 20, searchQuery: '' }
    }
};

// Initialize Application
document.addEventListener('DOMContentLoaded', () => {
    parseAllSheetsData();
    calculateFinancialKPIs();
    renderOverviewCharts();
    setupTabNavigation();
    setupTableInteractions();
});

// Helper: Parse currency strings to float
function parseNumber(val) {
    if (val === null || val === undefined) return 0;
    let str = String(val).trim();
    if (str === "" || str === "-") return 0;
    // Remove Currency symbols, spaces, commas
    str = str.replace(/[฿$,\s]/g, '');
    let num = parseFloat(str);
    return isNaN(num) ? 0 : num;
}

// Helper: Format Currency to Thai Baht
function formatCurrency(num) {
    const isNegative = num < 0;
    const absVal = Math.abs(num);
    const formatted = absVal.toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    return (isNegative ? '-' : '') + '฿' + formatted;
}

// 1. Data Parsing & Cleaning
function parseAllSheetsData() {
    if (typeof EXCEL_DATA === 'undefined') {
        console.error("EXCEL_DATA not found. Make sure data.js is loaded.");
        return;
    }

    EXCEL_DATA.forEach(sheet => {
        const sheetName = sheet.sheetName;
        const rawRows = sheet.rows;
        
        let headerRowIndex = -1;
        let headers = [];
        let dataRows = [];
        let totalRow = null;

        // Clean out completely empty rows first
        const cleanRawRows = rawRows.filter(row => {
            if (!row || row.length === 0) return false;
            return row.some(cell => cell !== null && cell !== undefined && String(cell).trim() !== "");
        });

        // Identify structure based on sheet name
        if (sheetName === "MTP รายจ่าย" || sheetName === "MTP รายรับ" || sheetName === "จามจุรีย์ รายรับ") {
            // Usually Row 0: Title, Row 1: Subtitle, Row 2: Headers
            headers = cleanRawRows[2] || [];
            
            // Find data rows and total row
            for (let i = 3; i < cleanRawRows.length; i++) {
                const row = cleanRawRows[i];
                if (row[0] && String(row[0]).trim().startsWith("รวม")) {
                    totalRow = row;
                } else {
                    dataRows.push(row);
                }
            }
        } else if (sheetName === "เงินยืม ที.วอช" || sheetName === "พี่มัสสำรองจ่าย") {
            // Find header row (row containing 'วันที่' or 'ประเภท')
            for (let i = 0; i < cleanRawRows.length; i++) {
                const row = cleanRawRows[i];
                if (row.some(cell => cell && (String(cell).includes("วันที่") || String(cell).includes("ประเภท")))) {
                    headerRowIndex = i;
                    headers = row;
                    break;
                }
            }
            
            if (headerRowIndex === -1) {
                headers = cleanRawRows[0] || [];
                headerRowIndex = 0;
            }

            for (let i = headerRowIndex + 1; i < cleanRawRows.length; i++) {
                const row = cleanRawRows[i];
                if (row.some(cell => cell && String(cell).trim().startsWith("รวม"))) {
                    totalRow = row;
                } else {
                    dataRows.push(row);
                }
            }
        }

        // Store in State
        const key = getTabKeyBySheetName(sheetName);
        if (key) {
            state.sheets[key] = {
                sheetName: sheetName,
                headers: headers,
                rows: dataRows,
                totalRow: totalRow
            };
        }
    });
}

function getTabKeyBySheetName(name) {
    switch (name) {
        case "MTP รายจ่าย": return "mtp-expenses";
        case "MTP รายรับ": return "mtp-revenue";
        case "จามจุรีย์ รายรับ": return "jamjuree-revenue";
        case "เงินยืม ที.วอช": return "twash-loans";
        case "พี่มัสสำรองจ่าย": return "pimas-expenses";
        default: return null;
    }
}

// 2. Financial Metrics calculations
function calculateFinancialKPIs() {
    let mtpRevTotal = 0;
    let mtpExpTotal = 0;
    let jamRevTotal = 0;
    let twashBalance = 0;
    let pimasTotal = 0;

    // A. MTP Revenue Total
    const mtpRevSheet = state.sheets['mtp-revenue'];
    if (mtpRevSheet) {
        mtpRevSheet.rows.forEach(row => {
            // column 3 is 'จำนวนเงิน (บาท)'
            mtpRevTotal += parseNumber(row[3]);
        });
    }

    // B. MTP Expenses Total
    const mtpExpSheet = state.sheets['mtp-expenses'];
    if (mtpExpSheet) {
        mtpExpSheet.rows.forEach(row => {
            // column 4 is 'จำนวนเงิน (บาท)'
            mtpExpTotal += parseNumber(row[4]);
        });
    }

    // C. Jamjuree Revenue Total
    const jamRevSheet = state.sheets['jamjuree-revenue'];
    if (jamRevSheet) {
        jamRevSheet.rows.forEach(row => {
            // column 3 is 'จำนวนเงิน (บาท)'
            jamRevTotal += parseNumber(row[3]);
        });
    }

    // D. Twash Loans Cumulative Balance
    const twashSheet = state.sheets['twash-loans'];
    if (twashSheet) {
        twashSheet.rows.forEach(row => {
            // column 4 is 'จำนวนเงิน (บาท)' which contains negative for loans and positive for returns
            twashBalance += parseNumber(row[4]);
        });
    }

    // E. PiMas Expenses Total
    const pimasSheet = state.sheets['pimas-expenses'];
    if (pimasSheet) {
        pimasSheet.rows.forEach(row => {
            // column 4 is 'จำนวนเงิน (บาท)'
            pimasTotal += parseNumber(row[4]);
        });
    }

    const netProfit = mtpRevTotal - mtpExpTotal;

    // Update UI elements
    document.getElementById('kpi-total-revenue').textContent = formatCurrency(mtpRevTotal + jamRevTotal);
    document.getElementById('kpi-total-expenses').textContent = formatCurrency(mtpExpTotal);
    
    const profitEl = document.getElementById('kpi-net-profit');
    profitEl.textContent = formatCurrency(netProfit);
    if (netProfit < 0) {
        profitEl.className = 'text-danger';
    } else {
        profitEl.className = 'text-success';
    }

    const loanEl = document.getElementById('kpi-total-loans');
    loanEl.textContent = formatCurrency(twashBalance);
    if (twashBalance < 0) {
        loanEl.className = 'text-danger';
    } else {
        loanEl.className = 'text-success';
    }

    // Update sub details card in overview
    const jamSummaryContainer = document.getElementById('jamjuree-summary-info');
    jamSummaryContainer.innerHTML = `
        <div class="breakdown-item animate-fade-in">
            <div class="breakdown-meta">
                <span class="breakdown-name"><i class="fa-solid fa-store" style="color: var(--accent-color);"></i> รายรับจามจุรีย์วู้ด</span>
                <span class="breakdown-value text-success">${formatCurrency(jamRevTotal)}</span>
            </div>
            <div class="progress-bar-bg"><div class="progress-bar-fill" style="width: 100%; background-color: var(--success-color);"></div></div>
        </div>
        <div class="breakdown-item animate-fade-in" style="margin-top: 1rem;">
            <p style="font-size: 0.85rem; color: var(--text-muted);">มีรายการโอนรับรวม ${jamRevSheet ? jamRevSheet.rows.length : 0} รายการ (จากการขายสินค้า/ใบส่งของของจามจุรีย์วู้ด)</p>
        </div>
    `;

    const pimasSummaryContainer = document.getElementById('pimas-summary-info');
    pimasSummaryContainer.innerHTML = `
        <div class="breakdown-item animate-fade-in">
            <div class="breakdown-meta">
                <span class="breakdown-name"><i class="fa-solid fa-clipboard-list" style="color: var(--accent-color);"></i> ยอดสำรองจ่ายสะสม</span>
                <span class="breakdown-value">${formatCurrency(pimasTotal)}</span>
            </div>
            <div class="progress-bar-bg"><div class="progress-bar-fill" style="width: 100%; background-color: var(--accent-color);"></div></div>
        </div>
        <div class="breakdown-item animate-fade-in" style="margin-top: 1rem;">
            <p style="font-size: 0.85rem; color: var(--text-muted);">ยอดบัญชีพี่มัสสำรองจ่ายเงินดำเนินงานต่างๆ รวมสะสม ${pimasSheet ? pimasSheet.rows.length : 0} รายการ</p>
        </div>
    `;
}

// 3. Render Charts
function renderOverviewCharts() {
    let mtpRevTotal = 0;
    let mtpExpTotal = 0;
    const mtpRevSheet = state.sheets['mtp-revenue'];
    if (mtpRevSheet) {
        mtpRevSheet.rows.forEach(row => mtpRevTotal += parseNumber(row[3]));
    }
    const mtpExpSheet = state.sheets['mtp-expenses'];
    if (mtpExpSheet) {
        mtpExpSheet.rows.forEach(row => mtpExpTotal += parseNumber(row[4]));
    }

    // A. Cash Flow Bar Chart
    const ctxBar = document.getElementById('cashflowChart').getContext('2d');
    new Chart(ctxBar, {
        type: 'bar',
        data: {
            labels: ['รายรับ MTP', 'รายจ่าย MTP'],
            datasets: [{
                data: [mtpRevTotal, mtpExpTotal],
                backgroundColor: ['#5d6e53', '#a65b4c'], // Olive Green, Terracotta
                borderColor: ['#4b5742', '#8c4b3e'],
                borderWidth: 1,
                borderRadius: 6,
                barThickness: 60
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    ticks: {
                        callback: function(value) {
                            return '฿' + value.toLocaleString();
                        },
                        color: '#746055'
                    },
                    grid: { color: '#e8ded2' }
                },
                x: {
                    ticks: { color: '#746055' },
                    grid: { display: false }
                }
            }
        }
    });

    // B. Expense categories breakdown
    const categorySummary = {};
    if (mtpExpSheet) {
        mtpExpSheet.rows.forEach(row => {
            const item = String(row[1]).toLowerCase();
            const amount = parseNumber(row[4]);
            let category = "อื่นๆ";

            if (item.includes("เงินเดือน") || item.includes("ค่าแรง") || item.includes("เบิกเงิน") || item.includes("คนงาน")) {
                category = "เงินเดือน/ค่าแรง";
            } else if (item.includes("น้ำมัน")) {
                category = "ค่าน้ำมัน";
            } else if (item.includes("ใบเลื่อย") || item.includes("สมาร์ทบอร์ด") || item.includes("เครื่องมือ") || item.includes("วัสดุ")) {
                category = "วัสดุอุปกรณ์";
            } else if (item.includes("ไฟฟ้า") || item.includes("ค่าน้ำ") || item.includes("ไฟ")) {
                category = "ค่าสาธารณูปโภก";
            } else if (item.includes("ภาษี")) {
                category = "ภาษี";
            } else if (item.includes("บัญชี")) {
                category = "ค่าบัญชี";
            } else if (item.includes("ดอกเบี้ย")) {
                category = "การเงิน/ดอกเบี้ย";
            }

            categorySummary[category] = (categorySummary[category] || 0) + amount;
        });
    }

    // Render Progress Bars for categories
    const breakdownList = document.getElementById('expense-breakdown-list');
    breakdownList.innerHTML = '';

    const sortedCats = Object.entries(categorySummary).sort((a, b) => b[1] - a[1]);
    const maxVal = sortedCats.length > 0 ? sortedCats[0][1] : 1;

    sortedCats.forEach(([catName, catTotal]) => {
        const pct = ((catTotal / mtpExpTotal) * 100).toFixed(1);
        const barPct = ((catTotal / maxVal) * 100).toFixed(0);

        const item = document.createElement('div');
        item.className = 'breakdown-item animate-fade-in';
        item.innerHTML = `
            <div class="breakdown-meta">
                <span class="breakdown-name">${catName} <span style="font-size: 0.75rem; color: var(--text-muted); font-weight: normal;">(${pct}%)</span></span>
                <span class="breakdown-value">${formatCurrency(catTotal)}</span>
            </div>
            <div class="progress-bar-bg">
                <div class="progress-bar-fill" style="width: 0%"></div>
            </div>
        `;
        breakdownList.appendChild(item);

        setTimeout(() => {
            item.querySelector('.progress-bar-fill').style.width = barPct + '%';
        }, 100);
    });
}

// 4. Tab Navigation Management
function setupTabNavigation() {
    const tabButtons = document.querySelectorAll('.tab-btn');
    const tabContents = document.querySelectorAll('.tab-content');

    tabButtons.forEach(btn => {
        btn.addEventListener('click', () => {
            const targetTab = btn.getAttribute('data-tab');
            
            // Toggle buttons
            tabButtons.forEach(b => b.classList.remove('active'));
            btn.classList.add('active');

            // Toggle contents
            tabContents.forEach(c => c.classList.remove('active'));
            document.getElementById(targetTab).classList.add('active');

            state.activeTab = targetTab;
            
            // If switched to a details tab, render its table
            if (targetTab !== 'overview') {
                renderSheetTable(targetTab);
            }
        });
    });
}

// 5. Setup Search and Input Listeners for Tables
function setupTableInteractions() {
    state.tabs.forEach(tab => {
        if (tab === 'overview') return;
        const searchInput = document.getElementById(`search-${tab}`);
        if (searchInput) {
            searchInput.addEventListener('input', (e) => {
                state.pagination[tab].searchQuery = e.target.value.toLowerCase().trim();
                state.pagination[tab].currentPage = 1;
                renderSheetTable(tab);
            });
        }
    });
}

// 6. Generic Table Renderer with Search and Pagination
function renderSheetTable(tab) {
    const sheetData = state.sheets[tab];
    const pag = state.pagination[tab];
    
    if (!sheetData) return;

    const tableEl = document.getElementById(`table-${tab}`);
    tableEl.innerHTML = '';

    // Filter rows based on search query
    let filteredRows = sheetData.rows;
    if (pag.searchQuery) {
        filteredRows = sheetData.rows.filter(row => {
            return row.some(cell => cell !== null && cell !== undefined && String(cell).toLowerCase().includes(pag.searchQuery));
        });
    }

    const totalRows = filteredRows.length;
    const totalPages = Math.max(1, Math.ceil(totalRows / pag.rowsPerPage));
    if (pag.currentPage > totalPages) pag.currentPage = totalPages;

    const startIdx = (pag.currentPage - 1) * pag.rowsPerPage;
    const endIdx = Math.min(startIdx + pag.rowsPerPage, totalRows);

    // 1. Create Headers
    const thead = document.createElement('thead');
    const hTr = document.createElement('tr');
    
    // Add Row Number header (#)
    const thIdx = document.createElement('th');
    thIdx.textContent = '#';
    hTr.appendChild(thIdx);

    sheetData.headers.forEach(h => {
        const th = document.createElement('th');
        th.textContent = h;
        hTr.appendChild(th);
    });
    thead.appendChild(hTr);
    tableEl.appendChild(thead);

    // 2. Create Body
    const tbody = document.createElement('tbody');
    
    if (totalRows === 0) {
        const tr = document.createElement('tr');
        tr.innerHTML = `<td colspan="${sheetData.headers.length + 1}" class="empty-state">
            <i class="fa-solid fa-folder-open"></i>
            <p>ไม่พบรายการที่ต้องการค้นหา</p>
        </td>`;
        tbody.appendChild(tr);
        tableEl.appendChild(tbody);
        
        updatePaginationInfo(tab, 0, 0, 0);
        updatePaginationControls(tab, 1, 1);
        return;
    }

    const pageRows = filteredRows.slice(startIdx, endIdx);
    pageRows.forEach((row, index) => {
        const tr = document.createElement('tr');
        
        // Index Column
        const tdIdx = document.createElement('td');
        tdIdx.textContent = startIdx + index + 1;
        tdIdx.className = 'text-muted';
        tr.appendChild(tdIdx);

        // Data Columns
        for (let i = 0; i < sheetData.headers.length; i++) {
            const td = document.createElement('td');
            const val = row[i] !== undefined && row[i] !== null ? row[i] : '';
            
            // Format column values based on headers
            const headerName = String(sheetData.headers[i]).trim();
            if (headerName.includes("จำนวนเงิน") || headerName.includes("ยอดคงเหลือ")) {
                const num = parseNumber(val);
                td.textContent = formatCurrency(num);
                td.className = 'text-bold text-right';
                
                if (num < 0) {
                    td.classList.add('text-danger');
                } else if (num > 0 && (tab === 'mtp-revenue' || tab === 'jamjuree-revenue')) {
                    td.classList.add('text-success');
                }
            } else if (headerName.includes("ประเภท") && (tab === 'twash-loans')) {
                // Style type badges in loan sheets
                td.innerHTML = `<span class="badge ${val === 'ยืม' ? 'badge-out' : 'badge-in'}">${val}</span>`;
            } else {
                td.textContent = val;
            }
            
            tr.appendChild(td);
        }
        tbody.appendChild(tr);
    });

    // 3. Append Summary Total row if active
    const sumPage = pageRows.reduce((acc, curr) => {
        // Find index of 'จำนวนเงิน' column
        let amtColIdx = sheetData.headers.findIndex(h => String(h).includes("จำนวนเงิน"));
        if (amtColIdx === -1) amtColIdx = sheetData.headers.findIndex(h => String(h).includes("ยอดคงเหลือ"));
        if (amtColIdx !== -1) {
            return acc + parseNumber(curr[amtColIdx]);
        }
        return acc;
    }, 0);
    
    // Add page sum row
    let amtColIdx = sheetData.headers.findIndex(h => String(h).includes("จำนวนเงิน"));
    if (amtColIdx === -1) amtColIdx = sheetData.headers.findIndex(h => String(h).includes("ยอดคงเหลือ"));
    
    if (amtColIdx !== -1) {
        const sumTr = document.createElement('tr');
        sumTr.style.backgroundColor = 'var(--accent-light)';
        sumTr.style.fontWeight = 'bold';
        
        let colsHtml = `<td colspan="${amtColIdx + 1}" class="text-right" style="color: var(--accent-color);">รวมหน้าปัจจุบัน:</td>`;
        colsHtml += `<td class="text-right ${sumPage < 0 ? 'text-danger' : 'text-success'}">${formatCurrency(sumPage)}</td>`;
        colsHtml += `<td colspan="${sheetData.headers.length - amtColIdx - 1}"></td>`;
        
        sumTr.innerHTML = colsHtml;
        tbody.appendChild(sumTr);
    }

    tableEl.appendChild(tbody);

    // Update Pagination UI
    updatePaginationInfo(tab, startIdx + 1, endIdx, totalRows);
    updatePaginationControls(tab, pag.currentPage, totalPages);
}

function updatePaginationInfo(tab, start, end, total) {
    const infoEl = document.getElementById(`info-${tab}`);
    if (infoEl) {
        if (total === 0) {
            infoEl.textContent = 'แสดง 0 รายการ จากทั้งหมด 0 รายการ';
        } else {
            infoEl.textContent = `แสดงรายการที่ ${start} - ${end} จากทั้งหมด ${total} รายการ`;
        }
    }
}

function updatePaginationControls(tab, current, total) {
    const controlsEl = document.getElementById(`controls-${tab}`);
    if (!controlsEl) return;

    controlsEl.innerHTML = `
        <button class="btn-pagination" id="prev-${tab}" ${current === 1 ? 'disabled' : ''}>
            <i class="fa-solid fa-chevron-left"></i> ย้อนกลับ
        </button>
        <span style="font-size: 0.85rem; color: var(--text-secondary); padding: 0 0.5rem;">หน้า ${current} จาก ${total}</span>
        <button class="btn-pagination" id="next-${tab}" ${current === total ? 'disabled' : ''}>
            ถัดไป <i class="fa-solid fa-chevron-right"></i>
        </button>
    `;

    // Listeners for pagination buttons
    const prevBtn = document.getElementById(`prev-${tab}`);
    const nextBtn = document.getElementById(`next-${tab}`);

    if (prevBtn) {
        prevBtn.addEventListener('click', () => {
            if (state.pagination[tab].currentPage > 1) {
                state.pagination[tab].currentPage--;
                renderSheetTable(tab);
            }
        });
    }

    if (nextBtn) {
        nextBtn.addEventListener('click', () => {
            if (state.pagination[tab].currentPage < total) {
                state.pagination[tab].currentPage++;
                renderSheetTable(tab);
            }
        });
    }
}
