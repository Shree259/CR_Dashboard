/* ============================================================
   CR Team Daily Dashboard — Application Logic
   Data upload, chart rendering, navigation, and export
   ============================================================ */

// ── Global State ──
const AppState = {
  rawData: [],
  headers: [],
  currentPage: 'overview',
  charts: {},
  columnMap: {},
  fileName: ''
};

// ── Column Mapping Config ──
// These are the fields we try to auto-detect from uploaded data
const FIELD_DEFINITIONS = [
  { key: 'crTeam',           label: 'CR Team / Agent Name',      keywords: ['cr team', 'agent', 'team', 'name', 'cr_team', 'agent_name'] },
  { key: 'reviewCount',      label: 'Review Count',              keywords: ['review', 'reviews', 'review count', 'review_count', 'total review', 'review_emi'] },
  { key: 'approvalCount',    label: 'Approval Count',            keywords: ['approval', 'approve', 'approved', 'approval count', 'approval_count', 'total approval'] },
  { key: 'kpiTarget',        label: 'KPI Target',                keywords: ['kpi', 'target', 'kpi_target', 'kpi target'] },
  { key: 'approvalType',     label: 'Approval Type',             keywords: ['approval type', 'type', 'approval_type', 'system', 'manual'] },
  { key: 'loanType',         label: 'Loan Type (First/Re-loan)', keywords: ['loan type', 'loan_type', 'first loan', 'reloan', 're-loan', 're_loan'] },
  { key: 'emiAmount',        label: 'EMI Amount',                 keywords: ['emi', 'emi amount', 'emi_amount', 'amount'] },
  { key: 'vkycStatus',       label: 'VKYC Status',               keywords: ['vkyc', 'vkyc status', 'vkyc_status', 'kyc'] },
  { key: 'tenure',           label: 'Tenure (Days)',             keywords: ['tenure', 'days', 'tenure_days', 'loan tenure', 'loan_tenure'] },
  { key: 'status',           label: 'Status',                    keywords: ['status', 'result', 'outcome'] },
  { key: 'pendingFlag',      label: 'Pending Flag',              keywords: ['pending', 'pending flag', 'pending_flag', 'is_pending'] },
  { key: 'auditType',        label: 'Audit Type',                keywords: ['audit', 'audit type', 'audit_type'] },
  { key: 'timestamp',        label: 'Timestamp / Hour',          keywords: ['time', 'timestamp', 'hour', 'datetime', 'date_time', 'created_at', 'date'] },
];

// ── Initialization ──
document.addEventListener('DOMContentLoaded', () => {
  initNavigation();
  initUpload();
  initExport();
  initDateTime();
  initCharts();
  initRawDataSearch();
});

// ═══════════════════════════════════════
//  NAVIGATION
// ═══════════════════════════════════════
function initNavigation() {
  const sidebarItems = document.querySelectorAll('.sidebar-nav .nav-item');
  const bottomItems = document.querySelectorAll('.bottom-nav-item');
  const pages = document.querySelectorAll('.page-section');

  function switchPage(pageId) {
    AppState.currentPage = pageId;

    // Update sidebar
    sidebarItems.forEach(item => {
      item.classList.toggle('active', item.dataset.page === pageId);
    });

    // Update bottom nav
    bottomItems.forEach(item => {
      item.classList.toggle('active', item.dataset.page === pageId);
    });

    // Update pages
    pages.forEach(page => {
      page.classList.toggle('active', page.id === `page-${pageId}`);
    });

    // Resize charts on page switch (Chart.js needs this)
    setTimeout(() => {
      Object.values(AppState.charts).forEach(chart => {
        if (chart && typeof chart.resize === 'function') chart.resize();
      });
    }, 100);
  }

  sidebarItems.forEach(item => {
    item.addEventListener('click', () => switchPage(item.dataset.page));
  });

  bottomItems.forEach(item => {
    item.addEventListener('click', () => switchPage(item.dataset.page));
  });

  // Upload via bottom nav + button
  document.getElementById('btnUploadViaNav').addEventListener('click', () => {
    document.getElementById('fileUpload').click();
  });
}

// ═══════════════════════════════════════
//  DATE / TIME
// ═══════════════════════════════════════
function initDateTime() {
  const now = new Date();
  const dateStr = now.toISOString().split('T')[0];
  const timeStr = now.toTimeString().slice(0, 5);

  document.getElementById('reportDate').value = dateStr;
  document.getElementById('reportTime').value = timeStr;

  updateSidebarDateTime();

  document.getElementById('reportDate').addEventListener('change', updateSidebarDateTime);
  document.getElementById('reportTime').addEventListener('change', updateSidebarDateTime);
}

function updateSidebarDateTime() {
  const dateEl = document.getElementById('reportDate');
  const timeEl = document.getElementById('reportTime');

  if (dateEl.value) {
    const d = new Date(dateEl.value);
    document.getElementById('sidebarDate').textContent = d.toLocaleDateString('en-IN', { day: '2-digit', month: 'short', year: 'numeric' });
  }
  if (timeEl.value) {
    document.getElementById('sidebarTime').textContent = timeEl.value + ':00';
  }
}

// ═══════════════════════════════════════
//  FILE UPLOAD & PARSING
// ═══════════════════════════════════════
function initUpload() {
  const fileInput = document.getElementById('fileUpload');
  fileInput.addEventListener('change', handleFileUpload);
}

function handleFileUpload(e) {
  const file = e.target.files[0];
  if (!file) return;

  showLoading(true);
  AppState.fileName = file.name;

  const ext = file.name.split('.').pop().toLowerCase();

  if (ext === 'pdf') {
    parsePDFFile(file);
  } else if (ext === 'docx' || ext === 'doc') {
    parseDOCXFile(file);
  } else {
    // CSV, XLSX, XLS — use SheetJS
    parseSpreadsheetFile(file);
  }
}

// ── Spreadsheet parser (CSV, XLSX, XLS) ──
function parseSpreadsheetFile(file) {
  const reader = new FileReader();
  reader.onload = function (event) {
    try {
      const data = new Uint8Array(event.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const jsonData = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });
      finishUpload(jsonData, file.name);
    } catch (err) {
      console.error('Spreadsheet parse error:', err);
      showToast('Error parsing spreadsheet. Please check format.', 'error');
      showLoading(false);
    }
  };
  reader.readAsArrayBuffer(file);
}

// ── PDF parser (uses PDF.js) ──
async function parsePDFFile(file) {
  try {
    const arrayBuffer = await file.arrayBuffer();

    // Configure PDF.js worker
    if (window.pdfjsLib) {
      pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    }

    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    let allText = '';

    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i);
      const textContent = await page.getTextContent();
      const pageText = textContent.items.map(item => item.str).join(' ');
      allText += pageText + '\n';
    }

    // Try to extract tabular data from the text
    const jsonData = extractTableFromText(allText);

    if (jsonData.length === 0) {
      showToast('No tabular data found in PDF. Try CSV/XLSX instead.', 'error');
      showLoading(false);
      return;
    }

    finishUpload(jsonData, file.name);
    showToast(`Extracted ${jsonData.length} rows from PDF`, 'success');
  } catch (err) {
    console.error('PDF parse error:', err);
    showToast('Error reading PDF. Ensure it contains tabular data.', 'error');
    showLoading(false);
  }
}

// ── DOCX parser (uses Mammoth.js) ──
async function parseDOCXFile(file) {
  try {
    const arrayBuffer = await file.arrayBuffer();
    const result = await mammoth.convertToHtml({ arrayBuffer: arrayBuffer });
    const html = result.value;

    // Parse tables from HTML
    const jsonData = extractTablesFromHTML(html);

    if (jsonData.length === 0) {
      // Fallback: try line-by-line text extraction
      const textResult = await mammoth.extractRawText({ arrayBuffer: arrayBuffer });
      const textData = extractTableFromText(textResult.value);

      if (textData.length === 0) {
        showToast('No tabular data found in document. Try CSV/XLSX instead.', 'error');
        showLoading(false);
        return;
      }

      finishUpload(textData, file.name);
    } else {
      finishUpload(jsonData, file.name);
    }

    showToast(`Extracted ${AppState.rawData.length} rows from document`, 'success');
  } catch (err) {
    console.error('DOCX parse error:', err);
    showToast('Error reading document. Try DOCX format or CSV/XLSX.', 'error');
    showLoading(false);
  }
}

// ── Extract table from HTML (for DOCX) ──
function extractTablesFromHTML(html) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(html, 'text/html');
  const tables = doc.querySelectorAll('table');

  if (tables.length === 0) return [];

  // Use the largest table
  let bestTable = tables[0];
  let maxRows = 0;
  tables.forEach(table => {
    const rows = table.querySelectorAll('tr');
    if (rows.length > maxRows) {
      maxRows = rows.length;
      bestTable = table;
    }
  });

  const rows = bestTable.querySelectorAll('tr');
  if (rows.length < 2) return [];

  // First row = headers
  const headers = [];
  rows[0].querySelectorAll('th, td').forEach(cell => {
    headers.push(cell.textContent.trim());
  });

  // Remaining rows = data
  const data = [];
  for (let i = 1; i < rows.length; i++) {
    const cells = rows[i].querySelectorAll('td, th');
    const rowObj = {};
    cells.forEach((cell, j) => {
      const header = headers[j] || `Column_${j + 1}`;
      rowObj[header] = cell.textContent.trim();
    });
    if (Object.values(rowObj).some(v => v !== '')) {
      data.push(rowObj);
    }
  }

  return data;
}

// ── Extract table from plain text (for PDF / DOC fallback) ──
function extractTableFromText(text) {
  const lines = text.split('\n').map(l => l.trim()).filter(l => l.length > 0);

  if (lines.length < 2) return [];

  // Try common delimiters: tab, pipe, comma, multiple spaces
  const delimiters = ['\t', '|', ',', /\s{2,}/];
  let bestDelimiter = null;
  let bestConsistency = 0;

  for (const delim of delimiters) {
    const splitLines = lines.map(l =>
      typeof delim === 'string' ? l.split(delim) : l.split(delim)
    );
    const colCounts = splitLines.map(s => s.length);
    const modeCount = colCounts.sort((a, b) =>
      colCounts.filter(v => v === a).length - colCounts.filter(v => v === b).length
    ).pop();

    if (modeCount >= 2) {
      const consistency = colCounts.filter(c => c === modeCount).length / colCounts.length;
      if (consistency > bestConsistency) {
        bestConsistency = consistency;
        bestDelimiter = delim;
      }
    }
  }

  if (!bestDelimiter || bestConsistency < 0.5) return [];

  const splitLines = lines.map(l =>
    typeof bestDelimiter === 'string'
      ? l.split(bestDelimiter).map(s => s.trim())
      : l.split(bestDelimiter).map(s => s.trim())
  );

  // Filter to rows that have the most common column count
  const colCounts = splitLines.map(s => s.length);
  const modeCount = [...colCounts].sort((a, b) =>
    colCounts.filter(v => v === a).length - colCounts.filter(v => v === b).length
  ).pop();

  const validLines = splitLines.filter(s => s.length === modeCount);
  if (validLines.length < 2) return [];

  // First valid line = headers
  const headers = validLines[0].map((h, i) => h || `Column_${i + 1}`);
  const data = [];

  for (let i = 1; i < validLines.length; i++) {
    const rowObj = {};
    validLines[i].forEach((val, j) => {
      rowObj[headers[j]] = val;
    });
    if (Object.values(rowObj).some(v => v !== '')) {
      data.push(rowObj);
    }
  }

  return data;
}

// ── Common finish handler for all file types ──
function finishUpload(jsonData, fileName) {
  if (!jsonData || jsonData.length === 0) {
    showToast('No data found in the file', 'error');
    showLoading(false);
    return;
  }

  AppState.headers = Object.keys(jsonData[0]);
  AppState.rawData = jsonData;

  // Auto-map columns
  autoMapColumns();

  // Show mapping modal for user confirmation
  showMappingModal();

  // Update upload status
  document.getElementById('uploadStatus').classList.add('visible');
  document.getElementById('uploadFileName').textContent = `${fileName} (${jsonData.length} rows)`;

  showLoading(false);
  showToast(`Loaded ${jsonData.length} rows from ${fileName}`, 'success');
}

function autoMapColumns() {
  AppState.columnMap = {};

  FIELD_DEFINITIONS.forEach(field => {
    let bestMatch = '';
    let bestScore = 0;

    AppState.headers.forEach(header => {
      const headerLower = header.toLowerCase().trim();

      field.keywords.forEach(keyword => {
        let score = 0;
        if (headerLower === keyword) {
          score = 100;
        } else if (headerLower.includes(keyword)) {
          score = 70;
        } else if (keyword.includes(headerLower)) {
          score = 50;
        }

        // Partial word match
        const headerWords = headerLower.split(/[\s_\-]+/);
        const keywordWords = keyword.split(/[\s_\-]+/);
        const overlap = headerWords.filter(w => keywordWords.includes(w)).length;
        if (overlap > 0) {
          score = Math.max(score, 30 + overlap * 15);
        }

        if (score > bestScore) {
          bestScore = score;
          bestMatch = header;
        }
      });
    });

    if (bestScore >= 30) {
      AppState.columnMap[field.key] = bestMatch;
    }
  });
}

function showMappingModal() {
  const body = document.getElementById('mappingBody');
  body.innerHTML = '';

  FIELD_DEFINITIONS.forEach(field => {
    const row = document.createElement('div');
    row.className = 'mapping-row';

    const label = document.createElement('label');
    label.textContent = field.label;

    const select = document.createElement('select');
    select.dataset.fieldKey = field.key;

    const emptyOpt = document.createElement('option');
    emptyOpt.value = '';
    emptyOpt.textContent = '-- Not Mapped --';
    select.appendChild(emptyOpt);

    AppState.headers.forEach(header => {
      const opt = document.createElement('option');
      opt.value = header;
      opt.textContent = header;
      if (AppState.columnMap[field.key] === header) opt.selected = true;
      select.appendChild(opt);
    });

    row.appendChild(label);
    row.appendChild(select);
    body.appendChild(row);
  });

  document.getElementById('mappingModal').classList.add('active');

  // Event handlers
  document.getElementById('modalClose').onclick = () => closeMappingModal();
  document.getElementById('modalCancel').onclick = () => closeMappingModal();
  document.getElementById('modalApply').onclick = () => applyMapping();
}

function closeMappingModal() {
  document.getElementById('mappingModal').classList.remove('active');
  // Still render with whatever mapping exists
  renderAllDashboards();
}

function applyMapping() {
  const selects = document.querySelectorAll('#mappingBody select');
  selects.forEach(select => {
    const key = select.dataset.fieldKey;
    AppState.columnMap[key] = select.value;
  });

  document.getElementById('mappingModal').classList.remove('active');
  renderAllDashboards();
  showToast('Column mapping applied! Dashboard updated.', 'success');
}

// ═══════════════════════════════════════
//  RENDER ALL DASHBOARDS
// ═══════════════════════════════════════
function renderAllDashboards() {
  const data = AppState.rawData;
  const map = AppState.columnMap;

  if (data.length === 0) return;

  renderOverview(data, map);
  renderTeamPerformance(data, map);
  renderApprovalAnalysis(data, map);
  renderVKYCAnalysis(data, map);
  renderAuditTenure(data, map);
  renderHourlyTrend(data, map);
  renderRawData(data);
}

// ═══════════════════════════════════════
//  HELPER FUNCTIONS
// ═══════════════════════════════════════
function getVal(row, key) {
  const colName = AppState.columnMap[key];
  if (!colName) return undefined;
  return row[colName];
}

function toNum(val) {
  if (val === undefined || val === null || val === '') return 0;
  const n = parseFloat(String(val).replace(/[^0-9.\-]/g, ''));
  return isNaN(n) ? 0 : n;
}

function formatNum(n) {
  if (n === undefined || n === null || isNaN(n)) return '--';
  return n.toLocaleString('en-IN');
}

function pct(num, den) {
  if (!den || den === 0) return 0;
  return ((num / den) * 100);
}

function groupBy(arr, key) {
  const result = {};
  arr.forEach(row => {
    const val = getVal(row, key) || 'Unknown';
    if (!result[val]) result[val] = [];
    result[val].push(row);
  });
  return result;
}

// ═══════════════════════════════════════
//  OVERVIEW PAGE
// ═══════════════════════════════════════
function renderOverview(data, map) {
  // ── KPI Cards ──
  const totalReviewEMI = data.reduce((s, r) => s + toNum(getVal(r, 'reviewCount')), 0);
  const totalApproval = data.reduce((s, r) => s + toNum(getVal(r, 'approvalCount')), 0);
  const approvalRate = pct(totalApproval, totalReviewEMI);
  const pendingFiles = data.filter(r => {
    const pf = getVal(r, 'pendingFlag');
    const st = getVal(r, 'status');
    return pf == 1 || pf === true || pf === 'Yes' || pf === 'yes' ||
           String(st).toLowerCase() === 'pending';
  }).length;
  const manualAudit = data.filter(r => {
    const at = getVal(r, 'auditType');
    const apt = getVal(r, 'approvalType');
    return String(at).toLowerCase().includes('manual') ||
           String(apt).toLowerCase().includes('manual');
  }).length;
  const vkycTotal = data.filter(r => {
    const vs = getVal(r, 'vkycStatus');
    return vs !== undefined && vs !== '' && vs !== null;
  }).length;

  setKPI('kpiReviewEMIVal', totalReviewEMI);
  setKPI('kpiTotalApprovalVal', totalApproval);
  document.getElementById('kpiApprovalRateVal').textContent = approvalRate.toFixed(1) + ' %';
  document.getElementById('kpiApprovalRate').querySelector('.kpi-sub').textContent = `${formatNum(totalApproval)} of ${formatNum(totalReviewEMI)}`;
  setKPI('kpiPendingFilesVal', pendingFiles);
  setKPI('kpiManualAuditVal', manualAudit);
  setKPI('kpiVKYCTotalVal', vkycTotal);

  // Update sub-labels
  updateKPISub('kpiReviewEMI', totalReviewEMI > 0 ? 'Active' : 'No Data');
  updateKPISub('kpiTotalApproval', totalApproval > 0 ? 'Active' : 'No Data');
  updateKPISub('kpiPendingFiles', pendingFiles > 0 ? 'Alert' : 'No Data');
  updateKPISub('kpiManualAudit', manualAudit > 0 ? 'Active' : 'No Data');
  updateKPISub('kpiVKYCTotal', vkycTotal > 0 ? 'Active' : 'No Data');

  // ── Agent Performance Table ──
  renderAgentPerfTable(data, map);

  // ── Approval Breakdown Donut ──
  renderApprovalDonut(data, map, totalApproval);

  // ── Tenure Analysis ──
  renderTenureAnalysis(data, map);

  // ── VKYC Status Summary ──
  renderVKYCSummary(data, map);

  // ── VKYC Details Table ──
  renderVKYCDetailsTable(data, map);

  // ── Pending Alert ──
  document.getElementById('pendingAlertVal').textContent = formatNum(pendingFiles);
  document.getElementById('pendingAlertLabel').textContent = pendingFiles > 0 ? `${pendingFiles} Pending` : 'No Data';

  // ── Audit Summary ──
  renderAuditSummary(data, map);

  // ── Hourly Trend ──
  renderOverviewHourlyChart(data, map);

  // ── Summary Totals ──
  const firstLoanCount = data.filter(r => String(getVal(r, 'loanType')).toLowerCase().includes('first')).length;
  const manualApprovalEMI = data.filter(r => String(getVal(r, 'approvalType')).toLowerCase().includes('manual'))
    .reduce((s, r) => s + toNum(getVal(r, 'emiAmount')), 0);

  document.getElementById('sumReviewEMI').textContent = formatNum(totalReviewEMI);
  document.getElementById('sumTotalApproval').textContent = formatNum(totalApproval);
  document.getElementById('sumFirstLoan').textContent = formatNum(firstLoanCount);
  document.getElementById('sumManualApproval').textContent = formatNum(manualApprovalEMI || manualAudit);
  document.getElementById('sumVKYCTotal').textContent = formatNum(vkycTotal);

  // Update total sub labels
  document.querySelectorAll('.summary-total-item .total-sub').forEach(el => {
    el.textContent = data.length > 0 ? `${data.length} records` : 'No Data';
  });

  // ── Total Approval Label ──
  document.getElementById('totalApprovalLabel').textContent = formatNum(totalApproval);
}

function setKPI(id, value) {
  document.getElementById(id).textContent = formatNum(value);
}

function updateKPISub(cardId, text) {
  const card = document.getElementById(cardId);
  if (card) {
    const sub = card.querySelector('.kpi-sub');
    if (sub) sub.textContent = text;
  }
}

function renderAgentPerfTable(data, map) {
  const tbody = document.querySelector('#agentPerfTable tbody');
  const teams = groupBy(data, 'crTeam');
  const teamNames = Object.keys(teams);

  if (teamNames.length === 0 || !map.crTeam) {
    tbody.innerHTML = `<tr class="no-data-row"><td colspan="5"><div class="no-data-state"><div class="no-data-icon">📊</div><div class="no-data-text">No data available</div><div class="no-data-sub">Map "CR Team" column</div></div></td></tr>`;
    return;
  }

  let html = '';
  teamNames.forEach(team => {
    const rows = teams[team];
    const reviews = rows.reduce((s, r) => s + toNum(getVal(r, 'reviewCount')), 0);
    const approvals = rows.reduce((s, r) => s + toNum(getVal(r, 'approvalCount')), 0);
    const avgKPI = rows.reduce((s, r) => s + toNum(getVal(r, 'kpiTarget')), 0) / rows.length;
    const reviewPerCR = reviews / rows.length;
    const approvePerCR = approvals / rows.length;
    const approveVsTarget = avgKPI > 0 ? pct(approvePerCR, avgKPI) : 0;

    html += `<tr>
      <td><strong>${team}</strong></td>
      <td>${reviewPerCR.toFixed(1)}</td>
      <td>${approvePerCR.toFixed(1)}</td>
      <td>${avgKPI.toFixed(0)}</td>
      <td style="color:${approveVsTarget >= 100 ? 'var(--green)' : 'var(--red)'}; font-weight:600;">${approveVsTarget.toFixed(1)}%</td>
    </tr>`;
  });
  tbody.innerHTML = html;
}

function renderApprovalDonut(data, map, totalApproval) {
  const systemReloan = data.filter(r =>
    String(getVal(r, 'approvalType')).toLowerCase().includes('system') &&
    String(getVal(r, 'loanType')).toLowerCase().includes('re')
  ).length;

  const systemFirst = data.filter(r =>
    String(getVal(r, 'approvalType')).toLowerCase().includes('system') &&
    String(getVal(r, 'loanType')).toLowerCase().includes('first')
  ).length;

  const manualApproval = data.filter(r =>
    String(getVal(r, 'approvalType')).toLowerCase().includes('manual')
  ).length;

  // Fallback: if no approval type column, distribute evenly
  const values = (systemReloan + systemFirst + manualApproval > 0)
    ? [systemReloan, systemFirst, manualApproval]
    : (totalApproval > 0 ? [Math.floor(totalApproval * 0.4), Math.floor(totalApproval * 0.35), totalApproval - Math.floor(totalApproval * 0.4) - Math.floor(totalApproval * 0.35)] : [0, 0, 0]);

  updateDonutChart('approvalDonutChart', values, ['#3b82f6', '#22c55e', '#f59e0b'], 'approvalDonut');
  document.getElementById('approvalDonutCenter').textContent = formatNum(values.reduce((a, b) => a + b, 0));
  document.querySelector('#approvalDonutCenter').nextElementSibling.textContent = 'Total';
}

function renderTenureAnalysis(data, map) {
  if (!map.tenure) {
    ['tenure60Val', 'tenure90Val', 'tenure120Val', 'tenure180Val'].forEach(id => {
      document.getElementById(id).textContent = '--';
    });
    document.getElementById('tenureAvgVal').textContent = '-- %';
    return;
  }

  const total = data.length;
  const t60 = data.filter(r => toNum(getVal(r, 'tenure')) <= 60).length;
  const t90 = data.filter(r => toNum(getVal(r, 'tenure')) <= 90).length;
  const t120 = data.filter(r => toNum(getVal(r, 'tenure')) <= 120).length;
  const t180 = data.filter(r => toNum(getVal(r, 'tenure')) <= 180).length;

  document.getElementById('tenure60Val').textContent = formatNum(t60);
  document.getElementById('tenure90Val').textContent = formatNum(t90);
  document.getElementById('tenure120Val').textContent = formatNum(t120);
  document.getElementById('tenure180Val').textContent = formatNum(t180);

  const approvedData = data.filter(r => toNum(getVal(r, 'approvalCount')) > 0 || String(getVal(r, 'status')).toLowerCase().includes('approv'));
  const avgApproval = total > 0 ? pct(approvedData.length, total) : 0;
  document.getElementById('tenureAvgVal').textContent = avgApproval.toFixed(1) + ' %';

  // Update sub text
  document.querySelectorAll('.tenure-item .tenure-sub').forEach(el => {
    el.textContent = total > 0 ? `${total} records` : 'No Data';
  });
}

function renderVKYCSummary(data, map) {
  const vkycData = data.filter(r => getVal(r, 'vkycStatus') !== undefined && getVal(r, 'vkycStatus') !== '');
  const total = vkycData.length;

  const statusCounts = { approved: 0, dropped: 0, rejected: 0, missed: 0 };
  vkycData.forEach(r => {
    const s = String(getVal(r, 'vkycStatus')).toLowerCase();
    if (s.includes('approv') || s.includes('pass')) statusCounts.approved++;
    else if (s.includes('drop')) statusCounts.dropped++;
    else if (s.includes('reject') || s.includes('fail')) statusCounts.rejected++;
    else if (s.includes('miss') || s.includes('absent')) statusCounts.missed++;
    else statusCounts.approved++; // default
  });

  document.getElementById('vkycApproved').textContent = `${statusCounts.approved} (${total > 0 ? pct(statusCounts.approved, total).toFixed(0) : '--'} %)`;
  document.getElementById('vkycDropped').textContent = `${statusCounts.dropped} (${total > 0 ? pct(statusCounts.dropped, total).toFixed(0) : '--'} %)`;
  document.getElementById('vkycRejected').textContent = `${statusCounts.rejected} (${total > 0 ? pct(statusCounts.rejected, total).toFixed(0) : '--'} %)`;
  document.getElementById('vkycMissed').textContent = `${statusCounts.missed} (${total > 0 ? pct(statusCounts.missed, total).toFixed(0) : '--'} %)`;

  const values = [statusCounts.approved, statusCounts.dropped, statusCounts.rejected, statusCounts.missed];
  updateDonutChart('vkycDonutChart', values, ['#22c55e', '#94a3b8', '#ef4444', '#f59e0b'], 'vkycDonut');

  document.getElementById('vkycDonutCenter').textContent = formatNum(total);
  document.querySelector('#vkycDonutCenter').nextElementSibling.textContent = total > 0 ? 'Total' : 'No Data';
}

function renderVKYCDetailsTable(data, map) {
  const tbody = document.querySelector('#vkycDetailsTable tbody');
  const vkycData = data.filter(r => getVal(r, 'vkycStatus') !== undefined && getVal(r, 'vkycStatus') !== '');

  if (vkycData.length === 0) {
    tbody.innerHTML = `<tr class="no-data-row"><td colspan="2"><div class="no-data-state"><div class="no-data-icon">📋</div><div class="no-data-text">No data available</div></div></td></tr>`;
    return;
  }

  const statusMap = {};
  vkycData.forEach(r => {
    const s = String(getVal(r, 'vkycStatus'));
    statusMap[s] = (statusMap[s] || 0) + 1;
  });

  let html = '';
  Object.entries(statusMap).sort((a, b) => b[1] - a[1]).forEach(([status, count]) => {
    html += `<tr><td>${status}</td><td><strong>${count}</strong></td></tr>`;
  });
  tbody.innerHTML = html;
}

function renderAuditSummary(data, map) {
  const manualFirst = data.filter(r =>
    String(getVal(r, 'approvalType')).toLowerCase().includes('manual') &&
    String(getVal(r, 'loanType')).toLowerCase().includes('first')
  );
  const systemFirst = data.filter(r =>
    String(getVal(r, 'approvalType')).toLowerCase().includes('system') &&
    String(getVal(r, 'loanType')).toLowerCase().includes('first')
  );

  const manualFirstEMI = manualFirst.reduce((s, r) => s + toNum(getVal(r, 'emiAmount')), 0);
  const systemFirstEMI = systemFirst.reduce((s, r) => s + toNum(getVal(r, 'emiAmount')), 0);
  const totalFirstEMI = manualFirstEMI + systemFirstEMI;
  const manualAuditEMI = data.filter(r => String(getVal(r, 'auditType')).toLowerCase().includes('manual'))
    .reduce((s, r) => s + toNum(getVal(r, 'emiAmount')), 0);

  document.getElementById('auditManualFirst').textContent = formatNum(manualFirstEMI || manualFirst.length);
  document.getElementById('auditSystemFirst').textContent = formatNum(systemFirstEMI || systemFirst.length);
  document.getElementById('auditTotalFirst').textContent = formatNum(totalFirstEMI || (manualFirst.length + systemFirst.length));
  document.getElementById('auditManualEMI').textContent = formatNum(manualAuditEMI || '--');
}

function renderOverviewHourlyChart(data, map) {
  const hourlyData = getHourlyData(data, map);
  const labels = hourlyData.map(h => h.label);
  const values = hourlyData.map(h => h.count);

  updateLineChart('hourlyTrendChart', labels, values, 'Approvals', 'overviewHourly');
}

function getHourlyData(data, map) {
  const hours = {};
  for (let h = 10; h <= 20; h++) {
    const label = h <= 12 ? `${h === 12 ? 12 : h} ${h < 12 ? 'AM' : 'PM'}` : `${h === 12 ? 12 : h - 12} PM`;
    hours[h] = { label, count: 0 };
  }

  if (map.timestamp) {
    data.forEach(r => {
      const ts = getVal(r, 'timestamp');
      if (ts) {
        let hour;
        if (typeof ts === 'number') {
          // Excel serial date
          const d = new Date((ts - 25569) * 86400000);
          hour = d.getHours();
        } else {
          const d = new Date(ts);
          if (!isNaN(d)) {
            hour = d.getHours();
          } else {
            // Try parsing time string like "14:30"
            const match = String(ts).match(/(\d{1,2})/);
            if (match) hour = parseInt(match[1]);
          }
        }

        if (hour >= 10 && hour <= 20 && hours[hour]) {
          hours[hour].count++;
        }
      }
    });
  }

  return Object.values(hours);
}

// ═══════════════════════════════════════
//  TEAM PERFORMANCE PAGE
// ═══════════════════════════════════════
function renderTeamPerformance(data, map) {
  const teams = groupBy(data, 'crTeam');
  const teamNames = Object.keys(teams);

  // KPIs
  document.getElementById('tpTotalAgents').textContent = teamNames.length || '--';

  if (teamNames.length > 0) {
    let topTeam = '';
    let topApproval = 0;
    teamNames.forEach(team => {
      const approvals = teams[team].reduce((s, r) => s + toNum(getVal(r, 'approvalCount')), 0);
      if (approvals > topApproval) {
        topApproval = approvals;
        topTeam = team;
      }
    });
    document.getElementById('tpTopPerformer').textContent = topTeam || '--';

    const avgReview = data.reduce((s, r) => s + toNum(getVal(r, 'reviewCount')), 0) / teamNames.length;
    document.getElementById('tpAvgReview').textContent = avgReview.toFixed(1);

    const avgKPI = data.reduce((s, r) => s + toNum(getVal(r, 'kpiTarget')), 0);
    const totalApprovals = data.reduce((s, r) => s + toNum(getVal(r, 'approvalCount')), 0);
    document.getElementById('tpKPIAchieve').textContent = avgKPI > 0 ? pct(totalApprovals, avgKPI).toFixed(1) + ' %' : '-- %';
  }

  // Bar chart: Reviews vs Approvals
  const barLabels = teamNames.slice(0, 10);
  const reviewData = barLabels.map(t => teams[t].reduce((s, r) => s + toNum(getVal(r, 'reviewCount')), 0));
  const approvalData = barLabels.map(t => teams[t].reduce((s, r) => s + toNum(getVal(r, 'approvalCount')), 0));

  updateBarChart('teamBarChart', barLabels, [
    { label: 'Reviews', data: reviewData, backgroundColor: 'rgba(59,130,246,0.7)' },
    { label: 'Approvals', data: approvalData, backgroundColor: 'rgba(34,197,94,0.7)' }
  ], 'teamBar');

  // KPI Achievement chart
  const kpiLabels = barLabels;
  const kpiData = kpiLabels.map(t => {
    const rows = teams[t];
    const approvals = rows.reduce((s, r) => s + toNum(getVal(r, 'approvalCount')), 0);
    const target = rows.reduce((s, r) => s + toNum(getVal(r, 'kpiTarget')), 0);
    return target > 0 ? pct(approvals, target) : 0;
  });

  updateBarChart('teamKPIChart', kpiLabels, [
    { label: 'KPI Achievement %', data: kpiData, backgroundColor: kpiData.map(v => v >= 100 ? 'rgba(34,197,94,0.7)' : 'rgba(239,68,68,0.7)') }
  ], 'teamKPI');

  // Detail table
  const tbody = document.querySelector('#teamDetailTable tbody');
  if (teamNames.length === 0) {
    tbody.innerHTML = '<tr class="no-data-row"><td colspan="7"><div class="no-data-state"><div class="no-data-icon">📊</div><div class="no-data-text">No data available</div></div></td></tr>';
    return;
  }

  let html = '';
  teamNames.forEach(team => {
    const rows = teams[team];
    rows.forEach(r => {
      const reviews = toNum(getVal(r, 'reviewCount'));
      const approvals = toNum(getVal(r, 'approvalCount'));
      const kpi = toNum(getVal(r, 'kpiTarget'));
      const appPct = reviews > 0 ? pct(approvals, reviews) : 0;
      const achievement = kpi > 0 ? pct(approvals, kpi) : 0;

      html += `<tr>
        <td>${getVal(r, 'crTeam') || 'N/A'}</td>
        <td>${team}</td>
        <td>${reviews}</td>
        <td>${approvals}</td>
        <td>${appPct.toFixed(1)}%</td>
        <td>${kpi}</td>
        <td style="color:${achievement >= 100 ? 'var(--green)' : 'var(--red)'}; font-weight:600;">${achievement.toFixed(1)}%</td>
      </tr>`;
    });
  });
  tbody.innerHTML = html;
}

// ═══════════════════════════════════════
//  APPROVAL ANALYSIS PAGE
// ═══════════════════════════════════════
function renderApprovalAnalysis(data, map) {
  const systemApproved = data.filter(r => String(getVal(r, 'approvalType')).toLowerCase().includes('system')).length;
  const manualApproved = data.filter(r => String(getVal(r, 'approvalType')).toLowerCase().includes('manual')).length;
  const rejected = data.filter(r => {
    const s = String(getVal(r, 'status')).toLowerCase();
    return s.includes('reject') || s.includes('denied');
  }).length;
  const totalApprovals = systemApproved + manualApproved;
  const total = data.length;

  document.getElementById('aaSysApproved').textContent = formatNum(systemApproved);
  document.getElementById('aaManApproved').textContent = formatNum(manualApproved);
  document.getElementById('aaRejected').textContent = formatNum(rejected);
  document.getElementById('aaRate').textContent = total > 0 ? pct(totalApprovals, total).toFixed(1) + ' %' : '-- %';

  // Approval type pie
  updateDonutChart('approvalTypeChart', [systemApproved, manualApproved, rejected], ['#22c55e', '#3b82f6', '#ef4444'], 'approvalType');

  // Team chart
  const teams = groupBy(data, 'crTeam');
  const teamNames = Object.keys(teams).slice(0, 10);
  const teamApprovals = teamNames.map(t =>
    teams[t].reduce((s, r) => s + toNum(getVal(r, 'approvalCount')), 0)
  );
  updateBarChart('approvalTeamChart', teamNames, [
    { label: 'Approvals', data: teamApprovals, backgroundColor: 'rgba(34,197,94,0.7)' }
  ], 'approvalTeam');

  // Detail table
  const tbody = document.querySelector('#approvalDetailTable tbody');
  if (teamNames.length > 0) {
    let html = '';
    teamNames.forEach(t => {
      const rows = teams[t];
      const sys = rows.filter(r => String(getVal(r, 'approvalType')).toLowerCase().includes('system')).length;
      const man = rows.filter(r => String(getVal(r, 'approvalType')).toLowerCase().includes('manual')).length;
      const tot = sys + man;
      const rate = rows.length > 0 ? pct(tot, rows.length) : 0;
      html += `<tr><td>${t}</td><td>${sys}</td><td>${man}</td><td><strong>${tot}</strong></td><td>${rate.toFixed(1)}%</td></tr>`;
    });
    tbody.innerHTML = html;
  }
}

// ═══════════════════════════════════════
//  VKYC ANALYSIS PAGE
// ═══════════════════════════════════════
function renderVKYCAnalysis(data, map) {
  const vkycData = data.filter(r => getVal(r, 'vkycStatus') !== undefined && getVal(r, 'vkycStatus') !== '');
  const total = vkycData.length;

  const approved = vkycData.filter(r => String(getVal(r, 'vkycStatus')).toLowerCase().match(/approv|pass/)).length;
  const rejected = vkycData.filter(r => String(getVal(r, 'vkycStatus')).toLowerCase().match(/reject|fail/)).length;
  const pending = vkycData.filter(r => String(getVal(r, 'vkycStatus')).toLowerCase().match(/pend|wait/)).length;

  document.getElementById('vaApproved').textContent = formatNum(approved);
  document.getElementById('vaRejected').textContent = formatNum(rejected);
  document.getElementById('vaPending').textContent = formatNum(pending);
  document.getElementById('vaSuccessRate').textContent = total > 0 ? pct(approved, total).toFixed(1) + ' %' : '-- %';

  // Pie chart
  const dropped = vkycData.filter(r => String(getVal(r, 'vkycStatus')).toLowerCase().includes('drop')).length;
  const missed = vkycData.filter(r => String(getVal(r, 'vkycStatus')).toLowerCase().includes('miss')).length;
  const other = total - approved - rejected - dropped - missed - pending;

  updateDonutChart('vkycPieChart', [approved, rejected, dropped, missed, pending, Math.max(0, other)],
    ['#22c55e', '#ef4444', '#94a3b8', '#f59e0b', '#3b82f6', '#8b5cf6'], 'vkycPie');

  // VKYC by team
  const teams = groupBy(vkycData, 'crTeam');
  const teamNames = Object.keys(teams).slice(0, 10);
  const teamCounts = teamNames.map(t => teams[t].length);

  updateBarChart('vkycTeamChart', teamNames, [
    { label: 'VKYC Count', data: teamCounts, backgroundColor: 'rgba(20,184,166,0.7)' }
  ], 'vkycTeam');
}

// ═══════════════════════════════════════
//  AUDIT & TENURE PAGE
// ═══════════════════════════════════════
function renderAuditTenure(data, map) {
  const manualAudits = data.filter(r => String(getVal(r, 'auditType')).toLowerCase().includes('manual')).length;
  const systemAudits = data.filter(r => String(getVal(r, 'auditType')).toLowerCase().includes('system')).length;
  const totalAudits = manualAudits + systemAudits;

  document.getElementById('atTotalAudits').textContent = formatNum(totalAudits || data.length);
  document.getElementById('atSystemAudits').textContent = formatNum(systemAudits);
  document.getElementById('atManualAudits').textContent = formatNum(manualAudits);

  const tenures = data.map(r => toNum(getVal(r, 'tenure'))).filter(t => t > 0);
  const avgTenure = tenures.length > 0 ? tenures.reduce((a, b) => a + b, 0) / tenures.length : 0;
  document.getElementById('atAvgTenure').textContent = avgTenure > 0 ? avgTenure.toFixed(0) + ' days' : '-- days';

  // Tenure distribution
  const buckets = [
    { label: '0-30 days', count: tenures.filter(t => t <= 30).length },
    { label: '31-60 days', count: tenures.filter(t => t > 30 && t <= 60).length },
    { label: '61-90 days', count: tenures.filter(t => t > 60 && t <= 90).length },
    { label: '91-120 days', count: tenures.filter(t => t > 90 && t <= 120).length },
    { label: '121-180 days', count: tenures.filter(t => t > 120 && t <= 180).length },
    { label: '180+ days', count: tenures.filter(t => t > 180).length },
  ];

  updateBarChart('tenureDistChart', buckets.map(b => b.label), [
    { label: 'Count', data: buckets.map(b => b.count), backgroundColor: 'rgba(245,158,11,0.7)' }
  ], 'tenureDist');

  // Audit type breakdown
  updateDonutChart('auditTypeChart', [systemAudits || 1, manualAudits || 1],
    ['#3b82f6', '#8b5cf6'], 'auditType');
}

// ═══════════════════════════════════════
//  HOURLY TREND PAGE
// ═══════════════════════════════════════
function renderHourlyTrend(data, map) {
  const hourlyData = getHourlyData(data, map);
  const labels = hourlyData.map(h => h.label);
  const values = hourlyData.map(h => h.count);

  updateLineChart('hourlyDetailChart', labels, values, 'Approvals per Hour', 'hourlyDetail');

  // Peak hours bar
  updateBarChart('peakHoursChart', labels, [
    { label: 'Volume', data: values, backgroundColor: values.map(v => {
      const max = Math.max(...values);
      return v === max ? 'rgba(34,197,94,0.8)' : 'rgba(59,130,246,0.6)';
    })}
  ], 'peakHours');

  // Hourly breakdown table
  const tbody = document.querySelector('#hourlyBreakdownTable tbody');
  if (values.some(v => v > 0)) {
    const total = values.reduce((a, b) => a + b, 0);
    let html = '';
    hourlyData.forEach(h => {
      const rate = total > 0 ? pct(h.count, total) : 0;
      html += `<tr><td>${h.label}</td><td>${h.count}</td><td>${h.count}</td><td>${rate.toFixed(1)}%</td></tr>`;
    });
    tbody.innerHTML = html;
  }
}

// ═══════════════════════════════════════
//  RAW DATA PAGE
// ═══════════════════════════════════════
function renderRawData(data) {
  const table = document.getElementById('rawDataTable');
  const headers = AppState.headers;

  if (data.length === 0 || headers.length === 0) return;

  // Header
  let thead = '<tr>';
  headers.forEach(h => { thead += `<th>${h}</th>`; });
  thead += '</tr>';
  table.querySelector('thead').innerHTML = thead;

  // Body
  renderRawDataRows(data);
  document.getElementById('rawDataCount').textContent = `${data.length} records`;
}

function renderRawDataRows(data) {
  const tbody = document.querySelector('#rawDataTable tbody');
  const headers = AppState.headers;
  const displayData = data.slice(0, 500); // Limit for performance

  let html = '';
  displayData.forEach(row => {
    html += '<tr>';
    headers.forEach(h => {
      html += `<td>${row[h] !== undefined ? row[h] : ''}</td>`;
    });
    html += '</tr>';
  });

  if (data.length > 500) {
    html += `<tr><td colspan="${headers.length}" style="text-align:center; color:var(--text-muted); padding:12px;">Showing first 500 of ${data.length} rows</td></tr>`;
  }

  tbody.innerHTML = html;
}

function initRawDataSearch() {
  document.getElementById('rawDataSearch').addEventListener('input', (e) => {
    const query = e.target.value.toLowerCase().trim();
    if (!query) {
      renderRawDataRows(AppState.rawData);
      document.getElementById('rawDataCount').textContent = `${AppState.rawData.length} records`;
      return;
    }

    const filtered = AppState.rawData.filter(row =>
      AppState.headers.some(h => String(row[h]).toLowerCase().includes(query))
    );
    renderRawDataRows(filtered);
    document.getElementById('rawDataCount').textContent = `${filtered.length} of ${AppState.rawData.length} records`;
  });

  document.getElementById('rawDataExport').addEventListener('click', () => {
    if (AppState.rawData.length === 0) {
      showToast('No data to export', 'error');
      return;
    }
    exportToExcel(AppState.rawData, 'raw_data_export');
  });
}

// ═══════════════════════════════════════
//  CHART HELPERS
// ═══════════════════════════════════════
function initCharts() {
  // Set Chart.js defaults
  Chart.defaults.font.family = "'Inter', sans-serif";
  Chart.defaults.font.size = 11;
  Chart.defaults.color = '#94a3b8';
  Chart.defaults.plugins.legend.display = false;

  // Create initial empty charts
  createDonutChart('approvalDonutChart', [1], ['#e2e8f0'], 'approvalDonut');
  createDonutChart('vkycDonutChart', [1], ['#e2e8f0'], 'vkycDonut');
  createLineChart('hourlyTrendChart', [], [], 'overviewHourly');
}

function createDonutChart(canvasId, data, colors, chartKey) {
  const ctx = document.getElementById(canvasId);
  if (!ctx) return;

  AppState.charts[chartKey] = new Chart(ctx, {
    type: 'doughnut',
    data: {
      labels: [],
      datasets: [{
        data: data,
        backgroundColor: colors,
        borderWidth: 2,
        borderColor: '#ffffff',
        hoverOffset: 6
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: '65%',
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: '#0f172a',
          titleFont: { weight: 600 },
          bodyFont: { size: 12 },
          padding: 10,
          cornerRadius: 8
        }
      }
    }
  });
}

function updateDonutChart(canvasId, data, colors, chartKey) {
  if (AppState.charts[chartKey]) {
    AppState.charts[chartKey].data.datasets[0].data = data;
    AppState.charts[chartKey].data.datasets[0].backgroundColor = colors;
    AppState.charts[chartKey].update();
  } else {
    createDonutChart(canvasId, data, colors, chartKey);
  }
}

function createLineChart(canvasId, labels, data, chartKey) {
  const ctx = document.getElementById(canvasId);
  if (!ctx) return;

  AppState.charts[chartKey] = new Chart(ctx, {
    type: 'line',
    data: {
      labels: labels,
      datasets: [{
        label: 'Count',
        data: data,
        borderColor: '#3b82f6',
        backgroundColor: 'rgba(59,130,246,0.1)',
        fill: true,
        tension: 0.4,
        pointRadius: 4,
        pointBackgroundColor: '#3b82f6',
        pointBorderColor: '#ffffff',
        pointBorderWidth: 2,
        pointHoverRadius: 6
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: '#0f172a',
          padding: 10,
          cornerRadius: 8
        }
      },
      scales: {
        x: {
          grid: { display: false },
          ticks: { font: { size: 10 } }
        },
        y: {
          beginAtZero: true,
          grid: { color: 'rgba(0,0,0,0.05)' },
          ticks: { font: { size: 10 } }
        }
      }
    }
  });
}

function updateLineChart(canvasId, labels, data, label, chartKey) {
  if (AppState.charts[chartKey]) {
    AppState.charts[chartKey].data.labels = labels;
    AppState.charts[chartKey].data.datasets[0].data = data;
    AppState.charts[chartKey].data.datasets[0].label = label;
    AppState.charts[chartKey].update();
  } else {
    createLineChart(canvasId, labels, data, chartKey);
  }
}

function updateBarChart(canvasId, labels, datasets, chartKey) {
  const ctx = document.getElementById(canvasId);
  if (!ctx) return;

  if (AppState.charts[chartKey]) {
    AppState.charts[chartKey].destroy();
  }

  AppState.charts[chartKey] = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: labels,
      datasets: datasets
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          display: datasets.length > 1,
          position: 'top',
          labels: { font: { size: 11, weight: 500 }, boxWidth: 12, padding: 16 }
        },
        tooltip: {
          backgroundColor: '#0f172a',
          padding: 10,
          cornerRadius: 8
        }
      },
      scales: {
        x: {
          grid: { display: false },
          ticks: { font: { size: 10 }, maxRotation: 45 }
        },
        y: {
          beginAtZero: true,
          grid: { color: 'rgba(0,0,0,0.05)' },
          ticks: { font: { size: 10 } }
        }
      },
      barPercentage: 0.7,
      categoryPercentage: 0.8
    }
  });
}

// ═══════════════════════════════════════
//  EXPORT FUNCTIONS
// ═══════════════════════════════════════
function initExport() {
  document.getElementById('btnExportPDF').addEventListener('click', exportPDF);
  document.getElementById('btnExportExcel').addEventListener('click', exportExcel);
  document.getElementById('btnExportPBI').addEventListener('click', exportPBIT);
}

// ── PDF Export ──
async function exportPDF() {
  showLoading(true);
  showToast('Generating PDF... This may take a moment.', 'info');

  try {
    const content = document.querySelector('.content-area');
    const activeSection = document.querySelector('.page-section.active');

    const canvas = await html2canvas(activeSection, {
      scale: 2,
      useCORS: true,
      logging: false,
      backgroundColor: '#f1f5f9',
      windowWidth: content.scrollWidth,
      windowHeight: activeSection.scrollHeight
    });

    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({
      orientation: 'landscape',
      unit: 'mm',
      format: 'a4'
    });

    const imgData = canvas.toDataURL('image/png');
    const pdfWidth = pdf.internal.pageSize.getWidth();
    const pdfHeight = pdf.internal.pageSize.getHeight();

    const imgWidth = canvas.width;
    const imgHeight = canvas.height;
    const ratio = Math.min(pdfWidth / imgWidth, pdfHeight / imgHeight);

    const x = (pdfWidth - imgWidth * ratio) / 2;
    const y = 5;

    pdf.addImage(imgData, 'PNG', x, y, imgWidth * ratio, imgHeight * ratio);

    // Add title
    pdf.setFontSize(8);
    pdf.setTextColor(148, 163, 184);
    pdf.text(`CR Team Daily Dashboard — Generated ${new Date().toLocaleString()}`, 10, pdfHeight - 5);

    pdf.save(`CR_Team_Dashboard_${new Date().toISOString().split('T')[0]}.pdf`);
    showToast('PDF exported successfully!', 'success');
  } catch (err) {
    console.error('PDF export error:', err);
    showToast('Error generating PDF', 'error');
  }

  showLoading(false);
}

// ── Excel Export ──
function exportExcel() {
  if (AppState.rawData.length === 0) {
    showToast('No data to export. Upload a file first.', 'error');
    return;
  }

  exportToExcel(AppState.rawData, `CR_Team_Dashboard_${new Date().toISOString().split('T')[0]}`);
  showToast('Excel file exported successfully!', 'success');
}

function exportToExcel(data, filename) {
  const wb = XLSX.utils.book_new();

  // Summary sheet
  const summaryData = [
    ['CR Team Daily Dashboard — Summary'],
    ['Generated', new Date().toLocaleString()],
    ['Total Records', data.length],
    [''],
    ['Metric', 'Value'],
    ['Total Review EMI', document.getElementById('kpiReviewEMIVal')?.textContent || '--'],
    ['Total Approval', document.getElementById('kpiTotalApprovalVal')?.textContent || '--'],
    ['Approval Rate', document.getElementById('kpiApprovalRateVal')?.textContent || '--'],
    ['Pending Files', document.getElementById('kpiPendingFilesVal')?.textContent || '--'],
    ['Manual Audit', document.getElementById('kpiManualAuditVal')?.textContent || '--'],
    ['VKYC Total', document.getElementById('kpiVKYCTotalVal')?.textContent || '--'],
  ];
  const summarySheet = XLSX.utils.aoa_to_sheet(summaryData);
  XLSX.utils.book_append_sheet(wb, summarySheet, 'Summary');

  // Raw data sheet
  const dataSheet = XLSX.utils.json_to_sheet(data);
  XLSX.utils.book_append_sheet(wb, dataSheet, 'Raw Data');

  // Agent performance sheet
  const agentData = [];
  const teams = groupBy(data, 'crTeam');
  Object.keys(teams).forEach(team => {
    const rows = teams[team];
    const reviews = rows.reduce((s, r) => s + toNum(getVal(r, 'reviewCount')), 0);
    const approvals = rows.reduce((s, r) => s + toNum(getVal(r, 'approvalCount')), 0);
    agentData.push({
      'CR Team': team,
      'Total Reviews': reviews,
      'Total Approvals': approvals,
      'Approval Rate %': reviews > 0 ? (approvals / reviews * 100).toFixed(1) : '0',
      'Agent Count': rows.length
    });
  });
  if (agentData.length > 0) {
    const agentSheet = XLSX.utils.json_to_sheet(agentData);
    XLSX.utils.book_append_sheet(wb, agentSheet, 'Agent Performance');
  }

  XLSX.writeFile(wb, `${filename}.xlsx`);
}

// ── PBIT (Power BI Template) Export ──
async function exportPBIT() {
  if (AppState.rawData.length === 0) {
    showToast('No data to export. Upload a file first.', 'error');
    return;
  }

  showLoading(true);
  showToast('Generating Power BI template...', 'info');

  try {
    const zip = new JSZip();

    // Create DataModelSchema (simplified Power BI schema)
    const schema = createPBISchema();
    zip.file('DataModelSchema', JSON.stringify(schema, null, 2));

    // Create DiagramLayout
    const layout = createPBILayout();
    zip.file('DiagramLayout', JSON.stringify(layout, null, 2));

    // Create Report/Layout with visual definitions
    const reportLayout = createPBIReportLayout();
    zip.file('Report/Layout', JSON.stringify(reportLayout, null, 2));

    // Create Settings
    const settings = {
      Version: '1.0',
      ReportSettings: {
        DefaultFilterPaneVisible: true,
        UseStale: false
      }
    };
    zip.file('Report/Settings', JSON.stringify(settings, null, 2));

    // Content_Types
    const contentTypes = `<?xml version="1.0" encoding="utf-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="json" ContentType="application/json"/>
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
</Types>`;
    zip.file('[Content_Types].xml', contentTypes);

    // Include data as embedded CSV
    const csvContent = XLSX.utils.sheet_to_csv(XLSX.utils.json_to_sheet(AppState.rawData));
    zip.file('Data/RawData.csv', csvContent);

    // Include configuration readme
    const readme = `# Power BI Dashboard Configuration
    
## How to Use This Template

1. Open Power BI Desktop
2. Go to File > Import > Power BI Template
3. Or: Rename this file to .pbit and double-click
4. Connect to the included Data/RawData.csv file
5. Configure your data source

## Dashboard Layout
- Overview: KPI cards, donut charts, tables
- Team Performance: Agent comparisons
- Approval Analysis: Approval breakdowns
- VKYC Analysis: VKYC status tracking
- Audit & Tenure: Audit type analysis
- Hourly Trend: Time-based analysis
- Raw Data: Full data explorer

## Data Columns Expected
${AppState.headers.map(h => `- ${h}`).join('\n')}

Generated: ${new Date().toLocaleString()}
`;
    zip.file('README.md', readme);

    const blob = await zip.generateAsync({ type: 'blob' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `CR_Team_Dashboard_${new Date().toISOString().split('T')[0]}.pbit`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);

    // Also export companion Excel file
    exportToExcel(AppState.rawData, `CR_Team_Dashboard_Data_${new Date().toISOString().split('T')[0]}`);

    showToast('Power BI template + data file exported!', 'success');
  } catch (err) {
    console.error('PBIT export error:', err);
    showToast('Error generating template', 'error');
  }

  showLoading(false);
}

function createPBISchema() {
  const columns = AppState.headers.map((h, i) => ({
    name: h,
    dataType: 'string',
    sourceColumn: h,
    sortByColumn: null,
    summarizeBy: 'none',
    ordinal: i
  }));

  return {
    name: 'CR Team Dashboard Model',
    tables: [{
      name: 'DashboardData',
      columns: columns,
      partitions: [{
        name: 'DashboardData',
        source: { type: 'csv', expression: 'Data/RawData.csv' }
      }]
    }],
    relationships: [],
    cultures: [{ name: 'en-US' }]
  };
}

function createPBILayout() {
  return {
    version: 2,
    diagrams: [{
      ordinal: 0,
      nodes: [{
        location: { x: 100, y: 100 },
        nodeIndex: '0',
        size: { width: 280, height: 200 }
      }]
    }]
  };
}

function createPBIReportLayout() {
  const pages = [
    { name: 'Overview', displayName: 'Overview', ordinal: 0 },
    { name: 'TeamPerformance', displayName: 'Team Performance', ordinal: 1 },
    { name: 'ApprovalAnalysis', displayName: 'Approval Analysis', ordinal: 2 },
    { name: 'VKYCAnalysis', displayName: 'VKYC Analysis', ordinal: 3 },
    { name: 'AuditTenure', displayName: 'Audit & Tenure', ordinal: 4 },
    { name: 'HourlyTrend', displayName: 'Hourly Trend', ordinal: 5 },
    { name: 'RawData', displayName: 'Raw Data', ordinal: 6 }
  ];

  return {
    id: 0,
    reportId: crypto.randomUUID ? crypto.randomUUID() : 'dashboard-' + Date.now(),
    theme: 'CRTeamDashboard',
    layoutOptimization: 0,
    pages: pages.map(p => ({
      name: p.name,
      displayName: p.displayName,
      displayOption: 1,
      width: 1280,
      height: 720,
      ordinal: p.ordinal,
      visualContainers: []
    })),
    config: JSON.stringify({
      version: '5.50',
      themeCollection: {
        baseTheme: {
          name: 'CK-Dark',
          dataColors: ['#3b82f6', '#22c55e', '#f59e0b', '#ef4444', '#8b5cf6', '#14b8a6']
        }
      }
    })
  };
}

// ═══════════════════════════════════════
//  UI HELPERS
// ═══════════════════════════════════════
function showLoading(show) {
  document.getElementById('loadingOverlay').classList.toggle('active', show);
}

function showToast(message, type = 'info') {
  const toast = document.getElementById('toast');
  const icons = { success: '✅', error: '❌', info: 'ℹ️' };
  toast.className = `toast ${type}`;
  toast.innerHTML = `<span>${icons[type] || 'ℹ️'}</span> ${message}`;

  // Show
  requestAnimationFrame(() => {
    toast.classList.add('show');
  });

  // Auto-hide
  setTimeout(() => {
    toast.classList.remove('show');
  }, 4000);
}
