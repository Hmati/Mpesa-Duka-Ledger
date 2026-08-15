import './styles.css';
import Papa from 'papaparse';
import Chart from 'chart.js/auto';
import * as XLSX from 'xlsx';

const COLORS = ['#3F6B4C', '#B5502F', '#B8892B', '#5C6B63', '#7A9B7E', '#8C4A2F', '#C9A66B', '#4E6E58', '#9C5A3C', '#2F4A3A'];

const state = { transactions: [], files: [], charts: {} };

const app = document.getElementById('app');

app.innerHTML = `
  <div id="app-shell">
    <header class="receipt-header">
      <div class="eyebrow">Duka Ledger · Statement Analytics</div>
      <h1>Read the numbers your M-Pesa statement is already telling you</h1>
      <p>Upload your M-Pesa statement (CSV or PDF) — or any transaction CSV — and get a plain-English breakdown of cash flow, fees, customers, and habits, plus a few concrete moves to make this month.</p>
      <div class="theme-picker" aria-label="Theme selector">
        <span class="mono" style="font-size:11px; opacity:.8; margin-right:3px;">Theme</span>
        <button class="theme-option active" type="button" data-theme="forest" aria-label="Forest theme" title="Forest"></button>
        <button class="theme-option" type="button" data-theme="midnight" aria-label="Midnight theme" title="Midnight"></button>
        <button class="theme-option" type="button" data-theme="sunset" aria-label="Sunset theme" title="Sunset"></button>
        <button class="theme-option" type="button" data-theme="ocean" aria-label="Ocean theme" title="Ocean"></button>
        <button class="theme-option" type="button" data-theme="espresso" aria-label="Espresso theme" title="Espresso"></button>
      </div>
    </header>

    <div class="privacy-strip">
      <div class="privacy-dot"></div>
      <div><b>Nothing you upload leaves this browser tab.</b> Files are parsed and analyzed entirely on your device — nothing is uploaded to a server, saved, or logged. Close or refresh this tab and it's gone. Use <b>Clear data</b> any time to wipe it immediately.</div>
    </div>

    <div class="upload-zone" id="uploadZone">
      <div class="upload-icon">🧾</div>
      <h3>Drop statement files here, or click to browse</h3>
      <p>M-Pesa CSV or PDF statements work best. Generic transaction CSVs (date, description, amount) also work. You can add several months at once.</p>
      <input type="file" id="fileInput" multiple accept=".csv,.txt,.xls,.xlsx,.pdf" />
      <div id="fileChips"></div>
    </div>
    <div id="status"></div>

    <section id="dashboard" hidden>
      <div class="toolbar">
        <div class="filters">
          <label>From <input type="date" id="dateFrom"/></label>
          <label>To <input type="date" id="dateTo"/></label>
          <label>Search <input type="text" id="searchBox" placeholder="counterparty or details…"/></label>
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button class="btn secondary" id="addMoreBtn">+ Add more files</button>
          <button class="btn secondary" id="sampleBtn">Load sample data</button>
        </div>
      </div>

      <div class="cards-grid" id="statCards"></div>

      <div class="section-title">Cash flow</div>
      <div class="panel charts-grid">
        <div class="chart-box"><canvas id="trendChart"></canvas></div>
        <div class="chart-box"><canvas id="weekdayChart"></canvas></div>
      </div>

      <div class="section-title">Where the money goes (and comes from)</div>
      <div class="panel charts-grid">
        <div class="chart-box"><canvas id="categoryChart"></canvas></div>
        <div id="categoryList"></div>
      </div>

      <div class="section-title">Top counterparties</div>
      <div class="panel" id="counterpartyPanel"></div>

      <div class="section-title">Recommendations</div>
      <div class="panel"><div class="rec-list" id="recList"></div></div>

      <div class="section-title">Business snapshot</div>
      <div class="panel"><div id="insightsPanel"></div></div>

      <div class="section-title">Transactions <span id="txCount" style="font-family:'SFMono-Regular',monospace; text-transform:none; letter-spacing:0;"></span></div>
      <div class="panel">
        <div class="table-scroll">
          <table class="tx-table">
            <thead>
              <tr>
                <th>Date</th>
                <th>Details</th>
                <th>Category</th>
                <th style="text-align:right">In</th>
                <th style="text-align:right">Out</th>
                <th style="text-align:right">Balance</th>
              </tr>
            </thead>
            <tbody id="txBody"></tbody>
          </table>
        </div>
      </div>

      <div class="footer-actions">
        <button class="btn secondary" id="exportBtn">Download summary (.md)</button>
        <button class="btn secondary" id="exportCsvBtn">Download filtered CSV</button>
        <button class="btn rust" id="clearBtn">Clear data</button>
      </div>
    </section>
  </div>
`;

const $ = (sel) => document.querySelector(sel);
const fmtKES = (n) => new Intl.NumberFormat('en-KE', { style: 'currency', currency: 'KES', maximumFractionDigits: 0 }).format(n || 0);
const setStatus = (msg, isError = false) => {
  const el = $('#status');
  el.textContent = msg || '';
  el.className = isError ? 'error' : '';
};

function applyTheme(themeName) {
  const theme = themeName || localStorage.getItem('duka-theme') || 'forest';
  document.body.setAttribute('data-theme', theme);
  document.querySelectorAll('.theme-option').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.theme === theme);
  });
  localStorage.setItem('duka-theme', theme);
}

document.querySelectorAll('.theme-option').forEach((btn) => {
  btn.addEventListener('click', () => applyTheme(btn.dataset.theme));
});
applyTheme();

const uploadZone = $('#uploadZone');
const fileInput = $('#fileInput');
const sampleBtn = $('#sampleBtn');

uploadZone.addEventListener('click', () => fileInput.click());
$('#addMoreBtn').addEventListener('click', () => fileInput.click());
sampleBtn.addEventListener('click', loadSampleData);
['dragenter', 'dragover'].forEach((evt) => uploadZone.addEventListener(evt, (e) => { e.preventDefault(); uploadZone.classList.add('drag'); }));
['dragleave', 'drop'].forEach((evt) => uploadZone.addEventListener(evt, (e) => { e.preventDefault(); uploadZone.classList.remove('drag'); }));
uploadZone.addEventListener('drop', (e) => handleFiles(e.dataTransfer.files));
fileInput.addEventListener('change', (e) => handleFiles(e.target.files));

async function handleFiles(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) return;
  setStatus(`Reading ${files.length} file(s)…`);

  for (const file of files) {
    try {
      let rows = [];
      if (/\.(csv|txt)$/i.test(file.name)) rows = await parseCSV(file);
      else if (/\.(xls|xlsx)$/i.test(file.name)) rows = await parseSpreadsheet(file);
      else if (/\.pdf$/i.test(file.name)) rows = await parsePDF(file);
      else continue;

      state.transactions.push(...rows);
      state.files.push({ name: file.name, count: rows.length });
      renderFileChips();
    } catch (err) {
      console.error(err);
      setStatus(`Could not read "${file.name}": ${err.message}`, true);
    }
  }

  dedupeTransactions();
  if (state.transactions.length) {
    setStatus(`${state.transactions.length} transactions loaded from ${state.files.length} file(s). Nothing was uploaded anywhere — this all happened in your browser.`);
    $('#dashboard').hidden = false;
    renderAll();
  } else {
    setStatus('No transactions could be recognized in that file. Try exporting the official M-Pesa statement CSV, or a CSV/Excel report with date, details, and amount columns.', true);
  }

  fileInput.value = '';
}

function renderFileChips() {
  $('#fileChips').innerHTML = state.files.map((f) => `<span class="file-chip">📄 ${escapeHtml(f.name)} · ${f.count} rows</span>`).join('');
}

function dedupeTransactions() {
  const seen = new Set();
  state.transactions = state.transactions.filter((t) => {
    const key = (t.receipt || '') + '|' + t.date + '|' + t.details + '|' + t.paidIn + '|' + t.withdrawn;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
  state.transactions.sort((a, b) => new Date(a.date) - new Date(b.date));
}

function pickValue(obj, keys) {
  for (const key of keys) {
    if (obj[key] !== undefined && obj[key] !== null && String(obj[key]).trim() !== '') return obj[key];
  }
  const lowerKeys = Object.keys(obj);
  for (const key of lowerKeys) {
    const normalized = key.trim().toLowerCase();
    if (keys.includes(normalized)) return obj[key];
  }
  return undefined;
}

function cleanText(value) {
  if (value === undefined || value === null) return '';
  return String(value).replace(/\s+/g, ' ').trim();
}

function readSpreadsheetRow(row) {
  const keys = Object.keys(row || {}).reduce((acc, k) => { acc[String(k).trim().toLowerCase()] = row[k]; return acc; }, {});
  const dateValue = pickValue(keys, ['completion time','completion_time','date','transaction date','posted date','sales date','date and time','date/time','created at','createdon','transaction date time','transactiondate','txn date','date of transaction','time','postedon','trans date','booking date','date created']);
  const detailsValue = pickValue(keys, ['details','description','narrative','remarks','particulars','merchant','customer','counterparty','name','reference','account','item','transaction','reason','business','sale','product','service','location']);
  const amountValue = pickValue(keys, ['amount','net amount','total','total amount','paid in','withdrawn','credit','debit','sale amount','transaction amount','value','amount (ksh)','amount in','amount out','amount paid']);
  const typeValue = pickValue(keys, ['type','transaction type','entry type','kind','category','payment type','mode','status']);
  const balanceValue = pickValue(keys, ['balance','running balance','closing balance','available balance']);
  const receiptValue = pickValue(keys, ['receipt no.','receipt no','receipt','transaction id','invoice no','invoice number','ref no','reference no']);

  const details = cleanText(detailsValue ?? typeValue ?? receiptValue ?? '');
  const dateStr = cleanText(dateValue ?? '');
  if (!details || !dateStr) return null;

  const date = normalizeDate(dateStr);
  if (!date) return null;

  const rawAmount = toNumber(amountValue ?? 0);
  let paidIn = 0;
  let withdrawn = 0;
  const balance = balanceValue !== undefined ? toNumber(balanceValue) : null;

  const paidInValue = toNumber(pickValue(keys, ['paid in','credit','amount in','cash in','received']));
  const withdrawnValue = toNumber(pickValue(keys, ['withdrawn','debit','amount out','cash out','spent','payment']));

  if (paidInValue || withdrawnValue) {
    paidIn = paidInValue;
    withdrawn = withdrawnValue;
  } else if (rawAmount !== 0) {
    const typeText = String(typeValue || '').toLowerCase();
    const debtLike = /(purchase|expense|withdraw|debit|payment|cost|refund|stock|supplier|rent|salary|transfer|bill|cash out)/i.test(typeText) || (rawAmount < 0);
    if (rawAmount > 0 && !debtLike) paidIn = Math.abs(rawAmount);
    if (rawAmount < 0 || (rawAmount > 0 && debtLike)) withdrawn = Math.abs(rawAmount);
    if (rawAmount > 0 && /sale|income|receive|credit|top up|deposit|collection|customer|earning/i.test(typeText) && paidIn === 0) paidIn = Math.abs(rawAmount);
  }

  if (paidIn === 0 && withdrawn === 0) return null;

  return {
    receipt: cleanText(receiptValue || ''),
    date,
    details,
    paidIn,
    withdrawn,
    balance,
    category: classify(details + ' ' + (typeValue || '')),
    counterparty: extractCounterparty(details)
  };
}

function parseCSV(file) {
  return new Promise((resolve, reject) => {
    Papa.parse(file, {
      header: true,
      skipEmptyLines: true,
      complete: (res) => {
        try {
          const rows = (res.data || []).map(readSpreadsheetRow).filter(Boolean);
          resolve(rows);
        } catch (e) {
          reject(e);
        }
      },
      error: (err) => reject(err)
    });
  });
}

function parseSpreadsheet(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const bytes = new Uint8Array(e.target.result);
        const workbook = XLSX.read(bytes, { type: 'array', cellDates: true });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(firstSheet, { raw: false, defval: '' });
        const rows = (data || []).map(readSpreadsheetRow).filter(Boolean);
        resolve(rows);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error('Could not read the spreadsheet file.'));
    reader.readAsArrayBuffer(file);
  });
}

function toNumber(value) {
  if (value === undefined || value === null || value === '') return 0;
  if (typeof value === 'number') return isNaN(value) ? 0 : value;
  const cleaned = String(value).replace(/\s+/g, '').replace(/,/g, '').replace(/[^0-9.\-()]/g, '');
  if (cleaned === '' || cleaned === '-') return 0;
  const n = parseFloat(cleaned.replace(/\((.*)\)/, '-$1'));
  return isNaN(n) ? 0 : n;
}

function normalizeDate(value) {
  if (!value) return null;
  const raw = String(value).trim();
  if (!raw) return null;
  const dateCandidates = [raw, raw.replace(/\//g, '-'), raw.replace(/-/g, '/')];
  for (const candidate of dateCandidates) {
    let d = new Date(candidate);
    if (!isNaN(d)) return d.toISOString();

    const isoLike = candidate.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\s+(\d{1,2}:\d{2}(?::\d{2})?))?$/);
    if (isoLike) {
      const [, y, m, day, time = '00:00:00'] = isoLike;
      d = new Date(`${y}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}T${time}`);
      if (!isNaN(d)) return d.toISOString();
    }

    const dmy = candidate.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})(?:\s+(\d{1,2}:\d{2}(?::\d{2})?))?$/);
    if (dmy) {
      const [, dd, mm, yy, time = '00:00:00'] = dmy;
      const year = yy.length === 2 ? '20' + yy : yy;
      d = new Date(`${year}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}T${time}`);
      if (!isNaN(d)) return d.toISOString();
    }
  }
  return null;
}

async function parsePDF(file) {
  if (typeof window.pdfjsLib === 'undefined') {
    throw new Error('PDF reader not available.');
  }

  const buffer = await file.arrayBuffer();
  const pdf = await window.pdfjsLib.getDocument({ data: buffer }).promise;
  let fullText = '';

  for (let pageNum = 1; pageNum <= pdf.numPages; pageNum += 1) {
    const page = await pdf.getPage(pageNum);
    const textContent = await page.getTextContent();
    const lines = {};

    textContent.items.forEach((item) => {
      const y = Math.round(item.transform[5]);
      if (!lines[y]) lines[y] = [];
      lines[y].push({ x: item.transform[4], str: item.str });
    });

    const yValues = Object.keys(lines).map(Number).sort((a, b) => b - a);
    yValues.forEach((y) => {
      const line = lines[y].sort((a, b) => a.x - b.x).map((i) => i.str).join(' ');
      fullText += `${line}\n`;
    });
    fullText += '\n';
  }

  const rows = [];
  const lineRegex = /([A-Z][A-Z0-9]{7,11})\s+(\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2})\s+(.+?)\s+(Completed|Failed|Pending)\b[^\d]*([\d,]+\.\d{2})?\s*([\d,]+\.\d{2})?\s*([\d,]+\.\d{2})?/gi;
  let match;
  while ((match = lineRegex.exec(fullText)) !== null) {
    const [, receipt, dateStr, details, status, a1, a2, a3] = match;
    if (status.toLowerCase() !== 'completed') continue;
    const date = normalizeDate(dateStr);
    if (!date) continue;

    const paidIn = a1 ? toNumber(a1) : 0;
    const withdrawn = a2 ? toNumber(a2) : 0;
    const balance = a3 ? toNumber(a3) : null;
    if (paidIn === 0 && withdrawn === 0) continue;

    rows.push({
      receipt,
      date,
      details: details.trim(),
      paidIn,
      withdrawn,
      balance,
      category: classify(details),
      counterparty: extractCounterparty(details)
    });
  }

  return rows;
}

function classify(details) {
  const d = (details || '').toLowerCase();
  if (/charge|excise|transaction cost/.test(d)) return 'Fees & Charges';
  if (/fuliza/.test(d)) return 'Fuliza (Overdraft)';
  if (/m-shwari|mshwari|kcb m-pesa|loan/.test(d)) return 'Loan / Savings';
  if (/reversal/.test(d)) return 'Reversal';
  if (/pay bill/.test(d)) return 'Pay Bill';
  if (/merchant payment|buy goods/.test(d)) return 'Buy Goods / Till';
  if (/withdrawal|agent/.test(d)) return 'Cash Withdrawal';
  if (/customer transfer|received from|funds received/.test(d)) return 'Received from Customer';
  if (/deposit/.test(d)) return 'Cash Deposit';
  if (/airtime/.test(d)) return 'Airtime';
  if (/bundles|data bundle/.test(d)) return 'Data Bundles';
  if (/bank|funds transfer to bank/.test(d)) return 'Bank Transfer';
  if (/business payment/.test(d)) return 'Business Payment';
  return 'Other';
}

function extractCounterparty(details) {
  let match = /(?:received from|from)\s+([A-Za-z][A-Za-z .'-]{2,40}?)\s+(?:\d{6,12}|-)/i.exec(details);
  if (match) return titleCase(match[1].trim());
  match = /to\s+([A-Za-z][A-Za-z .'-]{2,40}?)(?:\s+for account|\s+Acc|\s+account|$)/i.exec(details);
  if (match) return titleCase(match[1].trim());
  match = /(?:of|for)\s+([A-Za-z][A-Za-z .'-]{2,40}?)$/i.exec(details);
  if (match) return titleCase(match[1].trim());
  return null;
}

function titleCase(value) {
  return value.replace(/\w\S*/g, (word) => word[0].toUpperCase() + word.slice(1).toLowerCase());
}

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char]));
}

function getFiltered() {
  const from = $('#dateFrom').value ? new Date($('#dateFrom').value) : null;
  const to = $('#dateTo').value ? new Date($('#dateTo').value + 'T23:59:59') : null;
  const query = ($('#searchBox').value || '').toLowerCase().trim();

  return state.transactions.filter((t) => {
    const d = new Date(t.date);
    if (from && d < from) return false;
    if (to && d > to) return false;
    if (query && !(t.details.toLowerCase().includes(query) || (t.counterparty || '').toLowerCase().includes(query))) return false;
    return true;
  });
}

['dateFrom', 'dateTo', 'searchBox'].forEach((id) => {
  document.addEventListener('input', (e) => {
    if (e.target.id === id) renderAll();
  });
});

function computeAnalytics(txs) {
  const totalIn = txs.reduce((sum, t) => sum + t.paidIn, 0);
  const totalOut = txs.reduce((sum, t) => sum + t.withdrawn, 0);
  const fees = txs.filter((t) => t.category === 'Fees & Charges').reduce((sum, t) => sum + t.withdrawn, 0);
  const net = totalIn - totalOut;

  const byCategory = {};
  txs.forEach((t) => {
    const amount = t.paidIn + t.withdrawn;
    byCategory[t.category] = (byCategory[t.category] || 0) + amount;
  });

  const byDay = {};
  txs.forEach((t) => {
    const day = t.date.slice(0, 10);
    if (!byDay[day]) byDay[day] = { in: 0, out: 0 };
    byDay[day].in += t.paidIn;
    byDay[day].out += t.withdrawn;
  });
  const days = Object.keys(byDay).sort();

  const monthlySummary = {};
  txs.forEach((t) => {
    const month = t.date.slice(0, 7);
    monthlySummary[month] = monthlySummary[month] || { in: 0, out: 0, net: 0 };
    monthlySummary[month].in += t.paidIn;
    monthlySummary[month].out += t.withdrawn;
    monthlySummary[month].net = monthlySummary[month].in - monthlySummary[month].out;
  });

  const byWeekday = [0, 0, 0, 0, 0, 0, 0];
  txs.forEach((t) => {
    byWeekday[new Date(t.date).getDay()] += (t.paidIn - t.withdrawn);
  });

  const counterparties = {};
  txs.forEach((t) => {
    if (!t.counterparty) return;
    if (!counterparties[t.counterparty]) counterparties[t.counterparty] = { in: 0, out: 0, count: 0 };
    counterparties[t.counterparty].in += t.paidIn;
    counterparties[t.counterparty].out += t.withdrawn;
    counterparties[t.counterparty].count += 1;
  });

  const balances = txs.filter((t) => t.balance !== null && t.balance !== undefined);
  const lowBalanceDays = balances.filter((t) => t.balance < (totalIn / Math.max(days.length, 1)) * 0.3).length;

  const monthMap = {};
  txs.forEach((t) => {
    const mth = t.date.slice(0, 7);
    if (!monthMap[mth]) monthMap[mth] = { in: 0, out: 0 };
    monthMap[mth].in += t.paidIn;
    monthMap[mth].out += t.withdrawn;
  });
  const months = Object.keys(monthMap).sort();
  const bestDay = Object.entries(byDay).sort((a, b) => (b[1].in - b[1].out) - (a[1].in - a[1].out))[0];
  const bestCategory = Object.entries(byCategory).sort((a, b) => b[1] - a[1])[0];
  const avgTxnValue = txs.length ? (totalIn + totalOut) / txs.length : 0;
  const avgDailyNet = days.length ? net / days.length : 0;
  const currentMonth = days.length ? days[days.length - 1].slice(0, 7) : null;
  const forecastNet = avgDailyNet * Math.max(30, Math.max(1, days.length || 30));

  return {
    totalIn,
    totalOut,
    net,
    fees,
    byCategory,
    byDay,
    days,
    byWeekday,
    counterparties,
    lowBalanceDays,
    monthMap,
    months,
    count: txs.length,
    bestDay,
    bestCategory,
    avgTxnValue,
    avgDailyNet,
    monthlySummary,
    currentMonth,
    forecastNet,
    monthlyTrend: Object.entries(monthlySummary).sort(([a], [b]) => a.localeCompare(b))
  };
}

function buildRecommendations(a, txs) {
  const recs = [];
  const feeRatio = a.totalOut > 0 ? a.fees / (a.totalIn + a.totalOut) : 0;

  if (a.fees > 0 && feeRatio > 0.015) {
    recs.push({
      sev: 'warn',
      title: `Transaction fees are eating ${(feeRatio * 100).toFixed(1)}% of your turnover`,
      detail: `You paid ${fmtKES(a.fees)} in charges. Consider batching small Send Money transactions, using Lipa na M-Pesa Till for customer payments, and comparing Fuliza charges against a short-term loan if you use it often.`
    });
  } else if (a.fees > 0) {
    recs.push({
      sev: 'good',
      title: 'Fees are under control',
      detail: `Charges are ${fmtKES(a.fees)}, a modest ${(feeRatio * 100).toFixed(1)}% of turnover. Keep an eye on this as volumes grow.`
    });
  }

  if (a.net < 0) {
    recs.push({
      sev: 'warn',
      title: 'More money left than came in over this period',
      detail: `Net cash flow is ${fmtKES(a.net)}. If this isn't a planned inventory purchase or investment, tighten spending or follow up on pending customer payments before it strains working capital.`
    });
  } else {
    recs.push({
      sev: 'good',
      title: 'Positive net cash flow',
      detail: `You brought in ${fmtKES(a.net)} more than went out over this period — good buffer to reinvest or save.`
    });
  }

  const cpEntries = Object.entries(a.counterparties).sort((x, y) => y[1].in - x[1].in);
  if (cpEntries.length) {
    const [topName, topStats] = cpEntries[0];
    const topShare = a.totalIn > 0 ? topStats.in / a.totalIn : 0;
    if (topShare > 0.4 && topStats.in > 0) {
      recs.push({
        sev: 'warn',
        title: `${(topShare * 100).toFixed(0)}% of income traces to one source: ${topName}`,
        detail: 'Relying heavily on one customer or channel is risky if they slow down or leave. Worth actively growing 2–3 more regular customers or income streams.'
      });
    }
  }

  const fulizaTx = txs.filter((t) => t.category === 'Fuliza (Overdraft)');
  if (fulizaTx.length >= 3) {
    recs.push({
      sev: 'warn',
      title: `Fuliza used ${fulizaTx.length} times`,
      detail: 'Frequent overdraft use usually signals a cash flow timing gap rather than a one-off shortfall. Look at what is due right before each Fuliza use — it may be cheaper to hold a small cash buffer than to pay overdraft fees repeatedly.'
    });
  }

  if (a.lowBalanceDays > Math.max(2, txs.length * 0.1)) {
    recs.push({
      sev: 'warn',
      title: 'Balance repeatedly runs low',
      detail: 'Your M-Pesa balance dipped noticeably low on multiple transactions. A small standing buffer protects against missed payments or Fuliza charges.'
    });
  }

  const weekend = a.byWeekday[0] + a.byWeekday[6];
  const weekdayAvg = (a.byWeekday[1] + a.byWeekday[2] + a.byWeekday[3] + a.byWeekday[4] + a.byWeekday[5]) / 5;
  if (weekdayAvg > 0 && (weekend / 2) < weekdayAvg * 0.4) {
    recs.push({
      sev: 'info',
      title: 'Weekends are noticeably quieter',
      detail: 'Weekend net inflow is well below your weekday average. If your business can trade then, a small weekend promotion or extended hours could capture demand you are currently missing.'
    });
  }

  if (a.months.length >= 2) {
    const last = a.monthMap[a.months[a.months.length - 1]];
    const prev = a.monthMap[a.months[a.months.length - 2]];
    const lastNet = last.in - last.out;
    const prevNet = prev.in - prev.out;
    if (prevNet !== 0) {
      const change = ((lastNet - prevNet) / Math.abs(prevNet)) * 100;
      if (change <= -20) {
        recs.push({
          sev: 'warn',
          title: `Net cash flow dropped ${Math.abs(change).toFixed(0)}% month over month`,
          detail: `${a.months[a.months.length - 1]} net was ${fmtKES(lastNet)} vs ${fmtKES(prevNet)} the prior month.`
        });
      } else if (change >= 20) {
        recs.push({
          sev: 'good',
          title: `Net cash flow grew ${change.toFixed(0)}% month over month`,
          detail: `Momentum is building — ${a.months[a.months.length - 1]} net was ${fmtKES(lastNet)}.`
        });
      }
    }
  }

  const catEntries = Object.entries(a.byCategory).sort((x, y) => y[1] - x[1]);
  const topExpenseCat = catEntries.find(([cat]) => cat !== 'Received from Customer' && cat !== 'Fees & Charges');
  if (topExpenseCat && a.totalOut > 0) {
    const share = topExpenseCat[1] / (a.totalIn + a.totalOut);
    if (share > 0.25) {
      recs.push({
        sev: 'info',
        title: `${topExpenseCat[0]} is your largest transaction category`,
        detail: `It accounts for ${fmtKES(topExpenseCat[1])} of activity. Worth a periodic check that this spend still matches business needs.`
      });
    }
  }

  if (!recs.length) {
    recs.push({ sev: 'info', title: 'Not enough signal yet', detail: 'Upload a longer statement period (2–3 months) for more meaningful patterns and recommendations.' });
  }

  return recs;
}

function renderAll() {
  const txs = getFiltered();
  const a = computeAnalytics(txs);
  renderStatCards(a);

  if (typeof Chart === 'undefined') {
    setStatus('Charts library did not load — numbers below are still accurate.', true);
  } else {
    try {
      renderTrendChart(a);
      renderWeekdayChart(a);
      renderCategoryChart(a);
    } catch (e) {
      console.error('Chart render error:', e);
      setStatus('Charts failed to render — numbers below are still accurate.', true);
    }
  }

  renderCategoryList(a);
  renderCounterparties(a);
  renderRecommendations(a, txs);
  renderInsightsPanel(a);
  renderTable(txs);
}

function renderStatCards(a) {
  const avgDaily = a.days.length ? (a.totalIn - a.totalOut) / a.days.length : 0;
  const cards = [
    { label: 'Total received', value: fmtKES(a.totalIn), cls: 'pos' },
    { label: 'Total sent / spent', value: fmtKES(a.totalOut), cls: 'neg' },
    { label: 'Net cash flow', value: fmtKES(a.net), cls: a.net >= 0 ? 'pos' : 'neg' },
    { label: 'Fees & charges', value: fmtKES(a.fees), cls: 'neg' },
    { label: 'Transactions', value: a.count, cls: '' },
    { label: 'Avg daily net', value: fmtKES(avgDaily), cls: avgDaily >= 0 ? 'pos' : 'neg', sub: `${a.days.length} active day(s)` }
  ];

  $('#statCards').innerHTML = cards.map((c) => `<div class="stat-card"><div class="label">${c.label}</div><div class="value ${c.cls}">${c.value}</div>${c.sub ? `<div class="sub">${c.sub}</div>` : ''}</div>`).join('');
}

function destroyChart(key) {
  if (state.charts[key]) {
    state.charts[key].destroy();
    delete state.charts[key];
  }
}

function renderTrendChart(a) {
  destroyChart('trend');
  const ctx = $('#trendChart');
  const dataIn = a.days.map((d) => a.byDay[d].in);
  const dataOut = a.days.map((d) => -a.byDay[d].out);

  state.charts.trend = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: a.days,
      datasets: [
        { label: 'In', data: dataIn, backgroundColor: '#3F6B4C' },
        { label: 'Out', data: dataOut, backgroundColor: '#B5502F' }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { title: { display: true, text: 'Daily in / out', font: { family: 'monospace', size: 12 } }, legend: { position: 'bottom' } },
      scales: { x: { ticks: { maxTicksLimit: 8, font: { size: 9 } } }, y: { ticks: { font: { size: 9 } } } }
    }
  });
}

function renderWeekdayChart(a) {
  destroyChart('weekday');
  const labels = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  state.charts.weekday = new Chart($('#weekdayChart'), {
    type: 'bar',
    data: {
      labels,
      datasets: [{ label: 'Net by weekday', data: a.byWeekday, backgroundColor: a.byWeekday.map((v) => v >= 0 ? '#3F6B4C' : '#B5502F') }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { title: { display: true, text: 'Net cash flow by weekday', font: { family: 'monospace', size: 12 } }, legend: { display: false } },
      scales: { y: { ticks: { font: { size: 9 } } }, x: { ticks: { font: { size: 9 } } } }
    }
  });
}

function renderCategoryChart(a) {
  destroyChart('category');
  const entries = Object.entries(a.byCategory).sort((x, y) => y[1] - x[1]).slice(0, 8);
  state.charts.category = new Chart($('#categoryChart'), {
    type: 'doughnut',
    data: {
      labels: entries.map((e) => e[0]),
      datasets: [{ data: entries.map((e) => e[1]), backgroundColor: COLORS }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { title: { display: true, text: 'By category', font: { family: 'monospace', size: 12 } }, legend: { position: 'bottom', labels: { font: { size: 9 } } } }
    }
  });
}

function renderCategoryList(a) {
  const entries = Object.entries(a.byCategory).sort((x, y) => y[1] - x[1]);
  const total = entries.reduce((sum, e) => sum + e[1], 0) || 1;
  $('#categoryList').innerHTML = entries.map((e, i) => `<div class="cat-row">
    <span class="cat-swatch" style="background:${COLORS[i % COLORS.length]}"></span>
    <span class="cat-name">${e[0]}</span>
    <span class="cat-amt">${fmtKES(e[1])}</span>
    <span class="cat-pct">${((e[1] / total) * 100).toFixed(0)}%</span>
  </div>`).join('');
}

function renderCounterparties(a) {
  const entries = Object.entries(a.counterparties)
    .map(([name, s]) => ({ name, ...s, net: s.in - s.out }))
    .sort((x, y) => (y.in + y.out) - (x.in + x.out))
    .slice(0, 8);

  if (!entries.length) {
    $('#counterpartyPanel').innerHTML = '<div class="empty-note">Could not identify named counterparties in this statement — try the official M-Pesa CSV export for richer detail.</div>';
    return;
  }

  $('#counterpartyPanel').innerHTML = `
    <table class="tx-table">
      <thead>
        <tr><th>Name</th><th style="text-align:right">Received</th><th style="text-align:right">Sent</th><th style="text-align:right">Transactions</th></tr>
      </thead>
      <tbody>
        ${entries.map((e) => `<tr><td class="mono">${escapeHtml(e.name)}</td><td class="mono in" style="text-align:right">${e.in ? fmtKES(e.in) : '—'}</td><td class="mono out" style="text-align:right">${e.out ? fmtKES(e.out) : '—'}</td><td class="mono" style="text-align:right">${e.count}</td></tr>`).join('')}
      </tbody>
    </table>`;
}

function renderRecommendations(a, txs) {
  const recs = buildRecommendations(a, txs);
  $('#recList').innerHTML = recs.map((r) => `<div class="rec ${r.sev === 'warn' ? 'warn' : (r.sev === 'good' ? '' : 'info')}"><div class="rec-title">${escapeHtml(r.title)}</div><div class="rec-detail">${escapeHtml(r.detail)}</div></div>`).join('');
}

function renderInsightsPanel(a) {
  const monthEntries = Object.entries(a.monthlySummary || {}).sort(([a], [b]) => a.localeCompare(b));
  const monthSummary = monthEntries.length ? monthEntries.slice(-3).map(([m, v]) => `
    <div class="cat-row">
      <span class="cat-name">${escapeHtml(m)}</span>
      <span class="cat-amt in">${fmtKES(v.in)}</span>
      <span class="cat-amt out">${fmtKES(v.out)}</span>
      <span class="cat-pct">${fmtKES(v.net)}</span>
    </div>`).join('') : '<div class="empty-note">Not enough data for monthly view yet.</div>';

  const grossProfit = Math.max(0, a.totalIn - (a.totalOut - a.fees));
  const mostActiveCounterparty = Object.entries(a.counterparties).sort((x, y) => (y[1].in + y[1].out) - (x[1].in + x[1].out))[0];
  const bestDayLabel = a.bestDay ? `${a.bestDay[0]}` : '—';
  const bestCategoryLabel = a.bestCategory ? `${a.bestCategory[0]}` : '—';
  const topCustomerText = mostActiveCounterparty ? mostActiveCounterparty[0] : '—';

  $('#insightsPanel').innerHTML = `
    <div class="cards-grid">
      <div class="stat-card"><div class="label">Best day</div><div class="value ${a.bestDay && (a.bestDay[1].in - a.bestDay[1].out) >= 0 ? 'pos' : 'neg'}">${escapeHtml(bestDayLabel)}</div><div class="sub">${a.bestDay ? fmtKES(a.bestDay[1].in - a.bestDay[1].out) : '—'}</div></div>
      <div class="stat-card"><div class="label">Top category</div><div class="value">${escapeHtml(bestCategoryLabel)}</div><div class="sub">${a.bestCategory ? fmtKES(a.bestCategory[1]) : '—'}</div></div>
      <div class="stat-card"><div class="label">Gross profit</div><div class="value ${grossProfit >= 0 ? 'pos' : 'neg'}">${fmtKES(grossProfit)}</div><div class="sub">Receipts minus operating outflow</div></div>
      <div class="stat-card"><div class="label">Top customer</div><div class="value">${escapeHtml(topCustomerText)}</div><div class="sub">${mostActiveCounterparty ? fmtKES(mostActiveCounterparty[1].in) : '—'}</div></div>
      <div class="stat-card"><div class="label">Avg daily net</div><div class="value ${a.avgDailyNet >= 0 ? 'pos' : 'neg'}">${fmtKES(a.avgDailyNet || 0)}</div><div class="sub">${a.days.length || 0} active day(s)</div></div>
      <div class="stat-card"><div class="label">Projected month-end</div><div class="value ${a.forecastNet >= 0 ? 'pos' : 'neg'}">${fmtKES(a.forecastNet || 0)}</div><div class="sub">Based on recent daily trend</div></div>
    </div>
    <div style="margin-top:16px;">
      <div class="section-title" style="margin:0 0 10px;">Recent monthly totals</div>
      ${monthSummary}
    </div>
  `;
}

function renderTable(txs) {
  $('#txCount').textContent = `(${txs.length})`;
  const rows = txs.slice().reverse().slice(0, 500);
  $('#txBody').innerHTML = rows.map((t) => `
    <tr>
      <td>${t.date.slice(0, 10)}</td>
      <td class="mono" title="${escapeHtml(t.details)}" style="max-width:340px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;">${escapeHtml(t.details)}</td>
      <td>${t.category}</td>
      <td class="in" style="text-align:right">${t.paidIn ? fmtKES(t.paidIn) : ''}</td>
      <td class="out" style="text-align:right">${t.withdrawn ? fmtKES(t.withdrawn) : ''}</td>
      <td style="text-align:right">${t.balance != null ? fmtKES(t.balance) : ''}</td>
    </tr>`).join('');
}

$('#exportBtn').addEventListener('click', () => {
  const txs = getFiltered();
  const a = computeAnalytics(txs);
  const recs = buildRecommendations(a, txs);
  let markdown = '# Duka Ledger — Statement Summary\n\nGenerated locally, not stored anywhere.\n\n';
  markdown += `- Period: ${a.days[0] || '—'} to ${a.days[a.days.length - 1] || '—'}\n`;
  markdown += `- Total received: ${fmtKES(a.totalIn)}\n- Total sent/spent: ${fmtKES(a.totalOut)}\n- Net cash flow: ${fmtKES(a.net)}\n- Fees & charges: ${fmtKES(a.fees)}\n- Transactions: ${a.count}\n\n`;
  markdown += '## By category\n';
  Object.entries(a.byCategory).sort((x, y) => y[1] - x[1]).forEach(([category, value]) => {
    markdown += `- ${category}: ${fmtKES(value)}\n`;
  });
  markdown += '\n## Recommendations\n';
  recs.forEach((r) => { markdown += `- **${r.title}** — ${r.detail}\n`; });

  const blob = new Blob([markdown], { type: 'text/markdown' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = 'duka-ledger-summary.md';
  link.click();
  URL.revokeObjectURL(url);
});

$('#exportCsvBtn').addEventListener('click', () => {
  const txs = getFiltered();
  if (!txs.length) {
    setStatus('No data available to export yet.', true);
    return;
  }

  const headers = ['Date', 'Details', 'Category', 'Counterparty', 'Paid In', 'Withdrawn', 'Balance'];
  const rows = txs.map((t) => [t.date.slice(0, 10), t.details, t.category, t.counterparty || '', t.paidIn || 0, t.withdrawn || 0, t.balance != null ? t.balance : '']);
  const csv = [headers, ...rows].map((r) => r.map((v) => `"${String(v).replace(/"/g, '""')}"`).join(',')).join('\n');

  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = 'duka-ledger-filtered.csv';
  link.click();
  URL.revokeObjectURL(url);
});

$('#clearBtn').addEventListener('click', () => {
  state.transactions = [];
  state.files = [];
  Object.keys(state.charts).forEach((key) => destroyChart(key));
  $('#dashboard').hidden = true;
  $('#fileChips').innerHTML = '';
  setStatus('Data cleared from this tab.');
});

function generateSampleData() {
  const rows = [
    { date: '2026-07-01', details: 'Customer sale - M. Kamau', type: 'Credit', amount: 5400 },
    { date: '2026-07-02', details: 'Sugar stock purchase', type: 'Debit', amount: -1800 },
    { date: '2026-07-02', details: 'Fuel top-up', type: 'Debit', amount: -1200 },
    { date: '2026-07-03', details: 'Customer payment - J. Wanjiku', type: 'Credit', amount: 3200 },
    { date: '2026-07-04', details: 'Airtime purchase', type: 'Debit', amount: -350 },
    { date: '2026-07-05', details: 'Paybill transfer', type: 'Debit', amount: -900 },
    { date: '2026-07-06', details: 'Potato supply sale', type: 'Credit', amount: 6100 },
    { date: '2026-07-07', details: 'Rent payment', type: 'Debit', amount: -2300 },
    { date: '2026-07-09', details: 'Customer sale - N. Otieno', type: 'Credit', amount: 4800 },
    { date: '2026-07-10', details: 'Water bill', type: 'Debit', amount: -450 },
    { date: '2026-07-12', details: 'Wholesale supply', type: 'Credit', amount: 7400 },
    { date: '2026-07-13', details: 'Packaging stock', type: 'Debit', amount: -1100 },
    { date: '2026-07-15', details: 'Customer payment - A. Akinyi', type: 'Credit', amount: 3900 },
    { date: '2026-07-16', details: 'POS service fee', type: 'Debit', amount: -125 },
    { date: '2026-07-18', details: 'Cash transfer to supplier', type: 'Debit', amount: -2000 }
  ];

  return rows.map((item, index) => ({
    receipt: `SAMPLE-${index + 1}`,
    date: new Date(item.date).toISOString(),
    details: item.details,
    paidIn: item.amount > 0 ? Math.abs(item.amount) : 0,
    withdrawn: item.amount < 0 ? Math.abs(item.amount) : 0,
    balance: null,
    category: classify(item.details),
    counterparty: extractCounterparty(item.details)
  }));
}

function loadSampleData() {
  const sampleRows = generateSampleData();
  state.transactions = sampleRows;
  state.files = [{ name: 'Sample business report.csv', count: sampleRows.length }];
  renderFileChips();
  $('#dashboard').hidden = false;
  setStatus('Sample business transactions loaded.');
  renderAll();
}

window.addEventListener('load', () => {
  if (!state.transactions.length) {
    setStatus('Ready. Upload a CSV, Excel, or PDF statement to start.');
  }
});
