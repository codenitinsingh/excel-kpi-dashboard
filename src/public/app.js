const uploadSection = document.getElementById('uploadSection');
const dashboardSection = document.getElementById('dashboardSection');
const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
const sampleBtn = document.getElementById('sampleBtn');
const topSampleBtn = document.getElementById('topSampleBtn');
const uploadError = document.getElementById('uploadError');
const dashAlert = document.getElementById('dashAlert');

const qualityPill = document.getElementById('qualityPill');
const sheetPickerWrap = document.getElementById('sheetPickerWrap');
const sheetSelect = document.getElementById('sheetSelect');
const dashTitle = document.getElementById('dashTitle');
const dashSubtitle = document.getElementById('dashSubtitle');
const kpiGrid = document.getElementById('kpiGrid');
const trendTitle = document.getElementById('trendTitle');
const trendMeta = document.getElementById('trendMeta');
const trendChart = document.getElementById('trendChart');
const breakdownTitle = document.getElementById('breakdownTitle');
const breakdownMeta = document.getElementById('breakdownMeta');
const breakdownChart = document.getElementById('breakdownChart');
const tableTitle = document.getElementById('tableTitle');
const breakdownTable = document.getElementById('breakdownTable');
const previewTable = document.getElementById('previewTable');
const schemaMeta = document.getElementById('schemaMeta');

const exportXlsmBtn = document.getElementById('exportXlsmBtn');
const exportXlsxBtn = document.getElementById('exportXlsxBtn');
const shareBtn = document.getElementById('shareBtn');
const whatsappTestBtn = document.getElementById('whatsappTestBtn');
const newFileBtn = document.getElementById('newFileBtn');
const waModal = document.getElementById('waModal');
const closeWaModal = document.getElementById('closeWaModal');
const waPreviewText = document.getElementById('waPreviewText');

const CARD_THEMES = ['theme-emerald', 'theme-violet', 'theme-amber', 'theme-rose'];
const BAR_PALETTE = [
  '#10b981',
  '#3b82f6',
  '#f59e0b',
  '#8b5cf6',
  '#ec4899',
  '#06b6d4',
  '#f97316',
  '#84cc16',
];

let currentFile = null;
let currentIsSample = false;
let currentAnalysis = null;

function showUploadError(msg) {
  uploadError.textContent = msg;
  uploadError.hidden = false;
}

function showDashAlert(type, msg) {
  dashAlert.className = `alert ${type}`;
  dashAlert.textContent = msg;
  dashAlert.hidden = false;
}

function escapeHtml(val) {
  return String(val ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatNum(val) {
  if (typeof val !== 'number') return escapeHtml(val);
  return val.toLocaleString(undefined, { maximumFractionDigits: 2 });
}

function renderLineChart(container, labels, values) {
  if (!labels || labels.length === 0) {
    container.innerHTML = '<p style="color:#94a3b8;font-size:13px;">No numeric trend series detected.</p>';
    return;
  }
  const w = 520;
  const h = 230;
  const padL = 52;
  const padR = 16;
  const padT = 20;
  const padB = 36;
  const plotW = w - padL - padR;
  const plotH = h - padT - padB;
  const maxVal = Math.max(...values, 1);
  const minVal = Math.min(...values, 0);
  const span = Math.max(1e-6, maxVal - minVal);

  const pts = values.map((v, i) => {
    const x = labels.length === 1 ? padL + plotW / 2 : padL + (i / (labels.length - 1)) * plotW;
    const y = padT + plotH - ((v - minVal) / span) * plotH;
    return { x, y, v, lbl: labels[i] };
  });

  const linePath = pts.map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ');
  const areaPath = `${linePath} L ${pts[pts.length - 1].x.toFixed(1)} ${(padT + plotH).toFixed(1)} L ${pts[0].x.toFixed(1)} ${(padT + plotH).toFixed(1)} Z`;

  const gridLines = [0, 0.5, 1].map((t) => {
    const y = padT + plotH - t * plotH;
    const lblVal = minVal + t * span;
    return `<line x1="${padL}" y1="${y}" x2="${w - padR}" y2="${y}" stroke="rgba(255,255,255,0.08)" />
            <text x="${padL - 8}" y="${y + 4}" text-anchor="end" fill="#94a3b8" font-size="10">${formatNum(Math.round(lblVal))}</text>`;
  }).join('');

  const circles = pts.map((p) => (
    `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="4.5" fill="#22d3ee" stroke="#0f172a" stroke-width="2">
       <title>${escapeHtml(p.lbl)}: ${formatNum(p.v)}</title>
     </circle>`
  )).join('');

  const xStep = Math.max(1, Math.ceil(pts.length / 6));
  const xLabels = pts
    .filter((_, idx) => idx % xStep === 0 || idx === pts.length - 1)
    .map((p) => `<text x="${p.x.toFixed(1)}" y="${h - 10}" text-anchor="middle" fill="#94a3b8" font-size="10">${escapeHtml(String(p.lbl).slice(0, 12))}</text>`)
    .join('');

  container.innerHTML = `
    <svg viewBox="0 0 ${w} ${h}" width="100%" height="${h}" role="img" aria-label="Trend chart">
      <defs>
        <linearGradient id="trendLineGrad" x1="0" y1="0" x2="1" y2="0">
          <stop offset="0%" stop-color="#06b6d4" />
          <stop offset="100%" stop-color="#8b5cf6" />
        </linearGradient>
        <linearGradient id="trendFill" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stop-color="#06b6d4" stop-opacity="0.38" />
          <stop offset="100%" stop-color="#8b5cf6" stop-opacity="0.03" />
        </linearGradient>
      </defs>
      ${gridLines}
      <path d="${areaPath}" fill="url(#trendFill)" />
      <path d="${linePath}" fill="none" stroke="url(#trendLineGrad)" stroke-width="3" stroke-linejoin="round" />
      ${circles}
      ${xLabels}
    </svg>`;
}

function renderBarChart(container, breakdown) {
  if (!breakdown || breakdown.length === 0) {
    container.innerHTML = '<p style="color:#94a3b8;font-size:13px;">No categorical breakdown detected.</p>';
    return;
  }
  const items = breakdown.slice(0, 8);
  const w = 520;
  const h = 230;
  const padL = 110;
  const padR = 54;
  const padT = 10;
  const padB = 14;
  const barAreaW = w - padL - padR;
  const rowH = (h - padT - padB) / items.length;
  const maxVal = Math.max(...items.map((x) => x.total), 1);

  const bars = items.map((item, idx) => {
    const y = padT + idx * rowH + 4;
    const bh = Math.max(10, rowH - 8);
    const bw = Math.max(2, (item.total / maxVal) * barAreaW);
    const color = BAR_PALETTE[idx % BAR_PALETTE.length];
    return `
      <text x="${padL - 8}" y="${y + bh / 2 + 4}" text-anchor="end" fill="#e2e8f0" font-size="11">${escapeHtml(item.category.slice(0, 14))}</text>
      <rect x="${padL}" y="${y}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="5" fill="${color}">
        <title>${escapeHtml(item.category)}: ${formatNum(item.total)} (${item.sharePct}%)</title>
      </rect>
      <text x="${(padL + bw + 6).toFixed(1)}" y="${y + bh / 2 + 4}" fill="#cbd5e1" font-size="10">${formatNum(item.total)}</text>
    `;
  }).join('');

  container.innerHTML = `<svg viewBox="0 0 ${w} ${h}" width="100%" height="${h}" role="img" aria-label="Category breakdown chart">${bars}</svg>`;
}

function renderDashboard(data) {
  currentAnalysis = data;
  uploadError.hidden = true;
  dashAlert.hidden = true;
  uploadSection.hidden = true;
  dashboardSection.hidden = false;

  const schema = data.schema || {};
  qualityPill.textContent = `${schema.cleanedRows || 0} cleaned rows • ${schema.droppedRows || 0} empty/summary removed`;

  const sheets = data.sheetNames || [];
  if (sheets.length > 1 && currentFile) {
    sheetPickerWrap.hidden = false;
    sheetSelect.innerHTML = sheets.map((s) => (
      `<option value="${escapeHtml(s)}" ${s === data.activeSheet ? 'selected' : ''}>${escapeHtml(s)}</option>`
    )).join('');
  } else {
    sheetPickerWrap.hidden = true;
  }

  const brand = data.branding || {};
  dashTitle.textContent = brand.title || 'Performance Overview';
  dashSubtitle.textContent = brand.subtitle || '';
  trendTitle.textContent = brand.trendTitle || 'Trend Analysis';
  breakdownTitle.textContent = brand.breakdownTitle || 'Category Breakdown';
  tableTitle.textContent = brand.tableTitle || 'Performance Table';

  // Render multi-color editable KPI cards
  kpiGrid.innerHTML = (data.kpis || []).map((k, idx) => `
    <article class="kpi-card ${CARD_THEMES[idx % CARD_THEMES.length]}">
      <div class="kpi-label editable" contenteditable="true" spellcheck="false" data-kpi-id="${escapeHtml(k.id)}">${escapeHtml(k.label)}</div>
      <div class="kpi-value">${escapeHtml(k.formatted)}</div>
      <div class="kpi-sub">${escapeHtml(k.subtext)}</div>
    </article>
  `).join('');

  trendMeta.textContent = schema.dateCol ? `By ${schema.dateCol}` : 'Top segments';
  breakdownMeta.textContent = schema.primaryCategory ? `Grouped by ${schema.primaryCategory}` : '';
  renderLineChart(trendChart, data.trend?.labels || [], data.trend?.values || []);
  renderBarChart(breakdownChart, data.breakdown || []);

  // Breakdown table
  const bRows = data.breakdown || [];
  breakdownTable.innerHTML = `
    <thead>
      <tr>
        <th>${escapeHtml(schema.primaryCategory || 'Segment')}</th>
        <th>Total ${escapeHtml(schema.primaryMetric || 'Value')}</th>
        <th>Count</th>
        <th>Average</th>
        <th>Share %</th>
      </tr>
    </thead>
    <tbody>
      ${bRows.map((r, idx) => {
        const color = BAR_PALETTE[idx % BAR_PALETTE.length];
        const barW = Math.min(100, Math.max(3, Number(r.sharePct) || 0));
        return `
        <tr>
          <td><span class="cat-dot" style="background:${color}"></span>${escapeHtml(r.category)}</td>
          <td>${formatNum(r.total)}</td>
          <td>${formatNum(r.count)}</td>
          <td>${formatNum(r.average)}</td>
          <td>
            <div class="share-bar-wrap">
              <div class="share-bar-track"><div class="share-bar-fill" style="width:${barW}%;background:${color}"></div></div>
              <span>${r.sharePct}%</span>
            </div>
          </td>
        </tr>`;
      }).join('')}
    </tbody>
  `;

  // Cleaned preview table
  const headers = schema.headers || [];
  const preview = data.previewRows || [];
  schemaMeta.textContent = `Detected: ${headers.length} columns` +
    (schema.dateCol ? ` • Date: ${schema.dateCol}` : '') +
    (schema.primaryMetric ? ` • Metric: ${schema.primaryMetric}` : '');

  previewTable.innerHTML = `
    <thead><tr>${headers.map((h) => `<th>${escapeHtml(h)}</th>`).join('')}</tr></thead>
    <tbody>
      ${preview.map((row) => `<tr>${row.map((c) => `<td>${escapeHtml(c)}</td>`).join('')}</tr>`).join('')}
    </tbody>
  `;

  if (data.isSharedSnapshot) {
    exportXlsmBtn.hidden = true;
    exportXlsxBtn.hidden = true;
    whatsappTestBtn.hidden = true;
    showDashAlert('success', 'Viewing shared KPI snapshot. Upload your raw spreadsheet to customize and export an .xlsm workbook.');
  } else {
    exportXlsmBtn.hidden = false;
    exportXlsxBtn.hidden = false;
    whatsappTestBtn.hidden = false;
  }
}

function collectEditedBranding() {
  const kpiLabels = {};
  document.querySelectorAll('[data-kpi-id]').forEach((el) => {
    const id = el.getAttribute('data-kpi-id');
    if (id && el.textContent.trim()) {
      kpiLabels[id] = el.textContent.trim();
    }
  });
  return {
    title: dashTitle.textContent.trim(),
    subtitle: dashSubtitle.textContent.trim(),
    trendTitle: trendTitle.textContent.trim(),
    breakdownTitle: breakdownTitle.textContent.trim(),
    tableTitle: tableTitle.textContent.trim(),
    kpiLabels,
  };
}

async function analyzeFile(file, sheetName = '') {
  uploadError.hidden = true;
  const fd = new FormData();
  fd.append('file', file);
  if (sheetName) fd.append('sheet_name', sheetName);

  const resp = await fetch('/api/analyze', { method: 'POST', body: fd });
  const body = await resp.json().catch(() => ({}));
  if (!resp.ok) {
    throw new Error(body.detail || `Failed to analyze file (HTTP ${resp.status}).`);
  }
  currentFile = file;
  currentIsSample = false;
  renderDashboard(body);
}

async function loadSampleDataset() {
  try {
    const resp = await fetch('/api/sample');
    const body = await resp.json();
    if (!resp.ok) throw new Error(body.detail || 'Could not load sample data.');
    currentFile = null;
    currentIsSample = true;
    renderDashboard(body);
  } catch (err) {
    showUploadError(err.message);
  }
}

async function exportWorkbook(fmt) {
  try {
    const fd = new FormData();
    fd.append('export_format', fmt);
    fd.append('branding', JSON.stringify(collectEditedBranding()));
    if (currentIsSample || !currentFile) {
      fd.append('use_sample', 'true');
    } else {
      fd.append('file', currentFile);
      if (currentAnalysis?.activeSheet) {
        fd.append('sheet_name', currentAnalysis.activeSheet);
      }
    }

    const resp = await fetch('/api/export', { method: 'POST', body: fd });
    if (!resp.ok) {
      const errBody = await resp.json().catch(() => ({}));
      throw new Error(errBody.detail || `Export failed (HTTP ${resp.status}).`);
    }

    const blob = await resp.blob();
    const disp = resp.headers.get('Content-Disposition') || '';
    const m = disp.match(/filename="([^"]+)"/i);
    const dlName = m ? m[1] : `KPI_Dashboard.${fmt}`;

    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = dlName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);

    showDashAlert(
      'success',
      `Exported ${dlName} with your custom headings, native charts${fmt === 'xlsm' ? ', and embedded VBA refresh macro' : ''}.`
    );
  } catch (err) {
    showDashAlert('error', err.message);
  }
}

dropZone.addEventListener('click', (e) => {
  if (e.target === sampleBtn) return;
  fileInput.click();
});
dropZone.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' || e.key === ' ') {
    e.preventDefault();
    fileInput.click();
  }
});

['dragenter', 'dragover'].forEach((evt) => {
  dropZone.addEventListener(evt, (e) => {
    e.preventDefault();
    dropZone.classList.add('dragover');
  });
});
['dragleave', 'drop'].forEach((evt) => {
  dropZone.addEventListener(evt, (e) => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
  });
});
dropZone.addEventListener('drop', async (e) => {
  const file = e.dataTransfer?.files?.[0];
  if (!file) return;
  try {
    await analyzeFile(file);
  } catch (err) {
    showUploadError(err.message);
  }
});
fileInput.addEventListener('change', async () => {
  const file = fileInput.files?.[0];
  if (!file) return;
  try {
    await analyzeFile(file);
  } catch (err) {
    showUploadError(err.message);
  }
});

sheetSelect.addEventListener('change', async () => {
  if (!currentFile) return;
  try {
    await analyzeFile(currentFile, sheetSelect.value);
  } catch (err) {
    showDashAlert('error', err.message);
  }
});

sampleBtn.addEventListener('click', (e) => {
  e.stopPropagation();
  loadSampleDataset();
});
topSampleBtn.addEventListener('click', loadSampleDataset);

exportXlsmBtn.addEventListener('click', () => exportWorkbook('xlsm'));
exportXlsxBtn.addEventListener('click', () => exportWorkbook('xlsx'));

shareBtn.addEventListener('click', async () => {
  if (!currentAnalysis?.shareToken) return;
  const shareUrl = `${window.location.origin}/?s=${currentAnalysis.shareToken}`;
  try {
    await navigator.clipboard.writeText(shareUrl);
    showDashAlert('success', `Copied shareable dashboard URL to clipboard: ${shareUrl}`);
  } catch (_) {
    showDashAlert('success', `Shareable URL: ${shareUrl}`);
  }
});

whatsappTestBtn.addEventListener('click', async () => {
  const fd = new FormData();
  if (currentIsSample || !currentFile) {
    fd.append('use_sample', 'true');
  } else {
    fd.append('file', currentFile);
  }
  const resp = await fetch('/api/whatsapp/simulate', { method: 'POST', body: fd });
  const body = await resp.json();
  if (resp.ok) {
    waPreviewText.textContent = `${body.replyText}\n\nAttached Workbook: ${body.filename} (${body.xlsmSizeBytes} bytes)`;
    waModal.hidden = false;
  }
});

closeWaModal.addEventListener('click', () => { waModal.hidden = true; });
newFileBtn.addEventListener('click', () => {
  currentFile = null;
  currentIsSample = false;
  fileInput.value = '';
  dashboardSection.hidden = true;
  uploadSection.hidden = false;
});

// Check for stateless shared snapshot token (?s=...)
(async function initFromQuery() {
  const params = new URLSearchParams(window.location.search);
  const token = params.get('s');
  if (!token) return;
  try {
    const resp = await fetch(`/api/share/${encodeURIComponent(token)}`);
    if (!resp.ok) return;
    const data = await resp.json();
    renderDashboard(data);
  } catch (_) {
    // ignore invalid token
  }
})();
