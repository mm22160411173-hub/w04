import { LabUtils } from '../../assets/js/utils.js';
import { ExcelHelper } from '../../assets/js/excel-helper.js';

// 內建範例資料（對應 doc/lcs_pb_recovery.csv）
const SAMPLE_DATA = [
  ['2026-08-01', 'LCS', 'Pb', 99.7], ['2026-08-02', 'LCS', 'Pb', 100],
  ['2026-08-03', 'LCS', 'Pb', 101.6], ['2026-08-04', 'LCS', 'Pb', 97],
  ['2026-08-05', 'LCS', 'Pb', 100.3], ['2026-08-06', 'LCS', 'Pb', 98.4],
  ['2026-08-07', 'LCS', 'Pb', 100], ['2026-08-08', 'LCS', 'Pb', 100.3],
  ['2026-08-09', 'LCS', 'Pb', 102.2], ['2026-08-10', 'LCS', 'Pb', 97],
  ['2026-08-11', 'LCS', 'Pb', 101.6], ['2026-08-12', 'LCS', 'Pb', 102.1],
  ['2026-08-13', 'LCS', 'Pb', 98.2], ['2026-08-14', 'LCS', 'Pb', 96.1],
  ['2026-08-15', 'LCS', 'Pb', 97.9], ['2026-08-16', 'LCS', 'Pb', 99.5],
  ['2026-08-17', 'LCS', 'Pb', 102.3], ['2026-08-18', 'LCS', 'Pb', 103],
  ['2026-08-19', 'LCS', 'Pb', 95.2], ['2026-08-20', 'LCS', 'Pb', 96.3],
  ['2026-08-21', 'LCS', 'Pb', 104.7], ['2026-08-22', 'LCS', 'Pb', 99.5],
  ['2026-08-23', 'LCS', 'Pb', 98.4], ['2026-08-24', 'LCS', 'Pb', 104.6],
  ['2026-08-25', 'LCS', 'Pb', 101.1], ['2026-08-26', 'LCS', 'Pb', 101.3],
  ['2026-08-27', 'LCS', 'Pb', 98.9], ['2026-08-28', 'LCS', 'Pb', 109.4],
  ['2026-08-29', 'LCS', 'Pb', 94], ['2026-08-30', 'LCS', 'Pb', 104.7],
  ['2026-08-31', 'LCS', 'Pb', 100.6], ['2026-09-01', 'LCS', 'Pb', 100.6],
  ['2026-09-02', 'LCS', 'Pb', 103.8], ['2026-09-03', 'LCS', 'Pb', 105.9],
  ['2026-09-04', 'LCS', 'Pb', 105.9], ['2026-09-05', 'LCS', 'Pb', 100.9],
  ['2026-09-06', 'LCS', 'Pb', 99.5], ['2026-09-07', 'LCS', 'Pb', 90.5],
  ['2026-09-08', 'LCS', 'Pb', 94.3], ['2026-09-09', 'LCS', 'Pb', 101]
];

let nextRowId = 1;
const state = {
  rows: [],
  pendingImportRows: null,
  chart: null,
  lastAnalysis: null
};

// DOM 元素參考
const el = {
  btnLoadSample: document.getElementById('btnLoadSample'),
  btnClearAll: document.getElementById('btnClearAll'),
  filterQcSample: document.getElementById('filterQcSample'),
  filterElement: document.getElementById('filterElement'),
  limitModeSelect: document.getElementById('limitModeSelect'),
  customLimitBlock: document.getElementById('customLimitBlock'),
  customLowerInput: document.getElementById('customLowerInput'),
  customUpperInput: document.getElementById('customUpperInput'),
  baselineModeSelect: document.getElementById('baselineModeSelect'),
  baselineNInput: document.getElementById('baselineNInput'),
  decimalSelect: document.getElementById('decimalSelect'),
  sciNotationCheck: document.getElementById('sciNotationCheck'),
  rule3sdCheck: document.getElementById('rule3sdCheck'),
  rule2sdCheck: document.getElementById('rule2sdCheck'),
  ruleShiftCheck: document.getElementById('ruleShiftCheck'),
  ruleTrendCheck: document.getElementById('ruleTrendCheck'),
  dropzone: document.getElementById('dropzone'),
  fileInput: document.getElementById('fileInput'),
  mappingPanel: document.getElementById('mappingPanel'),
  mapDate: document.getElementById('mapDate'),
  mapValue: document.getElementById('mapValue'),
  mapQcSample: document.getElementById('mapQcSample'),
  mapElement: document.getElementById('mapElement'),
  btnApplyMapping: document.getElementById('btnApplyMapping'),
  pasteTextarea: document.getElementById('pasteTextarea'),
  btnParsePaste: document.getElementById('btnParsePaste'),
  btnAddRow: document.getElementById('btnAddRow'),
  inputTableBody: document.getElementById('inputTableBody'),
  validationAlert: document.getElementById('validationAlert'),
  kpiCount: document.getElementById('kpiCount'),
  kpiCountSub: document.getElementById('kpiCountSub'),
  kpiMean: document.getElementById('kpiMean'),
  kpiCenterSub: document.getElementById('kpiCenterSub'),
  kpiSd: document.getElementById('kpiSd'),
  kpiRsdSub: document.getElementById('kpiRsdSub'),
  kpi2Sd: document.getElementById('kpi2Sd'),
  kpi3Sd: document.getElementById('kpi3Sd'),
  kpiPassRate: document.getElementById('kpiPassRate'),
  kpiAnomalyCount: document.getElementById('kpiAnomalyCount'),
  chartSubtitle: document.getElementById('chartSubtitle'),
  qcChartCanvas: document.getElementById('qcChartCanvas'),
  btnDownloadPng: document.getElementById('btnDownloadPng'),
  anomalySummaryBox: document.getElementById('anomalySummaryBox'),
  detailTableBody: document.getElementById('detailTableBody'),
  btnCopySummary: document.getElementById('btnCopySummary'),
  btnExportExcel: document.getElementById('btnExportExcel'),
  btnExportCsv: document.getElementById('btnExportCsv')
};

function createRow(date = '', qcSample = 'LCS', element = 'Pb', rawValue = '', excluded = false) {
  return {
    id: nextRowId++,
    date: String(date ?? '').trim(),
    qcSample: String(qcSample ?? '').trim() || '預設',
    element: String(element ?? '').trim() || '預設',
    rawValue: rawValue === null || rawValue === undefined ? '' : String(rawValue).trim(),
    excluded
  };
}

function fmt(val) {
  const decimals = parseInt(el.decimalSelect.value, 10) || 2;
  const useSci = el.sciNotationCheck.checked;
  return LabUtils.formatNumber(val, decimals, useSci, false);
}

function getSettings() {
  return {
    limitMode: el.limitModeSelect.value,
    customLower: parseFloat(el.customLowerInput.value),
    customUpper: parseFloat(el.customUpperInput.value),
    baselineMode: el.baselineModeSelect.value,
    baselineN: Math.max(2, parseInt(el.baselineNInput.value, 10) || 20),
    rules: {
      out3sd: el.rule3sdCheck.checked,
      out2sd: el.rule2sdCheck.checked,
      shift7: el.ruleShiftCheck.checked,
      trend6: el.ruleTrendCheck.checked
    }
  };
}

function updateFilterOptions() {
  const qcList = [...new Set(state.rows.map(r => r.qcSample).filter(Boolean))];
  const elList = [...new Set(state.rows.map(r => r.element).filter(Boolean))];

  const prevQc = el.filterQcSample.value;
  const prevEl = el.filterElement.value;

  el.filterQcSample.innerHTML = '';
  if (qcList.length === 0) {
    el.filterQcSample.innerHTML = '<option value="__ALL__">全部</option>';
  } else {
    if (qcList.length > 1) {
      el.filterQcSample.insertAdjacentHTML('beforeend', '<option value="__ALL__">全部類型</option>');
    }
    qcList.forEach(q => {
      el.filterQcSample.insertAdjacentHTML('beforeend', `<option value="${escapeHtml(q)}">${escapeHtml(q)}</option>`);
    });
    if ([...el.filterQcSample.options].some(o => o.value === prevQc)) {
      el.filterQcSample.value = prevQc;
    }
  }

  el.filterElement.innerHTML = '';
  if (elList.length === 0) {
    el.filterElement.innerHTML = '<option value="__ALL__">全部</option>';
  } else {
    if (elList.length > 1) {
      el.filterElement.insertAdjacentHTML('beforeend', '<option value="__ALL__">全部項目</option>');
    }
    elList.forEach(item => {
      el.filterElement.insertAdjacentHTML('beforeend', `<option value="${escapeHtml(item)}">${escapeHtml(item)}</option>`);
    });
    if ([...el.filterElement.options].some(o => o.value === prevEl)) {
      el.filterElement.value = prevEl;
    }
  }
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function renderInputTable() {
  if (state.rows.length === 0) {
    el.inputTableBody.innerHTML = '<tr><td colspan="5" style="text-align:center; color:var(--text-muted); padding:1.25rem;">尚無資料，請載入範例、匯入檔案或點擊「新增一列」</td></tr>';
    return;
  }

  el.inputTableBody.innerHTML = state.rows.map((row, idx) => {
    const isInvalid = row.rawValue !== '' && !LabUtils.isValidNumber(row.rawValue);
    return `
      <tr class="${isInvalid ? 'row-invalid' : ''}" data-id="${row.id}">
        <td><input type="text" class="form-control input-date" value="${escapeHtml(row.date)}" placeholder="如 2026-08-01"></td>
        <td><input type="text" class="form-control input-qc" value="${escapeHtml(row.qcSample)}" placeholder="LCS"></td>
        <td><input type="text" class="form-control input-el" value="${escapeHtml(row.element)}" placeholder="Pb"></td>
        <td><input type="text" class="form-control input-val mono" value="${escapeHtml(row.rawValue)}" placeholder="數值"></td>
        <td><button type="button" class="btn btn-danger btn-sm btn-del-row" title="刪除此列" aria-label="刪除第 ${idx + 1} 列">✕</button></td>
      </tr>
    `;
  }).join('');
}

function analyzeAndRender() {
  const settings = getSettings();
  const selQc = el.filterQcSample.value;
  const selEl = el.filterElement.value;

  const filtered = state.rows.filter(r => {
    const matchQc = !selQc || selQc === '__ALL__' || r.qcSample === selQc;
    const matchEl = !selEl || selEl === '__ALL__' || r.element === selEl;
    return matchQc && matchEl;
  });

  const warnings = [];
  const analyzedRows = filtered.map((r, idx) => {
    const isEmpty = r.rawValue === '';
    const isNum = !isEmpty && LabUtils.isValidNumber(r.rawValue);
    if (!isEmpty && !isNum) {
      warnings.push(`第 ${idx + 1} 列（${r.date || '未命名批次'}）數值「${r.rawValue}」格式錯誤，請輸入有效數字。`);
    }
    return {
      ...r,
      seq: idx + 1,
      value: isNum ? Number(r.rawValue) : null,
      valid: isNum,
      zScore: null,
      status: r.excluded ? 'excluded' : (isNum ? 'normal' : 'invalid'),
      triggers: []
    };
  });

  const validActive = analyzedRows.filter(r => r.valid && !r.excluded);
  const excludedCount = analyzedRows.filter(r => r.valid && r.excluded).length;

  let baselineRows = validActive;
  if (settings.baselineMode === 'firstN') {
    baselineRows = validActive.slice(0, settings.baselineN);
  }

  let mean = null;
  let sd = null;
  let rsd = null;
  let uwl = null;
  let lwl = null;
  let ucl = null;
  let lcl = null;

  if (baselineRows.length >= 2) {
    const vals = baselineRows.map(r => r.value);
    mean = vals.reduce((a, b) => a + b, 0) / vals.length;
    const variance = vals.reduce((a, b) => a + (b - mean) ** 2, 0) / (vals.length - 1);
    sd = Math.sqrt(variance);
    rsd = mean !== 0 ? (sd / Math.abs(mean)) * 100 : null;
    uwl = mean + 2 * sd;
    lwl = mean - 2 * sd;
    ucl = mean + 3 * sd;
    lcl = mean - 3 * sd;
    if (sd === 0) {
      warnings.push('基準期所有數值完全相同（標準差為 0），無法計算 Z-score 與統計界線變異。');
    }
  } else if (analyzedRows.some(r => r.valid)) {
    warnings.push('有效基準樣本數不足（至少需 2 筆），無法計算標準差與統計管制界線。');
  }

  const customValid = LabUtils.isValidNumber(settings.customLower) && LabUtils.isValidNumber(settings.customUpper) && settings.customLower < settings.customUpper;
  if (settings.limitMode !== 'stat' && !customValid) {
    warnings.push('自訂允收上限必須大於下限，且皆為有效數字。');
  }

  // 計算 Z-score 與單點界線規則
  analyzedRows.forEach(r => {
    if (!r.valid || r.excluded) return;
    if (mean !== null && sd !== null && sd > 0) {
      r.zScore = (r.value - mean) / sd;
    }

    const useStat = settings.limitMode === 'stat' || settings.limitMode === 'both';
    const useCustom = (settings.limitMode === 'custom' || settings.limitMode === 'both') && customValid;

    if (settings.rules.out3sd) {
      if (useStat && r.zScore !== null && Math.abs(r.zScore) > 3) {
        r.triggers.push('超出 ±3SD 管制線');
        r.status = 'danger';
      }
      if (useCustom && (r.value < settings.customLower || r.value > settings.customUpper)) {
        r.triggers.push(`超出自訂界線 (${settings.customLower}~${settings.customUpper})`);
        r.status = 'danger';
      }
    }

    if (settings.rules.out2sd && useStat && r.zScore !== null && Math.abs(r.zScore) > 2 && Math.abs(r.zScore) <= 3) {
      r.triggers.push('超出 ±2SD 警告線');
      if (r.status === 'normal') r.status = 'warning';
    }
  });

  // 趨勢規則（僅針對未排除且有效之序列點位）
  const centerForShift = (settings.limitMode === 'custom' && customValid)
    ? (settings.customLower + settings.customUpper) / 2
    : mean;

  if (settings.rules.shift7 && centerForShift !== null && validActive.length >= 7) {
    let side = 0;
    let run = [];
    validActive.forEach(r => {
      const s = r.value > centerForShift ? 1 : (r.value < centerForShift ? -1 : 0);
      if (s !== 0 && s === side) {
        run.push(r);
      } else {
        side = s;
        run = s !== 0 ? [r] : [];
      }
      if (run.length >= 7) {
        r.triggers.push(`連續 ${run.length} 點同側偏移`);
        r.status = 'danger';
      }
    });
  }

  if (settings.rules.trend6 && validActive.length >= 6) {
    let dir = 0;
    let run = [validActive[0]];
    for (let i = 1; i < validActive.length; i++) {
      const prev = validActive[i - 1];
      const curr = validActive[i];
      const d = curr.value > prev.value ? 1 : (curr.value < prev.value ? -1 : 0);
      if (d !== 0 && d === dir) {
        run.push(curr);
      } else {
        dir = d;
        run = d !== 0 ? [prev, curr] : [curr];
      }
      if (run.length >= 6) {
        curr.triggers.push(`連續 ${run.length} 點單調${dir > 0 ? '上升' : '下降'}`);
        curr.status = 'danger';
      }
    }
  }

  // 顯示警示
  if (warnings.length > 0) {
    el.validationAlert.style.display = 'flex';
    el.validationAlert.innerHTML = `⚠️ ${warnings.join(' ')}`;
  } else {
    el.validationAlert.style.display = 'none';
  }

  state.lastAnalysis = {
    rows: analyzedRows,
    validActiveCount: validActive.length,
    baselineCount: baselineRows.length,
    excludedCount,
    mean, sd, rsd, uwl, lwl, ucl, lcl,
    settings,
    customValid,
    selQc: selQc === '__ALL__' ? '全部' : selQc,
    selEl: selEl === '__ALL__' ? '全部' : selEl
  };

  renderSummaryCards(state.lastAnalysis);
  renderAnomalySummary(state.lastAnalysis);
  renderDetailTable(state.lastAnalysis);
  renderChart(state.lastAnalysis);
}

function renderSummaryCards(data) {
  el.kpiCount.textContent = String(data.validActiveCount);
  el.kpiCountSub.textContent = `基準點：${data.baselineCount}｜排除：${data.excludedCount}`;

  el.kpiMean.textContent = data.mean !== null ? fmt(data.mean) : '-';
  el.kpiSd.textContent = data.sd !== null ? fmt(data.sd) : '-';
  el.kpiRsdSub.textContent = data.rsd !== null ? `%RSD：${LabUtils.formatNumber(data.rsd, 2, false)}%` : '%RSD：-';

  el.kpi2Sd.textContent = (data.lwl !== null && data.uwl !== null) ? `${fmt(data.lwl)} ~ ${fmt(data.uwl)}` : '-';
  el.kpi3Sd.textContent = (data.lcl !== null && data.ucl !== null) ? `${fmt(data.lcl)} ~ ${fmt(data.ucl)}` : '-';

  const anomalies = data.rows.filter(r => r.valid && !r.excluded && (r.status === 'danger' || r.status === 'warning'));
  const dangerCount = data.rows.filter(r => r.valid && !r.excluded && r.status === 'danger').length;
  if (data.validActiveCount > 0) {
    const passRate = ((data.validActiveCount - dangerCount) / data.validActiveCount) * 100;
    el.kpiPassRate.textContent = `${passRate.toFixed(1)}%`;
    el.kpiAnomalyCount.textContent = `異常/警告：${anomalies.length} 筆`;
  } else {
    el.kpiPassRate.textContent = '-';
    el.kpiAnomalyCount.textContent = '異常：0 筆';
  }
}

function renderAnomalySummary(data) {
  if (data.validActiveCount === 0) {
    el.anomalySummaryBox.innerHTML = '<div class="alert alert-info" style="margin-bottom:0;">請載入範例資料或匯入數據以檢視品管判定結果。</div>';
    return;
  }

  const flagged = data.rows.filter(r => r.valid && !r.excluded && r.triggers.length > 0);
  if (flagged.length === 0) {
    el.anomalySummaryBox.innerHTML = '<div class="alert alert-success" style="margin-bottom:0;">✅ 品管狀態穩定，未偵測到超出界線或趨勢異常。</div>';
    return;
  }

  el.anomalySummaryBox.innerHTML = flagged.map(r => {
    const levelClass = r.status === 'danger' ? 'level-danger' : 'level-warning';
    const zText = r.zScore !== null ? `Z = ${r.zScore >= 0 ? '+' : ''}${r.zScore.toFixed(2)}` : 'Z = -';
    return `
      <div class="qc-anomaly-item ${levelClass}">
        <div>
          <strong>#${r.seq} ${escapeHtml(r.date || '未命名批次')}</strong>
          <span class="mono" style="margin-left:0.5rem;">數值：${fmt(r.value)}</span>
          <span class="mono" style="margin-left:0.5rem; opacity:0.85;">(${zText})</span>
        </div>
        <div><strong>${escapeHtml(r.triggers.join('、'))}</strong></div>
      </div>
    `;
  }).join('');
}

function renderDetailTable(data) {
  if (data.rows.length === 0) {
    el.detailTableBody.innerHTML = '<tr><td colspan="9" style="text-align:center; color:var(--text-muted); padding:1.25rem;">無符合篩選條件的資料</td></tr>';
    return;
  }

  const badgeMap = {
    normal: '<span class="badge badge-success">正常</span>',
    warning: '<span class="badge badge-warning">警告</span>',
    danger: '<span class="badge badge-danger">失控 / 異常</span>',
    excluded: '<span class="badge badge-excluded">已排除</span>',
    invalid: '<span class="badge badge-danger">格式錯誤</span>'
  };

  el.detailTableBody.innerHTML = data.rows.map(r => {
    const zStr = r.zScore !== null ? `${r.zScore >= 0 ? '+' : ''}${r.zScore.toFixed(2)}` : '-';
    const valStr = r.valid ? fmt(r.value) : escapeHtml(r.rawValue || '-');
    return `
      <tr class="${r.excluded ? 'row-excluded' : ''}">
        <td style="text-align:center;">
          <input type="checkbox" class="chk-exclude" data-id="${r.id}" ${r.excluded ? 'checked' : ''} aria-label="排除第 ${r.seq} 筆">
        </td>
        <td class="mono">${r.seq}</td>
        <td>${escapeHtml(r.date || '-')}</td>
        <td>${escapeHtml(r.qcSample)}</td>
        <td>${escapeHtml(r.element)}</td>
        <td class="mono">${valStr}</td>
        <td class="mono">${zStr}</td>
        <td>${badgeMap[r.status] || ''}</td>
        <td style="font-size:0.82rem; color:var(--text-secondary);">${escapeHtml(r.triggers.join('、') || '-')}</td>
      </tr>
    `;
  }).join('');
}

function renderChart(data) {
  const validRows = data.rows.filter(r => r.valid);
  el.chartSubtitle.textContent = validRows.length > 0
    ? `QC 樣品：${data.selQc}｜元素：${data.selEl}｜共 ${validRows.length} 筆（含排除 ${data.excludedCount} 筆）`
    : '尚未載入有效數據';

  if (state.chart) {
    state.chart.destroy();
    state.chart = null;
  }
  if (validRows.length === 0) return;

  const labels = validRows.map(r => r.date || `#${r.seq}`);
  const activePoints = validRows.map(r => (r.excluded ? null : r.value));
  const excludedPoints = validRows.map(r => (r.excluded ? r.value : null));

  const pointColors = validRows.map(r => {
    if (r.status === 'danger') return '#d32f2f';
    if (r.status === 'warning') return '#ed6c02';
    return '#1976d2';
  });
  const pointRadii = validRows.map(r => (r.status === 'danger' || r.status === 'warning' ? 6 : 4));

  const datasets = [
    {
      label: '實測值',
      data: activePoints,
      borderColor: '#1976d2',
      backgroundColor: pointColors,
      pointBackgroundColor: pointColors,
      pointBorderColor: '#ffffff',
      pointBorderWidth: 1.5,
      pointRadius: pointRadii,
      pointHoverRadius: 7,
      tension: 0.1,
      spanGaps: true,
      order: 1
    }
  ];

  if (data.excludedCount > 0) {
    datasets.push({
      label: '已排除點位',
      data: excludedPoints,
      showLine: false,
      borderColor: '#64748b',
      backgroundColor: '#ffffff',
      pointBorderColor: '#64748b',
      pointBorderWidth: 2,
      pointRadius: 5,
      order: 0
    });
  }

  const makeLine = (label, val, color, dash = []) => ({
    label,
    data: labels.map(() => val),
    borderColor: color,
    borderWidth: 1.5,
    borderDash: dash,
    pointRadius: 0,
    pointHoverRadius: 0,
    fill: false,
    order: 2
  });

  const { limitMode } = data.settings;
  const showStat = (limitMode === 'stat' || limitMode === 'both') && data.mean !== null;
  const showCustom = (limitMode === 'custom' || limitMode === 'both') && data.customValid;

  if (showStat) {
    datasets.push(makeLine('平均值 (CL)', data.mean, '#2e7d32', []));
    if (data.sd > 0) {
      datasets.push(makeLine('+2SD (UWL)', data.uwl, '#ed6c02', [6, 4]));
      datasets.push(makeLine('-2SD (LWL)', data.lwl, '#ed6c02', [6, 4]));
      datasets.push(makeLine('+3SD (UCL)', data.ucl, '#d32f2f', [10, 5]));
      datasets.push(makeLine('-3SD (LCL)', data.lcl, '#d32f2f', [10, 5]));
    }
  }

  if (showCustom) {
    datasets.push(makeLine('自訂上限', data.settings.customUpper, '#7b1fa2', [2, 3]));
    datasets.push(makeLine('自訂下限', data.settings.customLower, '#7b1fa2', [2, 3]));
  }

  const whiteBgPlugin = {
    id: 'whiteBackground',
    beforeDraw: (chart) => {
      const ctx = chart.canvas.getContext('2d');
      ctx.save();
      ctx.globalCompositeOperation = 'destination-over';
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, chart.width, chart.height);
      ctx.restore();
    }
  };

  state.chart = new Chart(el.qcChartCanvas, {
    type: 'line',
    data: { labels, datasets },
    plugins: [whiteBgPlugin],
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: { position: 'bottom', labels: { boxWidth: 14, font: { size: 11 } } },
        tooltip: {
          callbacks: {
            afterBody: (items) => {
              const idx = items[0]?.dataIndex;
              if (idx === undefined) return '';
              const r = validRows[idx];
              if (!r) return '';
              const lines = [];
              if (r.excluded) lines.push('狀態：已排除計算');
              if (r.zScore !== null) lines.push(`Z-score：${r.zScore >= 0 ? '+' : ''}${r.zScore.toFixed(2)}`);
              if (r.triggers.length > 0) lines.push(`觸發規則：${r.triggers.join('、')}`);
              return lines;
            }
          }
        }
      },
      scales: {
        x: { title: { display: true, text: '日期 / 批次' } },
        y: { title: { display: true, text: '數值 / 回收率' } }
      }
    }
  });
}

// 欄位自動偵測與匯入邏輯
function detectColumns(headers) {
  const findIdx = (patterns) => headers.findIndex(h => patterns.some(p => String(h).toLowerCase().includes(p)));
  return {
    date: findIdx(['date', '日期', '批次', 'time']),
    qc: findIdx(['qc', 'sample', '樣品', '類型']),
    el: findIdx(['element', '元素', '項目', 'analyte']),
    val: findIdx(['recovery', '回收', 'value', '數值', '濃度', 'result', 'conc'])
  };
}

function populateMappingPanel(rawRows) {
  if (!rawRows || rawRows.length < 2) {
    LabUtils.showToast('檔案內容不足兩列，無法解析標頭與數據', 'warning');
    return;
  }
  state.pendingImportRows = rawRows;
  const headers = rawRows[0].map((h, i) => String(h || `欄位 ${i + 1}`));
  const auto = detectColumns(headers);

  const fillSelect = (selectEl, defaultIdx, allowNone = true) => {
    selectEl.innerHTML = allowNone ? '<option value="-1">（無此欄位）</option>' : '';
    headers.forEach((h, i) => {
      selectEl.insertAdjacentHTML('beforeend', `<option value="${i}">${escapeHtml(h)}</option>`);
    });
    if (defaultIdx >= 0) selectEl.value = String(defaultIdx);
  };

  fillSelect(el.mapDate, auto.date, true);
  fillSelect(el.mapQcSample, auto.qc, true);
  fillSelect(el.mapElement, auto.el, true);
  fillSelect(el.mapValue, auto.val >= 0 ? auto.val : headers.length - 1, false);
  el.mappingPanel.style.display = 'block';
}

function applyMappedImport() {
  if (!state.pendingImportRows) return;
  const iDate = parseInt(el.mapDate.value, 10);
  const iQc = parseInt(el.mapQcSample.value, 10);
  const iEl = parseInt(el.mapElement.value, 10);
  const iVal = parseInt(el.mapValue.value, 10);

  const imported = state.pendingImportRows.slice(1)
    .filter(row => row.some(cell => cell !== undefined && cell !== null && String(cell).trim() !== ''))
    .map((row, idx) => createRow(
      iDate >= 0 ? row[iDate] : `批次 ${idx + 1}`,
      iQc >= 0 ? row[iQc] : 'LCS',
      iEl >= 0 ? row[iEl] : '預設項目',
      row[iVal]
    ));

  state.rows = imported;
  state.pendingImportRows = null;
  el.mappingPanel.style.display = 'none';
  refreshAll();
  LabUtils.showToast(`成功匯入 ${imported.length} 筆資料！`, 'success');
}

function refreshAll() {
  updateFilterOptions();
  renderInputTable();
  analyzeAndRender();
}

// 事件綁定
el.btnLoadSample.addEventListener('click', () => {
  state.rows = SAMPLE_DATA.map(([d, q, e, v]) => createRow(d, q, e, v));
  el.mappingPanel.style.display = 'none';
  refreshAll();
  LabUtils.showToast('已載入 Pb LCS 回收率範例資料（40 筆）', 'success');
});

el.btnClearAll.addEventListener('click', () => {
  state.rows = [];
  state.pendingImportRows = null;
  el.mappingPanel.style.display = 'none';
  el.pasteTextarea.value = '';
  refreshAll();
  LabUtils.showToast('已清除全部資料', 'info');
});

el.btnAddRow.addEventListener('click', () => {
  state.rows.push(createRow('', el.filterQcSample.value !== '__ALL__' ? el.filterQcSample.value : 'LCS', el.filterElement.value !== '__ALL__' ? el.filterElement.value : 'Pb', ''));
  refreshAll();
});

el.inputTableBody.addEventListener('input', (e) => {
  const tr = e.target.closest('tr');
  if (!tr) return;
  const row = state.rows.find(r => r.id === Number(tr.dataset.id));
  if (!row) return;

  if (e.target.classList.contains('input-date')) row.date = e.target.value.trim();
  if (e.target.classList.contains('input-qc')) row.qcSample = e.target.value.trim() || '預設';
  if (e.target.classList.contains('input-el')) row.element = e.target.value.trim() || '預設';
  if (e.target.classList.contains('input-val')) {
    row.rawValue = e.target.value.trim();
    tr.classList.toggle('row-invalid', row.rawValue !== '' && !LabUtils.isValidNumber(row.rawValue));
  }
  updateFilterOptions();
  analyzeAndRender();
});

el.inputTableBody.addEventListener('click', (e) => {
  if (!e.target.classList.contains('btn-del-row')) return;
  const tr = e.target.closest('tr');
  state.rows = state.rows.filter(r => r.id !== Number(tr.dataset.id));
  refreshAll();
});

el.detailTableBody.addEventListener('change', (e) => {
  if (!e.target.classList.contains('chk-exclude')) return;
  const row = state.rows.find(r => r.id === Number(e.target.dataset.id));
  if (row) {
    row.excluded = e.target.checked;
    analyzeAndRender();
  }
});

// 設定變更監聽
[
  el.filterQcSample, el.filterElement, el.limitModeSelect,
  el.customLowerInput, el.customUpperInput, el.baselineModeSelect,
  el.baselineNInput, el.decimalSelect, el.sciNotationCheck,
  el.rule3sdCheck, el.rule2sdCheck, el.ruleShiftCheck, el.ruleTrendCheck
].forEach(ctrl => {
  ctrl.addEventListener('change', () => {
    el.baselineNInput.style.display = el.baselineModeSelect.value === 'firstN' ? 'inline-block' : 'none';
    analyzeAndRender();
  });
});

// 檔案拖曳與上傳
el.dropzone.addEventListener('click', () => el.fileInput.click());
el.dropzone.addEventListener('dragover', (e) => {
  e.preventDefault();
  el.dropzone.classList.add('dragover');
});
el.dropzone.addEventListener('dragleave', () => el.dropzone.classList.remove('dragover'));
el.dropzone.addEventListener('drop', async (e) => {
  e.preventDefault();
  el.dropzone.classList.remove('dragover');
  const file = e.dataTransfer.files[0];
  if (file) await handleFileUpload(file);
});
el.fileInput.addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (file) await handleFileUpload(file);
  el.fileInput.value = '';
});

async function handleFileUpload(file) {
  try {
    const rawRows = await ExcelHelper.parseFile(file);
    populateMappingPanel(rawRows);
  } catch (err) {
    LabUtils.showToast(err.message || '檔案解析失敗', 'danger');
  }
}

el.btnApplyMapping.addEventListener('click', applyMappedImport);

el.btnParsePaste.addEventListener('click', () => {
  const text = el.pasteTextarea.value.trim();
  if (!text) {
    LabUtils.showToast('請先貼上資料內容', 'warning');
    return;
  }
  const parsed = ExcelHelper.parseCsvText(text);
  if (parsed.length === 0) return;

  // 判斷首列是否為標頭（最後一欄非數字則視為標頭）
  const firstRowLastCell = parsed[0][parsed[0].length - 1];
  if (!LabUtils.isValidNumber(firstRowLastCell) && parsed.length >= 2) {
    populateMappingPanel(parsed);
  } else {
    state.rows = parsed.map((cols, idx) => {
      if (cols.length >= 4) return createRow(cols[0], cols[1], cols[2], cols[3]);
      if (cols.length === 2) return createRow(cols[0], 'LCS', '預設', cols[1]);
      return createRow(`批次 ${idx + 1}`, 'LCS', '預設', cols[0]);
    });
    refreshAll();
    LabUtils.showToast(`已解析 ${state.rows.length} 筆貼上資料`, 'success');
  }
});

// 匯出與複製
el.btnDownloadPng.addEventListener('click', () => {
  if (!state.chart) {
    LabUtils.showToast('尚無圖表可下載', 'warning');
    return;
  }
  const link = document.createElement('a');
  link.download = `QC_管制圖_${ExcelHelper.getTimestamp()}.png`;
  link.href = state.chart.toBase64Image('image/png', 1.0);
  link.click();
});

el.btnCopySummary.addEventListener('click', () => {
  const d = state.lastAnalysis;
  if (!d || d.validActiveCount === 0) {
    LabUtils.showToast('尚無有效計算結果可複製', 'warning');
    return;
  }
  const anomalies = d.rows.filter(r => r.valid && !r.excluded && r.triggers.length > 0);
  const text = [
    `【QC 管制圖摘要】${d.selQc} - ${d.selEl}`,
    `有效樣本數：${d.validActiveCount}（基準點：${d.baselineCount}，排除：${d.excludedCount}）`,
    `平均值 (Mean)：${d.mean !== null ? fmt(d.mean) : '-'}`,
    `標準差 (SD)：${d.sd !== null ? fmt(d.sd) : '-'}（%RSD：${d.rsd !== null ? d.rsd.toFixed(2) + '%' : '-'}）`,
    `±2SD 警告界線：${d.lwl !== null ? `${fmt(d.lwl)} ~ ${fmt(d.uwl)}` : '-'}`,
    `±3SD 管制界線：${d.lcl !== null ? `${fmt(d.lcl)} ~ ${fmt(d.ucl)}` : '-'}`,
    `異常／警告筆數：${anomalies.length}`,
    ...anomalies.map(a => `  - #${a.seq} ${a.date}: ${fmt(a.value)} (${a.triggers.join('、')})`)
  ].join('\n');
  LabUtils.copyToClipboard(text, '已複製 QC 管制圖摘要！');
});

function buildExportRows() {
  const d = state.lastAnalysis;
  if (!d || d.rows.length === 0) return null;
  const header = ['序號', '日期/批次', 'QC樣品', '元素', '數值', 'Z-score', '排除計算', '判定狀態', '觸發規則'];
  const statusLabel = { normal: '正常', warning: '警告', danger: '失控/異常', excluded: '已排除', invalid: '格式錯誤' };
  const body = d.rows.map(r => [
    r.seq,
    r.date,
    r.qcSample,
    r.element,
    r.valid ? r.value : r.rawValue,
    r.zScore !== null ? Number(r.zScore.toFixed(4)) : '',
    r.excluded ? '是' : '否',
    statusLabel[r.status] || '',
    r.triggers.join('；')
  ]);
  return [header, ...body];
}

el.btnExportExcel.addEventListener('click', () => {
  const rows = buildExportRows();
  if (!rows) {
    LabUtils.showToast('尚無資料可匯出', 'warning');
    return;
  }
  ExcelHelper.exportExcel(rows, `QC_管制圖_${ExcelHelper.getTimestamp()}.xlsx`, 'QC管制圖明細');
});

el.btnExportCsv.addEventListener('click', () => {
  const rows = buildExportRows();
  if (!rows) {
    LabUtils.showToast('尚無資料可匯出', 'warning');
    return;
  }
  ExcelHelper.exportCsv(rows, `QC_管制圖_${ExcelHelper.getTimestamp()}.csv`);
});

// 初始化
refreshAll();
