// ======================================================
// HeadFlow - app.js
// Personnel & Labor Cost Analysis Dashboard
// ======================================================

(function () {
  'use strict';

  // ===== GLOBAL STATE =====
  let dmrData = null;
  let costData = null;
  let mergedData = null;
  let personnelChart = null;
  let costPieChart = null;
  let trendChartInstance = null;
  let currentTab = 'total';

  const STORAGE_KEY = 'headflow_history';

  // Chart.js default settings for brand colors
  Chart.defaults.font.family = "'Inter', system-ui, sans-serif";
  Chart.defaults.font.size = 12;

  // ===== UTILITIES =====
  function formatNum(n, decimals = 0) {
    if (n === null || n === undefined || isNaN(n)) return '-';
    return Number(n).toLocaleString('ko-KR', {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals
    });
  }

  function safeParseFloat(val) {
    if (val === null || val === undefined || val === '') return 0;
    const num = parseFloat(String(val).replace(/,/g, ''));
    return isNaN(num) ? 0 : num;
  }

  // ===== FILE UPLOAD HANDLING =====
  function setupFileUpload(zoneId, fileId, statusId, callback) {
    const zone = document.getElementById(zoneId);
    const input = document.getElementById(fileId);
    const status = document.getElementById(statusId);
    if (!zone || !input || !status) return;

    zone.addEventListener('click', () => input.click());

    zone.addEventListener('dragover', (e) => {
      e.preventDefault();
      zone.classList.add('drag-over');
    });

    zone.addEventListener('dragleave', () => {
      zone.classList.remove('drag-over');
    });

    zone.addEventListener('drop', (e) => {
      e.preventDefault();
      zone.classList.remove('drag-over');
      const file = e.dataTransfer.files[0];
      if (file) {
        input.files = e.dataTransfer.files;
        processFile(file, zone, status, callback);
      }
    });

    input.addEventListener('change', (e) => {
      const file = e.target.files[0];
      if (file) {
        processFile(file, zone, status, callback);
      }
    });
  }

  function processFile(file, zone, statusEl, callback) {
    statusEl.innerHTML = '<i class="fas fa-check-circle text-green-500 mr-1"></i>' + file.name;
    zone.classList.add('done');

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        callback(workbook);
        checkFilesReady();
      } catch (err) {
        statusEl.innerHTML = '<i class="fas fa-circle-xmark text-red-500 mr-1"></i>파일 읽기 오류';
        zone.classList.remove('done');
        console.error('File parse error:', err);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function checkFilesReady() {
    const btn = document.getElementById('analyzeBtn');
    if (!btn) return;
    if (dmrData && costData) {
      btn.disabled = false;
      btn.innerHTML = '<i class="fas fa-rocket mr-2"></i>분석 시작';
    }
  }

  // ===== DEPARTMENT MAPPING =====
  function getMappedDept(majorName) {
    if (!majorName) return '기타';
    const m = majorName.toUpperCase().replace(/\n/g, ' ');
    if (m.includes('HR-GA')) return '경영지원팀';
    if (m.includes('혁신') || m.includes('INNOVATION')) return '혁신(현)';
    if (m.includes('MAINTENANCE') || m.includes('공무')) return '공무';
    if (m.includes('PRODUCTION') || m.includes('생산관리')) return '생산관리';
    if (m.includes('R&D') || m.includes('연구실') || m.includes('개발')) return '개발';
    if (m.includes('SALES') || m.includes('영업')) return '영업(사)';
    if (m.includes('MATERIAL') || m.includes('구매자재')) return '구매/자재(사)';
    if (m.includes('QC') || m.includes('품질')) return '품질(현)';
    if (m.includes('INJECTION') || m.includes('사출')) return 'Injection+금형';
    if (m.includes('MOLD') || m.includes('금형')) return 'Injection+금형';
    return majorName;
  }

  // ===== DMR PARSER =====
  function parseDMR(workbook) {
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const data = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

    console.log('[DMR] Parsing started, total rows:', data.length);

    let headerRow = -1;
    for (let i = 0; i < Math.min(data.length, 30); i++) {
      const rowStr = JSON.stringify(data[i]);
      if (rowStr.includes('부서') && rowStr.includes('Team')) {
        headerRow = i;
        console.log('[DMR] Header found at row:', i);
        break;
      }
    }

    if (headerRow === -1) {
      alert('DMR 헤더를 찾을 수 없습니다. "부서"와 "Team" 키워드가 포함된 헤더 행이 필요합니다.');
      return null;
    }

    const rows = [];
    let currentMajor = '';
    let currentDetail = '';

    for (let i = headerRow + 2; i < data.length; i++) {
      const row = data[i];
      if (!row || row.length < 11) continue;

      const rawMajor = row[0] && String(row[0]).trim() !== '' ? String(row[0]).trim() : currentMajor;
      const detail = row[1] && String(row[1]).trim() !== '' ? String(row[1]).trim() : currentDetail;
      const position = row[2] ? String(row[2]).trim() : '';

      // Skip totals/subtotals
      const posUpper = position.toUpperCase();
      if (posUpper.includes('TOTAL') || posUpper.includes('합계') || posUpper.includes('소계') || posUpper.includes('S-TOTAL')) continue;
      if (!row[2] && !row[5]) continue;

      currentMajor = rawMajor;
      currentDetail = detail;

      const major = rawMajor.split('(')[0].trim();

      const dj1TO = safeParseFloat(row[5]);
      const dj2TO = safeParseFloat(row[6]);
      let totalTO = safeParseFloat(row[7]);
      const dj1Actual = safeParseFloat(row[8]);
      const dj2Actual = safeParseFloat(row[9]);
      let totalActual = safeParseFloat(row[10]);

      // Auto-calculate if Total is 0 but sub-columns have data
      if (totalTO === 0 && (dj1TO > 0 || dj2TO > 0)) {
        totalTO = dj1TO + dj2TO;
      }
      if (totalActual === 0 && (dj1Actual > 0 || dj2Actual > 0)) {
        totalActual = dj1Actual + dj2Actual;
      }

      if (totalTO > 0 || totalActual > 0) {
        rows.push({
          majorTeam: major,
          team: detail.replace(/\n/g, ' '),
          position: position,
          type: row[4] ? String(row[4]).trim() : '',
          dj1TO, dj2TO, totalTO,
          dj1Actual, dj2Actual, totalActual
        });
      }
    }

    console.log('[DMR] Parsing complete:', rows.length, 'rows');
    return rows;
  }

  // ===== COST PARSER =====
  function parseCost(workbook) {
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const data = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });

    let startRow = -1;
    for (let i = 0; i < Math.min(data.length, 100); i++) {
      const rowStr = JSON.stringify(data[i]).replace(/\s/g, '');
      if (rowStr.includes('급여') && rowStr.includes('현황')) {
        startRow = i + 1;
        break;
      }
    }
    if (startRow === -1) startRow = 0;

    const costRows = [];
    for (let i = startRow; i < Math.min(data.length, startRow + 50); i++) {
      const row = data[i];
      if (!row || row.length < 4) continue;

      const deptName = row[0] ? String(row[0]).trim() : '';
      if (!deptName) continue;

      const rowStr = JSON.stringify(row).toUpperCase();
      if (rowStr.includes('TOTAL') || rowStr.includes('합계') || rowStr.includes('급여')) continue;

      const nums = [];
      for (let j = 3; j < row.length; j++) {
        const cell = row[j];
        if (cell !== null && cell !== undefined) {
          const num = safeParseFloat(cell);
          if (num > 0) nums.push(num);
        }
      }

      if (nums.length > 0) {
        costRows.push({
          costDept: deptName,
          dj1Cost: nums[0] || 0,
          dj2Cost: nums[1] || 0,
          dj3Cost: nums[2] || 0,
          totalCost: Math.max(...nums)
        });
      }
    }

    console.log('[COST] Parsing complete:', costRows.length, 'departments');
    return costRows;
  }

  // ===== DATA MERGE =====
  function mergeAndCalculate(dmr, cost) {
    const costMap = {};
    cost.forEach(c => {
      costMap[String(c.costDept).trim().toUpperCase()] = c;
    });

    return dmr.map(row => {
      const mappedDept = getMappedDept(row.majorTeam);
      const costKey = String(mappedDept).trim().toUpperCase();
      const costInfo = costMap[costKey] || { dj1Cost: 0, dj2Cost: 0, totalCost: 0 };

      // FTE weight
      const posUpper = row.position.toUpperCase();
      const weight = (posUpper.includes('MANAGER') || posUpper.includes('STAFF') || posUpper.includes('OFFICE')) ? 1.0 : 0.85;
      const fte = row.totalActual * weight;

      const totalActualSafe = row.totalActual || 1; // prevent division by zero

      return {
        ...row,
        mappedDept,
        dj1Cost: costInfo.dj1Cost,
        dj2Cost: costInfo.dj2Cost,
        totalCost: costInfo.totalCost,
        fte,
        dj1FTE: fte * (row.dj1Actual / totalActualSafe),
        dj2FTE: fte * (row.dj2Actual / totalActualSafe)
      };
    });
  }

  // ===== ENTITY SELECTOR (helper for tab-based filtering) =====
  function getEntityValue(row, entity, fields) {
    const [totalField, dj1Field, dj2Field] = fields;
    if (entity === 'total') return row[totalField];
    if (entity === 'dj1') return row[dj1Field];
    return row[dj2Field];
  }

  // ===== ANALYZE & RENDER =====
  function analyzeData() {
    if (!dmrData || !costData) return;
    mergedData = mergeAndCalculate(dmrData, costData);
    document.getElementById('resultsSection').classList.remove('hidden');

    // Scroll to results
    setTimeout(() => {
      document.getElementById('resultsSection').scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 100);

    renderDashboard(currentTab);
  }

  function renderDashboard(entity) {
    currentTab = entity;
    if (!mergedData) return;

    const osDJ1Val = safeParseFloat(document.getElementById('osDJ1').value);
    const osDJ2Val = safeParseFloat(document.getElementById('osDJ2').value);
    const osVal = entity === 'total' ? (osDJ1Val + osDJ2Val) : (entity === 'dj1' ? osDJ1Val : osDJ2Val);

    const osCostDJ1 = safeParseFloat(document.getElementById('osCostDJ1').value);
    const osCostDJ2 = safeParseFloat(document.getElementById('osCostDJ2').value);
    const osCostVal = entity === 'total' ? (osCostDJ1 + osCostDJ2) : (entity === 'dj1' ? osCostDJ1 : osCostDJ2);

    // Calculate KPIs
    let totalTO = 0, totalActual = 0, totalFTE = 0;
    mergedData.forEach(row => {
      totalTO += getEntityValue(row, entity, ['totalTO', 'dj1TO', 'dj2TO']);
      totalActual += getEntityValue(row, entity, ['totalActual', 'dj1Actual', 'dj2Actual']);
      totalFTE += getEntityValue(row, entity, ['fte', 'dj1FTE', 'dj2FTE']);
    });
    totalFTE += osVal;

    // Unique department cost calculation
    const deptCosts = {};
    mergedData.forEach(row => {
      const dept = row.mappedDept;
      const cost = getEntityValue(row, entity, ['totalCost', 'dj1Cost', 'dj2Cost']);
      deptCosts[dept] = Math.max(deptCosts[dept] || 0, cost);
    });
    const baseCost = Object.values(deptCosts).reduce((sum, v) => sum + v, 0);
    const totalCost = baseCost + (osCostVal * 1000000);

    const gap = totalTO - totalFTE;
    const leakageRatio = totalTO > 0 ? gap / totalTO : 0;
    const ghostSalary = totalCost * Math.max(0, leakageRatio);
    const avgCost = totalFTE > 0 ? totalCost / totalFTE : 0;

    // Update KPI cards
    document.getElementById('metric-to').textContent = formatNum(Math.round(totalTO)) + '명';
    document.getElementById('metric-actual').textContent = formatNum(Math.round(totalActual)) + '명';
    document.getElementById('metric-fte').textContent = totalFTE.toFixed(1) + '명';
    document.getElementById('metric-cost').textContent = formatNum(Math.round(totalCost / 1e6)) + 'M';
    document.getElementById('metric-loss').textContent = formatNum(Math.round(ghostSalary / 1e6), 1) + 'M';
    document.getElementById('metric-avg').textContent = (avgCost / 1e6).toFixed(1) + 'M';

    // Render charts and table
    renderPersonnelChart(mergedData, entity);
    renderCostChart(mergedData, entity);
    renderDataTable(mergedData, entity);
  }

  // ===== CHARTS =====
  const brandColors = {
    bar: ['rgba(30, 42, 174, 0.7)', 'rgba(59, 94, 245, 0.7)', 'rgba(96, 133, 250, 0.7)'],
    barBorder: ['#1e2aae', '#3b5ef5', '#6085fa'],
    pie: [
      '#3b5ef5', '#6085fa', '#93aefd', '#1e2aae',
      '#22c55e', '#f59e0b', '#ef4444', '#8b5cf6',
      '#06b6d4', '#ec4899', '#14b8a6', '#f97316'
    ]
  };

  function renderPersonnelChart(data, entity) {
    const teams = {};
    data.forEach(row => {
      const team = row.majorTeam;
      if (!teams[team]) teams[team] = { to: 0, actual: 0, fte: 0 };
      teams[team].to += getEntityValue(row, entity, ['totalTO', 'dj1TO', 'dj2TO']);
      teams[team].actual += getEntityValue(row, entity, ['totalActual', 'dj1Actual', 'dj2Actual']);
      teams[team].fte += getEntityValue(row, entity, ['fte', 'dj1FTE', 'dj2FTE']);
    });

    const labels = Object.keys(teams);
    if (personnelChart) personnelChart.destroy();

    const ctx = document.getElementById('personnelChart');
    if (!ctx) return;

    personnelChart = new Chart(ctx.getContext('2d'), {
      type: 'bar',
      data: {
        labels,
        datasets: [
          {
            label: '정원',
            data: labels.map(t => teams[t].to),
            backgroundColor: brandColors.bar[0],
            borderColor: brandColors.barBorder[0],
            borderWidth: 1,
            borderRadius: 4
          },
          {
            label: '현원',
            data: labels.map(t => teams[t].actual),
            backgroundColor: brandColors.bar[1],
            borderColor: brandColors.barBorder[1],
            borderWidth: 1,
            borderRadius: 4
          },
          {
            label: '실질 FTE',
            data: labels.map(t => teams[t].fte),
            backgroundColor: brandColors.bar[2],
            borderColor: brandColors.barBorder[2],
            borderWidth: 1,
            borderRadius: 4
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: true,
        plugins: {
          legend: { position: 'top', labels: { usePointStyle: true, padding: 16 } }
        },
        scales: {
          y: { beginAtZero: true, grid: { color: '#f1f5f9' } },
          x: { grid: { display: false }, ticks: { maxRotation: 45, minRotation: 0 } }
        }
      }
    });
  }

  function renderCostChart(data, entity) {
    const depts = {};
    data.forEach(row => {
      const dept = row.mappedDept;
      const cost = getEntityValue(row, entity, ['totalCost', 'dj1Cost', 'dj2Cost']);
      depts[dept] = Math.max(depts[dept] || 0, cost);
    });

    const labels = Object.keys(depts).filter(d => depts[d] > 0);
    const values = labels.map(d => depts[d]);

    if (costPieChart) costPieChart.destroy();

    const ctx = document.getElementById('costChart');
    if (!ctx) return;

    costPieChart = new Chart(ctx.getContext('2d'), {
      type: 'doughnut',
      data: {
        labels,
        datasets: [{
          data: values,
          backgroundColor: brandColors.pie.slice(0, labels.length),
          borderWidth: 2,
          borderColor: '#fff'
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: true,
        cutout: '55%',
        plugins: {
          legend: {
            position: 'right',
            labels: { usePointStyle: true, padding: 12, font: { size: 11 } }
          }
        }
      }
    });
  }

  // ===== DATA TABLE =====
  function renderDataTable(data, entity) {
    const tbody = document.getElementById('mainTableBody');
    if (!tbody) return;
    tbody.innerHTML = '';

    data.forEach((row, idx) => {
      const to = getEntityValue(row, entity, ['totalTO', 'dj1TO', 'dj2TO']);
      const actual = getEntityValue(row, entity, ['totalActual', 'dj1Actual', 'dj2Actual']);
      const fte = getEntityValue(row, entity, ['fte', 'dj1FTE', 'dj2FTE']);
      const cost = getEntityValue(row, entity, ['totalCost', 'dj1Cost', 'dj2Cost']);

      const tr = document.createElement('tr');
      tr.className = idx % 2 === 0 ? '' : 'bg-gray-50/50';
      tr.innerHTML =
        '<td class="text-gray-700 font-medium">' + escapeHtml(row.majorTeam) + '</td>' +
        '<td class="text-gray-600">' + escapeHtml(row.position) + '</td>' +
        '<td class="text-right text-gray-700">' + formatNum(to) + '</td>' +
        '<td class="text-right text-gray-700">' + formatNum(actual) + '</td>' +
        '<td class="text-right text-royal-700 font-medium">' + fte.toFixed(2) + '</td>' +
        '<td class="text-right text-gray-700">' + formatNum(Math.round(cost / 1e6)) + 'M</td>';
      tbody.appendChild(tr);
    });
  }

  function escapeHtml(str) {
    const div = document.createElement('div');
    div.textContent = str || '';
    return div.innerHTML;
  }

  // ===== EXCEL EXPORT =====
  function exportToExcel() {
    if (!mergedData) return;

    const osDJ1Val = safeParseFloat(document.getElementById('osDJ1').value);
    const osDJ2Val = safeParseFloat(document.getElementById('osDJ2').value);

    const exportData = mergedData.map(row => ({
      '부서': row.majorTeam,
      '팀': row.team,
      '직위': row.position,
      '구분': row.type,
      'DJ1_정원': row.dj1TO,
      'DJ1_현원': row.dj1Actual,
      'DJ1_FTE': parseFloat(row.dj1FTE.toFixed(2)),
      'DJ1_인건비': Math.round(row.dj1Cost),
      'DJ2_정원': row.dj2TO,
      'DJ2_현원': row.dj2Actual,
      'DJ2_FTE': parseFloat(row.dj2FTE.toFixed(2)),
      'DJ2_인건비': Math.round(row.dj2Cost),
      'Total_정원': row.totalTO,
      'Total_현원': row.totalActual,
      'Total_FTE': parseFloat(row.fte.toFixed(2)),
      'Total_인건비': Math.round(row.totalCost),
      '매핑부서': row.mappedDept
    }));

    // Summary row
    const sumRow = {
      '부서': '=== 합계 ===',
      '팀': '', '직위': '', '구분': '',
      'DJ1_정원': exportData.reduce((s, r) => s + r['DJ1_정원'], 0),
      'DJ1_현원': exportData.reduce((s, r) => s + r['DJ1_현원'], 0),
      'DJ1_FTE': parseFloat((exportData.reduce((s, r) => s + r['DJ1_FTE'], 0) + osDJ1Val).toFixed(2)),
      'DJ1_인건비': exportData.reduce((s, r) => s + r['DJ1_인건비'], 0),
      'DJ2_정원': exportData.reduce((s, r) => s + r['DJ2_정원'], 0),
      'DJ2_현원': exportData.reduce((s, r) => s + r['DJ2_현원'], 0),
      'DJ2_FTE': parseFloat((exportData.reduce((s, r) => s + r['DJ2_FTE'], 0) + osDJ2Val).toFixed(2)),
      'DJ2_인건비': exportData.reduce((s, r) => s + r['DJ2_인건비'], 0),
      'Total_정원': exportData.reduce((s, r) => s + r['Total_정원'], 0),
      'Total_현원': exportData.reduce((s, r) => s + r['Total_현원'], 0),
      'Total_FTE': parseFloat((exportData.reduce((s, r) => s + r['Total_FTE'], 0) + osDJ1Val + osDJ2Val).toFixed(2)),
      'Total_인건비': exportData.reduce((s, r) => s + r['Total_인건비'], 0),
      '매핑부서': 'OS: DJ1=' + osDJ1Val + ', DJ2=' + osDJ2Val
    };
    exportData.push(sumRow);

    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '인원분석결과');

    const today = new Date().toISOString().slice(0, 10).replace(/-/g, '');
    XLSX.writeFile(wb, 'HeadFlow_Analysis_' + today + '.xlsx');
  }

  // ===== TAB SWITCHING =====
  function setupTabs() {
    const tabBar = document.getElementById('tabBar');
    if (!tabBar) return;

    tabBar.addEventListener('click', (e) => {
      const btn = e.target.closest('.tab-btn');
      if (!btn) return;

      const tab = btn.dataset.tab;

      // Update active state
      tabBar.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');

      const dashboardView = document.getElementById('dashboardView');
      const trendView = document.getElementById('trendView');

      if (tab === 'trend') {
        dashboardView.classList.add('hidden');
        trendView.classList.remove('hidden');
        loadTrendReport();
      } else {
        dashboardView.classList.remove('hidden');
        trendView.classList.add('hidden');
        if (mergedData) renderDashboard(tab);
      }
    });
  }

  // ===== 24-MONTH TREND REPORT =====
  function loadHistory() {
    try {
      const data = localStorage.getItem(STORAGE_KEY);
      return data ? JSON.parse(data) : {};
    } catch {
      return {};
    }
  }

  function saveHistory(history) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(history));
  }

  function saveMonthData() {
    const monthPicker = document.getElementById('monthPicker');
    const revenueInput = document.getElementById('revenueInput');
    const month = monthPicker ? monthPicker.value : '';
    const revenue = revenueInput ? safeParseFloat(revenueInput.value) : 0;

    if (!month) {
      alert('년/월을 선택해주세요!');
      return;
    }
    if (!mergedData) {
      alert('먼저 DMR과 인건비 파일을 업로드하고 분석하세요!');
      return;
    }

    const totalTO = mergedData.reduce((s, r) => s + r.totalTO, 0);
    const totalActual = mergedData.reduce((s, r) => s + r.totalActual, 0);
    const totalFTE = mergedData.reduce((s, r) => s + r.fte, 0);

    const deptCosts = {};
    mergedData.forEach(row => {
      deptCosts[row.mappedDept] = Math.max(deptCosts[row.mappedDept] || 0, row.totalCost);
    });
    const totalCost = Object.values(deptCosts).reduce((s, v) => s + v, 0);
    const avgCost = totalFTE > 0 ? totalCost / totalFTE : 0;

    const monthData = {
      revenue,
      totalTO: Math.round(totalTO),
      totalActual: Math.round(totalActual),
      totalFTE: parseFloat(totalFTE.toFixed(1)),
      totalCost: parseFloat((totalCost / 1e6).toFixed(1)),
      avgCost: parseFloat((avgCost / 1e6).toFixed(2)),
      turnoverRate: 0,
      savedAt: new Date().toISOString()
    };

    const history = loadHistory();
    history[month] = monthData;
    saveHistory(history);

    alert('✅ ' + month + ' 데이터가 저장되었습니다!');
    loadTrendReport();
  }

  function clearHistory() {
    if (confirm('모든 저장된 데이터를 삭제하시겠습니까?\n이 작업은 되돌릴 수 없습니다.')) {
      localStorage.removeItem(STORAGE_KEY);
      alert('모든 데이터가 삭제되었습니다.');
      loadTrendReport();
    }
  }

  function loadTrendReport() {
    const history = loadHistory();
    const months = Object.keys(history).sort();

    renderSavedMonthsList(history, months);
    renderTrendTable(history, months);
    renderTrendChart(history, months);
  }

  function renderSavedMonthsList(history, months) {
    const container = document.getElementById('savedMonthsList');
    if (!container) return;

    if (months.length === 0) {
      container.innerHTML = '<div class="text-center text-gray-400 text-sm col-span-full py-8">저장된 데이터가 없습니다</div>';
      return;
    }

    container.innerHTML = months.slice(-24).reverse().map(month => {
      const d = history[month];
      return '<div class="month-badge">' +
        '<div class="text-sm font-bold text-royal-600">' + escapeHtml(month) + '</div>' +
        '<div class="text-xs text-gray-500 mt-1">매출: ' + formatNum(d.revenue) + 'M</div>' +
        '<div class="text-xs text-gray-500">인원: ' + formatNum(d.totalActual) + '명</div>' +
        '<div class="text-xs text-gray-500">인건비: ' + formatNum(d.totalCost, 1) + 'M</div>' +
      '</div>';
    }).join('');
  }

  function renderTrendTable(history, months) {
    const container = document.getElementById('trendTableContainer');
    if (!container) return;

    const last24 = months.slice(-24);
    if (last24.length === 0) {
      container.innerHTML = '<div class="text-center text-gray-400 text-sm py-8">저장된 데이터가 없습니다</div>';
      return;
    }

    const metrics = [
      { key: 'revenue', label: '매출액 (M)' },
      { key: 'totalTO', label: '정원 (T/O)' },
      { key: 'totalActual', label: '현원' },
      { key: 'totalFTE', label: 'FTE' },
      { key: 'totalCost', label: '인건비 (M)' },
      { key: 'avgCost', label: '인당 평균 (M)' }
    ];

    let html = '<table class="min-w-full trend-table"><thead><tr>';
    html += '<th class="text-left sticky left-0 z-20 rounded-tl-xl">항목</th>';
    last24.forEach((m, i) => {
      const cls = i === last24.length - 1 ? ' rounded-tr-xl' : '';
      html += '<th class="text-center' + cls + '">' + m.slice(2) + '</th>';
    });
    html += '</tr></thead><tbody>';

    metrics.forEach((metric, rowIdx) => {
      html += '<tr class="' + (rowIdx % 2 === 1 ? 'bg-gray-50' : '') + '">';
      html += '<td class="row-label">' + metric.label + '</td>';
      last24.forEach(m => {
        const val = history[m][metric.key];
        html += '<td>' + (val !== undefined && val !== null ? val : '-') + '</td>';
      });
      html += '</tr>';
    });

    html += '</tbody></table>';
    container.innerHTML = html;
  }

  function renderTrendChart(history, months) {
    const last24 = months.slice(-24);
    const select = document.getElementById('trendMetricSelect');
    const metric = select ? select.value : 'revenue';

    const labels = last24.map(m => m.slice(2));
    const data = last24.map(m => history[m][metric] || 0);

    const metricLabels = {
      revenue: '매출액 (M)',
      totalActual: '총 인원 (명)',
      totalFTE: '총 FTE (명)',
      totalCost: '총 인건비 (M)',
      avgCost: '인당 평균 (M)',
      turnoverRate: '퇴직률 (%)'
    };

    if (trendChartInstance) trendChartInstance.destroy();

    const canvas = document.getElementById('trendChart');
    if (!canvas) return;

    trendChartInstance = new Chart(canvas.getContext('2d'), {
      type: 'line',
      data: {
        labels,
        datasets: [{
          label: metricLabels[metric] || metric,
          data,
          borderColor: '#3b5ef5',
          backgroundColor: 'rgba(59, 94, 245, 0.08)',
          tension: 0.4,
          fill: true,
          pointBackgroundColor: '#3b5ef5',
          pointBorderColor: '#fff',
          pointBorderWidth: 2,
          pointRadius: 5,
          pointHoverRadius: 7
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: true,
        plugins: {
          legend: { display: true, labels: { usePointStyle: true, padding: 16 } }
        },
        scales: {
          y: { beginAtZero: true, grid: { color: '#f1f5f9' } },
          x: { grid: { display: false } }
        }
      }
    });
  }

  // ===== INITIALIZATION =====
  function init() {
    // File upload handlers
    setupFileUpload('dmrZone', 'dmrFile', 'dmrStatus', (wb) => {
      dmrData = parseDMR(wb);
    });
    setupFileUpload('costZone', 'costFile', 'costStatus', (wb) => {
      costData = parseCost(wb);
    });

    // Analyze button
    const analyzeBtn = document.getElementById('analyzeBtn');
    if (analyzeBtn) analyzeBtn.addEventListener('click', analyzeData);

    // Excel download
    const downloadBtn = document.getElementById('downloadExcel');
    if (downloadBtn) downloadBtn.addEventListener('click', exportToExcel);

    // Tab switching
    setupTabs();

    // Trend report controls
    const saveBtn = document.getElementById('saveMonthDataBtn');
    if (saveBtn) saveBtn.addEventListener('click', saveMonthData);

    const clearBtn = document.getElementById('clearHistoryBtn');
    if (clearBtn) clearBtn.addEventListener('click', clearHistory);

    const trendSelect = document.getElementById('trendMetricSelect');
    if (trendSelect) {
      trendSelect.addEventListener('change', () => {
        const history = loadHistory();
        const months = Object.keys(history).sort();
        renderTrendChart(history, months);
      });
    }

    // Set default month picker value
    const monthPicker = document.getElementById('monthPicker');
    if (monthPicker) {
      const now = new Date();
      monthPicker.value = now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0');
    }
  }

  // Run when DOM is ready
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }

})();
