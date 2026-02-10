// ======================================================
// HeadFlow - app.js  v3.0
// Personnel & Labor Cost Analysis Dashboard
// Rewritten with precise column detection for DJ1/DJ2
// ======================================================

(function () {
  'use strict';

  // ===== GLOBAL STATE =====
  let dmrData = null;   // { dj1: [...], dj2: [...] }
  let costData = null;  // [ { costDept, dj1Cost, dj2Cost, dj3Cost, commonCost, totalCost } ]
  let mergedData = null;
  let personnelChart = null;
  let costPieChart = null;
  let trendChartInstance = null;
  let currentTab = 'total';

  const STORAGE_KEY = 'headflow_history';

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

  function safeNum(val) {
    if (val === null || val === undefined || val === '') return 0;
    if (typeof val === 'number') return isNaN(val) ? 0 : val;
    const num = parseFloat(String(val).replace(/,/g, ''));
    return isNaN(num) ? 0 : num;
  }

  function cleanStr(val) {
    if (!val) return '';
    return String(val).replace(/\n/g, ' ').replace(/\r/g, '').trim();
  }

  function escapeHtml(str) {
    const div = document.createElement('div');
    div.textContent = str || '';
    return div.innerHTML;
  }

  // ===== FILE UPLOAD =====
  function setupFileUpload(zoneId, fileId, statusId, callback) {
    const zone = document.getElementById(zoneId);
    const input = document.getElementById(fileId);
    const status = document.getElementById(statusId);
    if (!zone || !input || !status) return;

    zone.addEventListener('click', () => input.click());
    zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('drag-over'); });
    zone.addEventListener('dragleave', () => zone.classList.remove('drag-over'));
    zone.addEventListener('drop', (e) => {
      e.preventDefault();
      zone.classList.remove('drag-over');
      const file = e.dataTransfer.files[0];
      if (file) { input.files = e.dataTransfer.files; processFile(file, zone, status, callback); }
    });
    input.addEventListener('change', (e) => {
      const file = e.target.files[0];
      if (file) processFile(file, zone, status, callback);
    });
  }

  function processFile(file, zone, statusEl, callback) {
    statusEl.innerHTML = '<i class="fas fa-spinner fa-spin text-royal-500 mr-1"></i>읽는 중...';
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        callback(workbook);
        statusEl.innerHTML = '<i class="fas fa-check-circle text-green-500 mr-1"></i>' + escapeHtml(file.name);
        zone.classList.add('done');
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

  // ==========================================================
  // DMR PARSER - Handles separate DJ1/DJ2 sheets
  // ==========================================================
  // DJ1 (Report_DJ1): Header row 20
  //   C2=부서(Team), C3=직/간접, C4=정원(T/O), C5=현재원(Current)
  //   Sub-header row 21 has "DJ1" text → skip
  //   Data rows start at row 22
  //
  // DJ2 (Report_DJ2): Header row 22
  //   C2=부서(Team), C3=세부(Detail), C4=직/간접, C5=정원(T/O), C6-C11=historical, C12=현재원(Current)
  //   Sub-header row 23 has "DJ2" text → skip
  //   Data rows start at row 24
  //
  // Key rules:
  //  - Skip S-Total rows (C3 contains "S-Total")
  //  - Skip unnamed subtotal rows (no dept and no type, just aggregate numbers)
  //  - Skip rows where C4/C5 (DJ1) or C5/C12 (DJ2) are text like "DJ1"/"DJ2"
  //  - KR_Manager rows have no 직/간접 value, treat as special
  // ==========================================================

  function parseDMR(workbook) {
    const sheetNames = workbook.SheetNames;
    console.log('[DMR] Available sheets:', sheetNames);

    // Find DJ1 and DJ2 sheets
    const dj1SheetName = sheetNames.find(n => {
      const low = n.toLowerCase();
      return low.includes('dj1') && !low.includes('ô tô') && !low.includes('oto');
    });
    const dj2SheetName = sheetNames.find(n => n.toLowerCase().includes('dj2'));

    if (!dj1SheetName && !dj2SheetName) {
      console.warn('[DMR] No DJ1/DJ2 sheets found.');
      alert('DMR 파일에서 DJ1/DJ2 시트를 찾을 수 없습니다.');
      return null;
    }

    const result = { dj1: [], dj2: [] };

    if (dj1SheetName) {
      console.log('[DMR] Parsing DJ1 sheet:', dj1SheetName);
      result.dj1 = parseDJ1Sheet(workbook.Sheets[dj1SheetName]);
    }
    if (dj2SheetName) {
      console.log('[DMR] Parsing DJ2 sheet:', dj2SheetName);
      result.dj2 = parseDJ2Sheet(workbook.Sheets[dj2SheetName]);
    }

    const dj1Sum = result.dj1.reduce((s, r) => ({ to: s.to + r.to, cur: s.cur + r.current }), { to: 0, cur: 0 });
    const dj2Sum = result.dj2.reduce((s, r) => ({ to: s.to + r.to, cur: s.cur + r.current }), { to: 0, cur: 0 });
    console.log('[DMR] DJ1: ' + result.dj1.length + ' rows, 정원=' + dj1Sum.to + ', 현원=' + dj1Sum.cur);
    console.log('[DMR] DJ2: ' + result.dj2.length + ' rows, 정원=' + dj2Sum.to + ', 현원=' + dj2Sum.cur);
    return result;
  }

  // --- DJ1 Parser ---
  // Layout: C1=key(dept+type), C2=부서, C3=직/간접, C4=정원, C5=현원
  function parseDJ1Sheet(sheet) {
    const data = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    const rows = [];

    // Find header row containing "정원" and "T/O" in C4
    let headerRow = -1;
    for (let i = 0; i < Math.min(data.length, 30); i++) {
      const row = data[i];
      if (!row || row.length < 5) continue;
      const c4str = cleanStr(row[3]).toUpperCase(); // C4 = index 3
      if (c4str.includes('정원') || c4str.includes('T/O')) {
        headerRow = i;
        break;
      }
    }
    if (headerRow === -1) {
      console.warn('[DJ1] Header not found');
      return [];
    }
    console.log('[DJ1] Header at row index:', headerRow);

    // Skip sub-header row (contains "Dir/Indir" and "DJ1" text)
    const startRow = headerRow + 2;
    let currentDept = '';

    for (let i = startRow; i < data.length; i++) {
      const row = data[i];
      if (!row) continue;

      const c1 = cleanStr(row[0]); // key column
      const c2 = cleanStr(row[1]); // Team name
      const c3 = cleanStr(row[2]); // 직/간접
      const c4 = row[3];           // 정원 (T/O) - may be number or empty
      const c5 = row[4];           // 현재원 (Current)

      // Stop at "Total" row
      if (c2.toUpperCase() === 'TOTAL' || c2 === '합계') break;

      // Get numeric values - skip if both are non-numeric
      const toVal = safeNum(c4);
      const curVal = safeNum(c5);

      // Skip rows with text values in data columns (like "DJ1" sub-header)
      if (typeof c4 === 'string' && c4.toUpperCase().includes('DJ')) continue;

      // Determine department name
      if (c2) currentDept = c2;

      // Determine type
      let typeVal = c3;

      // Skip unnamed subtotal rows (no dept in C2, no type in C3, just aggregated numbers)
      // These are rows like row 29, 33, 35 etc. which have numbers but no dept/type
      if (!c2 && !c3 && !c1) continue;

      // Skip "2 shift" aggregation rows
      if (c2 === '2 shift' || c1 === '2 shift') continue;

      // If this row has a department but no type, it's a special row (like KR_Manager)
      if (c2 && !c3) {
        typeVal = '관리'; // default type for special rows
      }

      // If there's a type in C1 but not C2 (continuation row for same dept)
      if (!c2 && c3) {
        // This is a sub-type row for the current department
      }

      // Skip if both TO and Current are 0 (meaningless row)
      if (toVal === 0 && curVal === 0) continue;

      rows.push({
        dept: currentDept,
        type: typeVal || '기타',
        to: toVal,
        current: curVal,
        entity: 'dj1'
      });
    }

    return rows;
  }

  // --- DJ2 Parser ---
  // Layout: C1=key(dept+type), C2=부서, C3=세부(Detail), C4=직/간접, C5=정원, ..., C12=현원(12th column = index 11)
  function parseDJ2Sheet(sheet) {
    const data = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    const rows = [];

    // Find header row: look for row with "정원" or "T/O" in C5 (index 4)
    let headerRow = -1;
    let colTO = -1;
    let colCurrent = -1;

    for (let i = 0; i < Math.min(data.length, 30); i++) {
      const row = data[i];
      if (!row) continue;
      // Check each cell for "정원" or "T/O"
      for (let c = 0; c < Math.min(row.length, 20); c++) {
        const val = cleanStr(row[c]).toUpperCase();
        if (val.includes('정원') || val.includes('T/O')) {
          colTO = c;
        }
        if (val.includes('현재원') || val.includes('CURRENT')) {
          colCurrent = c;
        }
      }
      if (colTO >= 0 && colCurrent >= 0) {
        headerRow = i;
        break;
      }
    }

    if (headerRow === -1) {
      console.warn('[DJ2] Header not found');
      return [];
    }
    console.log('[DJ2] Header at row index:', headerRow, '| TO col:', colTO, '| Current col:', colCurrent);

    // Detect C4 column for 직/간접 (type)
    // In the DJ2 header: C2=부서, C3=세부(Detail), C4=직/간접
    const hdr = data[headerRow];
    let colType = -1;
    for (let c = 0; c < Math.min(hdr.length, 10); c++) {
      const val = cleanStr(hdr[c]).toUpperCase();
      if (val.includes('직/간접') || val.includes('DIR/INDIR')) {
        colType = c;
        break;
      }
    }
    // Default: C4 = index 3
    if (colType === -1) colType = 3;
    console.log('[DJ2] Type column:', colType);

    // Skip sub-header row (contains "DJ2" text)
    const startRow = headerRow + 2;
    let currentDept = '';

    for (let i = startRow; i < data.length; i++) {
      const row = data[i];
      if (!row) continue;

      const c1 = cleanStr(row[0]);
      const c2 = cleanStr(row[1]); // Team name
      const c3 = cleanStr(row[2]); // Detail (INDIRECT/DIRECT/S-Total)
      const c4type = cleanStr(row[colType]); // 직/간접
      const toVal = safeNum(row[colTO]);
      const curVal = safeNum(row[colCurrent]);

      // Stop at "Total" row
      if (c2.toUpperCase() === 'TOTAL' || c2 === '합계') break;

      // Skip rows with text in TO column (like "DJ2" sub-header)
      if (typeof row[colTO] === 'string' && row[colTO].toUpperCase().includes('DJ')) continue;

      // Skip S-Total rows (aggregation subtotals)
      if (c3.toUpperCase().includes('S-TOTAL') || c3 === '합계') continue;

      // Skip "2 shift" aggregation rows
      if (c2 === '2 shift' || c1 === '2 shift') continue;

      // Determine department
      if (c2) currentDept = c2;

      // Determine type from 직/간접 column
      let typeVal = c4type || c3 || '';

      // Skip unnamed subtotal rows (no dept, no type)
      if (!c2 && !c3 && !c1 && !c4type) continue;

      // Skip if both 정원 and 현원 are 0
      if (toVal === 0 && curVal === 0) continue;

      // For KR_Manager row (has dept but type might be in C3 "S-Total" → skip S-Total already handled above)
      if (c2 && !c4type && c3 !== 'INDIRECT' && c3 !== 'DIRECT') {
        typeVal = '관리';
      }

      rows.push({
        dept: currentDept,
        type: typeVal || '기타',
        to: toVal,
        current: curVal,
        entity: 'dj2'
      });
    }

    return rows;
  }

  // ==========================================================
  // COST PARSER - Reads "3. 급여(파트별)" section
  // ==========================================================
  // Structure:
  //   Row 50: "3. 급여(파트별)"
  //   Row 51: "파트" | ... | "합계" | "1월"
  //   Row 52: ... | DJ_1[C5] | DJ_2[C6] | DJ_3[C7] | 공통[C8] | 합계[C9] | DJ_1[C10] | DJ_2[C11] | ...
  //   Row 53+: Dept rows with STL (subtotal), 고정급, O/T sub-rows
  //   Row 134: OS row
  //   Row 135: TOTAL row

  function parseCost(workbook) {
    const sheetNames = workbook.SheetNames;
    console.log('[COST] Available sheets:', sheetNames);

    let sheet = null;
    for (const name of sheetNames) {
      if (/20\d{2}/.test(name)) { sheet = workbook.Sheets[name]; break; }
    }
    if (!sheet) sheet = workbook.Sheets[sheetNames[0]];

    const data = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });

    // Find "3. 급여(파트별)" section
    let salaryHeaderRow = -1;
    for (let i = 0; i < data.length; i++) {
      const rowStr = JSON.stringify(data[i] || []).replace(/\s/g, '');
      if (rowStr.includes('급여') && (rowStr.includes('파트별') || rowStr.includes('파트'))) {
        salaryHeaderRow = i;
        break;
      }
    }
    if (salaryHeaderRow === -1) {
      // Fallback: look for "급여" anywhere
      for (let i = 0; i < data.length; i++) {
        const c1 = data[i] && data[i][0] ? String(data[i][0]).replace(/\s/g, '') : '';
        if (c1.includes('급여') && c1.includes('파트')) { salaryHeaderRow = i; break; }
      }
    }
    if (salaryHeaderRow === -1) {
      alert('인건비 파일에서 "급여(파트별)" 섹션을 찾을 수 없습니다.');
      return null;
    }
    console.log('[COST] "급여(파트별)" at row index:', salaryHeaderRow);

    // Find DJ column header row (with DJ_1, DJ_2)
    let colHeaderRow = -1;
    for (let i = salaryHeaderRow; i < Math.min(salaryHeaderRow + 5, data.length); i++) {
      const rowStr = JSON.stringify(data[i] || []);
      if (rowStr.includes('DJ_1') || rowStr.includes('DJ1')) {
        colHeaderRow = i;
        break;
      }
    }
    if (colHeaderRow === -1) colHeaderRow = salaryHeaderRow + 2;
    console.log('[COST] Column header at row index:', colHeaderRow);

    // Detect column positions
    const hdr = data[colHeaderRow] || [];
    let colDJ1 = -1, colDJ2 = -1, colDJ3 = -1, colCommon = -1, colTotal = -1;

    for (let c = 0; c < hdr.length; c++) {
      const val = cleanStr(String(hdr[c] || ''));
      if (val === 'DJ_1' || val === 'DJ1') { if (colDJ1 === -1) colDJ1 = c; }
      else if (val === 'DJ_2' || val === 'DJ2') { if (colDJ2 === -1) colDJ2 = c; }
      else if (val === 'DJ_3' || val === 'DJ3') { if (colDJ3 === -1) colDJ3 = c; }
      else if (val === '공통') { if (colCommon === -1) colCommon = c; }
      else if (val === '합계') { if (colTotal === -1) colTotal = c; }
    }

    // Defaults based on known structure (0-indexed)
    if (colDJ1 === -1) colDJ1 = 4;
    if (colDJ2 === -1) colDJ2 = 5;
    if (colDJ3 === -1) colDJ3 = 6;
    if (colCommon === -1) colCommon = 7;
    if (colTotal === -1) colTotal = 8;

    console.log('[COST] Columns: DJ1=' + colDJ1 + ', DJ2=' + colDJ2 + ', DJ3=' + colDJ3 + ', Common=' + colCommon + ', Total=' + colTotal);

    // Parse department STL rows
    const costRows = [];
    const startRow = colHeaderRow + 1;

    for (let i = startRow; i < data.length; i++) {
      const row = data[i];
      if (!row) continue;

      const c1 = row[0] !== null && row[0] !== undefined ? cleanStr(String(row[0])) : '';
      const c3 = row[2] !== null && row[2] !== undefined ? cleanStr(String(row[2])) : '';

      // Stop at "4. 급여(구분별)" or next section
      if (/^\d+\.\s*급여/.test(c1) && !c1.includes('파트별')) break;

      // Only process STL rows (department subtotals) and OS row
      if (c3 !== 'STL' && c3 !== 'OS') continue;

      // Skip if no department name
      const deptName = c1 || (c3 === 'OS' ? 'OS' : '');
      if (!deptName) continue;

      const dj1Cost = safeNum(row[colDJ1]);
      const dj2Cost = safeNum(row[colDJ2]);
      const dj3Cost = safeNum(row[colDJ3]);
      const commonCost = safeNum(row[colCommon]);
      const totalCost = safeNum(row[colTotal]);

      costRows.push({
        costDept: deptName,
        dj1Cost: dj1Cost,
        dj2Cost: dj2Cost,
        dj3Cost: dj3Cost,
        commonCost: commonCost,
        totalCost: totalCost || (dj1Cost + dj2Cost + dj3Cost + commonCost)
      });
      console.log('[COST] ' + deptName + ': DJ1=' + Math.round(dj1Cost / 1e6) + 'M, DJ2=' + Math.round(dj2Cost / 1e6) + 'M, Total=' + Math.round(totalCost / 1e6) + 'M');
    }

    console.log('[COST] Parsed ' + costRows.length + ' departments');
    return costRows;
  }

  // ==========================================================
  // DEPARTMENT MAPPING (DMR dept → Cost dept)
  // ==========================================================

  const DEPT_MAP_RULES = [
    // === IMPORTANT: More specific rules MUST come before general ones ===
    // === e.g., 'PRODUCTION' contains 'DUCT' so PRODUCTION must be matched first ===

    // Support departments (must be before production lines to avoid substring conflicts)
    { match: ['PRODUCTION PLAN', '생산계획'], target: '생산관리' },
    { match: ['PRODUCTION', '생산관리'], target: '생산관리' },

    // Indirect / Administrative
    { match: ['HR-GA', 'CLEANING', 'DRIVER'], target: 'HR-GA' },
    { match: ['ACCOUNTING'], target: 'ACCOUNTING' },
    { match: ['R&D', '개발'], target: '개발' },
    { match: ['KR_MANAGER'], target: 'KR_Manager' },

    // Production lines
    { match: ['사출', 'INJECTION'], target: 'Injection+금형' },
    { match: ['금형', 'MOLD'], target: 'Injection+금형' },
    { match: ['판금', 'PRESS'], target: 'Press+금형' },
    { match: ['GRILL'], target: 'Grill Fan Assy Line' },
    { match: ['DUCT MULTI', 'DUCT'], target: 'Duct Multi Assy Line' },
    { match: ['AIO'], target: 'AIO Line' },
    { match: ['DOOR LINER'], target: 'Door liner' },
    { match: ['FRESH', 'VEGETABLE'], target: 'Fresh room' },
    { match: ['HOT STAMPING'], target: 'Hot stamping' },
    { match: ['BALL COATING'], target: 'Ball Coating' },
    { match: ['PRINT LCD'], target: 'Print LCD' },
    { match: ['실란트', 'SEALANT'], target: 'Sealant Line' },

    // Assembly lines (DJ2) - must be before generic SEALING/T/P
    { match: ['T/COVER', 'TOP COVER'], target: 'Top Cover Assy Line' },
    { match: ['C/COVER', 'CABINET COVER'], target: 'Cabinet Cover Assy Line' },
    { match: ['C/PANEL', 'D/P'], target: 'C/P-D/P Assy Line' },
    { match: ['T/P, SEALING', 'T/P SEALING', 'SEALING'], target: 'Sealant Line' },

    // Printing
    { match: ['GPPS PRINT'], target: 'GPPS Printing Line' },
    { match: ['PP PRINT'], target: 'PP Printing Line' },
    { match: ['PRINT'], target: 'PP Printing Line' },

    // Other support departments
    { match: ['혁신', 'INNOVATION', 'FI'], target: '혁신' },
    { match: ['영업', 'SALES', 'DISPATCHE'], target: '영업' },
    { match: ['구매자재', 'MATERIAL', '구매/자재'], target: '구매/자재' },
    { match: ['품질', 'QC'], target: '품질' },
    { match: ['공무', 'MAINTENANCE'], target: '공무' },
    { match: ['경영지원', 'QLY CHUNG'], target: '경영지원팀' },
  ];

  function mapDeptToCost(deptName) {
    if (!deptName) return '기타';
    const m = deptName.toUpperCase().replace(/\n/g, ' ').trim();
    for (const rule of DEPT_MAP_RULES) {
      for (const keyword of rule.match) {
        if (m.includes(keyword)) return rule.target;
      }
    }
    return deptName;
  }

  // Build a lookup key from cost department name
  function normalizeCostDept(costDept) {
    if (!costDept) return '';
    const m = costDept.toUpperCase().replace(/\n/g, ' ').trim();

    // Direct production lines - IMPORTANT: Check exact names first to avoid substring conflicts
    // 'Press+금형' contains '금형' so must check PRESS before generic 금형
    if (m.includes('PRESS') && !m.includes('DISPATCH')) return 'Press+금형';
    if (m.includes('INJECTION') || m.includes('금형')) return 'Injection+금형';
    if (m.includes('GRILL')) return 'Grill Fan Assy Line';
    if (m.includes('DUCT')) return 'Duct Multi Assy Line';
    if (m.includes('PP PRINT')) return 'PP Printing Line';
    if (m.includes('GPPS PRINT')) return 'GPPS Printing Line';
    if (m.includes('AIO')) return 'AIO Line';
    if (m.includes('DOOR LINER')) return 'Door liner';
    if (m.includes('BALL COATING')) return 'Ball Coating';
    if (m.includes('TOP COVER')) return 'Top Cover Assy Line';
    if (m.includes('CABINET COVER')) return 'Cabinet Cover Assy Line';
    if (m.includes('C/P') && m.includes('D/P')) return 'C/P-D/P Assy Line';
    if (m.includes('PRINT LCD')) return 'Print LCD';
    if (m.includes('SEALANT')) return 'Sealant Line';
    if (m.includes('HOT STAMP')) return 'Hot stamping';

    // Support depts with (현)/(사) suffixes in the cost file
    if (m.includes('영업(현)') || m.includes('DISHPATCHE') || m.includes('DISPATCHE')) return '영업(현)';
    if (m.includes('영업(사)') || m === 'SALES') return '영업(사)';
    if (m.includes('구매/자재(현)') || m.includes('WAREHOUSE')) return '구매/자재(현)';
    if (m.includes('구매/자재(사)') || m.includes('MATERIAL')) return '구매/자재(사)';
    if (m.includes('품질(현)') || m.includes('QC XƯỞNG') || m.includes('QC X')) return '품질(현)';
    if (m.includes('품질(사)') || m.includes('QC VP') || m.includes('QC V')) return '품질(사)';
    if (m.includes('공무') || m.includes('MAINTAI')) return '공무';
    if (m.includes('혁신(현)') || m.includes('INNOVATION X')) return '혁신(현)';
    if (m.includes('혁신(사)') || m.includes('INNOVATION V')) return '혁신(사)';
    if (m.includes('경영지원') || m.includes('QLY CHUNG')) return '경영지원팀';
    if (m.includes('개발') || m.includes('DEVELOP')) return '개발';
    if (m.includes('생산관리') || m.includes('QLY SX')) return '생산관리';
    if (m === 'OS') return 'OS';

    return costDept;
  }

  // ==========================================================
  // DATA MERGE
  // ==========================================================

  function mergeAndCalculate(dmr, cost) {
    // Build cost lookup: { normalizedKey → { dj1Cost, dj2Cost, totalCost } }
    const costMap = {};
    cost.forEach(c => {
      const key = normalizeCostDept(c.costDept);
      costMap[key] = c;
    });

    // For departments that have (현)/(사) split, also aggregate into parent
    // e.g., '영업(현)' + '영업(사)' → '영업'
    const parentGroups = {
      '영업': ['영업(현)', '영업(사)'],
      '구매/자재': ['구매/자재(현)', '구매/자재(사)'],
      '품질': ['품질(현)', '품질(사)'],
      '혁신': ['혁신(현)', '혁신(사)']
    };

    for (const [parent, children] of Object.entries(parentGroups)) {
      if (!costMap[parent]) {
        let dj1 = 0, dj2 = 0, dj3 = 0, common = 0, total = 0;
        children.forEach(child => {
          if (costMap[child]) {
            dj1 += costMap[child].dj1Cost;
            dj2 += costMap[child].dj2Cost;
            dj3 += costMap[child].dj3Cost || 0;
            common += costMap[child].commonCost || 0;
            total += costMap[child].totalCost;
          }
        });
        if (total > 0) {
          costMap[parent] = { costDept: parent, dj1Cost: dj1, dj2Cost: dj2, dj3Cost: dj3, commonCost: common, totalCost: total };
        }
      }
    }

    console.log('[MERGE] Cost map keys:', Object.keys(costMap));

    // Build merged data rows
    const allRows = [];

    // Aggregate DMR rows by department
    function addDMRRows(dmrRows, entity) {
      dmrRows.forEach(row => {
        const mappedDept = mapDeptToCost(row.dept);

        // Determine FTE weight
        const typeUpper = (row.type || '').toUpperCase();
        const isIndirect = typeUpper.includes('간접(사)') || typeUpper.includes('MANAGER') || typeUpper.includes('관리');
        const weight = isIndirect ? 1.0 : 0.85;

        allRows.push({
          majorTeam: row.dept,
          position: row.type,
          entity: entity,
          mappedDept: mappedDept,
          to: row.to,
          current: row.current,
          fte: row.current * weight,
          weight: weight,
          dj1Cost: 0,
          dj2Cost: 0,
          totalCostVal: 0
        });
      });
    }

    addDMRRows(dmr.dj1 || [], 'dj1');
    addDMRRows(dmr.dj2 || [], 'dj2');

    // Assign cost to each row based on mapped department
    // Cost is shared proportionally among rows in the same mapped dept
    const deptGroups = {};
    allRows.forEach((row, idx) => {
      const key = row.mappedDept + '|' + row.entity;
      if (!deptGroups[key]) deptGroups[key] = [];
      deptGroups[key].push(idx);
    });

    for (const [key, indices] of Object.entries(deptGroups)) {
      const [mappedDept, entity] = key.split('|');
      const costInfo = findBestCost(mappedDept, costMap);
      if (!costInfo) {
        console.warn('[MERGE] No cost found for: ' + mappedDept + ' (' + entity + ')');
        continue;
      }

      const entityCost = entity === 'dj1' ? costInfo.dj1Cost : costInfo.dj2Cost;
      console.log('[MERGE] Cost assigned: ' + mappedDept + '|' + entity + ' → ' + Math.round(entityCost / 1e6) + 'M');
      const totalCurrent = indices.reduce((s, i) => s + allRows[i].current, 0);

      indices.forEach(i => {
        const proportion = totalCurrent > 0 ? allRows[i].current / totalCurrent : 1 / indices.length;
        allRows[i].dj1Cost = entity === 'dj1' ? costInfo.dj1Cost * proportion : 0;
        allRows[i].dj2Cost = entity === 'dj2' ? costInfo.dj2Cost * proportion : 0;
        allRows[i].totalCostVal = (entity === 'dj1' ? costInfo.dj1Cost : costInfo.dj2Cost) * proportion;
      });
    }

    // Build final merged format (combine DJ1+DJ2 for same dept+position if needed)
    const finalRows = [];
    const mergeKey = (r) => r.majorTeam + '||' + r.position;

    const dj1Map = {};
    const dj2Map = {};

    allRows.forEach(row => {
      const k = mergeKey(row);
      if (row.entity === 'dj1') {
        if (!dj1Map[k]) dj1Map[k] = { ...row, dj1TO: row.to, dj1Actual: row.current, dj1FTE: row.fte, dj1CostVal: row.dj1Cost || 0 };
        else {
          dj1Map[k].dj1TO += row.to;
          dj1Map[k].dj1Actual += row.current;
          dj1Map[k].dj1FTE += row.fte;
          dj1Map[k].dj1CostVal += row.dj1Cost || 0;
        }
      } else {
        if (!dj2Map[k]) dj2Map[k] = { ...row, dj2TO: row.to, dj2Actual: row.current, dj2FTE: row.fte, dj2CostVal: row.dj2Cost || 0 };
        else {
          dj2Map[k].dj2TO += row.to;
          dj2Map[k].dj2Actual += row.current;
          dj2Map[k].dj2FTE += row.fte;
          dj2Map[k].dj2CostVal += row.dj2Cost || 0;
        }
      }
    });

    // Merge DJ1 and DJ2 by key
    const allKeys = new Set([...Object.keys(dj1Map), ...Object.keys(dj2Map)]);
    allKeys.forEach(k => {
      const dj1 = dj1Map[k];
      const dj2 = dj2Map[k];

      const r = {
        majorTeam: (dj1 || dj2).majorTeam,
        position: (dj1 || dj2).position,
        mappedDept: (dj1 || dj2).mappedDept,
        dj1TO: dj1 ? dj1.dj1TO : 0,
        dj1Actual: dj1 ? dj1.dj1Actual : 0,
        dj1FTE: dj1 ? dj1.dj1FTE : 0,
        dj1Cost: dj1 ? dj1.dj1CostVal : 0,
        dj2TO: dj2 ? dj2.dj2TO : 0,
        dj2Actual: dj2 ? dj2.dj2Actual : 0,
        dj2FTE: dj2 ? dj2.dj2FTE : 0,
        dj2Cost: dj2 ? dj2.dj2CostVal : 0,
        totalTO: (dj1 ? dj1.dj1TO : 0) + (dj2 ? dj2.dj2TO : 0),
        totalActual: (dj1 ? dj1.dj1Actual : 0) + (dj2 ? dj2.dj2Actual : 0),
        fte: (dj1 ? dj1.dj1FTE : 0) + (dj2 ? dj2.dj2FTE : 0),
        totalCost: (dj1 ? dj1.dj1CostVal : 0) + (dj2 ? dj2.dj2CostVal : 0)
      };

      finalRows.push(r);
    });

    // Sort by department name
    finalRows.sort((a, b) => a.majorTeam.localeCompare(b.majorTeam, 'ko'));

    const dj1Summary = finalRows.reduce((s, r) => ({ to: s.to + r.dj1TO, act: s.act + r.dj1Actual }), { to: 0, act: 0 });
    const dj2Summary = finalRows.reduce((s, r) => ({ to: s.to + r.dj2TO, act: s.act + r.dj2Actual }), { to: 0, act: 0 });
    console.log('[MERGE] Final rows:', finalRows.length);
    console.log('[MERGE] DJ1: 정원=' + dj1Summary.to + ', 현원=' + dj1Summary.act);
    console.log('[MERGE] DJ2: 정원=' + dj2Summary.to + ', 현원=' + dj2Summary.act);

    return finalRows;
  }

  // Find best matching cost entry
  function findBestCost(mappedDept, costMap) {
    // Direct match
    if (costMap[mappedDept]) return costMap[mappedDept];

    // Try with (현) or (사) suffixes
    if (costMap[mappedDept + '(현)']) return costMap[mappedDept + '(현)'];
    if (costMap[mappedDept + '(사)']) return costMap[mappedDept + '(사)'];

    // Fuzzy match
    const keys = Object.keys(costMap);
    for (const key of keys) {
      if (key.includes(mappedDept) || mappedDept.includes(key)) return costMap[key];
    }

    return null;
  }

  // ===== ENTITY SELECTOR =====
  function getVal(row, entity, totalF, dj1F, dj2F) {
    if (entity === 'total') return row[totalF] || 0;
    if (entity === 'dj1') return row[dj1F] || 0;
    return row[dj2F] || 0;
  }

  // ===== ANALYZE & RENDER =====
  function analyzeData() {
    if (!dmrData || !costData) return;
    try {
      mergedData = mergeAndCalculate(dmrData, costData);
      document.getElementById('resultsSection').classList.remove('hidden');
      setTimeout(() => {
        document.getElementById('resultsSection').scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 100);
      renderDashboard(currentTab);
    } catch (err) {
      console.error('Analysis error:', err);
      alert('분석 중 오류가 발생했습니다: ' + err.message);
    }
  }

  function renderDashboard(entity) {
    currentTab = entity;
    if (!mergedData) return;

    const osDJ1Val = safeNum(document.getElementById('osDJ1').value);
    const osDJ2Val = safeNum(document.getElementById('osDJ2').value);
    const osVal = entity === 'total' ? (osDJ1Val + osDJ2Val) : (entity === 'dj1' ? osDJ1Val : osDJ2Val);

    const osCostDJ1 = safeNum(document.getElementById('osCostDJ1').value);
    const osCostDJ2 = safeNum(document.getElementById('osCostDJ2').value);
    const osCostVal = entity === 'total' ? (osCostDJ1 + osCostDJ2) : (entity === 'dj1' ? osCostDJ1 : osCostDJ2);

    let totalTO = 0, totalActual = 0, totalFTE = 0;
    mergedData.forEach(row => {
      totalTO += getVal(row, entity, 'totalTO', 'dj1TO', 'dj2TO');
      totalActual += getVal(row, entity, 'totalActual', 'dj1Actual', 'dj2Actual');
      totalFTE += getVal(row, entity, 'fte', 'dj1FTE', 'dj2FTE');
    });
    totalFTE += osVal;

    // Aggregate cost by unique department (avoid double-counting)
    const deptCosts = {};
    mergedData.forEach(row => {
      const dept = row.mappedDept;
      const cost = getVal(row, entity, 'totalCost', 'dj1Cost', 'dj2Cost');
      if (!deptCosts[dept]) deptCosts[dept] = 0;
      deptCosts[dept] += cost;
    });
    const baseCost = Object.values(deptCosts).reduce((s, v) => s + v, 0);
    const totalCost = baseCost + (osCostVal * 1000000); // osCostVal is in 백만동
    console.log('[DASHBOARD] entity=' + entity + ', baseCost=' + Math.round(baseCost / 1e6) + 'M, osCostVal=' + osCostVal + 'M');
    console.log('[DASHBOARD] deptCosts:', Object.fromEntries(Object.entries(deptCosts).map(([k, v]) => [k, Math.round(v / 1e6) + 'M'])));

    // Loss calculation: gap between TO and actual FTE (excluding OS)
    // OS 인원은 아웃소싱이므로 정원 대비 손실 계산에서 제외
    const regularFTE = totalFTE - osVal; // OS 제외 FTE
    const gap = totalTO - regularFTE;
    const leakageRatio = totalTO > 0 ? Math.max(0, gap / totalTO) : 0;
    const ghostSalary = baseCost * leakageRatio; // OS 비용 제외한 baseCost 기준
    const avgCost = totalFTE > 0 ? totalCost / totalFTE : 0;
    console.log('[DASHBOARD] TO=' + totalTO + ', regularFTE=' + regularFTE.toFixed(1) + ', osVal=' + osVal + ', gap=' + gap.toFixed(1) + ', leakageRatio=' + (leakageRatio * 100).toFixed(1) + '%');

    document.getElementById('metric-to').textContent = formatNum(Math.round(totalTO)) + '명';
    document.getElementById('metric-actual').textContent = formatNum(Math.round(totalActual)) + '명';
    document.getElementById('metric-fte').textContent = totalFTE.toFixed(1) + '명';
    document.getElementById('metric-cost').textContent = formatNum(Math.round(totalCost / 1e6)) + 'M';
    document.getElementById('metric-loss').textContent = formatNum(Math.round(ghostSalary / 1e6), 1) + 'M';
    document.getElementById('metric-avg').textContent = (avgCost / 1e6).toFixed(1) + 'M';

    renderPersonnelChart(mergedData, entity);
    renderCostChart(deptCosts);
    renderDataTable(mergedData, entity);
  }

  // ===== CHARTS =====
  const brandColors = {
    bar: ['rgba(30, 42, 174, 0.7)', 'rgba(59, 94, 245, 0.7)', 'rgba(96, 133, 250, 0.7)'],
    barBorder: ['#1e2aae', '#3b5ef5', '#6085fa'],
    pie: ['#3b5ef5', '#6085fa', '#93aefd', '#1e2aae', '#22c55e', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4', '#ec4899', '#14b8a6', '#f97316', '#a78bfa', '#34d399', '#fbbf24', '#fb7185', '#818cf8', '#2dd4bf', '#fb923c', '#a3e635']
  };

  function renderPersonnelChart(data, entity) {
    const teams = {};
    data.forEach(row => {
      const team = row.majorTeam;
      if (!teams[team]) teams[team] = { to: 0, actual: 0, fte: 0 };
      teams[team].to += getVal(row, entity, 'totalTO', 'dj1TO', 'dj2TO');
      teams[team].actual += getVal(row, entity, 'totalActual', 'dj1Actual', 'dj2Actual');
      teams[team].fte += getVal(row, entity, 'fte', 'dj1FTE', 'dj2FTE');
    });

    const labels = Object.keys(teams).filter(t => teams[t].to > 0 || teams[t].actual > 0);
    if (personnelChart) personnelChart.destroy();
    const ctx = document.getElementById('personnelChart');
    if (!ctx) return;

    personnelChart = new Chart(ctx.getContext('2d'), {
      type: 'bar',
      data: {
        labels,
        datasets: [
          { label: '정원', data: labels.map(t => teams[t].to), backgroundColor: brandColors.bar[0], borderColor: brandColors.barBorder[0], borderWidth: 1, borderRadius: 4 },
          { label: '현원', data: labels.map(t => teams[t].actual), backgroundColor: brandColors.bar[1], borderColor: brandColors.barBorder[1], borderWidth: 1, borderRadius: 4 },
          { label: '실질 FTE', data: labels.map(t => Math.round(teams[t].fte * 100) / 100), backgroundColor: brandColors.bar[2], borderColor: brandColors.barBorder[2], borderWidth: 1, borderRadius: 4 }
        ]
      },
      options: {
        responsive: true, maintainAspectRatio: true,
        plugins: { legend: { position: 'top', labels: { usePointStyle: true, padding: 16 } } },
        scales: { y: { beginAtZero: true, grid: { color: '#f1f5f9' } }, x: { grid: { display: false }, ticks: { maxRotation: 45 } } }
      }
    });
  }

  function renderCostChart(deptCosts) {
    const labels = Object.keys(deptCosts).filter(d => deptCosts[d] > 0);
    const values = labels.map(d => deptCosts[d]);
    const totalVal = values.reduce((s, v) => s + v, 0);
    console.log('[COST CHART] labels=' + labels.length + ', total=' + Math.round(totalVal / 1e6) + 'M, depts: ' + labels.join(', '));
    if (costPieChart) costPieChart.destroy();
    const ctx = document.getElementById('costChart');
    if (!ctx) return;
    if (labels.length === 0) {
      console.warn('[COST CHART] No departments with positive cost!');
      return;
    }
    costPieChart = new Chart(ctx.getContext('2d'), {
      type: 'doughnut',
      data: { labels, datasets: [{ data: values, backgroundColor: brandColors.pie.slice(0, labels.length), borderWidth: 2, borderColor: '#fff' }] },
      options: {
        responsive: true, maintainAspectRatio: true, cutout: '55%',
        plugins: {
          legend: { position: 'right', labels: { usePointStyle: true, padding: 12, font: { size: 11 } } },
          tooltip: {
            callbacks: {
              label: function (ctx) {
                const val = ctx.parsed;
                const pct = totalVal > 0 ? ((val / totalVal) * 100).toFixed(1) : '0.0';
                return ctx.label + ': ' + formatNum(Math.round(val / 1e6)) + 'M VND (' + pct + '%)';
              }
            }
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

    const filtered = data.filter(row => {
      const to = getVal(row, entity, 'totalTO', 'dj1TO', 'dj2TO');
      const act = getVal(row, entity, 'totalActual', 'dj1Actual', 'dj2Actual');
      return to > 0 || act > 0;
    });

    filtered.forEach((row, idx) => {
      const to = getVal(row, entity, 'totalTO', 'dj1TO', 'dj2TO');
      const actual = getVal(row, entity, 'totalActual', 'dj1Actual', 'dj2Actual');
      const fte = getVal(row, entity, 'fte', 'dj1FTE', 'dj2FTE');
      const cost = getVal(row, entity, 'totalCost', 'dj1Cost', 'dj2Cost');

      const tr = document.createElement('tr');
      tr.className = idx % 2 === 0 ? '' : 'bg-gray-50/50';
      tr.innerHTML =
        '<td class="text-gray-700 font-medium">' + escapeHtml(row.majorTeam) + '</td>' +
        '<td class="text-gray-600">' + escapeHtml(row.position) + '</td>' +
        '<td class="text-right text-gray-700">' + formatNum(to) + '</td>' +
        '<td class="text-right text-gray-700">' + formatNum(actual) + '</td>' +
        '<td class="text-right text-royal-700 font-medium">' + fte.toFixed(2) + '</td>' +
        '<td class="text-right text-gray-700">' + (cost > 0 ? formatNum(Math.round(cost / 1e6)) + 'M' : '-') + '</td>';
      tbody.appendChild(tr);
    });

    // Add summary row
    const sumTo = filtered.reduce((s, r) => s + getVal(r, entity, 'totalTO', 'dj1TO', 'dj2TO'), 0);
    const sumAct = filtered.reduce((s, r) => s + getVal(r, entity, 'totalActual', 'dj1Actual', 'dj2Actual'), 0);
    const sumFte = filtered.reduce((s, r) => s + getVal(r, entity, 'fte', 'dj1FTE', 'dj2FTE'), 0);
    const sumCost = filtered.reduce((s, r) => s + getVal(r, entity, 'totalCost', 'dj1Cost', 'dj2Cost'), 0);
    const sumTr = document.createElement('tr');
    sumTr.className = 'bg-royal-50 font-bold border-t-2 border-royal-300';
    sumTr.innerHTML =
      '<td class="text-royal-800">합계</td>' +
      '<td></td>' +
      '<td class="text-right text-royal-800">' + formatNum(Math.round(sumTo)) + '</td>' +
      '<td class="text-right text-royal-800">' + formatNum(Math.round(sumAct)) + '</td>' +
      '<td class="text-right text-royal-800">' + sumFte.toFixed(2) + '</td>' +
      '<td class="text-right text-royal-800">' + (sumCost > 0 ? formatNum(Math.round(sumCost / 1e6)) + 'M' : '-') + '</td>';
    tbody.appendChild(sumTr);
  }

  // ===== EXCEL EXPORT =====
  function exportToExcel() {
    if (!mergedData) return;
    const osDJ1Val = safeNum(document.getElementById('osDJ1').value);
    const osDJ2Val = safeNum(document.getElementById('osDJ2').value);

    const exportData = mergedData.map(row => ({
      '부서': row.majorTeam, '직위': row.position, '매핑부서': row.mappedDept,
      'DJ1_정원': row.dj1TO, 'DJ1_현원': row.dj1Actual, 'DJ1_FTE': parseFloat(row.dj1FTE.toFixed(2)), 'DJ1_인건비(VND)': Math.round(row.dj1Cost),
      'DJ2_정원': row.dj2TO, 'DJ2_현원': row.dj2Actual, 'DJ2_FTE': parseFloat(row.dj2FTE.toFixed(2)), 'DJ2_인건비(VND)': Math.round(row.dj2Cost),
      'Total_정원': row.totalTO, 'Total_현원': row.totalActual, 'Total_FTE': parseFloat(row.fte.toFixed(2)), 'Total_인건비(VND)': Math.round(row.totalCost)
    }));

    const sumRow = {
      '부서': '=== 합계 ===', '직위': '', '매핑부서': 'OS: DJ1=' + osDJ1Val + ', DJ2=' + osDJ2Val,
      'DJ1_정원': exportData.reduce((s, r) => s + r['DJ1_정원'], 0),
      'DJ1_현원': exportData.reduce((s, r) => s + r['DJ1_현원'], 0),
      'DJ1_FTE': parseFloat((exportData.reduce((s, r) => s + r['DJ1_FTE'], 0) + osDJ1Val).toFixed(2)),
      'DJ1_인건비(VND)': exportData.reduce((s, r) => s + r['DJ1_인건비(VND)'], 0),
      'DJ2_정원': exportData.reduce((s, r) => s + r['DJ2_정원'], 0),
      'DJ2_현원': exportData.reduce((s, r) => s + r['DJ2_현원'], 0),
      'DJ2_FTE': parseFloat((exportData.reduce((s, r) => s + r['DJ2_FTE'], 0) + osDJ2Val).toFixed(2)),
      'DJ2_인건비(VND)': exportData.reduce((s, r) => s + r['DJ2_인건비(VND)'], 0),
      'Total_정원': exportData.reduce((s, r) => s + r['Total_정원'], 0),
      'Total_현원': exportData.reduce((s, r) => s + r['Total_현원'], 0),
      'Total_FTE': parseFloat((exportData.reduce((s, r) => s + r['Total_FTE'], 0) + osDJ1Val + osDJ2Val).toFixed(2)),
      'Total_인건비(VND)': exportData.reduce((s, r) => s + r['Total_인건비(VND)'], 0)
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
    try { const d = localStorage.getItem(STORAGE_KEY); return d ? JSON.parse(d) : {}; } catch { return {}; }
  }
  function saveHistory(h) { localStorage.setItem(STORAGE_KEY, JSON.stringify(h)); }

  function saveMonthData() {
    const month = (document.getElementById('monthPicker') || {}).value || '';
    const revenue = safeNum((document.getElementById('revenueInput') || {}).value);
    if (!month) { alert('년/월을 선택해주세요!'); return; }
    if (!mergedData) { alert('먼저 DMR과 인건비 파일을 업로드하고 분석하세요!'); return; }

    const totalTO = mergedData.reduce((s, r) => s + r.totalTO, 0);
    const totalActual = mergedData.reduce((s, r) => s + r.totalActual, 0);
    const totalFTE = mergedData.reduce((s, r) => s + r.fte, 0);
    const deptCosts = {};
    mergedData.forEach(r => {
      if (!deptCosts[r.mappedDept]) deptCosts[r.mappedDept] = 0;
      deptCosts[r.mappedDept] += r.totalCost;
    });
    const totalCost = Object.values(deptCosts).reduce((s, v) => s + v, 0);
    const avgCost = totalFTE > 0 ? totalCost / totalFTE : 0;

    const history = loadHistory();
    history[month] = {
      revenue, totalTO: Math.round(totalTO), totalActual: Math.round(totalActual),
      totalFTE: parseFloat(totalFTE.toFixed(1)), totalCost: parseFloat((totalCost / 1e6).toFixed(1)),
      avgCost: parseFloat((avgCost / 1e6).toFixed(2)), turnoverRate: 0, savedAt: new Date().toISOString()
    };
    saveHistory(history);
    alert(month + ' 데이터가 저장되었습니다!');
    loadTrendReport();
  }

  function clearHistory() {
    if (confirm('모든 저장된 데이터를 삭제하시겠습니까?')) {
      localStorage.removeItem(STORAGE_KEY);
      alert('모든 데이터가 삭제되었습니다.');
      loadTrendReport();
    }
  }

  function loadTrendReport() {
    const h = loadHistory(); const m = Object.keys(h).sort();
    renderSavedMonths(h, m); renderTrendTable(h, m); renderTrendChart(h, m);
  }

  function renderSavedMonths(history, months) {
    const c = document.getElementById('savedMonthsList');
    if (!c) return;
    if (months.length === 0) { c.innerHTML = '<div class="text-center text-gray-400 text-sm col-span-full py-8">저장된 데이터가 없습니다</div>'; return; }
    c.innerHTML = months.slice(-24).reverse().map(m => {
      const d = history[m];
      return '<div class="month-badge"><div class="text-sm font-bold text-royal-600">' + escapeHtml(m) + '</div>' +
        '<div class="text-xs text-gray-500 mt-1">매출: ' + formatNum(d.revenue) + 'M</div>' +
        '<div class="text-xs text-gray-500">인원: ' + formatNum(d.totalActual) + '명</div>' +
        '<div class="text-xs text-gray-500">인건비: ' + formatNum(d.totalCost, 1) + 'M</div></div>';
    }).join('');
  }

  function renderTrendTable(history, months) {
    const c = document.getElementById('trendTableContainer');
    if (!c) return;
    const last24 = months.slice(-24);
    if (last24.length === 0) { c.innerHTML = '<div class="text-center text-gray-400 text-sm py-8">저장된 데이터가 없습니다</div>'; return; }
    const metrics = [
      { key: 'revenue', label: '매출액 (M)' }, { key: 'totalTO', label: '정원 (T/O)' },
      { key: 'totalActual', label: '현원' }, { key: 'totalFTE', label: 'FTE' },
      { key: 'totalCost', label: '인건비 (M)' }, { key: 'avgCost', label: '인당 평균 (M)' }
    ];
    let html = '<table class="min-w-full trend-table"><thead><tr><th class="text-left sticky left-0 z-20 rounded-tl-xl">항목</th>';
    last24.forEach((m, i) => { html += '<th class="text-center' + (i === last24.length - 1 ? ' rounded-tr-xl' : '') + '">' + m.slice(2) + '</th>'; });
    html += '</tr></thead><tbody>';
    metrics.forEach((mt, ri) => {
      html += '<tr class="' + (ri % 2 === 1 ? 'bg-gray-50' : '') + '"><td class="row-label">' + mt.label + '</td>';
      last24.forEach(m => { const v = history[m][mt.key]; html += '<td>' + (v != null ? v : '-') + '</td>'; });
      html += '</tr>';
    });
    html += '</tbody></table>';
    c.innerHTML = html;
  }

  function renderTrendChart(history, months) {
    const last24 = months.slice(-24);
    const metric = (document.getElementById('trendMetricSelect') || {}).value || 'revenue';
    const labels = last24.map(m => m.slice(2));
    const chartData = last24.map(m => history[m][metric] || 0);
    const metricLabels = { revenue: '매출액 (M)', totalActual: '총 인원 (명)', totalFTE: '총 FTE (명)', totalCost: '총 인건비 (M)', avgCost: '인당 평균 (M)', turnoverRate: '퇴직률 (%)' };
    if (trendChartInstance) trendChartInstance.destroy();
    const canvas = document.getElementById('trendChart');
    if (!canvas) return;
    trendChartInstance = new Chart(canvas.getContext('2d'), {
      type: 'line',
      data: { labels, datasets: [{ label: metricLabels[metric] || metric, data: chartData, borderColor: '#3b5ef5', backgroundColor: 'rgba(59,94,245,0.08)', tension: 0.4, fill: true, pointBackgroundColor: '#3b5ef5', pointBorderColor: '#fff', pointBorderWidth: 2, pointRadius: 5, pointHoverRadius: 7 }] },
      options: { responsive: true, maintainAspectRatio: true, plugins: { legend: { display: true, labels: { usePointStyle: true, padding: 16 } } }, scales: { y: { beginAtZero: true, grid: { color: '#f1f5f9' } }, x: { grid: { display: false } } } }
    });
  }

  // ===== INITIALIZATION =====
  function init() {
    setupFileUpload('dmrZone', 'dmrFile', 'dmrStatus', (wb) => { dmrData = parseDMR(wb); });
    setupFileUpload('costZone', 'costFile', 'costStatus', (wb) => { costData = parseCost(wb); });

    const analyzeBtn = document.getElementById('analyzeBtn');
    if (analyzeBtn) analyzeBtn.addEventListener('click', analyzeData);

    const downloadBtn = document.getElementById('downloadExcel');
    if (downloadBtn) downloadBtn.addEventListener('click', exportToExcel);

    setupTabs();

    const saveBtn = document.getElementById('saveMonthDataBtn');
    if (saveBtn) saveBtn.addEventListener('click', saveMonthData);

    const clearBtn = document.getElementById('clearHistoryBtn');
    if (clearBtn) clearBtn.addEventListener('click', clearHistory);

    const trendSelect = document.getElementById('trendMetricSelect');
    if (trendSelect) {
      trendSelect.addEventListener('change', () => {
        const h = loadHistory(); const m = Object.keys(h).sort(); renderTrendChart(h, m);
      });
    }

    const monthPicker = document.getElementById('monthPicker');
    if (monthPicker) {
      const now = new Date();
      monthPicker.value = now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0');
    }

    console.log('[HeadFlow v3.0] Initialized. Upload DMR + Cost files to start.');
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }

})();
