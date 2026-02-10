import { Hono } from 'hono'

const app = new Hono()

app.get('/', (c) => {
  const html = `<!DOCTYPE html>
<html lang="ko">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>HeadFlow - 인원 분석 대시보드</title>
  <link rel="icon" type="image/svg+xml" href="/static/favicon.svg">
  <script src="https://cdn.tailwindcss.com"></script>
  <script src="https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800;900&display=swap" rel="stylesheet">
  <link href="https://cdn.jsdelivr.net/npm/@fortawesome/fontawesome-free@6.4.0/css/all.min.css" rel="stylesheet">
  <script>
    tailwind.config = {
      theme: {
        extend: {
          colors: {
            royal: {
              50: '#eff3ff',
              100: '#dbe4fe',
              200: '#bfcffe',
              300: '#93aefd',
              400: '#6085fa',
              500: '#3b5ef5',
              600: '#2541ea',
              700: '#1d31d7',
              800: '#1e2aae',
              900: '#1e2989',
              950: '#171c54'
            }
          },
          fontFamily: {
            sans: ['Inter', 'system-ui', 'sans-serif']
          }
        }
      }
    }
  </script>
  <style>
    * { font-family: 'Inter', system-ui, sans-serif; }
    body { background: #f0f4ff; min-height: 100vh; }

    .glass-card {
      background: rgba(255, 255, 255, 0.95);
      backdrop-filter: blur(20px);
      border: 1px solid rgba(255, 255, 255, 0.8);
      border-radius: 16px;
      box-shadow: 0 4px 24px rgba(30, 41, 137, 0.06);
    }

    .upload-zone {
      border: 2px dashed #bfcffe;
      transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
      background: #f8faff;
      border-radius: 16px;
    }
    .upload-zone:hover {
      border-color: #3b5ef5;
      background: #eff3ff;
      transform: translateY(-2px);
      box-shadow: 0 8px 24px rgba(59, 94, 245, 0.12);
    }
    .upload-zone.drag-over {
      border-color: #2541ea;
      background: #dbe4fe;
      transform: translateY(-2px);
      box-shadow: 0 8px 24px rgba(59, 94, 245, 0.2);
    }
    .upload-zone.done {
      border-color: #22c55e;
      border-style: solid;
      background: #f0fdf4;
    }

    .metric-card {
      background: white;
      border-radius: 16px;
      padding: 24px;
      border: 1px solid #eff3ff;
      transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
      position: relative;
      overflow: hidden;
    }
    .metric-card::before {
      content: '';
      position: absolute;
      top: 0; left: 0; right: 0;
      height: 3px;
      background: linear-gradient(90deg, #3b5ef5, #6085fa);
      opacity: 0;
      transition: opacity 0.3s;
    }
    .metric-card:hover {
      transform: translateY(-4px);
      box-shadow: 0 12px 32px rgba(30, 41, 137, 0.1);
    }
    .metric-card:hover::before { opacity: 1; }

    .tab-btn {
      padding: 10px 20px;
      border-radius: 10px;
      font-weight: 600;
      font-size: 14px;
      color: #64748b;
      transition: all 0.25s cubic-bezier(0.4, 0, 0.2, 1);
      white-space: nowrap;
      border: 1px solid transparent;
    }
    .tab-btn:hover {
      color: #3b5ef5;
      background: #eff3ff;
    }
    .tab-btn.active {
      background: #3b5ef5;
      color: white;
      box-shadow: 0 4px 12px rgba(59, 94, 245, 0.3);
      border-color: transparent;
    }

    .data-table thead th {
      background: #1e2aae;
      color: white;
      font-weight: 600;
      font-size: 12px;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      padding: 12px 16px;
      position: sticky;
      top: 0;
      z-index: 10;
    }
    .data-table tbody tr {
      transition: background 0.15s;
    }
    .data-table tbody tr:hover {
      background: #eff3ff;
    }
    .data-table tbody td {
      padding: 10px 16px;
      font-size: 13px;
      border-bottom: 1px solid #f1f5f9;
    }

    .trend-table th {
      background: #1e2aae;
      color: white;
      font-size: 11px;
      padding: 8px 12px;
      white-space: nowrap;
      position: sticky;
      top: 0;
      z-index: 10;
    }
    .trend-table td {
      font-size: 12px;
      padding: 8px 12px;
      border: 1px solid #e2e8f0;
      text-align: center;
      white-space: nowrap;
    }
    .trend-table .row-label {
      font-weight: 600;
      text-align: left;
      background: #f8faff;
      position: sticky;
      left: 0;
      z-index: 5;
      min-width: 120px;
    }

    .btn-primary {
      background: linear-gradient(135deg, #3b5ef5, #2541ea);
      color: white;
      font-weight: 700;
      border-radius: 12px;
      padding: 14px 28px;
      transition: all 0.25s;
      box-shadow: 0 4px 12px rgba(59, 94, 245, 0.3);
    }
    .btn-primary:hover:not(:disabled) {
      transform: translateY(-2px);
      box-shadow: 0 8px 24px rgba(59, 94, 245, 0.4);
    }
    .btn-primary:disabled {
      background: #cbd5e1;
      box-shadow: none;
      cursor: not-allowed;
    }

    .btn-success {
      background: linear-gradient(135deg, #22c55e, #16a34a);
      color: white;
      font-weight: 600;
      border-radius: 10px;
      padding: 10px 20px;
      transition: all 0.25s;
      box-shadow: 0 4px 12px rgba(34, 197, 94, 0.25);
    }
    .btn-success:hover {
      transform: translateY(-1px);
      box-shadow: 0 6px 16px rgba(34, 197, 94, 0.35);
    }

    .month-badge {
      background: white;
      border: 1px solid #dbe4fe;
      border-radius: 12px;
      padding: 12px;
      transition: all 0.2s;
    }
    .month-badge:hover {
      border-color: #3b5ef5;
      box-shadow: 0 4px 12px rgba(59, 94, 245, 0.1);
    }

    @keyframes fadeIn {
      from { opacity: 0; transform: translateY(12px); }
      to { opacity: 1; transform: translateY(0); }
    }
    .animate-in {
      animation: fadeIn 0.4s cubic-bezier(0.4, 0, 0.2, 1) forwards;
    }

    .scrollbar-thin::-webkit-scrollbar { height: 6px; }
    .scrollbar-thin::-webkit-scrollbar-track { background: #f1f5f9; border-radius: 3px; }
    .scrollbar-thin::-webkit-scrollbar-thumb { background: #bfcffe; border-radius: 3px; }
    .scrollbar-thin::-webkit-scrollbar-thumb:hover { background: #93aefd; }

    .input-field {
      width: 100%;
      padding: 10px 14px;
      border: 1.5px solid #e2e8f0;
      border-radius: 10px;
      font-size: 14px;
      transition: all 0.2s;
      background: white;
    }
    .input-field:focus {
      outline: none;
      border-color: #3b5ef5;
      box-shadow: 0 0 0 3px rgba(59, 94, 245, 0.12);
    }

    .hero-gradient {
      background: linear-gradient(135deg, #1e2aae 0%, #3b5ef5 50%, #6085fa 100%);
    }
  </style>
</head>
<body class="p-4 md:p-8">
  <div class="max-w-7xl mx-auto">

    <!-- ===== HEADER ===== -->
    <header class="hero-gradient rounded-2xl shadow-xl p-6 md:p-8 mb-6 flex items-center justify-between">
      <div>
        <div class="flex items-center gap-3 mb-1">
          <div class="w-10 h-10 bg-white/20 rounded-xl flex items-center justify-center">
            <i class="fas fa-chart-line text-white text-lg"></i>
          </div>
          <h1 class="text-2xl md:text-3xl font-black text-white tracking-tight">HeadFlow</h1>
        </div>
        <p class="text-royal-200 text-sm md:text-base ml-[52px]">인원 · 인건비 통합 분석 대시보드</p>
      </div>
      <div class="hidden md:flex items-center gap-2 text-white/60 text-xs">
        <i class="fas fa-shield-halved"></i>
        <span>모든 데이터는 브라우저에서만 처리됩니다</span>
      </div>
    </header>

    <!-- ===== UPLOAD SECTION ===== -->
    <section id="uploadSection" class="glass-card p-6 md:p-8 mb-6 animate-in">
      <div class="flex items-center gap-3 mb-6">
        <div class="w-8 h-8 bg-royal-100 rounded-lg flex items-center justify-center">
          <i class="fas fa-cloud-arrow-up text-royal-600 text-sm"></i>
        </div>
        <h2 class="text-xl font-bold text-gray-800">데이터 업로드</h2>
      </div>

      <div class="grid md:grid-cols-2 gap-5">
        <!-- DMR Upload -->
        <div class="upload-zone p-8 text-center cursor-pointer" id="dmrZone">
          <input type="file" id="dmrFile" accept=".xlsx,.xls" class="hidden">
          <div class="w-16 h-16 bg-royal-100 rounded-2xl flex items-center justify-center mx-auto mb-4">
            <i class="fas fa-file-excel text-royal-600 text-2xl"></i>
          </div>
          <h3 class="font-semibold text-gray-700 mb-1">일일인원현황 (DMR)</h3>
          <p class="text-sm text-gray-400" id="dmrStatus">클릭하거나 파일을 드래그하세요</p>
        </div>

        <!-- Cost Upload -->
        <div class="upload-zone p-8 text-center cursor-pointer" id="costZone">
          <input type="file" id="costFile" accept=".xlsx,.xls" class="hidden">
          <div class="w-16 h-16 bg-emerald-100 rounded-2xl flex items-center justify-center mx-auto mb-4">
            <i class="fas fa-coins text-emerald-600 text-2xl"></i>
          </div>
          <h3 class="font-semibold text-gray-700 mb-1">인건비 자료</h3>
          <p class="text-sm text-gray-400" id="costStatus">클릭하거나 파일을 드래그하세요</p>
        </div>
      </div>

      <!-- OS Personnel & Cost Input -->
      <div class="mt-6 p-5 bg-royal-50 rounded-xl border border-royal-200">
        <div class="flex items-center gap-2 mb-4">
          <span class="text-lg">🇻🇳</span>
          <h3 class="font-bold text-gray-800">OS (아웃소싱) 설정</h3>
        </div>
        <div class="grid md:grid-cols-2 gap-5">
          <div class="bg-white p-4 rounded-xl border border-gray-100">
            <h4 class="font-bold text-sm text-royal-700 mb-3 pb-2 border-b border-royal-100">DJ1 법인</h4>
            <div class="grid grid-cols-2 gap-3">
              <div>
                <label class="block text-xs font-medium text-gray-500 mb-1">인원 (명)</label>
                <input type="number" id="osDJ1" value="100.0" step="0.5" min="0" class="input-field">
              </div>
              <div>
                <label class="block text-xs font-medium text-gray-500 mb-1">비용 (백만동)</label>
                <input type="number" id="osCostDJ1" value="0" step="1" min="0" placeholder="VND" class="input-field bg-emerald-50">
              </div>
            </div>
          </div>
          <div class="bg-white p-4 rounded-xl border border-gray-100">
            <h4 class="font-bold text-sm text-royal-700 mb-3 pb-2 border-b border-royal-100">DJ2 법인</h4>
            <div class="grid grid-cols-2 gap-3">
              <div>
                <label class="block text-xs font-medium text-gray-500 mb-1">인원 (명)</label>
                <input type="number" id="osDJ2" value="150.0" step="0.5" min="0" class="input-field">
              </div>
              <div>
                <label class="block text-xs font-medium text-gray-500 mb-1">비용 (백만동)</label>
                <input type="number" id="osCostDJ2" value="0" step="1" min="0" placeholder="VND" class="input-field bg-emerald-50">
              </div>
            </div>
          </div>
        </div>
        <p class="text-xs text-gray-400 mt-3 flex items-center gap-1">
          <i class="fas fa-circle-info text-royal-400"></i>
          입력한 비용(백만동)은 별도의 환율 계산 없이 그대로 합산됩니다.
        </p>
      </div>

      <!-- Analyze Button -->
      <button id="analyzeBtn" disabled class="btn-primary w-full mt-6 text-base">
        <i class="fas fa-magnifying-glass-chart mr-2"></i>분석 시작 (파일을 먼저 업로드하세요)
      </button>
    </section>

    <!-- ===== RESULTS SECTION ===== -->
    <section id="resultsSection" class="hidden">

      <!-- Tab Bar -->
      <div class="glass-card p-3 mb-6 flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3">
        <div class="flex gap-2 overflow-x-auto scrollbar-thin pb-1 w-full sm:w-auto" id="tabBar">
          <button class="tab-btn active" data-tab="total"><i class="fas fa-globe mr-1.5"></i>통합</button>
          <button class="tab-btn" data-tab="dj1"><i class="fas fa-building mr-1.5"></i>DJ1</button>
          <button class="tab-btn" data-tab="dj2"><i class="fas fa-building-columns mr-1.5"></i>DJ2</button>
          <button class="tab-btn" data-tab="trend"><i class="fas fa-chart-line mr-1.5"></i>24개월 트렌드</button>
        </div>
        <button id="downloadExcel" class="btn-success flex items-center gap-2 shrink-0">
          <i class="fas fa-file-arrow-down"></i>
          <span>Excel 다운로드</span>
        </button>
      </div>

      <!-- ===== DASHBOARD VIEW (total / dj1 / dj2) ===== -->
      <div id="dashboardView">

        <!-- KPI Cards -->
        <div class="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-4 mb-6">
          <div class="metric-card">
            <div class="flex items-center gap-2 mb-3">
              <div class="w-8 h-8 bg-royal-100 rounded-lg flex items-center justify-center">
                <i class="fas fa-users text-royal-600 text-sm"></i>
              </div>
              <span class="text-xs font-medium text-gray-500">정원 (T/O)</span>
            </div>
            <p class="text-2xl font-black text-gray-800" id="metric-to">-</p>
          </div>
          <div class="metric-card">
            <div class="flex items-center gap-2 mb-3">
              <div class="w-8 h-8 bg-blue-100 rounded-lg flex items-center justify-center">
                <i class="fas fa-user-check text-blue-600 text-sm"></i>
              </div>
              <span class="text-xs font-medium text-gray-500">현원</span>
            </div>
            <p class="text-2xl font-black text-gray-800" id="metric-actual">-</p>
          </div>
          <div class="metric-card">
            <div class="flex items-center gap-2 mb-3">
              <div class="w-8 h-8 bg-indigo-100 rounded-lg flex items-center justify-center">
                <i class="fas fa-scale-balanced text-indigo-600 text-sm"></i>
              </div>
              <span class="text-xs font-medium text-gray-500">평균 인원</span>
            </div>
            <p class="text-2xl font-black text-gray-800" id="metric-fte">-</p>
          </div>
          <div class="metric-card">
            <div class="flex items-center gap-2 mb-3">
              <div class="w-8 h-8 bg-emerald-100 rounded-lg flex items-center justify-center">
                <i class="fas fa-wallet text-emerald-600 text-sm"></i>
              </div>
              <span class="text-xs font-medium text-gray-500">인건비</span>
            </div>
            <p class="text-2xl font-black text-gray-800" id="metric-cost">-</p>
          </div>
          <div class="metric-card">
            <div class="flex items-center gap-2 mb-3">
              <div class="w-8 h-8 bg-red-100 rounded-lg flex items-center justify-center">
                <i class="fas fa-triangle-exclamation text-red-500 text-sm"></i>
              </div>
              <span class="text-xs font-medium text-gray-500">손실 추정</span>
            </div>
            <p class="text-2xl font-black text-red-500" id="metric-loss">-</p>
          </div>
          <div class="metric-card">
            <div class="flex items-center gap-2 mb-3">
              <div class="w-8 h-8 bg-amber-100 rounded-lg flex items-center justify-center">
                <i class="fas fa-user-tag text-amber-600 text-sm"></i>
              </div>
              <span class="text-xs font-medium text-gray-500">인당 평균</span>
            </div>
            <p class="text-2xl font-black text-gray-800" id="metric-avg">-</p>
          </div>
        </div>

        <!-- Charts -->
        <div class="grid md:grid-cols-2 gap-6 mb-6">
          <div class="glass-card p-6">
            <h3 class="text-base font-bold text-gray-800 mb-4 flex items-center gap-2">
              <i class="fas fa-chart-bar text-royal-500"></i>인원 정교화 분석
            </h3>
            <canvas id="personnelChart"></canvas>
          </div>
          <div class="glass-card p-6">
            <h3 class="text-base font-bold text-gray-800 mb-4 flex items-center gap-2">
              <i class="fas fa-chart-pie text-royal-500"></i>부서별 인건비 비중
            </h3>
            <canvas id="costChart"></canvas>
          </div>
        </div>

        <!-- Data Table -->
        <div class="glass-card p-6">
          <h3 class="text-base font-bold text-gray-800 mb-4 flex items-center gap-2">
            <i class="fas fa-table text-royal-500"></i>상세 데이터
          </h3>
          <div class="overflow-x-auto rounded-xl border border-gray-200 scrollbar-thin" style="max-height: 480px; overflow-y: auto;">
            <table class="min-w-full data-table">
              <thead>
                <tr>
                  <th class="text-left rounded-tl-xl">부서</th>
                  <th class="text-left">직위</th>
                  <th class="text-right">정원</th>
                  <th class="text-right">현원</th>
                  <th class="text-right">FTE</th>
                  <th class="text-right rounded-tr-xl">인건비</th>
                </tr>
              </thead>
              <tbody id="mainTableBody"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- ===== TREND VIEW (24-month) ===== -->
      <div id="trendView" class="hidden">

        <!-- Data Input Card -->
        <div class="glass-card p-6 mb-6 border-l-4 border-l-royal-500">
          <h4 class="font-bold text-gray-800 mb-4 flex items-center gap-2">
            <i class="fas fa-floppy-disk text-royal-500"></i>월별 데이터 저장
          </h4>
          <div class="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
            <div>
              <label class="block text-sm font-medium text-gray-600 mb-1.5">년/월 선택</label>
              <input type="month" id="monthPicker" class="input-field">
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-600 mb-1.5">매출액 (백만원)</label>
              <input type="number" id="revenueInput" placeholder="예: 1000" class="input-field">
            </div>
            <div class="flex items-end">
              <button id="saveMonthDataBtn" class="btn-primary w-full text-sm py-[11px]">
                <i class="fas fa-floppy-disk mr-1.5"></i>현재 데이터 저장
              </button>
            </div>
          </div>
          <p class="text-xs text-gray-400 flex items-center gap-1.5 bg-royal-50 p-3 rounded-lg">
            <i class="fas fa-circle-info text-royal-400"></i>
            현재 분석된 데이터를 선택한 월에 저장합니다. DMR + 인건비 파일을 먼저 업로드한 후 저장하세요.
          </p>
        </div>

        <!-- Saved Data List -->
        <div class="glass-card p-6 mb-6">
          <div class="flex justify-between items-center mb-4">
            <h4 class="font-bold text-gray-800 flex items-center gap-2">
              <i class="fas fa-calendar-check text-royal-500"></i>저장된 데이터 (최근 24개월)
            </h4>
            <button id="clearHistoryBtn" class="text-sm text-red-500 hover:text-red-700 font-medium flex items-center gap-1 transition">
              <i class="fas fa-trash-can"></i>전체 초기화
            </button>
          </div>
          <div id="savedMonthsList" class="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-6 gap-3">
            <div class="text-center text-gray-400 text-sm col-span-full py-8">저장된 데이터가 없습니다</div>
          </div>
        </div>

        <!-- 24-Month Trend Table -->
        <div class="glass-card p-6 mb-6">
          <h4 class="font-bold text-gray-800 mb-4 flex items-center gap-2">
            <i class="fas fa-table-list text-royal-500"></i>24개월 추세 테이블
          </h4>
          <div class="overflow-x-auto scrollbar-thin rounded-xl border border-gray-200">
            <div id="trendTableContainer"></div>
          </div>
        </div>

        <!-- Trend Chart -->
        <div class="glass-card p-6">
          <div class="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3 mb-4">
            <h4 class="font-bold text-gray-800 flex items-center gap-2">
              <i class="fas fa-chart-area text-royal-500"></i>추세 그래프
            </h4>
            <select id="trendMetricSelect" class="input-field w-auto text-sm">
              <option value="revenue">매출액</option>
              <option value="totalActual">총 인원</option>
              <option value="totalFTE">총 FTE</option>
              <option value="totalCost">총 인건비</option>
              <option value="avgCost">인당 평균 인건비</option>
              <option value="turnoverRate">퇴직률</option>
            </select>
          </div>
          <canvas id="trendChart" height="100"></canvas>
        </div>
      </div>

    </section>
  </div>

  <script src="/static/app.js"></script>
</body>
</html>`
  return c.html(html)
})

export default app
