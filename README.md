# HeadFlow - 인원/인건비 통합 분석 대시보드

## 프로젝트 개요
- **Name**: HeadFlow (인원 분석 대시보드)
- **Goal**: DJ1/DJ2 법인별 인원(정원/현원) 및 인건비를 엑셀 파일로부터 자동 파싱하여 실시간 대시보드로 시각화
- **제작**: 리쫑 대리
- **Version**: v3.1

## URL
- **Sandbox**: https://3000-ietqmxvze4wxd64letyg5-8f57ffe2.sandbox.novita.ai

## 주요 기능
- DMR(일일인원현황) 엑셀 파일 업로드 및 자동 파싱 (Report_DJ1, Report_DJ2 시트)
- 인건비 엑셀 파일 업로드 및 "급여(파트별)" 섹션 자동 파싱
- DJ1/DJ2/통합 탭 전환 대시보드
- KPI 카드: 정원(T/O), 현원, 평균인원(FTE), 인건비, 손실추정, 인당평균
- 인원 분석 바 차트 + **부서별 인건비 비중 도넛 차트** (v3.1 수정)
- 상세 데이터 테이블 (합계행 포함)
- Excel 다운로드 (분석 결과 엑셀 내보내기)
- OS(아웃소싱) 인원/비용 수동 입력
- 24개월 추세 리포트 (localStorage 기반 월별 저장/조회)
- 추세 그래프 (매출, 인원, FTE, 인건비, 인당평균, 퇴직률)

## 기술 스택
- **Backend**: Hono (Cloudflare Pages)
- **Frontend**: Tailwind CSS (CDN), SheetJS (xlsx), Chart.js, Font Awesome, Inter Font
- **배포**: Cloudflare Pages / Wrangler
- **데이터 처리**: 100% 브라우저 내 처리 (서버 전송 없음)

## 데이터 구조

### DMR 파일 (일일인원현황)
- **시트**: Report_DJ1, Report_DJ2 (별도 시트)
- **DJ1 컬럼**: C2=부서(Team), C3=직/간접, C4=정원(T/O), C5=현재원(Current)
- **DJ2 컬럼**: C2=부서(Team), C3=세부(Detail), C4=직/간접, C5=정원(T/O), C6-C11=히스토리, C12=현재원(Current)

### 인건비 파일
- **시트**: 2025 (연도별)
- **섹션**: "3. 급여(파트별)" → DJ_1[C5], DJ_2[C6], DJ_3[C7], 공통[C8], 합계[C9]
- **행 구조**: 부서명[C1] + STL(소계)[C3] → 합계 비용

## v3.1 수정 내역 (2026-02-10)

### 1. 부서별 인건비 비중 차트 안 나오는 문제 수정
- **근본 원인**: `normalizeCostDept` 함수에서 `Press+금형`이 `Injection+금형`으로 잘못 매핑
  - `'금형' in m` 조건이 `'PRESS+금형'`에도 매칭되어 Press 비용이 Injection을 덮어씌움
  - costMap에 `Press+금형` 키가 소실 → 판금 부서의 비용 = 0
  - Injection 비용이 8,666M → 1,965M으로 교체되어 전체 비용 왜곡
- **수정**: `PRESS` 체크를 `금형` 체크보다 먼저 수행하여 substring 충돌 방지
- **검증**: Node.js 시뮬레이션으로 28개 STL 행 모두 정상 파싱, DJ2 합계 37,008M 확인

### 2. 손실추정 0.0M 문제 수정
- **근본 원인**: FTE = 현원 × weight + OS인원(150명) → FTE(316.8) > 정원(265) → gap 음수 → 0 클램프
- **수정**: 손실추정 계산에서 OS 인원을 제외한 정규직 FTE로 gap 계산
  - `regularFTE = totalFTE - osVal` (OS 제외)
  - `gap = totalTO - regularFTE` (정규직 기준 갭)
  - `ghostSalary = baseCost * leakageRatio` (OS 비용 제외한 baseCost 기준)

### 3. 기타 개선
- `allRows` 생성 시 `dj1Cost`/`dj2Cost`/`totalCostVal` 기본값 0 명시적 설정
- `renderCostChart`에 비중(%) 표시 추가 (툴팁에 퍼센트 노출)
- 디버그 콘솔 로그 추가 (costMap, deptCosts, loss 계산 과정 추적)

## v3.0 수정 내역

### DJ2 정원 0명 근본 원인
1. **DJ1과 DJ2 시트의 컬럼 레이아웃이 완전히 다름**
   - DJ1: 정원=C4, 현원=C5 (단순 구조)
   - DJ2: 정원=C5, 현원=C12 (히스토리 컬럼이 사이에 끼어있음)
2. **이전 파서가 동일한 컬럼 인덱스를 가정**하여 DJ2에서 정원 컬럼을 잘못 읽음
3. **S-Total 서브합계 행과 일반 데이터 행 구분 실패**

### 수정 사항
- `parseDJ1Sheet()` / `parseDJ2Sheet()` 분리 → 각각 고유 컬럼 감지
- DJ2 헤더에서 "정원(T/O)"과 "현재원(Current)" 위치를 동적으로 검출
- S-Total, 2 shift 소계, 빈 서브합계 행 정확히 필터링
- 인건비 파서: STL 행만 추출, (현)/(사) 부서를 부모 부서로 자동 집계
- 비용 비례 분배: 같은 부서 내 복수 행에 현원 비율로 분배

## 알려진 제한사항
- HR-GA, KR_Manager, 경영지원팀, 개발, 공무 등 일부 부서는 비용 파일에 DJ2 비용이 0으로 기록되어 비중 차트에 미표시
- OS 비용은 수동 입력 필요 (비용 파일의 OS 행은 자동 파싱되나 DMR 부서에 자동 매핑되지 않음)

## 사용 가이드
1. DMR 파일(일일인원현황)을 왼쪽 업로드 영역에 드래그
2. 인건비 파일(월별 부서별 인건비)을 오른쪽 업로드 영역에 드래그
3. OS 인원/비용 필요 시 아래 입력란에 설정
4. "분석 시작" 버튼 클릭
5. 통합/DJ1/DJ2 탭으로 법인별 확인
6. Excel 다운로드로 결과 저장

## 배포
- **Platform**: Cloudflare Pages
- **Tech Stack**: Hono + TypeScript + TailwindCSS (CDN) + SheetJS + Chart.js
- **Last Updated**: 2026-02-10
