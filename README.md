# HeadFlow - 인원 분석 대시보드

## Project Overview
- **Name**: HeadFlow
- **Goal**: 인원 현황(DMR)과 인건비 데이터를 업로드하여 통합 분석하는 웹 대시보드
- **Brand**: Royal Blue (#3b5ef5) & White 톤 기반 모던 UI

## 주요 기능
- Excel 파일(DMR, 인건비) 드래그 앤 드롭 업로드
- 법인별(DJ1/DJ2/통합) 탭 전환 분석
- KPI 카드: 정원, 현원, FTE, 인건비, 손실추정, 인당평균
- 부서별 인원 정교화 바 차트 / 인건비 비중 도넛 차트
- 상세 데이터 테이블
- OS(아웃소싱) 인원/비용 수동 입력
- 24개월 트렌드 리포트 (localStorage 기반)
- 월별 데이터 저장/조회/초기화
- Excel 내보내기
- 100% 클라이언트 사이드 - 서버 전송 없음

## 기술 스택
- **Backend**: Hono (Cloudflare Workers)
- **Frontend**: Tailwind CSS (CDN), Chart.js, SheetJS, Font Awesome, Inter 폰트
- **Build**: Vite + @hono/vite-build
- **Platform**: Cloudflare Pages

## 원본 코드 대비 수정사항

### 버그 수정
1. **깨진 HTML 구조**: `trendReportSection` 내 고아(orphan) `<th>`, `</thead>`, `</tbody>`, `</table>` 태그 제거 및 재구성
2. **중복 ID 오류**: `tableBody` ID가 두 곳에서 사용 → `mainTableBody`로 분리
3. **탭 전환 로직**: `dashboardContent`에 트렌드 관련 요소가 혼재 → `dashboardView` / `trendView`로 완전 분리
4. **차트 인스턴스 충돌**: 트렌드 차트 변수명이 전역 `trendChart`와 HTML canvas ID 충돌 → `trendChartInstance`로 분리
5. **0 나누기 방지**: totalActual이 0일 때 FTE 비율 계산 NaN 오류 수정
6. **인건비 중복 합산**: `Set` + `split(':')` 패턴 → 명시적 `deptCosts` 객체로 안전한 부서별 유니크 합산
7. **손실 추정 음수 방지**: `Math.max(0, leakageRatio)` 적용
8. **이벤트 위임**: 탭 버튼 각각 리스너 → 부모 컨테이너 위임 방식으로 변경
9. **파일 파싱 에러 핸들링**: try-catch 추가

### UI/UX 개선
- Royal Blue (#3b5ef5) + White 브랜드 컬러 적용
- Glass-morphism 카드 디자인
- Inter 웹폰트
- Font Awesome 아이콘 (이모지 → 벡터 아이콘)
- 메트릭 카드 hover 애니메이션 + 상단 그라데이션 라인
- 반응형 그리드 레이아웃
- 커스텀 스크롤바
- 업로드 완료 시 초록색 실선 보더 표시

## URLs
- **Sandbox**: 서비스 기동 후 포트 3000

## 사용 가이드
1. DMR(일일인원현황) 엑셀 파일과 인건비 엑셀 파일을 각각 업로드
2. OS 인원/비용 필요시 수동 입력
3. "분석 시작" 버튼 클릭
4. 탭으로 통합/DJ1/DJ2 전환
5. "24개월 트렌드" 탭에서 월별 데이터 누적 관리
6. Excel 다운로드 버튼으로 분석 결과 내보내기

## Deployment
- **Platform**: Cloudflare Pages
- **Tech Stack**: Hono + Vite + TailwindCSS (CDN)
- **Last Updated**: 2026-02-10
