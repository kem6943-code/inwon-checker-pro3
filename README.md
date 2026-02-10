# HeadFlow - 인원/인건비 통합 분석 대시보드

## 프로젝트 개요
- **Name**: HeadFlow (인원 분석 대시보드)
- **Goal**: DJ1/DJ2 법인별 인원(정원/현원) 및 인건비를 엑셀 파일로부터 자동 파싱하여 실시간 대시보드로 시각화
- **제작**: 리쫑 대리
- **Version**: v3.0

## URL
- **Sandbox**: https://3000-ietqmxvze4wxd64letyg5-8f57ffe2.sandbox.novita.ai

## 주요 기능
- DMR(일일인원현황) 엑셀 파일 업로드 및 자동 파싱 (Report_DJ1, Report_DJ2 시트)
- 인건비 엑셀 파일 업로드 및 "급여(파트별)" 섹션 자동 파싱
- DJ1/DJ2/통합 탭 전환 대시보드
- KPI 카드: 정원(T/O), 현원, 평균인원(FTE), 인건비, 손실추정, 인당평균
- 인원 분석 바 차트 + 부서별 인건비 도넛 차트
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

## v3.0 수정 내역

### DJ2 정원 0명 / 손실추정 0.0M 근본 원인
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
