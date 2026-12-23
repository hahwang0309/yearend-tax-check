# 🧮 연말정산 누락 체크 — 무료 간이 계산기 (2026년 귀속)

**▶ 바로 써보기: https://hahwang0309.github.io/yearend-tax-check/**

총급여와 지출 6가지만 입력하면 **2026년 귀속 연말정산에서 놓치기 쉬운 세액공제·환급액 추정치**, **홈택스 간소화에 자동으로 안 잡히는 영수증 체크리스트**, **연금저축·IRP 남은 납입 한도**를 브라우저에서 바로 계산해 주는 단일 HTML 웹 계산기입니다.

> ⚠️ **참고용 간이 추정치** · 입력값은 **브라우저 밖으로 전송·저장되지 않습니다** (가입·로그인·쿠키·분석 도구 없음)

[![Live](https://img.shields.io/badge/live-yearend--tax--check-223468)](https://hahwang0309.github.io/yearend-tax-check/)

## ✨ 이런 걸 해줍니다

- **놓치기 쉬운 세액공제 6항목** — 의료비·안경/콘택트렌즈, 월세, 연금저축·IRP, 교복·체육복, 취학 전 학원비·현금 진료비, 기부금
- **예상 세액공제·환급액** — 총급여로 한계세율 자동 추정(6~45%, 직접 선택 가능), 항목별 breakdown
- **연금저축·IRP 남은 납입 한도 게이지** — 12월 31일 마감 전 추가로 넣을 수 있는 금액과 절세액
- **직접 챙길 영수증 체크리스트** — 홈택스 간소화에 자동 조회되지 않는 서류를 체크박스로 정리
- **결과 텍스트 복사 · CSV 저장** — CSV는 UTF-8 BOM 포함이라 엑셀에서 바로 열림
- 외부 CDN·폰트·스크립트·이미지 0개 — 오프라인·모바일·데스크톱 모두 동작

| 항목 | 간이 기준 (2026년 귀속) |
| --- | --- |
| 의료비 · 안경·콘택트렌즈 | 병원·약국·현금 진료비 합계 − 총급여 3% → **15%** · 안경·콘택트렌즈 **1인당 50만원 한도** |
| 월세 세액공제 | 총급여 8,000만원 이하 무주택 세대주 · 연 **1,000만원 한도** · 5,500만원 이하 **17%** / 초과 **15%** |
| 연금저축 · IRP | 연금저축 600만원 + IRP 300만원 = **합산 900만원 한도** · 5,500만원 이하 **16.5%** / 초과 **13.2%** |
| 교복 · 체육복 구입비 | **학생 1인당 50만원 한도** × 15% |
| 취학 전 학원비 · 현금 진료비 | 아이 **1인당 300만원 한도** × 15% · 현금 진료비는 의료비 합계에 합산 |
| 기부금 | 총급여 **30% 한도** · 1,000만원 이하 15% / 초과분 30% |

## 📌 사용 방법

1. https://hahwang0309.github.io/yearend-tax-check/ 를 엽니다.
2. **총급여(만원)** 를 입력하면 한계세율이 자동으로 추정됩니다. (직접 선택 가능)
3. 해당하는 지출 항목 금액만 입력하면 결과 카드가 실시간으로 갱신됩니다.
4. 결과 카드에서 **결과 텍스트 복사** 또는 **CSV 저장**으로 결과를 보관하세요.

## 🔗 함께 보면 좋은 자료 · 구매 링크

*제작자가 직접 만든 디지털 상품 링크가 포함되어 있습니다. (Disclosure: links to digital products made by the author.)*

- 📝 **연말정산 체크 가이드 글 (티스토리)** — 공제 5~6가지·준비물·일정 정리  
  https://notion55111.tistory.com/14
- 🆓 **무료 N잡 세금 계산기 · 체크리스트 (`$0+`)** — 1시트 엑셀 + 1페이지 PDF 체크리스트  
  Gumroad: https://ghkdgk.gumroad.com/l/freelancer-tax-calculator · Payhip: https://payhip.com/b/34TwR
- 💼 **2027 1인 사업자·프리랜서 세금 대시보드 엑셀 (엑셀 5시트 + PDF 가이드)** — **Launch Price $10** (정가 $19)  
  Gumroad: https://ghkdgk.gumroad.com/l/solopreneur-tax-dashboard · Payhip: https://payhip.com/b/YlCsZ · Ko-fi: https://ko-fi.com/s/cd97964ace

*(One-line English: A free single-file Korean year-end tax estimate calculator with a receipt checklist and pension/IRP limit gauge. Author's digital products linked below: free N-job tax calculator ($0+) and the $10 Solopreneur Tax Dashboard.)*

## ⚠️ 참고용 간이 추정치 안내

이 계산기는 **참고용 간이 추정치**를 제공하는 도구이며, 실제 결정세액·환급액을 보장하지 않습니다. 최종 금액은 국세청 홈택스 연말정산 간소화 자료와 회사의 연말정산 결과를 기준으로 확인하세요.

- 부양가족·국민연금·기타 소득공제, 표준세액공제 비교, 지방소득세 반영분, 자녀세액공제, 신용카드 소득공제 등은 단순화되어 있습니다.
- 세법·한도는 바뀔 수 있으므로 사용 시점의 기준을 직접 확인하세요.

## 🔒 개인정보 보호

- **입력값을 서버로 전송하거나 어디에도 저장하지 않습니다.** (회원가입·로그인 없음, 쿠키·로컬스토리지·분석 도구 없음)
- 계산은 전적으로 사용자의 브라우저 안에서만 이루어집니다.
- 외부 스크립트·폰트·이미지를 불러오지 않으므로 오프라인에서도 동작합니다.

## 📁 파일 구성

- `index.html` — 계산기 본체 (단일 HTML 파일, 외부 리소스 0개)
- `README.md` — 이 문서

## English

A single-file, dependency-free browser calculator for a quick estimate of 2026 Korean year-end tax deductions (medical expenses, monthly rent, pension/IRP, school uniforms, pre-school tuition, donations), a checklist for receipts not auto-reported to Hometax, and remaining pension/IRP contribution limits. Works offline; no data leaves your browser.

**Live**: https://hahwang0309.github.io/yearend-tax-check/

**Related links (author's own digital products)**: [Free N-job tax calculator ($0+)](https://ghkdgk.gumroad.com/l/freelancer-tax-calculator) · [$10 Solopreneur Tax Dashboard (launch price, list $19)](https://ghkdgk.gumroad.com/l/solopreneur-tax-dashboard) · [Korean guide post](https://notion55111.tistory.com/14)

**Disclaimer**: For reference only — estimates may differ from the official year-end tax settlement result. Verify final figures with Hometax (국세청 홈택스). No input data is sent or stored anywhere; everything runs locally in the browser.
