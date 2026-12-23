# 연말정산 누락 체크 — 무료 간이 계산기 (2026년 귀속)

총급여와 지출 항목 6가지만 입력하면 2026년 귀속 연말정산에서 놓치기 쉬운 **세액공제·환급액 추정치**, **홈택스 간소화에 자동으로 잡히지 않는 영수증 체크리스트**, **연금저축·IRP 남은 납입 한도**를 브라우저에서 바로 계산해 주는 단일 HTML 페이지입니다.

- **배포 주소**: https://hahwang0309.github.io/yearend-tax-check/
- **파일 구성**: `index.html` (단일 파일 — 외부 CDN·폰트·스크립트·이미지 없음)

## 계산 항목

| 항목 | 간이 기준 |
| --- | --- |
| 의료비 · 안경·콘택트렌즈 | 병원·약국·현금 진료비 합계 − 총급여 3% → 15% · 안경·콘택트렌즈 1인당 50만원 한도 |
| 월세 세액공제 | 총급여 8,000만원 이하 무주택 세대주 · 연 1,000만원 한도 · 5,500만원 이하 17% / 초과 15% |
| 연금저축 · IRP | 연금저축 600만원 + IRP 300만원 = 합산 900만원 한도 · 5,500만원 이하 16.5% / 초과 13.2% |
| 교복 · 체육복 구입비 | 학생 1인당 50만원 한도 × 15% |
| 취학 전 학원비 · 현금 진료비 | 아이 1인당 300만원 한도 × 15% |
| 기부금 | 총급여 30% 한도 · 1,000만원 이하 15% / 초과분 30% |

## 사용 방법

1. 브라우저에서 https://hahwang0309.github.io/yearend-tax-check/ 를 엽니다.
2. **총급여(만원)** 를 입력하면 한계세율이 자동으로 추정됩니다. (직접 선택 가능)
3. 해당하는 지출 항목의 금액을 입력하면 결과 카드가 실시간으로 갱신됩니다.
4. 결과 카드에서 **결과 텍스트 복사** 또는 **CSV 저장**으로 결과를 저장할 수 있습니다.

## ⚠️ 참고용 간이 추정치 안내

이 계산기는 **참고용 간이 추정치**를 제공하는 도구이며, 실제 결정세액·환급액을 보장하지 않습니다. 최종 금액은 국세청 홈택스의 연말정산 간소화 자료와 회사의 연말정산 결과를 기준으로 확인하세요.

- 부양가족·국민연금·기타 소득공제, 표준세액공제 비교, 지방소득세 반영분, 자녀세액공제, 신용카드 소득공제 등은 단순화되어 있습니다.
- 세법과 한도는 바뀔 수 있으므로 사용 시점의 기준을 직접 확인하세요.

## 개인정보 보호

- 이 페이지는 **입력값을 서버로 전송하거나 어디에도 저장하지 않습니다.** (회원가입·로그인 없음, 쿠키·로컬스토리지·분석 도구 없음)
- 계산은 전적으로 사용자의 브라우저 안에서만 이루어집니다.
- 외부 스크립트·폰트·이미지를 불러오지 않으므로 오프라인에서도 동작합니다.

## English

A single-file, dependency-free browser calculator for a quick estimate of 2026 Korean year-end tax deductions (medical expenses, monthly rent, pension/IRP, school uniforms, pre-school tuition, donations), a receipt checklist for items not auto-reported to Hometax, and remaining pension/IRP contribution limits.

**Disclaimer**: For reference only — estimates may differ from the official year-end tax settlement result. Verify final figures with Hometax (국세청 홈택스). No input data is sent or stored anywhere; everything runs locally in the browser.
