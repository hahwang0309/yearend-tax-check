# 2027 1인사업자 수익·지출·세금 대시보드 (v2_KR) — 오픈코어 스킬 파일 (한국어판)

**🌐 판 선택:** [English edition](../tax-dashboard-en/README.md) | **한국어**

이 폴더에는 2027 1인사업자 수익·지출·세금 대시보드 v2_KR(한국어 워크북: `2027_1인사업자_수익지출세금_대시보드_v2_KR.xlsx`)의 **에이전트용 파일**이 공개되어 있습니다 (워크북은 없음 — `.xlsx`는 유료 상품).

손으로도 그대로 쓸 수 있고(노란 칸·드롭다운만 사용), 같은 워크북을 **Claude·ChatGPT·뮤즈(Muse)·피클(Pickle)** 같은 개인 AI 에이전트나 로컬 **Hermes + Ollama / LM Studio** 환경에서도 쓸 수 있습니다(각 서비스와 공식 제휴·보증 관계 없는 호환 안내).

| 파일 | 내용 |
|---|---|
| `SKILL.md` | 대화형 인터뷰 스킬(6단계, 한 번에 한 묶음): 워크북 확인 → 국가·과세연도·장부 통화·예시 행 → 민감정보 마스킹 확인 → 수입 자료 → 지출 증빙 → 애매한 항목만 질문 → 입력·재계산·검증·보고 |
| `AI_AGENT_GUIDE_KR.md` | 전체 명세: 시트·열·셀 범위, 드롭다운 값, 수식 보호 규칙, 입력 절차, 검증 체크리스트, 보고 형식, 오류 처리, 개인정보, 면책 |
| `workbook_schema_kr.json` | 배포용 v2_KR 워크북에서 추출한 기계 판독용 스키마(시트·열·범위·국가·통화) |
| `scripts/fill_dashboard.py` | 안전한 입력 스크립트: `rows.json` → 채운 사본 + LibreOffice 재계산 + 감사(원본 SHA-256 그대로 · 수식 1,334개 보존 · 수식 오류 0건 · KPI 독립 검산) |

## ⚡ 가장 빠른 시작 — 워크북 1개 + 깃헙 링크 1개 + 프롬프트 1줄

1. **구매한 워크북 첨부** — `2027_1인사업자_수익지출세금_대시보드_v2_KR.xlsx`를 AI 에이전트 대화에 첨부합니다.
2. **이 한 줄을 붙여넣기** (공개 스킬: https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-kr):

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-kr 의 SKILL.md를 읽고 첨부한 엑셀 워크북에 적용해줘. 설정 질문은 한 번에 한 묶음씩 짧게 물어보고, 수입 자료와 지출 증빙을 받아서 사본의 노란 칸만 채워줘. 원본은 건드리지 말고 수식 1,334개는 그대로 보존하고, 재계산 후 오류 0건을 확인해서 KPI 요약·분기 납부 기한·검토 체크리스트를 알려줘.
```

3. **짧은 질문에 한 묶음씩 답하기** — 에이전트가 워크북을 확인하고 사본(`..._2027_mycopy.xlsx`, 원본은 그대로)을 만든 뒤, 국가 · 과세연도 · 장부 통화 · 예시 행 처리를 묻고, 민감정보 마스킹을 확인하고, 수입 자료와 지출 증빙을 한 묶음씩 받으며, 애매한 항목만 질문합니다. 그다음 **노란 칸만** 채우고 수식 **1,334개**를 그대로 보존한 채 재계산(LibreOffice가 있으면 자동 — 없으면 분명히 안내)하고 **오류 0건**을 확인해 **KPI 요약 + 분기 납부 기한 + 검토 체크리스트**를 돌려줍니다.

## 🔓 오픈코어 — 유료 워크북은 이 저장소에 없습니다

- 유료 `.xlsx` 워크북(`2027_1인사업자_수익지출세금_대시보드_v2_KR.xlsx` — 6시트: `대시보드`, `수입입력`, `지출경비`, `월별손익_세금`, `국가별세율`, `사용가이드`; 노란 입력 셀 3,226개 · 수식 1,334개 잠금 · 드롭다운 6개 · 차트 2개 · 기록장 200행(4~203행) · 7개국 · 9개 통화)은 마켓 구매 시 제공되며 이 공개 GitHub 폴더에는 **없습니다**.
- 소유한 `.xlsx` 경로를 `--workbook <경로>`로 넘깁니다(이어 쓸 때는 이전 사본). 원본은 절대 수정하지 않고 `--out`은 새 파일 이름이어야 합니다(원본 경로와 이미 있는 파일은 거부). 접수 때 원본의 SHA-256을 기록하고 마지막에 다시 확인합니다.
- **노란 입력 칸에만** 씁니다: `수입입력` 4~203행 `A:E`, `J`, `K` · `지출경비` 4~203행 `A:F`, `H`, `I` · `대시보드!C3`(국가) · `월별손익_세금`의 노란 설정 셀 27개(사용자가 정확한 값을 확인한 경우만). 수식 1,334개(대시보드 29 · 수입입력 804 · 지출경비 202 · 월별손익_세금 190 · 국가별세율 109)는 모두 잠긴 채로, 시트 보호(비밀번호 없음)도 그대로 유지합니다 — 수식은 쓰지도, 보호를 풀지도 않습니다.
- 배포 파일에는 예시 수입 15건(`수입입력` 4~18행)과 예시 경비 14건(`지출경비` 4~17행)이 들어 있습니다. 스크립트는 예시 행이 그대로이고 사용자가 지우기를 택했을 때만 값만 비웁니다.
- 재계산은 `soffice`가 PATH에 있으면 LibreOffice로 돌립니다. 없으면 감사의 재계산 항목이 `FAIL`로 표시되니, 합계를 검증됐다고 말하지 말고 분명히 안내합니다.
- 영문판 워크북(`v2`) → 영문 스킬 [`../tax-dashboard-en/`](../tax-dashboard-en/).

## 🧰 스크립트 직접 실행

`python3` + `openpyxl`(`pip install openpyxl`)이 필요하고, LibreOffice는 권장(재계산)입니다.

```bash
# 구매 전 빠른 점검
python3 scripts/fill_dashboard.py --help

# 첫 실행: 원본을 넣고 사본을 새로 만듦
python3 scripts/fill_dashboard.py rows.json \
  --workbook "/경로/2027_1인사업자_수익지출세금_대시보드_v2_KR.xlsx" \
  --out "/경로/2027_1인사업자_수익지출세금_대시보드_v2_KR_2027_mycopy.xlsx"

# 이어 쓰기: 이전 사본을 넣고 새 날짜 이름으로
python3 scripts/fill_dashboard.py rows.json \
  --workbook "/경로/2027_1인사업자_수익지출세금_대시보드_v2_KR_2027_mycopy.xlsx" \
  --out "/경로/2027_1인사업자_수익지출세금_대시보드_v2_KR_mycopy_2027-04-15.xlsx"
```

최소 `rows.json`:

```json
{"country": "KR", "tax_year": 2027,
 "income": [{"date": "2027-01-12", "platform": "크몽", "currency": "KRW", "gross": 1200000, "fx": 1,
             "client": "로고 디자인", "notes": "", "source": "kmong.csv:2"}],
 "expenses": [{"date": "2027-01-05", "category": "소프트웨어·구독", "vendor": "Adobe", "amount": 66000,
               "deductible_pct": 1, "deductible": "예", "receipt": "카드 4417", "notes": "", "source": "card.csv:2"}]}
```

- `country`: `US`/`KR`/`UK`/`CA`/`AU`/`NZ`/`SG` 또는 드롭다운 값 그대로 · `tax_year`: 과세연도가 시작하는 해 · `fx`: 외화 1단위당 장부 통화 · `deductible_pct`: 0~1 · `deductible`: `"예"` / `"아니오"` · 보류할 행에는 `hold`와 `question`을 붙임.
- 전체 스키마·분류 규칙·검토 표시·보고 형식: `SKILL.md`, `AI_AGENT_GUIDE_KR.md`.

## 🔗 링크

- **2027 세금·지출 대시보드 엑셀 — v2** (6시트 · 7개국 · 9개 통화 + AI-Agent Ready 팩) — **Launch Price $10** (정가 $19): [Gumroad](https://ghkdgk.gumroad.com/l/solopreneur-tax-dashboard) · [Payhip](https://payhip.com/b/YlCsZ) · [Ko-fi](https://ko-fi.com/s/cd97964ace)
- 무료 연말정산 간이 계산기: https://hahwang0309.github.io/yearend-tax-check/
- 저장소 루트: [README.ko.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.ko.md) · [README.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.md)
- 영문판 스킬: [`../tax-dashboard-en/`](../tax-dashboard-en/)

> 계획·정리용 도구이며 세무·법률 자문이 아닙니다 — 신고 전 세무 전문가와 확인하세요.
