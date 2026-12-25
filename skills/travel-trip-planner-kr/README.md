# 2027 여행 일정·예산·준비물 올인원 플래너 — 오픈코어 스킬 파일 (한국어판)

**🌐 판 선택:** [English edition](../travel-trip-planner-en/README.md) | **한국어**

이 폴더에는 2027 여행 일정·예산·준비물 올인원 플래너(한국어 워크북: `2027_여행일정_예산_준비물_올인원_플래너_KR.xlsx`)의 **에이전트용 파일**이 공개되어 있습니다 (워크북은 없음 — `.xlsx`는 유료 상품).

손으로도 그대로 쓸 수 있고(노란 칸·드롭다운만 사용), 같은 워크북을 **Claude·ChatGPT·뮤즈(Muse)·피클(Pickle)** 같은 개인 AI 에이전트나 로컬 **Hermes + Ollama / LM Studio** 환경에서도 쓸 수 있습니다(각 서비스와 공식 제휴·보증 관계 없는 호환 안내).

| 파일 | 내용 |
|---|---|
| `SKILL.md` | 예약 확인서로 채우기 스킬: 항공·숙소·렌터카 예약 메일·PDF·캡처를 읽어 `trip.json`을 만들고 새 사본(여행개요·일정표·예산정산·준비물체크)을 채운 뒤 대시보드 숫자를 보고합니다 |
| `references/AI_AGENT_GUIDE_KR.md` | 전체 명세: 모든 셀·열·드롭다운·규칙, 환산 예시 |
| `scripts/fill_trip.py` | `trip.json`을 새 사본에 쓰고 감사(수식 무변경·보호 유지)·재계산합니다 (`openpyxl` 필요) |

## ⚡ 가장 빠른 시작 — 워크북 1개 + 깃헙 링크 1개 + 프롬프트 1줄

1. **구매한 워크북 첨부** — `2027_여행일정_예산_준비물_올인원_플래너_KR.xlsx`와 항공·숙소·렌터카 예약 확인서(메일 본문, PDF, 캡처)를 AI 에이전트 대화에 첨부합니다.
2. **이 한 줄을 붙여넣기** (공개 스킬: https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/travel-trip-planner-kr):

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/travel-trip-planner-kr 의 SKILL.md를 읽고 첨부한 여행 플래너 워크북에 적용해줘. 항공·숙소·렌터카 예약 확인서를 읽어 새 사본(여행개요·일정표·예산정산·준비물체크)의 노란 입력 칸만 채우고, 재계산 후 오류 0건을 확인해서 대시보드 숫자를 보고해줘.
```

3. **그다음은 읽게만 두면** — 에이전트가 받은 확인서를 모두 읽고 `trip.json`을 만들어 새 사본(원본은 그대로)을 채우고, 빠지거나 불확실한 항목만 묻습니다. 결과 파일 경로 · 시트별 반영 건수 · 대시보드 숫자 6개(여행 일수, 총 예산, 확정 지출, 잔여 예산, 1인당 예상 비용, 패킹 완료율) · 아직 `예약필요`인 것을 보고합니다.

## 🔓 오픈코어 — 유료 워크북은 이 저장소에 없습니다

- 유료 `.xlsx` 워크북(`2027_여행일정_예산_준비물_올인원_플래너_KR.xlsx` — 6시트: `대시보드`, `여행개요`, `일정표`, `예산정산`, `준비물체크`, `사용가이드`; 수식 925개 잠금; 8개 통화)은 구매 시 제공되며 이 공개 GitHub 폴더에는 **없습니다**.
- 소유한 `.xlsx` 경로를 `--workbook <경로>`로 넘깁니다. `--out`은 새 파일 이름이어야 합니다(이미 있는 `--out`과 `src == out`은 거부). `--workbook`을 생략하면 `assets/`의 기본 템플릿을 찾는데, 이 오픈코어 사본에는 `assets/`가 없으니 항상 `--workbook`을 넘깁니다.
- **노란 입력 칸에만** 씁니다(여행개요 노란 칸 48개 · 일정표 5~124행 · 예산정산 6~125행 · 준비물체크 6~85행 · 예약 5행). 수식 925개는 모두 잠긴 채로, 모든 시트의 보호(비밀번호 없음)도 그대로 유지되며 스크립트가 수식 칸 무변경을 감사합니다.
- 행 한도: 예약 5행 · 일정표 120행 · 예산정산 120행 · 준비물 80행. `replace_samples: true`면 샘플 여행을 먼저 지웁니다.
- 환율은 워크북 자체 표(`여행개요`의 "1 USD = ? 단위", 8개 통화: USD KRW JPY EUR GBP THB VND SGD)로 환산합니다. 사용자가 준 환율일 때만 바꿉니다.
- 개인정보: 여권번호·카드번호·주민등록번호·계좌번호는 쓰지 않습니다(11~18자리 숫자는 자동으로 가림). 예약번호는 괜찮습니다.
- 재계산은 `soffice`가 PATH에 있으면 LibreOffice로 돌립니다. 없어도 파일은 기록되고 엑셀이 열 때 계산합니다(`fullCalcOnLoad`).

## 🧰 스크립트 직접 실행

`python3` + `openpyxl`(`pip install openpyxl`)이 필요하고, LibreOffice는 선택(재계산)입니다.

```bash
# 구매 전 빠른 점검
python3 scripts/fill_trip.py --help

# 예약 확인서 → trip.json → 새 사본
python3 scripts/fill_trip.py trip.json \
  --workbook "/경로/2027_여행일정_예산_준비물_올인원_플래너_KR.xlsx" \
  --out "/경로/내여행_플래너.xlsx"

# 이어 쓰기: 가장 최근 사본을 넣고 새 --out 이름으로
python3 scripts/fill_trip.py trip.json \
  --workbook "/경로/내여행_플래너.xlsx" \
  --out "/경로/내여행_플래너_v2.xlsx"
```

최소 `trip.json` (빠진 값은 넣지 말고 질문 목록에 올립니다):

```json
{
  "locale": "kr", "replace_samples": true,
  "trip": {"name": "오사카·교토 봄 여행", "destination": "일본 오사카·교토",
           "start_date": "2027-04-02", "end_date": "2027-04-04", "adults": 2, "children": 1,
           "base_currency": "KRW", "trip_currency": "JPY", "total_budget": 2900000,
           "fx_usd": {"JPY": 156}},
  "bookings": [{"type": "숙소", "provider": "교토 마치야 인", "confirmation": "KM-4471-8820"}],
  "itinerary": [{"day": 1, "time": "15:10", "place": "하루카 특급 간사이공항 → 교토역",
                 "category": "이동", "transport": "지하철·기차", "booking": "확정",
                 "address": "JR 하루카 지정석 4호차", "cost": 5400}],
  "budget": [{"item": "숙소 — 2박", "category": "숙소", "paid_by": "나", "currency": "JPY",
              "local": 52000, "budget": 500000, "split": "Y"}],
  "packing": [{"category": "필수서류", "item": "여권", "qty": 3, "owner": "나"}]
}
```

- 드롭다운 값은 워크북 표기를 씁니다(영문/한글 표기는 자동 변환, 그 밖의 값은 거부 — 질문).
- 전체 JSON 스키마·모든 셀·규칙: `SKILL.md`, `references/AI_AGENT_GUIDE_KR.md`.

## 🔗 링크

- 저장소 루트 — 2027 트래커 시리즈 전체와 현재 마켓 링크: [README.ko.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.ko.md) · [README.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.md)
- 영문판 스킬: [`../travel-trip-planner-en/`](../travel-trip-planner-en/)

> 비자·입국 규정은 단정하지 말고 공식 사이트 확인을 안내합니다. 준비물 초안 제안은 제안이라고 밝힙니다.
