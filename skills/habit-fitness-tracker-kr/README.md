# 2027 습관·운동·식단·체중 트래커 — 오픈코어 스킬 파일 (한국어판)

**🌐 판 선택:** [English edition](../habit-fitness-tracker-en/README.md) | **한국어**

이 폴더에는 2027 습관·운동·식단·체중 트래커(한국어 워크북: `2027_습관_운동_식단_체중_트래커_KR.xlsx`)의 **에이전트용 파일**이 공개되어 있습니다 (워크북은 없음 — `.xlsx`는 유료 상품).

손으로도 그대로 쓸 수 있고(노란 칸·드롭다운만 사용), 같은 워크북을 **Claude·ChatGPT·뮤즈(Muse)·피클(Pickle)** 같은 개인 AI 에이전트나 로컬 **Hermes + Ollama / LM Studio** 환경에서도 쓸 수 있습니다(각 서비스와 공식 제휴·보증 관계 없는 호환 안내).

| 파일 | 내용 |
|---|---|
| `SKILL.md` | 체크인·주간 코칭 스킬: 말로/글로 한 하루 체크인을 워크북 사본에 기록(습관 `Y` 표시, 운동 1행, 식단·체중 1행, 대시보드 기준일)하고 이번 주 수치와 짧은 코칭 요약을 돌려줍니다. `--review`로 파일을 쓰지 않는 주간 리뷰도 가능 |
| `references/AI_AGENT_GUIDE_KR.md` | 전체 안내: 워크북 지도, 계산 논리 표, JSON 스키마, 대화 절차, 코칭 기준 |
| `references/workbook_schema_kr.json` | 기계 판독용 지도: 시트·셀 주소, 입력 가능 범위, 드롭다운 값, 계산 논리, 샘플 값 |
| `scripts/fill_tracker.py` | 체크인(`checkin.json`) 하나를 워크북 **사본**에 쓰고 재계산한 뒤 요약·코칭을 출력하고 스스로 감사(수식 칸 무변경·보호 유지) |

## ⚡ 가장 빠른 시작 — 워크북 1개 + 깃헙 링크 1개 + 프롬프트 1줄

1. **구매한 워크북 첨부** — `2027_습관_운동_식단_체중_트래커_KR.xlsx`를 AI 에이전트 대화에 첨부합니다.
2. **이 한 줄을 붙여넣기** (공개 스킬: https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/habit-fitness-tracker-kr):

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/habit-fitness-tracker-kr 의 SKILL.md를 읽고 첨부한 습관·운동·식단 트래커에 적용해줘. 내가 말하는 하루 체크인(습관·운동·식단·물·수면·체중)을 사본에 기록하고, 노란 입력 칸만 채운 뒤 재계산해서 오류 0건을 확인하고 이번 주 수치와 짧은 주간 코칭 요약을 알려줘.
```

3. **그다음은 말로만** — 에이전트가 `SKILL.md`를 읽고 워크북을 확인한 뒤 사본(`..._기입_<날짜>.xlsx`, 원본은 그대로)을 만들어 노란 입력 칸만 채우고, 재계산·오류 0건 확인을 거쳐 이번 주 수치와 제안 최대 3개를 돌려줍니다.

## 🔓 오픈코어 — 유료 워크북은 이 저장소에 없습니다

- 유료 `.xlsx` 워크북(`2027_습관_운동_식단_체중_트래커_KR.xlsx` — 6시트 · 수식 3,472개 잠금 · 노란 입력 칸 7,683개 · 드롭다운 6개 · 차트 2개)은 구매 시 제공되며 이 공개 GitHub 폴더에는 **없습니다**.
- 소유한 `.xlsx` 경로를 `--workbook <경로>`로 넘깁니다. 원본은 절대 수정하지 않고 `--out`은 새 파일 경로여야 합니다(스크립트가 `src == out`을 거부).
- **노란 입력 칸에만** 씁니다: `프로필_목표!C5:C9, C13:C14, C18:C22, C26:C35` · `대시보드!C4` · `습관_기록!C6:L371`(문자 `Y`) · `운동_기록!A5:G204`와 `I5:I204` · `식단_체중_기록!A5:L204`. 수식 칸은 모두 잠긴 채로, 모든 시트의 보호(비밀번호 없음)도 그대로 유지되며 스크립트가 수식 무변경을 감사합니다.
- 재계산은 `soffice`가 PATH에 있으면 LibreOffice로 돌립니다. 없어도 파일은 기록되고 엑셀이 열 때 계산합니다(`fullCalcOnLoad`).
- 영문판 워크북(`2027_Habit_Fitness_Meal_Tracker_EN.xlsx`)에도 같은 스크립트를 쓸 수 있습니다 — 시트 이름으로 판을 자동 인식합니다.

## 🧰 스크립트 직접 실행

`python3` + `openpyxl`(`pip install openpyxl`)이 필요하고, LibreOffice는 선택(재계산)입니다.

```bash
# 구매 전 빠른 점검
python3 scripts/fill_tracker.py --help

# 하루 체크인 → 새 사본 (원본 워크북은 건드리지 않음)
python3 scripts/fill_tracker.py checkin.json \
  --workbook "/경로/2027_습관_운동_식단_체중_트래커_KR.xlsx" \
  --out "/경로/2027_습관_운동_식단_체중_트래커_KR_기입_2027-01-15.xlsx"

# 읽기 전용 주간 리뷰 — 파일을 쓰지 않음
python3 scripts/fill_tracker.py --review \
  --workbook "/경로/2027_습관_운동_식단_체중_트래커_KR.xlsx" --date 2027-01-15
```

최소 `checkin.json` (사용자가 말한 것만 넣습니다 — 없는 키는 그대로 둠):

```json
{
  "date": "2027-01-15",
  "habits_done": [1, 2, 3, 5, 6, 7, 8, 10],
  "workout": {"workout": "러닝", "area": "유산소", "minutes": 30, "intensity": "보통"},
  "meal": {"weight": 77.1, "water_L": 2.5, "sleep_h": 7.5, "condition": 4}
}
```

- 목표치·연도·습관 이름은 사용자가 바꿔 달라고 할 때만: `--allow-profile`과 함께 `profile_patch` / `targets_patch`를 넘깁니다.
- `--no-recalc`로 LibreOffice 재계산을 건너뜁니다.
- 전체 JSON 스키마·드롭다운 값·규칙: `SKILL.md`, `references/AI_AGENT_GUIDE_KR.md`.

## 🔗 링크

- 저장소 루트 — 2027 트래커 시리즈 전체와 현재 마켓 링크: [README.ko.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.ko.md) · [README.md](https://github.com/hahwang0309/yearend-tax-check/blob/main/README.md)
- 영문판 스킬: [`../habit-fitness-tracker-en/`](../habit-fitness-tracker-en/)

> 칼로리·BMI·목표 달성 수는 개인 기록용 추정치이며 의학적 조언이 아닙니다.
