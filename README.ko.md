**🌐 언어 선택:** [English](./README.md) | **한국어**

# 🧮 연말정산 누락 체크 — 무료 간이 계산기 (2026년 귀속)

**▶ 바로 써보기: https://hahwang0309.github.io/yearend-tax-check/**

총급여와 지출 6가지만 입력하면 **2026년 귀속 연말정산에서 놓치기 쉬운 세액공제·환급액 추정치**, **홈택스 간소화에 자동으로 안 잡히는 영수증 체크리스트**, **연금저축·IRP 남은 납입 한도**를 브라우저에서 바로 계산해 주는 단일 HTML 웹 계산기입니다.

> ⚠️ **참고용 간이 추정치** · 입력값은 **브라우저 밖으로 전송·저장되지 않습니다** (가입·로그인·쿠키·분석 도구 없음)

[![Live](https://img.shields.io/badge/live-yearend--tax--check-223468)](https://hahwang0309.github.io/yearend-tax-check/)

---

## ⚡ 초고속 시작 — 엑셀 1개 + 깃헙 링크 1개 + 복붙 프롬프트 1줄 (Fastest Start)

**필요한 건 세 가지뿐입니다: 엑셀 워크북, 깃헙 링크 1개, 프롬프트 1줄.**

1. **워크북 첨부** — 구매한 `2027_1인사업자_수익지출세금_대시보드_v2_KR.xlsx`(크몽 · Gumroad · Payhip · Ko-fi)를 AI 에이전트 대화(Claude·ChatGPT·뮤즈·피클, 또는 로컬 Hermes + Ollama / LM Studio — 각 서비스와 공식 제휴·보증 관계 없음)에 첨부합니다.
2. **이 한 줄을 붙여넣기** (한글판 워크북 · 공개 스킬: https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-kr):

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-kr 의 SKILL.md를 읽고 첨부한 엑셀 워크북에 적용해줘. 설정 질문은 한 번에 한 묶음씩 짧게 물어보고, 수입 자료와 지출 증빙을 받아서 사본의 노란 칸만 채워줘. 원본은 건드리지 말고 수식 1,334개는 그대로 보존하고, 재계산 후 오류 0건을 확인해서 KPI 요약·분기 납부 기한·검토 체크리스트를 알려줘.
```

   **영문판 워크북** — `2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx` · https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-en:

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-en (SKILL.md) and use it with my attached Excel workbook: ask me the setup questions one short batch at a time, then fill in my income and expenses. Work only on a copy, never overwrite my original, keep all 1,334 formulas intact, recalculate, verify 0 errors, and give me the KPI summary, quarterly tax due dates and review checklist.
```

3. **짧은 질문에 답하기** — 에이전트가 워크북을 확인하고 사본(`..._2027_mycopy.xlsx`, 원본은 그대로)을 만든 뒤, 국가 · 과세연도 · 장부 통화 · 예시 행 처리를 묻고, 민감정보 마스킹을 확인하고, 수입 자료와 지출 증빙을 한 묶음씩 받으며, 애매한 항목만 질문합니다. 그다음 **노란 칸만** 채우고 수식 **1,334개**를 그대로 보존한 채 재계산(LibreOffice가 있으면 자동 — 없으면 분명히 안내)하고 **오류 0건**을 확인해 **KPI 요약 + 분기 납부 기한 + 검토 체크리스트**를 돌려줍니다.

- **AI 없이도 OK:** 워크북은 손으로도 완전히 쓸 수 있습니다 — 노란 칸과 드롭다운만 있으면 됩니다.
- **클라우드 vs 로컬:** 클라우드 AI에 올린 자료는 서비스로 전송됩니다 — 민감정보를 먼저 가리세요. 업로드가 싫다면 로컬 에이전트(Hermes + Ollama / LM Studio 로컬 모델)를 쓰세요.
- **오픈코어:** 유료 `.xlsx` 워크북은 마켓 구매 시 제공되고, 스킬 파일(`SKILL.md`, `AI_AGENT_GUIDE_KR.md`, `workbook_schema_kr.json`, `scripts/fill_dashboard.py`)은 이 저장소의 [`skills/tax-dashboard-kr/`](./skills/tax-dashboard-kr/)와 [`skills/tax-dashboard-en/`](./skills/tax-dashboard-en/)에 공개되어 있습니다.

---

## 🧭 이 저장소는 **「2027 세금·지출 대시보드 엑셀」과 함께 쓰는 짝꿍 워크플로**입니다

**이 웹 계산기(무료)로 먼저 빠르게 점검하고 → 엑셀 대시보드로 1년 치를 관리하세요.**

| 단계 | 무엇을 하나 | 어디서 |
| --- | --- | --- |
| **Step 1 · 이 웹 계산기 (무료)** | 12월/연말정산 시즌에 놓치기 쉬운 **공제 6항목**과 **홈택스 간소화 누락 영수증**을 **1분 만에 빠른 점검**하고 결과를 **CSV로 내보내기** | ▶ https://hahwang0309.github.io/yearend-tax-check/ |
| **Step 2 · 2027 세금·지출 대시보드 엑셀** (**Launch Price $10**, 정가 $19) | 웹 계산기에서 찾은 항목과 1년치 수입·지출·영수증을 **수식 자동 계산(6시트 · 7개국 · 9개 통화)** + **AI-Agent Ready 팩**(2페이지 Quickstart + `AI_AGENT_GUIDE_KR.md/.pdf` + 설치형 `.skill`)**으로 쭉 관리 | [Gumroad](https://ghkdgk.gumroad.com/l/solopreneur-tax-dashboard) · [Payhip](https://payhip.com/b/YlCsZ) · [Ko-fi](https://ko-fi.com/s/cd97964ace) |
| 🎁 무료 스타터 | **무료 N잡 세금 계산기 · 체크리스트 (`$0+`)** — 1시트 엑셀 + 1페이지 PDF | [Gumroad](https://ghkdgk.gumroad.com/l/freelancer-tax-calculator) · [Payhip](https://payhip.com/b/34TwR) |

> **왜 같이 쓰나요?** 웹 계산기에서 "아, 이 공제를 빠뜨리겠구나" 하고 찾은 항목을, 엑셀 대시보드에 한 줄씩 적어 두면 1년 내내 누적되어 연말정산 때 그대로 씁니다. 이 웹 계산기는 그 **1분짜리 첫 점검(Step 1)**용 무료 도구이고, 대시보드는 **연중 관리(Step 2)**용 엑셀입니다.

*제작자가 직접 만든 디지털 상품 링크가 포함되어 있습니다. (Disclosure: links to digital products made by the author.)*

---

## 🤖 AI-Agent Ready — 손으로도, 개인 AI 에이전트와도 (대시보드 v2.0)

**2027 세금·지출 대시보드 엑셀**(v2.0: **6시트 · 7개국 · 9개 통화**, 수식 1,334개)은 드롭다운과 자동 계산으로 수동 입력이 그대로 되고, 같은 워크북을 **Claude·ChatGPT·뮤즈(Muse)·피클(Pickle) 같은 개인 AI 에이전트나 로컬 에이전트(Hermes + Ollama / LM Studio)**에 그대로 맡길 수도 있습니다(각 서비스와 공식 제휴·보증 관계는 아닌 호환 안내). 가이드를 주거나, 위 Fastest Start의 공개 스킬 링크를 그대로 건네면 됩니다.

대시보드 v2는 한글판(`v2_KR`)과 영문판(`v2_FINAL_EN`) 두 가지로 제공되며, 두 판 모두에 **AI-Agent Ready 팩**이 함께 들어갑니다 — 사람용 2페이지 가이드 + AI 에이전트용 머신리더블 명세서:

| 파일 (한글판 기준) | 대상 | 내용 |
| --- | --- | --- |
| `사용가이드_2p_요약_KR.pdf` | **사람** | 2페이지 빠른 시작: 1년 세금 관리 3단계, 민감정보 마스킹 체크리스트, 클라우드 vs 로컬 AI, AI 결과 검수 5가지, 면책 고지 (영문판: `Human_Quickstart_2p.pdf`) |
| `AI_AGENT_GUIDE_KR.md` | **AI 에이전트** | 전체 명세: 시트·열·셀 범위, 드롭다운 값, 수식 보호 규칙, 입력 절차, 검증 체크리스트 (공개본: [`skills/tax-dashboard-kr/AI_AGENT_GUIDE_KR.md`](./skills/tax-dashboard-kr/AI_AGENT_GUIDE_KR.md)) |
| `AI_AGENT_GUIDE_KR.pdf` | 사람(선택) | 같은 가이드의 열람용 PDF — 에이전트에게 뭘 시켰는지 궁금하면 이 파일 (영문판: `AI_AGENT_GUIDE.pdf`) |
| `workbook_schema_kr.json` | **AI 에이전트** | 배포용 v2 워크북에서 추출한 머신리더블 스키마(시트·열·범위·국가·통화) (공개본: [`skills/tax-dashboard-kr/workbook_schema_kr.json`](./skills/tax-dashboard-kr/workbook_schema_kr.json)) |
| `tax-dashboard-bookkeeping-kr-v2.skill` | **AI 에이전트**(선택) | 바로 설치하는 스킬 패키지: `SKILL.md`, 가이드, v2 워크북, `scripts/fill_dashboard.py` (영문판: `tax-dashboard-bookkeeping-v2.skill`) |
| `skills/tax-dashboard-kr/` (공개 GitHub) | **AI 에이전트** | 대화형 인터뷰 스킬: `SKILL.md`(6단계 대화형), 가이드, 스키마, `scripts/fill_dashboard.py` — `.xlsx`는 없음(구매한 워크북 사용) |

**사람은 2페이지 PDF, 에이전트에게는 `AI_AGENT_GUIDE_KR.md`(또는 공개 `SKILL.md`)를 주세요.** 에이전트가 가이드(또는 스킬 링크) + 워크북 사본 + 수입·지출 자료(가린 은행·플랫폼 CSV, PDF 인보이스, 영수증)를 받으면 **복사본의 노란 입력 셀만** 채우고, 수식(1,334개 잠금)과 원본은 건드리지 않으며, 애매한 건 `NEEDS_REVIEW`로 표시해 변경 요약·검토 목록을 돌려줍니다.

**7개국 · 9개 통화 지원.** `대시보드!C3`에서 국가(미국·대한민국·영국·캐나다·호주·뉴질랜드·싱가포르)를 고르면 세율·장부 통화·과세연도 시작월·납부 기한이 자동으로 바뀌고, 수입은 `USD`·`EUR`·`GBP`·`CAD`·`KRW`·`AUD`·`NZD`·`SGD`·`JPY` 9개 통화로 입력해 직접 환율을 넣을 수 있습니다. 한글판 워크북 `2027_1인사업자_수익지출세금_대시보드_v2_KR.xlsx`는 기본 국가가 `South Korea (대한민국)`이고 시트 6개(대시보드·수입입력·지출경비·월별손익_세금·국가별세율·사용가이드)가 모두 한글입니다.

- **민감정보 마스킹 먼저.** 주민등록번호/SSN, 계좌번호, 카드번호 전체(`Card 4417` 형식만), 집 주소, 비밀번호·2단계 인증 코드, 비밀 유지 고객명은 가리고 주세요. 클라우드 AI에 올린 자료는 내 컴퓨터를 떠나 제공자 서버에서 처리·보관될 수 있습니다.
- **클라우드 AI vs 로컬 에이전트.** ChatGPT·Claude·Gemini 등 클라우드 AI는 가장 쉽지만 마스킹한 파일만 올리세요. 아무것도 올리기 싫다면 **로컬 에이전트(Hermes + Ollama / LM Studio 로컬 모델)**를 쓰세요(도구 호출이 되는 14B~32B급 모델 이상 권장). AI 없이 직접 입력해도 됩니다.
- **스킬을 주는 두 가지 방법.** 공개 링크: **Fastest Start**의 한 줄 프롬프트를 붙여넣으면 에이전트가 이 저장소의 `skills/tax-dashboard-kr/SKILL.md`를 읽어 대화형으로 진행합니다. 설치형: 다운로드에 든 **`tax-dashboard-bookkeeping-kr-v2.skill`**을 설치하면 됩니다. 직접 만들려면 가이드를 읽힌 에이전트에게 *“AI_AGENT_GUIDE_KR.md를 내 세금 장부 정리용 스킬로 만들어 줘.”* (English: *“Turn AI_AGENT_GUIDE.md into a reusable skill for my tax bookkeeping.”*)라고 하면 됩니다.
- **이 계산기 저장소를 에이전트 안에서 실행.** `git clone https://github.com/hahwang0309/yearend-tax-check.git` — 외부 스크립트·폰트·서버 호출이 전혀 없는 단일 `index.html`이라 에이전트가 자기 환경에서 열어 간이 점검을 돌리고 결과(결과 복사 / CSV 저장)를 대시보드에 가져올 수 있습니다.
- **AI 결과 검수 5가지:** 거래·날짜가 한 번씩, 내 세금 연도 안에 있는지 · 합계가 플랫폼 정산서와 맞는지 · 드롭다운 값과 공제 여부·공제율이 맞는지 · 수식이 그대로(1,334개)이고 `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`이 없는지 · 검토 플래그를 내가 모두 확인했는지.
- **책임 고지.** 워크북과 AI 결과는 **계획·정리용 도구이며 세무·법률 자문이 아닙니다**. AI 결과는 틀릴 수 있고, 신고하는 모든 숫자의 정확성과 개인정보 제공 여부·위험은 **사용자 본인 책임**입니다. 클라우드 AI에 자료를 제공하기로 했다면 그 위험도 본인이 감수하는 것이고, 싫으면 로컬 에이전트를 쓰거나 AI를 쓰지 마세요. 신고 전에는 세무 전문가와 최종 확인하세요.

---

## 🧰 오픈코어 AI 에이전트 스킬 더 보기 — 2027 트래커 3종 (가계부·구독 · 습관·운동·식단 · 여행)

같은 **엑셀 1개 + 깃헙 링크 1개 + 프롬프트 1줄** 방식을 2027 트래커 3종에도 그대로 씁니다. 모두 같은 **오픈코어** 구조입니다 — 유료 `.xlsx` 워크북은 마켓 구매(Gumroad · Payhip · Ko-fi) 시 제공되고, 에이전트용 파일(`SKILL.md`, 가이드·스키마, `scripts/fill_*.py`)은 이 저장소에 공개되어 있습니다. **Claude·ChatGPT·뮤즈(Muse)·피클(Pickle)** 같은 개인 AI 에이전트나 **로컬 Hermes + Ollama / LM Studio**에 맡길 수 있고, 워크북은 손으로 써도 됩니다(각 서비스와 공식 제휴·보증 관계 없는 호환 안내).

| 상품 (2027) | 워크북 (유료) | 공개 스킬 | 에이전트가 하는 일 |
| --- | --- | --- | --- |
| **가계부·구독 트래커** · EN/KR | `2027_Personal_Budget_Subscription_Tracker_EN.xlsx` / `2027_가계부_구독고정지출_트래커_KR.xlsx` | [`skills/budget-subscription-tracker/`](./skills/budget-subscription-tracker/) (한 폴더에서 두 판 지원) | 짧은 설정 질문 → 카드 명세서·영수증·구독 결제 분류 → 사본 채우기 → 핵심 지표 6개(연간 구독 누수 포함) |
| **습관·운동·식단 트래커** · EN | `2027_Habit_Fitness_Meal_Tracker_EN.xlsx` | [`skills/habit-fitness-tracker-en/`](./skills/habit-fitness-tracker-en/) | 말로/글로 한 하루 체크인 → 습관 Y 표시·운동·식단·체중 기록 → 주간 수치 + 코칭 요약 |
| **습관·운동·식단 트래커** · KR | `2027_습관_운동_식단_체중_트래커_KR.xlsx` | [`skills/habit-fitness-tracker-kr/`](./skills/habit-fitness-tracker-kr/) | 한글판 동일 |
| **여행 일정·예산·준비물 올인원 플래너** · EN | `2027_All_in_One_Travel_Trip_Planner_EN.xlsx` | [`skills/travel-trip-planner-en/`](./skills/travel-trip-planner-en/) | 항공·숙소·렌터카 예약 확인서 → 예약 정보·일정표·예산정산·준비물 체크리스트 → 대시보드 숫자 |
| **여행 일정·예산·준비물 올인원 플래너** · KR | `2027_여행일정_예산_준비물_올인원_플래너_KR.xlsx` | [`skills/travel-trip-planner-kr/`](./skills/travel-trip-planner-kr/) | 한글판 동일 |

**한 줄 프롬프트** — 구매한 워크북을 첨부한 뒤 붙여넣기:

1. **가계부·구독 트래커** — 영문판:

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/budget-subscription-tracker (SKILL.md) and use it with my attached workbook: ask your short setup questions in one batch, then classify my card statements, receipts and subscription charges into a copy of my budget tracker. Only fill the yellow input cells, keep all formulas locked, recalculate, verify 0 errors, and give me the six KPI numbers (income, spend, net savings, savings rate, subscriptions/mo, annual subscription leak).
```

   한글판:

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/budget-subscription-tracker 의 SKILL.md를 읽고 첨부한 가계부·구독 트래커에 적용해줘. 설정 질문은 한 번에 한 묶음만 짧게 묻고, 카드 명세서·영수증·구독 결제 내역을 사본에 분류해 넣어줘. 노란 입력 칸만 채우고 수식은 그대로 둔 채 재계산해서 오류 0건을 확인하고, 핵심 지표 6개(월 소득, 월 지출, 순저축, 저축률, 월 구독료, 연간 구독 누수)를 알려줘.
```

2. **습관·운동·식단 트래커** — 영문판:

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/habit-fitness-tracker-en (SKILL.md) and use it with my attached workbook. I will give you my daily check-in (habits, workout, meals, water, sleep, weight) — write it into a copy of my tracker, yellow input cells only, recalculate, verify 0 errors, and give me this week's numbers and a short coaching summary.
```

   한글판:

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/habit-fitness-tracker-kr 의 SKILL.md를 읽고 첨부한 습관·운동·식단 트래커에 적용해줘. 내가 말하는 하루 체크인(습관·운동·식단·물·수면·체중)을 사본에 기록하고, 노란 입력 칸만 채운 뒤 재계산해서 오류 0건을 확인하고 이번 주 수치와 짧은 주간 코칭 요약을 알려줘.
```

3. **여행 일정·예산·준비물 올인원 플래너** — 영문판:

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/travel-trip-planner-en (SKILL.md) and use it with my attached trip planner workbook. Here are my flight, hotel and rental-car confirmation emails: fill a new copy (Trip_Overview, Itinerary, Budget_Split, Packing_Checklist) — yellow input cells only — recalculate, verify 0 errors, and report the Dashboard numbers.
```

   한글판:

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/travel-trip-planner-kr 의 SKILL.md를 읽고 첨부한 여행 플래너 워크북에 적용해줘. 항공·숙소·렌터카 예약 확인서를 읽어 새 사본(여행개요·일정표·예산정산·준비물체크)의 노란 입력 칸만 채우고, 재계산 후 오류 0건을 확인해서 대시보드 숫자를 보고해줘.
```

- **오픈코어 — 워크북은 저장소에 없음:** `skills/` 폴더에는 `.xlsx`가 없습니다. 구매한 워크북을 `--workbook`으로 넘겨 쓰게 합니다(각 `SKILL.md` 4단계).
- **안전 원칙:** 에이전트는 사본에만, 노란 입력 칸만 쓰고, 잠긴 수식은 그대로 두며, 재계산(LibreOffice가 있으면 자동) 후 수식 오류 0건을 확인하고 보고합니다.
- **마스킹 먼저:** 카드·계좌·여권번호는 워크북에 넣지 말고, 클라우드 AI에 올리기 전에 가리세요. 업로드가 싫으면 로컬 Hermes + Ollama / LM Studio를 쓰세요.

---

## ✨ 이 웹 계산기가 해주는 것 (Step 1)

- **놓치기 쉬운 세액공제 6항목** — 의료비·안경/콘택트렌즈, 월세, 연금저축·IRP, 교복·체육복, 취학 전 학원비·현금 진료비, 기부금
- **예상 세액공제·환급액** — 총급여로 한계세율 자동 추정(6~45%, 직접 선택 가능), 항목별 breakdown
- **연금저축·IRP 남은 납입 한도 게이지** — 12월 31일 마감 전 추가로 넣을 수 있는 금액과 절세액
- **직접 챙길 영수증 체크리스트** — 홈택스 간소화에 자동 조회되지 않는 서류를 체크박스로 정리
- **결과 텍스트 복사 · CSV 저장** — CSV는 UTF-8 BOM 포함이라 엑셀에서 바로 열림 (엑셀 대시보드로 가져가기 좋음)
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

| 자료 | 내용 | 링크 |
| --- | --- | --- |
| 📝 연말정산 체크 가이드 (티스토리) | 공제 5~6가지·준비물·일정 정리 | https://notion55111.tistory.com/14 |
| 🆓 무료 N잡 세금 계산기 · 체크리스트 (`$0+`) | 1시트 엑셀 + 1페이지 PDF 체크리스트 | [Gumroad](https://ghkdgk.gumroad.com/l/freelancer-tax-calculator) · [Payhip](https://payhip.com/b/34TwR) |
| 💼 **2027 세금·지출 대시보드 엑셀** — v2 · **6시트 · 7개국 · 9개 통화** + AI-Agent Ready 팩(2페이지 Quickstart + `AI_AGENT_GUIDE_KR.md/.pdf` + `workbook_schema_kr.json` + `tax-dashboard-bookkeeping-kr-v2.skill` + 사용가이드 시트) — **Launch Price $10** (정가 $19) | 수입·지출·손익·세금 자동 집계, 1년 치 관리 | [Gumroad](https://ghkdgk.gumroad.com/l/solopreneur-tax-dashboard) · [Payhip](https://payhip.com/b/YlCsZ) · [Ko-fi](https://ko-fi.com/s/cd97964ace) |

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
- `README.md` — English documentation (영문 기본)
- `README.ko.md` — 한국어 문서 (이 문서)
- `skills/tax-dashboard-kr/` — 공개 한국어 대화형 스킬: `SKILL.md`(6단계 대화형 인터뷰 모드), `AI_AGENT_GUIDE_KR.md`, `workbook_schema_kr.json`, `scripts/fill_dashboard.py`
- `skills/tax-dashboard-en/` — 공개 영문 대화형 스킬: `SKILL.md`(Interactive Interview Mode), `AI_AGENT_GUIDE.md`, `workbook_schema.json`, `scripts/fill_dashboard.py`
- `skills/budget-subscription-tracker/` — 2027 가계부·구독 트래커(영문판·한글판) 공개 오픈코어 스킬: `SKILL.md`, `workbook_schema.json`, `scripts/fill_budget.py`
- `skills/habit-fitness-tracker-en/`, `skills/habit-fitness-tracker-kr/` — 2027 습관·운동·식단 트래커 공개 오픈코어 스킬: `SKILL.md`, `references/AI_AGENT_GUIDE_*.md`, `references/workbook_schema_*.json`, `scripts/fill_tracker.py`
- `skills/travel-trip-planner-en/`, `skills/travel-trip-planner-kr/` — 2027 여행 일정·예산·준비물 올인원 플래너 공개 오픈코어 스킬: `SKILL.md`, `references/AI_AGENT_GUIDE_*.md`, `scripts/fill_trip.py`
- 유료 `.xlsx` 워크북(`2027_1인사업자_수익지출세금_대시보드_v2_KR.xlsx` / `..._v2.xlsx`)은 **이 저장소에 없습니다** — 마켓 구매 시 제공됩니다.
- 위 2027 트래커 3종(가계부·구독, 습관·운동·식단, 여행 플래너)의 유료 `.xlsx` 워크북도 **이 저장소에 없습니다** — 마켓 구매 시 제공됩니다.
