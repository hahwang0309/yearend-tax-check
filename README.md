**🌐 Language:** **English** | [한국어](./README.ko.md)

# 🧮 2026 Korean Year-End Tax Check — Free Browser Calculator

**▶ Try it live: https://hahwang0309.github.io/yearend-tax-check/**

Enter your gross salary and just six spending categories, and this single-file HTML calculator immediately estimates your **commonly missed tax credits and expected refund for the 2026 tax year (Korean *Yeonmal-jeongsan* / year-end tax settlement)**, gives you a **checklist of receipts that Hometax's simplified statement does not capture automatically**, and shows your **remaining pension savings / IRP contribution limits** — all computed right in your browser.

> ⚠️ **Rough estimate for reference only** · Your inputs are **never sent or stored outside your browser** (no sign-up, no login, no cookies, no analytics)

[![Live](https://img.shields.io/badge/live-yearend--tax--check-223468)](https://hahwang0309.github.io/yearend-tax-check/)

---

## ⚡ Fastest Start — 1 Excel + 1 GitHub Link + 1 Prompt

**You only need three things: your Excel workbook, one GitHub link, and one line of prompt.**

1. **Attach your workbook** — the `2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx` you bought (Gumroad · Payhip · Ko-fi) — to your AI agent chat (Claude, ChatGPT, Muse, Pickle, or a local Hermes + Ollama / LM Studio setup — independent tools, not affiliated or endorsed).
2. **Paste this one line** (English workbook · public skill: https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-en):

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-en (SKILL.md) and use it with my attached Excel workbook: ask me the setup questions one short batch at a time, then fill in my income and expenses. Work only on a copy, never overwrite my original, keep all 1,334 formulas intact, recalculate, verify 0 errors, and give me the KPI summary, quarterly tax due dates and review checklist.
```

   **Korean workbook edition** — `2027_1인사업자_수익지출세금_대시보드_v2_KR.xlsx` · https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-kr:

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/tax-dashboard-kr 의 SKILL.md를 읽고 첨부한 엑셀 워크북에 적용해줘. 설정 질문은 한 번에 한 묶음씩 짧게 물어보고, 수입 자료와 지출 증빙을 받아서 사본의 노란 칸만 채워줘. 원본은 건드리지 말고 수식 1,334개는 그대로 보존하고, 재계산 후 오류 0건을 확인해서 KPI 요약·분기 납부 기한·검토 체크리스트를 알려줘.
```

3. **Answer the short questions** — the agent confirms the workbook and makes a working copy (`..._2027_mycopy.xlsx`, original untouched), asks country · tax year · book currency · sample rows, checks privacy masking, asks for income statements and then expense receipts one batch at a time, asks only about ambiguous items, fills **only the yellow cells**, keeps all **1,334 locked formulas**, recalculates (LibreOffice if available — otherwise it tells you clearly), verifies **0 errors**, and returns a **KPI summary + quarterly tax due dates + open review checklist**.

- **No AI?** The workbook works fully by hand — yellow cells and dropdowns are all you need.
- **Cloud or local?** A cloud AI receives whatever you upload — mask sensitive data first. Prefer zero upload? Use a local agent (Hermes + a local model via Ollama / LM Studio).
- **Open-core:** the paid `.xlsx` workbook ships with your marketplace purchase; the skill files (`SKILL.md`, `AI_AGENT_GUIDE.md`, `workbook_schema.json`, `scripts/fill_dashboard.py`) are published openly in this repo — [`skills/tax-dashboard-en/`](./skills/tax-dashboard-en/) and [`skills/tax-dashboard-kr/`](./skills/tax-dashboard-kr/).

---

## 🧭 This repository is the **companion workflow** to the **"2027 Tax & Expense Dashboard" Excel workbook**

**Run a quick check with this free web calculator first → then manage your whole year in the Excel dashboard.**

| Step | What it does | Where |
| --- | --- | --- |
| **Step 1 · This web calculator (free)** | A **1-minute quick check** of **6 commonly missed tax credits** and **receipts missing from the Hometax simplified statement**, with **CSV export** of the results | ▶ https://hahwang0309.github.io/yearend-tax-check/ |
| **Step 2 · 2027 Tax & Expense Dashboard Excel** (**Launch Price $10**, regular price $19) | Track the items you found here plus a full year of income, expenses and receipts with **auto-calculating formulas (6 sheets · 7 countries · 9 currencies)** + **AI-Agent Ready pack** (2-page Quickstart + `AI_AGENT_GUIDE.md/.pdf` + installable `.skill`) | [Gumroad](https://ghkdgk.gumroad.com/l/solopreneur-tax-dashboard) · [Payhip](https://payhip.com/b/YlCsZ) · [Ko-fi](https://ko-fi.com/s/cd97964ace) |
| 🎁 Free starter | **Free side-hustle (N-job) tax calculator & checklist (`$0+`)** — 1-sheet Excel + 1-page PDF | [Gumroad](https://ghkdgk.gumroad.com/l/freelancer-tax-calculator) · [Payhip](https://payhip.com/b/34TwR) |
| 📦 3-in-1 bundle | **2027 Solo Complete Bundle ($17)** — the dashboard and companion tools together | [Gumroad](https://ghkdgk.gumroad.com/l/2027-solo-complete-bundle) |

> **Why use them together?** When the web calculator points out "oh, I'd be leaving this deduction on the table," jot that item into the Excel dashboard — it accumulates all year and becomes your year-end settlement checklist. This web calculator is the **1-minute first check (Step 1)** and the dashboard is the **year-round tracking tool (Step 2)**.

*This page includes links to digital products made by the author. (Disclosure: links to digital products made by the author.)*

---

## 🤖 AI-Agent Ready — use it by hand or with your personal AI agent (dashboard v2.0)

The **2027 Tax & Expense Dashboard** (v2.0: **6 sheets · 7 countries · 9 currencies · 1,334 formulas**) works fully manually — dropdowns and automatic calculations — and the same workbook is compatible with personal AI agents such as Claude, ChatGPT, Muse (뮤즈), Pickle (피클), or a local agent like Hermes + Ollama / LM Studio (independent tools; no affiliation or endorsement implied). Hand the agent the guide, or point it at the public skill link in the Fastest Start section above.

It ships with an **AI-Agent Ready pack** — a 2-page human guide plus a full machine-readable spec for your AI agent:

| File | For | What it is |
| --- | --- | --- |
| `Human_Quickstart_2p.pdf` | **You** | 2-page quick start: 3-step tax year setup, masking checklist, cloud vs local AI, 5 review checks, disclaimer |
| `AI_AGENT_GUIDE.md` | **Your AI agent** | Complete spec: exact sheet/column/cell ranges, dropdown values, formula-protection rules, ingestion workflow, verification checklist (also public: [`skills/tax-dashboard-en/AI_AGENT_GUIDE.md`](./skills/tax-dashboard-en/AI_AGENT_GUIDE.md)) |
| `AI_AGENT_GUIDE.pdf` | You (optional) | Printable reading copy of the same guide — curious what your agent was told? Read this |
| `workbook_schema.json` | **Your AI agent** | Machine-readable schema of the shipped v2 workbook (sheets, columns, ranges, countries, currencies) (also public: [`skills/tax-dashboard-en/workbook_schema.json`](./skills/tax-dashboard-en/workbook_schema.json)) |
| `tax-dashboard-bookkeeping-v2.skill` | **Your AI agent** (optional) | Ready-to-install package: `SKILL.md`, guide, v2 workbook and `scripts/fill_dashboard.py` |
| `skills/tax-dashboard-en/` (public GitHub) | **Your AI agent** | Conversation-first skill: `SKILL.md` (6-step interactive interview), guide, schema, `scripts/fill_dashboard.py` — no `.xlsx` inside; use your purchased workbook |

**People read the 2-page PDF; the agent gets `AI_AGENT_GUIDE.md` (or the public `SKILL.md`).** Give the agent the guide or skill link, a copy of the workbook and your income/expense records (masked bank or platform CSV, PDF invoices, receipts). It writes **only the yellow input cells** on a copy, never overwrites formulas (all 1,334 stay locked) or the original, flags anything uncertain as `NEEDS_REVIEW`, and returns a change summary and review list.

**Built for 7 countries and 9 currencies.** Pick your country in `Dashboard!C3` (United States, South Korea, United Kingdom, Canada, Australia, New Zealand, Singapore) and the workbook sets the tax rules, book currency, tax-year start month and payment dates; income can be entered in any of 9 currencies (`USD`, `EUR`, `GBP`, `CAD`, `KRW`, `AUD`, `NZD`, `SGD`, `JPY`) at your own FX rate.

- **Mask sensitive data first.** Remove or mask national ID / SSN, bank account and routing numbers, full card numbers (write `Card 4417` style), home address, passwords and 2FA codes, and client names under NDA. Anything you upload to a cloud AI leaves your computer and may be processed by that provider.
- **Cloud AI vs local agent.** Cloud assistants (ChatGPT, Claude, Gemini, …) are easiest — use masked files only. If you would rather upload nothing, run a **local agent: Hermes + a local model via Ollama or LM Studio** (14B–32B class with tool use is a practical minimum). Or skip AI — the workbook works fully by hand.
- **Two ways to give the agent the skill.** Public link: paste the one-line prompt from **Fastest Start** (the agent reads `skills/tax-dashboard-en/SKILL.md` or `skills/tax-dashboard-kr/SKILL.md` from this repo). Installable package: use the bundled `tax-dashboard-bookkeeping-v2.skill` (or `-kr-v2.skill`) for Claude Code, Codex, Hermes and similar harnesses. Prefer your own agent? Once it has read the guide, ask: *“Turn AI_AGENT_GUIDE.md into a reusable skill for my tax bookkeeping.”* (한글: *“AI_AGENT_GUIDE.md를 내 세금 장부 정리용 스킬로 만들어 줘.”*)
- **Run this calculator repo inside your agent.** `git clone https://github.com/hahwang0309/yearend-tax-check.git` — this repo is a **single `index.html` with zero external scripts, fonts or images and no server calls**. Clone it (or download `index.html`) into the agent's local folder and the agent can open it in its own environment, run the quick check, and copy the results into the dashboard.
- **Review the AI's work (5 checks):** rows and dates appear once and inside your tax year · totals match platform statements · only dropdown categories and correct Yes/No, Deductible % · formulas intact (1,334) and no `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?` · every review flag answered by you.
- **Your responsibility.** The workbook and AI output are **planning tools, not tax or legal advice**. AI can be wrong or incomplete; you are responsible for the accuracy of every number you report or file. If you choose to share data with a cloud AI service you accept the privacy risk — otherwise use a local agent or don't use AI. Confirm final figures with a qualified tax professional before filing.
- **Also available in Korean (`v2_KR`).** A fully Korean edition ships the Korean workbook (`2027_1인사업자_수익지출세금_대시보드_v2_KR.xlsx`, default country South Korea), `사용가이드_2p_요약_KR.pdf`, `AI_AGENT_GUIDE_KR.md/.pdf`, `workbook_schema_kr.json` and `tax-dashboard-bookkeeping-kr-v2.skill` — same 6 sheets · 7 countries · 9 currencies; its public skill is [`skills/tax-dashboard-kr/`](./skills/tax-dashboard-kr/).

---

## 🧰 More open-core AI agent skills — 2027 Tracker Series (Budget · Habits & Fitness · Travel)

The same **1 workbook + 1 GitHub link + 1 prompt** works for three more 2027 trackers. They follow the same **open-core** model: the paid `.xlsx` workbook ships with your marketplace purchase (Gumroad · Payhip · Ko-fi), and the agent-side files (`SKILL.md`, guide/schema, `scripts/fill_*.py`) are published openly here. Compatible with personal AI agents such as **Claude, ChatGPT, Muse (뮤즈), Pickle (피클)**, or a local **Hermes + Ollama / LM Studio** setup (independent tools; no affiliation or endorsement implied) — and the workbooks still work fully by hand.

| Product (2027) | Workbook (paid) | Public skill | What the agent does |
| --- | --- | --- | --- |
| **Personal Budget & Subscription Tracker** · EN/KR | `2027_Personal_Budget_Subscription_Tracker_EN.xlsx` / `2027_가계부_구독고정지출_트래커_KR.xlsx` | [`skills/budget-subscription-tracker/`](./skills/budget-subscription-tracker/) (one bilingual skill) | Short setup interview → classifies card statements, receipts & subscription charges → fills the copy → six KPI numbers incl. annual subscription leak |
| **Habit, Fitness & Meal Tracker** · EN | `2027_Habit_Fitness_Meal_Tracker_EN.xlsx` | [`skills/habit-fitness-tracker-en/`](./skills/habit-fitness-tracker-en/) | Daily spoken/typed check-in → habit Y marks, workout & meal/body rows → weekly numbers + coaching summary |
| **Habit, Fitness & Meal Tracker** · KR | `2027_습관_운동_식단_체중_트래커_KR.xlsx` | [`skills/habit-fitness-tracker-kr/`](./skills/habit-fitness-tracker-kr/) | Same, Korean edition |
| **All-in-One Travel Trip Planner** · EN | `2027_All_in_One_Travel_Trip_Planner_EN.xlsx` | [`skills/travel-trip-planner-en/`](./skills/travel-trip-planner-en/) | Reads flight / hotel / rental-car confirmations → bookings, day-by-day itinerary, budget split, packing list → Dashboard numbers |
| **All-in-One Travel Trip Planner** · KR | `2027_여행일정_예산_준비물_올인원_플래너_KR.xlsx` | [`skills/travel-trip-planner-kr/`](./skills/travel-trip-planner-kr/) | Same, Korean edition |

**One-line prompts** — attach your purchased workbook, then paste:

1. **Budget & Subscription Tracker** — English workbook:

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/budget-subscription-tracker (SKILL.md) and use it with my attached workbook: ask your short setup questions in one batch, then classify my card statements, receipts and subscription charges into a copy of my budget tracker. Only fill the yellow input cells, keep all formulas locked, recalculate, verify 0 errors, and give me the six KPI numbers (income, spend, net savings, savings rate, subscriptions/mo, annual subscription leak).
```

   Korean workbook:

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/budget-subscription-tracker 의 SKILL.md를 읽고 첨부한 가계부·구독 트래커에 적용해줘. 설정 질문은 한 번에 한 묶음만 짧게 묻고, 카드 명세서·영수증·구독 결제 내역을 사본에 분류해 넣어줘. 노란 입력 칸만 채우고 수식은 그대로 둔 채 재계산해서 오류 0건을 확인하고, 핵심 지표 6개(월 소득, 월 지출, 순저축, 저축률, 월 구독료, 연간 구독 누수)를 알려줘.
```

2. **Habit, Fitness & Meal Tracker** — English workbook:

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/habit-fitness-tracker-en (SKILL.md) and use it with my attached workbook. I will give you my daily check-in (habits, workout, meals, water, sleep, weight) — write it into a copy of my tracker, yellow input cells only, recalculate, verify 0 errors, and give me this week's numbers and a short coaching summary.
```

   Korean workbook:

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/habit-fitness-tracker-kr 의 SKILL.md를 읽고 첨부한 습관·운동·식단 트래커에 적용해줘. 내가 말하는 하루 체크인(습관·운동·식단·물·수면·체중)을 사본에 기록하고, 노란 입력 칸만 채운 뒤 재계산해서 오류 0건을 확인하고 이번 주 수치와 짧은 주간 코칭 요약을 알려줘.
```

3. **All-in-One Travel Trip Planner** — English workbook:

```text
Read the skill at https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/travel-trip-planner-en (SKILL.md) and use it with my attached trip planner workbook. Here are my flight, hotel and rental-car confirmation emails: fill a new copy (Trip_Overview, Itinerary, Budget_Split, Packing_Checklist) — yellow input cells only — recalculate, verify 0 errors, and report the Dashboard numbers.
```

   Korean workbook:

```text
https://github.com/hahwang0309/yearend-tax-check/tree/main/skills/travel-trip-planner-kr 의 SKILL.md를 읽고 첨부한 여행 플래너 워크북에 적용해줘. 항공·숙소·렌터카 예약 확인서를 읽어 새 사본(여행개요·일정표·예산정산·준비물체크)의 노란 입력 칸만 채우고, 재계산 후 오류 0건을 확인해서 대시보드 숫자를 보고해줘.
```

- **Open-core — no workbook inside:** these `skills/` folders contain no `.xlsx`. The agent uses the workbook you bought via `--workbook` (step 4 of each `SKILL.md`).
- **Safe by design:** the agent works only on a copy, writes only the yellow input cells, leaves every locked formula intact, recalculates (LibreOffice if available) and checks 0 formula errors before reporting.
- **Mask first:** card, account and passport numbers are not needed in the workbook — mask them before uploading to a cloud AI, or use a local Hermes + Ollama / LM Studio agent.

---

## ✨ What this web calculator does (Step 1)

- **6 commonly missed tax credits** — medical expenses & eyeglasses/contact lenses, monthly rent, pension savings · IRP, school uniforms & gym clothes, pre-school academy fees & cash medical bills, donations
- **Estimated tax credit & refund** — marginal tax rate estimated automatically from gross salary (6–45%, or pick it yourself), with a per-item breakdown
- **Remaining pension savings · IRP limit gauge** — how much more you can contribute, and the tax you save, before the December 31 deadline
- **Do-it-yourself receipt checklist** — checkboxes for documents that Hometax's simplified statement does not fetch automatically
- **Copy results · Save as CSV** — the CSV includes a UTF-8 BOM so it opens straight in Excel (handy for importing into the Excel dashboard)
- Zero external CDN, fonts, scripts or images — works offline, on mobile and desktop

| Item | Simplified rule (tax year 2026) |
| --- | --- |
| Medical expenses · eyeglasses/contact lenses | (Hospital, pharmacy & cash medical bills) − 3% of gross salary → **15%** · eyeglasses/contact lenses capped at **KRW 500,000 per person** |
| Monthly rent tax credit | Owner-occupant household head with gross salary ≤ KRW 80M · **KRW 10M/year cap** · **17%** if ≤ KRW 55M, otherwise **15%** |
| Pension savings · IRP | Pension savings KRW 6M + IRP KRW 3M = **combined KRW 9M cap** · **16.5%** if ≤ KRW 55M, otherwise **13.2%** |
| School uniforms · gym clothes | **KRW 500,000 cap per student** × 15% |
| Pre-school academy fees · cash medical bills | **KRW 3M cap per child** × 15% · cash medical bills also count toward total medical expenses |
| Donations | **30% of gross salary cap** · 15% up to KRW 10M, 30% on the excess |

## 📌 How to use

1. Open https://hahwang0309.github.io/yearend-tax-check/.
2. Enter your **gross salary (in KRW 10,000 units)**; the marginal tax rate is estimated automatically (you can also choose it yourself).
3. Enter the amounts for the categories that apply — the result cards update in real time.
4. Use **Copy results** or **Save as CSV** on the result card to keep your summary.

## 🔗 Related resources · purchase links

| Resource | What's inside | Link |
| --- | --- | --- |
| 📝 Year-end tax check guide (Tistory blog, **Korean**) | 5–6 deductions, what to prepare, key dates | https://notion55111.tistory.com/14 |
| 🆓 Free side-hustle tax calculator & checklist (`$0+`) | 1-sheet Excel + 1-page PDF checklist | [Gumroad](https://ghkdgk.gumroad.com/l/freelancer-tax-calculator) · [Payhip](https://payhip.com/b/34TwR) |
| 💼 **2027 Tax & Expense Dashboard Excel** — v2 · **6 sheets · 7 countries · 9 currencies** + AI-Agent Ready pack (2-page Quickstart + `AI_AGENT_GUIDE.md/.pdf` + `workbook_schema.json` + `tax-dashboard-bookkeeping-v2.skill` + in-workbook User Guide) — **Launch Price $10** (regular $19) | Income, expenses, P&L and tax tallied automatically, for year-round tracking | [Gumroad](https://ghkdgk.gumroad.com/l/solopreneur-tax-dashboard) · [Payhip](https://payhip.com/b/YlCsZ) · [Ko-fi](https://ko-fi.com/s/cd97964ace) |
| 📦 3-in-1 bundle — **2027 Solo Complete Bundle ($17)** | Dashboard + companion products in one bundle | [Gumroad](https://ghkdgk.gumroad.com/l/2027-solo-complete-bundle) |

## ⚠️ Disclaimer

This calculator provides **rough estimates for reference only** and does not guarantee your actual determined tax or refund. Check the final figure against your Hometax simplified statement (국세청 홈택스 연말정산 간소화) and your employer's year-end settlement result.

- Dependents, National Pension, other income deductions, the standard tax credit comparison, local income tax, child tax credits and credit-card income deductions are simplified.
- Tax rules and limits can change — check the rules in effect at the time you use it.

## 🔒 Privacy

- **Your inputs are never sent to a server or stored anywhere.** (No sign-up or login; no cookies, localStorage or analytics.)
- All calculations happen entirely inside your browser.
- No external scripts, fonts or images are loaded, so it also works offline.

## 📁 Files

- `index.html` — the calculator itself (single HTML file, zero external resources)
- `README.md` — this English document (English default)
- `README.ko.md` — Korean documentation
- `skills/tax-dashboard-en/` — public English interactive skill: `SKILL.md` (6-step Interactive Interview Mode), `AI_AGENT_GUIDE.md`, `workbook_schema.json`, `scripts/fill_dashboard.py`
- `skills/tax-dashboard-kr/` — public Korean interactive skill: `SKILL.md` (6단계 대화형 인터뷰 모드), `AI_AGENT_GUIDE_KR.md`, `workbook_schema_kr.json`, `scripts/fill_dashboard.py`
- `skills/budget-subscription-tracker/` — public open-core skill for the 2027 Personal Budget & Subscription Tracker (EN/KR editions): `SKILL.md`, `workbook_schema.json`, `scripts/fill_budget.py`
- `skills/habit-fitness-tracker-en/`, `skills/habit-fitness-tracker-kr/` — public open-core skill for the 2027 Habit, Fitness & Meal Tracker: `SKILL.md`, `references/AI_AGENT_GUIDE_*.md`, `references/workbook_schema_*.json`, `scripts/fill_tracker.py`
- `skills/travel-trip-planner-en/`, `skills/travel-trip-planner-kr/` — public open-core skill for the 2027 All-in-One Travel Trip Planner: `SKILL.md`, `references/AI_AGENT_GUIDE_*.md`, `scripts/fill_trip.py`
- The paid `.xlsx` workbook (`2027_Solopreneur_Profit_Expense_Tax_Dashboard_v2.xlsx` / `..._v2_KR.xlsx`) is **not** in this repo — it ships with the marketplace purchase.
- The paid `.xlsx` workbooks for the three 2027 trackers above (budget & subscription, habit · fitness · meal, travel trip planner) are **not** in this repo either — they ship with the marketplace purchase.
