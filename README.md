# Hotel Group Financial Model: FP&A, Asset Management and M&A Due Diligence (Excel + Python)

**In plain words:** a made-up group of three hotels in Greece. I turn its accounting export into a profit-and-loss statement (P&L) for each hotel, measure how each hotel performs, check the numbers for errors, and show how much each hotel earns on the money invested in it. Then I look at the group from a buyer's seat: what it really earns, what it really owes, and what that means for the price. Then I plan next year from real economic data, as a budget and a forecast, and explain the gap between them. A separate Python script re-checks every number in the Excel workbook.

**Keywords:** FP&A · financial analysis · P&L · EBITDA · KPIs (occupancy, ADR, RevPAR) · working capital (DSO, DIO, DPO) · return on capital (ROCE) · depreciation · journal entry · financial due diligence · quality of earnings (adjusted EBITDA) · net debt · enterprise value · budgeting and forecasting · variance analysis · data checks · Excel · Python

- **The hotels and their numbers are made up.** The economic data used in later steps (growth, inflation, interest rates) is real, and each figure names its source.
- **Status: version 0.3. Steps 1–5 of 10 are done.** Each new step adds one small piece to the workbook.

**Planned next, one step at a time:**

| Step | What it adds |
|---|---|
| 6 | A renovation: NPV and IRR |
| 7 | Valuing a hotel: a five-year DCF, with and without a loan |
| 8 | Buying one hotel and selling another |
| 9 | A one-page report with recommendations |
| 10 | Company treasury: a cash plan, a bank reconciliation, and interest-rate and FX hedges |

| Hotel | Where | Rooms | Days open |
|---|---|---|---|
| City | Thessaloniki, open all year | 100 | 365 |
| Resort | Halkidiki, summer season | 300 | 150 |
| Island | Crete, long season | 100 | 200 |

---

## Step 1 · Hotel KPIs (sheet `KPIs`)

A hotel sells **room-nights**: one room for one night.

| KPI | Formula | What it tells you |
|---|---|---|
| Available room-nights | rooms × days open | what the hotel could sell |
| Occupancy | sold room-nights ÷ available room-nights | how full it was |
| ADR (average daily rate) | rooms revenue ÷ sold room-nights | the average price actually paid per night sold |
| RevPAR (revenue per available room) | rooms revenue ÷ available room-nights = occupancy × ADR | how full **and** how well priced, in one number |

**Results, 2025**

| | Occupancy | ADR | RevPAR | Rooms revenue |
|---|---|---|---|---|
| City | 70.0% | €100 | €70 | €2,555,000 |
| Resort | 80.0% | €300 | €240 | €10,800,000 |
| Island | 60.0% | €200 | €120 | €2,400,000 |
| **Group** | **72.5%** | **€214.21** | **€155.22** | **€15,755,000** |

**Group KPIs are added up first, then divided.** Averaging the three hotels' percentages would give 70.0% occupancy and €200 ADR. That is wrong, because it treats the 300-room resort the same as a 100-room hotel. The sheet shows both, so the difference is visible.

**What it says:** the summer resort earns 69% of the group's rooms revenue. RevPAR counts only the nights a hotel is open, so a seasonal resort and a year-round city hotel are not directly comparable on RevPAR alone.

---

## Step 2 · From an accounting export to a hotel P&L (sheets `Data`, `Mapping`, `Contract`, `P&L`, `Checks`)

1. **The export** (`data/ledger_extract.csv`): each account's 2025 total for each hotel. 15 accounts × 3 hotels = 45 lines expected; it has 46.
2. **Clean before adding:** each hotel and account may appear once. Line 40 repeats line 37 (Island electricity, €250,000), so it is flagged and left out of the totals.
3. **Mapping** (`data/account_mapping.csv`): every account belongs to one P&L line, for example 6000 Salaries + 6010 Social security → Staff costs. Each P&L cell is one `SUMIFS`.
4. **The hotel P&L:** total revenue − operating costs = **GOP** (gross operating profit: what the hotel's daily operations earn) − management fee = **EBITDA** − depreciation = **EBIT**.
5. **The management fee check:** the made-up contract (`data/management_agreement.csv`) pays the operator 3% of total revenue + 10% of GOP. Each hotel's invoiced fee is compared with that.

**Results, 2025 (€)**

| | City | Resort | Island | Group |
|---|---|---|---|---|
| Total revenue | 3,200,000 | 15,000,000 | 3,000,000 | 21,200,000 |
| GOP | 1,120,000 | 6,300,000 | 900,000 | 8,320,000 |
| GOP margin | 35.0% | 42.0% | 30.0% | 39.2% |
| Management fee (as invoiced) | 240,000 | 1,080,000 | 180,000 | 1,500,000 |
| EBITDA | 880,000 | 5,220,000 | 720,000 | 6,820,000 |
| EBIT | 580,000 | 3,720,000 | 320,000 | 4,620,000 |

**What it says:** the resort makes 75.7% of the group's GOP. The City's operator charged the base fee at 4% instead of 3%: **€32,000 to claim back**. The P&L shows what was actually charged, because that is what the books hold; after recovery the City's EBITDA would be €912,000.

**The four checks** (sheet `Checks`):

| Check | Result |
|---|---|
| 1. Every account maps to a P&L line, and the export total equals the P&L total | OK |
| 2. One line per hotel and account | 1 duplicate found (line 40, €250,000), removed |
| 3. Rooms revenue in the ledger = rooms revenue from Step 1 (two sources agree) | OK, €0 difference |
| 4. Management fee invoiced = fee per contract | City: €32,000 to claim back |

**Two problems were planted on purpose** in the made-up data to show that the checks catch them: the duplicate line 40 and the City's fee invoice.

### Data specification: `data/ledger_extract.csv`
| Column | Meaning | Rule |
|---|---|---|
| `line` | line number in the export | unique, 1, 2, 3, … |
| `hotel` | City, Resort or Island | must be one of the three |
| `account` | 4-digit account code | must exist in `account_mapping.csv` |
| `account_name` | the account's name | for reading only |
| `amount_eur` | the account's 2025 total, in euros | positive; revenue accounts start with 4, cost accounts with 5, 6 or 7 |

Each hotel and account appears **once**. A second line for the same hotel and account is treated as a duplicate and left out of the totals.

---

## Step 3 · Depreciation, working capital and return on capital (sheets `Fixed assets`, `Returns`)

**Depreciation** spreads an asset's cost over its useful life: cost ÷ life each year. Land is never depreciated. **Net book value** = cost − depreciation so far.

| 31 Dec 2025 (€) | Cost | Depreciation 2025 | Depreciation so far | Net book value |
|---|---|---|---|---|
| City | 11,000,000 | 300,000 | 2,500,000 | 8,500,000 |
| Resort | 55,000,000 | 1,500,000 | 17,500,000 | 37,500,000 |
| Island | 14,500,000 | 400,000 | 2,000,000 | 12,500,000 |
| **Group** | **80,500,000** | **2,200,000** | **22,000,000** | **58,500,000** |

Each hotel has land, a building (40-year life) and furniture and equipment (10-year life); the register (`data/fixed_assets.csv`) lists all nine. Its depreciation equals the ledger's in Step 2 (check 5). The year's **journal entry** debits 7000 Depreciation expense and credits 1990 Accumulated depreciation, €2,200,000 on each side (check 6: debits = credits).

**Working capital** = receivables + inventory − payables, from the year-end balances (`data/balances_2025.csv`). In days: DSO = receivables ÷ revenue × 365; DIO = inventory ÷ food and beverage cost × 365; DPO = payables ÷ supplier costs × 365 (supplier costs = operating costs − staff costs).

**ROCE** = EBIT ÷ capital employed, where capital employed = net book value + working capital.

| 2025 | Working capital | DSO | DIO | DPO | Cash cycle | ROCE |
|---|---|---|---|---|---|---|
| City | €95,000 | 29.7 | 27.4 | 60.8 | −3.8 | 6.75% |
| Resort | −€180,000 | 4.9 | 5.6 | 32.4 | −22.0 | 9.97% |
| Island | −€20,000 | 14.6 | 18.3 | 49.8 | −16.9 | 2.56% |
| **Group** | **−€105,000** | | | | | **7.91%** |

**What it says:** for every €100 tied up in it, the Resort earns €9.97 a year and the Island €2.56. The Island is new and the least full: the question an asset manager asks is whether it earns enough on what was invested.

---

## Step 4 · Due diligence, the buyer's seat (sheet `Due diligence`)

A buyer wants all three hotels. Before agreeing a price it asks three questions: what does the group really earn, what does it really owe, and is its working capital normal?

**1. Quality of earnings: reported → adjusted EBITDA.** A buyer pays a multiple of EBITDA, so it pays many times over for any euro that won't repeat. Each adjustment is one of three kinds, and each needs evidence:

| Kind | What (made up) | Where | € |
|---|---|---|---|
| (a) Wrong | the City's operator charged the base fee at 4%, not the contract's 3% (the Step 2 fee check) | City · 6800 Management fee | +32,000 |
| (b) One-off | storm damage to the Resort's beach and pool area, repaired in December 2025 | Resort · 6300 Repairs and maintenance | +150,000 |
| (c) Missing | insurance and property tax, paid by the holding company and never in the hotels' ledger. The hotel industry's standard P&L (USALI) puts them before EBITDA | City −40,000 · Resort −200,000 · Island −50,000 | −290,000 |

| 2025 (€) | City | Resort | Island | Group |
|---|---|---|---|---|
| Reported EBITDA (Step 2) | 880,000 | 5,220,000 | 720,000 | 6,820,000 |
| Adjustments | −8,000 | −50,000 | −50,000 | −108,000 |
| **Adjusted EBITDA** | **872,000** | **5,170,000** | **670,000** | **6,712,000** |

**2. Net debt and one debt-like item (31 Dec 2025, made up).** Net debt = bank loan − cash = €30,000,000 − €3,500,000 = €26,500,000. The 2025 staff bonuses (€300,000) are paid in February 2026: the cash leaves after a buyer takes over but pays for 2025's work, so they count like debt. They are already in 2025 staff costs, so they are not taken off EBITDA again. **Adjusted net debt: €26,800,000.** The same €30,000,000 loan comes back in Step 7 (a DCF with a loan) and Step 10 (a swap on half of it).

**3. The multiple (made up: 10×).** A multiple is enterprise value ÷ EBITDA. It comes from the market: listed companies (Damodaran, January 2026: US Hotel/Gaming 14.93×; Siblis Research, 30 September 2026: listed hotels, restaurants & leisure, median 10.7× in the US and 7.6× in Europe), past deals, or hotel yields (a 10% yield is 10×). None of these fits three small, private, seasonal hotels, so the model uses a round 10× inside that range, with each source listed beside it (`data/multiple.csv`). Step 7's DCF tests it.

**4. The price bridge.**

| € | On the reported numbers | After due diligence |
|---|---|---|
| EBITDA | 6,820,000 | 6,712,000 |
| × multiple | 10 | 10 |
| Enterprise value | 68,200,000 | 67,120,000 |
| − net debt | 26,500,000 | 26,800,000 |
| **Price for the shares** | **41,700,000** | **40,320,000** |

**What it says:** due diligence takes €1,380,000 off the price: €108,000 less EBITDA × 10 = €1,080,000, plus €300,000 of bonuses. **€1 of recurring EBITDA moves the price by about €10; €1 of debt moves it by exactly €1.** That is why the €150,000 storm add-back is worth €1,500,000 to the seller, and why the buyer checks its evidence.

**Working capital** is compared with a normal level for the same month, not with the yearly average: 31 December is the resorts' off-season, so year-end working capital (−€105,000, Step 3) is always low. The model assumes the deal closes at a normal December level, so there is no working-capital adjustment in the price.

**Two new checks** (sheet `Checks`): 7. reported EBITDA on the `Due diligence` sheet = the P&L's EBITDA, for each hotel; 8. the hotels' adjusted EBITDA, added up = P&L EBITDA + the fee check + the adjustment inputs.

## Step 5 · Budget and forecast 2026 (sheet `Budget`)

The group plans 2026 twice: a **budget** in December 2025, with the economic data known then, and a **forecast** (latest estimate) in November 2026, with newer data. The budget stays fixed once approved; the forecast is updated as news arrives; both will be judged against the actuals when 2026 closes.

**The economic data** (real, for Greece; `data/economic_assumptions.csv`):

| Driver | Moves | Budget (Dec 2025) | Forecast (Nov 2026) | Source |
|---|---|---|---|---|
| Price | ADR and the fixed costs | 2.3% | 4.1% | European Commission, HICP inflation 2026 (Autumn 2025 and Autumn 2026 forecasts) |
| Volume | occupancy | +4.0% | +8.3% | Bank of Greece, arrivals of non-resident travellers, January–September vs a year before |

**The rules, one per idea:** occupancy × (1 + volume); ADR × (1 + price); rooms revenue = rooms × days open × occupancy × ADR, as in Step 1; F&B and other revenue keep their 2025 ratio to rooms revenue; costs that come with guests (F&B cost; sales and marketing, mostly commissions) keep their 2025 share of revenue; the other costs (staff, utilities, repairs, other) grow with inflation; the management fee follows the contract (3% of revenue + 10% of GOP).

| Group (€) | 2025 actual | Budget 2026 | Forecast 2026 |
|---|---|---|---|
| Total revenue | 21,200,000 | 22,555,104 (+6.4%) | 23,900,944 |
| EBITDA | 6,820,000 | 7,635,426 (+12.0%) | 8,454,379 |

EBITDA grows about twice as fast as revenue because most costs are fixed and grow only with inflation, while revenue grows with price and volume (operating leverage). A small part is the City's fee correction (€32,000): the budget follows the contract.

**The variance, forecast − budget: +€818,953 of EBITDA.** Rooms revenue +€1,000,175 = **volume effect +€693,047** (more guests, at the budget ADR) + **price effect +€307,128** (the higher ADR, on the forecast's guests). Then F&B and other revenue +€345,665, operating costs −€391,031 and the management fee −€135,856. About two-thirds of the extra rooms revenue came from more guests, one-third from higher prices.

**Read with care:** the Bank of Greece says spending per trip rose only about 1.5% in January–September 2026, while the ADR rule adds 4.1%; and 2026's inflation came from energy, so the hotels' utility bills likely grew by more than 4.1%. A real FP&A team would check both against the hotels' own bookings and energy bills.

**A new check** (sheet `Checks`): 9. volume effect + price effect = rooms revenue variance, for each hotel. **A new test** in `check_excel.py`: with the budget's price and volume set to 0%, budget EBITDA must equal 2025 EBITDA with the contract's fee (`Checks` 4d; the City €912,000).

---

## How every number is checked (`check_excel.py`)
| Check | What it does |
|---|---|
| 1. Inputs | every blue input cell equals the CSV file it came from |
| 2. Formulas | every number that is not an input is a formula (no typed-in results), and every row or hotel column of a table uses the same formula as the first one |
| 3. Results | every result in the workbook equals `model.py`, which does the same maths again in plain Python |
| 4. The workbook's own checks | the `Checks` sheet shows exactly what `model.py` expects |
| 5. Change test | a copy gets seven inputs changed (Resort occupancy, base fee, a building's life, Island receivables, the multiple, the storm add-back, the forecast's price); LibreOffice recalculates it, and Excel and Python must reach the same new numbers |
| 5b. Zero-growth test | with the budget's price and volume at 0%, budget EBITDA must equal 2025 EBITDA with the contract's fee (`Checks` 4d) |

**Result: 1,211 of 1,211 pass** (`output/check_log.txt`). As a test of the checker itself, copies with planted mistakes were run through it: a wrong RevPAR formula (Step 1), a City adjusted-EBITDA formula that forgets the fee adjustment (Step 4), and a forecast cost that uses the budget's inflation (Step 5), each together with a typed-in number equal to the right answer. Every mistake was caught.

## How to run
```
pip install -r requirements.txt
python build_excel.py      # writes output/hotel_group_model.xlsx (formulas only)
# open the workbook in Excel and save it once (or recalculate it with LibreOffice)
python check_excel.py      # the five checks; writes output/check_log.txt (the change test needs LibreOffice)
```

## How it was made
I designed the analysis and made the methodological decisions, and used AI assistance to implement the code. Every number is checked twice: by the workbook's own `Checks` sheet and by `check_excel.py`.

## Files
| File | What it is |
|---|---|
| `data/hotels.csv` | the made-up inputs: rooms, days open, occupancy, ADR |
| `data/ledger_extract.csv` | the made-up accounting export, 46 lines (one planted duplicate) |
| `data/account_mapping.csv` | account → P&L line |
| `data/management_agreement.csv` | the made-up fee terms, with sources for the typical ranges |
| `data/fixed_assets.csv` | the made-up fixed-asset register (9 assets) |
| `data/balances_2025.csv` | the made-up year-end receivables, stock and payables |
| `data/dd_adjustments.csv` | the made-up due-diligence adjustments: (b) one-off and (c) missing, with notes |
| `data/net_debt_2025.csv` | the made-up bank loan, cash and accrued bonuses on 31 Dec 2025 |
| `data/multiple.csv` | the multiple used (made up, 10×) and three published reference points, each with its source |
| `data/economic_assumptions.csv` | the real economic data for the budget and the forecast (inflation, arrivals; GDP and travel receipts as context), each with its source and date |
| `build_excel.py` | builds the workbook; every result is an Excel formula, inputs in blue |
| `model.py` | the same maths in plain Python |
| `check_excel.py` | the five checks above |
| `output/hotel_group_model.xlsx` | the workbook |
| `output/check_log.txt` | the result of the last check |

## Honest limits (so far)
- The hotels are made up; their round numbers sit in a realistic range for Greece.
- One year only.
- The export holds yearly totals per account, not individual postings.
- The Step 2 P&L stops at EBIT and leaves out owner costs (insurance and property tax), which real hotel reports deduct before EBITDA. Step 4 deducts them as a due-diligence adjustment; the P&L itself is unchanged.
- The incentive fee is calculated on GOP. Many real contracts use GOP after the base fee (adjusted GOP).
- The fee terms are made up but sit in the typical range reported by HVS: base fees of 2–4% of total revenue (3% most common) and an incentive fee of about 10% of GOP.
- Working capital uses year-end balances. 31 December is the off-season for the resorts, so the days can look very different from August. Guests' advance deposits are not modelled.
- Net book value and ROCE use book values: land stays at what was paid for it.
- **Step 4:** the adjustments, balances and the 10× multiple are made up. A real quality-of-earnings review usually covers two or three years; with one year, the storm add-back rests on its evidence alone. No tax, no deal costs, and no working-capital adjustment in the price (the deal is assumed to close at a normal December level). Guests' advance deposits, which advisers treat as debt, as working capital or in between, are left out.
- **Step 5:** one arrivals figure is used for all three hotels; staff costs are treated as fixed, though real hotels hire seasonal staff; the forecast restarts from 2025 instead of replacing the months already finished with actuals; ADR follows inflation and utilities follow average inflation, the two warnings above. Depreciation is unchanged (no new assets), so the plan stops at EBITDA.
