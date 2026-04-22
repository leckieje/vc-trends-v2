# DATA_SOURCES.md — VC Trends Q1 2026: Data Landscape Reference

> **Last updated:** Q1 2026 export. When next quarter's data arrives, update actual values throughout.

This is the canonical reference for all source data feeding the VC Trends webpage. Read this before writing any ingestion, transformation, or visualization code.

**Two data families exist:**
- **Time-series trend files** — 6 CSVs in a transposed format, covering Q4 2023–Q1 2026 (10 quarters). Used for charts.
- **Snapshot table files** — 2 CSVs in standard row-per-record format, covering Q1 2026 only. Used for ranked tables.
- **Private market index** — 1 Excel file with Caplight Top 20 company data.

---

## Table of Contents

1. [Directory Structure](#1-directory-structure)
2. [File Inventory](#2-file-inventory)
3. [Transposed CSV Format](#3-transposed-csv-format)
4. [Normalized Row CSV Format](#4-normalized-row-csv-format)
5. [Per-File Reference](#5-per-file-reference)
   - [5.1 Global VC Funding & Deals](#51-global-vc-funding--deals-trend)
   - [5.2 US VC Funding & Deals](#52-us-vc-funding--deals-trend)
   - [5.3 AI Sector](#53-ai-sector-trend)
   - [5.4 Fintech Sector](#54-fintech-sector-trend)
   - [5.5 Health Tech Sector](#55-health-tech-sector-trend)
   - [5.6 Global Exits](#56-global-exits-trend)
   - [5.7 Top Equity Deals Table](#57-top-equity-deals-table-q1-2026)
   - [5.8 Top Exits Table](#58-top-exits-table-q1-2026)
   - [5.9 Caplight Top 20 Excel](#59-caplight-top-20-excel)
6. [UI Section Map](#6-ui-section-map)
7. [Derived Fields](#7-derived-fields)
8. [Data Quirks Master List](#8-data-quirks-master-list)
9. [Open Questions](#9-open-questions)
10. [Suggested Webpage Information Architecture](#10-suggested-webpage-information-architecture)

---

## 1. Directory Structure

```
vc-trends-v2/
├── Caplight_WSJ_Top_20_Data.xlsx               # Caplight Top 20 index (binary Excel, 2 sheets)
└── output2026 Q1_NEW/
    ├── Global Dollars & DealsInvestmentTrendsChartsQuarterlyFunding&Deals.csv
    ├── US Dollars & DealsUSTrendsChartsQuarterlyFunding&Deals.csv
    ├── Sector Breakdowns - AIAIChartsQuarterlyEquityFunding&Deals.csv
    ├── Sector Breakdowns - FintechFintechChartsQuarterlyFunding&Deals.csv
    ├── Sector Breakdowns - Health TechDigitalHealthChartsQuarterlyFunding&Deals.csv
    ├── Global ExitsExitTrendsChartsQuarterlyExits.csv
    ├── VC ED Data Form - DealsInvestmentTrendsTablesCurrentQuarterTopEquityDeals.csv
    └── VC GE Exit Trend TablesExitTrendTables.csv
```

---

## 2. File Inventory

| File | Format | Time Range | Metrics | UI Component |
|---|---|---|---|---|
| `Caplight_WSJ_Top_20_Data.xlsx` — sheet: "Prices & Growth" | Excel (binary) | Jan 2025–Apr 2025 (daily) | Price ($/share), cumulative growth (%) | Index line chart + company table |
| `Caplight_WSJ_Top_20_Data.xlsx` — sheet: "Closed Trades — Quarterly" | Excel (binary) | Q1 2025–Q1 2026 | Closed trades (#), transaction volume ($) | Closed trades + volume stat cards / chart |
| `Global Dollars & Deals...csv` | CSV transposed | Q4 2023–Q1 2026 | Deals (count), Funding ($B) | Global trend chart |
| `US Dollars & Deals...csv` | CSV transposed | Q4 2023–Q1 2026 | Deals (count), Funding ($B) | US trend chart |
| `Sector Breakdowns - AI...csv` | CSV transposed | Q4 2023–Q1 2026 | Deals (count), Funding ($B) | AI sector chart |
| `Sector Breakdowns - Fintech...csv` | CSV transposed | Q4 2023–Q1 2026 | Deals (count), Funding ($B) | Fintech sector chart |
| `Sector Breakdowns - Health Tech...csv` | CSV transposed | Q4 2023–Q1 2026 | Deals (count), Funding ($B) | Health tech sector chart |
| `Global Exits...csv` | CSV transposed | Q4 2023–Q1 2026 | IPO (count), M&A (count), SPAC (count) | Exit trend chart |
| `VC ED Data Form - Deals...csv` | CSV normalized | Q1 2026 only | Company, amounts, valuation, country, industry | Top deals table |
| `VC GE Exit Trend Tables...csv` | CSV normalized | Q1 2026 only | Company, valuation, industry, country, exit type | Top exits table |

---

## 3. Transposed CSV Format

> **WARNING:** All 6 trend CSVs use a transposed layout. Standard single-pass CSV parsing will produce wrong results. A custom parse step is required for all of them.

### Structure

```
Row 0 (Year):     nan    | 2023 | 2024 | 2024 | 2024 | 2024 | 2025 | 2025 | 2025 | 2025 | 2026
Row 1 (Quarter):  nan    | Q4   | Q1   | Q2   | Q3   | Q4   | Q1   | Q2   | Q3   | Q4   | Q1
Row 2+ (Metrics): Deals  | 9394 | 10780| 9363 | 8893 | 8607 | 9125 | 8476 | 8127 | 7804 | 6598
                  Funding| 69.2 | 83.8 | 79.0 | 66.4 |113.7 |100.4 |108.0 |119.6 |142.3 |285.5
```

### Key facts

- **No single-row header.** Column identity = Row 0 (year) + Row 1 (quarter), e.g. column index 1 → "2023 Q4", column index 2 → "2024 Q1".
- **`"nan"` in the first cell of rows 0 and 1** is a literal string — a pandas export artifact for an unnamed index column. It is not missing data.
- **10 time periods:** Q4 2023 through Q1 2026 inclusive.
- **Exits file has 3 metric rows** (IPO, M&A, SPAC) instead of 2. All other trend files have 2 (Deals, Funding).
- All 6 files share this identical structure — a single parser function can handle all of them.

### Recommended ingestion (Python/pandas)

```python
df = pd.read_csv(path, header=None)
years = df.iloc[0, 1:].values
quarters = df.iloc[1, 1:].values
periods = [f"{q} {y}" for y, q in zip(years, quarters)]  # e.g. "Q4 2023"
metrics = df.iloc[2:, 0].values                           # e.g. ["Deals", "Funding"]
values = df.iloc[2:, 1:].values                           # 2D array, shape (n_metrics, 10)
# Build long-form: one row per (period, metric)
```

---

## 4. Normalized Row CSV Format

Both snapshot table files use standard single-header CSV with one transaction per row.

### Top equity deals schema

| Column | Type | Unit | Notes |
|---|---|---|---|
| `Quarter` | string | — | Always "2026 Q1" in this export |
| `Company` | string | — | |
| `Round Amount` | number / N/A | **$M** | Unit not labeled in file; 122000 = $122B |
| `Round Valuation` | number / N/A | **$M** | `N/A` (string) when not disclosed — do not coerce to 0 |
| `Country` | string | — | |
| `Industry` | string | — | |

### Top exits schema

| Column | Type | Unit | Notes |
|---|---|---|---|
| `Quarter` | string | — | Always "2026 Q1" in this export |
| `Company` | string | — | |
| `Round Valuation` | number | **$M** | No Round Amount column in this file |
| `Industry` | string | — | |
| `Country` | string | — | |
| `Type` | string | — | Values: `IPO`, `M&A`, `SPAC` |

> **NOTE:** Round Amount and Round Valuation values are in millions of dollars ($M) with no unit label in the file. The display layer must convert: values ≥ 1000 should be shown as $B with one decimal place (e.g., 122000 → "$122.0B").

---

## 5. Per-File Reference

### 5.1 Global VC Funding & Deals (Trend)

**File:** `output2026 Q1_NEW/Global Dollars & DealsInvestmentTrendsChartsQuarterlyFunding&Deals.csv`
**Format:** Transposed CSV | **Metrics:** Deals (count), Funding ($B)

| Period | Deals | Funding ($B) |
|---|---|---|
| Q4 2023 | 9,394 | 69.2 |
| Q1 2024 | 10,780 | 83.8 |
| Q2 2024 | 9,363 | 79.0 |
| Q3 2024 | 8,893 | 66.4 |
| Q4 2024 | 8,607 | 113.7 |
| Q1 2025 | 9,125 | 100.4 |
| Q2 2025 | 8,476 | 108.0 |
| Q3 2025 | 8,127 | 119.6 |
| Q4 2025 | 7,804 | 142.3 |
| Q1 2026 | 6,598 | 285.5 |

> **WARNING:** Q1 2026's $285.5B is the highest funding value in the dataset by a factor of 2x. It is almost entirely driven by OpenAI ($122B) and Anthropic ($30B). Deal count is simultaneously at its lowest (6,598). Any chart displaying Q1 2026 must include a visible annotation explaining the mega-round distortion.

**Maps to:** Hero/overview section, global trend dual-axis chart.

---

### 5.2 US VC Funding & Deals (Trend)

**File:** `output2026 Q1_NEW/US Dollars & DealsUSTrendsChartsQuarterlyFunding&Deals.csv`
**Format:** Transposed CSV | **Metrics:** Deals (count), Funding ($B)

| Period | Deals | Funding ($B) |
|---|---|---|
| Q4 2023 | 3,414 | 30.3 |
| Q1 2024 | 4,226 | 49.3 |
| Q2 2024 | 3,686 | 43.5 |
| Q3 2024 | 3,493 | 37.2 |
| Q4 2024 | 3,327 | 78.2 |
| Q1 2025 | 3,826 | 65.2 |
| Q2 2025 | 3,651 | 75.9 |
| Q3 2025 | 3,287 | 78.6 |
| Q4 2025 | 3,167 | 103.2 |
| Q1 2026 | 2,810 | 236.1 |

> **NOTE:** US funding in Q1 2026 ($236.1B) represents ~83% of global funding ($285.5B) — an extreme concentration caused by US-headquartered AI mega-rounds (OpenAI, Anthropic, xAI, Waymo). In prior quarters, the US share was roughly 43–69%. Flag this in the US section callout.

**Maps to:** US market spotlight section, US trend chart.

---

### 5.3 AI Sector (Trend)

**File:** `output2026 Q1_NEW/Sector Breakdowns - AIAIChartsQuarterlyEquityFunding&Deals.csv`
**Format:** Transposed CSV | **Metrics:** Deals (count), Funding ($B)

| Period | Deals | Funding ($B) |
|---|---|---|
| Q4 2023 | 1,542 | 13.6 |
| Q1 2024 | 1,855 | 18.3 |
| Q2 2024 | 1,796 | 29.3 |
| Q3 2024 | 1,928 | 20.6 |
| Q4 2024 | 1,860 | 56.1 |
| Q1 2025 | 2,030 | 41.4 |
| Q2 2025 | 2,080 | 51.1 |
| Q3 2025 | 1,984 | 53.4 |
| Q4 2025 | 2,076 | 71.5 |
| Q1 2026 | 1,965 | 226.2 |

> **WARNING:** AI's $226.2B in Q1 2026 = ~79% of all global VC dollars that quarter. Deal count did NOT spike (1,965 vs. ~2,000–2,080 in prior quarters) — the anomaly is entirely in average deal size, not volume. OpenAI's $122B round alone accounts for ~54% of AI funding. Chart annotations are mandatory.

**Maps to:** Sector spotlight — AI, funding bar chart + deal count line.

---

### 5.4 Fintech Sector (Trend)

**File:** `output2026 Q1_NEW/Sector Breakdowns - FintechFintechChartsQuarterlyFunding&Deals.csv`
**Format:** Transposed CSV | **Metrics:** Deals (count), Funding ($B)

| Period | Deals | Funding ($B) |
|---|---|---|
| Q4 2023 | 1,114 | 12.3 |
| Q1 2024 | 1,411 | 8.9 |
| Q2 2024 | 1,224 | 10.7 |
| Q3 2024 | 1,060 | 10.9 |
| Q4 2024 | 1,038 | 10.7 |
| Q1 2025 | 1,074 | 11.7 |
| Q2 2025 | 996 | 11.7 |
| Q3 2025 | 996 | 13.4 |
| Q4 2025 | 940 | 19.3 |
| Q1 2026 | 762 | 12.1 |

> **NOTE:** Fintech is the contrarian narrative this quarter. Deal count has nearly halved from peak (1,411 in Q1 2024 → 762 in Q1 2026). Funding pulled back from a Q4 2025 high of $19.3B to $12.1B. Position this as a steady contraction vs. the AI explosion story.

**Maps to:** Sector spotlight — Fintech, dual-axis trend chart.

---

### 5.5 Health Tech Sector (Trend)

**File:** `output2026 Q1_NEW/Sector Breakdowns - Health TechDigitalHealthChartsQuarterlyFunding&Deals.csv`
**Format:** Transposed CSV | **Metrics:** Deals (count), Funding ($B)

| Period | Deals | Funding ($B) |
|---|---|---|
| Q4 2023 | 429 | 3.9 |
| Q1 2024 | 440 | 5.2 |
| Q2 2024 | 414 | 5.3 |
| Q3 2024 | 404 | 4.1 |
| Q4 2024 | 431 | 4.7 |
| Q1 2025 | 427 | 6.3 |
| Q2 2025 | 379 | 6.0 |
| Q3 2025 | 411 | 4.9 |
| Q4 2025 | 355 | 5.9 |
| Q1 2026 | 336 | 7.4 |

> **NOTE:** Health tech is the most stable sector in the dataset. Funding has ranged $3.9B–$7.4B with no dramatic spikes. Deal count shows a mild downward trend (440 peak → 336). This is the "quiet" sector for Q1 2026 and needs no distortion annotations.

**Maps to:** Sector spotlight — Health Tech, dual-axis trend chart.

---

### 5.6 Global Exits (Trend)

**File:** `output2026 Q1_NEW/Global ExitsExitTrendsChartsQuarterlyExits.csv`
**Format:** Transposed CSV | **Metrics:** IPO (count), M&A (count), SPAC (count)

> **NOTE:** This file has 3 metric rows, not 2. The parser must handle variable row counts.

| Period | IPO | M&A | SPAC | Total* |
|---|---|---|---|---|
| Q4 2023 | 144 | 2,605 | 18 | 2,767 |
| Q1 2024 | 102 | 2,510 | 17 | 2,629 |
| Q2 2024 | 103 | 2,490 | 11 | 2,604 |
| Q3 2024 | 102 | 2,591 | 17 | 2,710 |
| Q4 2024 | 146 | 2,581 | 20 | 2,747 |
| Q1 2025 | 111 | 2,598 | 12 | 2,721 |
| Q2 2025 | 102 | 2,586 | 8 | 2,696 |
| Q3 2025 | 162 | 2,861 | 19 | 3,042 |
| Q4 2025 | 196 | 2,916 | 7 | 3,119 |
| Q1 2026 | 111 | 2,520 | 5 | 2,636 |

*Total is a derived field (IPO + M&A + SPAC) — not present in the raw file.

> **NOTE:** M&A is dominant and relatively stable (range: 2,490–2,916). IPO activity peaked at 196 in Q4 2025 and dropped sharply to 111 in Q1 2026 — lowest since Q1 2024. SPAC activity has been minimal and declining throughout (peaked at 20 in Q4 2024, now 5).

**Maps to:** Exit trends section, stacked or grouped bar chart by exit type.

---

### 5.7 Top Equity Deals Table (Q1 2026)

**File:** `output2026 Q1_NEW/VC ED Data Form - DealsInvestmentTrendsTablesCurrentQuarterTopEquityDeals.csv`
**Format:** Normalized rows | **Rows:** 10 | **Period:** Q1 2026 only

| Company | Round Amount ($M) | Round Valuation ($M) | Country | Industry |
|---|---|---|---|---|
| OpenAI | 122,000 | 840,000 | US | Internet Software & Services |
| Anthropic | 30,000 | 380,000 | US | Internet Software & Services |
| Waymo | 16,000 | 126,000 | US | Transportation Services |
| xAI | 7,500 | 230,000 | US | Internet Software & Services |
| DayOne | 2,000 | N/A | Singapore | Internet Software & Services |
| Shield AI | 2,000 | 12,700 | US | Aerospace & Defense |
| Global Technical Realty | 1,900 | N/A | UK | Towers & Infrastructure |
| Saronic | 1,800 | 9,250 | US | Machinery & Equipment |
| NScale | 1,600 | 14,600 | US | Internet Software & Services |
| Skild AI | 1,400 | 14,000 | US | Internet Software & Services |

> **NOTE:** `N/A` for Round Valuation (DayOne, Global Technical Realty) means valuation was not publicly disclosed. Do not coerce to 0 or null — display as "—" or "Undisclosed".

> **WARNING:** xAI appears in both this table (funding round) and the exits table (M&A exit). These are two separate Q1 2026 events. Do not deduplicate.

**Geographic split:** 8 US, 1 Singapore, 1 UK.

**Maps to:** Top deals table in Q1 2026 spotlight section.

---

### 5.8 Top Exits Table (Q1 2026)

**File:** `output2026 Q1_NEW/VC GE Exit Trend TablesExitTrendTables.csv`
**Format:** Normalized rows | **Rows:** 25 (10 M&A, 10 IPO, 5 SPAC) | **Period:** Q1 2026 only

> **WARNING:** This table contains top-N exits by valuation — it is NOT a complete count. The exits trend chart (§5.6) shows 111 IPOs, 2,520 M&A, and 5 SPACs for Q1 2026. These files must never be used interchangeably for count data.

**Top M&A exits:**

| Company | Valuation ($M) | Industry | Country |
|---|---|---|---|
| xAI | 250,000 | Internet Software & Services | US |
| Wiz | 32,000 | Internet Software & Services | US |
| TikTok USDS JV | 14,000 | Internet Software & Services | US |
| Brex | 5,200 | Fintech | US |
| + 6 more | — | — | — |

**Top SPAC exits:**

| Company | Valuation ($M) | Industry | Country |
|---|---|---|---|
| Infleqtion | 1,800 | Quantum Computing | US |
| Merlin Labs | 800 | Aerospace | US |
| Horizon Quantum | 503 | Quantum Computing | Singapore |
| Cyabra | 70 | Internet Software & Services | Israel |
| + 1 more | — | — | — |

**Top IPO exits:**

| Company | Valuation ($M) | Industry | Country |
|---|---|---|---|
| PayPay | 10,800 | Fintech | Japan |
| Forgent Power Solutions | 8,200 | Energy | US |
| Zhipu.AI | 6,600 | Internet Software & Services | China |
| EquipmentShare | 6,200 | Machinery & Equipment | US |
| + 6 more | — | — | — |

> **NOTE:** Geographic distribution is broader here than in the deals table — Japan, China, Singapore, Israel, Malaysia, Brazil, Canada represented.

> **NOTE:** The exits table has no "Round Amount" column — only valuation. For IPOs, this is the post-IPO market cap, not the capital raised. Confirm interpretation with the data owner (see §9).

**Maps to:** Top exits table (tabbed by exit type) in exit spotlight section.

---

### 5.9 Caplight Top 20 Excel

**File:** `Caplight_WSJ_Top_20_Data.xlsx`
**Format:** Binary Excel (.xlsx) — requires `openpyxl`, `xlrd`, or `pandas.read_excel()`
**Sheets:** 2 — "Prices & Growth", "Closed Trades — Quarterly"

---

#### Sheet: "Prices & Growth"

**Shape:** 462 rows × 17 columns (after skipping 5 formatting rows; actual data headers on row 6)
**Time range:** 2025-01-01 through late April 2025 — daily granularity
**Companies tracked:** Caplight Top 20 (index), OpenAI, SpaceX, Anthropic, ByteDance, Stripe, Databricks

The sheet has two side-by-side sections separated by a blank spacer column:

| Section | Columns | Unit | Notes |
|---|---|---|---|
| Price Levels | Date, Caplight Top 20, OpenAI, SpaceX, Anthropic, ByteDance, Stripe, Databricks | $/share | Caplight Top 20 index is ~$2–3; OpenAI ~$235–290 |
| Cumulative Growth | Date (repeated), same 7 companies | % | Indexed to 0.0% on 2025-01-01; reaches ~20%+ by late Feb |

> **NOTE:** Column headers are on **row 6** (0-indexed row 5), not row 0. pandas will generate `Unnamed: N` headers on a default read. Parse with `pd.read_excel(..., header=5)`. The blank spacer column between the two sections (`Unnamed: 8`) should be dropped.

> **NOTE:** All values are stored as `object` (text) type in the file due to Excel formatting. Cast to `float` after loading.

**Maps to:** Caplight Top 20 section — multi-line price chart and/or cumulative growth chart per company, Jan–Apr 2025.

---

#### Sheet: "Closed Trades — Quarterly"

**Shape:** Summary table, quarterly columns
**Time range:** Q1 2025 through Q1 2026, plus FY 2025 annual total

| Metric | Q1 2025 | Q2 2025 | Q3 2025 | Q4 2025 | Q1 2026 | FY 2025 |
|---|---|---|---|---|---|---|
| Closed Trades (#) | 384 | 421 | 439 | 351 | 198 | 1,595 |
| Transaction Volume ($) | 880,942,213 | 853,705,410 | 1,447,658,988 | 1,461,257,937 | 744,671,287 | 4,643,564,549 |

> **NOTE:** Transaction Volume values are in **whole dollars** (not $M or $B). $744,671,287 = ~$745M. Convert for display: divide by 1,000,000 and format as $M, or divide by 1,000,000,000 for $B.

> **NOTE:** Values are stored as `object` type. Cast to `int` or `float` after loading.

> **NOTE:** Q1 2026 trade count (198) and volume (~$745M) are the lowest in the table. Q4 2025 had the highest volume (~$1.46B) despite a lower trade count than Q3 2025. Average deal size: Q4 2025 ≈ $4.2M vs. Q1 2026 ≈ $3.8M.

**Maps to:** Caplight private market activity section — stat cards for Q1 2026 trades and volume with QoQ delta; optional bar chart across quarters.

---

## 6. UI Section Map

| Webpage Section | Source File(s) | Component | Data Prep Notes |
|---|---|---|---|
| Q1 2026 Headline Stats | Global + US Deals CSVs, Exits CSV | Stat cards with QoQ delta | Calculate QoQ: `(Q1_2026 - Q4_2025) / Q4_2025 * 100` |
| Global Market Trend | Global Dollars & Deals CSV | Dual-axis chart (bars + line) | Transpose; annotate Q1 2026 spike |
| US Market Spotlight | US Dollars & Deals CSV | Dual-axis chart | Annotate US share of global in Q1 2026 |
| Sector: AI | AI CSV | Funding bars + deal count line | Large annotation for OpenAI mega-round |
| Sector: Fintech | Fintech CSV | Dual-axis chart | Callout declining deal count trend |
| Sector: Health Tech | Health Tech CSV | Dual-axis chart | Stable narrative; minimal annotation |
| Exit Market Trends | Global Exits CSV | Stacked/grouped bar chart | Derive total exits column; callout IPO dip |
| Top Deals Q1 2026 | Top Equity Deals CSV | Sortable table | Handle N/A valuation; display $M → $B |
| Top Exits Q1 2026 | Top Exits CSV | Tabbed table by exit type | Footnote: top-N only, not full market count |
| Caplight Top 20 — Prices & Growth | Excel sheet "Prices & Growth" | Multi-line chart | header=5; drop spacer col; cast to float |
| Caplight Top 20 — Closed Trades | Excel sheet "Closed Trades — Quarterly" | Stat cards + bar chart | Values in whole dollars; cast to int/float |

---

## 7. Derived Fields

These must be computed — they are not present in any source file.

| Field | How to Compute | Used In |
|---|---|---|
| Combined quarter label | `f"{quarter} {year}"` from rows 0+1 of transposed CSVs | All trend charts (x-axis labels) |
| Total exits per quarter | `IPO + M&A + SPAC` from exits trend file | Exit chart, headline stat card |
| AI funding % of global | `AI_funding / Global_funding * 100` per period | AI sector callout stat |
| US funding % of global | `US_funding / Global_funding * 100` per period | US spotlight callout stat |
| QoQ change (any metric) | `(Q1_2026 - Q4_2025) / Q4_2025 * 100` | Headline stat card deltas |
| Average round size | `Funding_$B / Deals * 1000` → result in $M | Useful for AI vs. Fintech comparison |
| Valuation-to-raise multiple | `Round_Valuation / Round_Amount` in deals table | Optional: deals table enrichment |
| Exit type row counts | `GROUP BY Type COUNT(*)` on exits table | "X IPOs highlighted" summary text |

---

## 8. Data Quirks Master List

1. **Q1 2026 mega-round distortion** — OpenAI's $122B round accounts for ~43% of global VC funding for the quarter. Every chart, KPI, and stat card touching Q1 2026 dollar figures must include a visible annotation. Without it, users will assume a data error.

2. **Transposed CSV format** — All 6 trend files have metrics as rows and time periods as columns. Standard CSV readers produce wrong results. A custom transpose step is required.

3. **Two-row column headers** — Period identity lives across two rows (year row + quarter row). No single-pass header parse will reconstruct this correctly.

4. **`"nan"` in row label cells** — The first cell of the year and quarter rows is the literal string `"nan"`. This is a pandas export artifact for an unnamed index column. Treat it as an absent label, not missing data.

5. **N/A valuations in deals table** — `DayOne` and `Global Technical Realty` have the string `"N/A"` for Round Valuation. This represents non-disclosure. Do not coerce to 0, NaN, or null. Display as "—" or "Undisclosed".

6. **xAI in both tables** — xAI raised $7.5B (deals table) and was acquired at $250B valuation (exits table), both in Q1 2026. These are distinct events. Do not deduplicate across tables.

7. **Exit table vs. exit chart count mismatch** — The exits trend chart shows 111 IPOs, 2,520 M&A, 5 SPACs for Q1 2026. The exits table has only 10 IPOs, 10 M&A, 5 SPACs. The table is explicitly a top-N subset by valuation. Never use the table for count data.

8. **Round Amount units are unlabeled $M** — The column is named "Round Amount" with no unit. Values are in millions. OpenAI's `122000` = $122,000M = $122B. Display layer must convert: values ≥ 1,000 → show as $B with one decimal (e.g., `122000` → `"$122.0B"`).

9. **Excel headers are on row 6, not row 0** — The "Prices & Growth" sheet has 5 formatting/title rows before the actual column headers. Use `pd.read_excel(..., header=5)` or skip the first 5 rows. A default read will produce `Unnamed: N` columns and misaligned data.

10. **Excel transaction volume is in whole dollars** — The "Closed Trades — Quarterly" sheet stores values like `744671287`, not `745` ($M) or `0.745` ($B). The display layer must convert explicitly; there is no unit label in the file.

---

## 9. Open Questions

These are unresolved items requiring input from the data owner or further investigation.

1. **Historical data depth** — The CSVs start at Q4 2023, giving 10 quarters. Is earlier data available (pre-Q4 2023)? A longer view would strengthen trend charts.

2. **Exit valuation definition** — For IPOs in the exits table, is "Round Valuation" the post-IPO market cap or the pre-IPO valuation? These are materially different numbers for public debuts.

3. **Missing sectors** — No trend CSV exists for Cleantech, Defense/Dual-use, or Crypto/Web3 — all active categories in Q1 2026 (Saronic in defense, Infleqtion in quantum computing). Were these intentionally omitted or not available?

4. **Top deals count** — The deals table has exactly 10 rows. Is this a hard cap in the data export, or can it be extended to top 15 or 20?

5. **Geographic trend data** — Country/region data exists in the snapshot tables (Q1 2026 only) but not in the time-series CSVs. A geographic breakdown chart or map would require either table data only (single quarter) or a new data source.

6. **Prices & Growth time range** — The "Prices & Growth" sheet covers Jan–Apr 2025 only. Does Caplight have data for earlier periods (2023–2024) or for the remainder of 2025 and Q1 2026? Extending this to match the CSV trend range would enable consistent cross-data comparisons.

---

## 10. Suggested Webpage Information Architecture

Proposed page section order, following a macro-to-micro narrative:

| Order | Section | Source | Key Story |
|---|---|---|---|
| 1 | **Q1 2026 Headline Stats** | Global + US + Exits CSVs | $285.5B global, 6,598 deals, 2,636 exits; QoQ deltas |
| 2 | **Global Market Trend** | Global Deals CSV | Record funding, record-low deals; mega-round context |
| 3 | **US Market Spotlight** | US Deals CSV | US = 83% of global — AI concentration story |
| 4 | **Sector Spotlights** | AI + Fintech + Health Tech CSVs | AI explodes, Fintech contracts, Health Tech stable |
| 5 | **Top Deals This Quarter** | Top Equity Deals CSV | Top 10 rounds; AI dominates; scale of OpenAI round |
| 6 | **Exit Market Trends** | Global Exits CSV | IPO dip after Q4 2025 peak; M&A stable; SPAC minimal |
| 7 | **Top Exits This Quarter** | Top Exits CSV | xAI M&A, PayPay IPO; tabbed by exit type |
| 8 | **Caplight Top 20 — Prices & Growth** | Excel "Prices & Growth" sheet | Daily price and cumulative growth for 6 companies + index, Jan–Apr 2025 |
| 9 | **Caplight Private Market Activity** | Excel "Closed Trades — Quarterly" sheet | Closed trade count and volume, Q1 2025–Q1 2026; QoQ activity trend |
