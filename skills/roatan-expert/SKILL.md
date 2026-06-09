---
name: roatan-expert
version: 1.0.0
description: Purpose-built expert for the Roatan Meliá 110+40 hotel-condo development project — capital stack, Excel model architecture, Honduras construction lending, branded residence economics, and Jorge's modeling conventions
category: domains
tags: [roatan, hotel, resort, melia, honduras, real-estate-development, financial-modeling, branded-residences, construction-finance]
allowed-tools:
  - Read
  - Write
  - Edit
  - Bash
---

# Roatan Expert

Expert guidance for the Roatan hotel-condo development project: **110 Meliá hotel rooms + 40 Branded Residences (THE MELIÁ COLLECTION, Cat-5 Resort)**, Roatan, Honduras.

---

## Master File

**`Roatan Financial Model- 78 units v2.1 Melia 2.xlsx`** — the ONE working file. Contains all base tabs PLUS Meliá-specific tabs. Never edit while Excel has it open (check for `~$` lock file first).

Tabs of note:
- `Inputs` — base 78-unit condo model inputs (A1:G187)
- `Sales` — pricing parameters (B4/B5 = m² ranges, B7/B8 = $/m² bounds)
- `Construction` — hard costs; B4 = interior only (`Inputs!B15 × Inputs!B4`)
- `Bank` — HN construction loan; B13 = `-'Cash Flow'!B34`
- `Cash Flow` — waterfall; rows 37–39 = active CF / cumulative / equity called
- `Melia 2` (sheet25) — full Meliá scenario, self-contained, 67 local orange inputs
- `Land C Finance` (sheet26) — 5 funding structures for the $1.1M Land C parcel
- `Hybrid Melia2` (sheet27) — mezz+equity kicker analysis for the ~$8M gap

---

## Melia 2 Tab — Key Cell Map

| Section | Rows | Key cells |
|---|---|---|
| Unit Mix & Pricing | 9–20 | Hotel rows 9–12; BR rows 16–20; J20 = Base BR sellout → funding |
| Construction | 24–39 | Hard costs by category |
| TDC | 42–49 | B49 = Total Development Cost |
| Funding | 52–60 | B53 = bank, B54 = mezz, B59 = mezz rate, B60 = term, B52 = LTC |
| EBITDA | 64–77 | I77 = Y10 terminal value |
| Summary | 80–89 | B89 = dev equity required |

Cross-sheet refs (intentional): `Sales!B4/B5/B7/B8` for pricing params. Everything else local orange.

---

## Capital Stack — Melia Scenario

| Layer | Amount | Rate | % TDC |
|---|---|---|---|
| Bank loan | ~$18.6M | ~10% HN | ~47% |
| Mezz debt | ~$8.0M | 14% USD | ~20% |
| Dev equity | ~$12.6M | — | ~32% |
| **TDC** | **~$39.2M** | | **100%** |

- LTC = 55% (conservative; HN lenders cap ~60–70%)
- BR sellout Base ~$13.66M (×1.05 premium applied; Worst −4.76%, Best +5%)
- Hotel rooms priced at NOTIONAL sellout only — rooms are retained/operated, not sold
- Y10 EBITDA ~$6.4M post-Meliá fees; terminal ~$64M (~10× exit)

---

## Pricing Formula (Inverse — applies to both BR and hotel notional)

```
$/m² Int = 5,217 − 7.22 × Interior_m²    (from Sales!B7/B8)
$/m² Terr = 25% of $/m² Int
ANV = (Interior_m² × $/m² Int) + (Terrace_m² × $/m² Terr)
Base price = ANV × 1.05
Worst = Base × (1 − 4.76%)
Best  = Base × (1 + 5.00%)
```

Larger units → lower $/m² (inverse). Terrace is **revenue only** — never a construction cost. Construction uses interior m² × $1,400/m² only.

---

## Honduras Construction Lending

- Typical LTC: 60–70% for branded resort; 55% is conservative/bankable
- Bank fees structure (~$1.12M total): origination, legal, appraisal, insurance, registration
- Fee is included in TDC via `Construction` tab rows 46–52 — **not double-counted** in Bank PBT
- Two loan scenarios kept in model: A = 70%/10% (active), B = 55%/14% (fallback)
- Amortization schedule: `Bank` tab rows 62–90

### CDT Benchmark (Jun 2026, Jorge's bank sheet)
- USD CDT $1M+: **3.75% (6mo) / 4.00% (12mo)**
- Lempira CDT: 5–7%
- **14% USD mezz = ~10pt premium over USD risk-free** → strong offer for local or foreign land investor
- Always keep land deals in USD

---

## Land C Finance (sheet26)

Five structures to fund the $1.1M Land C parcel:

| Structure | Cost to Dev | Notes |
|---|---|---|
| Land Loan (= mezz @14%) | $1.1M + interest | **Cleanest**; first-lien fideicomiso |
| Equity-for-Land | $1.55M equiv | Trap — overpriced |
| Preferred + Kicker | Negotiable | Viable if cash-tight |
| Land Appreciation | Deferred | Speculative |
| In-Kind (units) | Best if cash-tight | Complex title |

Collateral: first-lien fideicomiso on Land C title; min multiple 1.18× = $1.298M floor; repay at loan closing; subordinated to bank.

---

## Hybrid Mezz+Equity (sheet27)

Links live to `Melia 2`: mezz=B54, rate=B59, term=B60, terminal=I77, dev equity=B89.

| Option | Structure | Winner for |
|---|---|---|
| Option 1: 80/20 | 80% mezz / 20% equity kicker | Developer |
| Option 2: 10% kicker | Flat kicker on exit | Investor |

---

## Jorge's Modeling Conventions

### Color convention
| Color | Meaning |
|---|---|
| White | Labels + direct references |
| Green | Calculated formulas |
| Orange | Input cells (user-editable) |
| Gray | Sub-headers / section dividers |

- No Source/Notes columns
- No light blue fills
- No UNICHAR() — not supported in this Excel environment
- Terrace inputs: **never add terrace cost rows** — terraces were never costed in 84-unit Hyde ($1,400×11,755m²) or 78-unit ($1,400×11,201m²). Always interior-only at $1,400/m².

### XML / Python editing rules
- Always confirm `~$` lock file is GONE before Python edits (Jorge must fully quit Excel — Cmd+Q, not just close window)
- Escape `&`→`&amp;` and `<`→`&lt;` in sharedStrings.xml — never broad regex on `<t>.*?</t>` (breaks self-closing `<t/>`)
- If file has no sharedStrings.xml but has `t="inlineStr"` cells → valid inline format; read `<is><t>` not sharedStrings
- Match formula cells with `<v>[^<]*</v>` not `<v></v>` (Excel may write cached values)
- After `insert_rows`, fix all formula references in the affected range

### Jorge's style preferences
- Short, direct answers — no padding
- Always ask before assuming any input value
- `hi` → respond with agenda / session recap
- Never invent numbers; check the model first

---

## Unit-Mix History

| Era | Config |
|---|---|
| Hyde era | 84 units, 11,755 m² interior ANV |
| Base condo model | 78 units, 11,201 m² interior ANV |
| Meliá format (current) | 110 hotel rooms + 40 Branded Residences, 13,514 m² total ANV |

---

## Key Financial Benchmarks

- TDC: **~$39.2M** (terraces NOT costed — confirmed Session 13)
- BR Base sellout: **~$13.66M** (×1.05 over ANV)
- Hotel notional sellout: **~$20.18M** (reference only, not in funding)
- Bank loan: **~$18.6M** at LTC 55%
- Mezz: **~$8.0M** at 14% USD
- Dev equity: **~$12.6M**
- Y10 Hotel EBITDA: **~$6.4M** (post-Meliá management + franchise fees)
- Y10 Terminal value: **~$64M** (~10× EBITDA)
- Equity gap (post bank fees): **~$11.8M**
- Honduras bank fees: **~$1.12M**

---

## Anti-Patterns

- Never cost terraces in construction — they are revenue items only
- Never use float for money — use Decimal or Excel formulas
- Never Python-edit while Excel has the file open
- Never assume an input value — always ask Jorge
- Never add Source/Notes columns or light blue fills
- Never use broad `<t>.*?</t>` regex in XML editing
- Never treat `t="inlineStr"` files as corrupt — they are valid
