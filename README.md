# Chengdu–Chongqing Computing Market: Opportunity Scoring & Customer Gap Analysis

A reproducible Python pipeline that combines regional industry-market data with a company's
customer roster to answer one question: **which industries have large market opportunity but
insufficient customer coverage?**

Built as a summer internship project analysing the high-performance computing (HPC) / scientific
computing market across the Chengdu–Chongqing economic zone in Southwest China.

---

## The problem

Two datasets existed side by side, and neither answered the question alone:

| Dataset | What it tells you | What it can't tell you |
|---|---|---|
| Industry market data (8 industries × 2 cities) | Which industries are large and growing | Whether we have any presence there |
| Customer roster (423 usage records) | Where our customers are | Whether those markets are worth investing in |

The pipeline puts both on a common scale and computes a **Market Gap** per industry.

---

## Pipeline

```
Raw Data ──► Industry-level values ──► 0–100 scores ──► Opportunity Score ─┐
                                                                           ├──► Market Gap
Customer roster ──► dedupe ──► industry classification ──► Customer Share ─┘
```

```
Market Gap = Opportunity Share (%) − Customer Share (%)

  positive → large opportunity, under-covered
  negative → already saturated / over-covered
```

### Stage 1 — Market data to a comparable industry score

Each industry is scored on five indicators, min–max normalised to 0–100, then weighted:

| Indicator | Weight | Measures |
|---|---|---|
| Computing Relevance | 30% | Does this industry actually consume HPC/simulation? |
| Market Size | 25% | How large is the industry |
| Growth | 20% | Is it expanding |
| Industry Scale | 15% | How many addressable firms |
| Local Presence | 10% | Policy-tier standing in the two cities |

> **Note:** the indicator set and weights are **analyst-defined, not data-derived.** The indicator
> framework was inherited from the project's original spreadsheet; the weights are a business
> judgement. They are documented here so a reader can substitute their own.

### Stage 2 — Customer records to real customer counts

423 raw records → **124 unique organisations** in-region. One record ≠ one customer: a single
organisation with multiple user accounts appears many times (the largest accounted for 62 records
on its own). Counting records instead of organisations overstates coverage by roughly 3×.

### Stage 3 — Classifying customers into the same industries

Exact mapping from the roster's own `industry` field (56 distinct values, fully enumerated with an
assertion guard), with keyword fallback **only** where that field is missing or unmapped.

### Stage 4 — Subtract

Both sides are converted to a percentage share of their respective totals, then subtracted.

---

## Engineering decisions worth reading

These are the parts that changed the answer, not just the code style.

### Missing data is not zero

The single most consequential rule in the pipeline. If an industry has no market-size figure, it
does **not** score 0 — it is excluded from that indicator's ranking, and the remaining weights are
renormalised to 100%:

```python
def opportunity_score(row, weights):
    num = den = 0.0
    for col, w in weights.items():
        if pd.notna(row[col]):        # N/A does not participate
            num += row[col] * w
            den += w
    return num / den if den else np.nan   # weights renormalised implicitly
```

Treating missing as zero penalises an industry for the analyst's failure to find a source, not for
any property of the industry itself.

### Parsing values that aren't clean numbers

Source figures from government statistical bulletins arrive as `>12000`, `～1000`, `约1193亿元`,
`1.34万亿`. `pd.to_numeric(errors="coerce")` silently turns every one of these into `NaN` — and
naively stripping the `>` changes what the figure means.

The parser returns a triple `(value, qualifier, magnitude_word)`:

| Qualifier | Trigger | Interpretation |
|---|---|---|
| `exact` | plain number | Use as-is |
| `at_least` | `>`, `≥`, `超过`, `以上` | Lower bound — conservative, may understate |
| `approx` | `~`, `～`, `约`, `左右` | Approximation — flagged as an estimate downstream |

Magnitude words (`万亿`/`千亿`/`百亿`/`亿`/`万`) are converted to a single canonical unit. The
qualifier is carried into the output tables so a reader can see which figures are bounds rather
than measurements. A 14-case self-test guards the parser and aborts the run on regression.

### Organisation-name normalisation before deduplication

Names in the roster carry contaminating text — contact names, dates, negotiation notes,
trailing whitespace, embedded newlines. Chinese company names contain no internal spaces, so the
first whitespace character is a reliable cut point:

```python
if re.search(r"[一-鿿]", s):
    s = re.split(r"\s+", s)[0]
```

Followed by a reviewed alias table for genuine variants (a missing character in an official name,
a subsidiary vs parent listing). Near-duplicate pairs are surfaced via `difflib` at a 0.86
similarity threshold for **human review** — never merged automatically. Pairs confirmed as distinct
companies are recorded so they stop being flagged on re-runs.

### Ratio scaling vs min–max, chosen per indicator

Computing Relevance is sourced from published per-sector scientific-computing market sizes. These
are ratio-scale data with a true zero, so they are scaled as `value / max × 100` rather than
min–max. Min–max would force the smallest sector to 0 — asserting it has *no* computing relevance,
which directly contradicts the source. The other three quantitative indicators use min–max as
originally specified. The inconsistency is deliberate and documented.

### Guarding the arithmetic

Every stage asserts its own invariants — shares sum to 100%, gaps sum to 0, no industry that lacks
source data emerges with a computed value, no score falls outside 0–100. Assertions run **before**
rounding; rounding to two decimals first will break an exact-sum check.

---

## Robustness

The ranking was stress-tested three ways. It did not move under any of them:

| Test | What changed | Result |
|---|---|---|
| Scoring method | Two indicators moved from a constant 5/5 to differentiated, sourced scores | Identical ranking |
| Sample-size exclusion | An industry with a single in-region customer removed | Identical ranking |
| Customer definition | 17 channel/peer organisations (cloud providers, simulation-software vendors) removed — total dropped 113 → 96 | Identical ranking (Spearman = 1.00) |

The third is the important one. Classifying cloud providers as "customers" is genuinely arguable;
showing the conclusion survives either choice removes the argument from the table.

---

## Repository layout

```
build_analysis.py           Stage 1 — parse raw market data, score 7 industries
build_customer_gap.py       Stages 2–4 — clean, dedupe, classify, compute Market Gap
rescore_v2.py               Re-score two indicators against published sources
sensitivity_test.py         Customer-definition sensitivity test
make_report.js              Generate the written report (docx)
make_deck.js                Generate the presentation (pptx)
```

Each Python script is written in numbered, independently verifiable steps that print a checkpoint
as they pass, so a failure localises immediately instead of surfacing as a wrong number at the end.

---

## Running it

```bash
pip install pandas numpy openpyxl
python build_analysis.py        # → *_scored.xlsx
python build_customer_gap.py    # → *_Market_Gap.xlsx
python rescore_v2.py            # → *_Scoring_v2.xlsx
python sensitivity_test.py      # → *_Sensitivity_Test.xlsx
```

Report and deck generation additionally require Node with `docx` and `pptxgenjs`.

Each script writes a multi-sheet workbook containing the result, the full working detail, and a
methodology sheet stating every rule applied.

---

## Data availability

**The source datasets are not included in this repository.** The customer roster is proprietary,
and the market data workbook contains internal working notes. The scripts document the expected
schema:

- **Market data** — long format: `Industry`, `Region`, `Variable`, `Value`, `Unit`, `Year`,
  `Data Definition`, `Source`, `URL`
- **Customer roster** — one row per usage record: organisation name, province, city, industry
  label, computing direction, free-text notes

Market figures were sourced from municipal statistics bureaux and government planning documents,
each cited by name and URL in the raw data sheet.

---

## Limitations

- **Geographic imbalance.** In-region records skew heavily toward one of the two cities, so
  "regional coverage" is closer to single-city coverage in practice.
- **Small-sample industries.** Several industries have low single-digit customer counts, where one
  additional customer moves the share materially. The *ordering* is robust; the individual
  magnitudes should not be over-read.
- **Definitional inconsistency between cities.** The two municipalities publish under different
  statistical definitions (revenue vs output value), so summed regional figures carry definitional
  error.
- **Mixed reporting years.** Market-size figures span multiple years depending on the most recent
  available official publication.
- **Weights are unvalidated.** The five weights have no external source. A weight-sensitivity test
  is the natural next check and has not yet been run.

---

## License

Code released under the MIT License. The methodology documentation may be reused with attribution.
Source data is not included and is not licensed for redistribution.
