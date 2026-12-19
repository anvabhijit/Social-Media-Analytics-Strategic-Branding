# Social Media Analytics for Strategic Branding

An Excel-based analytics project for evaluating social media engagement, platform and content performance, hashtag strategy, campaign budget efficiency and follower growth. Based on an original Internshala coursework project with a Tesla-themed social media brief. This is independent educational work, not a Tesla system or verified brand report.

> **Data provenance:** The original workbook contained source posts, weekly metrics, campaign budgets, pivot caches and a submission link. Because publication rights and the source's provenance cannot be verified, the original workbook remains in the private source archive. The public workbook uses fully fictional simulated records for June 3, 2024–May 18, 2025, generated with seed 42. Results are demonstrations, not actual platform or company analytics.

![Excel dashboard preview](assets/dashboard-preview.png)

## Open the analysis

Download or clone this repository and open **[Social-Media-Analytics.xlsx](workbook/Social-Media-Analytics.xlsx)** in Excel. The workbook includes seven worksheets, live calculations, three native editable charts, typed dates and fixed reporting ranges. It contains no external data connections, macros, credentials or real brand records.

| Sheet | What it contains |
|---|---|
| Dashboard | Linked KPIs; platform engagement/CTR and campaign budget efficiency charts |
| Content | Platform and format summaries, platform × format breakdown, top 10 posts by engagement rate |
| Campaigns | Campaign metadata, engagement, impressions and click efficiencies per planned budget |
| Hashtags | Normalized distinct post–hashtag bridge and per-tag summary |
| Trends | Follower roll-forward by platform, weekly totals, three-week moving average chart, peak week and R² |
| Weekly | Opening/closing followers, new followers, unfollows, ad spend, net growth and rolling averages |
| Posts | Clean post metrics, engagement, engagement rate, CTR and deterministic rank |

## Synthetic demonstration

| KPI | Result |
|---|---:|
| Valid posts | 300 |
| Platform-week observations | 200 |
| Campaigns | 4 |
| Impressions | 6,080,808 |
| Engagements | 237,112 |
| Weighted engagement rate | 3.90% |
| Clicks | 151,409 |
| Click-through rate | 2.49% |
| New followers | 121,008 |
| Unfollows | 39,675 |
| Net follower increase | 81,333 |
| Net growth relative to opening followers | 28.34% |

[Read the synthetic analysis and recommendations](reports/demo_analysis.md). Additional workbook trend preview:

![Excel weekly follower trends preview](assets/follower-trends-preview.png)

## Metric definitions

- **Engagements:** likes + shares + comments, excluding clicks.
- **Weighted engagement rate:** total engagements / total impressions; undefined if impressions are zero. This is not the arithmetic mean of individual post rates.
- **CTR:** clicks / impressions.
- **Top 10:** rank the individual post engagement rate, excluding posts with zero impressions; ties are broken by the fixed source order.
- **Hashtag performance:** count each normalized tag once per post. A post may have multiple tags, so hashtag totals are not additive. Mean engagements per post and weighted engagement rate measure different things.
- **Campaign budget efficiency:** engagements, impressions or clicks per unit of the planned campaign budget. This is not financial ROI or attributed return on actual ad spend.
- **Net follower growth:** (new followers − unfollows) / opening followers. Weekly follower balances are stocks and must not be summed across weeks; overall growth uses first opening and final closing balances and total net changes.
- **Three-week moving average:** three completed weekly observations, undefined for the first two weeks.
- **R²:** squared Pearson correlation between weekly total ad spend and gross new followers, a descriptive linear relationship only, not an estimate of causal ad-driven growth.

## Reproducibility

The workbook is immediately usable without Python or JavaScript. For the data generation and independent tests, use Python 3.10+:

```powershell
python scripts/generate_demo.py
python -m pip install -r requirements-dev.txt
python -m unittest discover -s tests -v
```

The generator validates the fictional facts, excludes one exact duplicate post and one post with invalid counts, normalizes hashtag tokens, and writes five CSV files plus typed workbook inputs and a JSON summary.

The workbook authoring source is included in [scripts/build_workbook.mjs](scripts/build_workbook.mjs). It requires a Node.js environment that already has the `@oai/artifact-tool` spreadsheet library available. This is an optional build implementation, not a prerequisite for using the XLSX; the data generator runs independently. To regenerate the workbook in such a compatible runtime:

```powershell
node scripts/build_workbook.mjs
```

The authoring script takes optional repository and output directory arguments. It exports the workbook and workbook-rendered previews; the published workbook also has the workbook print/style defaults applied. The development requirements are only for **read-only verification** of the finished XLSX.

### Updating the workbook

The published workbook is a fixed synthetic period with validated row ranges. Edit existing numeric post metrics or campaign budgets to recalculate linked outputs. Do not sort, insert or delete source rows, modify post identity/tags, or add campaigns/weeks without regenerating the model: the fixed bridge uses direct links to post records and the three-week calculations depend on chronological platform grouping. Use the generator and builder for a new structural dataset. Zero denominator rates show `n.a.`.

## Original work and improvements

The original workbook used Excel formulas, PivotTables and charts, including six analytical tasks. The public workbook recreates those analyses with formula-driven summary tables rather than native PivotTables, preserving traceable calculations without publishing the source workbook or its pivot caches. The original analysis report is preserved as a [redacted historical transcription](archive/original_report_redacted.md); the submission video link was removed and the historical claims are not presented as demo results.

Corrections include net follower growth rather than gross new-followers growth, weighted engagement rates, one distinct hashtag per post, valid zero-denominator handling, full-window rolling averages, and explicit budget efficiency rather than unsupported ROI. The new period, planned budgets, and simulated outcomes differ from the original source data. No live data is pulled from any social platform.

## Validation

- Six Python tests passed, including saved workbook formula caches and chart count.
- All seven worksheets visually reviewed via workbook renders; three native editable charts exported.
- Formula scan found no cached Excel errors; workbook formula and style checks passed.
- An edited source metric recalculated the expected dashboard value without changing follower totals. A temporary zero-impression input returned `n.a.`; original figures were restored.

The workbook was exported and reopened for read-only validation. Microsoft Excel Desktop itself was not available for live interactive testing. No actual campaign impact, audience identity, customer retention or causal advertising effect is measured; this is an educational synthetic demonstration.

## Repository structure

```text
workbook/        Main Excel workbook
assets/          Workbook-generated previews
data/            Synthetic inputs, clean tables, validation summary
scripts/         Data generator and workbook build source
tests/           Data, KPI and exported-workbook verification
archive/         Redacted original coursework report text
reports/         Revised demonstration findings
```
