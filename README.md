# UK SME Cyber Insurance: Market Entry Case

**Question:** Should a mid-size UK insurer launch a standalone cyber insurance product for small and medium-sized businesses?

**Answer:** Enter through a partnership with a specialist rather than building in-house. The market is large but under-bought, and a new entrant's realistic share is small.

![Summary tab](images/summary.png)

## Key findings
- **£1.3bn addressable market**, but only **£165m (13%)** is written today: the gap is take-up, not supply.
- **~776,000 employing SMEs** have no cyber cover; ~334,000 of them were breached or attacked in the last year.
- The bottom-up estimate lands at **74%** of a top-down cross-check from claims data: same order of magnitude.
- A new entrant writes **£1.3m / £5.5m / £15.4m** of premium by 2031 (low / base / high scenario).

## Method
1. **Bottom-up:** UK businesses by size (DBIST Business Population Estimates 2026) × standalone cyber take-up (DSIT Cyber Security Breaches Survey 2025/26) × average premium.
2. **Top-down check:** UK cyber claims paid ÷ loss ratio × SME share.
3. **Five-year outlook:** take-up growth, premium change, and the entrant's ramp-up to its target share.
4. **Sensitivity and scenarios:** a share × reach grid, plus Base, Low and High cases.

## Automation (VBA)
[`vba/ScenarioTools.bas`](vba/ScenarioTools.bas): apply a scenario, run all scenarios and record the results (restoring inputs afterwards, even on error), and export a dated PDF summary. Built on named ranges so it survives layout changes.

## Files
| File | Contents |
|---|---|
| `UK_SME_Cyber_Market_Sizing.xlsm` | The model (enable macros to use the buttons) |
| `outputs/SME_Cyber_Market_Summary.pdf` | Summary, market size and outlook, for quick reading |
| `vba/ScenarioTools.bas` | VBA source |
| `images/summary.png` | Summary tab screenshot |

## Limitations
Average premiums are assumptions anchored on broker benchmarks; survey take-up rates carry sampling error; business counts are held flat. All sources are listed in the workbook's *Notes & sources* tab.
