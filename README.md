# SpreadsheetsPE — The "Pro Enough" Guide to Spreadsheets: From GridBuddy to Excel Power User

A friendly, zero-gatekeeping, deeply practical guide taking you from your very first cell in **GridBuddy** all the way to confident **Microsoft Excel**, **Google Sheets**, and **LibreOffice Calc** power-user modeling.

## Files in This Repository

- **[`pro-enough-spreadsheets-guide.md`](pro-enough-spreadsheets-guide.md)** — Full Markdown source (34 sections across 6 parts, 7 custom SVG figures, 7 Mermaid diagrams, hands-on exercises, and Appendices A–D).
- **[`pro-enough-spreadsheets-guide.html`](pro-enough-spreadsheets-guide.html)** — Standalone, offline, print-ready HTML handout (built via `build_guide.py` with all SVG figures and diagrams inlined).
- **[`pro-enough-spreadsheets-guide.pdf`](pro-enough-spreadsheets-guide.pdf)** — Ready-to-share Letter-size PDF version (built via `build_guide.py`).
- **[`figures/`](figures/)** — 7 custom vector SVG illustrations plus [`make_figures.py`](figures/make_figures.py) to regenerate them.
- **[`code/`](code/)** — Starter CSV datasets (`lemonade_sales_week1.csv`, `product_catalog.csv`, `expanded_orders_q1.csv`) for the Part 5 running project.

## What's Inside

1. **Part 1: Zero to Comfortable in GridBuddy** — Why spreadsheets are the world's most popular programming environment (90-second history from VisiCalc 1979 to GridBuddy 2026), cells/ranges/`GUIDE ME!` studio/5 starter templates, PEMDAS order of operations and the PEMDAS X-Ray, Drag-to-Fill and multi-sheet links (`=Supplies!B6`), all 42 Math/Geometry/Statistics functions (highlighting degree vs. radian trig), and live SVG charts & CSV export.
2. **Part 2: Graduating From GridBuddy to Excel, Google Sheets & LibreOffice Calc** — Honest app comparison, Relative/Absolute/Mixed cell references (`A1`, `$A$1`, `$A1`, `A$1` and `F4`), Structured Excel Tables (`Ctrl+T` / `Cmd+T` and `[@Qty]*[@UnitPrice]`), serial dates & silent text/CSV traps, conditional logic (`IF`, `IFS`, `AND`, `OR`, `IFERROR`, `IFNA`), and plural multi-criteria summaries (`SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `MAXIFS`, `MINIFS`).
3. **Part 3: Modern Excel Power-User Formulas** — Mastering `XLOOKUP` (exact, bracket match, fallback, and reading legacy `VLOOKUP`/`INDEX`/`MATCH`), Dynamic Arrays & Spill Ranges (`FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `#` spill operator, and fixing `#SPILL!`), pain-free text & date cleaning (`TRIM`, `TEXTSPLIT`, `TEXTJOIN`, `EOMONTH`, `NETWORKDAYS`), Named Ranges, `LET`, and `LAMBDA`, Conditional Formatting & Data Validation, and 12 essential keyboard shortcuts.
4. **Part 4: PivotTables, Power Query & Decision Modeling** — PivotTables, date grouping, Calculated Fields, and Slicers, repeatable Power Query CSV cleaning & Unpivot, What-If Analysis (Goal Seek & 2-variable Data Tables), Financial functions (`PMT`, `FV`, `PV`, `NPV`/`XNPV`, `IRR`/`XIRR`), bulletproof 3-layer model design & Formula Auditing, and knowing what comes next (Power Pivot/DAX, Python in Excel, VBA safety, and when to move to a real database).
5. **Part 5: Running Project — From GridBuddy Lemonade Stand to a Small-Business Operations Dashboard** — Six-stage hands-on walkthrough growing a 2-sheet weekend GridBuddy stand (`$117.00` sales, `$91.50` profit) into a 3-location Q1 operations workbook (`$2,675.25` revenue, `$1,973.80` gross profit, `73.78%` margin) with Structured Tables, `XLOOKUP`, Dynamic Arrays, PivotTable Slicers, and a Q2 break-even Goal Seek & sensitivity model.
6. **Part 6: Real-World Habits, Collaboration & Troubleshooting** — Version hygiene, sheet protection, clean PDF printouts, famous spreadsheet disasters to avoid, auditing AI-generated formulas safely, and a complete error-code diagnostic playbook mapping GridBuddy guardrails to every Excel/Sheets error (`#DIV/0!`, `#N/A`, `#VALUE!`, `#REF!`, `#NAME?`, `#SPILL!`, `#NUM!`, `#CALC!`).
7. **Appendix A:** The "Pro Enough" Spreadsheets Cheat Sheet (GridBuddy 42-function card + Excel/Sheets formula & shortcut reference).
8. **Appendix B:** Complete A–Z Glossary of spreadsheet terms.
9. **Appendix C:** Where to Learn More (GridBuddy + Zero to Hero Lesson Plan, official docs, ExcelJet, Leila Gharani, Chandoo, Ben Collins, LibreOffice Calc Guide, classic books).
10. **Appendix D:** Worked Answers to the Try It Yourself Exercises.

## Build

Regenerate the SVG figures and build the standalone HTML and PDF using the Pro Enough guides kit:

```bash
python3 figures/make_figures.py
~/Claude/pe-guides-kit/.venv/bin/python ~/Claude/pe-guides-kit/build_guide.py pro-enough-spreadsheets-guide.md
```

## Read It Online

The latest edition of this guide, and the rest of the series, is free at **[proenough.com/guides](https://proenough.com/guides/)**.

## Suggest a Change

Corrections and improvements are welcome. [Open an issue](../../issues/new/choose) to flag a mistake, or send a pull request that edits `pro-enough-spreadsheets-guide.md` (the HTML and PDF are rebuilt after merging). See [`CONTRIBUTING.md`](CONTRIBUTING.md) for the details.

## License

© 2026 Sam Posten, ProEnough LLC. Licensed under [CC BY-SA 4.0](https://creativecommons.org/licenses/by-sa/4.0/) (see [`LICENSE`](LICENSE)). You're free to read, print, share, and adapt it, including for classes and workshops, as long as you credit "Sam Posten, ProEnough LLC (proenough.com)" and share adapted versions under the same license.
