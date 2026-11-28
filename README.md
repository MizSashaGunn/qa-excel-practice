# QA Excel Practice

A free Excel workbook for practising the skills QA Analyst job ads ask for, on made-up call-centre data. Every exercise checks itself.

**Download page:** https://mizsashagunn.github.io/qa-excel-practice/

## What's inside `qa-excel-practice.xlsx`

| Sheet | What you do |
|---|---|
| **Start here** | How it works, and how to confirm the workbook is healthy |
| **Exercises** | 10 QA questions. Type a formula in the yellow cell, and the Check column says "Correct". Covers `COUNTA`, `COUNTIF`, `COUNTIFS`, `AVERAGE`, `AVERAGEIFS`, `XLOOKUP` or `INDEX`/`MATCH`, `COUNT`, and a pivot table. |
| **Weekly trend** | Fill in 12 weekly pass rates, then build a chart that tells the story |
| **Calls**, **Agents** | The data, as Excel tables (720 calls, 30 agents) |
| **Answer key** | Every formula, plus a health check that compares each formula's result with the correct answer worked out separately |
| **Power BI guide** | Nine steps to a small QA dashboard in Power BI Desktop |

`calls.csv` and `agents.csv` hold the same data for Power BI or any other tool.

## The data

It's the same made-up data as the [QA SQL Lab](https://mizsashagunn.github.io/qa-sql-lab/), generated from the same seed, so answers match across both. **Everything is invented.** Agents are ID numbers only, with no names and no real customers.

## How it was built and checked

`build/build-workbook.mjs` writes the workbook directly as Office Open XML with Node.js, with no libraries, and `build/data.mjs` generates the data. To rebuild:

```
node build/build-workbook.mjs
```

Before publishing, the finished file was unzipped, every XML part was confirmed valid, and all 22 answer formulas were evaluated against the data inside the file. Each matched the expected answer. The workbook's own health check repeats that test in Excel.

## Works in

Excel for the web (free with a Microsoft account), Excel 365, and Excel 2019 or later. `XLOOKUP` needs Excel 365 or the web version, and the hints show `INDEX`/`MATCH` for older versions.

## Privacy

The download page saves nothing and has no cookies, analytics or tracking. The workbook contains only made-up data. The live site is hosted on GitHub Pages, and GitHub may log visitors' IP addresses for security. See the [GitHub Privacy Statement](https://docs.github.com/en/site-policy/privacy-policies/github-general-privacy-statement).

## Credits

Made by Sasha Gunn. Built with [Claude](https://claude.ai). Released under the [MIT License](LICENSE).

Excel and Power BI are trademarks of Microsoft. This is an independent learning project, not affiliated with or endorsed by Microsoft.
