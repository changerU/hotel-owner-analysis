![Hotel Owner Analysis](assets/cover.png)

[中文](README.md) · [Walkthrough in Chinese](assets/walkthrough.mp4) · [Sample workbook](example.xlsx) · [Feedback](docs/feedback.md)

# Hotel Owner Analysis

Revenue beat budget by **CNY 50,000**. Gross operating profit (GOP) fell short by **CNY 40,000**. What should the hotel owner ask at the next review?

This Python toolkit and optional AI skill help hotel owners, asset managers and finance teams trace operating variances, check management fees and prepare evidence requests. The scripts run locally. The guides and generated reports are primarily in Chinese. All examples use fictional data.

## Try the monthly case

Extract the full project and open a terminal in the folder containing `SKILL.md`. Python 3.12 is recommended.

```shell
python -m pip install -r requirements.txt
python -X utf8 mapped.py demo/alternate.csv profiles/month.json
```

Expect actual GOP of CNY 530,000 against a budget of CNY 570,000. The [input](demo/alternate.csv) uses units of CNY 10,000 and negative costs. The [mapping](profiles/month.json) converts amounts to yuan and groups repairs and promotion into other expenses. Repairs rose from CNY 40,000 to CNY 100,000 while promotion stayed flat. Ask for work orders and acceptance dates before drawing conclusions. [Full output](demo/alternate.md)

## Pick a workflow

| Input | Command | Review |
|---|---|---|
| Standard monthly P&L | `python analyze.py example.xlsx` | Budget and prior-year variances |
| One year across 12 columns | `python scan.py year.xlsx` | Outliers and source cells |
| One workbook per month | `python periods.py months.zip` | Cumulative checks and quarterly trends |
| Monthly data plus supporting files | `python reconcile.py months.zip evidence.zip` | Expense allocations and fees |
| Annual fee and performance inputs | `python annual.py demo/annual.json` | Claims, accruals, payments and scorecards |

The year and ZIP filenames are placeholders. See the [input guide](docs/guide.md) before using private data. Each run covers one property. Mapping supports flat headers. The two-ZIP workflow expects three departments, specific worksheets and a supported contract structure.

## Use the skill

Keep the whole folder together in the skills directory specified by your client. A client with Python execution can run the scripts. Otherwise ask it to disclose which calculations it performed manually.

> Review demo/evidence.md and demo/annual.json. Separate the fee claimed, accrued and paid. Explain whether overpayment is established. List three documents the owner should request.

[Example meeting brief](demo/meeting.md) · [Test and release notes](RELEASE.md)

Keep real hotel files outside this repository. Check how your AI client handles attachments. The tools assist review and do not authorize payments or issue audit or legal opinions.

**v1.0.0-rc.1** · The [MIT draft](MIT-DRAFT.md) is pending rights-holder approval. No open-source license has been granted.
