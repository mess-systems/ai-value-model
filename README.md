**English** | [Русский](README.ru.md)

# mess.systems AI value model: NPV and ROI of an AI initiative

An open template for estimating the business value of an AI initiative in a company: AI agents and assistants in software development and business processes. It turns assumptions into a monthly cash flow and gives NPV, ROI, IRR, payback and sensitivity for pessimistic, base and optimistic scenarios, side by side.

The methodology (how to count, where to start, formulas, a worked example and sources) is in Russian for now: [README.ru.md](README.ru.md).

> **Example data.** The numbers in the workbook describe mess.systems, a fictional software company that builds and sells x, a SaaS product. The company and all figures are invented for illustration. Replace them with your own estimates and measurements.

## What is inside

| Path | What |
|---|---|
| `ai-value-model.xlsx` | Workbook with live Excel formulas: Inputs, Drivers, Costs, Benefits, Side effects, Cash flow, Results, Sensitivity, Measurement log |
| `data/inputs.yaml` | All assumptions by scenario; the source of truth for the workbook |
| `data/*.csv` | Computed values of each sheet, so model changes show up in diffs |
| `tools/` | Build, recalculation, verification and export scripts |

Type numbers only into the yellow cells on `Inputs`; everything else recalculates.

[Office work on a rented GPU or through an API](cases/self-hosted-model/README.md) compares four options using measured OCC-4B throughput.

## What the model covers

- Costs: tokens, licences, infrastructure, implementation, training, evals and observability, security, platform operation, the rollout dip.
- Benefits: freed engineering capacity (only the share that becomes valuable work), savings in a business process, extra margin checked by proxy metrics.
- Side effects: maintenance tax on AI-assisted output, incidents and rework, attrition, dependency on token prices.
- Measurement: a log that compares each measured value with the model and records the decision.

The model makes assumptions explicit; it does not predict the future. Measure the approach, never rate teams or people.

## Build

Requirements: Python 3 with `openpyxl` and `PyYAML`, LibreOffice (`soffice`) for headless recalculation.

```bash
tools/build.sh   # data/inputs.yaml -> ai-value-model.xlsx -> recalculate -> verify against tools/model.py -> data/*.csv
```

`tools/verify.py` recomputes every scenario, the monthly net cash flow and all sensitivity tables in pure Python and fails on any mismatch or formula error.

## Acknowledgements

The idea of a scenario NPV model with explicit assumptions comes from James Shore's series on assessing AI's impact on software development (2026), starting with [Assessing AI's Impact: Notes for Your CFO](https://www.jamesshore.com/v2/blog/2026/assessing-ai-impact-notes-for-your-cfo). Other sources are listed in [README.ru.md](README.ru.md#источники).

## License

Text, workbook and data are licensed under [CC BY 4.0](LICENSE). Code in `tools/` is licensed under [Apache-2.0](LICENSE-CODE). Attribution: "mess.systems AI value model (https://github.com/mess-systems/ai-value-model), CC BY 4.0".
