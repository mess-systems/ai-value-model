# Contributing

Thanks for helping improve the AI value model. Every assumption and formula here should be traceable to a short, public rationale.

## Where to talk

| You have… | Use |
|---|---|
| A question, or a proposal to discuss first | An **Issue** |
| A change to a formula, a sheet or the methodology | A **pull request** with a short rationale |
| A new or corrected source | A pull request with the link |
| A typo or obviously broken link | A pull request directly |

## Changing the model

1. Change `data/inputs.yaml` (assumptions) or `tools/build_xlsx.py` (formulas and layout). Keep `tools/model.py` in step with any formula change.
2. Run `tools/build.sh`. It rebuilds the workbook, recalculates it in LibreOffice, verifies it against the Python model and exports `data/*.csv`. It must report `0 failures`.
3. Commit the YAML, the workbook, the CSV files and the tool changes together, so the diff shows what moved.
4. In the PR description, say what changed, why, the source, and how the example results changed (NPV by scenario).

One change per pull request. Example data stays fictional and marked as such. Do not add real company figures.
