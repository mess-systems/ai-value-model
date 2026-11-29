# AGENTS.md: instructions for AI agents

This repository holds the mess.systems AI value model: a methodology (`README.ru.md`), a workbook (`ai-value-model.xlsx`), its inputs and computed data (`data/`) and build tools (`tools/`).

1. `data/inputs.yaml` is the source of truth. Do not edit `ai-value-model.xlsx` or `data/*.csv` by hand: change the YAML or `tools/build_xlsx.py`, then run `tools/build.sh`.
2. `tools/build.sh` must finish with `0 failures`. A red check is not bypassed.
3. All example numbers describe the fictional company mess.systems and stay marked as example data.
4. Every external fact (study result, price, rate, quote) needs a source link that opens. Versions, prices and rates are checked against the source at the time of change, never taken from memory.
5. Never: secrets, personal data, names of real employers or clients, internal hosts or IPs.
6. Changes go through a pull request; a human approves them.

## Scope
- Change only the paths named in the task. Shared files (`data/inputs.yaml`, `tools/`, `LICENSE`, `LICENSE-CODE`) are out of scope unless the task names them.
- If a check can only pass by editing out-of-scope files, stop and report instead of editing.
- Report every changed file outside the named paths in the final summary.
