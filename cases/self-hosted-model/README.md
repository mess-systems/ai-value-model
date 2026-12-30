[Русский — решение для финансового директора](README.ru.md) | [Workbook](self-hosted-model.xlsx) | [Inputs](inputs.yaml)

# Office work on a rented GPU or through an API

**Example data for fictional mess.systems.** At 20,000 tasks/month the API leads with $61,860 in 36-month net present value (NPV) over manual work. Test unattended completions first. The [OCC-4B benchmark](https://mess.systems/ru/blog/occ-4b-local-subagent-2026/#a100) measured synthetic tasks in instruct mode with vLLM 0.35.0, BF16 and 35 GB allocated on one A100. Timing includes the network. The 30/30 extraction and 42/42 answer-or-handover scores cannot establish business completion rates. Missing fields could trigger invented values.

[Lambda](https://lambda.com/pricing) lists one NVIDIA A100 SXM 40 GB at $1.99/hour. [OpenAI](https://developers.openai.com/api/docs/pricing) lists GPT-6 Luna Standard at $0.10 input and $0.50 output per million uncached short-context text tokens. Both checked 2026-12-30. These are price references. Replace them with comparable quotes.

## Reading the workbook

- Edit yellow cells on **Inputs**. **Work** uses the 16-parallel rows and divides aggregate output tokens/s by answer length. Peak requests/s equal monthly tasks × peak-hour share ÷ workdays ÷ 3,600. Adding short and long peak fractions after reserving headroom assumes linear sharing. Test mixed traffic, sustained runs and any thinking mode separately.
- **Fleet** reserves whole GPUs for the final peak from month one. All traffic fits the workday by assumption. Hybrid routes hard tasks before inference, at the same average mix. Quality, token counts and overhead are held equal pending a paired pilot. Utilisation is busy time divided by paid time. At fixed mix each fleet size has its own cheaper interval, above rent divided by API cost per task and through fleet capacity. If empty, scaling both bounds cannot create a crossover.
- **Cash flow** credits only the usable share of manual work avoided. A handover still needs full manual handling plus review. Unattended errors incur expected remediation. Adoption ramps linearly. **Results** discounts month-end flows, divides NPV by discounted AI costs excluding remediation for ROI, and measures payback on undiscounted cash. Unit costs exclude launch. **Sensitivity** changes one base driver at a time.

## Build from the repository root

Use the [main build prerequisites](../../README.md#build) and Python 3.9+. These commands leave the main example untouched.

```sh
python3 -m unittest discover -s cases/self-hosted-model
tools/build.sh --case self-hosted-model
```

For private figures, copy the example outside the checkout, replace its values, then run the last command below. Both paths must be outside the repository. Only the verified workbook goes into the output folder.

```sh
private=$(mktemp -d)
cp cases/self-hosted-model/inputs.yaml "$private/inputs.yaml"
# Edit the copy before running the calculation.
tools/build.sh --case self-hosted-model --inputs "$private/inputs.yaml" --output-dir "$private/report"
```
