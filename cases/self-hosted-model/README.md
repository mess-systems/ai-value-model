[Русский — решение для финансового директора](README.ru.md) | [Workbook](self-hosted-model.xlsx) | [Inputs](inputs.yaml)

# Office work on a rented GPU or through an API

**Fictional example.** The company, task volumes and labour costs are invented. Do not use these results to make a real company's decision. At 20,000 tasks/month, API-only leads the base case with $61,860 in 36-month net present value (NPV) over manual work. Check data requirements first. The API provider receives documents. With a rented GPU the company runs the model on the provider's server. Equal quality and operating overhead are assumptions. Hosting may require more staff time.

The [OCC-4B test on one A100](https://mess.systems/ru/blog/occ-4b-local-subagent-2026/#a100) used synthetic data, instruct mode, vLLM 0.35.0, BF16 and 35 GB allocated. With 300-token answers, short prompts at 16 parallel requests produced 937 output tokens/s and a 2.3 s first-token p95 including network time. Long prompts at 8 produced 212 tokens/s and 8.2 s p95. At 16, long prompts missed the 10 s agent target (14.6 s). Test scores cannot establish unattended completion rates.

[Lambda](https://lambda.com/pricing) lists one NVIDIA A100 SXM 40 GB at $1.99/hour. [OpenAI](https://developers.openai.com/api/docs/pricing) lists GPT-6 Luna Standard at $0.10 input and $0.50 output per million uncached short-context text tokens. Both checked 2026-12-30. These are price references. Replace them with comparable quotes.

## Reading the workbook

- Edit yellow cells on **Inputs**. **Work** divides aggregate output tokens/s by answer length. Peak requests/s equal monthly tasks × peak-hour share ÷ workdays ÷ 3,600. Adding short and long peak fractions after reserving headroom assumes linear sharing. Test mixed traffic, sustained runs and any thinking mode separately.
- **Fleet** reserves whole GPUs from month one for the final peak. Hybrid routes hard tasks before inference at the same average mix. Utilisation is busy time divided by paid time. With working-hours rental the monthly bill beats API-only at 326,900–354,614 tasks for one GPU and 653,799–709,228 for two.
- **Base NPV never favours hosting at this mix.** Six months of gradual adoption means one GPU needs 355,526 tasks/month to win but can serve only 354,614. Two need 711,051 but can serve only 709,228. Rent and capacity scale together, so the gap persists for every fleet size. Always-on rental cannot win either. The optimistic four-month ramp allows a one-GPU NPV win at 343,603–354,614.
- **Cash flow** credits only the usable share of manual work avoided. A handover still needs full manual handling plus review. Unattended errors incur expected remediation. Adoption ramps linearly. **Results** discounts month-end flows, divides NPV by discounted AI costs excluding remediation for ROI, and measures payback on undiscounted cash. Unit costs exclude launch. **Sensitivity** changes one base driver at a time.
- **Results** shows the joint API pilot threshold. Scaling the base rates by 86.77% gives zero NPV at about 39.05% unattended support, 52.06% document extraction and 30.37% employee requests. If the rates move independently, update each input and recalculate. Expand only with positive NPV and no critical errors.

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
