# Benchmark: skill vs a naive one-shot script

Identical inputs and template, two producers, graded by the same objective checks.

> The baseline is a scripted proxy, not a live model run. Deltas show what the skill structurally guarantees, not a model-vs-model effect size. Wall time and timestamps vary between runs; all other numbers reproduce.

## Rubric (8 objective checks per case)

1. keep supplied template (theme/layout parts)
2. slides on template layouts
3. figures not distorted
4. no out-of-bounds shapes
5. per-page evidence present
6. numbers traced to source
7. no illegible text
8. self-audit clean (0 errors)

## Result

| metric | baseline (naive script) | skill |
|---|---|---|
| checks passed (avg over 3 cases) | 0.458 | 1.0 |
| cases that kept the supplied template | 0/3 | 3/3 |
| distorted figures (total) | 1 | 0 |
| per-page evidence coverage (avg) | 0.0 | 1.0 |
| manual steps to reproduce | 6 | 2 |

## Per case

| case | baseline | skill |
|---|---|---|
| caseA-short | 4/8 | 8/8 |
| caseB-medium | 4/8 | 8/8 |
| caseC-long | 3/8 | 8/8 |

## How to reproduce

```bash
python benchmarks/run_benchmark.py --out benchmarks
```

All numbers except wall time and timestamps reproduce identically.
