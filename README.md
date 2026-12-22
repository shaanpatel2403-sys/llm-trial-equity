# Sociodemographic characteristics of participants in randomized trials of large language models

Data and code for a cross-sectional study of 86 randomized trials of large language models in clinical medicine.

## Contents

| Path | Description |
|---|---|
| `data/trial_data.xlsx` | Coded data: `Included` (86 trials), `Outside_clinical_medicine` (47 trials meeting the other criteria, used in the sensitivity analysis), `Codebook` |
| `code/analysis.py` | Computes every number in the paper |
| `code/figures.py` | Draws Figures 1 and 2 and eFigures 1 and 2 |
| `results/` | Output of the two scripts |

## Reproduce

```
pip install -r requirements.txt
cd code
python analysis.py ../data/trial_data.xlsx ../results/numbers.json
python figures.py ../results/numbers.json ../data/trial_data.xlsx ../results
```

Proportions use Wilson 95% CIs; group comparisons use the Fisher exact test and exact Cochran-Armitage tests for trend.

## Citation

Patel S, Nischal SA, Patel NK. Sociodemographic characteristics of participants in randomized trials of large language models. Manuscript under review.
