# Inclusive Digital KPR: Predicting Informal-Sector Mortgage Credit Risk

**Individual Project: Introduction to Data Science for Economists**

[![Open In Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/Maeckyy/Individual-Project/blob/main/Inclusive_Digital_KPR_Colab.ipynb)

Can digital-footprint data (e-wallet flows, bill payments, ride-hailing ratings, QRIS sales) replace the payslip in Indonesian mortgage (KPR) underwriting for the **85.7 million informal workers** (57.9% of employment, BPS Aug-2026)?

![Cover slide](deck/preview/slide-01.png)

## Presentation

* **[Download the PowerPoint deck (20 slides, with speaker notes)](deck/Inclusive_Digital_KPR.pptx)**
* **[View the slides in your browser (PDF)](deck/Inclusive_Digital_KPR.pdf)**
* **[Run the full analysis in Google Colab](https://colab.research.google.com/github/Maeckyy/Individual-Project/blob/main/Inclusive_Digital_KPR_Colab.ipynb)** (~1–2 min)
* **[Build the dataset from its sources in Google Colab](https://colab.research.google.com/github/Maeckyy/Individual-Project/blob/main/Inclusive_Digital_KPR_Sources_Colab.ipynb)**: documents every source and parameter, generates the data, checks it matches the CSV files, then runs the same analysis

| | |
|---|---|
| ![Background](deck/preview/slide-03.png) | ![Model comparison](deck/preview/slide-13.png) |
| ![Economic evaluation](deck/preview/slide-16.png) | ![Prediction](deck/preview/slide-17.png) |

## Key results (test set, n = 1,500)

| Model | CV AUC | Test AUC [95% CI] | KS | PR-AUC | Brier | Profit (Rp bn) |
|---|---|---|---|---|---|---|
| **Logistic Regression** | **0.793** | **0.814** [0.78–0.85] | **0.485** | **0.494** | **0.083** | 12.03 |
| Gradient Boosting | 0.782 | 0.801 [0.76–0.84] | 0.463 | 0.477 | 0.084 | **12.04** |
| MLP Neural Net | 0.777 | 0.800 [0.76–0.84] | 0.469 | 0.477 | 0.084 | 11.64 |
| Random Forest | 0.781 | 0.785 [0.74–0.82] | 0.463 | 0.445 | 0.088 | 11.44 |
| Decision Tree | 0.741 | 0.766 [0.73–0.80] | 0.458 | 0.315 | 0.093 | 11.04 |
| *Traditional bank rule* | – | – | – | – | – | 7.37 |

* **Digital data matters:** the same Logistic Regression gets AUC 0.668 with traditional data only and 0.814 with the digital footprint added.
* **Economics:** at the profit-maximising cut-off (PD < 0.235), the model approves 86.4% of applicants with 6.8% default, against 71.7% approved and 9.6% default under the rule "no bad SLIK and declared DTI ≤ 30%".
* **Forecast (2027 cohort, n = 2,000, drifted):** AUC holds at 0.804. At the rule's own risk level the model approves 90.4% of applicants, against the rule's 73.3% (**+17 pp**).
* **Best model:** Logistic Regression. Its AUC lead over Gradient Boosting is not statistically significant (bootstrap 95% CI [−0.006, 0.034]). It wins on calibration, stability and explainability.

## Repository

```
data/                       kpr_informal_digital.csv (6,000) · new_applicants_2027.csv (2,000)
src/generate_data.py        calibrated synthetic data generator (all assumptions documented)
src/analysis.py             EDA → 5 models → evaluation → prediction & forecast
Inclusive_Digital_KPR_Colab.ipynb  Colab notebook: full analysis, step by step
Inclusive_Digital_KPR_Sources_Colab.ipynb  Colab notebook: sources → data generation → analysis
Inclusive_Digital_KPR.ipynb notebook version of the full pipeline
figures/                    all charts (PNG)
outputs/                    model_comparison.csv, results.json, importance, fairness
deck/                       presentation (.pptx + PDF), slide previews, generator & artwork
```

## Reproduce

```bash
pip install -r requirements.txt
python src/generate_data.py && python src/generate_data.py --cohort
python src/analysis.py        # ~4–5 min on a laptop CPU
```

## About the data

Real alternative credit data is personal data protected under **UU PDP No. 27/2022**, so this project uses a **calibrated synthetic dataset**. Its parameters are anchored to BPS Sakernas (occupation mix), BPS income statistics, FLPP/Kepmen PKP 2026 loan terms (5% fixed, DP 0–20%, tenor up to 40 yrs, regional price caps) and the data families allowed by **POJK 29/2024 on Alternative Credit Scoring**. The default outcome (90+ DPD within 24 months) comes from a structural risk model with thresholds, interactions and unobserved shocks. Results show how the method behaves; they are not estimates from real loan books.

## Sources
BPS (Aug 2026 labour force; Statistik Perumahan 2026) · OJK–LPS–BPS SNLIK 2026 · OJK POJK 29/2024 · Kepmen PKP 1722/2026 · BP Tapera × GoTo 0% DP KPR (Jul 2026).
