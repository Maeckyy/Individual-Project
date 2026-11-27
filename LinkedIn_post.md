🏠 Can a digital footprint replace a payslip in a mortgage application?

57.9% of Indonesian workers are informal: warung owners, ojol drivers, freelancers, casual labourers. That is 85.7 million people (BPS, Aug 2026). Most of them can't apply for a KPR (mortgage) because banks ask for a payslip and a credit history. They aren't necessarily risky borrowers. Banks just have no way to measure them.

For my individual project in Introduction to Data Science for Economists at [University], I asked whether alternative digital data can close that gap. OJK made this kind of data legal for credit scoring under POJK 29/2024.

📊 Data
I built a calibrated synthetic dataset of 6,000 informal KPR applicants with 30 variables. It covers e-wallet inflows, income volatility, on-time bill payments, paylater behaviour, ride-hailing rating, QRIS revenue share and FLPP loan terms. The parameters are anchored to BPS, OJK and FLPP rules. I used synthetic data because real alternative data is protected under UU PDP 27/2022.

🤖 The 5 models I compared
1️⃣ Logistic Regression: P(default) = 1 / (1 + e^−(β₀ + βᵀx)), with an L2 penalty λ‖β‖²
2️⃣ Decision Tree: picks the split that minimises Gini = 1 − Σ pₖ²
3️⃣ Random Forest: averages B bootstrapped trees, p̂(x) = (1/B) Σ T_b(x)
4️⃣ Gradient Boosting: Fₘ(x) = Fₘ₋₁(x) + η·hₘ(x), where each tree fits the negative gradient of the log-loss
5️⃣ MLP Neural Network: ŷ = σ(W₂·ReLU(W₁x + b₁) + b₂)

All five were tuned with 5-fold stratified cross-validation. I evaluated them on ROC-AUC, KS, PR-AUC and Brier score, plus an economist's metric: expected profit. The approval cut-off follows decision theory, approve if PD < G/(G+L), where G is the gain on a good loan and L is the loss given default.

🏆 Results
✅ Best model: Logistic Regression, with test AUC 0.814, KS 0.485 and the best calibration (Brier 0.083)
✅ Digital data raises AUC from 0.668 (traditional data only) to 0.814
✅ Compared with a typical bank rule, the model approves 86% of applicants instead of 72%, with a lower default rate (6.8% vs 9.6%) and 63% more expected profit
✅ On a forecast 2027 cohort, the model could approve 17 percentage points more informal households at the same risk level

🔬 Why did the simplest model win?
• Bias–variance: with only ~550 defaults to train on, the flexible models overfit. Regularised LR had the highest CV AUC (0.793 ± 0.015).
• The risk signal is mostly additive in log-odds. One engineered feature (DTI computed from verified e-wallet inflow) captures the main threshold effect.
• Its probabilities are the best calibrated, so they can be used directly for pricing and PSAK 71 provisioning.
• Its AUC lead over Gradient Boosting isn't statistically significant (bootstrap 95% CI [−0.006, 0.034]). So Occam's razor and regulatory explainability decide it.

⚠️ Next steps: recalibrating as the data drifts, auditing fairness (casual labourers are still under-served), testing on real data with a licensed PKA provider, and guarding against people gaming the digital signals.

💻 Code, data & notebook: https://github.com/Maeckyy/Individual-Project

Thank you to [Lecturer Name] for the guidance in this course.
@[University] #DataScience #MachineLearning #CreditScoring #FinancialInclusion #Fintech #Economics #Indonesia #KPR #AlternativeData
