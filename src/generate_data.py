"""
generate_data.py
----------------
Builds the "Informal-Sector Digital-Footprint Mortgage (KPR) Applicant" dataset.

WHY SYNTHETIC?
Real alternative-data credit files (e-wallet flows, ride-hailing logs, QRIS
merchant records, telco top-ups) are personal data protected by Indonesia's
Personal Data Protection Law (UU PDP No. 27/2022) and are not publicly released.
We therefore generate a *calibrated synthetic* dataset whose marginal
distributions and policy parameters are anchored to published sources:

  * Occupation mix of informal workers  -> BPS Sakernas (57.9% of workers are informal, Aug-2026)
  * Income ranges                       -> BPS "Statistik Pendapatan" (informal net income)
  * Mortgage terms                      -> FLPP subsidised KPR: 5% fixed rate, DP from 1%
                                           (0% for Gojek partners, Jul-2026), tenor up to 40 yrs
  * House price caps by region          -> Kepmen PKP 2026 (Rp300m / 400m / 500m)
  * Alternative-data families           -> POJK 29/2024 on Alternative Credit Scoring
                                           (telco, utility, e-commerce data)

The default outcome (90+ days past due within 24 months) is produced by a
structural latent-risk model with non-linearities and interactions, plus
irreducible noise, so no model can reach perfect accuracy.

Run:  python src/generate_data.py           -> data/kpr_informal_digital.csv  (n = 6,000)
      python src/generate_data.py --cohort  -> data/new_applicants_2027.csv  (n = 2,000, drifted)
"""
import argparse
import numpy as np
import pandas as pd

OCCUPATIONS = ["UMKM trader", "Ride-hailing driver", "Online seller",
               "Freelancer", "Casual labourer"]
OCC_SHARE = [0.30, 0.22, 0.18, 0.15, 0.15]
# median monthly income (Rp million), volatility (CV) mean
OCC_INCOME = {"UMKM trader": 4.6, "Ride-hailing driver": 4.3, "Online seller": 4.9,
              "Freelancer": 6.0, "Casual labourer": 3.4}
OCC_CV = {"UMKM trader": 0.24, "Ride-hailing driver": 0.21, "Online seller": 0.33,
          "Freelancer": 0.40, "Casual labourer": 0.44}
REGIONS = ["Jabodetabek", "Other Java", "Outside Java"]
REG_SHARE = [0.30, 0.40, 0.30]
REG_PRICE = {"Jabodetabek": (235, 45, 500), "Other Java": (172, 30, 400),
             "Outside Java": (185, 35, 300)}  # (mean, sd, cap) Rp million


def annuity(principal, annual_rate, years):
    r = annual_rate / 12
    n = years * 12
    return principal * r / (1 - (1 + r) ** -n)


def generate(n=6000, seed=42, drift=False):
    rng = np.random.default_rng(seed)
    occ = rng.choice(OCCUPATIONS, n, p=OCC_SHARE)
    reg = rng.choice(REGIONS, n, p=REG_SHARE)

    age = np.clip(rng.normal(33, 6, n), 21, 50).round()
    dependents = np.clip(rng.poisson(1.5, n), 0, 5)
    married = rng.random(n) < 0.62

    med = np.array([OCC_INCOME[o] for o in occ])
    reg_mult = np.select([reg == "Jabodetabek", reg == "Other Java"], [1.20, 0.95], 1.0)
    income = np.exp(np.log(med * reg_mult) + rng.normal(0, 0.33, n))          # true income (Rp m)
    # self-declared income (no payslip) -> noisy and upward-biased
    declared_income = income * np.exp(rng.normal(0.10, 0.28, n))

    cv_mean = np.array([OCC_CV[o] for o in occ])
    income_cv = np.clip(rng.gamma(6, cv_mean / 6, n), 0.04, 1.2)              # e-wallet inflow volatility

    # ---------- alternative / digital footprint ----------
    active_days = np.clip(rng.normal(np.where(occ == "Casual labourer", 18, 23), 4, n), 4, 31).round()
    ewallet_txn = np.clip(rng.poisson(np.where(np.isin(occ, ["UMKM trader", "Online seller"]), 160, 70), n), 5, None)
    bill_ontime = np.clip(rng.beta(9, 1.6, n), 0.2, 1.0)                      # PLN / telco / BPJS on-time share
    paylater_util = np.clip(rng.beta(1.8, 4.5, n) + (0.06 if drift else 0), 0, 1)
    paylater_late = rng.poisson(0.2 + 2.2 * paylater_util ** 2 + 1.2 * (1 - bill_ontime), n)
    savings_ratio = np.clip(rng.beta(2, 8, n) * (1.3 - income_cv), 0, 0.9)
    risky_flag = rng.random(n) < (0.12 if drift else 0.10)
    risky_txn_share = np.where(risky_flag, np.clip(rng.exponential(0.08, n), 0.005, 0.6), 0.0)
    sim_tenure = np.clip(rng.gamma(3, 22, n), 3, 240).round()
    bpjs_tk = rng.random(n) < np.where(occ == "Ride-hailing driver", 0.55, 0.30)

    platform_tenure = np.clip(rng.gamma(2.5, 14, n), 1, 140).round().astype(float)
    platform_tenure[occ == "Casual labourer"] = np.nan
    platform_rating = np.clip(4.85 - rng.gamma(1.5, 0.12, n), 3.0, 5.0).round(2)
    platform_rating[np.isin(occ, ["UMKM trader", "Casual labourer"])] = np.nan
    qris_share = np.clip(rng.beta(3, 4, n), 0, 1).round(3)
    qris_share[~np.isin(occ, ["UMKM trader", "Online seller"])] = np.nan

    # ---------- traditional bureau data (SLIK OJK) ----------
    slik_has_history = rng.random(n) < 0.33
    slik_bad = slik_has_history & (rng.random(n) < 0.12)

    # ---------- loan terms (FLPP-style) ----------
    mu = np.array([REG_PRICE[r][0] for r in reg]); sd = np.array([REG_PRICE[r][1] for r in reg])
    cap = np.array([REG_PRICE[r][2] for r in reg])
    house_price = np.clip(rng.normal(mu, sd), 120, cap).round(1)
    dp_pct = np.clip(rng.choice([0.01, 0.05, 0.10, 0.15, 0.20], n, p=[0.45, 0.25, 0.17, 0.08, 0.05]), 0, 1)
    gojek0 = (occ == "Ride-hailing driver") & (rng.random(n) < 0.30)
    dp_pct = np.where(gojek0, 0.0, dp_pct)
    tenor = rng.choice([15, 20, 25, 30, 40], n, p=[0.12, 0.38, 0.20, 0.15, 0.15])
    loan_amount = (house_price * (1 - dp_pct)).round(1)
    installment = annuity(loan_amount, 0.05, tenor)                           # Rp m / month
    dti_true = installment / income
    dti_declared = installment / declared_income

    # ---------- structural default model ----------
    pt = np.nan_to_num(platform_tenure, nan=12.0)
    pr = np.nan_to_num(platform_rating, nan=4.6)
    z = (-2.62
         + 2.4 * (dti_true - 0.30) + 6.0 * np.maximum(dti_true - 0.40, 0)
         + 1.6 * income_cv + 4.5 * income_cv * np.maximum(dti_true - 0.25, 0)
         - 3.2 * (bill_ontime - 0.85) + 1.1 * (bill_ontime < 0.70)
         + 1.3 * paylater_util + 0.30 * np.minimum(paylater_late, 6)
         - 2.6 * savings_ratio
         + 5.5 * risky_txn_share + 0.35 * risky_flag
         - 0.35 * bpjs_tk
         - 0.25 * np.log1p(sim_tenure / 12)
         - 1.0 * (pr - 4.6) * (~np.isnan(platform_rating))
         - 0.018 * np.minimum(pt, 36)
         - 0.035 * (active_days - 21)
         + 0.12 * dependents + 0.0025 * (age - 35) ** 2
         + 0.30 * (dp_pct == 0) - 0.8 * (dp_pct - 0.05)
         + 0.008 * (tenor - 20)
         + 0.85 * slik_bad
         + np.where(occ == "Casual labourer", 0.25, 0) + np.where(occ == "Freelancer", 0.10, 0)
         + rng.normal(0, 0.55, n))                                            # unobserved shocks
    pd_true = 1 / (1 + np.exp(-z))
    default = (rng.random(n) < pd_true).astype(int)

    df = pd.DataFrame({
        "applicant_id": [f"{'N' if drift else 'A'}{i:05d}" for i in range(n)],
        "occupation": occ, "region": reg, "age": age.astype(int),
        "dependents": dependents, "married": married.astype(int),
        "declared_income_m": declared_income.round(2),
        "slik_has_history": slik_has_history.astype(int), "slik_bad_record": slik_bad.astype(int),
        "house_price_m": house_price, "dp_pct": dp_pct, "tenor_years": tenor,
        "loan_amount_m": loan_amount, "installment_m": installment.round(3),
        "dti_declared": dti_declared.round(3),
        # alternative data
        "ewallet_inflow_m": (income * np.exp(rng.normal(0, 0.08, n))).round(2),
        "income_volatility_cv": income_cv.round(3),
        "active_income_days": active_days.astype(int),
        "ewallet_txn_month": ewallet_txn,
        "bill_ontime_rate": bill_ontime.round(3),
        "paylater_utilization": paylater_util.round(3),
        "paylater_late_12m": paylater_late,
        "savings_ratio": savings_ratio.round(3),
        "risky_merchant_share": risky_txn_share.round(3),
        "sim_tenure_months": sim_tenure.astype(int),
        "bpjs_tk_member": bpjs_tk.astype(int),
        "platform_tenure_months": platform_tenure,
        "platform_rating": platform_rating,
        "qris_revenue_share": qris_share,
        "default_24m": default,
    })
    # 3% random missingness on some digital fields (data-pipeline gaps)
    for c in ["bill_ontime_rate", "savings_ratio", "sim_tenure_months", "ewallet_txn_month"]:
        df.loc[rng.random(n) < 0.03, c] = np.nan
    return df


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--cohort", action="store_true")
    a = ap.parse_args()
    if a.cohort:
        d = generate(2000, seed=2027, drift=True); d.to_csv("data/new_applicants_2027.csv", index=False)
    else:
        d = generate(6000, seed=42); d.to_csv("data/kpr_informal_digital.csv", index=False)
    print(d.shape, "default rate = %.3f" % d.default_24m.mean())
