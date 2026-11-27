"""
analysis.py  -  EDA, 5 ML models, evaluation, prediction & forecast
Run from repo root:  python src/analysis.py
Outputs -> figures/*.png , outputs/*.csv|json
"""
import json, warnings
import numpy as np, pandas as pd
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from sklearn.model_selection import train_test_split, StratifiedKFold, RandomizedSearchCV, cross_val_score
from sklearn.compose import ColumnTransformer
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.impute import SimpleImputer
from sklearn.linear_model import LogisticRegression
from sklearn.tree import DecisionTreeClassifier
from sklearn.ensemble import RandomForestClassifier, HistGradientBoostingClassifier
from sklearn.neural_network import MLPClassifier
from sklearn.metrics import (roc_auc_score, average_precision_score, brier_score_loss, roc_curve,
                             precision_score, recall_score, f1_score, accuracy_score, confusion_matrix)
from sklearn.calibration import calibration_curve
from sklearn.inspection import permutation_importance, partial_dependence
warnings.filterwarnings("ignore")
SEED = 42

# ---------------- style ----------------
C = {"LogReg": "#257de0", "DecisionTree": "#f47230", "RandomForest": "#00b894",
     "GradBoost": "#6a4ce2", "MLP": "#ee7fac"}
INK, INK2, GRID = "#1d2433", "#5b6475", "#e6e8ec"
NAVY, TEAL, CORAL = "#14213d", "#00b894", "#ec4647"
plt.rcParams.update({"font.family": ["Inter", "DejaVu Sans"], "font.size": 11, "axes.edgecolor": "#c9ccd3",
                     "axes.labelcolor": INK2, "xtick.color": INK2, "ytick.color": INK2,
                     "axes.spines.top": False, "axes.spines.right": False, "axes.grid": True,
                     "grid.color": GRID, "grid.linewidth": 0.8, "axes.axisbelow": True,
                     "axes.titleweight": "semibold", "axes.titlesize": 13, "axes.titlecolor": INK,
                     "savefig.dpi": 200, "savefig.bbox": "tight", "figure.facecolor": "white"})
def save(fig, name): fig.savefig(f"figures/{name}.png"); plt.close(fig)

df = pd.read_csv("data/kpr_informal_digital.csv")
y = df["default_24m"]
OUT = {}

# =============== 1. EDA ===============
OUT["n"] = len(df); OUT["default_rate"] = round(y.mean(), 4)
OUT["missing_pct"] = (df.isna().mean() * 100).round(1)[lambda s: s > 0].to_dict()
df.describe().T.round(3).to_csv("outputs/descriptive_stats.csv")

# 1a default rate by occupation
g = df.groupby("occupation")["default_24m"].agg(["mean", "size"]).sort_values("mean")
fig, ax = plt.subplots(figsize=(6.4, 3.6))
cols = [CORAL if m == g["mean"].max() else "#9aa3b2" for m in g["mean"]]
ax.barh(g.index, g["mean"] * 100, color=cols, height=0.6)
for i, (m, s) in enumerate(zip(g["mean"], g["size"])):
    ax.text(m * 100 + 0.4, i, f"{m*100:.1f}%  (n={s:,})", va="center", fontsize=10, color=INK)
ax.axvline(y.mean() * 100, color=INK2, ls="--", lw=1); ax.text(y.mean()*100+0.3, -0.75, f"overall {y.mean()*100:.1f}%", fontsize=9, color=INK2)
ax.set_xlabel("Default rate within 24 months (%)"); ax.grid(axis="y", visible=False); ax.set_xlim(0, g["mean"].max()*100*1.45)
ax.set_title("Default rate by occupation", loc="left"); save(fig, "eda_default_by_occ")
OUT["default_by_occ"] = g["mean"].round(4).to_dict()

# 1b default rate by decile of key alt-data features
feats = [("dti_declared", "Debt-to-income (declared)"), ("income_volatility_cv", "Income volatility (CV)"),
         ("bill_ontime_rate", "Bill on-time rate"), ("paylater_utilization", "Paylater utilisation")]
fig, axes = plt.subplots(1, 4, figsize=(13, 3.2), sharey=True)
for ax, (f, lab) in zip(axes, feats):
    q = pd.qcut(df[f], 5, duplicates="drop")
    r = df.groupby(q)["default_24m"].mean() * 100
    ax.bar(range(len(r)), r.values, color=NAVY, width=0.65)
    ax.set_xticks(range(len(r))); ax.set_xticklabels(["Q1", "Q2", "Q3", "Q4", "Q5"][:len(r)])
    ax.set_title(lab, fontsize=11, loc="left"); ax.grid(axis="x", visible=False)
axes[0].set_ylabel("Default rate (%)"); fig.text(0.5, -0.04, "Quintile (Q1 = lowest value)", ha="center", color=INK2)
save(fig, "eda_quintiles")

# 1c risky merchant share & paylater late
fig, axes = plt.subplots(1, 2, figsize=(9, 3.2))
grp = pd.cut(df["risky_merchant_share"], [-0.001, 0, 0.05, 0.15, 1], labels=["0%", "0–5%", "5–15%", ">15%"])
r = df.groupby(grp)["default_24m"].mean() * 100
axes[0].bar(r.index.astype(str), r.values, color=[TEAL, "#f2a600", "#f47230", CORAL], width=0.6)
axes[0].set_title("Spending at high-risk merchants*", loc="left", fontsize=11); axes[0].set_ylabel("Default rate (%)")
for i, v in enumerate(r.values): axes[0].text(i, v + 1, f"{v:.0f}%", ha="center", fontsize=10)
r2 = df.groupby(df["paylater_late_12m"].clip(upper=4))["default_24m"].mean() * 100
axes[1].bar([str(i) if i < 4 else "4+" for i in r2.index], r2.values, color=NAVY, width=0.6)
axes[1].set_title("Late paylater payments (last 12m)", loc="left", fontsize=11)
for i, v in enumerate(r2.values): axes[1].text(i, v + 1, f"{v:.0f}%", ha="center", fontsize=10)
for a in axes: a.grid(axis="x", visible=False)
save(fig, "eda_behaviour")

# 1d correlation with target
num = df.select_dtypes("number").drop(columns=["default_24m"])
corr = num.corrwith(y).dropna().sort_values()
fig, ax = plt.subplots(figsize=(6, 6.2))
ax.barh(corr.index, corr.values, color=[CORAL if v > 0 else TEAL for v in corr.values], height=0.65)
ax.axvline(0, color=INK2, lw=0.8); ax.set_title("Correlation with default", loc="left"); ax.grid(axis="y", visible=False)
ax.set_xlabel("Pearson r  (red = raises risk, green = lowers risk)"); ax.tick_params(axis="y", labelsize=9)
save(fig, "eda_corr")
OUT["corr_top"] = corr.round(3).to_dict()

# =============== 2. features ===============
TRAD = ["occupation", "region", "age", "dependents", "married", "declared_income_m", "slik_has_history",
        "slik_bad_record", "house_price_m", "dp_pct", "tenor_years", "loan_amount_m", "installment_m", "dti_declared"]
ALT = ["ewallet_inflow_m", "income_volatility_cv", "active_income_days", "ewallet_txn_month", "bill_ontime_rate",
       "paylater_utilization", "paylater_late_12m", "savings_ratio", "risky_merchant_share", "sim_tenure_months",
       "bpjs_tk_member", "platform_tenure_months", "platform_rating", "qris_revenue_share"]
X = df[TRAD + ALT].copy()
X["dti_ewallet"] = X["installment_m"] / X["ewallet_inflow_m"]           # engineered: DTI from verified digital inflow
ALL = TRAD + ALT + ["dti_ewallet"]
CAT = ["occupation", "region"]

def prep(cols, scale):
    nums = [c for c in cols if c not in CAT]
    numpipe = [("imp", SimpleImputer(strategy="median", add_indicator=True))] + ([("sc", StandardScaler())] if scale else [])
    return ColumnTransformer([("num", Pipeline(numpipe), nums),
                              ("cat", OneHotEncoder(handle_unknown="ignore"), [c for c in cols if c in CAT])])

Xtr, Xte, ytr, yte = train_test_split(X, y, test_size=0.25, stratify=y, random_state=SEED)
cv = StratifiedKFold(5, shuffle=True, random_state=SEED)

SPACES = {
    "LogReg": (LogisticRegression(max_iter=3000), True, {"m__C": [0.01, 0.03, 0.1, 0.3, 1, 3]}),
    "DecisionTree": (DecisionTreeClassifier(random_state=SEED), False,
                     {"m__max_depth": [3, 4, 5, 6, 8], "m__min_samples_leaf": [20, 50, 100], "m__criterion": ["gini", "entropy"]}),
    "RandomForest": (RandomForestClassifier(n_estimators=400, n_jobs=-1, random_state=SEED), False,
                     {"m__max_depth": [6, 10, 14, None], "m__min_samples_leaf": [5, 10, 20], "m__max_features": ["sqrt", 0.3, 0.5]}),
    "GradBoost": (HistGradientBoostingClassifier(random_state=SEED, early_stopping=False), False,
                  {"m__learning_rate": [0.03, 0.05, 0.08], "m__max_iter": [200, 300, 500], "m__max_depth": [3, 4, 5],
                   "m__min_samples_leaf": [20, 40, 80], "m__l2_regularization": [0, 1, 3]}),
    "MLP": (MLPClassifier(max_iter=600, early_stopping=True, random_state=SEED), True,
            {"m__hidden_layer_sizes": [(32,), (64, 32), (32, 16)], "m__alpha": [1e-4, 1e-3, 1e-2, 0.05],
             "m__learning_rate_init": [1e-3, 3e-3]}),
}

def ks_stat(yt, p):
    fpr, tpr, _ = roc_curve(yt, p); return float(np.max(tpr - fpr))

# economic threshold: accept good -> +8% of loan (PV net interest & fees, 24m)
#                     accept bad  -> -35% of loan (LGD after collateral)   reject -> 0
GAIN, LOSS = 0.08, 0.35
def profit(yt, p, thr, loan):
    acc = p < thr
    return float(np.sum(np.where(acc & (yt == 0), GAIN * loan, 0) - np.where(acc & (yt == 1), LOSS * loan, 0)))
THR_THEORY = GAIN / (GAIN + LOSS)

results, models, probs = {}, {}, {}
for name, (est, scale, grid) in SPACES.items():
    pipe = Pipeline([("p", prep(ALL, scale)), ("m", est)])
    n_iter = min(20, int(np.prod([len(v) for v in grid.values()])))
    rs = RandomizedSearchCV(pipe, grid, n_iter=n_iter, scoring="roc_auc", cv=cv, random_state=SEED, n_jobs=-1)
    rs.fit(Xtr, ytr)
    best = rs.best_estimator_; models[name] = best
    p = best.predict_proba(Xte)[:, 1]; probs[name] = p
    cvs = cross_val_score(best, Xtr, ytr, cv=cv, scoring="roc_auc", n_jobs=-1)
    loan = Xte["loan_amount_m"].values
    thrs = np.linspace(0.03, 0.6, 115); prof = [profit(yte.values, p, t, loan) for t in thrs]
    t_star = float(thrs[int(np.argmax(prof))])
    yhat = (p >= t_star).astype(int)
    tn, fp, fn, tp = confusion_matrix(yte, yhat).ravel()
    results[name] = dict(cv_auc_mean=cvs.mean(), cv_auc_sd=cvs.std(), test_auc=roc_auc_score(yte, p),
                         gini=2 * roc_auc_score(yte, p) - 1, ks=ks_stat(yte, p), pr_auc=average_precision_score(yte, p),
                         brier=brier_score_loss(yte, p), threshold=t_star, accuracy=accuracy_score(yte, yhat),
                         precision=precision_score(yte, yhat), recall=recall_score(yte, yhat), f1=f1_score(yte, yhat),
                         approval_rate=float((p < t_star).mean()),
                         default_among_approved=float(yte[p < t_star].mean()),
                         profit_bn=max(prof) / 1000, tn=int(tn), fp=int(fp), fn=int(fn), tp=int(tp),
                         best_params={k.replace("m__", ""): (str(v) if isinstance(v, tuple) else v) for k, v in rs.best_params_.items()})
    print(name, {k: round(v, 4) for k, v in results[name].items() if isinstance(v, float)})

pd.DataFrame(probs).assign(y=yte.values).to_csv("outputs/test_probs.csv", index=False)
rng = np.random.default_rng(SEED); B = 1000; boot = {n: [] for n in probs}; diff = []
yv = yte.values
for _ in range(B):
    idx = rng.integers(0, len(yv), len(yv))
    if yv[idx].sum() == 0: continue
    a = {n: roc_auc_score(yv[idx], probs[n][idx]) for n in probs}
    for n in probs: boot[n].append(a[n])
for n in probs:
    results[n]["auc_ci_low"], results[n]["auc_ci_high"] = np.percentile(boot[n], [2.5, 97.5])
res0 = pd.Series({n: results[n]["test_auc"] for n in probs}); b1, b2 = res0.sort_values().index[-1], res0.sort_values().index[-2]
d = np.array(boot[b1]) - np.array(boot[b2])
OUT["auc_diff_best_vs_2nd"] = dict(best=b1, second=b2, mean=float(d.mean()), ci=[float(np.percentile(d, 2.5)), float(np.percentile(d, 97.5))], p_le0=float((d <= 0).mean()))
res = pd.DataFrame(results).T
res.to_csv("outputs/model_comparison.csv")
BEST = res["test_auc"].astype(float).idxmax()
OUT["results"] = {k: {kk: (round(vv, 4) if isinstance(vv, float) else vv) for kk, vv in v.items()} for k, v in results.items()}
OUT["best_model"] = BEST; OUT["thr_theory"] = THR_THEORY

# baseline approval rule (traditional bank rule): no bad SLIK, declared DTI <= 30%
rule = (Xte["slik_bad_record"] == 0) & (Xte["dti_declared"] <= 0.30)
OUT["rule"] = dict(approval_rate=float(rule.mean()), default_among_approved=float(yte[rule].mean()),
                   profit_bn=profit(yte.values, np.where(rule, 0, 1), 0.5, Xte["loan_amount_m"].values) / 1000)

# =============== 3. comparison charts ===============
names = list(SPACES)
fig, ax = plt.subplots(figsize=(6.6, 5))
for n in names:
    fpr, tpr, _ = roc_curve(yte, probs[n]); ax.plot(fpr, tpr, color=C[n], lw=2.4 if n == BEST else 1.6,
                                                    label=f"{n}  AUC {results[n]['test_auc']:.3f}")
ax.plot([0, 1], [0, 1], color="#b8bcc6", ls="--", lw=1)
ax.set_xlabel("False positive rate"); ax.set_ylabel("True positive rate (defaults caught)")
ax.legend(frameon=False, loc="lower right", fontsize=10); ax.set_title("ROC curves – test set (n=1,500)", loc="left")
save(fig, "roc")

metrics = [("test_auc", "ROC-AUC"), ("ks", "KS statistic"), ("pr_auc", "PR-AUC"), ("f1", "F1 @ profit-optimal cut")]
fig, axes = plt.subplots(1, 4, figsize=(13, 3.4))
for ax, (m, lab) in zip(axes, metrics):
    v = res[m].astype(float)
    ax.bar(range(5), v.values, color=[C[n] for n in names], width=0.66)
    for i, val in enumerate(v.values): ax.text(i, val + v.max() * 0.015, f"{val:.3f}", ha="center", fontsize=9, color=INK)
    ax.set_xticks(range(5)); ax.set_xticklabels(["LR", "DT", "RF", "GB", "MLP"]); ax.set_title(lab, loc="left", fontsize=11)
    ax.set_ylim(v.min() * 0.85 if m != "f1" else 0, v.max() * 1.08); ax.grid(axis="x", visible=False)
save(fig, "metric_bars")

# profit curves
fig, ax = plt.subplots(figsize=(6.6, 4))
thrs = np.linspace(0.03, 0.6, 115)
for n in names:
    ax.plot(thrs, [profit(yte.values, probs[n], t, Xte["loan_amount_m"].values) / 1000 for t in thrs],
            color=C[n], lw=2.4 if n == BEST else 1.4, label=n)
ax.axhline(OUT["rule"]["profit_bn"], color=INK2, ls=":", lw=1.4, label="Traditional rule")
ax.axvline(THR_THEORY, color="#b8bcc6", ls="--", lw=1); ax.text(THR_THEORY + 0.005, ax.get_ylim()[0] * 0.9 + 1, f"theory\np*={THR_THEORY:.2f}", fontsize=9, color=INK2)
ax.set_xlabel("Approve if predicted PD < threshold"); ax.set_ylabel("Expected profit, test portfolio (Rp bn)")
ax.legend(frameon=False, fontsize=9, ncol=2); ax.set_title("Profit-based threshold selection", loc="left")
save(fig, "profit_curve")

# calibration
fig, ax = plt.subplots(figsize=(5, 4))
for n in names:
    fy, mx = calibration_curve(yte, probs[n], n_bins=8, strategy="quantile")
    ax.plot(mx, fy, marker="o", ms=4, color=C[n], lw=1.6, label=n)
ax.plot([0, .6], [0, .6], ls="--", color="#b8bcc6"); ax.set_xlabel("Predicted PD"); ax.set_ylabel("Observed default rate")
ax.legend(frameon=False, fontsize=9); ax.set_title("Calibration (reliability)", loc="left"); save(fig, "calibration")

# =============== 4. value of alternative data ===============
alt_val = {}
for setname, cols in [("Traditional only", TRAD), ("Traditional + Digital", ALL)]:
    est, scale, _ = SPACES[BEST]
    pipe = Pipeline([("p", prep(cols, scale)), ("m", est)]).set_params(**{"m__" + k: (eval(v) if isinstance(v, str) and v.startswith("(") else v)
                                                                          for k, v in results[BEST]["best_params"].items()})
    pipe.fit(Xtr[cols], ytr); p = pipe.predict_proba(Xte[cols])[:, 1]
    alt_val[setname] = dict(auc=roc_auc_score(yte, p), ks=ks_stat(yte, p))
OUT["alt_value"] = alt_val

# =============== 5. explainability (best model) ===============
bm = models[BEST]
pi = permutation_importance(bm, Xte, yte, scoring="roc_auc", n_repeats=8, random_state=SEED, n_jobs=-1)
imp = pd.Series(pi.importances_mean, index=Xte.columns).sort_values(ascending=False)
imp.to_csv("outputs/permutation_importance.csv")
top = imp.head(10)[::-1]
fig, ax = plt.subplots(figsize=(6.4, 4.2))
ax.barh(top.index, top.values, color=[TEAL if c in ALT + ["dti_ewallet"] else "#9aa3b2" for c in top.index], height=0.62)
ax.set_xlabel("Drop in ROC-AUC when feature is shuffled"); ax.grid(axis="y", visible=False)
ax.set_title(f"Top-10 drivers – {BEST}  (green = digital data)", loc="left", fontsize=12); save(fig, "importance")
OUT["importance_top10"] = imp.head(10).round(4).to_dict()

fig, axes = plt.subplots(1, 2, figsize=(9, 3.2), sharey=True)
for ax, f, lab in zip(axes, ["dti_ewallet", "income_volatility_cv"], ["DTI from e-wallet inflow", "Income volatility (CV)"]):
    pdp = partial_dependence(bm, Xte, [f], grid_resolution=30, percentiles=(0.02, 0.98))
    ax.plot(pdp["grid_values"][0], pdp["average"][0] * 100, color=C[BEST], lw=2.4)
    ax.set_xlabel(lab); ax.set_title(f"Partial dependence: {lab}", loc="left", fontsize=11)
axes[0].set_ylabel("Avg predicted PD (%)"); save(fig, "pdp")

# fairness by occupation at chosen threshold
t = results[BEST]["threshold"]; pb = probs[BEST]
fair = pd.DataFrame({"occ": Xte["occupation"], "y": yte, "acc": pb < t}).groupby("occ").apply(
    lambda d: pd.Series({"approval_rate": d.acc.mean(), "default_if_approved": d.y[d.acc].mean(),
                         "rule_approval": 0}))
fair["rule_approval"] = pd.Series(rule.values, index=Xte.index).groupby(Xte["occupation"]).mean()
fair.round(4).to_csv("outputs/fairness_by_occupation.csv"); OUT["fairness"] = fair.round(4).to_dict()

# =============== 6. prediction & forecast ===============
personas = pd.DataFrame([
    dict(name="Pak Budi – ride-hailing driver, Bekasi", occupation="Ride-hailing driver", region="Jabodetabek", age=34, dependents=2, married=1,
         declared_income_m=5.2, slik_has_history=0, slik_bad_record=0, house_price_m=230, dp_pct=0.0, tenor_years=30,
         ewallet_inflow_m=5.0, income_volatility_cv=0.18, active_income_days=26, ewallet_txn_month=85, bill_ontime_rate=0.96,
         paylater_utilization=0.15, paylater_late_12m=0, savings_ratio=0.18, risky_merchant_share=0.0, sim_tenure_months=96,
         bpjs_tk_member=1, platform_tenure_months=48, platform_rating=4.9, qris_revenue_share=np.nan),
    dict(name="Bu Sari – warung owner, Solo", occupation="UMKM trader", region="Other Java", age=41, dependents=3, married=1,
         declared_income_m=3.3, slik_has_history=1, slik_bad_record=0, house_price_m=190, dp_pct=0.05, tenor_years=20,
         ewallet_inflow_m=4.4, income_volatility_cv=0.22, active_income_days=28, ewallet_txn_month=210, bill_ontime_rate=0.91,
         paylater_utilization=0.05, paylater_late_12m=0, savings_ratio=0.25, risky_merchant_share=0.0, sim_tenure_months=120,
         bpjs_tk_member=0, platform_tenure_months=30, platform_rating=np.nan, qris_revenue_share=0.45),
    dict(name="Dimas – freelance designer, Makassar", occupation="Freelancer", region="Outside Java", age=27, dependents=0, married=0,
         declared_income_m=7.5, slik_has_history=0, slik_bad_record=0, house_price_m=210, dp_pct=0.01, tenor_years=40,
         ewallet_inflow_m=5.6, income_volatility_cv=0.62, active_income_days=14, ewallet_txn_month=60, bill_ontime_rate=0.72,
         paylater_utilization=0.70, paylater_late_12m=3, savings_ratio=0.03, risky_merchant_share=0.12, sim_tenure_months=30,
         bpjs_tk_member=0, platform_tenure_months=10, platform_rating=4.5, qris_revenue_share=np.nan),
])
personas["loan_amount_m"] = personas.house_price_m * (1 - personas.dp_pct)
r = 0.05 / 12; nper = personas.tenor_years * 12
personas["installment_m"] = personas.loan_amount_m * r / (1 - (1 + r) ** -nper)
personas["dti_declared"] = personas.installment_m / personas.declared_income_m
personas["dti_ewallet"] = personas.installment_m / personas.ewallet_inflow_m
personas["PD"] = bm.predict_proba(personas[ALL])[:, 1]
personas["decision"] = np.where(personas.PD < t, "APPROVE", "REJECT / review")
personas["trad_rule"] = np.where((personas.slik_bad_record == 0) & (personas.dti_declared <= 0.30), "APPROVE", "REJECT")
OUT["personas"] = personas[["name", "installment_m", "dti_declared", "dti_ewallet", "PD", "decision", "trad_rule"]].round(4).to_dict("records")

new = pd.read_csv("data/new_applicants_2027.csv")
Xn = new[TRAD + ALT].copy(); Xn["dti_ewallet"] = Xn.installment_m / Xn.ewallet_inflow_m
pn = bm.predict_proba(Xn[ALL])[:, 1]
acc = pn < t; rule_n = (Xn.slik_bad_record == 0) & (Xn.dti_declared <= 0.30)
OUT["forecast"] = dict(n=len(new), mean_pd=float(pn.mean()), actual_rate=float(new.default_24m.mean()),
                       ml_approval=float(acc.mean()), ml_forecast_default=float(pn[acc].mean()), ml_realised_default=float(new.default_24m[acc].mean()),
                       rule_approval=float(rule_n.mean()), rule_realised_default=float(new.default_24m[rule_n].mean()),
                       auc_new=roc_auc_score(new.default_24m, pn),
                       ml_expected_loss_bn=float(np.sum(pn[acc] * LOSS * Xn.loan_amount_m[acc]) / 1000),
                       ml_loan_volume_bn=float(Xn.loan_amount_m[acc].sum() / 1000))
# same-risk inclusion gain: threshold giving the same realised default rate as the rule
order = np.argsort(pn); cum = np.cumsum(new.default_24m.values[order]) / np.arange(1, len(pn) + 1)
target = OUT["forecast"]["rule_realised_default"]; k = int(np.max(np.where(cum <= target)[0])) + 1
OUT["forecast"]["same_risk_ml_approval"] = k / len(pn)

fig, ax = plt.subplots(figsize=(6.4, 3.6))
bins = np.linspace(0, 0.8, 41)
ax.hist(pn[new.default_24m == 0], bins=bins, color=TEAL, alpha=0.85, label="Repaid (realised)")
ax.hist(pn[new.default_24m == 1], bins=bins, color=CORAL, alpha=0.85, label="Defaulted (realised)")
ax.axvline(t, color=INK, ls="--", lw=1.2); ax.text(t + 0.01, ax.get_ylim()[1] * 0.85, f"cut-off PD = {t:.2f}", fontsize=10)
ax.set_xlabel("Predicted probability of default"); ax.set_ylabel("Applicants"); ax.legend(frameon=False)
ax.set_title("2027 applicant cohort (n=2,000): forecast PD", loc="left"); save(fig, "forecast_hist")

json.dump(OUT, open("outputs/results.json", "w"), indent=2, default=lambda o: float(o) if isinstance(o, (np.floating, np.integer)) else str(o))
print("BEST:", BEST); print(json.dumps({k: OUT[k] for k in ["alt_value", "rule", "forecast", "personas"]}, indent=1, default=str))
