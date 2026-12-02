"""Core components of CARE-Recourse (written from experiment.ipynb)."""
import numpy as np
import pandas as pd
from sklearn.base import BaseEstimator, RegressorMixin, clone
from sklearn.linear_model import LinearRegression
from sklearn.model_selection import KFold

SOURCES = ["University", "School"]
DOMAIN_OF = {"University": "university", "School": "school"}
GPA_SCALE = {"University": 4.0, "School": 5.0}

CORE = ["gender_male", "disability", "log_family_income", "prev_gpa_pct",
        "study_hours_daily", "attendance_pct", "extracurricular"]
UNI_RICH = ["age", "semester", "credits_completed", "scholarship", "uni_transport", "study_sessions",
            "online_learning", "smartphone", "personal_computer", "social_media_hours", "english_level",
            "probation", "suspension", "teacher_consultancy", "skill_dev_hours", "n_skills",
            "in_relationship", "lives_with_family", "health_issue"]
SCHOOL_RICH = ["class_level", "parental_involvement", "resource_access", "resource_gaps", "sleep_hours",
               "teaching_quality", "private_institution", "commute_km", "physical_activity_hours",
               "tutoring_hours_weekly"]
RICH = {"university": UNI_RICH, "school": SCHOOL_RICH}
SRC_DUMMIES = [f"src_{s}" for s in SOURCES]
WIDE = CORE + SRC_DUMMIES + UNI_RICH + SCHOOL_RICH
BINARY = {"gender_male", "disability", "extracurricular", "scholarship", "uni_transport", "online_learning",
          "smartphone", "personal_computer", "probation", "suspension", "teacher_consultancy",
          "in_relationship", "lives_with_family", "health_issue"}


class SourceECDF:
    """Per-source empirical CDF (mid-rank). Fitted on training rows only."""

    def fit(self, values, sources):
        df = pd.DataFrame({"v": np.asarray(values, float), "s": np.asarray(sources)})
        self.ref_ = {s: np.sort(g["v"].dropna().values) for s, g in df.groupby("s")}
        return self

    def transform(self, values, sources):
        values, sources = np.asarray(values, float), np.asarray(sources)
        out = np.full(len(values), np.nan)
        for s, ref in self.ref_.items():
            m = sources == s
            if m.any():
                lo = np.searchsorted(ref, values[m], "left")
                hi = np.searchsorted(ref, values[m], "right")
                out[m] = (lo + hi) / (2.0 * len(ref))
        return out

    def inverse(self, p, sources):
        p, sources = np.clip(np.asarray(p, float), 0, 1), np.asarray(sources)
        out = np.full(len(p), np.nan)
        for s, ref in self.ref_.items():
            m = sources == s
            if m.any():
                out[m] = np.quantile(ref, p[m])
        return out


def add_derived(df, prev_ecdf):
    """Adds the within-source previous-GPA percentile and source dummies."""
    X = df.copy()
    X["prev_gpa_pct"] = prev_ecdf.transform(X["prev_gpa"], X["source"])
    for s in SOURCES:
        X[f"src_{s}"] = (X["source"] == s).astype(int)
    for c in WIDE:
        if c not in X:
            X[c] = np.nan
    return X


class LinearStack(BaseEstimator, RegressorMixin):
    """Stacked ensemble with a non-negative linear meta-learner.

    Out-of-fold base predictions train the meta-learner and are kept (oof_pred_), so the
    residual experts can be trained on honest residuals without a second nested CV.
    A non-negative linear meta-learner also keeps SHAP values exact: phi = sum_i w_i * phi_i.
    """

    def __init__(self, estimators, n_folds=5, random_state=2026):
        self.estimators = estimators
        self.n_folds = n_folds
        self.random_state = random_state

    def fit(self, X, y):
        y = np.asarray(y, float)
        kf = KFold(self.n_folds, shuffle=True, random_state=self.random_state)
        oof = np.zeros((len(y), len(self.estimators)))
        for tr, va in kf.split(X):
            for j, (_, est) in enumerate(self.estimators):
                oof[va, j] = clone(est).fit(X.iloc[tr], y[tr]).predict(X.iloc[va])
        self.meta_ = LinearRegression(positive=True).fit(oof, y)
        self.oof_pred_ = self.meta_.predict(oof)
        self.fitted_ = [(n, clone(e).fit(X, y)) for n, e in self.estimators]
        self.weights_ = dict(zip([n for n, _ in self.estimators], self.meta_.coef_))
        return self

    def base_predictions(self, X):
        return np.column_stack([e.predict(X) for _, e in self.fitted_])

    def predict(self, X):
        return self.meta_.predict(self.base_predictions(X))


class CARERegressor(BaseEstimator, RegressorMixin):
    """Shared core model on CORE features + per-domain residual experts on CORE+RICH features.

    shrink="auto": one lambda per domain, chosen on out-of-fold predictions of the training set.
    """

    def __init__(self, core_estimator, expert_estimator, shrink="auto", use_experts=True,
                 oof_folds=5, random_state=2026):
        self.core_estimator = core_estimator
        self.expert_estimator = expert_estimator
        self.shrink = shrink
        self.use_experts = use_experts
        self.oof_folds = oof_folds
        self.random_state = random_state

    def fit(self, X, y):
        y = np.asarray(y, float)
        kf = KFold(self.oof_folds, shuffle=True, random_state=self.random_state)
        self.core_ = clone(self.core_estimator).fit(X[CORE], y)
        self.experts_, self.shrink_, self.lambda_curve_ = {}, {}, {}
        if not self.use_experts:
            return self
        if hasattr(self.core_, "oof_pred_"):
            oof = self.core_.oof_pred_
        else:
            oof = np.zeros(len(y))
            for tr, va in kf.split(X):
                oof[va] = clone(self.core_estimator).fit(X[CORE].iloc[tr], y[tr]).predict(X[CORE].iloc[va])
        resid = y - oof
        grid = np.round(np.linspace(0, 1.5, 16), 2)
        for d, cols in RICH.items():
            m = (X["domain"] == d).values
            if m.sum() < 50:
                continue
            est = self.expert_estimator[d] if isinstance(self.expert_estimator, dict) else self.expert_estimator
            Z, r = X.loc[m, CORE + cols], resid[m]
            if self.shrink == "auto":
                e = np.zeros(len(r))
                for tr, va in kf.split(Z):
                    e[va] = clone(est).fit(Z.iloc[tr], r[tr]).predict(Z.iloc[va])
                maes = [np.abs(y[m] - np.clip(oof[m] + g * e, 0, 1)).mean() for g in grid]
                self.shrink_[d] = float(grid[int(np.argmin(maes))])
                self.lambda_curve_[d] = (grid, np.array(maes))
            else:
                self.shrink_[d] = float(self.shrink)
            self.experts_[d] = clone(est).fit(Z, r)
        return self

    def predict_parts(self, X):
        """Core prediction and lambda-scaled expert correction."""
        core = self.core_.predict(X[CORE])
        res = np.zeros(len(X))
        for d, est in self.experts_.items():
            m = (X["domain"] == d).values
            if m.any():
                res[m] = self.shrink_[d] * est.predict(X.loc[m, CORE + RICH[d]])
        return core, res

    def predict(self, X):
        core, res = self.predict_parts(X)
        return np.clip(core + res, 0, 1)


class MondrianConformal:
    """Split conformal intervals calibrated separately for each domain."""

    def fit(self, y_true, y_pred, domains, alpha=0.10):
        r = np.abs(np.asarray(y_true) - np.asarray(y_pred))
        domains = np.asarray(domains)
        self.alpha, self.q_ = alpha, {}
        for d in np.unique(domains):
            rd = np.sort(r[domains == d])
            k = min(int(np.ceil((len(rd) + 1) * (1 - alpha))), len(rd))
            self.q_[d] = rd[k - 1]
        return self

    def interval(self, y_pred, domains):
        q = np.array([self.q_[d] for d in np.asarray(domains)])
        return np.clip(y_pred - q, 0, 1), np.clip(y_pred + q, 0, 1)


def tree_contribs(model, X):
    """Exact TreeSHAP contributions (n x p) and base value for the supported tree models."""
    name = type(model).__name__
    if name == "XGBRegressor":
        import xgboost as xgb
        c = model.get_booster().predict(xgb.DMatrix(X), pred_contribs=True)
        return c[:, :-1], float(c[0, -1])
    if name == "LGBMRegressor":
        c = model.predict(X, pred_contrib=True)
        return c[:, :-1], float(c[0, -1])
    if name == "CatBoostRegressor":
        from catboost import Pool
        c = model.get_feature_importance(Pool(X), type="ShapValues")
        return c[:, :-1], float(c[0, -1])
    import shap
    ex = shap.TreeExplainer(model)
    return np.asarray(ex.shap_values(X, check_additivity=False)), float(np.ravel(ex.expected_value)[0])


def care_shap(care, X):
    """SHAP values of the full CARE prediction (before clipping) on CORE + RICH columns of X's domain."""
    stack = care.core_
    phi_core = np.zeros((len(X), len(CORE)))
    base = stack.meta_.intercept_
    for (n, est) in stack.fitted_:
        w = stack.weights_[n]
        if w == 0:
            continue
        c, b = tree_contribs(est, X[CORE])
        phi_core += w * c
        base += w * b
    cols = CORE + UNI_RICH + SCHOOL_RICH
    phi = pd.DataFrame(0.0, index=X.index, columns=cols)
    phi[CORE] = phi_core
    bases = np.full(len(X), base)
    for d, est in care.experts_.items():
        m = (X["domain"] == d).values
        if m.any():
            c, b = tree_contribs(est, X.loc[m, CORE + RICH[d]])
            phi.loc[m, CORE + RICH[d]] += care.shrink_[d] * c
            bases[m] += care.shrink_[d] * b
    return phi, bases



# ----------------------------------------------------------------------------- recourse
ACTION = {
    "university": {
        "study_hours_daily": {"dir": "up", "step": 3.0, "cap": 12.0, "w": 1.0, "label": "Daily self-study (hours)"},
        "attendance_pct": {"dir": "up", "step": 30.0, "cap": 100.0, "w": 0.8, "label": "Class attendance (%)"},
        "extracurricular": {"dir": "bin", "w": 0.6, "label": "Co-curricular activity"},
        "social_media_hours": {"dir": "down", "step": 3.0, "cap": 0.0, "w": 0.7, "label": "Daily social media (hours)"},
        "skill_dev_hours": {"dir": "up", "step": 2.0, "cap": 8.0, "w": 0.8, "label": "Daily skill development (hours)"},
        "study_sessions": {"dir": "up", "step": 2.0, "cap": 6.0, "w": 0.5, "label": "Study sessions per day"},
        "teacher_consultancy": {"dir": "bin", "w": 0.4, "label": "Teacher consultation"},
    },
    "school": {
        "study_hours_daily": {"dir": "up", "step": 2.0, "cap": 4.0, "w": 1.0, "label": "Daily self-study (hours)"},
        "attendance_pct": {"dir": "up", "step": 50.0, "cap": 100.0, "w": 0.8, "label": "Class attendance (%)"},
        "extracurricular": {"dir": "bin", "w": 0.6, "label": "Extracurricular activity"},
        "sleep_hours": {"dir": "band", "lo": 7.0, "hi": 9.0, "step": 2.0, "w": 0.6, "label": "Sleep (hours/night)"},
        "tutoring_hours_weekly": {"dir": "up", "step": 7.5, "cap": 22.5, "w": 1.0, "label": "Tutoring (hours/week)"},
        "physical_activity_hours": {"dir": "up", "step": 2.0, "cap": 5.5, "w": 0.5, "label": "Physical activity (hours)"},
    },
}
_DICE_CACHE = {}


def permitted_ranges(row, d, bounds):
    """Direction-constrained, step-limited ranges for every actionable feature of one student."""
    out = {}
    for c, a in ACTION[d].items():
        cur = float(row[c])
        if a["dir"] == "bin":
            if cur < 0.5:
                out[c] = "bin"
            continue
        if a["dir"] == "up":
            lo, hi = cur, min(cur + a["step"], a["cap"])
        elif a["dir"] == "down":
            lo, hi = max(cur - a["step"], a["cap"]), cur
        else:
            lo, hi = min(cur, a["lo"]), max(cur, a["hi"])
        bmin, bmax = bounds[d][c]
        lo, hi = max(lo, bmin), min(hi, bmax)
        if hi - lo > 1e-9:
            out[c] = (lo, hi)
    return out


def effort(delta, d):
    """Weighted, step-normalised L1 effort of a change vector {feature: delta}."""
    e = 0.0
    for c, v in delta.items():
        a = ACTION[d][c]
        e += a["w"] * abs(v) / (1.0 if a["dir"] == "bin" else a["step"])
    return e


class _CareDomainWrapper:
    def __init__(self, care, d, cols):
        self.care, self.d, self.cols = care, d, cols

    def predict(self, X):
        Z = pd.DataFrame(X, columns=self.cols).apply(pd.to_numeric, errors="coerce").astype(float)
        Z["domain"] = self.d
        return self.care.predict(Z)


def _snap(c, v, cur, r):
    """Round changed values to practical units; unchanged values stay exactly as reported."""
    v = np.asarray(v, float)
    if r == "bin":
        return np.round(v)
    unit = 1.0 if c in ("attendance_pct", "study_sessions") else 0.5
    snapped = np.clip(np.round(v / unit) * unit, r[0], r[1])
    return np.where(np.abs(v - cur) < 1e-9, cur, snapped)


def _dice_candidates(row, d, rng_map, bundle, total, desired, seed):
    import dice_ml
    cols = CORE + RICH[d]
    cats = [c for c in ACTION[d] if ACTION[d][c]["dir"] == "bin"]
    key = (id(bundle["care"]), d)
    if key not in _DICE_CACHE:
        df = bundle["dice_data"][d]
        data = dice_ml.Data(dataframe=df, continuous_features=[c for c in cols if c not in cats], outcome_name="y")
        model = dice_ml.Model(model=_CareDomainWrapper(bundle["care"], d, cols), backend="sklearn",
                              model_type="regressor")
        _DICE_CACHE[key] = dice_ml.Dice(data, model, method="random")
    q = row[cols].astype(float).fillna(bundle["medians"][d]).to_frame().T.reset_index(drop=True)
    for c in cats:
        q[c] = str(int(q[c].iloc[0]))
    permitted = {c: (["0", "1"] if r == "bin" else [float(r[0]), float(r[1])]) for c, r in rng_map.items()}
    res = _DICE_CACHE[key].generate_counterfactuals(
        q, total_CFs=total, desired_range=list(desired), features_to_vary=list(rng_map),
        permitted_range=permitted, random_seed=seed, verbose=False)
    cf = res.cf_examples_list[0].final_cfs_df
    if cf is None or len(cf) == 0:
        return pd.DataFrame(columns=list(rng_map))
    return cf[list(rng_map)].astype(float)


def _random_candidates(row, d, rng_map, n, seed):
    r = np.random.default_rng(seed)
    feats = list(rng_map)
    out = []
    for _ in range(n):
        x = {c: float(row[c]) for c in feats}
        for c in r.choice(feats, r.integers(1, min(3, len(feats)) + 1), replace=False):
            x[c] = 1.0 if rng_map[c] == "bin" else r.uniform(*rng_map[c])
        out.append(x)
    return pd.DataFrame(out)


def score_candidates(row, d, cands, bundle, p0, desired_lo):
    care, cols = bundle["care"], CORE + RICH[d]
    feats = list(cands.columns)
    rng_map = permitted_ranges(row, d, bundle["bounds"])
    cands = cands.copy()
    for c in feats:
        cands[c] = _snap(c, cands[c].values, float(row[c]), rng_map[c])
    cands = cands.drop_duplicates().reset_index(drop=True)
    full = pd.DataFrame([row.values] * len(cands), columns=row.index)
    for c in feats:
        full[c] = cands[c].values
    full[WIDE] = full[WIDE].astype(float)
    full["domain"] = d
    base = pd.DataFrame([row.values], columns=row.index)
    base[WIDE] = base[WIDE].astype(float)
    p = care.predict(full)
    bp = np.column_stack([np.clip(m.predict(full[WIDE]), 0, 1) for m in bundle["baselines"].values()])
    b0 = np.array([np.clip(m.predict(base[WIDE]), 0, 1)[0] for m in bundle["baselines"].values()])
    gains = bp - b0
    prep, lof = bundle["lof"][d]
    deltas = cands[feats].values - np.array([float(row[c]) for c in feats])
    out = cands.copy()
    out["pred"] = p
    out["gain"] = p - p0
    out["n_changed"] = (np.abs(deltas) > 1e-9).sum(1)
    out["effort"] = [effort(dict(zip(feats, dv)), d) for dv in deltas]
    out["valid"] = p >= desired_lo - 1e-9
    out["cross_model_validity"] = (bp >= desired_lo).mean(1)
    out["consensus"] = (gains > 0.02).sum(1)
    out["gain_mean_baselines"] = gains.mean(1)
    out["gain_std_baselines"] = gains.std(1)
    out["plausible"] = lof.predict(prep.transform(full[cols])) == 1
    out["gated"] = (out.gain_mean_baselines - out.gain_std_baselines) > 0
    out["accepted"] = out.valid & out.plausible & (out.consensus >= 3) & out.gated
    out["score"] = out.gain / (out.effort + 0.05)
    out = out[out.n_changed > 0]
    return out.sort_values(["accepted", "score"], ascending=False).reset_index(drop=True)


def _predict_cands(row, d, cands, care):
    full = pd.DataFrame([row.values] * len(cands), columns=row.index)
    for c in cands.columns:
        full[c] = cands[c].values
    full[WIDE] = full[WIDE].astype(float)
    full["domain"] = d
    return care.predict(full)


def generate_recourse(row, bundle, n_cfs=8, min_gain=0.10, floor_gain=0.02, seed=0, method="dice"):
    """Recourse for one student (full feature row).

    Feasible-target adaptation: the maximum gain reachable inside the permitted ranges is estimated first
    (extreme point + random probes); the requested gain is min(min_gain, 0.6 * max reachable gain), and no
    recourse is offered when even the maximum reachable gain is below floor_gain.
    Returns (p0, scored candidates, info dict).
    """
    d = row["domain"]
    X1 = pd.DataFrame([row.values], columns=row.index)
    X1[WIDE] = X1[WIDE].astype(float)
    p0 = float(bundle["care"].predict(X1)[0])
    rng_map = permitted_ranges(row, d, bundle["bounds"])
    info = {"p0": p0, "method": "none", "max_gain": 0.0, "target_gain": 0.0}
    if not rng_map:
        return p0, pd.DataFrame(), info
    extreme = {}
    for c, r in rng_map.items():
        a = ACTION[d][c]
        extreme[c] = 1.0 if r == "bin" else (r[0] if a["dir"] == "down" else r[1])
    probes = pd.concat([pd.DataFrame([extreme]), _random_candidates(row, d, rng_map, 300, seed)], ignore_index=True)
    probe_pred = _predict_cands(row, d, probes, bundle["care"])
    info["max_gain"] = float(probe_pred.max() - p0)
    if info["max_gain"] < floor_gain:
        return p0, pd.DataFrame(), info
    info["target_gain"] = float(max(floor_gain, min(min_gain, 0.6 * info["max_gain"])))
    desired = (min(p0 + info["target_gain"], 0.999), 1.0)
    cands = pd.DataFrame()
    if method == "dice":
        try:
            cands = _dice_candidates(row, d, rng_map, bundle, n_cfs, desired, seed)
        except Exception:
            cands = pd.DataFrame()
        info["method"] = "dice" if len(cands) else "random-fallback"
    if len(cands) == 0:
        cands = probes[probe_pred >= desired[0]].head(n_cfs * 4)
        info["method"] = info["method"] if method == "dice" else "random"
    if len(cands) == 0:
        return p0, pd.DataFrame(), info
    return p0, score_candidates(row, d, cands.reset_index(drop=True), bundle, p0, desired[0]), info


def describe(row, cand, d):
    """Human-readable actions for one candidate."""
    acts = []
    for c, a in ACTION[d].items():
        if c in cand and abs(float(cand[c]) - float(row[c])) > 1e-9:
            if a["dir"] == "bin":
                acts.append(f"Start {a['label'].lower()}")
            else:
                verb = "Increase" if float(cand[c]) > float(row[c]) else "Reduce"
                acts.append(f"{verb} {a['label'].lower()} from {float(row[c]):g} to {float(cand[c]):g}")
    return acts
