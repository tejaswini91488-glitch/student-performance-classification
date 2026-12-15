"""
Student Academic Performance Classification - UCI Student Performance dataset
Usage:  python analysis.py data/student-mat.csv output
Produces output/results.json and output/figures/*.png used by build_report.py
Classes (from final grade G3):  Low = 0-9, Average = 10-14, High = 15-20
"""
import sys, os, json, platform
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import seaborn as sns
import sklearn
from sklearn.model_selection import train_test_split, GridSearchCV, StratifiedKFold, cross_val_score
from sklearn.compose import ColumnTransformer
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.pipeline import Pipeline
from sklearn.tree import DecisionTreeClassifier
from sklearn.ensemble import RandomForestClassifier
from sklearn.naive_bayes import GaussianNB
from sklearn.neighbors import KNeighborsClassifier
from sklearn.metrics import accuracy_score, precision_recall_fscore_support, confusion_matrix, classification_report
from sklearn.inspection import permutation_importance

CSV = sys.argv[1] if len(sys.argv) > 1 else "data/student-mat.csv"
OUT = sys.argv[2] if len(sys.argv) > 2 else "output"
FIG = os.path.join(OUT, "figures")
os.makedirs(FIG, exist_ok=True)
RS = 42
LABELS = ["Low", "Average", "High"]

# ------------------------------------------------------------------ load
df = pd.read_csv(CSV, sep=";")
if df.shape[1] == 1:
    df = pd.read_csv(CSV, sep=",")
df["performance"] = pd.cut(df["G3"], bins=[-1, 9, 14, 20], labels=LABELS).astype(str)

res = {"dataset": {}, "experiments": {}}
res["dataset"].update({
    "file": os.path.basename(CSV),
    "rows": int(df.shape[0]),
    "cols": int(df.shape[1] - 1),
    "missing": int(df.isna().sum().sum()),
    "duplicates": int(df.duplicated().sum()),
    "class_counts": {k: int(v) for k, v in df["performance"].value_counts().reindex(LABELS).fillna(0).items()},
    "g3_zero": int((df.G3 == 0).sum()), "g3_min": int(df.G3.min()), "g3_max": int(df.G3.max()), "g3_mean": float(df.G3.mean()),
    "versions": {"python": platform.python_version(), "sklearn": sklearn.__version__,
                 "pandas": pd.__version__, "numpy": np.__version__},
})
res["dataset"]["head"] = df[["sex", "age", "studytime", "failures", "absences", "G1", "G2", "G3", "performance"]].head(5).astype(str).values.tolist()
desc_cols = [c for c in ["age", "studytime", "failures", "absences", "G1", "G2", "G3"] if c in df.columns]
d = df[desc_cols].describe().T
res["describe"] = [[c, float(r["count"]), float(r["mean"]), float(r["std"]), float(r["min"]), float(r["max"])] for c, r in d.iterrows()]

sns.set_theme(style="whitegrid", font="DejaVu Serif")

# ------------------------------------------------------------------ EDA figures
plt.figure(figsize=(6, 3.6))
sns.histplot(df.G3, bins=range(0, 22), color="#4C72B0")
plt.axvline(9.5, color="k", ls="--"); plt.axvline(14.5, color="k", ls="--")
plt.xlabel("Final grade (G3)"); plt.ylabel("Number of students"); plt.title("Distribution of final grade with class boundaries")
plt.tight_layout(); plt.savefig(f"{FIG}/fig3_1_g3_distribution.png", dpi=200); plt.close()

plt.figure(figsize=(5, 3.4))
ax = sns.countplot(x="performance", data=df, order=LABELS, hue="performance", palette=["#C44E52", "#DD8452", "#55A868"], legend=False)
for p in ax.patches:
    ax.annotate(int(p.get_height()), (p.get_x() + p.get_width() / 2, p.get_height()), ha="center", va="bottom")
plt.xlabel("Performance class"); plt.ylabel("Number of students"); plt.title("Class distribution")
plt.tight_layout(); plt.savefig(f"{FIG}/fig3_2_class_distribution.png", dpi=200); plt.close()

fig, axs = plt.subplots(2, 2, figsize=(7, 5))
for a, c in zip(axs.ravel(), ["age", "absences", "studytime", "failures"]):
    sns.histplot(df[c], ax=a, color="#4C72B0", bins=min(20, max(df[c].nunique(), 5)))
    a.set_title(c)
plt.tight_layout(); plt.savefig(f"{FIG}/fig3_3_feature_histograms.png", dpi=200); plt.close()

plt.figure(figsize=(6, 3.6))
sns.boxplot(x="failures", y="G3", data=df, color="#8FB8DE")
plt.xlabel("Past class failures"); plt.ylabel("Final grade (G3)"); plt.title("Final grade vs past failures")
plt.tight_layout(); plt.savefig(f"{FIG}/fig3_4_g3_vs_failures.png", dpi=200); plt.close()

num_all = df.select_dtypes(include=np.number).columns.tolist()
plt.figure(figsize=(8, 6.5))
sns.heatmap(df[num_all].corr(), cmap="coolwarm", center=0, annot=True, fmt=".1f", annot_kws={"size": 6})
plt.title("Correlation matrix of numeric attributes")
plt.tight_layout(); plt.savefig(f"{FIG}/fig3_5_correlation.png", dpi=200); plt.close()
corr = df[num_all].corr()["G3"].drop("G3").sort_values(key=abs, ascending=False).head(6)
res["top_corr_g3"] = [[k, float(v)] for k, v in corr.items()]

# ------------------------------------------------------------------ workflow figure
steps = ["Dataset", "EDA", "Preprocessing", "Feature\nEngineering", "Data Split",
         "Model Training", "Evaluation", "Model\nComparison", "Prediction"]
fig, ax = plt.subplots(figsize=(9, 3.2)); ax.axis("off"); ax.set_xlim(0, 10); ax.set_ylim(0, 4)
pos = [(1 + 2 * i, 3) for i in range(5)] + [(7 - 2 * i, 1) for i in range(4)]
for (x, y), s in zip(pos, steps):
    ax.add_patch(FancyBboxPatch((x - 0.8, y - 0.45), 1.6, 0.9, boxstyle="round,pad=0.05", fc="#DCE9F7", ec="#2F5D8C"))
    ax.text(x, y, s, ha="center", va="center", fontsize=8)
for i in range(len(pos) - 1):
    (x1, y1), (x2, y2) = pos[i], pos[i + 1]
    if y1 == y2:
        dx = 0.85 if x2 > x1 else -0.85
        ax.annotate("", xy=(x2 - dx, y2), xytext=(x1 + dx, y1), arrowprops=dict(arrowstyle="->"))
    else:
        ax.annotate("", xy=(x2, y2 + 0.5), xytext=(x1, y1 - 0.5), arrowprops=dict(arrowstyle="->"))
plt.tight_layout(); plt.savefig(f"{FIG}/fig5_1_workflow.png", dpi=200); plt.close()

# ------------------------------------------------------------------ modelling
def make_models():
    return {
        "Decision Tree": (DecisionTreeClassifier(random_state=RS),
                          {"clf__max_depth": [3, 5, 7, None], "clf__min_samples_leaf": [1, 5, 10],
                           "clf__criterion": ["gini", "entropy"]}),
        "Random Forest": (RandomForestClassifier(random_state=RS, n_jobs=-1),
                          {"clf__n_estimators": [100, 300], "clf__max_depth": [None, 5, 10],
                           "clf__min_samples_leaf": [1, 3]}),
        "Naive Bayes": (GaussianNB(), {"clf__var_smoothing": [1e-9, 1e-7, 1e-5, 1e-3, 1e-1]}),
        "KNN": (KNeighborsClassifier(),
                {"clf__n_neighbors": [3, 5, 7, 9, 11, 15], "clf__weights": ["uniform", "distance"]}),
    }

def encoder():
    try:
        return OneHotEncoder(handle_unknown="ignore", sparse_output=False)
    except TypeError:
        return OneHotEncoder(handle_unknown="ignore", sparse=False)

def run_experiment(drop_cols, tag, make_figs):
    X = df.drop(columns=["G3", "performance"] + drop_cols)
    y = df["performance"]
    Xtr, Xte, ytr, yte = train_test_split(X, y, test_size=0.2, random_state=RS, stratify=y)
    cat = X.select_dtypes(exclude=np.number).columns.tolist()
    num = X.select_dtypes(include=np.number).columns.tolist()
    pre = ColumnTransformer([("num", StandardScaler(), num), ("cat", encoder(), cat)])
    skf = StratifiedKFold(5, shuffle=True, random_state=RS)
    out = {"n_features": int(X.shape[1]), "n_train": int(len(Xtr)), "n_test": int(len(Xte)),
           "train_counts": {k: int(v) for k, v in ytr.value_counts().reindex(LABELS).fillna(0).items()},
           "test_counts": {k: int(v) for k, v in yte.value_counts().reindex(LABELS).fillna(0).items()},
           "models": {}}
    fitted = {}
    for name, (clf, grid) in make_models().items():
        gs = GridSearchCV(Pipeline([("pre", pre), ("clf", clf)]), grid, cv=skf, scoring="f1_macro", n_jobs=-1)
        gs.fit(Xtr, ytr)
        best = gs.best_estimator_
        pred = best.predict(Xte)
        p, r, f, _ = precision_recall_fscore_support(yte, pred, average="macro", zero_division=0)
        out["models"][name] = {
            "accuracy": float(accuracy_score(yte, pred)), "precision": float(p), "recall": float(r), "f1": float(f),
            "cv_accuracy": float(cross_val_score(best, Xtr, ytr, cv=skf, scoring="accuracy").mean()),
            "best_params": {k.replace("clf__", ""): (v if v is None or isinstance(v, str) else float(v)) for k, v in gs.best_params_.items()},
            "cm": confusion_matrix(yte, pred, labels=LABELS).tolist(),
            "report": classification_report(yte, pred, labels=LABELS, output_dict=True, zero_division=0),
        }
        fitted[name] = best
    if make_figs:
        fig, axs = plt.subplots(2, 2, figsize=(8, 6.5))
        for a, (name, m) in zip(axs.ravel(), out["models"].items()):
            sns.heatmap(np.array(m["cm"]), annot=True, fmt="d", cmap="Blues", cbar=False, ax=a,
                        xticklabels=LABELS, yticklabels=LABELS)
            a.set_title(name); a.set_xlabel("Predicted"); a.set_ylabel("Actual")
        plt.tight_layout(); plt.savefig(f"{FIG}/fig6_1_confusion_matrices.png", dpi=200); plt.close()

        names = list(out["models"])
        w = 0.2; xs = np.arange(len(names))
        plt.figure(figsize=(7, 3.8))
        for i, met in enumerate(["accuracy", "precision", "recall", "f1"]):
            plt.bar(xs + i * w, [out["models"][n][met] for n in names], w, label=met.capitalize() if met != "f1" else "F1 (macro)")
        plt.xticks(xs + 1.5 * w, names); plt.ylim(0, 1); plt.ylabel("Score"); plt.legend(ncol=4, fontsize=8, loc="upper center", bbox_to_anchor=(0.5, -0.1))
        plt.title("Test-set performance of the classifiers")
        plt.tight_layout(); plt.savefig(f"{FIG}/fig6_2_model_comparison.png", dpi=200); plt.close()

        imp = permutation_importance(fitted["Random Forest"], Xte, yte, n_repeats=20, random_state=RS, n_jobs=-1)
        order = np.argsort(imp.importances_mean)[::-1][:10]
        res["importance"] = [[X.columns[i], float(imp.importances_mean[i]), float(imp.importances_std[i])] for i in order]
        plt.figure(figsize=(6.5, 4))
        plt.barh([X.columns[i] for i in order][::-1], [imp.importances_mean[i] for i in order][::-1], color="#4C72B0")
        plt.xlabel("Mean decrease in accuracy (permutation)"); plt.title("Top 10 influencing factors (Random Forest)")
        plt.tight_layout(); plt.savefig(f"{FIG}/fig6_3_feature_importance.png", dpi=200); plt.close()

        rf = fitted["Random Forest"]
        samp = Xte.iloc[:5].copy()
        pr = rf.predict(samp)
        cols = [c for c in ["studytime", "failures", "absences", "Medu", "higher"] if c in samp.columns]
        res["samples"] = [[str(i)] + [str(samp.loc[i, c]) for c in cols] + [str(y.loc[i]), str(pr[k])]
                          for k, i in enumerate(samp.index)]
        res["sample_cols"] = cols
    return out

res["experiments"]["without_g1_g2"] = run_experiment(["G1", "G2"], "without_g1_g2", True)
res["experiments"]["with_g1_g2"] = run_experiment([], "with_g1_g2", False)

with open(os.path.join(OUT, "results.json"), "w") as fh:
    json.dump(res, fh, indent=2)
print("Done. Results in", OUT)
for tag, e in res["experiments"].items():
    print("\n==", tag)
    for n, m in e["models"].items():
        print(f"{n:14s} acc={m['accuracy']:.3f} f1={m['f1']:.3f} cv={m['cv_accuracy']:.3f} {m['best_params']}")
