"""Pipeline analisis klasifikasi Breast Cancer Wisconsin Diagnostic.

File ini dapat dijalankan tanpa Streamlit untuk mereproduksi dataset CSV,
ringkasan EDA, metrik evaluasi, dan gambar statis yang dipakai dalam laporan.

Cara menjalankan:
    python analysis_pipeline.py
"""
from __future__ import annotations

from pathlib import Path
from typing import Dict, Tuple

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from sklearn.datasets import load_breast_cancer
from sklearn.decomposition import PCA
from sklearn.ensemble import RandomForestClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import (
    accuracy_score,
    confusion_matrix,
    f1_score,
    precision_score,
    recall_score,
    roc_auc_score,
    roc_curve,
)
from sklearn.model_selection import StratifiedKFold, cross_val_score, train_test_split
from sklearn.neighbors import KNeighborsClassifier
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import StandardScaler
from sklearn.svm import SVC

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "outputs"
FIG_DIR = OUTPUT_DIR / "figures"
TABLE_DIR = OUTPUT_DIR / "tables"
RANDOM_STATE = 42


def load_dataset() -> tuple[pd.DataFrame, pd.DataFrame, pd.Series]:
    """Memuat dataset dari sklearn dan menyimpan salinan CSV.

    Target diubah agar kelas yang menjadi perhatian, malignant, bernilai 1.
    Pada sklearn target asli adalah 0=malignant dan 1=benign.
    """
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    dataset = load_breast_cancer()
    X = pd.DataFrame(dataset.data, columns=dataset.feature_names)
    y = pd.Series((dataset.target == 0).astype(int), name="target_malignant")

    df = X.copy()
    df["diagnosis"] = np.where(y == 1, "Malignant", "Benign")
    df["target_malignant"] = y
    df.to_csv(DATA_DIR / "breast_cancer_wisconsin.csv", index=False)
    return df, X, y


def build_models() -> Dict[str, Pipeline]:
    """Mendefinisikan model klasifikasi yang dibandingkan."""
    return {
        "Logistic Regression": Pipeline(
            [
                ("scaler", StandardScaler()),
                ("model", LogisticRegression(max_iter=5000, class_weight="balanced", random_state=RANDOM_STATE)),
            ]
        ),
        "K-Nearest Neighbor": Pipeline(
            [("scaler", StandardScaler()), ("model", KNeighborsClassifier(n_neighbors=5))]
        ),
        "Support Vector Machine": Pipeline(
            [
                ("scaler", StandardScaler()),
                (
                    "model",
                    SVC(
                        kernel="rbf",
                        C=1.0,
                        gamma="scale",
                        probability=True,
                        class_weight="balanced",
                        random_state=RANDOM_STATE,
                    ),
                ),
            ]
        ),
        "Random Forest": Pipeline(
            [("model", RandomForestClassifier(n_estimators=300, random_state=RANDOM_STATE, class_weight="balanced"))]
        ),
    }


def evaluate_models(X: pd.DataFrame, y: pd.Series) -> Tuple[pd.DataFrame, dict, dict]:
    """Melatih dan mengevaluasi model dengan hold-out test dan 5-fold CV."""
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=RANDOM_STATE, stratify=y
    )
    models = build_models()
    rows = []
    roc_data = {}
    fitted_models = {}
    skf = StratifiedKFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)

    for name, model in models.items():
        model.fit(X_train, y_train)
        fitted_models[name] = model
        pred = model.predict(X_test)
        proba = model.predict_proba(X_test)[:, 1]
        cv_scores = cross_val_score(model, X, y, cv=skf, scoring="f1")
        cm = confusion_matrix(y_test, pred, labels=[1, 0])
        fpr, tpr, _ = roc_curve(y_test, proba)
        auc = roc_auc_score(y_test, proba)
        roc_data[name] = {"fpr": fpr, "tpr": tpr, "auc": auc, "cm": cm}
        rows.append(
            {
                "Model": name,
                "Accuracy": accuracy_score(y_test, pred),
                "Precision_Malignant": precision_score(y_test, pred, pos_label=1),
                "Recall_Malignant": recall_score(y_test, pred, pos_label=1),
                "F1_Malignant": f1_score(y_test, pred, pos_label=1),
                "ROC_AUC": auc,
                "CV_F1_Mean": cv_scores.mean(),
                "CV_F1_Std": cv_scores.std(),
                "TP_Malignant": int(cm[0, 0]),
                "FN_Malignant": int(cm[0, 1]),
                "FP_Malignant": int(cm[1, 0]),
                "TN_Benign": int(cm[1, 1]),
            }
        )

    results = pd.DataFrame(rows).sort_values(
        by=["F1_Malignant", "Recall_Malignant", "ROC_AUC"], ascending=False
    )
    return results, roc_data, fitted_models


def save_tables_and_figures(df: pd.DataFrame, X: pd.DataFrame, y: pd.Series, results: pd.DataFrame, roc_data: dict, fitted_models: dict) -> None:
    """Menyimpan tabel dan gambar untuk laporan."""
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    TABLE_DIR.mkdir(parents=True, exist_ok=True)

    summary = pd.DataFrame(
        {
            "jumlah_baris": [len(df)],
            "jumlah_fitur_numerik": [X.shape[1]],
            "missing_value_total": [int(df.isna().sum().sum())],
            "kelas_malignant": [int((df["target_malignant"] == 1).sum())],
            "kelas_benign": [int((df["target_malignant"] == 0).sum())],
        }
    )
    summary.to_csv(TABLE_DIR / "ringkasan_dataset.csv", index=False)

    class_counts = df["diagnosis"].value_counts().rename_axis("diagnosis").reset_index(name="jumlah")
    class_counts.to_csv(TABLE_DIR / "distribusi_kelas.csv", index=False)

    corr = (
        df.drop(columns=["diagnosis"])
        .corr(numeric_only=True)["target_malignant"]
        .drop("target_malignant")
        .sort_values(key=lambda s: s.abs(), ascending=False)
    )
    top_corr = corr.head(10).reset_index()
    top_corr.columns = ["fitur", "korelasi_dengan_malignant"]
    top_corr.to_csv(TABLE_DIR / "top_korelasi_fitur.csv", index=False)

    results_rounded = results.copy()
    for col in results_rounded.columns:
        if results_rounded[col].dtype.kind in "fc":
            results_rounded[col] = results_rounded[col].round(4)
    results_rounded.to_csv(TABLE_DIR / "hasil_evaluasi_model.csv", index=False)

    plt.figure(figsize=(6, 4))
    class_counts_plot = class_counts.set_index("diagnosis").reindex(["Malignant", "Benign"])
    plt.bar(class_counts_plot.index, class_counts_plot["jumlah"])
    plt.title("Distribusi Kelas Diagnosis")
    plt.xlabel("Diagnosis")
    plt.ylabel("Jumlah Sampel")
    plt.tight_layout()
    plt.savefig(FIG_DIR / "gambar_1_distribusi_kelas.png", dpi=220)
    plt.close()

    feature = "mean concave points"
    plt.figure(figsize=(7, 5))
    vals = [df.loc[df["diagnosis"] == "Malignant", feature], df.loc[df["diagnosis"] == "Benign", feature]]
    plt.boxplot(vals, labels=["Malignant", "Benign"], showfliers=False)
    plt.title("Sebaran Mean Concave Points menurut Kelas")
    plt.xlabel("Diagnosis")
    plt.ylabel("Mean Concave Points")
    plt.tight_layout()
    plt.savefig(FIG_DIR / "gambar_2_boxplot_mean_concave_points.png", dpi=220)
    plt.close()

    sel = top_corr["fitur"].head(10).tolist() + ["target_malignant"]
    corr_mat = df[sel].corr(numeric_only=True)
    plt.figure(figsize=(8, 6))
    im = plt.imshow(corr_mat, aspect="auto")
    plt.colorbar(im, fraction=0.046, pad=0.04)
    plt.xticks(range(len(sel)), sel, rotation=90, fontsize=7)
    plt.yticks(range(len(sel)), sel, fontsize=7)
    plt.title("Korelasi 10 Fitur Teratas dengan Target Malignant")
    plt.tight_layout()
    plt.savefig(FIG_DIR / "gambar_3_heatmap_korelasi.png", dpi=220)
    plt.close()

    pca = Pipeline([("scaler", StandardScaler()), ("pca", PCA(n_components=2, random_state=RANDOM_STATE))])
    X_pca = pca.fit_transform(X)
    plt.figure(figsize=(7, 5))
    for cls, name in [(1, "Malignant"), (0, "Benign")]:
        idx = y == cls
        plt.scatter(X_pca[idx, 0], X_pca[idx, 1], s=18, alpha=0.7, label=name)
    plt.title("Visualisasi PCA 2 Dimensi")
    plt.xlabel("PC1")
    plt.ylabel("PC2")
    plt.legend()
    plt.tight_layout()
    plt.savefig(FIG_DIR / "gambar_4_pca.png", dpi=220)
    plt.close()

    plt.figure(figsize=(7, 5))
    for name, data in roc_data.items():
        plt.plot(data["fpr"], data["tpr"], label=f"{name} (AUC={data['auc']:.3f})")
    plt.plot([0, 1], [0, 1], linestyle="--")
    plt.title("Kurva ROC Perbandingan Model")
    plt.xlabel("False Positive Rate")
    plt.ylabel("True Positive Rate")
    plt.legend(fontsize=8)
    plt.tight_layout()
    plt.savefig(FIG_DIR / "gambar_5_roc_curve.png", dpi=220)
    plt.close()

    plt.figure(figsize=(8, 5))
    met_df = results.sort_values("F1_Malignant", ascending=True)
    y_pos = np.arange(len(met_df))
    plt.barh(y_pos, met_df["F1_Malignant"])
    plt.yticks(y_pos, met_df["Model"])
    plt.xlabel("F1-score Kelas Malignant")
    plt.title("Perbandingan F1-score Model")
    plt.xlim(0, 1.0)
    for i, v in enumerate(met_df["F1_Malignant"]):
        plt.text(v + 0.005, i, f"{v:.3f}", va="center")
    plt.tight_layout()
    plt.savefig(FIG_DIR / "gambar_6_perbandingan_f1.png", dpi=220)
    plt.close()

    best = results.iloc[0]["Model"]
    cm = roc_data[best]["cm"]
    plt.figure(figsize=(5, 4))
    im = plt.imshow(cm)
    plt.colorbar(im, fraction=0.046, pad=0.04)
    plt.xticks([0, 1], ["Pred Malignant", "Pred Benign"], rotation=20, ha="right")
    plt.yticks([0, 1], ["Aktual Malignant", "Aktual Benign"])
    for i in range(2):
        for j in range(2):
            plt.text(j, i, str(cm[i, j]), ha="center", va="center")
    plt.title(f"Confusion Matrix - {best}")
    plt.tight_layout()
    plt.savefig(FIG_DIR / "gambar_7_confusion_matrix_terbaik.png", dpi=220)
    plt.close()

    rf = fitted_models["Random Forest"]
    imp = pd.DataFrame(
        {"fitur": X.columns, "importance": rf.named_steps["model"].feature_importances_}
    ).sort_values("importance", ascending=False).head(10)
    imp.to_csv(TABLE_DIR / "feature_importance_random_forest.csv", index=False)
    plt.figure(figsize=(8, 5))
    imp_plot = imp.sort_values("importance")
    plt.barh(np.arange(len(imp_plot)), imp_plot["importance"])
    plt.yticks(np.arange(len(imp_plot)), imp_plot["fitur"], fontsize=8)
    plt.xlabel("Importance")
    plt.title("10 Fitur Terpenting Random Forest")
    plt.tight_layout()
    plt.savefig(FIG_DIR / "gambar_8_feature_importance_rf.png", dpi=220)
    plt.close()

    with open(OUTPUT_DIR / "hasil_ringkas.txt", "w", encoding="utf-8") as f:
        f.write(results_rounded.to_string(index=False))
        f.write("\n\nModel terbaik: " + str(best))
        f.write(f"\nDataset: {len(df)} baris, {X.shape[1]} fitur numerik")


def main() -> None:
    df, X, y = load_dataset()
    results, roc_data, fitted_models = evaluate_models(X, y)
    save_tables_and_figures(df, X, y, results, roc_data, fitted_models)
    print(results.round(4).to_string(index=False))


if __name__ == "__main__":
    main()
