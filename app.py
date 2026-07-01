"""Aplikasi Streamlit untuk UAS Big Data and Visualization - Kelompok 2.

Topik: Klasifikasi tumor payudara benign/malignant menggunakan dataset publik
Breast Cancer Wisconsin Diagnostic dari UCI Machine Learning Repository.

Cara menjalankan:
    streamlit run app.py
"""
from __future__ import annotations

from pathlib import Path
from typing import Dict

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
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
DATA_PATH = BASE_DIR / "data" / "breast_cancer_wisconsin.csv"
RANDOM_STATE = 42

st.set_page_config(
    page_title="UAS Klasifikasi - Breast Cancer Wisconsin",
    page_icon="📊",
    layout="wide",
)


@st.cache_data
def load_data() -> tuple[pd.DataFrame, pd.DataFrame, pd.Series]:
    df = pd.read_csv(DATA_PATH)
    X = df.drop(columns=["diagnosis", "target_malignant"])
    y = df["target_malignant"].astype(int)
    return df, X, y


def build_models() -> Dict[str, Pipeline]:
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


@st.cache_data(show_spinner=False)
def pca_projection(X: pd.DataFrame) -> pd.DataFrame:
    pipe = Pipeline([("scaler", StandardScaler()), ("pca", PCA(n_components=2, random_state=RANDOM_STATE))])
    coords = pipe.fit_transform(X)
    return pd.DataFrame({"PC1": coords[:, 0], "PC2": coords[:, 1]})


@st.cache_resource(show_spinner=True)
def train_and_evaluate(test_size: float) -> tuple[pd.DataFrame, dict, dict, pd.DataFrame, pd.Series, pd.DataFrame, pd.Series]:
    df, X, y = load_data()
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=test_size, random_state=RANDOM_STATE, stratify=y
    )
    models = build_models()
    results = []
    fitted = {}
    roc_data = {}
    skf = StratifiedKFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE)

    for name, model in models.items():
        model.fit(X_train, y_train)
        pred = model.predict(X_test)
        proba = model.predict_proba(X_test)[:, 1]
        cv_scores = cross_val_score(model, X, y, cv=skf, scoring="f1")
        cm = confusion_matrix(y_test, pred, labels=[1, 0])
        fpr, tpr, _ = roc_curve(y_test, proba)
        fitted[name] = model
        roc_data[name] = {"fpr": fpr, "tpr": tpr, "auc": roc_auc_score(y_test, proba), "cm": cm}
        results.append(
            {
                "Model": name,
                "Accuracy": accuracy_score(y_test, pred),
                "Precision malignant": precision_score(y_test, pred, pos_label=1),
                "Recall malignant": recall_score(y_test, pred, pos_label=1),
                "F1 malignant": f1_score(y_test, pred, pos_label=1),
                "ROC-AUC": roc_auc_score(y_test, proba),
                "CV F1 mean": cv_scores.mean(),
                "CV F1 std": cv_scores.std(),
                "TP malignant": int(cm[0, 0]),
                "FN malignant": int(cm[0, 1]),
                "FP malignant": int(cm[1, 0]),
                "TN benign": int(cm[1, 1]),
            }
        )
    results_df = pd.DataFrame(results).sort_values(
        by=["F1 malignant", "Recall malignant", "ROC-AUC"], ascending=False
    )
    return results_df, roc_data, fitted, X_train, y_train, X_test, y_test


# Header
st.title("Klasifikasi Breast Cancer Wisconsin Diagnostic")
st.caption("UAS Big Data and Visualization - Kelompok 2: Classification")

with st.sidebar:
    st.header("Pengaturan")
    test_size = st.slider("Proporsi data uji", min_value=0.10, max_value=0.40, value=0.20, step=0.05)
    st.info("Target yang dievaluasi sebagai kelas positif adalah malignant = 1. Dataset disertakan pada folder data.")

# Load data
try:
    df, X, y = load_data()
except FileNotFoundError:
    st.error("File data tidak ditemukan. Pastikan data/breast_cancer_wisconsin.csv tersedia.")
    st.stop()

results_df, roc_data, fitted_models, X_train, y_train, X_test, y_test = train_and_evaluate(test_size)
best_model_name = results_df.iloc[0]["Model"]

metric_cols = st.columns(5)
metric_cols[0].metric("Jumlah sampel", f"{len(df):,}")
metric_cols[1].metric("Jumlah fitur", X.shape[1])
metric_cols[2].metric("Missing value", int(df.isna().sum().sum()))
metric_cols[3].metric("Malignant", int(y.sum()))
metric_cols[4].metric("Model terbaik", best_model_name)

eda_tab, prep_tab, model_tab, predict_tab, rec_tab = st.tabs(
    ["1. Dataset & EDA", "2. Preprocessing", "3. Model & Evaluasi", "4. Simulasi Prediksi", "5. Interpretasi & Rekomendasi"]
)

with eda_tab:
    st.subheader("Sumber dan struktur data")
    st.write(
        "Dataset publik yang digunakan adalah Breast Cancer Wisconsin Diagnostic dari UCI Machine Learning Repository. "
        "Data terdiri dari 569 sampel, 30 fitur numerik hasil ekstraksi citra FNA, dan target diagnosis benign/malignant."
    )
    st.dataframe(df.head(20), use_container_width=True)

    col1, col2 = st.columns(2)
    with col1:
        counts = df["diagnosis"].value_counts().reset_index()
        counts.columns = ["diagnosis", "jumlah"]
        fig = px.bar(counts, x="diagnosis", y="jumlah", title="Distribusi Kelas Diagnosis")
        st.plotly_chart(fig, use_container_width=True)
    with col2:
        fig = px.box(df, x="diagnosis", y="mean concave points", title="Mean Concave Points menurut Kelas")
        st.plotly_chart(fig, use_container_width=True)

    st.subheader("Korelasi fitur")
    corr = df.drop(columns=["diagnosis"]).corr(numeric_only=True)["target_malignant"].drop("target_malignant")
    top_corr = corr.abs().sort_values(ascending=False).head(10).index.tolist()
    corr_matrix = df[top_corr + ["target_malignant"]].corr(numeric_only=True)
    fig = px.imshow(corr_matrix, text_auto=".2f", title="Korelasi 10 Fitur Teratas dengan Target Malignant")
    st.plotly_chart(fig, use_container_width=True)

    coords = pca_projection(X)
    pca_df = coords.copy()
    pca_df["diagnosis"] = df["diagnosis"]
    fig = px.scatter(pca_df, x="PC1", y="PC2", color="diagnosis", title="Visualisasi PCA 2 Dimensi")
    st.plotly_chart(fig, use_container_width=True)

with prep_tab:
    st.subheader("Tahapan preprocessing")
    st.write(
        "1. Memeriksa missing value; hasilnya tidak ada nilai hilang.\n\n"
        "2. Mengubah target menjadi binary dengan malignant = 1 dan benign = 0 agar recall malignant dapat dievaluasi langsung.\n\n"
        "3. Melakukan pembagian data train-test secara stratified sehingga proporsi kelas tetap terjaga.\n\n"
        "4. Standardisasi fitur diterapkan pada Logistic Regression, KNN, dan SVM karena model-model tersebut sensitif terhadap skala fitur. "
        "Random Forest tidak memerlukan standardisasi karena berbasis pohon keputusan."
    )
    st.dataframe(
        pd.DataFrame(
            {
                "Tahap": ["Missing value", "Encoding target", "Train-test split", "Scaling"],
                "Keputusan": [
                    "Tidak ada imputasi karena missing value = 0",
                    "Malignant=1, Benign=0",
                    f"Stratified split dengan test_size={test_size:.2f}",
                    "StandardScaler untuk LR, KNN, dan SVM",
                ],
            }
        ),
        use_container_width=True,
    )

with model_tab:
    st.subheader("Perbandingan model klasifikasi")
    st.write("Empat algoritma diuji: Logistic Regression, K-Nearest Neighbor, Support Vector Machine, dan Random Forest.")
    st.dataframe(results_df.round(4), use_container_width=True)

    fig = px.bar(
        results_df,
        x="Model",
        y=["Accuracy", "Precision malignant", "Recall malignant", "F1 malignant", "ROC-AUC"],
        barmode="group",
        title="Perbandingan Metrik Model",
    )
    st.plotly_chart(fig, use_container_width=True)

    roc_fig = go.Figure()
    for name, data in roc_data.items():
        roc_fig.add_trace(go.Scatter(x=data["fpr"], y=data["tpr"], mode="lines", name=f"{name} AUC={data['auc']:.3f}"))
    roc_fig.add_trace(go.Scatter(x=[0, 1], y=[0, 1], mode="lines", name="Baseline", line=dict(dash="dash")))
    roc_fig.update_layout(title="Kurva ROC", xaxis_title="False Positive Rate", yaxis_title="True Positive Rate")
    st.plotly_chart(roc_fig, use_container_width=True)

    selected_model = st.selectbox("Pilih model untuk melihat confusion matrix", results_df["Model"].tolist())
    cm = roc_data[selected_model]["cm"]
    cm_df = pd.DataFrame(cm, index=["Aktual Malignant", "Aktual Benign"], columns=["Pred Malignant", "Pred Benign"])
    st.dataframe(cm_df, use_container_width=True)

    if "Random Forest" in fitted_models:
        rf_model = fitted_models["Random Forest"].named_steps["model"]
        importance = pd.DataFrame({"fitur": X.columns, "importance": rf_model.feature_importances_}).sort_values(
            "importance", ascending=False
        ).head(10)
        fig = px.bar(importance.sort_values("importance"), x="importance", y="fitur", orientation="h", title="10 Fitur Terpenting Random Forest")
        st.plotly_chart(fig, use_container_width=True)

with predict_tab:
    st.subheader("Simulasi prediksi dari sampel data")
    st.write(
        "Pilih satu baris data uji untuk melihat probabilitas malignant. Fitur dapat digunakan sebagai contoh cara model melakukan klasifikasi."
    )
    idx = st.slider("Index sampel pada data uji", min_value=0, max_value=len(X_test) - 1, value=0)
    model_name = st.selectbox("Model prediksi", list(fitted_models.keys()), index=list(fitted_models.keys()).index(best_model_name))
    model = fitted_models[model_name]
    sample = X_test.iloc[[idx]]
    pred = int(model.predict(sample)[0])
    prob = float(model.predict_proba(sample)[:, 1][0])
    actual = int(y_test.iloc[idx])

    col1, col2, col3 = st.columns(3)
    col1.metric("Prediksi", "Malignant" if pred == 1 else "Benign")
    col2.metric("Probabilitas malignant", f"{prob:.3f}")
    col3.metric("Aktual", "Malignant" if actual == 1 else "Benign")
    st.dataframe(sample.T.rename(columns={sample.index[0]: "nilai_fitur"}), use_container_width=True)

with rec_tab:
    st.subheader("Interpretasi dan rekomendasi")
    st.write(
        f"Model terbaik pada konfigurasi saat ini adalah **{best_model_name}** berdasarkan F1-score kelas malignant. "
        "Pada konteks klasifikasi kesehatan, recall malignant penting karena kesalahan false negative berarti kasus malignant diprediksi benign. "
        "Sistem ini sebaiknya diposisikan sebagai alat bantu analisis data, bukan pengganti keputusan klinis."
    )
    st.write(
        "Rekomendasi pengembangan: lakukan validasi pada data eksternal, uji pembagian data berulang, tuning hyperparameter, "
        "dan tambahkan pendekatan explainable AI seperti SHAP/LIME apabila sistem dipakai untuk mendukung penjelasan keputusan."
    )
