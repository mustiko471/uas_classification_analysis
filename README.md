# UAS Big Data and Visualization - Kelompok 2: Klasifikasi

Proyek ini berisi implementasi analisis klasifikasi menggunakan Python dan framework Streamlit sesuai petunjuk UAS. Kasus yang digunakan adalah klasifikasi **Breast Cancer Wisconsin Diagnostic** dengan target `Malignant` dan `Benign`.

## Struktur folder

```text
uas_klasifikasi_streamlit/
├── app.py
├── analysis_pipeline.py
├── requirements.txt
├── data/
│   └── breast_cancer_wisconsin.csv
├── outputs/
│   ├── figures/
│   ├── tables/
│   └── hasil_ringkas.txt
└── docs/
    └── laporan_uas_klasifikasi_breast_cancer.docx
```

## Cara menjalankan aplikasi Streamlit

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Cara mereproduksi hasil analisis tanpa Streamlit

```bash
python analysis_pipeline.py
```

Script tersebut akan menghasilkan ulang file CSV dataset, tabel evaluasi, dan gambar yang dipakai di laporan.

## Dataset

Dataset: Breast Cancer Wisconsin (Diagnostic)  
Sumber: UCI Machine Learning Repository  
DOI: 10.24432/C5DW2B  
Jumlah data: 569 sampel  
Jumlah fitur: 30 fitur numerik  
Target: `target_malignant`, dengan 1 = malignant dan 0 = benign.

## Model yang dibandingkan

1. Logistic Regression
2. K-Nearest Neighbor
3. Support Vector Machine
4. Random Forest

Metrik evaluasi utama: accuracy, precision malignant, recall malignant, F1-score malignant, ROC-AUC, dan confusion matrix.
