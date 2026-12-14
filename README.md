# Prediksi Tingkat Obesitas — Project UAS Machine Learning

**Aplikasi online:** https://projectmlobesitas.streamlit.app/

Klasifikasi 7 tingkat obesitas dari kebiasaan makan dan aktivitas fisik (dataset
[UCI Estimation of Obesity Levels](https://doi.org/10.24432/C5H31Z)) menggunakan Random Forest
yang di-tuning dengan GridSearchCV + 5-fold cross-validation, lalu di-deploy dengan Streamlit.

Model **tidak memakai tinggi, berat, dan BMI**, karena label dataset ditentukan dari BMI (target leakage).

## Hasil

| Model | Train Acc | Test Acc | F1 macro | Gap train-test |
|---|---|---|---|---|
| Random Forest default (UTS) | 0,984 | 0,778 | 0,771 | 0,207 |
| **Random Forest tuned 1-SE (UAS)** | 0,897 | 0,761 | 0,750 | **0,137** |

Model final (`max_depth=10`, `min_samples_leaf=2`, `max_features='sqrt'`, `n_estimators=200`) dipilih dengan
aturan *one-standard-error*: overfitting berkurang sekitar sepertiga, dengan akurasi yang setara secara statistik.

## Menjalankan aplikasi

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Struktur

| File | Isi |
|---|---|
| `Data_Preparation_Obesity.ipynb` | Persiapan data (UTS) |
| `Modelling_Evaluation_Obesity.ipynb` | Modelling dan evaluasi (UTS) |
| `UAS_Tuning_Deployment_Obesity.ipynb` | Tuning, evaluasi, simpan model, pembuatan `app.py` (UAS) |
| `obesity_features.py` | Cleaning, encoding, feature engineering (dipakai notebook & aplikasi) |
| `app.py` | Aplikasi Streamlit |
| `model/` | Model final (`.joblib`) dan metrik |
| `figures/` | Grafik evaluasi dan screenshot aplikasi |
| `laporan/build_laporan.py` | Skrip pembuat laporan Word |

*Hasil prediksi aplikasi bukan diagnosis medis.*
