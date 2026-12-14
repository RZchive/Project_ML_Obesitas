"""Aplikasi Streamlit: Estimasi Tingkat Obesitas dari Kebiasaan Makan dan Aktivitas Fisik.

Jalankan:  streamlit run app.py
"""
import json
from pathlib import Path

import joblib
import pandas as pd
import streamlit as st

from obesity_features import CLASS_LABELS_ID, CLASS_NAMES, to_features_A

ROOT = Path(__file__).parent
st.set_page_config(page_title="Prediksi Tingkat Obesitas", page_icon="⚖️", layout="wide")


@st.cache_resource
def load_model():
    return joblib.load(ROOT / "model" / "rf_obesity_tuned.joblib")


@st.cache_data
def load_metrics():
    return json.loads((ROOT / "model" / "metrics.json").read_text())


bundle, M = load_model(), load_metrics()
model = bundle["model"]


def bmi_category(bmi):
    if bmi < 18.5: return "Berat badan kurang"
    if bmi < 25: return "Normal"
    if bmi < 30: return "Kelebihan berat badan"
    if bmi < 35: return "Obesitas I"
    if bmi < 40: return "Obesitas II"
    return "Obesitas III"


st.sidebar.title("⚖️ Prediksi Obesitas")
page = st.sidebar.radio("Halaman", ["Prediksi", "Performa Model", "Tentang"])
st.sidebar.caption("Model: Random Forest (tuned, GridSearchCV 5-fold)\n\n"
                   "Dataset: UCI Estimation of Obesity Levels")

# ===================================================================== PREDIKSI
if page == "Prediksi":
    st.title("Estimasi Tingkat Obesitas")
    st.write("Isi kuesioner kebiasaan makan dan aktivitas di bawah ini. Model **tidak memakai "
             "berat dan tinggi badan**: prediksi hanya berasal dari kebiasaan hidup.")

    with st.form("kuesioner"):
        c1, c2, c3 = st.columns(3)
        with c1:
            st.subheader("Data diri")
            gender = st.radio("Jenis kelamin", ["Female", "Male"], horizontal=True,
                              format_func=lambda x: "Perempuan" if x == "Female" else "Laki-laki")
            age = st.number_input("Usia (tahun)", 14, 61, 21)
            family = st.radio("Ada keluarga dengan kelebihan berat badan?", ["yes", "no"],
                              horizontal=True, format_func=lambda x: "Ya" if x == "yes" else "Tidak")
            smoke = st.radio("Merokok?", ["no", "yes"], horizontal=True,
                             format_func=lambda x: "Ya" if x == "yes" else "Tidak")
        with c2:
            st.subheader("Pola makan")
            favc = st.radio("Sering makan makanan tinggi kalori?", ["yes", "no"], horizontal=True,
                            format_func=lambda x: "Ya" if x == "yes" else "Tidak")
            fcvc = st.select_slider("Seberapa sering makan sayur?", [1, 2, 3], 2,
                                    format_func={1: "Tidak pernah", 2: "Kadang", 3: "Selalu"}.get)
            ncp = st.select_slider("Makan utama per hari", [1, 2, 3, 4], 3,
                                   format_func={1: "1x", 2: "2x", 3: "3x", 4: "> 3x"}.get)
            freq = {"no": "Tidak", "Sometimes": "Kadang", "Frequently": "Sering", "Always": "Selalu"}
            caec = st.selectbox("Ngemil di antara waktu makan", list(freq), 1, format_func=freq.get)
            ch2o = st.select_slider("Minum air per hari", [1, 2, 3], 2,
                                    format_func={1: "< 1 L", 2: "1-2 L", 3: "> 2 L"}.get)
            calc = st.selectbox("Konsumsi alkohol", ["no", "Sometimes", "Frequently"], 0,
                                format_func=freq.get)
        with c3:
            st.subheader("Aktivitas")
            scc = st.radio("Memantau asupan kalori?", ["no", "yes"], horizontal=True,
                           format_func=lambda x: "Ya" if x == "yes" else "Tidak")
            faf = st.select_slider("Olahraga per minggu", [0, 1, 2, 3], 1,
                                   format_func={0: "Tidak", 1: "1-2 hari", 2: "2-4 hari",
                                                3: "4-5 hari"}.get)
            tue = st.select_slider("Waktu pakai gawai per hari", [0, 1, 2], 1,
                                   format_func={0: "0-2 jam", 1: "3-5 jam", 2: "> 5 jam"}.get)
            mt = {"Public_Transportation": "Transportasi umum", "Automobile": "Mobil",
                  "Motorbike": "Motor", "Bike": "Sepeda", "Walking": "Jalan kaki"}
            mtrans = st.selectbox("Transportasi utama", list(mt), 0, format_func=mt.get)
            with st.expander("Opsional: hitung BMI (tidak dipakai model)"):
                h = st.number_input("Tinggi (cm)", 120.0, 220.0, 165.0)
                w = st.number_input("Berat (kg)", 30.0, 200.0, 60.0)
        submit = st.form_submit_button("Prediksi", type="primary", use_container_width=True)

    if submit:
        raw = pd.DataFrame([{"gender": gender, "age": age, "family_history": family, "favc": favc,
                             "fcvc": fcvc, "ncp": ncp, "caec": caec, "smoke": smoke, "ch2o": ch2o,
                             "scc": scc, "faf": faf, "tue": tue, "calc": calc, "mtrans": mtrans}])
        X = to_features_A(raw)
        proba = model.predict_proba(X)[0]
        k = int(proba.argmax())
        st.divider()
        r1, r2 = st.columns([1, 1.4])
        with r1:
            st.metric("Hasil prediksi", CLASS_LABELS_ID[CLASS_NAMES[k]])
            st.write(f"Probabilitas kelas ini menurut model: **{proba[k]:.0%}**")
            bmi = w / (h / 100) ** 2
            st.info(f"BMI dari tinggi & berat yang diisi: **{bmi:.1f}** ({bmi_category(bmi)}). "
                    "Ini hanya hitungan rumus WHO sebagai pembanding, bukan hasil model.")
            st.caption("Fitur turunan yang dihitung: "
                       f"diet_score = {X.diet_score.iloc[0]:.2f}, "
                       f"activity_score = {X.activity_score.iloc[0]}, "
                       f"age_group = {X.age_group.iloc[0]}")
        with r2:
            short = ["1. BB Kurang", "2. Normal", "3. Overweight I", "4. Overweight II",
                     "5. Obesitas I", "6. Obesitas II", "7. Obesitas III"]
            p = pd.DataFrame({"Kelas": short, "Probabilitas": proba}).set_index("Kelas")
            st.write("**Probabilitas setiap kelas**")
            st.bar_chart(p, horizontal=True, height=300)
        st.warning("Hasil ini adalah estimasi model pembelajaran mesin untuk keperluan tugas kuliah, "
                   "bukan diagnosis medis. Akurasi model pada data uji sekitar "
                   f"{M['results'][-1]['Test Acc']:.0%}.")
        with st.expander("Kenapa hasilnya kadang terasa tidak masuk akal?"):
            st.markdown(
                "Model hanya meniru pola di dataset, dan dataset ini punya pola yang terbalik dengan logika "
                "kesehatan. Contohnya, hampir semua responden kelas obesitas menjawab ngemil **\"Kadang\"**, "
                "sedangkan yang menjawab **\"Sering\"** kebanyakan berada di kelas BB Kurang dan Normal. "
                "Akibatnya, mengganti jawaban ngemil dari \"Kadang\" ke \"Sering\" justru menggeser hasil ke Normal.\n\n"
                "Penyebabnya, kelas obesitas hampir seluruhnya data sintetis (SMOTE) yang dikembangkan dari sedikit "
                "responden asli (Obesitas III hanya dari 3 orang), sedangkan kelas Normal berisi responden asli dengan "
                "jawaban yang beragam. Jadi hasil prediksi menunjukkan **kemiripan dengan pola dataset**, bukan "
                "hubungan sebab-akibat. Detailnya ada di halaman Performa Model.")

# ===================================================================== PERFORMA
elif page == "Performa Model":
    st.title("Performa Model")
    res = pd.DataFrame(M["results"]).set_index("Model")
    t = res.loc["Random Forest (tuned 1-SE)"]
    c = st.columns(4)
    c[0].metric("Test accuracy", f"{t['Test Acc']:.3f}")
    c[1].metric("F1 macro", f"{t['F1']:.3f}")
    c[2].metric("CV F1 (5-fold)", f"{t['CV F1 mean']:.3f} ± {t['CV F1 std']:.3f}")
    c[3].metric("Gap train-test", f"{t['Gap']:.3f}",
                f"{t['Gap'] - res.loc['Random Forest (default)', 'Gap']:+.3f} vs default",
                delta_color="inverse")
    st.subheader("Perbandingan model (data test 418 baris)")
    st.dataframe(res.style.format("{:.4f}"), use_container_width=True)
    st.write("Hyperparameter terpilih (GridSearchCV + aturan 1-SE):", M["best_params"])
    for f, cap in [("02_perbandingan_model.png", "Train vs test"),
                   ("03_grid_heatmap.png", "Hasil GridSearch: F1 validasi dan gap overfitting"),
                   ("04_confusion_matrix.png", "Confusion matrix sebelum vs sesudah tuning"),
                   ("05_f1_per_kelas.png", "F1 per kelas"),
                   ("06_feature_importance.png", "Feature importance"),
                   ("07_uji_sensitivitas.png", "Uji sensitivitas: pola jawaban ngemil di dataset dan "
                    "sebaran prediksi untuk isian acak")]:
        st.image(str(ROOT / "figures" / f), caption=cap)

# ===================================================================== TENTANG
else:
    st.title("Tentang Aplikasi")
    st.markdown(f"""
**Proyek UAS Machine Learning: Estimasi Tingkat Obesitas**

- **Dataset:** *Estimation of Obesity Levels Based on Eating Habits and Physical Condition*
  (UCI Machine Learning Repository), 2.111 baris, 17 kolom; {M['n_rows']} baris setelah cleaning.
  Sekitar 77% data dibuat secara sintetis (SMOTE) oleh penyusun dataset.
- **Target:** 7 kelas tingkat berat badan, dari *Insufficient Weight* sampai *Obesity Type III*.
- **Fitur (skenario A):** 19 fitur kebiasaan makan, aktivitas, dan data diri. Tinggi, berat, dan
  BMI sengaja **tidak dipakai** karena label dataset ditentukan dari BMI (target leakage).
- **Model:** Random Forest yang di-tuning dengan GridSearchCV + 5-fold stratified cross-validation.
  Model final dipilih dengan aturan *one-standard-error*: model dengan selisih train-validasi
  terkecil di antara kombinasi yang skor CV-nya masih dalam 1 simpangan baku dari skor terbaik.

**Keterbatasan:** data sebagian besar sintetis dan berasal dari responden Meksiko, Peru, dan
Kolombia, sehingga hasil prediksi tidak dapat dianggap sebagai diagnosis medis. Kelas obesitas
hampir seluruhnya hasil SMOTE dari sedikit responden asli (Obesitas III hanya dari 3 orang), sehingga
model mengenali obesitas hanya bila jawaban mirip profil sintetis tersebut. Beberapa pola bahkan
terbalik dengan logika kesehatan, misalnya responden yang sering ngemil justru banyak di kelas
Normal. Untuk isian acak, model paling sering memprediksi Normal.
""")
