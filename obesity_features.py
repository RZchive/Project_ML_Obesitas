"""Langkah data preparation dan feature engineering yang dipakai bersama
oleh skrip training (train_model.py) dan aplikasi Streamlit (app.py).

Isinya sama dengan notebook Data_Preparation_Obesity: rename kolom,
pembulatan fitur ordinal dan usia, encoding, lalu feature engineering
skenario A (tanpa height, weight, dan bmi).
"""
import pandas as pd

TARGET = "obesity_level"

CLASS_NAMES = ["Insufficient_Weight", "Normal_Weight", "Overweight_Level_I",
               "Overweight_Level_II", "Obesity_Type_I", "Obesity_Type_II",
               "Obesity_Type_III"]

CLASS_LABELS_ID = {
    "Insufficient_Weight": "Berat Badan Kurang",
    "Normal_Weight": "Berat Badan Normal",
    "Overweight_Level_I": "Kelebihan Berat Badan Tingkat I",
    "Overweight_Level_II": "Kelebihan Berat Badan Tingkat II",
    "Obesity_Type_I": "Obesitas Tipe I",
    "Obesity_Type_II": "Obesitas Tipe II",
    "Obesity_Type_III": "Obesitas Tipe III",
}

FEATURES_A = ["gender", "age", "family_history", "favc", "fcvc", "ncp", "caec",
              "smoke", "ch2o", "scc", "faf", "tue", "calc", "mtrans_Automobile",
              "mtrans_Public_Transportation", "diet_score", "activity_score",
              "age_group", "mtrans_other"]

ORDINAL_NUM = ["fcvc", "ncp", "ch2o", "faf", "tue"]
BINARY_MAPS = {
    "gender": {"Female": 0, "Male": 1},
    "family_history": {"no": 0, "yes": 1},
    "favc": {"no": 0, "yes": 1},
    "smoke": {"no": 0, "yes": 1},
    "scc": {"no": 0, "yes": 1},
}
FREQ_ORDER = {"no": 0, "Sometimes": 1, "Frequently": 2, "Always": 3}
MTRANS_VALUES = ["Automobile", "Bike", "Motorbike", "Public_Transportation", "Walking"]


def clean_raw(df_raw: pd.DataFrame) -> pd.DataFrame:
    """Cleaning (bagian 3 notebook Data Preparation)."""
    df = df_raw.rename(columns={"family_history_with_overweight": "family_history",
                                "NObeyesdad": TARGET})
    df.columns = [c.lower() if c != TARGET else c for c in df.columns]
    for c in df.select_dtypes(include=["object", "string"]).columns:
        df[c] = df[c].str.strip()
    for c in ORDINAL_NUM:
        df[c] = df[c].round().astype(int)
    df["age"] = df["age"].round().astype(int)
    df["calc"] = df["calc"].replace({"Always": "Frequently"})
    return df


def encode(df: pd.DataFrame) -> pd.DataFrame:
    """Encoding (bagian 4.1): biner 0/1, ordinal 0-3, mtrans one-hot."""
    X = df.copy()
    for c, m in BINARY_MAPS.items():
        X[c] = X[c].map(m)
    X["caec"] = X["caec"].map(FREQ_ORDER)
    X["calc"] = X["calc"].map(FREQ_ORDER)
    for v in MTRANS_VALUES:
        X[f"mtrans_{v}"] = (X["mtrans"] == v).astype(int)
    return X.drop(columns=["mtrans"])


def add_features(X: pd.DataFrame) -> pd.DataFrame:
    """Feature engineering (bagian 5.1), dihitung per baris tanpa statistik data lain."""
    X = X.copy()
    X["diet_score"] = X["favc"] + X["caec"] / 3 + (3 - X["fcvc"]) / 2
    X["activity_score"] = X["faf"] - X["tue"]
    X["age_group"] = pd.cut(X["age"], bins=[0, 18, 25, 200], labels=[0, 1, 2]).astype(int)
    X["mtrans_other"] = X[["mtrans_Bike", "mtrans_Motorbike", "mtrans_Walking"]].sum(axis=1)
    return X


def to_features_A(df_clean: pd.DataFrame) -> pd.DataFrame:
    """Data bersih (teks) -> matriks fitur skenario A yang siap masuk model."""
    return add_features(encode(df_clean))[FEATURES_A]
