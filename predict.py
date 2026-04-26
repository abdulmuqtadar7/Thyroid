"""
predict.py – Predict thyroid condition for a single patient record.
====================================================================
Usage:
    python predict.py

The script loads the pre-trained Random Forest model (if available via
joblib) or trains a fresh model from the dataset, then prompts the user
for patient feature values and outputs the predicted class.
"""

import os
import numpy as np
import pandas as pd
from sklearn.ensemble import RandomForestClassifier
from sklearn.preprocessing import LabelEncoder, StandardScaler
from sklearn.model_selection import train_test_split
import warnings

warnings.filterwarnings("ignore")


DATA_PATH = "data/thyroid_data.csv"


def load_and_train():
    """Load the dataset and train a Random Forest classifier."""
    if not os.path.exists(DATA_PATH):
        raise FileNotFoundError(
            f"Dataset not found at '{DATA_PATH}'. "
            "Please download the UCI Thyroid Disease Dataset and save it there."
        )

    df = pd.read_csv(DATA_PATH)

    # --- Basic preprocessing (mirrors thyroid_detection.py) ---------------
    threshold = 0.4 * len(df)
    df = df.dropna(thresh=threshold, axis=1)

    numeric_cols = df.select_dtypes(include=[np.number]).columns
    df[numeric_cols] = df[numeric_cols].fillna(df[numeric_cols].median())

    categorical_cols = df.select_dtypes(include=["object"]).columns.tolist()
    for col in categorical_cols:
        df[col] = df[col].fillna(df[col].mode()[0])

    target_col = "target"
    le_target = LabelEncoder()
    for col in categorical_cols:
        if col != target_col:
            le = LabelEncoder()
            df[col] = le.fit_transform(df[col].astype(str))

    y = le_target.fit_transform(df[target_col].astype(str))
    X = df.drop(columns=[target_col])

    # Compute medians from the final (encoded) numeric columns
    feature_medians = X.select_dtypes(include=[np.number]).median()

    X_train, _, y_train, _ = train_test_split(X, y, test_size=0.2, random_state=42, stratify=y)

    model = RandomForestClassifier(n_estimators=100, random_state=42)
    model.fit(X_train, y_train)

    return model, list(X.columns), le_target, feature_medians


def get_user_input(feature_names: list, medians: pd.Series) -> pd.DataFrame:
    """Prompt the user to enter values for each feature."""
    print("\nEnter patient feature values (press Enter to use median/default):\n")
    record = {}
    for feat in feature_names:
        default = medians.get(feat, 0)
        raw = input(f"  {feat} [{default:.2f}]: ").strip()
        try:
            record[feat] = float(raw) if raw else float(default)
        except ValueError:
            record[feat] = float(default)
    return pd.DataFrame([record])


def main():
    print("=== Thyroid Disease Prediction ===\n")
    try:
        model, feature_names, le_target, medians = load_and_train()
    except FileNotFoundError as exc:
        print(exc)
        return

    print(f"Model trained on {len(feature_names)} features.")

    sample = get_user_input(feature_names, medians)

    prediction_encoded = model.predict(sample)[0]
    prediction_label = le_target.inverse_transform([prediction_encoded])[0]
    probabilities = model.predict_proba(sample)[0]

    print("\n--- Prediction Result ---")
    print(f"Predicted class : {prediction_label}")
    print("Class probabilities:")
    for cls, prob in zip(le_target.classes_, probabilities):
        print(f"  {cls}: {prob:.4f}")


if __name__ == "__main__":
    main()
