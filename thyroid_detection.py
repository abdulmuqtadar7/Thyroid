"""
Thyroid Disease Detection
=========================
Trains and evaluates machine learning classifiers to detect thyroid disease
using clinical diagnostic features.
"""

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import LabelEncoder, StandardScaler
from sklearn.linear_model import LogisticRegression
from sklearn.tree import DecisionTreeClassifier
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import (
    accuracy_score,
    classification_report,
    confusion_matrix,
)
import warnings

warnings.filterwarnings("ignore")


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------

def load_data(filepath: str) -> pd.DataFrame:
    """Load the thyroid dataset from a CSV file."""
    df = pd.read_csv(filepath)
    print(f"Dataset loaded: {df.shape[0]} rows, {df.shape[1]} columns")
    return df


# ---------------------------------------------------------------------------
# Preprocessing
# ---------------------------------------------------------------------------

def preprocess(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.Series]:
    """Clean and encode the dataset, returning features (X) and target (y)."""
    df = df.copy()

    # Drop columns with too many missing values (>40 %)
    threshold = 0.4 * len(df)
    df = df.dropna(thresh=threshold, axis=1)

    # Fill remaining missing numeric values with column median
    numeric_cols = df.select_dtypes(include=[np.number]).columns
    df[numeric_cols] = df[numeric_cols].fillna(df[numeric_cols].median())

    # Fill categorical missing values with mode
    categorical_cols = df.select_dtypes(include=["object"]).columns.tolist()
    for col in categorical_cols:
        df[col] = df[col].fillna(df[col].mode()[0])

    # Encode categorical features (except target) – one encoder per column
    target_col = "target"
    le_target = LabelEncoder()
    for col in categorical_cols:
        if col != target_col:
            le_col = LabelEncoder()
            df[col] = le_col.fit_transform(df[col].astype(str))

    # Separate features and target
    X = df.drop(columns=[target_col])
    y = le_target.fit_transform(df[target_col].astype(str))

    return X, pd.Series(y, name=target_col)


# ---------------------------------------------------------------------------
# Model training & evaluation
# ---------------------------------------------------------------------------

def train_and_evaluate(
    X_train: pd.DataFrame,
    X_test: pd.DataFrame,
    y_train: pd.Series,
    y_test: pd.Series,
) -> dict:
    """Train multiple classifiers and return their evaluation results."""
    models = {
        "Logistic Regression": LogisticRegression(max_iter=1000),
        "Decision Tree": DecisionTreeClassifier(random_state=42),
        "Random Forest": RandomForestClassifier(n_estimators=100, random_state=42),
    }

    results = {}
    for name, model in models.items():
        # Logistic Regression benefits from feature scaling; tree models do not
        if name == "Logistic Regression":
            scaler = StandardScaler()
            model.fit(scaler.fit_transform(X_train), y_train)
            y_pred = model.predict(scaler.transform(X_test))
        else:
            model.fit(X_train, y_train)
            y_pred = model.predict(X_test)

        acc = accuracy_score(y_test, y_pred)
        results[name] = {
            "model": model,
            "accuracy": acc,
            "y_pred": y_pred,
            "report": classification_report(y_test, y_pred),
        }
        print(f"\n{'=' * 50}")
        print(f"Model: {name}")
        print(f"Accuracy: {acc:.4f}")
        print("\nClassification Report:")
        print(results[name]["report"])

    return results


# ---------------------------------------------------------------------------
# Visualisation helpers
# ---------------------------------------------------------------------------

def plot_confusion_matrix(y_test, y_pred, model_name: str) -> None:
    """Plot and save the confusion matrix for a given model."""
    cm = confusion_matrix(y_test, y_pred)
    plt.figure(figsize=(8, 6))
    sns.heatmap(cm, annot=True, fmt="d", cmap="Blues")
    plt.title(f"Confusion Matrix – {model_name}")
    plt.ylabel("Actual")
    plt.xlabel("Predicted")
    plt.tight_layout()
    filename = f"confusion_matrix_{model_name.replace(' ', '_').lower()}.png"
    plt.savefig(filename)
    plt.close()
    print(f"Confusion matrix saved to {filename}")


def plot_feature_importance(model, feature_names: list, model_name: str) -> None:
    """Plot and save feature importances for tree-based models."""
    if not hasattr(model, "feature_importances_"):
        return
    importances = pd.Series(model.feature_importances_, index=feature_names)
    importances = importances.sort_values(ascending=False).head(15)

    plt.figure(figsize=(10, 6))
    importances.plot(kind="bar", color="steelblue")
    plt.title(f"Feature Importances – {model_name}")
    plt.ylabel("Importance")
    plt.tight_layout()
    filename = f"feature_importance_{model_name.replace(' ', '_').lower()}.png"
    plt.savefig(filename)
    plt.close()
    print(f"Feature importance plot saved to {filename}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    # ── Load data ──────────────────────────────────────────────────────────
    data_path = "data/thyroid_data.csv"
    try:
        df = load_data(data_path)
    except FileNotFoundError:
        print(
            f"Dataset not found at '{data_path}'.\n"
            "Please download the UCI Thyroid Disease Dataset and save it to "
            "data/thyroid_data.csv, then re-run this script."
        )
        return

    # ── Preprocess ─────────────────────────────────────────────────────────
    print("\nPreprocessing data…")
    X, y = preprocess(df)
    print(f"Features: {list(X.columns)}")
    print(f"Target distribution:\n{y.value_counts()}")

    # ── Split ──────────────────────────────────────────────────────────────
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=42, stratify=y
    )

    # ── Train & evaluate ───────────────────────────────────────────────────
    print("\nTraining models…")
    results = train_and_evaluate(X_train, X_test, y_train, y_test)

    # ── Best model ─────────────────────────────────────────────────────────
    best_name = max(results, key=lambda k: results[k]["accuracy"])
    print(f"\nBest model: {best_name} ({results[best_name]['accuracy']:.4f})")

    # ── Plots ──────────────────────────────────────────────────────────────
    for name, res in results.items():
        plot_confusion_matrix(y_test, res["y_pred"], name)
        plot_feature_importance(res["model"], list(X.columns), name)


if __name__ == "__main__":
    main()
