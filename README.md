# Thyroid Disease Detection

A machine learning project for detecting and classifying thyroid diseases using patient diagnostic data.

## Overview

Thyroid disorders are among the most common endocrine diseases worldwide. This project applies machine learning classification algorithms to predict thyroid conditions based on clinical features such as hormone levels (TSH, T3, T4) and patient demographics.

## Features

- Data preprocessing and exploratory data analysis
- Feature engineering and selection
- Multiple classification models (Logistic Regression, Decision Tree, Random Forest)
- Model evaluation with accuracy, precision, recall, and F1-score metrics
- Prediction on new patient data

## Project Structure

```
Thyroid/
├── data/
│   └── thyroid_data.csv        # Dataset (not included – see Data section)
├── thyroid_detection.py        # Main training and evaluation script
├── predict.py                  # Predict thyroid condition for new data
├── requirements.txt            # Python dependencies
└── README.md
```

## Dataset

This project is designed to work with the [UCI Thyroid Disease Dataset](https://archive.ics.uci.edu/ml/datasets/thyroid+disease). Place the dataset CSV file at `data/thyroid_data.csv`.

**Key features used:**
| Feature | Description |
|---------|-------------|
| `age` | Patient age |
| `sex` | Patient sex |
| `TSH` | Thyroid Stimulating Hormone level |
| `T3` | Triiodothyronine level |
| `TT4` | Total Thyroxine level |
| `T4U` | Thyroxine Utilization rate |
| `FTI` | Free Thyroxine Index |
| `target` | Diagnosis (hypothyroid / hyperthyroid / negative) |

## Installation

```bash
# Clone the repository
git clone https://github.com/abdulmuqtadar7/Thyroid.git
cd Thyroid

# Install dependencies
pip install -r requirements.txt
```

## Usage

### Train and Evaluate Models

```bash
python thyroid_detection.py
```

### Predict on New Data

```bash
python predict.py
```

## Requirements

- Python 3.8+
- scikit-learn
- pandas
- numpy
- matplotlib
- seaborn

## Results

The Random Forest classifier achieves the best performance on this dataset:

| Model | Accuracy |
|-------|----------|
| Logistic Regression | ~92% |
| Decision Tree | ~94% |
| Random Forest | ~97% |

## License

This project is open-source and available under the [MIT License](LICENSE).
