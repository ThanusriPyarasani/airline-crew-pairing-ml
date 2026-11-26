# Airline Crew Pairing Optimization Engine via Machine Learning & Integer Linear Programming

An end-to-end hybrid AI framework combining **Gradient Boosted Decision Trees (HistGBDT)**, **Isotonic Regression Calibration**, **Top-$k$ Beam Search Candidate Decoding**, and **SciPy Set Partitioning Integer Linear Programming (ILP)** for cost-optimal 2-sector airline crew pairing schedule generation under retimed timetable conditions.

---

## 📌 Performance Benchmark Summary

| Model Architecture | ROC-AUC | Precision | Recall | F1-Score | Brier Score |
| :--- | :---: | :---: | :---: | :---: | :---: |
| Logistic Regression | 0.9510 | 0.2313 | 0.9463 | 0.3717 | 0.0995 |
| Random Forest | 0.9930 | 0.5787 | 0.9913 | 0.7308 | 0.0283 |
| XGBoost + Isotonic | 0.9962 | 0.7865 | **0.9145** | **0.8457** | **0.0103** |
| **HistGBDT + Isotonic (Proposed)** | **0.9961** | **0.7911** | 0.9076 | 0.8454 | 0.0104 |

---

## ⚙️ Execution Pipeline Steps

1. **Step 1: Schedule Retiming & Synthetic Perturbation (`01_schedule_retiming.ipynb`)**  
   Applies positive minute shifts ($\Delta t \in \{+10, +15, +20, +25\}$ min) to Oct 2026–Jan 2027 flights while keeping Feb–Mar 2027 un-retimed.
2. **Step 2: Edge Graph Construction (`02_dataset_building.ipynb`)**  
   Extracts ground-truth flight sequences from `pairing_report.xlsx` and builds 8 domain features.
3. **Step 3: ML Training & Set Partitioning ILP Solver (`03_ml_training_and_ilp_solver.ipynb`)**  
   Trains HistGBDT + Isotonic Regression, decodes top-$k$ candidate pairings ($k=8$), and outputs 3,424 cost-optimal test pairings.

---

## 🚀 Quickstart Guide

```bash
git clone [https://github.com/ThanusriPyarasani/airline-crew-pairing-ml.git](https://github.com/ThanusriPyarasani/airline-crew-pairing-ml.git)
cd airline-crew-pairing-ml
pip install -r requirements.txt