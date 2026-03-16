"""
train_models.py
===============
Trains TWO real ML models from the provided datasets:

  1. placement_model.pkl  → Binary classifier (Placed / Not Placed)
                            Dataset: Job_Placement_Data.csv
                            Algorithm: Gradient Boosting Classifier

  2. career_model.pkl     → Multi-class classifier (Career Path prediction)
                            Dataset: career_path_data.csv
                            Algorithm: Random Forest Classifier

  3. label_encoder.pkl    → LabelEncoder for career path labels

Run once before launching app:
    python train_models.py
"""

import pandas as pd
import numpy as np
import pickle
import os
from sklearn.ensemble import GradientBoostingClassifier, RandomForestClassifier
from sklearn.preprocessing import LabelEncoder, MultiLabelBinarizer
from sklearn.model_selection import train_test_split, cross_val_score
from sklearn.metrics import accuracy_score, classification_report
from sklearn.pipeline import Pipeline

# ─────────────────────────────────────────────────────────────────────────────
# MODEL 1 — Placement Prediction (Job_Placement_Data.csv)
# ─────────────────────────────────────────────────────────────────────────────
def train_placement_model():
    print("\n" + "="*60)
    print("MODEL 1: Placement Prediction")
    print("="*60)

    path = "Job_Placement_Data.csv"
    if not os.path.exists(path):
        print(f"ERROR: {path} not found.")
        return False

    df = pd.read_csv(path)
    print(f"Loaded {len(df)} rows | Columns: {list(df.columns)}")
    print(f"Class distribution:\n{df['status'].value_counts()}")

    # ── Encode categorical features ──────────────────────────────────────
    le_gender     = LabelEncoder()
    le_ssc_b      = LabelEncoder()
    le_hsc_b      = LabelEncoder()
    le_hsc_s      = LabelEncoder()
    le_deg_t      = LabelEncoder()
    le_workex     = LabelEncoder()
    le_spec       = LabelEncoder()

    df["gender"]           = le_gender.fit_transform(df["gender"])
    df["ssc_board"]        = le_ssc_b.fit_transform(df["ssc_board"])
    df["hsc_board"]        = le_hsc_b.fit_transform(df["hsc_board"])
    df["hsc_subject"]      = le_hsc_s.fit_transform(df["hsc_subject"])
    df["undergrad_degree"] = le_deg_t.fit_transform(df["undergrad_degree"])
    df["work_experience"]  = le_workex.fit_transform(df["work_experience"])
    df["specialisation"]   = le_spec.fit_transform(df["specialisation"])
    df["status"]           = df["status"].map({"Placed": 1, "Not Placed": 0})

    feature_cols = [
        "gender", "ssc_percentage", "ssc_board",
        "hsc_percentage", "hsc_board", "hsc_subject",
        "degree_percentage", "undergrad_degree",
        "work_experience", "emp_test_percentage",
        "specialisation", "mba_percent"
    ]

    X = df[feature_cols].fillna(0)
    y = df["status"]

    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=42, stratify=y
    )

    model = GradientBoostingClassifier(
        n_estimators=300,
        learning_rate=0.07,
        max_depth=4,
        min_samples_leaf=3,
        subsample=0.85,
        random_state=42
    )
    model.fit(X_train, y_train)

    y_pred = model.predict(X_test)
    acc = accuracy_score(y_test, y_pred)
    cv_scores = cross_val_score(model, X, y, cv=5, scoring="accuracy")

    print(f"\nTest Accuracy  : {acc*100:.1f}%")
    print(f"5-Fold CV Mean : {cv_scores.mean()*100:.1f}% ± {cv_scores.std()*100:.1f}%")
    print("\nClassification Report:")
    print(classification_report(y_test, y_pred, target_names=["Not Placed","Placed"]))

    # Save model + encoders
    encoders = {
        "gender": le_gender, "ssc_board": le_ssc_b, "hsc_board": le_hsc_b,
        "hsc_subject": le_hsc_s, "undergrad_degree": le_deg_t,
        "work_experience": le_workex, "specialisation": le_spec,
        "feature_cols": feature_cols
    }
    with open("placement_model.pkl", "wb") as f:
        pickle.dump(model, f)
    with open("placement_encoders.pkl", "wb") as f:
        pickle.dump(encoders, f)

    print("✅ Saved: placement_model.pkl, placement_encoders.pkl")
    return True


# ─────────────────────────────────────────────────────────────────────────────
# MODEL 2 — Career Path Prediction (career_path_data.csv)
# ─────────────────────────────────────────────────────────────────────────────
def train_career_model():
    print("\n" + "="*60)
    print("MODEL 2: Career Path Prediction")
    print("="*60)

    path = "career_path_data.csv"
    if not os.path.exists(path):
        print(f"ERROR: {path} not found.")
        return False

    df = pd.read_csv(path)
    print(f"Loaded {len(df)} rows | Columns: {list(df.columns)}")
    print(f"Career paths in dataset:\n{df['career_path'].value_counts()}")

    # ── Build a richer feature set from the skills column ─────────────────
    # The skills column contains space-separated skill tokens
    # We extract all unique skills and one-hot encode them
    all_skills = set()
    df["skills_list"] = df["skills"].apply(lambda x: [s.strip() for s in str(x).split()])
    for skills in df["skills_list"]:
        all_skills.update(skills)
    all_skills = sorted(all_skills)

    print(f"\nUnique skills found in dataset: {all_skills}")

    # One-hot encode skills
    mlb = MultiLabelBinarizer(classes=all_skills)
    skills_encoded = mlb.fit_transform(df["skills_list"])
    skills_df = pd.DataFrame(skills_encoded, columns=[f"skill_{s}" for s in all_skills])

    # Encode categorical columns
    le_degree = LabelEncoder()
    le_spec   = LabelEncoder()

    df["degree_enc"] = le_degree.fit_transform(df["degree"])
    df["spec_enc"]   = le_spec.fit_transform(df["specialisation"])

    # Combine features
    feature_df = pd.concat([
        df[["degree_enc", "spec_enc", "mba_percent"]].reset_index(drop=True),
        skills_df.reset_index(drop=True)
    ], axis=1)

    # Target
    le_career = LabelEncoder()
    y = le_career.fit_transform(df["career_path"])

    X = feature_df.values

    print(f"\nFeature matrix shape: {X.shape}")
    print(f"Target classes: {list(le_career.classes_)}")

    # With only 12 rows we use leave-one-out style evaluation but train on full data
    # Cross-validate first
    model_eval = RandomForestClassifier(
        n_estimators=200, max_depth=None,
        min_samples_split=2, random_state=42
    )
    # career_path_data has 1 sample per class for most classes — use LeaveOneOut
    from sklearn.model_selection import LeaveOneOut
    loo = LeaveOneOut()
    loo_scores = cross_val_score(model_eval, X, y, cv=loo, scoring="accuracy")
    print(f"Leave-One-Out CV Accuracy: {loo_scores.mean()*100:.1f}%")

    # Train final model on ALL data (small dataset)
    final_model = RandomForestClassifier(
        n_estimators=300, max_depth=None,
        min_samples_split=2, random_state=42
    )
    final_model.fit(X, y)

    train_acc = accuracy_score(y, final_model.predict(X))
    print(f"Train Accuracy (full data): {train_acc*100:.1f}%")

    # Save
    career_artifacts = {
        "model": final_model,
        "label_encoder": le_career,
        "mlb": mlb,                    # MultiLabelBinarizer for skills
        "le_degree": le_degree,
        "le_spec": le_spec,
        "all_skills": all_skills,
        "feature_cols": list(feature_df.columns),
        "classes": list(le_career.classes_),
    }
    with open("career_model.pkl", "wb") as f:
        pickle.dump(career_artifacts, f)

    print("✅ Saved: career_model.pkl")
    return True


# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    ok1 = train_placement_model()
    ok2 = train_career_model()

    print("\n" + "="*60)
    if ok1 and ok2:
        print("✅ Both models trained and saved successfully!")
        print("   Run:  streamlit run app.py")
    else:
        print("⚠️  One or more models failed. Check CSV paths.")
    print("="*60)
