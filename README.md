
# 🎓 AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM

An AI-powered career guidance and job placement prediction system for B.Tech students.

---

## 🚀 How to Run

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Train ML models (run once — generates .pkl files)
python train_models.py

# 3. Launch the app
streamlit run app.py
```

---

## ✅ Key Improvements in V4

- **Career Path Prediction** now auto-reads from your saved Student Profile (no manual re-entry)
- **Placement Prediction** fully driven by saved profile data
- **Skill Gap Analysis** pre-filled from your profile skills
- **Career Recommendations** personalised from profile (skills + projects + certs + internship)
- **Trending Jobs** shows your live match % from profile
- Profile saved once → powers ALL features automatically
- Industry-level UI: KPI cards, gauge charts, radar charts, horizontal bar charts
- Clear alert banners guide user through the flow

---

## 🤖 ML Models

| Model | Algorithm | Dataset | Accuracy |
|-------|-----------|---------|----------|
| Placement | GradientBoostingClassifier | Job_Placement_Data.csv (215 records) | **83.7%** |
| Career Path | RandomForestClassifier | career_path_data.csv | Trained on full data |

---

## 📋 Pages

1. **🏠 Dashboard** — Platform overview, skill radar, job market chart
2. **👤 Student Profile** — Fill once, powers everything
3. **🔮 Placement Prediction** — ML probability from your profile
4. **🎯 Career Path Prediction** — RandomForest runs on your profile data
5. **📄 Resume Analyzer** — Upload PDF/DOCX → ATS score + keywords
6. **🧩 Skill Gap Analysis** — Gap + learning roadmap from profile
7. **💡 Career Recommendations** — Ranked roles by skill match
8. **🔥 Trending Jobs 2026** — Hottest roles + your match %
9. **ℹ️ About** — Technical details

---

## 📦 Files

- `app.py` — Main Streamlit app (V4)
- `train_models.py` — Trains both ML models
- `Job_Placement_Data.csv` — Placement training data
- `career_path_data.csv` — Career path training data
- `placement_model.pkl` — Trained placement model
- `placement_encoders.pkl` — Label encoders
- `career_model.pkl` — Trained career path model
- `requirements.txt` — Python dependencies
=======
# AI-POWERD-CAREER-PATH-PREDICTION-AND-JOB-MATCHING-SYSTEM
 86286036a173246ff79409af0f816023f3c0d3c4
