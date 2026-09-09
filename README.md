# DataViz

DataViz is a student-focused data visualization and analysis platform built with Flask. Upload CSV or Excel datasets, clean and explore them, and generate interactive charts and insights — all from a simple, responsive web UI.

Live demo

> No live deployment URL was detected in the repository. If you have already deployed DataViz, paste the public URL here and I'll add it to the README. Otherwise, see the Deployment section below for hosting options.

Highlights

- Upload and preview CSV / Excel datasets
- Data cleaning and preprocessing (missing-value detection, basic transformations)
- Automatic chart generation and interactive visualizations (Chart.js / Plotly)
- Dataset summary and statistics
- Correlation analysis and basic ML-driven insights
- User authentication and SQLite persistence

Tech stack

- Backend: Python, Flask
- Frontend: HTML5, CSS3, JavaScript, Bootstrap
- Data: pandas, NumPy, matplotlib, plotly, scikit-learn
- DB: SQLite

Quick start (local)

1. Clone the repository

```bash
git clone https://github.com/ImTusharr/Data_Viz.git
cd Data_Viz
```

2. Create and activate a virtual environment

```bash
python -m venv venv
# macOS / Linux
source venv/bin/activate
# Windows (PowerShell)
venv\Scripts\Activate.ps1
```

3. Install dependencies

```bash
pip install -r requirements.txt
```

4. Run the app

```bash
python app.py
```

Open http://127.0.0.1:5000 in your browser.

Deployment options

- Vercel: Good for static frontends — you can serve the static site and connect to a serverless backend or a separate Flask API.
- Render / Railway / Heroku: Simple choices for deploying the Flask backend and static files together.
- GitHub Pages: Only for static frontends (you would need to separate the frontend into a static site).

If you want, I can prepare a one-click deployment configuration for Vercel (for a static frontend) or for Render/Heroku (for the Flask app). Tell me which provider you prefer and whether you already have an account.

Project structure (simplified)

```
Data_Viz/
├─ app.py
├─ requirements.txt
├─ README.md
├─ Database/
├─ static/
│  ├─ css/
│  ├─ js/
│  ├─ images/
│  ├─ uploads/
│  └─ plots/
└─ templates/
```

Contributing

1. Fork the repo
2. Create a branch: `git checkout -b feature/your-feature`
3. Commit: `git commit -m "Add feature"`
4. Push: `git push origin feature/your-feature`
5. Open a Pull Request

Screenshots

Add screenshots for: Login, Dashboard, Upload flow, Cleaning tools, Charts, AI insights.

Author

Tushar Dhamecha — https://github.com/ImTusharr

LinkedIn: https://www.linkedin.com/in/tushar-dhamecha/
Email: tushargdsc136@gmail.com

License

MIT
