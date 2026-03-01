# LogiCore — Borehole Visualizer
### Azerbaijan International Mining Company

Upload any AIMC geotechnical borehole log sheet → get instant publication-ready PNG plots.

---

## 🚀 Deploy to the Web (Free, 5 minutes)

### Option A — Render.com (Recommended)

1. Create a free account at https://render.com

2. Push this folder to GitHub:
   ```
   git init
   git add .
   git commit -m "LogiCore initial"
   git branch -M main
   git remote add origin https://github.com/YOUR_USERNAME/logicore.git
   git push -u origin main
   ```

3. On Render dashboard → **New** → **Web Service**
   - Connect your GitHub repo
   - Runtime: **Python**
   - Build Command: `pip install -r requirements.txt`
   - Start Command: `gunicorn app:app --workers 2 --timeout 120`
   - Click **Deploy**

4. Your site is live at `https://logicore.onrender.com` (or similar)

---

### Option B — Railway.app

1. Go to https://railway.app and sign in with GitHub
2. Click **New Project** → **Deploy from GitHub repo**
3. Select your repo — Railway auto-detects Python and deploys
4. Done! Railway gives you a public URL automatically.

---

### Option C — Run Locally

```bash
pip install flask gunicorn pandas numpy matplotlib openpyxl Pillow
python app.py
# Open http://localhost:5000
```

---

## 📁 File Structure

```
logicore/
├── app.py              ← Flask server + all plotting logic
├── templates/
│   └── index.html      ← Web interface (logos embedded)
├── requirements.txt    ← Python dependencies
├── Procfile            ← For Render/Heroku deployment
├── render.yaml         ← Render one-click config
├── runtime.txt         ← Python version
└── README.md
```

## 📊 What It Reads (Excel Column Layout)

| Column | Track       |
|--------|-------------|
| B      | From (m)    |
| C      | To (m)      |
| D      | Total Length|
| F      | TCR %       |
| H      | RQD %       |
| J      | Lithology   |
| N      | Weathering  |
| R      | IRS         |
| T      | Zone Type   |
| AJ     | Q'          |
| AK     | RMR'89      |
| AL     | GSI         |

Hole ID is read from cell **C4**.
