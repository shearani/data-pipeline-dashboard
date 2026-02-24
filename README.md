# 📊 Data Pipeline — Full Reporting Stack

Reads CSV/Excel → Generates Excel Report + PPT Presentation + Interactive Dashboard

## 📁 Struktur Folder

```
data_pipeline/
├── app.py                    ← Streamlit dashboard (web app)
├── requirements.txt          ← Python dependencies
├── data/
│   └── sample_data.csv       ← Taruh data CSV kamu di sini
├── outputs/                  ← Semua output dihasilkan di sini
└── scripts/
    ├── pipeline.py           ← Main pipeline (Excel + PPT generator)
    └── generate_ppt.js       ← Node.js PPT builder (via pptxgenjs)
```

---

## 🚀 Quick Start (Lokal)

### 1. Install Python dependencies
```bash
pip install -r requirements.txt
```

### 2. Install Node.js dependencies
```bash
npm install -g pptxgenjs
```

### 3. Taruh data CSV kamu
```bash
# Ganti sample_data.csv dengan datamu
cp your_data.csv data/sample_data.csv
```

### 4. Sesuaikan CONFIG di scripts/pipeline.py
```python
CONFIG = {
    "date_column": "date",       # nama kolom tanggal di CSV kamu
    "category_column": "category",
    "region_column": "region",
    "value_column": "value",
    "quantity_column": "quantity",
    "status_column": "status",
    "report_title": "My Report",
}
```

### 5. Jalankan pipeline (Excel + PPT)
```bash
cd data_pipeline
python scripts/pipeline.py
```

### 6. Jalankan dashboard Streamlit
```bash
streamlit run app.py
```
Buka browser → http://localhost:8501

---

## ☁️ Deploy ke Streamlit Cloud (Gratis)

### Step 1 — Push ke GitHub
```bash
git init
git add .
git commit -m "initial commit"
git remote add origin https://github.com/USERNAME/REPO.git
git push -u origin main
```

### Step 2 — Deploy di Streamlit Cloud
1. Buka https://share.streamlit.io
2. Klik **"New app"**
3. Pilih repo GitHub kamu
4. Set **Main file path** → `app.py`
5. Klik **Deploy** — selesai! 🎉

URL kamu akan jadi: `https://USERNAME-REPO-app-XXXX.streamlit.app`

---

## 📦 Output yang Dihasilkan

| File | Isi |
|------|-----|
| `outputs/report.xlsx` | Excel dengan 5 sheet: Summary, Raw Data, By Category, By Region, Monthly Trend |
| `outputs/report.pptx` | PPT 6 slide: Title, KPI, Category, Region, Trend, Closing |
| Streamlit web app | Dashboard interaktif dengan filter, chart, download |

---

## 🔧 Customize

### Ganti kolom data
Edit bagian `CONFIG` di `scripts/pipeline.py` sesuai nama kolom CSV kamu.

### Ganti warna tema
Edit konstanta warna di `scripts/generate_ppt.js`:
```javascript
const C = {
    dark:   "1E2761",  // ganti warna utama
    accent: "4472C4",  // ganti warna aksen
    ...
}
```

### Tambah chart baru
Di `app.py`, tambahkan plotly chart setelah baris "Trend Analysis".

---

## 🛠️ Tech Stack

- **pandas** — data processing
- **openpyxl** — Excel generation
- **pptxgenjs** — PowerPoint generation (Node.js)
- **Streamlit** — web dashboard
- **Plotly** — interactive charts
- **Streamlit Cloud** — free deployment
