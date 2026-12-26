# 📊 Quality Analytics Dashboard

A modern, real-time Quality Analytics Dashboard built with HTML5, Tailwind CSS, and Chart.js. Reads inspection metrics directly from a Google Sheet via a lightweight Google Apps Script Web App API and updates live on GitHub Pages.

---

## 🚀 Features

- 📈 **Real-Time KPI Tracking**: Total Inspected, First Pass Yield (FPY %), Defect Rate %, Scrap/Rework Cost.
- 📉 **Pareto Analysis Chart**: Identifies top defect root causes using cumulative frequency curves.
- 🕒 **Hourly Yield & Defect Trend Line Chart**: Tracks stability vs. target quality thresholds.
- 🏭 **Line Performance Comparison Bar Chart**: Compares passed vs. defective units across production lines.
- 🍩 **Defect Severity Distribution**: Visual breakdown of Minor, Major, and Critical defects.
- 📋 **Live Audit Stream Table**: Searchable log of recent inspections directly from Google Sheets.
- ⚡ **Auto-Syncing**: Browser-side live polling (15s, 30s, or custom interval).

---

## 🛠️ Setup Instructions

### 1. Google Sheets Backend Setup
1. Open your Google Sheet containing quality data.
2. Click **Extensions** > **Apps Script**.
3. Copy the content from [`google_apps_script.js`](./google_apps_script.js) and paste it into the Apps Script editor.
4. Click **Deploy** > **New deployment**.
5. Select **Web app**:
   - **Execute as**: *Me*
   - **Who has access**: *Anyone*
6. Copy the generated Web App URL.

### 2. Connect Dashboard
1. Open [`index.html`](./index.html) in your browser (or open your published GitHub Pages link).
2. Click **Sheet API Settings** in the top right navbar.
3. Paste your Google Apps Script Web App URL and click **Save & Sync**.

---

## 🌐 GitHub Pages Free Hosting

1. Push this repository to GitHub.
2. In your repository on GitHub, go to **Settings** > **Pages**.
3. Under **Build and deployment** > **Source**, select **Deploy from a branch**.
4. Select `main` branch and `/ (root)` folder.
5. Click **Save**. Your live dashboard link will be generated in 1–2 minutes!
