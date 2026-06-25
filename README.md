# 📊 SalesIQ — Sales & Revenue Dashboard

A professional, interactive dashboard for sales data analysis built with React, Recharts, and PapaParse.

---

## ✅ Prerequisites — Install These First

| Tool | Download Link | Check if installed |
|---|---|---|
| **Node.js** (v18+) | https://nodejs.org | `node -v` in terminal |
| **VS Code** | https://code.visualstudio.com | Open the app |
| **Git** (optional) | https://git-scm.com | `git --version` |

---

## 🚀 Step-by-Step Setup in VS Code

### Step 1 — Open the project folder in VS Code
1. Open VS Code
2. Go to **File → Open Folder**
3. Select the `sales-dashboard` folder
4. VS Code will show the project files in the sidebar

---

### Step 2 — Open the Terminal in VS Code
- Press **Ctrl + ` ** (backtick) on Windows/Linux
- Press **Cmd + ` ** on Mac
- OR go to **Terminal → New Terminal** from the menu bar

---

### Step 3 — Install dependencies
In the terminal, type:

```bash
npm install
```

This will install all packages (React, Recharts, PapaParse, XLSX, etc.)
⏳ This takes about 1–2 minutes the first time.

---

### Step 4 — Start the development server
```bash
npm start
```

✅ Your browser will automatically open at **http://localhost:3000**
✅ The dashboard is now running!

---

## 📂 Project Structure

```
sales-dashboard/
├── public/
│   ├── index.html              ← HTML template
│   └── sample_sales_data.csv  ← Sample data to try immediately
├── src/
│   ├── App.js                  ← Main dashboard (all logic + UI)
│   ├── index.js                ← React entry point
│   └── index.css               ← Global styles + CSS variables
├── package.json                ← Project config + dependencies
└── README.md                   ← This file
```

---

## 📁 Using Your Own Data

### Option A — Try Sample Data (fastest)
1. Click **"Load Sample Data (2024 Sales)"** on the upload screen
2. Dashboard loads instantly with 120 rows of realistic data

### Option B — Upload a CSV File
Your CSV needs these columns (names are flexible — auto-detected):

| Column | Examples | Required? |
|---|---|---|
| Date | `Date`, `Sale Date`, `Period` | Recommended |
| Product | `Product`, `Item`, `SKU` | Yes |
| Category | `Category`, `Type`, `Group` | Optional |
| Region | `Region`, `Area`, `Territory` | Optional |
| Revenue | `Revenue`, `Sales`, `Amount`, `Total` | Yes |
| Units | `Units`, `Qty`, `Quantity` | Optional |
| Rep | `Rep`, `Agent`, `Salesperson` | Optional |

**Example CSV format:**
```csv
Date,Product,Category,Region,Units,Revenue,Rep
2024-01-15,Laptop Pro,Electronics,North,5,6495,Alice
2024-01-18,Desk Chair,Furniture,South,12,5388,Bob
```

### Option C — Upload an Excel File (.xlsx / .xls)
- Same column structure as CSV
- First sheet of the workbook is used automatically

---

## 🎛 Dashboard Features

### KPI Cards (top row)
- **Total Revenue** — Sum of all revenue in filtered view
- **Units Sold** — Total quantity sold
- **Avg Order Value** — Revenue ÷ transactions
- **Products** — Unique SKU count
- **Sales Reps** — Active rep count

### Charts
| Chart | What it shows |
|---|---|
| Revenue Trend | Monthly area chart — spot growth patterns |
| Category Mix | Donut chart — which categories drive revenue |
| Product Performance | Horizontal bar — top 8 products ranked |
| Regional Breakdown | Grouped bar — revenue + units by region |
| Transaction Volume | Dual line — deal flow and unit trend |
| Rep Leaderboard | Progress bars — ranked by revenue |

### Filters (top filter bar)
- **Category** — Filter to one product category
- **Region** — Filter to one sales region
- **Sales Rep** — View one rep's performance
- **Month** — Drill down to a specific month
- All filters work together — combine any/all
- **Clear Filters** button resets everything

---

## ⚙️ Customization Tips (VS Code)

### Change the color theme
Open `src/index.css` → Edit the `:root` CSS variables:
```css
--accent-blue: #3b82f6;    /* Primary charts color */
--accent-cyan: #06b6d4;    /* Secondary color */
--bg-primary: #0a0e1a;     /* Page background */
--bg-card: #141c2e;         /* Card background */
```

### Add a new chart
In `src/App.js`, add a new computed value in the `useMemo` blocks, then add a `<Card>` with a `<ResponsiveContainer>` inside.

### Change currency format
Find the `fmt` function near the top of `App.js`:
```js
const fmt = (n) => new Intl.NumberFormat('en-US', { 
  style: 'currency', currency: 'USD'  // ← change 'USD' to 'EUR', 'INR', etc.
}).format(n);
```

---

## 🔧 Troubleshooting

| Problem | Fix |
|---|---|
| `npm: command not found` | Install Node.js from https://nodejs.org |
| Port 3000 already in use | Type `Y` when asked to use another port |
| White screen on load | Check terminal for errors; try `npm install` again |
| CSV not loading | Check that you have a `Revenue` or `Sales` column with numbers |
| Charts empty after upload | Make sure numeric columns don't have text like "$" or "," (the app handles these, but extreme formats may need cleaning) |

---

## 📦 Production Build
To create an optimized build for deployment:
```bash
npm run build
```
Output goes to the `build/` folder — ready to host anywhere (Netlify, Vercel, S3, etc.)

---

## 🛠 VS Code Extensions (Recommended)
Install these from the Extensions panel (Ctrl+Shift+X):
- **ES7+ React/Redux/React-Native snippets** — faster coding
- **Prettier - Code formatter** — auto-format on save
- **Auto Rename Tag** — rename JSX tags easily
- **Color Highlight** — see hex colors inline

---

Built with React 18 · Recharts · PapaParse · XLSX · Lucide Icons
