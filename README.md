# 🛒 Neural Arc Price Tracker

> A beginner-friendly Python CLI tool that tracks product prices, saves history to Excel, and sends email alerts when prices drop.

Built by **Anshul** · [Neural Arc](https://github.com/neuralarc) · Freelance Web Dev & AI Studio

---

## ✨ Features

| Feature | Details |
|---|---|
| 🔍 **Price Scraping** | Supports Amazon, Flipkart, Myntra, Snapdeal & generic shops |
| 📊 **Excel History** | Auto-saves every price check with timestamps & change indicators |
| 📧 **Email Alerts** | Gmail alert when price drops below your target |
| 🖥️ **Clean CLI** | Simple numbered menu — no GUI needed |
| 🪟 **Windows Ready** | Includes a `.bat` launcher — double-click to run |
| 💬 **Beginner Friendly** | Every line of code is commented and explained |

---

## 📁 Project Structure

```
neuralarc-price-tracker/
├── tracker.py          ← Main application (all logic lives here)
├── requirements.txt    ← Python packages to install
├── run_tracker.bat     ← Windows launcher (double-click!)
├── config.json         ← Auto-created: stores your products & email settings
├── price_history.xlsx  ← Auto-created: Excel file with price history
└── README.md
```

---

## 🚀 Quick Start

### Step 1 — Install Python
Download from [python.org](https://www.python.org/downloads/) and check **"Add Python to PATH"** during install.

### Step 2 — Clone the repo
```bash
git clone https://github.com/neuralarc/neuralarc-price-tracker.git
cd neuralarc-price-tracker
```

### Step 3 — Install dependencies
```bash
pip install -r requirements.txt
```

### Step 4 — Run it!

**Windows (easiest):** Double-click `run_tracker.bat`

**Command line:**
```bash
python tracker.py
```

---

## 📋 Menu Options

```
══════════════════════════════════════════════════════
  MAIN MENU

  1. Add a product to track
  2. Check prices now
  3. View price history
  4. List tracked products
  5. Remove a product
  6. Setup email alerts
  7. Open price history Excel file
  0. Quit
══════════════════════════════════════════════════════
```

---

## 📧 Setting Up Email Alerts

The tracker uses **Gmail App Passwords** (not your real Gmail password).

**How to create a Gmail App Password:**
1. Go to [myaccount.google.com](https://myaccount.google.com) → **Security**
2. Enable **2-Step Verification**
3. Search **"App passwords"** → Create one for "Mail"
4. Copy the 16-character password
5. Enter it in the tracker's **Option 6 (Setup email alerts)**

> ⚠️ Never share your App Password or commit `config.json` to GitHub.

---

## 📊 Excel File

The `price_history.xlsx` file has one sheet per product:

| Date & Time | Price (₹) | Change | Notes |
|---|---|---|---|
| 2025-06-01 10:00:00 | 1299.00 | — | |
| 2025-06-01 18:00:00 | 1199.00 | ▼ ₹100.00 | Alert sent! |
| 2025-06-02 10:00:00 | 1249.00 | ▲ ₹50.00 | |

- 🟢 **Green rows** = price dropped
- 🔴 **Red rows** = price rose
- ⚪ **White/Blue rows** = no change

---

## 🕒 Automating Checks (Windows Task Scheduler)

To check prices automatically every hour:

1. Open **Task Scheduler** (search in Start Menu)
2. Click **Create Basic Task**
3. Set trigger: **Daily**, repeat every **1 hour**
4. Action: **Start a program**
5. Program: `python`
6. Arguments: `C:\path\to\neuralarc-price-tracker\tracker.py --auto`
7. Start in: `C:\path\to\neuralarc-price-tracker\`

> Note: The `--auto` flag (Option 2) runs price checks silently without the menu.

---

## ⚙️ Supported Sites

The scraper tries multiple CSS selectors and works with:

- ✅ Amazon India & Global
- ✅ Flipkart
- ✅ Myntra
- ✅ Snapdeal
- ✅ Any site using standard `itemprop="price"` Schema.org markup
- ⚠️ Sites with heavy JavaScript rendering (e.g. some pages on Meesho) may not work

**Why doesn't it work on some pages?**
Modern e-commerce sites sometimes load prices via JavaScript *after* the page loads. Our scraper downloads the initial HTML (like a basic browser). Sites that require JavaScript for prices won't be scraped correctly.

---

## 🐛 Troubleshooting

| Problem | Fix |
|---|---|
| `pip` not found | Make sure Python was added to PATH during install |
| Price shows as `None` | The site may use JavaScript to load prices — try a different URL format |
| Email not sending | Use an App Password, not your real Gmail password |
| Excel file won't open | Close it in Excel first, then run the tracker |

---

## 📝 License

MIT — free to use and modify.

---

*Built with ❤️ by Neural Arc · Dehradun, India*
