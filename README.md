# HR Performance & Rewards Analytics

A professional, portfolio-grade **HR Analytics Excel workbook** for a mid-size company (200 employees). Built as a showcase project for a **Performance & Rewards Specialist** role — designed to look like a real HR analytics deliverable handed to senior management.

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)

---

## 📊 Project Overview

A single `.xlsx` workbook with **6 sheets**, fully formatted, with **live Excel formulas** throughout — no hardcoded calculated values. Every dashboard updates automatically when the underlying data changes.

### Sheets

| # | Sheet | Description |
|---|-------|-------------|
| 1 | **Employee Master Data** | 200 rows of realistic employee data with Arabic-style names, salaries, ratings, merit & bonus calculations |
| 2 | **Performance Dashboard** | Management-ready summary with rating distribution, department scorecard, gender pay equity, budget summary & KPI cards |
| 3 | **Attrition Analysis** | Deep-dive on resigned employees — by department, grade, tenure band, exit reason & gender |
| 4 | **Salary Band & Equity** | Grade-level salary statistics, compa-ratio analysis, gender pay gap & merit distribution |
| 5 | **Charts & Visualizations** | 6 professional charts with navy/blue theme — headcount, ratings, compensation, turnover, pay gap & merit |
| 6 | **Insights & Recommendations** | Management memo with 10 findings, risk levels, root causes, actions & timelines |

---

## 🏗️ Key Features

- **200 realistic employees** — Arabic names, 7 departments, G1–G6 grades, weighted performance ratings
- **100% formula-driven** — Uses `COUNTIF`, `COUNTIFS`, `AVERAGEIF`, `AVERAGEIFS`, `SUMIF`, `SUMIFS`, `MINIFS`, `MAXIFS`, `IFERROR` throughout
- **Zero formula errors** — No `#REF!`, `#DIV/0!`, `#VALUE!`, or `#NAME?`
- **Professional formatting** — Navy/blue color palette, alternating row colors, frozen panes, auto-filters
- **Conditional formatting** — Red for high attrition, orange for pay gaps >10%, color-coded risk levels
- **6 embedded charts** — Bar, pie, and column charts with data labels and consistent styling
- **No VBA or macros** — Pure Excel formulas only

---

## 📁 Project Structure

```
hr-performance-rewards-analytics/
├── HR_Performance_Rewards_Analytics.xlsx   # The final workbook (ready to use)
├── hr-analytics-workbook.py                # Python generator script
├── requirements.txt                        # Python dependencies
├── .gitignore
└── README.md
```

---

## 🚀 Getting Started

### Option 1: Use the Pre-Built Workbook
Simply open `HR_Performance_Rewards_Analytics.xlsx` in Microsoft Excel. All formulas are live and ready.

### Option 2: Regenerate the Workbook

```bash
# Clone the repo
git clone https://github.com/YOUR_USERNAME/hr-performance-rewards-analytics.git
cd hr-performance-rewards-analytics

# Install dependencies
pip install -r requirements.txt

# Generate the workbook
python hr-analytics-workbook.py
```

This will create/overwrite `HR_Performance_Rewards_Analytics.xlsx` with fresh data.

---

## 📋 Data Specifications

### Employee Data
| Field | Details |
|-------|---------|
| Employee IDs | EMP1001 – EMP1200 |
| Departments | Sales, Engineering, HR, Finance, Operations, Marketing, Customer Support |
| Job Grades | G1 (4K–6K EGP) → G6 (25K–40K EGP) |
| Ratings | Outstanding (10%) · Exceeds (25%) · Meets (40%) · Below (20%) · Unsatisfactory (5%) |
| Status | Active (85%) · Resigned (10%) · On Leave (5%) |

### Merit & Bonus Structure
| Rating | Merit Increase | Bonus % |
|--------|---------------|---------|
| Outstanding | 10% | 20% |
| Exceeds Expectations | 7% | 15% |
| Meets Expectations | 4% | 10% |
| Below Expectations | 0% | 5% |
| Unsatisfactory | 0% | 0% |

---

## 📈 Dashboard Highlights

### Performance Dashboard (Sheet 2)
- **Section A** — Rating distribution with color-coded rows (green → red)
- **Section B** — Department scorecard with turnover flags (>15% highlighted red)
- **Section C** — Gender pay equity by grade (gaps >10% highlighted orange)
- **Section D** — Compensation budget vs. 50M EGP revenue assumption
- **Section E** — 10 KPI cards in 2-column layout

### Insights Report (Sheet 6)
10 management-ready findings covering:
- High-attrition departments
- Gender pay equity gaps
- Below-minimum salary cases
- Top performer retention risk
- Bonus budget optimization
- Rating distribution skew
- Short-tenure flight risk
- Merit increase effectiveness
- Long-tenure career stagnation
- Compensation competitiveness vs. revenue

---

## 🛠️ Tech Stack

- **Python 3.x** — Data generation & workbook creation
- **openpyxl** — Excel file creation with formulas, formatting & charts
- **Microsoft Excel** — Final output format

---

## 📄 License

This project is open source and available under the [MIT License](LICENSE).

---

## 🤝 Contributing

Contributions are welcome! Feel free to open an issue or submit a pull request.

---

> Built as a portfolio project demonstrating HR analytics, compensation analysis, and data-driven decision-making capabilities.
