# Excel Reporting Dashboard

## 📌 Overview

A comprehensive Excel-based reporting system designed to automate data entry, create dynamic dashboards, and generate professional business reports. This project showcases expertise in **Excel formulas**, **pivot tables**, **data visualization**, and **reporting automation**.

### Problem Solved
- Manual report creation is time-consuming and error-prone
- Data from Marg ERP needs structured visualization
- Need quick access to inventory, billing, and performance metrics
- Excel reporting improves decision-making speed

---

## 🛠️ Tools & Technologies Used

- **Microsoft Excel**: Pivot tables, VLOOKUP, formulas, conditional formatting
- **Data Format**: CSV, XLSX
- **Platform**: Windows / Mac (Excel 2016+)

---

## 📂 Project Structure

```
excel-reporting-dashboard/
├── README.md
├── SETUP.md
├── data/
│   ├── sample-inventory.csv
│   ├── sample-billing.csv
│   └── sample-expenses.csv
├── templates/
│   ├── Dashboard-Template.xlsx
│   ├── Inventory-Report.xlsx
│   ├── Billing-Summary.xlsx
│   └── Monthly-Expenses.xlsx
├── guides/
│   ├── How-to-Create-Pivot-Table.md
│   ├── Excel-Formulas-Guide.md
│   └── Data-Validation-Tips.md
└── output/
    └── Sample-Report-Output.pdf
```

---

## 🚀 Getting Started

### Prerequisites
- Microsoft Excel 2016 or later (or Google Sheets)
- Sample CSV data files (provided)
- Basic understanding of Excel formulas

### Installation Steps

1. **Clone the repository**
   ```bash
   git clone https://github.com/shrutiraut/excel-reporting-dashboard.git
   cd excel-reporting-dashboard
   ```

2. **Download sample data**
   - Navigate to `data/` folder
   - Open any CSV file to view sample format

3. **Open the template**
   - Go to `templates/` folder
   - Open `Dashboard-Template.xlsx` in Excel

4. **Import your data**
   - Use Data → From Text/CSV
   - Select CSV file from `data/` folder
   - Click Load → Transform Data (if needed) → Close & Load

---

## 📖 How to Use

### Step 1: Prepare Your Data
Organize your data with headers in the first row:
```
Date  |  Item  |  Quantity  |  Price  |  Category
------|--------|-----------|--------|----------
```

### Step 2: Create a Pivot Table
1. Select your data range (A1:D100)
2. Go to **Insert** → **Pivot Table**
3. Choose location (new sheet or existing)
4. Drag fields to appropriate areas (Rows, Values, Filters)

### Step 3: Add Formulas for Calculations
- **Sum of column**: `=SUM(A:A)`
- **Average**: `=AVERAGE(B:B)`
- **Count records**: `=COUNTA(A:A)`
- **IF statement**: `=IF(C1>100,"High","Low")`

### Step 4: Apply Conditional Formatting
1. Select data range
2. Go to **Home** → **Conditional Formatting**
3. Choose **Color Scales** or **Data Bars**
4. Click OK

### Step 5: Generate Report
1. Select the finalized data/pivot table
2. Go to **File** → **Print** or **Export as PDF**
3. Save with timestamp: `Report-2026-03-30.pdf`

---

## 📊 Expected Output

**Sample Dashboard contains:**
```
Inventory Report - March 2026
==============================
Total Items: 1,500
Total Value: ₹4,50,000
Fast Moving Items: 45
Slow Moving Items: 12

Top 5 Categories by Value:
1. Electronics - ₹1,80,000 (40%)
2. Hardware - ₹1,20,000 (27%)
3. Accessories - ₹90,000 (20%)
4. Software - ₹45,000 (10%)
5. Miscellaneous - ₹15,000 (3%)
```

---

## 💡 Example Use Case

**Scenario**: Garagetech Plus needs daily inventory reports

**Solution**:
1. Export data from Marg ERP as CSV
2. Paste into Excel template
3. Pivot table auto-updates
4. Dashboard displays key metrics instantly
5. Generate PDF for stakeholders

**Result**: Report creation time reduced from 2 hours to 15 minutes

---

## 🔧 Troubleshooting

| Issue | Solution |
|-------|----------|
| Pivot Table not updating | Right-click pivot table → Refresh |
| Formula shows #REF! error | Check if source data is deleted |
| Conditional formatting not working | Verify data format is not Text |
| CSV won't open in Excel | Use Data → From Text/CSV option |
| Print preview shows misaligned data | Set print margins: File → Print → Settings |

---

## 📚 Excel Tips & Tricks

### Useful Shortcuts
- **Ctrl + ;** → Insert today's date
- **Ctrl + Shift + :** → Insert current time
- **Ctrl + T** → Convert range to table
- **F2** → Edit cell formula

### Common Formulas
```excel
=TODAY()                    // Current date
=SUMIF(A:A,"Electronics",B:B)  // Conditional sum
=COUNTIF(C:C,">100")        // Count with criteria
=VLOOKUP(D2,Table,3,0)      // Look up values
```

---

## 📝 Best Practices

✅ Always keep a backup of original data  
✅ Use header row for all columns  
✅ Format numbers consistently (currency, decimal)  
✅ Document formulas with comments  
✅ Refresh pivot tables before sharing reports  
✅ Protect sheets to prevent accidental changes  

---

## 📄 License

MIT License - Feel free to use and modify

---

## 🤝 Feedback & Support

Found an issue? Have improvements? Contact me:
- 📧 Email: [shrutiraut0706@gmail.com](mailto:shrutiraut0706@gmail.com)
- 🐙 GitHub: [@shrutiraut](https://github.com/shrutiraut)

---

*Created: March 2026 | Last Updated: March 30, 2026*
