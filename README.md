<<<<<<< HEAD
# Excel-Fundamental-Booster
build experience of different types of function in excel
=======
<div align="center">

# -- ! Excel Functions & Formulas Practice ! -  -
### *Hands-On Data Analysis with Logical, Lookup, Text, Math & Date Functions*

<br/>

> *"Master the formulas, and a spreadsheet stops being a grid — it becomes an analysis engine."*

</div>

---

## 📋 Table of Contents

- [📌 Overview](#-overview)
- [🖼️ Project Preview](#️-project-preview)
- [🎯 Problem Statement](#-problem-statement)
- [✨ Key Features](#-key-features)
- [🏗️ Project Structure](#️-project-structure)
- [🔄 Project Workflow](#-project-workflow)
- [📥 Part A — Datasets](#-part-a--datasets)
- [📊 Part B — Functions & Operations](#-part-b--functions--operations)
- [🛠️ Tech Stack](#️-tech-stack)
- [📈 Results & Insights](#-results--insights)
- [🏆 Advantages](#-advantages)
- [🚀 How to Use](#-how-to-use)
- [📄 License](#-license)
- [👤 Author](#-author)
- [🙏 Acknowledgements](#-acknowledgements)

---

## 📌 Overview

**Excel Functions & Formulas Practice** is a beginner-friendly Microsoft Excel workbook that demonstrates more than 20 commonly used functions across **three practice sheets**: Student Records, Sales Records and Employee Records. Each sheet has a data table on the left and a set of labelled formula demos (INPUT → OUTPUT) on the right.

This project is designed to:
- Practise logical, statistical, lookup, text, math and date functions
- Compare classic lookups (`VLOOKUP`, `INDEX & MATCH`) with modern ones (`XLOOKUP`, `XMATCH`, `FILTER`)
- Understand **relative vs absolute cell references**
- Build calculated columns such as Total, Percentage, Grade, Pass/Fail and Discount Eligibility

---

## 🖼️ Project Preview

<div align="center">

### 🎓 Sheet 1 — Student Records
![Sheet 1 - Student Data](Sheet1_Student_Data.png)

### 💰 Sheet 2 — Sales Records
![Sheet 2 - Sales Data](Sheet2_Sales_Data.png)

### 👔 Sheet 3 — Employee Records
![Sheet 3 - Employee Data](Sheet3_Employee_Data.png)

</div>

---

## 🎯 Problem Statement

> **Objective:** Use Excel formulas to calculate, classify, search and transform data in three different real-world style datasets.

| 📂 Sheet | 📄 Dataset | 🔍 Focus |
|----------|-----------|----------|
| Sheet 1 | Student Records (20 rows) | Logical, statistical & lookup functions, FILTER, cell references |
| Sheet 2 | Sales Records (20 rows) | Conditional sum, lookups, XMATCH, OFFSET, discount logic |
| Sheet 3 | Employee Records (20 rows) | Text, rounding, date and INDIRECT functions, lookups |

---

## ✨ Key Features

| Feature | Description |
|--------|-------------|
| 🧮 **Calculated Columns** | Total, Percentage, Pass/Fail, Grade and Discount Eligibility are derived using formulas |
| 🔀 **Logical Functions** | `IF` combined with `AND` for multi-condition checks |
| 📊 **Conditional Statistics** | `COUNT`, `COUNTIFS`, `AVERAGEIFS` and `SUMIFS` |
| 🔍 **Lookup Functions** | `VLOOKUP`, `XLOOKUP`, `XMATCH`, `INDEX & MATCH`, `FILTER` |
| 🔤 **Text Functions** | `LEFT`, `FIND`, `UPPER`, `LOWER` |
| 🔢 **Math Functions** | `ROUND`, `CEILING`, `FLOOR` |
| 📅 **Date Functions** | `DATEDIF` for years and days between dates |
| 🔗 **Reference Functions** | `OFFSET`, `INDIRECT` plus relative and absolute references |

---

## 🏗️ Project Structure

```
📦 excel-functions-practice/
│
├── 📄 Excel_Functions_Practice.xlsx   ← Workbook with 3 sheets
│
├── 🖼️ Sheet1_Student_Data.png         ← Sheet 1 preview
├── 🖼️ Sheet2_Sales_Data.png           ← Sheet 2 preview
├── 🖼️ Sheet3_Employee_Data.png        ← Sheet 3 preview
│
└── 📄 README.md                       ← Project documentation
```

---

## 🔄 Project Workflow

```
Prepare Data Tables (3 sheets × 20 rows)
              │
              ▼
┌──────────────────────────────────┐
│  Add Calculated Columns          │  ← Total, %, Grade, Eligibility
└───────────────┬──────────────────┘
                ▼
┌──────────────────────────────────┐
│  Apply Statistical Functions     │  ← COUNT, COUNTIFS, AVERAGEIFS, SUMIFS
└───────────────┬──────────────────┘
                ▼
┌──────────────────────────────────┐
│  Build Lookup Demos              │  ← VLOOKUP, XLOOKUP, XMATCH, INDEX&MATCH
└───────────────┬──────────────────┘
                ▼
┌──────────────────────────────────┐
│  Text, Math & Date Functions     │  ← LEFT, FIND, ROUND, DATEDIF ...
└───────────────┬──────────────────┘
                ▼
┌──────────────────────────────────┐
│  Verify Output & Format Sheets   │  ← Borders, headers, number formats
└──────────────────────────────────┘
```

---

## 📥 Part A — Datasets

### 🎓 1. Sheet 1 — Student Records

| Property | Detail |
|----------|--------|
| 👥 **Records** | 20 students (ID 1001 – 1020) |
| 🗂️ **Columns** | Student ID, Name, Math, Science, English, Enrollment Date, Total, Percentage, Pass/Fail, Grade, IF WITH AND FORMULAS |
| 🧮 **Calculated Columns** | Total (sum of 3 subjects), Percentage (Total ÷ 3), Pass/Fail, Grade, IF + AND check |

![Sheet 1 - Student Data](Sheet1_Student_Data.png)

---

### 💰 2. Sheet 2 — Sales Records

| Property | Detail |
|----------|--------|
| 🧾 **Records** | 20 sales (ID 2001 – 2020) |
| 🗂️ **Columns** | Sales ID, Product, Region, Salesperson, Amount (₹), Date, Discount, Discount Eligibility |
| 📦 **Products** | Keyboard, Printer, Mouse, Monitor, Laptop |
| 🌍 **Regions** | North, South, East, West |
| 🧮 **Calculated Columns** | Discount (tiered by amount) and Discount Eligibility |

![Sheet 2 - Sales Data](Sheet2_Sales_Data.png)

---

### 👔 3. Sheet 3 — Employee Records

| Property | Detail |
|----------|--------|
| 👥 **Records** | 20 employees (ID 3001 – 3020) |
| 🗂️ **Columns** | Employee ID, Name, Department, Salary (₹), Joining Date |
| 🏢 **Departments** | Finance, HR, IT, Marketing |

![Sheet 3 - Employee Data](Sheet3_Employee_Data.png)

---

## 📊 Part B — Functions & Operations

### 🔀 4. Logical & Calculated Columns (Sheet 1)

| Column | Function Used | Purpose |
|--------|---------------|---------|
| **Total** | `SUM` | Adds Math + Science + English |
| **Percentage** | Arithmetic | Total ÷ 3 |
| **Pass/Fail** | `IF` | Marks each student Pass or Fail |
| **Grade** | Nested `IF` | Assigns grade A, B or C by percentage |
| **IF WITH AND** | `IF` + `AND` | Returns `TRUE` only when **all** conditions are met |

**Typical syntax:**
```excel
=IF(AND(C2>80, D2>80), TRUE, FALSE)
=IF(H2>=90, "A", IF(H2>=70, "B", "C"))
```

---

### 📈 5. Statistical Functions

| Function | Sheet | Result in Workbook | Purpose |
|----------|-------|--------------------|---------|
| `COUNT` | Sheet 1 | **20** | Counts numeric entries |
| `COUNTIFS` | Sheet 1 | **10** | Counts rows meeting multiple conditions |
| `AVERAGEIFS` | Sheet 1 | **82.33** | Averages values that meet conditions |
| `SUMIFS` | Sheet 2 | **31238** | Sums amounts that meet conditions |

**Typical syntax:**
```excel
=COUNTIFS(range1, criteria1, range2, criteria2)
=AVERAGEIFS(average_range, criteria_range, criteria)
=SUMIFS(sum_range, criteria_range, criteria)
```

---

### 🔍 6. Lookup & Search Functions

| Function | Sheet | Input | Output | Description |
|----------|-------|-------|--------|-------------|
| `VLOOKUP` | Sheet 1 | Student ID **1010** | **Sahil** | Vertical lookup by ID |
| `VLOOKUP` | Sheet 2 | Sales ID **2015** | **15678** | Returns the sale amount |
| `XLOOKUP` | Sheet 2 | Salesperson **HARSHIL** | **19757** | Modern lookup, any direction |
| `XLOOKUP` | Sheet 3 | Name **Jay Mehta** | **31943** | Returns the salary |
| `XMATCH` | Sheet 2 | Product **LAPTOP** | **13** | Position of first match |
| `INDEX & MATCH` | Sheet 2 | Name **Mukesh** | **35611** | Flexible two-function lookup |
| `INDEX & MATCH` | Sheet 3 | Name **Om Goyal** | **Finance** | Returns the department |
| `FILTER` | Sheet 1 | Condition on records | **Dev, Mehul** rows | Returns all matching records as a spilled range |

**Typical syntax:**
```excel
=VLOOKUP(lookup_value, table, col_index, FALSE)
=XLOOKUP(lookup_value, lookup_array, return_array)
=XMATCH(lookup_value, lookup_array)
=INDEX(return_range, MATCH(lookup_value, lookup_range, 0))
=FILTER(array, condition)
```

---

### 🔤 7. Text Functions (Sheet 3)

| Function | Input | Output | Purpose |
|----------|-------|--------|---------|
| `LEFT` | Dhaval Kachiya | **Dhaval** | Extracts leading characters |
| `FIND` | Dhaval Kachiya | **6** | Position of the space character |
| `UPPER` | Jaydeep patel | **JAYDEEP PATEL** | Converts to capitals |
| `LOWER` | Jaydeep patel | **jaydeep patel** | Converts to lowercase |

**Typical syntax:**
```excel
=LEFT(B2, FIND(" ", B2) - 1)
=UPPER(B4)    =LOWER(B4)
```

---

### 🔢 8. Math Functions (Sheet 3)

| Function | Output | Purpose |
|----------|--------|---------|
| `ROUND` | **109972.68** | Rounds a number to given digits |
| `CEILING` | **90426** | Rounds **up** to the nearest multiple |
| `FLOOR` | **90420** | Rounds **down** to the nearest multiple |

**Typical syntax:**
```excel
=ROUND(number, digits)
=CEILING(number, significance)
=FLOOR(number, significance)
```

---

### 📅 9. Date Function — DATEDIF (Sheet 3)

| Input | Unit | Output | Meaning |
|-------|------|--------|---------|
| 05-02-2008 → today | `"Y"` | **18** | Complete years elapsed |
| 12-05-2016 → 20-06-2017 | `"D"` | **404** | Days between two dates |

**Typical syntax:**
```excel
=DATEDIF(start_date, end_date, "Y")    -- years
=DATEDIF(start_date, end_date, "D")    -- days
```

> 📝 The "years" result is calculated against today's date, so it will change as time passes.

---

### 🔗 10. Reference Functions

| Function | Sheet | Output | Purpose |
|----------|-------|--------|---------|
| `OFFSET` | Sheet 2 | **92081** | Returns a value or range shifted from a starting cell |
| `INDIRECT` (input `D2:D15`) | Sheet 3 | **989922.68** | Converts text such as `"D2:D15"` into a live range |

**Typical syntax:**
```excel
=OFFSET(reference, rows, cols, [height], [width])
=SUM(INDIRECT("D2:D15"))
```

---

### 📌 11. Relative vs Absolute References (Sheet 1)

| X | Y | Relative Reference | Absolute Reference |
|---|---|--------------------|--------------------|
| 2 | 2 | 4 | 4 |
| 3 | 3 | 9 | 6 |
| 4 | 4 | 16 | 8 |
| 5 | 5 | 25 | 10 |
| 6 | 6 | 36 | 12 |

| Reference Type | Behaviour | Example |
|----------------|-----------|---------|
| **Relative** | Changes when the formula is copied down, so X × Y moves with each row | `=A2*B2` |
| **Absolute** | Stays fixed with `$`, so every row multiplies by the same cell | `=A2*$B$2` |

---

## 🛠️ Tech Stack

| Tool | Purpose |
|------|---------|
| 📗 **Microsoft Excel** (365 / 2021+) | Workbook creation and formulas |
| 🧮 **Formulas & Functions** | Logical, statistical, lookup, text, math, date |
| 🔍 **Dynamic Array Functions** | `FILTER`, `XLOOKUP`, `XMATCH` |
| 🎨 **Cell Formatting** | Borders, header fill, currency (₹) and date formats |

> ⚠️ `XLOOKUP`, `XMATCH` and `FILTER` need **Excel 2021 or Microsoft 365**.

---

## 📈 Results & Insights

- 🎓 **Student performance** — Mehul has the top score at **95%** (Grade A, total 285) and is the only A-grade student. Of the 20 students, 9 earned Grade B and 10 earned Grade C.
- ✅ **IF WITH AND** — Only three students (Dev, Mehul and Parth) satisfy all the combined conditions.
- 💰 **Sales** — Amounts range from about ₹5,264 to ₹46,429, and 11 of the 20 sales are flagged *Eligible* for the discount while 9 are *Not Eligible*.
- 👔 **Employees** — Salaries range from ₹31,943 (Jay Mehta) to ₹1,16,284 (Vipul Shah), and the INDIRECT demo totals the first 14 salaries (D2:D15) to ₹9,89,922.68.
- 🔍 **Modern vs classic lookups** — `XLOOKUP` and `INDEX & MATCH` can search in any direction, while `VLOOKUP` only looks to the right of the lookup column.

---

## 🏆 Advantages

| Advantage | Detail |
|-----------|--------|
| 🎓 **Beginner Friendly** | Each function has a labelled INPUT → OUTPUT example |
| 📚 **Wide Coverage** | 20+ functions across 6 categories in one workbook |
| 🔄 **Reusable Patterns** | Formulas can be reused on any similar dataset |
| 🖥️ **No Add-ins Needed** | Uses only built-in Excel features |
| 🧪 **Extensible** | Easy to add `IFERROR`, `SUMPRODUCT`, Pivot Tables or Charts |

---

## 🚀 How to Use

1. **Open** `Excel_Functions_Practice.xlsx` in Microsoft Excel 2021 or 365.
2. **Switch between the three sheets** — Students, Sales and Employees.
3. **Change an INPUT cell** (for example, Student ID `1010` or product `LAPTOP`) and watch the OUTPUT update.
4. **Click any result cell** to read the formula in the formula bar.
5. **Experiment** — copy formulas down, change criteria or try other functions on the same data.

---

## 📄 License

This project is licensed under the **MIT License** — see the [LICENSE](LICENSE) file for full details.

```
MIT License — Free to use, modify, and distribute with attribution.
```

---

## 👤 Author

<div align="center">

### Dhaval Kachiya

[![GitHub](https://img.shields.io/badge/GitHub-yourhandle-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/)
[![LinkedIn](https://img.shields.io/badge/LinkedIn-Connect-0077B5?style=for-the-badge&logo=linkedin&logoColor=white)](https://www.linkedin.com/in/)

> *"Every dataset has a story — write the formula that tells it."*

**📍 Location:** India \
**🛠️ Skills:** Microsoft Excel · Formulas & Functions · Data Analysis · Data Cleaning

</div>

---

## 🙏 Acknowledgements

- 📗 [Microsoft Excel Support](https://support.microsoft.com/excel) — Official function reference
- 📖 [Exceljet](https://exceljet.net/) — Clear formula examples
- 🎓 [Kaggle Learn](https://www.kaggle.com/learn) — Data analysis courses
- 💬 [Stack Overflow Community](https://stackoverflow.com/) — Problem-solving support

---

<div align="center">

---

*Made with ❤️ and ☕ — Last updated: 08 December, 2026*

</div>
>>>>>>> 20f19a4 (Project-1)
