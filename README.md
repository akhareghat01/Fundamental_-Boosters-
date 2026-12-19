# 📊 Excel Data Analysis & Formula Practice Project

<p align="center">
  <strong>Hands-on Excel project covering Student Grades, Sales Analysis, and Employee Data</strong><br>
  <em>Built with Microsoft Excel Online</em>
</p>

---

## 🌟 Project Overview

This project demonstrates practical Excel skills through three datasets:

- 🎓 **Student Grade Analysis** — subject-wise marks, total score, percentage, grade classification, and student filtering.
- 🏆 **Top Performance Students** — a separate worksheet containing students selected from the student-grade dataset.
- 💼 **Employee Data Analysis** — employee details, salary lookups, text functions, joining dates, and age calculations.
- 🛒 **Sales Data Analysis** — product and regional sales, salesperson lookups, discount checks, and sales calculations.

The project focuses on applying Excel formulas to real-world-style tabular data and organizing the results in clearly labelled columns.

## 📁 Project Files

| File | Description |
|---|---|
| `Students Grade.xlsx` | Student records, marks, total score, percentage, grade, and formula outputs |
| `Top Performance Student.xlsx` | Separate list of top-performing students selected from the student dataset |
| `Sales Data.xlsx` | Product, region, salesperson, amount, date, and sales formula outputs |
| `Employee Data.xlsx` | Employee ID, name, department, salary, joining date, and employee analysis |

> **Note:** The Top Performance Students file is related to the Students Grade file. It is a separate output/list, not an unrelated dataset.

## 🧰 Excel Skills & Functions Used

| Function / Skill | Project application |
|---|---|
| `IF`, Nested `IF` | Grade and performance classification |
| `AND`, `OR` | Multiple-condition checks |
| `COUNTIFS` | Count students meeting a marks condition |
| `SUMIFS`, `AVERAGEIFS` | Conditional sales and marks calculations |
| `VLOOKUP` | Look up sales amount using a product |
| `XLOOKUP` | Retrieve employee salary information |
| `INDEX`, `MATCH`, `XMATCH` | Lookup and position matching |
| `FILTER` | Extract students with Math marks above 80 |
| `INDIRECT`, `OFFSET` | Dynamic cell reference and range-based total |
| `LEFT`, `UPPER`, `LOWER` | Text extraction and text formatting |
| `TEXT` | Display dates or values in a chosen format |
| `ROUND`, `CEILING`, `FLOOR` | Rounding sales amounts |
| Date functions | Work with joining dates, date differences, and age practice calculations |

## 🔄 Project Workflow

```mermaid
flowchart TD
    A([📂 Start: Excel Project]) --> B[📥 Load the Excel datasets]
    B --> C[🎓 Student Grade Analysis]
    B --> D[🛒 Sales Data Analysis]
    B --> E[💼 Employee Data Analysis]

    C --> F[🧮 Calculate totals, percentages and grades]
    F --> G[🔎 Apply COUNTIFS and FILTER]
    G --> H[🏆 Create Top Performance Students list]

    D --> I[💰 Analyse sales amount and discounts]
    I --> J[🔍 Apply VLOOKUP and salesperson lookups]
    J --> K[📈 Apply rounding and dynamic calculations]

    E --> L[👤 Analyse employee names and salaries]
    L --> M[🔎 Apply XLOOKUP and text functions]
    M --> N[📅 Analyse joining dates and age]

    H --> O[✅ Review formula outputs]
    K --> O
    N --> O
    O --> P([🎉 Project Completed])
```

## 🎓 Student Grade Analysis

The `Students Grade.xlsx` file contains student records and subject marks for:

- Mathematics
- Science
- English

The worksheet includes calculated fields such as:

- ➕ Total Score
- 💯 Maximum Marks
- 📊 Percentage
- 🏅 Grade
- 📌 Performance Status
- 🔢 Conditional student counts and averages
- 🔎 Student lookup and dynamic reference results
- 🎯 Students scoring above 60 and above 80 in Mathematics

### 🏆 Top Performance Students

The `Top Performance Student.xlsx` file contains a separate list extracted from the student-grade records.

It includes:

- Student ID and Name
- Math, Science, and English marks
- Enrollment Date
- Total Marks and Maximum Marks
- Percentage and Grade

**Filtering rule used in the student worksheet:** the `FILTER` formula extracts students whose Mathematics marks are greater than 80.

```excel
=FILTER(B2:B21,C2:C21>80,"No Students Found")
```

The formula returns student names in the `Students Above 80` output column. The separate Top Performance Students file preserves the related student details.

### Student Analysis Flowchart

```mermaid
flowchart TD
    A[🎓 Student Records] --> B[📚 Read subject marks]
    B --> C[➕ Calculate Total Score]
    C --> D[💯 Calculate Percentage]
    D --> E[🏅 Assign Grade / Performance]
    E --> F[🔢 Count students above a marks threshold]
    F --> G[🎯 Filter Math marks above 80]
    G --> H[🏆 Top Performance Students list]
```

## 🛒 Sales Data Analysis

The `Sales Data.xlsx` file contains sales records with fields such as:

- Sales ID
- Product
- Region
- Salesperson
- Amount
- Date
- Discount %

The worksheet applies formulas for:

- 💸 Discount eligibility
- 🌍 Conditional regional and product sales calculations
- 🔍 Product-based sales amount lookup with `VLOOKUP`
- 👥 Salesperson lookup
- 📅 Month extraction / date-related analysis
- ↕️ Product position with `XMATCH`
- ⚙️ Dynamic sales total using `OFFSET`
- 🔢 Rounded, ceiling, and floor amounts

**VLOOKUP example used for the available data:**

```excel
=VLOOKUP(B2,$B$2:$E$21,4,FALSE)
```

This looks up the product in column B and returns the corresponding **Amount** from column E. The source sales dataset contains an `Amount` field; it does not provide a separate product-price field.

## 💼 Employee Data Analysis

The `Employee Data.xlsx` file contains:

- Employee ID
- Name
- Department
- Salary
- Joining Date

The worksheet demonstrates:

- 🔎 Employee ID and salary lookup
- `XLOOKUP` for retrieving salary information
- ✂️ First-name extraction
- 🔠 Uppercase and lowercase text conversion
- 📅 Joining-date calculations
- 🎂 Age practice calculations using added sample dates of birth

> **Data note:** The original employee dataset provides Joining Date but does not contain Date of Birth. Any Date of Birth values added for age-function practice are sample values, not verified employee information.

## 🧭 Employee Analysis Flowchart

```mermaid
flowchart TD
    A[💼 Employee Records] --> B[👤 Employee ID and Name]
    B --> C[🔎 Lookup Employee Salary]
    C --> D[🔠 Apply Text Functions]
    D --> E[📅 Analyse Joining Date]
    E --> F[🎂 Practice Age Calculation]
    F --> G[✅ Review Employee Outputs]
```

Project Explaination Link :

## 📌 Key Learning Outcomes

By completing this project, I practised how to:

1. Organize and work with multiple Excel datasets.
2. Apply logical and conditional formulas.
3. Perform exact-match lookups.
4. Extract records dynamically using `FILTER`.
5. Analyse student marks, grades, sales amounts, and employee information.
6. Use text, date, and mathematical functions.
7. Check formula outputs and troubleshoot common Excel errors.

## 🛠️ Tools Used

- Microsoft Excel Online
- Excel formulas and functions
- Mermaid flowcharts for project documentation

## 👨‍💻 Author

**Armin Khareghat**

*Aspiring Data Analyst | Learning Excel, Python, MySQL, Power BI, and Data Science*

---

<p align="center">
  ⭐ <strong>Thank you for visiting this project!</strong><br>
  <em>Learning by doing, one formula at a time.</em> 🚀
</p>
