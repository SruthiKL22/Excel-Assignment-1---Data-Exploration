# 📊 Excel Assignment 1 – Data Exploration

<p align="center">
  <img src="https://img.shields.io/badge/Microsoft-Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white" alt="Microsoft Excel"/>
  <img src="https://img.shields.io/badge/Category-Data%20Exploration-blue?style=for-the-badge" alt="Data Exploration"/>
  <img src="https://img.shields.io/badge/Status-Completed-success?style=for-the-badge" alt="Completed"/>
</p>

## 📌 About the Project

This project is part of my Microsoft Excel learning journey. It focuses on exploring a product dataset and performing basic data analysis using different Excel formulas and functions.

The assignment covers mathematical calculations, logical operations, conditional calculations, and text extraction techniques.

## 🎯 Objectives

- Calculate the total and average product prices.
- Identify minimum and maximum product prices.
- Count the number of products in the dataset.
- Categorize products based on their prices using the IF function.
- Calculate category-wise totals using SUMIF.
- Count products based on specific conditions using COUNTIF.
- Extract information from Product IDs using LEFT, RIGHT, and MID functions.

## 📂 Project Structure

```text
📁 Excel-Assignment-1-Data-Exploration
│
├── 📄 README.md
│
└── 📊 Excel Assignment 1 - Data Exploration.xlsx
```

## 📋 Dataset Overview

The dataset contains **34 product records** with the following columns:

| Column Name | Description |
|---|---|
| Product ID | Unique identification of each product |
| Product Name | Name of the product |
| Brand Name | Brand associated with the product |
| Price ($) | Price of the product |
| Quantity | Available product quantity |
| Category | Product category |

## 🧮 Tasks & Excel Formulas

### 1️⃣ SUM, COUNT and AVERAGE

Used basic Excel functions to calculate product statistics.

| Task | Formula | Result |
|---|---|---:|
| Total Price | `=SUM(D2:D35)` | $10,100 |
| Number of Products | `=COUNTA(B2:B35)` | 34 |
| Average Price | `=AVERAGE(D2:D35)` | $297.06 |

### 2️⃣ MIN and MAX

Identified the lowest and highest product prices.

| Task | Formula | Result |
|---|---|---:|
| Minimum Price | `=MIN(D2:D35)` | $30 |
| Maximum Price | `=MAX(D2:D35)` | $1,000 |

### 3️⃣ IF Function – Price Classification

Created a new column named **Price Range** to classify products into two categories.

**Formula:**

```excel
=IF(D2>=500,"High Price","Standard Price")
```

**Classification:**

- 💰 Price greater than or equal to $500 → High Price
- 🛍️ Price below $500 → Standard Price

### 4️⃣ SUMIF and COUNTIF

Applied conditional functions to analyze product categories and prices.

| Task | Formula | Result |
|---|---|---:|
| Total Electronics Price | `=SUMIF(F2:F35,"Electronics",D2:D35)` | $8,050 |
| Products Below $100 | `=COUNTIF(D2:D35,"<100")` | 11 |

### 5️⃣ Text Functions – LEFT, RIGHT and MID

Created three new columns to extract information from Product IDs.

| Function | Formula | Extracted Information |
|---|---|---|
| LEFT | `=LEFT(A2,2)` | Day |
| RIGHT | `=RIGHT(A2,2)` | Country Code |
| MID | `=MID(A2,4,3)` | Month |

**Example:**

Product ID: `28-JAN-US`

- 📅 Day: 28
- 🗓️ Month: JAN
- 🌍 Country Code: US

## 📚 Excel Functions Covered

| Function | Purpose |
|---|---|
| SUM | Calculates the total of values |
| COUNTA | Counts non-empty cells |
| AVERAGE | Calculates the average |
| MIN | Finds the minimum value |
| MAX | Finds the maximum value |
| IF | Performs logical comparisons |
| SUMIF | Calculates totals based on a condition |
| COUNTIF | Counts cells based on a condition |
| LEFT | Extracts characters from the left |
| RIGHT | Extracts characters from the right |
| MID | Extracts characters from the middle |

## 🛠️ Tools & Technologies

- 📊 Microsoft Excel
- 🧮 Excel Formulas and Functions
- 🐙 GitHub
- 📝 Markdown

## 📈 Key Learnings

Through this assignment, I gained practical experience in:

- Data exploration and basic analysis.
- Applying mathematical and statistical functions.
- Using logical and conditional formulas.
- Working with text functions.
- Extracting and organizing information from datasets.

## 📁 Assignment File

📊 **Excel Assignment:** `Excel Assignment 1 - Data Exploration.xlsx`

The workbook contains:
- Instructions worksheet
- Dataset worksheet
- Applied Excel formulas
- Calculated results

## 👩‍💻 Author

**Excel Assignment 1 – Data Exploration**

This project is part of my continuous learning journey in Microsoft Excel and Data Analytics.

---

⭐ *Every formula is a step towards becoming a better data analyst!*
