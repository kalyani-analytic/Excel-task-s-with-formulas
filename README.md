# 📊 Assignments 2 & 3: Excel Data Processing and Data Visualization

---

# 📌 Overview

These assignments focus on **data cleaning, transformation, analysis, and visualization** using Microsoft Excel or Google Sheets.

* **Assignment 2:** Employee Data Processing
* **Assignment 3:** Data Visualization & Pivot Analysis

The goal is to convert raw datasets into **clean, structured, and insightful information**.

---

# 🧾 Assignment 2: Employee Data Processing

## 📂 Dataset Description

The dataset contains employee details:

* Employee_ID
* Name
* Department
* Salary
* Joining_Year

⚠️ Note: Duplicate entry found for Employee_ID **E104**.

---

## ⚙️ Tasks Performed

### 1. Sorting Data

* Sorted Salary column in **descending order (highest → lowest)**.

---

### 2. Filtering Data

* Applied filter to display only **HR department employees**.

---

### 3. Splitting Name Column

* Created:

  * **First_Name (Column F)**
  * **Last_Name (Column G)**
* Used:

```excel id="q7dn2k"
=LEFT(B2, FIND(" ", B2)-1)
=RIGHT(B2, LEN(B2)-FIND(" ", B2))
```

---

### 4. Removing Duplicates

* Removed duplicate rows using:

  * **Employee_ID as unique key**

---

### 5. Formatting Table

* Converted data into **Excel Table**
* Applied:

  * Bold headers
  * Alternating row colors

---

## 🔍 XLOOKUP Implementation (IMPORTANT)

To meet assignment requirements:

### Example 1: Find Salary using Employee_ID

```excel id="l0q3ne"
=XLOOKUP("E102", A2:A6, D2:D6)
```

### Example 2: Find Department

```excel id="q2pl8s"
=XLOOKUP("E103", A2:A6, C2:C6)
```

---

## 📊 Data Analysis & Insights

### 💡 Key Findings:

* **Highest Salary:** ₹65,000 (IT Department)
* **Lowest Salary:** ₹45,000 (HR Department)
* **IT Department** has the highest-paid employees
* **HR Department** shows lower salary range
* Employees joining earlier (2017–2018) tend to have **higher salaries**
* Duplicate data was identified and removed successfully

---

## 📎 Conclusion (Assignment 2)

This assignment improved understanding of:

* Data cleaning techniques
* Data transformation
* Lookup functions (XLOOKUP)
* Basic data analysis

---

# 📈 Assignment 3: Data Visualization

## 📂 Dataset Description

The dataset includes:

* Month
* Product
* Region
* Sales
* Profit

---

## 📊 Charts Created

### 1. Bar Chart (Monthly Sales)

* Shows **Sales per Month**
* Title: *Monthly Sales Bar Chart*
  📸 Screenshot: screenshot_1

---

### 2. Column Chart (Profit by Product)

* Compares **Profit across Products**
  📸 Screenshot: screenshot_2

---

### 3. Pie Chart (Sales by Region)

* Displays **percentage contribution of each Region**
  📸 Screenshot: screenshot_3

---

### 4. Line Chart (Sales Trend)

* Shows **Sales trend over time**
* Title: *Monthly Sales Trend*
  📸 Screenshot: screenshot_4

---

### 5. Scatter Plot (Sales vs Profit)

* Shows relationship between **Sales and Profit**
  📸 Screenshot: screenshot_5

---

### 6. Pivot Table (Total Sales by Region)

* Rows: Region
* Values: Total Sales
  📸 Screenshot: screenshot_6

---

## 📊 Chart Analysis & Insights

### 💡 Observations:

* Sales show an **increasing trend over months**
* **June has highest Sales and Profit**
* Strong **positive correlation** between Sales and Profit
* Some regions contribute more significantly (e.g., East/West)
* Product performance varies across months

---

## 📊 Visualization Enhancements

* Added chart titles and axis labels
* Enabled data labels (especially in Pie Chart)
* Used different chart types for better understanding

---


