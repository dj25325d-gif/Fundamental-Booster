# 📊 Fundamental Booster – Excel Analytics Project

![Excel](https://img.shields.io/badge/Tool-Excel-green)
![Level](https://img.shields.io/badge/Level-Beginner--Intermediate-blue)
![Focus](https://img.shields.io/badge/Focus-Data%20Analysis-orange)
![Status](https://img.shields.io/badge/Status-Completed-brightgreen)

---

## 📌 Overview

This project is a hands-on Excel analytics workbook built to practice and demonstrate core data analysis skills using realistic datasets.

It focuses on applying formulas to solve practical problems across three domains:

* Student performance tracking
* Sales data analysis
* Employee data management

---

## 💼 Resume-Ready Description

> Built a multi-sheet Excel analytics workbook to analyze student, sales, and employee datasets. Implemented logical formulas, lookup functions, and data transformations to derive insights such as performance classification, sales summaries, and employee metrics.

---

## 📂 Project Structure

---

### 🎓 Student Data Analysis

#### 📷 Preview

![Student Data](screenshots/sc1.png)

#### Columns & Formula Breakdown

* **Math_Grade**

```excel
=IF(C2>=90,"A",IF(C2>=70,"B",IF(C2>=50,"C","D")))
```

* **Top_Scores**

```excel
=IF(AND(C2>80,D2>80,E2>80),"Yes","No")
```

#### Summary Metrics

```excel
=COUNTIF(C:C,">50")
=COUNTIF(H:H,"Yes")
```

---

### 💼 Sales Data Analysis

#### 📷 Preview

![Sales Data](screenshots/sc2.png)

#### Key Formulas

* **Discount**

```excel
=IF(E2>20000,E2*0.1,0)
```

* **Promos**

```excel
=IF(E2>15000,"Eligible","Not Eligible")
```

* **Rounded Sales**

```excel
=ROUND(E2,-2)
```

#### Lookup Examples

```excel
=VLOOKUP(2005,A:E,5,FALSE)
=INDEX(E:E,MATCH("Person 8",D:D,0))
=SUMIFS(E:E,B:B,"Keyboard",C:C,"East")
```

---

### 🧑‍💻 Employee Data Management

#### 📷 Preview

![Employee Data](screenshots/sc3.png)

#### Key Formulas

* **First Name**

```excel
=LEFT(B2,FIND(" ",B2)-1)
```

* **Uppercase Name**

```excel
=UPPER(B2)
```

* **Years Employed**

```excel
=DATEDIF(E2,TODAY(),"Y")
```

---

## 🧠 Excel Cheat Sheet

### Logical

* `IF`, `AND`, `OR`

### Lookup

* `VLOOKUP`, `XLOOKUP`, `INDEX-MATCH`

### Aggregation

* `SUM`, `COUNTIF`, `SUMIFS`

### Text

* `LEFT`, `UPPER`, `FIND`

### Date

* `TODAY`, `DATEDIF`

---

## 🚀 How to Use

1. Open `Fundamental Booster.xlsx`
2. Explore each sheet
3. Modify values and observe results
4. Practice rebuilding formulas

---

## 📎 Project Structure

```bash
project/
│
├── Fundamental Booster.xlsx
└── screenshots/
    ├── sc1.png
    ├── sc2.png
    └── sc3.png
```

---

## 🔮 Future Improvements

* Add dashboards & charts
* Introduce Pivot Tables
* Use dynamic array formulas

---

## ⭐ Final Thought

This project helped me move beyond just learning formulas to actually using Excel for problem-solving — which is where the real value lies.

---
