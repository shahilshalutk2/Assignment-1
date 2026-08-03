# E-Commerce Product Dataset Analysis (Excel Assignment)

This repository contains an Excel-based analysis of an e-commerce product dataset. The project demonstrates core data manipulation, aggregation, logical categorization, conditional calculations, and string extraction techniques using Microsoft Excel.

---

## 📂 Dataset Summary

The dataset contains **34 product records** with details on product names, brands, unit prices, quantities, categories, and embedded location/date metadata within unique Product IDs.

| Field Name | Description | Example |
| :--- | :--- | :--- |
| **Product ID** | Unique composite string (Day-Month-Country) | `28-JAN-US` |
| **Product Name** | Name of the product | `Laptop` |
| **Brand Name** | Brand manufacturer | `Dell` |
| **Price ($)** | Unit price of the product | `$1000` |
| **Quantity** | Available stock quantity | `30` |
| **Category** | Product category classification | `Electronics` |

---

## 📊 Completed Tasks & Formulas

### 1. Basic Aggregations (`SUM`, `COUNTA`, `AVERAGE`)
* **Total Dataset Price:** `$10,100`  
  * **Formula:** `=SUM(D2:D35)`
* **Total Product Count:** `34`  
  * **Formula:** `=COUNTA(A2:A35)`
* **Average Product Price:** `$297.06`  
  * **Formula:** `=AVERAGE(D2:D35)`

### 2. Extreme Values (`MIN`, `MAX`)
* **Minimum Product Price:** `$30` *(Adidas T-Shirt)*  
  * **Formula:** `=MIN(D2:D35)`
* **Maximum Product Price:** `$1000` *(Dell Laptop)*  
  * **Formula:** `=MAX(D2:D35)`

### 3. Logical Categorization (`IF`)
Created a new column named **Price Range** to classify products:
* **Formula:** `=IF(D2>=500, "High Price", "Standard Price")`
* **Logic:** Products with a price $\ge \$500$ are categorized as **High Price**, while all others are **Standard Price**.

### 4. Conditional Aggregations (`SUMIF`, `COUNTIF`)
* **Total Price for 'Electronics' Category:** `$8,050`  
  * **Formula:** `=SUMIF(F2:F35, "Electronics", D2:D35)`
* **Count of Products Under $100:** `11`  
  * **Formula:** `=COUNTIF(D2:D35, "<100")`

### 5. Text Formatting (`LEFT`, `RIGHT`, `MID`)
Extracted metadata embedded within the **Product ID** column into three new columns:
* **Day (First 2 Characters):**  
  * **Formula:** `=LEFT(A2, 2)` $\rightarrow$ e.g., `28`
* **Country Code (Last 2 Characters):**  
  * **Formula:** `=RIGHT(A2, 2)` $\rightarrow$ e.g., `US`
* **Month (4th to 6th Characters):**  
  * **Formula:** `=MID(A2, 4, 3)` $\rightarrow$ e.g., `JAN`

---

## 📁 File Structure

```text
.
├── Entri Assignment-1.xlsx    # Completed Excel Workbook with calculated formulas
├── Assignment-1.pdf          # Problem Statement & Dataset Document
└── README.md                 # Project documentation
