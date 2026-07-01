# Data Cleaning and Transformation in Excel

## Project Overview

This project demonstrates data cleaning and transformation techniques using Microsoft Excel. The dataset contains product information, including Product ID, Product Name, Brand Name, Price, Quantity, and Category. Several data quality issues such as missing values, inconsistent text formatting, typos, and duplicate records were identified and resolved.

---

## Dataset

The dataset contains the following columns:

- Product ID
- Product Name
- Brand Name
- Price ($)
- Quantity
- Category

---

## Data Cleaning Process

### 1. Handling Missing Values

- Missing values in the **Price** column were replaced using the **Median** value.
- Missing values in the **Category** column were filled using the corresponding Product Name and XLOOKUP.

---

### 2. Correcting Inconsistent Data

- Standardized the **Product Name** column using the **PROPER()** function.
- Corrected inconsistent category names such as:
  - Electroni → Electronics

---

### 3. Removing Duplicate Records

- Identified duplicate rows.
- Removed duplicates using **Data → Remove Duplicates**.

---

## Data Transformation

### Product ID Split

Split the **Product ID** into:

- Manufacturing Date
- Country Code

using **Text to Columns**.

---

### Merge Columns

Merged **Brand Name** and **Product Name** into a new column:

**Product Brand**

Example:

- Dell Laptop
- Nike Sneakers
- Samsung Smartphone

---

## Formatting

Applied the following formatting:

- Currency format for the **Price** column.
- Date format for the **Manufacturing Date** column.
- Proper text formatting using **PROPER()**.

---

## Excel Functions Used

- PROPER()
- IF()
- XLOOKUP()
- MEDIAN()
- LEFT()
- RIGHT()
- CONCAT()
- DATEVALUE()
- Text to Columns
- Find & Replace
- Remove Duplicates
- Conditional Formatting

---

## Key Skills Demonstrated

- Data Cleaning
- Missing Value Imputation
- Duplicate Removal
- Data Transformation
- Text Standardization
- Lookup Functions
- Excel Formatting
- Data Preparation

---

## Tools Used

- Microsoft Excel

---

## Outcome

The raw dataset was successfully cleaned, transformed, and standardized into a consistent and analysis-ready dataset suitable for reporting and dashboard creation.
