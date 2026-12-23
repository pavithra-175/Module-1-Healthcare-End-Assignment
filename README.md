# Module-1-Healthcare-End-Assignment
# Excel-Assignment-1-Healthcare-Analysis-and-Insights

## Project Overview

This assignment focuses on cleaning, transforming, and analyzing healthcare data using Microsoft Excel. The project involves working with Medical Examinations, Hospitalisation Details, and Customer Names datasets. Various Excel functions and tools were used to handle missing values, correct inconsistencies, transform data, calculate health-related categories, and combine multiple datasets for further analysis.

## Steps Performed

### 1. Handling Missing Values

- Used the `COUNTIF` function to identify and count missing values marked with `?` in the Medical Examinations and Hospitalisation Details sheets.
- Used Find and Replace (`Ctrl + H`) to replace missing Month values with `Sep`.
- Calculated the average Year using `AVERAGE` and `ROUND` functions.
- Identified the mode of smoker, Hospital tier, and City tier columns and replaced missing values with their most frequent values.
- Replaced missing State ID values with `Unknown`.

**Formulas used:**

```excel
=COUNTIF(B2:B2336,"~?")
```

```excel
=ROUND(AVERAGE(B2:B2344),0)
```

```excel
=COUNTIF(range,"No")
```

```excel
=COUNTIF(range,"Yes")
```

### 2. Splitting Customer Names

- Used Excel text functions to separate the original customer names into three different columns.
- Created Title, First Name, and Last Name columns.

**Formulas used:**

Title:

```excel
=INDEX(TEXTSPLIT(TRIM(TEXTAFTER(B2,","))," "),1,1)
```

First Name:

```excel
=INDEX(TEXTSPLIT(TRIM(TEXTAFTER(B2,","))," "),1,2)
```

Last Name:

```excel
=TRIM(TEXTBEFORE(B2,","))
```

### 3. Correcting Inconsistent Data

- Identified inconsistent text values in Heart Issues and smoker columns.
- Corrected lowercase `yes` values to `Yes` using Find and Replace (`Ctrl + H`).
- Replaced missing smoker values with the mode `No`.
- Converted `No major surgery` into numerical value `0` in the NumberOfMajorSurgeries column.

### 4. Creating Weight Status and Diabetes Status

- Created a new column named Weight Status based on BMI values.
- Categorized customers into Underweight, Normal Weight, Overweight, and Obesity.
- Created a new column named Diabetes Status based on HBA1C values.
- Categorized customers into Normal, Prediabetes, and Diabetes.

**Formulas used:**

Weight Status:

```excel
=IF(B2<18.5,"Underweight",IF(B2<25,"Normal Weight",IF(B2<30,"Overweight","Obesity")))
```

Diabetes Status:

```excel
=IF(C2<5.7,"Normal",IF(C2<6.5,"Prediabetes","Diabetes"))
```

### 5. Creating Date of Birth and Calculating Age

- Combined Year, Month, and Date columns to create a new Date of Birth column.
- Formatted Date of Birth using `dd-mmm-yyyy`.
- Created a new Age column using the dataset collection date, 8 June 2023, as the reference date.

**Formulas used:**

Date of Birth:

```excel
=DATE(B2,MONTH(1&C2),D2)
```

Age:

```excel
=DATEDIF(J2,DATE(2023,6,8),"Y")
```

### 6. Number Formatting

- Selected the charges column and opened Format Cells using `Ctrl + 1`.
- Applied Currency formatting.
- Selected `$ English (United States)` with two decimal places.

### 7. Combining Multiple Datasets

- Created a new worksheet named Healthcare.
- Used Customer ID as the common field to combine information from Medical Examinations and Hospitalisation Details.
- Applied the VLOOKUP function to retrieve the required columns from both datasets.
- Combined medical information, hospitalisation details, calculated health categories, and customer age into one dataset.

**Formulas used:**

Medical Examinations:

```excel
=VLOOKUP($A2,'Medical Examinations'!$A:$J,2,FALSE)
```

```excel
=VLOOKUP($A2,'Medical Examinations'!$A:$J,3,FALSE)
```

```excel
=VLOOKUP($A2,'Medical Examinations'!$A:$J,4,FALSE)
```

```excel
=VLOOKUP($A2,'Medical Examinations'!$A:$J,5,FALSE)
```

```excel
=VLOOKUP($A2,'Medical Examinations'!$A:$J,6,FALSE)
```

```excel
=VLOOKUP($A2,'Medical Examinations'!$A:$J,7,FALSE)
```

```excel
=VLOOKUP($A2,'Medical Examinations'!$A:$J,8,FALSE)
```

```excel
=VLOOKUP($A2,'Medical Examinations'!$A:$J,9,FALSE)
```

```excel
=VLOOKUP($A2,'Medical Examinations'!$A:$J,10,FALSE)
```

Hospitalisation Details:

```excel
=VLOOKUP($A2,'Hospitalisation Details'!$A:$K,10,FALSE)
```

```excel
=VLOOKUP($A2,'Hospitalisation Details'!$A:$K,6,FALSE)
```

```excel
=VLOOKUP($A2,'Hospitalisation Details'!$A:$K,7,FALSE)
```

```excel
=VLOOKUP($A2,'Hospitalisation Details'!$A:$K,8,FALSE)
```

```excel
=VLOOKUP($A2,'Hospitalisation Details'!$A:$K,9,FALSE)
```

```excel
=VLOOKUP($A2,'Hospitalisation Details'!$A:$K,11,FALSE)
```

### 8. Data Analysis and Visualization

- Created Pivot Tables to summarize healthcare information.
- Analyzed cancer history among smokers and non-smokers.
- Compared major surgeries, transplants, and average HBA1C values.
- Analyzed healthcare charges based on Weight Status and Diabetes Status.
- Compared average charges across Hospital tiers and states.
- Explored relationships between Age, BMI, HBA1C, and healthcare charges.
- Created suitable charts to present the analysis.

### 9. Dashboard Creation

- Created an interactive healthcare dashboard to consolidate key findings.
- Included relevant charts and visualizations for presenting healthcare insights.
- Added slicers for Weight Status and Diabetes Status.
- Connected slicers to the relevant Pivot Tables to enable interactive filtering and comparison.

## Tools and Functions Used

- Microsoft Excel
- COUNTIF
- AVERAGE
- ROUND
- IF
- TEXTSPLIT
- TEXTAFTER
- TEXTBEFORE
- TRIM
- DATE
- MONTH
- DATEDIF
- VLOOKUP
- Find and Replace
- Pivot Tables
- Pivot Charts
- Slicers
- Currency and Date Formatting

## Conclusion

Successfully performed data cleaning, transformation, and consolidation using Microsoft Excel. Combined multiple healthcare datasets and created calculated columns to categorize health conditions and analyze customer information. Used Pivot Tables, charts, and interactive slicers to explore healthcare data and present meaningful findings through an interactive dashboard.
