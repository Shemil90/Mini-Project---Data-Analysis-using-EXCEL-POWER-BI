# Mini-Project---Data-Analysis-using-EXCEL-POWER-BI
Global Food Delivery Market – Data Cleaning Using Excel

📌 Project Overview

This project focuses on inspecting, cleaning, transforming, and validating a Global Food Delivery Market dataset using Microsoft Excel and Power Query.

The objective is to improve data quality, ensure consistency, verify calculated columns, and prepare a structured dataset for further analysis and visualization using Power BI.

📂 Dataset Information

* Dataset Name: Global Food Delivery Enriched Market 2026
* Total Records: 8,000
* Total Columns: 26
* Tools Used: Microsoft Excel, Power Query
* File Format: CSV / XLSX

📁 Project Structure

The repository contains the following files:

File	Description
global_food_delivery_enriched_market_2026.csv	Original raw dataset
global_food_delivery_enriched_market_2026_CLEANED_DATA.xlsx	Cleaned and validated dataset
README.md	Project documentation and cleaning methodology

🔍 Data Inspection & Cleaning Process

The following steps were performed to inspect and improve the dataset quality.

1. Initial Data Inspection

* Reviewed the complete dataset structure.
* Identified all 26 columns and their data types.
* Checked the total number of records.
* Identified order_id as the unique identifier for each order.

2. Duplicate Value Check

* Used Excel Conditional Formatting to highlight duplicate Order IDs.
* Used the COUNTIF() function to identify repeated Order IDs.
* Verified duplicate records across the dataset.
* No duplicate Order IDs were identified.

Formula used:

=COUNTIF($A$2:$A$8001,A2)

3. Missing Value Check

* Used Excel’s Go To Special → Blanks feature to identify empty cells.
* Used the COUNTBLANK() function to count missing values.
* No blank cells were identified during the initial inspection.

Formula used:

=COUNTBLANK(A2:A8001)

4. Text Cleaning Using Power Query

* Applied the Trim transformation to remove unnecessary leading and trailing spaces.
* Applied Clean transformation to remove non-printing characters.
* Standardised text fields where necessary.
* Reviewed categorical columns for consistency.

5. Data Type Validation Using Power Query

* Checked and verified the data types of all columns.
* Ensured numerical columns were stored as numeric values.
* Verified text columns and Boolean fields.
* Checked order_id to ensure it was maintained as an identifier rather than a numerical measure.

6. Calculated Column Validation

Verified the existing calculated columns by independently recalculating their values and comparing them with the original values.

Column	Validation Formula	Purpose
Net Effective Order Price	=E2-F2+J2	Verify final order price
Discount Percentage	=IFERROR(F2/E2*100,0)	Validate discount percentage
Delivery Speed	=IFERROR(G2/(I2/60),0)	Calculate delivery speed in km/hr
Total Fulfillment Time	=H2+I2	Validate total fulfillment time
Delivery Fee Ratio	=IFERROR(J2/E2,0)	Verify delivery fee proportion

Used Excel IF and comparison formulas to identify differences between the existing and recalculated values.

7. Outlier and Unusual Value Inspection

* Reviewed minimum and maximum values in numerical columns.
* Checked order value, discount, delivery distance, preparation time, delivery time, and delivery fee.
* Investigated unusual values rather than automatically deleting them.
* Preserved valid business-related values.

8. Business Logic Validation

* Reviewed delivery metrics based on different order channels.
* Identified that Dine-In POS and Takeaway / Pickup orders have zero delivery-related values.
* Preserved these zeros because they represent valid business conditions rather than missing data.

9. Final Data Validation

* Rechecked duplicate Order IDs.
* Verified missing values.
* Compared original and recalculated values for calculated columns.
* Reviewed data types and numerical values.
* Prepared the cleaned dataset for further analysis.

🛠️ Tools & Excel Functions Used

Tool / Function	Application
Excel Conditional Formatting	Duplicate identification
COUNTIF()	Duplicate Order ID checking
COUNTBLANK()	Missing value identification
IF()	Conditional validation
IFERROR()	Error handling
EXACT()	Text comparison
TRIM()	Removing extra spaces
CLEAN()	Removing non-printing characters
Power Query	Data cleaning and transformation
Excel Filters	Data inspection


Author: Shemil Azeez
