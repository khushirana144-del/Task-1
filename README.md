RETAIL SALES DATA CLEANING REPORT
Dataset: Superstore Sales Dataset
Software Used: Microsoft Excel

Step 1: Remove Duplicates
Process: Selected the complete dataset and used Data → Remove Duplicates to identify and remove duplicate records.

Step 2: Fix Blank and Incorrect Values
Process: Checked blank cells and incorrect values. Verified missing information and corrected data wherever possible.
Purpose: Counts blank cells in the selected range.

Step 3: Split Customer Names
Process: Used Data → Text to Columns → Delimited → Space to separate customer names into First Name, Last Name and Additional Name.

Step 4: Format Date Columns
Process: Selected Order Date and applied the DD-MM-YYYY date format using Format Cells.

Step 5: Apply IF Formula
Process: Added a Sales Status column to classify sales as High Sales or Low Sales.
Formula:
"=IF(R2>=500,"High Sales","Low Sales")"

Explanation:
- R2>=500 checks whether sales are at least 500.
- High Sales is displayed when the condition is TRUE.
- Low Sales is displayed when the condition is FALSE.

Step 6: Apply VLOOKUP Formula
Process: Used VLOOKUP to retrieve the Manager Name based on the Region from a separate lookup table.

Formula:
 =VLOOKUP(M2,Sheet1 $A$2:$B$5,2,FALSE)

Explanation:
- M2: Region to search.
- $A$2:$B$5: Lookup table.
- 2: Returns the second column.
- FALSE: Finds an exact match.

Step 7: Apply SUMIFS Formula

Process: Calculated total sales for each region.
Formula:
"=SUMIFS($R:$R,$M:$M,M2)"

Explanation:
- R:R: Sales column.
- M:M: Region column.
- M2: Region criteria.

Step 8: Apply COUNTIFS Formula
Process: Counted transactions in each region where sales were greater than or equal to 500.

Formula:
"=COUNTIFS($M:$M,M2,$R:$R,">=500")"

Explanation:
- M:M: Region column.
- M2: Region criteria.
- R:R: Sales column.
- «=500: Sales condition.»

Conclusion
The Superstore retail sales dataset was cleaned and organized using Microsoft Excel. Data-cleaning tools and formulas such as IF, VLOOKUP, SUMIFS and COUNTIFS were used to improve data quality and perform sales analysis.
