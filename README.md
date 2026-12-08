# Excel with Copilot Sales Analysis

A nine-question sales cleanup and reporting exercise. The workbook includes a 350-row input sheet and worked output tabs. The companion script recalculates the main outputs from that input sheet with a documented cleanup rule.

## Assignment files

- [Excel with copilot (Answer Sheet).xlsx](Excel%20with%20copilot%20%28Answer%20Sheet%29.xlsx)
- [Excel with copilot (Answer Sheet).docx](Excel%20with%20copilot%20%28Answer%20Sheet%29.docx)

## Work through the examples

1. Inspect DATA SET TABLE for blanks. Copy the sheet before applying changes.
2. Fill blank Region and Category with each column’s most frequent value. The check resolves ties alphabetically. Fill missing Units Sold and Unit Price with their respective unrounded arithmetic means.
3. Add Total Revenue as Units Sold × Unit Price and Profit as Units Sold × (Unit Price − Unit Cost). Use SUM for revenue and profit and divide total profit by total revenue for weighted margin.
4. Find ORD0123 by exact ID. For a pivot summary, put Category in Rows, Region in Columns and sum Total Revenue.
5. Optional Copilot prompt. “Count blanks by field before making changes. Show the values used for each replacement and the formulas for revenue, profit and weighted margin.” Compare the results to the Python check. Copilot access depends on your Excel account.

## Verify the results

The source has 10 blanks in each of the four selected fields. ORD0123 has revenue of 15,849.30. With the cleanup rule above, the source reconciles to 22,459,473.44 in revenue, 5,069,216.17 in profit, and a 22.57% weighted margin. These figures can be used to verify a fresh calculation. Q9 in the original workbook contains a different saved summary.

Use the Python check to inspect the workbook from the command line.

~~~sh
python -m pip install -r requirements.txt
python check_workbook.py
~~~
