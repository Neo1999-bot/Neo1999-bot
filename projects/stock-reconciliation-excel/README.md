# Stock Reconciliation & Variance Analysis (Excel Portfolio Project)

**Portfolio case study | Inventory Administration | Excel XLOOKUP + PivotTables**

This project demonstrates a practical inventory reconciliation workflow using fictional sample data. It is designed to show how raw system stock and physical counts can be compared, variances investigated, and findings summarised for an operations or warehouse manager.

## Business scenario
A warehouse team has exported a stock-on-hand report from its inventory system and completed a physical count. The administrator must reconcile the two files, flag differences, calculate stock value exposure, and summarise discrepancies by category and location.

## Files
- `Stock_Reconciliation_Portfolio.xlsx` — completed 10-sheet Excel workbook with reconciliation formulas, validation, and summaries.
- `data/system_stock.csv` — raw inventory-system quantities, unit costs and product/category details.
- `data/physical_count.csv` — raw physical count results by SKU and warehouse bin.
- `docs/excel_build_guide.md` — workbook layout, XLOOKUP formulas, variance checks and PivotTable setup.
- `data/reconciliation_example.csv` — example reconciled results to validate the workbook output.

## Build the workbook in Excel
1. Import both CSV files into separate Excel sheets named **SystemStock** and **PhysicalCount**.
2. Convert each dataset to an Excel Table (Ctrl+T). Name them `tblSystemStock` and `tblPhysicalCount`.
3. Create a **Reconciliation** sheet with one row per SKU from SystemStock.
4. Use XLOOKUP to bring physical count, bin and count notes into the reconciliation table.
5. Calculate quantity variance, value variance and status.
6. Insert PivotTables to summarise variance by category, bin/location and status.
7. Add conditional formatting to highlight negative/positive variances and unresolved exceptions.

## Key calculations
- Quantity variance = Physical Count − System Quantity
- Value variance = Quantity Variance × Unit Cost
- Status = MATCH when variance is zero; INVESTIGATE otherwise

## Important
All company names, SKUs, counts and financial values are synthetic and created for this portfolio exercise. This project is a self-directed demonstration—not evidence of previous paid inventory-control employment. The candidate should describe it as a **self-directed Excel stock reconciliation project** after completing and validating the workbook in Excel.

## Skills demonstrated
Excel data import and table structuring • XLOOKUP • variance formulas • PivotTable analysis • exception reporting • root-cause investigation approach • inventory data integrity
