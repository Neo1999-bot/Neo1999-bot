# Excel Build Guide — XLOOKUP, Variance Checks & PivotTables

## Reconciliation table columns
SKU | Product | Category | WarehouseBin | SystemQty | PhysicalQty | QuantityVariance | UnitCost | ValueVariance | CountNotes | Status

Populate product, category, bin, system quantity and unit cost from the SystemStock table. Bring physical count and notes from PhysicalCount.

## XLOOKUP formulas
Assuming the reconciliation sheet SKU is in A2 and the imported Excel Tables have the names specified in README:

Physical quantity:
`=XLOOKUP([@SKU],tblPhysicalCount[SKU],tblPhysicalCount[PhysicalQty],"NO COUNT")`

Count notes:
`=XLOOKUP([@SKU],tblPhysicalCount[SKU],tblPhysicalCount[CountNotes],"NO COUNT RECORD")`

Product name from system data (if building reconciliation from a separate SKU list):
`=XLOOKUP([@SKU],tblSystemStock[SKU],tblSystemStock[Product],"SKU NOT FOUND")`

System quantity:
`=XLOOKUP([@SKU],tblSystemStock[SKU],tblSystemStock[SystemQty],0)`

Unit cost:
`=XLOOKUP([@SKU],tblSystemStock[SKU],tblSystemStock[UnitCost],0)`

## Calculated columns
QuantityVariance:
`=[@PhysicalQty]-[@SystemQty]`

ValueVariance:
`=[@QuantityVariance]*[@UnitCost]`

Status:
`=IF([@PhysicalQty]="NO COUNT","MISSING COUNT",IF([@QuantityVariance]=0,"MATCH","INVESTIGATE"))`

If your Excel uses semicolons instead of commas in formulas, replace the separators accordingly.

## PivotTable 1 — Variance by category
- Rows: Category
- Values: Sum of QuantityVariance, Sum of ValueVariance, Count of SKU
- Filter: Status
- Purpose: identify categories with the largest stock differences/value exposure

## PivotTable 2 — Exceptions by bin
- Rows: WarehouseBin
- Values: Sum of QuantityVariance, Sum of ValueVariance
- Filters: Status = INVESTIGATE
- Purpose: focus recounts and record checks on affected locations

## PivotTable 3 — Match vs investigate
- Rows: Status
- Values: Count of SKU, Sum of ValueVariance
- Purpose: communicate exception count and variance exposure

## Suggested conditional formatting
- QuantityVariance < 0: red fill (shortage)
- QuantityVariance > 0: amber fill (surplus)
- Status = MATCH: green fill
- Status = INVESTIGATE or MISSING COUNT: red fill

## Investigation checklist
For each exception, review:
1. Goods-received notes and unposted receipts
2. Dispatch/picking documents and returns
3. Stock transfer transactions between bins/locations
4. Damaged, quarantined or write-off stock records
5. SKU/barcode or bin misplacement
6. Timing mismatch between system export and physical count

Do not adjust inventory until supporting documents and the authorised adjustment process have been checked.
