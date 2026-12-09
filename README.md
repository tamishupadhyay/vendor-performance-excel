# Vendor Performance Analysis: Supply Chain Dashboard in Excel

An end-to-end Excel project that evaluates **18 vendors** supplying parts to *Aethel Motorworks* (a fictional automotive manufacturer) across **900 purchase orders**. The project measures **delivery reliability, order fulfillment, part quality and transit damage**, then turns each metric into a **business action** for the procurement team using a rules-based flagging system.

![Vendor Performance Dashboard](images/dashboard.png)

---

## Business Problem

The procurement team needs to answer four questions:

1. **Which vendors deliver late, and how late?** Who needs escalation?
2. **How complete are deliveries?** Are vendors shipping the full quantity ordered?
3. **Where do defects come from?** Which vendors, which defect types, and what do they cost in rework?
4. **What causes damage in transit?** Is it the packaging, or the shipment mode?

---

## Dataset

The data is **synthetic**, created to reflect a realistic automotive supply chain.

| Table | Rows | Description |
|---|---|---|
| `vendors_master` | 18 | Vendor name, location, tier (Tier 1 / Tier 2), standard lead time |
| `part_master` | 30 | Part name, category, vehicle line, unit cost, vulnerability priority |
| `orders_master` | 900 | Order and delivery dates, quantities, defects, rework cost, packaging, damage, shipment mode |
| `deliveries_master` | 900 | Order status (Delivered / Cancelled / In Transit) |

- **Period:** orders placed from January 2025 to June 2026
- **Vendor countries:** India, Japan, China, Germany, Mexico and Thailand
- **Vehicle lines:** Compact Sedan, Luxury Sedan, SUV

### Data Model

```
vendors_master (Vendor ID) ──┐
                             ├──< orders_master >── deliveries_master (Order ID)
part_master (Part ID) ───────┘
```

All source data is stored as **Excel Tables** and loaded into the **Data Model** with relationships on `Vendor ID` and `Order ID`.

![Data Model relationships](images/data_model.png)

---

## Workbook Structure

| Sheet | Purpose |
|---|---|
| **Index** | Project overview and navigation links |
| **Vendor Master / Parts Master / Delivery Master / Orders Master** | Clean source tables (data layer) |
| **Calculations** | Formula-driven KPIs, vendor flag levels, defect matrix, vendor and part benchmarks |
| **Pivot Table Analysis** | Pivot tables and charts exploring delay, defects, rework, fulfillment and damage |
| **Rules Sheet** | Business rules that translate each metric into a corrective action |
| **Dashboard** | One-page summary for stakeholders |

---

## Vendor Flagging Rules

Each vendor is flagged by **average days late**. Early deliveries count as 0, so they don't offset late ones.

| Average Days Late | Flag Level | Action |
|---|---|---|
| Up to 1 day | 4 | No action; preferred vendor |
| 1 to 2.5 days | 3 | Minor strike on performance index |
| 2.5 to 3.5 days | 2 | Major strike with penalty, plus annual root-cause report |
| Above 3.5 days | **1** | Executive escalation, case-by-case audit, possible re-bidding |

Defect codes (A, B1, B2, B3, C) are mapped to their root cause and corrective action in the same way. The Rules Sheet also lists recommendations for damage by shipment mode and packaging type.

---

## Key Metrics

| KPI | Value |
|---|---|
| Orders delivered | 96.1% (2.0% cancelled, 1.9% in transit) |
| On-time delivery (of delivered orders) | **56.8%** |
| Late by 1 day / 2 days / over 2 days | 5.7% / 5.3% / 32.3% |
| Average days late (all vendors) | 2.82 days |
| Order fulfillment rate | 98.6% |
| Defect rate | 7.9% |
| Damage-in-transit rate | 7.4% |
| Total rework cost | ₹3,07,833 |
| Total packaging cost | ₹76,948 |

---

## Key Insights

1. **Late delivery is the biggest problem, not short delivery.** Only **56.8%** of delivered orders arrived on time, and **32.3%** were late by more than 2 days. In contrast, the order fulfillment rate is **98.6%**, so vendors usually send the full quantity, just late.
2. **5 vendors are at Flag Level 1** (V001, V006, V008, V011 and V015), averaging **3.70 to 3.98 days late**. Under the Rules Sheet they need executive escalation and an audit. A further **7 vendors are at Level 2** and **6 at Level 3**.
3. **No vendor qualifies as a preferred vendor.** Level 4 (up to 1 day late on average) has **0 vendors**. The best performer, V018, averages 1.20 days late.
4. **The same vendors appear across delay, defects and rework.**
   - **V011** has the highest rework cost (**₹34,533**). It is followed by **V001**, **V003** and **V008**, each above ₹31,000.
   - **V001** has the most defects (**8**), followed by **V003** and **V011** (**7** each).
   - V001, V008 and V011 are also Flag Level 1 vendors, so they underperform on both delivery and quality.
5. **Standard packaging accounts for 50 of the 64 orders damaged in transit**, against 11 for Reinforced and 3 for Custom. This supports the Rules Sheet's escalation path for repeated damage: Standard → Reinforced → Custom packaging.
6. **Silverline Plastics has the largest fulfillment gap** (**876 units** short) out of **7,910 units** short across all vendors.

---

## Workbook Preview

**Vendor flag levels:** average days late per vendor, the flag level from `IFS`, and the count of vendors at each level

![Vendor flag levels](images/calculations.png)

**Defect heat map:** defect counts by vendor and defect code, from a single `COUNTIFS` formula with mixed references

![Defect heat map](images/defect_heatmap.png)

**Pivot Table Analysis:** average days late per vendor, sorted, with colour-coded flag levels

![Pivot Table Analysis](images/pivot_analysis.png)

**Rules Sheet:** business rules that turn each metric into a corrective action

![Rules Sheet](images/rules_sheet.png)

---

## Excel Skills Demonstrated

- **Data modelling:** Excel Tables, structured references, Data Model relationships
- **Lookup and logic:** `XLOOKUP`, `IFS`, `FILTER`, `UNIQUE`, `IF`
- **Conditional aggregation:** `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`, `MINIFS`, `MAXIFS`
- **Mixed references** (`$I5`, `J$4`), so a single formula fills a whole matrix
- **Pivot tables:** value filters, report filters, sorting, Data Model pivots
- **Visualisation:** pivot charts, stacked bar chart, map chart, conditional-formatting heat map
- **Dashboard design:** KPI cards linked to live calculations

---

## Data Quality Issues Found and Fixed

Reviewing the workbook revealed several issues that silently distorted results. Fixing them changed the headline numbers.

| Issue | Impact | Fix |
|---|---|---|
| On-time orders stored the delay as the text `"0"` instead of the number 0 | `AVERAGEIFS`, `COUNTIFS` and pivots skipped every on-time order. On-time delivery showed **37% instead of 57%** | Rebuilt the delay formula to return numbers, with blanks for undelivered orders |
| Early deliveries offset late ones in the averages | Vendor delay was understated | Added a **Days Late** column (early = 0) |
| Lookup referenced a column outside its range | 900 `#REF!` errors in Part Vulnerability | Replaced with `XLOOKUP` on table columns |
| Undelivered orders contained received quantities, defects and damage | Inflated quality metrics and fulfillment gap | Cleaned the 35 cancelled and in-transit orders; rates now use delivered orders only |
| Hard-coded criteria and row positions in formulas | Results would break if the data was sorted or extended | Replaced with structured references and single fill-across formulas |
| Leading spaces in country names | Lookups and counts failed silently | Trimmed |

---

## How to Use

1. Download `Vendor_Performance_Analysis.xlsx`.
2. Open it in **Microsoft Excel 365 or Excel 2021+**. The workbook uses `XLOOKUP`, `FILTER` and dynamic arrays, the Data Model and a map chart.
3. Start from the **Index** sheet, or go straight to the **Dashboard**.
4. If you change any source data, click **Data → Refresh All**.

---

## Repository Structure

```
vendor-performance-excel/
├── Vendor_Performance_Analysis.xlsx
├── README.md
└── images/
    ├── dashboard.png
    ├── data_model.png
    ├── calculations.png
    ├── defect_heatmap.png
    ├── pivot_analysis.png
    └── rules_sheet.png
```

---

## Author

**Tamish Upadhyay**

- LinkedIn: [linkedin.com/in/tamish-upadhyay-901095141](https://www.linkedin.com/in/tamish-upadhyay-901095141/)
- Email: [tamishupadhyay@gmail.com](mailto:tamishupadhyay@gmail.com)
- Also see: [Olist E-Commerce Analysis: SQL + Power BI](https://github.com/tamishupadhyay/olist-sql-powerbi)
