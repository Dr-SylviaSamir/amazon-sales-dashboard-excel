# 🛒 Amazon Sales Dashboard — Excel (Power Query + Power Pivot)

An end-to-end Excel business-intelligence project: raw CSV files are cleaned and combined with **Power Query**, modelled as a **star schema in Power Pivot**, summarised with **PivotTables**, and presented in an interactive **dashboard** with slicers and KPI cards.

---

## 📌 Table of Contents
1. [Project Overview](#-project-overview)
2. [Tools & Skills](#-tools--skills)
3. [Data Sources](#-data-sources)
4. [Stage 1 – Data Cleaning (Power Query)](#-stage-1--data-cleaning-power-query)
5. [Stage 2 – Data Modelling (Power Pivot)](#-stage-2--data-modelling-power-pivot)
6. [Stage 3 – PivotTables](#-stage-3--pivottables)
7. [Stage 4 – Dashboard](#-stage-4--dashboard)
8. [Key Insights](#-key-insights)
9. [Repository Structure](#-repository-structure)
10. [How to Use](#-how-to-use)

---

## 📖 Project Overview

The goal of this project is to turn messy transactional data (orders, customers, products) into a clean, analysis-ready model and an interactive dashboard that answers questions such as:

- How much revenue did we generate, and from which categories and regions?
- Which products sell the most units?
- How do sales and order volumes change month by month?
- How many customers and orders are we serving?

**Workflow:**

```
Raw CSV files  →  Power Query (clean & transform)  →  Power Pivot (star schema + DAX measures)
               →  PivotTables  →  Interactive Excel Dashboard
```

---

## 🧰 Tools & Skills

| Tool | Usage |
|------|-------|
| Excel Power Query | Importing, cleaning and transforming data (M language) |
| Excel Power Pivot | Data model, relationships, Calendar table, DAX measures |
| PivotTables / PivotCharts | Aggregation and visuals |
| Slicers | Interactive filtering (Region, Category, ProductName) |

---

## 🗂️ Data Sources

| File / Folder | Description | Key columns |
|---------------|-------------|-------------|
| `Products.csv` | Product catalogue | ProductID, ProductName, Category, Price |
| `Customers.csv` | Customer master data | CustomerID, CustomerName, Region |
| `orders/` (folder) | One order file **per month** (file name contains the month number, e.g. `..._1.csv`) | OrderID, CustomerID, ProductID, OrderDate, Quantity |

---

## 🧹 Stage 1 — Data Cleaning (Power Query)

The full M code of every query is in [`power_query_applied_steps.txt`]-
Applied steps for products sheet:

let
    Source = Csv.Document(File.Contents("C:\Users\remon_ghaly\Desktop\SS\data data data\power query\Products.csv"),[Delimiter=",", Columns=4, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"ProductID", Int64.Type}, {"ProductName", type text}, {"Category", type text}, {"Price", type text}}),
    #"Filtered Rows" = Table.SelectRows(#"Changed Type", each true),
    #"Capitalized Each Word" = Table.TransformColumns(#"Filtered Rows",{{"ProductName", Text.Proper, type text}}),
    #"Trimmed Text" = Table.TransformColumns(#"Capitalized Each Word",{{"ProductName", Text.Trim, type text}}),
    #"Filtered Rows1" = Table.SelectRows(#"Trimmed Text", each true),
    #"Capitalized Each Word1" = Table.TransformColumns(#"Filtered Rows1",{{"Category", Text.Proper, type text}}),
    #"Trimmed Text1" = Table.TransformColumns(#"Capitalized Each Word1",{{"Category", Text.Trim, type text}}),
    #"Replaced Value" = Table.ReplaceValue(#"Trimmed Text1","Two Hundred","200",Replacer.ReplaceText,{"Price"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Replaced Value",{{"Price", Currency.Type}})
in
    #"Changed Type1"
    ----------------------------------------------------------------------------------------------------------------
Applied steps for customers sheet:

let
    Source = Csv.Document(File.Contents("C:\Users\remon_ghaly\Desktop\SS\data data data\power query\Customers.csv"),[Delimiter=",", Columns=3, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"CustomerID", Int64.Type}, {"CustomerName", type text}, {"Region", type text}}),
    #"Capitalized Each Word" = Table.TransformColumns(#"Changed Type",{{"CustomerName", Text.Proper, type text}}),
    #"Trimmed Text" = Table.TransformColumns(#"Capitalized Each Word",{{"CustomerName", Text.Trim, type text}}),
    #"Split Column by Delimiter" = Table.SplitColumn(#"Trimmed Text", "CustomerName", Splitter.SplitTextByEachDelimiter({" "}, QuoteStyle.Csv, false), {"CustomerName.1", "CustomerName.2"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Split Column by Delimiter",{{"CustomerName.1", type text}, {"CustomerName.2", type text}}),
    #"Renamed Columns" = Table.RenameColumns(#"Changed Type1",{{"CustomerName.1", "First Name"}, {"CustomerName.2", "Last Name"}}),
    #"Replaced Value" = Table.ReplaceValue(#"Renamed Columns"," ","",Replacer.ReplaceText,{"Region"}),
    #"Capitalized Each Word1" = Table.TransformColumns(#"Replaced Value",{{"Region", Text.Proper, type text}})
in
    #"Capitalized Each Word1"
-----------------------------------------------------------------------------------------------------------------------

Applied steps for orders sheet:

let
    Source = Folder.Files("C:\Users\remon_ghaly\Desktop\SS\data data data\power query\orders"),
    #"Filtered Hidden Files1" = Table.SelectRows(Source, each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File", each #"Transform File"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File", Table.ColumnNames(#"Transform File"(#"Sample File"))),
    #"Changed Type" = Table.TransformColumnTypes(#"Expanded Table Column1",{{"Source.Name", type text}, {"OrderID", Int64.Type}, {"CustomerID", Int64.Type}, {"ProductID", Int64.Type}, {"OrderDate", type text}, {"Quantity", Int64.Type}}),
    #"Filtered Rows" = Table.SelectRows(#"Changed Type", each true),
    #"Filtered Rows1" = Table.SelectRows(#"Filtered Rows", each ([ProductID] <> null and [ProductID] <> "")),
    #"Removed Columns" = Table.RemoveColumns(#"Filtered Rows1",{"OrderID"}),
    #"Added Index" = Table.AddIndexColumn(#"Removed Columns", "Index", 0, 1, Int64.Type),
    #"Removed Columns1" = Table.RemoveColumns(#"Added Index",{"Index"}),
    #"Added Index1" = Table.AddIndexColumn(#"Removed Columns1", "Index", 1, 1, Int64.Type),
    #"Renamed Columns" = Table.RenameColumns(#"Added Index1",{{"Index", "Order ID"}}),
    #"Reordered Columns" = Table.ReorderColumns(#"Renamed Columns",{"Source.Name", "Order ID", "CustomerID", "ProductID", "OrderDate", "Quantity"}),
    #"Replaced Value" = Table.ReplaceValue(#"Reordered Columns","/","-",Replacer.ReplaceText,{"OrderDate"}),
    #"Split Column by Delimiter" = Table.SplitColumn(#"Replaced Value", "OrderDate", Splitter.SplitTextByDelimiter("-", QuoteStyle.Csv), {"OrderDate.1", "OrderDate.2", "OrderDate.3"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Split Column by Delimiter",{{"OrderDate.1", Int64.Type}, {"OrderDate.2", Int64.Type}, {"OrderDate.3", Int64.Type}}),
    #"Filtered Rows2" = Table.SelectRows(#"Changed Type1", each true),
    #"Added Conditional Column" = Table.AddColumn(#"Filtered Rows2", "Year", each if [OrderDate.1] > 31 then [OrderDate.1] else if [OrderDate.3] > 31 then [OrderDate.3] else "not found"),
    #"Filtered Rows3" = Table.SelectRows(#"Added Conditional Column", each true),
    #"Renamed Columns2" = Table.RenameColumns(#"Filtered Rows3",{{"Source.Name", "month"}}),
    #"Extracted Text Between Delimiters" = Table.TransformColumns(#"Renamed Columns2", {{"month", each Text.BetweenDelimiters(_, "_", "."), type text}}),
    #"Reordered Columns1" = Table.ReorderColumns(#"Extracted Text Between Delimiters",{"Order ID", "CustomerID", "ProductID", "OrderDate.1", "OrderDate.2", "OrderDate.3", "Quantity", "Year", "month"}),
    #"Changed Type2" = Table.TransformColumnTypes(#"Reordered Columns1",{{"month", Int64.Type}}),
    #"Added Custom" = Table.AddColumn(#"Changed Type2", "day", each if [OrderDate.1]<=31 and [OrderDate.1]<>[month] then [OrderDate.1]
else if [OrderDate.2]<=31 and [OrderDate.2]<>[month] then [OrderDate.2]
else if [OrderDate.3]<=31 and [OrderDate.3]<>[month] then [OrderDate.3]
else 
[month]),
    #"Removed Columns2" = Table.RemoveColumns(#"Added Custom",{"OrderDate.1", "OrderDate.2", "OrderDate.3"}),
    #"Merged Columns" = Table.CombineColumns(Table.TransformColumnTypes(#"Removed Columns2", {{"month", type text}, {"day", type text}, {"Year", type text}}, "en-US"),{"month", "day", "Year"},Combiner.CombineTextByDelimiter("-", QuoteStyle.None),"date"),
    #"Changed Type3" = Table.TransformColumnTypes(#"Merged Columns",{{"date", type date}}),
    #"Filtered Rows4" = Table.SelectRows(#"Changed Type3", each [Quantity] <> null and [Quantity] <> "")
in
    #"Filtered Rows4"
-----------------------------------------------------------------------------------------------------------------------[power query applied steps.txt](https://github.com/user-attachments/files/36244441/power.query.applied.steps.txt)
.

### 1.1 Products query

| # | Step | Why |
|---|------|-----|
| 1 | Import `Products.csv` (comma delimiter, 4 columns) | Load the raw file |
| 2 | Promote headers | First row contained column names |
| 3 | Set data types (ProductID → Whole Number, text for the rest) | Correct types |
| 4 | **Capitalize Each Word** + **Trim** on `ProductName` | Fix inconsistent casing and stray spaces |
| 5 | **Capitalize Each Word** + **Trim** on `Category` | Standardise categories so they group properly |
| 6 | Replace the text value `"Two Hundred"` with `200` in `Price` | A price was typed as words and blocked numeric conversion |
| 7 | Change `Price` to **Currency** type | Enables revenue calculations |

### 1.2 Customers query

| # | Step | Why |
|---|------|-----|
| 1 | Import `Customers.csv` (3 columns) and promote headers | Load the raw file |
| 2 | Set data types | CustomerID as number, others as text |
| 3 | **Capitalize Each Word** + **Trim** on `CustomerName` | Clean names |
| 4 | **Split Column by Delimiter** (space) → `First Name`, `Last Name` | Separate name parts for easier analysis |
| 5 | Rename columns to `First Name` / `Last Name` | Readable names |
| 6 | Remove spaces inside `Region` values | Fix inconsistent region spelling |
| 7 | **Capitalize Each Word** on `Region` | Consistent region labels (Cairo, Giza, Alexandria, Aswan, Mansoura) |

### 1.3 Orders query (most complex)

Orders arrive as **multiple monthly files**, with **mixed date formats**, so this query does the heaviest work.

| # | Step | Why |
|---|------|-----|
| 1 | **Get Data → From Folder**, filter out hidden files | Combine all monthly files automatically |
| 2 | Invoke custom function (`Transform File`) and expand the table column | Standard *Combine Files* pattern — new monthly files are picked up on refresh |
| 3 | Set data types | Correct numeric/text types |
| 4 | Remove rows where `ProductID` is null/empty | Drop incomplete records |
| 5 | Remove the original `OrderID`; add an **Index column** (starting at 1) renamed `Order ID` | Generate a unique, reliable order key across all files |
| 6 | Replace `/` with `-` in `OrderDate` | Unify the date separator |
| 7 | Split `OrderDate` by `-` into 3 parts | The date arrives in different orders (e.g. Y-M-D, D-M-Y), so each part is analysed separately |
| 8 | **Year** column: take the part whose value is > 31 | Only a year can be larger than 31 |
| 9 | Rename `Source.Name` → `month` and extract the number between `_` and `.` | The month is read from the **file name** |
| 10 | **Day** column (custom logic): first part that is ≤ 31 and not equal to the month; otherwise fall back to the month | Resolves day/month ambiguity |
| 11 | Remove the 3 temporary date-part columns | Clean-up |
| 12 | Merge `month`, `day`, `Year` with `-` into a single `date` column and set type **Date** | Proper date field for the Calendar relationship |
| 13 | Remove rows where `Quantity` is null/empty | Drop invalid orders |

**Final Orders columns:** `Order ID`, `CustomerID`, `ProductID`, `Quantity`, `date`

---

## 🧱 Stage 2 — Data Modelling (Power Pivot)

The cleaned queries were loaded to the **Data Model** and arranged as a **star schema**:

<img width="934" height="536" alt="data models schema " src="https://github.com/user-attachments/assets/58b70a16-c957-4753-b991-bf178856500d" />


| Table | Type | Role |
|-------|------|------|
| `orders` | Fact | Order ID, CustomerID, ProductID, Quantity, date |
| `Customers` | Dimension | CustomerID, First Name, Last Name, Region |
| `Products` | Dimension | ProductID, ProductName, Category, Price |
| `Calendar` | Dimension (date table) | Date, Year, Month Number, Month, MMM-YYYY, Day Of Week Number, Day Of Week, Date Hierarchy (Year → Month → Date) |

**Relationships (all one-to-many, single direction):**

- `Customers[CustomerID]` **1 → \*** `orders[CustomerID]`
- `Products[ProductID]` **1 → \*** `orders[ProductID]`
- `Calendar[Date]` **1 → \*** `orders[date]`

**DAX measures** (stored in the `orders` table):

| Measure | Purpose |
|---------|---------|
| `Total sales` | Revenue = quantity × product price |
| `Total quantity` | Units sold |
| `Total orders` | Number of orders |
| `Total customers` | Number of distinct customers |

> Example definitions (adjust to match your workbook):
> ```DAX
> Total sales     = SUMX(orders, orders[Quantity] * RELATED(Products[Price]))
> Total quantity  = SUM(orders[Quantity])
> Total orders    = DISTINCTCOUNT(orders[Order ID])
> Total customers = DISTINCTCOUNT(orders[CustomerID])
> ```

---

## 📊 Stage 3 — PivotTables

All PivotTables are built from the Data Model and feed the dashboard charts.

<img width="1188" height="388" alt="pivot tables" src="https://github.com/user-attachments/assets/faa3b820-768c-441b-b4e1-7f735a3328ca" />


| PivotTable | Rows / Columns | Values |
|-----------|----------------|--------|
| Sales by Category | Category | Total sales |
| Top products | ProductName (Top 5 filter), Year 2024 | Total quantity |
| Orders by Region | Region | Total orders (% of grand total) |
| Monthly trend | Month | Total sales, Total orders |
| KPI cards | — | Total sales, Total quantity, Total orders, Total customers |

---

## 🖥️ Stage 4 — Dashboard

<img width="1058" height="436" alt="Amazon sales dashboard" src="https://github.com/user-attachments/assets/303d8d13-9f4d-4fa7-8de8-c91eda508298" />


**Dashboard components**

- **KPI cards:** Total Sales, Total Quantity, Total Orders, Total Customers
- **Pie chart:** Total Sales by Category
- **Donut chart:** Total Sales by Region
- **Combo chart:** Total Sales (columns) and Total Orders (line) by Month
- **Bar chart:** Top 5 Products by Quantity
- **Slicers:** Region, Category, ProductName — connected to every PivotTable so the whole dashboard filters together

---

## 💡 Key Insights

| KPI | Value |
|-----|-------|
| Total Sales | **$101,146,137** |
| Total Quantity | **108,120** units |
| Total Orders | **19,594** |
| Total Customers | **300** |

- **Clothing** is the top category ($29.1M), followed by **Toys** ($25.4M); **Furniture** is the lowest ($10.4M).
- Sales are spread almost evenly across the 5 regions (≈18.7%–20.7%), with **Mansoura** slightly ahead and **Alexandria** slightly behind.
- **May** ($8.7M) and **April** ($8.6M) are the strongest months for sales; **December** has the highest number of orders (1,644).
- Top-selling products by quantity: **Tablet (4,637)**, **Table (4,620)**, **Ball (4,524)**, **Camera (4,504)**, **Jacket (4,493)**.

---

## 📁 Repository Structure

```
amazon-sales-dashboard-excel/
│
├── data/
│   ├── Products.csv
│   ├── Customers.csv
│   └── orders/                      # monthly order files
├── power_query/
│   └── power_query_applied_steps.txt
├── images/
│   ├── star_schema.png
│   ├── pivot_tables.png
│   └── dashboard.png
├── Amazon_Sales_Dashboard.xlsx
└── README.md
```

---

## ▶️ How to Use

1. Download / clone the repository.
2. Open `Amazon_Sales_Dashboard.xlsx` in Excel (desktop version with Power Query & Power Pivot).
3. If the source path changed, go to **Data → Get Data → Data Source Settings** and point the queries to your local `data/` folder.
4. Click **Data → Refresh All** to reload the data.
5. Use the slicers on the dashboard to explore sales by Region, Category and Product.

---

## 👤 Author

**Sylvia Samir** — feel free to connect and share feedback!
