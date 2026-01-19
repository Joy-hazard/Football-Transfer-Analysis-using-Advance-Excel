# ⚽ European Football Transfer Analysis (Excel)

## 📌 Project Overview

This project analyzes the **aggregate number and financial cost of football player transfers to and from Europe** across multiple seasons.  
The analysis is performed using **Microsoft Excel**, focusing on **incoming, outgoing, and net transfer activity** by country.

The project demonstrates practical **data analysis, aggregation, and Excel modeling skills**.

---

## 🎯 Objectives

- Analyze European football transfer activity by country
- Calculate:
  - Incoming transfers
  - Outgoing transfers
  - Net transfers
  - Incoming transfer value (€)
  - Outgoing transfer value (€)
  - Net transfer value (€)
- Compare transfer trends across seasons (e.g., **2021/2022**, **2022/2023**)
- Prepare data for dashboards and visual analysis

---

## 🗂 Dataset Description

The analysis is based on a structured **Database table** containing detailed football transfer records.

| Column Name | Description |
|------------|------------|
| Season | Transfer season (e.g., 2021/2022) |
| Incoming Country | Destination country of the player |
| Incoming Continent | Continent of the destination country |
| Outgoing Country | Origin country of the player |
| Outgoing Continent | Continent of the origin country |
| Number of Transfers | Total number of transfers |
| Total Club-to-Club Compensation (€) | Financial cost of the transfer |

---

## 🧱 Table Structure

A summary table titled **European Transfers by Country** was created to aggregate transfer data.

Each row represents a country and includes:

- Incoming transfers (count)
- Outgoing transfers (count)
- Net transfers
- Incoming transfer value (€)
- Outgoing transfer value (€)
- Net transfer value (€)

This structure allows clear comparison of transfer activity and financial impact.

---

## 🧮 Methodology

### 1️⃣ Conditional Aggregation Using `SUMIFS`

The `SUMIFS` function is used to calculate transfer counts and values based on multiple criteria:
- Season
- Country
- Continent (Europe)

**Example – Incoming Transfers (Number):**

```excel
=SUMIFS(
 Database!$F:$F,
 Database!$A:$A, "2021/2022",
 Database!$B:$B, Country,
 Database!$C:$C, "Europe"
)
2️⃣ Transfer Value Calculation
Transfer values are aggregated using the Total Club-to-Club Compensation (€) column with the same filtering logic.

Example – Incoming Transfer Value:

=SUMIFS(
 Database!$G:$G,
 Database!$A:$A, "2021/2022",
 Database!$B:$B, Country,
 Database!$C:$C, "Europe"
)
3️⃣ Row-Level Multiplication (Advanced)
When transfer value must be calculated by multiplying Number of Transfers × Compensation, the SUMPRODUCT function is used to preserve row-level accuracy.

=SUMPRODUCT(
 (Database!$A$2:$A$1000="2021/2022") *
 (Database!$B$2:$B$1000=Country) *
 (Database!$C$2:$C$1000="Europe") *
 Database!$F$2:$F$1000 *
 Database!$G$2:$G$1000
)
📊 Key Insights Enabled
Identification of net importer and exporter countries

Comparison of transfer volume vs. transfer spending

Seasonal trends in European football transfers

Dataset prepared for dashboards and visualization

🛠 Tools Used
Microsoft Excel

SUMIFS

SUMPRODUCT

Structured tables

Conditional aggregation

🚀 Future Improvements
Interactive dashboards and charts

Transfer flow analysis between continents

Normalization of values (e.g., € millions)

Expansion to additional seasons

👤 Author
Joy Pal
Data Analyst | Excel & Data Analysis

⭐ Acknowledgement
This project was created as a self-initiated data analysis exercise to strengthen real-world Excel skills and analytical thinking.