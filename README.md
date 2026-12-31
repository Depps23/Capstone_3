# Capstone_3 — EmporiUm East Region Sales Analysis (Power BI)

This analysis aims to provide a comprehensive evaluation of EmporiUm territory by investigating sales trends, revenue performance, customer activity, and product performance.

**Author:** Deondre Epps (Year Up United — Data Analyst Training Academy, Section 11)  
**Region:** East Region (New York & Connecticut)  
**Regional Director:** Ana Jilani  
**State Managers:** See Ellefson (New York), Ellen Lemon (Connecticut)  
**Report File:** `Epps_capstone3.pbix` / `Epps_capstone3.pbip`  

---

## Project Overview
This Power BI analysis examines 4 years of EmporiUm bookstore sales data (**2022–2025**) across **New York** and **Connecticut** (covering 20 physical retail stores plus online orders shipped to NY and CT). The dashboard equips regional leadership and store managers with interactive insights into revenue trends, inventory category performance, state-level market share, and top-selling general books (excluding textbooks).

## Data Cleaning & Transformation (Power Query M)
All data preparation was performed reproducibly in Power Query:
- **Store Locations (`Dim_StoreLocations`):** Trimmed trailing whitespace (e.g., `"New Haven "`), standardized state abbreviations (`NY` → `New York`, `CT` → `Connecticut`, `ME` → `Maine`, `MA` → `Massachusetts`) *before* filtering to NY and CT so NYC stores (IDs 849–851) and CT stores (IDs 865–872) were preserved.
- **Unified Sales Fact Table (`Fact_Sales`):**
  - Removed the broken Excel lookup `Category` column in `Store Sales` (which produced `#N/A` errors for `-A` Art Supplies and inconsistent naming like `"General"` vs `"Books (General)"`) and sourced clean categories from `Dim_Products`.
  - Converted split text columns (`Year`, `Month`, `Day`) in `Online Sales` into a proper `Transaction Date` column and combined In-Store and Online orders into one fact table with a `Sales Channel` attribute.
  - Noted a key data completeness finding: `Store Sales` covers through **Dec 31, 2025**, while `Online Sales` ends **Nov 30, 2025**.
- **Products & Book Authors (`Dim_Products`):** Trimmed trailing spaces in categories (e.g., `"Apparel and Merchandise  "`), parsed `book list.txt` with UTF-8 encoding (removing numbering/asterisks and splitting Title and Author), and joined via a normalized key to resolve punctuation differences (such as `Fck*` vs `F*ck` and curly vs straight apostrophes).
- **Date Table (`Dim_Date`):** Built a continuous Power Query M calendar spanning **Jan 1, 2022 – Dec 31, 2025** and marked it as the official Date Table.
- **Management Team (`Dim_State`):** Extracted the three side-by-side tables in `Management Team` into a clean State/Manager/Region/Director lookup.

## Data Model (Star Schema)
- `Dim_Date[Date]` (1) → `Fact_Sales[Transaction Date]` (*)
- `Dim_Products[Prod Num]` (1) → `Fact_Sales[Prod Num]` (*)
- `Dim_State[State]` (1) → `Fact_Sales[State]` (*)
- `Dim_StoreLocations[Store ID]` (1) → `Fact_Sales[Store ID]` (*)

## Dashboard Pages & Key Visuals
1. **Page 1 — Executive Sales Overview:** KPI cards, Sales Trend over Time (Line Chart), Sales by Category (Bar/Column Chart), Relative Sales by State: NY vs. CT (Donut Chart), and Year / State / Sales Channel slicers.
2. **Page 2 — Top-Selling Books & Store Deep Dive:** Top-Selling General Books (Titles & Authors, **excluding Textbooks**), Store Location leaderboard (NY & CT), and Online vs. In-Store channel comparison.

## Video Walkthrough
*(Add your 10-minute demo video link here before final submission)*
