# 🎯 Video Game Sales Data Cleaning Project (Excel)

This project focuses on cleaning, analyzing, and visualizing a video game sales dataset using Microsoft Excel. It includes pivot tables, charts, and a slicer-powered dashboard.

## 📄 Dataset File

- 📥 [Download Excel file with cleaned data + dashboard](game_sales_data_cleaning.xlsx)

## Raw_Data

This sheet contains the original dataset before any cleaning was performed.  
The data includes video game information such as name, platform, year of release, genre, publisher, and global/regional sales.

[Original Dataset Source:](https://www.kaggle.com/datasets/gregorut/videogamesales)

---

## Cleaned_Data

### 1. Duplicate Check

To begin cleaning the dataset, I started by checking for duplicate game entries. I focused on key columns that define a games identity — **Name**, **Platform**, **Year**, **Genre**, and **Publisher**.

I added a new column called `Duplicate` and used this formula to check if a row appeared more than once based on those five columns:

```
=COUNTIFS(B:B,B2,C:C,C2,D:D,D2,E:E,E2,F:F,F2)>1
```

If the formula returned `TRUE`, it meant that row had a duplicate elsewhere in the dataset. I then applied a filter to only show the rows marked as `TRUE`, making it easier to spot and review them.

⚠️ **NOTE:** Instead of jumping straight into Excel’s built-in “Remove Duplicates” tool, I chose to use a custom formula to flag potential duplicates manually. The dataset had some inconsistent or missing values (like “N/A” or “Unknown”) in key columns, which could cause Excel to miss actual duplicates or group different entries together by mistake. Using a formula gave me full control — I could review each flagged row, understand the context, and clean the data with intention. This way, I kept the dataset biased toward accuracy and meaningful insights, not just technical correctness.

As a gamer, I recognized that titles like *Madden NFL 13* on *PS3* were repeated with the same details. These were not just similar — they were clearly duplicate entries. So, I safely removed them to keep the dataset clean and accurate.

📸 **Screenshot**  
![Duplicate Detection](screenshots/01-duplicates-detected.png)

### Extra Duplicate Check (Name + Platform)

To catch hidden duplicates, I used a `COUNTIFS` formula on **Name** and **Platform**. This helped surface entries like *Sonic the Hedgehog* on PS3, which looked similar but had different years or publishers due to missing/incorrect values.

📸 **Screenshot**  
![Name + Platform Duplicates](screenshots/02-name-platform-duplicates.png)

### Column: `Name`

The `Name` column (game title) was cleaned and standardized with the following steps:

- Removed placeholder brackets from specific game titles:
  - `[Prototype]` → `Prototype`
  - `[Prototype 2]` → `Prototype 2`
- Applied the `TRIM()` function to remove any leading or trailing spaces from game titles  

📸 **Screenshot**  
![Trim Function Applied](screenshots/03-trim-name-column.png)

- Verified there are no placeholder values like `"N/A"` or `"Unknown"` using filter search across 16,000+ rows

**Final result:** The `Name` column now contains clean, trimmed, and properly formatted game titles with no obvious placeholder values.

### Column: `Platform`

The `Platform` column was cleaned and standardized with the following steps:

- Verified there are no placeholder values like `"N/A"` or `"Unknown"` using filter search across all rows
- Standardized Xbox platform codes for clarity in visualizations:
  - `X360` → `Xbox 360`
  - `XOne` → `Xbox One`
  - `XB` → `Xbox`
- Clarified PlayStation abbreviation:
  - `PSV` → `PS Vita`
- Left other codes like `PS2`, `PS3`, `DS`, and `Wii` unchanged since they are widely recognized in the gaming community

📸 **Screenshot**  
![Platform Standardization](screenshots/04-platform-standardization.png)

**Final result:** The `Platform` column now contains consistent and descriptive platform names, improving clarity for sorting, filtering, and chart creation.

### Column: `Year`

- Replaced placeholder values like `"N/A"` and `"Unknown"` with a standardized `None` value for consistency.  
  *(Note: This same placeholder strategy will be applied across other columns as well.)*
- Verified that all valid entries are 4-digit years using the `LEN()` function.
- Converted the column to **numeric format** to enable sorting, grouping, and feature engineering operations (e.g., decade-based analysis).
- The column will be used to **identify the release year of top-selling games** and to support additional analysis like decade grouping.

⚠️ **NOTE:** In a professional environment, missing release years could be resolved using APIs like IGDB or Steam. While manually filling in hundreds of entries was possible, it was intentionally avoided to maintain data accuracy and avoid assumptions, keeping the focus on structured and efficient cleaning.

### Column: Genre

The `Genre` column contains the category or type of game. To ensure it was clean and ready for analysis, I performed the following checks:

- Verified there were no placeholder values like `N/A`, `Unknown`, or blanks.
- Removed any accidental leading/trailing whitespace using Excel's `TRIM()` function or manual cleaning.
- Checked for consistent formatting — all genre names were already uniform with no casing or spelling issues.
- Reviewed for duplicate or misleading categories (e.g., "Role-Playing" vs "RPG") — no such conflicts were found.

No major cleaning was needed, and the column is ready for use in analysis.

### Column: Publisher

- Replaced inconsistent publisher names to ensure consistency:
  - `EA`, `EA Games` → `Electronic Arts`
  - `Big Ben Interactive` → `Bigben Interactive`
  - `Milestone S.r.l` → `Milestone S.r.l.` (added missing period)

📸 **Screenshot**  
![Bigben Name Fix](screenshots/05-bigben_fix.png)

- Standardized missing/unknown entries:
  - Replaced all instances of `N/A`, `Unknown`, and similar variants with a unified placeholder: `None`

The **Publisher** column is now clean and consistent for analysis.

### Sales Columns Cleaning (`NA_Sales`, `EU_Sales`, `JP_Sales`, `Other_Sales`, `Global_Sales`)

All sales-related columns originally appeared in **General** format and contained valid numeric entries, including values like `0`, which we consider as valid data points rather than missing entries.

To ensure proper numerical handling for future analysis (e.g., aggregation, filtering, charting), the following actions were taken:

- **Converted** `NA_Sales`, `EU_Sales`, `JP_Sales`, `Other_Sales`, and `Global_Sales` columns to **Numeric** type (with 2 decimal places).
- This ensures Excel or any analysis tool treats them strictly as numerical values.
- **No missing or placeholder values** (`N/A`, `Unknown`, `None`, etc.) were found in these columns.
- **0 values are retained** as they indicate no sales in that specific region.

⚠️ **Note:** No currency or unit (e.g., millions, billions) was specified in the dataset for sales columns. Based on popular usage of this dataset and relative value magnitudes, it is **assumed to be in millions of units sold**. This assumption should be clarified further if needed during interpretation or visualization.

### Column: `Decade`

- A new column called `Decade` was created to group games by their release decade.
- This was done by using a formula that extracts the decade from the `Year` column by removing the last digit and appending a "0".
- This enables quick visual grouping (e.g., 1990s, 2000s, 2010s), which is especially useful for timeline-based trends in sales or genre popularity.

📸 **Screenshot**  
![Decade Column Formula](screenshots/06_decade_formula.png)

---

## Pivot_Tables


### Pivot Table: Total Sales per Genre

This pivot table was created to **analyze the total global sales for each game genre**.

- **Rows:** `Genre`  
- **Values:** `Sum of Global_Sales`

**Purpose:**  
To identify which game genres have generated the highest global revenue. This insight helps understand user preferences and market trends in the gaming industry. It also supports decision-making related to game development, marketing, and distribution by focusing on top-performing genres.

📸 **Screenshot**  
![Total Sales per Genre table and chart](screenshots/07_Total_Sales_per_Genre.png)

### Pivot Table: Total Sales per Decade

This pivot table was designed to **summarize global sales across different decades**.

- **Rows:** `Decade`  
- **Values:** `Sum of Global_Sales`

**Purpose:**  
To observe how game sales have evolved over time and identify peak decades for the gaming industry. This helps in understanding historical trends and the growth trajectory of video game sales globally.

📸 **Screenshot**  
![Total Sales per Decade table and chart](screenshots/08_Total_Sales_per_Decade.png)

### Pivot Table: Games Released per Genre

This pivot table was created to **analyze the number of games released in each genre**.

- **Rows:** `Genre`  
- **Values:** `Count of Name`

**Purpose:**  
To identify which genres have the highest number of game releases. This provides insight into genre popularity and production trends across the industry.

📸 **Screenshot**  
![Games Released per Genre table and chart](screenshots/09_Games_Released_per_Genre.png)

### Pivot Table: Top 10 Best-Selling Games

This pivot table highlights the **top 10 video games based on global sales**.

- **Rows:** `Name`  
- **Values:** `Sum of Global_Sales`  
- **Filter Applied:** Top 10 by `Global_Sales` (Value Filter)

**Purpose:**  
To showcase the highest-grossing games in the dataset. This helps identify which individual titles have achieved the most commercial success globally.

📸 **Screenshot**  
![Top 10 Best-Selling Games table and chart](screenshots/10_Top_10_Best_Selling_Games.png)

### Pivot Table: Top Publishers by Regional Sales

This pivot table highlights the **top 10 publishers globally** based on total global sales, with a breakdown of their performance across various regions.

- **Rows:** `Publisher`  
- **Values:**  
  - `Sum of NA_Sales`  
  - `Sum of JP_Sales`  
  - `Sum of EU_Sales`  
  - `Sum of Other_Sales`  
  - `Sum of Global_Sales`  
- **Filter:** Top 10 by `Global_Sales` (Value Filter)

**Purpose:**  
To identify the top-performing publishers in terms of global sales and evaluate their contribution across key regional markets. This helps understand market dominance and geographical strengths of leading publishers.

📸 **Screenshot**  
![Top Publishers by Regional Sales table and chart](screenshots/11_Top_Publishers_by_Regional_Sales.png)

---

## Dashboard

To summarize and present the cleaned data visually, I created a dashboard in Excel using the five pivot tables. Each visualization is based on a specific pivot table and enhances insight into the dataset. Here's what I included:

### Included Charts:
1. **Total Sales per Genre**  
   - *Chart Type:* Column Chart  
   - *Insight:* Compares overall global sales across different game genres.

2. **Total Sales per Decade**  
   - *Chart Type:* Bar Chart  
   - *Insight:* Displays how total global sales evolved across decades.

3. **Games Released per Genre**  
   - *Chart Type:* Column Chart  
   - *Insight:* Shows the number of games released for each genre.

4. **Top 10 Best-Selling Games**  
   - *Chart Type:* Bar Chart  
   - *Insight:* Highlights the highest-grossing individual games globally.

5. **Top Publishers by Regional Sales**  
   - *Chart Type:* Doughnut Pie Chart  
   - *Insight:* Visualizes regional sales (North America, Europe, Japan, Others, Global) for the top 10 publishers.

### Interactive Slicer:
- I added a **Platform slicer** (based on the `Platform` column) and used **Report Connections** to link it to all five charts.
- This makes the dashboard interactive — selecting a platform from the slicer updates all visuals simultaneously to reflect platform-specific insights.

📸 **Screenshot**  
![Dashboard Overview](screenshots/12_dashboard.png)
