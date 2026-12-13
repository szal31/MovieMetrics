# MovieMetrics: Box Office Performance and Profitability

DSC651 Data Visualization group project. MovieMetrics is a Power BI dashboard that shows how movies perform at the box office and how much profit they make, using 3,907 films released between 1929 and 2016.

## What's here

| File | What it is |
|---|---|
| `MovieMetrics.pbix` | The Power BI report. Open it in Power BI Desktop; the cleaned data is already inside, so no refresh is needed. |
| `Chapter 3 Methodology (MovieMetrics) - FULL.docx` | Chapter 3 of the report (methodology, data preparation, EDA, features). |
| `Chapter 4 Dashboard Design and Implementation (MovieMetrics).docx` | Chapter 4 of the report (chart choices, how each chart uses the data, layout, interface, colour, hardware and software). |
| `Chapter 5 Data Analysis and Storytelling (MovieMetrics).docx` | Chapter 5 of the report (findings for the five research questions, conclusion and recommendations). |
| `References (MovieMetrics).docx` | Reference list for the whole report (APA 7). |
| `movies_data.csv` | The raw dataset (3,974 rows, 16 columns). |
| `figures/` | The Chapter 3 figures exported from the report. |
| `MovieMetrics.pbip`, `MovieMetrics.Report/`, `MovieMetrics.SemanticModel/` | The same report as a Power BI project (text files, easier to compare between versions). |
| `build_pbip.py` | Python script that generates the Power BI project files. |

## Report pages

1. **About Us**: what the dashboard is for and how to use it
2. **Main Overview**: KPI cards, box office, median ROI and loss rate by genre, trends by decade
3. **Financial and Award Analysis**: profit and loss share by budget level and award status (100% stacked charts), budget against box office (scatter), films by IMDb rating (donut), median ROI by budget and rating (matrix heatmap) and median earnings by award status (multi-row card)
4. **Talent Analysis**: top 10 directors and lead actors by box office, and top 10 lead actors by median ROI (actors with 5+ films)
5. **Film Details**: a table of every film
6. **EDA (Chapter 3)**: the descriptive charts used in Chapter 3 (not part of the dashboard navigation)

In Power BI Desktop, hold **Ctrl** and click the navigation buttons to move between pages.

Slicers on the same field are synced across pages: for example, choosing **Low** in Budget Category on the Financial page also filters the Talent Analysis and Film Details pages.

Drill-through: on the Financial page, click a bar, slice or matrix cell (for example the **Low** column, or just its orange Loss part), then press **See talent for selection** (or right-click → Drill through). The Talent page opens filtered to that selection; **Back to previous page** returns.

## Opening the Power BI project version

The `.pbip` version loads the CSV from `C:\DSC651\MovieMetrics\movies_data.csv`. To refresh it on another computer, open **Transform data**, select the `movies_data` query and change the file path in the `Source` step to where you saved the CSV. The `.pbix` file does not need this.

## Dataset

Oliva, D. (2024). *Movies (IMDb, Earnings and more)* [Data set]. Kaggle. https://www.kaggle.com/datasets/delfinaoliva/movies

The data was compiled by the uploader from Wikipedia, IMDb and The Movie Database (TMDB). All credit for the data goes to the original author.
