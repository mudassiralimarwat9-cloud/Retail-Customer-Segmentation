RETAIL CUSTOMER SEGMENTATION AND SQL AGGREGATION

Contents
- Data/Online Retail.xlsx: original UCI source workbook
- Data/online_retail_clean_final.csv: cleaned dataset (392,692 rows)
- Data/customer_rfm.csv: customer-level RFM metrics
- Database/retail_project.db: SQLite database with retail_transactions table
- Notebooks/01_inspect_data.ipynb: original exploratory notebook
- Notebooks/02_final_reproducible_analysis.ipynb: core reproducible analysis notebook
- Scripts/build_project.py: full build script for results, figures, SQL outputs and final report
- Reports/Retail_Customer_Segmentation_Final_Report.docx: editable completed report
- Reports/Retail_Customer_Segmentation_Final_Report.pdf: PDF copy of the report
- Reports/*.csv: cleaned results, SQL outputs and experiment tables
- Reports/Figures/: figures used in the report

Method summary
- Exact duplicate rows are removed first, followed by missing CustomerID, cancellations, non-positive quantity and non-positive unit price.
- RFM snapshot date: 2011-12-10
- Clean rows: 392,692; customers: 4,338; total sales: GBP 8,887,208.89.
- K-Means uses log1p-transformed and standardized RFM with k=3, random_state=42, n_init=20.
- Time-window ARI is calculated on customers active in both windows.

To rebuild the full report and outputs, run `python Scripts/build_project.py` from the project root (requires pandas, numpy, openpyxl, scikit-learn, matplotlib, seaborn and python-docx).

Before submission
Fill the title-page placeholders (student name, ID, programme/semester, course/instructor and submission date) in the report.
