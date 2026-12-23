# Retail Customer Segmentation and SQL Aggregation

**Course:** Tools and Techniques for Data Science  
**Programme:** MSDS, First Semester  
**Authors:** Mudassar Ali (2604863) and Dure Najaf (2604854)

## Project overview
This project analyses the UCI Online Retail transaction dataset, prepares customer-level Recency, Frequency and Monetary (RFM) features, compares monetary quantile segmentation with K-Means clustering, studies segmentation sensitivity, and validates SQL aggregates against Python results.

## Repository structure
- `Data/` — source dataset and data-access instructions (share only where permitted).
- `Notebooks/` — exploratory and reproducible Jupyter notebooks.
- `Scripts/build_project.py` — reproducible analysis and report-generation script.
- `Reports/` — research paper, result tables, SQL queries and figures.
- `requirements.txt` — Python dependencies.

## Dataset
The project uses the UCI Online Retail dataset (Chen, 2015): https://doi.org/10.24432/C5BW33  
If the source workbook is not included in a redistributed copy, download it from the UCI Machine Learning Repository and place it at `Data/Online Retail.xlsx`. Do not upload restricted or confidential data.

## Environment setup
Python 3.10 or newer is recommended.

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS/Linux
source .venv/bin/activate
pip install -r requirements.txt
```

## Reproduce the analysis
Run these commands from the `Retail_Project` directory:

```bash
jupyter notebook
python Scripts/build_project.py
```

The build script reads `Data/Online Retail.xlsx` and regenerates cleaned data, customer RFM features, segmentation outputs, SQL validation outputs, figures and report files. Run the script from top to bottom; the random seed for K-Means and silhouette sampling is 42. Bootstrap samples use seeds 42–61.

## Main findings
- 541,909 raw transaction lines; 392,692 retained after the documented cleaning sequence.
- 4,338 customers and 18,532 distinct invoices in the cleaned purchase-only data.
- Quantile versus K-Means partition agreement: ARI = 0.3132.
- Pairwise observation-window ARI: 0.244–0.473.
- Mean bootstrap ARI: 0.7249 across 20 resamples.
- Policy A versus Policy B ARI: approximately 0.923.
- The United Kingdom accounts for approximately 82% of cleaned sales.

## Notes
This is an unsupervised segmentation study. A conventional supervised train/validation/test split is not applicable to the primary clustering analysis; the project instead evaluates cluster agreement and sensitivity using independent observation windows, alternative transaction policies and bootstrap resampling. Cluster labels are descriptive, not predictive targets.

## Authors
- Mudassar Ali — 2604863
- Dure Najaf — 2604854
