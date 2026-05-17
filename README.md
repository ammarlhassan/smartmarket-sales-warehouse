# SmartMarket Big Data Analytics Final Project

This package implements the CSE322 SmartMarket warehouse project with a PySpark/Spark SQL notebook, generated source data, warehouse outputs, diagrams, report, screenshots, and presentation.

## What Is Included

- `notebooks/smartmarket_warehouse.ipynb`: runnable PySpark implementation.
- `data/raw/*.csv`: realistic operational source data.
- `data/warehouse/*`: generated warehouse tables as CSV and parquet.
- `outputs/query_results/*.csv`: 12 analytical query result files.
- `outputs/charts/*.png`: dashboard visuals for the report and slides.
- `diagrams/warehouse_schema.png` and `.drawio`: star schema diagram.
- `diagrams/big_data_architecture.png` and `.drawio`: architecture diagram.
- `screenshots/*.png`: labeled implementation/result screenshots.
- `report/SmartMarket_Final_Report.docx`: editable final report draft.
- `presentation/SmartMarket_Final_Presentation.pptx`: 10-slide final presentation.

## Data Volume

| Dataset | Records |
|---|---:|
| Customers | 150 |
| Products | 150 |
| Branches | 12 |
| Suppliers | 25 |
| Orders / Payments | 1250 |
| Sales line transactions | 3555 |
| Inventory snapshots | 1800 |

## Local Run Steps

```bash
cd "/Users/ammar/Desktop/big data project"
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

# Spark 4.1.x should use Java 17 or Java 21.
# Example on macOS with Homebrew:
# brew install openjdk@21
# export JAVA_HOME="$(/usr/libexec/java_home -v 21)"

jupyter lab
```

Open `notebooks/smartmarket_warehouse.ipynb` and run all cells.

## Before Submission

Replace all `[Name]` and `[ID]` placeholders in the report and presentation with the two team members' real details. Capture actual notebook screenshots after running on your laptop if the instructor requires screenshots from the live environment.
