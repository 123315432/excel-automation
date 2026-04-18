# Excel Batch Processor

Automates merging, cleaning, and reporting across multiple Excel files. Saves hours of manual copy-paste work.

## Features
- **Batch merge**: Combine any number of `.xlsx` files from a folder into one dataset
- **Auto-clean**: Strips whitespace, removes duplicates, forward-fills categories
- **Summary stats**: Total / Average / Count / Max / Min grouped by category
- **Formatted report**: Color-coded headers, alternating row colors, auto-column widths
- **Bar chart**: Auto-generated chart embedded in the Summary sheet

## Setup

```bash
pip install -r requirements.txt
```

## Usage

```bash
# Place all input .xlsx files in the "input" folder, then:
python excel_processor.py input/ output_report.xlsx
```

## Output

A fully formatted `output_report.xlsx` with:
- **Data** sheet: merged + cleaned rows
- **Summary** sheet: category aggregations + embedded bar chart

## Tech Stack
- `pandas` — data merging and aggregation
- `openpyxl` — Excel read/write and formatting
