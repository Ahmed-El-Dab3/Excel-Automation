# Sales Automation

A Python automation tool that processes multiple CSV sales files and generates a consolidated Excel report.

## Features

- Automatically reads CSV files from `input/`
- Removes duplicate records
- Calculates sales totals
- Generates sales statistics
- Creates a formatted Excel report
- Creates a Summary sheet

## Usage

1. Put your CSV files inside the `input/` folder.
2. Run the program:

```bash
python main.py
````

3. Find the generated report in:

```text
output/report.xlsx
```

## Input Format

CSV files should contain:

```text
date,product,quantity,price
```

## Requirements

```bash
pip install -r requirements.txt
```

## Project Structure

```text
├── main.py
├── input/
├── output/
├── requirements.txt
└── README.md
```