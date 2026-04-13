# Hydroclimatic Time Series Analysis

A Python workflow for processing monthly hydroclimatic datasets from Excel files and generating structured analytical outputs for catchment-scale or multi-point environmental analysis.

## Overview

This project automates the analysis of hydroclimatic time series, including:

- data quality control (QC)
- monthly and seasonal climatology
- annual and seasonal anomalies
- trend detection
- extreme-value analysis
- correlation and lag analysis between parameters
- publication-ready figures and Excel summary tables

The workflow is designed for datasets such as precipitation, runoff, temperature, evaporation, soil moisture, and similar hydroclimatic variables.

## Input data format

The script expects Excel files (`.xlsx`) inside:

`data/input/`

Each Excel file should have:

- **first column**: point or station identifier (`point_id`)
- **remaining columns**: monthly data in the format  
  `Jan 1981`, `Feb 1981`, ..., `Dec 2025`

## Project structure

```text
hydroclimatic-timeseries-analysis/
│
├── src/
│   └── hydroclimatic_analysis.py
├── data/
│   ├── input/
│   └── README_data.md
├── outputs/
├── README.md
├── requirements.txt
└── .gitignore
```

## Installation

```bash
pip install -r requirements.txt
```

## How to run

1. Place your Excel files inside `data/input/`
2. Run:

```bash
python src/hydroclimatic_analysis.py
```

## Dependencies

- pandas
- numpy
- matplotlib
- openpyxl

## Notes

- Input files are grouped automatically by first subfolder.
- Original datasets are not included in this repository.

## Author contribution statement

This project reflects a domain-focused hydroclimatic analysis workflow built for practical research use. AI tools were used to support coding productivity, while the analytical structure, workflow logic, parameter interpretation, and application context were defined by the project author.
