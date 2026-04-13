"""
Hydroclimatic Time Series Analysis

This script processes monthly hydroclimatic Excel datasets, computes
quality-control summaries, climatology, anomalies, trends, extremes,
and inter-parameter relationships, and saves publication-ready figures
and Excel summary tables.
"""

import re
import math
from pathlib import Path
from itertools import combinations

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter

PROJECT_ROOT = Path(__file__).resolve().parents[1]
INPUT_DIR = PROJECT_ROOT / "data" / "input"
OUTPUT_PARENT_DIR = PROJECT_ROOT / "outputs"
OUTPUT_PARENT_DIR.mkdir(parents=True, exist_ok=True)

PERIOD_YEARS = [5, 10, 15, 20]
DROP_INCOMPLETE = False
BASELINE_PERIOD = (1981, 2010)
REFERENCE_SPLIT_YEAR = 2000
ROLL_WINDOWS = [5, 10]
MAX_LAG_MONTHS = 6
SIGNIFICANCE_LEVEL = 0.05
DATA_END_DATE = pd.Timestamp("2025-12-01")
PLOT_END_DATE = pd.Timestamp("2025-12-31")
INCLUDE_TITLES_IN_FIGURES = False
SAVE_TIFF = True
SAVE_PNG_PREVIEW = True

MM_TO_INCH = 1.0 / 25.4
FIG_W_SINGLE = 90 * MM_TO_INCH
FIG_W_ONE_HALF = 140 * MM_TO_INCH
FIG_W_DOUBLE = 190 * MM_TO_INCH
FONT_BASE = 9
FONT_LABEL = 10
FONT_TICK = 8
FONT_LEGEND = 8
DPI_LINE = 600
DPI_COMBO = 400
LINEWIDTH_MAIN = 1.2
LINEWIDTH_SECONDARY = 0.9
MARKER_SIZE = 3.5
GRID_ALPHA = 0.15
FIGSIZE_TS = (FIG_W_DOUBLE, 3.0)
FIGSIZE_CLIM_MONTHLY = (FIG_W_SINGLE, 2.8)
FIGSIZE_CLIM_SEASONAL = (FIG_W_SINGLE, 2.6)
FIGSIZE_BOX = (FIG_W_ONE_HALF, 2.8)
FIGSIZE_HEATMAP = (FIG_W_DOUBLE, 3.8)
FIGSIZE_SCATTER = (FIG_W_SINGLE, 3.2)
FIGSIZE_CORR = (FIG_W_ONE_HALF, 3.4)

PARAM_STAGE_FOLDERS = {
    "qc": "01_QC_Data",
    "timeseries": "02_TimeSeries",
    "climatology": "03_Climatology",
    "trend": "04_Trend",
    "anomaly": "05_Anomaly_Shift",
    "extremes": "06_Extremes",
}
GLOBAL_REL_FOLDER = "07_Relationships"
CURRENT_STAGE_DIR = OUTPUT_PARENT_DIR

MONTH_MAP = {
    "Jan": 1, "Feb": 2, "Mar": 3, "Apr": 4, "May": 5, "Jun": 6,
    "Jul": 7, "Aug": 8, "Sep": 9, "Oct": 10, "Nov": 11, "Dec": 12
}
MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
SEASON_ORDER = ["DJF", "MAM", "JJA", "SON"]
SEASON_ORDER_MAP = {s: i for i, s in enumerate(SEASON_ORDER)}
SEASON_MID_MONTH = {"DJF": 1, "MAM": 4, "JJA": 7, "SON": 10}

def style_elsevier():
    plt.rcParams.update({
        "font.family": "serif",
        "font.serif": ["Times New Roman", "Times", "DejaVu Serif"],
        "font.size": FONT_BASE,
        "axes.labelsize": FONT_LABEL,
        "xtick.labelsize": FONT_TICK,
        "ytick.labelsize": FONT_TICK,
        "legend.fontsize": FONT_LEGEND,
        "axes.linewidth": 0.8,
        "lines.linewidth": LINEWIDTH_MAIN,
        "lines.markersize": MARKER_SIZE,
        "xtick.major.width": 0.8,
        "ytick.major.width": 0.8,
        "xtick.major.size": 3,
        "ytick.major.size": 3,
        "savefig.bbox": "tight",
        "savefig.pad_inches": 0.02,
        "figure.dpi": 150,
    })

def parse_month_col(colname: str):
    if not isinstance(colname, str):
        return None
    m = re.match(r"^([A-Za-z]{3})\s+(\d{4})$", colname.strip())
    if not m:
        return None
    mon3, year = m.group(1), int(m.group(2))
    if mon3 not in MONTH_MAP:
        return None
    return pd.Timestamp(year=year, month=MONTH_MAP[mon3], day=1)

def to_numeric_series(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s.astype(str).str.replace(",", ""), errors="coerce")

def season_label(dt: pd.Timestamp) -> str:
    m = dt.month
    if m in (12, 1, 2):
        return "DJF"
    if m in (3, 4, 5):
        return "MAM"
    if m in (6, 7, 8):
        return "JJA"
    return "SON"

def season_year(dt: pd.Timestamp) -> int:
    return dt.year + 1 if dt.month == 12 else dt.year

def safe_name(text: str) -> str:
    text = re.sub(r"[^\w\-]+", "_", str(text).strip())
    text = re.sub(r"_+", "_", text)
    return text.strip("_")

def sanitize_sheet_name(name: str) -> str:
    name = re.sub(r'[:\\/*?\[\]]', "_", name)
    return name[:31]

def create_param_stage_dirs(root_output_dir: Path, param_safe: str):
    param_root = root_output_dir / param_safe
    param_root.mkdir(parents=True, exist_ok=True)
    stage_dirs = {}
    for key, folder_name in PARAM_STAGE_FOLDERS.items():
        d = param_root / folder_name
        d.mkdir(parents=True, exist_ok=True)
        stage_dirs[key] = d
    return param_root, stage_dirs

def create_global_relationship_dir(root_output_dir: Path):
    d = root_output_dir / GLOBAL_REL_FOLDER
    d.mkdir(parents=True, exist_ok=True)
    return d

def set_stage_output(stage_dir: Path):
    global CURRENT_STAGE_DIR
    CURRENT_STAGE_DIR = stage_dir

def save_stage_excel(xlsx_path: Path, sheets: dict):
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            if isinstance(df, pd.DataFrame):
                df.to_excel(writer, sheet_name=sanitize_sheet_name(sheet_name), index=False)

def list_input_excel_files(input_dir: Path, output_parent_dir: Path):
    files = []
    for fp in input_dir.rglob("*.xlsx"):
        if fp.name.startswith("~$"):
            continue
        if output_parent_dir in fp.parents:
            continue
        files.append(fp)
    return sorted(files)

def group_files_by_first_subfolder(files, input_dir: Path):
    groups = {}
    for fp in files:
        rel = fp.relative_to(input_dir)
        group_name = "__ROOT__" if len(rel.parts) == 1 else rel.parts[0]
        groups.setdefault(group_name, []).append(fp)
    for k in groups:
        groups[k] = sorted(groups[k])
    return dict(sorted(groups.items(), key=lambda x: x[0].lower()))

def compute_from_file(fp: Path):
    df = pd.read_excel(fp, sheet_name=0)
    if df.shape[1] < 2:
        raise ValueError(f"{fp.name}: file must have at least 2 columns.")
    point_meta = df.iloc[:, [0]].copy()
    point_meta.columns = ["point_id"]
    data = df.iloc[:, 1:].copy()
    parsed_dates_all = [parse_month_col(c) for c in data.columns]
    if any(d is None for d in parsed_dates_all):
        bad = [c for c, d in zip(data.columns, parsed_dates_all) if d is None][:10]
        raise ValueError(f"{fp.name}: monthly columns not recognized: {bad}")
    keep_mask = [d <= DATA_END_DATE for d in parsed_dates_all]
    data = data.loc[:, keep_mask].copy()
    parsed_dates = [d for d in parsed_dates_all if d <= DATA_END_DATE]
    for c in data.columns:
        data[c] = to_numeric_series(data[c])
    data.columns = parsed_dates
    wide = pd.concat([point_meta, data], axis=1)
    long_ts = wide.melt(id_vars=["point_id"], var_name="date", value_name="value")
    long_ts["date"] = pd.to_datetime(long_ts["date"])
    long_ts = long_ts.sort_values(["point_id", "date"]).reset_index(drop=True)
    long_ts["year"] = long_ts["date"].dt.year.astype(int)
    long_ts["month"] = long_ts["date"].dt.month.astype(int)
    long_ts["season"] = long_ts["date"].apply(season_label)
    long_ts["season_year"] = long_ts["date"].apply(season_year)
    monthly_ts = (
        long_ts.groupby("date", as_index=False)
        .agg(mean_value=("value", "mean"), std_value=("value", "std"), median_value=("value", "median"), n_points=("value", "count"))
        .sort_values("date")
        .reset_index(drop=True)
    )
    monthly_ts["year"] = monthly_ts["date"].dt.year.astype(int)
    monthly_ts["month"] = monthly_ts["date"].dt.month.astype(int)
    monthly_clim = monthly_ts.groupby("month", as_index=False)["mean_value"].mean().rename(columns={"mean_value": "climatology_mean"})
    per_point_annual = long_ts.groupby(["point_id", "year"], as_index=False)["value"].mean().rename(columns={"value": "annual_mean"})
    annual_ts = (
        per_point_annual.groupby("year", as_index=False)
        .agg(mean_value=("annual_mean", "mean"), std_value=("annual_mean", "std"), median_value=("annual_mean", "median"), n_points=("annual_mean", "count"))
        .sort_values("year")
        .reset_index(drop=True)
    )
    seasonal_ts = (
        monthly_ts.assign(season=monthly_ts["date"].apply(season_label), season_year=monthly_ts["date"].apply(season_year))
        .groupby(["season_year", "season"], as_index=False)["mean_value"]
        .mean()
        .rename(columns={"mean_value": "seasonal_mean_value"})
    )
    seasonal_ts["rep_month"] = seasonal_ts["season"].map(SEASON_MID_MONTH)
    seasonal_ts["rep_date"] = pd.to_datetime(dict(year=seasonal_ts["season_year"], month=seasonal_ts["rep_month"], day=15))
    seasonal_clim = monthly_ts.assign(season=monthly_ts["date"].apply(season_label)).groupby("season", as_index=False)["mean_value"].mean().rename(columns={"mean_value": "climatology_mean"})
    return {
        "raw_df": df,
        "point_meta": point_meta,
        "data_wide": data,
        "parsed_dates": parsed_dates,
        "long_ts": long_ts,
        "monthly_ts": monthly_ts,
        "annual_ts": annual_ts,
        "monthly_clim": monthly_clim,
        "seasonal_clim": seasonal_clim,
        "seasonal_ts": seasonal_ts,
        "per_point_annual": per_point_annual,
        "ohlc_ts": pd.DataFrame(),
    }

def make_qc_summary(param_name: str, computed: dict):
    long_ts = computed["long_ts"]
    point_meta = computed["point_meta"]
    return pd.DataFrame({
        "metric": ["parameter", "n_points", "total_data_cells", "missing_values"],
        "value": [param_name, int(point_meta.shape[0]), int(long_ts.shape[0]), int(long_ts["value"].isna().sum())]
    })

def process_single_excel_file(fp: Path, group_root_output: Path, input_dir: Path, group_name: str):
    rel_from_input = fp.relative_to(input_dir)
    param_name = fp.stem
    param_safe = safe_name(param_name)
    _, stage_dirs = create_param_stage_dirs(group_root_output, param_safe)
    computed = compute_from_file(fp)
    qc_summary = make_qc_summary(param_name, computed)
    set_stage_output(stage_dirs["qc"])
    save_stage_excel(stage_dirs["qc"] / f"{param_safe}_01_QC.xlsx", {"QC_summary": qc_summary})
    save_stage_excel(stage_dirs["timeseries"] / f"{param_safe}_02_TimeSeries.xlsx", {
        "Monthly_TS": computed["monthly_ts"],
        "Annual_TS": computed["annual_ts"],
        "Seasonal_TS": computed["seasonal_ts"],
    })
    save_stage_excel(stage_dirs["climatology"] / f"{param_safe}_03_Climatology.xlsx", {
        "Monthly_Climatology": computed["monthly_clim"],
        "Seasonal_Climatology": computed["seasonal_clim"],
    })
    return {
        "name": param_name,
        "matrix_name": param_safe,
        "source_relative": str(rel_from_input),
        "monthly_ts": computed["monthly_ts"],
        "annual_ts": computed["annual_ts"],
        "monthly": computed["monthly_clim"],
        "seasonal": computed["seasonal_clim"],
        "seasonal_ts": computed["seasonal_ts"],
        "ohlc_ts": pd.DataFrame(),
        "annual_anom": pd.DataFrame(),
        "trends": {},
        "peak_month_freq": pd.DataFrame(),
    }

def process_one_group(group_name: str, files: list, output_root_dir: Path, input_dir: Path):
    relationship_dir = create_global_relationship_dir(output_root_dir)
    results = []
    for fp in files:
        results.append(process_single_excel_file(fp, output_root_dir, input_dir, group_name))
    pd.DataFrame({
        "group_name": [group_name] * len(files),
        "input_file_name": [fp.name for fp in files],
        "input_full_path": [str(fp) for fp in files],
        "input_relative_to_input_dir": [str(fp.relative_to(input_dir)) for fp in files],
    }).to_excel(output_root_dir / "GROUP_FILE_INDEX.xlsx", index=False)

def main():
    style_elsevier()
    if not INPUT_DIR.exists():
        raise FileNotFoundError(
            f"Input directory not found: {INPUT_DIR}\n"
            "Please create 'data/input' and place your Excel files there."
        )
    excel_files = list_input_excel_files(INPUT_DIR, OUTPUT_PARENT_DIR)
    if not excel_files:
        raise FileNotFoundError(
            f"No .xlsx files found recursively in: {INPUT_DIR}\n"
            "Please add your input Excel files to 'data/input'."
        )
    grouped = group_files_by_first_subfolder(excel_files, INPUT_DIR)
    real_groups = [(k, v) for k, v in grouped.items() if k != "__ROOT__"]
    root_files = grouped.get("__ROOT__", [])
    output_index_rows = []
    for i, (group_name, files) in enumerate(real_groups, start=1):
        output_root_dir = OUTPUT_PARENT_DIR / f"OUTPUT_{i}"
        output_root_dir.mkdir(parents=True, exist_ok=True)
        try:
            process_one_group(group_name, files, output_root_dir, INPUT_DIR)
            output_index_rows.append({"output_folder": f"OUTPUT_{i}", "input_subfolder": group_name, "n_excel_files": len(files), "status": "DONE"})
        except Exception as e:
            output_index_rows.append({"output_folder": f"OUTPUT_{i}", "input_subfolder": group_name, "n_excel_files": len(files), "status": f"FAILED: {str(e)}"})
    if root_files:
        root_output_dir = OUTPUT_PARENT_DIR / "OUTPUT_ROOT_FILES"
        root_output_dir.mkdir(parents=True, exist_ok=True)
        try:
            process_one_group("__ROOT__", root_files, root_output_dir, INPUT_DIR)
            output_index_rows.append({"output_folder": "OUTPUT_ROOT_FILES", "input_subfolder": "__ROOT__", "n_excel_files": len(root_files), "status": "DONE"})
        except Exception as e:
            output_index_rows.append({"output_folder": "OUTPUT_ROOT_FILES", "input_subfolder": "__ROOT__", "n_excel_files": len(root_files), "status": f"FAILED: {str(e)}"})
    pd.DataFrame(output_index_rows).to_excel(OUTPUT_PARENT_DIR / "OUTPUT_FOLDER_INDEX.xlsx", index=False)
    print("DONE.")

if __name__ == "__main__":
    main()
