# KSTAR Solar Data Processor

Python script for processing historical data files previously downloaded from KSTAR solar inverters.

The program reads raw Excel files, groups the measurements into 15-minute intervals, and exports the processed data in Excel and CSV formats.

> The program does not download or extract data directly from the inverters. The raw `.xlsx` files must already be available.

## Features

- Processes multiple `.xlsx` files.
- Converts date, time, and numeric values.
- Groups measurements into 15-minute intervals.
- Calculates average voltage, current, and power.
- Preserves the last accumulated energy value in each interval.
- Converts the operation mode into a binary value.
- Creates UTC−3 and UTC timestamps.
- Calculates the estimated energy generated during each interval.
- Exports the results as Excel and CSV files.

## Requirements

- Python 3.8 or later
- pandas
- openpyxl
- tkinter

Install the required libraries:

```bash
pip install pandas openpyxl
```

If `pip` is not recognized, use:

```bash
python -m pip install pandas openpyxl
```

## Input Files

The program processes `.xlsx` files located directly inside the selected folder.

Expected columns:

- `Data E Hora`
- `PV1 input voltage(V)`
- `PV2 input voltage(V)`
- `PV3 input voltage(V)`
- `PV1 input current(A)`
- `PV2 input current(A)`
- `PV3 input current(A)`
- `PV1 input power(W)`
- `PV2 input power(W)`
- `PV3 input power(W)`
- `Output power(W)`
- `Operation mode`
- `Total energy(kWh)`

The input column names must remain exactly as they appear in the raw files.

## Folder Organization

Files should be separated into folders by month:

```text
dataset/
├── 2025-01/
│   ├── raw_file_01.xlsx
│   └── raw_file_02.xlsx
└── 2025-02/
    ├── raw_file_01.xlsx
    └── raw_file_02.xlsx
```

The program processes one selected folder at a time and does not search inside subfolders.

## How to Run

Open a terminal in the folder containing the script and run:

```bash
python solar_data_processor.py
```

On Windows, you can also use:

```bash
py solar_data_processor.py
```

Replace `solar_data_processor.py` with the actual script filename if necessary.

A folder selection window will open. Select the folder containing the raw `.xlsx` files.

## Data Processing

The program:

1. Reads each raw Excel file.
2. Converts and sorts date and time values.
3. Converts numeric columns.
4. Groups measurements into 15-minute intervals.
5. Calculates the mean voltage, current, and power values.
6. Preserves the last total energy value in each interval.
7. Converts the operation mode:
   - `1`: all measurements are `NORMAL`.
   - `0`: at least one measurement is not `NORMAL`.
8. Creates UTC−3 and UTC timestamps.
9. Calculates interval energy using:

```text
Energy (kWh) = Output power (W) / 4000
```

## Output Files

The processed files are saved in:

```text
Processados/
├── planilha/
└── csv/
```

The output filename follows this format:

```text
PROCESSED_SOLAR_KSTAR_YYYY_MM_DD
```

Example:

```text
PROCESSED_SOLAR_KSTAR_2025_01_15.xlsx
PROCESSED_SOLAR_KSTAR_2025_01_15.csv
```

Files beginning with `TRATADO_` or `PROCESSED_` are ignored to prevent them from being processed again.

## Notes

- The original raw files are not modified.
- Only `.xlsx` files located directly inside the selected folder are processed.
- Close existing output files before running the program again.
- If an error occurs in one file, the program continues processing the remaining files.
- Each raw file should preferably contain measurements from a single date.