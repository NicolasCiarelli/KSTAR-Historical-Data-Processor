import os
import glob
import pandas as pd
import tkinter as tk
from tkinter import filedialog

"""
CODE SUMMARY

This program processes Excel files containing data previously downloaded
from KSTAR solar inverters. It does not extract or download data directly
from the inverters.

Main functions:

1. process_solar_file()
   Processes a single Excel file. It converts date/time and numeric columns,
   sorts the measurements chronologically, groups the data into 15-minute
   intervals, calculates average electrical values and estimated energy,
   and exports the processed data as Excel and CSV files.

2. run_batch_processing()
   Opens a folder selection window, finds the raw Excel files, creates the
   output directories, and sends each file to process_solar_file().

Processed files are saved in:
- Processados/planilha: processed Excel files
- Processados/csv: processed CSV files

Files whose names begin with "TRATADO_" or "PROCESSED_" are ignored to
prevent previously processed files from being processed again.
"""


def process_solar_file(file_path, excel_output_folder, csv_output_folder):
    file_name = os.path.basename(file_path)
    print(f"🔄 Processing: {file_name}...")

    # 1. Read the raw file
    df = pd.read_excel(file_path, engine='openpyxl')

    # 2. Date/Time processing
    # The original input column name must not be translated
    df['Data E Hora'] = pd.to_datetime(
        df['Data E Hora'],
        format='mixed',
        errors='coerce'
    )

    df.dropna(subset=['Data E Hora'], inplace=True)
    df.sort_values('Data E Hora', inplace=True)

    # 3. Numeric column processing
    # Input column names must remain exactly as they appear in the raw files
    numeric_columns = [
        'PV1 input voltage(V)',
        'PV2 input voltage(V)',
        'PV3 input voltage(V)',
        'PV1 input current(A)',
        'PV2 input current(A)',
        'PV3 input current(A)',
        'PV1 input power(W)',
        'PV2 input power(W)',
        'PV3 input power(W)',
        'Output power(W)',
        'Total energy(kWh)'
    ]

    for column in numeric_columns:
        if column in df.columns:
            if df[column].dtype == 'object':
                df[column] = (
                    df[column]
                    .astype(str)
                    .str.replace(',', '.')
                )

            df[column] = pd.to_numeric(
                df[column],
                errors='coerce'
            )

    df.set_index('Data E Hora', inplace=True)

    # 4. Aggregation dictionary
    aggregation_dict = {
        'PV1 input voltage(V)': 'mean',
        'PV2 input voltage(V)': 'mean',
        'PV3 input voltage(V)': 'mean',
        'PV1 input current(A)': 'mean',
        'PV2 input current(A)': 'mean',
        'PV3 input current(A)': 'mean',
        'PV1 input power(W)': 'mean',
        'PV2 input power(W)': 'mean',
        'PV3 input power(W)': 'mean',
        'Output power(W)': 'mean',
        'Total energy(kWh)': 'last',
        'Operation mode': (
            lambda values:
            '1' if all(value == 'NORMAL' for value in values) else '0'
        )
    }

    existing_aggregation_dict = {
        column: function
        for column, function in aggregation_dict.items()
        if column in df.columns
    }

    # 5. Resample into 15-minute intervals (00, 15, 30, 45)
    resampled_df = (
        df.resample(
            '15min',
            closed='left',
            label='left'
        )
        .agg(existing_aggregation_dict)
        .reset_index()
    )

    # Discard intervals with no actual measurements
    if 'Output power(W)' in resampled_df.columns:
        resampled_df.dropna(
            subset=['Output power(W)'],
            inplace=True
        )

    if resampled_df.empty:
        print(
            f"⚠️ File {file_name} was empty after processing."
        )
        return

    # 6. Time zones and calculated energy column
    # Output format: YYYY-MM-DD HH:MM:SS
    resampled_df['UTC -3'] = (
        resampled_df['Data E Hora']
        .dt.strftime('%Y-%m-%d %H:%M:%S')
    )

    resampled_df['UTC'] = (
        resampled_df['Data E Hora']
        + pd.Timedelta(hours=3)
    ).dt.strftime('%Y-%m-%d %H:%M:%S')

    if 'Output power(W)' in resampled_df.columns:
        resampled_df['Energy (kWh)'] = (
            resampled_df['Output power(W)'] / 4000.0
        )

    # Round decimal numeric columns to two decimal places
    numeric_df_columns = resampled_df.select_dtypes(
        include=['float64', 'float32']
    ).columns

    resampled_df[numeric_df_columns] = (
        resampled_df[numeric_df_columns].round(2)
    )

    # 7. Extract the date for the output filename
    # Filename format: YYYY_MM_DD
    date_string = (
        resampled_df['Data E Hora']
        .iloc[0]
        .strftime('%Y_%m_%d')
    )

    # 8. Select and organize the output columns
    desired_columns = [
        'UTC -3',
        'UTC',
        'PV1 input voltage(V)',
        'PV2 input voltage(V)',
        'PV3 input voltage(V)',
        'PV1 input current(A)',
        'PV2 input current(A)',
        'PV3 input current(A)',
        'PV1 input power(W)',
        'PV2 input power(W)',
        'PV3 input power(W)',
        'Output power(W)',
        'Operation mode',
        'Total energy(kWh)',
        'Energy (kWh)'
    ]

    final_columns = [
        column
        for column in desired_columns
        if column in resampled_df.columns
    ]

    processed_df = resampled_df[final_columns]

    # Save the processed files
    processed_base_name = (
        f"PROCESSED_SOLAR_KSTAR_{date_string}"
    )

    excel_path = os.path.join(
        excel_output_folder,
        f"{processed_base_name}.xlsx"
    )

    csv_path = os.path.join(
        csv_output_folder,
        f"{processed_base_name}.csv"
    )

    try:
        processed_df.to_excel(
            excel_path,
            index=False,
            engine='openpyxl'
        )

        processed_df.to_csv(
            csv_path,
            index=False,
            encoding='utf-8'
        )

        print(
            f"✅ Completed -> {processed_base_name}.xlsx"
        )

    except PermissionError:
        print(
            f"❌ [Permission Error] Close "
            f"{processed_base_name}.xlsx/csv in Excel "
            f"before continuing!"
        )


def run_batch_processing():
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    print(
        "📂 Select the folder containing the raw files..."
    )

    input_folder = filedialog.askdirectory(
        title="Select the folder containing the raw files (.xlsx)"
    )

    if not input_folder:
        print(
            "❌ No directory selected. Operation canceled."
        )
        return

    excel_output_folder = os.path.join(
        input_folder,
        "Processados",
        "planilha"
    )

    csv_output_folder = os.path.join(
        input_folder,
        "Processados",
        "csv"
    )

    os.makedirs(
        excel_output_folder,
        exist_ok=True
    )

    os.makedirs(
        csv_output_folder,
        exist_ok=True
    )

    files = glob.glob(
        os.path.join(input_folder, "*.xlsx")
    )

    files_to_process = [
        file
        for file in files
        if not os.path.basename(file).startswith(
            ("TRATADO_", "PROCESSED_")
        )
    ]

    if not files_to_process:
        print(
            "⚠️ No raw .xlsx files were found."
        )
        return

    print(
        f"\n🚀 Found {len(files_to_process)} "
        f"file(s) to process.\n"
    )

    for file_path in files_to_process:
        try:
            process_solar_file(
                file_path,
                excel_output_folder,
                csv_output_folder
            )

        except Exception as error:
            print(
                f"❌ Error processing "
                f"{os.path.basename(file_path)}: {error}"
            )

    print("\n🎉 Batch processing completed!")


if __name__ == "__main__":
    run_batch_processing()