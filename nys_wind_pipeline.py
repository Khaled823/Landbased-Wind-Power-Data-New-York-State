# -*- coding: utf-8 -*-
"""
Year-Agnostic Wind Power Forecasting Pipeline for New York State
Based on landbasedwind.py methodology.

@author: walidk
"""

#%% Configuration
CONFIG = {
    # Year range: processes every year from year_start to year_end (inclusive)
    "year_start": 2020,
    "year_end": 2025,
    # Gold Book XLSX files are auto-detected from GoldBook/ folder
    # If a year has no exact match, the nearest available Gold Book is used
    # Set False to reuse existing windspeed/{year}/ folder data
    "download_wind_speed": True,
    # Set True to stop the pipeline on errors; False to skip failed years
    "stop_on_error": False,
}

#%% Libraries
import os
import time
import requests
import io

import pandas as pd
import numpy as np
import openpyxl

#%% Constants
script_dir = os.path.dirname(os.path.abspath(__file__))

AIRPORT_MAPPING = {
    "Watertown International Airport": "ART",
    "Greater Rochester International Airport": "ROC",
    "Elmira_Corning Regional Airport": "ELM",
    "Syracuse Hancock International Airport": "SYR",
    "Chautauqua County-Jamestown Airport": "JHW",
    "Buffalo Niagara International Airport": "BUF",
    "Plattsburgh International Airport": "PBG",
}

AIRPORT_COORDINATES = {
    "Watertown International Airport": {"lat": 43.9919, "lon": -76.0217, "iata": "ART"},
    "Greater Rochester International Airport": {"lat": 43.1189, "lon": -77.6724, "iata": "ROC"},
    "Elmira_Corning Regional Airport": {"lat": 42.1599, "lon": -76.8916, "iata": "ELM"},
    "Syracuse Hancock International Airport": {"lat": 43.1112, "lon": -76.1063, "iata": "SYR"},
    "Chautauqua County-Jamestown Airport": {"lat": 42.1534, "lon": -79.2580, "iata": "JHW"},
    "Buffalo Niagara International Airport": {"lat": 42.9405, "lon": -78.7322, "iata": "BUF"},
    "Plattsburgh International Airport": {"lat": 44.6519, "lon": -73.4681, "iata": "PBG"},
}

RMSE_VALUES = {
    "ART": 0.5,
    "ROC": 0.6,
    "ELM": 0.5,
    "SYR": 0.4,
    "JHW": 0.5,
    "BUF": 0.6,
    "PBG": 0.4,
}

POWER_LAW_EXPONENT = 0.32
HUB_HEIGHT = 100
MEASUREMENT_HEIGHT = 50

# Known PTID -> Airport/IATA mapping (from NYCA2023generator.csv reference)
# PTID is stable across Gold Book years; LINE numbers shift between editions
PTID_AIRPORT_MAP = {
    323596: ("Buffalo Niagara International Airport (BUF)", "BUF"),
    323608: ("Greater Rochester International Airport (ROC)", "ROC"),
    323693: ("Buffalo Niagara International Airport (BUF)", "BUF"),
    323751: ("Chautauqua County-Jamestown Airport (JHW)", "JHW"),
    323784: ("Greater Rochester International Airport (ROC)", "ROC"),
    24143:  ("Greater Rochester International Airport (ROC)", "ROC"),
    24204:  ("Syracuse Hancock International Airport (SYR)", "SYR"),
    323617: ("Elmira/Corning Regional Airport (ELM)", "ELM"),
    323625: ("Buffalo Niagara International Airport (BUF)", "BUF"),
    323626: ("Greater Rochester International Airport (ROC)", "ROC"),
    323690: ("Elmira/Corning Regional Airport (ELM)", "ELM"),
    323706: ("Greater Rochester International Airport (ROC)", "ROC"),
    323713: ("Elmira/Corning Regional Airport (ELM)", "ELM"),
    323820: ("Elmira/Corning Regional Airport (ELM)", "ELM"),
    323822: ("Greater Rochester International Airport (ROC)", "ROC"),
    323604: ("Plattsburgh International Airport (PBG)", "PBG"),
    323605: ("Syracuse Hancock International Airport (SYR)", "SYR"),
    323606: ("Plattsburgh International Airport (PBG)", "PBG"),
    323614: ("Plattsburgh International Airport (PBG)", "PBG"),
    323696: ("Plattsburgh International Airport (PBG)", "PBG"),
    323719: ("Plattsburgh International Airport (PBG)", "PBG"),
    24146:  ("Syracuse Hancock International Airport (SYR)", "SYR"),
    323574: ("Watertown International Airport (ART)", "ART"),
    323611: ("Watertown International Airport (ART)", "ART"),
    323609: ("Syracuse Hancock International Airport (SYR)", "SYR"),
    323673: ("Syracuse Hancock International Airport (SYR)", "SYR"),
    323753: ("Watertown International Airport (ART)", "ART"),
    323790: ("Watertown International Airport (ART)", "ART"),
    323825: ("Chautauqua County-Jamestown Airport (JHW)", "JHW"),   # Ball Hill Wind, Hanover
    323818: ("Watertown International Airport (ART)", "ART"),       # Number Three Wind, Lowville
    323821: ("Elmira/Corning Regional Airport (ELM)", "ELM"),      # BlueStone Wind, Sanford
}

#%% Helper Functions

def get_generation_percentage(wind_speed, ws2wp_dict):
    """Map wind speed to generation percentage using nearest integer lookup."""
    rounded = int(min(max(round(wind_speed), 0), 31))
    return ws2wp_dict.get(rounded, 0.0)


def assign_season(month):
    """Assign season based on month number."""
    if month in [12, 1, 2]:
        return 'winter'
    elif month in [3, 4, 5]:
        return 'spring'
    elif month in [6, 7, 8]:
        return 'summer'
    elif month in [9, 10, 11]:
        return 'autumn'


def find_gold_book(year):
    """Auto-detect Gold Book XLSX for a given year from GoldBook/ folder.

    Looks for exact match first (e.g., GoldBook/2023-NYCA-Generators.xlsx).
    If not found, uses the nearest available Gold Book (preferring earlier years).

    Returns (abs_path, gold_book_year) or raises FileNotFoundError.
    """
    gold_dir = os.path.join(script_dir, "GoldBook")
    if not os.path.isdir(gold_dir):
        raise FileNotFoundError(f"GoldBook/ folder not found at {gold_dir}")

    # Scan available Gold Book files and extract years
    available = {}
    for f in os.listdir(gold_dir):
        if f.endswith("-NYCA-Generators.xlsx"):
            try:
                gb_year = int(f.split("-")[0])
                available[gb_year] = os.path.join(gold_dir, f)
            except ValueError:
                continue

    if not available:
        raise FileNotFoundError(f"No Gold Book XLSX files found in {gold_dir}")

    # Exact match
    if year in available:
        print(f"[Task 1] Gold Book {year} found: {available[year]}")
        return available[year], year

    # Nearest year (prefer same or earlier year, then later)
    sorted_years = sorted(available.keys())
    earlier = [y for y in sorted_years if y <= year]
    later = [y for y in sorted_years if y > year]

    if earlier:
        best = earlier[-1]  # closest earlier year
    else:
        best = later[0]  # closest later year

    print(f"[Task 1] No Gold Book for {year}, using {best} instead: {available[best]}")
    return available[best], best


#%% Task 1: Load Gold Book XLSX (kept for single-year backward compatibility)
def load_gold_book(year, path, url=None):
    """Load Gold Book XLSX from local path or download from URL.

    Returns the absolute path to the XLSX file.
    """
    abs_path = os.path.join(script_dir, path)

    if os.path.exists(abs_path):
        print(f"[Task 1] Gold Book found locally: {abs_path}")
        return abs_path

    if url:
        gold_dir = os.path.dirname(abs_path)
        os.makedirs(gold_dir, exist_ok=True)
        print(f"[Task 1] Downloading Gold Book from NYISO...")
        response = requests.get(url, timeout=120)
        response.raise_for_status()
        with open(abs_path, 'wb') as f:
            f.write(response.content)
        print(f"[Task 1] Saved to: {abs_path}")
        return abs_path

    raise FileNotFoundError(
        f"Gold Book not found at '{abs_path}' and no URL provided. "
        f"Download manually or set CONFIG['gold_book_url']."
    )


#%% Task 2: Extract LBW Generators & Map Airports
def extract_lbw_generators(gold_book_path, year):
    """Parse Gold Book XLSX, filter LBW generators, map airports via PTID_AIRPORT_MAP.

    Gold Book structure (Sheet 'Table III-2a'):
      Col A = LINE (NO.), Col B = Owner, Col C = Station, Col D = Zone,
      Col E = PTID, Col F = Town, Col J = Capacity (Rating MW),
      Col P = Unit Type, Col Q = Fuel Type

    Returns DataFrame and saves CSV.
    """
    print(f"[Task 2] Parsing Gold Book: {gold_book_path}")

    # Read with openpyxl to handle merged cells properly
    wb = openpyxl.load_workbook(gold_book_path, data_only=True)
    ws = wb["Table III-2a"]

    # Extract all rows as lists
    rows = []
    for row in ws.iter_rows(values_only=True):
        rows.append(list(row))
    wb.close()

    # Find data rows: LINE column (A) starts with 'R' followed by digits
    generators = []
    for row in rows:
        cell_a = str(row[0]).strip() if row[0] is not None else ""
        if cell_a.startswith("R") and len(cell_a) > 1 and cell_a[1:].isdigit():
            # Col indices: A=0, B=1, C=2, D=3, E=4, F=5, J=9, P=15, Q=16
            line = cell_a
            owner = str(row[1]).strip() if row[1] else ""
            station = str(row[2]).strip() if row[2] else ""
            zone = str(row[3]).strip() if row[3] else ""     # Col D = Zone (A,B,C,D,E,F...)
            ptid = row[4]                                     # Col E = PTID (numeric)
            town = str(row[5]).strip() if row[5] else ""      # Col F = Town
            capacity = row[9]                                  # Col J = Rating MW
            unit_type = str(row[15]).strip() if row[15] else ""  # Col P = Unit Type
            fuel_type = str(row[16]).strip() if row[16] else ""  # Col Q = Fuel Type

            generators.append({
                'LINE': line,
                'Owner': owner,
                'Station': station,
                'Zone': zone,
                'PTID': ptid,
                'Town': town,
                'Capacity': capacity,
                'Unit_Type': unit_type,
                'Fuel_Type': fuel_type,
            })

    gen_all = pd.DataFrame(generators)
    print(f"  Total generators found: {len(gen_all)}")
    print(f"  Unit types: {gen_all['Unit_Type'].value_counts().to_dict()}")
    print(f"  Fuel types (WT only): {gen_all[gen_all['Unit_Type']=='WT']['Fuel_Type'].value_counts().to_dict()}")

    # Filter for wind turbines
    wt_mask = gen_all['Unit_Type'] == 'WT'
    # Pre-2025: all WND is land-based; 2025+: LBW only (exclude OSW)
    if year >= 2025:
        lbw_mask = wt_mask & (gen_all['Fuel_Type'] == 'LBW')
    else:
        lbw_mask = wt_mask & (gen_all['Fuel_Type'].isin(['WND', 'WIND', 'LBW']))

    lbw_gen = gen_all[lbw_mask].copy()
    print(f"  LBW generators: {len(lbw_gen)}")

    # Map airports using embedded PTID_AIRPORT_MAP
    output_rows = []
    unmapped = []
    for _, row in lbw_gen.iterrows():
        line = row['LINE']
        ptid = row['PTID']
        ptid_int = int(ptid) if ptid is not None else None
        ref = PTID_AIRPORT_MAP.get(ptid_int, None)

        if ref:
            airport, iata = ref
        else:
            airport = ""
            iata = ""
            unmapped.append(f"  {line}: {row['Station']} (Zone {row['Zone']}, PTID {ptid}, {row['Town']})")

        output_rows.append({
            'LINE': line,
            'Owner': row['Owner'],
            'Station': row['Station'],
            'Zone': row['Zone'],
            'PTID': ptid,
            'Town': row['Town'],
            'Closest Airport': airport,
            'IATA Code': iata,
            'Capacity': row['Capacity'],
        })

    result_df = pd.DataFrame(output_rows)

    if unmapped:
        print(f"\n  WARNING: {len(unmapped)} generators without airport mapping:")
        for u in unmapped:
            print(u)
        print("  Please manually assign airports for these generators in the output CSV.\n")

    # Save output CSV in GoldBook/ folder
    gold_dir = os.path.dirname(gold_book_path)
    output_file = os.path.join(gold_dir, f"NYCA{year}LBWgenerator.csv")
    result_df.to_csv(output_file, index=False)
    print(f"[Task 2] Saved LBW generator list: {output_file}")

    return result_df


#%% Task 3: Download NASA POWER Wind Speed Data
def download_wind_speed_data(year, output_dir):
    """Download hourly WS50M data from NASA POWER API for each airport.

    Saves CSV files matching existing format: YEAR,MO,DY,HR,WS50M
    """
    os.makedirs(output_dir, exist_ok=True)
    print(f"[Task 3] Downloading NASA POWER wind speed data for {year}...")

    for airport_name, coords in AIRPORT_COORDINATES.items():
        csv_file = os.path.join(output_dir, f"{airport_name}.csv")
        if os.path.exists(csv_file):
            print(f"  {airport_name} ({coords['iata']}): already exists, skipping.")
            continue

        url = (
            f"https://power.larc.nasa.gov/api/temporal/hourly/point"
            f"?parameters=WS50M"
            f"&community=RE"
            f"&longitude={coords['lon']}"
            f"&latitude={coords['lat']}"
            f"&start={year}0101"
            f"&end={year}1231"
            f"&format=CSV"
            f"&time-standard=UTC"
        )

        print(f"  Downloading {airport_name} ({coords['iata']})...")
        response = requests.get(url, timeout=300)
        response.raise_for_status()

        # Parse NASA POWER CSV response - skip header lines until data table
        lines = response.text.splitlines()
        data_start = None
        for i, line in enumerate(lines):
            if line.startswith("YEAR"):
                data_start = i
                break

        if data_start is None:
            print(f"  ERROR: Could not find data header in response for {airport_name}")
            continue

        # Read the data portion into a DataFrame
        data_text = "\n".join(lines[data_start:])
        df = pd.read_csv(io.StringIO(data_text))

        # Keep only the columns we need
        df = df[['YEAR', 'MO', 'DY', 'HR', 'WS50M']]

        # Save in same format as existing windspeed files
        df.to_csv(csv_file, index=False)
        print(f"  Saved: {csv_file} ({len(df)} hours)")

        # Rate limiting
        time.sleep(2)

    print(f"[Task 3] Wind speed data saved to: {output_dir}")
    return output_dir


#%% Task 4: Compute Wind Power Profiles
def compute_wind_power(year, gen_df, windspeed_dir, output_dir):
    """Convert wind speed data to hourly power profiles for each generator.

    Reuses logic from landbasedwind.py:
    - WS50M -> AWS100M via power law
    - FWS100M via RMSE adjustment
    - Generation percentage via lookup table
    - Power = percentage * capacity

    Returns (forecasted_with_rmse, forecasted_without_rmse) DataFrames.
    """
    print(f"[Task 4] Computing wind power profiles for {year}...")

    # Load generation ratio lookup table
    gen_ratio_path = os.path.join(script_dir, 'generation ratio.csv')
    ws2wp_ratio = pd.read_csv(gen_ratio_path)
    ws2wp_dict = dict(zip(ws2wp_ratio['ws'].astype(int), ws2wp_ratio['per']))

    # Load airport wind speed data
    airport_data = {}
    for airport_name, iata_code in AIRPORT_MAPPING.items():
        csv_file = os.path.join(windspeed_dir, f"{airport_name}.csv")
        if os.path.exists(csv_file):
            df = pd.read_csv(csv_file)
            if 'WS50M' in df.columns:
                # Power law extrapolation to hub height
                df['AWS100M'] = df['WS50M'] * ((HUB_HEIGHT / MEASUREMENT_HEIGHT) ** POWER_LAW_EXPONENT)
                # RMSE-based forecast adjustment
                rmse = RMSE_VALUES.get(iata_code, 0)
                df['FWS100M'] = df['AWS100M'].apply(
                    lambda ws: ws + rmse if ws < 4 else ws - rmse
                )
            airport_data[iata_code] = df
        else:
            print(f"  WARNING: Wind speed file not found for {airport_name} ({iata_code})")

    # Compute power profiles for each generator
    forecasted_profile = pd.DataFrame()
    base_profile = pd.DataFrame()
    num_hours = None
    skipped = []

    for _, row in gen_df.iterrows():
        iata_code = row['IATA Code']
        plant_name = row['PTID']
        capacity = row['Capacity']

        if pd.isna(iata_code) or str(iata_code).strip() == '':
            skipped.append(f"  {row['LINE']}: {row['Station']} (no airport mapping)")
            continue

        if iata_code in airport_data:
            df = airport_data[iata_code]
            if num_hours is None:
                num_hours = len(df)

            if 'FWS100M' in df.columns and 'AWS100M' in df.columns:
                fws_pct = df['FWS100M'].apply(lambda ws: get_generation_percentage(ws, ws2wp_dict))
                aws_pct = df['AWS100M'].apply(lambda ws: get_generation_percentage(ws, ws2wp_dict))

                forecasted_profile[plant_name] = (fws_pct * capacity).round(2)
                base_profile[plant_name] = (aws_pct * capacity).round(2)
            else:
                forecasted_profile[plant_name] = [None] * len(df)
                base_profile[plant_name] = [None] * len(df)
        else:
            skipped.append(f"  {row['LINE']}: {row['Station']} (IATA '{iata_code}' not in airport data)")

    if skipped:
        print(f"  WARNING: Skipped {len(skipped)} generators:")
        for s in skipped:
            print(s)

    # Total power columns
    forecasted_profile['Total Power'] = forecasted_profile.sum(axis=1).round(2)
    base_profile['Total Power'] = base_profile.sum(axis=1).round(2)

    # Add timestamp column
    if num_hours:
        timestamps = pd.date_range(start=f"{year}-01-01", periods=num_hours, freq='h')
        forecasted_profile.insert(0, 'Timestamp', timestamps)
        base_profile.insert(0, 'Timestamp', timestamps)

    # Save outputs to windpower/forecast/
    forecast_dir = os.path.join(output_dir, 'forecast')
    os.makedirs(forecast_dir, exist_ok=True)
    with_rmse_file = os.path.join(forecast_dir, f'{year}_forecasted_with_RMSE_adjustment.csv')
    without_rmse_file = os.path.join(forecast_dir, f'{year}_forecasted_without_RMSE_adjustment.csv')
    forecasted_profile.to_csv(with_rmse_file, index=False)
    base_profile.to_csv(without_rmse_file, index=False)
    print(f"[Task 4] Saved: {with_rmse_file}")
    print(f"[Task 4] Saved: {without_rmse_file}")

    gen_capacity = gen_df[gen_df['IATA Code'].notna() & (gen_df['IATA Code'] != '')]['Capacity'].sum()
    print(f"  Total mapped capacity: {gen_capacity:.1f} MW")
    print(f"  Hours in dataset: {num_hours}")

    return forecasted_profile, base_profile, gen_capacity


#%% Task 5: Locate NYISO Actual Wind Production XLSX
def find_nyiso_production(year):
    """Find NYISO hourly wind production XLSX in windpower/actual/.

    Returns the XLSX path if found, or None if not available.
    """
    actual_dir = os.path.join(script_dir, 'windpower', 'actual')
    xlsx_path = os.path.join(actual_dir, f'{year}-Hourly-Wind-Production.xlsx')

    if os.path.exists(xlsx_path):
        print(f"[Task 5] Found NYISO production: {xlsx_path}")
        return xlsx_path

    print(f"[Task 5] No NYISO production XLSX for {year} in windpower/actual/. Skipping comparison.")
    return None


def load_nyiso_xlsx(xlsx_path):
    """Read NYISO hourly wind production XLSX into a DataFrame.

    XLSX has 2 sheets: Disclaimer + data sheet (named like "2023 Hourly NYCA Wind").
    Returns DataFrame with columns: timestamp (datetime), NYCA Wind Production MW.
    """
    xl = pd.ExcelFile(xlsx_path)
    data_sheet = [s for s in xl.sheet_names if 'Hourly' in s or 'Wind' in s]
    sheet_name = data_sheet[0] if data_sheet else xl.sheet_names[-1]
    df = pd.read_excel(xlsx_path, sheet_name=sheet_name)

    # Take first two columns regardless of header names
    df = df.iloc[:, :2]
    df.columns = ['timestamp', 'NYCA Wind Production MW']
    df['timestamp'] = pd.to_datetime(df['timestamp'])
    return df


#%% Task 6: Create Comparison Excel
def create_comparison(year, forecasted_df, base_df, nyiso_xlsx_path, gen_capacity, output_dir):
    """Create time-aligned comparison Excel: actual vs forecasted wind power.

    Output: YYYY_comparison.xlsx with sheets:
      - Hourly Comparison
      - Winter / Spring / Summer / Autumn (seasonal hourly statistics)
      - Summary (aggregate metrics)
    """
    print(f"[Task 6] Creating comparison for {year}...")

    # Load NYISO actual production directly from XLSX
    nyiso_df = load_nyiso_xlsx(nyiso_xlsx_path)

    # Build comparison DataFrame using positional alignment
    # Both datasets are hourly chronological, so row i = hour i of the year
    n = min(len(forecasted_df), len(nyiso_df))
    comparison = pd.DataFrame()

    if 'Timestamp' in forecasted_df.columns:
        comparison['Timestamp'] = forecasted_df['Timestamp'].values[:n]
    else:
        comparison['Timestamp'] = nyiso_df['timestamp'].values[:n]

    comparison['NYISO Actual (MW)'] = nyiso_df['NYCA Wind Production MW'].values[:n]
    comparison['Forecasted with RMSE adjustment (MW)'] = forecasted_df['Total Power'].values[:n]
    comparison['Forecasted without RMSE adjustment (MW)'] = base_df['Total Power'].values[:n]

    comparison['Error (NYISO Actual - Forecast with RMSE) (MW)'] = (
        comparison['NYISO Actual (MW)'] - comparison['Forecasted with RMSE adjustment (MW)']
    ).round(2)
    comparison['Error (NYISO Actual - Forecast without RMSE) (MW)'] = (
        comparison['NYISO Actual (MW)'] - comparison['Forecasted without RMSE adjustment (MW)']
    ).round(2)

    # Seasonal statistics (reuse logic from landbasedwind.py)
    stats_df = comparison.copy()
    stats_df['Timestamp'] = pd.to_datetime(stats_df['Timestamp'])
    stats_df['genRation'] = stats_df['NYISO Actual (MW)'] / gen_capacity
    stats_df['error_with_rmse'] = (
        comparison['Error (NYISO Actual - Forecast with RMSE) (MW)']
    ) / gen_capacity
    stats_df['error_without_rmse'] = (
        comparison['Error (NYISO Actual - Forecast without RMSE) (MW)']
    ) / gen_capacity
    stats_df['Season'] = stats_df['Timestamp'].dt.month.apply(assign_season)
    stats_df['hour'] = stats_df['Timestamp'].dt.hour

    seasonal_stats = {}
    for season in ['winter', 'spring', 'summer', 'autumn']:
        season_data = stats_df[stats_df['Season'] == season]
        stats = season_data.groupby('hour').agg(
            avg_genRatio=('genRation', 'mean'),
            avg_error_with_rmse=('error_with_rmse', 'mean'),
            std_error_with_rmse=('error_with_rmse', 'std'),
            avg_error_without_rmse=('error_without_rmse', 'mean'),
            std_error_without_rmse=('error_without_rmse', 'std'),
        ).reset_index()
        seasonal_stats[season] = stats

    # Summary statistics
    valid = comparison.dropna(subset=['NYISO Actual (MW)', 'Forecasted without RMSE adjustment (MW)'])
    nyiso_total = valid['NYISO Actual (MW)'].sum()
    model_total = valid['Forecasted without RMSE adjustment (MW)'].sum()
    forecast_total = valid['Forecasted with RMSE adjustment (MW)'].sum()

    err_with = valid['Error (NYISO Actual - Forecast with RMSE) (MW)']
    err_without = valid['Error (NYISO Actual - Forecast without RMSE) (MW)']

    rmse_with = np.sqrt(np.mean(err_with ** 2))
    mae_with = np.mean(np.abs(err_with))
    rmse_without = np.sqrt(np.mean(err_without ** 2))
    mae_without = np.mean(np.abs(err_without))

    hours_in_year = len(valid)
    cf_nyiso = nyiso_total / (gen_capacity * hours_in_year) if gen_capacity > 0 else 0
    cf_model = model_total / (gen_capacity * hours_in_year) if gen_capacity > 0 else 0
    cf_forecast = forecast_total / (gen_capacity * hours_in_year) if gen_capacity > 0 else 0

    summary = pd.DataFrame({
        'Metric': [
            'Year', 'Total LBW Capacity (MW)', 'Hours in Dataset',
            'NYISO Total Generation (MWh)',
            'Forecasted with RMSE adjustment Total (MWh)',
            'Forecasted without RMSE adjustment Total (MWh)',
            'NYISO Capacity Factor',
            'Forecasted with RMSE CF',
            'Forecasted without RMSE CF',
            'RMSE: NYISO vs Forecast with RMSE (MW)',
            'MAE: NYISO vs Forecast with RMSE (MW)',
            'RMSE: NYISO vs Forecast without RMSE (MW)',
            'MAE: NYISO vs Forecast without RMSE (MW)',
        ],
        'Value': [
            year, round(gen_capacity, 1), hours_in_year,
            round(nyiso_total, 1),
            round(forecast_total, 1),
            round(model_total, 1),
            round(cf_nyiso, 4),
            round(cf_forecast, 4),
            round(cf_model, 4),
            round(rmse_with, 2), round(mae_with, 2),
            round(rmse_without, 2), round(mae_without, 2),
        ]
    })

    # Write Excel file
    os.makedirs(output_dir, exist_ok=True)
    output_file = os.path.join(output_dir, f'{year}_comparison.xlsx')
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        comparison.to_excel(writer, sheet_name='Hourly Comparison', index=False)
        for season, stats in seasonal_stats.items():
            stats.to_excel(writer, sheet_name=season.capitalize(), index=False)
        summary.to_excel(writer, sheet_name='Summary', index=False)

    print(f"[Task 6] Saved comparison: {output_file}")
    print(f"  NYISO Capacity Factor: {cf_nyiso:.4f}")
    print(f"  Forecast with RMSE CF: {cf_forecast:.4f}")
    print(f"  Forecast without RMSE CF: {cf_model:.4f}")
    print(f"  RMSE (NYISO vs with RMSE): {rmse_with:.2f} MW")
    print(f"  RMSE (NYISO vs without RMSE): {rmse_without:.2f} MW")

    return output_file


#%% Single-year pipeline function
def run_pipeline_for_year(year, download_wind_speed=True):
    """Run the full pipeline (Tasks 1-6) for a single year.

    Returns a dict with summary info, or None if the year failed.
    """
    print(f"\n{'='*60}")
    print(f"  NYS Wind Power Pipeline - Year {year}")
    print(f"{'='*60}\n")

    result = {'year': year, 'status': 'OK'}

    # --- Task 1 & 2: Get LBW Generator List ---
    # Check if a pre-generated generator CSV already exists in GoldBook/
    gen_csv_path = os.path.join(script_dir, "GoldBook", f"NYCA{year}LBWgenerator.csv")
    if os.path.exists(gen_csv_path):
        gen_df = pd.read_csv(gen_csv_path)
        print(f"[Task 1-2] Using existing generator CSV: {gen_csv_path}")
        print(f"  Generators: {len(gen_df)}, Total capacity: {gen_df['Capacity'].sum():.1f} MW")
    else:
        # Auto-detect Gold Book XLSX for this year
        gold_book_path, _ = find_gold_book(year)
        gen_df = extract_lbw_generators(gold_book_path, year)

    result['generators'] = len(gen_df)
    result['capacity'] = gen_df['Capacity'].sum()

    # --- Task 3: Download / locate wind speed data ---
    windspeed_dir = os.path.join(script_dir, "windspeed", str(year))
    if download_wind_speed:
        download_wind_speed_data(year, windspeed_dir)
    else:
        print(f"[Task 3] Using existing wind speed data: {windspeed_dir}")

    # --- Task 4: Compute wind power profiles ---
    windpower_dir = os.path.join(script_dir, "windpower")
    forecasted_df, base_df, gen_capacity = compute_wind_power(
        year, gen_df, windspeed_dir, windpower_dir,
    )
    result['mapped_capacity'] = gen_capacity

    # --- Task 5: Locate NYISO actual wind production XLSX ---
    nyiso_xlsx = find_nyiso_production(year)

    # --- Task 6: Create comparison (saved directly in windpower/) ---
    if nyiso_xlsx:
        comparison_file = create_comparison(
            year, forecasted_df, base_df, nyiso_xlsx, gen_capacity, windpower_dir,
        )
        result['comparison'] = comparison_file
    else:
        print(f"[Task 6] Skipped - no NYISO production data for {year}")
        result['comparison'] = None

    print(f"\n  Year {year} complete!")
    print(f"  Generator list: GoldBook/NYCA{year}LBWgenerator.csv")
    print(f"  Wind speed data: {windspeed_dir}")
    print(f"  Forecasted profiles: {os.path.join(windpower_dir, 'forecast')}")
    if result['comparison']:
        print(f"  Comparison: {result['comparison']}")

    return result


#%% Main Pipeline
if __name__ == "__main__":
    year_start = CONFIG["year_start"]
    year_end = CONFIG["year_end"]
    years = list(range(year_start, year_end + 1))
    download_ws = CONFIG["download_wind_speed"]
    stop_on_error = CONFIG.get("stop_on_error", False)

    print(f"{'='*60}")
    print(f"  NYS Wind Power Pipeline")
    print(f"  Processing years: {year_start} - {year_end} ({len(years)} years)")
    print(f"  Download wind speed: {download_ws}")
    print(f"{'='*60}")

    results = []
    failed_years = []

    for year in years:
        try:
            result = run_pipeline_for_year(year, download_wind_speed=download_ws)
            results.append(result)
        except Exception as e:
            print(f"\n  ERROR processing year {year}: {e}")
            failed_years.append((year, str(e)))
            if stop_on_error:
                print("  stop_on_error=True, halting pipeline.")
                break

    # --- Multi-Year Summary ---
    print(f"\n{'='*60}")
    print(f"  PIPELINE SUMMARY")
    print(f"{'='*60}")
    print(f"  Years requested: {year_start}-{year_end}")
    print(f"  Completed: {len(results)}/{len(years)}")

    if results:
        print(f"\n  {'Year':<6} {'Generators':<12} {'Capacity (MW)':<16} {'Comparison'}")
        print(f"  {'-'*54}")
        for r in results:
            comp = 'Yes' if r.get('comparison') else 'No'
            print(f"  {r['year']:<6} {r['generators']:<12} {r['capacity']:<16.1f} {comp}")

    if failed_years:
        print(f"\n  Failed years:")
        for yr, err in failed_years:
            print(f"    {yr}: {err}")

    print(f"\n{'='*60}")
    print(f"  All done!")
    print(f"{'='*60}")
