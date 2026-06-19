# Validating Wind Power Forecasts Against NYISO Actual Generation: A Multi-Year Analysis for New York State

This pipeline models hourly wind power generation for land-based wind (LBW) farms in New York State and compares the results against actual NYISO wind production data.

## Overview

Real hourly wind generation data is obtained from the NYISO. To build a forecasting model, hourly wind speed measurements at 50 m height are downloaded from the NASA POWER API for 7 airport weather stations across New York State. These wind speeds are extrapolated to turbine hub height and converted to power output using a wind-speed-to-power generation ratio curve. The generator fleet for each year is extracted from the NYISO Gold Book.

The pipeline produces **two forecast versions**:

- **Without RMSE adjustment** — Direct conversion of measured wind speed to power. 
- **With RMSE adjustment** — Applies a station-specific wind speed bias derived from the DNV resource validation study to simulate day-ahead forecast uncertainty. 

## Methodology

### Wind Speed Extrapolation

Wind speed at hub height (100 m) is estimated from the 50 m measurement using the power law:

```
WS_100m = WS_50m x (H_hub / H_meas) ^ alpha
```

where `H_hub = 100 m`, `H_meas = 50 m`, and `alpha = 0.32` (wind shear exponent).

### RMSE Bias Adjustment

Station-specific RMSE values from the DNV wind resource validation (Table 3-4) are applied as a bias adjustment to simulate forecast error:

```
WS_adjusted = WS_100m + RMSE    if WS_100m < 4 m/s
WS_adjusted = WS_100m - RMSE    if WS_100m >= 4 m/s
```

| Station | IATA | RMSE (m/s) |
|---------|------|------------|
| Watertown International Airport | ART | 0.5 |
| Greater Rochester International Airport | ROC | 0.6 |
| Elmira/Corning Regional Airport | ELM | 0.5 |
| Syracuse Hancock International Airport | SYR | 0.4 |
| Chautauqua County-Jamestown Airport | JHW | 0.5 |
| Buffalo Niagara International Airport | BUF | 0.6 |
| Plattsburgh International Airport | PBG | 0.4 |

### Wind Speed to Power Conversion

Wind speed is mapped to a generation ratio (0.0 to 1.0) using a piecewise lookup curve (see `generation ratio.csv`). Hourly power output for each generator is:

```
P(t) = generation_ratio(WS(t)) x Capacity_MW
```

## Folder Structure

```
.
├── nys_wind_pipeline.py              # Main pipeline script
├── landbasedwind.py                  # Original 2023 baseline script
├── generation ratio.csv              # Wind speed to power lookup table
├── GoldBook/
│   ├── YYYY-NYCA-Generators.xlsx     # NYISO Gold Book files (2020-2026)
│   └── NYCAYYYYLBWgenerator.csv      # Extracted LBW generator lists
├── windspeed/
│   └── YYYY/                         # Hourly WS50M data per airport per year
├── windpower/
│   ├── actual/                       # NYISO hourly wind production XLSX
│   ├── forecast/                     # Model output CSVs
│   │   ├── YYYY_forecasted_with_RMSE_adjustment.csv
│   │   └── YYYY_forecasted_without_RMSE_adjustment.csv
│   └── YYYY_comparison.xlsx          # Comparison: model vs NYISO actual
```

## Configuration

Edit the `CONFIG` block at the top of `nys_wind_pipeline.py`:

```python
CONFIG = {
    "year_start": 2020,
    "year_end": 2025,
    "download_wind_speed": True,
    "stop_on_error": False,
}
```

Set `download_wind_speed` to `False` to reuse existing wind speed data in `windspeed/{year}/`.

## Data Acknowledgment

**NASA POWER:** The data was obtained from the National Aeronautics and Space Administration (NASA) Langley Research Center's Prediction Of Worldwide Energy Resources (POWER) project funded through the NASA Earth Science Division. The data was obtained from the POWER Project's Hourly 2.0 API on 2025/06/19. Parameters used: `WS50M` (wind speed at 50 m), community `RE` (Renewable Energy), temporal resolution: hourly, time standard: UTC.

**NYISO:** Actual hourly wind generation data was obtained from the New York Independent System Operator (NYISO). Generator fleet data (unit name, PTID, capacity, fuel type) was extracted from the NYISO Gold Book (Load & Capacity Data Report), published annually. Hourly wind production data was obtained from NYISO Power Trends reports.

## References

1. DNV, "Land-Based Wind and Solar Resource Assessment for NYISO," Document No. 10430908, 2023. Available: [NYISO Documents](https://www.nyiso.com/documents/20142/41314645/06_10430908%20DNV%20LBW%20and%20Solar%20Presentation%20for%20NYISO.pdf)

2. NYISO, "Gold Book - Load & Capacity Data," published annually. Available: [https://www.nyiso.com/gold-book-resources](https://www.nyiso.com/gold-book-resources)

3. NASA Langley Research Center, "POWER - Prediction Of Worldwide Energy Resources," Hourly 2.0 API, Data Access Viewer. Available: [https://power.larc.nasa.gov/data-access-viewer/](https://power.larc.nasa.gov/data-access-viewer/). 

4. NYISO, "Power Trends - Wind Generation Data." Available: [https://www.nyiso.com/power-trends](https://www.nyiso.com/power-trends)
