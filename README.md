# Patatita GWV Postprocessor

Desktop tool (Tkinter) to post-process piezometer / groundwater-level simulation results. It combines observed and simulated time series and writes either a data "update" Excel file or a full Excel workbook with one native scatter chart per piezometer (Observed vs Simulated vs Sensor elevation).

## Features

- Generate the update data file or the full chart workbook from a model target file.
- Optional piezo info file (`Name`, `Piezo_name`, `Sensor_elevation`, `Zone`) to group, sort and split charts by zone.
- **Generate piezo info from target**: builds a piezo info file automatically from the target file.
- **Chart settings**: initial date, X axis date limits and major unit, Y axis label and font sizes.
- **Update file**: replaces only the `Data` sheet of an existing chart workbook, keeping its charts.
- **Help** window with a full explanation of the workflow.
- Paths and options are saved in `postprocessor_settings.json` and restored on the next run.

## Requirements

Python 3.12 and the packages in `requirements.txt`:

```
pip install -r requirements.txt
```

## Usage

```
python postprocessor_gui.py
```

## Building the executable

```
pip install pyinstaller
pyinstaller --noconfirm --onefile --windowed --name PatatitaPostprocessor postprocessor_gui.py
```

The executable is created in `dist/` and does not require Python to be installed.

## Repository layout

| Path | Content |
|---|---|
| `postprocessor_gui.py`, `postprocessor_core.py` | Current version (v25) |
| `versions/` | Previous versions (v5–v8, v14–v25) kept for reference |
| `notebooks/` | Original Jupyter notebook |
| `dist/` | Compiled executables (ignored by Git) |
