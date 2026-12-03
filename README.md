# Record Reader

Generates the monthly Haier Uptime & Utilization Report by correlating NOC ISP event logs (`Haier ISP <month>.xlsx`) and
firewall logs (`Haier Firewall <month>.xlsx`). The report template supplies the layout; the location, ISP, and
circuit-ID registry is embedded in `src/record_reader/circuit_mapping.py`.

## Output Structure

The generated workbook follows the two-sheet `Haier_Uptime & Utilization Nov-26.xlsx` format:

1. **`Uptime & Sr details`**: One row per location/ISP circuit, with circuit IDs stored as text, outage attribution,
   duration, and Excel formulas for uptime and SLA status. The reporting month comes from the
   `Haier ISP <month_name>.xlsx` filename, and uptime uses that month's total minutes (including leap-year February).
2. **`Location SLA Summary`**: One row per location, with Excel formulas selecting the ISP circuit with the least
   outage duration (the best uptime). A location is considered functional when either of its links is available.

The summary formulas use standard Excel functions. Excel calculates and displays formula results when the workbook is
opened.

## Usage

Run with default auto-discovery (scans `Docs/` for input files and the new-format report template):

```
On Windows, You can double click on the main.py file or the run.bat file to execute this program
```

Or using python's builtin module caller

```bash
python -m record_reader
```

Or specify custom file paths:

```bash
python -m record_reader --isp "Docs/Haier ISP Nov.xlsx" --firewall "Docs/Haier Firewall Nov.xlsx" --template "Docs/Haier_Uptime & Utilization Nov-26.xlsx" -o "Docs/Haier_Uptime_Report_Generated.xlsx"
```

## Running Tests

```bash
python -m unittest discover tests
```
