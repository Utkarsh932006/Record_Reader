# Record Reader

Generates the monthly Haier Uptime & Utilization Report by correlating raw NOC event logs (`haier isp <month>.xlsx`) and Firewall logs (`haier firewall <month>.xlsx`).

## Output Structure

The generated workbook matches the exact formatting of the Haier Uptime Report:

1. **`Uptime & Sr details`**: Circuit master summary rows (SLA %, duration, SI number) with incident detail rows in peach highlight (`#FFFCE4D6`) and auto-filters.
2. **`Power Issue`**: Summary table of customer-end power outages with total SR count.
3. **`Inventory`**: Circuit inventory master list with bandwidth, media, address, and city.

## Usage

Run with default auto-discovery (scans `Docs/` for input files):

```
On Windows, You can double click on the main.py file or the run.bat file to execute this program
```

Or using python's builtin module caller

```bash
python -m record_reader
```

Or specify custom file paths:

```bash
python -m record_reader --isp "Docs/Haier ISP Oct.xlsx" --firewall "Docs/Haier Firewall Oct.xlsx" -o "Docs/Haier_Uptime_Report_Generated.xlsx"
```

## Running Tests

```bash
python -m unittest discover tests
```
