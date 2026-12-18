# Shift Roster Excel Processor

This project processes an employee master and a monthly shift roster into a formatted Excel workbook.

## Input

Download the [input Excel template](./shift_roster_input_template.xlsx) and replace the example employee names, IDs, and roster values.

The input workbook must contain:

- An employee master sheet with `EID` and `Name` columns.
- A roster sheet whose first column is `Name` and whose remaining headers are dates.

The template also includes a `Shift_Codes` sheet listing every supported code and its IST timing.

Optional employee master columns are `MS Days`, `AS Days`, `NS Days`, `Mandatory Holiday`, and `# of DP`.
The `Supervisor` column is ignored.

## Shift codes and IST timings

Use one of these codes in roster date cells:

| Code | Shift | IST timing |
| --- | --- | --- |
| `A` | A Shift - Morning | 6:00 AM - 2:00 PM |
| `B` | B Shift - Afternoon | 2:00 PM - 10:00 PM |
| `C` | C Shift - Night | 10:00 PM - 6:00 AM |
| `EM` | Early Morning Shift | 5:00 AM - 2:00 PM |
| `M6` | Morning Shift | 6:00 AM - 3:00 PM |
| `M7` | Morning Shift | 7:00 AM - 4:00 PM |
| `EG` | Early General Shift | 8:00 AM - 5:00 PM |
| `G` | General Shift | 9:00 AM - 6:00 PM |
| `G930` | General Shift | 9:30 AM - 6:30 PM |
| `LG` | Late General Shift | 10:00 AM - 7:00 PM |
| `M11` | Mid Shift | 11:00 AM - 8:00 PM |
| `M12` | Mid Shift | 12:00 PM - 9:00 PM |
| `A1` | Afternoon Shift | 1:00 PM - 10:00 PM |
| `A2` | Afternoon Shift | 2:00 PM - 11:00 PM |
| `LA` | Late Afternoon Shift | 3:00 PM - 12:00 AM |
| `E4` | Evening Shift | 4:00 PM - 1:00 AM |
| `E5` | Evening Shift | 5:00 PM - 2:00 AM |
| `US530` | US Shift | 5:30 PM - 2:30 AM |
| `US630` | US Shift | 6:30 PM - 3:30 AM |
| `USC730` | US Central Shift | 7:30 PM - 4:30 AM |
| `USC630` | US Central Shift | 6:30 PM - 3:30 AM |
| `USM830` | US Mountain Shift | 8:30 PM - 5:30 AM |
| `USM730` | US Mountain Shift | 7:30 PM - 4:30 AM |
| `USW930` | US West Coast Shift | 9:30 PM - 6:30 AM |
| `USW830` | US West Coast Shift | 8:30 PM - 5:30 AM |
| `N7` | Night Shift | 7:00 PM - 4:00 AM |
| `N8` | Night Shift | 8:00 PM - 5:00 AM |
| `N9` | Night Shift | 9:00 PM - 6:00 AM |
| `GV10` | Graveyard Shift | 10:00 PM - 7:00 AM |
| `GV11` | Graveyard Shift | 11:00 PM - 8:00 AM |

The processor also accepts exact shift names, exact timing strings, and region names such as `India`, `Australia`, `APAC`, `EMEA`, `UK`, `US East Coast EST`, `US Central CST`, `US Mountain MST`, and `US West Coast PST`.

Use `OFF`, `L`, or `H` for off, leave, and holiday. Blank roster cells are treated as `OFF`.

## Command line

Process an existing workbook:

```bash
python shift_roster_program.py --input input.xlsx --output processed.xlsx
```

When date headers contain only day numbers, provide the month:

```bash
python shift_roster_program.py --input input.xlsx --output processed.xlsx --month 2026-10
```

The `--input` argument is required.

## Streamlit app

```bash
python -m streamlit run app.py
```

Upload an `.xlsx` or `.xlsm` workbook, optionally provide its month in `YYYY-MM` format, and select **Process Excel**.

## Output sheets

- `Employee_Master`
- `Monthly_Roster`
- `Daily_Assignment`
- `Shift_Summary`
- `Validation`
- `Invalid Entries` when invalid roster values are found
