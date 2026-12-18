# Shift Roster Excel Generator

This folder contains a Python program that converts employee master details and a monthly shift roster into a formatted Excel output.

## Files

- `shift_roster_program.py` – creates the sample input and processes Excel input.
- `sample_input_shift_roster.xlsx` – sample workbook containing `Employee_Master` and `Shift_Roster` sheets.
- `output_shift_roster.xlsx` – generated final workbook.

## Input format

### Employee_Master

Required columns:

- `EID`
- `Name`
- `MS Days`
- `AS Days`
- `NS Days`
- `Mandatory Holiday`
- `# of DP`

`Supervisor` is deliberately not included or copied to the output.

### Shift_Roster

- First column: `Name`
- Remaining column headers: date values such as `2026-10-01`
- Assignment values:
  - `B` – B Shift, 2 PM to 11 PM
  - `C` – C Shift, 4 PM to 1 AM
  - `G` – General Shift, 9 AM to 6 PM
  - `OFF` – Off
  - `L` – Leave
  - `H` – Holiday

## Generate and process

Create or recreate the sample files:

```powershell
& d:\369\.venv369\Scripts\python.exe d:\369\Shift_roaster_planning\shift_roster_program.py --create-sample
```

Process an existing workbook:

```powershell
& d:\369\.venv369\Scripts\python.exe d:\369\Shift_roaster_planning\shift_roster_program.py --input d:\369\Shift_roaster_planning\my_roster.xlsx --output d:\369\Shift_roaster_planning\my_roster_output.xlsx
```

If the month cannot be inferred from date headers, provide it explicitly:

```powershell
& d:\369\.venv369\Scripts\python.exe d:\369\Shift_roaster_planning\shift_roster_program.py --input d:\369\Shift_roaster_planning\my_roster.xlsx --output d:\369\Shift_roaster_planning\my_roster_output.xlsx --month 2026-10
```

The script detects sheets and header columns automatically. Employee master column names may use `EID` or `Employee ID` and `Name` or `Employee Name`. The roster must have a Name/Names column and date headers. A weekday row is ignored automatically.

## Output sheets

- `Employee_Master` – master details without Supervisor
- `Monthly_Roster` – employee-by-date roster in the format shown in the image
- `Daily_Assignment` – normalized one-row-per-assignment data
- `Shift_Summary` – number of assignments by shift type
- `Validation` – working, off, leave, and holiday counts
- `Invalid Entries` – only appears when invalid codes or date headers are found

## Streamlit Web Interface

Launch the browser application:

```powershell
cd d:\369\Shift_roaster_planning
& d:\369\.venv369\Scripts\python.exe -m streamlit run app.py
```

Then:

1. Upload an `.xlsx` or `.xlsm` roster file.
2. Enter the month in `YYYY-MM` format if the date headers cannot be inferred.
3. Select **Process Excel**.
4. Preview the output sheets.
5. Select **Download Processed Excel**.

A sample input workbook can also be downloaded directly from the web interface.

## Deploy as a public, sign-in-free web app

Streamlit Community Cloud can provide private apps that require sign-in. To ensure the public URL works without users signing in, host this app on a public web service such as Render or Railway.

### Recommended: Render

1. Push this project folder to a private GitHub repository. The source code remains unavailable to users.
2. Open https://dashboard.render.com/ and create a new **Web Service**.
3. Connect the private GitHub repository.
4. Choose **Docker** as the runtime.
5. Use the included `Dockerfile` and `render.yaml`.
6. Deploy the service.

Render provides a public HTTPS URL similar to:

`https://shift-roster-excel.onrender.com`

Users open this URL directly. They do not create an account or sign in. They can upload Excel files and download processed Excel files.

### GitHub repository privacy

Use a private GitHub repository for the source code. Private repository access is separate from the public app URL. People visiting the app can use it without seeing or downloading the repository source.

### Alternative: Railway

Railway can also deploy the included Docker container and provide a public HTTPS link. It requires an owner account for deployment, but users of the resulting app do not need accounts.

## Output sheets

- `Employee_Master` – master details without Supervisor
- `Monthly_Roster` – employee-by-date roster in the format shown in the image
- `Daily_Assignment` – normalized one-row-per-assignment data
- `Shift_Summary` – number of assignments by shift type
- `Validation` – working, off, leave, and holiday counts
- `Invalid Entries` – only appears when invalid codes or date headers are found
