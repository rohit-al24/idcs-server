<<<<<<< HEAD
# Python Academic Calendar Upload API

This is a small FastAPI service that implements:

- `POST /upload-academic-calendar` to parse an Excel (.xlsx) file into calendar events
- `POST /upload-cdap` to parse the CDAP/CDP Excel section (headers rows 11–12, columns A–AG, data rows 13–61)

## Setup (Windows)

```powershell
# from repo root
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r server_py\requirements.txt
```

## Run

```powershell
python -m uvicorn server_py.app:app --host 0.0.0.0 --port 7889 --reload
```

Health check:

```powershell
curl.exe http://localhost:7889/health
```

Upload test (raw binary body, matches frontend behavior):

```powershell
curl.exe -i -X POST "http://localhost:7889/upload-academic-calendar" -H "Content-Type: application/octet-stream" --data-binary "@C:\path\to\academic-calendar.xlsx"
```

## Notes

- The parser tries to find a header row containing a "Date" column, but will also fall back to scanning columns for date-like values.
- Response shape matches the frontend expectation: `{ success, events, errors, message }` and errors are returned as `{ error: "..." }`.
=======
# idcs-server
>>>>>>> 09769bb68a6d10e7c5f1934a4b0546204d3b89db
