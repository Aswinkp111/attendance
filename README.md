# StudentTrack

StudentTrack is the main student and attendance system. The existing Excel workbook is used only once to create the initial database; all future updates are made inside StudentTrack, which creates downloadable Excel reports when needed.

## Import the latest workbook

Set `IMPORT_EXCEL_PATH` in `.env` to the latest workbook path. The app imports it automatically only when the database is empty. After that, use StudentTrack—not Excel—to manage records.

## Access rules

- **Teacher:** update progress and attendance for students who already exist.
- **Admin:** all teacher abilities plus add new students.

## Run locally

1. Create a virtual environment and install requirements: `py -m venv .venv` then `.\.venv\Scripts\pip install -r requirements.txt`
2. Copy `.env.example` to `.env`, set `IMPORT_EXCEL_PATH`, and choose secure passwords.
3. Run `py app.py`, then open `http://127.0.0.1:5000`.

If passwords are not configured, only for local testing the defaults are `admin123` and `teacher123`. Change them before using the app with real student data.
