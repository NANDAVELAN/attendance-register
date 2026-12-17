# Attendance Register

My first project, from December 2022: a desktop app that takes daily attendance for a class and saves it to Excel.

## What it does

- Loads the class list (roll number, UID, name) from a MySQL table.
- Shows it in a full-screen table. Click a cell in today's column and type `p` or `a` for Present or Absent. The arrow keys and Enter move between students.
- **Save** (or Ctrl+S) adds today's column to `attendance12d.xlsx`, then resizes the columns through Excel.
- Warns you if you close the window with unsaved changes.

Built with Python, Tkinter, MySQL, pandas and pywin32.

## Run it

It needs Windows, because it uses Excel through pywin32, plus Excel itself and a MySQL server.

```bash
pip install -r requirements.txt
mysql -u root -p < schema.sql
```

Set the database password, then start the app:

```powershell
$env:DB_PASSWORD = "your-mysql-password"
python attendance_register.py
```

`DB_HOST`, `DB_USER` and `DB_NAME` can be set the same way. They default to `localhost`, `root` and `d85`.

## Notes

- The real class list and attendance sheet are not included. `schema.sql` adds three made-up students.
- Changes from the original version: the password comes from an environment variable instead of the code, the Excel path works on any computer, and a typo that crashed the close dialog is fixed.
