# Excel Statistical Dashboard

## Easiest Windows launch

Double-click `run_dashboard.bat`. It creates an isolated `.venv`, installs the required packages, and starts Streamlit.

## Manual launch

```powershell
cd L:\DeptData\AML\AML_DATA\Yash_Tayade\Activity_data_Dashboard
py -m pip install -r requirements.txt
py -m streamlit run app.py
```

Do not run `py app.py`. Streamlit applications must be launched with `streamlit run` or `py -m streamlit run`.

## Troubleshooting

- If PowerShell cannot find `streamlit`, use `py -m streamlit run app.py`.
- `.xlsx` uses `openpyxl`; legacy `.xls` uses `xlrd`.
- The app edits data in memory only. Download the result from the Export tab.
