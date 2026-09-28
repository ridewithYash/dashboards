# EFD Emission Analytics

A Streamlit dashboard for Emission Factor Development analytics. It parses uploaded Excel workbooks, standardizes vehicle and fuel metadata, supports Quartz and Teflon media-aware comparisons, calculates PM composition, and exports detailed audit data.

## Main features

- Upload one or more `.xlsx` or `.xlsm` workbooks
- Parse vehicle sheets such as `V13`, `V16`, or `V73`
- Review standardized vehicle type, fuel type, and BS norm mappings
- Compare Mass Emission, FTIR, and laboratory/speciation data
- Calculate PM composition using Teflon loading and component mass logic
- Export charts, CSV summaries, and detailed Excel audit packages

## Repository files

- `app.py`: Recommended Streamlit entry point
- `EFD_Dashboard_final_Comparative_Detailed_Export_Fixed.py`: Original descriptive filename
- `requirements.txt`: Python dependencies
- `.gitignore`: Excludes environments, caches, secrets, and local data files

## Local setup

```bash
python -m venv .venv
```

### Windows PowerShell

```powershell
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
streamlit run app.py
```

### Linux or macOS

```bash
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## Upload to GitHub

Create an empty GitHub repository, extract this package, open a terminal in the extracted folder, and run:

```bash
git init
git add .
git commit -m "Initial EFD dashboard repository"
git branch -M main
git remote add origin https://github.com/YOUR-USERNAME/YOUR-REPOSITORY.git
git push -u origin main
```

## Data handling

Workbook and CSV files are ignored by default to reduce the risk of committing test data. Review `.gitignore` if sample data is intended to be public.

## Note

The dashboard embeds an externally hosted Sketchfab model. Internet access may be required for that visual, while the workbook-processing logic runs locally.
