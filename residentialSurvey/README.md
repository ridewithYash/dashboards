# ARAI Household Fuel Survey Analytics Dashboard

GitHub and Streamlit Community Cloud deployment package for the supplied `residentialSurvey.py` dashboard.

## Expected workbook columns

- District
- Sr.No
- Sector_Category
- Latitude
- Longitude
- Type_of_house
- No_of_Family_Numbers
- Fuel_Type
- LPG (Kg/Month)
- Wood (Kg/Month)
- Coal (Kg/Month)
- Kerosene (Kg/Month)
- PNG (Kg/Month)
- Type_of_Transport_Used
- Daily_Distance_travelled
- Annual_Family_Income
- AP_Source

## Run locally

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# Linux/macOS: source .venv/bin/activate
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Deploy on Streamlit Community Cloud

1. Upload all files in this folder to a GitHub repository.
2. Go to https://share.streamlit.io and sign in with GitHub.
3. Select the repository and `main` branch.
4. Set the main file path to `app.py`.
5. Click Deploy.

The survey workbook is uploaded at runtime and is not included in this repository.
