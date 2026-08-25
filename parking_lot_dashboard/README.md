# Parking Lot Survey Dashboard

Ready-to-run Streamlit package. Vehicle Age is calculated as `2026 - Purchase year`. Fuel uses `ARAI_Fuel_Type`; vehicle category uses `ARAI_Type`.

## Windows
Double-click `run_windows.bat`, or run:
```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Linux/macOS
```bash
chmod +x run_linux_mac.sh
./run_linux_mac.sh
```

Open `http://localhost:8501`, upload the survey CSV/Excel file, and use the sidebar filters. The `data` folder contains a sample header template.
