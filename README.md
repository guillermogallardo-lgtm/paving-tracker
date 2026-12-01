# Paving Project Tracker (CE 236 Term Project #2)

Virtual project manager for a paving superintendent: logs daily reports, projects the finish date,
checks a deadline, and compares recovery plans (baseline, overtime, added crew, both).

## Files
- `app.py` - Streamlit screen (inputs, charts, plan comparison, exports)
- `calc.py` - all calculations, checks and Excel writers (no Streamlit code)
- `test_checks.py` - automated checks
- `sample_clean_10days.xlsx` - sample input (synthetic data, one sheet per day, plus a Notes sheet)
- `requirements.txt`

## Install and run in PyCharm
1. File > Open the project folder. Create a virtual environment when PyCharm asks (Python 3.10+).
2. Open the Terminal tab at the bottom of PyCharm and run: `pip install -r requirements.txt`
3. Launch the app: `streamlit run app.py` (a browser tab opens).
4. Load data: expand "Upload a filled input template (.xlsx)", choose `sample_clean_10days.xlsx`,
   click "Import all". Set "Project total lane miles" in the sidebar above the miles completed.
5. Enter a deadline under "Deadline check", then use "Compare plans".

## Run the tests
In the Terminal: `python -m pytest test_checks.py -q`

