CIP Monthly Schedule Data Cleansing Project

1. In Command Prompt, type exactly: activate
   Check that (venv_py312) appears at the beginning of the prompt.
2. In File Explorer, unzip cip_monthly_schedule_data_cleansing_project.zip into C:\pythonproject\app.
3. In Command Prompt, type: cd /d C:\pythonproject\app
4. In Command Prompt, type: python -m pip install -r requirements.txt
5. In Command Prompt, type: python -m streamlit run app.py
6. Open the local URL shown in Command Prompt in your browser.
7. Select October 2026 to test the October sample files, then upload File 1, File 2 and File 3.
8. Review the previews and click Cleanse, consolidate and generate schedules.
9. Resolve any displayed matching warnings before downloading the Excel workbook.

The HQ Report is a layout reference only. Do not upload it for transaction consolidation.
The generated workbook has CIP Schedule and HQ Report worksheets.
Beginning balance, transfers, cost adjustments, ending balance, and HQ-only fields remain blank until supported source data and accounting rules are available.
Financial classification uses File 1 Doc Type: Cost Management = Additions ($); Spreadsheet = Accruals ($). Other Doc Type values are flagged for review.
