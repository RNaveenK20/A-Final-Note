# With Gratitude

A farewell website built with Flask, HTML, CSS, and vanilla JavaScript. Visitors can read colleague messages, like them, and leave comments.

## Run locally

Use Python 3.10 or later (or another version supported by the installed Flask and openpyxl releases):

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python app.py
```

Open <http://127.0.0.1:5000/>. Run the app through Flask; do not open `templates/index.html` as a local file, because Flask renders its template links and routes.

The app creates `data/FarewellData.xlsx` automatically when needed. To create it before starting the app, run:

```powershell
python scripts/initialize_excel.py
```

## Colleague cards

Edit the `people` array in `static/js/app.js` to change names, personal messages, card order, or visibility. Keep the colleague names consistent with `KNOWN_NAMES` in `app.py` and `NAMES` in `scripts/initialize_excel.py`. The JavaScript `id` and `displayOrder` values currently follow the card order.

## Excel data

The workbook contains a `FarewellData` sheet with three columns: `Name`, `Like`, and `Comment`. It is ignored by Git so interaction data is not accidentally committed. The app creates it on first use and adds any missing roster names.

Each comment is stored as an additional row containing the colleague name, current like count, and `commenter name` plus message in the Comment cell. Like requests update the count on every row for that colleague. Keep all rows for a colleague when preserving comments.

To reset the live or local workbook, back it up first, then run this from the project directory with the project's Python environment active. It keeps one row per colleague, clears all comments, and resets likes to zero:

```bash
cp data/FarewellData.xlsx ~/FarewellData-before-cleanup-$(date +%Y%m%d-%H%M%S).xlsx
python - <<'PY'
from openpyxl import load_workbook
from scripts.initialize_excel import NAMES

path = "data/FarewellData.xlsx"
workbook = load_workbook(path)
sheet = workbook["FarewellData"]
for row_number, name in enumerate(NAMES, start=2):
    sheet.cell(row_number, 1).value = name
    sheet.cell(row_number, 2).value = 0
    sheet.cell(row_number, 3).value = None
if sheet.max_row > len(NAMES) + 1:
    sheet.delete_rows(len(NAMES) + 2, sheet.max_row - len(NAMES) - 1)
sheet.auto_filter.ref = f"A1:C{len(NAMES) + 1}"
sheet.freeze_panes = "A2"
workbook.save(path)
workbook.close()
PY
```

Do not edit the workbook in Excel while the web app is using it. The app uses an in-process lock, so deploy it with one web worker. Like prevention uses a browser-generated ID and in-memory server state; it is not authentication and resets on server restart or when browser storage is cleared.

## Deploy to PythonAnywhere

The repository is available at <https://github.com/RNaveenK20/A-Final-Note.git>. The deployment branch is `branchV1`.

1. In a PythonAnywhere Bash console, clone the branch:

   ```bash
   cd ~
   git clone -b branchV1 --single-branch https://github.com/RNaveenK20/A-Final-Note.git
   cd ~/A-Final-Note
   ```

2. Create a virtual environment using a Python version available on PythonAnywhere, and install dependencies. Use the same Python version for the web app and the virtual environment:

   ```bash
   mkvirtualenv --python=/usr/bin/python3.X farewell-env
   workon farewell-env
   pip install -r requirements.txt
   ```

   Replace `3.X` with the selected version.

3. In the PythonAnywhere **Web** tab, create a manually configured web app. Set its virtualenv to `/home/<username>/.virtualenvs/farewell-env`.

4. Replace the WSGI file contents with the following, updating the username if needed:

   ```python
   import sys

   project_path = "/home/<username>/A-Final-Note"
   if project_path not in sys.path:
       sys.path.insert(0, project_path)

   from app import app as application
   ```

5. Optionally map `/static/` to `/home/<username>/A-Final-Note/static`. Do not map or expose the `data/` directory.
6. Click **Reload** in the Web tab and open `https://<username>.pythonanywhere.com/`.

## Update the deployed code

Commit and push local changes to `branchV1`:

```bash
git add .
git commit -m "Describe the change"
git push origin branchV1
```

Then pull and reload on PythonAnywhere:

```bash
cd ~/A-Final-Note
git pull origin branchV1
```

If `requirements.txt` changed, activate `farewell-env` and run `pip install -r requirements.txt`. Then click **Reload** in the Web tab. The workbook is Git-ignored, so pulling code does not normally replace its saved interaction data.

## Dependencies

```text
Flask>=3.0,<4.0
openpyxl>=3.1,<4.0
```
