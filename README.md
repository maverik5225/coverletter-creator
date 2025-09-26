Cover Letter Creator
=====================

This small Python GUI app helps you create a new job application folder using a Word template.

Features
- Prompts for company name and job description.
- Copies a Word template into a new folder named YYYYMMDD_CompanyName under
  C:\\Users\\mattm\\OneDrive\\JobSearch_2025\\applications\\
- Replaces placeholders {{COMPANY}} and {{JOB_DESC}} in the .docx if present (requires python-docx).
- If placeholders aren't present or python-docx is not installed, the template will still be copied and a job_description.txt will be written.

Files
- app.py: the GUI application.
- requirements.txt: Python dependencies.

Quick start (PowerShell)

```powershell
cd path\to\image-generation-prompt-extension\coverletter_generator
python -m venv venv
# activate venv (PowerShell)
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
# Cover Letter Creator

A small Python GUI app that creates a dated job application folder and copies a Word cover-letter template into it.

Features
- Prompt for company name (short string) and job description (long text).
- Copy a Word `.docx` template into a new folder named `YYYYMMDD_CompanyName` under your applications directory.
- Replace placeholders `{{COMPANY}}` and `{{JOB_DESC}}` inside the `.docx` when `python-docx` is installed.
- Always writes a `job_description.txt` with the provided job description.

Default locations
- Applications destination: C:/Users/mattm/OneDrive/JobSearch_2025/applications/

Files
- `app.py` — the GUI application.
- `requirements.txt` — Python dependencies (`python-docx` for placeholder replacement).

Quick start (PowerShell)

```powershell
cd 'C:\Users\mattm\OneDrive\projects\coverletter_generator'
python -m venv venv
# activate venv (PowerShell)
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
python app.py
```

How it works
- Choose your `.docx` template when prompted (it can be anywhere on disk). The app will create a folder like `20250926_AutonomizeAI` and copy the template into it as `CL_AutonomizeAI.docx`.
- If your template contains the exact strings `{{COMPANY}}` and/or `{{JOB_DESC}}` they will be replaced with the values you enter. Note that `python-docx` replaces text at the paragraph/cell level and may flatten some run-level formatting.

Troubleshooting
- Unicode escape / docstring error: If you see a SyntaxError mentioning a `\U` or `unicodeescape` in `app.py`, it usually means a Windows path with backslashes was present inside a Python string literal. This project was updated to use forward slashes in the module docstring to avoid that. No action needed if you have the latest `app.py`.
- Template not found: Choose a valid `.docx` file when using the GUI.
- Placeholder replacement not performed: Make sure `python-docx` is installed (`pip install python-docx`). The app will still copy the template and create `job_description.txt` even without `python-docx`.

Customization
- To change the default applications directory, edit `DEFAULT_APPLICATIONS_DIR` at the top of `app.py`.

Next steps
- If you want a small browser-based UI instead (Chrome side-panel), I can convert this into a lightweight web app + small local runner. Reply with which option you prefer.

