#!/usr/bin/env python3
"""
Simple Cover Letter App
- Prompts for company name and job description
- Copies a Word (.docx) template into a new folder named YYYYMMDD_CompanyName under
    C:/Users/mattm/OneDrive/JobSearch_2025/applications/
- Replaces placeholders {{COMPANY}} and {{JOB_DESC}} in the .docx if present (requires python-docx)
- If python-docx or placeholders are not present, it still copies the template and writes a job_description.txt

Usage:
    - Install dependencies: pip install -r requirements.txt
    - Run: python app.py

"""
import os
import re
import shutil
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox

# try to import python-docx (optional)
try:
    import docx
except Exception:
    docx = None

DEFAULT_APPLICATIONS_DIR = r"C:\Users\mattm\OneDrive\JobSearch_2025\applications"
DEFAULT_TEMPLATE_START_DIR = DEFAULT_APPLICATIONS_DIR
DEFAULT_CONFIG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.txt")

def save_default_template(template_path):
    """Save the template path as default"""
    if template_path and os.path.isfile(template_path):
        try:
            with open(DEFAULT_CONFIG_FILE, "w") as f:
                f.write(template_path)
            messagebox.showinfo("Success", "Default template saved successfully!")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save default template: {e}")
    else:
        messagebox.showerror("Error", "Please select a valid template file first.")

def load_default_template():
    """Load the default template path if it exists"""
    try:
        if os.path.isfile(DEFAULT_CONFIG_FILE):
            with open(DEFAULT_CONFIG_FILE, "r") as f:
                path = f.read().strip()
                if os.path.isfile(path):
                    return path
    except Exception:
        pass
    return ""


def sanitize_company(name: str) -> str:
    # remove surrounding whitespace and unsafe chars, keep alphanum, dash, underscore
    s = name.strip()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[^A-Za-z0-9_-]", "", s)
    return s[:100] if s else "Company"


def replace_placeholders(src_path: str, replacements: dict, dest_path: str):
    """Replace placeholders in a .docx using python-docx. Returns (ok, message)."""
    if docx is None:
        return False, "python-docx not installed"
    try:
        document = docx.Document(src_path)
    except Exception as e:
        return False, f"Failed to read docx: {e}"

    # Replace in paragraphs
    for p in document.paragraphs:
        text = p.text
        new_text = text
        for key, val in replacements.items():
            if key in new_text:
                new_text = new_text.replace(key, val)
        if new_text != text:
            # this will wipe run-level formatting for this paragraph — acceptable for simple templates
            p.text = new_text

    # Replace in tables
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                text = cell.text
                new_text = text
                for key, val in replacements.items():
                    if key in new_text:
                        new_text = new_text.replace(key, val)
                if new_text != text:
                    cell.text = new_text

    try:
        document.save(dest_path)
        return True, None
    except Exception as e:
        return False, f"Failed to save modified docx: {e}"


def create_application(company: str, jobdesc: str, template_path: str):
    if not company:
        return False, "Company name is required"
    company_s = sanitize_company(company)
    date_str = datetime.date.today().strftime("%Y%m%d")
    folder_name = f"{date_str}_{company_s}"
    dest_root = os.path.join(DEFAULT_APPLICATIONS_DIR, folder_name)
    os.makedirs(dest_root, exist_ok=True)

    if not template_path or not os.path.isfile(template_path):
        return False, "Template file not found. Please choose a valid .docx template.", None, None

    dest_docx = os.path.join(dest_root, f"CL_{company_s}.docx")

    # prepare replacements including legacy {{...}} and specific bracket placeholders
    human_date = datetime.date.today().strftime("%B %d, %Y")  # e.g. September 26, 2025
    replacements = {
        "{{COMPANY}}": company,
        "{{JOB_DESC}}": jobdesc,
        "[Paste Date]": human_date,
        "[Paste AI tailored cover letter paragraph text]": jobdesc,
    }

    ok, msg = replace_placeholders(template_path, replacements, dest_docx)
    if ok:
        # also write a simple metadata file with the job description
        with open(os.path.join(dest_root, "job_description.txt"), "w", encoding="utf-8") as f:
            f.write(f"Company: {company}\n\n")
            f.write("Job description:\n")
            f.write(jobdesc)
        return True, "Created application and replaced placeholders in the cover letter.", dest_docx, dest_root
    else:
        # fallback: copy template and write metadata
        try:
            shutil.copy2(template_path, dest_docx)
            with open(os.path.join(dest_root, "job_description.txt"), "w", encoding="utf-8") as f:
                f.write(f"Company: {company}\n\n")
                f.write("Job description:\n")
                f.write(jobdesc)
            return True, "Template copied and job details written (placeholder replacement not performed).", dest_docx, dest_root
        except Exception as e:
            return False, f"Failed to copy template: {e}", None, None


# ----------------- GUI -----------------

def choose_template(var):
    path = filedialog.askopenfilename(title="Select cover letter template (.docx)",
                                      initialdir=DEFAULT_TEMPLATE_START_DIR,
                                      filetypes=[("Word documents", "*.docx"), ("All files", "*")])
    if path:
        var.set(path)


def on_create(company_var, job_text, template_var, status_label, open_doc_btn, open_folder_btn):
    company = company_var.get().strip()
    jobdesc = job_text.get("1.0", tk.END).strip()
    template = template_var.get().strip()
    ok, msg, dest_docx, dest_root = create_application(company, jobdesc, template)
    status_label.config(text=msg)
    if ok:
        messagebox.showinfo("Success", msg)
        # enable open buttons
        if dest_docx:
            open_doc_btn.config(state=tk.NORMAL, command=lambda: os.startfile(dest_docx))
        if dest_root:
            open_folder_btn.config(state=tk.NORMAL, command=lambda: os.startfile(dest_root))
    else:
        messagebox.showerror("Error", msg)


def build_gui():
    root = tk.Tk()
    root.title("Cover Letter Creator")
    root.geometry("720x560")

    frame = tk.Frame(root, padx=12, pady=12)
    frame.pack(fill=tk.BOTH, expand=True)

    # Load default template if it exists
    default_template = load_default_template()

    tk.Label(frame, text="Company name:").grid(row=0, column=0, sticky=tk.W)
    company_var = tk.StringVar()
    tk.Entry(frame, textvariable=company_var, width=60).grid(row=0, column=1, sticky=tk.W)

    tk.Label(frame, text="Cover Letter Template (.docx):").grid(row=1, column=0, sticky=tk.W)
    template_var = tk.StringVar(value=default_template)
    template_entry = tk.Entry(frame, textvariable=template_var, width=60)
    template_entry.grid(row=1, column=1, sticky=tk.W)
    tk.Button(frame, text="Choose...", command=lambda: choose_template(template_var)).grid(row=1, column=2, sticky=tk.W)
    tk.Button(frame, text="Set as Default", command=lambda: save_default_template(template_var.get())).grid(row=1, column=3, sticky=tk.W)

    tk.Label(frame, text="Paste your AI cover letter text:").grid(row=2, column=0, sticky=tk.NW, pady=(8,0))
    job_text = tk.Text(frame, width=80, height=20)
    job_text.grid(row=2, column=1, columnspan=2, pady=(8,0))

    status_label = tk.Label(frame, text="", fg="green")
    status_label.grid(row=3, column=1, sticky=tk.W, pady=(8,0))

    create_btn = tk.Button(frame, text="Create Cover Letter", width=20,
                           command=lambda: on_create(company_var, job_text, template_var, status_label, open_doc_btn, open_folder_btn))
    create_btn.grid(row=4, column=1, sticky=tk.W, pady=(12,0))

    note = tk.Label(frame, text="Note: Template can include placeholders {{COMPANY}} and {{JOB_DESC}} or the bracketed tokens [Paste Date] and [Paste AI tailored cover letter paragraph text].")
    note.grid(row=5, column=1, columnspan=2, sticky=tk.W, pady=(12,0))

    # Open document / folder buttons (disabled until creation succeeds)
    open_doc_btn = tk.Button(frame, text="📄 Open Document", state=tk.DISABLED)
    open_folder_btn = tk.Button(frame, text="📁 Open Folder", state=tk.DISABLED)
    open_doc_btn.grid(row=6, column=1, sticky=tk.W, pady=(12,0))
    open_folder_btn.grid(row=6, column=2, sticky=tk.W, pady=(12,0))

    root.mainloop()


if __name__ == '__main__':
    build_gui()
