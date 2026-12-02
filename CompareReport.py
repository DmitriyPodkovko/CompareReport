import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import re
import warnings

warnings.filterwarnings("ignore", category=UserWarning)

# --- Setup logging ---
log_file = open("trace.log", "w", encoding="utf-8")

def log(message: str):
    """Log to console, trace.log file, and GUI"""
    print(message)
    log_file.write(message + "\n")
    log_file.flush()
    if log_text_widget:  # if GUI created
        log_text_widget.insert(tk.END, message + "\n")
        log_text_widget.see(tk.END)


def load_clean_xls(file):
    raw = pd.read_excel(file, header=None)
    header_row = None
    for i, row in raw.iterrows():
        row_str = row.tolist()
        # Convert each value to a string
        if any(re.match(r'^380\d{7,9}$', str(x)) for x in row_str) or \
           any(re.match(r'^\d{4}-\d{2}-\d{2}', str(x)) for x in row_str) or \
           any(re.match(r'^\d{2}\.\d{2}\.\d{4}', str(x)) for x in row_str):
            header_row = i - 1
            log(f"INFO: Data row found at {i}, using {header_row} as header")
            break
    if header_row is None:
        log("WARNING: Could not find data row, reading file as-is")
        return pd.read_excel(file)
    df = pd.read_excel(file, skiprows=header_row)
    log(f"INFO: Header set from row {header_row}, skipped {header_row} rows")
    return df


def check_files(csv_file, xls_file):
    df_csv = pd.read_csv(csv_file)
    df_xls = load_clean_xls(xls_file)

    # Keywords for text search
    keywords1 = ["SKP", "ORS", "KRS", "KKU"]
    keywords2 = ["slid", "sudd"]

    # --- Automatic column detection ---
    def is_phone_column(series):
        return series.astype(str).str.match(r'^380\d{7,9}$').sum() > len(series) * 0.5

    def is_date_column_csv(series):
        nums = pd.to_numeric(series, errors="coerce")
        # Check that most values look like Unix timestamp (milliseconds)
        return (nums > 1e12).sum() > len(series) * 0.7

    def is_date_column_xls(series):
        # Check only regular dates (strings like yyyy-mm-dd, dd.mm.yyyy, dd/mm/yyyy, mm/dd/yyyy, etc.)
        cleaned = series.dropna().astype(str).str.strip()
        if len(cleaned) == 0:
            return False
        try:
            conv_dayfirst = pd.to_datetime(cleaned, errors="coerce", dayfirst=True)
            conv_monthfirst = pd.to_datetime(cleaned, errors="coerce", dayfirst=False)
            ratio_dayfirst = conv_dayfirst.notna().sum() / len(cleaned)
            ratio_monthfirst = conv_monthfirst.notna().sum() / len(cleaned)
            return max(ratio_dayfirst, ratio_monthfirst) > 0.5
        except Exception as e:
            log(f"WARNING: Date detection failed on column {series.name}: {e}")
            return False

    def find_column(df, check_func, label):
        for col in df.columns:
            try:
                if check_func(df[col]):
                    log(f"INFO: Found {label} column: {col}")
                    return col
            except Exception as e:
                log(f"WARNING: Error checking {label} in column {col}: {e}")
        log(f"WARNING: {label} column not found")
        return None

    # Detect phone and date columns
    phone_col_csv = find_column(df_csv, is_phone_column, "phone (CSV)")
    date_col_csv = find_column(df_csv, is_date_column_csv, "date (CSV)")
    phone_col_xls = find_column(df_xls, is_phone_column, "phone (XLS)")
    date_col_xls = find_column(df_xls, is_date_column_xls, "date (XLS)")

    log(f"CSV: phone = {phone_col_csv}, date = {date_col_csv}")
    log(f"XLS: phone = {phone_col_xls}, date = {date_col_xls}")

    if date_col_xls is None:
        log("ERROR: Could not detect date column in XLS")
        return "ERROR: Could not detect date column in XLS"

    # --- Normalize dates ---
    df_csv["date"] = pd.to_datetime(df_csv[date_col_csv], unit="ms", errors="coerce")
    df_csv["date_normalized"] = df_csv["date"].dt.date
    df_csv["date_original"] = df_csv[date_col_csv]
    log(f"INFO: CSV normalized {df_csv['date_normalized'].notna().sum()} dates")

    xls_cleaned = df_xls[date_col_xls].dropna().astype(str).str.strip()
    first_parts = xls_cleaned.str.extract(r'(\d{1,2})')[0]
    mode_first = first_parts.value_counts(normalize=True).max() if len(first_parts) else 0

    if mode_first >= 0.8:
        df_xls["date_normalized"] = pd.to_datetime(xls_cleaned, errors="coerce", dayfirst=False).dt.date
        log("INFO: XLS format assumed month-day-year")
    else:
        df_xls["date_normalized"] = pd.to_datetime(xls_cleaned, errors="coerce", dayfirst=True).dt.date
        log("INFO: XLS format assumed day-month-year")

    log(f"INFO: XLS normalized {df_xls['date_normalized'].notna().sum()} dates")

    # --- Comparison logic ---
    df_csv_unique = df_csv[[phone_col_csv, "date_normalized", "date", "date_original"]].drop_duplicates()
    differences = []
    for _, row in df_csv_unique.iterrows():
        phone = row[phone_col_csv]
        date_norm = row["date_normalized"]
        match = df_xls[(df_xls[phone_col_xls] == phone) & (df_xls["date_normalized"] == date_norm)]
        if match.empty:
            differences.append({"phone": phone, "date": row["date"], "date_original": row["date_original"]})

    result_messages = []
    if not differences:
        log("INFO: All phone numbers and dates match")
        result_messages.append("INFO: All phone numbers and dates match")
    else:
        log(f"WARNING: FOUND {len(differences)} DIFFERENCES, SAVED TO differences.csv")
        pd.DataFrame(differences).sort_values(by=["phone", "date"]).to_csv("differences.csv", index=False)
        result_messages.append(f"WARNING: FOUND {len(differences)} DIFFERENCES, SAVED TO differences.csv")

    # --- Keyword detection ---
    def find_keyword_column(df, keywords, label):
        for col in df.columns:
            if df[col].astype(str).apply(lambda x: any(k.lower() in str(x).lower() for k in keywords)).sum() > 0:
                log(f"INFO: Found {label} column: {col}")
                return col
        log(f"WARNING: {label} column not found")
        return None

    kw_col1 = find_keyword_column(df_xls, keywords1, "keywords1")
    kw_col2 = find_keyword_column(df_xls, keywords2, "keywords2")

    bad_rows = df_xls[(df_xls[kw_col1].isna()) |
                      (~df_xls[kw_col1].astype(str).apply(lambda x: any(k.lower() in str(x).lower() for k in keywords1))) |
                      (df_xls[kw_col2].isna()) |
                      (~df_xls[kw_col2].astype(str).apply(lambda x: any(k.lower() in str(x).lower() for k in keywords2)))]

    log(f"WARNING: FOUND {len(bad_rows)} ROWS WITHOUT KEYWORDS, SAVED TO missing_keywords.csv")
    bad_rows.to_csv("missing_keywords.csv", index=False)
    result_messages.append(f"WARNING: FOUND {len(bad_rows)} ROWS WITHOUT KEYWORDS, SAVED TO missing_keywords.csv")

    return "\n".join(result_messages)


# --- GUI ---
def run_program():
    csv_file = filedialog.askopenfilename(title="Select CSV file", filetypes=[("CSV files", "*.csv")])
    if not csv_file:
        return
    xls_file = filedialog.askopenfilename(title="Select XLS file", filetypes=[("Excel files", "*.xls *.xlsx")])
    if not xls_file:
        return

    result = check_files(csv_file, xls_file)
    messagebox.showinfo("Result", result)


root = tk.Tk()
root.title("Compare Reports")

# Center the window and set the size
window_width = 600
window_height = 400
screen_width = root.winfo_screenwidth()
screen_height = root.winfo_screenheight()
x = (screen_width // 2) - (window_width // 2)
y = (screen_height // 2) - (window_height // 2)
root.geometry(f"{window_width}x{window_height}+{x}+{y}")

# Start button
btn = tk.Button(root, text="Select files and run", command=run_program, font=("Arial", 12))
btn.pack(pady=10)

# Text field for log output
log_text_widget = tk.Text(root, wrap="word", font=("Consolas", 10))
log_text_widget.pack(expand=True, fill="both", padx=10, pady=10)

# Launching the GUI
root.mainloop()
log_file.close()

