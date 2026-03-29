import pandas as pd
import os
import logging
from tkinter import Tk, filedialog, messagebox, Toplevel, Label
from datetime import datetime

root = Tk()
root.withdraw()

# --------------------------------
# Utilities
# --------------------------------

def is_file_open(filepath):
    try:
        with open(filepath, "a"):
            return False
    except PermissionError:
        return True

def pick_file(title, filetypes):
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askopenfilename(title=title, filetypes=filetypes)
    root.destroy()
    return path

def list_valid_sheets(filepath):
    """Return sheets starting with 'SNOW' and not equal to 'SUMMARY'."""
    xls = pd.ExcelFile(filepath)
    return [
        name for name in xls.sheet_names
        if name.upper().startswith("SNOW") and name.upper() != "SUMMARY"
    ]

def format_progress_message(main_message):
    return (
        f"{main_message}\n\n"
        "⚠️ Do not close this window until processing completes.\n"
        "✅ You can minimize it if you like."
    )

# --------------------------------
# Pick Files
# --------------------------------

filetypes_excel = [("Excel files", "*.xlsx *.xls *.xlsm")]

df1_path = pick_file("Select the MAIN data file (SMAX SNOW MP1)", filetypes_excel)
if not df1_path:
    messagebox.showerror("Cancelled", "No data file selected. Exiting.")
    exit()

df2_path = pick_file("Select the LOOKUP data file (SNOW Data Migration - PRODUCT NAMES)", filetypes_excel)
if not df2_path:
    messagebox.showerror("Cancelled", "No lookup file selected. Exiting.")
    exit()

# --------------------------------
# Show progress window immediately
# --------------------------------

progress_win = Toplevel()
progress_win.title("Processing...")
progress_win.geometry("500x180")
progress_win.attributes("-topmost", True)
progress_win.protocol("WM_DELETE_WINDOW", lambda: None)

label = Label(
    progress_win,
    text="⏳ Please wait...\nStarting process...",
    font=("Arial", 12),
    justify="center"
)
label.pack(expand=True, padx=20, pady=20)

progress_win.update_idletasks()

# --------------------------------
# Progress updates and steps
# --------------------------------

label.config(
    text=format_progress_message("⏳ Checking for locked files...")
)
progress_win.update()

for path in [df1_path, df2_path]:
    if is_file_open(path):
        filename = os.path.basename(path)
        progress_win.destroy()
        messagebox.showerror("File Locked", f"File is open elsewhere:\n{filename}")
        exit()


timestamp = datetime.now().strftime("%Y_%m_%d__%H_%M_%S")
results_folder = os.path.join(os.path.dirname(df2_path), f"Comparison_Results_{timestamp}")
os.makedirs(results_folder, exist_ok=True)

# Setup logging
log_path = os.path.join(results_folder, f"comparison_log_{timestamp}.log")

logging.basicConfig(
    filename=log_path,
    filemode="w",
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s"
)

logging.info("=== PROCESS STARTED ===")

label.config(
    text=format_progress_message("⏳ Loading Data...")
)
progress_win.update()

try:
    logging.info("Reading DF1: %s", df1_path)
    df1 = pd.read_excel(df1_path, dtype=str).fillna("")
    logging.info("DF1 loaded successfully. Rows: %d Columns: %d", len(df1), len(df1.columns))
except Exception as e:
    progress_win.destroy()
    logging.error("Failed to read DF1: %s", e)
    messagebox.showerror("Error", f"Failed to load data file:\n\n{e}")
    exit()


logging.info("Searching for a valid sheet in DF2...")
valid_sheets = list_valid_sheets(df2_path)

if not valid_sheets:
    progress_win.destroy()
    logging.error("No valid sheets found in DF2. Exiting.")
    messagebox.showerror("Error", "No valid sheets found in lookup file.\n"
                                  "Sheets must start with 'SNOW' and not be 'SUMMARY'.")
    exit()

sheet_to_use = valid_sheets[0]
logging.info("Using sheet: %s", sheet_to_use)


try:
    logging.info("Reading DF2 from sheet: %s", sheet_to_use)
    df2 = pd.read_excel(
        df2_path,
        sheet_name=sheet_to_use,
        dtype=str
    ).fillna("")
except Exception as e:
    progress_win.destroy()
    logging.error("Failed to read DF2: %s", e)
    messagebox.showerror("Error", f"Failed to load lookup file:\n\n{e}")
    exit()


old_cols = df2.columns.tolist()
df2.columns = df2.columns.str.replace("\n", " ", regex=True).str.strip()
new_cols = df2.columns.tolist()

logging.info("DF2 original columns: %s", old_cols)
logging.info("DF2 cleaned columns: %s", new_cols)

df1_original_filename = os.path.splitext(os.path.basename(df1_path))[0]
df2_original_filename = os.path.splitext(os.path.basename(df2_path))[0]

dup_rows_df2 = df2[df2.duplicated(keep=False)]

if not dup_rows_df2.empty:
    output_filename = f"Duplicates_in_{df2_original_filename}.xlsx"
    dup_file = os.path.join(results_folder, output_filename)
    dup_rows_df2.to_excel(dup_file, index=False)
    logging.warning("Duplicates found in DF2 and saved to %s", dup_file)
else:
    logging.info("No duplicates found in DF2.")

df2_deduped = df2.drop_duplicates(keep="first")
logging.info("DF2 deduplicated. Rows remaining: %d", len(df2_deduped))


required_df2_cols = ["Material Material", "SD Item Serial Numbers Involved"]
required_df1_cols = ["Product Number", "Serial Number"]

missing_df2 = [col for col in required_df2_cols if col not in df2_deduped.columns]
missing_df1 = [col for col in required_df1_cols if col not in df1.columns]

if missing_df2 or missing_df1:
    progress_win.destroy()
    error_msg = ""
    if missing_df2:
        error_msg += f"Missing columns in lookup file (DF2):\n- " + "\n- ".join(missing_df2) + "\n\n"
    if missing_df1:
        error_msg += f"Missing columns in main file (DF1):\n- " + "\n- ".join(missing_df1)
    
    messagebox.showerror("Missing Columns", f"❌ Required columns are missing:\n\n{error_msg}")
    exit()


no_matches = []
all_matches = []

try:
    for idx, row in df2_deduped.iterrows():
        val_a = row["Material Material"]
        val_b = row["SD Item Serial Numbers Involved"]

        matches = df1[
            (df1["Product Number"] == val_a) &
            (df1["Serial Number"] == val_b)
        ]

        if matches.empty:
            no_matches.append(row)
        else:
            matches_copy = matches.copy()
            matches_copy.insert(0, "Lookup_B = Serial Num", val_b)
            matches_copy.insert(0, "Lookup_A = Product Num", val_a)
            all_matches.append(matches_copy)

        if idx % 10 == 0:
            logging.info("Processed %d rows of DF2...", idx)
            label.config(
                text=format_progress_message(f"⏳ Please wait...\nProcessed {idx} rows...")
            )
            progress_win.update()

    logging.info("Lookup complete.")
finally:
    progress_win.destroy()

# --------------------------------
# Save results
# --------------------------------

if no_matches:
    no_match_df = pd.DataFrame(no_matches)
    no_match_filename = f"No_Matches_in_{df1_original_filename}.xlsx"
    no_match_file = os.path.join(results_folder, no_match_filename)
    no_match_df.to_excel(no_match_file, index=False)
    logging.info("Saved no-matches file: %s", no_match_file)
else:
    no_match_file = None
    logging.info("All rows in DF2 found matches in DF1.")

if all_matches:
    combined_matches = pd.concat(all_matches, ignore_index=True)
    combined_matches.sort_values(
        ["Lookup_A = Product Num", "Lookup_B = Serial Num"],
        inplace=True
    )
    match_filename = f"Matches_in_{df1_original_filename}.xlsx"
    match_file = os.path.join(results_folder, match_filename)
    combined_matches.to_excel(match_file, index=False)
else:
    match_file = None
    logging.info(
        "No matching records found between %s and %s.",
        df2_original_filename,
        df1_original_filename
    )

num_duplicates = len(dup_rows_df2)
num_no_matches = len(no_matches)
num_matches = len(combined_matches) if all_matches else 0

summary_parts = []
summary_parts.append(f"Duplicates in [{df2_original_filename}] → {num_duplicates}")
summary_parts.append(f"No matches → {num_no_matches}")
summary_parts.append(f"Matches → {num_matches}")

summary_text = "\n".join(summary_parts)

logging.info("=== PROCESS COMPLETE ===")

popup_parent = Toplevel()
popup_parent.withdraw()
popup_parent.attributes("-topmost", True)

results_folder_name = os.path.basename(results_folder)
messagebox.showinfo(
    "Process Complete",
    f"✅ Done!\n\n{summary_text}\n\nResults saved in folder:\n{results_folder_name}"
)

popup_parent.destroy()
os.startfile(results_folder)
