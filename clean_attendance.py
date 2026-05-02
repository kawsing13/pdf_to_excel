import pandas as pd
import re

# === INPUT / OUTPUT FILES ===
input_file = "ATTENDANCE AUGUST 1-15_ 2025 1.xlsx"
output_file = "Cleaned_Attendance6.xlsx"

# Load sheet without headers
raw_df = pd.read_excel(input_file, sheet_name="Sheet1", header=None)

# === 1. Detect Month/Year from header row (row 0) ===
header_text = " ".join(str(x) for x in raw_df.iloc[0].tolist() if pd.notna(x))
# Example: "Daily Attendance Report 2025-08-16 ~ 2025-08-31"
m = re.search(r"(\d{4})-(\d{2})-", header_text)
if m:
    year, month = m.group(1), m.group(2)
else:
    year, month = "2025", "08"  # fallback default

# === 2. Get the row containing days (row 3, zero-based index) ===
date_row = raw_df.iloc[3].tolist()
days = [d for d in date_row[2:16] if not pd.isna(d)]

clean_data = []

# === 3. Process rows in pairs (info row + attendance row) ===
for i in range(4, len(raw_df), 2):
    info_row = raw_df.iloc[i].tolist()

    if pd.isna(info_row[0]) or str(info_row[0]).strip() != "ID:":
        continue

    # Extract ID
    emp_id = info_row[2] if len(info_row) > 2 else None

    # ✅ Extract Name from column 11 (index 10)
    name = info_row[10] if len(info_row) > 10 else None

    # Attendance row
    if i + 1 < len(raw_df):
        att_row = raw_df.iloc[i+1].tolist()
    else:
        att_row = []

    # === 4. Loop through each day ===
    for j, day in enumerate(days):
        col_idx = j + 2
        time_val = att_row[col_idx] if col_idx < len(att_row) else None
        if pd.isna(time_val) or str(time_val).strip() == "":
            continue

        # Extract all valid HH:MM times
        times = re.findall(r"\d{2}:\d{2}", str(time_val))

        # Build row
        row = {
            "ID": emp_id,
            "Name": name,
            "Date": f"{year}-{month}-{int(day):02d}"
        }

        # Pair times into In/Out columns
        for k in range(0, len(times), 2):
            in_time = times[k]
            out_time = times[k+1] if k+1 < len(times) else None
            row[f"In{(k//2)+1}"] = in_time
            row[f"Out{(k//2)+1}"] = out_time

        clean_data.append(row)

# === 5. Build DataFrame ===
clean_df = pd.DataFrame(clean_data)

# Reorder columns dynamically
fixed_cols = ["ID", "Name", "Date"]
time_cols = [c for c in clean_df.columns if c not in fixed_cols]
clean_df = clean_df[fixed_cols + sorted(time_cols, key=lambda x: (int(re.search(r"\d+", x).group()), x[0]))]

# === 6. Save to Excel ===
clean_df.to_excel(output_file, index=False)
print(f"✅ Cleaned file saved as: {output_file}")
