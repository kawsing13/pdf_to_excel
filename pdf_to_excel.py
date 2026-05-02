import re
import pandas as pd

with open("student.txt", "r", encoding="utf-8") as f:
    text = f.read()

# === Student Info ===
name_match = re.search(r"SURNAME\s+OTHER NAMES.*?\n(.*?)\t(.*?)\t", text, re.DOTALL)
surname, other_names = name_match.groups() if name_match else ("", "")
full_name = f"{surname} {other_names}".strip()

sex_match = re.search(r"SEX\s+CLASS.*?\n.*?\t.*?\t(.*?)\t", text)
sex = sex_match.group(1) if sex_match else ""

class_match = re.search(r"SEX\s+CLASS.*?\n.*?\t.*?\t.*?\t(.*?)\t", text)
clazz = class_match.group(1) if class_match else ""

adm_match = re.search(r"ADMISSION NO\..*?\n(.*?)\t", text)
admission_no = adm_match.group(1) if adm_match else ""

overall_match = re.search(
    r"OVERALL SCORE:\s*([\d\.]+)\s*OVERALL GRADE:\s*(\w+)\s*OVERALL PERFORMANCE:\s*(\w+)",
    text,
)
overall_score, overall_grade, overall_perf = (
    overall_match.groups() if overall_match else ("", "", "")
)

# === Extract Subjects Table ===
if "#\tSUBJECT" in text:
    table_text = text.split("#\tSUBJECT")[1]
else:
    raise ValueError("Could not find SUBJECT table")

lines = table_text.strip().splitlines()
lines = [ln for ln in lines if not ln.startswith("CE1")]

rows, buffer = [], ""
for line in lines:
    line = line.strip()
    if not line or line.startswith("OVERALL") or line.startswith("GRADING"):
        continue
    if re.search(r"\d+\.\d+", line):  # contains marks
        buffer += " " + line
        rows.append(buffer.strip())
        buffer = ""
    else:
        buffer += " " + line

subjects = []
for row in rows:
    row = re.sub(r"^\d+\s+", "", row)  # remove numbering

    m = re.match(r"(.+?)\s+(-?\d+\.\d+|--)\s+(.*)", row)
    if not m:
        continue
    subject = m.group(1).strip()
    first_mark = m.group(2).strip()
    rest = m.group(3).split()

    if len(rest) < 9:
        continue

    ce2, a_s, ca1, ce3, ce4, pr, exam, avg, grade = rest[:9]
    remarks = " ".join(rest[9:])  # multi-word remarks

    subjects.append({
        "Admission_No": admission_no,
        "Name": full_name,
        "Sex": sex,
        "Class": clazz,
        "Subject": subject,
        "CE1": first_mark, "CE2": ce2, "AS": a_s, "CA1": ca1,
        "CE3": ce3, "CE4": ce4, "PR": pr,
        "EXAM": exam, "AVG": avg,
        "GRADE": grade, "REMARKS": remarks,
        "Overall_Score": overall_score,
        "Overall_Grade": overall_grade,
        "Overall_Performance": overall_perf,
    })

df_subjects = pd.DataFrame(subjects)

# === Extract Evaluation (Affective Domain & Psychomotor) ===
eval_blocks = {}
eval_match = re.search(r"AFFECTIVE DOMAIN(.*?)(PSYCHOMOTOR|GRADING SYSTEM|$)", text, re.DOTALL)
if eval_match:
    eval_text = eval_match.group(1).strip()
    for line in eval_text.splitlines():
        parts = line.strip().split()
        if len(parts) >= 2 and parts[-1].isdigit():
            key = " ".join(parts[:-1])
            value = parts[-1]
            eval_blocks[key] = value

# Save to Excel (two sheets)
with pd.ExcelWriter("student_report11.xlsx") as writer:
    df_subjects.to_excel(writer, sheet_name="Subjects", index=False)
    if eval_blocks:
        pd.DataFrame([eval_blocks]).to_excel(writer, sheet_name="Evaluation", index=False)

print("✅ Saved student_report11.xlsx with Subjects + Evaluation")
