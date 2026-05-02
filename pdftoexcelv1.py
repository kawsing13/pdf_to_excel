import pandas as pd
import re

# === Raw text for one student (replace with PDF extraction later) ===
with open("student.txt", "r", encoding="utf-8") as f:  # save your pasted text to student.txt
    text = f.read()

# --- Extract Admission, Name, Class, Sex ---
adm_match = re.search(r"(GJC\d+)", text)
admission_no = adm_match.group(1) if adm_match else None

name_match = re.search(r"SURNAME\s+([A-Z\-]+)\s+([A-Za-z ]+)\s+SEX", text)
surname = name_match.group(1) if name_match else ""
othernames = name_match.group(2).strip() if name_match else ""
full_name = f"{surname} {othernames}"

sex_match = re.search(r"\s(MALE|FEMALE)\s+JSS", text)
sex = sex_match.group(1) if sex_match else None

class_match = re.search(r"(JSS\d+[A-Z]?)", text)
clazz = class_match.group(1) if class_match else None

# --- Extract Subjects Table ---
subjects = []
in_table = False
for line in text.splitlines():
    if re.match(r"^\d+\s", line.strip()):  # starts with a number = subject row
        parts = re.split(r"\s{2,}", line.strip())
        if len(parts) >= 12:
            _, subject, ce1, ce2, a_s, ca1, ce3, ce4, pr, exam, avg, grade, remarks = parts[:13]
            subjects.append({
                "Admission_No": admission_no,
                "Name": full_name,
                "Sex": sex,
                "Class": clazz,
                "Subject": subject,
                "CE1": ce1, "CE2": ce2, "AS": a_s, "CA1": ca1,
                "CE3": ce3, "CE4": ce4, "PR": pr,
                "EXAM": exam, "AVG": avg,
                "GRADE": grade, "REMARKS": remarks
            })

# --- Extract Overall ---
overall_match = re.search(r"OVERALL SCORE:\s*([\d\.]+)\s*OVERALL GRADE:\s*([A-F])\s*OVERALL PERFORMANCE:\s*([A-Z ]+)", text)
overall_score, overall_grade, overall_perf = (overall_match.groups() if overall_match else (None, None, None))
for row in subjects:
    row["Overall_Score"] = overall_score
    row["Overall_Grade"] = overall_grade
    row["Overall_Performance"] = overall_perf

# --- Extract Evaluations ---
self_eval = None
m = re.search(r"STUDENT'S SELF EVALUATION\s*(.*?)CLASS TEACHER'S EVALUATION", text, re.S)
if m: self_eval = m.group(1).strip().replace("\n", " ")

teacher_eval = None
m = re.search(r"CLASS TEACHER'S EVALUATION\s*(.*?)By:", text, re.S)
if m: teacher_eval = m.group(1).strip().replace("\n", " ")

evaluations = [{
    "Admission_No": admission_no,
    "Name": full_name,
    "Class": clazz,
    "Self_Evaluation": self_eval,
    "Teacher_Evaluation": teacher_eval
}]

# --- Save to Excel ---
df_subjects = pd.DataFrame(subjects)
df_evals = pd.DataFrame(evaluations)

with pd.ExcelWriter("student_report.xlsx", engine="openpyxl") as writer:
    df_subjects.to_excel(writer, sheet_name="Subjects", index=False)
    df_evals.to_excel(writer, sheet_name="Evaluations", index=False)

print("✅ Excel created: student_report.xlsx")
