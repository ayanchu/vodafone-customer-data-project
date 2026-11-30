import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

RED = PatternFill("solid", fgColor="FFC7CE")

ALLOWED = {
    "gender": ["Male", "Female"],
    "Contract": ["Month-to-month", "One year", "Two year"],
    "PhoneService": ["Yes", "No"],
    "Churn": ["Yes", "No"],
}
MUST_BE_NUMBER = ["tenure", "MonthlyCharges"]
MUST_BE_FILLED = ["customerID", "Churn"]
MUST_BE_UNIQUE = ["customerID"]


def check_file(df):
    errors = []
    for i, row in df.iterrows():
        excel_row = i + 2
        for col in MUST_BE_FILLED:
            if pd.isna(row[col]) or str(row[col]).strip() == "":
                errors.append((excel_row, col, "empty value"))
        for col, ok_values in ALLOWED.items():
            if not pd.isna(row[col]) and row[col] not in ok_values:
                errors.append((excel_row, col, f"'{row[col]}' is not allowed, use one of {ok_values}"))
        for col in MUST_BE_NUMBER:
            number = pd.to_numeric(row[col], errors="coerce")
            if pd.isna(number):
                errors.append((excel_row, col, f"'{row[col]}' is not a number (use a dot, not a comma)"))
            elif number < 0:
                errors.append((excel_row, col, "number is negative"))
    for col in MUST_BE_UNIQUE:
        for i in df[df[col].duplicated(keep=False)].index:
            errors.append((i + 2, col, "duplicate value"))
    return errors


def mark_errors(path_in, path_out, errors):
    wb = load_workbook(path_in)
    ws = wb.active
    column_number = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    for row, col, problem in errors:
        ws.cell(row, column_number[col]).fill = RED
    sheet = wb.create_sheet("Errors")
    sheet.append(["Excel row", "Column", "Problem"])
    for e in sorted(errors):
        sheet.append(list(e))
    wb.save(path_out)


print("=== PART 1: Excel check ===")
sample = pd.read_excel("data/customers_sample.xlsx")
errors = check_file(sample)
mark_errors("data/customers_sample.xlsx", "results/customers_sample_checked.xlsx", errors)
print(f"Checked {len(sample)} rows, found {len(errors)} problems")
for e in sorted(errors):
    print("  row", e[0], "|", e[1], "|", e[2])

print("\n=== PART 2: Sorting tickets ===")
full = pd.read_csv("data/vi-customer-churn.csv")
full["numAdminTickets"] = full["numAdminTickets"].fillna(0)
full["tickets"] = full["numAdminTickets"] + full["numTechTickets"]
cases = full[full["tickets"] > 0].copy()


def sort_ticket(row):
    if row["numTechTickets"] == 0:
        return "AUTOMATE"
    if row["numTechTickets"] <= 2:
        return "SEMI"
    return "MANUAL"


cases["group"] = cases.apply(sort_ticket, axis=1)
summary = cases.groupby("group")["tickets"].sum().reindex(["AUTOMATE", "SEMI", "MANUAL"])
share = (summary / summary.sum() * 100).round(1)
print(pd.DataFrame({"tickets": summary, "percent": share}))

minutes_before = {"AUTOMATE": 8, "SEMI": 12, "MANUAL": 25}
minutes_after = {"AUTOMATE": 1, "SEMI": 7, "MANUAL": 25}
saved = sum(summary[g] * (minutes_before[g] - minutes_after[g]) for g in summary.index) / 60
print(f"Estimated time saved: about {saved:.0f} hours (assumed minutes per ticket)")

summary.plot(kind="bar", color=["green", "orange", "red"])
plt.title("Tickets by group")
plt.ylabel("Number of tickets")
plt.xticks(rotation=0)
plt.tight_layout()
plt.savefig("results/tickets_by_group.png")

full["tech_group"] = pd.cut(full["numTechTickets"], [-1, 0, 2, 100], labels=["0", "1-2", "3+"])
churn_rate = full.groupby("tech_group", observed=True)["Churn"].apply(lambda s: (s == "Yes").mean() * 100).round(1)
print("\nChurn rate (%) by number of tech tickets:")
print(churn_rate)

print("\n=== PART 3: Message to the sender ===")
lines = [f"- Row {r}, column {c}: {p}" for r, c, p in sorted(errors)]
message = (
    "Hello,\n\n"
    f"Thank you for your file. We checked {len(sample)} rows and found {len(errors)} problems, "
    "so we cannot upload it yet.\n\n" + "\n".join(lines) +
    "\n\nIn the attached file the wrong cells are red. Please fix them and send the file again.\n\n"
    "Best regards,\nOperations Team"
)
open("results/message_to_sender.txt", "w", encoding="utf-8").write(message)
print(message)
