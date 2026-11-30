import pandas as pd

df = pd.read_csv("data/vi-customer-churn.csv").dropna().head(60).reset_index(drop=True)
df = df.astype({"tenure": object, "MonthlyCharges": object})
df.loc[2, "customerID"] = df.loc[1, "customerID"]
df.loc[5, "tenure"] = -4
df.loc[8, "MonthlyCharges"] = "29,85"
df.loc[11, "Contract"] = "Monthly"
df.loc[14, "PhoneService"] = "Y"
df.loc[17, "Churn"] = None
df.loc[20, "gender"] = "male"
df.to_excel("data/customers_sample.xlsx", index=False)
print("saved data/customers_sample.xlsx")
