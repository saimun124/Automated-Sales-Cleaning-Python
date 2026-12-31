import pandas as pd

df = pd.read_excel("Project1_Raw_Messy_Sales.xlsx")

df = df.drop_duplicates(subset=["Order_ID"]).copy()

df["Region"] = df["Region"].astype(str).str.strip().str.title()
df["Order_Date"] = pd.to_datetime(df["Order_Date"], format="mixed", dayfirst=True)
df["Month"] = df["Order_Date"].dt.to_period("M").astype(str)

df["Quantity"] = df["Quantity"].fillna(1).astype(int)
df["Total_Revenue"] = df["Quantity"] * df["Unit_Price"]
df["Total_Profit"] = df["Quantity"] * (df["Unit_Price"] - df["Unit_Cost"])

reg_summary = df.groupby("Region", as_index=False).agg(
    Total_Orders=("Order_ID", "count"),
    Units_Sold=("Quantity", "sum"),
    Total_Revenue=("Total_Revenue", "sum"),
    Total_Profit=("Total_Profit", "sum")
).sort_values("Total_Revenue", ascending=False)

prod_summary = df.groupby(["Category", "Product"], as_index=False).agg(
    Units_Sold=("Quantity", "sum"),
    Total_Revenue=("Total_Revenue", "sum"),
    Total_Profit=("Total_Profit", "sum")
).sort_values("Total_Revenue", ascending=False)

with pd.ExcelWriter("Project1_Clean_Sales_Report.xlsx", engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Clean_Data", index=False)
    reg_summary.to_excel(writer, sheet_name="Regional_Summary", index=False)
    prod_summary.to_excel(writer, sheet_name="Top_Products", index=False)
