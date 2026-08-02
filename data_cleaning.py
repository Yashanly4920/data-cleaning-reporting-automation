import pandas as pd
df = pd.read_csv("sales_data.csv")


print(df.head())

print(df.info())

df["Customer_Name"] = df["Customer_Name"].fillna("Unknown")

df["Sales"] = df["Sales"].fillna(df["Sales"].median())

df["Quantity"] = df["Quantity"].fillna(df["Quantity"].median())


print("\nMissing values after cleaning:")
print(df.isnull().sum())
# -------------------------
# Duplicate Rows Cleaning
# -------------------------

# Duplicate rows count karna
print("\nDuplicate rows before cleaning:")
print(df.duplicated().sum())

# Duplicate rows remove karna
df = df.drop_duplicates()

# Cleaning ke baad duplicate check karna
print("\nDuplicate rows after cleaning:")
print(df.duplicated().sum())
# -------------------------
# Inconsistent City Names Cleaning
# -------------------------

df["City"] = df["City"].str.strip().str.title()

print("\nCities after cleaning:")
print(df["City"].unique())
# -------------------------
# Save Cleaned Data
# -------------------------

df.to_csv("cleaned_sales_data.csv", index=False)

print("\nCleaned data saved successfully!")
# -------------------------
# Create Excel Report
# -------------------------

# Summary information
summary = {
    "Total Orders": len(df),
    "Total Sales": df["Sales"].sum(),
    "Average Sales": df["Sales"].mean(),
    "Total Quantity": df["Quantity"].sum()
}

# Summary ko DataFrame me convert karna
summary_df = pd.DataFrame(
    list(summary.items()),
    columns=["Metric", "Value"]
)

# Excel report create karna
with pd.ExcelWriter("sales_report.xlsx", engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="Summary", index=False)
    df.to_excel(writer, sheet_name="Cleaned Data", index=False)

print("\nExcel report created successfully!")
# -------------------------
# Create Sales Chart
# -------------------------

import matplotlib.pyplot as plt

# Product-wise total sales
product_sales = df.groupby("Product")["Sales"].sum()

# Bar chart
product_sales.plot(kind="bar")

plt.title("Total Sales by Product")
plt.xlabel("Product")
plt.ylabel("Sales")
plt.tight_layout()

# Chart save karna
plt.savefig("sales_by_product.png")

plt.show()

print("\nSales chart created successfully!")