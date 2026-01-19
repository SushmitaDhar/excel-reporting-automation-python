#!/usr/bin/env python
# coding: utf-8

# In[1]:


get_ipython().system('pip install pandas openpyxl')


# In[2]:


import pandas as pd
import openpyxl

print("Pandas version:", pd.__version__)
print("openpyxl installed successfully!")


# In[5]:


import pandas as pd
import numpy as np

np.random.seed(42)

data = {
    "Date": pd.date_range("2026-01-01", periods=200, freq="D"),
    "Region": np.random.choice(["North", "South", "East", "West"], 200),
    "Category": np.random.choice(["Electronics", "Grocery", "Fashion"], 200),
    "Product": np.random.choice(["Laptop", "Phone", "Shoes", "T-Shirt", "Headphones"], 200),
    "Customer": np.random.choice(["ABC Retail", "Zen Mart", "QuickBuy", "Star Traders"], 200),
    "Units": np.random.randint(1, 15, 200),
    "Unit_Price": np.random.randint(200, 80000, 200),
    "Discount": np.random.randint(0, 5000, 200)
}

df = pd.DataFrame(data)

# Save into input folder
df.to_excel(r"C:\Users\Sushmita Dhar\OneDrive\Desktop\Projects\Excel Automation\Input\sales_raw.xlsx", index=False)

print("✅ Sample raw dataset created and saved at: input/sales_raw.xlsx")


# In[7]:


import pandas as pd

df = pd.read_excel(r"C:\Users\Sushmita Dhar\OneDrive\Desktop\Projects\Excel Automation\Input\sales_raw.xlsx")

print("✅ File loaded successfully!")
print("Rows:", df.shape[0])
print("Columns:", df.shape[1])

df.head()


# In[8]:


df.columns


# In[9]:


df.info()


# In[10]:


df_raw = df.copy()
print("✅ Backup created: df_raw")


# In[11]:


df_raw.to_excel(r"C:\Users\Sushmita Dhar\OneDrive\Desktop\Projects\Excel Automation\Input\sales_raw_backup.xlsx", index=False)
print("✅ Backup saved in input folder as sales_raw_backup.xlsx")


# Data Cleaning

# In[13]:


#Remove duplicates

before = df.shape[0]
df = df.drop_duplicates()
after = df.shape[0]

print(f"✅ Duplicates removed: {before - after}")


# In[14]:


# Fix date format

df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
print("✅ Date column converted to datetime")


# In[15]:


# Convert numeric columns

num_cols = ["Units", "Unit_Price", "Discount"]

for col in num_cols:
    df[col] = pd.to_numeric(df[col], errors="coerce")

print("✅ Numeric columns converted:", num_cols)


# In[16]:


# Handling missing values

df["Discount"] = df["Discount"].fillna(0)
print("✅ Missing Discount filled with 0")


# In[17]:


#Create calculated columns

df["Gross_Sales"] = df["Units"] * df["Unit_Price"]
df["Net_Sales"] = df["Gross_Sales"] - df["Discount"]

print("✅ Calculated columns created: Gross_Sales, Net_Sales")


# In[18]:


#Check output

df[["Units", "Unit_Price", "Discount", "Gross_Sales", "Net_Sales"]].head()


# Data Validation Checks + Create “Data_Quality_Issues” Table

# In[19]:


#Create a validation flag column

df["Issue_Flag"] = ""


# In[20]:


# DEFINE VALIDATION RULES

# 1) Missing Date
mask_missing_date = df["Date"].isna()

# 2) Units invalid
mask_units_invalid = df["Units"].isna() | (df["Units"] <= 0)

# 3) Unit Price invalid
mask_price_invalid = df["Unit_Price"].isna() | (df["Unit_Price"] <= 0)

# 4) Discount invalid
mask_discount_invalid = df["Discount"].isna() | (df["Discount"] < 0)

# 5) Net Sales invalid
mask_net_sales_invalid = df["Net_Sales"].isna() | (df["Net_Sales"] < 0)


# In[21]:


# Assigning reasons for each validation rule

df.loc[mask_missing_date, "Issue_Flag"] += "Missing Date; "
df.loc[mask_units_invalid, "Issue_Flag"] += "Invalid Units; "
df.loc[mask_price_invalid, "Issue_Flag"] += "Invalid Unit Price; "
df.loc[mask_discount_invalid, "Issue_Flag"] += "Invalid Discount; "
df.loc[mask_net_sales_invalid, "Issue_Flag"] += "Negative Net Sales; "


# In[22]:


# Create quality issues dataframe

dq_issues = df[df["Issue_Flag"] != ""].copy()

print("✅ Data Quality Issues Found:", dq_issues.shape[0])
dq_issues.head()


# In[23]:


#Keep only clean data for reporting

df_clean = df[df["Issue_Flag"] == ""].copy()

print("✅ Clean rows for reporting:", df_clean.shape[0])


# In[24]:


df_clean.head()


# Report Generation

# In[25]:


#Calculate KPIs from clean data

kpis = {
    "No. of Transactions": df_clean.shape[0],
    "Total Units": df_clean["Units"].sum(),
    "Total Gross Sales": df_clean["Gross_Sales"].sum(),
    "Total Discount": df_clean["Discount"].sum(),
    "Total Net Sales": df_clean["Net_Sales"].sum(),
    "Avg Discount per Transaction": df_clean["Discount"].mean(),
    "Start Date": df_clean["Date"].min().date(),
    "End Date": df_clean["Date"].max().date()
}

kpi_df = pd.DataFrame(list(kpis.items()), columns=["KPI", "Value"])
kpi_df


# In[28]:


# Formatting numbers for a clean look

kpi_df["Value"] = kpi_df["Value"].apply(lambda x: round(x, 2) if isinstance(x, (int, float)) else x)
kpi_df


# In[29]:


print("✅ KPI table created successfully")


# Create Breakdown Tables (Pivot-style)

# In[30]:


# Region-wise Net Sales

region_sales = (
    df_clean.groupby("Region", as_index=False)
    .agg(Total_Net_Sales=("Net_Sales", "sum"),
         Total_Units=("Units", "sum"))
    .sort_values("Total_Net_Sales", ascending=False)
)

region_sales


# In[31]:


# Category-wise Net Sales

category_sales = (
    df_clean.groupby("Category", as_index=False)
    .agg(Total_Net_Sales=("Net_Sales", "sum"),
         Total_Units=("Units", "sum"))
    .sort_values("Total_Net_Sales", ascending=False)
)

category_sales


# In[32]:


# Top 10 Customers by Net Sales

top_customers = (
    df_clean.groupby("Customer", as_index=False)
    .agg(Total_Net_Sales=("Net_Sales", "sum"),
         Total_Units=("Units", "sum"))
    .sort_values("Total_Net_Sales", ascending=False)
    .head(10)
)

top_customers


# In[33]:


# Top 10 Products by Net Sales

top_products = (
    df_clean.groupby("Product", as_index=False)
    .agg(Total_Net_Sales=("Net_Sales", "sum"),
         Total_Units=("Units", "sum"))
    .sort_values("Total_Net_Sales", ascending=False)
    .head(10)
)

top_products


# In[34]:


# Quick Check

print("Region rows:", region_sales.shape[0])
print("Category rows:", category_sales.shape[0])
print("Top customers rows:", top_customers.shape[0])
print("Top products rows:", top_products.shape[0])


# Export Final Multi-Sheet Excel Report

# In[35]:


# Define output file name

from datetime import datetime

report_date = datetime.now().strftime("%Y-%m-%d")

output_folder = r"C:\Users\Sushmita Dhar\OneDrive\Desktop\Projects\Excel Automation\Output"
output_path = f"{output_folder}\\Weekly_MIS_Report_{report_date}.xlsx"

output_path


# In[36]:


#Export all tables to Excel (multi-sheet)

with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    
    # Summary KPI sheet
    kpi_df.to_excel(writer, sheet_name="Summary_KPIs", index=False)
    
    # Pivot-style sheets
    region_sales.to_excel(writer, sheet_name="Region_Sales", index=False)
    category_sales.to_excel(writer, sheet_name="Category_Sales", index=False)
    top_customers.to_excel(writer, sheet_name="Top_Customers", index=False)
    top_products.to_excel(writer, sheet_name="Top_Products", index=False)
    
    # Cleaned data
    df_clean.to_excel(writer, sheet_name="Cleaned_Data", index=False)
    
    # Data quality issues (only if exists)
    if dq_issues.shape[0] > 0:
        dq_issues.to_excel(writer, sheet_name="Data_Quality_Issues", index=False)

print(f"✅ Report exported successfully to: {output_path}")


# In[37]:


# Confirm the file exists

import os

os.path.exists(output_path)


# Format the Excel Report using openpyxl

# In[41]:


#Formatting Code

from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

wb = load_workbook(output_path)

header_font = Font(bold=True)
center_align = Alignment(horizontal="center")

currency_cols_keywords = ["Sales", "Discount", "Gross", "Net"]
units_keywords = ["Units"]

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]

    # Freeze first row
    ws.freeze_panes = "A2"

    # Format header row
    for cell in ws[1]:
        cell.font = header_font
        cell.alignment = center_align

    # Identify column headers
    headers = [cell.value for cell in ws[1]]

    # Apply formatting first
    for idx, col_name in enumerate(headers, start=1):
        if col_name is None:
            continue

        col_name_str = str(col_name)

        # Currency columns formatting
        if any(k in col_name_str for k in currency_cols_keywords):
            for row in range(2, ws.max_row + 1):
                ws.cell(row=row, column=idx).number_format = '₹#,##0.00'

        # Units formatting
        if any(k in col_name_str for k in units_keywords):
            for row in range(2, ws.max_row + 1):
                ws.cell(row=row, column=idx).number_format = '0'

    # ✅ Auto-fit column widths AFTER formatting
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_length = 0

        for row in range(1, ws.max_row + 1):
            cell_value = ws.cell(row=row, column=col_idx).value
            if cell_value is None:
                continue

            # Convert to string safely
            cell_text = str(cell_value)
            max_length = max(max_length, len(cell_text))

        ws.column_dimensions[col_letter].width = max_length + 3  # padding

wb.save(output_path)

print("✅ Auto-fit fixed and applied to all columns including Net_Sales!")
print(output_path)


# In[ ]:




