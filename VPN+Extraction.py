# Libraries
import pandas as pd
import numpy as np
# To display all columns in the dataframe
pd.options.display.max_columns = None


# Extraction
# Loading the data from excel to dataframe

sheets_names = pd.ExcelFile('C:/Users/1510806/OneDrive - Standard Chartered Bank/Desktop/Staff Location Presentation/March 2022_VPN Report.xlsx').sheet_names
print("Sheet names of initial excel:")
print(sheets_names)


# Select "Clean" Sheet
excel_file = 'C:/Users/1510806/OneDrive - Standard Chartered Bank/Desktop/Staff Location Presentation/March 2022_VPN Report.xlsx'
df = pd.read_excel(excel_file, sheetname="Clean")
# Initial length of "Clean" records
print("\n")
print("Total length of initial Clean Sheet:")
print(len(df))
print("\n")
print("Top records of initial Clean Sheet:")
print(df.head(4))


# Deleting the "ids" from "Clean" tab which are not present in  "FO Population"
df_FO_Pop = pd.read_excel(excel_file, sheetname="FO Population")
df_FO_Pop_uniq = df_FO_Pop['Bank ID']
print("\n")
print("Type of all FO Population unique Bank Ids:")
print(type(df_FO_Pop_uniq))
print("Length of all FO Population unique Bank Ids:")
print(len(df_FO_Pop_uniq))
# Get the "ids" from "Clean" tab which are present in "FO Population" alone
df_clean = df.loc[df['Bank ID'].isin(df_FO_Pop_uniq)]
print("\n")
print("Length of Final Clean Sheet with ids matching only in FO Population:")
print(len(df_clean))


# Double checking the ids for reference
# Get the "ids" from "Clean" tab which are not present in "FO Population" alone
df_not_clean = df.loc[~df['Bank ID'].isin(df_FO_Pop_uniq)]
df_not_clean['Bank ID'].unique()
print(len(df_not_clean))


# Remove "Non AHA Staff" ids from "Clean"
# Select "Non AHA Staff" Sheet
df_Non_AHA = pd.read_excel(excel_file, sheetname="Non AHA Staff")
df_Non_AHA_uniq = df_Non_AHA['Bank ID']
print("\n")
print("Length of all Non AHA Staff unique Bank Ids:")
print(len(df_Non_AHA_uniq))
print("\n")
print("Type of all Non AHA Staff unique Bank Ids:")
print(type(df_Non_AHA_uniq))

# Get the "ids" from "Clean" tab which are not present in "Non AHA Staff" alone
df_clean_2 = df_clean.loc[~df_clean['Bank ID'].isin(df_Non_AHA_uniq)]
print("\n")
print("Length of Final Clean Sheet with ids not present in Non AHA Staff alone:")
print(len(df_clean_2))


# The column Login(UTC+08 is converted to "Date" alone
df_clean_2['Login(UTC+08'] = pd.to_datetime(df_clean_2['Login(UTC+08']).dt.date
df_clean_2.head(10)


import sys
from pandas import ExcelWriter
from pandas import ExcelFile
writer = ExcelWriter('C:/Users/1510806/OneDrive - Standard Chartered Bank/Desktop/Staff Location Presentation/FINAL_VPN_Report.xlsx')
df_clean_2.to_excel(writer,'Clean_Modified')
writer.save()