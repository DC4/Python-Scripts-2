# -*- coding: utf-8 -*-
"""
Created on Fri Jun  9 18:34:44 2023

@author: 1510806
"""
# -*- coding: utf-8 -*-
"""
Created on Fri Jun  9 16:45:20 2023

@author: 1510806
"""

import openpyxl
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
import pandas as pd
import win32com.client
import win32com.client as win32
import time
import subprocess
import os
import selenium
import numpy as np
import pandas as pd
from tkinter import Tk
from tkinter import filedialog
import os as os

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-2071_1780")

# Fetching raw data
df5 = pd.DataFrame()
Wrkflw_Data = pd.read_excel('WorkflowEvents BPWorkFlowReport_2023-06-14 00_42_49.341.xlsx', sheet_name = "BP_WorkFlow_Report")
print(Wrkflw_Data)
# Sorting the dataset based on 'Workflow Id','Action Time (UTC)'
Wrkflw_Data = Wrkflw_Data.sort_values(by=['Workflow Id','Action Time (UTC)'], ascending=True)
# Sorted data
Wrkflw_Data.to_excel("Output Wrkflw_Data_Sorted.xlsx", index = False)
# Inserting new columns in the data frame as needed
Wrkflw_Data.insert(loc = 10, column = 'Check Repeat 1', value = '')
Wrkflw_Data.insert(loc = 11, column = 'Duration 1', value = '')
Wrkflw_Data.insert(loc = 12, column = 'Check If Closed 1', value = '')

# Calculating 'Check Repeat':
Wrkflw_Data['Check Repeat 1'] = Wrkflw_Data['Action Time (UTC)'].eq(Wrkflw_Data['Action Time (UTC)'].shift())
# Calculating 'Duration 1':
# Changing the column to date format for deriving Duration
Wrkflw_Data["Action Time (UTC)"]= pd.to_datetime(Wrkflw_Data["Action Time (UTC)"])
Wrkflw_Data["Assigned Time (UTC)"]= pd.to_datetime(Wrkflw_Data["Assigned Time (UTC)"])
Wrkflw_Data['Duration 1'] = (Wrkflw_Data["Action Time (UTC)"] - Wrkflw_Data["Assigned Time (UTC)"]).dt.days
# Converting to integer
Wrkflw_Data['Duration 1'] = Wrkflw_Data['Duration 1'].astype('Int64')

# To derive "Check if Closed" from the sheet Data BP_WorkFlow_ReportrkFlow_Report
Data_BP_WrkFlw_Rprt = pd.read_excel('Data BPWorkFlowReport_2023-06-14 00_41_36.473.xlsx', sheet_name = "BP_WorkFlow_Report")
print(Data_BP_WrkFlw_Rprt)
# Getting Workflow Status details from the Data_BP_WrkFlw_Rprt sheet
# Rename column names
# Wrkflw_Data.rename(columns = {'Workflow Id':'Workflow ID'}, inplace = True)
Data_BP_WrkFlw_Rprt.rename(columns = {'Workflow ID':'Workflow Id'}, inplace = True)
Trader_Country = pd.merge(Wrkflw_Data['Workflow Id'], 
                      Data_BP_WrkFlw_Rprt[['Workflow Id','Workflow Status']], 
                      on ='Workflow Id', 
                      how ='left')
# Appending Check if Closed to Base dataset
Wrkflw_Data['Check if Closed 1'] = Trader_Country['Workflow Status']
# Identify blank action time - note if reviewed and closed , this can be removed - if pending  - input the current date
# Identify the rows with Action Time (UTC) as null
Action_Time_Null = (Wrkflw_Data[Wrkflw_Data['Action Time (UTC)'].isnull()])
# Remove the Action Time (UTC) null subset from main dataset
Wrkflw_Data = Wrkflw_Data.drop(Action_Time_Null.index)
# Rows for reference with 'Reviewed & Closed' - not adding this to main dataset
Action_Time_Null_RC = (Action_Time_Null[Action_Time_Null['Check if Closed 1'].str.contains('Reviewed & Closed', na=False, case=False)])
# Rows for reference with 'Pending' - to add this to main dataset
Action_Time_Null_Pend = (Action_Time_Null[Action_Time_Null['Check if Closed 1'].str.contains('Pending', na=False, case=False)])
Action_Time_Null_Pend['Action Time (UTC)'] = pd.Timestamp.today().strftime('%Y-%m-%d')
Wrkflw_Data = Wrkflw_Data.append(Action_Time_Null_Pend)

# Filter for 'True' Items
Wrkflw_Data['Check Repeat 1'] = Wrkflw_Data['Check Repeat 1'].astype('str')
True_Items = Wrkflw_Data[Wrkflw_Data['Check Repeat 1'].str.contains('True', na=False, case=False)]
True_Items.to_excel("Output True_Items.xlsx", index = False)


# Pivoting  the data
Pivot_Overdue = pd.pivot_table(True_Items, index = ["Check if Closed 1", "Workflow Id", "Actor Role"],  values = ["Duration 1"], aggfunc=[np.sum,len])
print(Pivot_Overdue)

# Pivot table Sub totals
Pivot_Sub_Total = Pivot_Overdue.groupby(level='Workflow Id').sum().reset_index()
print(Pivot_Sub_Total)
# Remove existing columns names
Pivot_Sub_Total.columns = [''] * len(Pivot_Sub_Total.columns)
# Pivot_Sub_Total.index = [Pivot_Sub_Total.index, ['Total'] * len(Pivot_Sub_Total)]
print(Pivot_Sub_Total)
# Converting Pivot_Sub_Total to a Data Frame
Pivot_Sub_Total = pd.DataFrame(Pivot_Sub_Total)
len(Pivot_Sub_Total)
# Rename columns in Pivot_Sub_Total
Pivot_Sub_Total.columns = ['Workflow Id', 'Sum Of Duration', 'Role_Count']
print(Pivot_Sub_Total)

# Changing the column to date format for sorting
True_Items["Assigned Time (UTC)"] = pd.to_datetime(True_Items["Assigned Time (UTC)"])
True_Items["Action Time (UTC)"] = pd.to_datetime(True_Items["Action Time (UTC)"])
# Sorting based on 'Workflow Id', 'Assigned Time (UTC)' & 'Action Time (UTC)'
df1 = True_Items.sort_values(by=['Workflow Id', 'Assigned Time (UTC)'], ascending=True)
df2 = True_Items.sort_values(by=['Workflow Id', 'Action Time (UTC)'], ascending=True)
# Removing duplicates and retaining the needed record for each Workflow Id
df1 = df1.drop_duplicates(subset=['Workflow Id'], keep='first')
df2 = df2.drop_duplicates(subset=['Workflow Id'], keep='last')
df3 = df1[['Workflow Id', 'Assigned Time (UTC)']]
df4 = df2[['Workflow Id', 'Action Time (UTC)']]

# Getting Final Time details for each Workflow ID
df5 = pd.merge(df3, df4, on ='Workflow Id', how ='left')
df5['Duration'] = df5["Action Time (UTC)"] - df5["Assigned Time (UTC)"]

# Number of weekends logic
df5['Action_Time_Date'] = df5['Action Time (UTC)'].dt.date
df5['Assigned_Time_Date'] = df5['Assigned Time (UTC)'].dt.date
#len(pd.bdate_range(start="2020/12/16", end="2020/12/26", freq="C", weekmask="Sat Sun"))
df5['weekend'] = ''
for i in range(len(df5)):
    A = df5['Action_Time_Date'][i]
    print(A)
    B = df5['Assigned_Time_Date'][i]
    print(B)
    df5['weekend'][i] = len(pd.bdate_range(start=B, end=A, freq="C", weekmask="Sat Sun"))
    print(len(pd.bdate_range(start=B, end=A, freq="C", weekmask="Sat Sun")))

# Duration minus weekends
df5['Duration_Int'] = (df5['Duration'].astype(str).str[0:2]).astype(int)
df5['Duration minus weekends'] = df5['Duration_Int'] - df5["weekend"]
# df5[df5["Workflow ID"] == 'TME0011145242'].to_excel(r'jaja.xlsx',index=False)
# Rearrage the Columns in df5
df5 = df5[['Workflow Id','Assigned_Time_Date', 'Action_Time_Date', 'Duration', 'Duration_Int', 'weekend', 'Duration minus weekends']]

# Merge df5 and Pivot_Sub_Total based on Workflow Ids
df6 = pd.merge(df5['Workflow Id'], 
                      Pivot_Sub_Total[['Workflow Id', 'Sum Of Duration', 'Role_Count']], 
                      on ='Workflow Id', 
                      how ='left')

df5['Sum Of Duration'] = df6['Sum Of Duration']
df5['Role_Count'] = df6['Role_Count']
print(df5)

# Iterate over each row to generate Report Y/N:
# converting to integer for comparison
df5['Duration minus weekends'] = df5['Duration minus weekends'].astype(int)
df5['Role_Count'] = df5['Role_Count'].astype(int)
df5['Report Y/N'] = ''

for i in range(0,len(df5)):
    print(df5['Workflow Id'][i])
    if (((df5['Duration minus weekends'][i]) > 6.4) & ((df5['Role_Count'][i]) > 2)):
        df5['Report Y/N'][i] = 'Y'
    elif (((df5['Duration minus weekends'][i]) > 4.4) & ((df5['Role_Count'][i]) < 2)):
        df5['Report Y/N'][i] = 'Y'
    elif (df5['Duration minus weekends'][i]) > 6.5:
        df5['Report Y/N'][i] = 'Y'
    else:
        df5['Report Y/N'][i] = 'N'

print(df5)
df5.to_excel("Output Consolidated_Overdue.xlsx", index=False)

# Subset the Items to be reported 
df7 = df5[df5['Report Y/N'] == 'Y'].reset_index()
print(df7)
df8 = pd.merge(df7['Workflow Id'], 
                      #Data_BP_WrkFlw_Rprt[['Workflow Id','Trader ID', 'HR Country', 'HR FM/TM']],
                      Data_BP_WrkFlw_Rprt[['Workflow Id','Trader ID']], 
                      on ='Workflow Id', 
                      how ='left')
print(df8)
####
df7['Trader ID'] = df8['Trader ID']
# df7['Country'] = df8['HR Country']
# df7['Department'] = df8['HR FM/TM']
df7.to_excel("Output Summary_Temp.xlsx", index=False)



