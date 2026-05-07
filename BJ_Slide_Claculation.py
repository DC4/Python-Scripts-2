# -*- coding: utf-8 -*-
"""
Created on Mon Jun 27 09:53:17 2022

@author: 1510806
"""


import openpyxl
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
import pandas as pd
import win32com.client as win32
import time
import subprocess
import os
from datetime import date
import numpy as np
from datetime import datetime, timedelta
from pandas.tseries.offsets import *

####################################################################################################

print("BJ Report May")
print("Filter Manually in Step 37 - BJ_Data_Pivot - include anything if necessary")
print("Change the path in os.chdir for the latest folder reference")
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

BJ_Data = pd.read_excel('BJ Report  Apr.xlsx')
print(BJ_Data['Bank ID'].nunique())
print(BJ_Data['Product Desk'].nunique())
print(BJ_Data['Product Desk'].unique())

print("Filter Manually here")
BJ_Data_Pivot = BJ_Data[(BJ_Data["Product Desk"]=="CCIB Financial Markets") | (BJ_Data["Product Desk"]=="Sales") | (BJ_Data["Product Desk"]=="Macro")]
print(BJ_Data_Pivot['Product Desk'].unique())
print(BJ_Data_Pivot['Product Desk'].nunique())

Total_Sample_Size_User = (BJ_Data_Pivot['Bank ID'].nunique())
Total_Sample_Size_Instances = len(BJ_Data_Pivot)

BJ_Data_Pivot_1 = BJ_Data_Pivot[(BJ_Data_Pivot["Exceptions"]=="Y") | (BJ_Data_Pivot["Exceptions"]=="Pending")]

# Output
Percentage_User_with_Exception = (No_of_User_Exceptions / Total_Sample_Size_User)*100
Percentage_Total_Exception_Instances = (Total_No_Exceptions / Total_Sample_Size_Instances)*100
No_of_User_Exceptions = BJ_Data_Pivot_1['Bank ID'].nunique()
Total_No_Exceptions = len(BJ_Data_Pivot_1)
Total_Sample_Size_User = (BJ_Data_Pivot['Bank ID'].nunique())
Total_Sample_Size_Instances = len(BJ_Data_Pivot)

print(Percentage_User_with_Exception)
print(Percentage_Total_Exception_Instances)
print(No_of_User_Exceptions)
print(Total_No_Exceptions)
print(Total_Sample_Size_User)
print(Total_Sample_Size_Instances)

print("Filter Manually in Step 37 - BJ_Data_Pivot - include anything if necessary")

# Pivot BJ1
pivot_BJ = pd.pivot_table(
    data=BJ_Data_Pivot_1,
    index='Bank ID',
    values='Exceptions',
    aggfunc='count'
)

BJ_Data_Pivot_2 = BJ_Data_Pivot_1[['Bank ID', 'Region', 'Country', 'Rootcause:\na. Aware of the requirement but intentionally not dialing in; \nb. Aware of the requirement but forgot to dial in; \nc. Unaware of/ misinterpreted the requirement; \nd. Others - Specify', 'Does the exception leads to an transaction\n[Y-YES/N-NO]', 'Nature of call\n[Internal/External]']]

# Country and Region Mapping
CtryRegionMap = pd.read_excel('CtryRegionMap.xlsx')
Cntry_Short_Form = pd.read_excel('Cntry_Short_Form.xlsx')
BJ_Data_Pivot_2 = BJ_Data_Pivot_2.merge(CtryRegionMap, left_on='Country', right_on='Countries')
BJ_Data_Pivot_2 = BJ_Data_Pivot_2.merge(Cntry_Short_Form, left_on='Country', right_on='Cntry')
BJ_Data_Pivot_3 = BJ_Data_Pivot_2[['Bank ID', 'Region_y', 'Abbreviation', 'Rootcause:\na. Aware of the requirement but intentionally not dialing in; \nb. Aware of the requirement but forgot to dial in; \nc. Unaware of/ misinterpreted the requirement; \nd. Others - Specify', 'Does the exception leads to an transaction\n[Y-YES/N-NO]', 'Nature of call\n[Internal/External]']]
# Replace column names
BJ_Data_Pivot_3.columns = BJ_Data_Pivot_3.columns.str.replace('Region_y', 'Region')
BJ_Data_Pivot_3.columns = BJ_Data_Pivot_3.columns.str.replace('Abbreviation', 'Country')
BJ_Data_Pivot_3 = BJ_Data_Pivot_3.replace(np.nan, '', regex=True)
BJ_Data_Pivot_3

BJ_Data_Pivot_4 = BJ_Data_Pivot_3.groupby(['Bank ID','Region', 'Country', 'Rootcause:\na. Aware of the requirement but intentionally not dialing in; \nb. Aware of the requirement but forgot to dial in; \nc. Unaware of/ misinterpreted the requirement; \nd. Others - Specify', 'Does the exception leads to an transaction\n[Y-YES/N-NO]', 'Nature of call\n[Internal/External]'])['Bank ID'].count()
BJ_Data_Pivot_5 = BJ_Data_Pivot_4.rename(columns = {'Bank ID':'Exception'}, inplace = True)
BJ_Data_Pivot_6 = BJ_Data_Pivot_5.to_frame().reset_index()
# Rename columns
BJ_Data_Pivot_6.columns = ['Bank ID','Region', 'Country', 'Rootcause:\na. Aware of the requirement but intentionally not dialing in; \nb. Aware of the requirement but forgot to dial in; \nc. Unaware of/ misinterpreted the requirement; \nd. Others - Specify', 'Does the exception leads to an transaction\n[Y-YES/N-NO]', 'Nature of call\n[Internal/External]', 'Exceptions_Count']

# Sort
BJ_Data_Pivot_6 = BJ_Data_Pivot_6.sort_values('Exceptions_Count', ascending=False)
BJ_Data_Pivot_6.to_excel("BJ_Data_Pivot_6.xlsx")

# All numbers needed
Stat = {'Attribute':['Percentage_User_with_Exception', 'Percentage_Total_Exception_Instances', 'No_of_User_Exceptions', 'Total_No_Exceptions', 'Total_Sample_Size_User', 'Total_Sample_Size_Instances'], 
        'Value':[Percentage_User_with_Exception, Percentage_Total_Exception_Instances, No_of_User_Exceptions, Total_No_Exceptions, Total_Sample_Size_User, Total_Sample_Size_Instances]}

# Create DataFrame
Stat_df = pd.DataFrame(Stat)
# Print the output.
print(Stat_df)

