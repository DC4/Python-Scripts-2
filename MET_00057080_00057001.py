# -*- coding: utf-8 -*-
"""
Created on Wed Jun 14 13:29:34 2023

@author: 1510806
"""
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
import datetime
import zipfile
import pandas as pd
import glob

# os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001")

                                                        ##### MET-00057001 #####
 
# read the dataset using the compression zip
# df = pd.read_csv('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001//April 2023')
# Read the data
# path = r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001//April 2023' # use your path
# all_files = glob.glob(os.path.join(path, "*.csv"))
# df_001 = pd.concat((pd.read_csv(f) for f in all_files), ignore_index=True)
# print(df_001)

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET_00057080_00057001")

# Fetching raw Base data
df_001 = pd.read_excel('Book1.xlsx')
print(df_001)

# display dataset
print(df_001.head())

# To Group By STRUCTURE_ID and NOTIONALUSD

# STRUCTURE_ID_Grpby = df_001.groupby(['STRUCTURE_ID', 'NOTIONALUSD']).sum().reset_index()
# Group by
STRUCTURE_ID_Grpby = df_001.groupby(['STRUCTURE_ID'])['NOTIONALUSD'].sum().reset_index()
STRUCTURE_ID_Grpby[['STRUCTURE_ID']] = STRUCTURE_ID_Grpby[['STRUCTURE_ID']].astype(int)
STRUCTURE_ID_Grpby[['STRUCTURE_ID', 'NOTIONALUSD']]
# Filter for STRUCTURE_ID where NOTIONALUSD > 500 mill
STRUCTURE_ID_Grpby_Final = STRUCTURE_ID_Grpby.loc[STRUCTURE_ID_Grpby['NOTIONALUSD'] > 500000000]

# Obtain rows from the base dataset where STRUCTURE_ID cumulatively has NOTIONALUSD > 500 mill
Final_500 = df_001[df_001['STRUCTURE_ID'].isin(STRUCTURE_ID_Grpby_Final['STRUCTURE_ID'])]

# Write output
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET_00057080_00057001")
Final_500.to_excel("Output 001.xlsx", index=False)

                                                        ##### MET-00057080 #####
 
# read the dataset using the compression zip
# df = pd.read_csv('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001//April 2023')
# Read the data
# path = r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001//MET-00057080' # use your path
# all_files = glob.glob(os.path.join(path, "*.xlsx"))
# df_080 = pd.concat((pd.read_excel(f, sheet_name = 'BP_WorkFlow_Report') for f in all_files), ignore_index=True)
# print(df_080)

# Fetching raw Base data
df_080 = pd.read_excel('BPWorkFlowReport_2023-05-05 06_15_59.758.xlsx', sheet_name = "BP_WorkFlow_Report")
print(df_080)

# display dataset
print(df_080.head())

# Filter for notional amount > 500 Million
# To add additional strings as required for filtering
print("To add additional strings as required for filtering in the 'searchfor' list")
searchfor = ['Static data issue - parent company categorised',
'False Exception - Static Data - Parent is categorised.  Remediation to categorise subs in ongoing.',
'False breach - static data issue (client is MIFID categorised )',
'False Exception - Static Data - Entity is MiFID categorised',
'False breach - static data issue (client is MIFID catgorised)',
'False exception - static data. Fund manager is categorised',
'Fund manager is categorised',
'False Exception - Static Data - Historic trade from 2013, no amendments noted',
'False Exception - Static Data - Remediation in progress',
'False Exception - Static Data - Remediation in progress.',
'False Exception - Rule - Static Data - Product out of scope',
'WMPS - out of scope',
'Product Out of Scope (WMPS)',
'False Exception - Static Data - Historic trades, confirmed no amendments',
'Adenike took the necessary action before executing the transaction.',
'Adenike took the necessary precautions before trading.',
'False Exception - Static Data - Product out of scope, remediation in progress',
'Booked to incorrect SCB entity, has been amended',
'False Exception - Static Data - Historic trade, no amendments noted',
'Support team just confirmed it is technical issue. No real breach. ',
'False Exception - Rule - Static Data - Product out of scope (spot)',
'Product out of scope - spot.',
'False exception - Static data . No economic changes as per email',
'Am aware, and no fault of sales',
'have taken note . ',
'False Exception - Static Data - Historic trades, no amendments',
'Colleague as informed me that the check was made, although this is nearly 2 years old, and we dont have a screenshot. I am satisfied with this explanation, especially as the other instances of this situation have been sighted as false positives ',
'Colleague has shared screenshot - please mark this as a False Positive, and remove from any further workflow ',
'Trade screenshot sent- please mark this as a false positive- it is NOT a correct breach ',
'False Exception - Static Data - Deposits out of scope',
'False exception - Static Data (trade updates in back end system but no economic change)',
'False exception - Static Data (trade updates in back end system but no economic changes)',
'False Exception (Static Data) -  Trade from 2019, no economical changes',
'False Exception: trade updates in back end system but no economic changes as per the email',
'not a true breach',
'Product out of scope - SPOT',
' discussed with FM BORM. No further action needed',
'False exception - static data',
'Product Out of Scope ',
'False Exception - Product out of scope - Loan',
'False Exception - Static Data - Product out of scope',
'Product out of scope',
'False Exception - Static Data - Parent is categorised']

df2 = df_080[~df_080['Prev Actor Comments'].str.contains(('|'.join(searchfor)), na=False, case=False)]
df2

# Write output
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET_00057080_00057001")
df2.to_excel("Output 080.xlsx", index=False)





