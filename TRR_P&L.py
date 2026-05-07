# -*- coding: utf-8 -*-
"""
Created on Mon Oct 23 20:03:08 2023

@author: 1510806
"""


# import pandas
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


                                                                        #### TRR ####

# Data Extraction for TRR
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//TRR_P&L_Automation")
TRR_Data = pd.read_excel('Acknowledgers_21Sep23_081821.xlsx', sheet_name="Acknowledgers")
print(TRR_Data.shape)

# Data Extraction for Supdashboard
supd_Data = pd.read_csv("supdashboard_userprofilereport_2023-09-21 08_19_21.936.csv")
print(supd_Data.shape)

# Data Transformation
TRR_Data['Acknowledger_New'] = TRR_Data['Acknowledger'].str.strip()
TRR_Data['Acknowledger_New'] = TRR_Data['Acknowledger_New'].str[:7]
# TRR_Data['Acknowledger_New'] = [x[:7] for x in TRR_Data['Acknowledger_New']]

supd_Data_Analysis = supd_Data[['USER PSID','USER REGION', 'USER COUNTRY']]
supd_Data_Analysis['USER PSID'] = supd_Data_Analysis['USER PSID'].astype(str)
supd_Data_Analysis['USER PSID'] = supd_Data_Analysis['USER PSID'].str.strip()
supd_Data_Analysis['USER REGION'] = supd_Data_Analysis['USER REGION'].str.strip()
supd_Data_Analysis['USER COUNTRY'] = supd_Data_Analysis['USER COUNTRY'].str.strip()
# cols = supd_Data_Analysis.select_dtypes(object).columns
# supd_Data_Analysis[cols] = supd_Data_Analysis[cols].apply(lambda x: x.str.strip())

# convert to Int for vlookup
TRR_Data['Acknowledger_New'] = TRR_Data['Acknowledger_New'].astype(int)
supd_Data_Analysis['USER PSID'] = supd_Data_Analysis['USER PSID'].astype(int)

# Vlookup
# keep first duplicate row
supd_Data_Analysis = supd_Data_Analysis.drop_duplicates()
TRR_Vlookup_Data = pd.merge(TRR_Data['Acknowledger_New'], supd_Data_Analysis, how = 'left', left_on ='Acknowledger_New', right_on ='USER PSID')
# TRR_Data['Acknowledger_New'].merge(supd_Data_Analysis, how = 'right',  left_on ='Acknowledger_New', right_on ='USER PSID')
# TRR_Vlookup_Data = pd.merge(TRR_Data, supd_Data_Analysis, left_on ='Acknowledger_New', right_on ='USER PSID', how = 'Left')
# TRR_Vlookup_Data_Check = TRR_Vlookup_Data[['Acknowledger_New','USER PSID', 'USER REGION', 'USER COUNTRY']]

# Retaining columns to be included
TRR_Vlookup_Data = TRR_Vlookup_Data[['Acknowledger_New', 'USER REGION', 'USER COUNTRY']]
TRR_Vlookup_Data.columns

# Add the New columns to TRR Data 
TRR_Data['Acknowledger_New'] = TRR_Vlookup_Data[['Acknowledger_New']]
TRR_Data['USER REGION'] = TRR_Vlookup_Data[['USER REGION']]
TRR_Data['USER COUNTRY'] = TRR_Vlookup_Data[['USER COUNTRY']]

# Writing output to excel
# TRR_Data['Acknowledger'] = TRR_Data['Acknowledger_New']
# Retaining needed columns alone
TRR_Data = TRR_Data[['Acknowledger', 'Acknowledger_New', 'USER REGION', 'USER COUNTRY', 'Workflow Type', 'Business Group', 'Business', 'Sub Business', 'Desk', 'Entity Country', 'Type', 'Portfolio Name', 'Portfolio Unique Name', 'Source System (Portfolio)', 'Portfolio Instance', 'Source System Entity Name', 'Legal Entity Country']]
TRR_Data.to_excel("TRR_Data_Output.xlsx", index=False)




                                                                        #### P&L ####

# Data Extraction for TRR
PL_Data = pd.read_excel('FO_User_List__21Sep23_081830.xlsx', sheet_name="FO_User_List")
print(PL_Data.shape)

# Sup data already extracted in previous step

# Data Transformation
PL_Data['PSID-Name_New'] = PL_Data['PSID-Name'].str.strip()
PL_Data['PSID-Name_New'] = PL_Data['PSID-Name_New'].str[:7]

# convert to Int for vlookup
PL_Data['PSID-Name_New'] = PL_Data['PSID-Name_New'].astype(int)

# Vlookup
PL_Vlookup_Data = pd.merge(PL_Data['PSID-Name_New'], supd_Data_Analysis, how = 'left', left_on ='PSID-Name_New', right_on ='USER PSID')

# Retaining columns to be included
PL_Vlookup_Data = PL_Vlookup_Data[['PSID-Name_New', 'USER REGION', 'USER COUNTRY']]
PL_Vlookup_Data.columns

# Add the New columns to P&L Data 
PL_Data['PSID-Name_New'] = PL_Vlookup_Data[['PSID-Name_New']]
PL_Data['USER REGION'] = PL_Vlookup_Data[['USER REGION']]
PL_Data['USER COUNTRY'] = PL_Vlookup_Data[['USER COUNTRY']]

# Writing output to excel
# Retaining needed columns alone
PL_Data = PL_Data[['PSID-Name', 'PSID-Name_New', 'USER REGION', 'USER COUNTRY', 'Role', 'Role Type', 'Workflow Type', 'Report Label', 'Business Group', 'Business', 'Sub Business', 'Desk', 'Country', 'Frequency', 'Concurrent (Approval/Review & Acceptance)']]
PL_Data.to_excel("PL_Data_Output.xlsx", index=False)
