# -*- coding: utf-8 -*-
"""
Created on Tue May 23 00:24:17 2023

@author: 1663801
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

os.chdir("C://Users//1526627//OneDrive - Standard Chartered Bank//Desktop//PLAN-140918")

# root=Tk()
# root.title('EUC')
# root.withdraw()
# root.attributes('-topmost',True)
# #Specify folder where files are saved
# path=filedialog.askdirectory(title='Select Folder')

                                                    ##### 140918-ISDA #####
# Fetching raw data
# file=path+"/"+"2023.Q1 Trader Mandate-AFO review-PLAN 140918.xlsx"
# data_Workflow=pd.read_excel(file, sheet_name = "BP_WorkFlow_Report")
os.chdir("C://Users//1526627//OneDrive - Standard Chartered Bank//Desktop//PLAN-140918")
AFO_review = pd.read_excel('2023.Q2 Trader Mandate-AFO review-PLAN 140918.xlsx', sheet_name = "BP_WorkFlow_Report")

# Get the unique values
Unique_Trader_PSID = AFO_review['Trader PSID-Name'].unique()
Unique_Trader_PSID = pd.DataFrame(Unique_Trader_PSID)
Unique_Trader_PSID[['Trader Bank ID','Name']] = Unique_Trader_PSID[0].str.split('-',expand=True)
# Rename column names
Unique_Trader_PSID.rename(columns = {0:'Trader PSID-Name'}, inplace = True)
# Display dataframe
print(Unique_Trader_PSID)
# HR file Access
os.chdir("C://Users//1526627//OneDrive - Standard Chartered Bank//Desktop//PLAN-140918//Training and Trader Mandate report")
HR_Data = pd.read_excel('Trader_Mandate_Details_New.xlsx')
# Filter Trade Mandate for latest data
# HR_Data = HR_Data[HR_Data['Stage'].str.contains('Active', na=False, case=False)]
# HR_Data[HR_Data['Trader Name'] == '1003478 - Kai Lin']
# Changing the column to date format for sorting
HR_Data["Completion Date"]= pd.to_datetime(HR_Data["Completion Date"])
# Sorting based on NAme, Year and Date
HR_Data = HR_Data.sort_values(by=['Trader Name', 'Year', 'Completion Date'], ascending=True)
# HR_Data = HR_Data.sort_values(by=['Trader Name','Completion Date'], ascending=True)
# Removing duplicates and retaining the latest record for each Trader Name
HR_Data = HR_Data.drop_duplicates(subset=['Trader Name'], keep='last')
# gg = HR_Data[HR_Data['Trader Name'] == '1003478 - Kai Lin']
# gg
# gg.to_excel(r'gg.xlsx',index=False)
# HR_Data[HR_Data['Trader Name'] == '1003478 - Kai Lin']
# HR_Data = HR_Data[HR_Data['Year'] >= 2023]
# HR_Data = HR_Data[HR_Data['FX At-Fix Order Handler'].str.contains('Yes', na=False, case=False)]
# Removing leading and trainling spaces
Unique_Trader_PSID['Trader Bank ID'] = Unique_Trader_PSID['Trader Bank ID'].str.strip()
HR_Data['Trader Bank ID'] = HR_Data['Trader Bank ID'].apply(lambda x: int(x))
HR_Data['Trader Country of Domicile'] = HR_Data['Trader Country of Domicile'].str.strip()
HR_Data['Business Function of Creator'] = HR_Data['Business Function of Creator'].str.strip()
# Converting to int for merging
Unique_Trader_PSID['Trader Bank ID'] = Unique_Trader_PSID['Trader Bank ID'].astype(int)
# Creating temporary HR data without duplicates for Trader Country
HR_Temp = HR_Data[['Trader Bank ID','Business Function of Creator','Trader Country of Domicile','FX At-Fix Order Handler','Stage']].drop_duplicates()

# Getting Trader Country details from the HR File
Trader_Country = pd.merge(Unique_Trader_PSID['Trader Bank ID'], 
                      HR_Temp[['Trader Bank ID','Trader Country of Domicile']], 
                      on ='Trader Bank ID', 
                      how ='left')
# Appending Country details to Base dataset
Unique_Trader_PSID['Trader Country'] = Trader_Country['Trader Country of Domicile']

# Getting Trader Business details from the HR File
Trader_Biz = pd.merge(Unique_Trader_PSID['Trader Bank ID'], 
                      HR_Temp[['Trader Bank ID','Business Function of Creator']], 
                      on ='Trader Bank ID', 
                      how ='left')
# Appending Business details to Base dataset
Unique_Trader_PSID['Trader Business'] = Trader_Biz['Business Function of Creator']

# Training report data
os.chdir("C://Users//1526627//OneDrive - Standard Chartered Bank//Desktop//PLAN-140918//Training and Trader Mandate report")
Train_Data = pd.read_excel('2023 Q2 Training Attestation (updated).xlsx')
# Removing leading and trainling spaces
Train_Data['Bank ID'] = Train_Data['Bank ID'].apply(lambda x: int(x))
# Creating temporary HR data without duplicates for Trader Country
Train_Temp = Train_Data[['Bank ID','Date of Training Session attended / Date of materials read','Attended Training Session']].drop_duplicates()
# Rename column names
Train_Temp.rename(columns = {'Bank ID':'Trader Bank ID'}, inplace = True)

# Getting Trader Country details from the Train File
Trader_Attest_Dt = pd.merge(Unique_Trader_PSID['Trader Bank ID'], 
                      Train_Temp[['Trader Bank ID','Date of Training Session attended / Date of materials read']], 
                      on ='Trader Bank ID', 
                      how ='left')
# Appending Attestation date details to Base dataset
Unique_Trader_PSID['Attestation made on'] = Trader_Attest_Dt['Date of Training Session attended / Date of materials read']

# Getting Trader Comments details from the Train File
Trader_Comments = pd.merge(Unique_Trader_PSID['Trader Bank ID'], 
                      Train_Temp[['Trader Bank ID','Attended Training Session']], 
                      on ='Trader Bank ID', 
                      how ='left')
# Appending Attestation date details to Base dataset
Unique_Trader_PSID['Check comments'] = Trader_Comments['Attended Training Session']

# Getting Trader FX details from the HR File
Trader_FX = pd.merge(Unique_Trader_PSID['Trader Bank ID'], 
                      HR_Temp[['Trader Bank ID','FX At-Fix Order Handler']], 
                      on ='Trader Bank ID', 
                      how ='left')
# Appending Business details to Base dataset
Unique_Trader_PSID['FX At-Fix order handler'] = Trader_FX['FX At-Fix Order Handler']

# Getting Trader Stage details from the HR File
Trader_Stage = pd.merge(Unique_Trader_PSID['Trader Bank ID'], 
                      HR_Temp[['Trader Bank ID','Stage']], 
                      on ='Trader Bank ID', 
                      how ='left')
# Appending Business details to Base dataset
Unique_Trader_PSID['Trader Mandate included AFOs? (Y/N)'] = Trader_Stage['Stage']

os.chdir("C://Users//1526627//OneDrive - Standard Chartered Bank//Desktop//PLAN-140918")
# Writing Output to Excel the unique PSIDs
Unique_Trader_PSID.to_excel(r'Final_Trader_Output.xlsx',index=False)



