# -*- coding: utf-8 -*-
"""
Created on Wed Mar 27 10:39:07 2024

@author: 1510806
"""
# import pandas
import pandas as pd
import numpy as np
import os
import time
import openpyxl
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
import pandas as pd
import win32com.client as win32
import time
import sys
import subprocess
import os
from datetime import date
import numpy as np
import win32com.client

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//EUC Monthly Prep//Python Script")

print("Download the EUC register from EUC Portal")
# yyyy-mm-dd
print("Change the Start_Date & End_Date before running the script")
Start_Date = pd.to_datetime('31-Dec-2024', format='%d-%b-%Y')
End_Date = pd.to_datetime('31-Jan-2025', format='%d-%b-%Y')
print("Start_Date: ", Start_Date)
print("End_Date: ", End_Date)

# Reading the Raw Riz KCI File with all data
# Download the EUC register from EUC Portal:
print("Change the Excel data before running")  
Raw_Euc = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//EUC Monthly Prep//Python Script//EUC Register Report-08-Dec-2024.xlsx')
# Reading specific data alone from the sheet
Raw_Euc_Data = pd.read_excel(Raw_Euc, 'EUC Register - Detailed')
# BAckup can be used in case of error in script to initialize Raw_Euc_Data quickly
Raw_Euc_Data_Backup = Raw_Euc_Data
# Raw_Euc_Data = Raw_Euc_Data_Backup
print("Shape of Raw_Euc_Data: ", Raw_Euc_Data.shape)

# Filter GBS VERTICAL column and choose Securities Services
Raw_Euc_Data = Raw_Euc_Data[Raw_Euc_Data['GBS VERTICAL'].str.contains("Securities Services", na=False, case=False)]

# Primary Country Using The EUC column - Only choose GBS India
Raw_Euc_Data = Raw_Euc_Data[Raw_Euc_Data['PRIMARY COUNTRY USING THE EUC'].str.contains("GBS India", na=False, case=False)]

# Then filter the expiry date column for next month (e.g. in July,check  expiring document in August)
Raw_Euc_Data['EXPIRY DATE'] = pd.to_datetime(Raw_Euc_Data['EXPIRY DATE'], format='%d-%b-%Y')
Raw_Euc_Data = Raw_Euc_Data[(Raw_Euc_Data['EXPIRY DATE'].ge(Start_Date)) & (Raw_Euc_Data['EXPIRY DATE'].le(End_Date))]

# Refer to APPLICATION TYPE (column AF ) column to differentiate EUC &ECN. Software and spreadsheet are EUC. ECN will be tagged as ECN/FTECN.
EUC = Raw_Euc_Data[Raw_Euc_Data['APPLICATION TYPE'].str.contains("Software|Spreadsheet", na=False, case=False)]
EUC["EUC|ENC"] = "EUC"

ENC = Raw_Euc_Data[Raw_Euc_Data['APPLICATION TYPE'].str.contains("ECN|FTECN", na=False, case=False)]
ENC["EUC|ENC"] = "ENC"

Final_Data = EUC.append(ENC)

# Rearragne the columns
Final_Data = Final_Data[['EUC REGISTER ID',	'EUC APPLICATION NAME',	'EUC OWNER Bank ID', 'PEOPLE MANAGER Bank ID', 'REGISTERED DATE', 'EXPIRY DATE', 'EUC|ENC']]

# Shape of Final_Data data
print("Shape of Final_Data: ", Final_Data.shape)

# Send email - include EUC/ECN ID, Name, Owner, and date.
unique_Bank_Ids = Final_Data['EUC OWNER Bank ID'].astype(int).unique()
unique_Mngr_Ids = Final_Data['PEOPLE MANAGER Bank ID'].astype(int).unique()


# Reset Index of Final Data frame
Final_Data.reset_index(drop=True, inplace=True)
outlook = win32.Dispatch('outlook.application')
mail = outlook.CreateItem(0)
Sub_Date = End_Date.strftime('%d-%b-%Y')
subject = 'Reminder for EUC and ECN expiring in ' + " " + "-" + " "+ str(Sub_Date) + ''
# Recipients for to
mail.To = str(unique_Bank_Ids)
mail.Subject = subject
recipients = ['Lee, Hoe Ming <Lee.Hoe-Ming@sc.com>; Zaini, Mohd Rizuwan <MohdRizuwan.Zaini@sc.com>; Ang, Sin Tat <SinTat.Ang@sc.com>']
recipients.append(str(unique_Mngr_Ids))
mail.CC = "; ".join(recipients)
mail.Sensitivity = 3
result = Final_Data.to_html()
mail.HTMLBody = """
        <html>
        <body>
        Good Day,
        <br></br>
        <br></br>I hope you are doing well.<br></br>
        <br></br>Wish to bring to your notice that the below EUCs and ECNs are close to their renewal dates.<br></br>
        <br></br>Please arrange for their renewal before the due dates.<br></br>

<!DOCTYPE html>
 <html>
  <head>
    <title>Title of the document</title>
    <style>
      table,
      th,
      td {
        padding: 10px;
        border: 1px solid black;
        border-collapse: collapse;
      }
    </style>
  </head>
        <th style="text-align:center" > """    + result +     """  </th>
</html>
        <br>Thanks & Regards,</br>
        <br>Dinesh Charan</br>
        </body>
        </html>
        """
name = str(subject)
mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//EUC Monthly Prep//Python Script'+'//'+name+'.msg')

print( """For any queries by team, refer to Navaneeth.PK@sc.com and EUCPolicyGovernance@exchange.standardchartered.com """)



