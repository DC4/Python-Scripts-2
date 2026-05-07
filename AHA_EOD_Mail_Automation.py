# -*- coding: utf-8 -*-
"""
Created on Fri Aug  5 17:37:54 2022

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
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

from datetime import date
import numpy as np

# df1 = pd.read_excel('AHA_Data.xlsx')
df1 = pd.read_excel('AHA defect-Jan-2023.xlsx')
# df1 = pd.read_excel('AHA defect-dec,2022.xlsx', sheet_name = 'Chaser Emails ')
df1 = df1[df1['EOD Defect Count'] > 0]

unique_ID = df1['Bank ID'].unique()

for each in unique_ID:
    print (each)

# To access cardnumbers one by one - include in for loop
for i in range(len(unique_ID)):
    # Framing data set unique to the Business Issue owner
    df2 = df1.loc[df1['Bank ID'] == unique_ID[i]]
    # Reset Index
    df2.reset_index(drop=True, inplace=True)
    Id = df2['Bank ID'].iloc[0]
#    Defect_count = df2['Defect_count'].iloc[0]
#    Date = df2['Date'].iloc[0]
    # Converts date to the needed format
    # Date = Date.strftime('%Y-%m-%d')
    today = date.today().strftime('%Y-%m-%d')
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    # Including Transaction date in the subject to prevent overwriting of the mail while saving
    subject = 'AHA EOD email summary ' + " " + "-" + " "+ str(Id) + ''
    # Recipients for to
    mail.To = str(df2['Bank ID'].iloc[0])
    mail.Subject = subject
    # Recipients for cc
    #recipients = ['Dinesh.Charan@sc.com', 'Xavier.Dionette-Marie@sc.com']
    # recipients = ['1510806']
    recipients = ['FM FO CCG Non Hub <FMFOCCGNonHub@sc.com>; 1510806']
    mail.CC = "; ".join(recipients)
    mail.Sensitivity = 3
    result = df2.to_html()
    mail.HTMLBody = """
        <html>
        <body>
        Good Day,
        <br></br>
        <br></br>I hope you are doing well.<br></br>
        <br></br>We are conducting a control sample testing (CST) on the end of the day email summary for colleagues who have logged in to VPN and are working from home.<br></br>
        <br></br>As per below VPN records, you have logged on remotely and approved as an AHA staff. However, I am unable to find your end of the day email summary. Can you please confirm on the below date if:<br></br>
         <br></br>-	you’re working from home and not dealing?<br></br>
         -	you’re working from office and logged to VPN after working hours for non-dealing activities. <br></br><br></br>

     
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
        <p><b>Please provide your updates by 17 Feb 2023. Please ignore if responded already.</b></p>
        <br>Thanks & Regards,</br>
        <br>Nikita</br>
        </body>
        </html>
        """
    name = str(subject)
    #mail.Categories='Red category'
    #mail.Save()
    #mail.Send()
    #mail.Move(Mails_To_Send_AHA_EOD)
    # Declaring directory to store draft mails
    mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//AHA_Mails'+'//'+name+'.msg')