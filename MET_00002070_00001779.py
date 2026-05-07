# -*- coding: utf-8 -*-
"""
Created on Tue Jun 20 20:01:50 2023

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
import numpy as np
import pandas as pd
from tkinter import Tk
from tkinter import filedialog
import os as os
import datetime

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET_00002070_00001779")

# Fetching raw Base data
Base_BP_WorkFlow_Report= pd.read_excel('Data BPWorkFlowReport_2023-06-14 00_41_36.473.xlsx', sheet_name = "BP_WorkFlow_Report")
print(Base_BP_WorkFlow_Report)

# Filter for 'Workflow Status' as 'Pending COO Clarification'
Pending_COO = Base_BP_WorkFlow_Report[Base_BP_WorkFlow_Report['Workflow Status'] == 'Pending COO Clarification']

# Retaining only needed columns - BP_WorkFlow_Report
Pending_COO_1 = Pending_COO[['Workflow ID', 'Workflow Status', 'Workflow Event Status', 'Workflow Initiated (UTC)', 'FO Staff\'s Country', 'Trader ID (PS ID)', ]]
print(Pending_COO_1.columns)
Pending_COO_1.to_excel("Output BP_WorkFlow_Report.xlsx", index=False)

# Outstanding Workflows
# Fetch the needed information and rename the columns
Pending_COO_2 = Pending_COO[['Workflow ID', 'Original FO Staff PSID-Name', 'FO Staff\'s Country', 'Workflow Event Status', 'Workflow Initiated (UTC)']]
Pending_COO_2[['FM / TM']] = 'FM'
Pending_COO_2.columns = ["Workflow ID",	"Trader PSID-Name",	"Trader's Country",	"Workflow Status",	"Workflow Initiated (UTC)",	"FM / TM"]
print(Pending_COO_2.columns)
# Fetch the base Outstanding_Workflows
Base_Outstanding_Workflows = pd.read_excel('Outstanding Data BPWorkFlowReport_(Working File)2023-06-14 00_41_36.473.xlsx', sheet_name = "Outstanding Workflows")
print(Base_Outstanding_Workflows)
print(Base_Outstanding_Workflows.shape)
# Append the new data to the base Outstanding_Workflows
Base_Outstanding_Workflows = Base_Outstanding_Workflows.append(Pending_COO_2)
print(Base_Outstanding_Workflows.shape)
# out
searchfor = ['Pending COO Clarification']
Base_Outstanding_Workflows = Base_Outstanding_Workflows[Base_Outstanding_Workflows['Workflow Status'].str.contains(('|'.join(searchfor)), na=False, case=False)]
Base_Outstanding_Workflows.to_excel("Output Base_Outstanding_Workflows.xlsx", index = False)

# Count the country details

# Piv_Out_Wrkflw = Base_Outstanding_Workflows.groupby(['Trader\'s Country'], as_index=True)['Trader\'s Country'].count()
Piv_Out_Wrkflw = Base_Outstanding_Workflows.groupby(['Trader\'s Country']).count().reset_index()
Piv_Out_Wrkflw = Piv_Out_Wrkflw[['Trader\'s Country', 'Workflow ID']]
Piv_Out_Wrkflw.columns = ["Trader\'s Country", "Count"]
print(Piv_Out_Wrkflw)
# Piv_Out_Wrkflw = pd.DataFrame(Piv_Out_Wrkflw)
# Piv_Out_Wrkflw.columns = ["Count"]
# print(Piv_Out_Wrkflw.shape)
# out
Piv_Out_Wrkflw.to_excel("Output Pivot_Out_Wrkflw.xlsx", index = False)

# ss = Base_Outstanding_Workflows.groupby(by=['Trader\'s Country'])
# Base_Outstanding_Workflows.groupby('Trader\'s Country').sum()
# Base_Outstanding_Workflows[['Trader\'s Country']].sum()
# Trader_Country = pd.merge(Wrkflw_Data['Workflow ID'], 
#                       Data_BP_WrkFlw_Rprt[['Workflow ID','Workflow Status']], 
#                       on ='Workflow ID', 
#                       how ='left')
# https://sparkbyexamples.com/pandas/pandas-groupby-count-examples/?expand_article=1

# Mailing to BORMs

# Mailing to the audience for pending file uploads
##################     Mailing to BORMs   #################
# today = date.today().strftime("%b %Y")
Current_Date_Formatted = datetime.datetime.today().strftime ('%d-%m-%Y')
outlook = win32.Dispatch('outlook.application')
mail = outlook.CreateItem(0)
# Framing the mail
star = "**"
subject =  "TME Pending Workflows as of " + str(Current_Date_Formatted)
to_recipients = ['De Wind, Scott Darrell; Charan, Dinesh']
mail.To = "; ".join(to_recipients)
mail.Subject = subject
# Recipients for cc
#recipients = ['Dinesh.Charan@sc.com', 'Xavier.Dionette-Marie@sc.com']
cc_recipients = ['De Wind, Scott Darrell; Charan, Dinesh']
mail.CC = "; ".join(cc_recipients)
mail.Sensitivity = 3
Base_Outstanding_Workflows = Base_Outstanding_Workflows.reset_index(drop=True)
result = Base_Outstanding_Workflows.to_html()
mail.HTMLBody = """
        <html>
        <body>
        Dear All,
        <br></br>
        <br>Good Day. </br>
        <br></br>
        <br>We noticed below workflows are pending and have not been closed in FMSW.</br>
        <br></br>
        <br>Seeking your kind assistance to follow up on the below, please refer the attached file for further details.</br>
      <br>
     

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
        <p><b>Please provide your updates ASAP.</b></p>
        <br>Thanks & Regards,</br>
        <br>Scott</br>
        </body>
        </html>
        """
        # mail.Display()
name = str(subject)
# Declaring directory to store draft mails
mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET_00002070_00001779//'+'//'+name+'.msg')
