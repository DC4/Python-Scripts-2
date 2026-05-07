# -*- coding: utf-8 -*-
"""
Created on Fri Mar 14 13:47:14 2025

@author: 1510806
"""

# -*- coding: utf-8 -*-
"""
Spyder Editor

This is a temporary script file.
"""

# import pandas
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
import time 
 
# store starting time 
begin = time.time() 


print("To get ready excel data for Today and Yesterday - REMOVE top blank row in Today's Excel")
print(
'''
Replace -> 10042025 to 11042025
Replace -> 09042025 to 10042025
Replace -> "Prev. Day FSR(As of Snapshot Date 09-Apr-2025)", "Prev. Day FSR(As of Snapshot Date 10-Apr-2025)"
Replace -> "FSR_Elevation_10Apr25.xlsx", "FSR_Elevation_11Apr25.xlsx"
Replace -> "data as of 09th Apr and 08th Apr 2025", "data as of 10th Apr and 09th Apr 2025"
Replace -> "FSR_Elevation_asof_10Apr25.xlsx" to "FSR_Elevation_asof_11Apr25.xlsx"
'''
)
print("Change the sheet name in both excels - Today & Yesterday - change the date in line 48 & 52")
print("To change the date in line 86, 87, 125, 126, 129, 161")
print ("In - FSR_Elevation_23Feb25.xlsx - Colour column H & AD to green")

# os.chdir('C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\SPM - BAU\\4 - FSR KT\\Py_Workings')
os.chdir('C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\SPM - BAU\\4 - FSR KT\\Py_Workings')

# Reading the Raw Riz KCI File with all data
# Today = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//SPM - BAU//4 - FSR KT//Py_Workings//Today.xlsx')
Today = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//SPM - BAU//4 - FSR KT//Py_Workings//Today.xlsx')
Today = pd.read_excel(Today, '11042025')
print("Shape of Today: ", Today.shape)

# Yesterday = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//SPM - BAU//4 - FSR KT//Py_Workings//Yesterday.xlsx')
Yesterday = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//SPM - BAU//4 - FSR KT//Py_Workings//Yesterday.xlsx')
Yesterday = pd.read_excel(Yesterday, '10042025')
print("Shape of Yesterday: ", Yesterday.shape)

# Building Columns
Today["SPMID+Hostname"] = Today["Spm Case ID"] + Today["Hostname"]
Yest_FSR = Yesterday[['SPMID+Hostname', 'Final Severity Rating']]
Yest_FSR.to_excel("Yest_FSR.xlsx")
Prev_FSR = pd.merge(Today, Yest_FSR,  on ='SPMID+Hostname', how ='inner') 
Prev_FSR.to_excel("Prev_FSR.xlsx")
print('''
Final Severity Rating_x => Corresponds to Today's rating
Final Severity Rating_y => Corresponds to yesterday's rating
''')
# Renaming the columns
Prev_FSR.rename({'Final Severity Rating_x': 'Final Severity Rating', 'Final Severity Rating_y': 'Prev. Day FSR'}, axis=1, inplace=True)
# Today["Prev. Day FSR"] = Prev_FSR["Final Severity Rating_y"]
Today_Updated = Prev_FSR
Today_Updated["True/False"] = Today_Updated['Final Severity Rating'] == Today_Updated['Prev. Day FSR']

# Rearrange Columns
Today_Updated.columns
Today_Updated = Today_Updated[['Remediation Domain', 'Remediation Status', 'Spm Case ID', 'CVE', 'URR',
       'Hostname', 'SPMID+Hostname', 'Crown Jewel', 'Application ID', 'Category', 'Environment',
       'Country', 'SLA Start Date', 'SLA End Date', 'Exception Category',
       'Snapshot Date', 'IP Address', 'SLA Category', 'Spm Case Status',
       'Alert Received Date', 'Remediation Plan Date',
       'Remediation Close Date', 'Vulnerable Product',
       'Exception Acceptance ID', 'Remediation Status Derived', 'SLA Breached',
       'Impacted Platform', 'Final Severity Rating', 'Prev. Day FSR', 'True/False', 'VM Severity Rating',
       'VM QID', 'QDS', 'Trurisk', 'Asset Capability', 'Impacted Area']]

Today_Updated.to_excel("Today_Updated_Output.xlsx")
Today_Updated_Backup = Today_Updated
# Final Pivot
# Filtering for FALSE, Criticality & Removing Unmapped
Today_Updated_Pivot_Data = Today_Updated[(Today_Updated['True/False'] == False)]
Ratings = ['Critical', 'High']
Today_Updated_Pivot_Data = Today_Updated_Pivot_Data[Today_Updated_Pivot_Data['Final Severity Rating'].isin(Ratings)]
Today_Updated_Pivot_Data = Today_Updated_Pivot_Data[(Today_Updated_Pivot_Data['Remediation Domain'] != 'Unmapped')]
Today_Updated_Pivot_Data.to_excel("Today_Updated_Pivot_Data.xlsx")
FSR_Elevation_Data = Today_Updated_Pivot_Data.drop('True/False', axis=1)
FSR_Elevation_Data.columns = FSR_Elevation_Data.columns.str.replace("Prev. Day FSR", "Prev. Day FSR(As of Snapshot Date 10-Apr-2025)")
FSR_Elevation_Data = FSR_Elevation_Data.reset_index()
FSR_Elevation_Data.to_excel("FSR_Elevation_11Apr25.xlsx")

# Pivot
Pivot = Today_Updated_Pivot_Data.groupby(['Remediation Domain','Final Severity Rating'])['SPMID+Hostname'].agg(['count']).reset_index()
Pivot.to_excel("Pivot.xlsx")
# Today_Updated_Pivot_Data.pivot(index='Remediation Domain', columns='Final Severity Rating', values='SPMID+Hostname')
# Pivot = Today_Updated_Pivot_Data.groupby(['Remediation Domain','Final Severity Rating'])['SPMID+Hostname'].count()
# Pivot = Today_Updated_Pivot_Data.groupby(['Remediation Domain','Final Severity Rating'])['SPMID+Hostname'].agg(['count','sum']).reset_index()
# Pivot.to_excel("Pivot.xlsx")
# Pivot1.columns

print ("In - FSR_Elevation_23Feb25.xlsx - Colour column H & AD to green")

# To check the Pivot for Remediation domains and mail it to the stakeholders
# Remediation_Domains = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//SPM - BAU//4 - FSR KT//Py_Workings//Remediation_Domains.xlsx')
Remediation_Domains = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//SPM - BAU//4 - FSR KT//Py_Workings//Remediation_Domains.xlsx')
RD = pd.read_excel(Remediation_Domains, 'RD')
RD = RD[['Remediation Domain', 'Remediation Domain Grouping']]
print("Shape of RD: ", RD.shape)
Pivot_Temp = pd.read_excel('Pivot.xlsx')
print("Shape of Pivot_Temp: ", Pivot_Temp.shape)
RD_Match = pd.merge(Pivot_Temp, RD,  on ='Remediation Domain', how ='left')
RD_Match = RD_Match.drop('Unnamed: 0', axis=1)
RD_Match = RD_Match.set_axis(['Remediation Domain', 'Final Severity Rating', 'Count of SPMID+Hostname', 'Remediation Domain Grouping'], axis=1)
RD_Match.to_excel("RD_Match.xlsx")
RD_Match_Temp = pd.read_excel('RD_Match.xlsx')
print("Shape of RD_Match_Temp: ", RD_Match_Temp.shape)
RD_Mail_Temp = pd.read_excel('RD_Mail_Ids.xlsx')
print("Shape of RD_Mail_Temp: ", RD_Mail_Temp.shape)
RD_Match_Final = pd.merge(RD_Match_Temp, RD_Mail_Temp,  on ='Remediation Domain Grouping', how ='left')
RD_Match_Final = RD_Match_Final[['Remediation Domain', 'Final Severity Rating', 'Count of SPMID+Hostname', 'Remediation Domain Grouping', 'Mail Id']]
RD_Match_Final.to_excel("RD_Match_Final_Temp_Mail.xlsx")
RD_Match_Final1 = RD_Match_Final.groupby(['Remediation Domain Grouping','Final Severity Rating'], sort=False).agg('sum').unstack(fill_value=0)
if len(RD_Match_Final1.columns) > 1:
    RD_Match_Final1 = RD_Match_Final1[[('Count of SPMID+Hostname',     'Critical'),            ('Count of SPMID+Hostname', 'High')]]
else:
    RD_Match_Final1
# RD_Match_Final_Calc = RD_Match_Final[['Remediation Domain Grouping','Final Severity Rating', 'Count of SPMID+Hostname']]
# RD_Match_Final1 = RD_Match_Final_Calc.groupby(['Remediation Domain Grouping','Final Severity Rating', 'Count of SPMID+Hostname'], sort=False).agg('sum').unstack(level=['Remediation Domain Grouping','Final Severity Rating', 'Count of SPMID+Hostname'])
# RD_Match_Final_Calc = RD_Match_Final_Calc.groupby(['Remediation Domain Grouping','Final Severity Rating', 'Count of SPMID+Hostname'])['Remediation Domain Grouping'].sum().unstack(fill_value=0)
# RD_Match_Final1['Grand Total'] = RD_Match_Final1.sum(axis=0)
# RD_Match_Final1.loc[len(RD_Match_Final1)] = ["Unknown", 0]
# RD_Match_Final1['F']=RD_Match_Final1.sum(axis=0)
# RD_Match_Final1.loc['Grand Total'] = [RD_Match_Final1[('Count of SPMID+Hostname', 'Critical')].sum(), RD_Match_Final1[('Count of SPMID+Hostname',     'High')].sum()]
# RD_Match_Final1.loc['Grand Total'] = [RD_Match_Final1[('Count of SPMID+Hostname',     'High')].sum(), RD_Match_Final1[('Count of SPMID+Hostname', 'Critical')].sum()]
if len(RD_Match_Final1.columns) > 1:
    RD_Match_Final1.loc['Grand Total'] = [RD_Match_Final1[('Count of SPMID+Hostname', 'Critical')].sum(), RD_Match_Final1[('Count of SPMID+Hostname',     'High')].sum()]
elif RD_Match_Final1.columns in ([('Count of SPMID+Hostname', 'High')]):
    RD_Match_Final1.loc['Grand Total'] = [RD_Match_Final1[('Count of SPMID+Hostname',     'High')].sum()]
elif RD_Match_Final1.columns in ([('Count of SPMID+Hostname', 'Critical')]):
    RD_Match_Final1.loc['Grand Total'] = [RD_Match_Final1[('Count of SPMID+Hostname',     'Critical')].sum()]
else:
    print("Grand Total not calculated - Check")
RD_Match_Final1.to_excel("RD_Match_Final.xlsx")
# print(np.sum(RD_Match_Final1, axis=0))
# RD_Match_Final_Calc.to_excel("RD_Match_Final_Calc.xlsx")
# RD_Match_Final.groupby(['Remediation Domain Grouping','Final Severity Rating'])['Count of SPMID+Hostname'].agg(['sum']).reset_index()
# RD_Match_Final.groupby(['Remediation Domain Grouping','Count of SPMID+Hostname'])['Final Severity Rating'].agg(['sum']).reset_index()

#the code for creating the workbook and worksheets
with pd.ExcelWriter('FSR_Elevation_asof_11Apr25.xlsx', engine='xlsxwriter') as writer:
    Yesterday.to_excel(writer, sheet_name='10042025')
    FSR_Elevation_Data.to_excel(writer, sheet_name='FSR_Elevation_Data')
    RD_Match_Final1.to_excel(writer, sheet_name='Pivot')
    Today.to_excel(writer, sheet_name='11042025')

# Unmapped New Remediation Domains
Unmapped_New_RD = RD_Match_Final[RD_Match_Final.isnull().any(axis=1)]
Unmapped_New_RD.to_excel("Unmapped_New_RD.xlsx")
# Unmapped_New_RD = RD_Match_Final[~RD_Match_Final['Remediation Domain Grouping'].notna()].reset_index()
# Unmapped_New_RD = RD_Match_Final[~RD_Match_Final[['Remediation Domain', 'Final Severity Rating',
#        'Count of SPMID+Hostname', 'Remediation Domain Grouping', 'Mail Id']].isna().all(1)]
# RD_Match_Final.replace(np.nan, pd.NA, inplace=True)
# Unmapped_New_RD = RD_Match_Final[RD_Match_Final.isna().all(axis=1)]
# RD_Match_Final[RD_Match_Final.isnull()]
# RD_Match_Final[RD_Match_Final.notna()]

# Rewriting RD_Match_Final to retain it in the top in the output folder
RD_Match_Final1.to_excel("RD_Match_Final.xlsx")
RD_Match_Final.to_excel("RD_Match_Final_Temp_Mail.xlsx")
# Unique Mail ids for mailing
Unique_Mail_Ids = RD_Match_Final.drop_duplicates(subset=['Mail Id'])
Unique_Mail_Ids.to_excel("Unique_Mail_Ids.xlsx")
print(RD_Match_Final['Mail Id'])

# Mailing to Stakeholders
# Reset Index of Final Data frame
Pivot_df = pd.DataFrame(Pivot)

# Audiences
print("\n\n")
print("Attach the FSR Elevation file and send it")
print('''
      For PEM Retail alone
      please include the CISO & CIB SPOCs
      Tan, Mathew <Mathew.Tan@sc.com>; Saw, Max Thean Hock <MaxTheanHock.Saw@sc.com>; Rajendram, Indra Jothi <IndraJothi.Rajendram@sc.com>; Lakshmnan, Ganesh <Ganesh.Lakshmnan@sc.com>
      pls include Raja if TA, Functions and CIB are impacted in FSR
      ''')
      
# Pivot_df.to_excel("Pivot_df.xlsx")
# Pivot_df.columns
# Pivot[['Remediation Domain', 'Final Severity Rating', 'SPMID+Hostname']]
# Pivot.reset_index(drop=True, inplace=True)

# For Tomorrow
# Today.to_excel("Today_Output_For_Tom_Reference.xlsx")

# Mailing Logic Additional

# Mailing Logic Approach 2: 

ol=win32com.client.Dispatch("outlook.application")
olmailitem=0x0 #size of the new email
newmail=ol.CreateItem(olmailitem)
Date = dt.datetime.today().strftime("%m/%d/%Y")
newmail.Subject= 'CVE Daily FSR movement to Critical/High ' + "-" + " " + str(Date) + ''
# Recipients for to
RD_Match_Non_NA = RD_Match['Remediation Domain Grouping'].dropna()
# RD_unique = RD_Match_Non_NA.unique()
newmail.To=str(RD_Match_Final['Mail Id'].unique())
recipients = ['ICS Protect - CAT VA <ICSProtect-CATVA@sc.com>; Tan, Mathew <Mathew.Tan@sc.com>; Saw, Max Thean Hock <MaxTheanHock.Saw@sc.com>; Rajendram, Indra Jothi <IndraJothi.Rajendram@sc.com>; Lakshmnan, Ganesh <Ganesh.Lakshmnan@sc.com>; Shanmugam1, Raja <Raja.Shanmugam1@sc.com>']
# recipients.append(str(unique_Mngr_Ids))
newmail.CC=", ".join(recipients)
newmail.Sensitivity = 3
# result = Pivot_df.to_html()
result = RD_Match_Final1.to_html()
newmail.HTMLBody = """
        <html>
        <body>
        Dear All,
        <br></br>
        <br></br>Please find the list of SPM/assets where the Final Severity Rating has been changed to Critical/High.<br></br>
        <br></br>Kindly remediate or exception manage before due date.<br></br>
        <br></br>
        <br></br>Note: The table below depicts a FSR comparison between the data as of 10th Apr and 09th Apr 2025<br></br>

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

# attach='C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\SPM - BAU\\4 - FSR KT\\Py_Workings\\FSR_Elevation_11Apr25.xlsx'
attach='C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\SPM - BAU\\4 - FSR KT\\Py_Workings\\FSR_Elevation_11Apr25.xlsx'
newmail.Attachments.Add(attach)

# To display the mail before sending it
# newmail.Display() 
# newmail.Send()
newmail.Display()
# name = str(newmail.Subject)
# newmail.Saveas('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//SPM - BAU//4 - FSR KT//Py_Workings//mail'+'//'+name+'.msg')

#### Unmapped RD's mailing #####

# Mailing Logic Approach 2: 

ol=win32com.client.Dispatch("outlook.application")
olmailitem=0x0 #size of the new email
newmail1=ol.CreateItem(olmailitem)
Date = dt.datetime.today().strftime("%m/%d/%Y")
newmail1.Subject= 'CVE Daily FSR movement to Critical/High ' + "-" + " " + str(Date) + ''
# Recipients for to
# RD_Match_Non_NA = RD_Match['Remediation Domain Grouping'].dropna()
# RD_unique = RD_Match_Non_NA.unique()
newmail1.To=str('ICS Protect - CAT VA <ICSProtect-CATVA@sc.com>')
recipients = ['Tharmalingam, Geetha <Geetha.Tharmalingam@sc.com>; Ng, Pamela <Pamela.Ng@sc.com>']
# recipients.append(str(unique_Mngr_Ids))
newmail1.CC=", ".join(recipients)
newmail1.Sensitivity = 3
# result = Pivot_df.to_html()
result = RD_Match_Final1.to_html()
newmail1.HTMLBody = """
        <html>
        <body>
        Hi Team,
        <br></br>
        <br></br>Updates (highlighted in yellow) made for the new set of Remediation Domains are attached, for reference.<br></br>
        
        <br>Thanks & Regards,</br>
        <br>Dinesh Charan</br>
        </body>
        </html>
        """

# attach1='C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\SPM - BAU\\4 - FSR KT\\Py_Workings\\Remediation_Domains.xlsx'
attach1='C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\SPM - BAU\\4 - FSR KT\\Py_Workings\\Remediation_Domains.xlsx'
newmail1.Attachments.Add(attach1)

# To display the mail before sending it
# newmail1.Display() 
# newmail1.Send()
newmail1.Display()
# name = str(newmail1.Subject)
# newmail1.Saveas('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//SPM - BAU//4 - FSR KT//Py_Workings//mail'+'//'+name+'.msg')

time.sleep(1) 
# store end time 
end = time.time()

# total time taken 
print(f"Total runtime of the program is {end - begin}") 

# For Tomorrow
print(
'''
For Tomorrow use the data from "Today_Output_For_Tom_Reference.xlsx" - as Yesterday's data as it has the complete data.
'''
)
# Mailing Logic Approach 1:
    
# outlook = win32.Dispatch('outlook.application')
# mail = outlook.CreateItem(0)
# Date = dt.datetime.today().strftime("%m/%d/%Y")
# subject = 'CVE Daily FSR movement to Critical/High ' + "-" + " " + str(Date) + ''
# # Recipients for to
# RD_Match_Non_NA = RD_Match['Remediation Domain Grouping'].dropna()
# RD_unique = RD_Match_Non_NA.unique()
# mail.To = str(RD_unique)
# mail.Subject = subject                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              
# recipients = ['ICS Protect - CAT VA <ICSProtect-CATVA@sc.com>']
# # recipients.append(str(unique_Mngr_Ids))
# mail.CC = "; ".join(recipients)
# mail.Sensitivity = 3
# result = Pivot_df.to_html()
# mail.HTMLBody = """
#         <html>
#         <body>
#         Dear All,
#         <br></br>
#         <br></br>Please find the list of SPM/assets where the Final Severity Rating has been changed to Critical/High.<br></br>
#         <br></br>Kindly remediate or exception manage before due date.<br></br>
#         <br></br>
#         <br></br>Note: The table below depicts a FSR comparison between the data as of 10th Mar and 13th Mar 2025<br></br>

# <!DOCTYPE html>
#   <html>
#   <head>
#     <title>Title of the document</title>
#     <style>
#       table,
#       th,
#       td {
#         padding: 10px;
#         border: 1px solid black;
#         border-collapse: collapse;
#       }
#     </style>
#   </head>
#         <th style="text-align:center" > """    + result +     """  </th>
# </html>
#         <br>Thanks & Regards,</br>
#         <br>Dinesh Charan</br>
#         </body>
#         </html>
#         """
# name = str(subject)
# mail.Display() 
# mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//SPM - BAU//4 - FSR KT//Py_Workings//mail'+'//'+name+'.msg')