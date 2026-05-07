# -*- coding: utf-8 -*-
"""
Created on Thu Apr  6 15:37:28 2023

@author: 1510806
"""
#### MFU ####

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
import pandas as pd
import numpy as np
import xlsxwriter
from datetime import date
import numpy as np
from pandas.tseries.offsets import *
from datetime import datetime
import calendar

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

print("Change the input month accordingly")
M = 4
print('Month Number:', M)

# Get Source Data
MFU_Data = pd.read_excel('Test_MFU Raw Data 29 Mar 23.xlsx')
date_temp = MFU_Data['File Name'].str[-13:]
print("date_temp:", date_temp)
date = date_temp.astype(str)
print("Type of date:", type(date))
date_1 = date.str.extract('(\d+)')
print("Final Date:", date_1)

# Rename column name for refernce
list(date_1.columns)
date_1.columns =['date_info']
list(date_1.columns)

# Add - in between numbers to get date format
len(date_1)
date_1['New_date_info'] = date_1['date_info'].str[0:4] +'-'+ date_1['date_info'].str[4:6] +'-'+ date_1['date_info'].str[6:8]
date_1['New_date_info']

# convert to datetime format
date_1['New_date_info'] = pd.to_datetime(date_1['New_date_info'], format='%Y-%m-%d')
print(date_1['New_date_info'].dt.month)
date_1['Month_No.'] = date_1['New_date_info'].dt.month
date_1['Month'] = date_1['New_date_info'].dt.month_name().str[:3]
print(date_1)

# Adding column with Month details based on Rules
MFU_Data['Rules_Month_No.'] = pd.DatetimeIndex(date_1['New_date_info']).month
MFU_Data['Rules_Month'] = ''

for idx, row in MFU_Data.iterrows():
    if  MFU_Data.loc[idx,'Rules'] == 'M-1':
        MFU_Data.loc[idx,'Rules_Month_No.'] = (M-1)
        MFU_Data.loc[idx,'Rules_Month'] = calendar.month_abbr[M-1]
    elif  MFU_Data.loc[idx,'Rules'] == 'M-2':
        MFU_Data.loc[idx,'Rules_Month_No.'] = (M-2)
        MFU_Data.loc[idx,'Rules_Month'] = calendar.month_abbr[M-2]
    else:
        MFU_Data.loc[idx,'Rules_Month_No.'] = (M)
        MFU_Data.loc[idx,'Rules_Month'] = calendar.month_abbr[M]
       

# Adding Month number and Month Name to the original dataset
MFU_Data['File_Month_No.'] = date_1['Month_No.']
MFU_Data['File_Month'] = date_1['Month']

# Month Mismatch Identification
MFU_Data['Month_Comparison'] = ''

for idx, row in MFU_Data.iterrows():
    if((MFU_Data.loc[idx,'Rules_Month_No.'] == MFU_Data.loc[idx,'File_Month_No.']) & (MFU_Data.loc[idx,'Rules_Month'] == MFU_Data.loc[idx,'File_Month'])):
        MFU_Data.loc[idx,'Month_Comparison'] = 'Matched'
    else:
        MFU_Data.loc[idx,'Month_Comparison'] = 'Mismatched'

# Get Day information from File
MFU_Data['File_Day_No.'] = MFU_Data['Last Upload Date'].dt.day
MFU_Data['File_Day'] = MFU_Data['Last Upload Date'].dt.day_name()

# Day Mismatch Identification:
# Extract only rows with day information
MFU_Data_Day = MFU_Data.loc[~MFU_Data['Rules'].isin(['M','M-1','M-2'])]
for idx, row in MFU_Data_Day.iterrows():
    if(MFU_Data_Day.loc[idx,'Rules'] == MFU_Data_Day.loc[idx,'File_Day']):
        MFU_Data_Day.loc[idx,'Day_Comparison'] = 'Matched'
    else:
        MFU_Data_Day.loc[idx,'Day_Comparison'] = 'Mismatched'
        
#  Status Mismatch Identification:
Mismatched_Status_df = MFU_Data[~MFU_Data['Status'].str.contains('SUCCESS')]
Mismatched_Status_df['Day_Comparison'] = 'Mismatched'
print("Mismatched_Status_df:", Mismatched_Status_df)

# Print the data
print("MFU_Data:", MFU_Data)
print("MFU_Data_Day:", MFU_Data_Day)

# Mailing to stakeholders in case of mismatches
merged_df = pd.merge(MFU_Data, MFU_Data_Day, on='Activity ID', how = 'left')
merged_df = merged_df.dropna(subset=['Day_Comparison'])
Mismatched_Day_df = merged_df

# Output to excel
MFU_Data.to_excel("MFU_Output.xlsx", index = False)
Mismatched_Day_df.to_excel("Mismatched_Day_df.xlsx", index = False)
Mismatched_Status_df.to_excel("Mismatched_Status_df.xlsx", index = False)

print("Change the input month accordingly")
print('Current Month Number:', M)

# ss = MFU_Data['File Name'].astype(str)
# type(ss)
# ss.str.extract('(\d+)') 

# Mailing to the audience for pending file uploads
##################     Mismatched_Day_df #################

# Filter needed columns
df1 = Mismatched_Day_df[["Dashboard Name_x", "File Type_x", "File Name_x", "MFU User_x", "Last Upload Date_x", "Status_x"]]
df1 = pd.DataFrame(df1)
dict = {'Dashboard Name_x':'Dashboard_Name', 'File Type_x': 'File_Type', 'File Name_x':'File_Name', 'MFU User_x': 'MFU_User', 'Last Upload Date_x': 'Last_Upload_Date', 'Status_x':'Status'}
df1.rename(columns=dict,  inplace=True)

unique_BO = df1['MFU_User'].unique()

for each in unique_BO:
    print (str(each))

for i in range(len(unique_BO)):
    # Framing data set unique to the Business Issue owner
    df2 = df1.loc[df1['MFU_User'] == unique_BO[i]]
    MFU_User = df2['MFU_User'].iloc[0]
    Dashboard_Name = df2['Dashboard_Name'].iloc[0]
    File_Type = df2['File_Type'].iloc[0]
    File_Name  = df2['File_Name'].iloc[0]
    MFU_User  = df2['MFU_User'].iloc[0]
    Last_Upload_Date  = df2['Last_Upload_Date'].iloc[0]
    Status  = df2['Status'].iloc[0]
    # today = date.today().strftime("%b %Y")
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    # BO Data to be attached
    # data_attach = df2.loc[df2['Bank_Id'] == unique_BO[i]]
    # Reset Index
    # data_attach.reset_index(drop=True, inplace=True)
    # Check Shape of data for the BO
    # print(data_attach.shape)

    # Framing the mail
    star = "**"
    subject =  'MFU Upload Miss - ' + ' User' + "  " + "-" + "  " +  str(MFU_User)
    mail.To = str(df2['MFU_User'].iloc[0])
    mail.Subject = subject
    # Recipients for cc
    #recipients = ['Dinesh.Charan@sc.com', 'Xavier.Dionette-Marie@sc.com']
    recipients = ['Logasekaran, Gaayathri <Gaayathri.Logasekaran@sc.com>; Dinesh.Charan@sc.com;']
    mail.CC = "; ".join(recipients)
    mail.Sensitivity = 3
    df2 = df2.reset_index(drop=True)
    result = df2.to_html()
    mail.HTMLBody = """
        <html>
        <body>
        Good Day,
        <br></br>
        <br>Hope you are doing great. </br>
        <br></br>
        <br>We are unable to find the latest MFU file.</br>
        <br></br>
        <br>Please advise if the file has been uploaded into the link</br>
        <u style="text-decoration-color:red">
        <p style="color:red;"> <b> Kindly upload the file and let us know soon. </b></p>
        </u>
        You may refer to the below table for the File details. Thanks.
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
        <br>Gaayathri</br>
        </body>
        </html>
        """
        # mail.Display()
    name = str(subject)
    # Declaring directory to store draft mails
    mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//MFU//'+'//'+name+'.msg')
    

###############################################################################


# Mailing to the audience for pending file uploads
##################     Mismatched_Status_df #################

# Filter needed columns
df1 = Mismatched_Status_df[["Dashboard Name", "File Type", "File Name", "MFU User", "Last Upload Date", "Status"]]
df1 = pd.DataFrame(df1)
dict = {'Dashboard Name':'Dashboard_Name', 'File Type': 'File_Type', 'File Name':'File_Name', 'MFU User': 'MFU_User', 'Last Upload Date': 'Last_Upload_Date', 'Status':'Status'}
df1.rename(columns=dict,  inplace=True)

unique_BO = df1['MFU_User'].unique()

for each in unique_BO:
    print (str(each))

for i in range(len(unique_BO)):
    # Framing data set unique to the Business Issue owner
    df2 = df1.loc[df1['MFU_User'] == unique_BO[i]]
    MFU_User = df2['MFU_User'].iloc[0]
    Dashboard_Name = df2['Dashboard_Name'].iloc[0]
    File_Type = df2['File_Type'].iloc[0]
    File_Name  = df2['File_Name'].iloc[0]
    MFU_User  = df2['MFU_User'].iloc[0]
    Last_Upload_Date  = df2['Last_Upload_Date'].iloc[0]
    Status  = df2['Status'].iloc[0]
    # today = date.today().strftime("%b %Y")
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    # BO Data to be attached
    # data_attach = df2.loc[df2['Bank_Id'] == unique_BO[i]]
    # Reset Index
    # data_attach.reset_index(drop=True, inplace=True)
    # Check Shape of data for the BO
    # print(data_attach.shape)

    # Framing the mail
    star = "**"
    subject =  'MFU Upload Miss - ' + ' User' + "  " + "-" + "  " +  str(MFU_User)
    mail.To = str(df2['MFU_User'].iloc[0])
    mail.Subject = subject
    # Recipients for cc
    #recipients = ['Dinesh.Charan@sc.com', 'Xavier.Dionette-Marie@sc.com']
    recipients = ['Logasekaran, Gaayathri <Gaayathri.Logasekaran@sc.com>; Dinesh.Charan@sc.com;']
    mail.CC = "; ".join(recipients)
    mail.Sensitivity = 3
    df2 = df2.reset_index(drop=True)
    result = df2.to_html()
    mail.HTMLBody = """
        <html>
        <body>
        Good Day,
        <br></br>
        <br>Hope you are doing great. </br>
        <br></br>
        <br>We are unable to find the latest MFU file.</br>
        <br></br>
        <br>Please advise if the file has been uploaded into the link</br>
        <u style="text-decoration-color:red">
        <p style="color:red;"> <b> Kindly upload the file and let us know soon. </b></p>
        </u>
        You may refer to the below table for the File details. Thanks.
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
        <br>Gaayathri</br>
        </body>
        </html>
        """
        # mail.Display()
    name = str(subject)
    # Declaring directory to store draft mails
    mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//MFU//'+'//'+name+'.msg')


###############################################################################

# Framing the Excel output with tick and colours and input to email

# Previous formatted excel
MFU_Frmt = pd.read_excel('MFU Excel Format.xlsx')
# Current MFU output data
MFU_Out_Data = MFU_Data[['Dashboard Name', 'Month_Comparison']]

# Comparing New dataset with old format file and getting the inputs

Vlookup_Data = pd.merge(MFU_Frmt, 
                        MFU_Out_Data, 
                        on ='Dashboard Name', 
                        how ='left')


# Replacing the values accordingly
Vlookup_Data = Vlookup_Data.replace('Mismatched', '*')
Vlookup_Data = Vlookup_Data.replace('Matched', 'ü')
Vlookup_Data = Vlookup_Data.replace(np.nan, '-')

# Output to excel
Vlookup_Data.to_excel("MFU_Comparison_Output.xlsx", index = False)


###############################################################################

# Reference -  https://www.codespeedy.com/how-to-add-color-to-excel-cells-using-python/
# Colouring of the cells in Excel and formattting

import openpyxl 
from openpyxl.styles import PatternFill
# wb = openpyxl.load_workbook("//home//codespeedy//Documents//MyWorkBook.xlsx")
wb = openpyxl.load_workbook("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MFU_Comparison_Output.xlsx") #path to the Excel file
ws = wb['Sheet1'] #Name of the working sheet
sh = wb.active

# Red
fill_cell1 = PatternFill(patternType='solid', 
                           fgColor='FC2C03')
# Cyan
fill_cell2 = PatternFill(patternType='solid', 
                           fgColor='03FCF4')
# Green
fill_cell3 = PatternFill(patternType='solid', 
                           fgColor='339664') 
# Orange 
fill_cell4 = PatternFill(patternType='solid', 
                           fgColor='FCBA03')  
# Grey
fill_cell5 = PatternFill(patternType='solid', 
                           fgColor='B2BEB5')  
# Light Blue
fill_cell6 = PatternFill(patternType='solid', 
                           fgColor='ADD8E6')


for counter in range(1,len(MFU_Frmt.columns)+2):
    Alpha = chr(ord('@') + counter)
    print(Alpha)
    for counter in range(1,len(MFU_Frmt)+2):
        Cell_Name = Alpha + str(counter)
        print(Cell_Name)
        #print(sh['A'+ str(counter)])
        print(sh[Cell_Name].value)
        if (sh[Cell_Name].value == '*'):
            sh[Cell_Name].fill = fill_cell1
        elif (sh[Cell_Name].value == 'ü'):
            sh[Cell_Name].fill = fill_cell3
        elif (sh[Cell_Name].value == 'û'):
            sh[Cell_Name].fill = fill_cell1
        else:
            sh[Cell_Name].fill = fill_cell5

# For Rows A and B Light Blue
for counter in range(1,3):
    Alpha = chr(ord('@') + counter)
    for counter in range(1,len(MFU_Frmt)+2): 
        print(Alpha)
        Cell_Name = Alpha + str(counter)
        print(Cell_Name)
        sh[Cell_Name].fill = fill_cell6
        #print(sh['A'+ str(counter)])
        
# Top Row Couloured in Cyan
for counter in range(1,len(MFU_Frmt.columns)+2):
    Alpha = chr(ord('@') + counter)
    print(Alpha)
    Cell_Name = Alpha + str(1)
    print(Cell_Name)
    sh[Cell_Name].fill = fill_cell2
    #print(sh['A'+ str(counter)])

# Saving Excel:
wb.save("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MyWorkBook.xlsx")

#############################################################################

## Additional code

# import openpyxl
# from openpyxl.styles import PatternFill

# wb = openpyxl.load_workbook("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MFU_Comparison_Output.xlsx") #path to the Excel file
# ws = wb['Sheet1'] #Name of the working sheet

# fill_cell = PatternFill(patternType='solid', 
#                             fgColor='C64747') #You can give the hex code for different color

# ws['B2'].fill = fill_cell # B2 is the name of the cell to be fill with color
# wb.save("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MyWorkBook.xlsx")

#############################################################################

# wb = openpyxl.load_workbook("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MFU_Comparison_Output.xlsx") #path to the Excel file
# ws = wb['Sheet1'] #Name of the working sheet
# ws = wb.active

# for row in ws.rows:
#     if row[2].value == "ü":
#         for cell in row:
#             print(cell.value, end=" ")
#             fill_cell = PatternFill(patternType='solid', fgColor='C64747')
#             ws['B2'].fill = fill_cell
#         print()
        
#############################################################################

# c1 = sh['A1']
# c2 = sh['B2']
# c3 = sh.cell(row=2,column=1)

# print("Value of the Cell 1:",c1.value)
# print("Value of the Cell 2:",c2.value)
# print("Value of the Cell 3:",c3.value)

# ws['B2'].fill = fill_cell1
# ws['B3'].fill = fill_cell2
# ws['B4'].fill = fill_cell3
# ws['B5'].fill = fill_cell4
#############################################################################

# References:

# https://stackoverflow.com/questions/37113173/compare-2-excel-files-using-python
# https://stackoverflow.com/questions/65405497/pandas-dataframe-how-to-change-my-headers-to-date-format-from-2021-03-01-0000
# https://www.codespeedy.com/how-to-add-color-to-excel-cells-using-python/
# https://stackoverflow.com/questions/51800122/using-openpyxl-to-find-rows-that-contain-cell-with-specific-value
# https://www.codespeedy.com/how-to-add-color-to-excel-cells-using-python/
# https://www.codespeedy.com/how-to-read-cell-value-in-openpyxl-in-python/
# https://stackoverflow.com/questions/25247742/use-openpyxl-to-iterate-through-sheets-and-cells-and-update-cells-with-contante
# https://bobbyhadz.com/blog/python-convert-letters-to-numbers#:~:text=%23%20Convert%20numbers%20to%20letters%20in,and%20returns%20the%20corresponding%20character.
# https://www.google.com/search?q=length+of+rowsin+pandas&safe=active&rlz=1C1GCEB_enIN1000IN1000&ei=NWRKZLTCEMuPseMPvLWZoA0&ved=0ahUKEwj0sLf8gcr-AhXLR2wGHbxaBtQQ4dUDCA8&uact=5&oq=length+of+rowsin+pandas&gs_lcp=Cgxnd3Mtd2l6LXNlcnAQAzIGCAAQBxAeMggIABCKBRCGAzoECAAQRzoICAAQCBAHEB5KBAhBGABKBQhAEgExUNQFWLwJYKwKaABwA3gAgAHvAYgBgwWSAQUxLjIuMZgBAKABAcgBCMABAQ&sclient=gws-wiz-serp
# https://www.w3schools.com/python/pandas/ref_df_replace.asp
