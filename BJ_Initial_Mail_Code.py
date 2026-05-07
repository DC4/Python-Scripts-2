# -*- coding: utf-8 -*-
"""
Created on Thu Aug 11 14:19:00 2022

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
import pandas as pd
import numpy as np
import xlsxwriter

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

from datetime import date
import numpy as np

df1 = pd.read_excel('BJ Defect June-2023.xlsx')
#df1 = pd.read_excel('BJ report July.xlsx', index_col=None, usecols=None)

# Filter needed columns
df1 = df1[["meetingId", "meetingTitle", "userName", "endTime", "startTime", "Converted Time", "email", "Bank Id", "Staff Name", "Staff Country"]]
# df1 = df1[["meetingTitle", "userName", "endTime", "startTime", "email", "Bank Id", "Staff Name", "Staff Country"]]
# df1 = df1[["userName", "endTime", "startTime", "Converted Time", "email", "Bank Id", "Staff Name", "Staff Country"]]

df1 = pd.DataFrame(df1)

# Renaming columns in Excel for running the script
dict = {'Converted Time':'Converted_Time', 'Bank Id': 'Bank_Id', 'Staff Name':'Staff_Name', 'Staff Country': 'Staff_Country'}
    
df1.rename(columns=dict,  inplace=True)

unique_BO = df1['Bank_Id'].unique()

for each in unique_BO:
    print (str(each))

#unique_BO = df1['Bank_Id'].unique()
#df1['Bank_Id'].dropna()
#df1['Bank_Id'].astype(int)

## auto fit column width
#def get_col_widths(dataframe):
#    # First we find the maximum length of the index column   
#    idx_max = max([len(str(s)) for s in dataframe.index.values] + [len(str(dataframe.index.name))])
#    # Then, we concatenate this to the max of the lengths of column name and its values for each column, left to right
#    return [idx_max] + [max([len(str(s)) for s in dataframe[col].values] + [len(col)]) for col in dataframe.columns]


# To access cardnumbers one by one - include in for loop
for i in range(len(unique_BO)):
    # Framing data set unique to the Business Issue owner
    df2 = df1.loc[df1['Bank_Id'] == unique_BO[i]]
    Bank_Id = df2['Bank_Id'].iloc[0]
    meetingId = df2['meetingId'].iloc[0]
    meetingTitle  = df2['meetingTitle'].iloc[0]
    userName  = df2['userName'].iloc[0]
    endTime  = df2['endTime'].iloc[0]
    startTime  = df2['startTime'].iloc[0]
    Converted_Time  = df2['Converted_Time'].iloc[0]
    email  = df2['email'].iloc[0]
    Bank_Id  = df2['Bank_Id'].iloc[0]
    Staff_Name  = df2['Staff_Name'].iloc[0]
    Staff_Country  = df2['Staff_Country'].iloc[0]
    #today = date.today().strftime("%d-%m-%Y")
    today = date.today().strftime("%b %Y")
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    # BO Data to be attached
    data_attach = df2.loc[df2['Bank_Id'] == unique_BO[i]]
    # Reset Index
    data_attach.reset_index(drop=True, inplace=True)
    # Check Shape of data for the BO
    print(data_attach.shape)


#############################################################################

#    # Create a Pandas Excel writer using XlsxWriter as the engine.
#    
#    Excel_Name =  'C:/Users/1510806/OneDrive - Standard Chartered Bank/Desktop/CCG/AHA/2022.Aug Pack - Jul Data/BlueJeans/BJ_Auto_Mailer/' + ' BJ Tracking List ' + "- " + str(dt.datetime.today().strftime("%d%m%Y")) + "  " + "-" + "  "+ str(Bank_Id) + '.xlsx'
#    
#    writer = pd.ExcelWriter(Excel_Name, engine='xlsxwriter', datetime_format='mm/dd/yy')
#    
#    # Convert the dataframe to an XlsxWriter Excel object.
#    data_attach.to_excel(writer, sheet_name='Sheet1')
#    
#    # Get the xlsxwriter workbook and worksheet objects.
#    workbook  = writer.book
#    worksheet = writer.sheets['Sheet1']
#    
#    # Format the column width automatically
#    for i, width in enumerate(get_col_widths(data_attach)):
#        worksheet.set_column(i, i, width)
#    
#    # Formatting the borders for the excel
#    border_fmt = workbook.add_format({'bottom':1, 'top':1, 'left':1, 'right':1})
#    worksheet.conditional_format(xlsxwriter.utility.xl_range(0, 0, len(data_attach), len(data_attach.columns)), {'type': 'no_errors', 'format': border_fmt})
#    # Add a format. Light red fill with dark red text.
#    #format1 = workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
#    
#    # Add a format. Light red fill with dark red text.
#    format1 = workbook.add_format({'bg_color': '#A6CCF7'})
#    
#    # Set the conditional format range.
#    start_row = 0
#    start_col = 0
#    end_row = start_row
#    end_cold = len(data_attach.columns)
#    
#    # Apply a conditional format to the cell range.
#    worksheet.conditional_format(start_row, start_col, end_row, end_cold,
#                                 {'type':     'cell',
#                                  'criteria': '>',
#                                  'value':    0,
#                                  'format':   format1})
#
#    
#    # Close the Pandas Excel writer and output the Excel file.
#    writer.save()

##############################################################################

    # Dynamic name change as per BO and excel creation fro attachment
    data_attach.to_excel(r'C:/Users/1510806/OneDrive - Standard Chartered Bank/Desktop/CCG/AHA/Python_Data/BJ_Auto_Mailer/' + ' BJ Tracking List ' + "- " + "Date as of - " + str(dt.datetime.today().strftime("%d%m%Y")) + "  " + "-" + "  "+ "User Id - " + str(Bank_Id) + "  " + "-" + "  " +  str(Staff_Name) + '.xlsx')
    
    # Adding the Data for each BO
    mail.Attachments.Add(r'C:/Users/1510806/OneDrive - Standard Chartered Bank/Desktop/CCG/AHA/Python_Data/BJ_Auto_Mailer/' + ' BJ Tracking List ' + "- " + "Date as of - " + str(dt.datetime.today().strftime("%d%m%Y")) + "  " + "-" + "  "+ "User Id - " + str(Bank_Id) + "  " + "-" + "  " +  str(Staff_Name) + '.xlsx')
  
    # Including Transaction date in the subject to prevent overwriting of the mail while saving
    star = "**"
    subject =  'Bluejeans Recording Check - Jun - 2023 - ' + ' User' + "  " + "-" + "  " +  str(Bank_Id) + "  " + "-" + "  " +  str(Staff_Name)
    mail.To = str(df2['Bank_Id'].iloc[0])
    mail.Subject = subject
    # Recipients for cc
    #recipients = ['Dinesh.Charan@sc.com', 'Xavier.Dionette-Marie@sc.com']
    recipients = ['FMFOCCGNonHub@sc.com; Jacqueline.Koh@sc.com; Xavier.Dionette-Marie@sc.com; Sarabudeen, Mohamed Yousuf <Mohamed-Yousuf.Sarabudeen@sc.com>; Asad, Zahra <Zahra.Asad@sc.com>; Dinesh.Charan@sc.com; ']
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
        <br>Can you please advise is there any recorded line dialled in for these meetings? </br>
        <br></br>
        <br>We are unable to find these calls on IPC recorder / Teleware / Avaya. </br>
        <u style="text-decoration-color:red">
        <p style="color:red;"> <b> The Start date & End date are in MYT time zone, you may convert it into your respective country’s time zone for better results. Please treat this on priority as this is a Critical governance check. Kindly do reply ASAP.   </b></p>
        </u>
        You may refer to the below table / attachment for the call details. Thanks.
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
        <p><b>Please provide your updates by 20 Jul 2023.</b></p>
        <br>Thanks & Regards,</br>
        <br>Nikita</br>
        </body>
        </html>
        """
        # mail.Display()
    name = str(subject)
    # Declaring directory to store draft mails
    mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//BJ_Auto_Mailer//'+'//'+name+'.msg')
    