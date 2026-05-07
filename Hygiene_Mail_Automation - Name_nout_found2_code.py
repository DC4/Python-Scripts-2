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
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Dion//Hygiene Tracking")

from datetime import date
import numpy as np

df1 = pd.read_excel('Name_not_found2.xlsx')

unique_BO = df1['Audit_Number'].unique()

for each in unique_BO:
    print (each)

# To access cardnumbers one by one - include in for loop
for i in range(len(unique_BO)):
    # Framing data set unique to the Business Issue owner
    df2 = df1.loc[df1['Audit_Number'] == unique_BO[i]]
    Audit_Number = df2['Audit_Number'].iloc[0]
    Issue_Number = df2['Issue_Number'].iloc[0]
    Action_Current_Status  = df2['Action_Current_Status'].iloc[0]
    Summary_of_Update = df2['Summary_of_Update'].iloc[0]
    If_action_is_overdue_is_Issue_Closure_at_risk_of_overdue = df2['If_action_is_overdue_is_Issue_Closure_at_risk_of_overdue'].iloc[0]
    Type_of_Challenge_faced = df2['Type_of_Challenge_faced'].iloc[0]
    Expected_resolution_date = df2['Expected_resolution_date'].iloc[0]
    ICP_submission_date_if_ICP_submitted_post_data_cut_off_this_month = df2['ICP_submission_date_if_ICP_submitted_post_data_cut_off_this_month'].iloc[0]

    
    today = date.today().strftime("%d-%m-%Y")
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    
    # BO Data to be attached
    data_attach = df2.loc[df2['Audit_Number'] == unique_BO[i]]
    # Check Shape of data for the BO
    print(data_attach.shape)
    # Dynamic name change as per BO and excel creation fro attachment
    data_attach.to_excel(r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Dion//Hygiene Tracking//Auto_Mail//' + ' Action Plan Tracking List ' + "- " + dt.datetime.today().strftime("%d%m%Y") + "  " + "-" + "  "+ str(Audit_Number) + '.xlsx')
    # Adding the Data for each BO
    mail.Attachments.Add(r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Dion//Hygiene Tracking//Auto_Mail//' + ' Action Plan Tracking List ' + "- " + dt.datetime.today().strftime("%d%m%Y") + "  " + "-" + "  "+ str(Audit_Number) + '.xlsx')
  
    # Including Transaction date in the subject to prevent overwriting of the mail while saving
    star = "**"
    subject = 'Please Action !!' + ' Open Audit Actions - '+ today + "  " + "-" + "  "+ str(Audit_Number)
    # Recipients for to
    mail.To = df2['Action_Plan_Owner'].iloc[0]
    mail.Subject = subject
    # Recipients for cc
    #recipients = ['Dinesh.Charan@sc.com', 'Xavier.Dionette-Marie@sc.com']
    recipients = ['Xavier.Dionette-Marie@sc.com']
    mail.CC = "; ".join(recipients)
    mail.Sensitivity = 3
    mail.HTMLBody = """
        <html>
        <body>
        Morning,
        <br></br>
        <br>Please find attached Open Audit actions as of June 2022.  </br>
        <u style="text-decoration-color:red">
        <p style="color:red;"> <b> If you are receiving this email, you are assigned as an audit action owners on actions that are either overdue or due in the next 90 days.</b></p>
        </u>
        Please advise the status of this Action Plan as per below.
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
  <body>
    <table style="background-color:#FFA500;">
      <tr>
        <th style="text-align:center" >Action_Current_Status </th>
        <th style="text-align:center" >Summary_of_Update</th>
        <th style="text-align:center" >If_action_is_overdue_is_Issue_Closure_at_risk_of_overdue</th>
        <th style="text-align:center" >Type_of_Challenge_faced</th>
        <th style="text-align:center" >Expected_resolution_date</th>
        <th style="text-align:center" >ICP_submission_date_if_ICP_submitted_post_data_cut_off_this_month</th>
      </tr>
      <tr>
        <td style="text-align:center" > """    + '' +     """  </td>
        <td style="text-align:center" > """    + '' +     """  </td>
        <td style="text-align:center"> """     + '' +     """  </td>
        <td style="text-align:center" > """    + '' +     """  </td>
        <td style="text-align:center" > """    + '' +     """  </td>
        <td style="text-align:center" > """    + '' +     """  </td>
      </tr>   
    </table>
  </body>
</html>
        <p><b>Please provide your updates by 13 June 2022.</b></p>
        <br>Thanks & Regards,</br>
        <br>CCG - Business Management</br>
        </body>
        </html>
        """
        # mail.Display()
    name = str(subject)
    # Declaring directory to store draft mails
    mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Dion//Hygiene Tracking//Auto_Mail'+'//'+name+'.msg')

