import openpyxl
from openpyxl import Workbook
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
import pandas as pd
import win32com.client as win32
import time
import subprocess
import os
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Mail_Automations")
from datetime import date
import numpy as np

df1 = pd.read_excel('VPN.xlsx')

# To access cardnumbers one by one - include in for loop
for i in range(len(df1['Bank_ID'])):  
    
    Bank_ID = df1['Bank_ID'].iloc[i]
    Name = df1['Name'].iloc[i]
    Login_UTC = df1['Login_UTC'].iloc[i]
    Country = df1['Country'].iloc[i]
    Department = df1['Department'].iloc[i]
    Job_Role = df1['Job_Role'].iloc[i]
    Product_Group = df1['Product_Group'].iloc[i]
    
    today = date.today().strftime("%d-%m-%Y")
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    # Including Transaction date in the subject to prevent overwriting of the mail while saving
    subject = 'UAT - Trial Mail' + "  " + "-" + "  " + str(Bank_ID) + "  " + "-" + "  "+ today
    mail.To = 'Dinesh.Charan@sc.com'
    mail.Subject = subject
    mail.CC = 'Dinesh.Charan@sc.com'
    mail.Sensitivity = 3
    mail.HTMLBody = """
        <html>
        <body>
        <br> Dear Team, </br>
        <br></br>
        <br>Please find the needed details below. </br>
        <br></br>
        <br>Please do the needful and confirm to us.</br>
        <br></br>
        <br>Your immediate support in this regard is appreciated. Thanks ! </br>
        <br></br>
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
    <table>
      <tr>
        <th style="text-align:center" >Bank_ID</th>
        <th style="text-align:center" >Name</th>
        <th style="text-align:center" >Login_UTC</th>
        <th style="text-align:center" >Country</th>
        <th style="text-align:center" >Department</th>
        <th style="text-align:center" >Job_Role</th>
        <th style="text-align:center" >Product_Group</th>
      </tr>
      <tr>
        <td style="text-align:center" > """    + str(Bank_ID) +     """  </td>
        <td style="text-align:center" > """    + str(Name) +     """  </td>
        <td style="text-align:center"> """     + str(Login_UTC) +     """  </td>
        <td style="text-align:center" > """    + str(Country) +     """  </td>
        <td style="text-align:center" > """    + str(Department) +     """  </td>
        <td style="text-align:center" > """    + str(Job_Role) +     """  </td>
        <td style="text-align:center" > """    + str(Product_Group) +     """  </td>
      </tr>   
    </table>
  </body>
</html>
        

		 <br></br>
        <br>Please cancel the transaction and reverse the amount at the earliest to customer’s account.</br>
        <br><p><b>Note- If this is not pertained to your department, kindly reroute to the concerned team for quick assistance</b></p></br>
        <br>Thanks & Regards,</br>
        <br>CCG - Business Management</br>
        </body>
        </html>
        """
        # mail.Display()
    name = str(subject)
    # Declaring directory to store draft mails
    mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Mail_Automations'+'//'+name+'.msg')

