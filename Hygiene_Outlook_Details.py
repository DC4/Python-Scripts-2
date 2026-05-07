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
print("Change os.chdir")
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

from datetime import date
import numpy as np

df1 = pd.read_excel('Sep_FM Hygiene Tracker 2022_V4.xlsx', sheetname = "Name not found2")
df1
len(df1)

unique_BO = df1['Action_Plan_Owner'].unique()
unique_Bank_Ids = df1['Action_Plan_Owner'].str.extract('(\d+)').astype(int)
# unique_Bank_Ids = df1['Action_Plan_Owner'].str.findall(r'(-?\d+\.?\d+)').str.join(' ')
# unique_Bank_Ids = pd.DataFrame(unique_Bank_Ids)

import win32com.client
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
gal = outlook.Session.GetGlobalAddressList()
entries = gal.AddressEntries


for i in range(len(unique_Bank_Ids)):
    #print(unique_Bank_Ids[i])
    recipient = outlook.CreateRecipient(unique_Bank_Ids[i])
    user = recipient.AddressEntry.GetExchangeUser()
    user_manager = recipient.AddressEntry.GetExchangeUser().GetExchangeUserManager()
    if user is not None:
        print("User Name:", user.Name)
        print("User Department:",user.Department)
        print("=================================")
#        print("Manager's Name:", user_manager.Name)
#        print("User First Name:",user.FirstName)
#        print("User Last Name:",user.LastName)
#        print("User Mail Id:",user.PrimarySmtpAddress)
#        print("User Job Title:",user.JobTitle)
#        print("User Office Location:",user.OfficeLocation)
#        print("User BusinessTelephoneNumber:",user.BusinessTelephoneNumber)
#        print("User MobileTelephoneNumber:",user.MobileTelephoneNumber)


# recipient = outlook.CreateRecipient("Dinesh.Charan@sc.com")
# recipient = outlook.CreateRecipient("1510806")
# recipient.Resolve()

# print ("recipient:", recipient)
# print ("recipient.AddressEntry.GetExchangeUser().GetExchangeUserManager():", recipient.AddressEntry.GetExchangeUser().GetExchangeUserManager())
# print ("recipient.AddressEntry.GetExchangeUser().GetExchangeUserManager().PrimarySmtpAddress:", recipient.AddressEntry.GetExchangeUser().GetExchangeUserManager().PrimarySmtpAddress)