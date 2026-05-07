# -*- coding: utf-8 -*-
"""
Created on Wed Jun 29 13:04:45 2022

@author: 1510806
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
import pandas as pd
import win32com.client as win32
import time
import subprocess
import os
from datetime import date
import numpy as np
import win32com.client
#other libraries to be used in this script 
import os 
from datetime import datetime, timedelta

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

outlook = win32.Dispatch('outlook.application')
# outlook = win32com.client.Dispatch('Outlook.Application') 
mapi = outlook.GetNamespace('MAPI')

# Create Dataframe
df = []
# messages = mapi.Folders("Dinesh.Charan@sc.com").Folders("Inbox").Items    
# messages = mapi.Folders("Dinesh.Charan@sc.com").Folders("Archive").Folders("Mails_To_Send_AHA_EOD").Items
import win32com.client as win32
AHA_FOLDER = win32.Dispatch("Outlook.Application").GetNamespace("MAPI").Folders("Dinesh.Charan@sc.com").Folders['Inbox'].Folders['FM_Hygiene']
print (AHA_FOLDER)

Mails_To_Send = win32.Dispatch("Outlook.Application").GetNamespace("MAPI").Folders("Dinesh.Charan@sc.com").Folders['Inbox'].Folders['FM_Hygiene']
print (Mails_To_Send)

#Mails_To_Send = win32.Dispatch("Outlook.Application").GetNamespace("MAPI").Folders("Dinesh.Charan@sc.com").Folders['Sent Items']
#print (Mails_To_Send)

messages = Mails_To_Send.Items


for message in messages:
    print(message)
    df.append(str(message.Subject))


df = pd.DataFrame(df)
df1 = df.drop_duplicates()
print(df1)
df1.to_excel("AHA_Check.xlsx")
print("\n")
print ("***************************************************************************************")
print ("Change the messages folder accordingly in line 33 & 34 also for line 37 for BJ or AHA")
print ("***************************************************************************************")

###############################################################################

#for account in mapi.Accounts: 
#    print(account.DeliveryStore.DisplayName)
#
#for idx, folder in enumerate(mapi.Folders):
#    #index starts from 1
#    print(idx+1, folder)
#    
#for idx, folder in enumerate(mapi.Folders("Dinesh.Charan@sc.com").Folders):
#    print(idx+1, folder)
## or using index to access the folder
#for idx, folder in enumerate(mapi.Folders(1).Folders): 
#    print(idx+1, folder)
#    
#
#messages = mapi.Folders("Dinesh.Charan@sc.com").Folders("Inbox").Items
## or
#messages = mapi.Folders("Dinesh.Charan@sc.com").Folders("Inbox").Items
#messages = messages.Restrict("[Subject] = 'Slides'")
#for msg in list(messages):
#    print(msg.Subject)
    

