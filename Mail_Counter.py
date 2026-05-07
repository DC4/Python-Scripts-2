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
BJ_Count = 0
AHA_Count = 0
FM_Hygiene_Count = 0
Total_Sent_Mails = 0
# messages = mapi.Folders("Dinesh.Charan@sc.com").Folders("Inbox").Items    
messages = mapi.Folders("Dinesh.Charan@sc.com").Folders("Archive").Folders("FM_CCG_Sent").Items
for message in messages:
    #if message.subject.startswith('AHA'):
    #if (message.subject.find('AHA') != -1):
    #if ((message.subject.find('Bluejeans ') != -1) & (message.subject.find('May,2022') != -1)):
    if ((message.subject.find('Bluejeans') != -1) or (message.subject.find('BJ') != -1) or (message.subject.find('BlueJeans') != -1)):
    #if (message.subject.find('Bluejeans') != -1):
    #if (message.subject.find('Hygiene Tracker') != -1):
        BJ_Count = BJ_Count + 1
        # sender = message.SenderName
        # df.append(sender)
        # print("Found message")
        # print(sender)
        # print(message.Subject)
    elif (message.subject.find('AHA') != -1):
        AHA_Count = AHA_Count + 1
    elif (message.subject.find('**Please Action**') != -1):
        FM_Hygiene_Count = FM_Hygiene_Count + 1
    elif (message.subject.find('') != -1):
        Total_Sent_Mails = Total_Sent_Mails + 1
    else :
        pass
    

# df = pd.DataFrame(df)
# df1 = df.drop_duplicates()
print('BJ_Count :', BJ_Count)
print('AHA_Count :', AHA_Count)
print('FM_Hygiene_Count :', FM_Hygiene_Count)
print('Total_Sent_Mails :', Total_Sent_Mails)
# df1.to_excel("AHA_Check.xlsx")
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
    

