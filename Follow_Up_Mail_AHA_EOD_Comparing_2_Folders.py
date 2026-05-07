# -*- coding: utf-8 -*-
"""
Created on Fri Aug  5 16:30:38 2022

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

import win32com.client as win32
outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
root_folder = outlook.Folders("Dinesh.Charan@sc.com")
print (root_folder)
# subfolder = root_folder.Folders['All'].Folders['Main Folder'].Folders['Subfolder']
AHA_FOLDER = root_folder.Folders['Inbox'].Folders['AHA_EOD']
print (AHA_FOLDER)
Mails_To_Send = root_folder.Folders['Inbox'].Folders['Mails_To_Send_AHA_EOD']
print (Mails_To_Send)
messages = AHA_FOLDER.Items
print(messages)

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")
# df1 = pd.read_excel('New_AHA defect July.xlsx')
df1 = pd.read_excel('AHA defect-dec,2022.xlsx', sheet_name = 'Chaser Emails ')
df1['Bank ID']

#for each in df1['Bank ID']:
#    print (type(each))

def createReply(email:object):
    for each in df1['Bank ID']:
        if str(each) in str(email.subject):
            reply = email.Reply()
            reply = email.ReplyAll()
            email.Subject = str(email.subject) + "- REMINDER 1"
            #newBody = "Dear friend,\n\nThis should be added on top.\nI hope this works\n\nkr\ntst\n"
            newBody = "Good Day, This case is pretty urgent as we have to circulate the MI reports to the concerned stakeholders. Hence, could you please treat this on priority and let us know the details soon. Please provide your updates by 23 Aug 2022. Kindly ping Nikita for any clarifications needed. Please ignore if you have already responded. Thanks."
            reply.HTMLBody = newBody + reply.HTMLBody
            reply.Move(Mails_To_Send)
            #reply.Send()


# Counter to count number of mails addressed
Initial_Count = 0

for mailItem in AHA_FOLDER.Items:
        #if mailItem.Subject == "AHA EOD email summary - 05-08-2022 - 1510806":
        Initial_Count = Initial_Count + 1
        print("Running")
        createReply(mailItem)
        print("Curretn_Mails_Sent:", Initial_Count)

print("Total_Mails_Sent:", Initial_Count)