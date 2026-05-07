# -*- coding: utf-8 -*-
"""
Created on Sat Aug  6 13:28:21 2022

@author: 1510806
"""

# -*- coding: utf-8 -*-
"""
Created on Fri Aug  5 16:30:38 2022

@author: 1510806
"""

import os 
import win32com.client as win32
os.chdir('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Mail_Ref//')
outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
root_folder = outlook.Folders("Dinesh.Charan@sc.com")
print (root_folder)
# subfolder = root_folder.Folders['All'].Folders['Main Folder'].Folders['Subfolder']
AHA_FOLDER = root_folder.Folders['Inbox'].Folders['AHA_EOD']
print (AHA_FOLDER)
messages = AHA_FOLDER.Items
print(messages)

def createReply(email:object):
        # For Fetching attachment
        email.Sort("[ReceivedTime]", True)
        first_msg = email.GetLast()
        print(first_msg)
        attachments = email.Attachments
        attachment = attachments[0]
        attachment.SaveAsFile(os.getcwd()+'\\'+attachment.filename)
        email.Attachments.Add(r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Mail_Ref//' + str(attachment))        
        reply = email.Reply()
        #newBody = "Dear friend,\n\nThis should be added on top.\nI hope this works\n\nkr\ntst\n"
        newBody = "Good Day,   Could You please let us know on the below mail soon. Thanks."
        reply.HTMLBody = newBody + reply.HTMLBody
        #reply.Move(drafts)
        reply.Send()

# Counter to count number of mails addressed
Initial_Count = 0

for mailItem in AHA_FOLDER.Items:
        #if mailItem.Subject == "AHA EOD email summary - 05-08-2022 - 1510806":
        Initial_Count = Initial_Count + 1
        print("Running")
        createReply(mailItem)

print("Total_Mails_Sent:", Initial_Count)