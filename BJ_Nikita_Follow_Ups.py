# -*- coding: utf-8 -*-
"""
Created on Fri Aug  5 16:30:38 2022

@author: 1510806
"""


import win32com.client as win32
outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
root_folder = outlook.Folders("Dinesh.Charan@sc.com")
print (root_folder)
# subfolder = root_folder.Folders['All'].Folders['Main Folder'].Folders['Subfolder']
AHA_FOLDER = root_folder.Folders['Inbox'].Folders['Mail_To_Nikita']
print (AHA_FOLDER)
Mails_To_Send = root_folder.Folders['Mails_To_Send_Nikita']
print (Mails_To_Send)
messages = AHA_FOLDER.Items
print(messages)

#for each in df1['Bank ID']:
#    print (type(each))

def createReply(email:object):
    #reply = email.Reply()
    reply = email.ReplyAll()
    email.To = str('Nikita.Singh2@sc.com')
    #newBody = "Dear friend,\n\nThis should be added on top.\nI hope this works\n\nkr\ntst\n"
    newBody = "Hi Nikita - Kindly check on this case please. Thanks."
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