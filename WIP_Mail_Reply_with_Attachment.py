# -*- coding: utf-8 -*-
"""
Created on Fri Aug  5 16:30:38 2022

@author: 1510806
"""

import os 
import win32com.client
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
inbox = outlook.GetDefaultFolder(6)
print(inbox)

root_folder = outlook.Folders("Dinesh.Charan@sc.com")
print (root_folder)
# subfolder = root_folder.Folders['All'].Folders['Main Folder'].Folders['Subfolder']
AHA_FOLDER = root_folder.Folders['Inbox'].Folders['AHA_EOD']
print (AHA_FOLDER)

messages = AHA_FOLDER.Items
messages.Sort("[ReceivedTime]", True)
first_msg = messages.GetLast()
print(first_msg)

attachments = first_msg.Attachments
attachment = attachments[0]
attachment.SaveAsFile(os.getcwd()+'\\'+attachment.filename)

Outlook = win32com.client.Dispatch("Outlook.Application")
mail = Outlook.CreateItem(0)


mail.To = 'Dinesh.Charan@sc.com'
mail.Subject = 'This is a sample'
#attachment = mail.Attachments.Add(myfolder/file.pdf)
mail.Attachments.Add(r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Mail_Ref//' + str(attachment))
mail.Body = 'Sending an attachment through email using python'
mail.Send()