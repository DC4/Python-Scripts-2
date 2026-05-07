# -*- coding: utf-8 -*-
"""
Created on Fri Aug  5 17:37:54 2022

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
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

from datetime import date
import numpy as np

# df1 = pd.read_excel('AHA_Data.xlsx')
df1 = pd.read_excel('BJ_LM_Details.xlsx')
# df1 = df1[df1['EOD Defect Count'] > 0]

unique_Bank_Ids = df1['Bank ID'].astype(int)

#for each in unique_Bank_Ids:
#    print (each)
    
# Getting Outlook details:
    
import win32com.client

for i in range(len(unique_Bank_Ids)):
    print (unique_Bank_Ids[i])
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    gal = outlook.Session.GetGlobalAddressList()
    entries = gal.AddressEntries
    recipient = outlook.CreateRecipient(unique_Bank_Ids[i])
    user = recipient.AddressEntry.GetExchangeUser()
    user_manager = recipient.AddressEntry.GetExchangeUser().GetExchangeUserManager()
    Managers_Manager = user_manager.GetExchangeUserManager()
    Super_Boss_1 = Managers_Manager.GetExchangeUserManager()
    Super_Boss_2 = Super_Boss_1.GetExchangeUserManager()
    Super_Boss_3 = Super_Boss_2.GetExchangeUserManager()
    Super_Boss_4 = Super_Boss_3.GetExchangeUserManager()
    Super_Boss_5 = Super_Boss_4.GetExchangeUserManager()
    Super_Boss_6 = Super_Boss_5.GetExchangeUserManager()
    Super_Boss_7 = Super_Boss_6.GetExchangeUserManager()
    Super_Boss_8 = Super_Boss_7.GetExchangeUserManager()
    Super_Boss_9 = Super_Boss_8.GetExchangeUserManager()
    if user is not None:
        print("User Name:", user.Name)
        print("User Office Location:",user.OfficeLocation)
        print("User Department:",user.Department)
        print("Manager's Name:", user_manager.Name)
        print("Managers_Manager:", Managers_Manager.Name)
        print("Super_Boss_1:", Super_Boss_1.Name)
        print("Super_Boss_2:", Super_Boss_2.Name)
        print("Super_Boss_3:", Super_Boss_3.Name)
        print("Super_Boss_4:", Super_Boss_4.Name)
        print("Super_Boss_5:", Super_Boss_5.Name)
        print("Super_Boss_6:", Super_Boss_6.Name)
        print("Super_Boss_7:", Super_Boss_7.Name)
        print("Super_Boss_8:", Super_Boss_8.Name)
        print("Super_Boss_9:", Super_Boss_9.Name)
        #print("User First Name:",user.FirstName)
        #print("User Last Name:",user.LastName)
        #print("User Mail Id:",user.PrimarySmtpAddress)
        #print("User Job Title:",user.JobTitle)
        #print("User BusinessTelephoneNumber:",user.BusinessTelephoneNumber)
        #print("User MobileTelephoneNumber:",user.MobileTelephoneNumber)
        User_Name = user.Name
        User_Department = user.Department
        Manager_Name = user_manager.Name
        Manager_id = user_manager.Alias
        User_First_Name = user.FirstName
        User_Last_Name = user.LastName
        User_Mail_Id = user.PrimarySmtpAddress
        User_Job_Title = user.JobTitle
        User_Office_Location = user.OfficeLocation
        User_BusinessTelephoneNumber = user.BusinessTelephoneNumber
        User_MobileTelephoneNumber = user.MobileTelephoneNumber
    # Framing data set unique to the Business Issue owner
    df2 = df1.loc[df1['Bank ID'] == unique_Bank_Ids[i]] 
    # df2.columns = df2.columns.str.replace('Nature of call [Internal/External]', 'Nature of call')
    # Reset Index
    df2.reset_index(drop=True, inplace=True)
    Id = df2['Bank ID'].iloc[0]
    Bank_ID = str(Id)
    Name = str(User_Name)
    Country = str(df2['Country'].iloc[0])
    Line_Manager = str(Manager_Name)
    Line_Manager_id = str(Manager_id)
    Date_of_Breach = str(df2['Date/s of breach'].iloc[0])
    FM_EXCO_TM_MT_Member  = " "
    FCOO = " "
    Nature_of_Meetings = str(df2['Nature of call\n[Internal/External]'].iloc[0])
    #Exceptions_Details_Commentaries = str(df2['Exception Details/ Commentaries'].iloc[0])
    Exceptions_Details_Commentaries = str(df2['Rootcause:\na. Aware of the requirement but intentionally not dialing in; \nb. Aware of the requirement but forgot to dial in; \nc. Unaware of/ misinterpreted the requirement; \nd. Others - Specify'].iloc[0])
    Meeting_resulted_in_a_transaction = str(df2['Does the exception leads to an transaction\n[Y-YES/N-NO]'].iloc[0])
        
#    Defect_count = df2['Defect_count'].iloc[0]
#    Date = df2['Date'].iloc[0]
    # Converts date to the needed format
    # Date = Date.strftime('%Y-%m-%d')
    today = date.today().strftime('%Y-%m-%d')
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)
    # Including Transaction date in the subject to prevent overwriting of the mail while saving
    subject = 'URGENT - Blue Jean Recording Check - '+ today + " " + "-" + " "+ str(Id) + " " + "-" + " " + User_Name
    # Recipients for to
    #To_recipients = [Bank_ID; Line_Manager]
    #mail.To = Bank_ID
    # To_recipients = [Bank_ID; Line_Manager_id]
    mail.To = Bank_ID + ';' + Line_Manager_id
    #mail.To = "; ".join(To_recipients)
    #mail.To = str(df2['Bank ID'].iloc[0])
    mail.Subject = subject
    # Recipients for cc
    #recipients = ['Dinesh.Charan@sc.com', 'Xavier.Dionette-Marie@sc.com']
    # recipients = ['1510806']
    recipients = ['FMFOCCGNonHub@sc.com; Jacqueline.Koh@sc.com; Xavier.Dionette-Marie@sc.com; Mohamed-Yousuf.Sarabudeen@sc.com; Nikita.Singh2@sc.com; Zahra.Asad@sc.com']
    mail.CC = "; ".join(recipients)
    mail.Sensitivity = 3
    result = df2.to_html()
    mail.HTMLBody = """
        <html>
        <body>
        Good Day,
        <br></br>
        <br></br>This is regarding Blue Jeans call recording - based on the below details, it is seen that the calls mentioned here have not been recorded and are treated as a breach – hence we will be registering this case in FMSW as per CCG Protocols.<br></br>
        <br></br>Any BJ call – Internal / External needs to be recorded. If there were any technical issues during the call then relevant SRM / Problem Ticket details need to be submitted as evidence. Otherwise, the call will be treated as a breach if not recorded.<br></br>
        <br></br>We request you to please check from your end with the IT team once so that the future calls are recordable.<br></br>
        <br></br>For the current case - Please share us the confirmation for the below details. In case of any changes please let us know.
        
        <u style="text-decoration-color:red">
<p style="color:red;"> <b> The next Steps would be as below: </b></p>
</u>
<u style="text-decoration-color:black"> <p style="color:black;"> <b> 1. Coaching and counselling by the MANAGER – Please confirm via mail once completed </b></p></u>
<u style="text-decoration-color:black"> <p style="color:black;"> <b> 2. Attestation by USER to future compliance – Please confirm via mail once completed </b></p></u> 
3.	Removal of Blue Jeans licence for a period of 3 months (Carried out by CCG)
<br></br>(After 90 days, a request will need to be raised via Leap and it will go through the normal line manager approval process and submission: link <a href="https://ts.standardchartered.com/content/sites/technology-catalogue/products-services/technology-innovation/technology-services/end-user-services/communication-collaboration/voice-video-conferencing/bluejeans?selectedTabId=product-information">here</a>)

<u style="text-decoration-color:red">
<p style="color:red;"> <b> Below would be uploaded into FMSW - (Please amend the table if necessary and reply back ASAP): </b></p>
</u>
 
<p>Dear <td style="text-align:center" > """    + Name +     """  </td> and <td style="text-align:center" > """    + Line_Manager +     """  </td>,</p>
 
<p> It is mandatory for front office staff to dial into their Blue Jeans meetings via a recorded line for all meetings (Internal AND external) with limited exceptions stated here.
All staff breaches were observed after 25th June post FM Communication <a href="http://fm.zone1.scb.net/sites/COO/Lists/Announcements/DispForm.aspx?ID=1067&Source=http%3A%2F%2Ffm%2Ezone1%2Escb%2Enet%2Fsites%2FCOO%2Fdefault%2Easpx%3FPaged%3DTRUE%26p%5FCreated%3D20210705%252005%253a08%253a05%26p%5FID%3D1070%26PageFirstRow%3D11%26%26View%3D%7BB47E7995%2D3BD0%2D43C6%2D9743%2D530CCCE6F2E6%7D&ContentTypeId=0x010400556844D663FF6B4A8D2A7AF4171A7DE7">“Breaches In Mandatory Recording of Blue Jeans”</a> , will be subject to i) Removal of Blue Jeans licence for a period of 3 months, ii) Coaching and counselling and iii) Attestation to future compliance.
</p>

<u style="text-decoration-color:black">
<p style="color:black;"> <b> FO Line Manager </b></p></u>
<p>As communicated to all Financial Markets (FM) and Treasury Market (TM) Front Office colleagues on 25 June 2021, all future breaches of the requirement to use a recorded BlueJeans line for internal and external communications will be escalated immediately to the colleague’s respective ExCo/MT member, COO and Line Manager. This will be done via the FMSW.</p>
<p>The colleague’s Line Manager is responsible for taking timely action to remind the colleague of this mandatory requirement.</p>

     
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
    <table style="background-color:#FFFFFF;">
      <tr>
        <th style="text-align:center" >Bank ID </th>
        <th style="text-align:center" >Name</th>
        <th style="text-align:center" >Country</th>
        <th style="text-align:center" >Line Manager</th>
        <th style="text-align:center" >Date of Breach (MM/DD/YYYY)</th>
        <th style="text-align:center" >FM EXCO/TM MT Member</th>
        <th style="text-align:center" >FCOO</th>
        <th style="text-align:center" >Nature of Meetings</th>
        <th style="text-align:center" >Exceptions Details/Commentaries</th>
        <th style="text-align:center" >Meeting resulted in a transaction?</th>
        
      </tr>
      <tr>
      
        <td style="text-align:center" > """    + Bank_ID +  """  </td>
        <td style="text-align:center" > """    + Name +     """  </td>
        <td style="text-align:center"> """     + Country +     """  </td>
        <td style="text-align:center" > """    + Line_Manager_id + " - " + Line_Manager +     """  </td>
        <td style="text-align:center" > """    + Date_of_Breach +     """  </td>
        <td style="text-align:center" > """    + FM_EXCO_TM_MT_Member +     """  </td>
        <td style="text-align:center" > """    + FCOO +     """  </td>
        <td style="text-align:center" > """    + Nature_of_Meetings +     """  </td>
        <td style="text-align:center" > """    + Exceptions_Details_Commentaries +     """  </td>
        <td style="text-align:center" > """    + Meeting_resulted_in_a_transaction +     """  </td>
      </tr>   
    </table>
  </body>
</html>

<p><u style="text-decoration-color:red">
<p style="color:red;"> <b> [Action]: </b></p>
</u>As the Line Manager of the colleague listed above, you are required to conduct and commentate the Fair Accountability Outcome of the aforementioned breach in FMSW.
Suggested disciplinary actions, subject to severity, include: Coaching</p>

<u style="text-decoration-color:black">
<p style="color:black;"> <b> FO Staff Responsible </b></p></u>
<p>As communicated to all FM Front Office colleagues on <a href="http://fm.zone1.scb.net/sites/COO/Lists/Announcements/DispForm.aspx?ID=1059&Source=http%3A%2F%2Ffm%2Ezone1%2Escb%2Enet%2Fsites%2FCOO%2FLists%2FAnnouncements%2FAllItems%2Easpx%3FPaged%3DTRUE%26p%5FCreated%3D20210519%252010%253a03%253a55%26p%5FID%3D1060%26PageFirstRow%3D6%26%26View%3D%7B9BEEEBEE%2D58D5%2D47EE%2DAC07%2D453040B3743B%7D&ContentTypeId=0x010400556844D663FF6B4A8D2A7AF4171A7DE7">17 May 2021</a> and <a href="http://fm.zone1.scb.net/sites/COO/Lists/Announcements/DispForm.aspx?ID=1067&Source=http%3A%2F%2Ffm%2Ezone1%2Escb%2Enet%2Fsites%2FCOO%2Fdefault%2Easpx%3FPaged%3DTRUE%26p%5FCreated%3D20210705%252005%253a08%253a05%26p%5FID%3D1070%26PageFirstRow%3D11%26%26View%3D%7BB47E7995%2D3BD0%2D43C6%2D9743%2D530CCCE6F2E6%7D&ContentTypeId=0x010400556844D663FF6B4A8D2A7AF4171A7DE7">25 June 2021</a>, it is a mandatory requirement for you to dial into all BlueJeans meetings (internal AND external) via a recorded line with limited exceptions.</p>

<p><u style="text-decoration-color:red">
<p style="color:red;"> <b> [Action]: </b></p>
</u>Post Line Manager review and disciplinary action, you are required to commentate your acknowledgement and attestation that you will be in compliance with the recording requirement in FMSW.</p>

<p>Failure to complete the attestation, or any future breaches, may result in disciplinary action being taken against you and/or permanent revocation of BlueJeans license.
I also ask that you review the Standards for Video Conferencing (“VC”) Usage in Financial Markets (FM) to re-familiarise yourself with the content.
</p>

<p>Further to you breaching this requirement, your BlueJeans licence will be removed for a period of 3 months by this month end. 
After 90 days, you will need to raise the request via Leap and need to go through the normal line manager approval process and submission:
<br></br><a href="https://ts.standardchartered.com/content/sites/technology-catalogue/products-services/technology-innovation/technology-services/end-user-services/communication-collaboration/voice-video-conferencing/bluejeans?selectedTabId=product-information"> https://ts.standardchartered.com/content/sites/technology-catalogue/products-services/technology-innovation/technology-services/end-user-services/communication-collaboration/voice-video-conferencing/bluejeans?selectedTabId=product-information </a>
</p>

<p>Any queries (TM/FM) with regards to the exception/s, please let me know.</p>

        <br>Thanks & Regards,</br>
        <br>CCG - Business Management</br>

        
        </body>
        </html>
        """
    name = str(subject)
    #mail.Categories='Red category'
    #mail.Save()
    #mail.Send()
    # Declaring directory to store draft mails
    mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//BJ_Mails'+'//'+name+'.msg')