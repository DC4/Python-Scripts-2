# -*- coding: utf-8 -*-
"""
Created on Tue Mar  4 13:16:26 2025

@author: 1510806
"""

# import pandas
# import pandas
import pandas as pd
import numpy as np
import os
import time
import openpyxl
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
import pandas as pd
import win32com.client as win32
import time
import sys
import subprocess
import os
from datetime import date
import numpy as np
import win32com.client
import datetime as dt
import time 
 
# store starting time 
begin = time.time() 


# Fetching the dataset - "VM SPM Tactical Solution - Case Details"

# os.chdir('C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\SPM - BAU\\5 - ROWG')
os.chdir('C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\SPM - BAU\\5 - ROWG')
# Today = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//FSR KT//Py_Workings//Today.xlsx')
VM_SPM = pd.ExcelFile('VM SPM Tactical Solution- Case Details (6) 2.xlsx')
VM_SPM = pd.read_excel(VM_SPM, 'SPM Tactical Solution_Case Deta')
print("Shape of VM_SPM: ", VM_SPM.shape)

# Filter status column with Engineering Assessment, Support Assessment, Awaiting Bundling, New Patch, Patch in Progress, Suspended, URR Concluded, Workaround-Released and copy the data in a separate worksheet. 
# Status = ['Engineering Assessment', 'Support Assessment', 'Awaiting Bundling', 'New Patch', 'Patch In Progress', 'Suspended', 'URR Concluded', 'Workaround-Released']
# VM_SPM = VM_SPM[VM_SPM['Status'].isin(Status)]
# print("Shape of VM_SPM: ", VM_SPM.shape)
Set1 = VM_SPM[VM_SPM['Status'].str.contains("Engineering Assessment", na=False, case=False)]
Set2 = VM_SPM[VM_SPM['Status'].str.contains("Support Assessment", na=False, case=False)]
Set3 = VM_SPM[VM_SPM['Status'].str.contains("Awaiting Bundling", na=False, case=False)]
Set4 = VM_SPM[VM_SPM['Status'].str.contains("New Patch", na=False, case=False)]
Set5 = VM_SPM[VM_SPM['Status'].str.contains("Patch In Progress", na=False, case=False)]
Set6 = VM_SPM[VM_SPM['Status'].str.contains("Suspended", na=False, case=False)]
Set7 = VM_SPM[VM_SPM['Status'].str.contains("URR Concluded", na=False, case=False)]
Set8 = VM_SPM[VM_SPM['Status'].str.contains("Workaround-Released", na=False, case=False)]
VM_SPM = Set1.append([Set2, Set3, Set4, Set5, Set6, Set7, Set8])
print("Shape of VM_SPM: ", VM_SPM.shape)
# VM_SPM.to_excel("VM_SPM.xlsx")

# • Add a column beside the impacted platform and name as Impacted Group.

Impacted_Groups = pd.ExcelFile('Impacted Groups.xlsx')
Impacted_Groups = pd.read_excel(Impacted_Groups, 'Sheet1')
print("Shape of Impacted_Groups: ", Impacted_Groups.shape)
# VM_SPM['Impacted Platform'] = VM_SPM['Impacted Platform'].astype(str)
# Impacted_Groups['Impacted Platform'] = Impacted_Groups['Impacted Platform'].astype(str)
# Impacted_Groups['Impacted Groups'] = Impacted_Groups['Impacted Groups'].astype(str)
# Match = pd.merge(VM_SPM['Impacted Platform'], Impacted_Groups,  on ='Impacted Platform', how ='left')
#new_df = VM_SPM.merge(Impacted_Groups, on=['Impacted Platform'], how='left')
VM_SPM = VM_SPM.merge(Impacted_Groups, on ='Impacted Platform', how='left')
# VM_SPM['Impacted Group'] = Match['Impacted Groups']
# VM_SPM.to_excel("VM_SPM.xlsx")

# •	Insert Three columns besides Vulnerability notification date and keep cells name as Today’s date, Days and Aging.

# # Sample date&time variable
# date_time_var = dt.datetime.now()
# # Convert to Pandas datetime object
# date_time_obj = pd.to_datetime(date_time_var)
# # Remove time from the datetime object
# date_var = date_time_obj.date()
# # Convert the date object to a string
# date_str = date_var.strftime('%Y-%m-%d')

VM_SPM['Todays Date'] = dt.datetime.now()
VM_SPM['Days'] = (VM_SPM['Todays Date'] - VM_SPM['Vulnerability Notification Date']).dt.days
VM_SPM.to_excel("VM_SPM.xlsx")

# Define the function to categorize ages
def categorize_days(days):
    if days <= 30:
        return '0-30'
    elif days > 30 and days <= 60:
        return '31-60'
    else:
        return '>60'

# Apply the function to the Age column using the apply() function
VM_SPM['Aging'] = VM_SPM['Days'].apply(categorize_days)
# VM_SPM.to_excel("VM_SPM.xlsx")

# Networkdays Logic - Pre & Post URR:
    
## PRE URR ##
# For Engineering Assessment
EA = VM_SPM[VM_SPM['Status'].str.contains("Engineering Assessment", na=False, case=False)].reset_index()
#np.busday_count(EA['Vulnerability Notification Date'], EA['Todays Date'])
#np.busday_count(EA['Vulnerability notification date'], EA['Todays Date'] + datetime.timedelta(days=1))
EA_Days = np.busday_count(EA['Vulnerability Notification Date'].values.astype('datetime64[D]'), EA['Todays Date'].values.astype('datetime64[D]'))
EA_Days = pd.DataFrame(EA_Days)
# EA = EA.append(EA_Days)
# EA = EA.append(EA_Days, ignore_index=False)
EA = pd.concat([EA, EA_Days], axis=1)
EA = EA.drop("Days", axis='columns')
EA.rename(columns={0:'Days'}, inplace=True)
EA.Days = EA.Days - 1
#EA.columns
EA.to_excel("EA.xlsx")
# VM_SPM.to_excel("VM_SPM.xlsx")

# For Support Assessment
SA = VM_SPM[VM_SPM['Status'].str.contains("Support Assessment", na=False, case=False)].reset_index()
#np.busday_count(SA['Vulnerability Notification Date'], SA['Todays Date'])
#np.busday_count(SA['Vulnerability notification date'], SA['Todays Date'] + datetime.timedelta(days=1))
SA_Days = np.busday_count(SA['PE Alert Confirmation Date'].values.astype('datetime64[D]'), SA['Todays Date'].values.astype('datetime64[D]'))
SA_Days = pd.DataFrame(SA_Days)
# SA = SA.append(SA_Days)
# SA = SA.append(SA_Days, ignore_index=False)
SA = pd.concat([SA, SA_Days], axis=1)
SA = SA.drop("Days", axis='columns')
SA.rename(columns={0:'Days'}, inplace=True)
SA.Days = SA.Days - 1
#SA.columns
SA.to_excel("SA.xlsx")
# VM_SPM.to_excel("VM_SPM.xlsx")
# Pre URR Dataset
Pre_URR = EA.append(SA)
Pre_URR.to_excel("Pre_URR.xlsx")

## POST URR ##
# URR concluded, Awaiting Bundling ,workaround Released, Patch in progress, Suspended, New Patch later
Post_URR = pd.DataFrame()
Set3 = VM_SPM[VM_SPM['Status'].str.contains("Awaiting Bundling", na=False, case=False)]
Set4 = VM_SPM[VM_SPM['Status'].str.contains("New Patch", na=False, case=False)]
Set5 = VM_SPM[VM_SPM['Status'].str.contains("Patch In Progress", na=False, case=False)]
Set6 = VM_SPM[VM_SPM['Status'].str.contains("Suspended", na=False, case=False)]
Set7 = VM_SPM[VM_SPM['Status'].str.contains("URR Concluded", na=False, case=False)]
Set8 = VM_SPM[VM_SPM['Status'].str.contains("Workaround-Released", na=False, case=False)]
Post_URR = Post_URR.append([Set3, Set4, Set5, Set6, Set7, Set8])
Post_URR = Post_URR.reset_index()
print("Shape of Post_URR: ", Post_URR.shape)
#np.busday_count(Post_URR['Vulnerability Notification Date'], Post_URR['Todays Date'])
#np.busday_count(Post_URR['Vulnerability notification date'], Post_URR['Todays Date'] + datetime.timedelta(days=1))
Post_URR_Days = np.busday_count(Post_URR['Final URR concluded Date'].values.astype('datetime64[D]'), Post_URR['Todays Date'].values.astype('datetime64[D]'))
Post_URR_Days = pd.DataFrame(Post_URR_Days)
# Post_URR = Post_URR.append(Post_URR_Days)
# Post_URR = Post_URR.append(Post_URR_Days, ignore_index=False)
Post_URR = pd.concat([Post_URR, Post_URR_Days], axis=1)
Post_URR = Post_URR.drop("Days", axis='columns')
Post_URR.rename(columns={0:'Days'}, inplace=True)
Post_URR.Days = Post_URR.Days - 1
#Post_URR.columns
Post_URR.to_excel("Post_URR.xlsx")


# Aging for PRe & Post URR
Pre_Post_URR = pd.DataFrame()
Pre_Post_URR = Pre_URR.append(Post_URR)

# Define the function to categorize ages
def Aging_calculation(days):
    if days < 30:
        return '0-30'
    elif days >= 30 and days <= 60:
        return '30-60'
    else:
        return '>60'

# Apply the function to the Age column using the apply() function
Pre_Post_URR = Pre_Post_URR.drop("Aging", axis='columns')
Pre_Post_URR['Aging'] = Pre_Post_URR['Days'].apply(Aging_calculation)
Pre_Post_URR.to_excel("Pre_Post_URR.xlsx")

# Rearranging Columns
VM_SPM = VM_SPM[['Unique ID', 	'Status', 	'VulnDB ID', 	'VulnDB Last Modified Date', 	'CVE ID', 	'CVE Description', 	'Product Name', 	
        'Impacted Platform', 	'Impacted Groups', 	'Product Type', 	'Impacted Product Version Name', 	'Patch Availability Date', 	
        'Patch Availability', 	'Is Patch Available', 	'Exploit Availability', 	'Actively Attacked', 	'Threat Rating', 	
        'CVSS2 Base Score', 	'Access Vector', 	'Platform', 	'Vulnerability Rating', 	'CVSS3 Base Score', 	
        'CVSS3 Scope', 	'CVSS3 Attack Vendor', 	'Vulnerability Title', 	'Vendor Name', 	'Alert Received Date', 	
        'Vulnerability Notification Date', 	'Todays Date', 	'Days', 	'Aging', 	'Exploit Publish Date', 	
        'Creation Type', 	'Classification Attack Type', 	'Classification Disclosure', 	'Classification Exploit', 	
        'Classification Impact', 	'Classification Location', 	'Classification others', 	'Classification Solution', 	
        'Classification VulnDB ID', 	'PE Advisory Released Date', 	'Affected Product/Components', 	'Applicability', 	
        'PE Alert Confirmation Date', 	'Engineering In-Build Control', 	'PS Alert Confirmation Date', 	
        'PS Alert Modification Date', 	'SLA Category', 	'Unified Risk Rating', 	'Impact Rating', 	
        'Support In-build Control', 	'Mitigating Control', 	'Patch Status', 	'CRQ Number', 	'Non Affected Product Version', 	
        'Remarks', 	'Resolution', 	'Is this Superseding Patch', 	'Superseded Case ID', 	'Superseded Patch Remarks', 	
        'Non Impacted Product Version', 	'Do you want to Manually Override URR', 	'Manual URR', 	'New SLA Start Date', 	
        'SLA Start Date', 	'Category A SLA End Date', 	'Category B SLA End Date', 	'Category C SLA End Date', 	'Category D SLA End Date', 
        'Category E SLA End Date', 	'SPM Case Creation Date', 	'Vulnerability Threat Notification Date', 	'Engineering Advisory Date', 	
        'PE Assessment Date', 	'PS Assessment Date', 	'Impact Rating Concluded Date', 	'URR Elevation Date', 	'Final URR concluded Date', 	
        'Patch Deployed Date', 	'SPM Case Remediation Date', 	'CVE Details Updated Date', 	'Attack Complexity', 	'Privileges Required', 	
        'User Interaction', 	'Epss Rating', 	'Epss Score']]

VM_SPM.to_excel("VM_SPM.xlsx")
# VM_SPM.to_excel("VM_SPM.xlsx")

## Pivot ##
## Pre URR ##

# Replace the values to sort the Threat Rating in Descending
vals_to_replace = {'Low':'1Low', 'Medium':'2Medium', 'High':'3High', 'Critical':'4Critical'}
Pre_URR['Threat Rating'] = Pre_URR['Threat Rating'].map(vals_to_replace)

Pre_URR_Data = Pre_URR[['Status','Impacted Platform','Aging', 'Threat Rating', 'Unique ID']]
# Pre_URR_Pivot = Pre_URR_Data.groupby(['Impacted Platform','Threat Rating'], sort=False).agg('sum').unstack(fill_value=0)
# Pre_URR_Pivot = Pre_URR_Data.groupby(['Impacted Platform','Aging', 'Threat Rating'])['Unique ID'].agg(['count','sum']).unstack(fill_value=0).reset_index()
# Pre_URR_Pivot.columns
# Pre_URR_Pivot = Pre_URR_Data.groupby(['Status','Impacted Platform','Aging','Threat Rating'])['Unique ID'].agg(['count']).unstack(fill_value=0).reset_index()
Pre_EA = Pre_URR_Data[Pre_URR_Data['Status'].str.contains("Engineering Assessment", na=False, case=False)]
# Pre_EA_Pivot = Pre_EA.groupby(['Status','Impacted Platform','Aging','Threat Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Threat Rating']).reset_index()
Pre_EA_Pivot = Pre_EA.groupby(['Status','Impacted Platform','Aging','Threat Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Threat Rating']).reset_index().sort_index(axis=1, ascending=True)
Pre_EA_Pivot = Pre_EA_Pivot[Pre_EA_Pivot.columns[::-1]]
Pre_EA_Pivot['Grand Total'] = Pre_EA_Pivot.sum(axis=1)
Pre_EA_Pivot.rename(columns={'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'}, inplace=True)
# Pre_EA_Pivot = Pre_EA_Pivot.replace({'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'})
Pre_EA_Pivot.to_excel("Pre_URR_EA_Pivot.xlsx")

Pre_SA = Pre_URR_Data[Pre_URR_Data['Status'].str.contains("Support Assessment", na=False, case=False)]
# Pre_SA_Pivot = Pre_SA.groupby(['Status','Impacted Platform','Aging','Threat Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Threat Rating']).reset_index()
Pre_SA_Pivot = Pre_SA.groupby(['Status','Impacted Platform','Aging','Threat Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Threat Rating']).reset_index().sort_index(axis=1, ascending=True)
Pre_SA_Pivot = Pre_SA_Pivot[Pre_SA_Pivot.columns[::-1]]
Pre_SA_Pivot['Grand Total'] = Pre_SA_Pivot.sum(axis=1)
Pre_SA_Pivot.rename(columns={'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'}, inplace=True)
# Pre_EA_Pivot = Pre_EA_Pivot.replace({'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'})
Pre_SA_Pivot.to_excel("Pre_URR_SA_Pivot.xlsx")
# Pre_URR_Pivot = Pre_URR_Data.groupby(['Status','Aging','Impacted Platform','Threat Rating'])['Unique ID'].agg(['count']).unstack(fill_value=0).reset_index()
# Pre_URR_Pivot = Pre_URR_Data.groupby(['Status','Impacted Platform','Aging', 'Threat Rating']).agg({'Unique ID': ['sum','count']}).unstack(fill_value=0).reset_index()
# Pre_URR_Pivot.loc["Grand Total"] = Pre_URR_Pivot["count"].sum().unstack(fill_value=0)
# Pre_URR_Pivot['Grand Total'] = Pre_URR_Data.groupby(['Status','Impacted Platform','Aging']).agg(['sum']).unstack(fill_value=0).reset_index()
# Pre_URR_Pivot['Grand Total'] = Pre_URR_Pivot.groupby(['Status','Impacted Platform','Aging']).sum()
# Pre_URR_Pivot['Grand Total'] = Pre_URR_Pivot.sum(axis=1)


## Post URR ##

# Replace the values to sort the Threat Rating in Descending
vals_to_replace = {'Low':'1Low', 'Medium':'2Medium', 'High':'3High', 'Critical':'4Critical'}
Post_URR['Unified Risk Rating'] = Post_URR['Unified Risk Rating'].map(vals_to_replace)

Post_URR_Data = Post_URR[['Status','Impacted Platform','Aging', 'Unified Risk Rating', 'Unique ID']]

Post_AB = Post_URR_Data[Post_URR_Data['Status'].str.contains("Awaiting Bundling", na=False, case=False)]
# Post_AB_Pivot = Post_AB.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index()
Post_AB_Pivot = Post_AB.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index().sort_index(axis=1, ascending=True)
Post_AB_Pivot = Post_AB_Pivot[Post_AB_Pivot.columns[::-1]]
Post_AB_Pivot['Grand Total'] = Post_AB_Pivot.sum(axis=1)
Post_AB_Pivot.rename(columns={'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'}, inplace=True)
# Pre_EA_Pivot = Pre_EA_Pivot.replace({'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'})
Post_AB_Pivot.to_excel("Post_URR_AB_Pivot.xlsx")

Post_NP = Post_URR_Data[Post_URR_Data['Status'].str.contains("New Patch", na=False, case=False)]
# Post_NP_Pivot = Post_NP.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index()
Post_NP_Pivot = Post_NP.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index().sort_index(axis=1, ascending=True)
Post_NP_Pivot = Post_NP_Pivot[Post_NP_Pivot.columns[::-1]]
Post_NP_Pivot['Grand Total'] = Post_NP_Pivot.sum(axis=1)
Post_NP_Pivot.rename(columns={'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'}, inplace=True)
# Pre_EA_Pivot = Pre_EA_Pivot.replace({'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'})
Post_NP_Pivot.to_excel("Post_URR_NP_Pivot.xlsx")

Post_PP = Post_URR_Data[Post_URR_Data['Status'].str.contains("Patch In Progress", na=False, case=False)]
# Post_PP_Pivot = Post_PP.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index()
Post_PP_Pivot = Post_PP.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index().sort_index(axis=1, ascending=True)
Post_PP_Pivot = Post_PP_Pivot[Post_PP_Pivot.columns[::-1]]
Post_PP_Pivot['Grand Total'] = Post_PP_Pivot.sum(axis=1)
Post_PP_Pivot.rename(columns={'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'}, inplace=True)
# Pre_EA_Pivot = Pre_EA_Pivot.replace({'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'})
Post_PP_Pivot.to_excel("Post_URR_PP_Pivot.xlsx")

Post_S = Post_URR_Data[Post_URR_Data['Status'].str.contains("Suspended", na=False, case=False)]
# Post_S_Pivot = Post_S.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index()
Post_S_Pivot = Post_S.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index().sort_index(axis=1, ascending=True)
Post_S_Pivot = Post_S_Pivot[Post_S_Pivot.columns[::-1]]
Post_S_Pivot['Grand Total'] = Post_S_Pivot.sum(axis=1)
Post_S_Pivot.rename(columns={'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'}, inplace=True)
# Pre_EA_Pivot = Pre_EA_Pivot.replace({'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'})
Post_S_Pivot.to_excel("Post_URR_S_Pivot.xlsx")

Post_UC = Post_URR_Data[Post_URR_Data['Status'].str.contains("URR Concluded", na=False, case=False)]
# Post_UC_Pivot = Post_UC.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index()
Post_UC_Pivot = Post_UC.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index().sort_index(axis=1, ascending=True)
Post_UC_Pivot = Post_UC_Pivot[Post_UC_Pivot.columns[::-1]]
Post_UC_Pivot['Grand Total'] = Post_UC_Pivot.sum(axis=1)
Post_UC_Pivot.rename(columns={'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'}, inplace=True)
# Pre_EA_Pivot = Pre_EA_Pivot.replace({'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'})
Post_UC_Pivot.to_excel("Post_URR_UC_Pivot.xlsx")

Post_WR = Post_URR_Data[Post_URR_Data['Status'].str.contains("Workaround-Released", na=False, case=False)]
# Post_WR_Pivot = Post_WR.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index()
Post_WR_Pivot = Post_WR.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).unstack(level=['Aging','Unified Risk Rating']).reset_index().sort_index(axis=1, ascending=True)
Post_WR_Pivot = Post_WR_Pivot[Post_WR_Pivot.columns[::-1]]
Post_WR_Pivot['Grand Total'] = Post_WR_Pivot.sum(axis=1)
Post_WR_Pivot.rename(columns={'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'}, inplace=True)
# Pre_EA_Pivot = Pre_EA_Pivot.replace({'1Low':'Low', '2Medium':'Medium', '3High':'High', '4Critical':'Critical'})
Post_WR_Pivot.to_excel("Post_URR_WR_Pivot.xlsx")

## PowerBI Data ##
PowerBI_Pre_URR = Pre_URR_Data.groupby(['Status','Impacted Platform','Aging','Threat Rating'])['Unique ID'].agg(['count']).reset_index()
PowerBI_Pre_URR.to_excel("PowerBI_Pre_URR.xlsx")

PowerBI_Post_URR = Post_URR_Data.groupby(['Status','Impacted Platform','Aging','Unified Risk Rating'])['Unique ID'].agg(['count']).reset_index()
PowerBI_Post_URR.to_excel("PowerBI_Post_URR.xlsx")

time.sleep(1) 
# store end time 
end = time.time()

# total time taken 
print(f"Total runtime of the program is {end - begin}") 