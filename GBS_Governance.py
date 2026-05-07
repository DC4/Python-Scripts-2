# -*- coding: utf-8 -*-
"""
Created on Sun Jan 15 13:13:29 2023

@author: 1510806
"""

##########################################################################################################################################
                ############################################## GBS Governance ##############################################
##########################################################################################################################################

# import pandas
import openpyxl
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
import pandas as pd
import win32com.client
import win32com.client as win32
import time
import subprocess
import os

print ("Ensure the column order is same as previous months in - Detailed Issues and Actions Report")

#  	Step 1&2:
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//Python_Input//GBS_Gov_Sep23")
GBS_Gov_Raw_Data = pd.read_excel('Detailed Issues and Actions Report on 02 Oct 23.xlsx')
print(GBS_Gov_Raw_Data.shape)


# Delete Column K - Initiator Organization
#GBS_Gov_Raw_Data = GBS_Gov_Raw_Data.drop(['Initiator Organization'], axis=1)
# print(GBS_Gov_Raw_Data.shape)
# Identify GBS MY FMO issues that are open

#Save current month updates in the folder -> http://teamsites.sc.com/sites/Central_Control_Group_CCG/CCG_Risk_Publications/FMO  SSO RP/GBS Governance
#For Dec update refer to Nov (previous month file) get from the above folder -> Detailed Issues and Actions Report on 05 Dec 22.xlsx
#
#Copy the tab “FMO Name” from previous month file and paste in current month file.

#  	Step 3&4:
print("Get the previous month file for - Detailed Issues and Actions Report on 05 Dec 22")
# Add this FMO Name to current month file from previous month file
Previous_month_file_FMO_Name = pd.read_excel('Detailed Issues and Actions Report on 02 Sep 23.xlsx', sheet_name = "FMO Name")
print(Previous_month_file_FMO_Name.shape)
#  	Step 5:
# Insert a column after Column J (Issue Initiator) with “FMO Name” sheet.
# Name column as “Vlookup” or anything for reference.

# Vlookup
# Base = pd.DataFrame(GBS_Gov_Raw_Data['Issue Initiator'])
Base = GBS_Gov_Raw_Data['Issue Initiator'].to_frame()
Curr_FMO_Data = Previous_month_file_FMO_Name
# Inserting new column for Vlookup purposes:
Curr_FMO_Data["FMO_GBS_Final"] = Curr_FMO_Data["FMO GBS "]
Curr_FMO_Data
# Drop FMO_GBS_Final from Previous_month_file_FMO_Name to prevent duplicate in final dataset
Previous_month_file_FMO_Name = Previous_month_file_FMO_Name.drop(['FMO_GBS_Final'], axis=1)
Curr_FMO_Data.rename(columns = {'FMO GBS ':'Issue Initiator'}, inplace = True)
# Curr_FMO_Data = pd.DataFrame(Curr_FMO_Data['Issue Initiator'])
Curr_FMO_Data = pd.DataFrame(Curr_FMO_Data)
# pd.merge(Base, Previous_month_file_FMO_Name_Vlookup_ref, on ='Issue Initiator', how ='left')
Base['Issue Initiator'] = Base['Issue Initiator'].str.strip()
Curr_FMO_Data['Issue Initiator'] = Curr_FMO_Data['Issue Initiator'].str.strip()
Curr_FMO_Data['FMO_GBS_Final'] = Curr_FMO_Data['FMO_GBS_Final'].str.strip()
# Doing Vlookup
Vlookup_Data = pd.merge(Base, 
                      Curr_FMO_Data[['Issue Initiator','FMO_GBS_Final']], 
                      on ='Issue Initiator', 
                      how ='left')

# Creating a new column in Base data with Vlookup results
GBS_Gov_Raw_Data['VLOOKUP'] = Vlookup_Data['FMO_GBS_Final']
## Debug ##
# writing to Excel
#Vlookup = pd.ExcelWriter('Debug_Vlookup_Data.xlsx')
# write DataFrame to excel
GBS_Gov_Raw_Data.to_excel("Debug_Vlookup_Data.xlsx", index=False)
# Vlookup.save()
print("Step 5 - Debug_Vlookup_Data.xlsx - This excel is for Debugging and checking Vlookup Data")

# Rearrange Columns
GBS_Gov_Raw_Data = GBS_Gov_Raw_Data[['Issue Title', 'Issue ID', 'Status', 'Due Date', 'Owner Organization', 'Owner', 'Actual Owner', 'Rating(GRAM)', 'Issue Type',
 'Issue Initiator', 'VLOOKUP', 'Initiator Organization', 'Created On', 'Action Title', 'Action Status', 'Action Owner', 'Action Due Date',
 'Action Plan Approver Organization', 'Action Plan Approver', 'Final Approver Organization', 'Final Approver',
 'ERR Compliant Status', 'MRE Compliant Status', 'Closed On', 'Initial Action Plan Approval On', 'Last Closed On',
 'Source Type', 'Source', 'Root Cause', 'Root Cause Detail', 'Root Cause Review', 'Rating(CRAM)', 'Rationale for Rating',
 'Risk Accepted Previously', 'No. of times Risk Accepted', 'Related Risk', 'Related Risk ID', 'Impacted Business/Functions']]

# Select rows which do not have NaN value in column 'VLOOKUP'
Base_Not_Null = GBS_Gov_Raw_Data[~GBS_Gov_Raw_Data['VLOOKUP'].isnull()]
Base_Not_Null.columns
print("GBS_Gov_Raw_Data:", len(GBS_Gov_Raw_Data))
print("Base_Not_Null:", len(Base_Not_Null))

# Step 6:
# Select only MY items from Column L "Initiator Organization"
Base_Not_Null['Initiator Organization'] = Base_Not_Null['Initiator Organization'].str.strip()
GBS_Gov_Raw_Data_MY_Data = Base_Not_Null[Base_Not_Null['Initiator Organization'].str.contains('Malaysia|MALAYSIA', na=False, case=False)]
print("Base_Not_Null:", len(GBS_Gov_Raw_Data_MY_Data))
## Debug ##
# writing to Excel
# MY_Data = pd.ExcelWriter('Debug_MY_Data.xlsx')
# write DataFrame to excel
GBS_Gov_Raw_Data_MY_Data.to_excel("Debug_MY_Data.xlsx", index=False)
# MY_Data.save()
print("Step 6 - Debug_MY_Data.xlsx - This excel is for Debugging and checking Malaysia Data")

# Step 7:
# Remove Status close and cancel
options = ['Closed', 'Cancelled', 'CLOSED', 'CANCELLED'] 
# selecting rows based on condition 
MY_FMO_Items = GBS_Gov_Raw_Data_MY_Data.loc[~GBS_Gov_Raw_Data_MY_Data['Status'].isin(options)]
print('MY_FMO_Items_Count:', MY_FMO_Items.shape)
## Debug ##
# writing to Excel
Status_Not_Close_Not_Cancel_Data = pd.ExcelWriter('Debug_Status_Not_Close_Not_Cancel_Data.xlsx')
# write DataFrame to excel
MY_FMO_Items.to_excel("Status_Not_Close_Not_Cancel_Data.xlsx", index=False)
Status_Not_Close_Not_Cancel_Data.save()
print("Step 7 - Debug_MY_Data.xlsx -This excel is for Debugging and checking Status Not as Cancelleed and Closed")
print("Step 7 gives the Entire FMO Items for that month - this can be pasted in new sheet as Exceptions - this is already done in last step of script")
## Debug ##
# writing to Excel
# Exceptions = pd.ExcelWriter('Debug_Exceptions.xlsx')
# write DataFrame to excel
MY_FMO_Items.to_excel("Debug_Exceptions.xlsx", index=False)
# Exceptions.save()
print("Step 7 - Debug_Exceptions.xlsx - This excel is for Debugging and checking the final list of Exceptions")

# Step 8:
    #Cross Check
CC_1 = GBS_Gov_Raw_Data[GBS_Gov_Raw_Data['Initiator Organization'].str.contains('Malaysia|MALAYSIA', na=False, case=False)]
CC_2 = CC_1.loc[~CC_1['Status'].isin(options)]
print('To Cross check if difference in count:')
print('MY_FMO_Items_Count:', MY_FMO_Items.shape)
print('CC_2:', CC_2.shape)
# CC_2.merge(CC_1, how='left', indicator=True)
CC_3 = CC_2.merge(MY_FMO_Items, how='left', indicator=True)
CC_3[CC_3['_merge']=='left_only']
CC_3[CC_3['_merge']=='right_only']
CC_3[CC_3['_merge']=='both']
# CC_2.loc[CC_2['_merge'] == 'left_only']
# Finding rows that were missed earlier
print("1. Step 8 - To check CC_miss dataset")
CC_miss = CC_3[CC_3['_merge']=='left_only']
CC_miss["Issue Initiator"]

print ("To check if names in CC_miss belong to FMO, if so then update in FMO list")
# CC_miss["Issue Initiator"] = pd.DataFrame(CC_miss["Issue Initiator"])
# unique_Names = CC_miss["Issue Initiator"].astype(str)
CC_miss["Issue Initiator"].reset_index(drop=True, inplace=True)
unique_Names = CC_miss["Issue Initiator"].unique()

print("Unique users to be checked if they belong to FMO:\n", unique_Names)
print("If error comes in below for loop then check manually as names may not be in outlook format / users might be missing / left the bank etc...")
print ("For available names update the below list and you can run the script")
# unique_Names = ['Looi, Wai Sean <Looi.Wai-Sean@sc.com>']
# for i in range(len(unique_Names)):
#     print (unique_Names[i])
#     outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
#     gal = outlook.Session.GetGlobalAddressList()
#     entries = gal.AddressEntries
#     recipient = outlook.CreateRecipient(unique_Names[i])
#     user = recipient.AddressEntry.GetExchangeUser()
#     if user is not None:
#         # print("User Name:", user.Alias)
#         print("Alias:", user.Alias)
#         print("Name:", user.Name)
#         print("Department:", user.Department)
#         print("User Job Title:", user.JobTitle)


# Step 9:
    #Cross CheckCreate a new sheet called "Exceptions" having only the "MY_FMO_Items"
Exceptions = MY_FMO_Items

# Step 10:
    # Now do a recon with the old file to identify old / new items and include if there are new items
    # Open the link "https://standardcharteredbank.sharepoint.com/sites/fmitoriskcontrol/SitePages/Homepage.aspx?RootFolder=/sites/fmitoriskcontrol/Shared%20Documents/GBS%20Governance%20Docs&FolderCTID=0x01200043FCC750FFBE004F81E10FC8B4D4CC24&View=%7b26CEC08E-6C1C-4C41-82CD-934E5681710A%7d"
#    bookmarked as FMITORiskControl - Homepage
# Get the previous month file (Ex: Now if Feb’23 get the file "GBS MY_NFRC M7 2021 _V2 - FMO Dec"22.xlsx”) save the file in local. Rename the file as “GBS MY_NFRC M7 2021 _V2 - FMO Jan'23.xlsx”
# In this file Tab 1 & 2 we update. Tab 3 & 4 Jude and team will update.
GBS_MY_NFRC_M7_2021_V2_FMO = pd.read_excel('GBS MY_NFRC M7 2021 _V2 - FMO Aug\'23.xlsx')
print(GBS_MY_NFRC_M7_2021_V2_FMO.shape)

#Top Significant Issues -> High Rating Issues update here
#Less Significant Issues -> Medium and Low Rating Issues update here
# Rename the file Name to the needed month (ex: if it is Dec change as Jan -> GBSMY <Unit> For the month of Jan 2023 ) do in Tab 1 & 2
print ("RENAME IN TAB 1 & 2 MANUALLY - Top row - GBSMY <Unit> For the month of Dec 2022  ")
print ("Fill Columns 'Issue ID  - Issue Initiator' in base file for Top & Low significant issues so that the join results are correct - GBS MY_NFRC M7 2021 _V2 - FMO Dec\'22.xlsx ")
print(GBS_MY_NFRC_M7_2021_V2_FMO)
print("Check if the needed data is added accordingly in the above dataset GBS_MY_NFRC_M7_2021_V2_FMO - for a check")
# Step 11:
    # Format the date columns as DD-mmm-YY for column D, M & Q - Due Date, Created On & Action Due Date
print (". Step 11 - To change the month manually in file for both Top and Less significant tab in the top")
print("Format the date columns as DD-mmm-YY for column D, M & Q - Due Date, Created On & Action Due Date")
print ("If unable to convert the below date format then change the format directly in the Excel and read it in python")
# Exceptions['Due Date'] = pd.to_datetime(Exceptions['Due Date'], errors='coerce')
Exceptions['Due Date'] = Exceptions['Due Date'].dt.date
print(Exceptions['Due Date'])
# Exceptions['Created On'] = pd.to_datetime(Exceptions['Created On'], errors='coerce')
Exceptions['Created On'] = Exceptions['Created On'].dt.date
print(Exceptions['Created On'])
# Exceptions['Action Due Date'] = pd.to_datetime(Exceptions['Action Due Date'], errors='coerce')
Exceptions['Action Due Date'] = Exceptions['Action Due Date'].dt.date
print(Exceptions['Action Due Date'])

print("Change date as needed in Debug_Exceptions.xlsx and read it in Exceptions")
Exceptions_New = pd.read_excel('Debug_Exceptions.xlsx')
Exceptions = Exceptions_New
Exceptions.to_excel("Exceptions.xlsx", index=False)

# Top Significant Issues:
#    Get the Issue ID from column "Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible 
#    do include previous EORP ID for clarity)" in GBS MY_NFRC M7 2021 _V2 - FMO Dec\'22.xlsx and check fosr those ids in 
#    "Exceptions / MY_FMO_Items" file Column B - "Issue ID"

########################################################################################################################################
######################################################## Top Significant Issues ########################################################
########################################################################################################################################
    
#Get the Issue ID from column "Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID, where possible do include previous EORP ID for clarity)" in GBS MY_NFRC M7 2021 _V2 - FMO Dec\'22.xlsx and check for those ids in "Exceptions / MY_FMO_Items" file Column B - "Issue ID"
#
#Concept is the details of “GBS MY_NFRC M7 2021 _V2 - FMO Dec'22.xlsx” must be same in the raw file (Final Output) “MS_ISX_Consolidated_Report.csv” (i.e., “Exceptions” tab). We need to verify that.
#We check only for Column H in Exceptions tab and take only – Medium and High.
#
#Compare Column D – (“Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)”) with Column B (“Issue ID”) in Raw File
#We can leave Column B & C – “Issue Description<Describe in more detail on the issue. This field will also be used to document the issue background, the root cause.This can be copied from Issue Details of M7 >” & “Issue Title” in the file “GBS MY_NFRC M7 2021 _V2 - FMO Dec\'22.xlsx” as it is manual input.
#So, Compare from Column D – Column R with Raw file (Final Output) “MS_ISX_Consolidated_Report.csv”.
#Column S is updated by RM so no need to compare.
#Once comparison is completed HIGHLIGHT the row in the “Exceptions” tab for check completion.
#If the Issue ID is not found in “Exceptions” tab then check in the 1st tab “Manual_MS_ISX_Consolidated_Repo” of the file “MS_ISX_Consolidated_Report.csv” -> Check Column C (“Status”), Status might be “Closed”.
#So, for Closed items it must be shown for in the “GBS MY_NFRC M7 2021 _V2 - FMO Dec'22.xlsx” file for the closed month – This is mentioned in “Column E”. Then in comments  (“Column R”) mention that it will be removed for next month. Then in the next month remove the item. (Ex: 'Dec 22: This action has been closed as per status. No further action required.)
#If any other status like “Action Plan Implementation” then update the same for the Issue ID in the file for “Top Significant Issues”.
#If there is any difference between details in “Top Significant” tab and “Exception” tab, then update details from “Exception” tab to “Top Significant” tab for the particular “Issue ID”
#In “Exceptions” tab Column C is Overall status Column O is individual status. So, when updating into “Top Significant” we can remove items that are having Column O as Closed.
#Concept is once all the Issues in Column O is Closed then Column C is update as Closed.
#After completion if there are any new issues in “Exceptions” include that in the “Top Significant” if they are of priority Medium or High
#DO SIMILAR PROCESS FOR “Less Significant Issues” only change is priority needs to be “Low”

print (""" Final Check - Guide
       ### Check manually all the rows in TOP_Left_Prev_Month_Data.xlsx with the data in Full dump of Exceptions (or the excel TOP_FULL_Left_Check.xlsx) to update the changes ###
       """)

# Get the Top issues with High priority from Execptions tab
Top_Sig = ['HIGH', 'High', 'MEDIUM', 'Medium'] 
# selecting rows based on condition 
Top_df = Exceptions.loc[Exceptions['Rating(GRAM)'].isin(Top_Sig)]
print('Top_Issues_Count:', Top_df.shape)

# Concatenate the strings and frame a new column for verifying with the Previous month file:
Top_Concat_df = Top_df[['Issue ID', 'Status', 'Due Date', 'Owner Organization', 'Owner', 'Actual Owner', 'Rating(GRAM)', 'Issue Type', 
                         'Issue Initiator', 'Initiator Organization', 'Created On', 'Action Title', 'Action Status', 
                         'Action Owner', 'Action Due Date']]

# Converting to datetime
# Getting only Date
Top_Concat_df['Due Date'] = Top_Concat_df['Due Date'].dt.date
print(Top_Concat_df['Due Date'])
Top_Concat_df['Created On'] = Top_Concat_df['Created On'].dt.date
print(Top_Concat_df['Created On'])
Top_Concat_df['Action Due Date'] = Top_Concat_df['Action Due Date'].dt.date
print(Top_Concat_df['Action Due Date'])

# Removing Leading and Trailing spaces in each column of dataframe
Top_Concat_df = Top_Concat_df.applymap(lambda x: x.strip() if isinstance(x, str) else x)
# Top_Concat_df['concat_col'] = Top_Concat_df.apply(lambda row: row.dropna().tolist(), axis=1)
Top_Concat_df['concat_col'] = Top_Concat_df[Top_Concat_df.columns[0:]].apply(lambda x: ' '.join(x.dropna().astype(str)),axis=1)

# Exceptions Concatenated columns
# writing to Excel
Top_Concat_df.to_excel("Top_Concat_df.xlsx", index=False)

# Concatenate the Top Significant Issues from the file "GBS MY_NFRC M7 2021 _V2 - FMO Dec'22.xlsx"
# GBS_MY_NFRC_M7_2021_V2_FMO
print("3. Check if entire data is read in the Step 11 - for df -> Top_df_Comp")
Top_df_Comp = pd.read_excel('GBS MY_NFRC M7 2021 _V2 - FMO Aug\'23.xlsx', sheet_name = "Top Significant Issues")
# Reading from the 4th row
Top_df_Comp = Top_df_Comp.iloc[4:]

# Renaming column names
dict = {'GBSMY <Unit> For the month of Dec 2022  ': 'S No',
'Unnamed: 1': 'Issue Description <Describe in more detail on the issue. This field will also be used to document the issue background, the root cause.This can be copied from Issue Details of M7 >',
'Unnamed: 2': 'Issue Title',
'Unnamed: 3': 'Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)',
'Unnamed: 4': 'Status',
'Unnamed: 5': 'Due Date',
'Unnamed: 6': 'Owner Organization',
'Unnamed: 7': 'Owner',
'Unnamed: 8': 'Actual Owner',
'Unnamed: 9': 'Rating(GRAM)',
'Unnamed: 10': 'Issue Type',
'Unnamed: 11': 'Issue Initiator',
'Unnamed: 12': 'Initiator Organization',
'Unnamed: 13': 'Created On',
'Unnamed: 14': 'Action Title (where an action exists)',
'Unnamed: 15': 'Action Status (where an action exists)',
'Unnamed: 16': 'Action Owner (where an action exists)',
'Unnamed: 17': 'Action Due Date(where an action exists)',
'Unnamed: 18': 'Latest status on Action (Month; Updates) For completed actions, this is not required as Action Status will be "Closed".'
}
# call rename () method
Top_df_Comp.rename(columns=dict, inplace=True)

# Converting to datetime
Top_df_Comp['Due Date'] =  pd.to_datetime(Top_df_Comp['Due Date'], format='%d%b%Y:%H:%M:%S.%f')
# Getting only Date
Top_df_Comp['Due Date'] = Top_df_Comp['Due Date'].dt.date
print(Top_df_Comp['Due Date'])
# Converting to datetime
Top_df_Comp['Created On'] =  pd.to_datetime(Top_df_Comp['Created On'], format='%d%b%Y:%H:%M:%S.%f')
# Getting only Date
Top_df_Comp['Created On'] = Top_df_Comp['Created On'].dt.date
print(Top_df_Comp['Created On'])
# Converting to datetime
Top_df_Comp['Action Due Date(where an action exists)'] =  pd.to_datetime(Top_df_Comp['Action Due Date(where an action exists)'], format='%d%b%Y:%H:%M:%S.%f')
# Getting only Date
Top_df_Comp['Action Due Date(where an action exists)'] = Top_df_Comp['Action Due Date(where an action exists)'].dt.date
print(Top_df_Comp['Action Due Date(where an action exists)'])


# print Data frame after rename columns
Top_df_Comp

# Concatenate the strings and frame a new column for verifying with the Top_Concat_df['concat_col']:
print('Ensure to fill up the rows E-M in the previous month file for each Issue ID so concatention results are correct. This is to be done in "Top Significant Issues"')
Top_df_Comp_Concat = Top_df_Comp[['Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)',
                         'Status', 'Due Date', 'Owner Organization', 'Owner', 'Actual Owner', 'Rating(GRAM)', 'Issue Type', 
                         'Issue Initiator', 'Initiator Organization', 'Created On', 'Action Title (where an action exists)', 
                         'Action Status (where an action exists)', 'Action Owner (where an action exists)',
                         'Action Due Date(where an action exists)']]

# Renaming for concatenation check below
Top_df_Comp_Concat.rename(columns = {'Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)':'Issue ID'}, inplace = True)
# Top_df_Comp_Concat['concat_col'] = Top_df_Comp_Concat.apply(lambda row: row.dropna().tolist(), axis=1)
# Removing Leading and Trailing spaces in each column of dataframe
Top_df_Comp_Concat = Top_df_Comp_Concat.applymap(lambda x: x.strip() if isinstance(x, str) else x)
# Concatenating Columns
Top_df_Comp_Concat['concat_col'] = Top_df_Comp_Concat[Top_df_Comp_Concat.columns[0:]].apply(lambda x: ' '.join(x.dropna().astype(str)),axis=1)

# Previous month file Concatenated columns
# writing to Excel
Top_df_Comp_Concat.to_excel("Top_df_Comp_Concat.xlsx", index=False)

# Checking if row in Previous month is present in Final Exceptions
# DF1 is Final Exceptions
df1 = pd.DataFrame(Top_Concat_df)
# DF2 is Previous Month Issues
df2 = pd.DataFrame(Top_df_Comp_Concat)
df1 = df1[['concat_col', 'Issue ID']]
# df2 = df2[['concat_col','Issue ID']]
df2 = df2[['concat_col', 'Issue ID']]
# Check = df2.merge(df1[['concat_col','Issue ID']], on='concat_col', how='left', indicator=True)

print(df1.shape)
print(df2.shape)
df1.to_excel("TOP_df1.xlsx", index=False)
df2.to_excel("TOP_df2.xlsx", index=False)

# Doing Join to identify the column and framing Indicator
Left_Alone = pd.merge(df2, df1, on ='concat_col', how ='left', indicator=True)
print("Prev Month Only:\n\n", Left_Alone)
Right_Alone = pd.merge(df2, df1, on ='concat_col', how ='right', indicator=True)
print("Final Exceptions Only:\n\n", Right_Alone)
Both = pd.merge(df2, df1, on ='concat_col', how ='inner', indicator=True)
print("Both:\n\n", Both)

# Writing to the final dataset the rows from each join based on indicator
Left_Prev_Month_Data = Left_Alone[Left_Alone['_merge']=='left_only']
print("Prev Month Only:\n\n", Left_Prev_Month_Data)
Left_Prev_Month_Data.to_excel("TOP_Left_Prev_Month_Data.xlsx", index=False)
Right_Final_Exceptions = Right_Alone[Right_Alone['_merge']=='right_only']
print("Final Exceptions Only:\n\n", Right_Final_Exceptions)
Right_Final_Exceptions.to_excel("TOP_Right_Final_Exceptions.xlsx", index=False)
Both_Data = Both[Both['_merge']=='both']
print("Both:\n\n", Both_Data)
Both.to_excel("TOP_Both.xlsx", index=False)

print ("Check and add the rows based on Left_Prev_Month_Data,  Right_Final_Exceptions and Both")
print ("Left is previous month, Right is current base data Exceptions.")
print ("df2 previous month, df1 is current base data Exceptions.")
print ("Check mainly 'Left_Alone' dataset as it compares each previous month entry to Raw Exceptions. If everything in 'Left_Alone' is present in both then no pending")


print (""" 
       ### Debug for rows present only in 'Left_Alone' - to ensure they are closed ###
       ### We can debug using this step or the status appears directly in concat_col of 'Left_Prev_Month_Data' - we can directly see just like that ###
       ### Check manually all the rows in TOP_Left_Prev_Month_Data.xlsx with the data in Full dump of Exceptions (or the excel TOP_FULL_Left_Check.xlsx) to update the change ###
       """)

### Debug for rows present only in 'Left_Alone' - to ensure they are closed ###
### We can debug using this step or the status appears directly in concat_col of 'Left_Prev_Month_Data' - we can directly see just like that ###
Exceptions_Full_Data = pd.read_excel('Detailed Issues and Actions Report on 02 Oct 23.xlsx', sheet_name = "Detailed Issues and Actions Rep")
print(Exceptions_Full_Data.shape)
Left_Prev_Month_Data = Left_Alone[Left_Alone['_merge']=='left_only']
print("Prev Month Only:\n\n", Left_Alone)
keys = Left_Prev_Month_Data['concat_col'].to_list()
Left_Only = df2[df2['concat_col'].isin(keys)]
Left_Only_1 = Left_Only[~Left_Only['Issue ID'].isnull()]
Issue_ID = Left_Only_1['Issue ID'].to_list()
# Check these in Exceptions subset only
Excp_Modified_Top_Sig = df1[df1['Issue ID'].isin(Issue_ID)]
Excp_Modified_Top_Sig.to_excel("Excp_Modified_Top_Sig.xlsx", index=False)
# Check the Excp_Modified_Top_Sig against Left_Prev_Month_Data and record changes in Top Sig tab
# If data is not present in Excep then check those ids in fullExcp dump
# Check these in Exceptions full data
Left_Check = Exceptions_Full_Data[Exceptions_Full_Data['Issue ID'].isin(Issue_ID)]
# Now check the status of all these ids
Left_Check['Status'].unique()
Left_Check.to_excel("TOP_FULL_Left_Check.xlsx", index=False)

# Now take all new items from Exceptions and update in Top Significant which are present only in Right - df1 - Exceptions:
Right_Final_Exceptions = Right_Alone[Right_Alone['_merge']=='right_only']
print("Final Exceptions Only:\n\n", Right_Final_Exceptions)
Top_New_keys = Right_Final_Exceptions['concat_col'].to_list()
Top_New_To_Add = Top_Concat_df[Top_Concat_df['concat_col'].isin(Top_New_keys)]
Top_New_To_Add.columns
Top_df_Comp.columns
# Drop concat column
Top_New_To_Add = Top_New_To_Add.drop(['concat_col'], axis=1)
# Top_df_Comp = Top_df_Comp.drop(['GBSMY <Unit> For the month of Apr 2023  '], axis=1)
Top_New_To_Add.insert(0,'Issue Description','')
Top_New_To_Add.insert(1,'Issue Title','')
Top_New_To_Add.insert(17,'Latest status','')

# To add new entries from the raw data
Top_df_Comp.to_excel("Top_df_Comp.xlsx", index=False)
Top_New_To_Add.to_excel("Top_New_To_Add.xlsx", index=False)
Top_Final = Top_df_Comp.append(Top_New_To_Add, ignore_index = True)
Top_Final.to_excel("Top_Final.xlsx", index=False)
print("Append all the new enties from Top_New_To_Add.xlsx to the sheet 'Top Significant Issues' previous month file Ex: GBS MY_NFRC M7 2021 _V2 - FMO Jan'23")
print("Now final updated Top Significant ISsues is obtianed")
print("ENSURE NEW ENTRIES ARE NOT DUPLICATES - so check with previous rows")

########################################################################################################################################
######################################################## Less Significant Issues ########################################################
########################################################################################################################################
    
#Get the Issue ID from column "Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID, where possible do include previous EORP ID for clarity)" in GBS MY_NFRC M7 2021 _V2 - FMO Dec\'22.xlsx and check for those ids in "Exceptions / MY_FMO_Items" file Column B - "Issue ID"
#
#Concept is the details of “GBS MY_NFRC M7 2021 _V2 - FMO Dec'22.xlsx” must be same in the raw file (Final Output) “MS_ISX_Consolidated_Report.csv” (i.e., “Exceptions” tab). We need to verify that.
#We check only for Column H in Exceptions tab and take only – Medium and High.
#
#Compare Column D – (“Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)”) with Column B (“Issue ID”) in Raw File
#We can leave Column B & C – “Issue Description<Describe in more detail on the issue. This field will also be used to document the issue background, the root cause.This can be copied from Issue Details of M7 >” & “Issue Title” in the file “GBS MY_NFRC M7 2021 _V2 - FMO Dec\'22.xlsx” as it is manual input.
#So, Compare from Column D – Column R with Raw file (Final Output) “MS_ISX_Consolidated_Report.csv”.
#Column S is updated by RM so no need to compare.
#Once comparison is completed HIGHLIGHT the row in the “Exceptions” tab for check completion.
#If the Issue ID is not found in “Exceptions” tab then check in the 1st tab “Manual_MS_ISX_Consolidated_Repo” of the file “MS_ISX_Consolidated_Report.csv” -> Check Column C (“Status”), Status might be “Closed”.
#So, for Closed items it must be shown for in the “GBS MY_NFRC M7 2021 _V2 - FMO Dec'22.xlsx” file for the closed month – This is mentioned in “Column E”. Then in comments  (“Column R”) mention that it will be removed for next month. Then in the next month remove the item. (Ex: 'Dec 22: This action has been closed as per status. No further action required.)
#If any other status like “Action Plan Implementation” then update the same for the Issue ID in the file for “Low Significant Issues”.
#If there is any difference between details in “Low Significant” tab and “Exception” tab, then update details from “Exception” tab to “Low Significant” tab for the particular “Issue ID”
#In “Exceptions” tab Column C is Overall status Column O is individual status. So, when updating into “Low Significant” we can remove items that are having Column O as Closed.
#Concept is once all the Issues in Column O is Closed then Column C is update as Closed.
#After completion if there are any new issues in “Exceptions” include that in the “Low Significant” if they are of priority Medium or High
#DO SIMILAR PROCESS FOR “Less Significant Issues” only change is priority needs to be “Low”

print (""" Final check guide -
       ### Check manually all the rows in Low_Left_Prev_Month_Data.xlsx with the data in Full dump of Exceptions (or the excel LOW_FULL_Left_Check.xlsx) to update the changes ###
       """)

# Get the Low issues with High priority from Execptions tab
Low_Sig = ['LOW', 'Low'] 
# selecting rows based on condition 
Low_df = Exceptions.loc[Exceptions['Rating(GRAM)'].isin(Low_Sig)]
print('Low_Issues_Count:', Low_df.shape)

# Concatenate the strings and frame a new column for verifying with the Previous month file:
Low_Concat_df = Low_df[['Issue ID', 'Status', 'Due Date', 'Owner Organization', 'Owner', 'Actual Owner', 'Rating(GRAM)', 'Issue Type', 
                         'Issue Initiator', 'Initiator Organization', 'Created On', 'Action Title', 'Action Status', 
                         'Action Owner', 'Action Due Date']]

# Converting to datetime
# Getting only Date
Low_Concat_df['Due Date'] = Low_Concat_df['Due Date'].dt.date
print(Low_Concat_df['Due Date'])
Low_Concat_df['Created On'] = Low_Concat_df['Created On'].dt.date
print(Low_Concat_df['Created On'])
Low_Concat_df['Action Due Date'] = Low_Concat_df['Action Due Date'].dt.date
print(Low_Concat_df['Action Due Date'])

# Removing Leading and Trailing spaces in each column of dataframe
Low_Concat_df = Low_Concat_df.applymap(lambda x: x.strip() if isinstance(x, str) else x)
# Low_Concat_df['concat_col'] = Low_Concat_df.apply(lambda row: row.dropna().tolist(), axis=1)
Low_Concat_df['concat_col'] = Low_Concat_df[Low_Concat_df.columns[0:]].apply(lambda x: ' '.join(x.dropna().astype(str)),axis=1)

# Concatenate the Low Significant Issues from the file "GBS MY_NFRC M7 2021 _V2 - FMO Dec'22.xlsx"
# GBS_MY_NFRC_M7_2021_V2_FMO
print("3. Check if entire data is read in the Step 11 - for df -> Low_df_Comp")
Low_df_Comp = pd.read_excel('GBS MY_NFRC M7 2021 _V2 - FMO Aug\'23.xlsx', sheet_name = "Less Significant Issues")
# Reading from the 30th row
Low_df_Comp = Low_df_Comp.iloc[30:]
print(Low_df_Comp)
print(Low_df_Comp.columns)

# Renaming column names
dict = {'Unnamed: 0': 'S No',
# 'Unnamed: 1': 'Issue Description <Describe in more detail on the issue. This field will also be used to document the issue background, the root cause.This can be copied from Issue Details of M7 >',
'Unnamed: 1': 'Issue Title',
'Current': 'Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)',
'Operational Risk Sub-Types': 'Status',
'Unnamed: 4': 'Due Date',
'Unnamed: 5': 'Owner Organization',
'Unnamed: 6': 'Owner',
'Unnamed: 7': 'Actual Owner',
'Unnamed: 8': 'Rating(GRAM)',
'Unnamed: 9': 'Issue Type',
'Unnamed: 10': 'Issue Initiator',
'Unnamed: 11': 'Initiator Organization',
'Unnamed: 12': 'Created On',
'Unnamed: 13': 'Action Title (where an action exists)',
'Unnamed: 14': 'Action Status (where an action exists)',
'Unnamed: 15': 'Action Owner (where an action exists)',
'Unnamed: 16': 'Action Due Date(where an action exists)',
'Unnamed: 17': 'Latest status on Action (Month; Updates) For completed actions, this is not required as Action Status will be "Closed".'
}
# call rename () method
Low_df_Comp.rename(columns=dict, inplace=True)

# Converting to datetime
Low_df_Comp['Due Date'] =  pd.to_datetime(Low_df_Comp['Due Date'], format='%d%b%Y:%H:%M:%S.%f')
# Getting only Date
Low_df_Comp['Due Date'] = Low_df_Comp['Due Date'].dt.date
print(Low_df_Comp['Due Date'])
# Converting to datetime
Low_df_Comp['Created On'] =  pd.to_datetime(Low_df_Comp['Created On'], format='%d%b%Y:%H:%M:%S.%f')
# Getting only Date
Low_df_Comp['Created On'] = Low_df_Comp['Created On'].dt.date
print(Low_df_Comp['Created On'])
# Converting to datetime
Low_df_Comp['Action Due Date(where an action exists)'] =  pd.to_datetime(Low_df_Comp['Action Due Date(where an action exists)'], format='%d%b%Y:%H:%M:%S.%f')
# Getting only Date
Low_df_Comp['Action Due Date(where an action exists)'] = Low_df_Comp['Action Due Date(where an action exists)'].dt.date
print(Low_df_Comp['Action Due Date(where an action exists)'])


# print Data frame after rename columns
Low_df_Comp

# Concatenate the strings and frame a new column for verifying with the Low_Concat_df['concat_col']:
print('Ensure to fill up the rows E-M in the previous month file for each Issue ID so concatention results are correct. This is to be done in "Low Significant Issues"')
Low_df_Comp_Concat = Low_df_Comp[[ 'Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)',
       'Status', 'Due Date', 'Owner Organization', 'Owner', 'Actual Owner',
       'Rating(GRAM)', 'Issue Type', 'Issue Initiator',
       'Initiator Organization', 'Created On',
       'Action Title (where an action exists)',
       'Action Status (where an action exists)',
       'Action Owner (where an action exists)',
       'Action Due Date(where an action exists)']]

# Renaming for concatenation check below
Low_df_Comp_Concat.rename(columns = {'Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)':'Issue ID'}, inplace = True)
# Low_df_Comp_Concat['concat_col'] = Low_df_Comp_Concat.apply(lambda row: row.dropna().tolist(), axis=1)
# Removing Leading and Trailing spaces in each column of dataframe
Low_df_Comp_Concat = Low_df_Comp_Concat.applymap(lambda x: x.strip() if isinstance(x, str) else x)
# Concatenating Columns
Low_df_Comp_Concat['concat_col'] = Low_df_Comp_Concat[Low_df_Comp_Concat.columns[0:]].apply(lambda x: ' '.join(x.dropna().astype(str)),axis=1)

# Checking if row in PRevious month is present in Final Exceptions
# DF1 is Final Exceptions
df1 = pd.DataFrame(Low_Concat_df)
# DF2 is Previous Month Issues
df2 = pd.DataFrame(Low_df_Comp_Concat)
df1 = df1[['concat_col', 'Issue ID']]
# df2 = df2[['concat_col','Issue ID']]
df2 = df2[['concat_col', 'Issue ID']]
# Check = df2.merge(df1[['concat_col','Issue ID']], on='concat_col', how='left', indicator=True)

print(df1.shape)
print(df2.shape)
df1.to_excel("LOW_df1.xlsx", index=False)
df2.to_excel("LOW_df2.xlsx", index=False)

# Doing Join to identify the column and framing Indicator
Left_Alone = pd.merge(df2, df1, on ='concat_col', how ='left', indicator=True)
print("Prev Month Only:\n\n", Left_Alone)
Right_Alone = pd.merge(df2, df1, on ='concat_col', how ='right', indicator=True)
print("Final Exceptions Only:\n\n", Right_Alone)
Both = pd.merge(df2, df1, on ='concat_col', how ='inner', indicator=True)
print("Both:\n\n", Both)

# Writing to the final dtaset the rows from each join based on indicator
Left_Prev_Month_Data = Left_Alone[Left_Alone['_merge']=='left_only']
print("Prev Month Only:\n\n", Left_Alone)
Left_Prev_Month_Data.to_excel("Low_Left_Prev_Month_Data.xlsx", index=False)
Right_Final_Exceptions = Right_Alone[Right_Alone['_merge']=='right_only']
print("Final Exceptions Only:\n\n", Right_Alone)
Right_Final_Exceptions.to_excel("Low_Right_Final_Exceptions.xlsx", index=False)
Both_Data = Both[Both['_merge']=='both']
print("Both:\n\n", Both)
Both.to_excel("Low_Both.xlsx", index=False)

print ("Check and add the rows based on Left_Prev_Month_Data,  Right_Final_Exceptions and Both")
print ("Left is previous month, Right is current base data Exceptions.")
print ("df2 previous month, df1 is current base data Exceptions.")
print ("Check mainly 'Left_Alone' dataset as it compares each previous month entry to Raw Exceptions. If everything in 'Left_Alone' is present in both then no pending")
print("For rows in 'Left_Alone' check if it is closed in the Exceptions")

print (""" 
       ### Debug for rows present only in 'Left_Alone' - to ensure they are closed ###
       ### We can debug using this step or the status appears directly in concat_col of 'Left_Prev_Month_Data' - we can directly see just like that ###
       ### Check manually all the rows in Low_Left_Prev_Month_Data.xlsx with the data in Full dump of Exceptions (or the excel LOW_FULL_Left_Check.xlsx) to update the change ###
       """)

### Debug for rows present only in 'Left_Alone' - to ensure they are closed ###
### We can debug using this step or the status appears directly in concat_col of 'Left_Prev_Month_Data' - we can directly see just like that ###
Exceptions_Full_Data = pd.read_excel('Detailed Issues and Actions Report on 02 Oct 23.xlsx', sheet_name = "Detailed Issues and Actions Rep")
print(Exceptions_Full_Data.shape)
Left_Prev_Month_Data = Left_Alone[Left_Alone['_merge']=='left_only']
print("Prev Month Only:\n\n", Left_Alone)
keys = Left_Prev_Month_Data['concat_col'].to_list()
Left_Only = df2[df2['concat_col'].isin(keys)]
Left_Only_1 = Left_Only[~Left_Only['Issue ID'].isnull()]
Issue_ID = Left_Only_1['Issue ID'].to_list()
# Check these in Exceptions subset only
Excp_Modified_Less_Sig = df1[df1['Issue ID'].isin(Issue_ID)]
Excp_Modified_Less_Sig.to_excel("Excp_Modified_Less_Sig.xlsx", index=False)
# Check the Excp_Modified_Less_Sig against Left_Prev_Month_Data and record changes in LEss Sig tab
# If data is not present in Excep then check those ids in fullExcp dump
# Check these in Exceptions full data
Left_Check = Exceptions_Full_Data[Exceptions_Full_Data['Issue ID'].isin(Issue_ID)]
# Now check the status of all these ids
Left_Check['Status'].unique()
Left_Check.to_excel("LOW_FULL_Left_Check.xlsx", index=False)

# Now take all new items from Exceptions and update in Less Significant which are present only in Right - df1 - Exceptions:
Right_Final_Exceptions = Right_Alone[Right_Alone['_merge']=='right_only']
print("Final Exceptions Only:\n\n", Right_Final_Exceptions)
Low_New_keys = Right_Final_Exceptions['concat_col'].to_list()
Low_New_To_Add = Low_Concat_df[Low_Concat_df['concat_col'].isin(Low_New_keys)]
Low_New_To_Add.columns
Low_df_Comp.columns
# Drop concat column
Low_New_To_Add = Low_New_To_Add.drop(['concat_col'], axis=1)
# Low_df_Comp = Low_df_Comp.drop(['GBSMY <Unit> for the month ending Mar 2023'], axis=1)
Low_New_To_Add.insert(0,'S No','')
Low_New_To_Add.insert(1,'Issue Title','')
Low_New_To_Add.insert(17,'Latest status','')

# To add new entries from the raw data
Low_df_Comp.to_excel("Low_df_Comp.xlsx", index=False)
Low_New_To_Add.to_excel("Low_New_To_Add.xlsx", index=False)
Low_Final = Low_df_Comp.append(Top_New_To_Add, ignore_index = True)
Low_Final.to_excel("Low_Final.xlsx", index=False)
print("Append all the new enties from Low_New_To_Add.xlsx to the sheet 'Less Significant Issues' previous month file Ex: GBS MY_NFRC M7 2021 _V2 - FMO Jan'23")
print("Now final updated Less Significant Issues is obtained")
print("ENSURE NEW ENTRIES ARE NOT DUPLICATES - so check with previous rows")

################ Closed Items ##################

print ("For Closed items mention that it will be closed next month and mark it as GREY, then for current month remove those items which were closed previously.")

################ Finding New Items for both Top and Less Significant ##################

# Get the Top issues with High priority from Execptions tab
Top_Sig = ['HIGH', 'High', 'MEDIUM', 'Medium'] 
# selecting rows based on condition 
Top_df = Exceptions.loc[Exceptions['Rating(GRAM)'].isin(Top_Sig)]
# High Sig unique Exceptions
High_Issue_ID = Top_df['Issue ID']
High_Excp_ID = pd.DataFrame(High_Issue_ID)

# Top Sig Issues in tracker
Top_Id = Top_df_Comp['Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)'].to_list()
Top_GBS_Id = list(set(Top_Id))

# New Top Issues
Top_New_df = High_Excp_ID.loc[~High_Excp_ID['Issue ID'].isin(Top_GBS_Id)]
Top_New_df = Top_New_df['Issue ID'].unique()
Top_New_df

# Get the Low issues with High priority from Execptions tab
Low_Sig = ['LOW', 'Low'] 
# selecting rows based on condition 
Low_df = Exceptions.loc[Exceptions['Rating(GRAM)'].isin(Low_Sig)]
# Low Sig unique Exceptions
Low_Issue_ID = Low_df['Issue ID']
Low_Excp_ID = pd.DataFrame(Low_Issue_ID)

# Low Sig Issues in tracker
Low_Id = Low_df_Comp['Issue ID (Take note that M7 Issue ID differs from previous EORP Issue ID; where possible do include previous EORP ID for clarity)'].to_list()
Low_GBS_Id = list(set(Low_Id))

# New Top Issues
Low_New_df = Low_Excp_ID.loc[~Low_Excp_ID['Issue ID'].isin(Low_GBS_Id)]
Low_New_df = Low_New_df['Issue ID'].unique()


# Writing to Excel
Top_New_df = pd.DataFrame(Top_New_df)
Low_New_df = pd.DataFrame(Low_New_df)
Top_New_df.to_excel("Top_New_df_TO_INCLUDE.xlsx", index=False)
Low_New_df.to_excel("Low_New_df_TO_INCLUDE.xlsx", index=False)

print ("Include the new ids into the final GBS file based in the priority Rating")


################ WRITE TO EXCEL ##################
# Write each dataframe to a different worksheet.
# Create a Pandas Excel writer using XlsxWriter as the engine.
# writer = pd.ExcelWriter('Detailed Issues and Actions Report NEW.xlsx', engine='xlsxwriter')
# To output final Raw data with VLOOKUP
GBS_Gov_Raw_Data.to_excel("Detailed Issues and Actions Report NEW.xlsx", index=False)
# GBS_Gov_Raw_Data.to_excel(writer, sheet_name='MS_ISX_Consolidated_Report', index=False)
# To output final data data
Previous_month_file_FMO_Name.to_excel("FMO Name.xlsx", index=False)
# Previous_month_file_FMO_Name.to_excel(writer, sheet_name='FMO Name', index=False)
# To output final Exceptions data
MY_FMO_Items.to_excel("Exceptions.xlsx", index=False)
# MY_FMO_Items.to_excel(writer, sheet_name='Exceptions', index=False)
# Close the Pandas Excel writer and output the Excel file.
# writer.save()
# Create a Pandas Excel writer using XlsxWriter as the engine.
# writer = pd.ExcelWriter('Detailed Issues and Actions Report NEW.xlsx', engine='xlsxwriter')


print ("""
       Manual steps final check - \n 1. Step 8 - To check CC_miss dataset \n 2. Step 11 - To change the month manually in file
       \n 3. Check if entire data is read in the Step 11 - for df -> Top_df_Comp \n 4. Step 11 - To check 'Check' dataset \n
       5. Fill Columns "Issue ID  - Issue Initiator" in base file for Top & Low significant issues so that the join results are correct - GBS MY_NFRC M7 2021 _V2 - FMO Dec\'22.xlsx
       \n 
       """)
print("Update local GBS_Checklit_Tracker")
