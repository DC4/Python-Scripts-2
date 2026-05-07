# -*- coding: utf-8 -*-
"""
Created on Sun Apr  7 12:07:04 2024

@author: 1510806
"""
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

#########################################################################################################################
######################################################## NFRC MY ########################################################
#########################################################################################################################


#########################################################################################################################
######################################################## CST PREP #######################################################
#########################################################################################################################


# cwd = os.getcwd()
# cwd

print("\n -Change the directory to indicate the Raw data for the current month")
print("\n -Convert all .csv to .xlsx for data analysis")
print("\n Delete the Top few rows in each base data and start with headers with only Column names")
os.chdir('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//NFRC_Py//Raw Data Nov 2024')
print("\n -Convert the base data Control Sample Test Report .csv to excel - Remove the Top few rows that are not needed")
print("\n -Provide the Start date and End data to filter the Due date")
print("\n Change the month in Line 117 & 347 - FMO_Non_Hubbed_Data = pd.read_excel(FMO_Non_Hubbed_Data, 'Mar 2024')")
print("\n Change the date to consider 2 months for Line 252 - Start_Date_Overdue & End_Date_Overdue - if doing for Mar set date as Jan 1 - Feb 29")
print("\n - From Line no. 204 check and send the mail for Overdues and also add the Overdues in the excel - Status update - Overdue KCI October Nov 23.xlsx")
print("\n Can run directly till line 190 - upto 'KCI PREP'")
print("\n Can run directly from line 190 - 237 upto 'KCI OVERDUE'")

Start_Date = pd.to_datetime('2024-11-30', format='%Y-%m-%d')
print("Start_Date: ",Start_Date)
End_Date = pd.to_datetime('2024-12-31', format='%Y-%m-%d')
print("End_Date: ",End_Date)
Start_Date_Overdue = pd.to_datetime('2024-10-1', format='%Y-%m-%d')
print("Start_Date_Overdue: ",Start_Date_Overdue)
End_Date_Overdue = pd.to_datetime('2024-11-30', format='%Y-%m-%d')
print("End_Date_Overdue: ",End_Date_Overdue)


print("\n - Control Sample Test Report .csv:")

# CST
print("""\n
      2.	Open excel - 9 - Oct monthly_cst_report.xlsx – Rename to next month.
      3.	Open and Refer - Control Sample Test Report .csv
      """)
CST = pd.ExcelFile('Control Sample Test Report .xlsx')
CST_Raw = pd.read_excel(CST, 'Control Sample Test Report ')
print("\n Shape of whole CST_Raw:", CST_Raw.shape)

print(""""\n -Filter for “Check for GBS Malaysia search and choose “L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia” & 
      “L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia” in Column L (“Tester Organization”).""")
cst_search = ['L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia', 'L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia']
CST_Raw = CST_Raw[CST_Raw['Tester Organization'].str.contains('|'.join(cst_search), na=False, case=False)]
print("\n Shape of CST_Raw after filtering on Tester Organization :", CST_Raw.shape)

print("""Filter for Column J (“Due Date”) – If doing in Nov then Filter for Oct 29 – 31 (last few days and 
      full data of Nov 1-31)""")
# Filtering based on Due Date
CST_Raw['Due Date'] = pd.to_datetime(CST_Raw['Due Date'])
CST_Raw = CST_Raw[(CST_Raw['Due Date'].ge(Start_Date)) & (CST_Raw['Due Date'].le(End_Date))]
print("\n Shape of CST_Raw after filtering on Due Date: ", CST_Raw.shape)
CST_Raw.to_excel("Output - 9 - Oct monthly_cst_report - CST Oct.xlsx")

print("""\n - Copy the filtered data to the Excel – “9 - Oct monthly_cst_report.xlsx” and name
      it as “CST Oct” (same month as the excel)""")

print("\n - 9 - Oct monthly_cst_report.xlsx:")

print("""\n -	Now in the sheet “CST Oct” search for the Column V (“Exception”) – if 0 then no exception.""")
CST_Exceptions = CST_Raw[CST_Raw['Exceptions'] > 0]
# CST_Raw['Exceptions'] = CST_Raw['Exceptions'].astype("Int64")
print("\n Shape of CST_Exceptions: ", CST_Exceptions.shape)
CST_Exceptions.to_excel("Output - 9 - Oct monthly_cst_report - Exceptions.xlsx")

print(""" \n - In sheet “Population” change all the numbers to colour “Red”""")

print("\n - Hub:  ")

print("\n -	In B2 (Hub * check) -> Enter the total Count from “CST Oct” – Change colour as “Green”: ", CST_Raw.shape)
print("\n -	In C2 (Hub * check with exception) -> Enter total Exceptions – Change colour as “Green”: ", CST_Exceptions['Exceptions'].sum())
print("\n -	In B8 (Hub * Sample Size) -> In “CST Oct” – Column W – “Sample Size” – Remove “Blanks” and get the “Total Count” – Change colour as “Green”: ", CST_Raw['Sample Size'].sum())
print("""\n -	In C8 (Hub * sample with exception) -> Enter total Exceptions (while checking the Sample size) – Change colour as “Green":""", CST_Raw[CST_Raw['Sample Size'] > 0]['Exceptions'].sum())
print("\n -	ENTER ALL VALUES in the - Popoulation tab")

print("\n - Non-Hub:  ")

print("\n -	Open Non-hub excel -> “CCG Control Monitoring BAU Tracker FMO Non-Hubbed_2024.xlsx”")
print("\n -	Get from Izni / Zaid or check in the path - Central-Control-Group-CCG - 2024 - AllItems (sharepoint.com)")
print("\n -	Go to “Oct 2023” sheet as per the month")
FMO_Non_Hubbed_Data = pd.ExcelFile('CCG Control Monitoring BAU Tracker FMO Non-Hubbed_2024.xlsx')

print("\n change the month here to fetch the correct month")
print("\n MODIFY THE MONTH HERE TO LATEST MONTH & CHECK IF DATA IS FETCHED IN MERGE")
FMO_Non_Hubbed_Data = pd.read_excel(FMO_Non_Hubbed_Data, 'Nov24')
print("\n Shape of whole FMO_Non_Hubbed_Data:", FMO_Non_Hubbed_Data.shape)

print("\n -	Filter for “CST” in Column E (“Indicator Type”)")
FMO_Non_Hubbed_Data = FMO_Non_Hubbed_Data[FMO_Non_Hubbed_Data['Indicator Type'].str.contains("CST", na=False, case=False)]
# FMO_Non_Hubbed_Data = FMO_Non_Hubbed_Data[FMO_Non_Hubbed_Data['Indicator Type'] == 'CST']
print("\n Shape of whole FMO_Non_Hubbed_Data after 'CST' Filter:", FMO_Non_Hubbed_Data.shape)

print("\n-	Filter Column K (“RP (Maker)”) – for MY team alone – Exclude Shweta, Harini and Dixita alone and others who are not rom MY)")
name_Search = ['Shweta', 'Dixita', 'Harini']
FMO_Non_Hubbed_Data = FMO_Non_Hubbed_Data[~FMO_Non_Hubbed_Data['RP\n(Maker)'].str.contains('|'.join(name_Search), na=False, case=False)]
print("\n Shape of whole FMO_Non_Hubbed_Data after all filtering:", FMO_Non_Hubbed_Data.shape)

print("\n-	-	Get all the - Test ID from Column O (“Test ID”) – paste in a new sheet in the excel - Control Sample Test Report .csv")
CST_Test_Id = FMO_Non_Hubbed_Data['Test ID']
print("\n Shape of CST_Test_Id:", CST_Test_Id.shape)
CST_Test_Id.to_excel("Output - CST_Non_Hub_Test_Ids.xlsx")

print("\n-	-	Build the Column “CCG” in sheet “Control Sample Test Report” with the VLOOKUP formula - =VLOOKUP(A7,Sheet1!A:A,1,0)")
CST = pd.ExcelFile('Control Sample Test Report .xlsx')
CST_Raw = pd.read_excel(CST, 'Control Sample Test Report ')
print("\n Shape of whole CST_Raw:", CST_Raw.shape)
CST_Non_Hub_Completed_Vlookup = pd.merge(CST_Raw,  
                      CST_Test_Id,  
                      left_on ='Execution ID',
                      right_on ='Test ID',
                      how ='inner')

print("CHECK that after lookup Data is there - if month needs to be changed check - If NO MATCH GET DATA FROM NICOLE for FMO & ZAID for SSO")
print("\n Shape of CST_Non_Hub_Completed_Vlookup:", CST_Non_Hub_Completed_Vlookup.shape)
print("\n-	-	Remove the #NAs in the newly built “CCG column”")
print("CCG Column logic is applied during inner join & #NAs are also removed by default")
CST_Non_Hub_Completed_Vlookup.to_excel("Output - 9 - Oct monthly_cst_report.xlsx  - Non hubbed CST October.xlsx")

print("\n -	Copy this data to the excel – “9 - Oct monthly_cst_report.xlsx “ and name the sheet as “Non hubbed CST October")

print("""\n 
      -	Compare the total count between the data in sheet “Non hubbed CST October” and the excel “CCG Control Monitoring BAU Tracker FMO Non-Hubbed_2024.xlsx” sheet “Oct 2023”
      -	Find the ids which are not matching – this is done in “Sheet 3” in the excel – “9 - Oct monthly_cst_report.xlsx “
(Select all the rows and use Home -> Conditional Formatting -> Highlight Cell Rules -> Duplicate Values. Sort “Test Id” by “No Fill”
-	CHECK and retain only the Test IDs present as per the excel - “CCG Control Monitoring BAU Tracker FMO Non-Hubbed_2024.xlsx” sheet “Oct 2023” – This is the base excel so only the Test IDs in this must be retained in the Working file. Delete the remaining ones not in this base excel and which are present only in the working file.
    -	Check for the missing record in “CCG Control Monitoring BAU Tracker FMO Non-Hubbed_2024.xlsx” sheet “Oct 2023” – and check with the Approver (Checker). Ask checker like that this is not in M7 but you have submitted.
    """)

print(""" \n -	Now in Excel - “9 - Oct monthly_cst_report.xlsx “ – sheet “Non hubbed CST October” – 
      Filter for Column W (“Exceptions”) – get value as 1: 
      """, len(CST_Non_Hub_Completed_Vlookup[CST_Non_Hub_Completed_Vlookup['Exceptions'] > 0]['Exceptions']))

print("""\n
      -	Update the total population of sheet “Non hubbed CST October” – in B3 of “Population” sheet. 
      Total Exceptions in “9 - Oct monthly_cst_report.xlsx “is updated in C3 of “Population” sheet: 
      """, "\n", len(CST_Non_Hub_Completed_Vlookup), "\n", CST_Non_Hub_Completed_Vlookup[CST_Non_Hub_Completed_Vlookup['Exceptions'] > 0]['Exceptions'].sum())

print("""\n
      -	Similarly, in “Non hubbed CST October” – remove Blanks in Column X (“Sample Size”) – and 
      get the “Sample Size”. Update in B9 of “Population” Tab. The C9 will be same as previous step: 
      """, "\n", CST_Non_Hub_Completed_Vlookup['Sample Size'].sum(), "\n", CST_Non_Hub_Completed_Vlookup[CST_Non_Hub_Completed_Vlookup['Sample Size'] > 0]['Exceptions'].sum())      
      
print("\n -	Population sheet -> Calculate the Total and change all as colour Green")

print("""\n
      -	In Excel - “9 - Oct monthly_cst_report.xlsx” in Sheet 1 – Copy “Plan Name” and “Test Result”
      of the “Exceptions” alone from “Non hubbed CST October”. The “Tester Organization” will be 
      based on Column J (“Tested Organization”)
      """)

CST_Non_Hub_Completed_Vlookup = CST_Non_Hub_Completed_Vlookup[CST_Non_Hub_Completed_Vlookup['Exceptions'] > 0]
CST_Non_Hub_Completed_Vlookup[['Tested Organization', 'Plan Name', 'Test Result']]
CST_Non_Hub_Completed_Vlookup['Concat'] = CST_Non_Hub_Completed_Vlookup['Plan Name'] + ': ' + CST_Non_Hub_Completed_Vlookup['Test Result']
sheet1_CST_Non_Hub = pd.DataFrame(CST_Non_Hub_Completed_Vlookup[['Tested Organization', 'Plan Name', 'Test Result', 'Concat']])
sheet1_CST_Non_Hub.to_excel("Output - 9 - Oct monthly_cst_report - Sheet1.xlsx")

print("""\n
      -	Rename the file “9 - Oct monthly_cst_report.xlsx” as “10 - Oct monthly_cst_report.xlsx” as it is for October
-	Also check if there is any OVERDUE in CST. This step follows like the KCI one.
      """)

#########################################################################################################################
######################################################## KCI PREP #######################################################
#########################################################################################################################


#########################################################################################################################
###################################################### KCI COMPLETED ####################################################
#########################################################################################################################

print("\n KCI PREP:")

print("""      \n
-	If KCI data is given by Riz rename it as Metric accordingly as per completed, Pending & Overdue
-	Open excel – “Metric Responses (Completed).csv”      """)

KCI_Completed = pd.ExcelFile('Metric Responses KCI -Completed.xlsx')
KCI_Completed = pd.read_excel(KCI_Completed, 'Metric Responses KCI Completed')
print("\n Shape of whole KCI_Completed:", KCI_Completed.shape)

print("""\n -	Filter in - “Metric Responses (Completed).csv” - Column O (“Data Owner Organization “) for the Org Node – “Check for GBS Malaysia search and choose "L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia" & "L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia”""")
kci_search = ['L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia', 'L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia']
KCI_Completed = KCI_Completed[KCI_Completed['Data Owner Organization'].str.contains('|'.join(kci_search), na=False, case=False)]
print("\n Shape of KCI_Completed after Data Owner Organization filter :", KCI_Completed.shape)

print("""-	Filter Column C (“Due Date”) for Oct 14 – 31 and Nov 1-2""")
# Filtering based on Due Date
KCI_Completed['Due Date'] = pd.to_datetime(KCI_Completed['Due Date'])
KCI_Completed = KCI_Completed[(KCI_Completed['Due Date'].ge(Start_Date)) & (KCI_Completed['Due Date'].le(End_Date))]
print("\n Shape of KCI_Completed after filtering on Due Date: ", KCI_Completed.shape)

print("\n -	Exclude KRI from reporting. -> So, search & filter in “Completed Oct” for the “kri” in Column A (“Metric”) – Delete these entries")
KCI_Completed = KCI_Completed[~KCI_Completed['Metric'].str.contains("kri", na=False, case=False)]
print("\n Shape of KCI_Completed after excluding kri: ", KCI_Completed.shape)

print("\n -	Also, to go to Column X (“Tracked Item Type”) column and remove the metrices tagged under Risk -> Column X (“Tracked Item Type”) – Filter for “Risks” and remove those.")
KCI_Completed = KCI_Completed[~KCI_Completed['Tracked Item Type'].str.contains("Risks", na=False, case=False)]
print("\n Shape of KCI_Completed after excluding 'Risks' under “Tracked Item Type", KCI_Completed.shape)

KCI_Completed.to_excel("Output - 9 - Sept monthly_kci_report - Completed Oct.xlsx")
print("""\n - Open the Excel – “9 - Sept monthly_kci_report.xlsx” and paste the filtered data - 'KCI_Completed' - in this excel – Rename sheet to “Completed Oct”""")

print("\n -	Note down the total rows in “Completed Oct” under the “Population” tab – “Total KCI check population” – (C2) – change to Green: ", KCI_Completed.shape)
# print("\n -	Column F (“Response Value”) – in “Completed Oct” – Remove “0” – calculate the total Put the value in “Population” F2 – change to Green: ", KCI_Completed[KCI_Completed['Response Value'] > 0]['Response Value'].sum())
print("\n -	Column F (“Response Value”) – in “Completed Oct” – Remove “0” – calculate the total Put the value in “Population” F2 – change to Green: ", KCI_Completed['Response Value'].sum())
print("\n -	In “Completed Oct” – Column F (“Response Value”) - Remove “0” – then calculate the total number of rows and enter the value in “Population” C9. This is the Exceptions count. Highlight the Exception rows in “Yellow”: ", len(KCI_Completed[KCI_Completed['Response Value'] > 0]['Response Value']))

#########################################################################################################################
######################################################## KCI OVERDUE ####################################################
#########################################################################################################################

KCI_Overdue = pd.ExcelFile('Metric Responses KCI- overdue.xlsx')
print("Change sensitivity to Internal if needed")
KCI_Overdue = pd.read_excel(KCI_Overdue, 'Metric Responses KCI Overdue')
print("\n Shape of whole KCI_Overdue:", KCI_Overdue.shape)

print ("""\n -	“Metric Responses (Overdue).csv” – Filter for “Check for GBS Malaysia search and choose "L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia" & "L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia” in Column O (“Data Owner Organization”) – Check the number of overdue as in the total number of overdue""")
kci_overdue_search = ['L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia', 'L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia']
KCI_Overdue = KCI_Overdue[KCI_Overdue['Data Owner Organization'].str.contains('|'.join(kci_overdue_search), na=False, case=False)]
print("\n Shape of KCI_Overdue after Data Owner Organization filter :", KCI_Overdue.shape)

print ("\n -	Open the excel – “Status update- Overdue KCI August  Sept 23.xlsx” – check the tab “Overdue August & Sept” – we need to build this newly based on the month")
kci_overdue_search = ['L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia', 'L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia']
KCI_Overdue = KCI_Overdue[KCI_Overdue['Data Owner Organization'].str.contains('|'.join(kci_overdue_search), na=False, case=False)]
print("\n Shape of KCI_Overdue after Data Owner Organization filter :", KCI_Overdue.shape)

# Filtering based on Due Date
print("\n Overdue date is different to be initialized for previous 2 months")
print("""\n -	Metric Responses (Overdue) -> This gives the overdue in Sep & Oct -> In this excel filter for Column O – “Data Owner Organization” - 
      (“Check for GBS Malaysia search and choose "L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia" & "L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia”) 
       and Column C (“Due Date”) – Filter for Aug & Sep if doing for October month. Now, paste this filtered Overdue 
       data in the excel “9 - Oct monthly_kci_report.xlsx” – in sheet “Overdue October”. Put the total number of rows in “Overdue October” in 
       the “Population tab” – C3 – under “Overdue”""")
KCI_Overdue['Due Date'] = pd.to_datetime(KCI_Overdue['Due Date'])
KCI_Overdue = KCI_Overdue[(KCI_Overdue['Due Date'].ge(Start_Date_Overdue)) & (KCI_Overdue['Due Date'].le(End_Date_Overdue))]
print("\n Shape of KCI_Overdue after filtering on Due Date: ", KCI_Overdue.shape)
KCI_Overdue.to_excel("Output - 9 - Sept monthly_kci_report - Overdue October.xlsx")
print(""" \n      Put the total number of rows in “Overdue October” in the “Population tab” – C3 – under “Overdue”: 
      """, len(KCI_Overdue))
print("\n CHECK DOI for sending - OVERDUE MAILS - for the below steps")
print("\n -	Now we need to send an email for the Overdue items - So copy the “Overdue October” tab data and make a separate file – “Overdue August & Sept.xlsx” – send mail as below:")
print("\n -	Check with the previous month file like - Overdue KCI October & Nov 23. Then check the repeating ones and send it to the SPOC. For the remaining ones we can check with Subramanian, Saravanan & Jude – like below mails")
print("\n -	Update the file “Status update - Overdue KCI October Nov 23.xlsx” if there are any new inputs based on the responses received in the before steps")
print("\n -	Open Excel – “Owner of GBS ops and Overdue KCI August  Sept 23.xlsx”")
print("\n -	Copy sheet “Overdue August & Sept” into the excel – “Owner of GBS ops and Overdue KCI August  Sept 23.xlsx”")
print("\n -	Create a copy of the excel – “Overdue KCI August & Sept 23.xlsx” and rename it as “Overdue KCI September & October 23.xlsx” – this for template to generate data for current month")
print("\n -	Copy the data from sheet “Metric Responses (Overdue)” to the “Overdue KCI September & October 23.xlsx” – Delete rows in the top which are extra")
print("""\n -	For the final OVERDUE – Filter for – “Check for GBS Malaysia search and choose "L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia" & "L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia” in “Metric Responses (Overdue)” and retain data for ALL MONTHS.""")
print("""\n
      -	Delete the previous month sheet (ex: “Overdue August & Sept”) in “Overdue KCI September & October 23.xlsx”
-	Delete the other Org node data in the sheet “Overdue Sept & Oct” and retain only the data for the needed org node (i.e., Malaysia)
-	Ensure the final data in “Overdue Sept & Oct” does not belong to Jude’s team. Can send the data to Jude or check based on the names
-	Check the names based on the excel “Status update- Overdue KCI August  Sept 23.xlsx” (previous month)
-	Copy the first 4 Columns from “Status update- Overdue KCI August  Sept 23.xlsx” and insert it in front of the “Overdue Sept & Oct”. Don’t insert the data only copy the column names.
""")
print("""\n
      -	We can update the “Population” tab (C3) in the excel “9 - Sept monthly_kci_report.xlsx” – with the numbers of Overdue - “Overdue Sept & Oct”: 
""", len(KCI_Overdue))
print("""\n
 -	In “Overdue KCI September & October 23.xlsx” - Update the Columns “Owner” and “PIC” in the tab “Overdue Sept & Oct” with the data from the tab “Overdue August & Sept” in “Owner of GBS ops and Overdue KCI August  Sept 23.xlsx”. Do comparison based on the column “Metric”
-	Leave the columns C & D (Current Status & Root cause of Overdue) blank
-	Send mail to the audience as below sent by Riz
""")
print("""\n
      -	Items not mapped in the previous step we need to send to the various stakeholders for mapping
-	Rename the file “9 - Sept monthly_kci_report “ to “10 - Oct monthly_kci_report”
""")

#########################################################################################################################
##########################################   Metric Responses (Pending Response)   ######################################
#########################################################################################################################

print("\n Metric Responses (Pending Response).csv:")

print("\n -	Open excel “Metric Responses (Pending Response).csv”")
KCI_Pending = pd.ExcelFile('Metric Responses KCI -Pending Response.xlsx')
KCI_Pending = pd.read_excel(KCI_Pending, 'Metric Responses KCI Pending Re')
print("\n Shape of whole KCI_Pending:", KCI_Pending.shape)

print("\n -	Usually for MY Non-hub there is no overdue")

print("""\n -	In the csv – “Metric Responses (Pending Response).csv “ - Filter for “Check for GBS Malaysia search and choose "L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia" & "L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia” in Column O (“Data Owner Organization”)  - Filter in Column C (“Due Date”) – check if there are any records. If so, check once with Riz.""")
KCI_pending_search = ['L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia', 'L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia']
KCI_Pending = KCI_Pending[KCI_Pending['Data Owner Organization'].str.contains('|'.join(KCI_pending_search), na=False, case=False)]
print("\n Shape of KCI_Pending after Data Owner Organization filter :", KCI_Pending.shape)

# Filtering based on Due Date
KCI_Pending['Due Date'] = pd.to_datetime(KCI_Pending['Due Date'])
KCI_Pending = KCI_Pending[(KCI_Pending['Due Date'].ge(Start_Date)) & (KCI_Pending['Due Date'].le(End_Date))]
print("\n Shape of KCI_Pending after filtering on Due Date: ", KCI_Pending.shape)

KCI_Pending.to_excel("Output - 9 - Sept monthly_kci_report - Pending Response.xlsx")

print("\n -	Here we find records more than Nov 14 so we consider no valid Pending Response records. If Due date of the records are more than 14th then ignore.")

print("\n-	Create a new tab in “10 - Oct monthly_kci_report” and name it as “KCI Non Hub Oct”")

#########################################################################################################################
##############################################   Metric Responses (Completed)  ##########################################
#########################################################################################################################

print("\n Metric Responses (Completed).csv:")

print("\n -	Open “Metric Responses (Completed).csv”")
KCI__Metric_Completed = pd.ExcelFile('Metric Responses KCI -Completed.xlsx')
KCI__Metric_Completed = pd.read_excel(KCI__Metric_Completed, 'Metric Responses KCI Completed')
print("\n Shape of whole KCI__Metric_Completed:", KCI__Metric_Completed.shape)
print(""""\n 
      -	Open “CCG Control Monitoring BAU Tracker FMO Non-Hubbed_2024.xlsx” and choose the tab “Oct” – Filter for “KCI” in Column E 
      (“Indicator Type”) – Filter in Column K (“RP(Maker)”) - remove non MY Staff like Harini, Shweta and Triveti. Copy the column O (“Test ID”). 
      Create new sheet in “Metric Responses (Completed).csv” and paste the “Test IDs” here. 
      """)

FMO_Non_Hub = pd.ExcelFile('CCG Control Monitoring BAU Tracker FMO Non-Hubbed_2024.xlsx')
print("\n MODIFY THE MONTH HERE TO LATEST MONTH")
FMO_Non_Hub = pd.read_excel(FMO_Non_Hub, 'Nov24')
print("\n Shape of whole FMO_Non_Hub:", FMO_Non_Hub.shape)

print("\n -	Filter for “KCI” in Column E (“Indicator Type”)")
FMO_Non_Hub = FMO_Non_Hub[FMO_Non_Hub['Indicator Type'].str.contains('KCI', na=False, case=False)]
print("\n Shape of FMO_Non_Hub after filtering for 'Indicator Type' :", FMO_Non_Hub.shape)

print("\n-	Filter in Column K (“RP (Maker)”) - remove non MY Staff like Harini, Shweta and Triveti.")
name_Search = ['Shweta', 'Dixita', 'Harini']
FMO_Non_Hub = FMO_Non_Hub[~FMO_Non_Hub['RP\n(Maker)'].str.contains('|'.join(name_Search), na=False, case=False)]
print("\n Shape of whole FMO_Non_Hub after all filtering:", FMO_Non_Hub.shape)

print("\n-	Copy the column O (“Test ID”). Create new sheet in “Metric Responses (Completed).csv” and paste the “Test IDs” here.")
KCI_Test_Id = FMO_Non_Hub['Test ID'].dropna()
print("\n Shape of KCI_Test_Id:", KCI_Test_Id.shape)
KCI_Test_Id.to_excel("Output - 10 - Oct monthly_kci_report - Sheet2.xlsx")

print("""\n- In “Metric Responses (Completed)” in the excel “Metric Responses (Completed).csv” create a new column at Column N 
      and vlookup the “Metric Response ID” (Column M) with the “Test Ids” =VLOOKUP(M9,Sheet1!A:A,1,0)""")

KCI__Metric_Completed_Vlookup = pd.merge(KCI__Metric_Completed,  
                      KCI_Test_Id,  
                      left_on ='Metric Response ID',
                      right_on ='Test ID',
                      how ='inner')

print("CCG Column logic is applied during inner join & #NAs are also removed by default")
print("\n Shape of KCI__Metric_Completed_Vlookup:", KCI__Metric_Completed_Vlookup.shape)
KCI__Metric_Completed_Vlookup.to_excel("Output - 10 - Oct monthly_kci_report - KCI Non Hub Oct.xlsx")

print("\n -	Copy this entire data 'KCI__Metric_Completed_Vlookup.xlsx' and paste it in “10 - Oct monthly_kci_report” in sheet “KCI Non Hub Oct”")

print("\n -	Copy the “Test Ids” also next to the tab “KCI Non Hub Oct” from “Metric Responses (Completed)” to “10 - Oct monthly_kci_report”")

print("""\n -	In “Population” tab in “10 - Oct monthly_kci_report” – Column C4 (“non hub (completed)” – the number is the Total number 
      of “Test IDs”: """, len(KCI_Test_Id))

print("""\n -	In the tab ”KCI Non Hub Oct” in “10 - Oct monthly_kci_report” – Filter for only Column F (“Response Value”)) as 1. 
      This is the Total Exception. Note this number in the “Population” 
      tab C10 (“Non hub”):  """, len(KCI__Metric_Completed_Vlookup[KCI__Metric_Completed_Vlookup['Response Value'] > 0]['Response Value']))
      
print("""\n -	Maintain the same filter as above step and - Sum of the “Response Value” (i.e., total number of 1s) is noted in 
      “Population” tab under 
      F3 (“Non hub”):  """, KCI__Metric_Completed_Vlookup[KCI__Metric_Completed_Vlookup['Response Value'] > 0]['Response Value'].sum())

print("""\n -	In “KCI Non Hub Oct” filter for Column S (“Population For Testing”) – Exclude “0” - and get the total count – 
      note this in “Population” tab under “Non hub Population Size": """, KCI__Metric_Completed_Vlookup[KCI__Metric_Completed_Vlookup['Population For Testing'] > 0]['Population For Testing'].sum())

print("\n -	Copy paste, the “Hub population size”, “Non hub Population Size” & “Total Population Size” to the right as in next step it will be overwritten")

print("\n -	From “Completed Oct” sheet in “10 - Oct monthly_kci_report” – unfilter all and copy the Column U (“Metric ID”) and Column R (“Population For Testing”) – paste it in “Population” tab. Now select both the columns in  “Population” and select “Remove Dups” and check only the “Metric Id”.")
pop = KCI_Completed[['Metric ID', 'Population For Testing']]
pop = pop.drop_duplicates(subset=['Metric ID'])

print("\n -	Filter for both the columns Column U (“Metric ID”) and Column R (“Population For Testing”) in the “Population tab” and remove anything that looks like no. of days e.g., 19,20,21,22,23")
pop = pop[~((pop['Population For Testing'].ge(19)) & (pop['Population For Testing'].le(23)))]

print("\n -	Hub population size = sum (D) column => =SUM(D15:D50): ",pop['Population For Testing'].sum())
pop.to_excel("Output - 10 - Oct monthly_kci_report - Population_Metric_Table.xlsx")

print("\n -	Similarly go to the sheet “Completed Oct” and filter for only “Response Value” where it is NOT “0” – this will give all yellow-coloured items")
sheet8 = KCI_Completed[KCI_Completed['Response Value'] > 0]

print("\n -	“10 - Oct monthly_kci_report” => In sheet “Completed Oct” copy the “Metric” highlighted in yellow and paste it in “sheet 8” under “NAME” column. Overwrite if any values are already there.")
print("""\n
      -	In the “NAME” column insert a “semi colon” at the end for each row
-	Similarly copy from the sheet “Completed Oct” – column T (“Additional Comments”) – to the “Sheet 8” under column C - “COMMENT”
-	Similarly copy from the sheet “Completed Oct” – column E (“Monitored for Organizations”) – to the “Sheet 8” under column A - “Country”. Now replace the country based on abbreviations of 2 letters
""")
print("""\n -	Now go to the tab “KCI Non Hub Oct” un filter and filter for only Column F (“Response Value”) where value is “1”. 
      From Sheet “KCI Non Hub Oct” – also copy – columns E, A, U - Monitored for Organizations, Metric, Additional Comments into “sheet 8”""")


print("\n -	Sheet 8  - column D - =CONCATENATE(B2,C2) – (Name and Comment)")
sheet8.rename(columns = {'Monitored for Organizations':'Country', 'Metric':'NAME', 'Additional Comments':'COMMENT'}, inplace = True) 
sheet8['Concat'] = sheet8['Country'] + sheet8['NAME'] + ': ' + sheet8['COMMENT'].astype(str)
sheet8 = pd.DataFrame(sheet8[['Country', 'NAME',	'COMMENT', 'Concat']])
sheet8.to_excel("Output - 10 - Oct monthly_kci_report - Sheet8.xlsx")

sheet8_KCI_Non_Hub = KCI__Metric_Completed_Vlookup[KCI__Metric_Completed_Vlookup['Response Value'] > 0]
sheet8_KCI_Non_Hub.to_excel("Output - 10 - Oct monthly_kci_report - Sheet8_KCI_Non_Hub.xlsx")

print("""\n -	Now preparation of “10 - Oct monthly_kci_report”   and “10 - Oct monthly_cst_report” is completed open the hyper link 
      in the document “NFRC Pack Preparation for GBS MY - Oct 23 DOI.docx” mentioned in step 4.""")
      
print(""" \n 
      -	Go to CCG FMMO Ops Control monitoring -> CCG FM Os_Control Monitoring -> 8.Governance -> 2.NFRC -> “NFRC Tracker GBS MY-FMO-Hub and Non-Hun.xlsx
-	Fill the numbers in this excel based on the prepared excels -> 21:08 -> Vid 2 (32:00 – 6 Nov,2023 - @ 20:00 mins) -> Update the numbers from kci & cst in “2023” sheet
-	Copy exception details from “Sheet1” in “10 - Oct monthly_cst_report” to the sheet KCSA_CST_KCI_Tracker
-	Copy exception details from “Sheet8” in “10 - Oct monthly_kci_report” to the sheet KCSA_CST_KCI_Tracker
-	Check the “Overdue October” tab in “10 - Oct monthly_kci_report” - if it is “Blank” then check the .csv “Metric Responses (Overdue).csv”. Filter the data in this .csv based on the “Org Node” in Column O (“Data Owner Organization”) – Org Node is “Check for GBS Malaysia search and choose "L3-71000325 OPS FM Ops ǀ NA ǀ GBS Malaysia" & "L3-71000325 OPS FM Operations ǀ NA ǀ GBS Malaysia “ and update in “Overdue October” tab. For these “Overdues” we need to mail to each person individually.
-	Update this sheet in the “GBS Tracker”. Make sure the formulas in the tracker apply correctly. Overwrite on previous month nos. so formulas apply correctly.
-	Update the Working file in below links:
Central-Control-Group-CCG (sharepoint.com)
FMITORiskControl - Homepage (sharepoint.com) """)

