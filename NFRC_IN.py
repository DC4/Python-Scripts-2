# -*- coding: utf-8 -*-
"""
Created on Mon May  6 16:55:22 2024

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
######################################################## NFRC IN ########################################################
#########################################################################################################################


#########################################################################################################################
######################################################## CST PREP #######################################################
#########################################################################################################################

# cwd = os.getcwd()
# cwd

print("\n -Change the directory to indicate the Raw data for the current month")
print("\n -Convert all .csv to .xlsx for data analysis")
print("\n Delete the Top few rows in each base data and start with headers with only Column names")
os.chdir('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Jul - NFRC_Py//Jun - NFRC GB INDIA')
print("\n -Convert the base data Control Sample Test Report .csv to excel - Remove the Top few rows that are not needed")
print("\n -Provide the Start date and End data to filter the Due date")
print("\n Change the month in Line 83 & 152 - FMO_Non_Hubbed_Data = pd.read_excel(FMO_Non_Hubbed_Data, 'Mar 2024')")

Start_Date = pd.to_datetime('2024-06-1', format='%Y-%m-%d')
print("Start_Date: ",Start_Date)
End_Date = pd.to_datetime('2024-06-30', format='%Y-%m-%d')
print("End_Date: ",End_Date)


print("\n - Control Sample Test Report .csv:")

# CST
print("""\n
      2.	Open excel - 9 - Oct monthly_cst_report.xlsx – Rename to next month.
      3.	Open and Refer - Control Sample Test Report .csv
      """)
CST = pd.ExcelFile('Control Sample Test Report .xlsx')
CST_Raw = pd.read_excel(CST, 'Control Sample Test Report ')
print("\n Shape of whole CST_Raw:", CST_Raw.shape)

print(""""\n -Filter for “Check for GBS India search and choose '99999982 Central Control Group ǀ NA ǀ GROUP', '99999981 Central Control Group ǀ NA ǀ GROUP', 'L3-70000101 CCIB FM Head Financial Mkt ǀ NA ǀ GBS India' in Column L (“Tester Organization”).""")
cst_search = ['99999982 Central Control Group ǀ NA ǀ GROUP', '99999981 Central Control Group ǀ NA ǀ GROUP', 'L3-70000101 CCIB FM Head Financial Mkt ǀ NA ǀ GBS India']
CST_Raw = CST_Raw[CST_Raw['Tester Organization'].str.contains('|'.join(cst_search), na=False, case=False)]
print("\n Shape of CST_Raw after filtering on Tester Organization :", CST_Raw.shape)

print("""Filter for Column J (“Due Date”)""")
# Filtering based on Due Date
CST_Raw['Due Date'] = pd.to_datetime(CST_Raw['Due Date'])
CST_Raw = CST_Raw[(CST_Raw['Due Date'].ge(Start_Date)) & (CST_Raw['Due Date'].le(End_Date))]
print("\n Shape of CST_Raw after filtering on Due Date: ", CST_Raw.shape)

name_Search = ['Shweta', 'Dixita', 'Jairaj', 'Harini']
CST_Raw = CST_Raw[CST_Raw['Tested By'].str.contains('|'.join(name_Search), na=False, case=False)]
print("\n Shape of whole CST_Raw after all filtering:", CST_Raw.shape)

FMO_Non_Hubbed_Data = pd.ExcelFile('CCG Control Monitoring BAU Tracker FMO Non-Hubbed_2024.xlsx')

print("\n change the month here to fetch the correct month")
print("\n MODIFY THE MONTH HERE TO LATEST MONTH & CHECK IF DATA IS FETCHED IN MERGE")
FMO_Non_Hubbed_Data = pd.read_excel(FMO_Non_Hubbed_Data, 'Jun 2024')
print("\n Shape of whole FMO_Non_Hubbed_Data:", FMO_Non_Hubbed_Data.shape)

print("\n -	Filter for “CST” in Column E (“Indicator Type”)")
FMO_Non_Hubbed_Data = FMO_Non_Hubbed_Data[FMO_Non_Hubbed_Data['Indicator Type'].str.contains("CST", na=False, case=False)]
# FMO_Non_Hubbed_Data = FMO_Non_Hubbed_Data[FMO_Non_Hubbed_Data['Indicator Type'] == 'CST']
print("\n Shape of whole FMO_Non_Hubbed_Data after 'CST' Filter:", FMO_Non_Hubbed_Data.shape)

print("\n-	-	Get all the - Test ID from Column O (“Test ID”) – paste in a new sheet in the excel - Control Sample Test Report .csv")
CST_Test_Id = FMO_Non_Hubbed_Data['Test ID']
print("\n Shape of CST_Test_Id:", CST_Test_Id.shape)
CST_Test_Id.to_excel("Output - INDIA - CST_Test_Id.xlsx")

print("\n-	-	Build the Column “CCG” in sheet “Control Sample Test Report” with the VLOOKUP formula - =VLOOKUP(A7,Sheet1!A:A,1,0)")
CST_Raw_Vlookup = pd.merge(CST_Raw,  
                      CST_Test_Id,  
                      left_on ='Execution ID',
                      right_on ='Test ID',
                      how ='inner')
print("\n Shape of CST_Raw_Vlookup:", CST_Raw_Vlookup.shape)

CST_Raw_Vlookup.to_excel("Output - INDIA - KCI-CST Count Details for March'24 - CST.xlsx")

print("Obtaining Exception Details")

CST_Exceptions = CST_Raw_Vlookup[CST_Raw_Vlookup['Exceptions'] > 0]
CST_Exceptions = CST_Exceptions[['Execution ID', 'Sample Size', 'Task Name', 'Tested Organization', 'Test Result']]
CST_Exceptions.to_excel("Output - INDIA - KCI-CST Count Details for March'24 - CST - Exception Tracker.xlsx")



#########################################################################################################################
######################################################## KCI PREP #######################################################
#########################################################################################################################


#########################################################################################################################
####################################### KCI COMPLETED, OVERDUE, PENDING #################################################
#########################################################################################################################

KCI_Completed = pd.ExcelFile('Metric Responses KCI -Completed.xlsx')
KCI_Completed = pd.read_excel(KCI_Completed, 'Metric Responses KCI -Completed')
print("\n Shape of whole KCI_Completed:", KCI_Completed.shape)

KCI_Overdue = pd.ExcelFile('Metric Responses KCI- overdue.xlsx')
print("Change sensitivity to Internal if needed")
KCI_Overdue = pd.read_excel(KCI_Overdue, 'Metric Responses KCI- overdue')
print("\n Shape of whole KCI_Overdue:", KCI_Overdue.shape)

print("\n -	Open excel “Metric Responses (Pending Response).csv”")
KCI_Pending = pd.ExcelFile('Metric Responses KCI -Pending Response.xlsx')
KCI_Pending = pd.read_excel(KCI_Pending, 'Metric Responses KCI -Pending R')
print("\n Shape of whole KCI_Pending:", KCI_Pending.shape)

KCI_Raw = pd.concat([KCI_Completed, KCI_Overdue, KCI_Pending], ignore_index=True)
print("\n Shape of whole KCI_Raw Consolidated:", KCI_Raw.shape)

print(""""\n -Filter for “Check for GBS India search and choose '99999982 Central Control Group ǀ NA ǀ GROUP', '99999981 Central Control Group ǀ NA ǀ GROUP', 'L3-70000101 CCIB FM Head Financial Mkt ǀ NA ǀ GBS India' in Column L (“Tester Organization”).""")
kci_search = ['99999982 Central Control Group ǀ NA ǀ GROUP', '99999981 Central Control Group ǀ NA ǀ GROUP', 'L3-70000101 CCIB FM Head Financial Mkt ǀ NA ǀ GBS India']
KCI_Raw = KCI_Raw[KCI_Raw['Data Owner Organization'].str.contains('|'.join(kci_search), na=False, case=False)]
print("\n Shape of KCI_Raw after filtering on Tester Organization :", KCI_Raw.shape)

print("""Filter for Column J (“Due Date”)""")
# Filtering based on Due Date
KCI_Raw['Due Date'] = pd.to_datetime(KCI_Raw['Due Date'])
KCI_Raw = KCI_Raw[(KCI_Raw['Due Date'].ge(Start_Date)) & (KCI_Raw['Due Date'].le(End_Date))]
print("\n Shape of KCI_Raw after filtering on Due Date: ", KCI_Raw.shape)
# KCI_Raw.to_excel("KCI Filtered.xlsx")

name_Search = ['Shweta', 'Dixita', 'Jairaj', 'Harini']
KCI_Raw = KCI_Raw[KCI_Raw['Data Owner'].str.contains('|'.join(name_Search), na=False, case=False)]
print("\n Shape of whole KCI_Raw after all filtering:", KCI_Raw.shape)

FMO_Non_Hubbed_Data = pd.ExcelFile('CCG Control Monitoring BAU Tracker FMO Non-Hubbed_2024.xlsx')

print("\n change the month here to fetch the correct month")
print("\n MODIFY THE MONTH HERE TO LATEST MONTH & CHECK IF DATA IS FETCHED IN MERGE")
FMO_Non_Hubbed_Data = pd.read_excel(FMO_Non_Hubbed_Data, 'Jun 2024')
print("\n Shape of whole FMO_Non_Hubbed_Data:", FMO_Non_Hubbed_Data.shape)

print("\n -	Filter for “CST” in Column E (“Indicator Type”)")
FMO_Non_Hubbed_Data = FMO_Non_Hubbed_Data[FMO_Non_Hubbed_Data['Indicator Type'].str.contains("KCI", na=False, case=False)]
# FMO_Non_Hubbed_Data = FMO_Non_Hubbed_Data[FMO_Non_Hubbed_Data['Indicator Type'] == 'CST']
print("\n Shape of whole FMO_Non_Hubbed_Data after 'KCI' Filter:", FMO_Non_Hubbed_Data.shape)

print("\n-	-	Get all the - Test ID from Column O (“Test ID”) – paste in a new sheet in the excel - Control Sample Test Report .csv")
KCI_Test_Id = FMO_Non_Hubbed_Data['Test ID']
print("\n Shape of KCI_Test_Id:", KCI_Test_Id.shape)
KCI_Test_Id.to_excel("Output - INDIA - KCI_Test_Id.xlsx")

print("\n-	-	Build the Column “CCG” in sheet “Control Sample Test Report” with the VLOOKUP formula - =VLOOKUP(A7,Sheet1!A:A,1,0)")
KCI_Raw_Vlookup = pd.merge(KCI_Raw,  
                      KCI_Test_Id,  
                      left_on ='Metric Response ID',
                      right_on ='Test ID',
                      how ='inner')
print("\n Shape of KCI_Raw_Vlookup:", KCI_Raw_Vlookup.shape)

KCI_Raw_Vlookup.to_excel("Output - INDIA - KCI-CST Count Details for March'24 - KCI India Hub.xlsx")

print("Obtaining Exception Details")

KCI_Exceptions = KCI_Raw_Vlookup[KCI_Raw_Vlookup['Response Value'] > 0]
KCI_Exceptions = KCI_Exceptions[['Metric ID', 'Metric', 'Response Value', 'Additional Comments']]
KCI_Exceptions.to_excel("Output - INDIA - KCI-CST Count Details for March'24 - KCI - Exception Tracker.xlsx")

#########################################################################################################################
##################################################   SNAPSHOT   #########################################################
#########################################################################################################################

print(
      """
      -	Sheet – “CST -KCI Snapshot” – “No. of CST / KCI checked” – Total population in sheet CST / KCI. 
      “Checks with exceptions” – Is exception count for CST / KCI. 
      “Samples checked” – Sum of the column “Sample Size”. 
      “Checks with exceptions” – is Exception count and is same for both tabs in KCI. 
      “Population” – Sum of “Population” column
      """
      )

print("No. of CST checked – Total population in sheet CST - B6 & B13:", len(CST_Raw))
print("No. of KCI checked – Total population in sheet KCI - B18 & B24:", len(KCI_Raw))

print("Checks with exceptions – CST Exception Count - C6:", len(CST_Exceptions))
print("Checks with exceptions – KCI Exception Count - C18 & C24:", len(KCI_Exceptions))
      
print("Samples checked – CST sum of Samples - C13:", CST_Raw['Sample Size'].sum())
print("Samples with exceptions – CST sum of Samples - D13:", CST_Raw[CST_Raw['Sample Size'] > 0]['Exceptions'].sum())
print("Population – KCI sum of Population - D18:", KCI_Raw['Population For Testing'].sum())

