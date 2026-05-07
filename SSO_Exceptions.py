# -*- coding: utf-8 -*-
"""
Created on Wed Jan 18 15:01:31 2023

@author: 1510806
"""
####################################################################################################################################
    ######################################################### SSO Exceptions KCI #################################################
####################################################################################################################################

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

print(""" Add the 'Org Nodes' in the Metric Response manually. 
      In Metric Responses remove top few rows which are unwanted and also any 
      columns which are empty before 1st column""")

# Step 3:
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//Python_Input//SSO_Exc")
SSO_Exc_Met_Resp = pd.read_excel('Metric Responses.xlsx', sheet_name="MS_MEX_DATA_ENTRY_REPORT_SP3")
print(SSO_Exc_Met_Resp.shape)

SSO_Exc_Org_Nod = pd.read_excel('Metric Responses.xlsx', sheet_name="Org Nodes")
print(SSO_Exc_Org_Nod.shape)

# Insert a column after column O (“Data Owner Organization”) – Do a vlookup of C 
# column O (“Data Owner Organization”) with the Org Node – Name the column as “VLOOKUP” in 
# the dataset “Metric Responses” (Sheet in “Metric Responses.xlsx”)

# Doing Vlookup
# Base = pd.DataFrame(SSO_Exc_Met_Resp['Data Owner Organization'])
#### SSO_Exc_Org_Nod['Duplicate'] = pd.DataFrame(SSO_Exc_Org_Nod['Data Owner Organization for KCI'])
# Renaming 
#### SSO_Exc_Org_Nod.rename(columns = {'Duplicate':'Data Owner Organization'}, inplace = True)
# SSO_Exc_Org_Nod = pd.DataFrame(SSO_Exc_Org_Nod)
#### SSO_Exc_Org_Nod['Data Owner Organization'] = SSO_Exc_Org_Nod['Data Owner Organization'].str.strip()
print ("DO VLOOKUP MANUALLY DUE TO DATA QUALITY ISSUES")
# Vlookup_Data = pd.merge(Base, SSO_Exc_Org_Nod, left_on ='Data Owner Organization', right_on ='Data Owner Organization for KCI', how = 'left')
# Check the Vlookup data
# Vlookup_Data['Data Owner Organization for KCI'].unique()
# Vlookup_Data.to_excel("Vlookup_Data.xlsx", index=False)
# Inserting the Vloopup data in SSO_Exc_Met_Resp
# SSO_Exc_Met_Resp.insert (15, "VLOOKUP", Vlookup_Data['Data Owner Organization for KCI'])
# SSO_Exc_Met_Resp.columns

# Check the “Period” column in dataset “Metric Responses.xlsx” in sheet “Metric Responses” 
# it should be M-2 i.e., it should be “Dec” only if we are running on Feb month like that
SSO_Exc_Met_Resp['Period'].unique()

# Read Data again after inserting VLOOKUP Manually
print("Read Data again after inserting VLOOKUP Manually")
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//Python_Input//SSO_Exc")
SSO_Exc_Met_Resp = pd.read_excel('Metric Responses.xlsx', sheet_name="MS_MEX_DATA_ENTRY_REPORT_SP3")
print(SSO_Exc_Met_Resp.shape)

SSO_Exc_Org_Nod = pd.read_excel('Metric Responses.xlsx', sheet_name="Org Nodes")
print(SSO_Exc_Org_Nod.shape)

print (""" This step is a cross check only as in extract itself we get only M-2 data Ex: If we run for Feb'22 we should 
       have only Dec'22 data. Result like this is ok - ['Nov-22', '2 Half 2022'] - if we have other months liek Oct-22 / Nov-22 / Jan-22 
       etc.. then remove those""")

# Fetch only values which are not #NA from VLOOKUP in the Metric Responses
        
Met_Resp_Vlook = SSO_Exc_Met_Resp[~SSO_Exc_Met_Resp['VLOOKUP'].isnull()]

# Remove "0" and "Blank" values from the "Response" column in dataset 
# “Metric Responses.xlsx” in sheet “Metric Responses”
print('Unique Response Values:', Met_Resp_Vlook['Response Value'].unique())
Top_Sig = [0, '']
Met_Resp_resp_val = Met_Resp_Vlook.loc[~Met_Resp_Vlook['Response Value'].isin(Top_Sig)]
print('SSO_Exc_Met_Resp with Vlookup not #NA and Response value not 0 or #NA:', Met_Resp_resp_val.shape)

print ("Below checks for column D, A, E - can also be done in the exported dataset Met_Resp_resp_val")
# Create a Pandas Excel writer using XlsxWriter as the engine.
# writer = pd.ExcelWriter('Met_Resp_resp_val.xlsx', engine='xlsxwriter')
# Met_Resp_resp_val.to_excel(writer, sheet_name='Met_Resp_resp_val', index=False)
Met_Resp_resp_val.to_excel("Met_Exceptions_Final.xlsx", index=False)
# writer.save()

# -	Check in Column D (“Tracked Item Name”) – for Security services (or) Domestic custody (or) FM etc…. 
SSO_D = Met_Resp_resp_val[Met_Resp_resp_val['Tracked Item Name'].str.contains('Security services|Domestic custody|dc|SSO|SS|fund service', na=False, case=False)]
print("Item Related to SSO_D:", SSO_D)
FM_D = Met_Resp_resp_val[Met_Resp_resp_val['Tracked Item Name'].str.contains('FM|Financial Markets', na=False, case=False)]
print("Item Related to FM_D:", FM_D)

# -	Check in Column A (“Metric”) – for Security services (or) Domestic custody (or) FM etc…. 
SSO_A = Met_Resp_resp_val[Met_Resp_resp_val['Metric'].str.contains('Security services|Domestic custody|dc|SSO|SS|fund service', na=False, case=False)]
print("Item Related to SSO_A:", SSO_A)
FM_A = Met_Resp_resp_val[Met_Resp_resp_val['Metric'].str.contains('FM|Financial Markets', na=False, case=False)]
print("Item Related to FM_A:", FM_A)

# -	Check in Column E ("Monitored for Organizations") – for Security services (or) Domestic custody (or) FM etc…. 
SSO_E = Met_Resp_resp_val[Met_Resp_resp_val['Monitored for Organizations'].str.contains('Security services|Domestic custody|dc|SSO|SS|fund service', na=False, case=False)]
print("Item Related to SSO_E:", SSO_E)
FM_E = Met_Resp_resp_val[Met_Resp_resp_val['Monitored for Organizations'].str.contains('FM|Financial Markets', na=False, case=False)]
print("Item Related to FM_E:", FM_E)

print("If it is unclear whether item is SSO or FMO - Check with data owner - column Q:", Met_Resp_resp_val['Data Owner'])

print(""" So identified SSO item is consolidated here and also manually check once for the below 'Exceptions'
      if they are having the correct words especially 'SS'""" )
Exceptions = pd.concat([SSO_D, SSO_A, SSO_E]).drop_duplicates().reset_index(drop=True)

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//Python_Input//SSO_Exc")
# If no SSO exceptions are found create a tab called "Exceptions" in Metric Responses.xlsx and update it as NIL
# writer = pd.ExcelWriter('Metric Responses NEW.xlsx', engine='xlsxwriter')
SSO_Exc_Met_Resp = pd.read_excel('Metric Responses.xlsx', sheet_name="MS_MEX_DATA_ENTRY_REPORT_SP3")
print(SSO_Exc_Met_Resp.shape)
SSO_Exc_Org_Nod = pd.read_excel('Metric Responses.xlsx', sheet_name="Org Nodes")
print(SSO_Exc_Org_Nod.shape)
SSO_Exc_Met_Resp.to_excel("KCI Metric Responses.xlsx", index=False)
SSO_Exc_Org_Nod.to_excel("KCI Org Nodes.xlsx", index=False)
Exceptions.to_excel("KCI Exceptions.xlsx", index=False)
# SSO_Exc_Met_Resp.to_excel(writer, sheet_name='Metric Responses', index=False)
# SSO_Exc_Org_Nod.to_excel(writer, sheet_name='Org Nodes', index=False)
# Exceptions.to_excel(writer, sheet_name='Exceptions', index=False)
# writer.save()

print ('If no Exception found write as NIL')
print("""Check the 'KCI Exceptions' excel for Exceptions and ensure manually that the output is of SSO only - for cross check.
      Then combine the excels KCI Metric Responses, KCI Org Nodes & KCI Exceptions in one single excel as needed
      """)
print ("Check the value in the datasets - FM, SSO, SS ")
print("We can insert the final Exceptions data from 'KCI Exceptions.xlsx' in the base raw file - 'Metric Responses.xlsx' in the path os.chdir")


#### 40:00 - To rearragne column for CST as part of final output check the video and edit
# Exception Column names
Exceptions.columns

Exceptions['No'] = ''
Exceptions['Potential Failure Id'] = ''
Exceptions['Potential Failure Name'] = ''
Exceptions['Process Owners'] = ''
Exceptions['Risk Framework Owner'] = ''
Exceptions['Operational Risk'] = ''
Exceptions['Control Description'] = ''

Exceptions_New = Exceptions[['No','Potential Failure Id', 'Potential Failure Name', 'Process Owners', 'Risk Framework Owner', 'Operational Risk', 
                                   'Data Owner Organization', 'Data Owner', 'Control Description', 'Metric ID', 'Metric', 'Period', 'Monitored for Organizations',
                                  'Response Value',  'Total Issues', 'Additional Comments']]

Exceptions_New.to_excel("KCI Exceptions - Formatted.xlsx", index=False)

print("Final KCI Exceptions - Formatted.xlsx - has all KCI exceptions with columns rearranged for presenting int the SSO call, remove the unwanted exceptions based on manual checks done for 'KCI Exceptions.xlsx'")

############# DEBUG #############

# Create a Pandas Excel writer using XlsxWriter as the engine.
# writer = pd.ExcelWriter('Debug.xlsx', engine='xlsxwriter')
# Met_Resp_resp_val.to_excel(writer, sheet_name='Met_Resp_resp_val', index=False)


# # Close the Pandas Excel writer and output the Excel file.
# writer.save()

#### 40:00 - To rearragne column for KCI as part of final output check the video and edit
# Exception Column names

####################################################################################################################################
    ####################################################### SSO Exceptions CST #################################################
####################################################################################################################################


# Step 3:
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//Python_Input//SSO_Exc")
CST_SSO_Exc_Met_Resp = pd.read_excel('Control Sample Test Report.xlsx', sheet_name="MS_CMX_TEST_EXECUTION_NEW_RPT")
print(CST_SSO_Exc_Met_Resp.shape)

CST_SSO_Exc_Org_Nod = pd.read_excel('Control Sample Test Report.xlsx', sheet_name="Org Node")
print(CST_SSO_Exc_Org_Nod.shape)

# -	Vlookup on “Tester Organization” (column L) with Org Node tab column ‘Tester Organization for CST’
# Doing Vlookup
# Base_CST = pd.DataFrame(CST_SSO_Exc_Met_Resp['Tester Organization'])
# CST_SSO_Exc_Org_Nod['CST_Duplicate'] = pd.DataFrame(CST_SSO_Exc_Org_Nod['Tester Organization for CST'])
# Renaming
# CST_SSO_Exc_Org_Nod.rename(columns = {'CST_Duplicate':'Tester Organization'}, inplace = True)
# CST_SSO_Exc_Org_Nod = pd.DataFrame(CST_SSO_Exc_Org_Nod)
 # Vlookup_Data = pd.merge(Base_CST, 
 #                      CST_SSO_Exc_Org_Nod[['Tester Organization','Tester Organization for CST']], 
 #                      on ='Tester Organization', 
 #                      how ='left')
# Check the Vlookup data
print ("DO VLOOKUP MANUALLY DUE TO DATA QUALITY ISSUES")
# Vlookup_Data['Tester Organization for CST']
# Inserting the Vloopup data in CST_SSO_Exc_Met_Resp
# CST_SSO_Exc_Met_Resp.insert (12, "VLOOKUP", Vlookup_Data['Tester Organization for CST'])
# CST_SSO_Exc_Met_Resp.columns
print ("Read the data set with VLOOKUP")
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//Python_Input//SSO_Exc")
CST_SSO_Exc_Met_Resp = pd.read_excel('Control Sample Test Report.xlsx', sheet_name="MS_CMX_TEST_EXECUTION_NEW_RPT")
print(CST_SSO_Exc_Met_Resp.shape)

CST_SSO_Exc_Org_Nod = pd.read_excel('Control Sample Test Report.xlsx', sheet_name="Org Node")
print(CST_SSO_Exc_Org_Nod.shape)

# Filter for all except #NA in CST_SSO_Exc_Met_Resp["VLOOKUP"]
CST_SSO_Non_NA = CST_SSO_Exc_Met_Resp[~CST_SSO_Exc_Met_Resp['VLOOKUP'].isnull()]
print(CST_SSO_Non_NA.shape)
# Drop rows that has NaN values on selected columns
# df2=df.dropna(subset=['Courses','Fee'])
# CST_SSO_Non_NA = CST_SSO_Exc_Met_Resp.dropna(subset=['VLOOKUP'])
      

# Check for column "Completed On" - Column H - and check Ex: if for Dec get Dec 1-31 only and not Jan1 etc...
print ("Ensure that dates are only for the needed month and no extra dates are there:", CST_SSO_Non_NA['Completed On'].unique())

# Filter Column G - Column "Result" = "Failed". We should not take Passed as that is not exception
filter = ['Failed', 'FAILED']
CST_SSO_Reslt = CST_SSO_Non_NA.loc[CST_SSO_Non_NA['Result'].isin(filter)]
print(CST_SSO_Reslt.shape)

# Debug same result is sent to a separate excel for debugging if needed
# writer = pd.ExcelWriter('Debug_CST_SSO_Reslt.xlsx', engine='xlsxwriter')
# CST_SSO_Reslt.to_excel(writer, sheet_name='Debug_CST_SSO_Reslt', index=False)
CST_SSO_Reslt.to_excel("Debug_CST_SSO_Reslt.xlsx", index=False)
# writer.save()

# Cross Checking if we have missed any other rows
# Remove all filters and use the base date
filter = ['Failed', 'FAILED']
# Filter for Result = Failed alone
Fail_Chk = CST_SSO_Exc_Met_Resp.loc[CST_SSO_Exc_Met_Resp['Result'].isin(filter)]
print(Fail_Chk.shape)
# Search for "securities services" in column "Control Name"
CST_SSO_A = Fail_Chk[Fail_Chk['Control Name'].str.contains('securities services|dc|international custody', na=False, case=False)]
print("Item Related to CST_SSO_A:", CST_SSO_A)

# # We need to check if CST_SSO_Reslt - that is the "Exception" tab has only SSO items or non-SSO items #
# This is checked in Column B (“Task Name”)
# # This is checked in Column B (Task Name) #
CST_SSO_B = CST_SSO_Reslt[CST_SSO_Reslt['Task Name'].str.contains('securities services|Domestic custody|dc|international custody|ss|fund service', na=False, case=False)]
# This can also be checked in Column D (Plan Name) – this is same as Column B - so any one Column B/D is fine
CST_SSO_D = CST_SSO_Reslt[CST_SSO_Reslt['Plan Name'].str.contains('securities services|Domestic custody|dc|international custody|ss|fund service', na=False, case=False)]
# Similarly check in Column F (Control Name)
CST_SSO_F = CST_SSO_Reslt[CST_SSO_Reslt['Control Name'].str.contains('securities services|Domestic custody|dc|international custody|ss|fund service', na=False, case=False)]
# Now check in Column I (Tested Organization) - If there are FM items then it is NOT SSO
CST_SSO_I = CST_SSO_Reslt[CST_SSO_Reslt['Control Name'].str.contains('securities services|Domestic custody|dc|international custody|ss|fund service', na=False, case=False)]
# Now check in Column L (Tester Organization)
CST_SSO_L = CST_SSO_Reslt[CST_SSO_Reslt['Tester Organization'].str.contains('securities services|Domestic custody|dc|international custody|ss|fund service', na=False, case=False)]

# Concatinating all the above data frames with SS details and removing duplicates

SS_same_index = pd.concat([CST_SSO_A,CST_SSO_B, CST_SSO_D, CST_SSO_F, CST_SSO_I, CST_SSO_L]).drop_duplicates()
SS_reset_index = pd.concat([CST_SSO_A,CST_SSO_B, CST_SSO_D, CST_SSO_F, CST_SSO_I, CST_SSO_L]).drop_duplicates().reset_index(drop=True)

# Writing the outout to excel
# Create a Pandas Excel writer using XlsxWriter as the engine.
# Add this into a new sheet along with Base data and Org_Node data
# writer = pd.ExcelWriter('Control Sample Test Report NEW.xlsx', engine='xlsxwriter')
CST_SSO_Exc_Met_Resp = pd.read_excel('Control Sample Test Report.xlsx', sheet_name="MS_CMX_TEST_EXECUTION_NEW_RPT")
print("CST_SSO_Exc_Met_Resp:", CST_SSO_Exc_Met_Resp.shape)
CST_SSO_Exc_Org_Nod = pd.read_excel('Control Sample Test Report.xlsx', sheet_name="Org Node")
print("CST_SSO_Exc_Org_Nod:", CST_SSO_Exc_Org_Nod.shape)
print("SS_same_index:", SS_same_index.shape)
CST_SSO_Exc_Met_Resp.to_excel("CST MS_CMX_TEST_EXECUTION_NEW_RPT.xlsx", index=False)
CST_SSO_Exc_Org_Nod.to_excel("CST Org Nodes.xlsx", index=False)
SS_same_index.to_excel("CST Exceptions.xlsx", index=False)
# CST_SSO_Exc_Met_Resp.to_excel(writer, sheet_name='MS_CMX_TEST_EXECUTION_NEW_RPT', index=False)
# CST_SSO_Exc_Org_Nod.to_excel(writer, sheet_name='Org Nodes', index=False)
# SS_same_index.to_excel(writer, sheet_name='Exceptions', index=False)
# writer.save()

print("We can insert the final Exceptions data from 'CST Exceptions.xlsx' in the base raw file - 'Control Sample Test Report.xlsx' in the  os.chdir")

#### 40:00 - To rearragne column for CST as part of final output check the video and edit
# Exception Column names
SS_same_index.columns

SS_same_index['No'] = ''
SS_same_index['Potential Failure Id'] = ''
SS_same_index['Potential Failure Name'] = ''
SS_same_index['Process Owners'] = ''
SS_same_index['Risk Framework Owner'] = ''
SS_same_index['Operational Risk'] = ''
SS_same_index['Control Description'] = ''
SS_same_index['Period'] = ''
SS_same_index['Risk Owner'] = ''

SS_same_index_New = SS_same_index[['No','Potential Failure Id', 'Potential Failure Name', 'Process Owners', 'Risk Owner', 'Operational Risk', 
                                   'Tester Organization', 'Tested By', 'Control Description', 'Plan ID', 'Plan Name', 'Period', 'Tested Organization',
                                  'Exceptions',  'Sample Size', 'Test Result']]

SS_same_index_New.to_excel("CST Exceptions - Formatted.xlsx", index=False)

print("Final KCI Exceptions - Formatted.xlsx - has all KCI exceptions with columns rearranged for presenting int the SSO call, remove the unwanted exceptions based on manual checks done for 'CST Exceptions.xlsx'")


print("Do a manual check as per the Guide and see that only SSO items are there - if any doubt mail and check with Data Owner / Tested by")
print("Update local SSO_Checklit_Tracker")
print("Final CST Exceptions - Formatted.xlsx - has all CST exceptions with columns rearranged for presenting int the SSO call")
print ("Ensure to paste the data from 'CST Exceptions - Formatted.xlsx' with columns names as per previous run")
print("Similarly build for KCI in next run if there are excpetions found")


#########################################################################################################################################
    ############################################### Risk and Control Monitor Report #################################################
#########################################################################################################################################

                 
# Risk_Control_Report = pd.read_excel('Risk and Control Monitor Report - Jul.xlsx', sheet_name="Risk and Control Monitor Report")
# Risk_Control_Report = pd.read_csv("Risk_and_Control_Monitor_Report_Full_Data_data - Aug.csv", encoding="utf-16", on_bad_lines='skip')
# Risk_Control_Report = pd.read_csv("Risk_and_Control_Monitor_Report_Full_Data_data - Aug.csv")
Risk_Control_Report = pd.read_csv("Risk_and_Control_Monitor_Report_Full_Data_data - Aug.csv", encoding = 'utf-16', error_bad_lines=False, delimiter="\t")
print(Risk_Control_Report.shape)

# Threshold = ['Passed']
# Risk_Control_Report = Risk_Control_Report.loc[~Risk_Control_Report['Threshold Status/Result'].isin(Threshold)]
# print('Risk_Control_Report', Risk_Control_Report.shape)

# Remove rows with Threshold = Passed
Risk_Control_Report = Risk_Control_Report[~Risk_Control_Report['Threshold Status/Result'].str.contains('Passed', na=False, case=False)]
print(Risk_Control_Report.shape)

# Remove rows with Threshold = Passed
Risk_Control_Report = Risk_Control_Report[~Risk_Control_Report['Comments'].str.contains('There is no case|No defects|There are nil samples for this month|There are nil sample|NIL EXCEPTION|Nil error manual|Total Payment made|Nil Breaches|No exceptions|No exception|No exceptions noted|No exception noted|no exceptional was found|Zero Exceptions|Zero Exception|0 defect out of|No case for this period|No breaches|exceptions aging', na=False, case=False)]
print(Risk_Control_Report.shape)

Risk_Control_Report = Risk_Control_Report[~Risk_Control_Report['Additional Comments-KCI/KRI'].str.contains('No issues|There is no exception|No exception|No exceptions|For Hong Kong|For Malaysia|Nil|Nil case during the sample period|No breaks|No break|No issues recorded|No issue recorded', na=False, case=False)]
print(Risk_Control_Report.shape)

Risk_Control_Report = Risk_Control_Report[~Risk_Control_Report['Test Results-CST'].str.contains('There is no sample extracted|Derivatives are not processed in country|No medium or high risk rating exceptions|No reconciliation breaks|GRU has no related exception|No exceptions|No exception|Nil breaches|Nil breach|Nil|Nil Samples|Nil Sample|Nil population for the checking period|Nil population|nil exception|NIL', na=False, case=False)]
print(Risk_Control_Report.shape)

Risk_Control_Report.to_excel("Risk_Control_Report_Updated.xlsx", index=False)










