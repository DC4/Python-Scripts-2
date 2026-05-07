# -*- coding: utf-8 -*-
"""
Created on Mon Jun 20 10:44:17 2022

@author: 1510806
"""

# -*- coding: utf-8 -*-
"""
Created on Mon Jun 20 00:08:05 2022

@author: 1510806
"""

print ("Hello - Please change the dates - Modified On & Last Closed On - for this script to work")

# import pandas
import pandas as pd
import os
import re
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//Python_Input")

# read csv data
# REMOVE top few rows until header and load the data
Op_Risk_Events = pd.read_csv('Export - Internal Risk Event Details.csv')
print(Op_Risk_Events.shape)
Op_Risk_Issues = pd.read_csv('Detailed Issues and Actions Report.csv')
print(Op_Risk_Issues.shape)


# Ops Events
Events = Op_Risk_Events[Op_Risk_Events['Description'].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
Events1 = Op_Risk_Events[Op_Risk_Events['Related Risk Name'].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(Events)
print(Events1)
print ("Check column - 'Created On' - need to filter this for date of last data to current (e.g. 20 Oct to end of Nov for Dec pack)")
Events.to_excel("Events.xlsx")
Events1.to_excel("Events1.xlsx")

# Ops Issues
Issues = Op_Risk_Issues[Op_Risk_Issues['Root Cause Detail'].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(Issues)
print("If column 'Rating(GRAM)' is High/Medium then record in slide if low ignore")
print ("Check column - 'Created On' - choose last date of previous month up to this month.")
Issues['Rating(GRAM)']
Issues.to_excel("Issues.xlsx")

print ("CHECK the priority - Column H (Rating(GRAM)), filter for Medium and High issues only")
print ("From output data set check for the date and the priority before placing in the slide - cant include dates in pandas because format in csv is different")


################################  Events  ###############################
#
#Op_Risk_Events = pd.DataFrame(Op_Risk_Events)
#Op_Risk_Events['Modified On'] = pd.to_datetime(Op_Risk_Events['Modified On'], errors='coerce')
## Op_Risk_Events['Modified On'] = Op_Risk_Events['Modified On'].dt.strftime('%d-%m-%Y')
#Op_Risk_Events = pd.DataFrame(Op_Risk_Events)
#Op_Risk_Events['Modified On'] = pd.to_datetime(Op_Risk_Events['Modified On'])
#xx = Op_Risk_Events['Modified On'] 
#xx.to_excel("xx.xlsx")
#Events_Data =  Op_Risk_Events[(Op_Risk_Events['Modified On'] > '2022-05-31')]
#Events_Data
#
#Op_Risk_Events_Desc = Events_Data["Description"]
#
## Op_Risk_Events_Desc = Op_Risk_Events_Desc.squeeze()
#
#Events = Op_Risk_Events_Desc.str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)
#
## Output the excel for reference
#Events.to_excel("Events.xlsx")
#
#print ("Hello - Please change the dates - Modified On & Last Closed On - for this script to work")
#
################################  Issues  ###############################
#
#Op_Risk_Issues = pd.DataFrame(Op_Risk_Issues)
#Op_Risk_Issues['Last Closed On'] = pd.to_datetime(Op_Risk_Issues['Last Closed On'], errors='coerce')
## Op_Risk_Issues['Modified On'] = Op_Risk_Issues['Last Closed On'].dt.strftime('%d-%m-%Y')
#Op_Risk_Issues = pd.DataFrame(Op_Risk_Issues)
#Op_Risk_Issues['Last Closed On'] = pd.to_datetime(Op_Risk_Issues['Last Closed On'])
#yy = Op_Risk_Issues['Last Closed On'] 
#yy.to_excel("yy.xlsx")
#Issues_Data =  Op_Risk_Issues[(Op_Risk_Issues['Created On'] > '2022-05-31')]
#Issues_Data
#
#Op_Risk_Issues_Desc = Issues_Data["Root Cause Detail"]
#
## Op_Risk_Issues_Desc = Op_Risk_Issues_Desc.squeeze()
#
#import re
#Issues = Op_Risk_Issues_Desc.str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)
#
## Output the excel for reference
#Issues.to_excel("Issues.xlsx")
#
#print ("Hello - Please change the dates - Modified On & Last Closed On - for this script to work")

################################# FULL DECK #########################################
# Checking TM Data alone as it contains both FM and TM data

print ("Hello - Please change the dates - Modified On & Last Closed On - for this script to work")

# import pandas
import pandas as pd
import os
import re
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//Python_Input")

# C&A - FM
FM_C_A = pd.read_csv('FM_C&A Instances Total Count trend (Weekly).csv')
print(FM_C_A.shape)
FM_C_A_Check = FM_C_A[FM_C_A['Comments'].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(FM_C_A_Check)
FM_C_A_Check.to_excel("FM_C_A_Check.xlsx")

# C&A - TM
TM_C_A = pd.read_csv('TM_C&A Instances Total Count trend (Weekly).csv')
print(TM_C_A.shape)
TM_C_A_Check = TM_C_A[TM_C_A['Comments'].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(TM_C_A_Check)
TM_C_A_Check.to_excel("TM_C_A_Check.xlsx")

# Missed Trade
Missed_Trade = pd.read_csv('FM_Missed Trade Instances (Weekly).csv')
print(Missed_Trade.shape)
Missed_Trade_Check = Missed_Trade[Missed_Trade["Supervisor\'s Remarks"].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(Missed_Trade_Check)
Missed_Trade_Check.to_excel("FM_Missed_Trade_Check.xlsx")

# Missed Trade
Missed_Trade = pd.read_csv('TM_Missed Trade Instances (Weekly).csv')
print(Missed_Trade.shape)
Missed_Trade_Check = Missed_Trade[Missed_Trade["Supervisor\'s Remarks"].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(Missed_Trade_Check)
Missed_Trade_Check.to_excel("TM_Missed_Trade_Check.xlsx")


# Market Excess
Market_Excess = pd.read_csv('FM_Market Excess Instances (Weekly).csv')
print(Market_Excess.shape)
Market_Excess_Check = Market_Excess[Market_Excess["FO Line Manager Comment"].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(Market_Excess_Check)
Market_Excess_Check.to_excel("FM_Market_Excess_Check.xlsx")

# Market Excess
Market_Excess = pd.read_csv('TM_Market Excess Instances (Weekly).csv')
print(Market_Excess.shape)
Market_Excess_Check = Market_Excess[Market_Excess["FO Line Manager Comment"].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(Market_Excess_Check)
Market_Excess_Check.to_excel("TM_Market_Excess_Check.xlsx")
    
# Credit Excess
Credit_Excess = pd.read_csv('FM_Credit Excess Instances (Weekly).csv')
print(Credit_Excess.shape)
Credit_Excess_Check = Credit_Excess[Credit_Excess["TCRM Group Remarks"].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(Credit_Excess_Check)
Credit_Excess_Check.to_excel("FM_Credit_Excess_Check.xlsx")

# Best Ex
Best_Ex_East = pd.ExcelFile('Consolidated COVID 19 Results - EAST.xlsx')
Best_Ex_East_Eod = pd.read_excel(Best_Ex_East, 'EOD Email Recap')
Best_Ex_East_Softphone = pd.read_excel(Best_Ex_East, 'Accurate Softphone Line')
Best_Ex_East_RR = pd.read_excel(Best_Ex_East, 'Recorded_Retrievable')

print(Best_Ex_East_Eod.shape)
print(Best_Ex_East_Softphone.shape)
print(Best_Ex_East_RR.shape)

Best_Ex_West = pd.ExcelFile('Consolidated COVID 19 Results - WEST.xlsx')
Best_Ex_West_Eod = pd.read_excel(Best_Ex_West, 'EOD Email Recap')
Best_Ex_West_Softphone = pd.read_excel(Best_Ex_West, 'Accurate Softphone Line')
Best_Ex_West_RR = pd.read_excel(Best_Ex_West, 'Recorded_Retrievable')

print(Best_Ex_West_Eod.shape)
print(Best_Ex_West_Softphone.shape)
print(Best_Ex_West_RR.shape)

AHA = pd.DataFrame(AHA)
AHA_Comm = AHA["Comments"]
AHA_Output = AHA_Comm.str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)
print(AHA_Output.shape)

Best_Ex_East_Eod = pd.DataFrame(Best_Ex_East_Eod)
Best_Ex_East_Eod_Comm = Best_Ex_East_Eod["EOD email summary"]
Best_Ex_East_Eod_Comm_Output = Best_Ex_East_Eod_Comm.str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)
Best_Ex_East_Softphone = pd.DataFrame(Best_Ex_East_Softphone)
Best_Ex_East_Softphone_Comm = Best_Ex_East_Softphone["Comments"]
Best_Ex_East_Softphone_Output = Best_Ex_East_Softphone_Comm.str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)
Best_Ex_East_RR = pd.DataFrame(Best_Ex_East_RR)
Best_Ex_East_RR_Comm = Best_Ex_East_RR["Comments"]
Best_Ex_East_RR_Output = Best_Ex_East_RR_Comm.str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)

print(Best_Ex_East_Eod_Comm_Output.shape)
print(Best_Ex_East_Softphone_Output.shape)
print(Best_Ex_East_RR_Output.shape)

Best_Ex_West_Eod = pd.DataFrame(Best_Ex_West_Eod)
Best_Ex_West_Eod_Comm = Best_Ex_West_Eod["Comments"]
Best_Ex_West_Eod_Comm_Output = Best_Ex_West_Eod_Comm.str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)
Best_Ex_West_Softphone = pd.DataFrame(Best_Ex_West_Softphone)
Best_Ex_West_Softphone_Comm = Best_Ex_West_Softphone["Comments"]
Best_Ex_West_Softphone_Output = Best_Ex_West_Softphone_Comm.str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)
Best_Ex_West_RR = pd.DataFrame(Best_Ex_West_RR)
Best_Ex_West_RR_Comm = Best_Ex_West_RR["Comments"]
Best_Ex_West_RR_Output = Best_Ex_West_RR_Comm.str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)

print(Best_Ex_West_Eod_Comm_Output.shape)
print(Best_Ex_West_Softphone_Output.shape)
print(Best_Ex_West_RR_Output.shape)

print("C_A_Output:", C_A_Output.unique())
print("Missed_Trade_Output:", Missed_Trade_Output.unique())
print("Market_Excess_Output:", Market_Excess_Output.unique())
print("Credit_Excess_Output:", Credit_Excess_Output.unique())
print("AHA_Output:", AHA_Output.unique())
print("Best_Ex_East_Eod_Comm_Output:", Best_Ex_East_Eod_Comm_Output.unique())
print("Best_Ex_East_Softphone_Output:", Best_Ex_East_Softphone_Output.unique())
print("Best_Ex_East_RR_Output:", Best_Ex_East_RR_Output.unique())
print("Best_Ex_West_Eod_Comm_Output:", Best_Ex_West_Eod_Comm_Output.unique())
print("Best_Ex_West_Softphone_Output:", Best_Ex_West_Softphone_Output.unique())
print("Best_Ex_West_RR_Output:", Best_Ex_West_RR_Output.unique())
print("Check data if the result shows True")

