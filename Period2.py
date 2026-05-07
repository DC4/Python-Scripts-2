# -*- coding: utf-8 -*-
"""
Created on Sat Jun 25 14:35:53 2022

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
from datetime import date
import numpy as np
from datetime import datetime, timedelta
from pandas.tseries.offsets import *

####################################################################################################

print("EAST File Workings")
print("Change the path in os.chdir for the latest folder reference")
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//2022.Jun Pack - May Data//Raw Data")

#### EAST ####
#### EAST_EOD_Email_Recap ####
EAST_EOD_Email_Recap = pd.read_excel('Consolidated COVID 19 Results - EAST.xlsx', sheetname="EOD Email Recap")
# Find Sunday and replace
date = EAST_EOD_Email_Recap['Date']
EAST_EOD_Email_Recap['Day_Of_Week'] = date.dt.dayofweek.fillna(0.0).astype(int)
# Creating the Column initially:
EAST_EOD_Email_Recap['Period_2_New'] = EAST_EOD_Email_Recap['Date'] + Week(weekday=4)
# Check for Friday's and other days:
for i in range(len(EAST_EOD_Email_Recap)):
    if(EAST_EOD_Email_Recap['Day_Of_Week'].iloc[i] == 4):
        EAST_EOD_Email_Recap['Period_2_New'].iloc[i] = EAST_EOD_Email_Recap['Date'].iloc[i]
    else:
        EAST_EOD_Email_Recap['Period_2_New'].iloc[i] = EAST_EOD_Email_Recap['Date'].iloc[i] + Week(weekday=4)
    
date1 = EAST_EOD_Email_Recap['Period_2_New']

# This should be all 4 as 4 indicated Friday's only - if 0 leave it as those are NAs
EAST_EOD_Email_Recap['Period_2_New_Day_Check'] = date1.dt.dayofweek.fillna(0.0).astype(int)
print(EAST_EOD_Email_Recap['Period_2_New_Day_Check'] .unique())

# Reorder the column names
EAST_EOD_Email_Recap['Region'] = "EAST"
EAST_EOD_Email_Recap['Test'] = "FALSE"
EAST_EOD_Email_Recap = EAST_EOD_Email_Recap[['Period', 'Period_2_New', 'Bank ID', 'Name', 'Country', 'Role', 'Product Desk', 'Day', 'Date', 'Population ', 'Sample', 'Defect count', 'EOD email summary', 'Region', 'Test']]

# Output the data
EAST_EOD_Email_Recap.to_excel("EAST_EOD_Email_Recap.xlsx")


####################################################################################################

print("EAST File Workings")
print("Change the path in os.chdir for the latest folder reference")
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//2022.Jun Pack - May Data//Raw Data")

#### EAST ####
#### Recorded_Retrievable ####
EAST_Recorded_Retrievable = pd.read_excel('Consolidated COVID 19 Results - EAST.xlsx', sheetname="Recorded_Retrievable")
# Find Sunday and replace
date = EAST_Recorded_Retrievable['Date']
EAST_Recorded_Retrievable['Day_Of_Week'] = date.dt.dayofweek.fillna(0.0).astype(int)
# Creating the Column initially:`
EAST_Recorded_Retrievable['Period_2_New'] = EAST_Recorded_Retrievable['Date'] + Week(weekday=4.0)

# Check for Friday's and other days:
for i in range(len(EAST_Recorded_Retrievable)):
    if(EAST_Recorded_Retrievable['Day_Of_Week'].iloc[i] == 4.0):
        EAST_Recorded_Retrievable['Period_2_New'].iloc[i] = EAST_Recorded_Retrievable['Date'].iloc[i]
    else:
        EAST_Recorded_Retrievable['Period_2_New'].iloc[i] = EAST_Recorded_Retrievable['Date'].iloc[i] + Week(weekday=4.0)
    
date1 = EAST_Recorded_Retrievable['Period_2_New']
# This should be all 4 as 4 indicated Friday's only - if 0 leave it as those are NAs
EAST_Recorded_Retrievable['Period_2_New_Day_Check'] = date1.dt.dayofweek.fillna(0.0).astype(int)
print(EAST_Recorded_Retrievable['Period_2_New_Day_Check'] .unique())

# Reorder the column names
EAST_Recorded_Retrievable['Region'] = "EAST"
EAST_Recorded_Retrievable['Test'] = "FALSE"
EAST_Recorded_Retrievable = EAST_Recorded_Retrievable[['Period', 'Period_2_New', 'Bank ID', 'Name', 'Country', 'Role', 'Product Desk', 'Supervisor', 'Supervisor Country', 'Date', 'Population', 'Sample', 'Defect Count', 'Comments', 'Remediation (if applicable)', 'Region', 'Test']]

# Output the data
EAST_Recorded_Retrievable.to_excel("EAST_Recorded_Retrievable.xlsx")

####################################################################################################

print("For WEST file the Date column from Nikita file can directly be renamed to Period2")
#print("Change the path in os.chdir for the latest folder reference")
#os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//2022.Jun Pack - May Data//Raw Data//East_West_Files")
#
##### WEST ####
##### WEST_EOD_Email_Recap ####
#WEST_EOD_Email_Recap = pd.read_excel('Covid 19 results West-2022.xlsx', sheetname="Eod Recap")
#date = WEST_EOD_Email_Recap['Date']
#date=  pd.to_datetime(WEST_EOD_Email_Recap['Date'], errors="coerce", dayfirst=True)
#WEST_EOD_Email_Recap['Date'] =  pd.to_datetime(WEST_EOD_Email_Recap['Date'], errors="coerce", dayfirst=True)
#WEST_EOD_Email_Recap['Day_Of_Week'] = date.dt.dayofweek.fillna(0.0).astype(int)
## Creating the Column initially:
#WEST_EOD_Email_Recap['Period_2_New'] = WEST_EOD_Email_Recap['Date'] + Week(weekday=4)
## Check for Friday's and other days:
#for i in range(len(WEST_EOD_Email_Recap)):
#    if(WEST_EOD_Email_Recap['Day_Of_Week'].iloc[i] == 4):
#        WEST_EOD_Email_Recap['Period_2_New'].iloc[i] = WEST_EOD_Email_Recap['Date'].iloc[i]
#    else:
#        WEST_EOD_Email_Recap['Period_2_New'].iloc[i] = WEST_EOD_Email_Recap['Date'].iloc[i] + Week(weekday=4)
#    
#date1 = WEST_EOD_Email_Recap['Period_2_New']
## This should be all 4 as 4 indicated Friday's only - if 0 leave it as those are NAs
#WEST_EOD_Email_Recap['Period_2_New_Day_Check'] = date1.dt.dayofweek.fillna(0.0).astype(int)
#print(WEST_EOD_Email_Recap['Period_2_New_Day_Check'] .unique())
#
## Finding Week number:
#WEST_EOD_Email_Recap['Week_Number'] = WEST_EOD_Email_Recap['Period_2_New'].dt.week.fillna(0.0).astype(int)
#
##### Cleaning & WeekNum ####
## Trimming white spaces
#WEST_EOD_Email_Recap['Bank ID'] = WEST_EOD_Email_Recap['Bank ID'].fillna(0.0).astype(int)
#WEST_EOD_Email_Recap['Bank ID'] = WEST_EOD_Email_Recap['Bank ID'].apply(lambda x: int(x))
#WEST_EOD_Email_Recap['Period_2_New'] = WEST_EOD_Email_Recap['Period_2_New'].apply(lambda x: str(x))
#WEST_EOD_Email_Recap['Week_Number'] = WEST_EOD_Email_Recap['Week_Number'].apply(lambda x: int(x))
#WEST_EOD_Email_Recap['Country'] = WEST_EOD_Email_Recap['Country'].str.strip()
#WEST_EOD_Email_Recap['Period_2_New'] = WEST_EOD_Email_Recap['Period_2_New'].str.strip()
#
## Forming the columns by concatenating
#WEST_EOD_Email_Recap['Period_2_New'] =  pd.to_datetime(WEST_EOD_Email_Recap['Period_2_New'], errors="coerce", dayfirst=True)
#WEST_EOD_Email_Recap['Cleaning'] = WEST_EOD_Email_Recap['Bank ID'].astype(str) + WEST_EOD_Email_Recap['Period_2_New'].astype(str)
#WEST_EOD_Email_Recap['WeekNum'] = WEST_EOD_Email_Recap['Week_Number'].astype(str) + WEST_EOD_Email_Recap['Country'].astype(str)
#
## Reorder the column names
#WEST_EOD_Email_Recap['WEST Query'] = ""
#WEST_EOD_Email_Recap['Remediaiton'] = ""
#WEST_EOD_Email_Recap['Region'] = "WEST"
#WEST_EOD_Email_Recap = WEST_EOD_Email_Recap[['Bank ID', 'Name', 'Country', 'Role', 'Product Desk', 'Supervisor', 'Supervisor Country', 'Period_2_New', 'Population', 'Sample', 'Defect Count', 'Comments', 'WEST Query', 'Remediaiton', 'Cleaning', 'Region', 'WeekNum']]
#
## Output the data
#WEST_EOD_Email_Recap.to_excel("WEST_EOD_Email_Recap.xlsx")



####################################################################################################
#
#print("WEST File Workings")
#print("Change the path in os.chdir for the latest folder reference")
#os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//2022.Jun Pack - May Data//Raw Data//East_West_Files")
#
##### WEST ####
##### Recorded_Retrievable ####
#WEST_Recorded_Retrievable = pd.read_excel('Covid 19 results West-2022.xlsx', sheetname="Recorded_Retrievable")
## Find Sunday and replace
#date = WEST_Recorded_Retrievable['Date']
#date=  pd.to_datetime(WEST_Recorded_Retrievable['Date'], errors="coerce", dayfirst=True)
#WEST_Recorded_Retrievable['Date'] =  pd.to_datetime(WEST_Recorded_Retrievable['Date'], errors="coerce", dayfirst=True)
#WEST_Recorded_Retrievable['Day_Of_Week'] = date.dt.dayofweek.fillna(0.0).astype(int)
## Creating the Column initially:`
#WEST_Recorded_Retrievable['Period_2_New'] = WEST_Recorded_Retrievable['Date'] + Week(weekday=4)
#
## Check for Friday's and other days:
#for i in range(len(WEST_Recorded_Retrievable)):
#    if(WEST_Recorded_Retrievable['Day_Of_Week'].iloc[i] == 4):
#        WEST_Recorded_Retrievable['Period_2_New'].iloc[i] = WEST_Recorded_Retrievable['Date'].iloc[i]
#    else:
#        WEST_Recorded_Retrievable['Period_2_New'].iloc[i] = WEST_Recorded_Retrievable['Date'].iloc[i] + Week(weekday=4)
#    
#date1 = WEST_Recorded_Retrievable['Period_2_New']
## This should be all 4 as 4 indicated Friday's only - if 0 leave it as those are NAs
#WEST_Recorded_Retrievable['Period_2_New_Day_Check'] = date1.dt.dayofweek.fillna(0.0).astype(int)
#print(WEST_Recorded_Retrievable['Period_2_New_Day_Check'] .unique())
#
## Finding Week number:
#WEST_Recorded_Retrievable['Week_Number'] = WEST_Recorded_Retrievable['Period_2_New'].dt.week.fillna(0.0).astype(int)
#
##### Cleaning & WeekNum ####
## Trimming white spaces
#WEST_Recorded_Retrievable['Bank ID'] = WEST_Recorded_Retrievable['Bank ID'].apply(lambda x: int(x))
#WEST_Recorded_Retrievable['Period_2_New'] = WEST_Recorded_Retrievable['Period_2_New'].apply(lambda x: str(x))
#WEST_Recorded_Retrievable['Week_Number'] = WEST_Recorded_Retrievable['Week_Number'].apply(lambda x: int(x))
#WEST_Recorded_Retrievable['Country'] = WEST_Recorded_Retrievable['Country'].str.strip()
#WEST_Recorded_Retrievable['Period_2_New'] = WEST_Recorded_Retrievable['Period_2_New'].str.strip()
#
## Forming the columns by concatenating
#WEST_Recorded_Retrievable['Period_2_New'] =  pd.to_datetime(WEST_Recorded_Retrievable['Period_2_New'], errors="coerce", dayfirst=True)
#WEST_Recorded_Retrievable['Cleaning'] = WEST_Recorded_Retrievable['Bank ID'].astype(str) + WEST_Recorded_Retrievable['Period_2_New'].astype(str)
#WEST_Recorded_Retrievable['WeekNum'] = WEST_Recorded_Retrievable['Week_Number'].astype(str) + WEST_Recorded_Retrievable['Country'].astype(str)
#
## Reorder the column names
#WEST_Recorded_Retrievable['WEST Query'] = ""
#WEST_Recorded_Retrievable['Remediation'] = ""
#WEST_Recorded_Retrievable['Region'] = "WEST"
#WEST_Recorded_Retrievable = WEST_Recorded_Retrievable[['Date', 'Bank ID', 'Name', 'Country', 'Role', 'Product Desk', 'Supervisor Name', 'Supervisor Country', 'Period_2_New', 'Population', 'Sample', 'Defect Count', 'Comments', 'WEST Query', 'Remediation', 'Cleaning', 'Region', 'WeekNum']]
#
## Output the data
#WEST_Recorded_Retrievable.to_excel("WEST_Recorded_Retrievable.xlsx")
#
#print("Change the path in os.chdir for the latest folder reference")






