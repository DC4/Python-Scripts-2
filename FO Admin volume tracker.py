# -*- coding: utf-8 -*-
"""
Created on Thu Jan 12 17:09:36 2023

@author: 1510806
"""

#### FMSW Automation ####
# 5)	4th attachment : FO Admin volume tracker

print ("Hello")
import pandas as pd
import os
import datetime
from pandas.tseries.offsets import DateOffset

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//FMSW Automation")

FMSW_FO_Admin_Tracker = pd.read_excel('FMSW FO Admin Tracker v20221231.xlsx', sheetname = "Dec_Data of Volume & Time")

#  Add Months to Date
FMSW_FO_Admin_Tracker['Date'] = FMSW_FO_Admin_Tracker['Date'] + DateOffset(months=1)

#### Break by Week ####
# Original Week No.
FMSW_FO_Admin_Tracker['Week_No'] = FMSW_FO_Admin_Tracker['Date'].dt.week
# Unique Week No.
FMSW_FO_Admin_Tracker['Week_No'].unique()
# Week No. in the Month
FMSW_FO_Admin_Tracker['Week_No'] = FMSW_FO_Admin_Tracker['Week_No'].rank(method='dense', ascending=True)
# converting Float to Int
FMSW_FO_Admin_Tracker['Week_No'] = FMSW_FO_Admin_Tracker['Week_No'].astype(int)
# Appending "Week" to each entry
FMSW_FO_Admin_Tracker['Week_No'] = 'Week ' + FMSW_FO_Admin_Tracker['Week_No'].astype(str)
FMSW_FO_Admin_Tracker['Week_No']


FMSW_FO_Admin_Tracker.head()

FMSW_FO_Admin_Tracker.tail()