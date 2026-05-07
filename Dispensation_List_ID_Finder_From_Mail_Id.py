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
# Data set should have Column like "Name" column from Dispensation_List in BJ Tracker. Copy Names from Group DL "FM BMT" and paste as a column with transpose
# Testing results -> C:\Users\1510806\OneDrive - Standard Chartered Bank\Desktop\CCG\DC_A3_TESTING\Blue Jeans - Testing\Dispensation_List_Testing
df1 = pd.read_excel('Group_DL_Names.xlsx')
# df1 = df1[df1['EOD Defect Count'] > 0]

unique_Names = df1['Names'].astype(str)

#for each in unique_Names:
#    print (each)
    
# Getting Outlook details:
    
import win32com.client

for i in range(len(unique_Names)):
    # print (unique_Names[i])
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    gal = outlook.Session.GetGlobalAddressList()
    entries = gal.AddressEntries
    recipient = outlook.CreateRecipient(unique_Names[i])
    user = recipient.AddressEntry.GetExchangeUser()
    # print("User Name:", user.Alias)
    print(user.Alias)
