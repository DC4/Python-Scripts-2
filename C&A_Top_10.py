# -*- coding: utf-8 -*-
"""
Created on Sat Jun 25 13:04:14 2022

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
import glob
 
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data/Python_Input")

# reading csv file
# pd.read_csv("W19_FM.csv")
# path = r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//2022.Jul Pack - Jun Data//Deck_Data' # use your path

#### FM ####

FM_Data = pd.read_csv("FM_C&A Instances Total Count trend (Weekly).csv")
FM_Data_subset = FM_Data[['Operation', 'Workflow Id']]
# Convert entire dataset to upper to address Operations lie "Cancel" "CANCEL" etc...
FM_Data_subset = FM_Data_subset.apply(lambda x: x.astype(str).str.upper())
FM_Data_subset_NoDups = FM_Data_subset.drop_duplicates(subset = ['Operation', 'Workflow Id'],  keep = 'last').reset_index(drop = True)

print("Length of FM_Data:")
print(len(FM_Data))
print("Length of FM_Data_subset:")
print(len(FM_Data_subset))
print("Length of FM_Data_subset_NoDups:")
print(len(FM_Data_subset_NoDups))

# Pivot FM
pivot_FM = pd.pivot_table(
    data=FM_Data_subset_NoDups,
    index='Operation',
    values='Workflow Id',
    aggfunc='count'
)
pivot_FM = pivot_FM.sort_values(by="Workflow Id", ascending=False)
pivot_FM.to_excel("pivot_FM.xlsx")


#### TM ####

TM_Data = pd.read_csv("TM_C&A Instances Total Count trend (Weekly).csv")
TM_Data_subset = TM_Data[['Operation', 'Workflow Id']]
# Convert entire dataset to upper to address Operations lie "Cancel" "CANCEL" etc...
TM_Data_subset = TM_Data_subset.apply(lambda x: x.astype(str).str.upper())

TM_Data_subset_NoDups = TM_Data_subset.drop_duplicates(subset = ['Operation', 'Workflow Id'],  keep = 'last').reset_index(drop = True)

print("Length of TM_Data:")
print(len(TM_Data))
print("Length of TM_Data_subset:")
print(len(TM_Data_subset))
print("Length of TM_Data_subset_NoDups:")
print(len(TM_Data_subset_NoDups))

# Pivot TM
pivot_TM = pd.pivot_table(
    data=TM_Data_subset_NoDups,
    index='Operation',
    values='Workflow Id',
    aggfunc='count'
)
pivot_TM = pivot_TM.sort_values(by="Workflow Id", ascending=False)
pivot_TM.to_excel("pivot_TM.xlsx")
