# -*- coding: utf-8 -*-
"""
Created on Wed Jun 14 13:29:34 2023

@author: 1510806
"""
# -*- coding: utf-8 -*-
"""
Created on Fri Jun  9 18:34:44 2023

@author: 1510806
"""
# -*- coding: utf-8 -*-
"""
Created on Fri Jun  9 16:45:20 2023

@author: 1510806
"""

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
import selenium
import numpy as np
import pandas as pd
from tkinter import Tk
from tkinter import filedialog
import os as os
import datetime
import zipfile
import pandas as pd
import glob

# os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001")

                                                        ##### MET-00057001 #####
 
# read the dataset using the compression zip
# df = pd.read_csv('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001//April 2023')
# Read the data
path = r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001//April 2023' # use your path
all_files = glob.glob(os.path.join(path, "*.csv"))
df_001 = pd.concat((pd.read_csv(f) for f in all_files), ignore_index=True)
print(df_001)

# display dataset
print(df_001.head())

# Filter for notional amount > 500 Million
df1 = df_001[df_001['NOTIONALUSD'] > 500]

# Write output
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001")
df1.to_excel("Output_001.xlsx", index=False)

                                                        ##### MET-00057080 #####
 
# read the dataset using the compression zip
# df = pd.read_csv('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001//April 2023')
# Read the data
path = r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001//MET-00057080' # use your path
all_files = glob.glob(os.path.join(path, "*.xlsx"))
df_080 = pd.concat((pd.read_excel(f, sheet_name = 'BP_WorkFlow_Report') for f in all_files), ignore_index=True)
print(df_080)

# display dataset
print(df_080.head())

# Filter for notional amount > 500 Million
# To add additional strings as required for filtering
print("To add additional strings as required for filtering in the 'searchfor' list")
searchfor = ['Static data issue','Incorrect tagging of accounts']
df2 = df_080[df_080['Prev Actor Comments'].str.contains(('|'.join(searchfor)), na=False, case=False)]
df2

# Write output
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00057080&MET-00057001")
df2.to_excel("Output_080.xlsx", index=False)





