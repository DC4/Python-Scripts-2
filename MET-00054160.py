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

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00054160")

                                                    ##### MET-00054160 #####
# Fetching raw data

Wrkflw_Data = pd.read_excel('MET-00054160.xlsx', sheet_name = "BP_WorkFlow_Report")
print(Wrkflw_Data)

# Filter for Reviewed & Closed
df1 = Wrkflw_Data[(Wrkflw_Data['Workflow Status'] == 'Reviewed & Closed')]
print(df1)

# Filter for UT / UO Determination
df2 = df1[(df1['UT / UO Determination'] == 'Unauthorised Operational')]
print(df2)

# Filtered data output
df2.to_excel(r'Filtered_UK_Stays.xlsx', index = False)

# Pivoting  the data
Pivot_UK_Stays = pd.pivot_table(df2, index = ["FO Staff Responsible's Country", "FO Staff Responsible", "UT / UO Determination","Workflow Status"],  values = ["Workflow ID"], aggfunc=[np.mean,len])
print(Pivot_UK_Stays)

# Writing Output to Excel the unique PSIDs
Pivot_UK_Stays.to_excel(r'Pivot_UK_Stays.xlsx')