# -*- coding: utf-8 -*-
"""
Created on Sat Jun 24 21:02:39 2023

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
# import selenium
import numpy as np
import pandas as pd
from tkinter import Tk
from tkinter import filedialog
import os as os
import difflib

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00003913")


                                                    ############# Appending Ops Comments  ##############

# Fetching the data for the needed months
Apr_Data = pd.read_excel('TPP MI GBS MY Countries Apr 23 (Ops comments).xlsx', sheet_name = "Missed TPP Flag (Apr)")
May_Data = pd.read_excel('TPP MI GBS MY Countries May 23 (Ops comments).xlsx', sheet_name = "Missed TPP Flag (May)")
Jun_Data = pd.read_excel('TPP MI GBS MY Countries Jun 23 (Ops comments).xlsx', sheet_name = "Missed TPP Flag (Jun)")

# Segregating the needed columns
Apr = Apr_Data[['16 Beneficiary Full Name', 'Repeated beneficiary name', 'Reasons']]
May = May_Data[['16 Beneficiary Full Name', 'Repeated beneficiary name', 'Reasons']]
Jun = Jun_Data[['16 Beneficiary Full Name', 'Repeated beneficiary name', 'Reasons']]

# Appending to final dataset
Ops = pd.DataFrame()
Ops = Ops.append(Apr)
Ops = Ops.append(May)
Ops = Ops.append(Jun)

# Drop Dupliacates
Final_Ops = Ops
# Filter for Reasons column not blank
Final_Ops = Final_Ops[~Final_Ops['Reasons'].isnull()]
Final_Ops = Final_Ops.drop_duplicates()
Final_Ops.to_excel("Final_Ops.xlsx", index = False)

