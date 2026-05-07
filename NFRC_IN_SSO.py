# -*- coding: utf-8 -*-
"""
Created on Tue May  7 13:30:32 2024

@author: 1510806
"""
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

os.chdir('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//Dec - NFRC_Py//Nov - NFRC GBS INDIA SSO')

CST = pd.ExcelFile('Control Sample Test Details Report - November.xlsx')
CST_IN_Raw = pd.read_excel(CST, 'GBS IN')
CST_CN_Raw = pd.read_excel(CST, 'GBS CN')
print("\n Shape of whole CST_IN_Raw:", CST_IN_Raw.shape)
print("\n Shape of whole CST_CN_Raw:", CST_CN_Raw.shape)

CST_IN_Excep = CST_IN_Raw[CST_IN_Raw['Exceptions'] > 0]
CST_CN_Excep = CST_CN_Raw[CST_CN_Raw['Exceptions'] > 0]
print("\n Shape of whole CST_IN_Excep:", CST_IN_Excep.shape)
print("\n Shape of whole CST_CN_Excep:", CST_CN_Excep.shape)

CST_IN_Excep = CST_IN_Raw[CST_IN_Raw['Exceptions'] > 0]
CST_CN_Excep = CST_CN_Raw[CST_CN_Raw['Exceptions'] > 0]
print("\n Shape of whole CST_IN_Excep:", CST_IN_Excep.shape)
print("\n Shape of whole CST_CN_Excep:", CST_CN_Excep.shape)

print("\n")
print("No. of KCSA/CST checked")
print("No. of KCSA/CST checked - CST_IN_Raw: ", len(CST_IN_Raw))
print("No. of KCSA/CST checked - CST_CN_Raw: ", len(CST_CN_Raw))

print("\n")
print("Checks with exceptions")
print("No. of KCSA/CST checked - CST_IN_Excep: ", len(CST_IN_Excep))
print("No. of KCSA/CST checked - CST_CN_Excep: ", len(CST_CN_Excep))

print("\n")
print("Samples checked")
print("Samples checked – CST_IN_Raw: ", CST_IN_Raw['Sample Size'].sum())
print("Samples checked – CST_CN_Raw: ", CST_CN_Raw['Sample Size'].sum())
