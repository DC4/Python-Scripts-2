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

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00054197_00052758")

                                            ##### MET-00054160 #####
# Fetching raw data
Wrkflw_Outstanding = pd.read_excel('Outstanding BPWorkFlowReport_2023-05-15 07_33_02.767.xlsx', sheet_name = "BP_WorkFlow_Report")
print(Wrkflw_Outstanding)

# Outstanding Workflows
# Fetching needed columns from the dataset
Outstanding = Wrkflw_Outstanding[['Workflow ID', 'Trader PSID-Name', 'Trader\'s Country', 'Workflow Status', 'Workflow Initiated (UTC)']]
# Fetching raw data
CNA_Data = pd.read_excel('Summary - CNA Late Supervisory Signoff - 2023.03 (working).xlsx', sheet_name = "BP_WorkFlow_Report")
print(CNA_Data)
BG_Data = CNA_Data[['Workflow Id','Business Group']]
BG_Pivot = pd.merge(Outstanding['Workflow ID'], 
                      BG_Data[['Workflow Id','Business Group']], 
                      left_on='Workflow ID', right_on='Workflow Id',
                      how ='left')
Outstanding['FM / TM'] = BG_Pivot['Business Group']
# Writing output
Outstanding.to_excel("Outstanding Workflows.xlsx", index=False)
# Pivot of Country Count
Pivot_Summary = pd.pivot_table(Outstanding, index = ["Trader\'s Country"],  values = ["Workflow Status"], aggfunc=[np.sum,len]).reset_index()
# Remove existing columns names
Pivot_Summary.columns = [''] * len(Pivot_Summary.columns)
# Rename columns in Pivot_Summary
Pivot_Summary.columns = ['Trader\'s Country', 'Workflow Status', 'Count of Workflow Status']
Pivot_Summary
# Writing output
Pivot_Summary.to_excel("Pivot of Country Count.xlsx", index=False)

# Pivot_Summary = pd.pivot_table(Outstanding, index = ["Trader\'s Country"],  values = ["Workflow Status"], aggfunc=lambda x: len(x.unique()))
# Pivot_Summary

# Pivot_Summary = Outstanding.pivot_table(index = ["Trader\'s Country"], values=["Workflow Status"],  aggfunc=lambda x: len(x.unique())).reset_index()
# Pivot_Summary

# Pivot_Summary = pd.pivot_table(Outstanding, index = ["Trader\'s Country"],  values = ["Workflow Status"], aggfunc=[np.sum,len]).reset_index()
# Pivot_Summary



