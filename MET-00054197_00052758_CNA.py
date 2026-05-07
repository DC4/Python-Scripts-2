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
Wrkflw_Data = pd.read_excel('Workflow_Ageing_Report_Jan-Nov.xlsx', sheet_name = "BP_WorkFlow_Report")
print(Wrkflw_Data)

# Converting to Datetime format
Wrkflw_Data["Workflow Initiated (UTC)"] = pd.to_datetime(Wrkflw_Data["Workflow Initiated (UTC)"])

# Current month
d = datetime.datetime.now()
print(d)
m = d.strftime("%m")
print(m)
m = pd.to_numeric(m, errors='coerce')
print(m)
#print(d.strftime("%m"))

# Logic-Initiated Date
Wrkflw_Data['Initiated Date'] =  pd.DatetimeIndex(Wrkflw_Data["Workflow Initiated (UTC)"]).month

# Declaring the new column names
Wrkflw_Data['UserTaggedAsOutStandingBankID'] = ''
Wrkflw_Data['UserTypeTagging'] = ''
Wrkflw_Data['UserCountryTagging'] = ''
Wrkflw_Data['CnAMetricUserCountry'] = ''
Wrkflw_Data['ReportableNot'] = ''
Wrkflw_Data['AgeingGrouping'] = ''
Wrkflw_Data['CnAMetricUserGrouping'] = ''
Wrkflw_Data['Status'] = ''

                                                      ##### UserTaggedAsOutStandingBankID #####
                                                        
                                                        
Wrkflw_Data1 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] == "Acknowledged") & (Wrkflw_Data['Workflow Pending With User'] != '')]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data1)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data1.index)
Wrkflw_Data1['UserTaggedAsOutStandingBankID'] = Wrkflw_Data1['Workflow Pending With User']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data1)

Wrkflw_Data2 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] == "Acknowledged") & (Wrkflw_Data['Workflow Pending With User'] == '')]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data2)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data2.index)
Wrkflw_Data2['UserTaggedAsOutStandingBankID'] = Wrkflw_Data2['Original Acknowledger Name']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data2)

Wrkflw_Data3 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] != "Acknowledged")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data3)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data3.index)
Wrkflw_Data3['UserTaggedAsOutStandingBankID'] = Wrkflw_Data3['Workflow Pending With User']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data3)


                                                                #####  UserTypeTagging #####


Wrkflw_Data4 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] == "Acknowledged") & (Wrkflw_Data['Workflow Pending With User'] != '')]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data4)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data4.index)
Wrkflw_Data4['UserTypeTagging'] = Wrkflw_Data4['Workflow Pending With User Type']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data4)

Wrkflw_Data5 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] == "Acknowledged") & (Wrkflw_Data['Workflow Pending With User'] == '')]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data5)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data5.index)
Wrkflw_Data5['UserTypeTagging'] = Wrkflw_Data5['Acknowledger Type']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data5)

Wrkflw_Data6 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] != "Acknowledged")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data6)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data6.index)
Wrkflw_Data6['UserTypeTagging'] = Wrkflw_Data6['Workflow Pending With User Type']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data6)


                                                            ##### UserCountryTagging #####
                                                                 
                                                            
Wrkflw_Data7 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] == "Acknowledged") & (Wrkflw_Data['Workflow Pending With User'] != '')]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data7)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data7.index)
Wrkflw_Data7['UserCountryTagging'] = Wrkflw_Data7['Workflow Pending With User Country']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data7)

Wrkflw_Data8 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] == "Acknowledged") & (Wrkflw_Data['Workflow Pending With User'] == '')]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data8)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data8.index)
Wrkflw_Data8['UserCountryTagging'] = Wrkflw_Data8['Original Acknowledger Country']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data8)

Wrkflw_Data9 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] != "Acknowledged")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data9)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data9.index)
Wrkflw_Data9['UserCountryTagging'] = Wrkflw_Data9['Workflow Pending With User Country']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data9)


                                                                ##### CnAMetricUserCountry #####

Wrkflw_Data['UserCountryTagging'] = Wrkflw_Data['UserCountryTagging'].fillna('none')
Wrkflw_Data['UserCountryTagging'] = Wrkflw_Data['UserCountryTagging'].replace('', 'none')
Wrkflw_Data['UserCountryTagging'].unique()
# Wrkflw_Data['UserCountryTagging'] = Wrkflw_Data['UserCountryTagging'].fillna('')
# Wrkflw_Data['UserCountryTagging'] = Wrkflw_Data['UserCountryTagging'].fillna(0)
# Wrkflw_Data['UserCountryTagging'].unique()
# Wrkflw_Data[Wrkflw_Data['UserCountryTagging'] == '']
# Wrkflw_Data['UserCountryTagging'].replace('nan', '')
# Wrkflw_Data['UserCountryTagging'].unique()
# Wrkflw_Data['UserCountryTagging'].isnull().values.any()
Wrkflw_Data10 = Wrkflw_Data[Wrkflw_Data['UserCountryTagging'] == 'none']
# Wrkflw_Data10 = Wrkflw_Data[(Wrkflw_Data['UserCountryTagging'] == '') & (Wrkflw_Data['UserCountryTagging'] == "none")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data10)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data10.index)
Wrkflw_Data10['CnAMetricUserCountry'] = "Singapore"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data10)

Wrkflw_Data11 = Wrkflw_Data[(Wrkflw_Data['UserCountryTagging'] != 'none')]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data11)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data11.index)
Wrkflw_Data11['CnAMetricUserCountry'] = Wrkflw_Data11['UserCountryTagging']
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data11)


                                                                    ##### ReportableNot #####
                                                            

Wrkflw_Data12 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] == "Recalled")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data12)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data12.index)
Wrkflw_Data12['ReportableNot'] = "NonReportable"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data12)

Wrkflw_Data13 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] != "Acknowledged") | (Wrkflw_Data['Workflow Event Status'] != "Recalled")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data13)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data13.index)
Wrkflw_Data13['ReportableNot'] = "Reportable"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data13)

Wrkflw_Data14 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] == "Acknowledged") & (Wrkflw_Data['Initiated Date'] == m-1)]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data14)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data14.index)
Wrkflw_Data14['ReportableNot'] = "Reportable"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data14)

# Wrkflw_Data15 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] != "Recalled")]
# # Remove the subset from main dataset
# # Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data15)].dropna(how = 'all')
# Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data15.index)
# Wrkflw_Data15['ReportableNot'] = "Reportable"
# # Appending the subset with needed amendments
# Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data15)


                                                                ##### AgeingGrouping #####

Wrkflw_Data['Workflow Ageing'] = Wrkflw_Data['Workflow Ageing'].astype(int)

Wrkflw_Data16 = Wrkflw_Data[(Wrkflw_Data['Workflow Ageing'] < 6)]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data16)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data16.index)
Wrkflw_Data16['AgeingGrouping'] = "Not Late Workflow"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data16)

Wrkflw_Data17 = Wrkflw_Data[(Wrkflw_Data['Workflow Ageing'] >= 6) & (Wrkflw_Data['Workflow Ageing'] < 16)]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data17)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data17.index)
Wrkflw_Data17['AgeingGrouping'] = "Late Workflow:6-15 days"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data17)

Wrkflw_Data18 = Wrkflw_Data[(Wrkflw_Data['Workflow Ageing'] >= 16) & (Wrkflw_Data['Workflow Ageing'] < 31)]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data18)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data18.index)
Wrkflw_Data18['AgeingGrouping'] = "Late Workflow:16-30 days"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data18)

Wrkflw_Data19 = Wrkflw_Data[(Wrkflw_Data['Workflow Ageing'] >= 31)]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data19)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data19.index)
Wrkflw_Data19['AgeingGrouping'] = "Late Workflow:>30 days"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data19)

# Wrkflw_Data20 = Wrkflw_Data[(Wrkflw_Data['Workflow Ageing'] > 6)]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data20)].dropna(how = 'all')
# Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data20.index)
# Wrkflw_Data20['AgeingGrouping'] = "No Grouping"
# Appending the subset with needed amendments
# Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data20)

ss = Wrkflw_Data[(Wrkflw_Data['CnAMetricUserCountry'] == "Singapore")]
ss.to_excel("Wrkflw_Data_TempSG.xlsx", index = False)

                                                            ##### CnAMetricUserGrouping #####
                                                            
                                                            
Wrkflw_Data21 = Wrkflw_Data[(Wrkflw_Data['UserTypeTagging'] == "FOADMINUSER")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data21)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data21.index)
Wrkflw_Data21['CnAMetricUserGrouping'] = "FMSW"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data21)
                                                       
Wrkflw_Data22_1 = Wrkflw_Data[(Wrkflw_Data['UserTypeTagging'] == "PCUSER")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data22_1)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data22_1.index)
Wrkflw_Data22_1['CnAMetricUserGrouping'] = "MO"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data22_1)

Wrkflw_Data22_2 = Wrkflw_Data[(Wrkflw_Data['UserTypeTagging'] == "MOUSER")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data22_2)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data22_2.index)
Wrkflw_Data22_2['CnAMetricUserGrouping'] = "MO"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data22_2)

Wrkflw_Data22_3 = Wrkflw_Data[(Wrkflw_Data['UserTypeTagging'] == "OTHERUSER")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data22_3)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data22_3.index)
Wrkflw_Data22_3['CnAMetricUserGrouping'] = "MO"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data22_3)

# Wrkflw_Data22 = Wrkflw_Data[((Wrkflw_Data['UserTypeTagging'] != "FOADMINUSER") & ((Wrkflw_Data['UserTypeTagging'] == "PCUSER") | (Wrkflw_Data['UserTypeTagging'] == "MOUSER") | (Wrkflw_Data['UserTypeTagging'] == "OTHERUSER")))]
# # Remove the subset from main dataset
# # Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data22)].dropna(how = 'all')
# Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data22.index)
# Wrkflw_Data22['CnAMetricUserGrouping'] = "MO"
# # Appending the subset with needed amendments
# Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data22)

Wrkflw_Data23 = Wrkflw_Data[(Wrkflw_Data['UserTypeTagging'] == "OPSRISK")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data23)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data23.index)
Wrkflw_Data23['CnAMetricUserGrouping'] = "OPSRISK"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data23)

# Wrkflw_Data23 = Wrkflw_Data[((Wrkflw_Data['UserTypeTagging'] == "OPSRISK") & ((Wrkflw_Data['UserTypeTagging'] != "FOADMINUSER") | (Wrkflw_Data['UserTypeTagging'] != "PCUSER") | (Wrkflw_Data['UserTypeTagging'] != "MOUSER") | (Wrkflw_Data['UserTypeTagging'] != "OTHERUSER")))]
# # Remove the subset from main dataset
# # Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data23)].dropna(how = 'all')
# Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data23.index)
# Wrkflw_Data23['CnAMetricUserGrouping'] = "OPSRISK"
# # Appending the subset with needed amendments
# Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data23)

values_list = ['FOADMINUSER', 'PCUSER', 'MOUSER', 'OTHERUSER', 'OPSRISK']
Wrkflw_Data24 = Wrkflw_Data[~Wrkflw_Data['UserTypeTagging'].isin(values_list)]
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data24.index)
Wrkflw_Data24['CnAMetricUserGrouping'] = "FO"
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data24)

# Wrkflw_Data24 = Wrkflw_Data[((Wrkflw_Data['UserTypeTagging'] != "OPSRISK") & ((Wrkflw_Data['UserTypeTagging'] != "FOADMINUSER") | (Wrkflw_Data['UserTypeTagging'] != "PCUSER") | (Wrkflw_Data['UserTypeTagging'] != "MOUSER") | (Wrkflw_Data['UserTypeTagging'] != "OTHERUSER")))]
# # Remove the subset from main dataset
# # Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data24)].dropna(how = 'all')
# Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data24.index)
# Wrkflw_Data24['CnAMetricUserGrouping'] = "FO"
# # Appending the subset with needed amendments
# Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data24)

                                                                  ##### Logic-Status #####

Wrkflw_Data25 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] == "Acknowledged")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data25)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data25.index)
Wrkflw_Data25['Status'] = "Closed"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data25)

Wrkflw_Data26 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] != "Acknowledged") | (Wrkflw_Data['Workflow Event Status'] == "Recalled")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data26)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data26.index)
Wrkflw_Data26['Status'] = "Recalled"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data26)

Wrkflw_Data27 = Wrkflw_Data[(Wrkflw_Data['Workflow Event Status'] != "Acknowledged") | (Wrkflw_Data['Workflow Event Status'] != "Recalled")]
# Remove the subset from main dataset
# Wrkflw_Data = Wrkflw_Data[~Wrkflw_Data.isin(Wrkflw_Data27)].dropna(how = 'all')
Wrkflw_Data = Wrkflw_Data.drop(Wrkflw_Data27.index)
Wrkflw_Data27['Status'] = "Open"
# Appending the subset with needed amendments
Wrkflw_Data = Wrkflw_Data.append(Wrkflw_Data27)


# Pivoting  the data
# Pivot_Summary = pd.pivot_table(Wrkflw_Data, index = ["CnAMetricUserCountry", "AgeingGrouping", "CnAMetricUserGrouping", "Status"],  values = ["Workflow Id"], aggfunc=[np.sum,len]).reset_index()
Pivot_Summary = Wrkflw_Data.pivot_table(values=["Workflow Id"], index=["CnAMetricUserCountry", "AgeingGrouping", "CnAMetricUserGrouping", "Status", "Business Group"], aggfunc=lambda x: len(x.unique())).reset_index()
Pivot_Summary.columns = [''] * len(Pivot_Summary.columns)
Pivot_Summary.columns = ['CnAMetricUserCountry', 'AgeingGrouping', 'CnAMetricUserGrouping', 'Status', 'Business Group', 'Distinct Count of Workflow Id']
# Pivot_Summary = Pivot_Summary[['CnAMetricUserCountry', 'AgeingGrouping', 'CnAMetricUserGrouping', 'Status', 'Distinct Count of Workflow Id']]
print(Pivot_Summary)

# Pivot Sub Total
Pivot_Summary1 = pd.pivot_table(Wrkflw_Data, index = ["CnAMetricUserCountry", "AgeingGrouping", "CnAMetricUserGrouping", "Status", "Business Group"],  values = ["Workflow Id"], aggfunc=lambda x: len(x.unique()))
Pivot_Sub_Total_Summary = Pivot_Summary1.groupby(level='CnAMetricUserCountry').sum().reset_index()

# Output - Summary - CNA Late Supervisory Signoff - 2023.03 (working)
Wrkflw_Data.to_excel("C&A_Summary.xlsx", index=False)
Pivot_Summary.to_excel("C&A_Pivot.xlsx", index=False)
Pivot_Sub_Total_Summary.to_excel("C&A_Pivot_Sub_Total.xlsx", index=False)








