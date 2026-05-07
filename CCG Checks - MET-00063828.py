# -*- coding: utf-8 -*-
"""
Created on Tue May 23 00:24:17 2023

@author: 1663801
"""

import selenium
import numpy as np
import pandas as pd
from tkinter import Tk
from tkinter import filedialog
import os as os

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00063828")

root=Tk()
root.title('EUC')
root.withdraw()
root.attributes('-topmost',True)
#Specify folder where files are saved
path=filedialog.askdirectory(title='Select Folder')

                                                ##### ISDA raw data ####
# Fetching the raw data                                              
file=path+"/"+"2023.04 MET-00054159 MET-00063828 ISDA  Margin reform ageing and false positives.xlsx"
data_ISDA=pd.read_excel(file, sheet_name = "ISDA raw data")
# Filter for Workflow Closed date, for M-1.
# Convert the date to datetime64
# data['Workflow Closed (UTC)'] = pd.to_datetime(data['Workflow Closed (UTC)'], format='%Y-%m-%d')
# data['Workflow Closed (UTC)'] = pd.to_datetime(data['Workflow Closed (UTC)'], format='%d %m %Y::%H:%M:%S')
data_ISDA['Workflow Closed (UTC)'] = pd.to_datetime(data_ISDA['Workflow Closed (UTC)'])
# Filter data between two dates
filtered_ISDA = data_ISDA.loc[(data_ISDA['Workflow Closed (UTC)'] >= '2023-05-01') & (data_ISDA['Workflow Closed (UTC)'] <= '2023-05-31')]
# Filtered Dataframe
print(filtered_ISDA)
# Date in Filtered Dataframe
print(filtered_ISDA['Workflow Closed (UTC)'])

# Filtering for ['Workflow Status'] =='Recalled & Closed'
# df1=data[(data['Population']=='Recalled & Closed')&(data['Response Value'] =="Recalled & Closed")&(data['Workflow Status'] =='Recalled & Closed')&(data['Reason Code'] !='Out of scope')]
Final_ISDA=filtered_ISDA[(filtered_ISDA['Workflow Status'] =='Recalled & Closed')]
print(Final_ISDA)

# Writing the output to an excel
Final_ISDA.to_excel(r'MET-00063828_ISDA.xlsx',index=False)


                                               ##### Margin reform raw data ####
# Fetching the raw data                                              
file=path+"/"+"2023.04 MET-00054159 MET-00063828 ISDA  Margin reform ageing and false positives.xlsx"
data_Margin=pd.read_excel(file, sheet_name = "Margin reform raw data")
# Filter for Workflow Closed date, for M-1.
# Convert the date to datetime64
# data['Workflow Closed (UTC)'] = pd.to_datetime(data['Workflow Closed (UTC)'], format='%Y-%m-%d')
# data['Workflow Closed (UTC)'] = pd.to_datetime(data['Workflow Closed (UTC)'], format='%d %m %Y::%H:%M:%S')
data_Margin['Workflow Closed (UTC)'] = pd.to_datetime(data_Margin['Workflow Closed (UTC)'])
# Filter data between two dates
filtered_Margin = data_Margin.loc[(data_Margin['Workflow Closed (UTC)'] >= '2023-04-01') & (data_Margin['Workflow Closed (UTC)'] <= '2023-05-31')]
# Filtered Dataframe
print(filtered_Margin)
# Date in Filtered Dataframe
print(filtered_Margin['Workflow Closed (UTC)'])

# Filtering for ['Workflow Status'] =='Recalled & Closed'
# df1=data[(data['Population']=='Recalled & Closed')&(data['Response Value'] =="Recalled & Closed")&(data['Workflow Status'] =='Recalled & Closed')&(data['Reason Code'] !='Out of scope')]
Final_Margin=filtered_Margin[(filtered_Margin['Workflow Status'] =='Recalled & Closed')]
print(Final_Margin)

# Writing the output to an excel
Final_Margin.to_excel(r'MET-00063828_Margin_Reform.xlsx',index=False)