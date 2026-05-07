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

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00054159")

root=Tk()
root.title('EUC')
root.withdraw()
root.attributes('-topmost',True)
#Specify folder where files are saved
path=filedialog.askdirectory(title='Select Folder')

                                                    ##### MET-00054159-ISDA #####
# Fetching raw data
file=path+"/"+"2023.04 MET-00054159 MET-00063828 ISDA  Margin reform ageing and false positives.xlsx"
data_ISDA=pd.read_excel(file, sheet_name = "ISDA raw data")
# df1=data[(data['Population']=='Recalled & Closed')&(data['Response Value'] =="Recalled & Closed")&(data['Workflow Status'] =='Recalled & Closed')&(data['Reason Code'] !='Out of scope')]
# df1=data[(data['Workflow Status'] =='Recalled & Closed')]
df_ISDA=data_ISDA[~data_ISDA['Workflow Status'].isin(['Recalled & Closed','Reviewed & Closed'])]
df_ISDA['Workflow Closed (UTC)'] = pd.to_datetime(df_ISDA['Workflow Closed (UTC)'])
# Filter data between two dates
# filtered_ISDA = df_ISDA.loc[(df_ISDA['Workflow Closed (UTC)'] >= '2023-05-01') & (df_ISDA['Workflow Closed (UTC)'] <= '2023-05-31')]
# Filtered Dataframe
print(df_ISDA)
# Workflow Ageing - Filter for greater than 1
Final_ISDA=df_ISDA[(df_ISDA['Workflow Ageing'] > 1)]
# Writing output to excel
Final_ISDA.to_excel(r'MET-00054159_ISDA.xlsx',index=False)

                                          ##### MET-00054159 - Margin reform ageing data #####
# Fetching raw data
file=path+"/"+"2023.04 MET-00054159 MET-00063828 ISDA  Margin reform ageing and false positives.xlsx"
data_Margin=pd.read_excel(file, sheet_name = "Margin reform ageing data")
# df1=data[(data['Population']=='Recalled & Closed')&(data['Response Value'] =="Recalled & Closed")&(data['Workflow Status'] =='Recalled & Closed')&(data['Reason Code'] !='Out of scope')]
# df1=data[(data['Workflow Status'] =='Recalled & Closed')]
# data_Margin = data_Margin[~data_Margin['Workflow Status'].str.contains('Recalled & Closed','Reviewed & Closed', 'Closed', na=False, case=False)]
df_Margin=data_Margin[~data_Margin['Workflow Status'].isin(['Recalled & Closed','Reviewed & Closed', 'Closed'])]
data_Margin['Workflow Initiated (UTC)'] = pd.to_datetime(data_Margin['Workflow Initiated (UTC)'])
# Filter data between two dates
# filtered_Margin = df_Margin.loc[(df_Margin['Workflow Initiated (UTC)'] >= '2023-04-01') & (df_Margin['Workflow Initiated (UTC)'] <= '2023-05-31')]
filtered_Margin = data_Margin.loc[data_Margin['Workflow Initiated (UTC)'] <= '2023-06-30']
# Filtered Dataframe
print(filtered_Margin)
filtered_Margin.to_excel(r'MET-00054159_filtered_Margin.xlsx',index=False)


# Fetching raw data
file=path+"/"+"2023.04 MET-00054159 MET-00063828 ISDA  Margin reform ageing and false positives.xlsx"
data_Margin1=pd.read_excel(file, sheet_name = "Margin reform ageing data")
# Workflow Ageing - Filter for greater than 1
data_Margin1 = data_Margin1[(data_Margin1['Workflow Ageing'] > 5)]
# Writing output to excel
data_Margin1.to_excel(r'MET-00054159_Aging.xlsx',index=False)