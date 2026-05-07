# -*- coding: utf-8 -*-
"""
Created on Mon Jun 20 15:16:28 2022

@author: 1510806
"""

print ("Hello")
print ("Please filter KCI GOR by 'Due By' and frame a new dataset for python")
print ("Please filter KCI M7 by 'Due Date' and frame a new dataset for python")
print ("Please filter CST by 'Due Date' and frame a new dataset for python")
print ("For 14th and 2nd filter use a different base dataset")
# import pandas
import pandas as pd
import os

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data//Python_Input")

# read excel data
# Normal Data
# Raw_KCI_GOR = pd.read_csv('KCI_GOR_Data_refresh_and_Header_Full_Data_data.csv', encoding='cp1252', low_memory=False)
# Raw_KCI_GOR = pd.read_csv('KCI_GOR_Data_refresh_and_Header_Full_Data_data.csv', encoding='cp1252', low_memory=False, error_bad_lines=False, sep=";", header=None, names=fields)
# Raw_KCI_GOR = pd.read_csv('KCI_GOR_Data_refresh_and_Header_Full_Data_data.csv', low_memory=False)
# Raw_KCI_GOR = pd.read_csv('KCI_GOR_Data_refresh_and_Header_Full_Data_data.csv', encoding='cp1252', error_bad_lines=False, low_memory=False)
# Raw_KCI_GOR = pd.read_csv('KCI_GOR_Data_refresh_and_Header_Full_Data_data.csv', encoding = 'utf-16', error_bad_lines=False, low_memory=False)
# Raw_KCI_M7 = pd.read_csv('KCL_M7_Metric_Responses.csv', low_memory=False)
Raw_KCI_GOR = pd.read_excel('KCI_GOR_Data_refresh_and_Header_Full_Data_data.xlsx')
Raw_KCI_M7 = pd.read_excel('KCL_M7_Metric_Responses.xlsx')
# Raw_KCI_M7 = pd.read_csv('KCI_M7_Filtered_By_Due_By_14Jun_Only_Jun_2022.csv')
# Raw_KCI_M7 = pd.read_csv('KCI_M7_Filtered_By_Due_By_2Jul_Only_Jun_2022.csv')
# Raw_CST = pd.read_csv('M7_Control_Sample_Test_Report.csv')
Raw_CST = pd.read_excel('M7_Control_Sample_Test_Report.xlsx')
Metrics = pd.read_excel('Metrics.xlsx')
print(Raw_KCI_GOR.shape)
print(Raw_KCI_M7.shape)
print(Raw_CST.shape)
print(Metrics.shape)

print("Change Date_filter to needed month start date")
Date_filter_1 = '2023-03-01'
Date_filter_2 = '2023-03-31'

# KCI Data
# pandas convert column with integers to date time
print("Type of Raw_KCI_GOR[\"Due By\"]:", type(Raw_KCI_GOR["Due By"]))
Raw_KCI_GOR["Due By"] = pd.to_datetime(Raw_KCI_GOR["Due By"], errors='coerce')
print (Raw_KCI_GOR["Due By"].dtypes)
# Filtering greater than the 1st of the needed month
# Raw_KCI_GOR_New = Raw_KCI_GOR[Raw_KCI_GOR['Due By'] > Date_filter]
Raw_KCI_GOR_New = Raw_KCI_GOR[(Raw_KCI_GOR['Due By'] >= Date_filter_1) & (Raw_KCI_GOR['Due By'] <= Date_filter_2)]
print(Raw_KCI_GOR.shape)
print(Raw_KCI_GOR_New.shape)
print(Raw_KCI_GOR_New['Due By'].value_counts())

# M7 Data
# pandas convert column with integers to date time
print("Type of Raw_KCI_M7[\"Due Date\"]:", type(Raw_KCI_M7["Due Date"]))
Raw_KCI_M7["Due Date"] = pd.to_datetime(Raw_KCI_M7["Due Date"], errors='coerce')
print (Raw_KCI_M7["Due Date"].dtypes)
# Filtering greater than the 1st of the needed month
# Raw_KCI_M7_New = Raw_KCI_M7[Raw_KCI_M7['Due Date'] > Date_filter]
Raw_KCI_M7_New = Raw_KCI_M7[(Raw_KCI_M7['Due Date'] >= Date_filter_1) & (Raw_KCI_M7['Due Date'] <= Date_filter_2)]
print(Raw_KCI_M7.shape)
print(Raw_KCI_M7_New.shape)
print(Raw_KCI_M7_New['Due Date'].value_counts())

# CST Data
# pandas convert column with integers to date time
print("Type of Raw_CST[\"Due Date\"]:", type(Raw_CST["Due Date"]))
Raw_CST["Due Date"] = pd.to_datetime(Raw_CST["Due Date"], errors='coerce')
print (Raw_CST["Due Date"].dtypes)
# Filtering greater than the 1st of the needed month
Raw_CST_New = Raw_CST[(Raw_CST['Due Date'] >= Date_filter_1) & (Raw_CST['Due Date'] <= Date_filter_2)]
print(Raw_CST.shape)
print(Raw_CST_New.shape)
print(Raw_CST_New['Due Date'].value_counts())


Raw_KCI_GOR = Raw_KCI_GOR_New
Raw_KCI_M7 = Raw_KCI_M7_New
Raw_CST = Raw_CST_New

##########################################################################################################################################

####################### KCI GOR #######################

Raw_KCI_GOR = pd.DataFrame(Raw_KCI_GOR)
# Raw_KCI_GOR['Due By'] = pd.to_datetime(Raw_KCI_GOR['Due By'], errors='coerce')
# Op_Risk_Events['Modified On'] = Op_Risk_Events['Modified On'].dt.strftime('%d-%m-%Y')
# Raw_KCI_GOR = pd.DataFrame(Raw_KCI_GOR)
# Raw_KCI_GOR['Due By'] = pd.to_datetime(Raw_KCI_GOR['Due By'])
# gor = Raw_KCI_GOR['Due By'] 
# gor.to_excel("gor.xlsx")
# mask =  (Raw_KCI_GOR['Due By'] > '2022-05-31') & (Raw_KCI_GOR['Due By'] < '2022-07-01')
# Raw_KCI_Data_GOR = Raw_KCI_GOR.loc[mask]
print(Raw_KCI_GOR.shape)

Raw_KCI_Data_GOR = Raw_KCI_GOR[['Metric Definition ID','Due By','Response Value']]

pivot_KCI_GOR = pd.pivot_table(
    data=Raw_KCI_Data_GOR,
    index='Metric Definition ID',
    values='Response Value',
    aggfunc='sum'
)

# Raw_KCI_Data_GOR.to_excel("Raw_KCI_Data_GOR_Temp.xlsx")
pivot_KCI_GOR.to_excel("pivot_KCI_GOR.xlsx")
# Raw_KCI_Data_GOR[(Raw_KCI_Data_GOR['Metric Definition ID'] == 'MET-00060028')]


####################### KCI M7 #######################

Raw_KCI_M7 = pd.DataFrame(Raw_KCI_M7)
#Raw_KCI_M7['Due Date'] = pd.to_datetime(Raw_KCI_M7['Due Date'], errors='coerce')
## Op_Risk_Events['Modified On'] = Op_Risk_Events['Modified On'].dt.strftime('%d-%m-%Y')
#Raw_KCI_M7 = pd.DataFrame(Raw_KCI_M7)
#Raw_KCI_M7['Due Date'] = pd.to_datetime(Raw_KCI_M7['Due Date'])
#m7 = Raw_KCI_M7['Due Date'] 
#m7.to_excel("m7.xlsx")
#mask =  (Raw_KCI_M7['Due Date'] > '2022-05-31') & (Raw_KCI_M7['Due Date'] < '2022-07-01')
## mask for July 2 data is below
## mask =  (Raw_KCI_M7['Due Date'] > '2022-05-31') & (Raw_KCI_M7['Due Date'] <= '2022-07-02')
#Raw_KCI_Data_M7 = Raw_KCI_M7.loc[mask]
print(Raw_KCI_M7.shape)

Raw_KCI_Data_M7 = Raw_KCI_M7[['Metric ID','Due Date','Response Value']]

pivot_KCI_M7 = pd.pivot_table(
    data=Raw_KCI_Data_M7,
    index='Metric ID',
    values='Response Value',
    aggfunc='sum'
)

# Raw_KCI_Data.to_excel("Raw_KCI_Data_Temp.xlsx")
pivot_KCI_M7.to_excel("pivot_KCI_M7.xlsx")
# Raw_KCI_Data[(Raw_KCI_Data['Metric Definition ID'] == 'MET-00060028')]

####################### CST #######################

Raw_CST = pd.DataFrame(Raw_CST)
#Raw_CST['Due Date'] = pd.to_datetime(Raw_CST['Due Date'], errors='coerce')
## Op_Risk_Events['Modified On'] = Op_Risk_Events['Modified On'].dt.strftime('%d-%m-%Y')
#Raw_CST = pd.DataFrame(Raw_CST)
#Raw_CST['Due Date'] = pd.to_datetime(Raw_CST['Due Date'])
#cst = Raw_CST['Due Date'] 
#cst.to_excel("cst.xlsx")
#mask =  (Raw_CST['Due Date'] > '2022-05-31') & (Raw_CST['Due Date'] < '2022-07-01')
#Raw_CST_Data = Raw_CST.loc[mask]
print(Raw_CST.shape)

Raw_CST_Data = Raw_CST[['Plan ID','Samples Passed','Critical Threshold', 'Exceptions', 'Sample Size', 'Population Size', 'Due Date']]

pivot_CST = pd.pivot_table(
    data=Raw_CST_Data,
    index='Plan ID',
    values='Exceptions',
    aggfunc='sum'
)

# Raw_CST_Data.to_excel("Raw_CST_Data_Temp.xlsx")
pivot_CST.to_excel("pivot_CST.xlsx")
# Raw_CST_Data[(Raw_CST_Data['Plan ID'] == 'MET-00060028')]

##########################################################################################################################################

####################### Metrics Month Final Mapping of Metric Id and nos. GOR & CST  #######################

pivot_KCI_GOR.to_excel("pivot_KCI_GOR.xlsx")
pivot_CST.to_excel("pivot_CST.xlsx")
pivot_KCI_GOR = pd.read_excel('pivot_KCI_GOR.xlsx')
pivot_CST = pd.read_excel('pivot_CST.xlsx')
pivot_CST.columns = ['Metric Definition ID', 'Response Value']
pivot_CST['KCI_CST'] = "CST"
pivot_KCI_GOR['KCI_CST'] = "KCI"
pivot_KCI_CST = pivot_KCI_GOR.append(pivot_CST)
pivot_KCI_CST['Response Value'] = pivot_KCI_CST['Response Value'].fillna(0)

Metrics_Left_join_KCI_CST = pd.merge(Metrics, 
                      pivot_KCI_CST, 
                      left_on = ['Metric ID', 'KCI / CST'], right_on = ['Metric Definition ID', 'KCI_CST'],
                      how ='left')
Output_Tableau = Metrics_Left_join_KCI_CST[['Metric ID', 'KCI / CST', 'Metric Definition ID', 'KCI_CST', 'Response Value' ]]

# Output the excel for reference
Output_Tableau.to_excel("Output_Tableau.xlsx")

####################### Metrics Month Final Mapping of Metric Id and nos. for M7 alone #######################

pivot_KCI_M7.to_excel("pivot_KCI_M7.xlsx")
pivot_KCI_M7 = pd.read_excel('pivot_KCI_M7.xlsx')
pivot_KCI_M7['KCI_CST'] = "KCI"
pivot_KCI_M7['Response Value'] = pivot_KCI_M7['Response Value'].fillna(0)

Metrics_Left_join_KCI_CST = pd.merge(Metrics, 
                      pivot_KCI_M7, 
                      left_on = ['Metric ID', 'KCI / CST'], right_on = ['Metric ID', 'KCI_CST'],
                      how ='left')
Output_M7 = Metrics_Left_join_KCI_CST[['Metric ID', 'KCI / CST', 'Metric ID', 'KCI_CST', 'Response Value' ]]

# Output the excel for reference
Output_M7.to_excel("Output_M7.xlsx")

####################### Subset and Check if needed the CST / KCI data #######################

# KCI_CHECK = Raw_KCI_GOR[(Raw_KCI_GOR['Metric Definition ID'] == 'MET-00051722')]
# KCI_CHECK.to_excel("KCI_CHECK.xlsx")

#CST_CHECK = Raw_CST[(Raw_CST['Plan ID'] == 'MET-00051722')]
#CST_CHECK.to_excel("CST_CHECK.xlsx")