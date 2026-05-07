# -*- coding: utf-8 -*-
"""
Created on Tue Apr 23 15:39:49 2024

@author: 1510806
"""
import pandas as pd
import numpy as np
import os
# Import time module
import time
import re

###################################################################
########################## KCI West Africa ########################
###################################################################

# Logic for Africa West Countries alone to extract GROUP data details
print("Logic for Africa West Countries alone to extract GROUP data details")

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SRM_New//New Stats//Python Workings")

# Reading the Raw Riz KCI File with all data
KCI_Specific = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SRM_New//New Stats//Python Workings//Output - KCI_Specific_Samples.xlsx')
# Reading specific data alone from the sheet
KCI_Specific = pd.read_excel(KCI_Specific, 'Sheet1')
print("Shape of KCI_Specific: ", KCI_Specific.shape)

# Filter only GROUP data

KCI_Specific = KCI_Specific[KCI_Specific['Monitored for Organizations.'].str.contains("GROUP", na=False, case=False)]
KCI_Specific["CONCATENATE"] = KCI_Specific["Metric ID."] + "    " + KCI_Specific["Metric."]
    
# Filtering for Global & West African countries
searchfor = ['Global', 'CM', 'CDI', 'GM', 'GH', 'NG', 'SL', 'Cote', 'Cameroon', 'Ghana', 'Gambia', 'Nigeria', 'Sierra']
KCI_Specific = KCI_Specific[KCI_Specific['Additional Comments.'].str.contains('|'.join(searchfor))]

KCI_Cameroon_WA = KCI_Specific[KCI_Specific['Additional Comments.'].str.contains("Global|Cameroon|CM", na=False, case=True)]
KCI_Cameroon_WA["Country_Count"] = KCI_Cameroon_WA['Additional Comments.'].str.count("Global|Cameroon|CM")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
KCI_Cameroon_WA = KCI_Cameroon_WA[KCI_Cameroon_WA["Country_Count"] > 1]
# KCI_Cameroon_WA["CONCATENATE"] = KCI_Cameroon_WA["Metric ID."] + "    " + KCI_Cameroon_WA["Metric."]
print("Shape of Cameroon_WA: ", KCI_Cameroon_WA.shape)

KCI_CDI_WA = KCI_Specific[KCI_Specific['Additional Comments.'].str.contains("Global|Cote|CDI", na=False, case=True)]
KCI_CDI_WA["Country_Count"] = KCI_CDI_WA['Additional Comments.'].str.count("Global|Cote|CDI")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
KCI_CDI_WA = KCI_CDI_WA[KCI_CDI_WA["Country_Count"] > 1]
# KCI_CDI_WA["CONCATENATE"] = KCI_CDI_WA["Metric ID."] + "    " + KCI_CDI_WA["Metric."]
print("Shape of CDI_WA: ", KCI_CDI_WA.shape)

KCI_Gambia_WA = KCI_Specific[KCI_Specific['Additional Comments.'].str.contains("Global|Gambia|GM", na=False, case=True)]
KCI_Gambia_WA["Country_Count"] = KCI_Gambia_WA['Additional Comments.'].str.count("Global|Gambia|GM")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
KCI_Gambia_WA = KCI_Gambia_WA[KCI_Gambia_WA["Country_Count"] > 1]
# KCI_Gambia_WA["CONCATENATE"] = KCI_Gambia_WA["Metric ID."] + "    " + KCI_Gambia_WA["Metric."]
print("Shape of Gambia_WA: ", KCI_Gambia_WA.shape)

KCI_Ghana_WA = KCI_Specific[KCI_Specific['Additional Comments.'].str.contains("Global|Ghana|GH", na=False, case=True)]
KCI_Ghana_WA["Country_Count"] = KCI_Ghana_WA['Additional Comments.'].str.count("Global|Ghana|GH")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
KCI_Ghana_WA = KCI_Ghana_WA[KCI_Ghana_WA["Country_Count"] > 1]
# KCI_Ghana_WA["CONCATENATE"] = KCI_Ghana_WA["Metric ID."] + "    " + KCI_Ghana_WA["Metric."]
print("Shape of Ghana_WA: ", KCI_Ghana_WA.shape)

KCI_Nigeria_WA = KCI_Specific[KCI_Specific['Additional Comments.'].str.contains("Global|Nigeria|NG", na=False, case=True)]
KCI_Nigeria_WA["Country_Count"] = KCI_Nigeria_WA['Additional Comments.'].str.count("Global|Nigeria|NG")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
KCI_Nigeria_WA = KCI_Nigeria_WA[KCI_Nigeria_WA["Country_Count"] > 1]
# KCI_Nigeria_WA["CONCATENATE"] = KCI_Nigeria_WA["Metric ID."] + "    " + KCI_Nigeria_WA["Metric."]
print("Shape of Nigeria_WA: ", KCI_Nigeria_WA.shape)

KCI_SierraLeone_WA = KCI_Specific[KCI_Specific['Additional Comments.'].str.contains("Global|Sierra|SL", na=False, case=True)]
KCI_SierraLeone_WA["Country_Count"] = KCI_SierraLeone_WA['Additional Comments.'].str.count("Global|Sierra|SL")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
KCI_SierraLeone_WA = KCI_SierraLeone_WA[KCI_SierraLeone_WA["Country_Count"] > 1]
# KCI_SierraLeone_WA["CONCATENATE"] = KCI_SierraLeone_WA["Metric ID."] + "    " + KCI_SierraLeone_WA["Metric."]
print("Shape of SierraLeone_WA: ", KCI_SierraLeone_WA.shape)

# After Filtering output
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SRM_New//New Stats//Python Workings//Specific - West Africa")
KCI_Specific.to_excel('Output - CST - KCI_Specific_West_Africa.xlsx', merge_cells=False)
print("Shape of Consolidated KCI_Specific for all combinations after all filters: ", KCI_Specific.shape)

KCI_Cameroon_WA.to_excel('Output - KCI - Cameroon_WA.xlsx', merge_cells=False)
KCI_CDI_WA.to_excel('Output - KCI - CDI_WA.xlsx', merge_cells=False)
KCI_Gambia_WA.to_excel('Output - KCI -Gambia_WA.xlsx', merge_cells=False)
KCI_Ghana_WA.to_excel('Output - KCI -Ghana_WA.xlsx', merge_cells=False)
KCI_Nigeria_WA.to_excel('Output - KCI - Nigeria_WA.xlsx', merge_cells=False)
KCI_SierraLeone_WA.to_excel('Output - KCI - SierraLeone_WA.xlsx', merge_cells=False)
