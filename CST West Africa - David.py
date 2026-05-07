# -*- coding: utf-8 -*-
"""
Created on Tue Apr 23 14:32:20 2024

@author: 1510806
"""
import pandas as pd
import numpy as np
import os
# Import time module
import time
import re

###################################################################
########################## CST West Africa ########################
###################################################################

# Logic for Africa West Countries alone to extract GROUP data details
print("Logic for Africa West Countries alone to extract GROUP data details")

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SRM_New//New Stats//Python Workings")

# Reading the Raw Riz KCI File with all data
CST_Specific = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SRM_New//New Stats//Python Workings//Output - CST_Specific_Samples.xlsx')
# Reading specific data alone from the sheet
CST_Specific = pd.read_excel(CST_Specific, 'Sheet1')
print("Shape of CST_Specific: ", CST_Specific.shape)

# Filter only GROUP data

CST_Specific = CST_Specific[CST_Specific['Tested Organization.'].str.contains("GROUP", na=False, case=False)]
CST_Specific["CONCATENATE"] = CST_Specific["Plan ID."] + "    " + CST_Specific["Plan Name."]

# Filtering for Global & West African countries
searchfor = ['Global', 'CM', 'CDI', 'GM', 'GH', 'NG', 'SL', 'Cote', 'Cameroon', 'Ghana', 'Gambia', 'Nigeria', 'Sierra']
CST_Specific = CST_Specific[CST_Specific['Test Result.'].str.contains('|'.join(searchfor))]


CST_Cameroon_WA = CST_Specific[CST_Specific['Test Result.'].str.contains("Global|Cameroon|CM", na=False, case=True)]
CST_Cameroon_WA["Country_Count"] = CST_Cameroon_WA['Test Result.'].str.count("Global|Cameroon|CM")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
CST_Cameroon_WA = CST_Cameroon_WA[CST_Cameroon_WA["Country_Count"] > 1]
# CST_Cameroon_WA["CONCATENATE"] = CST_Cameroon_WA["Plan ID."] + "    " + CST_Cameroon_WA["Plan Name."]
print("Shape of Cameroon_WA: ", CST_Cameroon_WA.shape)

CST_CDI_WA = CST_Specific[CST_Specific['Test Result.'].str.contains("Global|Cote|CDI", na=False, case=True)]
CST_CDI_WA["Country_Count"] = CST_CDI_WA['Test Result.'].str.count("Global|Cote|CDI")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
CST_CDI_WA = CST_CDI_WA[CST_CDI_WA["Country_Count"] > 1]
# CST_CDI_WA["CONCATENATE"] = CST_CDI_WA["Plan ID."] + "    " + CST_CDI_WA["Plan Name."]
print("Shape of CDI_WA: ", CST_CDI_WA.shape)

CST_Gambia_WA = CST_Specific[CST_Specific['Test Result.'].str.contains("Global|Gambia|GM", na=False, case=True)]
CST_Gambia_WA["Country_Count"] = CST_Gambia_WA['Test Result.'].str.count("Global|Gambia|GM")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
CST_Gambia_WA = CST_Gambia_WA[CST_Gambia_WA["Country_Count"] > 1]
# CST_Gambia_WA["CONCATENATE"] = CST_Gambia_WA["Plan ID."] + "    " + CST_Gambia_WA["Plan Name."]
print("Shape of Gambia_WA: ", CST_Gambia_WA.shape)

CST_Ghana_WA = CST_Specific[CST_Specific['Test Result.'].str.contains("Global|Ghana|GH", na=False, case=True)]
CST_Ghana_WA["Country_Count"] = CST_Ghana_WA['Test Result.'].str.count("Global|Ghana|GH")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
CST_Ghana_WA = CST_Ghana_WA[CST_Ghana_WA["Country_Count"] > 1]
# CST_Ghana_WA["CONCATENATE"] = CST_Ghana_WA["Plan ID."] + "    " + CST_Ghana_WA["Plan Name."]
print("Shape of Ghana_WA: ", CST_Ghana_WA.shape)

CST_Nigeria_WA = CST_Specific[CST_Specific['Test Result.'].str.contains("Global|Nigeria|NG", na=False, case=True)]
CST_Nigeria_WA["Country_Count"] = CST_Nigeria_WA['Test Result.'].str.count("Global|Nigeria|NG")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
CST_Nigeria_WA = CST_Nigeria_WA[CST_Nigeria_WA["Country_Count"] > 1]
# CST_Nigeria_WA["CONCATENATE"] = CST_Nigeria_WA["Plan ID."] + "    " + CST_Nigeria_WA["Plan Name."]
print("Shape of Nigeria_WA: ", CST_Nigeria_WA.shape)

CST_SierraLeone_WA = CST_Specific[CST_Specific['Test Result.'].str.contains("Global|Sierra|SL", na=False, case=True)]
CST_SierraLeone_WA["Country_Count"] = CST_SierraLeone_WA['Test Result.'].str.count("Global|Sierra|SL")
# Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled
print("Picking the count of countries more that 1 so the country is present in both Country Supporterd and Country sampled, this logic works for Global as well")
CST_SierraLeone_WA = CST_SierraLeone_WA[CST_SierraLeone_WA["Country_Count"] > 1]
# CST_SierraLeone_WA["CONCATENATE"] = CST_SierraLeone_WA["Plan ID."] + "    " + CST_SierraLeone_WA["Plan Name."]
print("Shape of SierraLeone_WA: ", CST_SierraLeone_WA.shape)

# After Filtering output
os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SRM_New//New Stats//Python Workings//Specific - West Africa")
CST_Specific.to_excel('Output - CST - CST_Specific_West_Africa.xlsx', merge_cells=False)
print("Shape of Consolidated CST_Specific for all combinations after all filters: ", CST_Specific.shape)

CST_Cameroon_WA.to_excel('Output - CST - Cameroon_WA.xlsx', merge_cells=False)
CST_CDI_WA.to_excel('Output - CST - CDI_WA.xlsx', merge_cells=False)
CST_Gambia_WA.to_excel('Output - CST -Gambia_WA.xlsx', merge_cells=False)
CST_Ghana_WA.to_excel('Output - CST -Ghana_WA.xlsx', merge_cells=False)
CST_Nigeria_WA.to_excel('Output - CST - Nigeria_WA.xlsx', merge_cells=False)
CST_SierraLeone_WA.to_excel('Output - CST - SierraLeone_WA.xlsx', merge_cells=False)

