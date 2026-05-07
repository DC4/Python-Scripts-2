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
import selenium
import numpy as np
import pandas as pd
from tkinter import Tk
from tkinter import filedialog
import os as os
import difflib

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//MET-00003913")

                                                    ##### MET-00003913 #####
                                            
# Fetching raw data - Surveyed_Benchmark_Inventory
#Missed_TPP_Flag = pd.read_excel('Test_Deal_Ref.xlsx', sheet_name = "Deal_Reference_by_Value_Date_Fu")
Missed_TPP_Flag = pd.read_excel('Deal_Reference_by_Value_Date_Full_Data_data (May\'23).xlsx', sheet_name = "Deal_Reference_by_Value_Date_Fu")

print(Missed_TPP_Flag)

# Attribute details
print(Missed_TPP_Flag.columns)

# Applying filters to the raw data for MY and IN
                                                ############ MY ##############
                                                
# For MY - CN,HK,ID,JP,MY,PH,SG,TH,VN
MY_country = ['CN','HK','ID','JP','MY','PH','SG','TH','VN']
MY_Missed_TPP_Flag = Missed_TPP_Flag[Missed_TPP_Flag['01 Branch'].str.contains('|'.join(MY_country), na=False, case=False)]
# Filter for - Remarks V4 - Name Address < 75% Matched - Included
MY_Missed_TPP_Flag = MY_Missed_TPP_Flag[MY_Missed_TPP_Flag['Remarks V4'].str.contains('< 75% Matched', na=False, case=False)]
# Filter for - 46 Tpp Flag - No and Blanks
Tpp = ['Y']
MY_Missed_TPP_Flag = MY_Missed_TPP_Flag[~MY_Missed_TPP_Flag['46 Tpp Flag'].str.contains('|'.join(Tpp), na=False, case=False)]
# Filter for - Remarks - Remove - 0.0% and 0.0%”
Rmrk = ['Name/Address and BIC Not matched, 0.0% and 0.0%']
MY_Missed_TPP_Flag = MY_Missed_TPP_Flag[~MY_Missed_TPP_Flag['Remarks'].str.contains('|'.join(Rmrk), na=False, case=False)]
# Population for MY
print(MY_Missed_TPP_Flag)
# MY Population
MY_Missed_TPP_Flag.to_excel("MY_Population.xlsx", index = False)


# MY Final Exceptions Finding
# https://www.statology.org/fuzzy-matching-pandas/#:~:text=Often%20you%20may%20want%20to,function%20from%20the%20difflib%20package.
# Comparing Col Y/AL & AP - Remarks16 Beneficiary Full Name, 27 Ordering Customer Name Address 1 & 31 Counterpart Long Name
# Compare Beneficiary Full Name (Y) to Ordering Customer Name Address (AJ or AL)
# To replace NaN with '' for performing lambda operations
MY_Missed_TPP_Flag['16 Beneficiary Full Name'] = MY_Missed_TPP_Flag['16 Beneficiary Full Name'].replace(np.nan, '')
MY_Missed_TPP_Flag['27 Ordering Customer Name Address 1'] = MY_Missed_TPP_Flag['27 Ordering Customer Name Address 1'].replace(np.nan, '')
MY_Missed_TPP_Flag['31 Counterpart Long Name'] = MY_Missed_TPP_Flag['31 Counterpart Long Name'].replace(np.nan, '')
# MY_Missed_TPP_Flag.to_excel("MY_Population1.xlsx", index = False)
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['16 Beneficiary Full Name'].map(lambda x: difflib.get_close_matches(x, MY_Missed_TPP_Flag['27 Ordering Customer Name Address 1'], cutoff=0.5)[0])
# Logic to match the data even if the data is empty
MY_Missed_TPP_Flag['String_Match']  = MY_Missed_TPP_Flag['16 Beneficiary Full Name'].apply(lambda x: (difflib.get_close_matches(x, MY_Missed_TPP_Flag['27 Ordering Customer Name Address 1'], n = 1, cutoff = 0.45)[:1] or [None])[0])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['16 Beneficiary Full Name'].map(lambda x: difflib.get_close_matches(x, MY_Missed_TPP_Flag['29 Ordering Customer Name Address 3'], cutoff=0.5)[0])
# Logic to match the data even if the data is empty
MY_Missed_TPP_Flag['String_Match']  = MY_Missed_TPP_Flag['16 Beneficiary Full Name'].apply(lambda x: (difflib.get_close_matches(x, MY_Missed_TPP_Flag['31 Counterpart Long Name'], n = 1, cutoff = 0.45)[:1] or [None])[0])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['16 Beneficiary Full Name'].apply(lambda x: difflib.get_close_matches(x, MY_Missed_TPP_Flag['27 Ordering Customer Name Address 1'])[0])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['16 Beneficiary Full Name'].apply(lambda x: difflib.get_close_matches(x, MY_Missed_TPP_Flag['29 Ordering Customer Name Address 3'])[0])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['16 Beneficiary Full Name'].isin(MY_Missed_TPP_Flag['27 Ordering Customer Name Address 1'])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['16 Beneficiary Full Name'].isin(MY_Missed_TPP_Flag['29 Ordering Customer Name Address 3'])
# Missed_TPP_Flag['String_Match_2'] = Missed_TPP_Flag['16 Beneficiary Full Name'].isin(Missed_TPP_Flag['31 Counterpart Long Name'])
# Excluding full match strings
# str_match = ['', 'None']
str_match = ['None']
MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['String_Match'].astype('str')
MY_Missed_TPP_Exceptions = MY_Missed_TPP_Flag[MY_Missed_TPP_Flag['String_Match'].str.contains('|'.join(str_match), na=False, case=False)]
MY_Missed_TPP_Exceptions.to_excel("MY_Missed_TPP_Exceptions.xlsx", index = False)
# Matched Items
MY_Missed_TPP_Matched = MY_Missed_TPP_Flag[~MY_Missed_TPP_Flag['String_Match'].str.contains('|'.join(str_match), na=False, case=False)]
MY_Missed_TPP_Matched.to_excel("MY_Missed_TPP_Matched.xlsx", index = False)
# Compare Counterparty Short Name (J)/ Counterparty Long Name (AN or AP)
# MY_Missed_TPP_Flag['14 Counterparty Short Name'] = MY_Missed_TPP_Flag['14 Counterparty Short Name'].replace(np.nan, '')
# MY_Missed_TPP_Flag['31 Counterpart Long Name'] = MY_Missed_TPP_Flag['31 Counterpart Long Name'].replace(np.nan, '')
# MY_Missed_TPP_Flag['37 Details Of Payment 2'] = MY_Missed_TPP_Flag['37 Details Of Payment 2'].replace(np.nan, '')
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['14 Counterparty Short Name'].map(lambda x: difflib.get_close_matches(x, MY_Missed_TPP_Flag['31 Counterpart Long Name'], cutoff=0.5)[0])
# Logic to match the data even if the data is empty
# MY_Missed_TPP_Flag['String_Match']  = MY_Missed_TPP_Flag['14 Counterparty Short Name'].apply(lambda x: (difflib.get_close_matches(x, MY_Missed_TPP_Flag['31 Counterpart Long Name'])[:1] or [None])[0])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['14 Counterparty Short Name'].map(lambda x: difflib.get_close_matches(x, MY_Missed_TPP_Flag['37 Details Of Payment 2'], cutoff=0.5)[0])
# Logic to match the data even if the data is empty
# MY_Missed_TPP_Flag['String_Match']  = MY_Missed_TPP_Flag['14 Counterparty Short Name'].apply(lambda x: (difflib.get_close_matches(x, MY_Missed_TPP_Flag['37 Details Of Payment 2'])[:1] or [None])[0])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['14 Counterparty Short Name'].apply(lambda x: difflib.get_close_matches(x, MY_Missed_TPP_Flag['37 Details Of Payment 2'])[0])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['14 Counterparty Short Name'].apply(lambda x: difflib.get_close_matches(x, MY_Missed_TPP_Flag['31 Counterpart Long Name'])[0])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['14 Counterparty Short Name'].map(lambda x: difflib.get_close_matches(x, MY_Missed_TPP_Flag['37 Details Of Payment 2'], cutoff=0.5)[0])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['14 Counterparty Short Name'].isin(MY_Missed_TPP_Flag['31 Counterpart Long Name'])
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['14 Counterparty Short Name'].isin(MY_Missed_TPP_Flag['37 Details Of Payment 2'])
# Missed_TPP_Flag['String_Match_2'] = Missed_TPP_Flag['16 Beneficiary Full Name'].isin(Missed_TPP_Flag['31 Counterpart Long Name'])
# Excluding full match strings
# str_match = ['', 'None']
# MY_Missed_TPP_Flag['String_Match'] = MY_Missed_TPP_Flag['String_Match'].astype('str')
# MY_Missed_TPP_2 = MY_Missed_TPP_Flag[MY_Missed_TPP_Flag['String_Match'].str.contains('|'.join(str_match), na=False, case=False)]
# MY Exceptions list based on comparison
# MY_Missed_TPP_Exceptions = MY_Missed_TPP_1.append(MY_Missed_TPP_2)
# MY_Missed_TPP_Exceptions = MY_Missed_TPP_1



                                                ############ IN ##############
                                                
# For IN - Africa & MESA countries, UK, US, IN, DE
IN_Missed_TPP_Flag = Missed_TPP_Flag[~Missed_TPP_Flag['01 Branch'].str.contains('|'.join(MY_country), na=False, case=False)]
# Filter for - Remarks V4 - Name Address < 75% Matched - Included
IN_Missed_TPP_Flag = IN_Missed_TPP_Flag[IN_Missed_TPP_Flag['Remarks V4'].str.contains('< 75% Matched', na=False, case=False)]
# Filter for - 46 Tpp Flag - No and Blanks
Tpp = ['Y']
IN_Missed_TPP_Flag = IN_Missed_TPP_Flag[~IN_Missed_TPP_Flag['46 Tpp Flag'].str.contains('|'.join(Tpp), na=False, case=False)]
# Filter for - Remarks - Remove - 0.0% and 0.0%”
Remarks = ['Name/Address and BIC Not matched, 0.0% and 0.0%']
IN_Missed_TPP_Flag = IN_Missed_TPP_Flag[~IN_Missed_TPP_Flag['Remarks'].str.contains('|'.join(Remarks), na=False, case=False)]
# Population for IN
print(IN_Missed_TPP_Flag)
# IN Population
IN_Missed_TPP_Flag.to_excel("IN_Population.xlsx", index = False)


# IN Final Exceptions Finding
# https://www.statology.org/fuzzy-matching-pandas/#:~:text=Often%20you%20may%20want%20to,function%20from%20the%20difflib%20package.
# Comparing Col Y/AL & AP - Remarks16 Beneficiary Full Name, 27 Ordering Customer Name Address 1 & 31 Counterpart Long Name
# Compare Beneficiary Full Name (Y) to Ordering Customer Name Address (AJ or AL)
# To replace NaN with '' for performing lambda operations
IN_Missed_TPP_Flag['16 Beneficiary Full Name'] = IN_Missed_TPP_Flag['16 Beneficiary Full Name'].replace(np.nan, '')
IN_Missed_TPP_Flag['27 Ordering Customer Name Address 1'] = IN_Missed_TPP_Flag['27 Ordering Customer Name Address 1'].replace(np.nan, '')
IN_Missed_TPP_Flag['31 Counterpart Long Name'] = IN_Missed_TPP_Flag['31 Counterpart Long Name'].replace(np.nan, '')
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['16 Beneficiary Full Name'].map(lambda x: difflib.get_close_matches(x, IN_Missed_TPP_Flag['27 Ordering Customer Name Address 1'], cutoff=0.5)[0])
# Logic to match the data even if the data is empty
IN_Missed_TPP_Flag['String_Match']  = IN_Missed_TPP_Flag['16 Beneficiary Full Name'].apply(lambda x: (difflib.get_close_matches(x, IN_Missed_TPP_Flag['27 Ordering Customer Name Address 1'], n = 1, cutoff = 0.45)[:1] or [None])[0])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['16 Beneficiary Full Name'].map(lambda x: difflib.get_close_matches(x, IN_Missed_TPP_Flag['29 Ordering Customer Name Address 3'], cutoff=0.5)[0])
# Logic to match the data even if the data is empty
IN_Missed_TPP_Flag['String_Match']  = IN_Missed_TPP_Flag['16 Beneficiary Full Name'].apply(lambda x: (difflib.get_close_matches(x, IN_Missed_TPP_Flag['31 Counterpart Long Name'], n = 1, cutoff = 0.45)[:1] or [None])[0])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['16 Beneficiary Full Name'].apply(lambda x: difflib.get_close_matches(x, IN_Missed_TPP_Flag['27 Ordering Customer Name Address 1'])[0])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['16 Beneficiary Full Name'].apply(lambda x: difflib.get_close_matches(x, IN_Missed_TPP_Flag['29 Ordering Customer Name Address 3'])[0])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['16 Beneficiary Full Name'].isin(IN_Missed_TPP_Flag['27 Ordering Customer Name Address 1'])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['16 Beneficiary Full Name'].isin(IN_Missed_TPP_Flag['29 Ordering Customer Name Address 3'])
# Missed_TPP_Flag['String_Match_2'] = Missed_TPP_Flag['16 Beneficiary Full Name'].isin(Missed_TPP_Flag['31 Counterpart Long Name'])
# Excluding full match strings
str_match = ['None']
IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['String_Match'].astype('str')
IN_Missed_TPP_Exceptions = IN_Missed_TPP_Flag[IN_Missed_TPP_Flag['String_Match'].str.contains('|'.join(str_match), na=False, case=False)]
IN_Missed_TPP_Exceptions.to_excel("IN_Missed_TPP_Exceptions.xlsx", index = False)
# Matched Items
IN_Missed_TPP_Matched = IN_Missed_TPP_Flag[~IN_Missed_TPP_Flag['String_Match'].str.contains('|'.join(str_match), na=False, case=False)]
IN_Missed_TPP_Matched.to_excel("IN_Missed_TPP_Matched.xlsx", index = False)
# Compare Counterparty Short Name (J)/ Counterparty Long Name (AN or AP)
# IN_Missed_TPP_Flag['14 Counterparty Short Name'] = IN_Missed_TPP_Flag['14 Counterparty Short Name'].replace(np.nan, '')
# IN_Missed_TPP_Flag['31 Counterpart Long Name'] = IN_Missed_TPP_Flag['31 Counterpart Long Name'].replace(np.nan, '')
# IN_Missed_TPP_Flag['37 Details Of Payment 2'] = IN_Missed_TPP_Flag['37 Details Of Payment 2'].replace(np.nan, '')
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['14 Counterparty Short Name'].map(lambda x: difflib.get_close_matches(x, IN_Missed_TPP_Flag['31 Counterpart Long Name'], cutoff=0.5)[0])
# Logic to match the data even if the data is empty
# IN_Missed_TPP_Flag['String_Match']  = IN_Missed_TPP_Flag['14 Counterparty Short Name'].apply(lambda x: (difflib.get_close_matches(x, IN_Missed_TPP_Flag['31 Counterpart Long Name'])[:1] or [None])[0])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['14 Counterparty Short Name'].map(lambda x: difflib.get_close_matches(x, IN_Missed_TPP_Flag['37 Details Of Payment 2'], cutoff=0.5)[0])
# Logic to match the data even if the data is empty
# IN_Missed_TPP_Flag['String_Match']  = IN_Missed_TPP_Flag['14 Counterparty Short Name'].apply(lambda x: (difflib.get_close_matches(x, IN_Missed_TPP_Flag['37 Details Of Payment 2'])[:1] or [None])[0])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['14 Counterparty Short Name'].apply(lambda x: difflib.get_close_matches(x, IN_Missed_TPP_Flag['37 Details Of Payment 2'])[0])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['14 Counterparty Short Name'].apply(lambda x: difflib.get_close_matches(x, IN_Missed_TPP_Flag['31 Counterpart Long Name'])[0])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['14 Counterparty Short Name'].map(lambda x: difflib.get_close_matches(x, IN_Missed_TPP_Flag['37 Details Of Payment 2'], cutoff=0.5)[0])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['14 Counterparty Short Name'].isin(IN_Missed_TPP_Flag['31 Counterpart Long Name'])
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['14 Counterparty Short Name'].isin(IN_Missed_TPP_Flag['37 Details Of Payment 2'])
# Missed_TPP_Flag['String_Match_2'] = Missed_TPP_Flag['16 Beneficiary Full Name'].isin(Missed_TPP_Flag['31 Counterpart Long Name'])
# Excluding full match strings
# str_match = ['', 'None']
# IN_Missed_TPP_Flag['String_Match'] = IN_Missed_TPP_Flag['String_Match'].astype('str')
# IN_Missed_TPP_2 = IN_Missed_TPP_Flag[IN_Missed_TPP_Flag['String_Match'].str.contains('|'.join(str_match), na=False, case=False)]
# MY Exceptions list based on comparison
# IN_Missed_TPP_Exceptions = IN_Missed_TPP_1.append(IN_Missed_TPP_2)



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
Final_Ops = Ops.drop_duplicates()
Final_Ops.to_excel("Final_Ops.xlsx", index = False)

                                    ############# VLOOKUP - for Reasons & Genuine TPP? ##############


# VLOOKUP Col Y ("16 Beneficiary Full Name") with previous month.
# Fetching raw data - Surveyed_Benchmark_Inventory
Missed_TPP_Flag_Previous = pd.read_excel('TPP MI GBS MY Countries (Ops comments).xlsx', sheet_name = "Missed TPP Flag (Previous)")
Missed_TPP_Flag_Current = pd.read_excel('TPP MI GBS MY Countries (Ops comments).xlsx', sheet_name = "Missed TPP Flag (Current)")
# Drop duplicates before merging
# Missed_TPP_Flag = Missed_TPP_Flag.drop_duplicates()
Missed_TPP_Flag_Previous = Missed_TPP_Flag_Previous.drop_duplicates()
Missed_TPP_Flag_Current = Missed_TPP_Flag_Current.drop_duplicates()
# VLOOKUP
Repeated_Ben_Pivot = Missed_TPP_Flag_Current.merge(Missed_TPP_Flag_Previous.drop_duplicates(subset=['16 Beneficiary Full Name', 'Repeated beneficiary name - Previous', 'Reasons']), 
                      left_on='16 Beneficiary Full Name', right_on='16 Beneficiary Full Name',
                      how='left')
Repeated_Ben_Pivot_Final = Repeated_Ben_Pivot.iloc[:, 0:63]
print(Repeated_Ben_Pivot_Final)
# Repeated_Ben_Pivot = pd.merge(Missed_TPP_Flag, 
#                       Missed_TPP_Flag_Previous[["16 Beneficiary Full Name", "Repeated beneficiary name from Feb 23 data", "Reasons"]], 
#                       left_on='16 Beneficiary Full Name', right_on='16 Beneficiary Full Name',
#                       how ='left')
# To check for #NAs in "Repeated beneficiary name - Current" and send to Ops team
Repeated_Ben_Pivot_Final['Repeated beneficiary name - Current'] = Repeated_Ben_Pivot_Final['Repeated beneficiary name - Current'].astype('str')
# Beneficiary = ['nan', '']
Beneficiary = ['nan']
Missed_TPP_Flag_Final = Repeated_Ben_Pivot_Final[Repeated_Ben_Pivot_Final['Repeated beneficiary name - Current'].str.contains('|'.join(Beneficiary), na=False, case=False)]
print(Missed_TPP_Flag_Final)

# Repeated_Ben_Pivot_Final[Repeated_Ben_Pivot_Final['Repeated beneficiary name from Apr 23 data'] == 'nan']
# Repeated_Ben_Pivot_Final['Repeated beneficiary name from Apr 23 data'].isin(['nan'])
# Repeated_Ben_Pivot_Final['Repeated beneficiary name from Apr 23 data'].isnull()
# Repeated_Ben_Pivot_Final[Repeated_Ben_Pivot_Final['Repeated beneficiary name from Apr 23 data'].isnull()]

# Output
Missed_TPP_Flag_Final.to_excel("Output Missed_TPP_Flag_Final.xlsx", index=False)

# import difflib
# word = "learning"
# possibilities = ["love", "learn", "lean", "moving", "hearing"]
# n = 3
# cutoff = 0.7
# close_matches = difflib.get_close_matches(word, 
#                 possibilities, n, cutoff)
# print(close_matches)

