# -*- coding: utf-8 -*-
"""
Created on Wed Apr  9 22:25:05 2025

@author: 1510806
"""

# import pandas
# import pandas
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
import time 

# https://www.w3resource.com/python-exercises/string/python-data-type-string-exercise-92.php
# https://community.dataquest.io/t/sequencematcher-ratio-to-match-two-dataframe-with-the-best-ratio/551070

# Import the difflib module for computing string similarity
import difflib

# Define a function to calculate the similarity ratio between two strings
def string_similarity(str1, str2):
    # Create a SequenceMatcher object with the lowercase versions of the input strings
    result = difflib.SequenceMatcher(a=str1.lower(), b=str2.lower())
    
    # Return the similarity ratio between the two strings
    return result.ratio()

# Initialize two strings for comparison
str1 = 'Python Exercises'
str2 = 'Python Exercises'

str1 = "cpe:2.3:a:smartbear:zephyr_enterprise:*:*:*:*:*:*:*:*"
str2 = "cpe:2.3:a:smartbear:zephyr_enterprise:7.15.0:*:*:*:*:*:*:* (Official)"

# Print the original strings
print("Original string:")
print(str1)
print(str2)

# Print a message indicating the similarity between the two strings
print("Similarity between two said strings:")
print(string_similarity(str1, str2))

#### Main Code ####

# os.chdir('C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\FSR KT\\Py_Workings')
os.chdir('C:\\Users\\1510806\\OneDrive - Standard Chartered Bank\\Desktop\\SPM - VM SVLM\\SPM - BAU\\2 - CPE Match')

# Reading the Raw Riz KCI File with all data
# Today = pd.ExcelFile('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//SPM - VM SVLM//FSR KT//Py_Workings//Today.xlsx')
df = pd.ExcelFile('dump_1_of_150_trm_products.xlsx')
df = pd.read_excel(df, 'Product to CPE mappings')
print("Shape of Today: ", df.shape)
# df['diff'] = (~df['CPEs'].isin(df['VulnDB'])).astype(int)
df['Similarity_Score'] = ''

from difflib import SequenceMatcher
def similar(a, b):
    ratio = SequenceMatcher(None, a, b).ratio()
    return ratio
# order = []
# score = []
for index, row in df.iterrows():
    # print("index", index)
    # print("row", row)
    a = str(row['CPEs'])
    b = str(row['VulnDB'])
    # a = [row['CPEs'] for index in df]
    # b  = [row['VulnDB'] for index in df]
    df['Similarity_Score'][index] = similar(a,b)
    # print(row['Similarity'])
    # maxima = [similar(row['CPEs'], row['VulnDB']) for j in df]
    # maxima = similar(row['CPEs'], row['VulnDB'])
    # best_ratio = max(maxima)
# df2 = df.iloc[order].reset_index()
# merge = pd.concat([df, df2], axis=1)
df.columns
df = df.drop('Unnamed: 4', axis=1)
df.to_excel("CPE_Comparison.xlsx")


# # Repeat the process with different pairs of strings
# str1 = 'Python Exercises'
# str2 = 'Python Exercise'
# print("\nOriginal string:")
# print(str1)
# print(str2)
# print("Similarity between two said strings:")
# print(string_similarity(str1, str2))

# str1 = 'Python Exercises'
# str2 = 'Python Ex.'
# print("\nOriginal string:")
# print(str1)
# print(str2)
# print("Similarity between two said strings:")
# print(string_similarity(str1, str2))

# str1 = 'Python Exercises'
# str2 = 'Python'
# print("\nOriginal string:")
# print(str1)
# print(str2)
# print("Similarity between two said strings:")
# print(string_similarity(str1, str2))

# str1 = 'Python Exercises'
# str2 = 'Java Exercises'
# print("\nOriginal string:")
# print(str1)
# print(str2)
# print("Similarity between two said strings:")
# print(string_similarity(str1, str2)) 
