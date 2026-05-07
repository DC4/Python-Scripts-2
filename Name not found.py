# -*- coding: utf-8 -*-
"""
Spyder Editor

This is a temporary script file.
"""

print ("Hello")

# import pandas
import pandas as pd
import os

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

# read csv data
df1 = pd.read_excel('May.xlsx')
print(df1.shape)
df2 = pd.read_excel('June.xlsx')
print(df2.shape)
  
# print(df1)
# print(df2)

df1.drop_duplicates(subset=['AP_ID', 'Remark'], keep='last', inplace=True)
df2.drop_duplicates(subset=['AP_ID', 'Remark', 'Action_Plan_Owner'], keep='last', inplace=True)
print(df1.shape)
print(df2.shape)
   
# Comparing all AP_IDs of current month with PRevious month and getting Remarks from Previous Month
Left_join = pd.merge(df2, 
                      df1, 
                      on ='AP_ID', 
                      how ='left')
# Renaming the columns accordingly
Left_join.columns = ['AP_ID', 'Remark', 'Action_Plan_Owner', 'Remark_New']
# Head of the data
Left_join.head(10)
# Output the excel for reference
Left_join.to_excel("Left_join.xlsx")

# Creating Subset from the Left_join dataframe with only 'Action_Plan_Owner' & 'Remark_New'
df3 = Left_join[["Action_Plan_Owner", "Remark_New"]]
df3

# Fetch the List dataset
df4 = pd.read_excel('List_Updated.xlsx')
df4

# Append the List dataset with the subset
print(df3.shape)
print(df4.shape)
df5 = df3.append(df4)
print(df5.shape)

# Removing duplicates
df5.drop_duplicates(subset=['Action_Plan_Owner', 'Remark_New'], keep='last', inplace=True)
print(df5.shape)

# Fetch the List dataset
df6 = pd.read_excel('Name_To_Be_Found.xlsx')
df6

# Comparing all Action_Plan_Owner from df5 and obtaining the Remarks for df6
Name_Find = pd.merge(df6, 
                      df5, 
                      on ='Action_Plan_Owner', 
                      how ='left')
print(Name_Find.shape)
Name_Find.drop_duplicates(subset=['AP_ID', 'Action_Plan_Owner', 'Remark_New'], keep='last', inplace=True)
print(Name_Find.shape)

# Output the excel for reference
Name_Find.to_excel("Name_Found.xlsx")

# Update the New Name found in the list
df7 = Name_Find[["Action_Plan_Owner", "Remark_New"]]
df8 = df4.append(df7)
print(df4.shape)
print(df7.shape)
print(df8.shape)

# Removing duplicates
df8.drop_duplicates(subset=['Action_Plan_Owner', 'Remark_New'],  keep='last', inplace=True)
print(df8.shape)

# Output the excel for reference
df8.to_excel("List_Updated.xlsx")

