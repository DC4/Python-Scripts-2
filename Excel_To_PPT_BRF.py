# -*- coding: utf-8 -*-
"""
Created on Tue Apr 18 16:37:17 2023

@author: 1510806
"""

import win32com.client as win32
import openpyxl
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
import pandas as pd
import win32com.client as win32
import time
import subprocess
import os
import glob
from pptx import Presentation
from pptx.util import Inches


# os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data/Python_Input")
# Reference
# https://www.tutorialspoint.com/how-to-create-powerpoint-files-using-python

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

X = Presentation()

Layout = X.slide_layouts[0]


# Read the needed data

Op_Risk_Events = pd.read_csv("Internal Risk Events.csv")
len(Op_Risk_Events)

# Ops Events
Events = Op_Risk_Events[Op_Risk_Events['Description'].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
Events1 = Op_Risk_Events[Op_Risk_Events['Related Risk Name'].str.contains('covid|pandemic|lock down|lockdown|wfh|home', na=False, case=False)]
print(Events)
print(Events1)
print ("Check column - 'Created On' - need to filter this for needed date")
Events.to_excel("Events.xlsx")
Events1.to_excel("Events1.xlsx")

# Subsetting to test only few rows
Events_New = Events[0:3]

# unique_Event_ID = Events['Event ID'].astype(int)
unique_Event_ID = Events_New['Event ID'].reset_index(drop = True)

for i in range(len(unique_Event_ID)):
    print(unique_Event_ID[i])
    
    # Framing data set unique to the Business Issue owner
    df2 = Events_New.loc[Events_New['Event ID'] == unique_Event_ID[i]]
    df2.reset_index(drop=True, inplace=True)
    Id = df2['Event ID'].iloc[0]
    Descr = df2['Description'].iloc[0]
    Event_ID = str(Id)
    Descr_str = str(Descr)
    
    ########## Creating First Slide ##########
    
    first_slide = X.slides.add_slide(Layout) # Adding first slide
    first_slide.shapes.title.text = Event_ID
    first_slide.placeholders[1].text = Descr_str
    X.save("BRF_Internal_Risk_presentation.pptx")
    
    ########## Creating Second Slide ##########
    
    Second_Layout = X.slide_layouts[5]
    second_slide = X.slides.add_slide(Second_Layout)
    second_slide.shapes.title.text = Event_ID
    textbox = second_slide.shapes.add_textbox(Inches(3), Inches(1.5),Inches(3), Inches(1))
    textframe = textbox.text_frame
    paragraph = textframe.add_paragraph()
    paragraph.text = Descr_str
    X.save("BRF_Internal_Risk_presentation.pptx")















