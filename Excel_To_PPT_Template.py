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

# os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//AHA//Python_Data/Python_Input")
# Reference
# https://www.tutorialspoint.com/how-to-create-powerpoint-files-using-python

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop")

X = Presentation()

Layout = X.slide_layouts[0] 

########## Creating First Slide ##########

first_slide = X.slides.add_slide(Layout) # Adding first slide

first_slide.shapes.title.text = "Creating a powerpoint using Python"

first_slide.placeholders[1].text = "Created by Tutorialpoints"

X.save("First_presentation.pptx")

########## Creating Second Slide ##########

from pptx import Presentation
from pptx.util import Inches

Second_Layout = X.slide_layouts[5]

second_slide = X.slides.add_slide(Second_Layout)

second_slide.shapes.title.text = "Second slide"

textbox = second_slide.shapes.add_textbox(Inches(3), Inches(1.5),Inches(3), Inches(1))

textframe = textbox.text_frame

paragraph = textframe.add_paragraph()
paragraph.text = "This is a paragraph in the second slide!"

X.save("First_presentation.pptx")















