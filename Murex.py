# -*- coding: utf-8 -*-
"""
Created on Tue Jan 10 12:31:53 2023

@author: 1510806
"""

##### MUREX ####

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
import pandas as pd
import numpy as np
import xlsxwriter
from datetime import date
import numpy as np
from pandas.tseries.offsets import *

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//MUREX//Py_Data")

# With data test
Base = pd.read_excel('Decommissioned Murex model control_20230203 00.00.00.xlsx')
# Empty file
#Base = pd.read_excel('Decommissioned Murex model control_20230109 00.00.00.xlsx')
Base.head()

today = date.today()
d4 = today.strftime("%b-%d-%Y")

# Checking if report has data or not
if len(Base) > 0:
    Base['Instrument_Common.ISDA_Taxonomy'] = Base['Instrument_Common.ISDA_Taxonomy'].str.strip()
    Base['Instrument_Common.Source_System_Instrument_Type'] = Base['Instrument_Common.Source_System_Instrument_Type'].str.strip()
    Base["CONCAT"] = Base["Instrument_Common.ISDA_Taxonomy"].astype(str) + Base["Instrument_Common.Source_System_Instrument_Type"].astype(str)
    # SSDR
    SSDR = pd.read_excel('SSDR_mapping.xlsx')
    SSDR['CONCAT'] = SSDR['CONCAT'].str.strip()
    # Vlookup
    inner_join = pd.merge(Base, 
                          SSDR[['CONCAT','model key']], 
                          on ='CONCAT', 
                          how ='inner')
    Final_Data = inner_join
    print(Final_Data)
    Final_Data.to_excel("Murex_Decom_Final_Data.xlsx", index=False)
    
    # Sleep for 3 seconds for the excel to be available in the folder
    # time.sleep(10)
    # Mailing to the needed audience
    
    directory = os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//MUREX//Py_Data")
    for i in os.listdir(directory):
        if (i == 'Murex_Decom_Final_Data.xlsx'):
            today = date.today().strftime("%b %Y")
            outlook = win32.Dispatch('outlook.application')
            mail = outlook.CreateItem(0)
            # mail.Attachments.Add(i)
            mail.Attachments.Add(r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//MUREX//Py_Data//' +  i)
            # Including Transaction date in the subject to prevent overwriting of the mail while saving
            star = "**"
            subject =  'Murex Decommission - Data download from SSDR - ' + d4
            #subject =  'Bluejeans Recording Check - Aug - 2022 - ' + ' User' + "  " + "-" + "  " +  str(Bank_Id) + "  " + "-" + "  " +  str(Staff_Name)
            # mail.To = str(df2['Bank_Id'].iloc[0])
            recipients = ['Tan, Nicholas <Nicholas.Tan@sc.com>; Reczek, Cosette <Cosette.Reczek@sc.com>']
            mail.To = "; ".join(recipients)
            mail.Subject = subject
            # Recipients for cc
            #recipients = ['Dinesh.Charan@sc.com', 'Xavier.Dionette-Marie@sc.com']
            recipients = ['Lee, Hoe Ming <Lee.Hoe-Ming@sc.com>; Dionette Marie, Xavier <Xavier.Dionette-Marie@sc.com>; Sarabudeen, Mohamed Yousuf <Mohamed-Yousuf.Sarabudeen@sc.com>']
            mail.CC = "; ".join(recipients)
            mail.Sensitivity = 3
            #df2 = df2.reset_index(drop=True)
            #result = df2.to_html()
            mail.HTMLBody = """
                <html>
                <body>
                Dear Nicholas & Cosette,
                <br></br>
                <br>Morning. </br>
                <br></br>
                <br>Please find the attached for your further action. </br>
                <br></br>
                <br>Thanks & Regards,</br>
                <br>CCG BMG</br>
                </body>
                </html>
                """
                # mail.Display()
            name = str(subject)
            # Declaring directory to store draft mails
            mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//MUREX//Py_Data'+'//'+name+'.msg')
        else:
            #print ("Checking for the latest attachment file...")
            pass
else:
    print ("No Base data available")
