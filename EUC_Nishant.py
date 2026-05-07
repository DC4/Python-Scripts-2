# -*- coding: utf-8 -*-
"""
Created on Tue Mar 21 07:04:25 2023

@author: 1663801
"""

import selenium
from selenium import webdriver
from selenium.webdriver.common.by import By 
from selenium.webdriver.chrome.options import Options 
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import Select
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
import time
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import  expected_conditions as eC
from selenium.common.exceptions import TimeoutException as tE
import pandas as pd
from tkinter import Tk
from tkinter import filedialog
import logging
from datetime import date


#Function for column formating in output file
def get_col_widths(dataframe):
        return  [ max ( [len(str(s)) for s in dataframe[col].values] + [len(col)] ) for col in dataframe.columns ]

#Function which reads three files and merges them in single output file
def Funct():
       root=Tk()
       root.title('EUC')
       root.withdraw()
       root.attributes('-topmost',True)
       path=filedialog.askdirectory(title='Select Folder')
       logformat = '%(asctime)s, %(message)s'
       logging.basicConfig(filename=path+"/"+'EUC.log',format=logformat,datefmt='%Y-%m-%d,%H:%M:%S', level=logging.INFO)
       #Input the three file from selected folder
       file_1=path+"/"+"FM & TM Staff Regulatory Certificates and Licences - [RDM00552].xlsx"
       data=pd.read_excel(file_1,skiprows=11)
       data['License Code']=data['License Code'].str.split().apply(lambda x: x[0])
       file_2=path+"/"+"Regulator Licence and Certificate - [RDM00537].xlsx"
       data_1=pd.read_excel(file_2,skiprows=11)
    
       #Merging the two files based on Licence Code

       df=pd.merge(data,data_1,on='License Code',how='left')
       file_3=path+"/"+"Headcount Details Base Report.xlsx"
       # data_2=pd.read_excel(file_3,skiprows=4,usecols=['Employee Bank ID','Employee Name','Business Title Desc','Hire Date','As of Date','Location City Name','Supervisor Bank ID','Supervisor Name','Local Grade Desc','Business Function Desc','Business Function Level 5 Desc','Business Function Level 6 Desc','Business Section Desc','Business Unit Desc','Cost Centre CD','Cost Centre Manager ID','Cost Centre Manager Name','Country Name','Department Name','Global Business Function Desc','Global Grade Desc','Job CODE','Job Code Desc','Worker Type Desc','Department Entry Date','Contract End Date','Department CD','Business Division CD','Company Desc'])
       data_2=pd.read_excel(file_3,usecols=['Employee Bank ID','Employee Name','Business Title Desc','Hire Date','As of Date','Location City Name','Supervisor Bank ID','Supervisor Name','Local Grade Desc','Business Function Desc','Business Function Level 5 Desc','Business Function Level 6 Desc','Business Section Desc','Business Unit Desc','Cost Centre CD','Cost Centre Manager ID','Cost Centre Manager Name','Country Name','Global Business Function Desc','Global Grade Desc','Job Code','Job Code Desc','Worker Type Desc','Department Entry Date','Contract End Date','Business Division CD'])
       logging.info('Input Files:'+file_1+","+file_2+","+file_3)
       data_2=data_2.rename(columns={'Employee Bank ID':'Employee PSID'})

       #Merging HR File to the above merged file based on PSID

       df_2=pd.merge(df,data_2,on='Employee PSID',how='left')
       df_2=df_2.drop(['Remarks_y','Entity State_y','Creation Date_y','Last Modified Date_y'],axis=1)
       df_2=df_2.rename(columns={'Remarks_x':'Remarks','Entity State_x':'Entity State','Creation Date_x':'Creation Date','Last Modified Date_x':'Last Modified Date'})

       #Creating output File
       current_date=str(date.today())
       current_time=time.strftime("%H-%M-%S", time.localtime())
       excel_file_out='EUC'+'_'+current_date+'_'+current_time+'.xlsx'
       output=path+"//"+excel_file_out
       writer= pd.ExcelWriter(str(output), engine='xlsxwriter')
       df_2.to_excel(writer, sheet_name='Sheet1',index=False)
       workbook = writer.book
       ws=writer.sheets['Sheet1']
       #calling function for Column widht Formating
       for i, width in enumerate(get_col_widths(df_2)): 
               ws.set_column(i, i, width)
       #setting Text font and row format
       format1 = workbook.add_format({'bold': True, 'font_color': 'White',  'border' : 0, 'bg_color' : '#E9967A', 'align':'center'  }) ## format the first row
       ws.set_row(0, None, format1)
       writer.save()
       logging.info('Output File:'+excel_file_out)
       
       
def getfile():
    chrome_options = Options()
    chrome_options.add_argument("--disable-notifications")
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_experimental_option("prefs", {
        "download.default_directory": "C:\Temp\ccg_automation\selena",
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing_for_trusted_sources_enabled": False,
        "safebrowsing.enabled": False
    })
    
    # start the broswer
    driver = webdriver.Chrome(
        executable_path=r'C:\Users\1510806\Auto\chromedriver.exe',
        chrome_options=chrome_options)

    # got to RDM URL
    driver.get("https://rdm.global.standardchartered.com/rdm/newui/default/nav/index.html") ## Deal validator
    delay=5
    eValidate = WebDriverWait(driver, delay).until(eC.presence_of_element_located((By.XPATH, "/html/body/div[2]/div/div[3]/div/div/div[2]/form/div[1]/label")))
    # login
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[3]/div/div/div[2]/form/div[1]/label").click()
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[3]/div/div/div[2]/form/div[1]/input").send_keys("1510806")
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[3]/div/div/div[2]/form/div[2]/input").send_keys("Hanuman@999$")
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[3]/div/div/div[2]/form/button").click()
    time.sleep(10)
    delay=5
    driver.maximize_window()
    eValidate = WebDriverWait(driver, delay).until(eC.presence_of_element_located((By.XPATH, "/html/body/div[2]/div/div[6]/nav/ul/li[2]/a")))
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[6]/nav/ul/li[2]/a").click()
    time.sleep(20)
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[6]/div/div/div/div[1]/div/input").send_keys("Regulator Licence and Certificate")
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[6]/div/div/div/div[1]/span").click()
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[6]/div/div/div/div[2]/div[2]/div/div/div[2]/span").click()


    time.sleep(40)
    fr = driver.find_element( by=By.XPATH, value="//*[@Class='configui-2022263']")
    driver.switch_to.frame(fr)
    driver.find_element( by=By.XPATH, value="//a[@class='introjs-button introjs-skipbutton']").click()
    driver.find_element( by=By.XPATH, value="//button[@data-ember-action-362='362']").click()
    time.sleep(10)
    driver.find_element( by=By.XPATH, value="/html/body/div[3]/div[5]/div[18]/div[2]/div[3]/i[2]").click()
    time.sleep(20)
    #download second report
    driver.get("https://rdm.global.standardchartered.com/rdm/newui/default/nav/index.html") ## Homepage
    eValidate = WebDriverWait(driver, delay).until(eC.presence_of_element_located((By.XPATH, "/html/body/div[2]/div/div[6]/nav/ul/li[2]/a")))
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[6]/nav/ul/li[3]/a/i").click()
    time.sleep(20)
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[6]/div/div/div/div[2]/div/div/div").click()
    driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[6]/div/div/div/div[2]/div/div/div[8]/div[1]/span[2]").click()
    #driver.find_element( by=By.XPATH, value="/html/body/div[2]/div/div[6]/div/div/div/div[2]/div[2]/div/div/div[2]/span").click()
    fr = driver.find_element( by=By.XPATH, value="//*[@Class='configui-2022299']")
    driver.switch_to.frame(fr)
    time.sleep(25)
    driver.find_element( by=By.XPATH, value="/html/body/div[3]/div[5]/div[17]/div[2]/div[3]/i[2]").click()
    time.sleep(20) 
#Main Script which calls above functions
if __name__ == '__main__':
    import tkinter as tk
    # Create window
    window = tk.Tk()
    window.attributes('-topmost',True)
    window.title("Status")

    # Create label
    label_var = tk.StringVar()
    label_var.set('Program is running...')
    label = tk.Label(window, textvariable=label_var)
    label.pack()

    # Update and show window once
    window.update_idletasks()
    window.update()

    # Calling function
    getfile()
    Funct()

    # Get rid of window
    window.destroy()
    
    
    