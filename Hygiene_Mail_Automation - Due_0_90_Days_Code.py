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

os.chdir("C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//Dion//Hygiene Tracking//Sep'22")

from datetime import date
import numpy as np

df1 = pd.read_excel('Original_Due_0_90_Days.xlsx', index_col=None, usecols=None)

df1 = pd.DataFrame(df1)

unique_BO = df1['Audit_Number'].unique()

for each in unique_BO:
    print (each)

# Renaming columns in Excel for running the script
dict = {'Action Current Status ': 'Action_Current_Status',
        'Summary of Update': 'Summary_of_Update',
        'If action is overdue, is Issue Closure at risk of overdue?': 'If_action_is_overdue_is_Issue_Closure_at_risk_of_overdue',
        'Type of Challenge faced': 'Type_of_Challenge_faced',
        'Expected resolution date': 'Expected_resolution_date',
        'ICP submission date (if ICP submitted post data cut off this month)': 'ICP_submission_date_if_ICP_submitted_post_data_cut_off_this_month'}
    
df1.rename(columns=dict,  inplace=True)


# auto fit column width
def get_col_widths(dataframe):
    # First we find the maximum length of the index column   
    idx_max = max([len(str(s)) for s in dataframe.index.values] + [len(str(dataframe.index.name))])
    # Then, we concatenate this to the max of the lengths of column name and its values for each column, left to right
    return [idx_max] + [max([len(str(s)) for s in dataframe[col].values] + [len(col)]) for col in dataframe.columns]

print ("CHECK THE DATASET and EXCEL Count so ALL ROWS ARE SENT FRO UPDATE and NO ITEMS ARE MISSED")

# To access cardnumbers one by one - include in for loop
for i in range(len(unique_BO)):
    # Framing data set unique to the Business Issue owner
    df2 = df1.loc[df1['Audit_Number'] == unique_BO[i]]
    Audit_Number = df2['Audit_Number'].iloc[0]
    Issue_Number = df2['Issue_Number'].iloc[0]
    Action_Current_Status  = df2['Action_Current_Status'].iloc[0]
    Summary_of_Update = df2['Summary_of_Update'].iloc[0]
    If_action_is_overdue_is_Issue_Closure_at_risk_of_overdue = df2['If_action_is_overdue_is_Issue_Closure_at_risk_of_overdue'].iloc[0]
    Type_of_Challenge_faced = df2['Type_of_Challenge_faced'].iloc[0]
    Expected_resolution_date = df2['Expected_resolution_date'].iloc[0]
    ICP_submission_date_if_ICP_submitted_post_data_cut_off_this_month = df2['ICP_submission_date_if_ICP_submitted_post_data_cut_off_this_month'].iloc[0]
    
    #today = date.today().strftime("%d-%m-%Y")
    today = date.today().strftime("%b %Y")
    outlook = win32.Dispatch('outlook.application')
    mail = outlook.CreateItem(0)

    # BO Data to be attached
    data_attach = df2.loc[df2['Audit_Number'] == unique_BO[i]]
    # Reset Index
    data_attach.reset_index(drop=True, inplace=True)
    # Check Shape of data for the BO
    print(data_attach.shape)


##############################################################################

    # Create a Pandas Excel writer using XlsxWriter as the engine.
    
    Excel_Name =  'C:/Users/1510806/OneDrive - Standard Chartered Bank/Desktop/CCG/Dion/Hygiene Tracking/Auto_Mail/' + ' Action Plan Tracking List ' + "- " + str(dt.datetime.today().strftime("%d%m%Y")) + "  " + "-" + "  "+ str(Audit_Number) + '.xlsx'
    
    writer = pd.ExcelWriter(Excel_Name, engine='xlsxwriter', datetime_format='mm/dd/yy')
    
    # Convert the dataframe to an XlsxWriter Excel object.
    data_attach.to_excel(writer, sheet_name='Sheet1', index=False)
    
    # Get the xlsxwriter workbook and worksheet objects.
    workbook  = writer.book
    worksheet = writer.sheets['Sheet1']
    
    # Format the column width automatically
    for i, width in enumerate(get_col_widths(data_attach)):
        worksheet.set_column(i, i, width)
    
    # Formatting the borders for the excel
    border_fmt = workbook.add_format({'bottom':1, 'top':1, 'left':1, 'right':1})
    worksheet.conditional_format(xlsxwriter.utility.xl_range(0, 0, len(data_attach), len(data_attach.columns)), {'type': 'no_errors', 'format': border_fmt})
    # Add a format. Light red fill with dark red text.
    #format1 = workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
    
    # Add a format. Light red fill with dark red text.
    format1 = workbook.add_format({'bg_color': '#ffffcc'})
    
    # Set the conditional format range.
    start_row = 0
    start_col = 0
    end_row = start_row
    end_cold = len(data_attach.columns)
    
    # Apply a conditional format to the cell range.
    worksheet.conditional_format(start_row, start_col, end_row, end_cold,
                                 {'type':     'cell',
                                  'criteria': '>',
                                  'value':    0,
                                  'format':   format1})

    
    # Close the Pandas Excel writer and output the Excel file.
    writer.save()

##############################################################################

    # Dynamic name change as per BO and excel creation fro attachment
    # data_attach.to_excel(r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//Dion//Hygiene Tracking//Auto_Mail//' + ' Action Plan Tracking List ' + "- " + dt.datetime.today().strftime("%d%m%Y") + "  " + "-" + "  "+ str(Audit_Number) + '.xlsx')
    
    # Adding the Data for each BO
    mail.Attachments.Add(r'C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//Dion//Hygiene Tracking//Auto_Mail//' + ' Action Plan Tracking List ' + "- " + dt.datetime.today().strftime("%d%m%Y") + "  " + "-" + "  "+ str(Audit_Number) + '.xlsx')
  
    # Including Transaction date in the subject to prevent overwriting of the mail while saving
    star = "**"
    subject =  'Please Action' + ' Open Audit Actions - '+ today + "  " + "-" + "  "+ "(" +str(Audit_Number)+ ")"
    # Recipients for to
    # To include all the unique list of audience
    to = []
    to_final = []
    unique_APO = df2['Action_Plan_Owner'].unique()
    unique_Bank_Ids = df2['Action_Plan_Owner'].str.extract('(\d+)').astype(int)
    to = [unique_Bank_Ids.iloc[0]]
    #to = list(df2['Action_Plan_Owner'].iloc[0])
    for x in range(1,len(df2)):
        to.append(unique_Bank_Ids.iloc[x])
    # using list comprehension
    listToStr = ', '.join([str(elem) for elem in to])
    listToStr = listToStr.replace("|", ";")
    listToStr = listToStr.replace(",", ";")
    listToStr = listToStr.replace("-", ";")
    listToStr = ';'.join(set(listToStr.split()))
    mail.To = listToStr
    #mail.To = df2['Action_Plan_Owner'].to_string()
    # mail.To = df2['Action_Plan_Owner'].iloc[0]
    mail.Subject = subject
    # Recipients for cc
    #recipients = ['Dinesh.Charan@sc.com', 'Xavier.Dionette-Marie@sc.com']
    recipients = ['Xavier.Dionette-Marie@sc.com']
    mail.CC = "; ".join(recipients)
    mail.Sensitivity = 3
    mail.HTMLBody = """
        <html>
        <body>
        Good Day,
        <br></br>
        <br>Please find attached Open Audit actions as of Sep 2022.  </br>
        <u style="text-decoration-color:red">
        <p style="color:red;"> <b> We see that you are assigned as an audit action owner for the attached audit item/s which are currently - Overdue or Due in the next 90 days.</b></p>
        </u>
        Requesting you to kindly provide the details regarding the audit item/s using the below table format, please do provide complete details for better clarity. This information will be used by CCIB. Thanks.
      <br>
     

<!DOCTYPE html>
 <html>
  <head>
    <title>Title of the document</title>
    <style>
      table,
      th,
      td {
        padding: 10px;
        border: 1px solid black;
        border-collapse: collapse;
      }
    </style>
  </head>
  <body>
    <table style="width:100%"">
      <tr style="background-color:#FFA500;">
        <th style="text-align:center" >Action Current Status</th>
        <th style="text-align:center" >Summary of Update (please provide in depth review on: due dates, current status updates and revised due dates (if applicable)</th>
        <th style="text-align:center" >If action is overdue, is Issue Closure at risk of overdue?</th>
        <th style="text-align:center" >Type of Challenge faced</th>
        <th style="text-align:center" >Expected resolution date</th>
        <th style="text-align:center" >ICP submission date (if ICP submitted post data cut off this month)</th>
      </tr>
      <tr style="width:100%"">
        <th style="text-align:center" > """    + '' +     """  </th>
        <th style="text-align:center" > """    + '' +     """  </th>
        <th style="text-align:center"> """     + '' +     """  </th>
        <th style="text-align:center" > """    + '' +     """  </th>
        <th style="text-align:center" > """    + '' +     """  </th>
        <th style="text-align:center" > """    + '' +     """  </th>
      </tr>   
    </table>
  </body>
</html>
        <p><b>Please provide your updates by 9 Sep 2022.</b></p>
        <br>Thanks & Regards,</br>
        <br>CCG - Business Management</br>
        </body>
        </html>
        """
        # mail.Display()
    name = str(subject)
    # Declaring directory to store draft mails
    mail.SaveAs('C://Users//1510806//OneDrive - Standard Chartered Bank//Desktop//CCG//Dion//Hygiene Tracking//Auto_Mail'+'//'+name+'.msg')
