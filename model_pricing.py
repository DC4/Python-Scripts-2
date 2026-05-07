# -*- coding: utf-8 -*-
"""
Created on Thu Mar  9 20:47:18 2023

@author: 1659765
"""

#Import library
import pandas as pd
import numpy as np
import glob
#Import trade data
combined_trade=pd.DataFrame()
for f in glob.glob("*.csv"):
    df=pd.read_csv(f)
    combined_trade=combined_trade.append(df,ignore_index=True)

#Define function to extract trade data
def extract_trade(entity_name,entity_column,excel_name):
    combined_trade_trade_country=combined_trade[combined_trade[entity_column].isin(entity_name)]
    combined_trade_trade_country.to_excel("%s_Trade.xlsx"%excel_name,index=False)

#Extract trade data
extract_trade(["SC Securities Korea Limited","SCB Korea Ltd"],"entityName","Korea")
extract_trade(["SCB Taiwan Ltd (DBU)","SCB Taiwan Ltd (OBU)","SCB Taiwan Branch (DBU)","SCB Taiwan Branch (OBU)"],"entityName","Taiwan")
extract_trade(["Standard Chartered Bank(HK)Ltd"],"entityName","HK")
extract_trade(["Standard Chartered Bank (China) Limited"],"legalEntityName","CN")
extract_trade(["Standard Chartered Bank Kenya Limited"],"legalEntityName","KE")
extract_trade(["Standard Chartered Bank Uganda Limited"],"legalEntityName","UG")
extract_trade(["Standard Chartered Bank Tanzania Limited"],"legalEntityName","TZ")
extract_trade(["Standard Chartered Bank Angola SA"],"legalEntityName","AO")
extract_trade(["Standard Chartered Bank Mauritius Limited"],"legalEntityName","MU")
extract_trade(["Standard Chartered Bank South Africa"],"legalEntityName","ZA")
extract_trade(["Standard Chartered Bank Zimbabwe Limited"],"legalEntityName","ZW")
extract_trade(["Standard Chartered Bank Nigeria Limited"],"legalEntityName","NG")
extract_trade(["Standard Chartered Bank Gambia Limited"],"legalEntityName","GM")
extract_trade(["Standard Chartered Bank Sierra Leone Limited"],"legalEntityName","SL")
extract_trade(["Standard Chartered Bank Cameroon SA"],"legalEntityName","CM")
# New codes added on Jul 17
extract_trade(["Dubai Intl Finance Centre Br"],"legalEntityName","XD")
extract_trade(["SCB UAE Branch"],"legalEntityName","AE")
extract_trade(["SCB Bahrain Branch"],"legalEntityName","BH")
extract_trade(["SCB Jordan"],"legalEntityName","JO")
extract_trade(["SCB Oman Branch"],"legalEntityName","OM")
extract_trade(["SCB Pakistan Limited"],"legalEntityName","PK")
extract_trade(["SCB Qatar Branch"],"legalEntityName","QA")
extract_trade(["SCB Saudi Arabia"],"legalEntityName","SA")
extract_trade(["Standard Chartered New York Branch"],"legalEntityName","US")
extract_trade(["Standard Chartered Bank London"],"legalEntityName","GB")
extract_trade(["Standard Chartered Bank AG"],"legalEntityName","DE")


#Match with Sabre
entity_list=["Standard Chartered Bank(HK)Ltd","SC Securities Korea Limited","SCB Korea Ltd","SCB Japan Branch","SCB Taiwan Ltd (DBU)","SCB Taiwan Ltd (OBU)","SCB Taiwan Branch (DBU)","SCB Taiwan Branch (OBU)"]  
legalEntityName=["Standard Chartered Bank Kenya Limited","Standard Chartered Bank Uganda Limited","Standard Chartered Bank Tanzania Limited","Standard Chartered Bank Angola SA",
                 "Standard Chartered Bank Mauritius Limited","Standard Chartered Bank South Africa","Standard Chartered Bank Zimbabwe Limited","Standard Chartered Bank Nigeria Limited",
                 "Standard Chartered Bank Gambia Limited","Standard Chartered Bank Sierra Leone Limited","Standard Chartered Bank Cameroon SA", "Dubai Intl Finance Centre Br", "SCB UAE Branch", 
                 "SCB Bahrain Branch", "SCB Jordan", "SCB Oman Branch", "SCB Pakistan Limited", "SCB Qatar Branch", "SCB Saudi Arabia", "Standard Chartered New York Branch", 
                 "Standard Chartered Bank London", "Standard Chartered Bank AG"]

combined_trade=combined_trade[np.logical_or(combined_trade["entityName"].isin(entity_list),combined_trade["legalEntityName"].isin(legalEntityName))]
combined_trade["CONCAT"]=combined_trade["portfolioId"]+combined_trade["sourceSystem"]
combined_trade=combined_trade.drop_duplicates(subset=['CONCAT',"entityName"])
SABRE_adopt=pd.read_excel("SABRE_adopted portfolios.xlsx")

SABRE_adopt_list=SABRE_adopt["CONCAT"]
combined_trade_Vendor=combined_trade[~combined_trade["CONCAT"].isin(SABRE_adopt_list)]
combined_trade_Sabre=combined_trade[combined_trade["CONCAT"].isin(SABRE_adopt_list)]

combined_trade_Sabre=combined_trade_Sabre[["modelKey","entityName","legalEntityName"]]
combined_trade_Sabre=combined_trade_Sabre.drop_duplicates()
combined_trade_Sabre["modelKey"]=combined_trade_Sabre["modelKey"].str.replace('[','')
combined_trade_Sabre["modelKey"]=combined_trade_Sabre["modelKey"].str.replace(']','')

combined_trade_Sabre_Korea=combined_trade_Sabre[combined_trade_Sabre["entityName"]=="SCB Korea Ltd"]
combined_trade_Sabre_Korea_security=combined_trade_Sabre[combined_trade_Sabre["entityName"]=="SC Securities Korea Limited"]
combined_trade_Sabre_Hong_Kong=combined_trade_Sabre[combined_trade_Sabre["entityName"]=="Standard Chartered Bank(HK)Ltd"]
combined_trade_Sabre_JP=combined_trade_Sabre[combined_trade_Sabre["entityName"]=="SCB Japan Branch"]
combined_trade_Sabre_TW=combined_trade_Sabre[combined_trade_Sabre["entityName"].isin(["SCB Taiwan Ltd (DBU)","SCB Taiwan Ltd (OBU)","SCB Taiwan Branch (DBU)","SCB Taiwan Branch (OBU)"])]
combined_trade_Sabre_CN=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank (China) Limited"]
combined_trade_Sabre_KE=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Kenya Limited"]
combined_trade_Sabre_UG=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Uganda Limited"]
combined_trade_Sabre_TZ=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Tanzania Limited"]
combined_trade_Sabre_AO=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Angola SA"]
combined_trade_Sabre_MU=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Mauritius Limited"]
combined_trade_Sabre_ZA=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank South Africa"]
combined_trade_Sabre_ZW=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Zimbabwe Limited"]
combined_trade_Sabre_NG=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Nigeria Limited"]
combined_trade_Sabre_GM=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Gambia Limited"]
combined_trade_Sabre_SL=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Sierra Leone Limited"]
combined_trade_Sabre_CM=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank Cameroon SA"]
# New codes added on Jul 17
combined_trade_Sabre_XD=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Dubai Intl Finance Centre Br"]
combined_trade_Sabre_AE=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="SCB UAE Branch"]
combined_trade_Sabre_BH=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="SCB Bahrain Branch"]
combined_trade_Sabre_JO=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="SCB Jordan"]
combined_trade_Sabre_OM=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="SCB Oman Branch"]
combined_trade_Sabre_PK=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="SCB Pakistan Limited"]
combined_trade_Sabre_QA=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="SCB Qatar Branch"]
combined_trade_Sabre_SA=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="SCB Saudi Arabia"]
combined_trade_Sabre_US=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered New York Branch"]
combined_trade_Sabre_GB=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank London"]
combined_trade_Sabre_DE=combined_trade_Sabre[combined_trade_Sabre["legalEntityName"]=="Standard Chartered Bank AG"]

list_combined_trade_Sabre_Korea=combined_trade_Sabre_Korea.modelKey.values.tolist()

vendor_model=pd.read_excel("vendor-model.xlsx")
vendor_model=vendor_model.iloc[:,2:]

combined_trade_Vendor=combined_trade_Vendor[["sourceSystem","nativeProductId","tradeType","entityName","legalEntityName"]]
combined_trade_Vendor=combined_trade_Vendor.drop_duplicates()
combined_trade_Vendor.set_axis(axis=1,labels=["SOURCE_SYSTEM","PRODUCT_CODE","TRADEABLE","entityName","legalEntityName"])
combined_list_vendor=combined_trade_Vendor.merge(vendor_model,"left")


combined_trade_Vendor_Korea=combined_trade_Vendor[combined_trade_Vendor["entityName"]=="SCB Korea Ltd"]
combined_trade_Vendor_Korea_security=combined_trade_Vendor[combined_trade_Vendor["entityName"]=="SC Securities Korea Limited"]
combined_trade_Vendor_Hong_Kong=combined_trade_Vendor[combined_trade_Vendor["entityName"]=="Standard Chartered Bank(HK)Ltd"]
combined_trade_Vendor_JP=combined_trade_Vendor[combined_trade_Vendor["entityName"]=="SCB Japan Branch"]
combined_trade_Vendor_TW=combined_trade_Vendor[combined_trade_Vendor["entityName"].isin(["SCB Taiwan Ltd (DBU)","SCB Taiwan Ltd (OBU)","SCB Taiwan Branch (DBU)","SCB Taiwan Branch (OBU)"])]
combined_trade_Vendor_CN=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank (China) Limited"]
combined_trade_Vendor_KE=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Kenya Limited"]
combined_trade_Vendor_UG=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Uganda Limited"]
combined_trade_Vendor_TZ=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Tanzania Limited"]
combined_trade_Vendor_AO=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Angola SA"]
combined_trade_Vendor_MU=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Mauritius Limited"]
combined_trade_Vendor_ZA=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank South Africa"]
combined_trade_Vendor_ZW=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Zimbabwe Limited"]
combined_trade_Vendor_NG=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Nigeria Limited"]
combined_trade_Vendor_GM=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Gambia Limited"]
combined_trade_Vendor_SL=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Sierra Leone Limited"]
combined_trade_Vendor_CM=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank Cameroon SA"]
# New codes added on Jul 17
combined_trade_Vendor_XD=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Dubai Intl Finance Centre Br"]
combined_trade_Vendor_AE=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="SCB UAE Branch"]
combined_trade_Vendor_BH=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="SCB Bahrain Branch"]
combined_trade_Vendor_JO=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="SCB Jordan"]
combined_trade_Vendor_OM=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="SCB Oman Branch"]
combined_trade_Vendor_PK=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="SCB Pakistan Limited"]
combined_trade_Vendor_QA=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="SCB Qatar Branch"]
combined_trade_Vendor_SA=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="SCB Saudi Arabia"]
combined_trade_Vendor_US=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered New York Branch"]
combined_trade_Vendor_GB=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank London"]
combined_trade_Vendor_DE=combined_trade_Vendor[combined_trade_Vendor["legalEntityName"]=="Standard Chartered Bank AG"]


#Can be replaced with a function through dictionary method to keep it clearner but I was rushing to complete this before leaving
with pd.ExcelWriter('Hong Kong.xlsx') as writer:
    combined_trade_Sabre_Hong_Kong.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_Hong_Kong.to_excel(writer, sheet_name='Vendor',index=False)

with pd.ExcelWriter('Korea.xlsx') as writer:
    combined_trade_Sabre_Korea.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_Korea.to_excel(writer, sheet_name='Vendor',index=False)

with pd.ExcelWriter('Korea_securities.xlsx') as writer:
    combined_trade_Sabre_Korea_security.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_Korea_security.to_excel(writer, sheet_name='Vendor',index=False)

with pd.ExcelWriter('TW.xlsx') as writer:
    combined_trade_Sabre_TW.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_TW.to_excel(writer, sheet_name='Vendor',index=False)

with pd.ExcelWriter('CN.xlsx') as writer:
    combined_trade_Sabre_CN.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_CN.to_excel(writer, sheet_name='Vendor',index=False)
    
with pd.ExcelWriter('KE.xlsx') as writer:
    combined_trade_Sabre_KE.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_KE.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('UG.xlsx') as writer:
    combined_trade_Sabre_UG.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_UG.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('KE.xlsx') as writer:
    combined_trade_Sabre_KE.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_KE.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('UG.xlsx') as writer:
    combined_trade_Sabre_UG.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_UG.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('TZ.xlsx') as writer:
    combined_trade_Sabre_TZ.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_TZ.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('AO.xlsx') as writer:
    combined_trade_Sabre_AO.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_AO.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('MU.xlsx') as writer:
    combined_trade_Sabre_MU.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_MU.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('ZA.xlsx') as writer:
    combined_trade_Sabre_ZA.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_ZA.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('ZW.xlsx') as writer:
    combined_trade_Sabre_ZW.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_ZW.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('NG.xlsx') as writer:
    combined_trade_Sabre_NG.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_NG.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('GM.xlsx') as writer:
    combined_trade_Sabre_GM.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_GM.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('SL.xlsx') as writer:
    combined_trade_Sabre_SL.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_SL.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('CM.xlsx') as writer:
    combined_trade_Sabre_CM.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_CM.to_excel(writer, sheet_name='Vendor',index=False)
# New codes added on Jul 17
with pd.ExcelWriter('XD.xlsx') as writer:
    combined_trade_Sabre_XD.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_XD.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('AE.xlsx') as writer:
    combined_trade_Sabre_AE.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_AE.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('BH.xlsx') as writer:
    combined_trade_Sabre_BH.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_BH.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('JO.xlsx') as writer:
    combined_trade_Sabre_JO.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_JO.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('OM.xlsx') as writer:
    combined_trade_Sabre_OM.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_OM.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('PK.xlsx') as writer:
    combined_trade_Sabre_PK.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_PK.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('QA.xlsx') as writer:
    combined_trade_Sabre_QA.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_QA.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('SA.xlsx') as writer:
    combined_trade_Sabre_SA.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_SA.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('US.xlsx') as writer:
    combined_trade_Sabre_US.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_US.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('GB.xlsx') as writer:
    combined_trade_Sabre_GB.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_GB.to_excel(writer, sheet_name='Vendor',index=False)
with pd.ExcelWriter('DE.xlsx') as writer:
    combined_trade_Sabre_DE.to_excel(writer, sheet_name='Cortex - SabreAdopted & Native',index=False)
    combined_trade_Vendor_DE.to_excel(writer, sheet_name='Vendor',index=False)