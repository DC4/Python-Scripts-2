
# coding: utf-8

# In[2]:

# Importing Libraries
import numpy as np 
import pandas as pd

import os
# Changing the CWD
os.chdir('C:/Users/1510806/OneDrive - Standard Chartered Bank/Desktop/Practise')
 
# Printing CWD after
(os.getcwd())

# Import dataset
dataset = pd.read_csv('Bank_Data_Analysis.csv')


# In[3]:

# Analysing Dataset
dataset.head(4)


# In[4]:

len(dataset)


# In[ ]:

#library to clean data
import re

# Natural Language Tool Kit
import socket
socket.getaddrinfo('localhost', 8080)
import nltk

nltk.download()
nltk.download('stopwords')

# to remove stopword
from nltk.corpus import stopwords

# for Stemming propose
from nltk.stem.porter import PorterStemmer

# Initialize empty array
# to append clean text
corpus = []


# In[24]:

# df = dataset
# dataset = df.loc[df['Consumer complaint narrative'].notnull()]


# In[25]:

# len(df)
len(dataset)
# dataset.head()


# In[26]:

# Replacing commas and other symbols with space to perform sentiment Analysis
re.sub('[^a-zA-Z]', ' ', dataset['Consumer complaint narrative'][9496])


# In[27]:

# Converting the column 'Consumer complaint narrative' to String
dataset['Consumer complaint narrative']=dataset['Consumer complaint narrative'].apply(str)


# In[28]:

# Forming the corpus from entire dataset
for i in range(0, len(dataset)):
     
    # column : "Review", row ith
    review = re.sub('[^a-zA-Z]', ' ', dataset['Consumer complaint narrative'][i])
     
    # convert all cases to lower cases
    review = review.lower()
     
    # split to array(default delimiter is " ")
    review = review.split()
     
    # creating PorterStemmer object to
    # take main stem of each word
    ps = PorterStemmer()
     
    # loop for stemming each word
    # in string array at ith row   
    review = [ps.stem(word) for word in review
                if not word in set(stopwords.words('english'))]
                 
    # rejoin all string array elements
    # to create back into a string
    review = ' '.join(review) 
     
    # append each string to create
    # array of clean text
    corpus.append(review)


# In[ ]:

corpus_backup = corpus


# In[ ]:

np.unique(corpus)


# In[ ]:

from sklearn.feature_extraction.text import CountVectorizer
word_vectorizer = CountVectorizer(ngram_range=(1,2), analyzer='word')
sparse_matrix = word_vectorizer.fit_transform(corpus)
frequencies = sum(sparse_matrix).toarray()[0]
# frequencies = sum(sparse_matrix).data
pd.DataFrame(frequencies, index=word_vectorizer.get_feature_names(), columns=['frequency'])


# In[ ]:

ll = pd.DataFrame(frequencies, index=word_vectorizer.get_feature_names(), columns=['frequency'])
ll.head(5)
ll.to_csv('ll.csv')


# In[ ]:

# Python program to convert a list to string

# Function to convert  
def listToString(s): 
    
    # initialize an empty string
    str1 = "" 
    
    # traverse in the string  
    for ele in s: 
        str1 += ele  
    
    # return string  
    return str1 
        

# Driver code    
dff = (listToString(corpus)) 
dff


# In[ ]:


# Python code to find frequency of each word
df_final = []

def freq(str):
  
    # break the string into list of words 
    str = str.split()         
    str2 = []
  
    # loop till string values present in list str
    for i in str:             
  
        # checking for the duplicacy
        if i not in str2:
  
            # insert value in str2
            str2.append(i) 
              
    for i in range(0, len(str2)):
      #fff = ''.join(('Frequency of', str2[i], 'is :', str.count(str2[i])))
      #df_final.append(fff)
        # count the frequency of each word(present 
        # in str2) in str and print
        # print('Frequency of', str2[i], 'is :', str.count(str2[i]))
        aa = "Frequency of" + str2[i] + "is :" + "{}".format(str.count(str2[i]))
        df_final.append(aa)
        # df_final.append(('Frequency of', str2[i], 'is :', str.count(str2[i])))
        
def main():
    str = dff
    freq(str)                    
  
if __name__=="__main__":
    main()             # call main function


# In[ ]:

type(df_final)
df_final[1:5]

df_final_1 = pd.DataFrame(df_final) 
    
# saving the dataframe 
df_final_1.to_csv('df_final_1.csv')


# In[ ]:


# Bigram / Trigram

import pandas as pd
df = pd.DataFrame(corpus)
df.columns = ['reviews']


# In[ ]:

from textblob import TextBlob
df['polarity'] = df['reviews'].apply(lambda x: TextBlob(x).polarity)
df['subjective'] = df['reviews'].apply(lambda x: TextBlob(x).subjectivity)


# In[ ]:

df
df.to_csv('polarity_subjectivity.csv')


# In[ ]:

from nltk.corpus import stopwords
stoplist = stopwords.words('english') + ['though']


# In[ ]:

# Dump


d['Company response to consumer'] = d['Company response to consumer'].replace(['Closed with explanation'],'1')
d['Company response to consumer'] = d['Company response to consumer'].replace(['Closed with monetary relief'],'2')
d['Company response to consumer'] = d['Company response to consumer'].replace(['Closed with non-monetary relief'],'3')
d['Company response to consumer'] = d['Company response to consumer'].replace(['Closed'],'4')
d['Company response to consumer'] = d['Company response to consumer'].replace(['Closed without relief'],'5')
d['Company response to consumer'] = d['Company response to consumer'].replace(['Closed with relief'],'6')
d['Company response to consumer'] = d['Company response to consumer'].replace(['In progress'],'7')
d['Company response to consumer'] = d['Company response to consumer'].replace(['Untimely response'],'8')


d['Submitted via'] = d['Submitted via'].replace(['Web'],'1')
d['Submitted via'] = d['Submitted via'].replace(['Referral'],'2')
d['Submitted via'] = d['Submitted via'].replace(['Phone'],'3')
d['Submitted via'] = d['Submitted via'].replace(['Postal mail'],'4')
d['Submitted via'] = d['Submitted via'].replace(['Fax'],'5')
d['Submitted via'] = d['Submitted via'].replace(['Email'],'6')

d['Issue'] = d['Issue'].replace(['Account opening, closing, or management'],'1')
d['Issue'] = d['Issue'].replace(['Deposits and withdrawals'],'2')
d['Issue'] = d['Issue'].replace(['Problems caused by my funds being low'],'3')
d['Issue'] = d['Issue'].replace(['Making/receiving payments, sending money'],'4')
d['Issue'] = d['Issue'].replace(['Using a debit or ATM card'],'5')


d['Sub-product'] = d['Sub-product'].replace(['(CD) Certificate of deposit'],'1')
d['Sub-product'] = d['Sub-product'].replace(['Cashing a check without an account'],'2')
d['Sub-product'] = d['Sub-product'].replace(['Checking account'],'3')
d['Sub-product'] = d['Sub-product'].replace(['Other bank product/service'],'4')
d['Sub-product'] = d['Sub-product'].replace(['Savings account'],'5')


d['Product'] = d['Product'].replace(['Bank account or service'],'1')

d['Date_received'] = pd.DatetimeIndex(d['Date received']).month
d['Date_sent_to_company'] = pd.DatetimeIndex(d['Date sent to company']).month




# ReScaling
# 1.convert the column value of the dataframe as floats
df_train['Product'] = df_train['Product'].values.astype(float)
df_train['Sub-product'] = df_train['Sub-product'].values.astype(float)
df_train['Issue'] = df_train['Issue'].values.astype(float)
df_train['Company'] = df_train['Company'].values.astype(float)
df_train['State'] = df_train['State'].values.astype(float)
df_train['Consumer consent provided?'] = df_train['Consumer consent provided?'].values.astype(float)
df_train['Submitted via'] = df_train['Submitted via'].values.astype(float)
df_train['Company response to consumer'] = df_train['Company response to consumer'].values.astype(float)
df_train['Timely response?'] = df_train['Timely response?'].values.astype(float)
df_train['Consumer disputed?'] = df_train['Consumer disputed?'].values.astype(float)
df_train['Date_received'] = df_train['Date_received'].values.astype(float)

#create a min max processing object

min_max_scaler = preprocessing.MinMaxScaler()
scaled_array = min_max_scaler.fit_transform(df_train)

#convert the scaled array to dataframe

df_train = pd.DataFrame(scaled_array)
df_train

# adding column name to the respective columns
df_train.columns =['Product', 'Sub-product', 'Issue', 'Company', 'State', 'Consumer consent provided?', 'Submitted via', 'Company response to consumer', 'Timely response?', 'Consumer disputed?', 'Date_received']


# In[ ]:

# Logistic Regression
# Multiple Regression

# Importing Needed Libraries
import numpy as np 
import pandas as pd
from sklearn import preprocessing
import matplotlib.pyplot as plt 
plt.rc("font", size=14)
from sklearn.linear_model import LogisticRegression
from sklearn.model_selection import train_test_split
import seaborn as sns
sns.set(style="white")
sns.set(style="whitegrid", color_codes=True)

# Import the dataset
dataset = pd.read_csv('Bank_Complaints 2.csv')


# In[ ]:

# Checking the Shape of the data
print(dataset.shape)


# In[ ]:

d.head()


# In[ ]:

# Multiple Regression
d = dataset

# Encoding
# d['State_New'] = d['State'].astype(int)
from sklearn.preprocessing import LabelEncoder
LE = LabelEncoder()
d['Date received'] = pd.DatetimeIndex(d['Date received']).month
d['Date sent to company'] = pd.DatetimeIndex(d['Date sent to company']).month
d = d.drop(['Date received', 'Date sent to company', 'ZIP code', 'Complaint ID'], axis = 1)
d['Product'] = LE.fit_transform(d['Product'])
d['Sub-product'] = LE.fit_transform(d['Sub-product'])
d['Issue'] = LE.fit_transform(d['Issue'])
d['Submitted via'] = LE.fit_transform(d['Submitted via'])
d['Company response to consumer'] = LE.fit_transform(d['Company response to consumer'])
d['State'] = LE.fit_transform(d['State'])
d['Company'] = LE.fit_transform(d['Company'])
d['Timely response?'] = LE.fit_transform(d['Timely response?'])
# d['Consumer disputed?'] = LE.fit_transform(d['Consumer disputed?'])
d['Consumer consent provided?'] = LE.fit_transform(d['Consumer consent provided?'])
# d['ZIP code'] = LE.fit_transform(d['ZIP code'])


# Dropping Columns which are empty or which are comments
d = d.drop(['Sub-issue', 'Consumer complaint narrative', 'Company public response', 'Tags'], axis = 1)
d['Consumer disputed?'] = d['Consumer disputed?'].fillna('No')
d['Consumer disputed?'] = LE.fit_transform(d['Consumer disputed?'])

x = d.drop('Consumer disputed?',axis=1)
y = d['Consumer disputed?']


# Splitting Data
# importing train_test_split from sklearn
from sklearn.model_selection import train_test_split
# splitting the data
x_train, x_test, y_train, y_test = train_test_split(x, y, test_size = 0.2, random_state = 42)

# Applying Model
# importing module
from sklearn.linear_model import LinearRegression
# creating an object of LinearRegression class
LR = LinearRegression()
# fitting the training data
LR.fit(x_train,y_train)

y_prediction =  LR.predict(x_test)
y_prediction

# importing r2_score module
from sklearn.metrics import r2_score
from sklearn.metrics import mean_squared_error
# predicting the accuracy score
score=r2_score(y_test,y_prediction)
print("r2 socre is ",score)
print("mean_sqrd_error is==",mean_squared_error(y_test,y_prediction))
print("root_mean_squared error of is==",np.sqrt(mean_squared_error(y_test,y_prediction)))


# In[ ]:

# example of correlation feature selection for numerical data
from sklearn.datasets import make_regression
from sklearn.model_selection import train_test_split
from sklearn.feature_selection import SelectKBest
from sklearn.feature_selection import f_regression
from matplotlib import pyplot

# feature selection
def select_features(X_train, y_train, X_test):
# configure to select all features
fs = SelectKBest(score_func=f_regression, k='all')
# learn relationship from training data
fs.fit(X_train, y_train)
# transform train input data
X_train_fs = fs.transform(X_train)
# transform test input data
X_test_fs = fs.transform(X_test)
return X_train_fs, X_test_fs, fs

# load the dataset
X = d.drop('Consumer disputed?',axis=1)
y = d['Consumer disputed?']
# X, y = make_regression(n_samples=1000, n_features=100, n_informative=10, noise=0.1, random_state=1)
# split into train and test sets
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.33, random_state=1)
# feature selection
X_train_fs, X_test_fs, fs = select_features(X_train, y_train, X_test)
# what are scores for the features
for i in range(len(fs.scores_)):
print('Feature %d: %f' % (i, fs.scores_[i]))
# plot the scores
pyplot.bar([i for i in range(len(fs.scores_))], fs.scores_)
pyplot.show()
list(X_test.columns)


# In[ ]:

# Multiple regression model 2
from sklearn.model_selection import train_test_split
# Multiple Regression
d = dataset

# Encoding
# d['State_New'] = d['State'].astype(int)
from sklearn.preprocessing import LabelEncoder
LE = LabelEncoder()
d['Date received'] = pd.DatetimeIndex(d['Date received']).month
d['Date sent to company'] = pd.DatetimeIndex(d['Date sent to company']).month
d = d.drop(['Date received', 'Date sent to company', 'ZIP code', 'Complaint ID'], axis = 1)
d['Product'] = LE.fit_transform(d['Product'])
d['Sub-product'] = LE.fit_transform(d['Sub-product'])
d['Issue'] = LE.fit_transform(d['Issue'])
d['Submitted via'] = LE.fit_transform(d['Submitted via'])
d['Company response to consumer'] = LE.fit_transform(d['Company response to consumer'])
d['State'] = LE.fit_transform(d['State'])
d['Company'] = LE.fit_transform(d['Company'])
d['Timely response?'] = LE.fit_transform(d['Timely response?'])
# d['Consumer disputed?'] = LE.fit_transform(d['Consumer disputed?'])
d['Consumer consent provided?'] = LE.fit_transform(d['Consumer consent provided?'])
# d['ZIP code'] = LE.fit_transform(d['ZIP code'])

# Dropping Columns which are empty or which are comments
d = d.drop(['Sub-issue', 'Consumer complaint narrative', 'Company public response', 'Tags'], axis = 1)
d['Consumer disputed?'] = d['Consumer disputed?'].fillna('No')
d['Consumer disputed?'] = LE.fit_transform(d['Consumer disputed?'])

# We specify random seed so that the train and test data set always have the same rows, respectively
np.random.seed(0)
df_train, df_test = train_test_split(d, train_size = 0.7, test_size = 0.3, random_state = 100)


# Dividing the training data set into X and Y
y_train = df_train.pop('Consumer disputed?')
X_train = df_train

#Build a linear model
import statsmodels.api as sm
X_train_lm = sm.add_constant(X_train)
lr_1 = sm.OLS(y_train, X_train_lm).fit()
lr_1.summary()


# In[ ]:

# Checking for the VIF values of the variables. 
from statsmodels.stats.outliers_influence import variance_inflation_factor

# Creating a dataframe that will contain the names of all the feature variables and their VIFs
vif = pd.DataFrame()
vif['Features'] = X_train.columns
vif['VIF'] = [variance_inflation_factor(X_train.values, i) for i in range(X_train.shape[1])]
vif['VIF'] = round(vif['VIF'], 2)
vif = vif.sort_values(by = "VIF", ascending = False)
vif


# In[ ]:

# example of correlation feature selection for numerical data
from sklearn.datasets import make_regression
from sklearn.model_selection import train_test_split
from sklearn.feature_selection import SelectKBest
from sklearn.feature_selection import f_regression
from matplotlib import pyplot

# feature selection
def select_features(X_train, y_train, X_test):
# configure to select all features
fs = SelectKBest(score_func=f_regression, k='all')
# learn relationship from training data
fs.fit(X_train, y_train)
# transform train input data
X_train_fs = fs.transform(X_train)
# transform test input data
X_test_fs = fs.transform(X_test)
return X_train_fs, X_test_fs, fs

# load the dataset
X = y_train
y = X_train
# X, y = make_regression(n_samples=1000, n_features=100, n_informative=10, noise=0.1, random_state=1)
# split into train and test sets
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.33, random_state=1)
# feature selection
X_train_fs, X_test_fs, fs = select_features(X_train, y_train, X_test)
# what are scores for the features
for i in range(len(fs.scores_)):
print('Feature %d: %f' % (i, fs.scores_[i]))
# plot the scores
pyplot.bar([i for i in range(len(fs.scores_))], fs.scores_)
pyplot.show()


# In[ ]:


# Multiple regression model 2
from sklearn.model_selection import train_test_split
# Multiple Regression
d = dataset

# Encoding
# d['State_New'] = d['State'].astype(int)
from sklearn.preprocessing import LabelEncoder
LE = LabelEncoder()
d['Date received'] = pd.DatetimeIndex(d['Date received']).month
d['Date sent to company'] = pd.DatetimeIndex(d['Date sent to company']).month
d = d.drop(['Date received', 'Date sent to company', 'ZIP code', 'Complaint ID'], axis = 1)
d['Product'] = LE.fit_transform(d['Product'])
d['Sub-product'] = LE.fit_transform(d['Sub-product'])
d['Issue'] = LE.fit_transform(d['Issue'])
d['Submitted via'] = LE.fit_transform(d['Submitted via'])
d['Company response to consumer'] = LE.fit_transform(d['Company response to consumer'])
d['State'] = LE.fit_transform(d['State'])
d['Company'] = LE.fit_transform(d['Company'])
d['Timely response?'] = LE.fit_transform(d['Timely response?'])
# d['Consumer disputed?'] = LE.fit_transform(d['Consumer disputed?'])
d['Consumer consent provided?'] = LE.fit_transform(d['Consumer consent provided?'])
# d['ZIP code'] = LE.fit_transform(d['ZIP code'])

# Dropping Columns which are empty or which are comments
d = d.drop(['Sub-issue', 'Consumer complaint narrative', 'Company public response', 'Tags'], axis = 1)
d['Consumer disputed?'] = d['Consumer disputed?'].fillna('No')
d['Consumer disputed?'] = LE.fit_transform(d['Consumer disputed?'])

# We specify random seed so that the train and test data set always have the same rows, respectively
np.random.seed(0)
df_train, df_test = train_test_split(d, train_size = 0.7, test_size = 0.3, random_state = 100)

# ReScaling
# 1.convert the column value of the dataframe as floats
df_train['Product'] = df_train['Product'].values.astype(float)
df_train['Sub-product'] = df_train['Sub-product'].values.astype(float)
df_train['Issue'] = df_train['Issue'].values.astype(float)
df_train['Company'] = df_train['Company'].values.astype(float)
df_train['State'] = df_train['State'].values.astype(float)
df_train['Consumer consent provided?'] = df_train['Consumer consent provided?'].values.astype(float)
df_train['Submitted via'] = df_train['Submitted via'].values.astype(float)
df_train['Company response to consumer'] = df_train['Company response to consumer'].values.astype(float)
df_train['Timely response?'] = df_train['Timely response?'].values.astype(float)
df_train['Consumer disputed?'] = df_train['Consumer disputed?'].values.astype(float)
df_train['Date_received'] = df_train['Date_received'].values.astype(float)

#create a min max processing object

min_max_scaler = preprocessing.MinMaxScaler()
scaled_array = min_max_scaler.fit_transform(df_train)

#convert the scaled array to dataframe

df_train = pd.DataFrame(scaled_array)
df_train

# adding column name to the respective columns
df_train.columns =['Product', 'Sub-product', 'Issue', 'Company', 'State', 'Consumer consent provided?', 'Submitted via', 'Company response to consumer', 'Timely response?', 'Consumer disputed?', 'Date_received']

y_test = df_train.pop('Consumer disputed?')
X_test = df_train

# Adding constant variable to test dataframe
X_test_m4 = sm.add_constant(X_test)

# Making predictions using the final model
y_pred_m4 = lr_1.predict(X_test_m4)


# In[ ]:

housing.head()


# In[ ]:

d['Consumer disputed?'].value_counts()


# In[ ]:

# Replacing and Data Cleaning

d = dataset

# Dropping Columns which are empty or which are comments
d = d.drop(['Sub-issue', 'Consumer complaint narrative', 'Company public response', 'Tags'], axis = 1)

# Take rows where Consumer disputed? is not NA
# d = d[d['Consumer disputed?'].notna()]

# Oversampling #NA for 1
d['Consumer disputed?'] = d['Consumer disputed?'].replace(['No'],'0')
d['Consumer disputed?'] = d['Consumer disputed?'].replace(['Yes'],'1')
d['Consumer disputed?'] = d['Consumer disputed?'].fillna('2')
d['Consumer disputed?'] = d['Consumer disputed?'].replace(['2'],'1')

# d['State_New'] = d['State'].astype(int)
from sklearn.preprocessing import LabelEncoder
LE = LabelEncoder()

# Tags and Company public response if removed might improve accuracy 
# d['Tags'] = LE.fit_transform(d['Tags'])
# d['Company public response'] = LE.fit_transform(d['Company public response'])

d['Date_received'] = pd.DatetimeIndex(d['Date received']).month
d['Date_sent_to_company'] = pd.DatetimeIndex(d['Date sent to company']).month
d = d.drop(['Date received', 'Date sent to company', 'ZIP code', 'Complaint ID'], axis = 1)
d['Product'] = LE.fit_transform(d['Product'])
d['Sub-product'] = LE.fit_transform(d['Sub-product'])
d['Issue'] = LE.fit_transform(d['Issue'])
d['Submitted via'] = LE.fit_transform(d['Submitted via'])
d['Company response to consumer'] = LE.fit_transform(d['Company response to consumer'])
d['State'] = LE.fit_transform(d['State'])
d['Company'] = LE.fit_transform(d['Company'])
d['Timely response?'] = LE.fit_transform(d['Timely response?'])
# d['Consumer disputed?'] = LE.fit_transform(d['Consumer disputed?'])
d['Consumer consent provided?'] = LE.fit_transform(d['Consumer consent provided?'])
# d['ZIP code'] = LE.fit_transform(d['ZIP code'])

d.head(15)

# To be used for LR in Excel
d.to_csv('d.csv')


# In[ ]:

# Trend of the variables for one specific attribute
d['Consumer disputed?'].value_counts()


# In[ ]:

from sklearn.model_selection import train_test_split
xtrain, xtest, ytrain, ytest = train_test_split(
        d.drop('Consumer disputed?',axis=1), d['Consumer disputed?'], test_size = 0.40, random_state = 0)

from sklearn.preprocessing import StandardScaler
sc_x = StandardScaler()
xtrain = sc_x.fit_transform(xtrain) 
xtest = sc_x.transform(xtest)

print (xtrain[0:10, :])

from sklearn.linear_model import LogisticRegression
classifier = LogisticRegression(random_state = 0)
classifier.fit(xtrain, ytrain)

y_pred = classifier.predict(xtest)


from sklearn.metrics import confusion_matrix
cm = confusion_matrix(ytest, y_pred)
  
print ("Confusion Matrix : \n", cm)

from sklearn.metrics import accuracy_score
print ("Accuracy : ", accuracy_score(ytest, y_pred))


# In[ ]:

# define class weights
from sklearn.metrics import roc_auc_score
from sklearn.metrics import recall_score
w = {0:1, 1:99}
# define model
lg2 = LogisticRegression(random_state=13, class_weight=w)
# fit it
lg2.fit(X_train,y_train)
# test
y_pred = lg2.predict(X_test)
# performance
print(f'Accuracy Score: {accuracy_score(y_test,y_pred)}')
print(f'Confusion Matrix: \n{confusion_matrix(y_test, y_pred)}')
print(f'Area Under Curve: {roc_auc_score(y_test, y_pred)}')
print(f'Recall score: {recall_score(y_test,y_pred)}')


# In[ ]:

X, y = make_classification(n_samples=10000, n_features=2, n_redundant=0,
n_clusters_per_class=1, weights=[0.99], flip_y=0, random_state=2)
y


# In[ ]:

# Test Train Split
from sklearn.model_selection import train_test_split
X_train, X_test, y_train, y_test = train_test_split(d.drop('Consumer disputed?',axis=1), 
                                                    d['Consumer disputed?'], test_size=0.40, 
                                                    random_state=101)


# In[ ]:

# Training Data sample
X_train


# In[ ]:


# Training and Predicting the model

from sklearn.linear_model import LogisticRegression
log_model = LogisticRegression(solver='lbfgs', max_iter=10000)
from sklearn import preprocessing
import numpy as np
scaler = preprocessing.StandardScaler().fit(X_train)
scaler
scaler.mean_
scaler.scale_
X_scaled = scaler.transform(X_train)
X_scaled
from sklearn.datasets import make_classification
from sklearn.linear_model import LogisticRegression
from sklearn.model_selection import train_test_split
from sklearn.pipeline import make_pipeline
from sklearn.preprocessing import StandardScaler
X, y = make_classification(random_state=42)
# X_train, X_test, y_train, y_test = train_test_split(X, y, random_state=42)
X_train, X_test, y_train, y_test = train_test_split(d.drop('Consumer disputed?',axis=1), 
                                                    d['Consumer disputed?'], test_size=0.40, random_state=42)
pipe = make_pipeline(StandardScaler(), LogisticRegression())
pipe.fit(X_train, y_train)  # apply scaling on training data
pipe.score(X_test, y_test)  # apply scaling on testing data, without leaking training data.
logmodel = LogisticRegression()
logmodel.fit(X_train,y_train)
predictions = logmodel.predict(X_test)


# In[ ]:

# Predictions output
predictions
np.unique(predictions)


# In[ ]:

# Precision, Accuracy and Recall Stats

from sklearn.metrics import classification_report
print(classification_report(y_test,predictions))


# In[ ]:

print(list(dataset.columns))


# In[ ]:

df = dataset
df['Date received'].unique()
df['Product'].unique()
df['Sub-product'].unique()
df['Issue'].unique()
df['Sub-issue'].unique()
df['Consumer complaint narrative'].unique()
df['Company public response'].unique()
df['Company'].unique()
df['State'].unique()
df['ZIP code'].unique()
df['Tags'].unique()
df['Consumer consent provided?'].unique()
df['Submitted via'].unique()
df['Date sent to company'].unique()
df['Company response to consumer'].unique()
df['Timely response?'].unique()
df['Consumer disputed?'].unique()
df['Complaint ID'].unique()


# In[ ]:

# To see the counts of values and the trend
df['Consumer consent provided?'].value_counts()

df1 = pd.DataFrame()
# Dropping columns
# 'Tags' remove tags as there are many missing columns
df1 = df.drop(['Sub-issue', 'Consumer complaint narrative', 'Tags'], axis = 1)

df1['Consumer consent provided?'] = df1['Consumer consent provided?'].fillna("Other")
df1['Consumer disputed?'] = df1['Consumer consent provided?'].fillna("Maybe")
df1.head()


df['Consumer disputed?'].value_counts()


# In[ ]:

# Assumptions
# Dropping "Sub-Issue" as it is Empty
# Dropping "Consumer complaint narrative" as it has various random words so will not help in prediction
# 'Company public response' => Can be removed if prediction accuracy increases
# 'Tags' remove tags as there are many missing columns
# Consumer consent provided? => Replace #NA with Other to prevent missing
# Removing Column "complaint Id"
# Convert "Date received" as Month_Num and get the number of the month
# Convert "Product" as 1 as we have only one type "Bank account or service"


# In[ ]:

from imblearn.over_sampling import SMOTE
oversample = SMOTE()
os = SMOTE(random_state=0)
# os_data_X, os_data_y = os.fit_resample(X_train, y_train)
X, y = os.fit_resample(X, y)

X = df1.loc[:, df1.columns != 'Consumer disputed?']
y = df1.loc[:, df1.columns == 'Consumer disputed?']

from imblearn.over_sampling import SMOTE
os = SMOTE(random_state=0)
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.3, random_state=0)
columns = X_train.columns
os_data_X,os_data_y=os.fit_sample(X_train, y_train)
os_data_X = pd.DataFrame(data=os_data_X,columns=columns )
os_data_y= pd.DataFrame(data=os_data_y,columns=['y'])
# we can Check the numbers of our data
print("length of oversampled data is ",len(os_data_X))
print("Number of no subscription in oversampled data",len(os_data_y[os_data_y['y']==0]))
print("Number of subscription",len(os_data_y[os_data_y['y']==1]))
print("Proportion of no subscription data in oversampled data is ",len(os_data_y[os_data_y['y']==0])/len(os_data_X))
print("Proportion of subscription data in oversampled data is ",len(os_data_y[os_data_y['y']==1])/len(os_data_X))


# In[ ]:

from sklearn.model_selection import train_test_split


# In[ ]:



