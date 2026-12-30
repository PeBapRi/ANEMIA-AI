#Code to obtain the feature importance for each target
import joblib
import numpy as np
import pandas as pd

# 1. Load your saved model (replace 'Selected_model.pkl' with your actual filename)

path = 'Path to the folder'
mo_tree = joblib.load(path+'Selected_model.pkl')

mo_tree = mo_tree.named_steps['classifier']

featList = ['Age',	'Sex',	'GFR mL/min/1.73 m² (<60)',	'Ferritin ng/mL (<30)',	'TSAT % (<20)',	'CHr pg (<29.1)',	'CRP mg/dL (≥0.5)',	'Folate ng/mL (<4.4)',	'Vitamin B12 pg/mL (<200)',	'Hb g/dL (<13)']


target_columns = [
"Anemia",
"Absolute iron deficiency",
"Functional iron restriction",
"Inflammation",
"Folic acid deficiency",
"Vitamin B12 deficiency",
"Possible renal contribution",
]

df = pd.DataFrame()
df['Feature'] = featList
# 2. Access feature importances for each target output separately
for index, estimator in enumerate(mo_tree.estimators_):
    
    df[target_columns[index]]=list(estimator.feature_importances_)
   


df.to_excel(path + "FeatImportance.xlsx", index=False)