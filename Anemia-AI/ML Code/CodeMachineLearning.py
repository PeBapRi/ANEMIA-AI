#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Created on Wed Oct  7 14:14:47 2026

"""

import numpy as np
import pandas as pd
from sklearn.model_selection import train_test_split, KFold
from sklearn.multioutput import MultiOutputClassifier
from sklearn.ensemble import RandomForestClassifier, ExtraTreesClassifier
from sklearn.tree import DecisionTreeClassifier
import joblib
from sklearn.preprocessing import StandardScaler
from sklearn.pipeline import Pipeline



from sklearn.metrics import classification_report, accuracy_score, roc_auc_score

from sklearn.metrics import (
    auc,
    precision_recall_curve,
)

path = 'Path to the folder'


models = {

    "RF": MultiOutputClassifier(RandomForestClassifier()),
    "ExTrees": MultiOutputClassifier(ExtraTreesClassifier()),
    "DeTree": MultiOutputClassifier(DecisionTreeClassifier()),
    }


kf = KFold(
    n_splits=5,
    shuffle=True,
    random_state=42
)


    
# Target_columns fo the 7 targets
target_columns = [
 "Anemia",
 "Absolute iron deficiency",
 "Functional iron restriction",
 "Inflammation",
 "Folic acid deficiency",
 "Vitamin B12 deficiency",
 "Possible renal contribution",
]

summary_rows = []

# Dummy feature data (1000 patients, 10 clinical features)
X = pd.read_excel(path+'Anemia Database Name.xlsx', sheet_name='PBM')

X.dropna(axis = 'rows', inplace=True)



# 1. Extract the target matrix (Y) as a 2D NumPy array
Y = X[target_columns]

# 2. Extract the features (X) by dropping the target columns
X = X.drop(columns=target_columns)



randStateNumbList = []
algoList = []
targetCondList = []
accMeanList = []
accSDList = []

precMeanList = []
precSDList = []
recMeanList = []	

recSDList = []	
f1MeanList = []
f1SDList = []

testAccList = []
testMacroPrecList = []
testMacroRecList = []
testMacroF1List = []

aucMeanList = []
aucSDList = []


prAucMeanList = []
prAucSDList = []

aucTestList = []
prAucTestList = []

# Split data into train and test sets
for randNumb in range(42):
    X_train, X_test, Y_train, Y_test = train_test_split(X, Y, test_size=0.3, random_state=randNumb)
    
    
    
    for model_name, model in models.items():
        
        
        cv_results = []
    
        model_fold_results = []
        
        # 5-fold Cross-validation

        for fold_number, (train_idx, val_idx) in enumerate(kf.split(X_train),start=1):
    
            
            X_cv_train = X_train.iloc[train_idx]
            X_cv_val = X_train.iloc[val_idx]
    
            Y_cv_train = Y_train.iloc[train_idx]
            Y_cv_val = Y_train.iloc[val_idx]
    
            pipeline = Pipeline([
                ("scaler", StandardScaler()),  # Step 1: Transforms data
                
                ("classifier",model),  # Final Step: Learns patterns & predicts
            ])
    
            pipeline.fit(X_cv_train,Y_cv_train)
            
            
    
            
    
            Y_cv_pred = pipeline.predict(X_cv_val)
            
            y_probs = pipeline.predict_proba(X_cv_val)
            
            
    
            for target_idx, target_name in enumerate(target_columns):
    
                y_true = Y_cv_val.iloc[:, target_idx]
                y_pred = Y_cv_pred[:, target_idx]
                y_auc= y_probs[target_idx]
                
                train_report = classification_report(y_true, y_pred, output_dict=True, zero_division=0)
                train_acc = accuracy_score(y_true, y_pred)
                
                
                areaUC = roc_auc_score(y_true, y_auc[:,1])
                
                # Alternative: trapezoidal PR AUC from precision_recall_curve
                prec, rec, _ = precision_recall_curve(y_true, y_pred)
                pr_auc = auc(rec, prec)
                
                # Combine into a single row comparing Train vs Test side-by-side
                model_fold_results.append( {
                    'randState': randNumb,
                    'Model':model_name,
                    
                    'Fold': fold_number,
                    
                    'Target_Condition': target_name,
                    # Train Metrics
                    'Train_Accuracy': train_acc,
                    'Train_areaUC': areaUC,
                    'Train_PR_AUC': pr_auc,
                    'Train_Macro_Precision': train_report['macro avg']['precision'],
                    'Train_Macro_Recall': train_report['macro avg']['recall'],
                    'Train_Macro_F1': train_report['macro avg']['f1-score'],
                    
                    
                })
                
                
    
    
    
    
    
        # Add results from this model
        cv_results.extend(model_fold_results)


        cv_results_df = pd.DataFrame(cv_results)



        cv_summary = (
            cv_results_df
            .groupby(['Model','randState','Target_Condition'])
            .agg(
                Accuracy_Mean=('Train_Accuracy', 'mean'),
                Accuracy_SD=('Train_Accuracy', 'std'),
        
                Precision_Mean=('Train_Macro_Precision', 'mean'),
                Precision_SD=('Train_Macro_Precision', 'std'),
        
                Recall_Mean=('Train_Macro_Recall', 'mean'),
                Recall_SD=('Train_Macro_Recall', 'std'),
        
                F1_Mean=('Train_Macro_F1', 'mean'),
                F1_SD=('Train_Macro_F1', 'std'),
                
                AUCROC_Mean=('Train_areaUC', 'mean'),
                AUCROC_SD=('Train_areaUC', 'std'),
                
                PR_AUC_Mean=('Train_PR_AUC', 'mean'),
                PR_AUC_SD=('Train_PR_AUC', 'std'),
            )
            .reset_index()
        )
        
        
        for i in range(len(cv_summary)):
            algoList.append(cv_summary['Model'][i])
            randStateNumbList.append(cv_summary['randState'][i])
            
            targetCondList.append(cv_summary['Target_Condition'][i])
            
            accMeanList.append(cv_summary['Accuracy_Mean'][i])
            accSDList.append(cv_summary['Accuracy_SD'][i])

            precMeanList.append(cv_summary['Precision_Mean'][i])
            precSDList.append(cv_summary['Precision_SD'][i])
            
            recMeanList.append(cv_summary['Recall_Mean'][i])
            recSDList.append(cv_summary['Recall_SD'][i])
            
            f1MeanList.append(cv_summary['F1_Mean'][i])
            f1SDList.append(cv_summary['F1_SD'][i])
            
            
            aucMeanList.append(cv_summary['AUCROC_Mean'][i])
            aucSDList.append(cv_summary['AUCROC_SD'][i])
            
            
            prAucMeanList.append(cv_summary['PR_AUC_Mean'][i])
            prAucSDList.append(cv_summary['PR_AUC_SD'][i])

        
        
    
        # Hold-out
        
        pipeline = Pipeline([
            ("scaler", StandardScaler()),  # Step 1: Transforms data
            
            ("classifier",model),  # Final Step: Learns patterns & predicts
        ])

        pipeline.fit(X_train, Y_train)
        
        joblib.dump(pipeline, path+model_name+'_'+str(randNumb)+'.pkl')
        
        # 4. Predict binary arrays for the test set
        Y_test_pred_arr = pipeline.predict(X_test)
        Y_test_arr = np.array(Y_test)
        
        y_probs_test = pipeline.predict_proba(X_test)
        
        
        for i, col_name in enumerate(target_columns):
    
            
            # --- TEST METRICS ---
            y_test_true = Y_test_arr[:, i]
            y_test_pred = Y_test_pred_arr[:, i]
            
            y_auc_test= y_probs_test[i]
            
            test_report = classification_report(y_test_true, y_test_pred, output_dict=True, zero_division=0)
            
            
            
            # Alternative: trapezoidal PR AUC from precision_recall_curve
            precTest, recTest, _ = precision_recall_curve(y_test_true, y_test_pred)
            
            testAccList.append(accuracy_score(y_test_true, y_test_pred))
            
            
            aucTestList.append(roc_auc_score(y_test_true, y_auc_test[:,1]))
            
            order = np.argsort(recTest)
            
            prAucTestList.append(auc(recTest[order], precTest[order]))
            
            
            testMacroPrecList.append(test_report['macro avg']['precision'])
            testMacroRecList.append(test_report['macro avg']['recall'])
            testMacroF1List.append(test_report['macro avg']['f1-score'])
                
                
    
            

results = pd.DataFrame()

results['Model'] = algoList
results['randState'] = randStateNumbList
results['Target_Condition'] = targetCondList
results['Accuracy_Mean'] = accMeanList
results['Accuracy_SD'] = accSDList


results['Precision_Mean'] = precMeanList
results['Precision_SD'] = precSDList

results['Recall_Mean'] = recMeanList
results['Recall_SD'] = recSDList


results['F1_Mean'] = f1MeanList
results['F1_SD'] = f1SDList


results['AUC_Mean'] = aucMeanList
results['AUC_SD'] = aucSDList


results['PRAUC_Mean'] = prAucMeanList
results['PRAUC_SD'] = prAucSDList

results['test_Accuracy'] = testAccList
results['test_Precision'] = testMacroPrecList
results['test_Recall'] = testMacroRecList
results['test_F1'] = testMacroF1List

results['test_AUC'] = aucTestList

results['test_PR_AUC'] = prAucTestList

results.to_excel(path + "Results/results.xlsx", index=False)