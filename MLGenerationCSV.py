import sys
import subprocess
subprocess.check_call([sys.executable, "-m", "pip", "install", "tensorflow", "scikit-learn", "matplotlib"])


import tensorflow as tf
from sklearn.model_selection import train_test_split
from tensorflow.keras.models import Sequential
from tensorflow.keras.layers import Dense

import glob
import pandas as pd
import matplotlib.pyplot as plt

import temperatures
import Composants

dossierxtrain = "dataset"
fichiers_csvxtrain = glob.glob(f"{dossierxtrain}/*.csv")
nombre_elements = len(fichiers_csvxtrain)


def xglobal():
    x_global = []
    
    for i in range(3, nombre_elements + 3 ):
        fichier = f"dataset/LOCCASE{i}.csv"
        composant = Composants.lire_configloc(fichier)
        x_global.extend(composant)
    df = pd.DataFrame(x_global)
    x_global = df.to_numpy()
    return x_global

x_global = xglobal()
y_global = temperatures.yglobal()




