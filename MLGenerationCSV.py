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

dimax_carte = 200.0
tempmax_physique = 250.0

dossierxtrain = "dataset"
fichiers_csvxtrain = glob.glob(f"{dossierxtrain}/*.csv")
nombre_elements = len(fichiers_csvxtrain)


def xglobal():
    x_global = []
    
    for i in range(4, nombre_elements + 4):
        fichier = f"dataset/LOCCASE{i}.csv"
        composant = Composants.lire_configloc(fichier)
        x_global.extend(composant)
    df = pd.DataFrame(x_global)
    x_global = df.to_numpy()
    return x_global

x_global = xglobal()
y_global = temperatures.yglobal()

x_global = x_global/dimax_carte
y_global = y_global/tempmax_physique
print(len(x_global))
print(len(y_global))
X_train, X_test, Y_train, Y_test = train_test_split(x_global, y_global, test_size=0.2, random_state=42)

model = Sequential()
model.add(Dense(64, activation='relu', input_dim=X_train.shape[1]))
model.add(Dense(22, activation='linear'))

model.compile(optimizer='adam', loss='mse')

model.fit(X_train, Y_train, epochs=500, verbose=0)
erreur = model.evaluate(X_test, Y_test, verbose=0)

print(erreur)