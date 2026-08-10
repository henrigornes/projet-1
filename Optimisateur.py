import numpy as np
import pandas as pd
import tensorflow as tf
from scipy.optimize import minimize
import Composants

DIM_CARTE = 200.0
TEMP_MAX = 250.0

model = tf.keras.models.load_model("modele_thermiqueV3.keras")
template_data = Composants.lire_configloc("dataset/LOCCASE4.csv")
template_dict = template_data[0]
noms_colonnes = list(template_dict.keys())
valeurs_initiales = np.array(list(template_dict.values()), dtype= float)

indices_mobiles = []
bounds = []
x_init_optim = []
MIN_X = 78.13
MAX_X = 178.13
MIN_Y = -389.62
MAX_Y = -239.62
for i, col in enumerate(noms_colonnes):
    if col.endswith("_X") or col.endswith("_Y"):
        indices_mobiles.append(i)
        x_init_optim.append(valeurs_initiales[i])
        nom_comp = col.replace("_X", "").replace("_Y", "")
        if col.endswith("_X"):
            w = template_dict[f"{nom_comp}_width"]
            bounds.append((MIN_X + (w/2), MAX_X - (w/2)))

        else:
            h = template_dict[f"{nom_comp}_height"]
            bounds.append((MIN_Y + (h/2), MAX_Y - (h/2)))
x_init_optim = np.array(x_init_optim)

def objective_function(x):
    vecteur_optim = valeurs_initiales.copy()
    for k, idx in enumerate(indices_mobiles):
        vecteur_optim[idx] = x[k]
    vecteur_norm = vecteur_optim / DIM_CARTE
    X_input = vecteur_norm.reshape(1, -1)

    temperatures_predites = model.predict(X_input, verbose=0)
    temperatures_reelles = temperatures_predites[0] * TEMP_MAX

    return np.max(temperatures_reelles)

result = minimize(objective_function, x_init_optim, method='L-BFGS-B', bounds=bounds, options={'disp': True, 'maxiter': 500})

vecteur_optim_final = valeurs_initiales.copy()
for k, idx in enumerate(indices_mobiles):
    vecteur_optim_final[idx] = result.x[k]

dict_final = dict(zip(noms_colonnes, vecteur_optim_final))
df_final = pd.DataFrame([dict_final])
df_final.to_csv("resultats_optimisation2.csv", index=False)


