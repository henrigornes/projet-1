import pandas as pd
import glob
import os

dossier_thermique = r"datathermique" 
fichiers_csv = glob.glob(f"{dossier_thermique}/Temperature PCB*.csv")
nombre_elements = len(fichiers_csv)

def yglobal():
    y_global = []
    for i in range(3, nombre_elements + 3):
        fichier = f"{dossier_thermique}/Temperature PCB{i}.csv"
        df = pd.read_csv(fichier, sep=';', on_bad_lines='skip', usecols=['Part Id', 'NT: Nodal temperature (Kdeg)'])
        temp_max_piece = df.groupby("Part Id")["NT: Nodal temperature (Kdeg)"].max()
        ligneplate = {}

        for p in sorted(temp_max_piece.keys()):
            temp_celcius = temp_max_piece[p] - 273.15
            ligneplate[f"Temp_Part_{p}"] = temp_celcius
        y_global.append(ligneplate)
    df_y = pd.DataFrame(y_global)
    return df_y.to_numpy()



