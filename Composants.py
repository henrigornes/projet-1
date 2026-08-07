import pandas as pd

DIMENSIONS_BASE = {
    "MIC25": (7.0, 7.0),
    "Physical Product00213470": (40.0, 40.0),
    "SMD220": (9.2, 9.2),
    "CSDH11": (4.9, 6.86),
    "chip": (10.0, 25.0),
    "transistor2": (7.0, 12.0),
    "condensateur": (6.0, 6.0)
}
def get_dimensions(nom_composant):

    base_name = nom_composant.split('.')[0]
    if base_name in DIMENSIONS_BASE:
        return DIMENSIONS_BASE[base_name]
    return (0.0, 0.0) 
def lire_configloc(filepath):
    df = pd.read_csv(filepath, sep=',')
    toutes_les_iterations = []
    
    for index, row in df.iterrows():
        # Dictionnaire PLAT (1 seul niveau)
        ligne_plate = {} 
        
        for col in df.columns:
            if col.endswith('_X'):
                nom_comp = col.replace('_X', '')
                x = row[col]
                y = row[f"{nom_comp}_Y"]
                w, h = get_dimensions(nom_comp)
                
                # Regardez bien ici : on ne crée pas de sous-dictionnaire !
                # On met tout directement à la racine de la ligne_plate
                ligne_plate[f"{nom_comp}_X"] = x
                ligne_plate[f"{nom_comp}_Y"] = y
                ligne_plate[f"{nom_comp}_width"] = w
                ligne_plate[f"{nom_comp}_height"] = h
                
        toutes_les_iterations.append(ligne_plate)
        
    return toutes_les_iterations

if __name__ == "__main__":
    fichier = "dataset/LOCCASE3.csv"
    donnees = lire_configloc(fichier)
    print(donnees[0])