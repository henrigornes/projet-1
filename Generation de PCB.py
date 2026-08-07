import pandas as pd
import matplotlib.pyplot as plt
import numpy as np



df = pd.read_csv("Temperature PCB1.csv", sep=';', on_bad_lines='skip')

df.columns = ['X', 'Y', 'Z', 'Temp_K', 'Node_Id', 'Part_Id']


df['Temp_C'] = df['Temp_K'] - 273.15

print("Génération de la cartographie thermique...")
plt.figure(figsize=(12, 10))


df = df.sort_values(by='Temp_C')

plt.scatter(df['X'], df['Y'], c=df['Temp_C'], cmap='inferno', s=1, alpha=0.8)
plt.colorbar(label='Température (°C)')
plt.title('Cartographie thermique du PCB')
plt.xlabel('X (mm)')
plt.ylabel('Y (mm)')
plt.axis('equal') 


output_path = "heatmap.png"
plt.savefig(output_path, dpi=300, bbox_inches='tight')
print(f"Cartographie sauvegardée sous {output_path}")