# **Thermal Optimization of PCB via Surrogate Machine Learning**

## **Overview**
This repository contains the full end-to-end pipeline for an R&D project bridging the gap between **Mechanical Engineering (CAD/FEA)** and **Data Science (Deep Learning)**. 
The goal of this project is to implement **Generative Design** for a Printed Circuit Board (PCB), autonomously finding the optimal spatial layout of heat-generating electronic components to minimize the maximum board temperature.

## **The Challenge**
In traditional thermal engineering, finding the perfect component layout is a manual, iterative, and computationally expensive process. Simulating the heat dissipation (conduction and convection) of a complex PCB assembly using Finite Element Analysis (FEA) can take hours per iteration. 
Testing thousands of potential spatial configurations to find the mathematical optimum is therefore impossible due to computational bottlenecks.

## **System Architecture (The Pipeline)**
To bypass the FEA computational bottleneck, this project replaces the physical solver with a **Surrogate AI Model** trained to instantly predict thermal behavior. The pipeline consists of 4 main pillars:

### 1. Data Generation (CATIA V6 & VBA)
- A custom VBA macro was developed to automate 3DEXPERIENCE/CATIA.
- The script generates random spatial layouts by moving 20 electronic components (microchips, capacitors, transistors) across the available PCB surface.
- Geometrical bounds (X, Y limits) were enforced to ensure components remained on the board.
- The script automatically exports the generated spatial coordinates (Features) to a dataset.

### 2. Thermal Simulation (SIMULIA)
- The randomized CAD models were processed through SIMULIA.
- Steady-state heat transfer simulations were executed to compute the maximum temperature resulting from each specific layout.
- The thermal mapping of the nodes was extracted (Targets) to form a complete training dataset of 40 unique, physically accurate configurations.

### 3. Machine Learning (TensorFlow / Keras)
- A Multi-Layer Perceptron (MLP) Neural Network was built using TensorFlow.
- **Architecture:** Dense layers (64 neurons) with ReLU activation, designed to capture the complex, non-linear thermodynamic interactions (e.g., thermal coupling between close components).
- **Preprocessing:** Coordinates and temperatures were normalized (e.g., scaling to a `TEMP_MAX = 250.0`) to ensure fast and stable gradient descent.
- **Performance:** The model successfully converged with a Mean Squared Error (MSE) of `~0.005`, meaning the AI learned to predict the peak temperature with an average accuracy of ~17°C, transforming an hours-long simulation into a sub-millisecond calculation.

### 4. Generative Design (SciPy Optimization)
- With the AI acting as an instant "Black Box" thermal evaluator, a mathematical optimizer was deployed.
- We utilized SciPy's `L-BFGS-B` algorithm (an advanced gradient descent method supporting boundary constraints).
- The optimizer iteratively navigated the AI's learned thermal landscape, shifting the X and Y coordinates of the 20 components to find the global minimum temperature, while respecting the physical edges of the PCB.

## **Final Results & Impact**
The generative design algorithm demonstrated textbook thermodynamic logic without being explicitly programmed with physics equations:

- **Topological Success:** The optimizer autonomously scattered the highest heat-dissipating components far away from each other, maximizing the use of the PCB surface as a macroscopic heatsink.
- **Temperature Drop:** The optimized layout reduced the maximum board temperature by **over 80°C** (dropping from ~230°C in clustered random layouts down to ~150°C).
- **Time Efficiency:** The AI-driven optimization process found the optimal layout in **less than 5 seconds**. Achieving this through traditional FEA loops would have taken months of server time.

*(Insert your Heatmap 'Before/After' screenshots here!)*

## **Future Scope**
- **CFD Validation:** Exporting the optimized layout to a Computational Fluid Dynamics (CFD) environment to analyze aerodynamic wake effects and forced convection corridors naturally created by the AI's spacing.
- **Collision Constraints:** Integrating complex overlap-penalty algorithms into the SciPy bounds to strictly prevent component intersection during the optimization phase.

## **Technical Stack**
- **CAD / FEA:** 3DEXPERIENCE (CATIA / SIMULIA)
- **Programming:** Python 3, VBA
- **Machine Learning:** TensorFlow, Keras, Scikit-Learn
- **Data Engineering & Math:** Pandas, NumPy, SciPy
