cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes"


*******Base élève
 
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\Données buts_eleves_bon   KIX-SEEDS BURKINA FASO.xlsx", sheet("Sheet1") firstrow clear 

****Base enseignant 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\Données buts_enseignants_bon   KIX-SEEDS BURKINA FASO.xlsx", sheet("Sheet1") firstrow clear
save base_enseignant_plateforme, replace
duplicates reports telephone 

****Base ecole

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\Données buts_ecoles_bon   KIX-SEEDS BURKINA FASO.xlsx", sheet("Sheet1") firstrow clear