cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\Base_enseignats"

*use base_enseignant_complete_bingo, clear 
use base_enseignant_complete_manga, clear
destring S0Q4, replace 
append using base_enseignant_complete_bingo, force 

duplicates report S4Q1 Nom_Ecole 
duplicates drop S4Q1 Nom_Ecole, force 
drop if S4Q1 == "GG"
duplicates report S4Q5
duplicates drop S4Q5, force 
count 
destring S0Q4 S0Q5, replace   

save base_enseignant_manga_bingo, replace 

****fusion etabliss_enseignant
use base_id_etabliss_manga_bingo, clear
destring S0Q4 S0Q5, replace   
merge 1:m S0Q5  using base_enseignant_manga_bingo, force

save base_ecole_enseignant, replace  

***pourcentage des enseignants certifiés
 
use base_ecole_enseignant, clear 
capture drop enseig_certif
gen enseig_certif=S5Q2==1

**selon le sexe 
ta S4Q2, gen(sex_)
gen homm_certifie= S5Q2==1 & sex_1==1
gen femm_certifie= S5Q2==1 & sex_2==1

***type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique = S5Q2==1 & Type_ecol_1==1
gen Ecole_prive =S5Q2==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S4Q10
ta S4Q10, gen(Milieu_)
gen Urbain = S5Q2==2 & Milieu_1==1
gen Rural =S5Q2==2 & Milieu_2==1


*****le nombre d'enseignants/comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_enseignants_ecole=1
collapse (sum) Nbre_enseignants_ecole enseig_certif homm_certifie femm_certifie Ecole_Publique Ecole_prive Urbain Rural sex_1 sex_2 Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2, by(Nom_ceb Nom_Commune)

gen Proport_commune = enseig_certif *100/Nbre_enseignants_ecole 

gen Proport_homme = homm_certifie*100/sex_1
gen Proport_femme = femm_certifie*100/ sex_2
gen Proport_Publique = Ecole_Publique*100/Type_ecol_1
gen Proport_Prive = Ecole_prive*100/Type_ecol_2

gen Proport_urbain = Urbain*100/Milieu_1
gen Proport_rural = Rural*100/Milieu_2


keep Nom_ceb Nom_Commune Proport_* 

reshape long Proport_, i(Nom_ceb Nom_Commune) j(modalite) str
capture drop stratificateur
gen stratificateur = "Sexe" if  ustrrpos(modalite,"mme")>0
replace stratificateur = "Commune" if  ustrrpos(modalite,"mmu")>0
replace stratificateur = "Type Ecole" if  ustrrpos(modalite,"P")>0
replace stratificateur = "Milieu" if  ustrrpos(modalite,"ur")>0


gen indicateur= "Pourcentage des enseignants certifiés pour enseigner selon les normes nationales"
gen code = 1
gen type_indicateur = "QUALITE"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PCENN", replace
 

****Proportion des enseignantes

use base_ecole_enseignant, clear 
capture drop enseig_certif
gen enseig_certif=S5Q2==1

**selon le sexe 
ta S4Q2, gen(sex_)

***type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique = S4Q2==2 & Type_ecol_1==1
gen Ecole_prive =S4Q2==2 & Type_ecol_2==1

*****Milieu de résidence 
ta S4Q10
ta S4Q10, gen(Milieu_)
gen Urbain = S4Q2==2 & Milieu_1==1
gen Rural =S4Q2==2 & Milieu_2==1


*****le nombre d'enseignants/comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_enseignants_ecole=1
collapse (sum) Nbre_enseignants_ecole sex_1 sex_2 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = sex_2 *100/Nbre_enseignants_ecole 
gen Proport_Publique = Ecole_Publique *100/Type_ecol_1 
gen Proport_Prive = Ecole_prive *100/Type_ecol_2 
gen Proport_urbain = Urbain*100/Milieu_1
gen Proport_rural = Rural*100/Milieu_2

keep Nom_ceb Nom_Commune Proport_* 
reshape long Proport_, i(Nom_ceb Nom_Commune) j(modalite) str
capture drop stratificateur
gen stratificateur = "Type Ecole" if  ustrrpos(modalite,"P")>0
replace stratificateur = "Commune" if  ustrrpos(modalite,"mmu")>0
replace stratificateur = "Milieu" if  ustrrpos(modalite,"ur")>0

gen indicateur= "Pourcentage des enseignantes"
gen code = 2
gen type_indicateur = "GENRE"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PE", replace



**********************************************

cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR"

use PCENN, clear 
append using PE PEBSSR PEDCANTINESCOLAIRE PEDCLASSTRANSITOIRE PEDI PEDLATRINES PEDLATRINES_adapt_menstrues PEDLATRINES_SEPARE PEDLAVMAINS PEDMAINSCOURANT PEDSH PEDTFILLES PEMS_ESH PERACCES PESH PEV_VIOLENCE, force
replace modalite="Commune" if modalite=="commune" 
export excel using "Indicateur.xlsx", firstrow (variables) replace 

******************************************************


export excel using "Nombre enseignants par commune_ecole.xlsx", firstrow (variables) replace 















**selon la CEB 
ta  Nom_ceb enseig_certif



* merge 1:1 using 

****resultat
 
use base_enseignant, clear 
gen Nbre_enseignants =1 
collapse (count) Nbre_enseignants, by(Nom_Commune)
export excel using "Nombre enseignants par commune.xlsx", firstrow (variables) replace 

use base_enseignant, clear 
gen Nbre_enseignants_ecole=1
collapse (count) Nbre_enseignants_ecole, by(Nom_Commune Nom_Ecole)
export excel using "Nombre enseignants par commune_ecole.xlsx", firstrow (variables) replace 


use base_enseignant, clear
gen Fonction=1
ta S5PQ4
label define S5PQ4 1 "Directeur" 2 "Titulaire" 3 "supléant(e)"
label val S5PQ4 S5PQ4
collapse (count) Fonction, by(Nom_Commune Nom_Ecole S5PQ4)
reshape wide Fonction, i(Nom_Commune Nom_Ecole) j(S5PQ4)
rename Fonction1 Directeur
rename Fonction2 Titulaire 
rename Fonction3 Suppleant 
replace Titulaire =0 if Titulaire ==.
replace Suppleant =0 if Suppleant ==.
export excel using "Nombre enseignants par commune et responsabilité.xlsx", firstrow (variables) replace 


