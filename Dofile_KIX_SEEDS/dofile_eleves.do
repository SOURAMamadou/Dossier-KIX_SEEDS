cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\Base elèves"

*use base_eleve_complete_Bingo, clear 

use base_eleve_complete_manga, clear

append using base_eleve_complete_Bingo, force 

save base_brute_manga_bingo, replace 
duplicates report _uuid S6Q1

******fusion avec base ecoles 
use base_id_etabliss_manga_bingo, clear 
merge 1:m S0Q5 using base_brute_manga_bingo, force 

duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S7PQ2 S6Q1

duplicates tag ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S7PQ2 S6Q1, gen(doublon)

duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S7PQ2 S6Q1, force
 save base_etabliss_eleve, replace 

************ traitement 


****Portion des élèves souffrant d'handicap
use base_etabliss_eleve, clear 

gen handicap =.
replace handicap= 1 if S6Q61==1 | S6Q62==1 | S6Q63==1 | S6Q64==1 | S6Q65==1 | S6Q66==1 | S6Q67==1 | S6Q68==1
replace handicap =0 if S6Q69==1 

***création de la variable type d'handicap
gen typ_handicap =.
replace typ_handicap=1 if S6Q61==1 
replace typ_handicap=2 if S6Q62==1 
replace typ_handicap=3 if S6Q63==1 
replace typ_handicap=4 if S6Q64==1 
replace typ_handicap=5 if S6Q65==1 
replace typ_handicap=6 if S6Q66==1 
replace typ_handicap=7 if S6Q67==1 
replace typ_handicap=8 if S6Q68==1 
ta typ_handicap, gen (typ_handicap_)

**selon le sexe 
ta S6Q2, gen(sex_)
gen homm_handicap= handicap==1 & sex_1==1
gen femm_handicap= handicap==1 & sex_2==1

***type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique = handicap==1 & Type_ecol_1==1
gen Ecole_prive =handicap==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = handicap==1 & Milieu_1==1
gen Rural =handicap==1 & Milieu_2==1

*****le nombre d'enseignants/comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_elèves_handicap=1
collapse (sum) Nbre_elèves_handicap handicap homm_handicap femm_handicap Ecole_Publique Urbain Rural Ecole_prive sex_1 sex_2 Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 typ_handicap_1 typ_handicap_2 typ_handicap_3 typ_handicap_4 typ_handicap_5 typ_handicap_6 typ_handicap_7 typ_handicap_8, by(Nom_ceb Nom_Commune)

*****calcul des proportions 

gen Proport_commune = handicap *100/Nbre_elèves_handicap 

gen Proport_homme = homm_handicap*100/sex_1
gen Proport_femme = femm_handicap*100/ sex_2

gen Proport_Publique = Ecole_Publique*100/Type_ecol_1
gen Proport_Prive = Ecole_prive*100/Type_ecol_2

gen Proport_urbain = Urbain*100/Milieu_1
gen Proport_rural = Rural*100/Milieu_2

gen Proport_h_visuel = typ_handicap_1*100/Nbre_elèves_handicap
gen Proport_h_auditif = typ_handicap_2*100/Nbre_elèves_handicap
gen Proport_h_mental = typ_handicap_3*100/Nbre_elèves_handicap
gen Proport_h_physique = typ_handicap_4*100/Nbre_elèves_handicap
gen Proport_h_langage = typ_handicap_5*100/Nbre_elèves_handicap
gen Proport_h_epilepsie = typ_handicap_6*100/Nbre_elèves_handicap
gen Proport_h_autisme = typ_handicap_7*100/Nbre_elèves_handicap
gen Proport_h_autre = typ_handicap_8*100/Nbre_elèves_handicap

keep Nom_ceb Nom_Commune Proport_* 

reshape long Proport_, i(Nom_ceb Nom_Commune) j(modalite) str
capture drop stratificateur
gen stratreplace stratificateur = "Commune" if  ustrrpos(modalite,"mmu")>0
ificateur = "Sexe" if  ustrrpos(modalite,"mme")>0
replace stratificateur = "Type Ecole" if  ustrrpos(modalite,"P")>0
replace stratificateur = "Milieu" if  ustrrpos(modalite,"ur")>0
replace stratificateur = "Type handicap" if  ustrrpos(modalite,"h_")>0

replace modalite =usubinstr(modalite,"h_","",.)

gen code = 23
gen type_indicateur = "inclusion"
gen indicateur= "Proportion des élèves en situation de handicap (ESH)"

save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PESH", replace



**Pourcentage des élèves déplacés internes  

use base_etabliss_eleve, clear 

ta S6Q4
ta S6Q4, gen (elev_PDI)

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =elev_PDI1==1 & Type_ecol_1==1
gen Ecole_prive =elev_PDI1==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = elev_PDI1==1 & Milieu_1==1
gen Rural =elev_PDI1==1 & Milieu_2==1

**selon le sexe 
ta S6Q2, gen(sex_)
gen homm_PDI= elev_PDI1==1 & sex_1==1
gen femm_PDI= elev_PDI1==1 & sex_2==1


*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 

gen Nbre_ELEV=1
collapse (sum) Nbre_ELEV elev_PDI1 Ecole_Publique Ecole_prive homm_PDI femm_PDI Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural sex_1 sex_2, by(Nom_ceb Nom_Commune)

gen Proport_Commune = elev_PDI1*100/Nbre_ELEV
 
gen Proport_Publique = Ecole_Publique *100/Type_ecol_1 
gen Proport_Prive = Ecole_prive *100/Type_ecol_2 

gen Proport_urbain = Urbain*100/Milieu_1
gen Proport_rural = Rural*100/Milieu_2

gen Proport_homme_PDI = homm_PDI*100/sex_1
gen Proport_femme_PDI = femm_PDI*100/ sex_2

keep Nom_ceb Nom_Commune Proport_* 
reshape long Proport_, i(Nom_ceb Nom_Commune) j(modalite) str
capture drop stratificateur
gen stratificateur = "Type Ecole" if  ustrrpos(modalite,"P")>0
replace stratificateur = "Commune" if  ustrrpos(modalite,"mmu")>0
replace stratificateur = "Milieu" if  ustrrpos(modalite,"ur")>0
replace stratificateur = "Sexe" if  ustrrpos(modalite,"mme")>0
gen indicateur= "Proportion des élèves déplacés internes"
gen code = 34
gen type_indicateur = "inclusion"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDI", replace


*****pourcentage des élèves victimes de violences 

use base_etabliss_eleve, clear 
ta S6Q7

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =S6Q7==1 & Type_ecol_1==1
gen Ecole_prive =S6Q7==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S6Q7==1 & Milieu_1==1
gen Rural =S6Q7==1 & Milieu_2==1

**selon le sexe 
ta S6Q2, gen(sex_)
gen homm_victime= S6Q7==1 & sex_1==1
gen femm_victime= S6Q7==1 & sex_2==1


*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_ELEV_victime=1
collapse (sum) Nbre_ELEV_victime S6Q7 Ecole_Publique Ecole_prive homm_victime femm_victime Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural sex_1 sex_2, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S6Q7*100/Nbre_ELEV_victime
 
gen Proport_Publique = Ecole_Publique *100/Type_ecol_1 
gen Proport_Prive = Ecole_prive *100/Type_ecol_2 

gen Proport_urbain = Urbain*100/Milieu_1
gen Proport_rural = Rural*100/Milieu_2

gen Proport_homme_victime = homm_victime*100/sex_1
gen Proport_femme_victime = femm_victime*100/ sex_2

keep Nom_ceb Nom_Commune Proport_* 
reshape long Proport_, i(Nom_ceb Nom_Commune) j(modalite) str
capture drop stratificateur
gen stratificateur = "Type Ecole" if  ustrrpos(modalite,"P")>0
replace stratificateur = "Commune" if  ustrrpos(modalite,"mmu")>0
replace stratificateur = "Milieu" if  ustrrpos(modalite,"ur")>0
replace stratificateur = "Sexe" if  ustrrpos(modalite,"mme")>0
gen indicateur= "Proportion des élèves victimes de vilence"
gen code = 35
gen type_indicateur = "Equité"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEV_VIOLENCE", replace


****Pourcentage des effectifs du privé

use base_etabliss_eleve, clear 
ta S0Q13

**type d'école 

recode S0Q13 (1=0) (2/5=1), gen(S0Q13_)
ta S0Q13_
*ta S0Q13_, gen(Type_ecol_)
*gen Ecole_Publique =S6Q7==1 & Type_ecol_1==1
*gen Ecole_prive =S6Q7==1 & Type_ecol_2==1


*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S0Q13_==1 & Milieu_1==1
gen Rural =S0Q13_==1 & Milieu_2==1

**selon le sexe 
ta S6Q2, gen(sex_)
gen homm_ensignant= S0Q13_==1 & sex_1==1
gen femm_enseignante= S0Q13_==1 & sex_2==1


*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_enseignants=1
collapse (sum) Nbre_enseignants S0Q13_   homm_ensignant femm_enseignante  Milieu_1 Milieu_2 Urbain Rural sex_1 sex_2, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S0Q13_*100/Nbre_enseignants
 
gen Proport_urbain = Urbain*100/Milieu_1
gen Proport_rural = Rural*100/Milieu_2

gen Proport_homm_ensignant = homm_ensignant*100/sex_1
gen Proport_femm_enseignante = femm_enseignante*100/ sex_2

keep Nom_ceb Nom_Commune Proport_* 
reshape long Proport_, i(Nom_ceb Nom_Commune) j(modalite) str
capture drop stratificateur
*gen stratificateur = "Type Ecole" if  ustrrpos(modalite,"P")>0
gen stratificateur = "Commune" if  ustrrpos(modalite,"mmu")>0
replace stratificateur = "Milieu" if  ustrrpos(modalite,"ur")>0
replace stratificateur = "Sexe" if  ustrrpos(modalite,"mm_")>0
gen indicateur= "Pourcentage des effectifs du privé"
gen code = 5
gen type_indicateur = "Equité"

save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEPRIVE", replace


****Effectif des élèves par commune

use base_etabliss_eleve, clear 

egen nbr_eleve= count (Nom_Commune), by(Nom_Commune)
collapse (count) nbr_eleve, by(Nom_Commune)
export excel using "Nombre élèves par commune.xlsx", firstrow (variables) replace 

use base_elev, clear 
egen nbr_eleve1= count (Nom_Commune), by(Nom_Commune)
collapse (count) nbr_eleve1, by(Nom_Commune Nom_Ecole)

export excel using "Nombre élèves par commune_ecole.xlsx", firstrow (variables) replace 





use base_elev, clear 
label define classe 1 "CP1" 2 "CP2" 3 "CE1" 4 "CE2" 5 "CM1" 6 "CM2"
label val S7PQ2 classe
*egen nbr_eleve2= count (Nom_Commune), by(Nom_Commune)
gen effectif =1 
collapse (count) effectif, by(Nom_Commune Nom_Ecole S7PQ2)
reshape wide effectif, i(Nom_Commune Nom_Ecole) j(S7PQ2)
replace effectif1 =0 if effectif1==.
replace effectif2 =0 if effectif2==.
replace effectif3 =0 if effectif3==.
replace effectif4 =0 if effectif4==.
replace effectif5 =0 if effectif5==.
replace effectif6 =0 if effectif6==.
rename effectif1 CP1
rename effectif2 CP2
rename effectif3 CE1
rename effectif4 CE2
rename effectif5 CM1
rename effectif6 CM2
export excel using "Nombre élèves par commune_classe.xlsx", firstrow (variables) replace 


use base_elev, clear 
destring S6Q2, replace
label define S6Q2 1 "Masculin" 2 "Feminin" 
label val S6Q2 S6Q2
label var S6Q2 "Sexe"
*egen nbr_eleve3= count (Nom_Commune), by(Nom_Commune Nom_Ecole S6Q2)
gen effectif=1
collapse (count) effectif, by(Nom_Commune Nom_Ecole S6Q2)
reshape wide effectif, i(Nom_Commune Nom_Ecole) j(S6Q2)
rename effectif1 Masculin
rename effectif2 Femeinin
export excel using "Nombre élèves par commune par écoles et par sexe.xlsx", firstrow (variables) replace 


use base_elev, clear 
*destring S6Q10, replace
label define S6Q10 1 "Oui" 0 "Non" 
label val S6Q10 S6Q10
gen effectif = 1 
*egen nbr_eleve3= count (Nom_Commune), by(Nom_Commune Nom_Ecole S6Q10)
collapse (count) effectif, by(Nom_Commune Nom_Ecole S6Q10)
reshape wide effectif, i(Nom_Commune Nom_Ecole) j(S6Q10)
rename effectif0 Orphelin
rename effectif1 Non_orphelin
replace Orphelin =0 if Orphelin==.
export excel using "Nombre élèves par commune par écoles_Orphelin.xlsx", firstrow (variables) replace 




use base_elev, clear 
*destring S6Q10, replace
label define S6Q4 1 "PDI" 2 "Hôte" 3 "Réfudié"
label val S6Q4 S6Q4
*label var S6Q10 "Sexe"
*egen nbr_eleve3= count (Nom_Commune), by(Nom_Commune S6Q4)
gen effectif =1
collapse (count) effectif, by(Nom_Commune Nom_Ecole S6Q4)
reshape wide effectif, i(Nom_Commune Nom_Ecole ) j(S6Q4)
replace effectif1=0  if effectif1==.  
replace effectif3=0 if effectif3==.
rename effectif1 PDI
rename effectif2 Hôte
rename effectif3 Réfudié
export excel using "Nombre élèves par commune par écoles_par statut_residence.xlsx", firstrow (variables) replace 


use base_elev, clear 
*destring S6Q10, replace
label define S6Q7 1 "Oui" 0 "Non" 
label val S6Q7 S6Q7
*label var S6Q10 "Sexe"
*egen nbr_eleve3= count (Nom_Commune), by(Nom_Commune Nom_Ecole S6Q7)
gen effectif=1
collapse (count) effectif, by(Nom_Commune Nom_Ecole S6Q7)
reshape wide effectif, i(Nom_Commune Nom_Ecole) j(S6Q7)
replace effectif1=0 if effectif1==.
rename effectif0 Non 
rename effectif1 Oui
export excel using "Nombre élèves par commune par écoles_victime de violence.xlsx", firstrow (variables) replace 
