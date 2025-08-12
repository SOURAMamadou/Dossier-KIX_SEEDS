

*** TRAITEMENT DE LA BASE ENSEIGNANTS Bingo

cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_22102024\BINGO23102024"

****Importation des identifaints enseignants 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_22102024\BINGO23102024\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_VERSION2_-_latest_version_-_False_-_2024-10-23-16-23-01.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear 


br 
save base_id, replace 


****importation des information sur des enseignants 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_22102024\BINGO23102024\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_VERSION2_-_latest_version_-_False_-_2024-10-23-16-23-01.xlsx", sheet("Enseignant") firstrow clear 



save base_info_enseignant, replace 

****fusion des base 

use base_info_enseignant, clear 
rename _submission__uuid _uuid
save base_info_enseig, replace 
use base_id, clear
merge 1:m _uuid using base_info_enseig
drop _merge
drop if Nom_Region=="CENTRE SUD"



*save base_ecole_bingo, replace 

******Utilisation de la base 

*use base_ecole_bingo, clear

**************Supprimer les vides au niveau du matricule
replace S4Q1="DIALLO KAM OBY MARIETTE" if S4Q1=="DIALLO KAM OBY  MARIETTE"

replace Nom_Ecole= "ZEKEMZOUGOU" if Nom_Ecole== "NOURL ISLAM" & S4Q1== "KANDO ANGELE"
replace S4Q1="LOMPO KIANYENOU" if S4Q1=="LOMPO  KIANYENOU"
replace S4Q4 =usubinstr(S4Q4," ","",.)
replace S4Q4 =usubinstr(S4Q4,",","",.)
replace S4Q4 =usubinstr(S4Q4,".","",.)
gen S4Q41=substr(S4Q4, 1,7)
gen controlematr=S4Q41==S4Q4
tab S4Q41 controlematr
tab S4Q4 controlematr
replace S4Q4= S4Q41
drop S4Q41 controlematr
 

**doublon 
duplicates report S4Q4  // Doublon de matricules
capture drop doublon_matricule
duplicates tag S4Q4 S4Q1, gen(doublon_matricule)
*br if doublon_matricule !=0
preserve 
drop if doublon_matricule !=0
save base_enseignant_bingo_ss_doubl, replace
restore
keep if doublon_matricule !=0


sort S4Q1 S4Q4

duplicates report S4Q1 S4Q4 S4Q3_age S0Q5 S5PQ7
duplicates drop S4Q1 S4Q4 S4Q3_age S0Q5 S5PQ7, force

gsort -_index

duplicates drop S4Q1, force

append using base_enseignant_bingo_ss_doubl, force


*export excel S0Q5 S4Q1 S4Q4 using "liste_enseignant_sans_matricule_pour_verification_Bingo.xlsx" if S4Q4=="0000", sheetreplace firstrow(varlabel) 


*******************************************
tostring S5PQ71 S5PQ72 S5PQ73 S5PQ74 S5PQ75 S5PQ76 ,force replace
forval i=1/2  { 
replace S5PQ7`i'="CP`i'" if S5PQ7`i'=="1"
replace S5PQ7`i'="" if S5PQ7`i'=="0"
}

forval i=3/4  { 
local j=`i'-2
replace S5PQ7`i'="CE`j'" if S5PQ7`i'=="1"
replace S5PQ7`i'="" if S5PQ7`i'=="0"
}
forval i=5/6  { 
local j=`i'-4
replace S5PQ7`i'="CM`j'" if S5PQ7`i'=="1"
replace S5PQ7`i'="" if S5PQ7`i'=="0"
}

gen class_Tenue= S5PQ71 + " "+S5PQ72+ " "+ S5PQ73+ " "+ S5PQ74+ " "+ S5PQ75+ " "+ S5PQ76

replace class_Tenue =usubinstr(class_Tenue,"  ","",.)
replace class_Tenue="CE1 CM1" if class_Tenue=="CE1CM1 "
replace class_Tenue =usubinstr(class_Tenue," ","",.)
ta class_Tenue

rename (_uuid S4Q1 S4Q2 S4Q4 S5PQ4 S4Q5 S4Q6) (id ecole_directeur_nom_prenom	ecole_directeur_sexe ecole_directeur_matrricule	ecole_directeur_emploi	ecole_email	ecole_phone)

gen ecole_directeur_charge=1
 
keep id ecole_directeur_nom_prenom	ecole_directeur_sexe ecole_directeur_matrricule	ecole_directeur_emploi	ecole_email	ecole_phone ecole_directeur_charge

save base_plateform22, replace

preserve
bys Nom_Ecole
keep _uuid S0Q5 Nom_Ecole S4Q1 effectif_enseignant S5PQ4 S4Q4 S0Q5 class_Tenue
order Nom_Ecole effectif_enseignant S4Q1 S5PQ4
gsort Nom_Ecole S4Q1 S5PQ4
label define S5PQ4 1 "Directeur" 2 "Titulaire" 3 "Suppléant(e)", modify
label val S5PQ4 S5PQ4
export excel Nom_Ecole effectif_enseignant S4Q1 S5PQ4 S4Q4 class_Tenue using "Nombre_enseignant_ecole_Bingo.xlsx",sheetreplace firstrow(varlabel) 
restore



preserve
bys Nom_Ecole: gen effectif_enseignant=_N
keep _uuid S0Q5 Nom_Ecole S4Q1 effectif_enseignant S5PQ4 S4Q4 S0Q5 class_Tenue
order Nom_Ecole effectif_enseignant S4Q1 S5PQ4
gsort Nom_Ecole S4Q1 S5PQ4
label define S5PQ4 1 "Directeur" 2 "Titulaire" 3 "Suppléant(e)", modify
label val S5PQ4 S5PQ4
export excel Nom_Ecole effectif_enseignant S4Q1 S5PQ4 S4Q4 class_Tenue using "Nombre_enseignant_ecole_Bingo.xlsx",sheetreplace firstrow(varlabel) 
restore

******Traitrment des données sur les Directeurs 

preserve
bys Nom_Ecole: gen effectif_enseignant=_N
keep ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q1 Nom_Region ID_Region S0Q2 Nom_Province ID_Province S0Q3 Nom_Commune ID_Commune S0PQ1 Nom_ceb ID_ceb S0Q4 Nom_Village ID_Village S4Q1 effectif_enseignant S5PQ4 S4Q4 S0Q5 S4Q2 S4Q3 S4Q4 S4Q5 S4Q6 effectif_enseignant Nom_Ecole S5PQ4
order Nom_Ecole effectif_enseignant S4Q1 S5PQ4
gsort Nom_Ecole S4Q1 S5PQ4
label define S5PQ4 1 "Directeur" 2 "Titulaire" 3 "Suppléant(e)", modify
label val S5PQ4 S5PQ4
export excel ID_Region ID_Province ID_Commune ID_ceb ID_Village  Nom_Ecole effectif_enseignant S0Q1 Nom_Region ID_Region S0Q2 Nom_Province ID_Province S0Q3 Nom_Commune ID_Commune S0PQ1 Nom_ceb ID_ceb S0Q4 Nom_Village ID_Village Nom_Ecole S5PQ4 S4Q1  S5PQ4 S4Q4 S0Q5 S4Q2 S4Q3 S4Q4 S4Q5 S4Q6 using "Information_ecole_Bingo.xlsx",sheetreplace firstrow(varlabel) 
restore



save base_enseignant_bingà, replace

*preserve
*collapse (sum) ID_Region, by(Nom_Ecole)
*export excel using nb_enseignant_total_ecole.xlsx, sheetreplace firstrow(varlabel)
*restore


*export excel S4Q1 Nom_Ecole Nom_Village using "enseignant_école.xlsx", sheetreplace firstrow(varlabel)


*********************************************************************************

*******traitement des données des enseignants manga 

cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_22102024\MANGA23102024"

***Utilisation base enseignant
 
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_22102024\MANGA23102024\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_MANGA_-_latest_version_-_False_-_2024-10-23-16-13-44.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear

save base_id_enseig, replace

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_22102024\MANGA23102024\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_MANGA_-_latest_version_-_False_-_2024-10-23-16-13-44.xlsx", sheet("Enseignant") firstrow clear

rename _submission__uuid _uuid
save base_info_enseignant, replace

***************Fusion des base 

use base_id_enseig, clear
merge 1:m _uuid using base_info_enseignant
drop _merge

**************Supprimer les vides au niveau du matricule
replace S4Q4 =usubinstr(S4Q4," ","",.)
replace S4Q4 =usubinstr(S4Q4,",","",.)
replace S4Q4 =usubinstr(S4Q4,".","",.)
replace S4Q4 =usubinstr(S4Q4,"-","",.)

gen S4Q41=substr(S4Q4, 1,9)
replace S4Q41="243190k" if substr(S4Q41,1,7)=="243190k"
tab S4Q41
gen controlematr=S4Q41==S4Q4
tab S4Q41 controlematr
tab S4Q4 controlematr
replace S4Q4= S4Q41
drop S4Q41 controlematr
 

**doublon 
duplicates report S4Q4  // Doublon de matricules
capture drop doublon_matricule
duplicates tag S4Q4 S4Q1, gen(doublon_matricule)
*br if doublon_matricule !=0
preserve 
drop if doublon_matricule !=0
save base_enseignant_manga_ss_doubl, replace
restore
keep if doublon_matricule !=0

sort S4Q1 S4Q4

duplicates report S4Q1 S4Q4 S4Q3_age S0Q5 S5PQ7
duplicates drop S4Q1 S4Q4 S4Q3_age S0Q5 S5PQ7, force
*destring _index, gen(index)
gsort -_index

duplicates drop S4Q1, force
*drop index

append using base_enseignant_manga_ss_doubl, force


*export excel Nom_Ecole S4Q1 S4Q4 using "liste_enseignant_sans_matricule_pour_verification_Manga.xlsx" if S4Q4=="0000", sheetreplace firstrow(varlabel)

tostring S5PQ71 S5PQ72 S5PQ73 S5PQ74 S5PQ75 S5PQ76 ,force replace
forval i=1/2  { 
replace S5PQ7`i'="CP`i'" if S5PQ7`i'=="1"
replace S5PQ7`i'="" if S5PQ7`i'=="0"
}

forval i=3/4  { 
local j=`i'-2
replace S5PQ7`i'="CE`j'" if S5PQ7`i'=="1"
replace S5PQ7`i'="" if S5PQ7`i'=="0"
}
forval i=5/6  { 
local j=`i'-4
replace S5PQ7`i'="CM`j'" if S5PQ7`i'=="1"
replace S5PQ7`i'="" if S5PQ7`i'=="0"
}

gen class_Tenue= S5PQ71 + " "+S5PQ72+ " "+ S5PQ73+ " "+ S5PQ74+ " "+ S5PQ75+ " "+ S5PQ76

replace class_Tenue =usubinstr(class_Tenue,"  ","",.)
replace class_Tenue="CE1 CM1" if class_Tenue=="CE1CM1 "
replace class_Tenue =usubinstr(class_Tenue," ","",.)
ta class_Tenue


preserve
bys Nom_Ecole: gen effectif_enseignant=_N
keep Nom_Ecole S4Q1 effectif_enseignant S5PQ4 S4Q4 class_Tenue
order Nom_Ecole effectif_enseignant S4Q1 S5PQ4
gsort Nom_Ecole S4Q1 S5PQ4
destring S5PQ4, gen (S5PQ4_)
label define S5PQ4_ 1 "Directeur" 2 "Titulaire" 3 "Suppléant(e)", modify
label val S5PQ4_ S5PQ4_
export excel Nom_Ecole effectif_enseignant S4Q1 S4Q4 S5PQ4_ class_Tenue  using "Nombre_enseignant_ecole_Manga.xlsx",sheetreplace firstrow(varlabel) 
restore

save base_enseignant_Manga, replace





