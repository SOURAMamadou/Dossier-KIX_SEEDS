*** TRAITEMENT DE LA BASE ENSEIGNANTS MANGA

cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025"

****Importation des identifaints enseignants

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_01032025\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_MANGA_-_latest_version_-_False_-_2025-03-01-16-00-02.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear


save base_id_enseignant, replace 

****importation des information sur des enseignants 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_01032025\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_MANGA_-_latest_version_-_False_-_2025-03-01-16-00-02.xlsx", sheet("Enseignant") firstrow clear


rename _submission__uuid _uuid

save base_info_enseignant, replace 



******************fusion des base 

use base_id_enseignant, clear
merge 1:m _uuid using base_info_enseignant
keep if _merge ==3
drop _merge
*drop if Nom_Region=="CENTRE SUD"

save base_enseignant_brute, replace

replace S4Q4 =usubinstr(S4Q4," ","",.)
replace S4Q4 =usubinstr(S4Q4,",","",.)
replace S4Q4 =usubinstr(S4Q4,".","",.)
gen S4Q41=substr(S4Q4, 1,7)
gen controlematr=S4Q41==S4Q4
tab S4Q41 controlematr
tab S4Q4 controlematr
replace S4Q4= S4Q41
drop S4Q41 controlematr



***********Correction des saisi
 ta S4Q1
replace S4Q1= "OUBDA ROUKIETOU POUSWOKO" if S4Q1 == "OUBDA ROUKIETOU"
replace S4Q1= "BELEM FATIMATA" if S4Q1 == "BELEM FATIMA"
replace S4Q1= "DONDASSE ANNE" if S4Q1 == "DONDASSEANNE"
replace S4Q1= "NITIEMA P S ROSALIE" if S4Q1 == "NITIEMA SP ROSALIE"
replace S4Q1= "KONE FATIMATA BATOGMA" if S4Q1 == "KONE FATIMATA BZTOGMA"
replace S4Q1= "KABRE CATHERINE" if S4Q1 == "KABRECATHERINE"
replace S4Q1= "ZONGO POGBI ISABELLE" if S4Q1 == "ZONGO PIGBI ISABELLE"
replace S4Q1= "OUEDRAOGO MAIMOUNATA FARIDATOU" if S4Q1 == "OUEDRAOGOMAIMOUNATAFARIDATOU"
replace S4Q1= "NIKIEMA HAWA" if S4Q1 == "NIKIEMAHAWA"
replace S4Q1= "KOLA VALENTIN" if S4Q1 == "KOLAVALENTIN"
replace S4Q1= "TIENDREBEOGO TANGA" if S4Q1 == "TIENDREBEOGOTANGA"
replace S4Q1= "COMPAORE KAFANDO VERONIQUE" if S4Q1 == "COMPAOREKAFANDOVERONIQUE"
replace S4Q1= "DABRE JEANNE" if S4Q1 == "DABREJEANNE"






*************************CORRECTION MATRICULE
tab S4Q4
replace S4Q4= "267383T" if S4Q4== "367383T" & S4Q1 == "OUBDA ROUKIETOU POUSWOKO"
replace S4Q4= "295252T" if S4Q4== "292509T" & S4Q1 == "TAPSOBA SALAMATOU"
replace S4Q4= "336508U" if S4Q4== "346508U" & S4Q1 == "ILBOUDO RASMANE"
replace S4Q4= "264929W" if S4Q4== "234999 A" & S4Q1 == "ZONGO PIGBI ISABELLE"
replace S4Q4= "320066E" if S4Q4== "330066E" & S4Q1 == "ZIDOUEMBA NOMAM EDITH"
replace S4Q4= "20222B" if S4Q4== "0" & S4Q1 == "NAISSA BIENVENU"
replace S4Q4= "269325Y" if S4Q4== "263325V" & S4Q1 == "ROAMBA JUSTINE"
replace S4Q4= "201173L" if S4Q4== "201173l" & S4Q1 == "DONDASSE ANNE"
replace S4Q4= "233089A" if S4Q4== "233089a" & S4Q1 == "YAMEOGO VALENTINE"
replace S4Q4= "349432V" if S4Q4== "349432" & S4Q1 == "KABRE CATHERINE"
replace S4Q4= "235021J" if S4Q4== "335021J" & S4Q1 == "GANEMTORE TALATO"
replace S4Q4= "364929W " if S4Q4== "364928W" & S4Q1 == "KEINI YAYA"
replace S4Q4= "364929W" if S4Q4== "364929W " & S4Q1 == "KEINI YAYA"
replace S4Q4= "243798K" if S4Q4== "243788k" & S4Q1 == "SAKANDE  W EVELINE"
replace S4Q4= "348652K" if S4Q4== "348552K" & S4Q1 == "BOUDA ALICE"
replace S4Q4= "116047G" if S4Q4== "116047J" & S4Q1 == "DABRE IBRAHIM"
replace S4Q4= "243758S" if S4Q4== "233758S" & S4Q1 == "SOURWEIMA TENE LEONIE"

replace S4Q4= "20246F" if S4Q4== "20246f" 
replace S4Q4= "95284K" if S4Q4== "95284k"
replace S4Q4= "20223C" if S4Q4== "20223c" 
replace S4Q4= "20246F" if S4Q4== "20246f" 

replace S4Q4= "383584Y" if S4Q4== "383584y"
replace S4Q4= "261961K" if S4Q4== "261961k"
replace S4Q4= "232121X" if S4Q4== "232121x"
replace S4Q4= "253008K" if S4Q4== "253008k"
replace S4Q4= "361181X" if S4Q4== "361181x"
replace S4Q4= "336725K" if S4Q4== "336725k"
replace S4Q4= "220038" if S4Q4== "220038-"
replace S4Q4= "232350W" if S4Q4== "232350w"

replace S4Q4= "269719W" if S4Q4== "269719w"
replace S4Q4= "243190K" if S4Q4== "243190k"
replace S4Q4= "213007F" if S4Q4== "213007f"
replace S4Q4= "237743S" if S4Q4== "237743s"
replace S4Q4= "252078H" if S4Q4== "252078h"
replace S4Q4= "298282M" if S4Q4== "298282m"
replace S4Q4= "268834V" if S4Q4== "268834v"


replace S4Q4= "319405F" if S4Q4== "319405f"
replace S4Q4= "233323P" if S4Q4== "233323p"
replace S4Q4= "113618F" if S4Q4== "113618f"


****************************************
tostring S5PQ7, replace
replace S5PQ7= "1" if S5PQ7== "6" & S4Q1 == "BAGABA RASMATA"

**************CORRECTION NOM_SAISI
replace Nom_Ecole= "MANGA EVANGELIQUE" if Nom_Ecole == "Manga Evangelique            "

********CORRECTION DE LA CLASSE 
replace S5PQ7= "2" if S5PQ7 =="1" & S4Q1=="COMPAORE SIMEON"
replace S4Q1="DIALLO KAM OBY MARIETTE" if S4Q1=="DIALLO KAM OBY  MARIETTE"

 
**************Supprimer les vides au niveau du matricule

replace S4Q1 =usubinstr(S4Q1,"  "," ",.)

ta S4Q1


save base_enseignant_brute, replace


*********Traitement des informations des enseignants 

use base_enseignant_brute, clear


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

**trier les nom et le numero matricule 
sort S4Q1 S4Q4

duplicates report S4Q1 S4Q4 S4Q3_age S0Q5 S5PQ7
duplicates drop S4Q1 S4Q4 S4Q3_age S0Q5 S5PQ7, force

gsort -_index

duplicates drop S4Q1, force

******Ajouter des variables après tri
append using base_enseignant_bingo_ss_doubl, force


****creatio de boucle pour recoder la varaible classe 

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


********suppression des espaces entre les modalités 
replace class_Tenue =usubinstr(class_Tenue,"  ","",.)
replace S4Q1 =usubinstr(S4Q1,"  ","",.)
replace S4Q4 =usubinstr(S4Q4," ","",.)
replace class_Tenue="CE1 CM1" if class_Tenue=="CE1CM1 "
replace class_Tenue =usubinstr(class_Tenue," ","",.)
sort class_Tenue
ta class_Tenue

save base_enseignant_complete, replace


**********************extraction des données des enseignants  
use base_enseignant_complete, clear 

rename (S5PQ7 S4Q1 S4Q3 S4Q5 S4Q6) (classe_id nom_prenom	datenais	telephone	email)

gen observation=.
gen reference_cnib=.
gen typeidentite=1
gen nip_cnib=. 
gen domaine=. 
gen response_format_pro=. 

rename (S4Q2 S5Q6 S5PQ2 S5PQ4 S4Q9) (genre	datepriseservice	type	fonction	nationalite)

rename (S5Q1 S4Q4 S4Q8 S5Q2)(dernier_diplome personnel_matricule	distance_ecole_domicile	enseignant_format_pro)

rename ( S5PQ3 S5PQ1 S5Q5) (diplome_format_pro	personnel_post_occupe	personalanneeexperience)

rename S4Q10 adr_personnelle

sort Nom_Ecole nom_prenom

***creation de mails 
gen nom_recod= ustrlower(nom_prenom,"fr")
replace nom_recod = usubinstr(nom_recod, " ","",.)
replace email= nom_recod+"_kix@gmail.com" if email==""
drop nom_recod
replace email= ustrlower(email,"fr")

keep if fonction!=1

export excel S0Q2 ID_Province S0Q3 ID_Commune S0PQ1 Nom_ceb ID_ceb S0Q4 ID_Village S0Q5 Nom_Ecole classe_id nom_prenom	datenais	telephone	email genre	datepriseservice	type	fonction	nationalite dernier_diplome personnel_matricule	distance_ecole_domicile	enseignant_format_pro diplome_format_pro	personnel_post_occupe	personalanneeexperience observation	reference_cnib	typeidentite nip_cnib	domaine	adr_personnelle response_format_pro using "Donnée_telechargeable_personnel_Manga.xlsx", sheetreplace firstrow(var)

******extraction du nombre d'enseignants par écoles
 
use base_enseignant_complete, clear 

preserve
bys Nom_Ecole: gen effectif_enseignant=_N
keep _uuid S0Q5 Nom_Ecole S4Q1 effectif_enseignant S5PQ4 S4Q4 S0Q5 class_Tenue
order Nom_Ecole effectif_enseignant S4Q1 S5PQ4
gsort Nom_Ecole S4Q1 S5PQ4
destring S5PQ4, replace 
label define S5PQ4 1 "Directeur" 2 "Titulaire" 3 "Suppléant(e)", modify
label val S5PQ4 S5PQ4
label var S4Q1 "Nom_Prenom"
label var S5PQ4 "fonction"
label var S4Q4 "Matricule"
export excel Nom_Ecole effectif_enseignant S4Q1 S5PQ4 S4Q4 class_Tenue using "Nombre_enseignant_ecole_Manga.xlsx",sheetreplace firstrow(varlabel) 
restore

****************labélisation de la variable exercée par l'enseignant 
*label define S5PQ4 1 "Directeur" 2 "Titulaire" 3 "Suppléant(e)", modify
*label val S5PQ4 S5PQ4


********************************
use base_enseignant_complete, clear

tostring S0Q5, replace  
rename (_uuid S4Q1 S4Q2 S4Q4 S5PQ4 S4Q5 S4Q6 Nom_Ecole S0Q5) (id ecole_directeur_nom_prenom	ecole_directeur_sexe ecole_directeur_matrricule	ecole_directeur_emploi ecole_phone	ecole_email ecole_nom ecole_code)

gen ecole_directeur_charge=1


*rename ecole_code  ecole_code_
tostring ecole_directeur_emploi, replace 
keep if ecole_directeur_emploi=="1"

gen nom_recod= ustrlower(ecole_directeur_nom_prenom,"fr")
replace nom_recod = usubinstr(nom_recod, " ","",.)
replace ecole_email= nom_recod+"_kix@gmail.com" if ecole_email==""
drop nom_recod
replace ecole_email= ustrlower(ecole_email,"fr")


keep ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_directeur_nom_prenom	ecole_directeur_sexe ecole_directeur_matrricule	ecole_directeur_emploi	ecole_email	ecole_phone ecole_directeur_charge ecole_nom ecole_code

duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code

save base_plateform22, replace

********************titulaire de classe
********************************
use base_enseignant_complete, clear

tab S5PQ4
tab S5PQ7
tostring S5PQ7, replace 
drop if S5PQ7=="7"

*keep if  S5PQ4==2
gen classetenue1=S5PQ7
keep ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S4Q4 S4Q1 classetenue1 Nom_Ecole S5PQ4 S4Q6
duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5   classetenue1
sort ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 classetenue1 S5PQ4

duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5   classetenue1,force

tostring S0Q5, replace 
save base_enseigant_fusion_eleve, replace

/*
preserve
bys Nom_Ecole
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
*/


*********************************************************************************



****************************etablissement 

*** TRAITEMENT DE la base etablissement primaire


****Importation des identifaints etablissement 


import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear

duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village Nom_Ecole	S0Q5

duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village Nom_Ecole	S0Q5, force 
count 
save base_id_etabliss_Manga, replace


**********Extraction des données établissement Manga 

use base_id_etabliss_Manga, clear

rename (_uuid Nom_Ecole S0Q5 S0Q7)(id ecole_nom	ecole_code	ecole_annee_ouverture)

rename (S0Q13 S0Q14 S0Q15 S0PQ2) (ecole_statut	ecole_situation_admin	ecole_ref_arrete_ouverture	ecole_type)

rename (S0Q16 S0Q6 S0Q1 S0Q2 S0Q3 S0PQ1 S0Q4) (ecole_mode_recrutement	ecole_milieu ecole_region ecole_province	ecole_commune	ecole_ceb	ecole_secteur_village)

rename (_INTgpscoord_latitude _INTgpscoord_longitude  _INTgpscoord_precision) (latitude longititude precision)

gen ecole_cycle=1
gen annee_id =2024

rename (S0Q11 S0Q9 ecole_type) (ecole_boite_postal	ecole_logo 	ecole_type_enseignement)

*tostring ecole_code, replace

keep id ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom ecole_code	ecole_annee_ouverture ecole_statut	ecole_situation_admin	ecole_ref_arrete_ouverture	ecole_type ecole_mode_recrutement	ecole_milieu ecole_region ecole_province ecole_commune	ecole_ceb	ecole_secteur_village ecole_boite_postal	ecole_logo 	ecole_type_enseignement ecole_cycle annee_id latitude longititude precision

duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code

duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code, force 

save base_plateform, replace
*br 


*******************************fusion base plate form

use base_plateform, clear 
merge 1:1 ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code using base_plateform22
drop if ecole_secteur_village==""

keep if _merge ==3
drop _merge
replace ecole_directeur_matrricule =usubinstr(ecole_directeur_matrricule," ","",.)
sort ecole_nom
export excel using "Donnée_telechargeable_etablisement_Manga.xlsx", sheetreplace firstrow(var)



****Fusion des bases de données 

*****Salle utilisée
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("Utilise") firstrow clear

rename _submission__uuid _uuid
duplicates report _uuid
save base_local_utilise_Manga, replace


****Bureau administratif
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("B_admin") firstrow clear

rename _submission__uuid _uuid
duplicates report _uuid
save base_bureau_admin_Manga, replace


************* tableau utilisé
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("TableauSU") firstrow clear

rename _submission__uuid _uuid
save base_tableau_util_Manga, replace


***** Magasins 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("Magasins") firstrow clear

rename _submission__uuid _uuid
save base_magasin_Manga, replace


***logements 
 
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("Logements") firstrow clear

rename _submission__uuid _uuid
save base_logement_Manga, replace


*******Cuisines

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("Cuisines") firstrow clear

rename _submission__uuid _uuid
save base_cuisine_Manga, replace


*****Latrines

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("Latrines") firstrow clear

rename _submission__uuid _uuid
save base_latrines_Manga, replace

/*
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga23022025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-02-23-07-04-44.xlsx", sheet("B_admin") firstrow clear

rename _submission__uuid _uuid
save base_b_qdmin_Manga_Manga, replace

*/

*****salles informations

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("Sallesinformatiques") firstrow clear

rename _submission__uuid _uuid
save base_salle_informa_Manga, replace


****Salle non utilisée

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2025-07-09-14-36-02.xlsx", sheet("NonUtilise") firstrow clear


rename _submission__uuid _uuid
save base_non_utilise_Manga, replace 


/*
*import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo19112024\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-11-19-20-59-45.xlsx", sheet("Bibliotheques") firstrow clear

*rename _submission__uuid _uuid
*save base_biblioth, replace

*/




****Fusion

*********** base_local_etabli_utilise

use base_id_etabliss_Manga, clear 
merge 1:m _uuid using base_local_utilise_Manga
drop _merge
save base_local_etabli_utilise_Manga, replace

*********base_tableau_etablis

use base_id_etabliss_Manga, clear 
merge 1:m _uuid using base_tableau_util_Manga
drop _merge
save base_tableau_etablis_Manga, replace 

*******base_magasin_etablis
use base_id_etabliss_Manga, clear 
merge 1:m _uuid using base_magasin_Manga
drop _merge
save base_magasin_etablis_Manga, replace 

*****base_logement_etabliss
use base_id_etabliss_Manga, clear 
merge 1:m _uuid using base_logement_Manga
*br if _merge==3
*keep if _merge==3
drop _merge
save base_logement_etabliss_Manga, replace 

*********** base_cuisine_etabliss 
use base_id_etabliss_Manga, clear 
merge 1:m _uuid using base_cuisine_Manga
drop _merge
save base_cuisine_etabliss_Manga, replace 


************** base_latrine_etabliss
use base_id_etabliss_Manga, clear 
merge 1:m _uuid using base_latrines_Manga
*keep if _merge==3
drop _merge
save base_latrine_etabliss_Manga, replace 
*** estraction des données sanitaires 
ta S1Q7
split S1Q7, parse (" ") gen (C_serviette)
gen a1="["
gen a2 = "]"
gen a3="-"
egen Confection_serviette= concat (a1 a3 C_serviette1 a3 C_serviette2 a3 C_serviette3 a3 a2)
replace Confection_serviette = usubinstr(Confection_serviette, "---","-",.)
replace Confection_serviette = usubinstr(Confection_serviette, "--","-",.)

split S2Q47, parse (" ") gen (Srce_const_latri)
egen source_construction_latrine = concat (a1 a3 Srce_const~1 a3 Srce_const~2 a3 a2)
replace source_construction_latrine = usubinstr(source_construction_latrine, "--","-",.)


egen natu_rehabi_latrine = concat (a1 a3 S2Q8_14 a3 a2)


egen sourc_rehabilatation = concat (a1 a3 S2Q49 a3 a2)

split S1Q8_1, parse (" ") gen (point_deauf)
egen point_eau_fonct = concat (a1 a3 point_deauf1 a3 point_deauf2 a3 a2)
replace point_eau_fonct = usubinstr(point_eau_fonct, "---","-",.)
replace point_eau_fonct = usubinstr(point_eau_fonct, "--","-",.)

egen point_eau_fonct_Panne = concat (a1 S1Q8_2 a2)

egen campagne_sensibi_ = concat (a1 S1Q40 a2)


*********exportation
gen annee_id=2024
gen deleted_at=.
gen created_at=.	
gen updated_at=. 
export excel _uuid	annee_id	S0Q5	S1Q4	S2Q8	S2Q8_1	S2Q8_2	S1Q4_6	S1Q4_4	S1Q4_5	Confection_serviette	S1Q5	S2Q8_3	S2Q8_4	S2Q8_5	S2Q8_6	S2Q8_7	S2Q8_8	S2Q8_9	S2Q8_10	source_construction_latrine	natu_rehabi_latrine	sourc_rehabilatation	S2Q8_11	S2Q8_12	S1Q8	point_eau_fonct	point_eau_fonct_Panne	S1Q9	S1Q36	S1Q36_1_Filles	 S1Q36_1_Garcons	S1Q37	S1Q38 S1Q38_1_Filles 	S1Q38_1_Garcons	S1Q39	campagne_sensibi_	 S1Q40_1_Filles	S1Q40_1_Garcons	deleted_at created_at updated_at	using "Donnée_sanitaire_Bingo.xlsx", sheetreplace firstrow(var)
	

*******base_bureau__etablissdmin_etabliss 
use base_id_etabliss_Manga, clear 
merge 1:m _uuid using base_bureau_admin_Manga
drop _merge
save base_bureau__dmin_etabliss_Manga, replace 


****************base_local_etabliss_non_utilise
use base_id_etabliss_Manga, clear 
merge 1:m _uuid using base_non_utilise_Manga
drop _merge
save base_local_etabliss_non_utilise_Manga, replace 

****************base_local_etabliss_non_utilise
*use base_id_etabliss_Manga, clear 
*merge 1:m _uuid using base_biblioth_Manga
*save base_local_etabliss_biblioth_Manga, replace 

****************base_local_salle_informatiGUE 
use base_id_etabliss_Manga, clear 
merge 1:m _uuid using base_salle_informa_Manga
drop _merge
save Salles_informatiques_etabli_Manga, replace 
*/


*****Fusion des bases locaux
use base_local_etabli_utilise_Manga, clear
merge m:m _uuid using base_tableau_etablis_Manga
drop _merge 
save base1, replace 

use base1, clear 
merge m:m _uuid using base_magasin_etablis_Manga
drop _merge
save base2, replace


use base2, clear 
merge m:m _uuid using base_logement_etabliss_Manga
drop _merge
save base3, replace 


use base3, replace 
merge m:m _uuid using base_cuisine_etabliss_Manga
drop _merge
save base4, replace 

use base4, clear 
merge m:m _uuid using base_latrine_etabliss_Manga
drop _merge
save base5, replace 

use base5, clear 
merge m:m _uuid using base_bureau__dmin_etabliss_Manga
drop _merge 
save base6, replace 


use base6, clear 
merge m:m _uuid using base_local_etabliss_non_utilise_Manga
drop _merge 
save base7, replace 


use base7, clear 
merge m:m _uuid using Salles_informatiques_etabli_Manga
keep if _merge==3
drop _merge
save base_local_etabliss_complete_manga, replace 





**************traitement des données des elèves


import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\BaseEleveBingoManga\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ELEVE_MANGA_-_latest_version_-_False_-_2025-03-18-21-56-33.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear

save base_id_elève, replace

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\BaseEleveBingoManga\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ELEVE_MANGA_-_latest_version_-_False_-_2025-03-18-21-56-33.xlsx", sheet("Eleves") firstrow clear


 *br
rename _submission__uuid _uuid

save base_info_elev, replace


*******fusion éleves***********************

use base_id_elève, clear 
merge 1:m _uuid using base_info_elev
keep if _merge==3 
drop _merge


******correction de l'école 

replace Nom_Ecole= "MANGA EVANGELIQUE" if Nom_Ecole == "Manga Evangelique            "
sort Nom_Ecole
ta Nom_Ecole 


replace S6Q1 =usubinstr(S6Q1,"  ","",.)
ta S6Q1
***********Correction de l'affection des classes 

tostring S7PQ2, replace
replace S7PQ2= "6" if S6Q1=="BOUGMA AMZA"
replace S7PQ2= "4" if S6Q1=="KABORE ABDOUL FATAO"
replace S7PQ2= "4" if S6Q1=="ILBOUDO JEAN CLAUDE"
replace S7PQ2= "2" if S6Q1=="DIPAMA DAOUDA" & Nom_Ecole=="Loure"



*****************correction des nom des élèves 

replace S6Q1="OUEDRAOGO ELISE" if S6Q1=="OUEDRAOGO" & Nom_Ecole=="Secteur II" 
replace S6Q1="SEGDA KADIATOU" if S6Q1=="SEGDA" & Nom_Ecole=="Secteur II" 
replace S6Q1="ZOUNGRANA ABDOUL WAHID" if S6Q1=="EOUNGRANA ABDOUL WAHID" & Nom_Ecole=="Zaptenga " 
replace S6Q1="SAKANDE OBEYDATOU" if S6Q1=="ZAKANDE OBEYDATOU" & Nom_Ecole=="Zaptenga " 
replace S6Q1="DIPAMA WENDLASIDA IRENE SIMPLICE" if S6Q1=="DIPAMAWENDLASIDAIRENESIMPLICE" & Nom_Ecole=="Comm A" 
replace S6Q1="DIPAMA WENDZOODO DANIELLA" if S6Q1=="DIPAMAWENDZOODODANIELLA" & Nom_Ecole=="Comm A" 
replace S6Q1="ILBOUDO INNOCENT BOINZEMMEWENDE" if S6Q1=="ILBOUDOINNOCENTBOINZEMMEWENDE" & Nom_Ecole=="Comm A" 
replace S6Q1="KABORE PATOUNEPANGA LANDRY" if S6Q1=="KABOREPATOUNEPANGALANDRY" & Nom_Ecole=="Comm A" 
replace S6Q1="MARE OUSSOU PANGABATSALEEL" if S6Q1=="MAREOUSSOUPANGABATSALEEL" & Nom_Ecole=="Comm A" 
replace S6Q1="MINOUNGOU WENDKUNI ALISHA" if S6Q1=="MINOUNGOUWENDKUNIALISHA" & Nom_Ecole=="Comm A" 
replace S6Q1="NIKIEMA TORKATOU" if S6Q1=="NIKIEMATORKATOU" & Nom_Ecole=="Comm A" 
replace S6Q1="OUEDRAOGO EVRAD" if S6Q1=="OUEDRAOGOEVRAD" & Nom_Ecole=="Comm A" 
replace S6Q1="OUEDRAOGO POGBI CLEMENTINE" if S6Q1=="OUEDRAOGOPOGBICLEMENTINE" & Nom_Ecole=="Comm A" 
replace S6Q1="OUEDRAOGO RAYANGNEGNIESGO HAMIDOU" if S6Q1=="OUEDRAOGORAYANGNEGNIESGOHAMIDOU" & Nom_Ecole=="Comm A" 
replace S6Q1="OUEDRAOGO RAZAKOU" if S6Q1=="OUEDRAOGORAZAKOU" & Nom_Ecole=="Comm A" 
replace S6Q1="OUEDRAOGO SAMADOU" if S6Q1=="OUEDRAOGOSAMADOU" & Nom_Ecole=="Comm A" 
replace S6Q1="OUEDRAOGO TEEWENDE CHRISTIANE" if S6Q1=="OUEDRAOGOTEEWENDECHRISTIANE" & Nom_Ecole=="Comm A" 
replace S6Q1="OUEDRAOGO WENDNONGATENE" if S6Q1=="OUEDRAOGOWENDNONGATENE" & Nom_Ecole=="Comm A" 
replace S6Q1="POUGBI LAWENDBENEDO ALARIC GUENAEL" if S6Q1=="POUGBILAWENDBENEDOALARICGUENAEL" & Nom_Ecole=="Comm A" 
replace S6Q1="SERE MAIMOUNATA AMIRA" if S6Q1=="SEREMAIMOUNATAAMIRA" & Nom_Ecole=="Comm A" 
replace S6Q1="TIEMTORE ABDOUL GANIYOU" if S6Q1=="TIEMTOREABDOULGANIYOU" & Nom_Ecole=="Comm A" 
replace S6Q1="TIEMTORE BENEWENDE ORNELA" if S6Q1=="TIEMTOREBENEWENDEORNELA" & Nom_Ecole=="Comm A" 
replace S6Q1="TONDE CHRIST AUDIN KISWENDSIDA" if S6Q1=="TONDECHRISTAUDINKISWENDSIDA" & Nom_Ecole=="Comm A" 
replace S6Q1="TONDE RIMGEAMBAME LISSA" if S6Q1=="TONDERIMGEAMBAMELISSA" & Nom_Ecole=="Comm A" 
replace S6Q1="YAO GODOUNIWOUMYAN JUDICAEL" if S6Q1=="YAOGODOUNIWOUMYANJUDICAEL" & Nom_Ecole=="Comm A" 
replace S6Q1="YERBANGA PENDWENDE PRISCA OLIVE" if S6Q1=="YERBANGAPENDWENDEPRISCAOLIVE" & Nom_Ecole=="Comm A" 
replace S6Q1="YERBANGA ROMUALD ABDOUL AZIZE" if S6Q1=="YERBANGAROMUALDABDOULAZIZE" & Nom_Ecole=="Comm A" 
replace S6Q1="YERBANGA WENDYAM AUDREY BENJAMINE" if S6Q1=="YERBANGAWENDYAMAUDREYBENJAMINE" & Nom_Ecole=="Comm A" 
replace S6Q1="YERBANGA WENDYAM JACOB" if S6Q1=="YERBANGAWENDYAMJACOB" & Nom_Ecole=="Comm A" 
replace S6Q1="YONLI AIME" if S6Q1=="YONLIAIME" & Nom_Ecole=="Comm A" 
replace S6Q1="ZOUNGRANA ABDOUL DJALILOU" if S6Q1=="ZOUNGRANAABDOULDJALILOU" & Nom_Ecole=="Comm A" 
replace S6Q1="ZOUNGRANA SOUGRINOMA MARIUS" if S6Q1=="ZOUNGRANASOUGRINOMAMARIUS" & Nom_Ecole=="Comm A" 
replace S6Q1="ZOUNGRANA WENDPAYANGDE GREGOIRE" if S6Q1=="ZOUNGRANAWENDPAYANGDEGREGOIRE" & Nom_Ecole=="Comm A" 

replace S6Q1="BONKOUNGO AZIZ" if S6Q1=="BONKOUNGO" & Nom_Ecole=="Basgana A" 
ta S6Q1 if Nom_Ecole=="Mokin"
replace S6Q1="BONKOUNGO AZIZ" if S6Q1=="Mokin" & Nom_Ecole=="Mokin" 
replace S6Q1="NACOULMA WENDPAYANDE GEORGES" if S6Q1=="NACOULMA WENDPAYANDE GEOGES" & Nom_Ecole=="Mokin" 
replace S6Q1="ZOUNGRANA SOUGRINOMA TOUSSAINT" if S6Q1=="ZOUNGRANA SOUGRINOMA" & Nom_Ecole=="Mokin" 
replace S6Q1="COMPAORE GRACE FELICIA" if S6Q1=="COLPAORE GRACE FELICIA" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
replace S6Q1="KABRE LARISSA KADIGUETA" if S6Q1=="KABRE LAROSSA KADIGUETA" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
replace S6Q1="KABRE LARISSA KADIGUETA" if S6Q1=="KABRE LAROSSA KADIGUETA" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
replace S6Q1="BOUGMA ISMAELA" if S6Q1=="BOUDA ISMAELA" & Nom_Ecole=="Gastoega"
replace S6Q1="ZOUNGRANA BORIS" if S6Q1=="ZPUNGRANA BORIS" & Nom_Ecole=="Gastoega"
*ta S6Q1 if Nom_Ecole=="Loure"
replace S6Q1="NIKIEMA TEEGWENDE ESTHER" if S6Q1=="NIKIEMATEEGWENDEESTHER" & Nom_Ecole=="Loure"
replace S6Q1="NIKIEMA KISWENDSIDA RAISSA" if S6Q1=="NIKIEMAKISWENDSIDARAISSA" & Nom_Ecole=="Loure"
replace S6Q1="NIKIEMA BOEZEMENDE MATRODE KAMALE" if S6Q1=="NIKIEMABOEZEMENDEMATRODEKAMALE" & Nom_Ecole=="Loure"
replace S6Q1="NIKIEMA BENEWENDE ARNAUD" if S6Q1=="NIKIEMABENEWENDEARNAUD" & Nom_Ecole=="Loure"
replace S6Q1="NACOULMA PATINDE JOEL" if S6Q1=="NACOULMAPATINDEJOEL" & Nom_Ecole=="Loure"
replace S6Q1="KONDITAMDE HORNELA MARIE ALINE" if S6Q1=="KONDITAMDEHORNELAMARIEALINE" & Nom_Ecole=="Loure"
replace S6Q1="KONDITAMDE SINDIMANEGRE NADEGE" if S6Q1=="KONDITAMDESINDIMANEGRENADEGE" & Nom_Ecole=="Loure"
replace S6Q1="KONDITAMDE ELIZEE" if S6Q1=="KONDITAMDEELIZEE" & Nom_Ecole=="Loure"
replace S6Q1="KONDITAMDE BELIMA CAROLE" if S6Q1=="KONDITAMDEBELIMACAROLE" & Nom_Ecole=="Loure"
replace S6Q1="GUIGMA ANAEL REYMONDE" if S6Q1=="GUIGMAANAELREYMONDE" & Nom_Ecole=="Loure"
replace S6Q1="DIMZOURE TALATO MARIE GHISLAINE" if S6Q1=="DIMZOURETALATOMARIEGHISLAINE" & Nom_Ecole=="Loure"
replace S6Q1="COMPAORE ZOEWENDYELLE SATURNIN" if S6Q1=="COMPAOREZOEWENDYELLESATURNIN" & Nom_Ecole=="Loure"
replace S6Q1="COMPAORE ZACKARIA" if S6Q1=="COMPAOREZACKARIA" & Nom_Ecole=="Loure"
replace S6Q1="COMPAORE SEVERINE NOPOKO" if S6Q1=="COMPAORESEVERINENOPOKO" & Nom_Ecole=="Loure"
replace S6Q1="COMPAORE PAULINE" if S6Q1=="COMPAOREPAULINE" & Nom_Ecole=="Loure"
replace S6Q1="COMPAORE LAMOUSSA SAMIRATOU" if S6Q1=="COMPAORELAMOUSSASAMIRATOU" & Nom_Ecole=="Loure"
replace S6Q1="COMPAORE ESTHER" if S6Q1=="COMPAOREESTHER" & Nom_Ecole=="Loure"
replace S6Q1="COMPAORE ESAIE" if S6Q1=="COMPAOREESAIE" & Nom_Ecole=="Loure"
replace S6Q1="COMPAORE BIENVENUE" if S6Q1=="COMPAOREBIENVENUE" & Nom_Ecole=="Loure"
replace S6Q1="BOUDA EVARISTE" if S6Q1=="BOUDAEVARISTE" & Nom_Ecole=="Loure"
replace S6Q1="BOUDA CHRISTELLE" if S6Q1=="BOUDACHRISTELLE" & Nom_Ecole=="Loure"
replace S6Q1="BOUDA BENJAMIN" if S6Q1=="BOUDABENJAMIN" & Nom_Ecole=="Loure"
replace S6Q1="BONKOUNGOU EMELIE" if S6Q1=="BONKOUNGOUEMELIE" & Nom_Ecole=="Loure"
replace S6Q1="BAYALA YIKONDJA AUDE" if S6Q1=="BAYALAYIKONDJAAUDE" & Nom_Ecole=="Loure"
replace S6Q1="BALBEOGO PATINDE GISELE" if S6Q1=="BALBEOGOPATINDEGISELE" & Nom_Ecole=="Loure"
replace S6Q1="BALBEOGO NOELIE" if S6Q1=="BALBEOGONOELIE" & Nom_Ecole=="Loure"
replace S6Q1="BALBEOGO ALICE" if S6Q1=="BALBEOGO" & Nom_Ecole=="Loure"
replace S6Q1="YAOGO HAROUNA" if S6Q1=="YAOGO" & Nom_Ecole=="Loure"
replace S6Q1="KONDITAMDE WENDPAGANGDE MICHELINE" if S6Q1=="KONDITAMDE WENDPAGANGDE LICHELINE" & Nom_Ecole=="Loure"         
replace S6Q1="ZOUNGRANA HAROUNA" if S6Q1=="ZOUNGRANAHAROUNA"
replace S6Q1="BAGA JUDICAEL" if S6Q1=="BAGAJUDICAEL"
replace S6Q1="BONKOUNGOU ANGE LEONEL" if S6Q1=="BONKOUNGOUANGELEONEL"
replace S6Q1="BOUDA BARKE" if S6Q1=="BOUDABARKE"
replace S6Q1="BOUDA BERTILLE" if S6Q1=="BOUDABERTILLE"
replace S6Q1="BOUDA CLOVIS" if S6Q1=="BOUDACLOVIS"
replace S6Q1="BOUDA GISELE" if S6Q1=="BOUDAGISELE"
replace S6Q1="BOUDA JUDICAEL" if S6Q1=="BOUDAJUDICAEL"
replace S6Q1="BOUDA MELISSA" if S6Q1=="BOUDAMELISSA"
replace S6Q1="BOUDA WENDAABO PELAGIE" if S6Q1=="BOUDAWENDAABOPELAGIE"
replace S6Q1="BOUDA WENDPAYANGDE JUDICAEL" if S6Q1=="BOUDAWENDPAYANGDEJUDICAEL"
replace S6Q1="BOUGMA NADIA" if S6Q1=="BOUGMANADIA"
replace S6Q1="BOUGMA ROUKIETA" if S6Q1=="BOUGMAROUKIETA"
replace S6Q1="COMPAORE ABDOUL RACHIDE" if S6Q1=="COMPAOREABDOULRACHIDE"

replace S6Q1="COMPAORE HELENE" if S6Q1=="COMPAOREHELENE"
replace S6Q1="COMPAORE SINEMANGDE MATHIS FERDINAND" if S6Q1=="COMPAORESINEMANGDEMATHISFERDINAND"
replace S6Q1="COMPAORE WENDINDA FRANCISCA ROSINA" if S6Q1=="COMPAOREWENDINDAFRANCISCAROSINA"
replace S6Q1="COMPAORE WENDKOUNI BENJAMINE ASTRIDE NEMATOU" if S6Q1=="COMPAOREWENDKOUNIBENJAMINEASTRIDENEMATOU"
replace S6Q1="CONGO ABDOUL AZIZ" if S6Q1=="CONGOABDOULAZIZ"
replace S6Q1="CONGO AZIZ" if S6Q1=="CONGOAZIZ"
replace S6Q1="CONGO JOSIANE RAYANGNEWENDE" if S6Q1=="CONGOJOSIANERAYANGNEWENDE"
replace S6Q1="CONGO MARIETA" if S6Q1=="CONGOMARIETA"
replace S6Q1="CONOMBO NOELIE" if S6Q1=="CONOMBONOELIE"
replace S6Q1="DIPAMA AIDATOU" if S6Q1=="DIPAMAAIDATOU"
replace S6Q1="DIPAMA ARNAUD" if S6Q1=="DIPAMAARNAUD"
replace S6Q1="IDO SAMUEL YEZAIMI" if S6Q1=="IDOSAMUELYEZAIMI"
replace S6Q1="LOMPO DEBORAH" if S6Q1=="LOMPODEBORAH"
replace S6Q1="NACOULMA ABDOUK BASSITE" if S6Q1=="NACOULMAABDOUKBASSITE"
replace S6Q1="NANA SAIDATOU" if S6Q1=="NANASAIDATOU"

replace S6Q1="NIKIEMA MELAINE AUDE LIAGOUWENDINDA" if S6Q1=="NIKIEMAMELAINEAUDELIAGOUWENDINDA"
replace S6Q1="OUEDRAOGO POKO CLEMENCE" if S6Q1=="OUEDRAOGOPOKOCLEMENCE"
replace S6Q1="SAWADOGO MAHAMADI" if S6Q1=="SAWADOGOMAHAMADI"
replace S6Q1="TAITA ALIMATOU ANITA" if S6Q1=="TAITAALIMATOUANITA"
replace S6Q1="YERBANGA ARIEL FLORENT" if S6Q1=="YERBANGAARIEL FLORENT"
replace S6Q1="ZOUNDI DJASSIRATOU" if S6Q1=="ZOUNDIDJASSIRATOU"
replace S6Q1="GOUENE HAZIEL" if S6Q1=="GOUENEHAZIEL"
replace S6Q1="BOUDA MANUELA" if S6Q1=="BOUDAMANUELA"
replace S6Q1="DIPAMA JOSELINE CHRISTIANE WENDENMI" if S6Q1=="DIPAMAJOSELINE CHRISTIANEWENDENMI"
replace S6Q1="OUEDRAOGO BRICE JOSIAS" if S6Q1=="OUEDRAOGO BRICEJOSIAS"
replace S6Q1="OUOBA JOSUE" if S6Q1=="OUOBAJOSUE"
replace S6Q1="SIMPORE SIMON" if S6Q1=="SIMPORSIMON"
replace S6Q1="YERBANGA S MICHELINE AUDREY" if S6Q1=="YERBANGA S MICHELINEAUDREY"
replace S6Q1="YERBANGA ASTRIDE VERONIQUE" if S6Q1=="YERBANGA TASTRIDEVERONIQUE"
replace S6Q1="ZOUNGRANA NADINE" if S6Q1=="ZOUNGRANANADINE"
replace S6Q1="ZOUNGRANA P ELZA" if S6Q1==" ZOUNGRANA P ELZA"
replace S6Q1="COMPAORE OLIVE" if S6Q1=="COMPAOREOLIVE"
replace S6Q1="GOUNGOUNGA AUGUSTINE" if S6Q1=="GOUNGOUNGAAUGUSTINE"

replace S6Q1="ILBOUDO LARISSA" if S6Q1=="ILBOUDOLARISSA"
replace S6Q1="KONDITAMDE SAFOURA" if S6Q1=="KONDITAMDESAFOURA"
replace S6Q1="TIEMTORE ALIATOU" if S6Q1=="TIEMTOREALIATOU"
replace S6Q1="BOUDA AMSETOU" if S6Q1=="BOUDAAMSETOU"
replace S6Q1="COMPAORE OMAR" if S6Q1=="COMPAOREOMAR"
replace S6Q1="CONGO FAIDATOU" if S6Q1=="CONGOFAIDATOU"
replace S6Q1="CONGO LARISSA" if S6Q1=="CONGOLARISSA"
replace S6Q1="CONGO MADINATOU" if S6Q1=="CONGOMADINATOU"
replace S6Q1="ILBOUDO NEIMATA" if S6Q1=="ILBOUDONEIMATA"
replace S6Q1="KABRE ABDOUL LATIF" if S6Q1=="KABREABDOULLATIF"
replace S6Q1="KABRE DJAMILATOU" if S6Q1=="KABREDJAMILATOU"
replace S6Q1="KINDA SAIBATA" if S6Q1=="KINDASAIBATA"
replace S6Q1="TIEMTORE WASSILATOU" if S6Q1=="TIEMTOREWASSILATOU"
replace S6Q1="DIPAMA FERDINAND" if S6Q1=="DIPAMAFERDINAND"
replace S6Q1="CONGO KIEMYOURE LIONEL" if S6Q1=="CONGOKIEMYOURE LIONEL"
replace S6Q1="ZOUNGRANA HYACINTHE" if S6Q1=="ZOUNGRANAHYACINTHE"
replace S6Q1="OUANGRAOUA FATAS" if S6Q1=="BAGAJUOUANGRAOUAFATASDICAEL"
replace S6Q1="BOUDA HYPPOLYTE" if S6Q1=="BOUDAHYPPOLYTE"

replace S6Q1="ILBOUDO KISWENDSIDA LANDRIY" if S6Q1=="ILBOUDOKISWENDSIDA LANDRIY"
replace S6Q1="OUEDRAOGO MOHAMAD LAMINE" if S6Q1=="OUEDRAOGOMOHAMAD LAMINE"
replace S6Q1="SANA HOUSNA" if S6Q1=="SANAHOUSNA"
replace S6Q1="SIMPORE HAFIZOU" if S6Q1=="SIMPOREHAFIZOU"
replace S6Q1="TALL ADAMA" if S6Q1=="TALLADAMA"
replace S6Q1="TIEMTORE CHERIFATOU" if S6Q1=="TIEMTORECHERIFATOU"
replace S6Q1="KOANDA CHARIFATOU" if S6Q1=="KOANDACHARIFATOU"
replace S6Q1="BONKOUNGOU ISMAEL" if S6Q1=="BONKOUNGOUISMAEL"
replace S6Q1="GUIGMA ULRICH" if S6Q1=="GUIGMAULRICH"
replace S6Q1="COMPAORE DELPHINE" if S6Q1=="COMPAOREDELPHINE"
replace S6Q1="COMPAORE T ADELINE" if S6Q1=="COMPAORETADELINE"
replace S6Q1="CONGO CEDRIC" if S6Q1=="CONGOCEDRIC"
replace S6Q1="CONOMBO CHRISTIAN" if S6Q1=="CONOMBOCHRISTIAN"
replace S6Q1="KABRE FLORE" if S6Q1=="KABREFLORE"
replace S6Q1="NACOULMA ORNELA" if S6Q1=="NACOULMAORNELA"
replace S6Q1="NIKIEMA MICKAEL" if S6Q1=="NIKIEMAMICKAEL"
replace S6Q1="NIKIEMA NADEGE" if S6Q1=="NIKIEMANADEGE"

replace S6Q1="NIKIEMA ROSALIE" if S6Q1=="NIKIEMAROSALIE"
replace S6Q1="SOUNDO BEBKAWENDE GHISLAIN NARCISSE" if S6Q1=="SOUNDO BEBKAWENDEGHISLAIN NARCISSE"
replace S6Q1="GARANE STIVE" if S6Q1=="GARANESTIVE"
replace S6Q1="SOUNDO WENDKOUNI DIEUDONNE" if S6Q1=="SOUNDOWENDKOUNI	DIEUDONNE"
replace S6Q1="SEGDA MAHAMADI" if S6Q1=="SEGDAMAHAMADI"
replace S6Q1="ZOUNGRANA ELODIE" if S6Q1=="ZOUNGRANAELODIE"
replace S6Q1="BOUDA SIBDOU GERALDINE" if S6Q1=="BOUDA SIBDOUGERALDINE"
replace S6Q1="KONDITAMDE ASSANNE" if S6Q1=="KONDITAMDEASSANNE"
replace S6Q1="KONDITAMDE SOFIANO" if S6Q1=="KONDITAMDESOFIANO"
replace S6Q1="OUEDRAOGO NASSIROU" if S6Q1=="OUEDRAOGONASSIROU"
replace S6Q1="SEGDA RIDWANE" if S6Q1=="SEGDARIDWANE"
replace S6Q1="ZOUNGRANA ADELINE" if S6Q1=="ZOUNGRANAADELINE"
replace S6Q1="DIPAMA SOSTHENE" if S6Q1=="DIPAMASOSTHENE"
replace S6Q1="GUIGMA FREDERIC" if S6Q1=="GUIGMAFREDERIC"
replace S6Q1="OUEDRAOGO ELIAKIM MANUEL" if S6Q1=="OUEDRAOGOELIAKIM MANUEL"
replace S6Q1="BONKOUNGOU WENDKOUNI PATRICIA CLAVER" if S6Q1=="BONKOUNGOUWENDKOUNI PATRICIA CLAVER"
replace S6Q1="BOSSINBORGO TALATO" if S6Q1=="BOSSINBORGOTALATO"
replace S6Q1="BOUDA EZECKIEL" if S6Q1=="BOUDAEZECKIEL"
replace S6Q1="BOUDA GERMAINE" if S6Q1=="BOUDAGERMAINE"
replace S6Q1="BOUDA MOHAMINE" if S6Q1=="BOUDAMOHAMINE"
replace S6Q1="BOUDA JULIETTE HANNIELLE ORIA" if S6Q1=="BOUDAJULIETTE HANNIELLE ORIA"
replace S6Q1="BOUDA WENDKOUNI FLORE JEDIDA	ARIELLE" if S6Q1=="BOUDAWENDKOUNI FLORE JEDIDA	ARIELLE"
replace S6Q1="COMPAORE ANGE OPHELIA" if S6Q1=="COMPAOREANGE OPHELIA"

replace S6Q1="COMPAORE ARTHUR WENDGOUDA CEDRIC" if S6Q1=="COMPAOREARTHUR WENDGOUDA CEDRIC"
replace S6Q1="COMPAORE ASSETA" if S6Q1=="COMPAOREASSETA"
replace S6Q1="COMPAORE FABI" if S6Q1=="COMPAOREFABI"
replace S6Q1="COMPAORE GUELILOU" if S6Q1=="COMPAOREGUELILOU"
replace S6Q1="COMPAORE GUETWENDE ROMARIC" if S6Q1=="COMPAOREGUETWENDE ROMARIC"
replace S6Q1="COMPAORE ULRICH NELSON" if S6Q1=="COMPAOREULRICH NELSON"
replace S6Q1="COMPAORE WENDKOUNI MIKAEL" if S6Q1=="COMPAOREWENDKOUNI MIKAEL"
replace S6Q1="COMPAORE YVES" if S6Q1=="COMPAOREYVES"
replace S6Q1="COMPAORE YVES" if S6Q1=="COMPZORE YVES"
replace S6Q1="CONGO ABDOUL FAICAL" if S6Q1=="CONGOABDOUL FAICAL"
replace S6Q1="CONGO ABDOUL WARICE" if S6Q1=="CONGOABDOUL WARICE"
replace S6Q1="COULIBALY SARIABE GILDAS" if S6Q1=="COULIBALYSARIABE GILDAS"
replace S6Q1="DAMBINA SALIMATA" if S6Q1=="DAMBINASALIMATA"
replace S6Q1="GOUNGOUNGA KISWENDSIDA GHISLAINE" if S6Q1=="GOUNGOUNGAKISWENDSIDA GHISLAINE"
replace S6Q1="GOUNGOUNGA LUC GERLAND" if S6Q1=="GOUNGOUNGALUC GERLAND"
replace S6Q1="GUIGMA ANNE JOSIANE" if S6Q1=="GUIGMAANNE JOSIANE"
replace S6Q1="GUIGMA DAMIEN" if S6Q1=="GUIGMADAMIEN"
replace S6Q1="GUIGMAMARIE ARIANE" if S6Q1=="GUIGMAMARIE ARIANE"

replace S6Q1="GUIGMA WENDPAGNAGDE JUDICAEL" if S6Q1=="GUIGMAWENDPAGNAGDE JUDICAEL"
replace S6Q1="GUIGMA WENDPOUIRE ESTELLE" if S6Q1=="GUIGMAWENDPOUIRE ESTELLE"
replace S6Q1="KABORE BENEWENDE MATERNE" if S6Q1=="KABOREBENEWENDE MATERNE"
replace S6Q1="KABRE RENAUD SEVERIN" if S6Q1=="KABRERENAUD SEVERIN"
replace S6Q1="KABRE WENDPOUIRE BENEDICTE" if S6Q1=="KABREWENDPOUIRE BENEDICTE"
replace S6Q1="KONDITAMDE VANESSA RAICHATOU" if S6Q1=="KONDITAMDEVANESSA RAICHATOU"
replace S6Q1="KONDITAMDE ZOEWENDYELLE SOLANGE" if S6Q1=="KONDITAMDEZOEWENDYELLE SOLANGE"
replace S6Q1="KOUASSI CHRIST YOUWANE STEPHANE" if S6Q1=="KOUASSICHRIST YOUWANE STEPHANE"
replace S6Q1="NACOULMA NATACHA" if S6Q1=="NACOULMANATACHA"
replace S6Q1="NACOULMA SONGDIBWAOGA SABINE" if S6Q1=="NACOULMASONGDIBWAOGA SABINE"
replace S6Q1="NACOULMA STEPHANE" if S6Q1=="NACOULMASTEPHANE"
replace S6Q1="NAKOULMA WENDINMI SONIA" if S6Q1=="NAKOULMAWENDINMI SONIA"
replace S6Q1="NANA BARAK WENDE GLORIA SHELEMIA" if S6Q1=="NANABARAK WENDE GLORIA SHELEMIA"
replace S6Q1="NANA BENEWENDE GRACE INGRID MELVINE" if S6Q1=="NANABENEWENDE GRACE INGRID MELVINE"
replace S6Q1="NIKIEMA ANDI IVAN" if S6Q1=="NIKIEMAANDI IVAN"
replace S6Q1="NIKIEMA BENEWENDE JOSIANE" if S6Q1=="NIKIEMABENEWENDE JOSIANE"
replace S6Q1="NIKIEMA CHRISTELLE WITB YAANDA" if S6Q1=="NIKIEMACHRISTELLE WITB YAANDA"
replace S6Q1="NIKIEMA FABRICE" if S6Q1=="NIKIEMAFABRICE"
replace S6Q1="NIKIEMA KISWENDSIDA ANNIASDAVY" if S6Q1=="NIKIEMAKISWENDSIDA ANNIASDAVY"
replace S6Q1="NIKIEMA OLIVIA" if S6Q1=="NIKIEMAOLIVIA"
replace S6Q1="OUEDA KADJRATOU" if S6Q1=="OUEDAKADJRATOU"

replace S6Q1="OUEDA KARIMATOU" if S6Q1=="OUEDAKARIMATOU"
replace S6Q1="OUEDA PENGWENDE GINETTE" if S6Q1=="OUEDAPENGWENDE GINETTE"
replace S6Q1="OUEDRAOGO DJEMILATOU" if S6Q1=="OUEDRAOGODJEMILATOU"
replace S6Q1="OUEDRAOGO MARIE DIANE SYNTICHE" if S6Q1=="OUEDRAOGOMARIE DIANE SYNTICHE"
replace S6Q1="OUEDRAOGO REINE EPIPHANIE" if S6Q1=="OUEDRAOGOREINE EPIPHANIE"
replace S6Q1="OUEDRAOGO TEGWENDE PATRICIA" if S6Q1=="OUEDRAOGOTEGWENDE PATRICIA"
replace S6Q1="ZONGO OUZEFA" if S6Q1=="ZONGOOUZEFA"
replace S6Q1="ZONGO WENDPOUIRE ULRICH YVES" if S6Q1=="ZONGOWENDPOUIRE ULRICH YVES"
replace S6Q1="ZOUNGRANA ABDOUL MOUMOUNI" if S6Q1=="ZOUNGRANAABDOUL MOUMOUNI"
replace S6Q1="ZOUNGRANA FOUSSENI" if S6Q1=="ZOUNGRANAFOUSSENI"
replace S6Q1="ZOUNGRANA LUCIE" if S6Q1=="ZOUNGRANALUCIE"
replace S6Q1="ZOUNGRANA MOHAMINE" if S6Q1=="ZOUNGRANAMOHAMINE"
replace S6Q1="ZOUNGRANA MOUSTAPHA" if S6Q1=="ZOUNGRANAMOUSTAPHA"
replace S6Q1="ZOUNGRANA NADIATOU" if S6Q1=="ZOUNGRANANADIATOU"
replace S6Q1="KABRE WENDLASSIDA CYNTHIA" if S6Q1=="KABREWENDLASSIDA CYNTHIA"
replace S6Q1="KERE OLIVIA" if S6Q1=="KEREW OLIVIA"
replace S6Q1="YAOGOABDOUL	GUELILOU" if S6Q1=="YAOGOABDOUL	GUELILOU"
replace S6Q1="DAPAMA NASSIRATOU" if S6Q1==" DAPAMA NASSIRATOU"
replace S6Q1="BONKOUNGOU PASCAL" if S6Q1=="BONKOUNGOUPASCAL"
replace S6Q1="LOMPO ABDIAS" if S6Q1=="LOMPOABDIAS"
replace S6Q1="NOULA FLORENCE" if S6Q1=="NOULAFLORENCE"
replace S6Q1="KABRE FATI" if S6Q1=="KABREFATI"
	
	
replace S6Q1="KOUSSOUBE FATIMATA" if S6Q1=="KOUSSOUBEFATIMATA"
replace S6Q1="BEMBAMBA ADELE" if S6Q1=="BEMBAMBAADELE"
replace S6Q1="BEMBAMBA EVARISTE" if S6Q1=="BEMBAMBAEVARISTE"
replace S6Q1="BEMBAMBA PAGUINMANEGRE PAULIN" if S6Q1=="BEMBAMBAPAGUINMANEGRE PAULIN"
replace S6Q1="GUIGMA FADILATOU" if S6Q1=="GUIGMAFADILATOU"
replace S6Q1="KABORE FREDERIC" if S6Q1=="KABOREFREDERIC"
replace S6Q1="NIKIEMA KOUKA CATHERINE" if S6Q1=="NIKIEMAKOUKACATHERINE"
replace S6Q1="NIKIEMA SADIKI" if S6Q1=="NIKIEMASADIKI"
replace S6Q1="OUANGRAOUA KOULSOUM" if S6Q1=="OUANGRAOUAKOULSOUM"
replace S6Q1="ZOUNGRANA RENE" if S6Q1=="ZOUNGRANARENE"
replace S6Q1="TAPSOBA AICHA" if S6Q1=="TAPSOBAAICHA"
replace S6Q1="ZOUNDI MADINATOU" if S6Q1=="ZOUNDIMADINATOU"
replace S6Q1="BOUGMA AMDIATOU" if S6Q1=="BOUGMAAMDIATOU"

replace S6Q1="ZOUNGRANA ABDOUL WAHID" if S6Q1=="EOUNGRANAABDOUL WAHID"
replace S6Q1="KABRE ABDOUL LATIF" if S6Q1=="KABREABDOUL LATIF"
replace S6Q1="BELEM RENE OLIVIA" if S6Q1=="BELEMRENE OLIVIA"
replace S6Q1="COMPAORE WENDPASSAMDE SERAPHINE" if S6Q1=="COMPAORE WENDPASSAMDESERAPHINE"
replace S6Q1="ZONGO DIMITRI" if S6Q1=="ZONGODIMITRI"
replace S6Q1="ZOUNGRANA DIMITRI" if S6Q1=="ZOUNGRANAW DIMITRI"
*ta S6Q1 if Nom_Ecole =="Comm C"
replace S6Q1="BANCE NAFISSATOU" if S6Q1=="BZNCE NAFISSATOU"
replace S6Q1="COMPAORE ANAEL" if S6Q1=="COMPAORE ANZEL"
replace S6Q1="BOUDA MANUELA GRACE" if S6Q1=="BOUDA MANUELA"
replace S6Q1="OUEDRAOGO FADILATOU" if S6Q1=="QUEDRAOGO FADILATOU"
replace S6Q1="OUEDRAOGO GUEMILATOU" if S6Q1=="QUEDRAOGO GUEMILATOU"
replace S6Q1="OUEDRAOGO K MEIMOUNA" if S6Q1=="QUEDRAOGO K MEIMOUNA"
replace S6Q1="OUEDRAOGO O SALAMATA" if S6Q1=="QUEDRAOGO O SALAMATA"
replace S6Q1="OUEDRAOGO P J MAEL" if S6Q1=="QUEDRAOGO P J MAEL"
replace S6Q1="OUMZANGA N A NOELA" if S6Q1=="OUMZANGA N A NOEKA"
*ta S6Q1 if Nom_Ecole =="Zamse"
replace S6Q1="ZOUNGRANA NAFISSATOU 1" if S6Q1=="ZOUNGRANA NAFISSATOU" & S6Q5 ==2
replace S6Q1="NACOULMA IMELDA" if S6Q1=="NACOULMA IMLDA"
replace S6Q1="NACOULMA STEPHANIE" if S6Q1=="NACOULMA STPHANIE"
replace S6Q1="YAOGHO CHRIS G NATHAN" if S6Q1=="YAOGHO CHRISG NATHAN"
replace S6Q1="OUANGRANA SALAMATA" if S6Q1=="ZOUNGRANA SALAMATA"

*ta S6Q1 if Nom_Ecole =="Comm A"
replace S6Q1="BONKOUNGOU PINDWENDE ENOCK URBAIN" if S6Q1=="BONKOUNGOUPINDWENDE ENOCK URBAIN"
replace S6Q1="KONDITAMDE ISAAC ALBERIC" if S6Q1=="KONDITAMDEISAAC ALBERIC"
replace S6Q1="NACOULMA BOWENDOM ADOLPHE JUNIOR" if S6Q1=="NACOULMA BOWENDOM ADOLPHEJUNIOR"
replace S6Q1="TONDE PATOENEWENDE BRUNO" if S6Q1=="TONDEPATOENEWENDE BRUNO"

tab Nom_Ecole
ta S6Q1 if Nom_Ecole =="Secteur II"
replace S6Q1="KABRE KOUDNOAGA ROGER" if S6Q1=="KABRE KOUDNOGA ROGER"
replace S6Q1="SAWADOGO ZENABO" if S6Q1=="OUEDRAOGO ZENABO" & S7PQ2 =="2" 
replace S6Q1="KABRE FAOZIA" if S6Q1=="KABRE FAOAIA"

ta S6Q1 if Nom_Ecole =="Secteur II" & S7PQ2=="5"
replace S6Q1="BOSSINBORGO TALATO GUEDALIA" if S6Q1=="BOSSINBORGOTALATO GUEDALIA" & Nom_Ecole =="Secteur II" & S7PQ2=="5"
replace S6Q1="BOUDA WENDKOUNI FLORE JEDIDA ARIELLE" if S6Q1=="BOUDAWENDKOUNI FLORE JEDIDA ARIELLE" & Nom_Ecole =="Secteur II" & S7PQ2=="5"
replace S6Q1="BOUDA ODILON" if S6Q1=="BOUDAODILON" & Nom_Ecole =="Secteur II" & S7PQ2=="5"
replace S6Q1="BOUDA SAIBATOU" if S6Q1=="BOUDASAIBATOU" &Nom_Ecole =="Secteur II" & S7PQ2=="5"
replace S6Q1="GUIGMA MARIE ARIANE" if S6Q1=="GUIGMAMARIE ARIANE" & Nom_Ecole =="Secteur II" & S7PQ2=="5"
replace S6Q1="NIKIEMA KISWENDSIDA ANNIAS DAVY" if S6Q1=="NIKIEMA KISWENDSIDA ANNIASDAVY" & Nom_Ecole =="Secteur II" & S7PQ2=="5"

ta S6Q1 if Nom_Ecole =="Secteur II" & S7PQ2=="6"
replace S6Q1="COMPAORE YVES ARMEL" if S6Q1=="COMPZORE YVES ARMEL" & Nom_Ecole =="Secteur II" & S7PQ2=="6"


ta S6Q1 if Nom_Ecole =="Basgana A" & S7PQ2=="6"

ta S6Q1 if Nom_Ecole =="Basgana A"
replace S6Q1="DIMZOURE CLAUDINE" if S6Q1=="DIMZOURE CLAUDINE " & Nom_Ecole =="Basgana A" & S7PQ2=="5"
replace S6Q1="YAOGO GUEMINATOU" if S6Q1=="YZOGO GUEMINATOU" & Nom_Ecole =="Basgana A" & S7PQ2=="6"

ta S6Q1 if Nom_Ecole =="Zigla" & S7PQ2=="6"
replace S6Q1="GUIGUA ULRICH" if S6Q1=="GUIGUI ULRICH" & Nom_Ecole =="Zigla" & S7PQ2=="6"
replace S6Q1="KABRE MARIE CHRISTINE PULCHERIE" if S6Q1=="KABRE MARIE PULCHERIE" & Nom_Ecole =="Zigla" & S7PQ2=="6"
replace S6Q1="TAPSOBA FADILATOU" if S6Q1=="TAPIOCA FADILATOU" & Nom_Ecole =="Zigla" & S7PQ2=="6"
replace S6Q1="OUEDRAOGO ANITA JOSIANE" if S6Q1=="OUEDRAOGO ANITA" & Nom_Ecole =="Zigla" & S7PQ2== "5" & S6Q1_Matricule =="6269"

ta S6Q1 if Nom_Ecole =="Gago"

******suppression des nom demandés
drop if S6Q1=="NIKIEMA ASSETA" & Nom_Ecole =="Basgana A" & S7PQ2=="5"
drop if S6Q1=="SAWADOGO WAMANAGRE RAINATOU" & Nom_Ecole =="Secteur II" & S7PQ2=="1"
drop if S6Q1=="NANA ARMEL"
drop if S6Q1=="TIENDREBEOGO"
drop if S6Q1=="DIAMANT GUILLAUME"
drop if S6Q1=="GUIGMA W ELKANA" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="GUIGUI INGRID" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="BOUDA S REINE" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="KABORE AUDREY" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="KABORE EDWIGE" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="KABORE EDWIGE" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="KABORE JANVIER" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="KABORE LARISSA KADIGUETA" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="KABORE PATRICIA" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="NANA  W GUY ALBAN" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="TAPIOCA DIMITRI" & Nom_Ecole=="Secteur III A" & S7PQ2=="5"
drop if S6Q1=="YAOURT ABLASSE" & Nom_Ecole=="Secteur III A" & S7PQ2=="5" 
drop if S6Q1=="YAOURT ZESSIKA" & Nom_Ecole=="Secteur III A" & S7PQ2=="5" 
drop if S6Q1=="YAOURT ZESSIKA W" & Nom_Ecole=="Secteur III A" & S7PQ2=="5" 
drop if S6Q1=="YAOURT KADI" & Nom_Ecole=="Secteur III A" & S7PQ2=="5" 
drop if S6Q1=="ZOUGRANA BENEDICTE" & Nom_Ecole=="Secteur III A" & S7PQ2=="5" 
ta S6Q1 if Nom_Ecole =="Pouswoko" & S7PQ2=="1"
drop if S6Q1=="ZOUNGRANA ADAMA" & Nom_Ecole =="Pouswoko" & S7PQ2=="3" 
drop if S6Q1=="ZOUNGRANA ANGELINE" & Nom_Ecole =="Pouswoko" & S7PQ2=="1" 

ta S6Q1 if Nom_Ecole =="Kyryann" & S7PQ2=="4"
drop if inlist(S6Q1, "47", "BELEM GODEFROY") & Nom_Ecole =="Kyryann" & S7PQ2=="4"

ta S6Q1 if Nom_Ecole =="Koupeulghin" & S7PQ2=="5"
drop if inlist(S6Q1, "NAKOULMA SOULEYMANE", "NANA SAKINATOU", "OUANGA WASSILATOU") & Nom_Ecole =="Koupeulghin" & S7PQ2=="5"

ta S6Q1 if Nom_Ecole =="Secteur III A" & S7PQ2=="5"
drop if inlist(S6Q1,"GUIGMA EZEKIEL", "NANA W GUY ALBAN") & Nom_Ecole =="Secteur III A" & S7PQ2=="5" 
replace S6Q1 ="GUIGMA W ELKANA" if S6Q1 == "GUIGUI W ELKANA" & Nom_Ecole =="Secteur III A" & S7PQ2=="5"

ta S6Q1 if Nom_Ecole =="Comm C" & S7PQ2=="5"
replace S6Q1 ="OUEDRAOGO ABDOUL FATAO ENZO" if S6Q1 == "OUEDRAOGO FATAO" & Nom_Ecole =="Comm C" & S7PQ2=="5"

ta S6Q1 if Nom_Ecole =="Basgana A" & S7PQ2=="6"
drop if S6Q1=="DIMZOURE CLAUDINE "

ta S6Q1 if Nom_Ecole =="Mokin" & S7PQ2=="4"
duplicates report S6Q1 if Nom_Ecole =="Mokin" & S7PQ2=="4"
duplicates drop S6Q1 if Nom_Ecole =="Mokin" & S7PQ2=="4", force
replace S6Q1 ="BOUDA IDA P." if S6Q1 == "BOUDAIDA P" & Nom_Ecole =="Mokin" & S7PQ2=="4"
replace S6Q1 ="BAGUIAN OBAIDATOU" if S6Q1 == "BAGUIAN OBAIDATOU S" & Nom_Ecole =="Mokin" & S7PQ2=="4"

ta S6Q1 if Nom_Ecole =="Zigla" & S7PQ2=="6"
replace S6Q1 ="GUIGMA ULRICH" if S6Q1 == "GUIGUA ULRICH" & Nom_Ecole =="Zigla" & S7PQ2=="6"
replace S6Q1 ="ZOUNGRANA SOUGRINOMA REINE EMELINE" if S6Q1 == "ZOUNGRANA SOUGRINOMA REINE EMILINE" & Nom_Ecole =="Zigla" & S7PQ2=="6"

ta S6Q1 if Nom_Ecole =="Secteur II" & S7PQ2=="1"
*br S6Q1 if Nom_Ecole =="Secteur II" & S7PQ2=="1"
drop if S6Q1 =="YERBANGA W STEPHANE" & Nom_Ecole =="Secteur II" & S7PQ2=="1"

ta S6Q1 if Nom_Ecole =="Secteur II" & S7PQ2=="5"
replace S6Q1 ="KABRE FOZIA" if S6Q1=="KABRE FAOZIA" & Nom_Ecole =="Secteur II" & S7PQ2=="4"
replace S6Q1_Matricule="1345" if S6Q1=="DIMZOURE ALIMATA" & Nom_Ecole =="Secteur II" & S7PQ2=="3" 
replace S6Q1_Matricule="1343" if S6Q1=="SEIHON SOPHIANE" & Nom_Ecole =="Secteur II" & S7PQ2=="3" 

replace S6Q1_Matricule="1344" if S6Q1=="COMPAORE ASHLEY " & Nom_Ecole =="Secteur II" & S7PQ2=="3" 
replace S6Q1="COMPAORE ASHLEY" if S6Q1=="COMPAORE ASHLEY " & Nom_Ecole =="Secteur II" & S7PQ2=="3"
replace S6Q1="OUEDRAOGO RAOGO KEVIN" if S6Q1=="OUEDRAOGO KEVIN" & Nom_Ecole =="Secteur II" & S7PQ2=="3" 
 
ta S6Q1 if Nom_Ecole =="Larga" & S7PQ2=="6"
replace S7PQ2="1" if S7PQ2=="2" & S6Q1=="GOUBGOU RAPHAEL" & Nom_Ecole =="Larga"
drop if S6Q1=="ROUAMBA VALENTIN" & Nom_Ecole =="Larga" & S7PQ2=="4" 
replace S6Q1="ROUAMBA CHARLOTTE" if S6Q1=="ROUABA CHARLOTTE" & Nom_Ecole =="Larga" & S7PQ2=="6"  

ta S6Q1 if Nom_Ecole =="Mokin" & S7PQ2=="6"
replace S6Q1="NAKOULMA YVETTE" if S6Q1=="NACOULMA YVETTE" & Nom_Ecole =="Mokin" & S7PQ2=="6"  
 
ta S6Q1 if Nom_Ecole =="Basgana A" & S7PQ2=="6"
drop if S6Q1 =="CONGO ASSETA" & Nom_Ecole =="Basgana A" & S7PQ2=="1"
duplicates report S6Q1 if Nom_Ecole =="Basgana A" & S7PQ2=="1"
duplicates drop S6Q1 if Nom_Ecole =="Basgana A" & S7PQ2=="1", force 

ta S6Q1 if Nom_Ecole =="Gastoega" & S7PQ2=="4"
replace S6Q1="BOUGMA ISMAILA" if S6Q1=="BOUGMA ISMAELA" & Nom_Ecole =="Gastoega" & S7PQ2=="4"


ta S6Q1 if Nom_Ecole =="Koupeulghin" & S7PQ2=="5"

replace S6Q1="TIEMTORE ABDOUL MATINOU" if S6Q1=="TIEMTOREABDOUL MATINOU" & Nom_Ecole =="Koupeulghin" & S7PQ2=="2"
replace S6Q1="TIENDREBEOGO ABDOUL GAFAROU" if S6Q1=="TIENDREBEOGO ABDIUL GAFAROU" & Nom_Ecole =="Koupeulghin" & S7PQ2=="2"

replace S7PQ2="3" if S7PQ2=="2" & S6Q1=="BOUDA ROLAND" & Nom_Ecole =="Koupeulghin" & S7PQ2=="2"
replace S7PQ2="3" if S7PQ2=="2" & S6Q1=="COMPAORE RIHANATOU" & Nom_Ecole =="Koupeulghin" & S7PQ2=="2"

drop if inlist(S6Q1, "BELEM POGBIEVA", "TIEMTORE ABDOUL MATINOU", "TIEMTORE SOUMAYATOU", "TIEMTORE MARDIYATOU", "TIEMTOREMAISSAMATOU BIBATA") & Nom_Ecole =="Koupeulghin" & S7PQ2=="2"

replace S6Q1="HARO SALAMATA" if S6Q1=="HARA SALAMATA" & Nom_Ecole =="Koupeulghin" & S7PQ2=="5"
replace S6Q1="SEDEGO WENDWAOGA MEDINA" if S6Q1=="SEDEGO WENDWZOGO MEDINA" & Nom_Ecole =="Koupeulghin" & S7PQ2=="5"
replace S6Q1="ROUAMBA MOHAMADI" if S6Q1=="ROUAMBA MOHAMADO" & Nom_Ecole =="Koupeulghin" & S7PQ2=="5"


ta S6Q1 if Nom_Ecole =="Zaptenga " & S7PQ2=="3"
replace S6Q1="BAGA ABDOUL HAMIDOU" if S6Q1=="BAGA HAMIDOU" & Nom_Ecole =="Zaptenga " & S7PQ2=="3"

ta S6Q1 if Nom_Ecole =="Sect 5 " & S7PQ2=="1"
duplicates report S6Q1 if Nom_Ecole =="Sect 5 " & S7PQ2=="1"
duplicates drop S6Q1 if Nom_Ecole =="Sect 5 " & S7PQ2=="1", force 
duplicates report S6Q1 if Nom_Ecole =="Sect 5 " & S7PQ2=="2"

ta S6Q1 if Nom_Ecole =="Gago" & S7PQ2=="6"

replace S6Q1="CONGO SOUMAILA" if S6Q1=="CONGO SOUMAIKA" & Nom_Ecole =="Gago" & S7PQ2=="1"
replace S6Q1="NANA K CASIMIR" if S6Q1=="NAN K CASIMIR" & Nom_Ecole =="Gago" & S7PQ2=="1"
replace S6Q1="ILBOUDO BERENGER" if S6Q1=="NANA BERENGER" & Nom_Ecole =="Gago" & S7PQ2=="2"
replace S6Q1="COMPAORE JACOB" if S6Q1=="BOUDA JACOB" & Nom_Ecole =="Gago" & S7PQ2=="3"
replace S6Q1="BARRY ABDOUL AZIZ" if S6Q1=="BARRY ADAMA" & Nom_Ecole =="Gago" & S7PQ2=="4"
replace S6Q1="NACOULMA ELODIE" if S6Q1=="NACOULLA ELODIE" & Nom_Ecole =="Gago" & S7PQ2=="5"
replace S6Q1="BOUDA K. S. DAVID" if S6Q1=="BOUDA SOSTHENE DAVID" & Nom_Ecole =="Gago" & S7PQ2=="6"
replace S6Q1="ZOUNGRANA MASSOUDOU" if S6Q1=="ZOUNGRANA MASSOUD" & Nom_Ecole =="Gago" & S7PQ2=="6"
replace S6Q1="OUANGRAWA ASSETA" if S6Q1=="WANGRAWA ASSETA" & Nom_Ecole =="Gago" & S7PQ2=="6"
replace S6Q1="CONGO ABDOUL RAZACK OUANGRAWA AIDA" if S6Q1=="CONGO ABDOUL RAZACK" & Nom_Ecole =="Gago" & S7PQ2=="3" & S6Q1_Matricule =="695"

ta S6Q1 if Nom_Ecole =="Mokin" & S7PQ2=="6"
duplicates report S6Q1 if Nom_Ecole =="Mokin" & S7PQ2=="6"
duplicates drop S6Q1 if Nom_Ecole =="Mokin" & S7PQ2=="6", force

replace S6Q1="OUEDRAOGO EUGENE EUGENIE" if S6Q1=="OUEDRAOGO EUGENE" & Nom_Ecole =="Mokin" & S7PQ2=="6"

ta S6Q1 if Nom_Ecole =="Basgana B" & S7PQ2=="5"
replace S7PQ2="2" if S7PQ2 =="4" & Nom_Ecole =="Basgana B" & S6Q1=="OUEDRAOGO AMI"
replace S6Q1="SANKARA ALIRATOU" if S6Q1=="SANKARA ALIRARATOU" & Nom_Ecole =="Basgana B" & S7PQ2=="5"
sort S6Q1

*************
*br S6Q1 if Nom_Ecole =="Basgana A" & S7PQ2=="1"
ta S6Q1 if Nom_Ecole =="Basgana A" & S7PQ2=="1"
replace S6Q1="BONKOUNGOU AZIZ" if S6Q1=="BONKOUNGO AZIZ" & Nom_Ecole =="Basgana A" & S7PQ2=="1"
replace S6Q3_age_001=6 if S6Q3_age_001==7 & S6Q1=="BONKOUNGOU AZIZ" & Nom_Ecole =="Basgana A" & S7PQ2=="1"
replace S6Q3_age_001=6 if S6Q3_age_001==7 & S6Q1=="BOUGMA AMINATA" & Nom_Ecole =="Basgana A" & S7PQ2=="1"
replace S6Q3_age_001=6 if S6Q3_age_001==7 & S6Q1=="BOUGMA NEMATA" & Nom_Ecole =="Basgana A" & S7PQ2=="1"
replace S6Q3_age_001=7 if S6Q3_age_001==6 & S6Q1=="COMPAORE AMINATA" & Nom_Ecole =="Basgana A" & S7PQ2=="1"
replace S6Q3_age_001=6 if S6Q3_age_001==8 & S6Q1=="COMPAORE ASSETOU" & Nom_Ecole =="Basgan6 A" & S7PQ2=="1"
replace S6Q1="SANKARA ALIRATOU" if S6Q1=="SANKARA ALIRARATOU " & Nom_Ecole =="Basgana B" & S7PQ2=="5"
*******************
ta S6Q1 if Nom_Ecole =="Comm B" & S7PQ2=="6"
replace S6Q1="NACOULMA ELIZE" if S6Q1=="NACOULMA ELIEE" & Nom_Ecole =="Comm B" & S7PQ2=="1"
replace S6Q1="ZOUNGRANA PINGDWENDE ALI" if S6Q1=="ZOUNGRANA PINGDWENDEALI" & Nom_Ecole =="Comm B" & S7PQ2=="1"
replace S6Q1="KIEMTORE OSIAS" if S6Q1=="KEMTORE OSIAS" & Nom_Ecole =="Comm B" & S7PQ2=="2"
replace S6Q1="YERBANGA ARTUR" if S6Q1=="YERBANGAARTUR" & Nom_Ecole =="Comm B" & S7PQ2=="6"
replace S6Q1="BONKOUNGOU GUESWENDE ESAIE" if S6Q1=="BONKOUNGOUGUESWENDE ESAIE" & Nom_Ecole =="Comm B" & S7PQ2=="3"
replace S6Q1="BOUDA ZINDWENDTAORE BLANDINE" if S6Q1=="BOUDA ZINDWENDTAOREBLANDINE" & Nom_Ecole =="Comm B" & S7PQ2=="3"
replace S6Q1="COMPAORE NOURIDINE" if S6Q1=="COMPAORENOUROUDINA" & Nom_Ecole =="Comm B" & S7PQ2=="3"
replace S6Q1="KABORE TOUWENDSIDA DORAS" if S6Q1=="KABORE TOUWENDSIDA DORCS" & Nom_Ecole =="Comm B" & S7PQ2=="6"
replace S6Q1="ZIGANI W. ELIEL" if S6Q1=="ZIGANI ELIEL" & Nom_Ecole =="Comm B" & S7PQ2=="6"

**********
drop if S6Q1=="BAGA AMADO" & Nom_Ecole =="Comm B" & S7PQ2=="1"
drop if S6Q1=="KIEMTORE AINATOU" & Nom_Ecole =="Comm B" & S7PQ2=="2"
drop if S6Q1=="KARL" & Nom_Ecole =="Comm B" & S7PQ2=="6"

ta S6Q1 if Nom_Ecole =="Comm A" & S7PQ2=="1"
replace S6Q1="COMPAORE WENDKOUNI BENJAMINE ASTRIDE" if S6Q1=="COMPAORE WENDKOUNI BENJAMINE ASTRIDE .." & Nom_Ecole =="Comm A" & S7PQ2=="1"
replace S6Q1="NACOULMA ABDOUL AZIZ" if S6Q1=="NACOULMA ABDOUK BASSITE" & Nom_Ecole =="Comm A" & S7PQ2=="1"
replace S7PQ2="4" if S7PQ2=="5" & S6Q1 =="DIPAMA ALOYS" & Nom_Ecole =="Comm A"
replace S7PQ2="4" if S7PQ2=="5" & S6Q1 =="NIKIEMA LELETOU" & Nom_Ecole =="Comm A"

ta S6Q1 if Nom_Ecole =="Zigla" & S7PQ2=="5"

replace S6Q1="ZONGO DONALD" if S6Q1=="ZONGO" & Nom_Ecole =="Zigla" & S7PQ2=="5"
replace S6Q1="ILBOUDO TITE ANGELINE" if S6Q1=="IBOUDO TITE ANGELINE" & Nom_Ecole =="Zigla" & S7PQ2=="5"
replace S6Q1="ILBOUDO TITE ANGELINE" if S6Q1=="IBOUDO TITE ANGELINE" & Nom_Ecole =="Zigla" & S7PQ2=="5"
replace S6Q1="ZOUNGRANA W. DIMITRI" if S6Q1=="ZOUNGRANA DIMITRI" & Nom_Ecole =="Zigla" & S7PQ2=="5"

replace S6Q1="OUEDRAOGO ANITA JOSIANE" if S6Q1=="OUEDRAOGO ANITA" & Nom_Ecole =="Zigla" & S7PQ2== "5" & S6Q1_Matricule=="6269"

duplicates report S6Q1 if Nom_Ecole =="Zigla" & S7PQ2=="5"

duplicates drop S6Q1 if Nom_Ecole =="Zigla" & S7PQ2=="5", force


ta S6Q1 if Nom_Ecole =="Sakuilga" & S7PQ2=="4"

save base_eleve_brute, replace 
 
**************************************************
use base_eleve_brute, clear

duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S7PQ2 S6Q1

duplicates tag ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S7PQ2 S6Q1,gen(doublon_eleve)
sort S6Q1
*br if doublon_eleve!=0


duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S7PQ2 S6Q1, force

*****convertir l'âge en date de naissance 

replace S6Q3_age_001 = 2024 -S6Q3_age_001 if S6Q3_age_001 >22 & S6Q3_age_001!=.

capture drop annee_naiss
gen annee_naiss = int(today - 365.25 * S6Q3_age_001)
format annee_naiss %td
ta annee_naiss

replace S6Q3= annee_naiss if S6Q3==.

save  base_eleve_complete, replace 





***********extraction des données importation des élèves

use base_eleve_complete, clear 

gen file_name=.
destring S6Q1_Matricule, gen (matricule) force
tostring matricule, gen(matricule1)
forval i=1/9 {
replace matricule1 = "000" + "`i'" if matricule== `i' 
}

forval i=10/99 {
replace matricule1 = "00" + "`i'" if matricule== `i' 
}

forval i=100/999 {
replace matricule1 = "0" + "`i'" if matricule== `i' 
}
drop matricule S6Q1_Matricule
replace matricule1 ="" if matricule1=="."
rename matricule1 matricule
gen n_extrait=.
gen nom_prenom_pere=.
gen nom_prenom_mere=.
gen nom_prenom_tel_pers_pre_besoin=. 
gen updated_by=.
gen created_by=.	
gen deleted_at=. 
gen created_at=.	
gen updated_at=.
gen domicile_eleve=.
gen annee_id=2024
rename (_uuid S6Q1 S6Q3 S6Q3_Lieu S6Q2 S6Q10 S7Q10) (id nom_prenom date_naissance lieu_naissance genre vie_parents telephone)
rename (S6Q11 S6Q12)  (profession_pere profession_mere) 
rename S6Q17 vie_chez_tuteur 
rename (S6Q4 S6Q6 S6Q7) (eleve_statut eleve_handicap eleve_victime_violence)
tab S6Q7_1, gen (victime)
gen victime_stigmatisation=.
gen victime_violence_sexuelle=.
rename victime1 victime_violence_physique
rename victime2 victime_violence_emotionnelle
rename victime3 victime_autre
rename (S6Q9 S6Q13 S6Q14 S6Q15 S6Q16) (eleve_nationalite niveau_instruction_pere niveau_instruction_mere statut_mat_pere statut_mat_mere)
rename (S6Q18 S6Q19 S6Q20) (eleve_dort_moustiquaire eleve_distance_domicile eleve_moyen_deplacement)	
rename S7PQ2 classe_id
rename S0Q5 ecole_code
rename (S7PQ3 S7PQ1 S7Q1 S7Q2 S7PQ3_11 S7PQ3_12 S7PQ3_13 S7PQ3_14 S7PQ3_15 S7PQ3_16 S7Q41 S7Q42 S7Q43 S7Q44 S7PQ41 S7PQ42 S7PQ43 S7PQ44 S7PQ45 S7PQ51 S7PQ52 S7PQ53 S7PQ54 S7PQ55) (redoublant eleve_frequent_preced eleve_frere_soeur_frequent eleve_bourse_etude eleve_classe_redouble_cp1 eleve_classe_redouble_cp2 eleve_classe_redouble_ce1	eleve_classe_redouble_ce2 eleve_classe_redouble_cm1	eleve_classe_redouble_cm2 eleve_suivi_off	eleve_suivi_domicile eleve_suivi_centre	eleve_suivi_groupe eleve_mat_didact_table	eleve_mat_didact_livres	eleve_mat_didact_tableaux	eleve_mat_didact_tablette	eleve_mat_didact_autres eleve_menage_tele	eleve_menage_radio	eleve_menage_internet	eleve_menage_electricite	eleve_menage_autre)

label define redoublant 1 "OUI" 0 "NON"
label val redoublant redoublant

label define eleve_distance_domicile 1 "Moins de 3km" 2 "3km à 5km" 3 "Plus de 5km"
label val eleve_distance_domicile eleve_distance_domicile

*destring classe_fre, replace 
*label define classe_fre 1 "CP1" 2 "CP2" 3 "CE1" 4 "CE2" 5 "CM1" 6 "CM2"
*label val classe_fre classe_fre

gsort Nom_Ecole nom_prenom classe_id
split nom_prenom, parse(" ") gen(nom_prenom)
rename nom_prenom1 nom
gen espaces=" "
egen prenom = concat(nom_prenom2 espaces nom_prenom3 espaces nom_prenom4 espaces nom_prenom5 espaces nom_prenom6 espaces nom_prenom7)
replace prenom = usubinstr(prenom, "  ","",.)
ta prenom, m
ta nom_prenom if prenom==""
drop nom_prenom nom_prenom2- nom_prenom7 espaces
*gen longueur=length(nom_prenom)

order S0Q1 ID_Region S0Q2 ID_Province S0Q3 ID_Commune S0PQ1 ID_ceb S0Q4 ID_Village ecole_code  Nom_Ecole id nom prenom classe_id Nom_Ecole date_naissance lieu_naissance genre telephone file_name matricule n_extrait nom_prenom_pere nom_prenom_mere nom_prenom_tel_pers_pre_besoin updated_by created_by deleted_at created_at updated_at domicile_eleve annee_id profession_pere profession_mere vie_chez_tuteur vie_parents eleve_statut eleve_handicap eleve_victime_violence victime_stigmatisation victime_violence_sexuelle victime_violence_sexuelle victime_violence_physique victime_violence_emotionnelle victime_autre eleve_nationalite niveau_instruction_pere niveau_instruction_mere statut_mat_pere statut_mat_mere eleve_dort_moustiquaire eleve_distance_domicile eleve_moyen_deplacement redoublant eleve_frequent_preced eleve_frere_soeur_frequent eleve_bourse_etude eleve_classe_redouble_cp1 eleve_classe_redouble_cp2 eleve_classe_redouble_ce1	eleve_classe_redouble_ce2 eleve_classe_redouble_cm1	eleve_classe_redouble_cm2 eleve_suivi_off	eleve_suivi_domicile eleve_suivi_centre	eleve_suivi_groupe eleve_mat_didact_table	eleve_mat_didact_livres	eleve_mat_didact_tableaux	eleve_mat_didact_tablette	eleve_mat_didact_autres eleve_menage_tele	eleve_menage_radio	eleve_menage_internet	eleve_menage_electricite	eleve_menage_autre 
foreach name in "Basgana A"	"Basgana B"	"Comm A"	"Comm B"	"Comm C"	"Dayassemnore"	"Gago"	"Ganwoko"	"Gastoega"	"Kassougou"	"Kira "	"Kougri"	"Koupeulghin"	"Kyryann"	"Larga"	"Leongo"	"Loure"	"MANGA EVANGELIQUE"	"Mokin"	"Pouswoko"	"Sakuilga"	"Sect 5 "	"Secteur II"	"Secteur III A"	"Secteur III B"	"Siltouko A"	"Siltouko B" "Toula"	"Zamse"	"Zangin"	"Zaptenga "	"Zigla" "Catholique A" "Catholique B" {
preserve 
keep if Nom_Ecole == "`name'"
export excel using "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\BaseEleveBingoManga\Données à importer élèves_Manga\élèves_`name'.xlsx", sheet("`name'", replace) firstrow(var)
restore
}


***********extraction de données élèves 
   
use base_eleve_complete, clear 

gen classetenue1=S7PQ2

tostring S0Q5,replace

merge m:1 ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 classetenue1 using base_enseigant_fusion_eleve
keep if _merge==3

*save base_eleve_complete, replace 

bys Nom_Ecole classetenue1: gen effectif_eleve=_N
*gen effectif_eleve=_n
collapse (sum) effectif_eleve,by(Nom_Ecole classetenue1 S4Q1 S6Q1 )
destring classetenue1,replace
label define classe 1 "CP1" 2 "CP2" 3 "CE1" 4 "CE2" 5 "CM1" 6 "CM2",modify
label val classetenue1 classe
label var S4Q1 "Nom d'un enseignant de la classe"
label val classetenue1 classe
label var S4Q1 "Nom d'un enseignant de la classe"
label var classetenue1 "Classe"
label var effectif_eleve "Effectif saisi"
label var S6Q1 "Nom Elève"
order Nom_Ecole classetenue1 S4Q1 effectif_eleve S6Q1
foreach name in "Basgana A"	"Basgana B"	"Comm A"	"Comm B"	"Comm C"	"Dayassemnore"	"Gago"	"Ganwoko"	"Gastoega"	"Kassougou"	"Kira "	"Kougri"	"Koupeulghin"	"Kyryann"	"Larga"	"Leongo"	"Loure"	"MANGA EVANGELIQUE"	"Mokin"	"Pouswoko"	"Sakuilga"	"Sect 5 "	"Secteur II"	"Secteur III A"	"Secteur III B"	"Siltouko A"	"Siltouko B" "Toula"	"Zamse"	"Zangin"	"Zaptenga "	"Zigla" "Catholique A" "Catholique B" {
preserve 
keep if Nom_Ecole == "`name'"
export excel using "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Manga14032025\Effectifs des élèves/effectifs_`name'.xlsx", sheet("`name'", replace) firstrow(varlabel)
restore
}





