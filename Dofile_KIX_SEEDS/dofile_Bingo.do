****** TRAITEMENT DE LA BASE ENSEIGNANTS Bingo

cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025"

**Importation des identifaints enseignants
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_01032025\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_VERSION2_-_latest_version_-_False_-_2025-03-01-16-06-42.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear 
save base_id_enseignant, replace 

**importation des information sur des enseignants 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_01032025\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_VERSION2_-_latest_version_-_False_-_2025-03-01-16-06-42.xlsx", sheet("Enseignant") firstrow clear

rename _submission__uuid _uuid

save base_info_enseignant, replace 

******************fusion des base 

use base_id_enseignant, clear
merge 1:m _uuid using base_info_enseignant
drop _merge
drop if Nom_Region=="CENTRE SUD"
replace S4Q4 =usubinstr(S4Q4," ","",.)

save base_enseignant_brute, replace
 
*********Traitement des informations des enseignants 

use base_enseignant_brute, clear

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

**trier les nom et le numero matricule 
sort S4Q1 S4Q4

duplicates report S4Q1 S4Q4 S4Q3_age S0Q5 S5PQ7

duplicates drop S4Q1 S4Q4 S4Q3_age S0Q5 S5PQ7, force
duplicates tag S4Q1 S4Q4 S4Q3_age S0Q5 S5PQ7, gen (doublon_)
drop if doublon_ !=0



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
replace class_Tenue="CE1 CM1" if class_Tenue=="CE1CM1 "
replace class_Tenue =usubinstr(class_Tenue," ","",.)
ta class_Tenue


**************Supprimer les vides au niveau du matricule
replace S4Q1="DIALLO KAM OBY MARIETTE" if S4Q1=="DIALLO KAM OBY  MARIETTE"
replace Nom_Ecole= "ZEKEMZOUGOU" if Nom_Ecole== "NOURL ISLAM" & S4Q1== "KANDO ANGELE"
replace S4Q1="LOMPO KIANYENOU" if S4Q1=="LOMPO  KIANYENOU"

********Correction de numero matricule 
replace S4Q4="287747U" if S4Q4=="287747u"
replace S4Q4="363308X" if S4Q4=="363308x"
replace S4Q4="252483T" if S4Q4=="252483t"
replace S4Q4="223428F" if S4Q4=="223428f"

replace S4Q4="298169J" if S4Q4=="298169j"
replace S4Q4="320951K" if S4Q4=="320951k"
replace S4Q4="276384X" if S4Q4=="276384x"
replace S4Q4="266014V" if S4Q4=="266014v"
replace S4Q4="252802C" if S4Q4=="252802c"
replace S4Q4="252833Y" if S4Q4=="252833y"
replace S4Q4="201805U" if S4Q4=="201805u"
replace S4Q4="106461K" if S4Q4=="106461k"
replace S4Q4="363627F" if S4Q4=="363627f"

*************correction titulaire, suppléant, directeur
replace S5PQ4=1 if S4Q1=="DABIRE YELBEBEBATERSOB RITA DEBORAH"
replace S5PQ4=2 if S4Q1=="SEBOGO T SIDIKI"
 
duplicates report S4Q1 Nom_Ecole 
duplicates drop S4Q1 Nom_Ecole, force 
drop if S4Q1 == "GG"
save base_enseignant_complete, replace

************************************************
use base_enseignant_complete, clear

****extraction des données enseignants plateforme 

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

****creation de mail 
gen nom_recod= ustrlower(nom_prenom,"fr")
replace nom_recod = usubinstr(nom_recod, " ","",.)
replace email= nom_recod+"_kix@gmail.com" if email==""
drop nom_recod
replace email= ustrlower(email,"fr")

sort Nom_Ecole nom_prenom
keep if fonction !=1
export excel S0Q2 ID_Province S0Q3 ID_Commune S0PQ1 Nom_ceb ID_ceb S0Q4 ID_Village S0Q5 Nom_Ecole classe_id nom_prenom	datenais	telephone	email genre	datepriseservice	type	fonction	nationalite dernier_diplome personnel_matricule	distance_ecole_domicile	enseignant_format_pro diplome_format_pro	personnel_post_occupe	personalanneeexperience observation	reference_cnib	typeidentite nip_cnib	domaine	adr_personnelle response_format_pro using "Donnée_telechargeable_personnel_Bingo.xlsx", sheetreplace firstrow(var)


****************labélisation de la variable exercée par l'enseignant 
*label define S5PQ4 1 "Directeur" 2 "Titulaire" 3 "Suppléant(e)", modify
*label val S5PQ4 S5PQ4


********************************
use base_enseignant_complete, clear

rename (_uuid S4Q1 S4Q2 S4Q4 S5PQ4 S4Q5 S4Q6 Nom_Ecole S0Q5) (id ecole_directeur_nom_prenom	ecole_directeur_sexe ecole_directeur_matrricule	ecole_directeur_emploi ecole_phone	ecole_email ecole_nom	ecole_code)

gen ecole_directeur_charge=1

keep if ecole_directeur_emploi==1
keep ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_directeur_nom_prenom	ecole_directeur_sexe ecole_directeur_matrricule	ecole_directeur_emploi	ecole_email	ecole_phone ecole_directeur_charge ecole_nom	ecole_code

duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code 
 duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code, force

save base_plateform22, replace


********************titulaire de classe
**********
use base_enseignant_complete, clear

tab S5PQ4
drop if S5PQ7=="5 3"

*keep if  S5PQ4==2

split S5PQ7, parse(" ") gen(classetenue)
preserve
keep if classetenue2==""
save classe_enseignant_unique,replace
restore
drop if classetenue2==""

expand 2 if classetenue2=="3"
expand 2 if classetenue2=="2"
expand 2 if classetenue2=="4"

bys ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 classetenue1: gen order=_n 
replace classetenue1=classetenue2 if order==2
drop order 
append using classe_enseignant_unique,force
keep ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S4Q4 S4Q1 classetenue1 Nom_Ecole S5PQ4
duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5   classetenue1
sort ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5   classetenue1 S5PQ4
duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5   classetenue1,force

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
*/


*********************************************************************************



****************************etablissement 

*** TRAITEMENT DE la base etablissement primaire Bingo


****Importation des identifaints etablissement 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear



*drop if _uuid =="ac222c0d-5c81-47a8-b13d-4686e312430d"


*duplicates report Nom_Ecole

duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village Nom_Ecole	S0Q5 

duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village Nom_Ecole S0Q5, force

drop if Nom_Region=="CENTRE SUD"

save base_id_etabliss, replace

***********
use base_id_etabliss, clear 

drop if Nom_Region=="CENTRE SUD"


rename (_uuid Nom_Ecole S0Q5 S0Q7)(id ecole_nom	ecole_code	ecole_annee_ouverture)

rename (S0Q13 S0Q14 S0Q15 S0PQ2) (ecole_statut	ecole_situation_admin	ecole_ref_arrete_ouverture	ecole_type)

rename (S0Q16 S0Q6 S0Q1 S0Q2 S0Q3 S0PQ1 S0Q4) (ecole_mode_recrutement	ecole_milieu ecole_region ecole_province	ecole_commune	ecole_ceb	ecole_secteur_village)

rename (_INTgpscoord_latitude _INTgpscoord_longitude  _INTgpscoord_precision) (latitude longititude precision)


gen ecole_cycle=1
gen annee_id =2024

rename (S0Q11 S0Q9 ecole_type) (ecole_boite_postal	ecole_logo 	ecole_type_enseignement)

keep id ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom ecole_code	ecole_annee_ouverture ecole_statut	ecole_situation_admin	ecole_ref_arrete_ouverture	ecole_type ecole_mode_recrutement	ecole_milieu ecole_region ecole_province	ecole_commune	ecole_ceb	ecole_secteur_village ecole_boite_postal	ecole_logo 	ecole_type_enseignement ecole_cycle annee_id latitude longititude precision

duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code 

duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code, force

 
save base_plateform, replace


*******************************fusion base plate form

use base_plateform, clear 
merge 1:1 ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code using base_plateform22
keep if _merge ==3
drop _merge
export excel using "Donnée_telechargeable_etablisement_Bingo.xlsx", sheetreplace firstrow(var)


*******Extraction des données générales de l'école 

use base_id_etabliss, clear
split S1Q46, parse(" ") gen(regl_interieur)
gen a1="["
gen a2 = "]"
gen a3="-"
egen regle_interieur = concat(a1 a3 regl_inter~1 a3 regl_inter~2 a3 regl_inter~3 a3 regl_inter~4 a3 regl_inter~5 a3 a2)
replace regle_interieur = usubinstr(regle_interieur, "----","-",.)
replace regle_interieur = usubinstr(regle_interieur, "---","-",.)
replace regle_interieur = usubinstr(regle_interieur, "--","-",.)

ta S1Q47 
split S1Q47, parse(" ") gen(communique_regl)
egen regle_communique =concat (a1 a3 communique_regl1 a3 communique_regl2 a3 communique_regl3 a3 a2)
replace regle_communique = usubinstr(regle_communique, "--","-",.)

gen annee_id=2024
gen deleted_at=.
gen created_at=.	
gen updated_at=. 
export excel _uuid	annee_id	S0Q5	regle_interieur	S1Q41_1_Garcons	S1Q41_1_Filles	regle_communique	S1Q41	S1Q45	S1Q44	S1Q42	S1Q43	S1Q34_APE 	S1Q34_AME	S1Q33_APE 	S1Q33_AME	S1Q49_1	S1Q48	S1PQ22		S1Q1	S1Q3	S1PQ21	S1Q35	S1Q2	S1Q49	S1Q32	S1PQ20	S1PQ23 deleted_at created_at updated_at using "Donnée_génrale_école_Bingo.xlsx", sheetreplace firstrow(var)



/*
************fusion des bases etablissement



local var sheets "Utilise TableauSU Magasins Logements Cuisines Latrines B_admin NonUtilise Bibliotheques"
      
foreach sheet in `sheets' {
    * Importer la feuille
    import excel "Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-11-16-21-42-56.xlsx", sheet("`sheet'") firstrow clear
    rename _submission__uuid _uuid

    * Enregistrer la base au format Stata
    save "`sheet'.dta", replace

    * Ouvrir la base principale
    use "base_id_etabliss.dta", clear

    * Fusionner avec la base principale en gardant toutes les variables
    merge 1:m ID using "`sheet'.dta"

    * Garder uniquement les observations correspondantes
    keep if _merge == 3
    drop _merge

    * Enregistrer la base fusionnée
    save "base_id_etabliss.dta", replace

    * Exporter les données en Excel avec les en-têtes de variables

}
*/

******Salles utilisées

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("Utilise") firstrow clear

rename _submission__uuid _uuid
*drop if _uuid =="6c736903-d12d-4b1e-a80c-1d81a7332645"
duplicates report _uuid
save base_local_utilise, replace


*****Tableau utilisé

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("TableauSU") firstrow clear

rename _submission__uuid _uuid
save base_tableau_util, replace


*****Bureau administratif 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("B_admin") firstrow clear

rename _submission__uuid _uuid
save base_bureau_admin, replace


******Magasins

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("Magasins") firstrow clear

rename _submission__uuid _uuid
save base_magasin, replace 


*******Logements
 
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("Logements") firstrow clear

rename _submission__uuid _uuid
save base_logement, replace


****************Cuisines 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("Cuisines") firstrow clear

rename _submission__uuid _uuid
save base_cuisine, replace


************Latrines

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("Latrines") firstrow clear

rename _submission__uuid _uuid
save base_latrines, replace


/*
*********Salle informatiques

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_21102024\Manga2110\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_MANGA_-_latest_version_-_False_-_2024-10-21-13-57-41.xlsx", sheet("Sallesinformatiques") firstrow clear
rename _submission__uuid _uuid
save base_salle_informa, replace 

*/

**********Salle non_utilisées

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("NonUtilise") firstrow clear

rename _submission__uuid _uuid
save base_salle_non_utilis, replace 



*******Bibliothèque

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo_09072025\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2025-07-09-14-41-48.xlsx", sheet("NonUtilise") firstrow clear


rename _submission__uuid _uuid
save base_biblioth, replace

*/

****Fusion

*********** base_local_etabli_utilise

use base_id_etabliss, clear 
merge 1:m _uuid using base_local_utilise
*keep if _merge==3
drop _merge
save base_local_utilise_etabli_Bingo, replace

*********base_tableau_etablis

use base_id_etabliss, clear 
merge 1:m _uuid using base_tableau_util
*keep if _merge==3
drop _merge
save base_tableau_etablis_Bingo, replace 

*******base_magasin_etablis
use base_id_etabliss, clear 
merge 1:m _uuid using base_magasin
*keep if _merge==3
drop _merge
save base_magasin_etablis_Bingo, replace 

*****base_logement_etabliss
use base_id_etabliss, clear 
merge 1:m _uuid using base_logement
*keep if _merge==3
drop _merge
save base_logement_etabliss_Bingo, replace 

*********** base_cuisine_etabliss 
use base_id_etabliss, clear 
merge 1:m _uuid using base_cuisine
*keep if _merge==3
drop _merge
save base_cuisine_etabliss_Bingo, replace 


**** base_latrine_etabliss
use base_id_etabliss, clear 
merge 1:m  _uuid using base_latrines
*keep if _merge==3
drop _merge
save base_latrine_etabliss_Bingo, replace 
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
use base_id_etabliss, clear 
merge 1:m _uuid using base_bureau_admin
*keep if _merge==3
drop _merge
save base_bureau_admin_etabliss_Bingo, replace 


****************base_local_etabliss_non_utilise
use base_id_etabliss, clear 
merge 1:m _uuid using base_salle_non_utilis
*keep if _merge==3
drop _merge
save base_local_etabliss_non_utilise, replace 

****************base_salle_biblioth

use base_id_etabliss, clear 
merge 1:m _uuid using base_biblioth
*keep if _merge==3
drop _merge
save base_local_etabliss_biblioth, replace 

*/



*****Fusion 

use base_local_utilise_etabli_Bingo, clear 
merge m:m _uuid using base_tableau_etablis_Bingo
drop _merge
save base1, replace 

use base1 , clear 
merge m:m _uuid using base_magasin_etablis_Bingo
*keep if _merge==3
drop _merge
save base2, replace 

use base2, clear 
merge m:m _uuid using base_logement_etabliss_Bingo
drop _merge
save base3, replace 

use base3, clear 
merge m:m _uuid using base_cuisine_etabliss_Bingo
drop _merge
save base4, replace 

use base4, clear 
merge m:m _uuid using base_bureau_admin_etabliss_Bingo
drop _merge
save base5, replace

use base5, clear 
merge m:m _uuid using base_latrine_etabliss_Bingo
drop _merge
save base6, replace

use base6, clear 
merge m:m _uuid using base_local_etabliss_biblioth
drop _merge
save base7, replace 

use base7, clear 
merge m:m _uuid using base_local_etabliss_non_utilise
keep if _merge==3
drop _merge
save base_etablissement_complete_Bingo, replace 




************************traitement elève

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\BaseBingo\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ELEVE_VERSION2_-_latest_version_-_False_-_2025-05-13-09-52-47.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear 
save base_id_elève, replace

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\BaseBingo\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ELEVE_VERSION2_-_latest_version_-_False_-_2025-05-13-09-52-47.xlsx", sheet("Eleves") firstrow clear

 *br
rename _submission__uuid  _uuid

save base_info_elev, replace

*******fusion 

use base_id_elève, clear 

merge 1:m  _uuid using base_info_elev
keep if _merge==3 
drop _merge
drop if Nom_Commune =="MANGA"


*ta S6Q1 if Nom_Ecole=="KOULGORIN A" & S7PQ2==3

****Suppression des doublons 


duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S7PQ2 S6Q1
duplicates tag ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S7PQ2 S6Q1,gen (doublon_eleve)
duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 S7PQ2 S6Q1, force


*************CORRECTION
 
destring S6Q1, replace 
drop if S6Q1 == "SEBGO" & Nom_Ecole=="SILGO"
drop if S6Q1 == "KONKOBO"
drop if S6Q1 == "ZONGO"
drop if S6Q1 == "KOULGORIN"
drop if S6Q1 == "TONDE"
drop if S6Q1 == "OUEDRAOGO"
drop if S6Q1 == "NIKIEMA"
drop if S6Q1 == "YAMEOGO ALPHONSE" & Nom_Ecole == "KOANGA" & S7PQ2==4
replace S6Q1="KABORE JAQUES" if S6Q1==" KABOREJAQUES"
replace S6Q1="KOANDA ISSOUFOU" if S6Q1==" KOANDA ISSOUFOU"
replace S6Q1="ZONGO	RAMATOU" if S6Q1==" ZONGO RAMATOU"

ta Nom_Ecole
tab S6Q1 if Nom_Ecole =="SINGUINDIN" & S7PQ2 ==5  
replace S7PQ2 =1 if S6Q1 == "NANA BOUKARE" & S7PQ2==5 & Nom_Ecole =="SINGUINDIN"
 
tab S6Q1 if Nom_Ecole =="SILGO" & S7PQ2 == 3
replace S7PQ2 =6 if (S6Q1 == "KABORE FELIX" | S6Q1 =="KABORE GUELOUROU" | S6Q1 =="KABORE MARIE" | S6Q1 =="KABORE MATHIAS" | S6Q1 =="KABORE NAFISSATOU" | S6Q1 =="KABORE PASCAL" | S6Q1 =="KABORE REINE" | S6Q1 =="KABORE SIMONE" | S6Q1 =="KABORE THERRY") & Nom_Ecole =="SILGO" & S7PQ2 == 3

tab S6Q1 if Nom_Ecole =="SAPELO" & S7PQ2 ==4 
drop if inlist(S6Q1, "BOUDA JULIENNE", "SIMPORE AMDIA","OUEDRAOGO CHERIFA") & Nom_Ecole =="SAPELO" & S7PQ2 ==4

tab S6Q1 if Nom_Ecole =="SA" & S7PQ2 ==5 
drop if inlist(S6Q1, "ZONGO BIBATA") & Nom_Ecole =="SA" & S7PQ2 ==5

tab S6Q1 if Nom_Ecole =="TANGHIN B" & S7PQ2 ==3 
drop if inlist(S6Q1, "KABORE AMDIA") & Nom_Ecole =="TANGHIN B" & S7PQ2 ==3 

tab S6Q1 if Nom_Ecole =="YIKOUTIN" & S7PQ2 ==1
drop if inlist(S6Q1, "SIMPORE WENDLASSIDA ADOLPHE ") & Nom_Ecole =="YIKOUTIN" & S7PQ2 ==1

tab S6Q1 if Nom_Ecole =="SAPELO" & S7PQ2 ==5
drop if inlist(S6Q1, "NIKIEMA MOHAMED HOZAIF", "SOMMANDA  SARATA") & Nom_Ecole =="SAPELO" & S7PQ2 ==5

tab S6Q1 if Nom_Ecole =="SILGO" & S7PQ2 ==4
drop if inlist(S6Q1, "KABORE ANNANIELLE", "DAKISSAGA INES", "KABORE DIANE", "KABORE FELICITE", "KABORE ISABELLE", "KABORE IVETTE", "KABORE MARIAM") & Nom_Ecole =="SILGO" & S7PQ2 ==4

drop if inlist(S6Q1, "KABORE OCEANNE", "KABORE RAOUL", "KABORE ROSALIE DE ANTOINE", "KABORE SIDONIE", "KABORE SONIA", "KABORE W AUGUSTIN") & Nom_Ecole =="SILGO" & S7PQ2 ==4

tab S6Q1 if Nom_Ecole =="SILGO" & S7PQ2 ==3
replace S7PQ2 =4 if S6Q1 =="TRAORE SIE FAHISE KALIFA" & Nom_Ecole =="SILGO" & S7PQ2 ==3

tab S6Q1 if Nom_Ecole =="SILGO" & S7PQ2 ==3
drop if inlist(S6Q1, "KABORE BIENVENUE", "KABORE CLAUDINE", "KABORE EDITH DE BANGBI") & Nom_Ecole =="SILGO" & S7PQ2 ==3

tab S6Q1 if Nom_Ecole =="KOULGORIN A" & S7PQ2 ==5
replace S7PQ2 =3 if (S6Q1 == "BOUGOUMA JEAN"| S6Q1 == "BOUGOUMA SADYATOU") & Nom_Ecole =="KOULGORIN A" & S7PQ2 == 5
replace S6Q1 ="KOUANDA AZIZ" if S6Q1=="JOANDA AZIZ"

tab S6Q1 if Nom_Ecole =="KOULGORIN A" & S7PQ2 ==6
replace S6Q1 ="NITIEMA BIENVENU STEPHANE" if S6Q1=="NITIEMA STBIENVENU STEPHANE"

tab S6Q1 if Nom_Ecole =="SA" & S7PQ2 ==1
replace S7PQ2 =5 if inlist(S6Q1, "KABORE ABDOUL MAGUID DE OUSMANE", "KABORE ABDOUL MAGUID DE SAIDOU") & Nom_Ecole =="SA" & S7PQ2 ==1

replace S7PQ2 =4 if inlist(S6Q1, "ZEIDA DIANA") & Nom_Ecole =="SA" & S7PQ2 ==1
drop if inlist(S6Q1, "ZAIDA W KEVIN", "NIKIEMA EMMANUEL") & Nom_Ecole =="SA" & S7PQ2 ==1

ta S6Q1 if Nom_Ecole=="SILGO" & S7PQ2==2
drop if inlist(S6Q1, "KABORE AZIZ", "KABORE PATRICE", "KABORE CLAUDINE", "KABORE BLANDINE", "KABORE MOISE", "KABORE ZENABOU", "KABORE SANDRINE DE ELIE") & Nom_Ecole=="SILGO" & S7PQ2==2

drop if inlist(S6Q1,"KABORE SANDRINE DE FRANCOIS", "KABORE ALBERTINE", "KABORE ROSALIE DE ELIE", " KABORE ABDOUL MALICK", "KABORE JULIENNE", "KABORE AMADINE", "KABORE EMILE") & Nom_Ecole=="SILGO" & S7PQ2==2

********suppression des noms qui se repètent 
ta S6Q1 if Nom_Ecole=="SILGO" & S7PQ2==6
duplicates report S6Q1 if Nom_Ecole=="SILGO" & S7PQ2==6
duplicates drop S6Q1 if Nom_Ecole=="SILGO" & S7PQ2==6, force


ta S6Q1 if Nom_Ecole=="KALIGRI" & S7PQ2==5
replace S6Q1 ="NIKIEMA SIDNOMA RACHELLE" if S6Q1=="NILIEMA SIDNOMA RACHELLE" & Nom_Ecole=="KALIGRI" & S7PQ2==5

replace S6Q1 ="CONGO PALINGWENDE LEON" if S6Q1=="CONGO PALINGWENFE LEON" & Nom_Ecole=="KALIGRI" & S7PQ2==5

replace S6Q1 ="CONGO MARTIN" if S6Q1=="CONGO B MARTIN" & Nom_Ecole=="KALIGRI" & S7PQ2==5
replace S6Q1 ="PALGO JUSTINE" if S6Q1=="PALGOJUSTINE"

ta S6Q1 if Nom_Ecole=="KOULGORIN A" & S7PQ2==3
duplicates report S6Q1 if Nom_Ecole=="KOULGORIN A" & S7PQ2==3
duplicates drop S6Q1 if Nom_Ecole=="KOULGORIN A" & S7PQ2==3, force

ta S6Q1 if Nom_Ecole=="BINGO B" & S7PQ2==2

replace S7PQ2 =6 if (S6Q1 == "KABORE FELIX" | S6Q1 =="KABORE GUELOUROU" | S6Q1 =="KABORE MARIE" | S6Q1 =="KABORE MATHIAS" | S6Q1 =="KABORE NAFISSATOU" | S6Q1 =="KABORE PASCAL" | S6Q1 =="KABORE REINE" | S6Q1 =="KABORE SIMONE" | S6Q1 =="KABORE THERRY") & Nom_Ecole =="SILGO" & S7PQ2 == 3


*KOANDA FAOZIATOU KOANDA HAIDARA  KOANDA SAFIATOU

*BARRY ASSEITA  KOANDA FAICAL

/*><*/
*tab S6Q1 if ustrpos(S6Q1, "MM") >0

*****convertir l'âge en date de naissance 

replace S6Q3_age_001 = 2024 -S6Q3_age_001 if S6Q3_age_001 >22 & S6Q3_age_001!=.

capture drop annee_naiss
gen annee_naiss = int(today - 365.25 * S6Q3_age_001)
format annee_naiss %td
ta annee_naiss

replace S6Q3= annee_naiss if S6Q3==.

****** sinder les enseignants qui tiennent deux classes en  une classe 

save base_eleve_complete, replace 

******************Extraction des données élèves  à importer 
use base_eleve_complete, clear 

gen file_name=.
gen matricule =.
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
rename (S7PQ3 S7PQ1 S7Q1 S7Q2 S7PQ3_11 S7PQ3_12 S7PQ3_13 S7PQ3_14 S7PQ3_15 S7PQ3_16 S7Q41 S7Q42 S7Q43 S7Q44 S7PQ41 S7PQ42 S7PQ43 S7PQ44 S7PQ45 S7PQ51 S7PQ52 S7PQ53 S7PQ54 S7PQ55) (redoublant eleve_frequent_preced eleve_frere_soeur_frequent eleve_bourse_etude eleve_classe_redouble_cp1 eleve_classe_redouble_cp2 eleve_classe_redouble_ce1	eleve_classe_redouble_ce2 eleve_classe_redouble_cm1	eleve_classe_redouble_cm2 eleve_suivi_off	eleve_suivi_domicile eleve_suivi_centre	eleve_suivi_groupe eleve_mat_didact_table	eleve_mat_didact_livres	eleve_mat_didact_tableaux	eleve_mat_didact_tablette	eleve_mat_didact_autres eleve_menage_tele	eleve_menage_radio	eleve_menage_internet	eleve_menage_electricite	eleve_menage_autre)

label define redoublant 1 "OUI" 0 "NON"
label val redoublant redoublant

*label define eleve_distance_domicile 1 "Moins de 3km " 2 " 3km à 5km" 3 "Plus de 5km"
*label val eleve_distance_domicile eleve_distance_domicile

*destring classe_fre, replace 
*label define classe_fre 1 "CP1" 2 "CP2" 3 "CE1" 4 "CE2" 5 "CM1" 6 "CM2"
*label val classe_fre classe_fre

sort Nom_Ecole nom_prenom classe_id
split nom_prenom, parse(" ") gen(nom_prenom)
rename nom_prenom1 nom
gen espaces=" "
egen prenom = concat(nom_prenom2 espaces nom_prenom3 espaces nom_prenom4 espaces nom_prenom5 espaces nom_prenom6 espaces nom_prenom7)
replace prenom = usubinstr(prenom, "  ","",.)
ta prenom, m
ta nom_prenom if prenom==""
drop nom_prenom nom_prenom2- nom_prenom7 espaces
*gen longueur=length(nom_prenom)
order S0Q1 ID_Region S0Q2 ID_Province S0Q3 ID_Commune S0PQ1 ID_ceb S0Q4 ID_Village S0Q5 Nom_Ecole id nom prenom classe_id Nom_Ecole date_naissance lieu_naissance genre telephone file_name matricule n_extrait nom_prenom_pere nom_prenom_mere nom_prenom_tel_pers_pre_besoin updated_by created_by deleted_at created_at updated_at domicile_eleve annee_id profession_pere profession_mere vie_chez_tuteur vie_parents eleve_statut eleve_handicap eleve_victime_violence victime_stigmatisation victime_violence_sexuelle victime_violence_sexuelle victime_violence_physique victime_violence_emotionnelle victime_autre eleve_nationalite niveau_instruction_pere niveau_instruction_mere statut_mat_pere statut_mat_mere eleve_dort_moustiquaire eleve_distance_domicile eleve_moyen_deplacement redoublant eleve_frequent_preced eleve_frere_soeur_frequent eleve_bourse_etude eleve_classe_redouble_cp1 eleve_classe_redouble_cp2 eleve_classe_redouble_ce1	eleve_classe_redouble_ce2 eleve_classe_redouble_cm1	eleve_classe_redouble_cm2 eleve_suivi_off	eleve_suivi_domicile eleve_suivi_centre	eleve_suivi_groupe eleve_mat_didact_table	eleve_mat_didact_livres	eleve_mat_didact_tableaux	eleve_mat_didact_tablette	eleve_mat_didact_autres eleve_menage_tele	eleve_menage_radio	eleve_menage_internet	eleve_menage_electricite	eleve_menage_autre 
foreach name in "BINGO A"	"BINGO B"	"BISRAGA"	"GUILLE"	"KALCIN"	"KALIGRI"	"KOANGA"	"KOULGORIN A" "KOULGORIN B"	"LOLO"	"NOURL ISLAM"	"SA"	"SAPELO"	"SILGO" "SILGO B"	"SINGUINDIN"	"TANGHIN A"	"TANGHIN B"	"VILLA"	"YIKOUTIN"	"ZEKEMZOUGOU" {
preserve 
keep if Nom_Ecole == "`name'"
export excel using "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\BaseBingo\Donnée à importer\élèves_`name'.xlsx", sheet("`name'", replace) firstrow(var)
restore
}


 *********Effectif des élèves par écoles **
use base_eleve_complete, clear 

tostring S7PQ2, gen(classetenue1)
merge m:1 ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 classetenue1 using base_enseigant_fusion_eleve
keep if _merge==3

bys Nom_Ecole: gen effectif_eleve=_n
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
foreach name in "BINGO A"	"BINGO B"	"BISRAGA"	"GUILLE"	"KALCIN"	"KALIGRI"	"KOANGA"	"KOULGORIN A" "KOULGORIN B"	"LOLO"	"NOURL ISLAM"	"SA"	"SAPELO"	"SILGO" "SILGO B"	"SINGUINDIN"	"TANGHIN A"	"TANGHIN B"	"VILLA"	"YIKOUTIN"	"ZEKEMZOUGOU" {
preserve 
keep if Nom_Ecole == "`name'"
export excel using "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Bingo13032025\Effectifs_élèves\effectifs_élèves_`name'.xlsx", sheet("`name'", replace) firstrow(varlabel)
restore
}
