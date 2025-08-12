*** TRAITEMENT DE LA BASE ENSEIGNANTS Bingo

cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\MANGA29102024"

****Importation des identifaints enseignants 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\MANGA29102024\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_MANGA_-_latest_version_-_False_-_2024-10-29-08-29-20.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear 

save base_id_enseignant, replace 

****importation des information sur des enseignants 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\MANGA29102024\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_MANGA_-_latest_version_-_False_-_2024-10-29-08-29-20.xlsx", sheet("Enseignant") firstrow clear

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
capture drop email
gen email= nom_recod+"direct_enseig_kix@gmail.com"
drop nom_recod
replace email= ustrlower(email,"fr")

keep if fonction ==1
drop if classe_id=="7"
export excel S0Q2 ID_Province S0Q3 ID_Commune S0PQ1 Nom_ceb ID_ceb S0Q4 ID_Village S0Q5 Nom_Ecole classe_id nom_prenom	datenais	telephone	email genre	datepriseservice	type	fonction	nationalite dernier_diplome personnel_matricule	distance_ecole_domicile	enseignant_format_pro diplome_format_pro	personnel_post_occupe	personalanneeexperience observation	reference_cnib	typeidentite nip_cnib	domaine	adr_personnelle response_format_pro using "Donnée_telechargeable_Directeur_enseignant_Manga.xlsx", sheetreplace firstrow(var)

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