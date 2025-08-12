*** TRAITEMENT DE LA BASE ENSEIGNANTS Bingo

cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\BINGO03112024"

****Importation des identifaints enseignants 


import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\BINGO03112024\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_VERSION2_-_latest_version_-_False_-_2024-11-03-09-28-15.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear

save base_id_enseignant, replace 

****importation des information sur des enseignants 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\BINGO03112024\Questionnaire_Projet_KIX-SEEDS_pour_lENSEIGNANT_VERSION2_-_latest_version_-_False_-_2024-11-03-09-28-15.xlsx", sheet("Enseignant") firstrow clear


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
replace S4Q4="00000F" if S4Q4=="G"
replace S4Q4="0000" if S4Q4=="00000F"


ta S4Q4
*************correction titulaire, suppléant, directeur
replace S5PQ4=1 if S4Q1=="DABIRE YELBEBEBATERSOB RITA DEBORAH"
replace S5PQ4=2 if S4Q1=="SEBOGO T SIDIKI"
 


save base_enseignant_complete, replace

************************************************

use base_enseignant_complete, clear

replace S5PQ7="5 6" if S5PQ7=="5 4"
split S5PQ7, parse(" ") gen(classetenue)
drop if classetenue2==""
drop if S5PQ7=="5 3"
replace S4Q1= "NANA ABDOUL FATAF" if S4Q1 =="ANNA ABDOUL FATAF"
duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5   S5PQ7
duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5   S5PQ7, force
ta S5PQ7

expand 2 if classetenue2=="3"
expand 2 if classetenue2=="2"
expand 2 if classetenue2=="6"


bys ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 classetenue1: gen order=_n 
replace classetenue1=classetenue2 if order==2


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
tab nom_recod, m
replace email= nom_recod+"_kix@gmail.com" if email=="" & order ==1
replace email= nom_recod+"1_kix@gmail.com" if email=="" & order ==2
drop nom_recod
replace email= ustrlower(email,"fr")
replace email = usubinstr(email, " ","",.)
duplicates report email

************Extraction des enseignants autre que Directeur 

sort Nom_Ecole nom_prenom
*keep if fonction ==1
export excel S0Q2 ID_Province S0Q3 ID_Commune S0PQ1 Nom_ceb ID_ceb S0Q4 ID_Village S0Q5 Nom_Ecole classe_id nom_prenom	datenais	telephone	email genre	datepriseservice	type	fonction	nationalite dernier_diplome personnel_matricule	distance_ecole_domicile	enseignant_format_pro diplome_format_pro	personnel_post_occupe	personalanneeexperience observation	reference_cnib	typeidentite nip_cnib	domaine	adr_personnelle response_format_pro using "Donnée_telechargeable_enseignant_Nourislam_Bingo.xlsx", sheetreplace firstrow(var)




**************Directeur enseignant bingo

use base_enseignant_complete, replace

keep if S5PQ4 ==1 & Nom_Ecole!="NOURL ISLAM"
drop if S4Q1=="GG"

duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5  
duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village S0Q5 , force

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


******Creation de mail Directeur_Ecole 
 
gen nom_recod= ustrlower(nom_prenom,"fr")
replace nom_recod = usubinstr(nom_recod, " ","",.)
capture drop email
gen email= nom_recod+"direct_enseig_kix@gmail.com"
drop nom_recod
replace email= ustrlower(email,"fr")
replace email = usubinstr(email, " ","",.)


*************Extraction des directeurs Bingo 

sort Nom_Ecole nom_prenom
export excel S0Q2 ID_Province S0Q3 ID_Commune S0PQ1 Nom_ceb ID_ceb S0Q4 ID_Village S0Q5 Nom_Ecole classe_id nom_prenom	datenais	telephone	email genre	datepriseservice	type	fonction	nationalite dernier_diplome personnel_matricule	distance_ecole_domicile	enseignant_format_pro diplome_format_pro	personnel_post_occupe	personalanneeexperience observation	reference_cnib	typeidentite nip_cnib	domaine	adr_personnelle response_format_pro using "Donnée_telechargeable_enseignant_Directeur_enseignant_Bingo.xlsx", sheetreplace firstrow(var)


*********	Extraction Directeur 

sort Nom_Ecole nom_prenom
keep if fonction ==1
export excel S0Q2 ID_Province S0Q3 ID_Commune S0PQ1 Nom_ceb ID_ceb S0Q4 ID_Village S0Q5 Nom_Ecole classe_id nom_prenom	datenais	telephone	email genre	datepriseservice	type	fonction	nationalite dernier_diplome personnel_matricule	distance_ecole_domicile	enseignant_format_pro diplome_format_pro	personnel_post_occupe	personalanneeexperience observation	reference_cnib	typeidentite nip_cnib	domaine	adr_personnelle response_format_pro using "Donnée_telechargeable_Directeur__Bingo.xlsx", sheetreplace firstrow(var)
