
cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes"

/*
*imporrtation des écoles  

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\Données buts_ecoles_bon   KIX-SEEDS BURKINA FASO.xlsx", sheet("Sheet1") firstrow clear 
count 
save base_ecole_bon_plat, replace 

*****fusion base latrine 
use base_ecole_bon_plat, clear
ren ecole_code S0Q5 
merge 1:m S0Q5 using   base_latrine_Bingo_Manga
keep if _merge==3
drop _merge
save base_école_latrine, replace 


****fusion caractéristiques de l'écoles

use base_école_latrine, clear 
merge m:1 S0Q5 using base_id_etabl_Manga_Bingo
drop _merge 
save base_ecole_bon_plat, replace 

*/


*************** fusion base local établissement 
use base_local_etabliss_complete_manga, clear
destring, replace 
append using base_etablissement_complete_Bingo, force 
replace Nom_Ecole="Manga Evangelique" if Nom_Ecole== "Manga Evangelique            " 
save base_etablissement_Bingo_Manga, replace

***importation des enseignants 


import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\Données buts-enseignats KIX-SEEDS BURKINA FASO.xlsx", sheet("Sheet1") firstrow clear

count
rename ecole_code S0Q5
ren classe_id classe_id_tenue
sort enseig_nom_prenom
save base_enseignant_bon_plateform, replace 
 
 **fusion base établissement avec base enseignats 
 
use base_etablissement_Bingo_Manga, clear

merge m:m S0Q5 using base_enseignant_bon_plateform
drop _merge


replace fonction=2 if fonction ==1 & enseig_nom_prenom =="MARKOUMA TILADE"

replace fonction=2 if fonction ==1 & ecole_nom=="Sect 5"

replace fonction=2 if fonction ==1 & enseig_nom_prenom =="TIENDREBEOGO BENEWENDE MICHEL AUGUSTE" & ecole_nom=="Leongo"

save base_etablissement_enseignant, replace 



*******extraction des données 

use base_etablissement_enseignant, clear 

lab var fonction "Fonction occupée"
lab define fonction 1 "Directeur" 2 "Titulaire" 3 "Suppléant"
label val fonction fonction
ta fonction

lab var  type "Type d'école professionnelle"
lab define type 1 "Ecole pro publique" 2 "Ecole pro privée"
lab val type type
ta type

lab var genre "sexe de l'enseignant"

gen genre1 =.
replace genre1=2 if genre=="FEMININ" 
replace genre1=1 if genre=="MASCULIN" 
ren genre sexe
ta sexe 

lab var dernier_diplome "Dernier diplôme obtenu"
lab def dernier_diplome 1 "Master ou plus" 2 "Maîtrise" 3 "Licence" 4 "DEUG/DUT/BTS" 5 "BAC/BEP" 6 "BEPC/CAP" 7 "<BEPC"
lab val dernier_diplome dernier_diplome
ta dernier_diplome

lab var diplome_format_pro "Diplôme formation professionnelle"
lab def diplome_format_pro 1 "CAPPE" 2 "CEAP" 3 "Diplôme des Inspecteurs" 4 "CAPES/CAPET/CAPEPS" 5 "CAP CEG/CAET/CAPAEPS"
lab val diplome_format_pro diplome_format_pro
ta diplome_format_pro

lab var personnel_post_occupe "Qualification_enseignant"
lab def personnel_post_occupe 1 "P.C.E" 2 "P.E" 3 "I.A.C" 4 "Secrétaire" 5 "Agent de sécurité" 6 "Autre" 
lab val personnel_post_occupe personnel_post_occupe
ta personnel_post_occupe

lab var distance_ecole_domicile "Distance parcourrue enseignant"
lab def distance_ecole_domicile 1 "Moins de 5 km" 2 "5km à 10 km" 3 "Plus de 10km"
lab val distance_ecole_domicile distance_ecole_domicile
ta distance_ecole_domicile

lab var personalanneeexperience "Nombre années d'experience"
ta personalanneeexperience
lab var classe_code "Classe ténue par enseignant"
ta classe_code
lab var S0Q5 "Code école"

lab var ecole_ceb "CEB"
lab def ecole_ceb 1 "Bingo" 2 "Manga"
lab val ecole_ceb ecole_ceb 
ta ecole_ceb

lab var enseignant_format_pro "Suivi une formation professionnelle"
lab def enseignant_format_pro 1 "Oui" 0 "Non"
lab val enseignant_format_pro enseignant_format_pro
ta enseignant_format_pro

replace type =. if enseignant_format_pro == 0 

lab var email "Mail de l'enseignant"
lab var enseig_nom_prenom "Nom et prénom de l'enseignant"

rename (genre datepriseservice type) (S4Q2 S5Q6 S5PQ2) 


rename (dernier_diplome	distance_ecole_domicile	enseignant_format_pro) (S5Q1 S4Q8 S5Q2)

rename (diplome_format_pro	personnel_post_occupe	personalanneeexperience) ( S5PQ3 S5PQ1 S5Q5) 

rename (classe_id ) (S5PQ7) 

gen annee_id = "2024" 

ren annee_id annee_scolaire

save base_ecole_enseignants, replace 

/*

export excel S0Q5 annee_scolaire S4Q2 S5PQ2 S5Q1 S4Q8 S5Q2 S5PQ3 S5PQ1 S5Q5 S5PQ7  using "Base_IA_Enseignant_avec_labels.xlsx", sheet(replace) firstrow(var) replace 


label drop _all
export excel S0Q5 annee_scolaire S4Q2 S5PQ2 S5Q1 S4Q8 S5Q2 S5PQ3 S5PQ1 S5Q5 S5PQ7  using "Base_IA_Enseignant_sans_labels.xlsx", sheet(replace) firstrow(var) replace 

*/

************importation élèves 

import excel "C:\Users\hp\Downloads\All_eleves_datas_section_cp (1).xlsx", sheet("Sheet1") firstrow clear

count
save base_eléve_CP, replace 


*****élèves de CE1-CE2 

import excel "C:\Users\hp\Downloads\All_eleves_datas_section_ce (1).xlsx", sheet("Sheet1") firstrow clear

count
save base_eléve_CE, replace 

******élèves de CM1-CM2

import excel "C:\Users\hp\Downloads\All_eleves_datas_section_cm.xlsx", sheet("Sheet1") firstrow clear

count
save base_eléve_CM, replace 


***fusion base élves 
use base_eléve_CP, clear 
append using base_eléve_CE, force 
save base_eléves_CP_CE, replace 

use base_eléves_CP_CE, clear 
append using base_eléve_CM, force 
count
ren ecole_code S0Q5
ren genre sexe_eleve
save base_élève, replace 



*destring ecole_code, replace 
use base_élève, clear 
duplicates report S0Q5 ecole_ceb classe_id eleve_nom_prenom
duplicates tag S0Q5 ecole_ceb classe_id eleve_nom_prenom,gen(doublon_eleve)
sort eleve_nom_prenom 
br if doublon_eleve!=0

export excel if doublon_eleve!=0 using "Doublon_élève_base.xlsx", sheet(replace) firstrow(var) replace 

duplicates drop S0Q5 ecole_ceb classe_id eleve_nom_prenom, force 
ren iue ID
duplicates report ID 
duplicates tag ID, gen(doublon23)
br if doublon23==1
duplicates drop ID, force 
save base_eleve_bon_plateform, replace 

count 

*****importation des élèves sans notes 

*****Bingo 

use base_eleve_bon_plateform, clear

lab def classe_id 1 "CP1" 2 "CP2" 3 "CE1" 4 "CE2" 5 "CM1" 6 "CM2"
lab val classe_id classe_id
ta classe_id


keep if ecole_ceb==1
keep if T3_Totaux==. 
count 
gsort ecole_ceb ecole_nom classe_id

order ecole_ceb ecole_nom eleve_nom_prenom sexe_eleve classe_id   
foreach name in "BINGO A"	"BINGO B"	"BISRAGA"	"GUILLE"	"KALCIN"	"KALIGRI"	"KOANGA"	"KOULGORIN A"	"KOULGORIN B"	"LOLO"	"SA"	"SAPELO"	"SILGO"	"SINGUINDIN"	"TANGHIN A"	"TANGHIN B"	"VILLA"	"YIKOUTIN"	"ZEKEMZOUGOU" {
preserve 
keep if ecole_nom == "`name'"
export excel ecole_ceb ecole_nom eleve_nom_prenom sexe_eleve classe_id  using "C:\Users\hp\Desktop\Projet KIX SEEDS\Eleve_Sans_Notes_Bingo\élèves_sans_notes_`name'.xlsx", sheet("`name'", replace) firstrow(var)
restore
}

*****Manga
use base_eleve_bon_plateform, clear

lab def classe_id 1 "CP1" 2 "CP2" 3 "CE1" 4 "CE2" 5 "CM1" 6 "CM2"
lab val classe_id classe_id
ta classe_id


keep if ecole_ceb==2
keep if T3_Totaux==. 
count 
gsort ecole_ceb ecole_nom classe_id

order ecole_ceb ecole_nom eleve_nom_prenom sexe_eleve classe_id   
foreach name in "Basgana A"	"Basgana B"	"CATHOLIQUE A"	"Catholique B"	"Comm A"	"Comm B"	"Comm C"	"Dayassemnore"	"Gago"	"Ganwoko"	"Gastoega"	"Kassougou"	"Koupeulghin"	"Kyryann"	"Larga"	"Leongo"	"Loure"	"MANGA EVANGELIQUE"	"Mokin"	"Pouswoko"	"Sakuilga"	"Sect 5"	"Secteur II"	"Secteur III A"	"Siltouko A"	"Siltouko B"	"Toula"	"Zamse"	"Zangin"	"Zaptenga"	"Zigla" {
preserve 
keep if ecole_nom == "`name'"
export excel ecole_ceb ecole_nom eleve_nom_prenom sexe_eleve classe_id  using "C:\Users\hp\Desktop\Projet KIX SEEDS\Elève_Sans_NOTES\élèves_sans_notes_`name'.xlsx", sheet("`name'", replace) firstrow(var)
restore
}

******Les élèves qui n'ont pas composés et qui n'ont pas de notes 

import excel "C:\Users\hp\Downloads\Liste des élèves qui n'ont pas composés.xlsx", sheet("Sheet1") firstrow clear
count 

import excel "C:\Users\hp\Downloads\Liste des élèves dont les notes n'ont pas été saisie.xlsx", sheet("Sheet1") firstrow clear

count




********Données des absences 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\Base IA_12-04-2025\Données_Retards_Absences.xlsx", sheet("Sheet1") firstrow clear

count
destring iue, replace 
ren iue ID
save base_retard_absence, replace

**fusion des retards, abasences avec les notes trimestrielles des élèves 
 
use base_eleve_bon_plateform, clear
tostring ID, replace 
duplicates report ID 

merge 1:1 ID using base_retard_absence, force

br if _merge==2
br if _merge==3
** fusion 2 
keep if _merge==3
drop _merge
save base_eleves_ret_notes, replace 

use base_ecole_enseignants, clear 
 *destring ecole_code, replace 

merge m:m S0Q5 using base_eleves_ret_notes, force 
keep if _merge==3
drop _merge
sort S0Q5 classe_id
save base_école_enseignants_élèves, replace 



****extraction des données
/*
rename (genre datepriseservice type) (S4Q2 S5Q6 S5PQ2) 


rename (dernier_diplome	distance_ecole_domicile	enseignant_format_pro) (S5Q1 S4Q8 S5Q2)

rename (diplome_format_pro	personnel_post_occupe	personalanneeexperience) ( S5PQ3 S5PQ1 S5Q5) 

rename (classe_id_tenue ) (S5PQ7) 
ren annee_id annee_scolaire

*/

*******labelisation
use base_école_enseignants_élèves, clear
 
rename (eleve_nom_prenom date_naissance lieu_naissance sexe_eleve vie_parents telephone) ( S6Q1 S6Q3 S6Q3_Lieu S6Q2 S6Q10 S7Q10) 

rename (profession_pere profession_mere) (S6Q11 S6Q12)  

rename vie_chrez_tuteur S6Q17  
rename (eleve_statut eleve_handicap eleve_victime_violence)  (S6Q4 S6Q6 S6Q7) 

rename (eleve_nationalite niveau_instruction_pere niveau_instruction_mere statut_mat_pere statut_mat_mere) (S6Q9 S6Q13 S6Q14 S6Q15 S6Q16) 

rename (eleve_dort_moustiquaire eleve_distance_domicile eleve_moyen_deplacement) (S6Q18 S6Q19 S6Q20) 

rename classe_id S7PQ2 

rename (redoublant eleve_frequent_preced eleve_frere_soeur_frequent eleve_bourse_etude eleve_classe_redouble_cp1 eleve_classe_redouble_cp2 eleve_classe_redouble_ce1	eleve_classe_redouble_ce2 eleve_classe_redouble_cm1	eleve_classe_redouble_cm2 eleve_suivi_off	eleve_suivi_domicile eleve_suivi_centre	eleve_suivi_groupe eleve_mat_didact_table	eleve_mat_didact_livres	eleve_mat_didact_tableaux	eleve_mat_didact_tablette	eleve_mat_didact_autres eleve_menage_tele	eleve_menage_radio	eleve_menage_internet	eleve_menage_electricite	eleve_menage_autre) (S7PQ3 S7PQ1 S7Q1 S7Q2 S7PQ3_11 S7PQ3_12 S7PQ3_13 S7PQ3_14 S7PQ3_15 S7PQ3_16 S7Q41 S7Q42 S7Q43 S7Q44 S7PQ41 S7PQ42 S7PQ43 S7PQ44 S7PQ45 S7PQ51 S7PQ52 S7PQ53 S7PQ54 S7PQ55)


ren (victime_autre victime_stigmatisation victime_violence_emotionnelle victime_violence_physique victime_violence_sexuelle) (S6Q7_15 S6Q7_11 S6Q7_14 S6Q7_12 S6Q7_13) 



****labelisation des variables 

replace Nom_Ecole= "Manga Evangelique" if Nom_Ecole=="Manga Evangelique            "


** Caractéristiques de l'environnement scolaire

lab var S1Q4 "Latrines disponibles"
lab define S1Q4 0 "Non" 1 "Oui"
lab val S1Q4 S1Q4
ta S1Q4

lab var S1Q4_1 "Latrine séparées Homme/Femme"
lab define S1Q4_1 0 "Non" 1 "Oui"
lab val S1Q4_1 S1Q4_1
ta S1Q4_1


lab var S1Q4_2 "Latrines adaptées aux élèves en Situation de handicap"
lab define S1Q4_2 0 "Non" 1 "Oui"
lab val S1Q4_2 S1Q4_2
ta S1Q4_2

label var S1Q4_3 "Latrines adaptées à la gestion des menstrues"
lab define S1Q4_3 0 "Non" 1 "Oui"
lab val S1Q4_3 S1Q4_3
ta S1Q4_3

lab var S1Q8 "Point d'eau"
lab define S1Q8 1 "Fonctionel" 2 "Non fontionnel" 3 "Pas d'eau"
lab val S1Q8 S1Q8
ta S1Q8

lab var S1Q10 "Electricité"
lab define S1Q10 1 "SONABEL" 2 "Groupe" 3 " électrogène" 3 "Solaire/Plaque solaire" 4 "Biodigesteur" 5 "Autre source d’énergie" 6 "	Pas d’électricité"
lab val S1Q10 S1Q10
ta S1Q10

lab var S1Q11 "Nombre de classe électrifiées"

lab var S0Q6 "Milieu d'implantation de l'école"
lab define S0Q6 1 "Urbain" 2 "Rural"
lab val S0Q6 S0Q6
ta S0Q6

ta S0Q13,m
lab var S0Q13 "Type d'école"
recode S0Q13 (1=1 "Publique") (2=2 "Privée Laique") (3=3 "Privée Catholique")(4=4 "Privée Musulmane")(5=5 "Privée Protestante"), gen (S0Q13_)
ta S0Q13_

lab var S1Q25 "Espace sportif"
lab define S1Q25 0 "Non" 1 "Oui"
lab val S1Q25 S1Q25
ta S1Q25

lab var S0PQ3 "Nombre de classe"
gen S0PQ3_=.
replace S0PQ3_=5 if S0PQ3== "1 2 3 4 5" 
replace S0PQ3_=6 if S0PQ3== "1 2 3 4 5 6" 
replace S0PQ3_=4 if S0PQ3== "1 2 3 5" 
replace S0PQ3_=4 if S0PQ3== "1 2 4 5" 
replace S0PQ3_=4 if S0PQ3== "1 3 4 5" 
replace S0PQ3_=2 if S0PQ3== "1 3" 
replace S0PQ3_=3 if S0PQ3== "1 3 5" 
replace S0PQ3_=3 if S0PQ3== "1 5 6" 
replace S0PQ3_=3 if S0PQ3== "2 4 6" 
replace S0PQ3_=3 if S0PQ3== "1 5 6" 
replace S0PQ3_=3 if S0PQ3== "2 5 6" 
replace S0PQ3_=3 if S0PQ3== "2 5 6" 
replace S0PQ3_=3 if S0PQ3== "2 5 6" 
replace S0PQ3_= 7 if  S0PQ3== "7"
replace S0PQ3_= 2 if  S0PQ3== "2"
replace S0PQ3_= 1 if  S0PQ3== "1"
replace S0PQ3_= 6 if S0PQ3_== 7
ta S0PQ3_
drop S0PQ3
ren S0PQ3_ S0PQ3


*S0Q6 S0Q13 S0PQ3 S1Q11 S1Q8 S1Q4 S1Q4_1 S1Q4_2 S1Q4_3 S1Q9 S1Q25


*****equipements et aspects socioculturels de l'école


lab var S1Q12 "Internet"
lab define S1Q12 0 "Non" 1 "Oui"
lab val S1Q12 S1Q12
ta S1Q12

lab var S1Q13 "Malette pedagogique"
lab var S1Q14 "Compendiu métrique"
lab var S1Q15 "Compendium scientifique"
lab var S1Q16 "Globe terrestre"
lab var S1Q17 "Planche scientifique"
lab var S1Q18 "Programme à l'école"
lab var S1Q19 "Dictionnaire/DVA"
lab var S1Q20 "Carte murale"

*****CP1
lab var S1PQ8_1 "Manuels de lecture élèves CP1" 
lab var S1PQ8_2 "Manuels d'expression orale élèves au CP1"
lab var S1PQ8_3 "Manuels en mathématiques élèves CP1"
lab var S1PQ8_4 "Manuels2 d'exercice sensoriel élèves CP1" 

*******CP2

lab var S1PQ9_1 "Manuels de lecture élèves CP2" 
lab var S1PQ9_2 "Manuels d'expression orale élèves au CP2"
lab var S1PQ9_3 "Manuels en mathématique élèves CP2"
lab var S1PQ9_4 "Manuels d'exercice sensoriel élèves CP2" 

****CE1 
 
lab var S1PQ10_1 "Manuels de lecture élèves CE1"  
lab var S1PQ10_2 "Manuels en mathématique élèves CE1" 
lab var S1PQ10_3 "Manuels d'histoire élèves CE1" 
lab var S1PQ10_4 "Manuels de géographie élèves CE1" 
lab var S1PQ10_5 "Manuels de SVT élèves CE1" 


******CE2 

lab var S1PQ11_1 "Manuels de lecture élèves CE2"  
lab var S1PQ11_2 "Manuels en mathématique élèves CE2" 
lab var S1PQ11_3 "Manuels d'histoire élèves CE2" 
lab var S1PQ11_4 "Manuels de géographie élèves CE2" 
lab var S1PQ11_5 "Manuels de SVT élèves CE2" 

*****CM1

lab var S1PQ12_1 "Manuels de lecture élèves CM1"  
lab var S1PQ12_2 "Manuels en mathématique élèves CM1" 
lab var S1PQ12_3 "Manuels d'histoire élèves CM1" 
lab var S1PQ12_4 "Manuels de géographie élèves CM1" 
lab var S1PQ12_5 "Manuels de SVT élèves CM1" 

****CM2

lab var S1PQ13_1 "Manuels de lecture élèves CM2"  
lab var S1PQ13_2 "Manuels en mathématique élèves CM2" 
lab var S1PQ13_3 "Manuels d'histoire élèves CM2" 
lab var S1PQ13_4 "Manuels de géographie élèves CM2" 
lab var S1PQ13_5 "Manuels de SVT élèves CM2" 

***Aspect socioculturels

lab var S1Q31 "Etablissement mène des activités para et/ou peri scolaires"

lab var S1Q311 "Pas d'activités para et/ou peri scolaires au niveau de l'établissement"
lab def S1Q311 1 "Oui" 0 "Non"
lab val S1Q311 S1Q311
ta S1Q311 

lab var S1Q312 "Etablissement mène des activités d'art du spectacles"
lab def S1Q312 1 "Oui" 0 "Non"
lab val S1Q312 S1Q312
ta S1Q312 

lab var S1Q313 "Etablissement mène des activités d'art plastique" 
lab def S1Q313 1 "Oui" 0 "Non"
lab val S1Q313 S1Q313
ta S1Q313 

lab var S1Q314 "Etablissement mène des activités de jardinage" 
lab def S1Q314 1 "Oui" 0 "Non"
lab val S1Q314 S1Q314
ta S1Q314 

lab var S1Q315 "Etablissement mène des activités d'art graphique" 
lab def S1Q315 1 "Oui" 0 "Non"
lab val S1Q315 S1Q315
ta S1Q315 

lab var S1Q316 "Etablissement mène des activités d'art ménager"
lab def S1Q316 1 "Oui" 0 "Non"
lab val S1Q316 S1Q316
ta S1Q316 

lab var S1Q317 "Etablissement mène des activités champètre"
lab def S1Q317 1 "Oui" 0 "Non"
lab val S1Q317 S1Q317
ta S1Q317 

lab var S1Q318 "Etablissement mène des activités d'élévage"
lab def S1Q318 1 "Oui" 0 "Non"
lab val S1Q318 S1Q318
ta S1Q318 

lab var S1Q31_1 "Superficie du Jardinage de l'établissement"

lab var S1Q31_2 "Superficie du champs de l'établissement"




lab var S1Q41 "Campagne d'orientation"
lab def S1Q41 1 "Oui" 0 "Non"
lab val S1Q41 S1Q317
      
lab var S1Q49 "Club d'éveil"
lab def S1Q49 1 "Oui" 0 "Non"
lab val S1Q49 S1Q317

lab var S1PQ25 "Cartable minimum"
lab def S1PQ25 1 "Oui" 0 "Non"
lab val S1PQ25 S1Q317

 

 *S1Q12	S1Q13	S1Q14	S1Q15	S1Q16	S1Q17	S1Q18	S1Q19	S1Q20	S1PQ8_1	S1PQ8_2	S1PQ8_3	S1PQ8_4	S1PQ9_1	S1PQ9_2	S1PQ9_3	S1PQ9_4	S1PQ10_1	S1PQ10_2	S1PQ10_3	S1PQ10_4	S1PQ10_5	S1PQ11_1	S1PQ11_2	S1PQ11_3	S1PQ11_4	S1PQ11_5	S1PQ12_1	S1PQ12_2	S1PQ12_3	S1PQ12_4	S1PQ12_5	S1PQ13_1	S1PQ13_2	S1PQ13_3	S1PQ13_4	S1PQ13_5	S1Q311	S1Q312	S1Q314	S1Q315	S1Q317	S1Q41	S1Q49	S1PQ25

 
 
 
****Genre et inclusion   
 
lab var S1Q71 "Confection des serviettes par les élèves"
lab def S1Q71 1 "Oui" 0 "Non"
lab val S1Q71 S1Q71
ta S1Q71

lab var S1Q72 "Confection des serviettes par des enseignants"
lab def S1Q72 1 "Oui" 0 "Non"
lab val S1Q72 S1Q72
ta S1Q72

lab var S1Q73 "Confection des serviettes par des parents d'élèves"
lab def S1Q73 1 "Oui" 0 "Non"
lab val S1Q73 S1Q73
ta S1Q73

lab var S1Q74 "Confection des serviettes par des parents d'élèves"
lab def S1Q74 1 "Oui" 0 "Non"
lab val S1Q74 S1Q74
ta S1Q74

lab var S1Q6 "Mobilier adaptés aux élèves en situation d'handicap" 
lab def S1Q6 1 "Oui" 0 "Non"
lab val S1Q6 S1Q6
ta S1Q6	

lab var S1Q462 "Règlement interieur contre le harcelement scolaire" 
lab def S1Q462 1 "Oui" 0 "Non"
lab val S1Q462 S1Q462
ta S1Q462

lab var S1Q463 "Règlement interieur contre les abus sexuels scolaire" 
lab def S1Q463 1 "Oui" 0 "Non"
lab val S1Q463 S1Q463
ta S1Q463

lab var S1Q464 "Règlement interieur la sécurité pysique des élèves au niveau de l'école" 
lab def S1Q464 1 "Oui" 0 "Non"
lab val S1Q464 S1Q464
ta S1Q464
  
lab var S1Q465 "Règlement interieur contre les discriminations scolaire" 
lab def S1Q465 1 "Oui" 0 "Non"
lab val S1Q465 S1Q465
ta S1Q465

lab var S1PQ23 "Classe transitoire d'inclusion scolaire des filles"
lab define S1PQ23 0 "Non" 1 "Oui"
lab val S1PQ23 S1PQ23
ta S1PQ23

*S1Q71	S1Q72	S1Q73	S1Q74	S1Q6	S1Q462	S1Q463	S1Q464	S1Q465	S1PQ23

   
******** Caractéristiques du bien être 

lab var S1Q22 "Cantine fonctionnelle" 
lab def S1Q22 1 "Oui" 0 "Non"
lab val S1Q22 S1Q6
ta S1Q22

lab var S2PQ18 "Supplément en micronutriments"
lab def S2PQ18 1 "Oui" 0 "Non"
lab val S2PQ18 S2PQ18
ta S2PQ18

lab var S1Q37 "Disponibilité de trousseau médicale à l'école"
lab def S1Q37 1 "Oui" 0 "Non"
lab val S1Q37 S1Q37
ta S1Q37

lab var S1Q38 "Ecole bénéficiant de campagne de déparasitage"
lab def S1Q38 1 "Oui" 0 "Non"
lab val S1Q38 S1Q38
ta S1Q38

lab var S1Q401 "Sensibilisation à l'école sur LES IST/VIH"
lab def S1Q401 1 "Oui" 0 "Non"
lab val S1Q401 S1Q401
ta S1Q401

lab var S1Q402 "Sensibilisation à l'école sur LES Santé sexuelle et reproductive"
lab def S1Q402 1 "Oui" 0 "Non"
lab val S1Q402 S1Q402
ta S1Q402

lab var S1Q404 "Ecoles n'ayant pas bénéficiés de campagne de sensibilisation"  
lab def S1Q404 1 "Oui" 0 "Non"
lab val S1Q404 S1Q404
ta S1Q404
  
*S1Q22	S2PQ18	S1Q37	S1Q38	S1Q401	S1Q402	S1Q404



********Partie elèves

       
*****Caractéristiques socioscolaires des élèves 

lab var S6Q2 "Sexe de l'élève"
lab def S6Q2 1 "Masculin" 2 "Feminin"
lab val S6Q2 S6Q2
ta S6Q2
  
lab var S6Q4 "Statut de résidence de l'élève"
lab def S6Q4 1 "Elève déplacé interne(EDI)" 2 "Hôte(Résident)" 3 "Réfugié" 
lab val S6Q4 S6Q4
ta S6Q4

lab var S7PQ1 "L'élève a fréquenté le préscolaire"
lab def S7PQ1 1 "Oui" 0 "Non"
lab val S7PQ1 S7PQ1
ta S7PQ1

lab var S7Q1 "Soeurs et frères qui fréquentent la même école que l'élève"
lab def S7Q1 1 "Oui" 0 "Non"
lab val S7Q1 S7Q1
ta S7Q1

gen classe_redouble=.
replace classe_redouble=0 if S7PQ3=="NON"
replace classe_redouble=1 if S7PQ3=="OUI"
lab var classe_redouble "Classe rédoublée par l'élève"
lab def classe_redouble 1 "Oui" 0 "Non"
lab val classe_redouble classe_redouble
ta classe_redouble
drop S7PQ3
ren classe_redouble S7PQ3


lab var S6Q19 "Distance parcourrue par l'élève pour se rendre à l'école" 
recode S6Q19 (0/1=1 "Moins de 3km") (2=2 "3km à 5Km") (3=3 "Plus de 5Km"), gen(S6Q19_)
drop S6Q19
ren S6Q19_ S6Q19


*S6Q2	S6Q4	S7PQ1	S7Q1	S7PQ3	S6Q19
 
 

*****Genre et inclusion liés à l'élève

lab var S6Q6 "Type de déficience (handicap de l'élève)" 
lab def S6Q6 1 "Déficience visuelle" 2 "Déficience auditive" 3 "Déficient mentale" 4 "Déficience physique" 5"Trouble de langage" 6 "Epilepsie" 7 "Autisme" 8 "Autre type de déficience" 9 "Aucune déficience"
lab val S6Q6 S6Q6
ta S6Q6,m

lab var S6Q7_11 "Elève victime de stigmatisatio"
lab def S6Q7_11 1 "Oui" 0 "Non"
lab val S6Q7_11 S6Q7_11
replace S6Q7_11= 0 if S6Q7_11==.
ta S6Q7_11

lab var  S6Q7_12 "Elève victime de violenc physique"
lab def S6Q7_12 1 "Oui" 0 "Non"
lab val S6Q7_12 S6Q7_12
replace S6Q7_12=0 if S6Q7_12==.
ta S6Q7_12

lab var S6Q7_13 "Elève victime de violence sexuelle" 
lab def S6Q7_13 1 "Oui" 0 "Non"
lab val S6Q7_13 S6Q7_13
replace S6Q7_13=0 if S6Q7_13==.
ta S6Q7_13, m

lab var S6Q7_14 "Elève victime de violence emotionnelle" 
lab def S6Q7_14 1 "Oui" 0 "Non"
lab val S6Q7_14 S6Q7_14
replace S6Q7_14=0 if S6Q7_14==.
ta S6Q7_14, m

lab var S6Q7_15 "Elève n'ayant été victime de violence"  
lab def S6Q7_15 1 "Oui" 0 "Non"
lab val S6Q7_15 S6Q7_15
replace S6Q7_15=0 if S6Q7_15==.
ta S6Q7_15, m


*S6Q6	S6Q7_11	S6Q7_12	S6Q7_13	S6Q7_14	S6Q7_15

      
 
***Environnement familialle de l'élèves

lab var S6Q18 "l'élève dort sous moustiquaire"
lab def S6Q18 1 "Oui" 0 "Non"
lab val S6Q18 S6Q18
ta S6Q18

lab var S7PQ41 "L'élève disposant d'une table d'étude à la maison"
lab def S7PQ41 1 "Oui" 0 "Non"
lab val S7PQ41 S7PQ41
ta S7PQ41

lab var S7PQ42 "Elève disposant des livres pour étudier à la maison"
lab def S7PQ42 1 "Oui" 0 "Non"
lab val S7PQ42 S7PQ42
ta S7PQ42

lab var S7PQ43 "Elève disposant un tableau pour étudier à la maison"
lab def S7PQ43 1 "Oui" 0 "Non"
lab val S7PQ43 S7PQ43
ta S7PQ43

lab var S7PQ44 "Elève disposant une tablette éducative"
lab def S7PQ44 1 "Oui" 0 "Non"
lab val S7PQ44 S7PQ44
ta S7PQ44

lab var S7PQ45 "Elève disposant autre matériels scolaires pour étudier à la maison"     
lab def S7PQ45 1 "Oui" 0 "Non"
lab val S7PQ45 S7PQ45
ta S7PQ45


lab var S7PQ51 "Elève visant dans un ménage disposant de la télévision " 
lab def S7PQ51 1 "Oui" 0 "Non"
lab val S7PQ51 S7PQ51
ta S7PQ51

lab var S7PQ52 "Elève visant dans un ménage disposant de la radio" 
lab def S7PQ52 1 "Oui" 0 "Non"
lab val S7PQ52 S7PQ52
ta S7PQ52


lab var S7PQ53 "Elève visant dans un ménage disposant de l'internet" 
lab def S7PQ53 1 "Oui" 0 "Non"
lab val S7PQ53 S7PQ53
ta S7PQ53

ren eleve_possede_tel S7Q10_

lab var S7Q10_ "L'élève possède une téléphone"
lab def S7Q10_ 1 "Oui" 0 "Non"
lab val S7Q10_ S7Q10_
ta S7Q10_


             
**Caractéristiques des parents de l'élèves

gen S6Q10_=.
replace S6Q10_=1 if S6Q10=="OUI"
replace S6Q10_=2 if S6Q10=="Orphelin(e) de mère"
replace S6Q10_=3 if S6Q10=="Orphelin(e) de père"
replace S6Q10_=4 if S6Q10=="Orphelin(e) des des deux parents"
lab var S6Q10_ "Les parents de l'élève sont en vie"
lab def S6Q10_ 1 "Oui" 2 "Orphelin(e) de mère" 3 "Orphelin(e) de père" 4 "Orphelin(e) des des deux parents"
lab val S6Q10_ S6Q10_
ta S6Q10_
drop S6Q10
ren S6Q10_ S6Q10
ta S6Q10
 
 
lab var S6Q11 "Catégorie socioprofessionnelle du père de lélève" 
lab def S6Q11 1 "Cultivateur" 2 	"Eleveur" 3 "Artisan" 4	"Employé secteur public" 5 "Employé secteur privé" 6 "Employé de Commerce" 7 "Retraité" 8 "Profession libérale" 9 "Sans emploi" 10 "Autres activités"
lab val S6Q11 S6Q11
ta S6Q11

 
lab var S6Q12 "Catégorie socioprofessionnelle de la mère de lélève" 
lab def S6Q12 1 "Cultivateur" 2 	"Eleveur" 3 "Artisan" 4	"Employé secteur public" 5 "Employé secteur privé" 6 "Employé de Commerce" 7 "Retraité" 8 "Profession libérale" 9 "Sans emploi" 10 "Autres activités" 11 "Sans emploi"
lab val S6Q12 S6Q12
replace S6Q12=9 if S6Q12==11
ta S6Q12

ta S6Q13
lab var S6Q13 "Niveau d'instruction du père de l'élève"
lab def S6Q13 1 "Aucun" 2 "Alphabétisation" 3"Primaire" 4 "Post-primaire" 5 "Secondaire" 6 "Supérieur", modify
lab val S6Q13 S6Q13
*replace S6Q13=1 if S6Q13==6
ta S6Q13,m

capt drop nivinpere
recode S6Q13 (1/4=1 "Aucun/Primaire") (5/6=3 "Secondiare et plus") (.=.), gen(nivinpere)


lab var S6Q14 "Niveau d'instruction de la mère de l'élève"
lab def S6Q14 1 "Aucun" 2 "Alphabétisation" 3"Primaire" 4 "Post-primaire" 5 "Secondaire" 6 "Supérieur", modify 
lab val S6Q14 S6Q14
ta S6Q14


lab var S6Q15 "Statut matrimonial du père de l'élève"
label define S6Q15 1 "Célibataire" 2 "Union libre" 3 "Marié monogame" 4 "Marié polygame" 5 "Divorcé/séparé/Veuf"
lab val S6Q15 S6Q15
ta S6Q15



lab var S6Q16 "Statut matrimonial de la mère de l'élève"
label define S6Q16 1 "Célibataire" 2 "Union libre" 3 "Marié monogame" 4 "Marié polygame" 5 "Divorcé/séparé/Veuf"
lab val S6Q16 S6Q16
ta S6Q16


lab var S6Q17 "Avec qui l'élève vit pour étudier" 
lab def S6Q17 1 "Les deux parents"  2 "Le père" 3 "La mère" 4 "Tuteur parenté" 5 "Tuteur non parenté" 6 "Vit seul" 7 "Vit avec d’autres élèves" 
lab val S6Q17 S6Q17
ta S6Q17

*S6Q10	S6Q11	S6Q12	S6Q13	S6Q14	S6Q15	S6Q16	S6Q17


**********Correction 

replace S6Q10=3 if S6Q11==. & S6Q12!=. 

replace S6Q10=2 if S6Q11!=. & S6Q12==. 

replace S6Q10=4 if S6Q11==. & S6Q12==. 




************Composition du 1er trimestre

lab def S7PQ2 1 "CP1" 2 "CP2" 3 "CE1" 4 "CE2" 5 "CM1" 6 "CM2"
lab val S7PQ2 S7PQ2
ta S7PQ2

ren T1_ExpressionOrale	QT11 
lab var QT11 "Expression orale"
ren T1_Lecture QT12 	
lab var QT12 "Lecture"
ren T1_Ecriture QT13
lab var QT13 "Ecriture"
ren T1_Copie QT14
lab var QT14 "Copie"
ren T1_Dictée QT15
lab var QT15 "Dictée" 
ren T1_Calcul QT16 
lab var QT16 "Calcul" 
ren T1_Dessin QT17
lab var QT17 "Dessin"
ren T1_RécitationChant QT18 
lab var QT18 "Récitation/chant"
ren T1_ExercicessensorielsObservat QT19
lab var QT19 "Exercice sensoriel/observation"
ren T1_Informatiques QT110
lab var QT110 "Informatique"
ren T1_Grammaire QT111
lab var QT111 "Grammaire"
ren T1_Vocabulaire QT112
lab var QT112 "Vocabulaire" 
ren T1_Orthographe 	QT113
lab var QT113 "Orthographe"
ren T1_Conjugaison QT114
lab var QT114 "Conjuguaison"
ren T1_ExpressionEcrite	QT115
lab var QT115 "Expression écrite"
ren T1_Opérations QT116
lab var QT116 "Opérations"
ren T1_Problème QT117
lab var QT117 "Problème"
ren T1_ExercicesdObservation QT118
lab var QT118 "Exercices d'Observation"
ren T1_Histoire	QT119 
lab var QT119 "Histoire"
ren T1_Géographie QT120
lab var QT120 "Géographie"
ren T1_Écriture QT121
lab var QT121 "Ecriture"
ren T1_Anglais QT122
lab var QT122 "Anglais"
ren T1_Rédaction QT123
lab var QT123 "Redaction"
ren T1_EtudedeTexte QT124
lab var QT124 "Etude de Texte"
ren T1_Présentation QT125
lab var QT125 "Présentation"
ren T1_Sciences	QT126
lab var QT126 "Science"
ren T1_HistoireGéographie QT127
lab var QT127 "Histoire-Geographie"
ren T1_RécitaionChant QT128
lab var QT128 "Récitation/chant"
ren T1_Sport QT129
lab var QT129 "Sport"
ren T1_Production  QT130
lab var QT130 "Production"
ren T1_Totaux QT1T1
lab var QT1T1 "Total pondéré 1er trimestre"
ren T1_Moyenne QT1M1
lab var QT1M1 "Moyenne du 1er trimestre"	
ren T1_Rang QT1R1
lab var QT1R1 "Rang du 1er trimestre"
ren T1_Appréciation QT1APR
lab var QT1APR "Appréciation du prémier trimestre"

*****Composition du 2e trimestre 

ren T2_ExpressionOrale	QT21 
lab var QT21 "Expression orale"
ren T2_Lecture QT22 	
lab var QT22 "Lecture"
ren T2_Ecriture QT23
lab var QT23 "Ecriture"
ren T2_Copie QT24
lab var QT24 "Copie"
ren T2_Dictée QT25
lab var QT25 "Dictée" 
ren T2_Calcul QT26 
lab var QT26 "Calcul" 
ren T2_Dessin QT27
lab var QT27 "Dessin"
ren T2_RécitationChant QT28 
lab var QT28 "Récitation/chant"
ren T2_ExercicessensorielsObservat QT29
lab var QT29 "Exercice sensoriel/observation"
ren T2_Informatiques QT210
lab var QT210 "Informatique"
ren T2_Grammaire QT211
lab var QT211 "Grammaire"
ren T2_Vocabulaire QT212
lab var QT212 "Vocabulaire" 
ren T2_Orthographe 	QT213
lab var QT213 "Orthographe"
ren T2_Conjugaison QT214
lab var QT214 "Conjuguaison"
ren T2_ExpressionEcrite	QT215
lab var QT215 "Expression écrite"
ren T2_Opérations QT216
lab var QT216 "Opérations"
ren T2_Problème QT217
lab var QT217 "Problème"
ren T2_ExercicesdObservation QT218
lab var QT218 "Exercices d'Observation"
ren T2_Histoire	QT219 
lab var QT219 "Histoire"
ren T2_Géographie QT220
lab var QT220 "Géographie"
ren T2_Écriture QT221
lab var QT221 "Ecriture"
ren T2_Anglais QT222
lab var QT222 "Anglais"
ren T2_Rédaction QT223
lab var QT223 "Redaction"
ren T2_EtudedeTexte QT224
lab var QT224 "Etude de Texte"
ren T2_Présentation QT225
lab var QT225 "Présentation"
ren T2_Sciences	QT226
lab var QT226 "Science"
ren T2_HistoireGéographie QT227
lab var QT227 "Histoire-Geographie"
ren T2_RécitaionChant QT228
lab var QT228 "Récitation/chant"
ren T2_Sport QT229
lab var QT229 "Sport"
ren T2_Production  QT230
lab var QT230 "Production"
ren T2_Totaux QT2T2
lab var QT2T2 "Total pondéré 2er trimestre"
ren T2_Moyenne QT2M2
lab var QT2M2 "Moyenne du 2er trimestre"	
ren T2_Rang QT2R2
lab var QT2R2 "Rang du 2er trimestre"
ren T2_Appréciation QT2APR
lab var QT2APR "Appréciation du deuxième trimestre"


***Composition du troisième trimestre

ren T3_ExpressionOrale QT31 
lab var QT31 "Expression orale"
ren T3_Lecture QT32 	
lab var QT32 "Lecture"
ren T3_Ecriture QT33
lab var QT33 "Ecriture"
ren T3_Copie QT34
lab var QT34 "Copie"
ren T3_Dictée QT35
lab var QT35 "Dictée" 
ren T3_Calcul QT36 
lab var QT36 "Calcul" 
ren T3_Dessin QT37
lab var QT37 "Dessin"
ren T3_RécitationChant QT38 
lab var QT38 "Récitation/chant" 
ren T3_ExercicessensorielsObservat QT39
lab var QT39 "Exercice sensoriel/observation"
ren T3_Informatiques QT310
lab var QT310 "Informatique"
ren T3_Problème QT317
lab var QT317 "Problème" 
ren T3_Grammaire QT311
lab var QT311 "Grammaire"
ren T3_Vocabulaire QT312
lab var QT312 "Vocabulaire"
ren T3_Orthographe QT313
lab var QT313 "Orthographe"
ren T3_Conjugaison QT314
lab var QT314 "Conjuguaison"
ren T3_ExpressionEcrite QT315
lab var QT315 "Expression écrite"
ren T3_Opérations QT316
lab var QT316 "Opérations"
ren T3_ExercicesdObservation QT318
lab var QT318 "Exercices d'Observation"
ren T3_Histoire QT319 
lab var QT319 "Histoire" 
ren T3_Géographie QT320
lab var QT320 "Géographie"
ren T3_Écriture QT321
lab var QT321 "Ecriture"
ren T3_Anglais QT322
lab var QT322 "Anglais"
ren T3_Rédaction QT323
lab var QT323 "Redaction"
ren T3_EtudedeTexte QT324
lab var QT324 "Etude de Texte" 
ren T3_Présentation QT325
lab var QT325 "Présentation"
ren T3_Sciences QT326
lab var QT326 "Science"
ren T3_HistoireGéographie QT327
lab var QT327 "Histoire-Geographie"
ren T3_RécitaionChant QT328
lab var QT328 "Récitation/chant" 
ren T3_Sport QT329
lab var QT329 "Sport"
ren T3_Production QT330
lab var QT330 "Production"
ren T3_Totaux QT3T3
lab var QT3T3 "Total pondéré 3er trimestre"
ren T3_Moyenne QT3M3
lab var QT3M3 "Moyenne du 3er trimestre"
ren T3_Rang QT3R3
lab var QT3R3 "Rang du 3er trimestre"
ren T3_Appréciation QT3APR
lab var QT3APR "Appréciation du troisième trimestre"

*********Moyenne et rang annuel 
ren moyenne_annuel QGMA1_2_3
lab var QGMA1_2_3 "Moyenne annuelle"
ren rang_annuel QRA1
lab var QRA1 "Rang annuel"

**********Informations générale de l'établissement 

lab var S1Q1 "ecole accessible"
lab def S1Q1 1 "Oui" 0 "Non"
lab val S1Q1 S1Q1

lab var S1Q2 "Rampes d'accès"
lab def S1Q2 1 "Oui" 0 "Non"
lab val S1Q2 S1Q2

lab var S1Q3 "Mains courantes" 
lab def S1Q3 1 "Oui" 0 "Non"
lab val S1Q3 S1Q3

lab var S1Q50 "Dispositifs de lavage de mains"
lab def S1Q50 1 "Oui" 0 "Non"
lab val S1Q50 S1Q50

lab var S1Q50_1 "Nombre de dispositifs"
lab var S1Q4_4 "Nombre de cabines pour filles"
lab var S1Q4_5 "Nombre de cabines pour enseignants" 
lab var S1Q4_6 "Nombre total de cabines" 
lab var S1Q5 "latrines avec tuyeau de ventillations" 
lab def S1Q5 1 "Oui" 0 "Non"
lab val S1Q5 S1Q5

lab var S1Q7 "Confection des serviettes hygiéniques"

lab var S1Q8_1 "Point d'eau fonctionnel"
lab var S1Q8_11 "ONEA"
lab def S1Q8_11 1 "Oui" 0 "Non"
lab val S1Q8_11 S1Q8_11
 
lab var S1Q8_12 "Forage"
lab def S1Q8_12 1 "Oui" 0 "Non"
lab val S1Q8_12 S1Q8_12

lab var S1Q8_13 "Puits Moderne"
lab def S1Q8_13 1 "Oui" 0 "Non"
lab val S1Q8_13 S1Q8_13
 
lab var S1Q8_14 "Autres sources d'eau"
lab def S1Q8_14 1 "Oui" 0 "Non"
lab val S1Q8_14 S1Q8_14

lab var S1Q8_1Autre "Autres sources précisées"

lab var S1Q8_2 "Sources d'eau en Panne"
lab var S1Q8_21 "ONEA"
lab def S1Q8_21 1 "Oui" 0 "Non"
lab val S1Q8_21 S1Q8_21
 
lab var S1Q8_22 "Forage"
lab def S1Q8_22 1 "Oui" 0 "Non"
lab val S1Q8_22 S1Q8_22

lab var S1Q8_23 "Puits Moderne"
lab def S1Q8_23 1 "Oui" 0 "Non"
lab val S1Q8_23 S1Q8_23
 
lab var S1Q8_24 "Autres sources d'eau"
lab def S1Q8_24 1 "Oui" 0 "Non"
lab val S1Q8_24 S1Q8_24
lab var S1Q8_2Autre "Autres sources précisées"

lab var S1Q9 "Bac à ordures" 
lab def S1Q9  1 "Oui" 0 "Non"
lab val S1Q9 S1Q9

/*
lab var S1Q10 "Alimenté par électricité"
lab def S1Q10 1 "SONABEL" 2 "Groupe" 3"électrogène" 3 "Solaire/Plaque solaire" 4 "Biodigesteur" 5 "Autre source d’énergie" 6 "Pas d’électricité" 
lab val S1Q10 S1Q10
ta S1Q10
*/

lab var S1Q11 "Nombre de classe"
lab var S1Q21 "Autres bien ou équipements" 
lab var S1Q23 "Nombre moyen de ration part mois"
lab var S1Q23_Filles "Nombre de ration par mois pour Filles" 
lab var S1Q23_Garcons "Nombre de rations par mois pour les Garçons" 

lab var S1Q24 "Domaine scolaire borné"
lab var S1Q24_1 "La superficie de l'école en hectare"

lab var S1Q25_1 "Espace d'EPS se trouve dans l'établissement" 
lab var S1Q25_2 "Distance entre le terrain d'ESP et la cours de l'école" 
lab var S1Q26 "Superficie du terrain d'EPS"

lab var S1Q27 "Matériels de sport"
lab def S1Q27 0 "Non" 1 "Oui"
lab val S1Q27 S1Q27

lab var S1Q28 "Etablissement clôturé"

lab var S1Q281 "Aucune Clôture"
lab def S1Q281 0 "Non" 1 "Oui"
lab val S1Q281 S1Q281
ta S1Q281

lab var S1Q282 "Clôture par un mûrs"
lab def S1Q282 0 "Non" 1 "Oui"
lab val S1Q282 S1Q282
ta S1Q282

lab var S1Q283 "Clôture par un Grillage"
lab def S1Q283 0 "Non" 1 "Oui"
lab val S1Q283 S1Q283
ta S1Q283

lab var S1Q284 "Autre matériels de clôture"
lab def S1Q284 0 "Non" 1 "Oui"
lab val S1Q284 S1Q284
ta S1Q284

***********Ouvrages pédagogique pour CP1

lab var S1PQ1 "Nombre de lampes solaire"
lab var S1PQ2 "Nombre d’ouvrages pédagogiques utilisables par l’enseignant au CP1"  
lab var S1PQ2_1 "Nombre d’ouvrages de lecture pour enseignants CP1"
lab var S1PQ2_2 "Nombre d’ouvrages de mathématiques pour enseignants CP1"
lab var S1PQ2_3 "Nombre d’ouvrages d'histoires pour enseignants CP1"
lab var S1PQ2_4 "Nombre d’ouvrages de géographie pour enseignants CP1" 
lab var S1PQ2_5 "Nombre d’ouvrages de SVT pour enseignants CP1" 
lab var S1PQ2_6 "Nombre d’ouvrages de Français pour enseignants CP1"
lab var S1PQ2_7 "Autres d’ouvrages de pour enseignants CP1"

******Ouvrages pédagogiques pour CP2
lab var S1PQ3 "Nombre d’ouvrages pédagogiques utilisables par l’enseignant au CP2"  
lab var S1PQ3_1 "Nombre d’ouvrages de lecture pour enseignants CP2"
lab var S1PQ3_2 "Nombre d’ouvrages de mathématiques pour enseignants CP2"
lab var S1PQ3_3 "Nombre d’ouvrages d'histoires pour enseignants CP2"
lab var S1PQ3_4 "Nombre d’ouvrages de géographie pour enseignants CP2" 
lab var S1PQ3_5 "Nombre d’ouvrages de SVT pour enseignants CP2" 
lab var S1PQ3_6 "Nombre d’ouvrages de Français pour enseignants CP2"
lab var S1PQ3_7 "Autres d’ouvrages de pour enseignants CP2"

************Ouvrages pédagogiques CE1
lab var S1PQ4 "Nombre d’ouvrages pédagogiques utilisables par l’enseignant au CE1"  
lab var S1PQ4_1 "Nombre d’ouvrages de lecture pour enseignants CE1"
lab var S1PQ4_2 "Nombre d’ouvrages de mathématiques pour enseignants CE1"
lab var S1PQ4_3 "Nombre d’ouvrages d'histoires pour enseignants CE1"
lab var S1PQ4_4 "Nombre d’ouvrages de géographie pour enseignants CE1" 
lab var S1PQ4_5 "Nombre d’ouvrages de SVT pour enseignants CE1" 
lab var S1PQ4_6 "Nombre d’ouvrages de Français pour enseignants CE1"
lab var S1PQ4_7 "Autres d’ouvrages de pour enseignants CE1"


****Ouvrages pédagogiques CE2
lab var S1PQ5 "Nombre d’ouvrages pédagogiques utilisables par l’enseignant au CE2"  
lab var S1PQ5_1 "Nombre d’ouvrages de lecture pour enseignants CE2"
lab var S1PQ5_2 "Nombre d’ouvrages de mathématiques pour enseignants CE2"
lab var S1PQ5_3 "Nombre d’ouvrages d'histoires pour enseignants CE2"
lab var S1PQ5_4 "Nombre d’ouvrages de géographie pour enseignants CE2" 
lab var S1PQ5_5 "Nombre d’ouvrages de SVT pour enseignants CE2" 
lab var S1PQ5_6 "Nombre d’ouvrages de Français pour enseignants CE2"
lab var S1PQ5_7 "Autres d’ouvrages de pour enseignants CE2"

*****Ouvrages pédagogiques CM1
lab var S1PQ6 "Nombre d’ouvrages pédagogiques utilisables par l’enseignant au CM1"  
lab var S1PQ6_1 "Nombre d’ouvrages de lecture pour enseignants CM1"
lab var S1PQ6_2 "Nombre d’ouvrages de mathématiques pour enseignants CM1"
lab var S1PQ6_3 "Nombre d’ouvrages d'histoires pour enseignants CM1"
lab var S1PQ6_4 "Nombre d’ouvrages de géographie pour enseignants CM1" 
lab var S1PQ6_5 "Nombre d’ouvrages de SVT pour enseignants CM1" 
lab var S1PQ6_6 "Nombre d’ouvrages de Français pour enseignants CM1"
lab var S1PQ6_7 "Autres d’ouvrages de pour enseignants CM1"

****Ouvrages pédagogiques pour enseignants CM2 

lab var S1PQ7 "Nombre d’ouvrages pédagogiques utilisables par l’enseignant au CM2"  
lab var S1PQ7_1 "Nombre d’ouvrages de lecture pour enseignants CM2"
lab var S1PQ7_2 "Nombre d’ouvrages de mathématiques pour enseignants CM2"
lab var S1PQ7_3 "Nombre d’ouvrages d'histoires pour enseignants CM2"
lab var S1PQ7_4 "Nombre d’ouvrages de géographie pour enseignants CM2" 
lab var S1PQ7_5 "Nombre d’ouvrages de SVT pour enseignants CM2" 
lab var S1PQ7_6 "Nombre d’ouvrages de Français pour enseignants CM2"
lab var S1PQ7_7 "Autres d’ouvrages pour enseignants CM2"


****Ouvrage pour élèves 

lab var S1PQ8 "Nombre d'ouvrage pour élèves CP1" 
lab var S1PQ8_5 "Autres d’ouvrages pour élèves CP1"
lab var S1PQ9 "Nombre d'ouvrage pour élèves CP2"
lab var S1PQ9_5 "Autres d’ouvrages pour élèves CP2" 
lab var S1PQ10 "Nombre d'ouvrage pour élèves CE1"
lab var S1PQ10_6 "Autres d’ouvrages pour élèves CE1"  
lab var S1PQ11 "Nombre d'ouvrage pour élèves CE2"
lab var S1PQ11_6 "Autres d’ouvrages pour élèves CE2"
lab var S1PQ12 "Nombre d'ouvrage pour élèves CM1"   
lab var S1PQ12_6 "Autres d’ouvrages pour élèves CM1"
lab var S1PQ13 "Nombre d'ouvrage pour élèves CM2"   
lab var S1PQ13_6 "Autres d’ouvrages pour élèves CM1"
lab var S2PQ14f "Nombre de filles bénéficiant de ration à emporter" 
lab var S2PQ15c "Durée moyenne de la cantine"
*lab var S2PQ16c "Etablissement a récu les vivres de l'Etat"
*lab def S2PQ16c  1 "Oui" 0 "Non"
*lab val S2PQ16c S2PQ16c
ta S2PQ16c
lab var S2PQ16c_1 "Date de reception des vivres de l'Etat"
lab var S2PQ17c "Nombre de visites de controle de vivres" 
lab var S2PQ19 "Nombre d'élèves bénéficiaires de supplément en micronutriment"
lab var S2PQ19_Filles "Nombre d'élèves filles bénéficiaires de supplément en micronutriment" 
lab var S2PQ19_Garcons "Nombre d'élèves garçcons bénéficiaires de supplément en micronutriment"

***Environnement scolaire 
lab var S1Q29 "Domaine scolaire boisé"
lab def S1Q29 1 "Oui" 0 "Non"
lab val S1Q29 S1Q29
ta S1Q29 

lab var S1Q30 "Etablissement dispose de matériels d'art et culture"  
lab def S1Q30 1 "Oui" 0 "Non"
lab val S1Q30 S1Q30
ta S1Q30 

lab var S1Q32 "Etablissement dispose d'une APE"
lab def S1Q32 1 "Oui" 0 "Non"
lab val S1Q32 S1Q32
ta S1Q32

lab var S1PQ20 "Etablissement dispose d'une AME"
lab def S1PQ20 1 "Oui" 0 "Non"
lab val S1PQ20 S1PQ20
ta S1PQ20 

lab var S1Q33 "Nombre d'activités réalisées par les parents d'élèves"
lab var S1Q33_APE "Nombre d'activités réalisées par APE"
lab var S1Q33_AME "Nombre d'activités réalisées par AME"

lab var S1Q34 "Nombre d'assemblés tenue pendant l'année scolaire" 
lab var S1Q34_APE "Nombre d'assemblés tenue par APE"  
lab var S1Q34_AME "Nombre d'assemblés tenue par APE"

lab var S1Q35 "Le bureau APE de botre étaclissement a reçu une formation"
lab def S1Q35 1 "Oui" 0 "Non"
lab val S1Q35 S1Q35
ta S1Q35 

lab var S1PQ21 "Le bureau APE de botre étaclissement a reçu une formation"
lab def S1PQ21 1 "Oui" 0 "Non"
lab val S1PQ21 S1PQ21
ta S1PQ21 

lab var S1PQ22 "Nombre de conseils de maitres tenus par l'établissement"
lab var S1Q36 "L'établissement a réalisé une visite médicale durant l'année scolaire"
lab def S1Q36 1 "Oui" 0 "Non"
lab val S1Q36 S1Q36
ta S1Q36 

lab var S1Q36_1 "Nombre d'élèves ayant bénéficiés d'une visite médicale"
lab var S1Q36_1_Filles "Nombre de filles ayant bénéficiés d'une visite médicale"
lab var S1Q36_1_Garcons  "Nombre de garçons ayant bénéficiés d'une visite médicale"

lab var S1Q38_1 "Nombre d'élèves bénéficiant de campagne de déparisataire"
lab var S1Q38_1_Filles "Nombre d'élèves de filles bénéficiant de campagne de déparisataire"
lab var S1Q38_1_Garcons "Nombre d'élèves de garçons bénéficiant de campagne de déparisataire"

lab var S1Q39 "Dispose d'ne infirmérie"
lab def S1Q39 1 "Oui" 0 "Non"
lab val S1Q39 S1Q39
ta S1Q39

lab var S1Q40 "L'établissement a bénéficié d'un campagne de sensibilisation"
lab var S1Q403 "L'établissement a bénéficié d'un campagne de sensibilisation en sécurité routière"

lab var S1Q40_1 "Nombre d'élèves bénéfiant d'un campagne de sensibilisation en IST/VIH"
lab var S1Q40_1_Garcons "Nombre d'élèves garçons bénéficiant d'un campagne de sensibilisation en IST/VIH"
lab var S1Q40_1_Filles "Nombre d'élèves filles bénéficiant d'un campagne de sensibilisation en IST/VIH"

lab var S1Q40_2 "Nombre d'élèves bénéfiant d'un campagne de sensibilisation en SSR"
lab var S1Q40_2_Garcons "Nombre d'élèves garçons bénéfiant d'un campagne de sensibilisation en SSR"
lab var S1Q40_2_Filles "Nombre d'élèves filles bénéfiant d'un campagne de sensibilisation en SSR"

lab var S1Q40_3 "Nombre d'élèves bénéfiant d'un campagne de sensibilisation en sécurité routière" 
lab var S1Q40_3_Garcons "Nombre d'élèves garçons bénéfiant d'un campagne de sensibilisation en sécurité routière"
lab var S1Q40_3_Filles "Nombre d'élèves filles bénéfiant d'un campagne de sensibilisation en sécurité routière"
lab var S1Q41 "L'établissement bénéficie d'un accompagnement en orientation scolaire" 
lab var S1Q41_1 "Nombre d'élèves bénéficiant d'un accompagnement en orientations scolaires"
lab var S1Q41_1_Garcons "Nombre d'élèves garçons bénéficiant d'un accompagnement en orientations scolaires"
lab var S1Q41_1_Filles "Nombre d'élèves filles bénéficiant d'un accompagnement en orientations scolaires" 
 
lab var S1Q42 "Nombre de grossesses enrégistrées dans l'établissement" 
lab var S1Q43 "Nombre de cas de violences enrégistrées dans l'établissement"  
lab var S1Q44 "Nombre de cas d'incivisme enrégistrées dans l'établissement" 
lab var S1Q45 "Nombre d'inspection administrative reçues dans l'établissement"

lab var S1Q46 "L'établissement dispose d'un réglement intérieur" 
lab var S1Q461 ""
S1Q47 S1Q471 S1Q472 S1Q473 S1Q474 S1Q48 S1PQ23_1m S1PQ23_1m_Garcons S1PQ23_1m_Filles S1PQ23_1v S1PQ23_1v_Garcons S1PQ23_1v_Filles S1PQ23_1a S1PQ23_1a_Garcons S1PQ23_1a_Filles S1PQ23_1au S1PQ23_1au_Garcons S1PQ23_1au_Filles

S1PQ20 S2PQ16c S1Q461 S1Q47 S1Q471 S1Q472 S1Q473 S1Q474 S1Q48 S1PQ23_1m S1PQ23_1m_Garcons S1PQ23_1m_Filles S1PQ23_1v S1PQ23_1v_Garcons S1PQ23_1v_Filles S1PQ23_1a S1PQ23_1a_Garcons S1PQ23_1a_Filles S1PQ23_1au S1PQ23_1au_Garcons S1PQ23_1au_Filles S1Q49 S1Q49_1 S1PQ24 S1PQ25 S1PQ26 S1PQ27 S1PQ271 S1PQ272 S1PQ273 S1PQ274 S1PQ275 S1PQ276 S1PQ27_1 S1PQ27_2 S1PQ27_3 S1PQ27_4 S1PQ27_5 S1PQ27_6 note4_S2 S2Q2 is_rehabilate S2Q1 is_rehabilateNU S2Q3 is_rehabilateBA S2Q4 is_rehabilateMag S2Q5 is_rehabilateLog S2Q6 is_rehabilateBiblio

****Absence retard 

ren Ret_Septembre2024 RT_S
lab var RT_S "Nombre de retards du mois de septembre" 
ren Ret_Octobre2024 RT_O
lab var RT_O "Nombre de retards du mois d'octobre" 
ren Ret_Novembre2024 RT_N
lab var RT_N "Nombre de retards du mois de novembre" 
ren Ret_Décembre2024 RT_D
lab var RT_D "Nombre de retards du mois de décembre" 
ren Ret_Janvier2025 RT_JAN
lab var RT_JAN "Nombre de retards du mois de janvienr" 
ren Ret_Février2025 RT_F
lab var RT_F "Nombre de retards du mois de février" 
ren Ret_Mars2025 RT_Mars
lab var  RT_Mars "Nombre de retards du mois de mars"
ren Ret_Avril2025 RT_A  
lab var RT_A "Nombre de retards du mois d'Avril"
ren Ret_Mai2025 RT_Mai
lab var RT_Mai "Nombre de retards du mois de mai"
ren Ret_Juin2025 RT_Juin
lab var  RT_Juin "Nombre de retards du mois de juin"
ren Ret_Juillet2025 RT_Juillet
lab var  RT_Juillet "Nombre de retards du mois de juin"

*****Abscences 
ren Abs_Septembre2024 AB_S
ren Abs_Octobre2024 AB_O
ren Abs_Novembre2024 AB_N
ren Abs_Décembre2024 AB_D
ren Abs_Janvier2025 AB_JAN
ren Abs_Février2025 AB_F
ren Abs_Mars2025 AB_Mars
ren Abs_Avril2025 AB_A
ren Abs_Mai2025 AB_Mai
ren Abs_Juin2025 AB_Juin
ren Abs_Juillet2025 AB_Juillet

lab var AB_S "Nombre d'absence pour le mois de septembre"
lab var AB_O "Nombre d'absence pour le mois d'octobre"
lab var AB_N "Nombre d'absence pour le mois de novembre"
lab var AB_D "Nombre d'absence pour le mois de décembre"
lab var AB_JAN "Nombre d'absence pour le mois de janvier"
lab var AB_F "Nombre d'absence pour le mois de fevrier"
lab var AB_Mars "Nombre d'absence pour le mois de mars"
lab var AB_A "Nombre d'absence pour le mois d'avril"
lab var AB_Mai "Nombre d'absence pour le mois de mai"
lab var AB_Juin "Nombre d'absence pour le mois de juin"
lab var AB_Juillet "Nombre d'absence pour le mois de juillet"




              


           



**************N° Matricules des enseignants 

gen S4Q4_1 = ecole_directeur_matrricule
ren personnel_matricule S4Q4  
	
replace S0PQ3=3 if ecole_nom =="Pouswoko"

lab var annee_id  "Année scolaire"	


**ID_Commune Nom_Commune Nom_ceb ID_Village Nom_Village annee_id

*S5PQ7	QT11	QT12	QT13	QT14	QT15	QT16	QT17	QT18	QT19	QT110	QT111	QT112	QT113	QT114	QT115	QT116	QT117	QT118	QT119	QT120	QT121	QT122	QT123	QT124	QT125	QT126	QT127	QT128	QT129	QT130	QT1T1	QT1M1	QT1R1
          	
*QT21	QT22	QT23	QT24	QT25	QT26	QT27	QT28	QT29	QT210	QT211	QT212	QT213	QT214	QT215	QT216	QT217	QT218	QT219	QT220	QT221	QT222	QT223	QT224	QT225	QT226	QT227	QT228	QT229	QT230	QT2T2	QT2M2	QT2R2
       	
        
       
*******EXtraction des données 

order S0Q5 S5PQ7
export excel ID_Commune	Nom_Commune	Nom_ceb	ID_Village	Nom_Village	annee_id	S0Q5	S4Q4_1	S0Q6 	S0Q13 	S0PQ3	S1Q11 	S1Q8 	S1Q4 	S1Q4_1 	S1Q4_2	 S1Q4_3	 S1Q9	 S1Q11 	S1Q25		S1Q12	S1Q13	S1Q14	S1Q15	S1Q16	S1Q17	S1Q18	S1Q19	S1Q20	S1PQ8_1	S1PQ8_2	S1PQ8_3	S1PQ8_4	S1PQ9_1	S1PQ9_2	S1PQ9_3	S1PQ9_4	S1PQ10_1	S1PQ10_2	S1PQ10_3	S1PQ10_4	S1PQ10_5	S1PQ11_1	S1PQ11_2	S1PQ11_3	S1PQ11_4	S1PQ11_5	S1PQ12_1	S1PQ12_2	S1PQ12_3	S1PQ12_4	S1PQ12_5	S1PQ13_1	S1PQ13_2	S1PQ13_3	S1PQ13_4	S1PQ13_5	S1Q311	S1Q312	S1Q314	S1Q315	S1Q317	S1Q41	S1Q49	S1PQ25		S1Q71	S1Q72	S1Q73	S1Q74	S1Q6	S1Q462	S1Q463	S1Q464	S1Q465	S1PQ23		S1Q22	S2PQ18	S1Q37	S1Q38	S1Q401	S1Q402	S1Q404		S4Q4	S4Q2	S5PQ2	S5Q1	S4Q8	S5Q2	S5PQ3	S5PQ1	S5Q5	S5PQ7	ID	S6Q2	S6Q4	S7PQ1	S7Q1	S7PQ3	S6Q19		S6Q6	S6Q7_11	S6Q7_12	S6Q7_13	S6Q7_14	S6Q7_15		S6Q18	S7PQ41	S7PQ42	S7PQ43	S7PQ44	S7PQ45	S7PQ51	S7PQ52	S7PQ53	S7Q10_		S6Q10	S6Q11	S6Q12	S6Q13	S6Q14	S6Q15	S6Q16	S6Q17	 S7PQ2		RT_S	RT_O	RT_N	RT_D	RT_JAN	RT_F	RT_Mars	RT_A	RT_Mai	RT_Juin	RT_Juillet		AB_S	AB_O	AB_N	AB_D	AB_JAN	AB_F	AB_Mars	AB_A	AB_Mai	AB_Juin	AB_Juillet		QT11	QT12	QT13	QT14	QT15	QT16	QT17	QT18	QT19	QT110	QT111	QT112	QT113	QT114	QT115	QT116	QT117	QT118	QT119	QT120	QT121	QT122	QT123	QT124	QT125	QT126	QT127	QT128	QT129	QT130	QT1T1	QT1M1	QT1R1	QT1APR		QT21	QT22	QT23	QT24	QT25	QT26	QT27	QT28	QT29	QT210	QT211	QT212	QT213	QT214	QT215	QT216	QT217	QT218	QT219	QT220	QT221	QT222	QT223	QT224	QT225	QT226	QT227	QT228	QT229	QT230	QT2T2	QT2M2	QT2R2	QT2APR	using "Base_IA__avec_labels.xlsx", sheet(replace) firstrow(var) replace

*******Base sans labels

label drop _all

order S0Q5 S5PQ7

export excel ID_Commune	Nom_Commune	Nom_ceb	ID_Village	Nom_Village	annee_id	S0Q5	S4Q4_1	S0Q6	S0Q13	S0PQ3	S1Q11	S1Q8	S1Q4	S1Q4_1	S1Q4_2	S1Q4_3	S1Q9	S1Q11	S1Q25	S1Q12	S1Q13	S1Q14	S1Q15	S1Q16	S1Q17	S1Q18	S1Q19	S1Q20	S1PQ8_1	S1PQ8_2	S1PQ8_3	S1PQ8_4	S1PQ9_1	S1PQ9_2	S1PQ9_3	S1PQ9_4	S1PQ10_1	S1PQ10_2	S1PQ10_3	S1PQ10_4	S1PQ10_5	S1PQ11_1	S1PQ11_2	S1PQ11_3	S1PQ11_4	S1PQ11_5	S1PQ12_1	S1PQ12_2	S1PQ12_3	S1PQ12_4	S1PQ12_5	S1PQ13_1	S1PQ13_2	S1PQ13_3	S1PQ13_4	S1PQ13_5	S1Q311	S1Q312	S1Q314	S1Q315	S1Q317	S1Q41	S1Q49	S1PQ25	S1Q71	S1Q72	S1Q73	S1Q74	S1Q6	S1Q462	S1Q463	S1Q464	S1Q465	S1PQ23	S1Q22	S2PQ18	S1Q37	S1Q38	S1Q401	S1Q402	S1Q404	S4Q4	S4Q2	S5PQ2	S5Q1	S4Q8	S5Q2	S5PQ3	S5PQ1	S5Q5	S5PQ7	ID	S6Q2	S6Q4	S7PQ1	S7Q1	S7PQ3	S6Q19	S6Q6	S6Q7_11	S6Q7_12	S6Q7_13	S6Q7_14	S6Q7_15	S6Q18	S7PQ41	S7PQ42	S7PQ43	S7PQ44	S7PQ45	S7PQ51	S7PQ52	S7PQ53	S7Q10_	S6Q10	S6Q11	S6Q12	S6Q13	S6Q14	S6Q15	S6Q16	S6Q17	 S7PQ2	RT_S	RT_O	RT_N	RT_D	RT_JAN	RT_F	RT_Mars	RT_A	RT_Mai	RT_Juin	RT_Juillet	AB_S	AB_O	AB_N	AB_D	AB_JAN	AB_F	AB_Mars	AB_A	AB_Mai	AB_Juin	AB_Juillet	QT11	QT12	QT13	QT14	QT15	QT16	QT17	QT18	QT19	QT110	QT111	QT112	QT113	QT114	QT115	QT116	QT117	QT118	QT119	QT120	QT121	QT122	QT123	QT124	QT125	QT126	QT127	QT128	QT129	QT130	QT1T1	QT1M1	QT1R1	QT1APR	QT21	QT22	QT23	QT24	QT25	QT26	QT27	QT28	QT29	QT210	QT211	QT212	QT213	QT214	QT215	QT216	QT217	QT218	QT219	QT220	QT221	QT222	QT223	QT224	QT225	QT226	QT227	QT228	QT229	QT230	QT2T2	QT2M2	QT2R2	QT2APR using "Base_IA__Sans_labels.xlsx", sheet(replace) firstrow(var) replace



******Table de DHS

lab var S7PQ3_11 "l'élève a rédoublé la classe de CP1"
lab var S7PQ3_12 "l'élève a rédoublé la classe de CP2"
lab var S7PQ3_13 "l'élève a rédoublé la classe de CE1"
lab var S7PQ3_14 "l'élève a rédoublé la classe de CE2"
lab var S7PQ3_15 
lab var S7PQ3_16



*******Extraction des élèves sans notes 

export excel Nom_ceb ecole_nom  S6Q1 S5PQ7 QT11 QT12 QT13 QT14 QT15 QT16 QT17 QT18 QT19 QT110 QT111 QT112 QT113 QT114 QT115 QT116 QT117 QT118 QT119 QT120 QT121 QT122 QT123 QT124 QT125 QT126 QT127 QT128 QT129 QT130 QT1T1 QT1M1 QT1R1 if QT1M1==. | QT1M1==0 using "Fichier_élèves_sans_note_1er_trimestres", sheet(replace) firstrow(var) replace


export excel S0Q5 annee_scolaire S4Q2 S5PQ2 S5Q1 S4Q8 S5Q2 S5PQ3 S5PQ1 S5Q5 S5PQ7  using "Base_IA_Enseignant_avec_labels.xlsx", sheet(replace) firstrow(var) replace 


label drop _all
export excel S0Q5 annee_scolaire S4Q2 S5PQ2 S5Q1 S4Q8 S5Q2 S5PQ3 S5PQ1 S5Q5 S5PQ7  using "Base_IA_Enseignant_sans_labels.xlsx", sheet(replace) firstrow(var) replace 


**************************************************************************************************************************************************************************************************************************************


genre fonction nationalite type_contrat dernier_diplome revenue_salarial diplome_format_pro response_format_pro personnel_post_occupe enseignant_format_pro distance_ecole_domicile personalanneeexperience 


eleve_nom_prenom vie_parents eleve_statut eleve_handicap domicile_eleve profession_pere profession_mere statut_mat_pere statut_mat_mere vie_chrez_tuteur vie_chrez_parents eleve_victime_violence niveau_instruction_pere niveau_instruction_mere eleve_dort_moustiquaire eleve_distance_domicile victime_violence_physique victime_violence_sexuelle victime_violence_emotionnelle affecte redoublant eleve_suivi_off eleve_possede_tel eleve_menage_tele eleve_bourse_etude eleve_menage_radio eleve_menage_autre eleve_suivi_centre eleve_suivi_groupe eleve_suivi_domicile eleve_frequent_preced eleve_menage_internet eleve_mat_didact_table eleve_mat_didact_autres eleve_mat_didact_livres eleve_menage_electricite eleve_mat_didact_tableaux eleve_mat_didact_tablette 



 
 