cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\Base ecoles"


*****fusion de base id etablissement 

use base_id_etabliss_Manga, replace 
tostring S0PQ31 S0PQ32 S0PQ33 S0PQ34 S0PQ35 S0PQ36 S0PQ37 ,force replace
tostring S0Q13, replace
destring , replace 
save base_id_manga_etabliss_bon, replace 


use base_id_etabliss_Bingo, clear 
destring , replace 

append using base_id_manga_etabliss_bon , force


destring S0Q13, replace 
duplicates report ID_Region ID_Province ID_Commune ID_ceb ID_Village Nom_Ecole	S0Q5

duplicates drop ID_Region ID_Province ID_Commune ID_ceb ID_Village Nom_Ecole	S0Q5, force 

replace Nom_Ecole =usubinstr(Nom_Ecole," ","",.)
replace Nom_Ecole ="Manga Evangelique" if Nom_Ecole == "MangaEvangelique"

save base_id_etabliss_manga_bingo, replace 


***mobilier scolaire adapté aux ESH 


use base_id_etabliss_manga_bingo, clear
tab S1Q6

***type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique = S1Q6==1 & Type_ecol_1==1
gen Ecole_prive =S1Q6==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1Q6==1 & Milieu_1==1
gen Rural =S1Q6==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_mobilier=1
collapse (sum) Nbre_mobilier S1Q6 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1Q6 *100/Nbre_mobilier 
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

gen indicateur= "Proportion d’établissements disposant de mobilier scolaire adapté aux ESH "
gen code = 24
gen type_indicateur = "INCLUSION"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEMS_ESH", replace


****rampes d’accès 

use base_id_etabliss_manga_bingo, clear
ta S1Q2 

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique = S1Q2==1 & Type_ecol_1==1
gen Ecole_prive =S1Q2==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1Q2==1 & Milieu_1==1
gen Rural =S1Q2==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_rame_acces=1
collapse (sum) Nbre_rame_acces S1Q2 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1Q2*100/Nbre_rame_acces 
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

gen indicateur= "Proportion d’établissements disposant de rampes d’accès"
gen code = 25
gen type_indicateur ="INCLUSION"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PERACCES", replace


******dispositif(s)de lavage de mains

use base_id_etabliss_manga_bingo, clear
ta S1Q50 

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique = S1Q50==1 & Type_ecol_1==1
gen Ecole_prive =S1Q50==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1Q50==1 & Milieu_1==1
gen Rural =S1Q50==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_rame_acces=1
collapse (sum) Nbre_rame_acces S1Q50 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1Q50*100/Nbre_rame_acces 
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

gen indicateur= "Proportion d’établissements ayant des dispositifs de lavage des mains"
gen code = 29
gen type_indicateur="ASSAINISSEMENT"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDLAVMAINS", replace


******Mains courantes 

use base_id_etabliss_manga_bingo, clear
ta S1Q3
*br if S1Q3==. 

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =S1Q3==1 & Type_ecol_1==1
gen Ecole_prive =S1Q3==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1Q3==1 & Milieu_1==1
gen Rural =S1Q3==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_rame_acces=1
collapse (sum) Nbre_rame_acces S1Q3 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1Q3*100/Nbre_rame_acces 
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

gen indicateur= "Proportion d’établissements disposant de mains courantes"
gen code = 28
gen type_indicateur="ACCES"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDMAINSCOURANT", replace


***Etablissement Cantine scolaire

use base_id_etabliss_manga_bingo, clear
ta S1Q22
*br if S1Q3==. 

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =S1Q22==1 & Type_ecol_1==1
gen Ecole_prive =S1Q22==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1Q22==1 & Milieu_1==1
gen Rural =S1Q22==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_rame_acces=1
collapse (sum) Nbre_rame_acces S1Q22 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1Q22*100/Nbre_rame_acces 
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

gen indicateur= "Proportion d’établissements disposant de cantine scolaire"
gen code = 22
gen type_indicateur ="NUTRITION" 
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDCANTINESCOLAIRE", replace



*****Proportion des établissements disposant une classe transitoire

use base_id_etabliss_manga_bingo, clear
ta S1PQ23
*br if S1Q3==. 

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =S1PQ23==1 & Type_ecol_1==1
gen Ecole_prive =S1PQ23==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1PQ23==1 & Milieu_1==1
gen Rural =S1PQ23==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_Classe_Transitoire=1
collapse (sum) Nbre_Classe_Transitoire S1PQ23 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1PQ23*100/Nbre_Classe_Transitoire 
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

gen indicateur= "Proportion des établissements disposant une classe transitoire"
gen code = 30
gen type_indicateur = "inclusion"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDCLASSTRANSITOIRE", replace


***Proportion des établissements confections des serviettes hygiénique 

use base_id_etabliss_manga_bingo, clear
tab1 S1Q7 S1Q71 S1Q72 S1Q73 S1Q74

gen conf_serv_hy=.
replace conf_serv_hy=1 if S1Q71==1 | S1Q72==1| S1Q73==1
replace conf_serv_hy=0 if S1Q74==1

ta conf_serv_hy
*br if S1Q3==. 

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =conf_serv_hy==1 & Type_ecol_1==1
gen Ecole_prive =conf_serv_hy==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = conf_serv_hy==1 & Milieu_1==1
gen Rural =conf_serv_hy==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_serv_hygienique=1
collapse (sum) Nbre_serv_hygienique conf_serv_hy Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = conf_serv_hy*100/Nbre_serv_hygienique 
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

gen indicateur= "Proportion d’établissements disposant des serviettes hygieniques"
gen code = 31
gen type_indicateur = "ASSAINISSEMENT"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDSH", replace



***Proportion des établissements bénéficiants des Santé sexuelle et reproductive 

use base_id_etabliss_manga_bingo, clear
ta S1Q402

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =S1Q402==1 & Type_ecol_1==1
gen Ecole_prive =S1Q402==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1Q402==1 & Milieu_1==1
gen Rural =S1Q402==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_BENE_SSR=1
collapse (sum) Nbre_BENE_SSR S1Q402 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1Q402*100/Nbre_BENE_SSR 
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

gen indicateur= "Proportion des établissements bénéficiant de la sensibilisation sur la santé sexuelle et réproductive"
gen code = 32
gen type_indicateur = "GENRE"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEBSSR", replace


******Proportion des établissements disposant des latrines

use base_id_etabliss_manga_bingo, clear
ta S1Q4

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =S1Q4==1 & Type_ecol_1==1
gen Ecole_prive =S1Q4==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1Q4==1 & Milieu_1==1
gen Rural =S1Q4==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_LATRINE=1
collapse (sum) Nbre_LATRINE S1Q4 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1Q4*100/Nbre_LATRINE 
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

gen indicateur= "Proportion des établissements disposant des latrines"
gen code = 262
gen type_indicateur = "ASSAINISSEMENT"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDLATRINES", replace


******** Proportion des établissements latrines séparées en homme et femme 

use base_id_etabliss_manga_bingo, clear
ta S1Q4_1

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =S1Q4_1==1 & Type_ecol_1==1
gen Ecole_prive =S1Q4_1==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1Q4_1==1 & Milieu_1==1
gen Rural =S1Q4_1==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_LATRINE_SEPARE=1
collapse (sum) Nbre_LATRINE_SEPARE S1Q4_1 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1Q4_1*100/Nbre_LATRINE_SEPARE 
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

gen indicateur= "Proportion des établissements disposant des latrines sépares filles_garcon"
gen code = 263
gen type_indicateur = "GENRE"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDLATRINES_SEPARE", replace


*********** Proportion des établissements latrines adaptées aux Elèves en Situation d’Handicap (ESH)

use base_id_etabliss_manga_bingo, clear
ta S1Q4_2

**type d'école 
ta S0Q13
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =S1Q4_2==1 & Type_ecol_1==1
gen Ecole_prive =S1Q4_2==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = S1Q4_2==1 & Milieu_1==1
gen Rural =S1Q4_2==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_LATRINE_ESH=1
collapse (sum) Nbre_LATRINE_ESH S1Q4_2 Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = S1Q4_2*100/Nbre_LATRINE_ESH 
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

gen indicateur= "Proportion des établissements disposant des latrines adaptés à la gestion des menstrues"
gen code = 264
gen type_indicateur = "INCLUSION"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDLATRINES_adapt_menstrues", replace




********fusion base sanitaire

use base_latrine_etabliss_Manga, clear 
destring, replace 
append using base_latrine_etabliss_bingo, force 
replace Nom_Ecole="Manga Evangelique" if Nom_Ecole=="Manga Evangelique            "

save Base_sanitaire_Manga_Bingo, replace



***Proportion des établissements disposant des toilletes pour filles 

use Base_sanitaire_Manga_Bingo, clear 

ta S2Q8_1
recode S2Q8_1 (0=0) (1/3=1), gen(bloc_Latri_fil)
ta bloc_Latri_fil
**type d'école 

ta S0Q13, m
drop if S0Q13==.
recode S0Q13 (1=1) (2/5=2), gen(S0Q13_)
ta S0Q13_
ta S0Q13_, gen(Type_ecol_)
gen Ecole_Publique =bloc_Latri_fil==1 & Type_ecol_1==1
gen Ecole_prive =bloc_Latri_fil==1 & Type_ecol_2==1

*****Milieu de résidence 
ta S0Q6
ta S0Q6, gen(Milieu_)
gen Urbain = bloc_Latri_fil==1 & Milieu_1==1
gen Rural =bloc_Latri_fil==1 & Milieu_2==1

*****ecoles /comm/villa/CEB/ECOL

***Nbre enseignan_commune 
*use base_ecole_enseignant, clear 
gen Nbre_BLOC_LATRIN=1
collapse (sum) Nbre_BLOC_LATRIN bloc_Latri_fil Ecole_Publique Ecole_prive Type_ecol_1 Type_ecol_2 Milieu_1 Milieu_2 Urbain Rural, by(Nom_ceb Nom_Commune)

gen Proport_Commune = bloc_Latri_fil*100/Nbre_BLOC_LATRIN 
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

gen indicateur= "Proportion des établissements disposant des toilletes pour filles"
gen code = 261
gen type_indicateur = "GENRE"
save "C:\Users\hp\Desktop\Projet KIX SEEDS\Données Brutes\INDICATEUR\PEDTFILLES", replace





















S2Q8 "Nombre blocs latrines"
S2Q8_1 "Nombre blocs latrines filles"	
S2Q8_2 "Nombre blocs latrines enseignants"
S2Q8_3 "Nature murs latrine"
S2Q8_4 "Etat murs latrine"
S2Q8_5 "Nature toit latrine"
S2Q8_6 "Etat toit latrine"
S2Q8_7 "Nature portes latrine"
S2Q8_8 "Nature fenêtres latrine"
S2Q8_9 "Nature sol latrine"
S2Q8_10 "Etat sol latrine"
S2Q8_11 "Statut d’occupation de la latrine"
S2Q8_12

Surface de la latrine
La latrine a-t-elle été réhabilité ?



***resultat 

use base_etablissement, clear 
gen Nbre_ecole =1 
collapse (count) Nbre_ecole, by(Nom_Commune)
export excel using "Nombre écoles par commune.xlsx", firstrow (variables) replace 




use base_etablissement, clear 
replace S0PQ3 = "7" if S0PQ3 == "1 2 3 4 5 6"
replace S0PQ37 ="1" if S0PQ3 =="7" 
replace S0PQ31 ="0" if S0PQ3 =="7" 
replace S0PQ32 ="0" if S0PQ3 =="7" 
replace S0PQ33 ="0" if S0PQ3 =="7" 
replace S0PQ34 ="0" if S0PQ3 =="7" 
replace S0PQ35 ="0" if S0PQ3 =="7" 
replace S0PQ36 ="0" if S0PQ3 =="7" 

*destring S0PQ31 S0PQ32 S0PQ33 S0PQ34 S0PQ35 S0PQ36 S0PQ37 ,force replace
forval i=1/2  { 
replace S0PQ3`i'="CP`i'" if S0PQ3`i'=="1"
replace S0PQ3`i'="" if S0PQ3`i'=="0"
}
forval i=3/4  { 
local j=`i'-2
replace S0PQ3`i'="CE`j'" if S0PQ3`i'=="1"
replace S0PQ3`i'="" if S0PQ3`i'=="0"
}
forval i=5/6  { 
local j=`i'-4
replace S0PQ3`i'="CM`j'" if S0PQ3`i'=="1"
replace S0PQ3`i'="" if S0PQ3`i'=="0"
}
replace S0PQ37 ="6_classes" if S0PQ37 =="1"
replace S0PQ37 ="" if S0PQ37 =="0"

gen class_Tenue= S0PQ31 + " "+S0PQ32+ " "+ S0PQ33+ " "+ S0PQ34+ " "+ S0PQ35+ " "+ S0PQ36+ " "+S0PQ37
replace class_Tenue =usubinstr(class_Tenue,"  "," ",.)
tostring class_Tenue, gen(classe)
*egen nbr_eleve2= count (Nom_Commune), by(Nom_Commune)
gen Nbre_ecole =1
collapse (count) Nbre_ecole, by(Nom_Commune Nom_Ecole class_Tenue )
export excel using "Nombre de classes par commune_classe.xlsx", firstrow (variables) replace 



use base_etablissement, clear 
ta S0Q13
gen effectif=1
collapse (count) effectif, by(Nom_Commune Nom_Ecole S0Q13)
reshape wide effectif, i(Nom_Commune Nom_Ecole) j(S0Q13)
replace effectif1 =0 if effectif1==.
replace effectif2 =0 if effectif2==.
replace effectif3 =0 if effectif3==.
replace effectif4 =0 if effectif4==.
replace effectif5 =0 if effectif5==.
replace effectif6 =0 if effectif6==.
rename effectif1 Publique
rename effectif2 Privée_Laique
rename effectif3 Privée_Catholique
rename effectif4 Privée_Musulman
rename effectif5 Privée_Protestante
rename effectif6 Communautaire 
export excel using "Nombre d'ecoles par statut_Public_Privée.xlsx", firstrow (variables) replace 

*************gestion des retards, absences et abandons


import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Traitement\Retards-Absences-Abandons KIX-SEEDS BURKINA FASO.xlsx", sheet("Sheet1") firstrow clear

****labelisation

label define classe_id 1 "CP1" 2 "CP2" 3 "CE1" 4 "CE2" 5 "CM1" 6 "CM2"
label val classe_id classe_id
 

label define ecole_ceb 1 "Bingo" 2 "Manga"
label val ecole_ceb ecole_ceb

*1 "Expression"	2 "Orale" 3 "Lecture" 4 "Ecriture"	5 "Copie"	6 "Dictée"	7 "Calcul"	8 "Dessin"	9 "Récitation/Chant"	10 "Lecture"	11 "Grammaire"	12	13	14	15	16	17	18	19	20	21	22	23	24	25	26	27	28	29	30	31	32	33	34 									Vocabulaire	Orthographe	Conjugaison	Expression Ecrite	Dictée	Opérations	Problème	Exercices d’Observation	Histoire	Géographie	Dessin	Récitation/Chant	Rédaction	Dictée	Etude de Texte	Présentation	Sciences	Histoire-Géographie	Opérations	Problème	Dessin	Lecture	Récitaion/Chant	Sport

 label define motif 1 "Absence non justifiée" 2 "Enfant/famille en voyage" 3 "Décès dans la famille/communauté" 4 "Raisons familliales" 5 "Maladie de l'enfant" 6 "Mariage de l'élève" 7 "Décès de l'élève" 8 "Grosse de l'élève" 9 "Accouchement de l'élève" 10 "Activités d'orpaillage" 11 "Stigmatisation" 12 "Maladie de l'enfant" 13 "Délinquance juvénile" 14 "Manque de scolarité" 15 "Autres raisons"
 label val motif motif
 
 
*lab def matiere_id1 1 "Expression Orale"	2 "Lecture" 	3 "Ecriture"	4 "Copie"	5 "Dictée"	6 "Calcul"	7 "Dessin"	8 "Récitation/Chant"
*lab val matiere_id1 matiere_id1

gen matier1 = matiere_id1
*expression orale 
replace matier1= 1 if matiere_id1==1

*lecture 
replace matier1= 2 if matiere_id1==2
replace matier1= 2 if matiere_id1==9
replace matier1= 2 if matiere_id1==32

replace matier1= 3 if matiere_id1==3 //ecriture
replace matier1= 4 if matiere_id1==4 //copie 

*dictéé
replace matier1= 5 if matiere_id1==5
replace matier1= 5 if matiere_id1==15
replace matier1= 5 if matiere_id1==24

replace matier1= 6 if matiere_id1==6 //calcul

*dessin  
replace matier1= 7 if matiere_id1==7
replace matier1= 7 if matiere_id1==21
replace matier1= 7 if matiere_id1==31

*recitation/chant
replace matier1= 8 if matiere_id1==8
replace matier1= 8 if matiere_id1==22
replace matier1= 8 if matiere_id1==33

replace matier1= 9 if matiere_id1==10 //grammaire
replace matier1= 10 if matiere_id1==11 //vocabulaire 
replace matier1= 11 if matiere_id1==12 //othographe 
replace matier1= 12 if matiere_id1==13 //conjuguaison 
replace matier1= 13 if matiere_id1==14 //expression écrite

**Opération
replace matier1= 14 if matiere_id1==16 
replace matier1= 14 if matiere_id1==29 

**problème
replace matier1= 15 if matiere_id1==17 
replace matier1= 15 if matiere_id1==30  
 
replace matier1= 16 if matiere_id1==18 //Exercices d'observation 
replace matier1= 17 if matiere_id1==19 //Histoire  
replace matier1= 18 if matiere_id1==20 //géographie  
replace matier1= 19 if matiere_id1==23 //Redaction  
replace matier1= 20 if matiere_id1==25 //Etude de texte  
replace matier1= 21 if matiere_id1==26 //Presentation  
replace matier1= 22 if matiere_id1==27 //Science  
replace matier1= 23 if matiere_id1==28 //Histoire-Géographie  
replace matier1= 24 if matiere_id1==34 //Sport  

label def matier1 1 "Expression Orale" 2 "Lecture" 3 "Ecriture" 4 "Copie" 5 "Dictée" 6 "Calcul" 7 "Dessin" 8 "Récitation/Chant" 9 "Grammaire" 10 "Vocabulaire" 11 "Orthographe" 12 "Conjugaison" 13 "Expression Ecrite" 14 "Opérations" 15 "Problème" 16 "Exercices d’Observation" 17 "Histoire" 18 "Géographie" 19 "Rédaction" 20 "Etude de Texte" 21 "Présentation" 22 "Sciences" 23 "Histoire-Géographie" 24 "Sport" 
lab val matier1 matier1

ta matier1
ta matiere_id1

*****
gen matier2 = matiere_id2
*expression orale 
replace matier2= 1 if matiere_id2==1

*lecture 
replace matier2= 2 if matiere_id2==2
replace matier2= 2 if matiere_id2==9
replace matier2= 2 if matiere_id2==32

replace matier2= 3 if matiere_id2==3 //ecriture
replace matier2= 4 if matiere_id2==4 //copie 

*dictéé
replace matier2= 5 if matiere_id2==5
replace matier2= 5 if matiere_id2==15
replace matier2= 5 if matiere_id2==24

replace matier2= 6 if matiere_id2==6 //calcul

*dessin  
replace matier2= 7 if matiere_id2==7
replace matier2= 7 if matiere_id2==21
replace matier2= 7 if matiere_id2==31

*recitation/chant
replace matier2= 8 if matiere_id2==8
replace matier2= 8 if matiere_id2==22
replace matier2= 8 if matiere_id2==33

replace matier2= 9 if matiere_id2==10 //grammaire
replace matier2= 10 if matiere_id2==11 //vocabulaire 
replace matier2= 11 if matiere_id2==12 //othographe 
replace matier2= 12 if matiere_id2==13 //conjuguaison 
replace matier2= 13 if matiere_id2==14 //expression écrite

**Opération
replace matier2= 14 if matiere_id2==16 
replace matier2= 14 if matiere_id2==29 

**problème
replace matier2= 15 if matiere_id2==17 
replace matier2= 15 if matiere_id2==30  
 
replace matier2= 16 if matiere_id2==18 //Exercices d'observation 
replace matier2= 17 if matiere_id2==19 //Histoire  
replace matier2= 18 if matiere_id2==20 //géographie  
replace matier2= 19 if matiere_id2==23 //Redaction  
replace matier2= 20 if matiere_id2==25 //Etude de texte  
replace matier2= 21 if matiere_id2==26 //Presentation  
replace matier2= 22 if matiere_id2==27 //Science  
replace matier2= 23 if matiere_id2==28 //Histoire-Géographie  
replace matier2= 24 if matiere_id2==34 //Sport  

label def matier2 1 "Expression Orale" 2 "Lecture" 3 "Ecriture" 4 "Copie" 5 "Dictée" 6 "Calcul" 7 "Dessin" 8 "Récitation/Chant" 9 "Grammaire" 10 "Vocabulaire" 11 "Orthographe" 12 "Conjugaison" 13 "Expression Ecrite" 14 "Opérations" 15 "Problème" 16 "Exercices d’Observation" 17 "Histoire" 18 "Géographie" 19 "Rédaction" 20 "Etude de Texte" 21 "Présentation" 22 "Sciences" 23 "Histoire-Géographie" 24 "Sport" 
lab val matier2 matier2

ta matier2
ta matiere_id2


****
gen matier3 = matiere_id3
*expression orale 
replace matier3= 1 if matiere_id3==1

*lecture 
replace matier3= 2 if matiere_id3==2
replace matier3= 2 if matiere_id3==9
replace matier3= 2 if matiere_id3==32

replace matier3= 3 if matiere_id3==3 //ecriture
replace matier3= 4 if matiere_id3==4 //copie 

*dictéé
replace matier3= 5 if matiere_id3==5
replace matier3= 5 if matiere_id3==15
replace matier3= 5 if matiere_id3==24

replace matier3= 6 if matiere_id3==6 //calcul

*dessin  
replace matier3= 7 if matiere_id3==7
replace matier3= 7 if matiere_id3==21
replace matier3= 7 if matiere_id3==31

*recitation/chant
replace matier3= 8 if matiere_id3==8
replace matier3= 8 if matiere_id3==22
replace matier3= 8 if matiere_id3==33

replace matier3= 9 if matiere_id3==10 //grammaire
replace matier3= 10 if matiere_id3==11 //vocabulaire 
replace matier3= 11 if matiere_id3==12 //othographe 
replace matier3= 12 if matiere_id3==13 //conjuguaison 
replace matier3= 13 if matiere_id3==14 //expression écrite

**Opération
replace matier3= 14 if matiere_id3==16 
replace matier3= 14 if matiere_id3==29 

**problème
replace matier3= 15 if matiere_id3==17 
replace matier3= 15 if matiere_id3==30  
 
replace matier3= 16 if matiere_id3==18 //Exercices d'observation 
replace matier3= 17 if matiere_id3==19 //Histoire  
replace matier3= 18 if matiere_id3==20 //géographie  
replace matier3= 19 if matiere_id3==23 //Redaction  
replace matier3= 20 if matiere_id3==25 //Etude de texte  
replace matier3= 21 if matiere_id3==26 //Presentation  
replace matier3= 22 if matiere_id3==27 //Science  
replace matier3= 23 if matiere_id3==28 //Histoire-Géographie  
replace matier3= 24 if matiere_id3==34 //Sport  

label def matier3 1 "Expression Orale" 2 "Lecture" 3 "Ecriture" 4 "Copie" 5 "Dictée" 6 "Calcul" 7 "Dessin" 8 "Récitation/Chant" 9 "Grammaire" 10 "Vocabulaire" 11 "Orthographe" 12 "Conjugaison" 13 "Expression Ecrite" 14 "Opérations" 15 "Problème" 16 "Exercices d’Observation" 17 "Histoire" 18 "Géographie" 19 "Rédaction" 20 "Etude de Texte" 21 "Présentation" 22 "Sciences" 23 "Histoire-Géographie" 24 "Sport" 
lab val matier3 matier3

ta matier3
ta matiere_id3

br matier1 matiere_id1 matier2 matiere_id2 matier3 matiere_id3 if matiere_id1!=.

list matier1 matiere_id1 matier2 matiere_id2 matier3 matiere_id3 if matiere_id1==matiere_id2 & (matiere_id2!=.)