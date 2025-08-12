
*** TRAITEMENT DE la base etablissement primaire Bingo

cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_22102024\BINGO23102024"

****Importation des identifaints etablissement 

import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_22102024\BINGO23102024\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-10-23-16-20-19.xlsx", sheet("Questionnaire Projet KIX-SEE...") firstrow clear 

br
save base_id_etabliss, replace


rename (_uuid Nom_Ecole S0Q5 S0Q7)(id ecole_nom	ecole_code	ecole_annee_ouverture)

rename (S0Q13 S0Q14 S0Q15 S0PQ2) (ecole_statut	ecole_situation_admin	ecole_ref_arrete_ouverture	ecole_type)

rename (S0Q16 S0Q6 S0Q1 S0Q2 S0Q3 S0PQ1 S0Q4) (ecole_mode_recrutement	ecole_milieu ecole_region ecole_province	ecole_commune	ecole_ceb	ecole_secteur_village)

gen ecole_cycle=1
gen annee_id =2024

rename (S0Q11 S0Q9 ecole_type) (ecole_boite_postal	ecole_logo 	ecole_type_enseignement)

keep id ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom ecole_code	ecole_annee_ouverture ecole_statut	ecole_situation_admin	ecole_ref_arrete_ouverture	ecole_type ecole_mode_recrutement	ecole_milieu ecole_region ecole_province	ecole_commune	ecole_ceb	ecole_secteur_village ecole_boite_postal	ecole_logo 	ecole_type_enseignement ecole_cycle annee_id

save base_plateform, replace

*******************************fusion base plate form

cd "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_22102024\BINGO23102024"

use base_plateform, clear 
merge 1:1 ID_Region ID_Province ID_Commune ID_ceb ID_Village ecole_nom	ecole_code using base_plateform22




***inmportation de utilisation 
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_21102024\Bingo2110\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-10-21-14-02-51.xlsx", sheet("Utilise") firstrow clear

br
rename _submission__uuid _uuid
save base_utilisation, replace

************importation de base tableau util
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_21102024\Bingo2110\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-10-21-14-02-51.xlsx", sheet("TableauSU") firstrow clear

br
rename _submission__uuid _uuid
save base_tableau_Util, replace

***********Importation de base Magasins
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_21102024\Bingo2110\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-10-21-14-02-51.xlsx", sheet("Magasins") firstrow clear

br 
rename _submission__uuid _uuid
save base_magasin, replace

************** importation base logement 
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_21102024\Bingo2110\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-10-21-14-02-51.xlsx", sheet("Logements") firstrow clear

br 
rename _submission__uuid _uuid
save base_logement, replace 

*****************Importation de la Cuisines
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_21102024\Bingo2110\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-10-21-14-02-51.xlsx", sheet("Cuisines") firstrow clear

br 
rename _submission__uuid _uuid
save base_cuisine, replace

*******************importation de la base Latrines
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_21102024\Bingo2110\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-10-21-14-02-51.xlsx", sheet("Latrines") firstrow clear

br 
rename _submission__uuid _uuid
save base_latrines, replace

*******importation base B_admin
import excel "C:\Users\hp\Desktop\Projet KIX SEEDS\Donnée\Base_KIX_21102024\Bingo2110\Questionnaire_Projet_KIX-SEEDS_pour_lécole_primaire-ETABLISSEMENT_-_latest_version_-_False_-_2024-10-21-14-02-51.xlsx", sheet("B_admin") firstrow clear

br 
rename _submission__uuid _uuid
save base_B_admin, replace

********fusion
use base_id_etabliss, clear
merge 1:m _uuid using base_utilisation 
drop _merge 
save base1, replace 

use base_id_etabliss, clear
merge 1:m _uuid using base_tableau_Util
save base2, replace
drop _merge 

use base_id_etabliss, clear 
merge 1:m _uuid using base_magasin
save base3, replace
drop _merge 


****************************************************
use base_id_etabliss, clear 
merge 1:m _uuid using base_cuisine
save base4, replace
drop _merge 
*br


use base_id_etabliss, clear 
merge 1:m _uuid using base_B_admin
drop _merge 

use base_B_admin, clear 
*br
merge 1:m _uuid using base1


