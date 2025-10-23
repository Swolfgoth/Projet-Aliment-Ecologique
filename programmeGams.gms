Programme GAMS  
 
* Logiciel de formulation 4.0 thomas Plantevin  
* Ce logiciel a pour but de rechercher la formule ainsi que la séquence  
* alimentaire maximisant la marge brute ainsi que la diminution des GES.  
 
 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
XXXXXX*  
*                                                  Importation des données depuis excel et création des Sets                                            
* 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
XXXXXX*  
 
 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
*                                                                   Initialisation des matières premières  
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
 
Sets MP ensemble des matières possible  
/ Ble  
  Mais "maïs ouest"  
  Orge  
  Triticale  
  SonBle "Son de blé tendre"  
  Pois 
  TourteauColza  
  TourteauSoja48 "Tourteau de soja du Brésil"  
  HuileColza  
  GraineSojaEx "graine de soja extrudée du Brésil"  
  Lysine "L -Lysine HCL"  
  Threo "L -threonine"  
  Methio "DL -methionine"  
  Trypto "L -tryptophane"  
  Valine  
  Phytase  
  PhosMono "Phosphate Monocalcique"  
  Sel 
  CarboCal "Carbonate de calcium"  
  COV /  
 
 
Sets MPc ensemble des caractéristiques des MP  
/ MS "Matière sèche en g/kg"  
  MAT "Matière azotée Totale en g/kg"  
  MADc  
  CB "Cellulose Brute en g/kg"  
  MM 
  Na "teneur en Na en g/kg"  
  Cl "teneur en Cl en g/kg"  
  K  "teneur en K en g/kg"  
  BE 
  MG 
  MGD  
  MO 
  MODc  
  ResDc  
  NDF "teneur en fibre NDF en g/kg"  
  ADF "teneur en fibre ADF en g/kg"  
  ADL "teneur en fibre ADL en g/kg"  
  AMI  
  SUC  
  EB "Energie brute en Kcal/kg"  
  Ca "teneur en Ca en g/kg"  
  P  "teneur en P en g/kg"  
  Pdigg "teneur en P digestible (granulé) en g/kg"  
  Pdigf "teneur en P digestible(farine) en g/kg"  
  Zn     "teneur en Zn en mg/kg"  
  Cu     "teneur en Cu en mg/kg"  
  EDc 
  EMc  
  ENc 
  LYSd  
  THRd  
  METd  
  CYSd  
  TRPd  
  ILEd  
  VALd  
  LEUd  
  PHEd  
  TYRd  
  HISd  
  ARGd /  
 
Parameters PrixMP(MP) prix des différentes matières premières en € par Tonne  
$libinclude xlimport PrixMP logiciel \Formulation6.xlsx MP!D38:W39  
Display PrixMP  
 
Parameters CaraMP(MP,MPc) tableau donnant les matières premières et leurs caractéristiques  
$libinclude xlimport CaraMP logiciel \Formulation6.xlsx MP!B4:AQ24  
Display CaraMP  
 
 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
*                                                 Construction des contraintes de la formulation  
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
 
*initialisation  
 
Sets AliNum numéro de la formule crée /1*10/  
alias (Alinum,alinum2)  
set Alinummoins10(alinum)/1*9/  
 
Set MPcAA(MPc) sous -ensemble de MPc contenant uniquement les caractéristiques liées à la lysine  
/ THRd  
  METd  
  CYSd  
  TRPd  
  ILEd  
  VALd  
  LEUd  
  PHEd  
  TYRd  
  HISd  
  ARGd /  
 
Set MPcHorsAA(MPc)  sous -ensemble de MPc contenant uniquement les caractéristiques non liées aux 
AA 
/ MS "Matière sèche en g/kg"  
  MAT "Matière azotée Totale en g/kg"  
  MADc  
  CB "Cellulose Brute en g/kg"  
  MM 
  Na "teneur en Na en g/kg"  
  Cl "teneur en Cl en g/kg"  
  K  "teneur en K en g/kg"  
  BE 
  MG 
  MGD  
  MO 
  MODc  
  ResDc  
  NDF "teneur en fibre NDF en g/kg"  
  ADF "teneur en fibre ADF en g/kg"  
  ADL "teneur en fibre ADL en g/kg"  
  AMI  
  SUC  
  EB "Energie brute en Kcal/kg"  
  Ca "teneur en Ca en g/kg"  
  P  "teneur en P en g/kg"  
  Pdigg "teneur en P digestible(granulé) en g/kg"  
  Pdigf "teneur en P digestible(farine) en g/kg"  
  Zn     "teneur en Zn en mg/kg"  
  Cu     "teneur en Cu en mg/kg"  
  EDc 
  EMc  
  ENc /  
 
 
*création des contraintes minimales  
 
Parameters Contmini(MPcHorsAA) contraintes minimales sur les caratéristiques non liées aux AA des 
aliments formulés  
$libinclude xlimport Contmini logiciel \Formulation6.xlsx Contrainte!A7:AC8  
Display Contmini  
 
Parameters ContminiMP(MP) contraintes minimales sur les matières premières des aliments formulés  
$libinclude xlimport ContminiMP logiciel \Formulation6.xlsx Contrainte!B21:U22  
Display ContminiMP  
 
*création des contraintes maximales  
 
Parameters Contmaxi(MPcHorsAA) contraintes maximales sur les caratéristiques  non liées aux AA des 
aliments formulés  
$libinclude xlimport Contmaxi logiciel \Formulation6.xlsx Contrainte!A13:AC14  
Display Contmaxi  
 
Parameters ContmaxiMP(MP) contraintes maximales sur les matières premières des aliments formulés  
$libinclude xlimport ContmaxiMP logiciel \Formulation6.xlsx Contrainte!B27:U28  
Display ContmaxiMP  
 
 
* Création du tableau de convertion des besoins en AA à partir de ceux en lysine  
 
Parameters TableConvAA(MPcAA) tableau de convertion des besoins en AA à partir de ceux en lysine  
$libinclude xlimport TableconvAA logiciel \Formulation6.xlsx Contrainte!B41:L42  
display TableConvAA  
 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
*                                              Importation des éléments influençant la marge brute  
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
 
*1)Le plan d'alimentation choisi  
 
Scalar NbAlimMax Nombre d'aliment maximum voulu par l'utilisateur  
$libinclude xlimport NbAlimMax logiciel \Formulation6.xlsx Cout!G8 dim=0  
Display NbAlimMax  
 
*2)Les soins apportés aux porcs  
Scalar CoutSoin Cout d'élevage d'un porc charcutier hors alimentation en € par kg  
$libinclude xlimport CoutSoin logiciel \Formulation6.xlsx Cout!G11 dim=0  
Display CoutSoin  
 
*3)le nombre de porc produit  
 
Scalar NbPorc nombre de porc engraissé en une année  
$libinclude xlimport NbPorc logiciel \Formulation6.xlsx Cout!G13 dim=0  
Display NbPorc  
 
*4)Le poids du porcelet en début d'engraissement  
 
Scalar PdsPorcelet Poids du porcelet en début d'engraissement  
$libinclude xlimport PdsPorcelet logiciel \Formulation6.xlsx Animal!F6 dim=0  
Display PdsPorcelet  
 
*5)le prix d'achat du porc en fin de post -sevrage  
 
Scalar PrixAchat prix d'achat du porc en fin de post -sevrageen € par kg  
$libinclude xlimport PrixAchat logiciel \Formulation6.xlsx Cout!G15 dim=0  
Display PrixAchat  
 
*6)Le poids de vente du porc en fin d'engraissement  
 
Scalar PdsPorc poids de vente du porc en fin d'engraissement  
$libinclude xlimport PdsPorc logiciel \Formulation6.xlsx Animal!F8 dim=0  
Display PdsPorc  
 
Scalar PVVPorc poids vif vide de vente du porc en fin d'engraissement  
$libinclude xlimport PVVPorc logiciel \Formulation6.xlsx Animal!F9 dim=0  
Display PVVPorc  
 
 
*7) Le prix de vente du porc en fin d'engraissement  
 
Scalar PrixVentePorcbase prix de base de vente du porc en fin d'engraissement en € par kg  
$libinclude xlimport PrixVentePorcbase logiciel \Formulation6.xlsx Cout!G17 dim=0  
Display PrixVentePorcbase  
 
Set Poids gamme inférieur du Poids à chaud 
/45,70,75,80,85,97,'102.1','103.1','104.1','105.1','106.1','107.1','108.1','109.1','110.1'/  
Set TMP gamme du TMP /50,51,52,53,54,55,56,57,58,59,60,61,62,63,64/  
 
parameters ValeurPoidsmin(Poids);  
ValeurPoidsmin(Poids)=Poids.val;  
Display ValeurPoidsmin;  
 
parameters ValeurPoidsmax(Poids);  
ValeurPoidsmax('45')=69.9;  
ValeurPoidsmax('70')=74.9;  
ValeurPoidsmax('75')=79.9;  
ValeurPoidsmax('80')=84.9;  
ValeurPoidsmax('85')=97;  
ValeurPoidsmax('97')=102;  
ValeurPoidsmax('102.1')=103;  
ValeurPoidsmax('103.1')=104;  
ValeurPoidsmax('105.1')=106;  
ValeurPoidsmax('107.1')=108;  
ValeurPoidsmax('109.1')=110;  
ValeurPoidsmax('110.1')=120;  
display ValeurPoidsmax  
 
parameters ValeurTMP(TMP);  
ValeurTMP(TMP)=TMP.val;  
Display ValeurTMP;  
 
* coefficiant de la courbe du TMP  
 
Scalar X6TMP valeur du coefficiant en X^6 du TMP  
$libinclude xlimport X6TMP logiciel \matriceprix.xlsx MAT!U21 dim=0  
display X6TMP  
 
Scalar X5TMP valeur du coefficiant en X^5 du TMP  
$libinclude xlimport X5TMP logiciel \matriceprix.xlsx MAT!U22 dim=0  
display X5TMP  
 
Scalar X4TMP valeur du coefficiant en X^4 du TMP  
$libinclude xlimport X4TMP logiciel \matriceprix.xlsx MAT!U23 dim=0  
display X4TMP  
 
Scalar X3TMP valeur du coefficiant en X^3 du TMP  
$libinclude xlimport X3TMP logiciel \matriceprix.xlsx MAT!U24 dim=0  
display X3TMP  
 
Scalar X2TMP valeur du coefficiant en X^2 du TMP  
$libinclude xlimport X2TMP logiciel \matriceprix.xlsx MAT!U25 dim=0  
display X2TMP  
 
Scalar XTMP valeur du coefficiant en X du TMP  
$libinclude xlimport XTMP logiciel \matriceprix.xlsx MAT!U26 dim=0  
display XTMP  
 
Scalar cstTMP valeur de la constante de la courbe du TMP  
$libinclude xlimport CstTMP logiciel \matriceprix.xlsx MAT!U27 dim=0  
display CstTMP  
 
parameters plusvalueTMP(TMP)  
$libinclude xlimport plusvalueTMP logiciel \matriceprix.xlsx MAT!B22:P23  
Display plusvalueTMP  
 
scalar TVM100  
$libinclude xlimport TVM100 logiciel \Formulation6.xlsx paramètre!G37 dim=0  
Display TVM100  
 
parameters plusvaluePoids(Poids)  
$libinclude xlimport plusvaluePoids logiciel \matriceprix.xlsx MAT!B26:P27  
Display plusvaluePoids  
 
*8)le coût de la main d'oeuvre et de l'occupation du batiment  
 
Scalar Tachefixe Quantité de travail de la main d'œuvre pour les tâches fixes ( en heure par porc)  
$libinclude xlimport tachefixe logiciel \Formulation6.xlsx Cout!G19 dim=0  
Display TacheFixe  
 
Scalar Tachequotidienne Quantité de travail de la main d'œuvre pour les tâches quotidiennes (en heure par 
jour par porc)  
$libinclude xlimport Tachequotidienne logiciel \Formulation6.xlsx Cout!G21 dim=0  
Display Tachequotidienne  
 
Scalar CoutHoraire Coût horaire de la main d'œuvre  
$libinclude xlimport CoutHoraire logiciel \Formulation6.xlsx Cout!G23 dim=0  
Display CoutHoraire  
 
*9) la couverture des besoins  
 
Scalar CouvBesoinMini couverture minimale des besoins autorisés  
$libinclude xlimport CouvBesoinMini logiciel \Formulation6.xlsx Cout!L8 dim=0  
Display CouvBesoinMini  
 
Scalar CouvBesoinMaxi couverture maximale des besoins autorisés  
$libinclude xlimport CouvBesoinMaxi logiciel \Formulation6.xlsx Cout!L9 dim=0  
Display CouvBesoinMaxi  
 
*10) le rendement carcasse  
Scalar RendementCarcasse Rendement carcasse de l'animal  
$libinclude xlimport RendementCarcasse logiciel \Formulation6.xlsx Animal!K8 dim=0  
Display RendementCarcasse  
 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
*                                           Importation des entrées permettant le calcul des impacts  
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
 
Sets Rejet  type de rejet finaux  
/NH3  
 N2O  
 N2 
 CH4  
 NO3  
 PO4 
 Cu 
 Zn 
P2O5  
N_fertilisant /  
 
* 1) L'azote  
Scalar QuNdansPorcelet quantité d'azote en Kg contenue dans un porcelet en début d'engraissement  
$libinclude xlimport QuNdansPorcelet logiciel \Formulation6.xlsx Rejet!F5 dim=0  
display QuNdansPorcelet  
 
Scalar QuNdansPorc quantité d'azote en Kg contenue dans un porc en fin d'engraissement  
$libinclude xlimport QuNdansPorc logiciel \Formulation6.xlsx Rejet!F8 dim=0  
display QuNdansPorc  
 
Sets RejetN Sous ensemble des rejets finaux ayant uniquement ceux azotés  
/NH3  
 N2O  
 N2 
 NO3  
 / 
Alias (RejetN,RejetNp)  
 
Sets RejetNsansNO3(RejetN) Sous ensemble des rejets finaux ayant uniquement ceux azotés  
/NH3  
 N2O  
 N2 
 / 
 
Sets TypeLogement Type de logement des porcs  
/Caillebotis_Integral  
 Caillebotis_Partiel  
 Litiere_Profonde  
 Exterieur/  
 
Parameters EmiHous(RejetN,TypeLogement) tableau donnant les facteurs d'émission au logement  
$libinclude xlimport EmiHous logiciel \Formulation6.xlsx Rejet!O7:S11  
display Emihous  
 
Parameters Emistock(RejetN,TypeLogement) tableau donnant les facteurs d'émission au stockage  
$libinclude xlimport Emistock logiciel \Formulation6.xlsx Rejet!O14:S18  
display Emistock  
 
Parameters Emiepand(RejetN,TypeLogement) tableau donnant les facteurs d'émission à l'épandage  
$libinclude xlimport Emiepand logiciel \Formulation6.xlsx Rejet!O22:S26  
display Emiepand  
 
Parameters Proplogement(TypeLogement) tableau donnant les proportions de porcs vivant dans chaque 
type de logement  
$libinclude xlimport Proplogement logiciel \Formulation6.xlsx Rejet!O3:S4  
display Proplogement  
 
* 2) Le Phosphore  
 
Scalar QuPdansPorcelet quantité de phosphore en Kg contenue dans un porcelet en début d'engraissement  
$libinclude xlimport QuPdansPorcelet logiciel \Formulation6.xlsx Rejet!F12 dim=0  
display QuPdansPorcelet  
 
Scalar QuPdansPorc quantité de phosphore en Kg contenue dans un porc en fin d'engraissement  
$libinclude xlimport QuPdansPorc logiciel \Formulation6.xlsx Rejet!F15 dim=0  
display QuPdansPorc  
 
Scalar EmiPdehors facteur de transformation du P du PO4 à l'exterieur  
$libinclude xlimport EmiPdehors logiciel \Formulation6.xlsx Rejet!AB17 dim=0  
Display EmiPdehors  
 
*3)Le cuivre  
 
Scalar QuCudansPorcelet quantité de cuivre en Kg contenue dans un porcelet en début d'engraissement  
$libinclude xlimport QuCudansPorcelet logiciel \Formulation6.xlsx Rejet!F19 dim=0  
display QuCudansPorcelet  
 
Scalar QuCudansPorc quantité de cuivre en Kg contenue dans un porc en fin d'engraissement  
$libinclude xlimport QuCudansPorc logiciel \Formulation6.xlsx Rejet!F22 dim=0  
display QuCudansPorc  
 
*4) Le zinc  
 
Scalar QuZndansPorcelet quantité de zinc en Kg contenue dans un porcelet en début d'engraissement  
$libinclude xlimport QuZndansPorcelet logiciel \Formulation6.xlsx Rejet!F26 dim=0  
display QuZndansPorcelet  
 
Scalar QuZndansPorc quantité de Zinc en Kg contenue dans un porc en fin d'engraissement  
$libinclude xlimport QuZndansPorc logiciel \Formulation6.xlsx Rejet!F29 dim=0  
display QuZndansPorc  
 
*5) Le méthane  
 
Scalar PropLisier Proportion de lisier par rapport au fumier en %  
$libinclude xlimport PropLisier logiciel \Formulation6.xlsx Rejet!X4 dim=0  
display Proplisier  
 
Scalar CapMaxConvCH4 capacité maximal de convertion du CH4 (B0) en  m^3 de CH4 par kg de VS  
$libinclude xlimport CapMaxConvCH4 logiciel \Formulation6.xlsx Rejet!Y9 dim=0  
display CapMaxConvCH4  
 
Scalar MCFlisier Facteur de convertion en méthane du lisier  
$libinclude xlimport MCFlisier logiciel \Formulation6.xlsx Rejet!Y10 dim=0  
display MCFlisier  
 
Scalar MCFfumier Facteur de convertion en méthane du fumier  
$libinclude xlimport MCFfumier logiciel \Formulation6.xlsx Rejet!Y11 dim=0  
display MCFfumier  
 
*6) Les tables des impacts  
 
Sets TypeImpactLCA intitulé des différents impacts présent dans les analyses de cycle de vie  
/GES  
 Eutrophisation  
 Acidification  
 Energie  
 Ecotoxicite  
 Surface/  
 
Parameters tablerejet(Rejet,TypeImpactLCA) Tableau donnant les impacts à partir des quantités des rejets 
finaux  
$libinclude xlimport Tablerejet logiciel \Formulation6.xlsx LCA!K5:Q15  
display Tablerejet  
 
Parameters LCAMP(MP,TypeImpactLCA) Tableau donnant les impacts associés à la fabrication d'un kilo 
de matière première  
$libinclude xlimport LCAMP logiciel \Formulation6.xlsx LCA!K19:Q39  
Display LCAMP  
 
Parameters LCAindepAlim(TypeImpactLCA) Tableau donnant les impacts indépendants de 
l'alimentation (Energie d'épandage \electricité au logement \surface pour les porc)  
$libinclude xlimport LCAindepAlim logiciel \Formulation6.xlsx LCA!X11:AC12  
Display LCAindepAlim  
 
Parameters LCAcreaAlim(TypeImpactLCA) Tableau donnant les impacts associés à la fabrication d'un 
kilo d'aliment  
$libinclude xlimport LCAcreaAlim logiciel \Formulation6.xlsx LCA!X26:AC27  
Display LCAcreaAlim  
 
Parameters LCATransAlim(TypeImpactLCA) Tableau donnant les impacts associés au transport d'un kilo 
d'aliment  
$libinclude xlimport LCATransAlim logiciel \Formulation6.xlsx LCA!X16:AC17  
Display LCATransAlim  
 
Parameters LCANaissagePS(TypeImpactLCA) Tableau donnant les impacts associés à la période de 
naissage et post -sevrage  
$libinclude xlimport LCANaissagePS logiciel \Formulation6.xlsx LCA!L65:Q66  
Display LCANaissagePS  
 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
*                                                   Importation du profil de la population                                                               
* 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
 
*1) la courbe des besoins en lysine en fonction du poids vif  
 
scalar BesLysX3 Coefficiant en X^3 de la courbe de besoin en lysine de la population  
$libinclude xlimport BesLysX3 logiciel \Formulation6.xlsx Animal!E14 dim=0  
Display BesLysX3  
 
scalar BesLysX2 Coefficiant en X^2 de la courbe de besoin en lysine de la population  
$libinclude xlimport BesLysX2 logiciel \Formulation6.xlsx Animal!E15 dim=0  
Display BesLysX2  
 
scalar BesLysX Coefficiant en X de la courbe de besoin en lysine de la population  
$libinclude xlimport BesLysX logiciel \Formulation6.xlsx Animal!E16 dim=0  
Display BesLysX  
 
scalar BesLysCst Valeur de la constance de la courbe de besoin en lysine de la population  
$libinclude xlimport BesLysCst logiciel \Formulation6.xlsx Animal!E17 dim=0  
Display BesLysCst  
 
*2) la courbe de la quantité d aliment ingérée en fonction du poids vif  
 
scalar QuIngX2 Coefficiant en X^2 de la courbe de la quantité d aliment ingérée en fonction du poids vif  
$libinclude xlimport QuIngX2 logiciel \Formulation6.xlsx Animal!E31 dim=0  
Display QuIngX2  
 
scalar QuIngX Coefficiant en X de la courbe de la quantité d aliment ingérée en fonction du poids vif  
$libinclude xlimport QuIngX logiciel \Formulation6.xlsx Animal!E32 dim=0  
Display QuIngX  
 
*3) la courbe de durée d'engraissement en fonction du poids vif  
 
scalar DureeX3 Coefficiant en X^3 de la courbe de la durée d'engraissement en fonction du poids vif  
$libinclude xlimport DureeX3 logiciel \Formulation6.xlsx Animal!E50 dim=0  
Display DureeX3  
 
scalar DureeX2 Coefficiant en X^2 de la courbe de la durée d'engraissement en fonction du poids vif  
$libinclude xlimport DureeX2 logiciel \Formulation6.xlsx Animal!E51 dim=0  
Display DureeX2  
 
scalar DureeX Coefficiant en X de la courbe de la durée d'engraissement en fonction du poids vif  
$libinclude xlimport DureeX logiciel \Formulation6.xlsx Animal!E52 dim=0  
Display DureeX  
 
*4) la courbe de quantité de protéine dans le porc  
 
scalar ProtA Coefficiant A de la courbe de quantité de protéine dans le porc  
$libinclude xlimport ProtA logiciel \Formulation6.xlsx Animal!E69 dim=0  
Display ProtA  
 
scalar ProtB Coefficiant B de la courbe de quantité de protéine dans le porc  
$libinclude xlimport ProtB logiciel \Formulation6.xlsx Animal!E70 dim=0  
Display ProtB  
 
*5) la courbe de quantité de lipide dans le porc  
 
scalar LipA Coefficiant A de la courbe de quantité de lipide dans le porc  
$libinclude xlimport LipA logiciel \Formulation6.xlsx Animal!E87 dim=0  
Display LipA  
 
scalar LipB Coefficiant B de la courbe de quantité de lipide dans le porc  
$libinclude xlimport lipB logiciel \Formulation6.xlsx Animal!E88 dim=0  
Display lipB  
 
*6) la courbe de réponse de la prise alimentaire suite à une modification de la couverture alimentaire  
 
scalar QuDeltaIngA Coefficiant a de la courbe de variation de la quantité d aliment ingérée en fonction de 
la couverture des besoins  
$libinclude xlimport QuDeltaIngA logiciel \Formulation6.xlsx Animal!V31 dim=0  
Display QuDeltaIngA  
 
scalar QuDeltaIngB Coefficiant b de la courbe de variation de la quantité d aliment ingérée en fonction de 
la couverture des besoins  
$libinclude xlimport QuDeltaIngB logiciel \Formulation6.xlsx Animal!V32 dim=0  
Display QuDeltaIngB  
 
scalar QuDeltaIngC Coefficiant c de la courbe de variation de la quantité d aliment ingérée en fonction de 
la couverture des besoins  
$libinclude xlimport QuDeltaIngC logiciel \Formulation6.xlsx Animal!V33 dim=0  
Display QuDeltaIngC  
 
scalar QuDeltaIngD Coefficiant d de la courbe de variation de la quantité d aliment ingérée en fonction de 
la couverture des besoins  
$libinclude xlimport QuDeltaIngD logiciel \Formulation6.xlsx Animal!V34 dim=0  
Display QuDeltaIngD  
 
scalar QuDeltaIngE Coefficiant E de la courbe de variation de la quantité d aliment ingérée en fonction de 
la couverture des besoins  
$libinclude xlimport QuDeltaIngE logiciel \Formulation6.xlsx Animal!V35 dim=0  
Display QuDeltaIngE  
 
scalar QuDeltaIngX2 Coefficiant en X2 de la courbe de variation de la quantité d aliment ingérée en 
fonction de la couverture des besoins  
$libinclude xlimport QuDeltaIngX2 logiciel \Formulation6.xlsx Animal!V36 dim=0  
Display QuDeltaIngX2  
 
scalar QuDeltaIngX1 Coefficiant en X1 de la courbe de variation de la quantité d aliment ingérée en 
fonction de la couverture des besoins  
$libinclude xlimport QuDeltaIngX1 logiciel \Formulation6.xlsx Animal!V37 dim=0  
Display QuDeltaIngX1  
 
scalar QuDeltaIngX0 Coefficiant en X0 de la courbe de variation de la quantité d aliment ingérée en 
fonction de la couverture des besoins  
$libinclude xlimport QuDeltaIngX0 logiciel \Formulation6.xlsx Animal!V38 dim=0  
Display QuDeltaIngX0  
 
*7) la courbe de réponse de la durée d'engraissement suite à une modification de la couverture alimentaire  
 
scalar DeltaDureeA Coefficiant a de la courbe de variation de la durée d'engraissement en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaDureeA logiciel \Formulation6.xlsx Animal!V50 dim=0  
Display DeltaDureeA  
 
scalar DeltaDureeB Coefficiant b de la courbe de variation de la durée d'engraissement en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaDureeB logiciel \Formulation6.xlsx Animal!V51 dim=0  
Display DeltaDureeB  
 
scalar DeltaDureeC Coefficiant c de la courbe de variation de la durée d'engraissement en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaDureeC logiciel \Formulation6.xlsx Animal!V52 dim=0  
Display DeltaDureeC  
 
scalar DeltaDureeD Coefficiant d de la courbe de variation de la durée d'engraissement en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaDureeD logiciel \Formulation6.xlsx Animal!V53 dim=0  
Display DeltaDureeD  
 
scalar DeltaDureeE Coefficiant e de la courbe de variation de la durée d'engraissement en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaDureeE logiciel \Formulation6.xlsx Animal!V54 dim=0  
Display DeltaDureeE  
 
scalar DeltaDureeF Coefficiant f de la courbe de variation de la durée d'engraissement en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaDureeF logiciel \Formulation6.xlsx Animal!V55 dim=0  
Display DeltaDureeF  
 
scalar DeltaDureeG Coefficiant g de la courbe de variation de la durée d'engraissement en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaDureeG logiciel \Formulation6.xlsx Animal!V56 dim=0  
Display DeltaDureeG  
 
 
*8) la courbe de réponse de la quantité de protéine suite à une modification de la couverture alimentaire  
 
scalar DeltaProtA Coefficiant A de la courbe de variation de la quantité de protéine en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaProtA logiciel \Formulation6.xlsx Animal!W69 dim=0  
Display DeltaProtA  
 
scalar DeltaProtB Coefficiant B de la courbe de variation de la quantité de protéine en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaProtB logiciel \Formulation6.xlsx Animal!W70 dim=0  
Display DeltaProtB  
 
scalar DeltaProtC Coefficiant C de la courbe de variation de la quantité de protéine en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaProtC logiciel \Formulation6.xlsx Animal!W71 dim=0  
Display DeltaProtC  
 
scalar DeltaProtD Coefficiant D de la courbe de variation de la quantité de protéine en fonction de la 
couverture des besoins  
$libinclude xlimport DeltaProtD logiciel \Formulation6.xlsx Animal!W72 dim=0  
Display DeltaProtD  
 
*9) la courbe de réponse de la quantité de lipide suite à une modification de la couverture alimentaire  
 
scalar DeltalipA Coefficiant A de la courbe de variation de la quantité de lipide en fonction de la 
couverture des besoins  
$libinclude xlimport DeltalipA logiciel \Formulation6.xlsx Animal!W87 dim=0  
Display DeltalipA  
 
scalar DeltalipB Coefficiant B de la courbe de variation de la quantité de lipide en fonction de la 
couverture des besoins  
$libinclude xlimport DeltalipB logiciel \Formulation6.xlsx Animal!W88 dim=0  
Display DeltalipB  
 
scalar DeltalipC Coefficiant C de la courbe de variation de la quantité de lipide en fonction de la 
couverture des besoins  
$libinclude xlimport DeltalipC logiciel \Formulation6.xlsx Animal!W89 dim=0  
Display DeltalipA  
 
scalar DeltalipD Coefficiant D de la courbe de variation de la quantité de lipide en fonction de la 
couverture des besoins  
$libinclude xlimport DeltalipD logiciel \Formulation6.xlsx Animal!W90 dim=0  
Display DeltalipD  
 
 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
*                                  Importation des coefficients de pondération de la fonction objectif  
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
 
Scalar CoefMbrute coefficient associé à la marge brute  
$libinclude xlimport CoefMbrute logiciel \Formulation6.xlsx LCA!E6 dim=0  
display CoefMbrute  
 
Scalar CoefGES coefficient associé à l'émission de gaz à effet de serre  
$libinclude xlimport CoefGES logiciel \Formulation6.xlsx LCA!E8 dim=0  
display CoefGES  
 
Scalar CoefEutro coefficient associé à l'eutrophisation  
$libinclude xlimport CoefEutro logiciel \Formulation6.xlsx LCA!E10 dim=0  
display CoefEutro  
 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
XXXXXX*  
*                                            Mise en place des variables des équations d'optimisation                                                   
* 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
XXXXXX*  
 
 
 
Variables  
 
* Création des variables de formulation  
poidsdebut(AliNum) Poids du porc au début de chaque nouvel aliment  
besoinLys(AliNum) Besoin en lysine pour chaque aliment  
CouvBesoin(AliNum) Pourcentage de couverture des besoins de chaque aliment  
BesoinAA(AliNum,MPcAA) Besoin en AA de chaque aliment  
Formule(AliNum,MP) Formule des aliments (quantités de chaque MP en kg par tonne)  
CaraFormule(AliNum,MPc) Caractéristiques des formules en Kg par tonne  
PrixForm(AliNum) Prix des formules en € par tonne  
 
* Création des variables pour le calcul de la marge brute  
 
QuAlimIngereebase(AliNum) Quantité d'aliment ingérée à chaque phase avec une couverture de 100% 
des besoins en lysine  
sommeintermediaireIng  Quantité d'aliment ingérée totale avec une couverture de 100% des besoins en 
lysine  
AlimIngereeDelta Pourcentage de la quantité  supplémentaire d'aliment  à ingérer  à cause d'une 
modification de la couverture des besoins  
Proportion(AliNum) proportion de la phase par rapport à la phase de référence  
Proportionbis proportion de la phase par rapport à la phase de référence pour la derniere phase  
ProportionDebut(AliNum) proportion entre la durée des phases réalisées et la durée de référence  
ProportionDeltaIng(AliNum) numérateur pour chaque aliment de la répartition  de la quantité  
supplémentaire d'aliment  à ingérer  à cause d'une modification de la couverture des besoins  
ProportionDeltaIngbis numérateur pour chaque aliment de la répartition  de la quantité  supplémentaire 
d'aliment  à ingérer  à cause d'une modification de la couverture des besoins pour la derniere phase  
SommePropDeltaIng dénominateur pour chaque aliment de la répartition  de la quantité  supplémentaire 
d'aliment  à ingérer  à cause d'une modification de la couverture des besoins  
QuAlimIngeree(AliNum) Quantité effective d'aliment ingérée à chaque phase  
intervallePoids(alinum) intervalle de poids de chaque phase  
IC(Alinum) Indice de consommation de chaque phase  
QuAlimIngTotal Quantité totale d'aliment ingérée  
ICglobal Indice de consommation global  
DureeEngraissementbase(AliNum) Durée d'utilisation de chaque aliment avec une couverture de 100% 
des besoins en lysine  (en jours)  
SommeintermediaireDuree Durée d'utilisation totale avec une couverture de 100% des besoins en lysine  
(en jours)  
DureeEngraissementDelta Pourcentage du nombre de jours supplémentaires d'engraissement dus une 
modification de la couverture des besoins  
ProportionDeltaDuree(AliNum) Numérateur pour chaque aliment de la répartition  de la durée 
supplémentaire à ajouter à cause d'une modification de la couverture des besoins  
SommePropDeltaDuree Dénominateyr pour chaque aliment de la répartition  de la durée supplémentaire à 
ajouter à cause d'une modification de la couverture des besoins  
DureeEngraissement(AliNum) Durée effective d'utilisation d'un aliment  
DureeEngraisTotale Durée totale de la période d'engraissement  
PrixAlim  Prix de l'aliment donnée en € par kilo  
CoutAlim Coût d'alimentation d'un porc charcutier en € par porc  
CoutMainOeuvre Coût de la main d'oeuvre en € par porc  
QuantiteProt quantité de protéines contenue dans le corps du porc au moment de l'abattage avec une 
couverture de 100% des besoins en lysine  
DeltaProt quantité de protéines à soustraire  à cause d'une modification de la couverture des besoins  
QuantiteProtTotal quantité effective de protéines contenue dans le corps du porc en fin d'engraissement  
QuantiteLip quantité de protéines contenue dans le corps du porc au moment de l'abattage avec une 
couverture de 100% des besoins en lysine  
deltaLip quantité de lipides à ajouter à cause d'une modification de la couverture des besoins  
QuantiteLipTotal quantité effective de lipides contenue dans le corps du porc en fin d'engraissement  
TMPporc TMP du porc à l'abattage  
PrixTMP  plus value dù au TMP  
prixpoidssup(poids) artefact de calcul pour calculer la plus values dù au poids  
PrixPoids   plus values dù au poids  
PrixVenteFinal prix de ventes des porcs  
MBrute Marge brute de l'atelier porc en €  
 
* Création des variables pour le calcul des émissions  
QuNingeree Quantité d'azote ingérée par les porcs en kg  
QuNrejet Quantité d'azote excrétée par les porcs en kg  
QuPingeree Quantité de phosphore ingérée par les porcs en kg  
QuPrejet Quantité de phosphore excrétée par les porcs en kg  
QuCuingeree Quantité de cuivre ingérée par les porcs en g  
QuCurejet Quantité de cuivre excrétée par les porcs en g  
QuZningeree Quantité de zinc ingérée par les porcs en g  
QuZnrejet Quantité de zinc excrétée par les porcs en g  
QuCH4Animal Quantité de méthane entérique en Kg produite par les porcs  
QuMOalimUni Quantité de matière organique de "l'aliment unique" en g par kg  
QuMSalimUni Quantité de matière seche de "l'aliment unique" en g par kg  
CoefDigMO Coefficient de digestibilité de la matière organique  
QuCH4Rejet Quantité de méthane produite par les rejets en kg  
QuRejetNhous(RejetN) Tableau donnant la quantité d'azote utilisé par chaque rejets azotés finaux au 
logement en kg  
QuRejetNstock(RejetN) Tableau donnant la quantité d'azote utilisé par chaque rejets azotés finaux au 
stockage en kg  
QuRejetNepand(RejetN) Tableau donnant la quantité d'azote utilisé par chaque rejets azotés finaux à 
l'épandage en kg  
QuRejet(rejet) Tableau donnant l'ensemble des rejets finaux  
 
*Création des variables pour le calcul des impacts  
 
LCAalim(TypeImpactLCA) Valeurs des impacts pour la création de l'alimentation  
LCAsortieUsine(TypeImpactLCA) Valeurs des impact pour la création d'un kilo d'aliment sortie usine  
LCAeffluent(TypeImpactLCA) Valeurs des impacts pour l'ensemble des effluents  
LCAtotal(TypeImpactLCA) Valeurs globales des impacts  
 
Z fonction -objectif  
 
POSITIVE VARIABLES 
MBrute,Caraformule,Formule,besoinLys,PrixForm,QuAlimIngeree,ProportionDeltaIng,QuAlimIngereeba
se,AlimIngereeDelta,DureeEngraissementDelta,ProportionDeltaDuree,poidsdebut,QuCH4Rejet,LCAsorti
eUsine,LCAalim,LCAtotal,Deltaprot,Deltalip,TMPpo rc; 
* 
* Définition des valeurs basses pour éviter de diviser par zéro  
 
QuMOalimUni.lo=1;  
QuMSalimUni.lo=1;  
QuAlimIngTotal.lo=1;  
CouvBesoin.lo(AliNum)=CouvBesoinMini;  
CouvBesoin.up(AliNum)=CouvBesoinMaxi;  
Poidsdebut.up(AliNum)=pdsporc;  
Poidsdebut.up('1')=pdsporcelet;  
poidsdebut.lo(alinum)=30;  
ICglobal.lo=2.2;  
CoefDigMO.l=0.886;  
CoefDigMO.up=0.9;  
besoinlys.up(AliNum)=(BesLysX3*(30)**3+BesLysX2*(30)**2+BeslysX*30+BeslysCst)*130/100;  
besoinlys.lo(AliNum)=(BesLysX3*(115)**3+BesLysX2*(115)**2+BeslysX*115+BeslysCst)*130/100;  
intervallePoids.lo('1')=(85/NbalimMax)*0.8;  
intervallePoids.lo('2')$(NbalimMax>1)=(85/NbalimMax)*0.8;  
intervallePoids.lo('3')$(NbalimMax>2)=(85/NbalimMax)*0.8;  
intervallePoids.lo('4')$(NbalimMax>3)=(85/NbalimMax)*0.8;  
intervallePoids.lo('5')$(NbalimMax>4)=(85/NbalimMax)*0.8;  
intervallePoids.lo('6')$(NbalimMax>5)=(85/NbalimMax)*0.8;  
intervallePoids.lo('7')$(NbalimMax>6)=(85/NbalimMax)*0.8;  
intervallePoids.lo('8')$(NbalimMax>7)=(85/NbalimMax)*0.8;  
intervallePoids.lo('9')$(NbalimMax>8)=(85/NbalimMax)*0.8;  
intervallePoids.lo('10')$(NbalimMax>9)=(85/NbalimMax)*0.8;  
poidsdebut.lo(alinum)$(alinum.val>NbAlimMax)=PdsPorc;  
 
 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
XXXXXX*  
*                                             Mise en place des équations servant à l'optimisation                                                          
* 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
XXXXXX*  
 
Equations  
 
* le poids en début de phase  
EQPdsdebut(AliNum)  
EQPdsdebut1(AliNum) Equation définissant le poids au début de l'aliment 1  
EQPdsdebut2p(AliNum) Equation définissant la valeur du poids au début de l'aliment X si 
"NbAlimMax"<X  
 
* mise en place des contraintes  
 
*        sur les AA  
EQBesoinLys(AliNum) équation définissant les besoins en lysine digestible  
EQBesoinAA(AliNum,MPcAA) équation définnissant les besoins en AA hors lysine  
EQcontMPcLys1(AliNum) équation définissant les contraintes en lysine digestible des formules  
EQcontMPcAA1(AliNum,MPcAA) équation définissant les contraintes mini  sur les caractéristiques en 
AAdig des formules  
 
*EQcontrolebesoin(alinum,alinum2)  
*        sur les autres caractéristiques  
EQcontMiniMPcHorsAA(AliNum,MPcHorsAA) équation définissant les contraintes minimales sur les 
caractéristiques non liées à la lysine des formules  
EQcontMaxiMPcHorsAA(AliNum,MPcHorsAA) équation définissant les contraintes maximales sur les 
caractéristiques non liées à la lysine des formules  
 
*        sur les MP  
EQcontMiniMPindustriel(AliNum,MP) équation définissant les contraintes minimales sur les quantités de 
chaque matières premières des formules  
EQcontMaxiMPindustriel(AliNum,MP) équation définissant les contraintes maximales sur les quantités 
de chaque matières premières des formules  
EQSommeMP1(AliNum)  equation permettant de limiter la somme du poids des matières premières d'une 
formule à une tonne  
 
 
 
* calcul des résultats  
EQCaraForm(AliNum,MPc) équation calculant l'ensemble des caractéristiques de chaque formule  
 
* calcul du prix de revient des formules  
EQPrixForm(AliNum) équation déterminant le prix des formules  
 
 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
*                                                   les équations de calcul de la marge brute                                                           
* 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
 
*calcul des quantités ingérées  
 
*        calcul de l'ingéré basal  
EQQuAlimIngereebase1(alinum,alinum2) équation déterminant la quantité ingérée de l'aliment 1  
EQQuAlimIngereebase1p(AliNum) artifice de calcul obligeant l'utilisation du dernier aliment  
EQQuAlimIngereebase2(AliNum) équation déterminant la quantité ingérée de l'aliment 2  
EQQsommeintermediaireIng équation déterminant la quantité totale d'aliment ingérée si la couverture des 
besoin de l'animal est de 100%  
 
*        Calcul de l'ingéré supplémentaire  
EQProportionDeltaIng1(AliNum) équation calculant la quantité  supplémentaire d'aliment 1 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaIng2(alinum) équation calculant la quantité  supplémentaire d'aliment 2 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaIng3(alinum) équation calculant la quantité  supplémentaire d'aliment 3 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaIng4(alinum) équation calculant la quantité  supplémentaire d'aliment 4 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaIng5(alinum) équation calculant la quantité  supplémentaire d'aliment 5 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaIng6(alinum) équation calculant la quantité  supplémentaire d'aliment 6 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaIng7(alinum) équation calculant la quantité  supplémentaire d'aliment 7 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaIng8(alinum) équation calculant la quantité  supplémentaire d'aliment 8 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaIng9(alinum) équation calculant la quantité  supplémentaire d'aliment 9 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaIng10(alinum) équation calculant la quantité  supplémentaire d'aliment 10 à ingérer  à 
cause d'une modification de la couverture des besoins  
EQSommePropDeltaIng équation calculant le dénominateur pour chaque aliment de la répartition  de la 
quantité  supplémentaire d'aliment  à ingérer  à cause d'une modification de la couverture des besoins  
 
*         calcul de l'ingéré global  
EQQuAlimIngeree(AliNum) équation calculant le équation déteminant la quantité effective ingérée de 
chaque aliment  
 
* Calcul de l'IC  
*        Calcul de l'intervalle de poids d'utilisation de chaque animaux  
 
EQintervallePoids1(alinum) Equation calculant l'intervalle de poids de la phase 1  
EQintervallePoids2(alinum) Equation calculant l'intervalle de poids de la phase 2  
EQintervallePoids3(alinum) Equation calculant l'intervalle de poids de la phase 3  
EQintervallePoids4(alinum) Equation calculant l'intervalle de poids de la phase 4  
EQintervallePoids5(alinum) Equation calculant l'intervalle de poids de la phase 5  
EQintervallePoids6(alinum) Equation calculant l'intervalle de poids de la phase 6  
EQintervallePoids7(alinum) Equation calculant l'intervalle de poids de la phase 7  
EQintervallePoids8(alinum) Equation calculant l'intervalle de poids de la phase 8  
EQintervallePoids9(alinum) Equation calculant l'intervalle de poids de la phase 9  
EQintervallePoids10(alinum) Equation calculant l'intervalle de poids de la phase 10  
 
*        Calcul de l'IC de chaque phase  
EQIC1(alinum)  Equation calculant l'IC de la phase 1  
EQIC2(alinum)  Equation calculant l'IC de la phase 2  
EQIC3(alinum)  Equation calculant l'IC de la phase 3  
EQIC4(alinum)  Equation calculant l'IC de la phase 4  
EQIC5(alinum)  Equation calculant l'IC de la phase 5  
EQIC6(alinum)  Equation calculant l'IC de la phase 6  
EQIC7(alinum)  Equation calculant l'IC de la phase 7  
EQIC8(alinum)  Equation calculant l'IC de la phase 8  
EQIC9(alinum)  Equation calculant l'IC de la phase 9  
EQIC10(alinum) Equation calculant l'IC de la phase 10  
 
*        Calcul de l'IC global  
EQQuAlimIngTotal équation déterminant la quantité totale d'aliment ingérée  
EQICglobal Equation calculantl'indice de consommation global  
 
*        Calcul du coût alimentaire d'un kilo de croît  
EQCoutAlim équation déterminant le cout d'alimentation d'un porc charcutier  
 
* calcul de la durée d'engraissement  
 
*        Calcul de la durée basale  
EQDureeEngraisbase1(alinum,alinum2) équation déterminant la durée d'utilisation de l'aliment 1 à 9  
EQDureeEngraisbase10(AliNum) équation déterminant la durée d'utilisation de l'aliment 10  
EQSommeintermediaireDuree  équation déterminant la durée totale de la periode d'engraissement avec 
une couverture de 100% des besoins  
 
*        Calcul de la durée supplémentaire  
EQProportionDeltaDuree1(AliNum) équation calculant le nombre de jours supplémentaires de la phase 1 
à cause d'une modification de la couverture des besoins  
EQProportionDeltaDuree2(alinum) équation calculant le nombre de jours supplémentaires de la phase 2 à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaDuree3(alinum) équation calculant le nombre de jours supplémentaires de la phase 1 à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaDuree4(alinum) équation calculant le nombre de jours supplémentaires de la phase 1 à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaDuree5(alinum) équation calculant le nombre de jours supplémentaires de la phase 1 à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaDuree6(alinum) équation calculant le nombre de jours supplémentaires de la phase 1 à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaDuree7(alinum) équation calculant le nombre de jours supplémentaires de la phase 1 à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaDuree8(alinum) équation calculant le nombre de jours supplémentaires de la phase 1 à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaDuree9(alinum) équation calculant le nombre de jours supplémentaires de la phase 1 à 
cause d'une modification de la couverture des besoins  
EQProportionDeltaDuree10(alinum) équation calculant le nombre de jours supplémentaires de la phase 1 
à cause d'une modification de la couverture des besoins  
EQSommePropDeltaDuree équation calculant  le nombre de jours supplémentaires total à ajouter  à cause 
d'une modification de la couverture des besoins  
 
*        Calcul de la durée finale  
EQDureeEngrais(AliNum) équation déteminant la durée effective d'utilisation d'un aliment  
EQDureeEngraisTotal équation déterminant la durée totale de la periode d'engraissement  
EQCoutMainOeuvre équation déterminant le coût de la main d'oeuvre (en € par porc)  
 
*calcul du TMP  
 
*        Calcul de la quantité de protéine  
 
*                Calcul de la quantité basale  
EQQuantiteProt équation calculant la quantité de protéines contenue dans le corps du porc au moment de 
l'abattage  
 
*                Calcul de la proportion à ajouter  
EQDeltaprot1(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une modification 
de la couverture des besoins pour l'aliment 1  
EQDeltaprot2(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une modification 
de la couverture des besoins pour l'aliment 2  
EQDeltaprot3(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une modification 
de la couverture des besoins pour l'aliment 3  
EQDeltaprot4(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une modification 
de la couverture des besoins pour l'aliment 4  
EQDeltaprot5(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une modification 
de la couverture des besoins pour l'aliment 5  
EQDeltaprot6(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une modification 
de la couverture des besoins pour l'aliment 6  
EQDeltaprot7(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une modification 
de la couverture des besoins pour l'aliment 7  
EQDeltaprot8(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une modification 
de la couverture des besoins pour l'aliment 8  
EQDeltaprot9(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une modification 
de la couverture des besoins pour l'aliment 9  
EQDeltaprot10(alinum)  équation calculant la quantité de protéines à soustraire  à cause d'une 
modification de la couverture des besoins pour l'aliment 10  
 
*                calcul de la quantité de protéine finale  
EQQuantiteProtTotal  équation calculant la quantité effective de protéines contenue dans le corps du porc 
en fin d'engraissement  
 
*        Calcul de la quantité de lipide  
 
*                Calcul de la quantité basale  
EQQuantitelip équation calculant la quantité de lipides contenue dans le corps du porc au moment de 
l'abattage  
 
*                Calcul de la proportion à ajouter  
EQDeltalip1(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 1  
EQDeltalip2(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 2  
EQDeltalip3(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 3  
EQDeltalip4(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 4  
EQDeltalip5(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 5  
EQDeltalip6(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 6  
EQDeltalip7(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 7  
EQDeltalip8(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 8  
EQDeltalip9(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 9  
EQDeltalip10(alinum) équation calculant la quantité de lipides à ajouter  à cause d'une modification de la 
couverture des besoins pour l'aliment 10  
 
*                calcul de la quantité de lipide finale  
EQQuantitelipTotal  équation calculant la quantité effective de lipides contenue dans le corps du porc en 
fin d'engraissement  
 
*        calcul du TMP  
EQTMPporc équation calculant le TMP des porcs en fin d'engraissement  
 
*Calcul du prix de vente  
EQprixTMP équation calculant la plus -value associé au TMP dans le prix de ventes du porc  
EQprixPoids1(poids) équation permetant le calcul de la plus -value associé au poids vif vide à chaud dans 
le prix de ventes du porc  
EQprixpoids2 équation calculant la plus -value associé au poids vif vide à chaud dans le prix de ventes du 
porc 
EQPrixVenteFinal équation calculant le prix de vente des porcs en fin d'engraissement  
 
* calcul de la marge brute  
EQMBrute équation déterminant la marge brute  
 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
*                                                       les équations de calcul des impacts                                                                
* 
*++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
++++*  
 
*équation de calcul d'excrétion du P  
 
EQQuPIngeree équation déterminant la quantité de Phosphore ingérée  
EQQuPrejet équation déterminant la quatité de phosphore excrétée  
 
*équation de calcul d'excrétion du Cu  
 
EQQuCuIngeree équation déterminant la quantité de cuivre ingérée  
EQQuCurejet équation déterminant la quatité de cuivre excrétée  
 
*équation de calcul d'excrétion du Zn  
 
EQQuZnIngeree équation déterminant la quantité de zinc ingérée  
EQQuZnrejet équation déterminant la quatité de zinc excrétée  
 
*équation de calcul d'excrétion du CH4  
 
EQQuCH4Animal équation déterminant la quantité de méthane entérique  
EQQuMOalimUni équation calculant la quantité de matière organique de "l'aliment unique" en g par kg  
EQQuMSalimUni équation calculant la quantité de matière seche de "l'aliment unique" en g par kg  
EQCoefDigMO équation calculant le coefficient de digestibilité de la MO  
EQQuCH4Rejet équation déterminant la quantité de méthane produite par les rejets  
 
*équation de calcul d'excrétion de l'azote des gaz azotés  
 
EQQuNIngeree équation déterminant la quantité d'azote ingérée  
EQQuNrejet équation déterminant la quatité d'azote excrétée  
EQQuRejetNhous(RejetN) équation calculant l'ensemble  des quantités d'azote utilisé par chaque rejets 
azotés finaux au logement  
EQQuRejetNstock(RejetN) équation calculant l'ensemble des quantités d'azote utilisé par chaque rejets 
azotés finaux au stockage  
EQQuRejetNepand(RejetNsansNO3) équation calculant l'ensemble des quantités d'azote utilisé par 
chaque rejets azotés hors NH3 finaux à l'épandage  
EQQuRejetNepandNO3(RejetN) équation calculant l'ensemble des quantités d'azote utilisé par le NO3 à 
l'épandage  
 
*équations des rejets  
 
EQQuRejetNH3(rejet) équation permettant de remplir la valeur NH3 de QuRejet  
EQQuRejetN2O(rejet)  équation permettant de remplir la valeur N2O de QuRejet  
EQQuRejetN2(rejet)  équation permettant de remplir la valeur N2 de QuRejet  
EQQuRejetCH4(rejet)  équation permettant de remplir la valeur CH4 de QuRejet  
EQQuRejetNO3(rejet)  équation permettant de remplir la valeur NO3 de QuRejet  
EQQuRejetPO4(rejet)  équation permettant de remplir la valeur PO4 de QuRejet  
EQQuRejetCu(rejet)  équation permettant de remplir la valeur Cu de QuRejet  
EQQuRejetZn(rejet)  équation permettant de remplir la valeur Zn de QuRejet  
EQQuRejetP2O5(Rejet) équation permettant de remplir la valeur P2O5 de QuRejet  
EQQurejetNferti(Rejet) équation permettant de remplir la valeur N_fertilisant de QuRejet  
EQLCAeffluent(TypeImpactLCA) équation calculant les valeurs des impacts pour l'ensemble des 
effluents  
EQLCAalim(TypeImpactLCA) équation calculant les valeurs des impacts pour l'ensemble des Matières 
premières utilisées pour 1 kg d'aliment  
EQLCASortieUsine(TypeImpactLCA) équation calculant les valeurs des impacts pour 1 tonne d'aliment 
sortie usine  
EQLCAtotal(TypeImpactLCA) équation calculant les valeurs globales des impacts  
 
EQZ équation de la fonction -objectif;  
 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
XXXXXX*  
*                                                                        Résolution des équations                                                                         
* 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
XXXXXX*  
 
*A) formulation de l'aliment  
*   mise en place des contraintes  
*        sur les MP.  
EQSommeMP1(AliNum) .. Sum(MP,Formule(AliNum,MP))=e= 1000;  
EQContminiMPindustriel(AliNum,MP) .. formule(AliNum,MP)=g=ContminiMP(MP);  
EQContmaxiMPindustriel(AliNum,MP) .. formule(AliNum,MP)=l=ContmaxiMP(MP);  
 
*        Sur les AA  
EQPdsdebut1('1') ..  poidsdebut('1')=e=PdsPorcelet;  
EQPdsdebut(AliNum)$(AliNum.val>1 and Alinum.val<=NbAlimMax) .. 
poidsdebut(AliNum)=g=(1)$(NbAlimMax>=AliNum.val -2)+poidsdebut(AliNum -1); 
 
EQPdsdebut2p(Alinum)$(AliNum.val=NbAlimMax+1) .. poidsdebut(AliNum)=e=PdsPorc;  
EQBesoinLys(AliNum).. 
besoinlys(AliNum)=e=(BesLysX3*(poidsdebut(AliNum))**3+BesLysX2*(poidsdebut(AliNum))**2+Be
slysX*poidsdebut(AliNum)+BeslysCst)*130/100;  
EQbesoinAA(AliNum,MPcAA) .. BesoinAA(AliNum,MPcAA)=e= 
besoinlys(AliNum)*TableConvAA(MPcAA);  
EQcontMPcLys1(AliNum) ..  Caraformule(AliNum,'lysd')=e= 
besoinlys(AliNum)*CouvBesoin(AliNum)/130;  
EQcontMPcAA1(AliNum,MPcAA) .. 
Caraformule(AliNum,MPcAA)=g=BesoinAA(AliNum,MPcAA)*CouvBesoin(AliNum)/130;  
 
*        Sur les autres caractéristiques (énergie,fibre...)  
EQContminiMPcHorsAA(AliNum,MPcHorsAA) .. 
Caraformule(AliNum,MPcHorsAA)=g=Contmini(MPcHorsAA);  
EQContmaxiMPcHorsAA(AliNum,MPcHorsAA) .. 
Caraformule(AliNum,MPcHorsAA)=l=Contmaxi(MPcHorsAA);  
 
 
*   calculs des formules et de leurs prix  
EQCaraForm(AliNum,MPc) .. Sum(MP,Formule(AliNum,MP)*CaraMP(MP,MPC)/1000)=e= 
CaraFormule(AliNum,MPC);  
EQPrixForm(AliNum) .. PrixForm(AliNum)=e= Sum(MP,Formule(AliNum,MP)*PrixMP(MP)/1000);  
 
*B)Calcul de la marge brute  
 
*calcul des quantités ingérées  
 
*        calcul de l'ingéré basal  
 
EQQuAlimIngereebase1(alinummoins10,alinum2)$(alinum2.val=(alinummoins10.val+1)) .. 
QuAlimIngereebase(alinummoins10)=e=QuIngX2*(poidsdebut(alinum2))**2+QUingX*poidsdebut(alinu
m2)-(QuIngX2*(poidsdebut(alinummoins10))**2+QUingX*poidsdebut(alinummoins10));  
EQQuAlimIngereebase1p(alinum) .. QuAlimIngereebase(alinum)=g=1$(NbAlimMax>=alinum.val);  
EQQuAlimIngereebase2('10') .. QuAlimIngereebase('10')=e=QuIngX2*(Pdsporc)**2+QUingX*PdsPorc -
(QuIngX2*(poidsdebut('10'))**2+QUingX*poidsdebut('10'));  
EQQsommeintermediaireIng .. sommeintermediaireIng =e= sum(AliNum,QuAlimIngereebase(AliNum));  
 
*        Calcul de l'ingéré supplémentaire  
 
EQProportionDeltaIng1('1').. ProportionDeltaIng('1')=e= min((Poidsdebut('2') -Poidsdebut('1'))/((pdsporc -
pdsporcelet)/NbAlimMax),1) * (QuDeltaIngA*(1**2)+QuDeltaIngB*(1)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(1)**QuDeltaIngE)*((couvbesoin('1') -
69.9)**(QuDeltaIngX2 *(1**2)+QuDeltaIngX1*(1)+QuDeltaIngX0)));  
EQProportionDeltaIng2('2').. ProportionDeltaIng('2')=e= (min((Poidsdebut('3') -
Poidsdebut('2'))/((pdsporc -pdsporcelet)/NbalimMax),1)* 
((QuDeltaIngA*(2**2)+QuDeltaIngB*(2)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(2)**QuDeltaIngE)*((couvbesoin('2') -
69.9)**(QuDeltaIngX 2*(2**2)+QuDeltaIngX1*(2)+QuDeltaIngX0))) -
(QuDeltaIngA*((1)**2)+QuDeltaIngB*(1)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*((1)**QuDeltaIngE))*((couvbesoin('2') -
69.9)**(QuDeltaIngX2*((1)**2)+QuDeltaIngX1*(1)+QuDeltaIngX0))))+((QuDeltaIngA*((1)**2)+QuD
eltaIngB*(1)+QuDe ltaIngC)*Exp( -(QuDeltaIngD*((1)**QuDeltaIngE))*((couvbesoin('2') -
69.9)**(QuDeltaIngX2*((1)**2)+QuDeltaIngX1*(1)+QuDeltaIngX0))))*(1 -min((Poidsdebut('2') -
Poidsdebut('1'))/(1*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>1);  
EQProportionDeltaIng3('3').. ProportionDeltaIng('3')=e= (min((Poidsdebut('4') -
Poidsdebut('3'))/((pdsporc -pdsporcelet)/NbalimMax),1)* 
((QuDeltaIngA*(3**2)+QuDeltaIngB*(3)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(3)**QuDeltaIngE)*((couvbesoin('3') -
69.9)**(QuDeltaIngX 2*(3**2)+QuDeltaIngX1*(3)+QuDeltaIngX0))) -
(QuDeltaIngA*((2)**2)+QuDeltaIngB*(2)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*((2)**QuDeltaIngE))*((couvbesoin('3') -
69.9)**(QuDeltaIngX2*((2)**2)+QuDeltaIngX1*(2)+QuDeltaIngX0))))+((QuDeltaIngA*((2)**2)+QuD
eltaIngB*(2)+QuDe ltaIngC)*Exp( -(QuDeltaIngD*((2)**QuDeltaIngE))*((couvbesoin('3') -
69.9)**(QuDeltaIngX2*((2)**2)+QuDeltaIngX1*(2)+QuDeltaIngX0))))*(1 -min((Poidsdebut('3') -
Poidsdebut('1'))/(2*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>2);  
EQProportionDeltaIng4('4').. ProportionDeltaIng('4')=e= (min((Poidsdebut('5') -
Poidsdebut('4'))/((pdsporc -pdsporcelet)/NbalimMax),1)* 
((QuDeltaIngA*(4**2)+QuDeltaIngB*(4)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(4)**QuDeltaIngE)*((couvbesoin('4') -
69.9)**(QuDeltaIngX 2*(4**2)+QuDeltaIngX1*(4)+QuDeltaIngX0))) -
(QuDeltaIngA*((3)**2)+QuDeltaIngB*(3)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*((3)**QuDeltaIngE))*((couvbesoin('4') -
69.9)**(QuDeltaIngX2*((3)**2)+QuDeltaIngX1*(3)+QuDeltaIngX0))))+((QuDeltaIngA*((3)**2)+QuD
eltaIngB*(3)+QuDe ltaIngC)*Exp( -(QuDeltaIngD*((3)**QuDeltaIngE))*((couvbesoin('4') -
69.9)**(QuDeltaIngX2*((3)**2)+QuDeltaIngX1*(3)+QuDeltaIngX0))))*(1 -min((Poidsdebut('4') -
Poidsdebut('1'))/(3*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>3);  
EQProportionDeltaIng5('5').. ProportionDeltaIng('5')=e= (min((Poidsdebut('6') -
Poidsdebut('5'))/((pdsporc -pdsporcelet)/NbalimMax),1)* 
((QuDeltaIngA*(5**2)+QuDeltaIngB*(5)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(5)**QuDeltaIngE)*((couvbesoin('5') -
69.9)**(QuDeltaIngX 2*(5**2)+QuDeltaIngX1*(5)+QuDeltaIngX0))) -
(QuDeltaIngA*((4)**2)+QuDeltaIngB*(4)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*((4)**QuDeltaIngE))*((couvbesoin('5') -
69.9)**(QuDeltaIngX2*((4)**2)+QuDeltaIngX1*(4)+QuDeltaIngX0))))+((QuDeltaIngA*((4)**2)+QuD
eltaIngB*(4)+QuDe ltaIngC)*Exp( -(QuDeltaIngD*((4)**QuDeltaIngE))*((couvbesoin('5') -
69.9)**(QuDeltaIngX2*((4)**2)+QuDeltaIngX1*(4)+QuDeltaIngX0))))*(1 -min((Poidsdebut('5') -
Poidsdebut('1'))/(4*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>4);  
EQProportionDeltaIng6('6').. ProportionDeltaIng('6')=e= (min((Poidsdebut('7') -
Poidsdebut('6'))/((pdsporc -pdsporcelet)/NbalimMax),1)* 
((QuDeltaIngA*(6**2)+QuDeltaIngB*(6)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(6)**QuDeltaIngE)*((couvbesoin('6') -
69.9)**(QuDeltaIngX 2*(6**2)+QuDeltaIngX1*(6)+QuDeltaIngX0))) -
(QuDeltaIngA*((5)**2)+QuDeltaIngB*(5)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*((5)**QuDeltaIngE))*((couvbesoin('6') -
69.9)**(QuDeltaIngX2*((5)**2)+QuDeltaIngX1*(5)+QuDeltaIngX0))))+((QuDeltaIngA*((5)**2)+QuD
eltaIngB*(5)+QuDe ltaIngC)*Exp( -(QuDeltaIngD*((5)**QuDeltaIngE))*((couvbesoin('6') -
69.9)**(QuDeltaIngX2*((5)**2)+QuDeltaIngX1*(5)+QuDeltaIngX0))))*(1 -min((Poidsdebut('6') -
Poidsdebut('1'))/(5*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>5);  
EQProportionDeltaIng7('7').. ProportionDeltaIng('7')=e= (min((Poidsdebut('8') -
Poidsdebut('7'))/((pdsporc -pdsporcelet)/NbalimMax),1)* 
((QuDeltaIngA*(7**2)+QuDeltaIngB*(7)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(7)**QuDeltaIngE)*((couvbesoin('7') -
69.9)**(QuDeltaIngX 2*(7**2)+QuDeltaIngX1*(7)+QuDeltaIngX0))) -
(QuDeltaIngA*((6)**2)+QuDeltaIngB*(6)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*((6)**QuDeltaIngE))*((couvbesoin('7') -
69.9)**(QuDeltaIngX2*((6)**2)+QuDeltaIngX1*(6)+QuDeltaIngX0))))+((QuDeltaIngA*((6)**2)+QuD
eltaIngB*(6)+QuDeltaIngC)*Exp( -(QuDeltaIngD*((6)**QuDeltaIngE))*((couvbesoin('7') -
69.9)**(QuDeltaIngX2*((6)**2)+QuDeltaIngX1*(6)+QuDeltaIngX0))))*(1 -min((Poidsdebut(' 7')-
Poidsdebut('1'))/(6*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>6);  
EQProportionDeltaIng8('8').. ProportionDeltaIng('8')=e= (min((Poidsdebut('9') -
Poidsdebut('8'))/((pdsporc -pdsporcelet)/NbalimMax),1)* 
((QuDeltaIngA*(7**2)+QuDeltaIngB*(7)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(7)**QuDeltaIngE)*((couvbesoin('8') -
69.9)**(QuDeltaIngX 2*(7**2)+QuDeltaIngX1*(7)+QuDeltaIngX0))) -
(QuDeltaIngA*((7)**2)+QuDeltaIngB*(7)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*((7)**QuDeltaIngE))*((couvbesoin('8') -
69.9)**(QuDeltaIngX2*((7)**2)+QuDeltaIngX1*(7)+QuDeltaIngX0))))+((QuDeltaIngA*((7)**2)+QuD
eltaIngB*(7)+QuDe ltaIngC)*Exp( -(QuDeltaIngD*((7)**QuDeltaIngE))*((couvbesoin('8') -
69.9)**(QuDeltaIngX2*((7)**2)+QuDeltaIngX1*(7)+QuDeltaIngX0))))*(1 -min((Poidsdebut('8') -
Poidsdebut('1'))/(7*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>7);  
EQProportionDeltaIng9('9').. ProportionDeltaIng('9')=e= (min((Poidsdebut('10') -
Poidsdebut('9'))/((pdsporc -pdsporcelet)/NbalimMax),1)* 
((QuDeltaIngA*(7**2)+QuDeltaIngB*(7)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(7)**QuDeltaIngE)*((couvbesoin('9') -
69.9)**(QuDeltaIng X2*(7**2)+QuDeltaIngX1*(7)+QuDeltaIngX0))) -
(QuDeltaIngA*((7)**2)+QuDeltaIngB*(7)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*((7)**QuDeltaIngE))*((couvbesoin('9') -
69.9)**(QuDeltaIngX2*((7)**2)+QuDeltaIngX1*(7)+QuDeltaIngX0))))+((QuDeltaIngA*((7)**2)+QuD
eltaIngB*(7)+QuD eltaIngC)*Exp( -(QuDeltaIngD*((7)**QuDeltaIngE))*((couvbesoin('9') -
69.9)**(QuDeltaIngX2*((7)**2)+QuDeltaIngX1*(7)+QuDeltaIngX0))))*(1 -min((Poidsdebut('9') -
Poidsdebut('1'))/(8*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>8);  
EQProportionDeltaIng10('10').. ProportionDeltaIng('10')=e=(min((Pdsporc -Poidsdebut('10'))/((pdsporc -
pdsporcelet)/NbalimMax),1)* ((QuDeltaIngA*(7**2)+QuDeltaIngB*(7)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*(7)**QuDeltaIngE)*((couvbesoin('10') -
69.9)**(QuDeltaIngX2*(7 **2)+QuDeltaIngX1*(7)+QuDeltaIngX0))) -
(QuDeltaIngA*((7)**2)+QuDeltaIngB*(7)+QuDeltaIngC)*Exp( -
(QuDeltaIngD*((7)**QuDeltaIngE))*((couvbesoin('10') -
69.9)**(QuDeltaIngX2*((7)**2)+QuDeltaIngX1*(7)+QuDeltaIngX0))))+((QuDeltaIngA*((7)**2)+QuD
eltaIngB*(7)+QuDelta IngC)*Exp( -(QuDeltaIngD*((7)**QuDeltaIngE))*((couvbesoin('10') -
69.9)**(QuDeltaIngX2*((7)**2)+QuDeltaIngX1*(7)+QuDeltaIngX0))))*(1 -min((Poidsdebut('10') -
Poidsdebut('1'))/(9*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>9);  
EQSommePropDeltaIng .. SommePropDeltaIng=e=sum(alinum,ProportionDeltaIng(alinum));  
 
*         calcul de l'ingéré global  
EQQuAlimIngeree(AliNum).. 
QuAlimIngeree(AliNum)=e=QuAlimIngereebase(AliNum)+ProportionDeltaIng(alinum)*sommeintermed
iaireIng/100 ;  
 
* Calcul de l'IC  
*        Calcul de l'intervalle de poids d'utilisation de chaque animaux  
EQintervallePoids1('1') ..  intervallePoids('1')=e=(poidsdebut('2') -Pdsporcelet);  
EQintervallePoids2('2') ..  intervallePoids('2')=e=(poidsdebut('3') -poidsdebut('2'));  
EQintervallePoids3('3') ..  intervallePoids('3')=e=(poidsdebut('4') -poidsdebut('3'));  
EQintervallePoids4('4') ..  intervallePoids('4')=e=(poidsdebut('5') -poidsdebut('4'));  
EQintervallePoids5('5') ..  intervallePoids('5')=e=(poidsdebut('6') -poidsdebut('5'));  
EQintervallePoids6('6') ..  intervallePoids('6')=e=(poidsdebut('7') -poidsdebut('6'));  
EQintervallePoids7('7') ..  intervallePoids('7')=e=(poidsdebut('8') -poidsdebut('7'));  
EQintervallePoids8('8') ..  intervallePoids('8')=e=(poidsdebut('9') -poidsdebut('8'));  
EQintervallePoids9('9') ..  intervallePoids('9')=e=(poidsdebut('10') -poidsdebut('9'));  
EQintervallePoids10('10') ..  intervallePoids('10')=e=(Pdsporc -poidsdebut('10'));  
 
*        Calcul de l'IC de chaque phase  
EQIC1('1')$(1<NbAlimMax+1)..  IC('1')=e=QuAlimIngeree('1')/intervallePoids('1');  
EQIC2('2')$(2<NbAlimMax+1)..  IC('2')=e=QuAlimIngeree('2')/intervallePoids('2');  
EQIC3('3')$(3<NbAlimMax+1)..  IC('3')=e=QuAlimIngeree('3')/intervallePoids('3');  
EQIC4('4')$(4<NbAlimMax+1)..  IC('4')=e=QuAlimIngeree('4')/intervallePoids('4');  
EQIC5('5')$(5<NbAlimMax+1)..  IC('5')=e=QuAlimIngeree('5')/intervallePoids('5');  
EQIC6('6')$(6<NbAlimMax+1)..  IC('6')=e=QuAlimIngeree('6')/intervallePoids('6');  
EQIC7('7')$(7<NbAlimMax+1)..  IC('7')=e=QuAlimIngeree('7')/intervallePoids('7');  
EQIC8('8')$(8<NbAlimMax+1)..  IC('8')=e=QuAlimIngeree('8')/intervallePoids('8');  
EQIC9('9')$(9<NbAlimMax+1)..  IC('9')=e=QuAlimIngeree('9')/intervallePoids('9');  
EQIC10('10')$(10<NbAlimMax+1)..  IC('10')=e=QuAlimIngeree('10')/intervallePoids('10');  
 
*        Calcul de l'IC global  
EQQuAlimIngTotal .. QuAlimIngTotal=e=sum(AliNum,QuAlimIngeree(AliNum));  
EQICglobal  .. ICglobal=e=QuAlimIngTotal/(Pdsporc -PdsPorcelet);  
 
*Calcul du coût alimentaire d'un kilo de croît  
EQCoutAlim .. CoutAlim=e=sum(AliNum,QuAlimIngeree(AliNum)*Prixform(AliNum)/1000);  
 
 
* calcul de la durée d'engraissement  
 
*        Calcul de la durée basale  
EQDureeEngraisbase1(alinummoins10,alinum2)$(alinum2.val=(alinummoins10.val+1)) .. 
DureeEngraissementbase(alinummoins10)=e=(DureeX3*(poidsdebut(alinum2))**3+DureeX2*(poidsdeb
ut(alinum2))**2+DureeX*poidsdebut(alinum2) -
(DureeX3*(poidsdebut(alinummoins10))**3+ DureeX2*(poidsdebut(alinummoins10))**2+DureeX*poids
debut(alinummoins10)));  
EQDureeEngraisbase10('10') .. 
DureeEngraissementbase('10')=e=DureeX3*(pdsporc)**3+DureeX2*(pdsporc)**2+DureeX*pdsporc -
(DureeX3*(poidsdebut('10'))**3+DureeX2*(poidsdebut('10'))**2+DureeX*poidsdebut('10'));  
EQSommeintermediaireDuree ..  SommeintermediaireDuree =e= 
sum(AliNum,DureeEngraissementbase(AliNum));  
 
*        Calcul de la durée supplémentaire  
EQProportionDeltaDuree1('1').. ProportionDeltaDuree('1')=e= min((Poidsdebut('2') -
Poidsdebut('1'))/((pdsporc -pdsporcelet)/NbalimMax),1)*((DeltaDureeA*log(1)+DeltaDureeB)*exp( -
(DeltaDureeC*(1)**DeltaDureeD)*(couvbesoin('1') -
69.9)**(DeltaDureeE*1**2+DeltaDure eF*1+DeltaDureeG)));  
EQProportionDeltaDuree2('2').. ProportionDeltaDuree('2')=e=(min((Poidsdebut('3') -
Poidsdebut('2'))/((pdsporc -pdsporcelet)/NbalimMax),1)*(((DeltaDureeA*log(2)+DeltaDureeB)*exp( -
(DeltaDureeC*(2)**DeltaDureeD)*(couvbesoin('2') -
69.9)**(DeltaDureeE*2**2+DeltaDur eeF*2+DeltaDureeG))) -
((DeltaDureeA*log(1)+DeltaDureeB)*exp( -(DeltaDureeC*(1)**DeltaDureeD)*(couvbesoin('2') -
69.9)**(DeltaDureeE*1**2+DeltaDureeF*1+DeltaDureeG))))+((DeltaDureeA*log(1)+DeltaDureeB)*ex
p(-(DeltaDureeC*(1)**DeltaDureeD)*(couvbesoin('2') -
69.9)* *(DeltaDureeE*1**2+DeltaDureeF*1+DeltaDureeG)))*(1 -(min((Poidsdebut('2') -
Poidsdebut('1'))/(1*(pdsporc -pdsporcelet)/NbalimMax),1))))*1$(NbAlimMax>1);  
EQProportionDeltaDuree3('3').. ProportionDeltaDuree('3')=e=(min((Poidsdebut('4') -
Poidsdebut('3'))/((pdsporc -pdsporcelet)/NbalimMax),1)*(((DeltaDureeA*log(3)+DeltaDureeB)*exp( -
(DeltaDureeC*(3)**DeltaDureeD)*(couvbesoin('3') -
69.9)**(DeltaDureeE*3**2+DeltaDureeF*3+DeltaDureeG))) -
((DeltaDureeA*log(2)+DeltaDureeB)*exp( -(DeltaDureeC*(2)**DeltaDureeD)*(couvbesoin('3') -
69.9)**(DeltaDureeE*2**2+DeltaDureeF*2+DeltaDureeG))))+((DeltaDuree A*log(2)+DeltaDureeB)*ex
p(-(DeltaDureeC*(2)**DeltaDureeD)*(couvbesoin('3') -
69.9)**(DeltaDureeE*2**2+DeltaDureeF*2+DeltaDureeG)))*(1 -(min((Poidsdebut('3') -
Poidsdebut('1'))/(2*(pdsporc -pdsporcelet)/NbalimMax),1))))*1$(NbAlimMax>2);  
EQProportionDeltaDuree4('4').. ProportionDeltaDuree('4')=e=(min((Poidsdebut('5') -
Poidsdebut('4'))/((pdsporc -pdsporcelet)/NbalimMax),1)*(((DeltaDureeA*log(4)+DeltaDureeB)*exp( -
(DeltaDureeC*(4)**DeltaDureeD)*(couvbesoin('4') -
69.9)**(DeltaDureeE*4**2+DeltaDur eeF*4+DeltaDureeG))) -
((DeltaDureeA*log(3)+DeltaDureeB)*exp( -(DeltaDureeC*(3)**DeltaDureeD)*(couvbesoin('4') -
69.9)**(DeltaDureeE*3**2+DeltaDureeF*3+DeltaDureeG))))+((DeltaDureeA*log(3)+DeltaDureeB)*ex
p(-(DeltaDureeC*(3)**DeltaDureeD)*(couvbesoin('4') -
69.9)* *(DeltaDureeE*3**2+DeltaDureeF*3+DeltaDureeG)))*(1 -(min((Poidsdebut('4') -
Poidsdebut('1'))/(3*(pdsporc -pdsporcelet)/NbalimMax),1))))*1$(NbAlimMax>3);  
EQProportionDeltaDuree5('5').. ProportionDeltaDuree('5')=e=(min((Poidsdebut('6') -
Poidsdebut('5'))/((pdsporc -pdsporcelet)/NbalimMax),1)*(((DeltaDureeA*log(5)+DeltaDureeB)*exp( -
(DeltaDureeC*(5)**DeltaDureeD)*(couvbesoin('5') -
69.9)**(DeltaDureeE*5**2+DeltaDur eeF*5+DeltaDureeG))) -
((DeltaDureeA*log(4)+DeltaDureeB)*exp( -(DeltaDureeC*(4)**DeltaDureeD)*(couvbesoin('5') -
69.9)**(DeltaDureeE*4**2+DeltaDureeF*4+DeltaDureeG))))+((DeltaDureeA*log(4)+DeltaDureeB)*ex
p(-(DeltaDureeC*(4)**DeltaDureeD)*(couvbesoin('5') -
69.9)* *(DeltaDureeE*4**2+DeltaDureeF*4+DeltaDureeG)))*(1 -(min((Poidsdebut('5') -
Poidsdebut('1'))/(4*(pdsporc -pdsporcelet)/NbalimMax),1))))*1$(NbAlimMax>4);  
EQProportionDeltaDuree6('6').. ProportionDeltaDuree('6')=e=(min((Poidsdebut('7') -
Poidsdebut('6'))/((pdsporc -pdsporcelet)/NbalimMax),1)*(((DeltaDureeA*log(6)+DeltaDureeB)*exp( -
(DeltaDureeC*(6)**DeltaDureeD)*(couvbesoin('6') -
69.9)**(DeltaDureeE*6**2+DeltaDur eeF*6+DeltaDureeG))) -
((DeltaDureeA*log(5)+DeltaDureeB)*exp( -(DeltaDureeC*(5)**DeltaDureeD)*(couvbesoin('6') -
69.9)**(DeltaDureeE*5**2+DeltaDureeF*5+DeltaDureeG))))+((DeltaDureeA*log(5)+DeltaDureeB)*ex
p(-(DeltaDureeC*(5)**DeltaDureeD)*(couvbesoin('6') -
69.9)* *(DeltaDureeE*5**2+DeltaDureeF*5+DeltaDureeG)))*(1 -(min((Poidsdebut('6') -
Poidsdebut('1'))/(5*(pdsporc -pdsporcelet)/NbalimMax),1))))*1$(NbAlimMax>5);  
EQProportionDeltaDuree7('7').. ProportionDeltaDuree('7')=e=(min((Poidsdebut('8') -
Poidsdebut('7'))/((pdsporc -pdsporcelet)/NbalimMax),1)*(((DeltaDureeA*log(7)+DeltaDureeB)*exp( -
(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('7') -
69.9)**(DeltaDureeE*7**2+DeltaDur eeF*7+DeltaDureeG))) -
((DeltaDureeA*log(6)+DeltaDureeB)*exp( -(DeltaDureeC*(6)**DeltaDureeD)*(couvbesoin('7') -
69.9)**(DeltaDureeE*6**2+DeltaDureeF*6+DeltaDureeG))))+((DeltaDureeA*log(6)+DeltaDureeB)*ex
p(-(DeltaDureeC*(6)**DeltaDureeD)*(couvbesoin('7') -
69.9)* *(DeltaDureeE*6**2+DeltaDureeF*6+DeltaDureeG)))*(1 -(min((Poidsdebut('7') -
Poidsdebut('1'))/(6*(pdsporc -pdsporcelet)/NbalimMax),1))))*1$(NbAlimMax>6);  
EQProportionDeltaDuree8('8').. ProportionDeltaDuree('8')=e=(min((Poidsdebut('9') -
Poidsdebut('8'))/((pdsporc -pdsporcelet)/NbalimMax),1)*(((DeltaDureeA*log(7)+DeltaDureeB)*exp( -
(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('8') -
69.9)**(DeltaDureeE*7**2+DeltaDur eeF*7+DeltaDureeG))) -
((DeltaDureeA*log(7)+DeltaDureeB)*exp( -(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('8') -
69.9)**(DeltaDureeE*7**2+DeltaDureeF*7+DeltaDureeG))))+((DeltaDureeA*log(7)+DeltaDureeB)*ex
p(-(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('8') -
69.9)* *(DeltaDureeE*7**2+DeltaDureeF*7+DeltaDureeG)))*(1 -(min((Poidsdebut('8') -
Poidsdebut('1'))/(7*(pdsporc -pdsporcelet)/NbalimMax),1))))*1$(NbAlimMax>7);  
EQProportionDeltaDuree9('9').. ProportionDeltaDuree('9')=e=(min((Poidsdebut('10') -
Poidsdebut('9'))/((pdsporc -pdsporcelet)/NbalimMax),1)*(((DeltaDureeA*log(7)+DeltaDureeB)*exp( -
(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('9') -
69.9)**(DeltaDureeE*7**2+DeltaDu reeF*7+DeltaDureeG))) -
((DeltaDureeA*log(7)+DeltaDureeB)*exp( -(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('9') -
69.9)**(DeltaDureeE*7**2+DeltaDureeF*7+DeltaDureeG))))+((DeltaDureeA*log(7)+DeltaDureeB)*ex
p(-(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('9') -
69.9) **(DeltaDureeE*7**2+DeltaDureeF*7+DeltaDureeG)))*(1 -(min((Poidsdebut('9') -
Poidsdebut('1'))/(8*(pdsporc -pdsporcelet)/NbalimMax),1))))*1$(NbAlimMax>8);  
EQProportionDeltaDuree10('10').. ProportionDeltaDuree('10')=e=(min((Pdsporc -
Poidsdebut('10'))/((pdsporc -pdsporcelet)/NbalimMax),1)*(((DeltaDureeA*log(7)+DeltaDureeB)*exp( -
(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('10') -
69.9)**(DeltaDureeE*7**2+DeltaDureeF *7+DeltaDureeG))) -
((DeltaDureeA*log(7)+DeltaDureeB)*exp( -(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('10') -
69.9)**(DeltaDureeE*7**2+DeltaDureeF*7+DeltaDureeG))))+((DeltaDureeA*log(7)+DeltaDureeB)*ex
p(-(DeltaDureeC*(7)**DeltaDureeD)*(couvbesoin('10') -
69.9)** (DeltaDureeE*7**2+DeltaDureeF*7+DeltaDureeG)))*(1 -(min((Poidsdebut('10') -
Poidsdebut('1'))/(9*(pdsporc -pdsporcelet)/NbalimMax),1))))*1$(NbAlimMax>9);  
EQSommePropDeltaDuree .. SommePropDeltaDuree=e=sum(alinum,ProportionDeltaDuree(alinum));  
 
*        Calcul de la durée finale  
EQDureeEngrais(AliNum) ..  
DureeEngraissement(AliNum)=e=DureeEngraissementbase(AliNum)+(SommeintermediaireDuree*Propo
rtionDeltaDuree(alinum)/100);  
EQDureeEngraisTotal .. DureeEngraisTotale=e=sum(AliNum,DureeEngraissement(AliNum));  
 
EQCoutMainOeuvre .. 
CoutMainOeuvre=e=(Tachefixe+Tachequotidienne*DureeEngraisTotale)*Couthoraire;  
 
*calcul du TMP  
 
*        Calcul de la quantité de protéine  
*                Calcul de la quantité basale  
 
EQQuantiteProt .. QuantiteProt=e=ProtA*(pdsporc)**ProtB;  
 
*                Calcul de la proportion à ajouter  
EQDeltaprot1('1') .. Deltaprot('1') =e= min((Poidsdebut('2') -Poidsdebut('1'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(DeltaProtA*Log(1)+deltaProtB)*1*Exp( -
(DeltaProtC*(1)**DeltaProtD)*1*(couvbesoin('1') -70));  
EQDeltaprot2('2') .. Deltaprot('2') =e=(min((Poidsdebut('3') -Poidsdebut('2'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltaProtA*Log(2)+deltaProtB)*2*Exp( -
(DeltaProtC*(2)**DeltaProtD)*2*(couvbesoin('2') -70))) -((DeltaProtA*Log(1)+deltaProtB)*1*Exp( -
(DeltaPr otC*(1)**DeltaProtD)*1*(couvbesoin('2') -70))))+((DeltaProtA*Log(1)+deltaProtB)*(1)*Exp( -
(DeltaProtC*(1)**DeltaProtD)*(1)*(couvbesoin('2') -70)))*(1 -min((Poidsdebut('2') -
Poidsdebut('1'))/((pdsporc -pdsporcelet)/NbalimMax),1)))*1$(Nbalimmax>1) ;  
EQDeltaprot3('3') .. Deltaprot('3') =e=(min((Poidsdebut('4') -Poidsdebut('3'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltaProtA*Log(3)+deltaProtB)*3*Exp( -
(DeltaProtC*(3)**DeltaProtD)*3*(couvbesoin('3') -70))) -((DeltaProtA*Log(2)+deltaProtB)*2*Exp( -
(DeltaPr otC*(2)**DeltaProtD)*2*(couvbesoin('3') -70))))+((DeltaProtA*Log(2)+deltaProtB)*(2)*Exp( -
(DeltaProtC*(2)**DeltaProtD)*(2)*(couvbesoin('3') -70)))*(1 -min((Poidsdebut('3') -
Poidsdebut('1'))/(2*(pdsporc -pdsporcelet)/NbalimMax),1)))*1$(Nbalimmax>2) ;  
EQDeltaprot4('4') .. Deltaprot('4') =e=(min((Poidsdebut('5') -Poidsdebut('4'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltaProtA*Log(4)+deltaProtB)*4*Exp( -
(DeltaProtC*(4)**DeltaProtD)*4*(couvbesoin('4') -70))) -((DeltaProtA*Log(3)+deltaProtB)*3*Exp( -
(DeltaPr otC*(3)**DeltaProtD)*3*(couvbesoin('4') -70))))+((DeltaProtA*Log(3)+deltaProtB)*(3)*Exp( -
(DeltaProtC*(3)**DeltaProtD)*(3)*(couvbesoin('4') -70)))*(1 -min((Poidsdebut('4') -
Poidsdebut('1'))/(3*(pdsporc -pdsporcelet)/NbalimMax),1)))*1$(Nbalimmax>3) ;  
EQDeltaprot5('5') .. Deltaprot('5') =e=(min((Poidsdebut('6') -Poidsdebut('5'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltaProtA*Log(5)+deltaProtB)*5*Exp( -
(DeltaProtC*(5)**DeltaProtD)*5*(couvbesoin('5') -70))) -((DeltaProtA*Log(4)+deltaProtB)*4*Exp( -
(DeltaPr otC*(4)**DeltaProtD)*4*(couvbesoin('5') -70))))+((DeltaProtA*Log(4)+deltaProtB)*(4)*Exp( -
(DeltaProtC*(4)**DeltaProtD)*(4)*(couvbesoin('5') -70)))*(1 -min((Poidsdebut('5') -
Poidsdebut('1'))/(4*(pdsporc -pdsporcelet)/NbalimMax),1)))*1$(Nbalimmax>4) ;  
EQDeltaprot6('6') .. Deltaprot('6') =e=(min((Poidsdebut('7') -Poidsdebut('6'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltaProtA*Log(6)+deltaProtB)*6*Exp( -
(DeltaProtC*(6)**DeltaProtD)*6*(couvbesoin('6') -70))) -((DeltaProtA*Log(5)+deltaProtB)*5*Exp( -
(DeltaPr otC*(5)**DeltaProtD)*5*(couvbesoin('6') -70))))+((DeltaProtA*Log(5)+deltaProtB)*(5)*Exp( -
(DeltaProtC*(5)**DeltaProtD)*(5)*(couvbesoin('6') -70)))*(1 -min((Poidsdebut('6') -
Poidsdebut('1'))/(5*(pdsporc -pdsporcelet)/NbalimMax),1)))*1$(Nbalimmax>5) ;  
EQDeltaprot7('7') .. Deltaprot('7') =e=(min((Poidsdebut('8') -Poidsdebut('7'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltaProtA*Log(7)+deltaProtB)*7*Exp( -
(DeltaProtC*(7)**DeltaProtD)*7*(couvbesoin('7') -70))) -((DeltaProtA*Log(6)+deltaProtB)*6*Exp( -
(DeltaPr otC*(6)**DeltaProtD)*6*(couvbesoin('7') -70))))+((DeltaProtA*Log(6)+deltaProtB)*(6)*Exp( -
(DeltaProtC*(6)**DeltaProtD)*(6)*(couvbesoin('7') -70)))*(1 -min((Poidsdebut('7') -
Poidsdebut('1'))/(6*(pdsporc -pdsporcelet)/NbalimMax),1)))*1$(Nbalimmax>6) ;  
EQDeltaprot8('8') .. Deltaprot('8') =e=(min((Poidsdebut('9') -Poidsdebut('8'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltaProtA*Log(7)+deltaProtB)*7*Exp( -
(DeltaProtC*(7)**DeltaProtD)*7*(couvbesoin('8') -70))) -((DeltaProtA*Log(7)+deltaProtB)*7*Exp( -
(DeltaPr otC*(7)**DeltaProtD)*7*(couvbesoin('8') -70))))+((DeltaProtA*Log(7)+deltaProtB)*(7)*Exp( -
(DeltaProtC*(7)**DeltaProtD)*(7)*(couvbesoin('8') -70)))*(1 -min((Poidsdebut('8') -
Poidsdebut('1'))/(7*(pdsporc -pdsporcelet)/NbalimMax),1)))*1$(Nbalimmax>7) ;  
EQDeltaprot9('9') .. Deltaprot('9') =e=(min((Poidsdebut('10') -Poidsdebut('9'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltaProtA*Log(7)+deltaProtB)*7*Exp( -
(DeltaProtC*(7)**DeltaProtD)*7*(couvbesoin('9') -70))) -((DeltaProtA*Log(7)+deltaProtB)*7*Exp( -
(DeltaP rotC*(7)**DeltaProtD)*7*(couvbesoin('9') -70))))+((DeltaProtA*Log(7)+deltaProtB)*(7)*Exp( -
(DeltaProtC*(7)**DeltaProtD)*(7)*(couvbesoin('9') -70)))*(1 -min((Poidsdebut('9') -
Poidsdebut('1'))/(8*(pdsporc -pdsporcelet)/NbalimMax),1)))*1$(Nbalimmax>8) ;  
EQDeltaprot10('10') .. Deltaprot('10') =e=(min((Pdsporc -Poidsdebut('10'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltaProtA*Log(7)+deltaProtB)*7*Exp( -
(DeltaProtC*(7)**DeltaProtD)*7*(couvbesoin('10') -70))) -((DeltaProtA*Log(7)+deltaProtB)*7*Exp( -
(DeltaProtC *(7)**DeltaProtD)*7*(couvbesoin('10') -70))))+((DeltaProtA*Log(7)+deltaProtB)*(7)*Exp( -
(DeltaProtC*(7)**DeltaProtD)*(7)*(couvbesoin('10') -70)))*(1 -min((Poidsdebut('10') -
Poidsdebut('1'))/(9*(pdsporc -pdsporcelet)/NbalimMax),1)))*1$(Nbalimmax>9) ;  
*                calcul de la quantité de protéine finale   
EQQuantiteProtTotal .. QuantiteProtTotal=e= QuantiteProt -
(Pdsporc*(sum(alinum,Deltaprot(alinum))))/100;  
 
*        Calcul de la quantité de lipide  
*                Calcul de la quantité basale  
EQQuantitelip .. Quantitelip=e=lipA*(pdsporc)**lipB;  
*                Calcul de la proportion à ajouter  
EQDeltalip1('1') ..  Deltalip('1')  =e=  min((Poidsdebut('2') -Poidsdebut('1'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(DeltalipA*Log(1)+deltaLipB)*(1)*Exp( -
(DeltaLipC*(1)**DeltaLipD)*(1)*(couvbesoin('1') -70));  
EQDeltalip2('2') ..  Deltalip('2')  =e= (min((Poidsdebut('3') -Poidsdebut('2'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltalipA*Log(2)+deltaLipB)*(2)*Exp( -
(DeltaLipC*(2)**DeltaLipD)*(2)*(couvbesoin('2') -70))) -((DeltalipA*Log(1)+deltaLipB)*(1)*Exp( -
(DeltaL ipC*(1)**DeltaLipD)*(1)*(couvbesoin('2') -70))))+((DeltalipA*Log(1)+deltaLipB)*(1)*Exp( -
(DeltaLipC*(1)**DeltaLipD)*(1)*(couvbesoin('2') -70)))*(1 -min((Poidsdebut('2') -
Poidsdebut('1'))/((pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>1);  
EQDeltalip3('3') ..  Deltalip('3')  =e= (min((Poidsdebut('4') -Poidsdebut('3'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltalipA*Log(3)+deltaLipB)*(3)*Exp( -
(DeltaLipC*(3)**DeltaLipD)*(3)*(couvbesoin('3') -70))) -((DeltalipA*Log(2)+deltaLipB)*(2)*Exp( -
(DeltaL ipC*(2)**DeltaLipD)*(2)*(couvbesoin('3') -70))))+((DeltalipA*Log(2)+deltaLipB)*(2)*Exp( -
(DeltaLipC*(2)**DeltaLipD)*(2)*(couvbesoin('3') -70)))*(1 -min((Poidsdebut('3') -
Poidsdebut('1'))/(2*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>2);  
EQDeltalip4('4') ..  Deltalip('4')  =e= (min((Poidsdebut('5') -Poidsdebut('4'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltalipA*Log(4)+deltaLipB)*(4)*Exp( -
(DeltaLipC*(4)**DeltaLipD)*(4)*(couvbesoin('4') -70))) -((DeltalipA*Log(3)+deltaLipB)*(3)*Exp( -
(DeltaL ipC*(3)**DeltaLipD)*(3)*(couvbesoin('4') -70))))+((DeltalipA*Log(3)+deltaLipB)*(3)*Exp( -
(DeltaLipC*(3)**DeltaLipD)*(3)*(couvbesoin('4') -70)))*(1 -min((Poidsdebut('4') -
Poidsdebut('1'))/(3*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>3);  
EQDeltalip5('5') ..  Deltalip('5')  =e= (min((Poidsdebut('6') -Poidsdebut('5'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltalipA*Log(5)+deltaLipB)*(5)*Exp( -
(DeltaLipC*(5)**DeltaLipD)*(5)*(couvbesoin('5') -70))) -((DeltalipA*Log(4)+deltaLipB)*(4)*Exp( -
(DeltaL ipC*(4)**DeltaLipD)*(4)*(couvbesoin('5') -70))))+((DeltalipA*Log(4)+deltaLipB)*(4)*Exp( -
(DeltaLipC*(4)**DeltaLipD)*(4)*(couvbesoin('5') -70)))*(1 -min((Poidsdebut('5') -
Poidsdebut('1'))/(4*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>4);  
EQDeltalip6('6') ..  Deltalip('6')  =e= (min((Poidsdebut('7') -Poidsdebut('6'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltalipA*Log(6)+deltaLipB)*(6)*Exp( -
(DeltaLipC*(6)**DeltaLipD)*(6)*(couvbesoin('6') -70))) -((DeltalipA*Log(5)+deltaLipB)*(5)*Exp( -
(DeltaL ipC*(5)**DeltaLipD)*(5)*(couvbesoin('6') -70))))+((DeltalipA*Log(5)+deltaLipB)*(5)*Exp( -
(DeltaLipC*(5)**DeltaLipD)*(5)*(couvbesoin('6') -70)))*(1 -min((Poidsdebut('6') -
Poidsdebut('1'))/(5*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>5);  
EQDeltalip7('7') ..  Deltalip('7')  =e= (min((Poidsdebut('8') -Poidsdebut('7'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(DeltaLipC*(7)**DeltaLipD)*(7)*(couvbesoin('7') -70))) -((DeltalipA*Log(6)+deltaLipB)*(6)*Exp( -
(DeltaL ipC*(6)**DeltaLipD)*(6)*(couvbesoin('7') -70))))+((DeltalipA*Log(6)+deltaLipB)*(6)*Exp( -
(DeltaLipC*(6)**DeltaLipD)*(6)*(couvbesoin('7') -70)))*(1 -min((Poidsdebut('7') -
Poidsdebut('1'))/(6*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>6);  
EQDeltalip8('8') ..  Deltalip('8')  =e= (min((Poidsdebut('9') -Poidsdebut('8'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(DeltaLipC*(7)**DeltaLipD)*(7)*(couvbesoin('8') -70))) -((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(DeltaLipC*(7)**DeltaLipD)*(7)*(couvbesoin('8') -70))))+((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(DeltaLipC*(7)**DeltaLipD)*(7)*(couvbesoin('8') -70)))*(1 -min((Poidsdebut('8') -
Poidsdebut('1'))/(7*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>7);  
EQDeltalip9('9') ..  Deltalip('9')  =e= (min((Poidsdebut('10') -Poidsdebut('9'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(DeltaLipC*(7)**DeltaLipD)*(7)*(couvbesoin('9') -70))) -((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(Delta LipC*(7)**DeltaLipD)*(7)*(couvbesoin('9') -70))))+((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(DeltaLipC*(7)**DeltaLipD)*(7)*(couvbesoin('9') -70)))*(1 -min((Poidsdebut('9') -
Poidsdebut('1'))/(8*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>8);  
EQDeltalip10('10') .. Deltalip('10')=e= (min((Pdsporc -Poidsdebut('10'))/((pdsporc -
pdsporcelet)/NbalimMax),1)*(((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(DeltaLipC*(7)**DeltaLipD)*(7)*(couvbesoin('10') -70))) -((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(DeltaLipC*(7 )**DeltaLipD)*(7)*(couvbesoin('10') -70))))+((DeltalipA*Log(7)+deltaLipB)*(7)*Exp( -
(DeltaLipC*(7)**DeltaLipD)*(7)*(couvbesoin('10') -70)))*(1 -min((Poidsdebut('10') -
Poidsdebut('1'))/(9*(pdsporc -pdsporcelet)/NbalimMax),1)))$(Nbalimmax>9);  
*                calcul de la quantité de lipide finale  
EQQuantitelipTotal .. QuantitelipTotal=e= Quantitelip+ (sum(alinum,Deltalip(alinum)))*pdsporc/100;  
 
EQTMPporc .. TMPporc=e= max(min(((57.43+95.68*QuantiteProtTotal/PVVporc -
62.68*QuantitelipTotal/PVVporc)*60/TVM100),64),50);  
EQprixTMP .. 
prixTMP=e=min(round(((X6TMP*(floor(TMPporc))**6+X5TMP*(floor(TMPporc))**5+X4TMP*(floor
(TMPporc))**4+X3TMP*(floor(TMPporc))**3+X2TMP*(floor(TMPporc))**2+XTMP*(floor(TMPporc
))+CstTMP))*100)/100+TMPporc,64.16) -TMPporc;  
EQprixPoids1(poids)$(Valeurpoidsmax(poids)>=(pdsporc*rendementcarcasse/100)).. 
prixPoidssup(poids)=e=plusvaluePoids(Poids)$(Valeurpoidsmin(poids)<=(pdsporc*rendementcarcasse/1
00));  
EQprixpoids2 .. 
PrixPoids=e=sum(poids$(Valeurpoidsmax(poids)>=(pdsporc*rendementcarcasse/100)),prixpoidssup(poi
ds)); 
 
EQPrixVenteFinal .. PrixVenteFinal=e=PrixVentePorcbase+prixTMP+PrixPoids;  
 
* calcul de la marge brute  
 
EQMbrute .. Mbrute=e=PrixVenteFinal*PdsPorc*RendementCarcasse/100*NbPorc -CoutAlim*NbPorc -
CoutSoin*(PdsPorc -PdsPorcelet)*NbPorc -prixAchat*PdsPorcelet*NbPorc -Nbporc*CoutMainOeuvre;  
 
 
*C) Calcul des rejets  
 
*1) le phosphate  
 
EQQuPingeree .. 
QuPingeree=e=sum(AliNum,QuAlimIngeree(AliNum)*caraformule(AliNum,'P'))*NbPorc/1000;  
EQQuPrejet .. QuPrejet=e=QuPingeree -(QuPdansPorc -QuPdansPorcelet)*NbPorc;  
 
*2) le cuivre  
EQQuCuingeree .. 
QuCuingeree=e=sum(AliNum,QuAlimIngeree(AliNum)*caraformule(AliNum,'Cu'))*NbPorc/1000;  
EQQuCurejet .. QuCurejet=e=QuCuingeree -(QuCudansPorc -QuCudansPorcelet)*NbPorc;  
 
*3) le zinc  
EQQuZningeree .. 
QuZningeree=e=sum(AliNum,QuAlimIngeree(AliNum)*caraformule(AliNum,'Zn'))*NbPorc/1000;  
EQQuZnrejet .. QuZnrejet=e=QuZningeree -(QuZndansPorc -QuZndansPorcelet)*NbPorc;  
 
*4) le méthane entérique  
EQQuCH4Animal .. 
QuCH4Animal=e=670/1000000*(sum(AliNum,QuAlimIngeree(AliNum)*caraformule(AliNum,'ResDc'))
)*NbPorc/55.65;  
 
*5) le méthane des effluents  
 
*calcul du coefficients de digestibilité  
*     calcul des diviseurs afin de les définir (en lien avecQuMOalimUni.lo=1; et QuMSalimUni.lo=1;) .  
EQQuMOalimUni ..  QuMOalimUni=e= 
sum(AliNum,QuAlimIngeree(AliNum)/QuAlimIngTotal*caraformule(AliNum,'MO'));  
EQQuMSalimUni .. QuMSalimUni=e= 
sum(AliNum,QuAlimIngeree(AliNum)/QuAlimIngTotal*caraformule(AliNum,'MS'));;  
EQCoefDigMO .. 
CoefDigMO=e=(0.744+(14.69*(sum(AliNum,QuAlimIngeree(AliNum)/QuAlimIngTotal*caraformule(A
liNum,'EDc')))  
                                  -
0.5*(sum(AliNum,QuAlimIngeree(AliNum)/QuAlimIngTotal*caraformule(AliNum,'NDF')))  
                                  -
1.54*(sum(AliNum,QuAlimIngeree(AliNum)/QuAlimIngTotal*caraformule(AliNum,'MM'))))/QuMSali
mUni)/(QuMOalimUni/QuMSalimUni);  
*     calcul du CH4 émis par les effluents au stockage  
EQQuCH4Rejet .. QuCH4Rejet=e=QuAlimIngTotal*(QuMOalimUni/1000*(100 -
Proplogement('exterieur'))/100)*(1 -
CoefDigMO)*0.67*CapMaxConvCH4*(Proplisier/100*MCFlisier/100+(100 -
PropLisier)/100*MCFfumier/100)*Nbporc;  
 
*6) l'azote  
*     calcul des quantités  
EQQuNingeree .. 
QuNingeree=e=(16/100)*(sum(AliNum,QuAlimIngeree(AliNum)*caraformule(AliNum,'MAT')))*NbPor
c/1000;  
EQQuNrejet .. QuNrejet=e=QuNingeree -((QuNdansPorc -QuNdansPorcelet))*NbPorc;  
*     calcul des quantité d'azote servant à l'émissions de gaz aux différents moment (logement, stockage, 
épandage)  
EQQuRejetNhous(RejetN) ..  
QuRejetNhous(RejetN)=e=QuNrejet*(Proplogement('caillebotis_Integral')/100*EmiHous(RejetN,'cailleb
otis_Integral')  
                                                          
+Proplogement('caillebotis_Partiel')/100*EmiHous(RejetN,'caillebotis_Partiel')  
                                                          
+Proplogement('Litiere_Profonde')/100*EmiHous(RejetN,'litiere_Profonde')  
                                                          +Proplogement('exterieur')/100*EmiHous(RejetN,'exterieur'));  
EQQuRejetNstock(RejetN) ..  QuRejetNstock(RejetN)=e=(QuNrejet -
sum(RejetNp,QuRejetNhous(rejetNp)))*(Proplogement('caillebotis_Integral')/100*Emistock(RejetN,'caill
ebotis_Integral')  
                                                          
+Proplogement('caillebotis_Partiel')/100*Emistock(RejetN,'caillebotis_Partiel')  
                                                          
+Proplogement('Litiere_Profonde')/100*Emistock(RejetN,'litiere_Profonde')  
                                                          +Proplogement('exterieur')/100*Emistock(RejetN,'exterieur'));  
EQQuRejetNepand(RejetNsansNO3) ..  QuRejetNepand(RejetNsansNO3)=e=(QuNrejet -
sum(RejetNp,QuRejetNhous(rejetNp)+QuRejetNstock(RejetNp)))*(Proplogement('caillebotis_Integral')/
100*Emiepand(RejetNsansNO3,'caillebotis_Integral')  
                                                          
+Proplogement('caillebotis_Partiel')/100*Emiepand(RejetNsansNO3,'caillebotis_Partiel')  
                                                          
+Proplogement('Litiere_Profonde')/100*Emiepand(RejetNsansNO3,'litiere_Profonde')  
                                                          
+Proplogement('exterieur')/100*Emiepand(RejetNsansNO3,'exterieur'));  
 
EQQuRejetNepandNO3('NO3') ..  QuRejetNepand('NO3')=e=(QuNrejet -
sum(RejetNp,QuRejetNhous(rejetNp)+QuRejetNstock(RejetNp)) -sum(RejetNsansNO3, 
QuRejetNepand(RejetNsansNO3)))*(Proplogement('caillebotis_Integral')/100*Emiepand('NO3','caillebot
is_Integral')  
                                                          
+Proplogement('caillebotis_Partiel')/100*Emiepand('NO3','caillebotis_Partiel')  
                                                          
+Proplogement('Litiere_Profonde')/100*Emiepand('NO3','litiere_Profonde')  
                                                          +Proplogement('exterieur')/100*Emiepand('NO3','exterieur'));  
 
 
*7)Convertion en rejets réel (en kg)  
EQQuRejetNH3('NH3') .. QuRejet('NH3')=e= 17/14*(QuRejetNhous('NH3')+QuRejetNstock('NH3')+ 
QuRejetNepand('NH3'));  
EQQuRejetN2O('N2O') .. QuRejet('N2O')=e= 44/28*(QuRejetNhous('N2O')+QuRejetNstock('N2O')+ 
QuRejetNepand('N2O'));  
EQQuRejetN2('N2') .. QuRejet('N2')=e= 28/14*(QuRejetNhous('N2')+QuRejetNstock('N2')+ 
QuRejetNepand('N2'));  
EQQuRejetCH4('CH4') .. QuRejet('CH4')=e= QuCH4Rejet+QuCH4Animal;  
EQQuRejetNO3('NO3') .. QuRejet('NO3')=e= 62/14*(QuRejetNhous('NO3')+QuRejetNstock('NO3')+ 
QuRejetNepand('NO3'));  
EQQuRejetPO4('PO4') .. QuRejet('PO4')=e=95/31*QuPrejet*Proplogement('exterieur')/100*EmiPdehors;  
EQQuRejetP2O5('P2O5') .. QuRejet('P2O5')=e=2.29*(QuPrejet -
QuPrejet*Proplogement('exterieur')/100*EmiPdehors);  
EQQuRejetCu('Cu') .. QuRejet('Cu')=e=QuCurejet/1000;  
EQQuRejetZn('Zn') .. QuRejet('Zn')=e=QuZnrejet/1000;  
EQQurejetNferti('N_fertilisant').. QuRejet('N_fertilisant')=e=QuNrejet -
(sum(RejetNp,QuRejetNhous(rejetNp)+QuRejetNstock(RejetNp)+QuRejetNepand(RejetNp)));  
 
*8) Calcul des impacts  
*         de la culture des matières premières  
EQLCAalim(TypeImpactLCA) .. LCAalim(TypeImpactLCA)=e=Sum((AliNum,MP), 
QuAlimIngeree(AliNum)*formule(AliNum,MP)/1000*LCAMP(MP,TypeImpactLCA))/QuAlimIngTotal
; 
*des aliments (sortie usine)  
EQLCASortieUsine(TypeImpactLCA) .. 
LCASortieUsine(TypeImpactLCA)=e=LCAcreaAlim(TypeImpactLCA)+LCAalim(TypeImpactLCA);  
*         des rejets  
EQLCAeffluent(TypeImpactLCA) .. LCAeffluent(TypeImpactLCA)=e=Sum(Rejet, 
Qurejet(rejet)*tablerejet(Rejet,TypeImpactLCA));  
*         du total  
EQLCAtotal(TypeImpactLCA) .. 
LCAtotal(TypeImpactLCA)=e=LCAeffluent(TypeImpactLCA)+LCASortieUsine(TypeImpactLCA)*Qu
AlimIngTotal*Nbporc+LCAindepAlim(TypeImpactLCA)*Nbporc+LCATransAlim(TypeImpactLCA)*Q
uAlimIngTotal*Nbporc+LCANaissagePS(TypeImpactLCA)*NbPorc*P dsporc;  
*EQScaledLCAtotalGES..ScaledLCAtotalGES=e=(LCAtotal('GES') -(287*NbPorc))/(287*NbPorc -
402*NbPorc);  
*EQScaledLCAtotalEutrophisation..ScaledLCAtotalEutrophisation=e=(LCAtotal('Eutrophisation') -
(2.07*NbPorc))/(2.07*NbPorc -2.53*NbPorc);  
 
*9) Calcul de la fonction -objectif  
 
EQZ .. Z=e=0.01*(CoefMbrute*MBrute -0.3*CoefGES*LCAtotal('GES') -
30*CoefEutro*LCAtotal('Eutrophisation'));  
 
Model FonctionObj /All/;  
option dNLP=ipopt;  
option reslim=120000;  
Fonctionobj.optfile=1  
Solve FonctionObj using dNlp maximizing Z;  
 
Display poidsdebut.l,PrixForm.l,Mbrute.l,formule.l,caraformule.l;  
 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
X* 
*                                                     Exportations des résultats vers excel                                                           
* 
*XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
X* 
Scalar ENmoy energie nette moyenne;  
ENmoy=Sum(Alinum$(Alinum.val<NbalimMax+1),Caraformule.l(Alinum,'ENc')*Qualimingeree.l(alinu
m)/QuAlimIngTotal.l);  
display ENmoy  
 
Scalar EDmoy energie digestible moyenne;  
EDmoy=Sum(Alinum$(Alinum.val<NbalimMax+1),Caraformule.l(Alinum,'EDc')*Qualimingeree.l(alinu
m)/QuAlimIngTotal.l);  
display EDmoy  
 
Scalar MATmoy MAT moyenne;  
MATmoy=Sum(Alinum$(Alinum.val<NbalimMax+1),Caraformule.l(Alinum,'MAT')*Qualimingeree.l(al
inum)/QuAlimIngTotal.l);  
display EDmoy  
 
Scalar Couvmoy couverture des besoin en lysine  moyenne;  
Couvmoy=Sum(Alinum$(Alinum.val<NbalimMax+1),CouvBesoin.l(AliNum)*intervallepoids.l(alinum)/
(pdsporc -pdsporcelet));  
display Couvmoy  
 
Scalar IncorpTourtSojaMoy Incorporation tourteau de soja moyenne;  
IncorpTourtSojaMoy=Sum(Alinum$(Alinum.val<NbalimMax+1),formule.l(Alinum,'TourteauSoja48')*Q
ualimingeree.l(alinum)/QuAlimIngTotal.l);  
display IncorpTourtSojaMoy  
 
Scalar IncorpTourtColzaMoy Incorporation tourteau de colza moyenne;  
IncorpTourtColzaMoy=Sum(Alinum$(Alinum.val<NbalimMax+1),formule.l(Alinum,'TourteauColza')*Q
ualimingeree.l(alinum)/QuAlimIngTotal.l);  
display IncorpTourtColzaMoy  
 
Scalar GMQglobal GMQ moyen;  
GMQglobal=(pdsporc -pdsporcelet)/DureeEngraisTotale.l;  
display GMQglobal  
 
Scalar Cout1kgcroit coût alimentaire d'un kilo de croît;  
Cout1kgcroit= CoutAlim.l/(pdsporc -pdsporcelet);  
display Cout1kgcroit  
 
$libinclude XLdump formule.l logiciel \Formulation6.xlsx Resultat!A6:AD16;  
$libinclude XLdump caraformule.l logiciel \Formulation6.xlsx Resultat!A30:AP40;  
$libinclude XLdump Qualimingeree.l logiciel \Formulation6.xlsx Resultat!B55:K56;  
$libinclude XLdump poidsdebut.l logiciel \Formulation6.xlsx Resultat!B57:K58;  
$libinclude XLdump couvbesoin.l logiciel \Formulation6.xlsx Resultat!B60:K61;  
$libinclude XLdump IC.l logiciel \Formulation6.xlsx Resultat!B63:K64;  
$libinclude XLdump DureeEngraissement.l logiciel \Formulation6.xlsx Resultat!B66:K67;  
$libinclude XLdump PrixForm.l logiciel \Formulation6.xlsx Resultat!B70:K71;  
$libinclude XLdump LCAtotal.l logiciel \Formulation6.xlsx Resultat!B77:G78;  
$libinclude XLdump LCASortieUsine.l logiciel \Formulation6.xlsx Resultat!B81:G82;  
$libinclude XLdump Mbrute.l logiciel \Formulation6.xlsx Resultat!B87 dim=0;  
$libinclude XLdump QuantitelipTotal.l logiciel \Formulation6.xlsx Resultat!M62 dim=0;  
$libinclude XLdump QuantiteProtTotal.l logiciel \Formulation6.xlsx Resultat!M59 dim=0;  
$libinclude XLdump QuPingeree.l logiciel \Formulation6.xlsx Resultat!M69 dim=0;  
$libinclude XLdump QuPrejet.l logiciel \Formulation6.xlsx Resultat!M72 dim=0;  
$libinclude XLdump TMPporc.l logiciel \Formulation6.xlsx Resultat!O62 dim=0;  
$libinclude XLdump CoefDigMO.l logiciel \Formulation6.xlsx Resultat!Q62 dim=0;  
$libinclude XLdump ENmoy logiciel \Formulation6.xlsx Resultat!M56 dim=0;  
$libinclude XLdump EDmoy logiciel \Formulation6.xlsx Resultat!M54 dim=0;  
$libinclude XLdump MATmoy logiciel \Formulation6.xlsx Resultat!O54 dim=0;  
$libinclude XLdump QuAlimIngTotal.l logiciel \Formulation6.xlsx Resultat!O56 dim=0;  
$libinclude XLdump Couvmoy logiciel \Formulation6.xlsx Resultat!O59 dim=0;  
$libinclude XLdump QuNingeree.l logiciel \Formulation6.xlsx Resultat!M73 dim=0;  
$libinclude XLdump QuNrejet.l logiciel \Formulation6.xlsx Resultat!M74 dim=0;  
$libinclude XLdump IncorpTourtSojaMoy logiciel \Formulation6.xlsx Resultat!O65 dim=0;  
$libinclude XLdump IncorpTourtColzaMoy logiciel \Formulation6.xlsx Resultat!O68 dim=0;  
 
 
 
 
$libinclude XLdump LCAtotal.l logiciel \Formulation6.xlsx export!J1:O1;  
$libinclude XLdump Mbrute.l logiciel \Formulation6.xlsx export!B3 dim=0;  
$libinclude XLdump QuPingeree.l logiciel \Formulation6.xlsx export!R3 dim=0;  
$libinclude XLdump QuPrejet.l logiciel \Formulation6.xlsx export!S3 dim=0;  
$libinclude XLdump ENmoy logiciel \Formulation6.xlsx export!D3 dim=0;  
$libinclude XLdump EDmoy logiciel \Formulation6.xlsx export!E3 dim=0;  
$libinclude XLdump MATmoy logiciel \Formulation6.xlsx export!C3 dim=0;  
$libinclude XLdump QuAlimIngTotal.l logiciel \Formulation6.xlsx export!G3 dim=0;  
$libinclude XLdump Couvmoy logiciel \Formulation6.xlsx export!H3 dim=0;  
$libinclude XLdump QuNingeree.l logiciel \Formulation6.xlsx export!P3 dim=0;  
$libinclude XLdump QuNrejet.l logiciel \Formulation6.xlsx export!Q3 dim=0;  
$libinclude XLdump IncorpTourtSojaMoy logiciel \Formulation6.xlsx export!T3 dim=0;  
$libinclude XLdump IncorpTourtColzaMoy logiciel \Formulation6.xlsx export!U3 dim=0;  
$libinclude XLdump ICglobal.l logiciel \Formulation6.xlsx export!F3 dim=0;  
$libinclude XLdump GMQglobal logiciel \Formulation6.xlsx export!I3 dim=0;  
$libinclude XLdump Cout1kgcroit logiciel \Formulation6.xlsx export!V3 dim=0;  
 
execute '=shellexecute logiciel \Formulation6.xlsx';