function initPropertyServicesVariables(){
  const scriptProperties = PropertiesService.getScriptProperties();

  // Le gap entre les années pour avoir la bonne date RP (exemple : 2026 -> 1902 (124 ans de gap d'écart))
  scriptProperties.setProperty("GAP_DATE", "124");

  // Propriétés des dates

  scriptProperties.setProperty("GMT", "Europe/Paris");

  scriptProperties.setProperty("DATE_JOURS_MOIS_ANNEE_HEURES_MINUTES", "dd/MM/yyyy HH:mm");
  scriptProperties.setProperty("DATE_JOURS_MOIS_ANNEE", "dd/MM/yyyy");
  scriptProperties.setProperty("DATE_HEURES_MINUTES", "HH:mm");

  // Ne pas toucher, lien de l'API pour les factures

  scriptProperties.setProperty("API_POST", "https://api.jessysztark.com/blackvodsky");
  scriptProperties.setProperty("API_POST_PWD_CHECK", "https://api.jessysztark.com/blackwater/check");
  scriptProperties.setProperty("API_POST_PWD_CHANGE", "https://api.jessysztark.com/blackwater/change");
  scriptProperties.setProperty("API", "https://api.jessysztark.com");

  // Registres

  scriptProperties.setProperty("EMPLOYES_POUVANT_COMMANDER", "Patron|Patronne|Co-Patron|Co-Patronne|Gérant|Gérante|Employé Confirmé|Employée Confirmée");

  // Nom des feuillets

  scriptProperties.setProperty("NOM_FEUILLET_RECAPITULATIF", "Recapitulatif");
  scriptProperties.setProperty("NOM_FEUILLET_VENTE", "Ventes Globales");
  scriptProperties.setProperty("NOM_FEUILLET_COMMANDES", "Commandes");
  scriptProperties.setProperty("NOM_FEUILLET_ACHAT", "Achat");
  scriptProperties.setProperty("NOM_FEUILLET_SORTIE", "Sortie");
  scriptProperties.setProperty("NOM_FEUILLET_HEURE", "Heures de travail");
  scriptProperties.setProperty("NOM_FEUILLET_REGISTRE", "Registre");
  scriptProperties.setProperty("NOM_FEUILLET_DATA", "DATA");

  // Propriétés partenariats dans le tableau vente

  scriptProperties.setProperty("TABLEAU_VENTE_NOM_PARTENARIAT", "Partenariat");
  scriptProperties.setProperty("TABLEAU_VENTE_MONTANT_PARTENARIAT", 0.9);

  // Propriété du pourcentage d'imposition

  scriptProperties.setProperty("POURCENTAGE_IMPOSITION", 0.05);

  scriptProperties.setProperty("RANGE_TABLEAU_VENTE_COLONNE_PRODUIT", "C6:C106");
  scriptProperties.setProperty("RANGE_TABLEAU_VENTE_COLONNE_NOM", "D6:D106");
  scriptProperties.setProperty("RANGE_TABLEAU_VENTE_COLONNE_REMISE", "G6:G106");

  // Propriétés Tableau du feuillet "DATA"

  scriptProperties.setProperty("RANGE_DATA_PRODUIT", "$C$4:$D$79");
  scriptProperties.setProperty("RANGE_DATA_PRODUIT_NOM", "$C$4:$C$79");

  scriptProperties.setProperty("RANGE_DATA_ACHAT", "$G$4:$I$99");

  // Propriétés Tableau du feuillet "Registre"

  scriptProperties.setProperty("RANGE_REGISTRE_NOM", "$B$7:$B$21");
  scriptProperties.setProperty("RANGE_REGISTRE", "$B$7:$D$21");

  // Propriétés des en-têtes des tableaux dans les feuillets 'Ventes Globales', 'Achat', 'Sortie', et les tableaux individuels
  scriptProperties.setProperty("TABLEAU_VENTE_PREMIERE_LIGNE_EXCLUE", "5");
  scriptProperties.setProperty("TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE", "6");
  scriptProperties.setProperty("TABLEAU_VENTE_PREMIERE_COLONNE_INCLUSE", "2");

  // Propriétés Tableaux du feuillet Recapitulatif

  scriptProperties.setProperty("RANGE_TABLEAU_SUBVENTIONS_RECAPITULATIF", "B21:C24");
  scriptProperties.setProperty("RANGE_TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF", "F6:I29");
  scriptProperties.setProperty("TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_COLONNE_DATE", 6);
  scriptProperties.setProperty("TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_COLONNE_MONTANT", 9);
  scriptProperties.setProperty("TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_PREMIERE_LIGNE", 6);
  scriptProperties.setProperty("TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_DERNIERE_LIGNE", 29);

  scriptProperties.setProperty("RANGE_TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF", "F33:I56");
  scriptProperties.setProperty("TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_COLONNE_DATE", 6);
  scriptProperties.setProperty("TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_COLONNE_MONTANT", 9);
  scriptProperties.setProperty("TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_PREMIERE_LIGNE", 33);
  scriptProperties.setProperty("TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_DERNIERE_LIGNE", 56);
  scriptProperties.setProperty("RANGE_TABLEAU_INTERIMAIRES_RECAPITULATIF", "K35:O43");

  scriptProperties.setProperty("LIBELLE_TITRE_RECAPITULATIF", "Saloon de Blackwater Fiche récapitulative impôts - Semaine");
  scriptProperties.setProperty("LIBELLE_TITRE_CELLULE_RECAPITULATIF", "B2");

  // Propriétés Tableau du feuillet "Ventes Globales" et du tableau des ventes individuelles

  scriptProperties.setProperty("RANGE_TABLEAU_EXPORTATIONS_PRODUIT", "L8:N27");
  scriptProperties.setProperty("RANGE_TABLEAU_EXPORTATIONS_QUANTITE", "P8:P27");

  scriptProperties.setProperty("RANGE_TABLEAU_VENTES_GLOBALES", "B6:K414");
  scriptProperties.setProperty("RANGE_TABLEAU_VENTES_GLOBALES_SANS_ID", "B6:J414");

  scriptProperties.setProperty("RANGE_VENTE_PRODUIT", "B6:B106");
  scriptProperties.setProperty("RANGE_VENTE_TABLEAU", "B6:K106");
  scriptProperties.setProperty("RANGE_VENTE_TABLEAU_SANS_ID", "B6:J106");
  scriptProperties.setProperty("RANGE_VENTE_TABLEAU_MONTANT_UNITAIRE", "H6:H106");
  scriptProperties.setProperty("RANGE_VENTE_TABLEAU_MONTANT_TOTAL", "$J6:J106");
  scriptProperties.setProperty("RANGE_VENTE_ID", "K6:K106");
  scriptProperties.setProperty("RANGE_VENTES_GLOBALES_ID", "K6:K414");

  scriptProperties.setProperty("RANGE_TABLEAU_BORDURE_GRISE_GAUCHE", "A1:A107");
  scriptProperties.setProperty("RANGE_TABLEAU_BORDURE_GRISE_DROITE", "A1:V1");
  scriptProperties.setProperty("RANGE_TABLEAU_BORDURE_GRISE_HAUT", "V1:V107");
  scriptProperties.setProperty("RANGE_TABLEAU_BORDURE_GRISE_BAS", "A107:V107");

  scriptProperties.setProperty("RANGE_TABLEAU_VENTE_A_MERGER_COLONNE_K", "K2:K5");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_TITRE_RANGE", "B2:J3");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_TITRE_LIBELLE", "Tableau des ventes hebdomadaires de ");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_TITRE_COULEUR", "#fff2cc");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_TITRE_POLICE", "Lobster");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_REVENUS_RANGE", "B4:G4");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_REVENUS_LIBELLE", "Revenus");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_REVENUS_COULEUR", "#e6b8af");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_TOTAL_RANGE", "H4:I4");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_TOTAL_LIBELLE", "Total");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_TOTAL_COULEUR", "#8e7cc3");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_TOTAL_MONTANT_RANGE", "J4");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_TOTAL_MONTANT_LIBELLE", "[Total]");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_TOTAL_MONTANT_COULEUR", "#d9d2e9");

  scriptProperties.setProperty("TABLEAU_VENTE_PREMIERE_CELLULE", "B6");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_PREMIERE_LIGNE", 6);
  scriptProperties.setProperty("TABLEAU_VENTE_IND_DERNIERE_LIGNE", 106);

  scriptProperties.setProperty("TABLEAU_VENTE_IND_DATE_RANGE", "B5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_DATE_LIBELLE", "Date");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_DATE_COULEUR", "#b6d7a8");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_PRODUIT_RANGE", "C5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_PRODUIT_LIBELLE", "Produit");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_PRODUIT_COULEUR", "#9fc5e8");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_VENDU_PAR_RANGE", "D5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_VENDU_PAR_LIBELLE", "Vendu Par");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_VENDU_PAR_COULEUR", "#dd7e6b");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_DESCRIPTION_RANGE", "E5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_DESCRIPTION_LIBELLE", "Description");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_DESCRIPTION_COULEUR", "#b4a7d6");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_CLIENT_RANGE", "F5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_CLIENT_LIBELLE", "Client");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_CLIENT_COULEUR", "#a2c4c9");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_REMISE_RANGE", "G5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_REMISE_LIBELLE", "Remise ?");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_REMISE_COULEUR", "#d5a6bd");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_MONTANT_UNITAIRE_RANGE", "H5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_MONTANT_UNITAIRE_LIBELLE", "Montant unitaire");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_MONTANT_UNITAIRE_COULEUR", "#ffe599");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_QUANTITE_RANGE", "I5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_QUANTITE_LIBELLE", "Quantité");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_QUANTITE_COULEUR", "#fce5cd");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_MONTANT_TOTAL_RANGE", "J5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_MONTANT_TOTAL_LIBELLE", "Montant total");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_MONTANT_TOTAL_COULEUR", "#f4cccc");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_MONTANT_GLOBAL_RANGE", "J4");

  scriptProperties.setProperty("TABLEAU_VENTE_IND_LIGNE_5_COULEUR_TEXTE", "#ffffee");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_SOUS_TITRE_RANGE", "B5:J5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_SOUS_TITRE_COULEUR_BLANCHES_RANGE", "B5:G5");
  scriptProperties.setProperty("TABLEAU_VENTE_IND_SOUS_TITRE_COULEUR_NOIRES_RANGE", "H5:J5");

  // Tableau Ventes Colonnes

  scriptProperties.setProperty("TABLEAU_VENTE_PREMIERE_COLONNE_EXCLUE", "2");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_DATE", "2");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_PRODUIT", "3");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_NOM", "4");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_DESCRIPTION", "5");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_CLIENT", "6");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_REMISE", "7");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_MONTANT_UNITAIRE", "8");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_QUANTITE", "9");
  scriptProperties.setProperty("TABLEAU_VENTE_DERNIERE_COLONNE_INCLUSE", "10");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_ID", "11");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_ANOTATION_ID", "K");
  scriptProperties.setProperty("TABLEAU_VENTE_COLONNE_CHECKBOX", "12");

  scriptProperties.setProperty("TABLEAU_VENTE_PREMIERE_LIGNE", 6);

  // Tableau Sorties Globales

  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_COLONNE_DATE", 2);
  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_COLONNE_PRODUIT", 3);
  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_COLONNE_SORTIE_PAR", 4);
  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_COLONNE_DESCRIPTION", 5);
  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_COLONNE_MONTANT_UNITAIRE", 6);
  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_COLONNE_QUANTITE", 7);
  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_COLONNE_MONTANT_TOTAL", 8);
  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_COLONNE_ID", 9);

  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_PREMIERE_LIGNE", 6);

  scriptProperties.setProperty("TABLEAU_SORTIES_GLOBALES_RANGE", "B6:I106");
  scriptProperties.setProperty("RANGE_SORTIES_GLOBALES_ID", "I6:I106");

  // Tableau Sorties Individuelles

  scriptProperties.setProperty("TABLEAU_SORTIE_IND_COLONNE_DATE", 13);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_COLONNE_PRODUIT", 14);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_COLONNE_SORTIE_PAR", 15);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_SORTIE_PAR_LIBELLE", "Sortie par")
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_COLONNE_DESCRIPTION", 16);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_COLONNE_MONTANT_UNITAIRE", 17);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_COLONNE_QUANTITE", 18);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_COLONNE_MONTANT_TOTAL", 19);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_COLONNE_ID", 20);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_COLONNE_CHECKBOX", 21);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_TITRE_RANGE", "M2:S3");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_TITRE_LIBELLE", "Sorties de ");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_SOUS_TITRE_MONTANT_DEDUCTIBLE_RANGE", "M4:P4");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_SOUS_TITRE_MONTANT_DEDUCTIBLE_LIBELLE", "Montants déductibles (repas fournis aux employés $100 max. communs / semaines)");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_SOUS_TITRE_TOTAL_RANGE", "Q4:R4");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_LIGNE_SOUS_TITRES", 4);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES", 5);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_PREMIERE_LIGNE", 6);
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_DERNIERE_LIGNE", 26);

  scriptProperties.setProperty("RANGE_TABLEAU_SORTIE_COLONNE_MONTANT_UNITAIRE", "Q6:Q26");
  scriptProperties.setProperty("RANGE_TABLEAU_SORTIE_COLONNE_PRODUIT", "N6:N26");
  scriptProperties.setProperty("RANGE_TABLEAU_SORTIE_COLONNE_NOM", "O6:O26");
  scriptProperties.setProperty("RANGE_SORTIE_TABLEAU_MONTANT_TOTAL", "S6:S26");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_TOTAL_MONTANT_RANGE", "S4");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_PREMIERE_CELLULE", "M6");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_ANOTATION_ID", "T");

  scriptProperties.setProperty("RANGE_TABLEAU_SORTIE_A_MERGER_COLONNE_T", "T2:T5");
  
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES_RANGE", "M5:S5");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_SOUS_TITRE_COULEUR_BLANCHES_RANGE", "M5:P5");
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_SOUS_TITRE_COULEUR_NOIRES_RANGE", "Q5:S5");
  scriptProperties.setProperty("RANGE_SORTIE_TABLEAU_MONTANT_UNITAIRE", "Q6:Q26");
  
  scriptProperties.setProperty("TABLEAU_SORTIE_IND_RANGE", "M6:T26");
  scriptProperties.setProperty("RANGE_SORTIE_TALEAU_ID", "T6:T26");
  scriptProperties.setProperty("RANGE_SORTIE_TABLEAU_SANS_ID", "M6:S26");  

  // Tableau Heures de Travail Colonnes

  scriptProperties.setProperty("TABLEAU_HEURE_DE_TRAVAIL_COLONNE_NOM", "2");
  scriptProperties.setProperty("TABLEAU_HEURE_DE_TRAVAIL_COLONNE_DATE", "3");
  scriptProperties.setProperty("TABLEAU_HEURE_DE_TRAVAIL_COLONNE_ENTREE_CHECKBOX", "4");
  scriptProperties.setProperty("TABLEAU_HEURE_DE_TRAVAIL_COLONNE_SORTIE_CHECKBOX", "5");

  scriptProperties.setProperty("HEURE_DE_TRAVAIL_TABLEAU_RANGE", "B4:E103");

  // Tableau Commandes

  scriptProperties.setProperty("COMMANDES_GLOBALES_PREMIERE_COLONNE", 5); // Colonne E
  scriptProperties.setProperty("COMMANDES_GLOBALES_DERNIERE_COLONNE", 27); // Colonne Z
  scriptProperties.setProperty("COMMANDES_GLOBALES_LIGNE_DATE_COMMANDE", 2);
  scriptProperties.setProperty("COMMANDES_GLOBALES_LIGNE_DATE_RECEPTION", 3);
  scriptProperties.setProperty("COMMANDES_GLOBALES_LIGNE_CHECKBOX_RECEPTION", 4);
  scriptProperties.setProperty("COMMANDES_GLOBALES_LIGNE_CHECKBOX_PAYEE", 5);
  scriptProperties.setProperty("COMMANDES_GLOBALES_LIGNE_NOM_ENTREPRISE",6);
  scriptProperties.setProperty("COMMANDES_GLOBALES_LIGNE_MONTANT",7);
  scriptProperties.setProperty("COMMANDES_GLOBALES_LIGNE_ID",8);

  scriptProperties.setProperty("COMMANDES_GLOBALES_COLONNE_NOM_PRODUIT", 2);
  scriptProperties.setProperty("COMMANDES_GLOBALES_PREMIERE_LIGNE_TABLEAU_PRODUIT", 9);
  scriptProperties.setProperty("COMMANDES_GLOBALES_DERNIERE_LIGNE_TABLEAU_PRODUIT", 90);
 
  scriptProperties.setProperty("COMMANDES_GLOBALES_TABLEAU_RANGE", "E9:Z90");

  scriptProperties.setProperty("COMMANDES_IND_TABLEAU_RANGE", "M33:M59");
  scriptProperties.setProperty("COMMANDES_IND_LIGNE_TITRE_RANGE", "M30:S31");
  scriptProperties.setProperty("COMMANDES_IND_LIGNE_SOUS_TITRE", 32);
  scriptProperties.setProperty("COMMANDES_IND_PREMIERE_LIGNE_TABLEAU", 33);
  scriptProperties.setProperty("COMMANDES_IND_DERNIERE_LIGNE_TABLEAU", 59);

  scriptProperties.setProperty("COMMANDES_IND_LIGNE_SOUS_TITRE_ENTREPRISE_LIBELLE", "Entreprise");
  scriptProperties.setProperty("COMMANDES_IND_LIGNE_SOUS_TITRE_PRODUIT_LIBELLE", "Produit(s)");
  scriptProperties.setProperty("COMMANDES_IND_LIGNE_SOUS_TITRE_DATE_LIBELLE", "Date");
  scriptProperties.setProperty("COMMANDES_IND_LIGNE_SOUS_TITRE_MONTANT_LIBELLE", "Montant");
  scriptProperties.setProperty("COMMANDES_IND_LIGNE_SOUS_TITRE_RECEPTION_LIBELLE", "Réception");
  scriptProperties.setProperty("COMMANDES_IND_LIGNE_SOUS_TITRE_MODIFICATION_LIBELLE", "Modifier");
  scriptProperties.setProperty("COMMANDES_IND_LIGNE_SOUS_TITRE_PAYEE_LIBELLE", "Payée");

  scriptProperties.setProperty("COMMANDES_IND_COLONNE_ENTREPRISE", 13);
  scriptProperties.setProperty("COMMANDES_IND_COLONNE_PRODUIT", 14);
  scriptProperties.setProperty("COMMANDES_IND_COLONNE_DATE_COMMANDE", 15);
  scriptProperties.setProperty("COMMANDES_IND_COLONNE_MONTANT", 16);
  scriptProperties.setProperty("COMMANDES_IND_COLONNE_CHECKBOX_RECUE", 17);
  scriptProperties.setProperty("COMMANDES_IND_COLONNE_CHECKBOX_MODIFIER", 18);
  scriptProperties.setProperty("COMMANDES_IND_COLONNE_CHECKBOX_PAYEE", 19);
  scriptProperties.setProperty("COMMANDES_IND_COLONNE_ID", 20);

  // Tableau Achat

  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_RANGE", "B6:G106");

  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_DATE_PRODUIT_RANGE", "B6:C106");
  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_DATE", 2);
  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_PRODUIT", 3);

  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_QUANTITE_RANGE", "E6:E106");
  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_QUANTITE", 5);

  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_ID_RANGE", "G6:G106");
  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_ID_PRODUCT", 7);
  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_ID_PRODUCT", 8);

  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_RANGE", "B6:G106");

  scriptProperties.setProperty("ACHAT_TABLEAU_DEDUCTIBLE_PREMIERE_LIGNE", 6);


  scriptProperties.setProperty("ACHAT_TABLEAU_NON_DEDUCTIBLE_DATE_PRODUIT_RANGE", "I6:J106");
  scriptProperties.setProperty("ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_DATE", 9);
  scriptProperties.setProperty("ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_PRODUIT", 10);

  scriptProperties.setProperty("ACHAT_TABLEAU_NON_DEDUCTIBLE_QUANTITE_RANGE", "L6:L106");
  scriptProperties.setProperty("ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_QUANTITE", 12);

  scriptProperties.setProperty("ACHAT_TABLEAU_NON_DEDUCTIBLE_ID_RANGE", "N6:N106");
  scriptProperties.setProperty("ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_ID", 14);

  scriptProperties.setProperty("ACHAT_TABLEAU_NON_DEDUCTIBLE_RANGE", "I6:N106");

  // Tableau Carnet de Note

  scriptProperties.setProperty("CARNET_DE_NOTE_TABLEAU_RANGE", "B6:C105");

  // Réunions

  scriptProperties.setProperty("PATRONS", "Louise Martinez|Régis Montout|Roveil Minrosa");

  scriptProperties.setProperty("EN_REUNION", true);

 // Propriétés générales

  scriptProperties.setProperty("COULEUR_GRISE", "#aaaaaa");
  scriptProperties.setProperty("COULEUR_BLANCHE", "#ffffff");
  scriptProperties.setProperty("COULEUR_NOIRE", "#111111");

  scriptProperties.setProperty("POLICE_ARIAL", "Arial");
  scriptProperties.setProperty("POLICE_ARIAL_TYPE", "bold");

  scriptProperties.setProperty("POLICE_TAILLE_ID", "1");
  scriptProperties.setProperty("POLICE_TAILLE_PETITE", "11");
  scriptProperties.setProperty("POLICE_TAILLE_MOYENNE", "14");
  scriptProperties.setProperty("POLICE_TAILLE_MI_GRANDE", "17");
  scriptProperties.setProperty("POLICE_TAILLE_GRANDE", "18");

  scriptProperties.setProperty("FORMAT_DOLLARS", "$#,##0.00");
}