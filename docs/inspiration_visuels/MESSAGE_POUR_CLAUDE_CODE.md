# Message à envoyer à Claude Code (session locale du projet Carnet PMC)

Copiez le texte ci-dessous dans Claude Code. Joignez les 5 images `planche_V1.png` à `planche_V5.png` et mettez les 5 fichiers `theme_V*.json` dans le dossier du projet, par exemple `docs/inspiration_visuels/`.

---

Lis CLAUDE.md. Je veux 5 nouveaux styles de visuels pour mon rapport, inspirés des planches jointes (V1 Minimal clair, V2 Corporate marine, V3 Sombre néon, V4 Pastel doux, V5 Contraste éditorial). Garde mes indicateurs, mes pages et mes règles de calcul tels quels.

1. **Styles (couleurs des visuels)** : ajoute les 5 styles V1 à V5 dans `STYLES` de `outils/generer_classeur.py` (feuille Styles), avec les jetons du tableau ci-dessous. Ils doivent apparaître dans le segment « Style » existant, en plus de A à J.
2. **Couleurs des graphiques** : les séries des histogrammes et des barres doivent suivre le style choisi.
   - Série 1 = carnet, série 2 = échu, séries 3 et 4 = livrables (colonne « séries » du tableau).
   - Si Power BI n'accepte pas une couleur de série par mesure, crée une mesure de couleur par série (« Style série 1 » … « Style série 4 ») et applique-la en mise en forme conditionnelle de la couleur des barres.
   - Sinon, garde des couleurs fixes et applique le thème JSON.
3. **Thèmes JSON** : copie `theme_V1.json` … `theme_V5.json` dans `powerbi/`. Ajoute dans `generer_pbip.py` une option pour choisir le thème importé (paramètre ou constante `THEME_RAPPORT`), à l'endroit où `theme_carnet.json` est copié dans `StaticResources/RegisteredResources`. Indique-moi aussi comment l'importer à la main : Affichage › Thèmes › Parcourir les thèmes.
4. **Formes des visuels, d'après les planches** :
   - histogramme de l'échéancier : colonnes épaisses avec étiquettes au-dessus, sans axe des valeurs ni quadrillage ;
   - barres groupées carnet / échu : barres fines (`innerPadding` 30–35 %), étiquettes en bout de barre, légende en haut à droite ;
   - **anneau** (donutChart) « Composition du carnet » (échus / mois M / mois M+1) sur la page Carnet PMC, à la place de la barre de composition si c'est plus lisible ;
   - matrices produit × zone en **carte de chaleur** : fond dégradé selon le CA (couleur d'accent du style), ligne catégorie sur fond `ligne_categorie`, total en gras ;
   - tableaux avec **pastilles** % échu et **mini-barres** (barres de données) sur le % échu ;
   - cartes de chiffres clés avec une barre d'accent en haut, libellé en majuscules, grand chiffre ; arrondi = colonne « rayon ».
5. **Filtres** : ajoute en haut de chaque page (sous le bandeau, synchronisés comme le segment Style) des segments déroulants **DAS**, **Réseau**, **Zone**, **Catégorie** et **Société**. Les visuels de périmètre qui ont un filtre fixe `Segments[Ordre]` doivent rester cohérents.
6. Régénère (generer_classeur, generer_tmdl, generer_pbip avec `--schemas`), vérifie qu'il n'y a ni erreur de schéma ni référence inconnue, puis mets à jour CLAUDE.md. Rappelle-moi de recopier Carnet_Modele.xlsx (nouveaux styles).

Jetons des 5 styles (ordre des colonnes de la feuille Styles : page, carte, bordure, texte, texte_doux, titre, bandeau, bandeau_texte, bandeau_texte_doux, entete, entete_texte, accent, accent2, echu, echus_fond, ligne_categorie, total_fond) :

| Code | Nom | page | carte | bordure | texte | texte_doux | titre | bandeau | bandeau_texte | bandeau_texte_doux | entete | entete_texte | accent | accent2 | echu | echus_fond | ligne_categorie | total_fond | séries (graphiques) | rayon |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| V1 | Minimal clair | #F7F8FA | #FFFFFF | #E8EAEE | #111827 | #6B7280 | #111827 | #FFFFFF | #111827 | #6B7280 | #F3F4F6 | #374151 | #14B8A6 | #6366F1 | #F97316 | #FFF7ED | #F0FDFA | #F3F4F6 | #14B8A6, #F97316, #94A3B8, #6366F1, #CBD5E1, #0F766E | 14 |
| V2 | Corporate marine | #EEF2F7 | #FFFFFF | #D5DEE9 | #1B2A41 | #5C6B80 | #0F2744 | #0F2744 | #FFFFFF | #A9B8CC | #0F2744 | #FFFFFF | #1F5FAD | #2E8B8B | #C8501E | #FCEFE7 | #EAF1FA | #E4EAF2 | #1F5FAD, #C8501E, #7FA7D9, #2E8B8B, #B8C7DB, #0F2744 | 6 |
| V3 | Sombre néon | #0A0F1E | #121A2E | #22304D | #E5ECFF | #8A97B8 | #FFFFFF | #0D1426 | #FFFFFF | #8A97B8 | #1A2440 | #E5ECFF | #22D3EE | #A78BFA | #FB7185 | #2A1420 | #16213B | #1A2440 | #22D3EE, #FB7185, #A78BFA, #34D399, #475569, #FBBF24 | 12 |
| V4 | Pastel doux | #FAF7F2 | #FFFFFF | #EDE6DA | #3D3A35 | #8A8478 | #3D3A35 | #F3ECE1 | #3D3A35 | #8A8478 | #F3ECE1 | #5A554C | #7FB3A8 | #B3A4D6 | #E8A87C | #FDF1E8 | #EEF6F4 | #F3ECE1 | #7FB3A8, #E8A87C, #B3A4D6, #9BC1E0, #E6D3A3, #C9A6A6 | 18 |
| V5 | Contraste éditorial | #FFFFFF | #FFFFFF | #111111 | #111111 | #555555 | #111111 | #111111 | #FFFFFF | #BBBBBB | #111111 | #FFFFFF | #111111 | #7A7A7A | #E4572E | #FDECE7 | #F2F2F2 | #EDEDED | #111111, #E4572E, #9A9A9A, #555555, #D0D0D0, #2B2B2B | 0 |
