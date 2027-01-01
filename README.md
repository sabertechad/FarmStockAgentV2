MISE A JOUR — FARM STOCK AGENT PRO

Fichiers a remplacer dans la racine du depot GitHub :
1. app.py
2. catalogue_produits.csv
3. requirements.txt

Le fichier requirements.txt inclut xlrd pour lire les anciens fichiers Campogest .xls.

Modifications principales :
- Lecture separee des tableaux ABONOS et PHYTO dans chaque feuille Stock.
- Detection du code ferme dans le fichier Stock et restriction de l'analyse a la meme ferme Campogest.
- Lecture Campogest par colonnes necessaires, avec priorite a CodigoFinca (et non a Finca).
- Correspondance exacte par nom/alias confirme ou par Codigo1 unique; suppression du rapprochement flou automatique.
- Comparaison dans les deux sens : sortie Stock sans consommation et consommation sans sortie Stock.
- Controle des unites avant comparaison des quantites.
- Journalier compare par date; FIFO compare les cumuls sur la periode choisie.
- Conservation des lignes sources et ajout d'un onglet des produits non rapproches.
- Choix libre des dates de debut et de fin, sans verrouillage sur un mois.

Verification effectuee :
- Compilation Python reussie.
- Lecture du classeur Stock F22 : 2 919 lignes de sortie, 1 523 ABONOS et 1 396 PHYTO, ferme detectee F22.
- Lecture du classeur Campogest converti pour le test : 19 511 lignes, dont 2 016 pour F22.
- Tests de non-confusion entre CodigoFinca et Finca, isolement ferme, rapprochement bidirectionnel, unite differente et formats numeriques reussis.

Note : l'environnement de test ne disposait pas de Streamlit ni de xlrd et n'avait pas d'acces reseau. Le lancement navigateur complet et la lecture directe du .xls original doivent etre confirmes apres deploiement Streamlit Cloud; xlrd est maintenant dans requirements.txt.
