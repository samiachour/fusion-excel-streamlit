# Fusion de fichiers Excel

Application locale Streamlit pour prévisualiser plusieurs classeurs Excel, les
fusionner, sélectionner et renommer les colonnes, puis télécharger le résultat en CSV.

## Lancer l'application

```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Utilisation

1. Chargez au moins deux fichiers `.xlsx` ou `.xlsm` ayant des noms distincts.
2. Choisissez la feuille de chaque classeur et vérifiez son aperçu.
3. Choisissez un fichier de référence. Pour chaque classeur ajouté, sélectionnez
   une colonne dans le résultat courant et sa colonne correspondante dans ce fichier.
   Le résultat de cette étape est disponible pour la jointure suivante.
4. Choisissez pour chaque étape une jointure interne (clés correspondantes seulement)
   ou externe (toutes les clés, y compris celles sans correspondance).
5. Vérifiez le résultat, cochez les colonnes à exporter et modifiez leurs noms si nécessaire.
6. Après sélection et renommage, téléchargez le résultat `Jointure.csv` et,
   si souhaité, la configuration JSON.

Pour réutiliser les réglages, chargez la configuration JSON avec les mêmes noms
de fichiers. Elle mémorise les feuilles, les jointures successives et leurs types,
les colonnes sélectionnées et leurs renommages.

## Tests

```powershell
python -m unittest discover -s tests -v
```
