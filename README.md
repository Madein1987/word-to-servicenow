# Word vers ServiceNow

Convertissez un document Word (.docx) en HTML à coller dans le mode source d’un article ServiceNow.

[Ouvrir l’aperçu interactif de l’article « Réserver une salle de réunion »](https://madein1987.github.io/word-to-servicenow/)

## Convertisseur Python

[Télécharger l’application Python (.zip)](https://raw.githubusercontent.com/Madein1987/word-to-servicenow/main/Convertisseur-ServiceNow.zip)

Extrayez le ZIP et ouvrez le dossier **Convertisseur-ServiceNow** dans Visual Studio Code. Dans le terminal intégré, lancez `python app.py` avec Python 3.10 ou ultérieur et Tkinter. Un document Word fictif est inclus dans le dossier **exemples**. [Consulter le guide de l’application](Convertisseur-ServiceNow/README.md)

## Convertisseur Excel Power Query

[Télécharger le classeur sans macros (.xlsx)](https://raw.githubusercontent.com/Madein1987/word-to-servicenow/main/Convertisseur-Word-ServiceNow-PowerQuery.xlsx) · [Télécharger le Word fictif (.docx)](https://raw.githubusercontent.com/Madein1987/word-to-servicenow/main/Exemple%20-%20Reservation%20de%20salle.docx)

Dans Excel pour Windows, collez le chemin du document dans la cellule **B8** de la feuille **Conversion**, puis cliquez sur **Données → Actualiser tout**. Quand l’état affiche **HTML prêt**, cliquez sur **Sélectionner le HTML complet** et appuyez sur **Ctrl+C**. Chaque ligne du code occupe une cellule. La copie de la sélection conserve les sauts de ligne et les retraits.
