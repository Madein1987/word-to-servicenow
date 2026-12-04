# Word vers ServiceNow

Application de bureau en français pour transformer un document Word en fragment HTML prêt à coller dans le mode source d’un article ServiceNow. La conversion s’effectue sur votre poste.

## Démarrer dans Visual Studio Code

1. Si vous utilisez l’archive ZIP, extrayez-la. Dans VS Code, choisissez **Fichier → Ouvrir le dossier** et ouvrez **Convertisseur-ServiceNow**.
2. Ouvrez le terminal intégré et lancez la commande ci-dessous. L’application utilise la bibliothèque standard de Python 3.10 ou ultérieur, avec Tkinter. Elle a été testée sous Windows avec Python 3.11.

```powershell
python app.py
```

## Convertir le premier document

1. Cliquez sur **Choisir un fichier…** et sélectionnez **exemples/Réservation de salle.docx**.
2. Cliquez sur **Convertir en HTML**. Le panneau de droite affiche le code complet. **Aperçu local** ouvre une copie dans le navigateur, où vous pouvez déplier les tiroirs.
3. Cliquez sur **Copier tout le HTML** pour coller le fragment dans ServiceNow. Le menu **Enregistrer** propose trois formats.

| Format | Contenu |
| --- | --- |
| HTML ServiceNow (.html) | Fragment HTML en UTF-8, commençant par le bloc de style des cellules. |
| Texte brut (.txt) | Même code, à ouvrir dans un éditeur de texte. |
| Code copiable dans Word (.docx) | Balises et texte sélectionnables. Dans Word, utilisez **Ctrl+A**, puis **Ctrl+C** pour copier le code. |

Le dossier **exemples** contient le Word fictif, son HTML attendu et sa version de code copiable dans Word.

## Règles de lecture

Les styles **TitreN1**, **TitreN2** et **TitreN3** créent les tiroirs. **FinTiroir** ferme le tiroir courant. Un titre Word ordinaire garde son rôle de titre. Les encadrés reprennent les gabarits du référentiel. Une liste immédiatement contiguë à un encadré est considérée comme faisant partie de cet encadré. Un paragraphe ordinaire, même vide, permet de les séparer dans Word.

Les images sont remplacées à leur emplacement par un volet contenant **IMAGE**. Un paragraphe de style **Image** fournit son libellé. Le convertisseur lit le corps du DOCX, les relations utiles et, pour les listes qui le nécessitent, les définitions de numérotation. Il reprend les propriétés de mise en forme disponibles dans ces données.

L’aperçu utilise un fichier temporaire local, avec les liens désactivés et des symboles locaux pour les icônes. Le HTML à copier conserve les liens et les adresses d’icônes prévues par le référentiel. La publication dans ServiceNow se fait en collant le résultat dans votre instance.

## Relancer les tests

Depuis le même terminal, exécutez la commande suivante.

```powershell
python -m unittest discover -s tests -v
```

L’exemple doit produire **deux tiroirs**, **un tableau de trois lignes et deux colonnes**, une liste à **trois niveaux**, et l’horaire **9 h** barré suivi de **9 h 30** en rouge. Les tests complémentaires exercent les trois niveaux de tiroirs, les fermetures explicites, les encadrés, les images, les liens, les cellules fusionnées et les trois formats d’export.
