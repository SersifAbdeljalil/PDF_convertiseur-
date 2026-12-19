# Convertisseur PDF

Mini-projet en HTML, CSS et JavaScript. Le navigateur lit le fichier sur votre appareil. Une connexion Internet est nécessaire pour charger les bibliothèques JavaScript.

## Démarrer

Dans un terminal ouvert dans ce dossier, lancez le serveur statique avec Python 3 :

```powershell
py -m http.server 8000 --bind 127.0.0.1
```

Ouvrez [le convertisseur](http://127.0.0.1:8000/) dans un navigateur récent. Choisissez ou déposez un PDF, sélectionnez un format, puis cliquez sur **Convertir et télécharger**. L’extension Live Server de VS Code permet aussi d’ouvrir `index.html`.

| Format | Résultat |
| --- | --- |
| Word `.docx` | Texte modifiable, avec un saut de page entre les pages sources. |
| PowerPoint `.pptx` | Une image par diapositive, centrée sans recadrage. Fonctionne aussi pour les scans. |
| Texte `.txt` | Texte brut UTF-8. |

Pour Word et TXT, l’ordre du texte dépend de la structure du PDF, notamment pour les documents à plusieurs colonnes. Les pages scannées nécessitent une reconnaissance de caractères (OCR) pour devenir modifiables. Ce projet propose leur export visuel dans PowerPoint.
