# ADE — Publipostage des avis de coupure (إعذار)

Application **web locale** de publipostage Excel → Word pour générer les avis de
coupure d'eau de l'**Algérienne des Eaux** (Unité de Tlemcen — Agence commerciale
de Mansourah).

Tout le traitement se fait dans le navigateur : **aucune donnée n'est envoyée
sur un serveur**.

## Fonctionnement

1. **Importer le fichier** — déposez la liste de coupure Excel (`.xls` / `.xlsx`).
   La première ligne doit contenir les en-têtes de colonnes.
2. **Associer les colonnes** — reliez chaque colonne Excel aux champs de l'avis
   (nom, n° d'abonné, montant dû…). Une association automatique est proposée.
3. **Choisir les abonnés** — filtrez par montant, n° de facture ou nom, puis
   cochez les abonnés à relancer.
4. **Générer les avis Word** — au choix :
   - un **document unique** (`.docx`) avec un saut de page entre chaque abonné ;
   - un **fichier par abonné** regroupés dans une archive **`.zip`**.

Chaque avis reprend la mise en page officielle (إعذار) avec le **logo ADE dans
l'en-tête** de chaque page.

## Développement

```bash
npm install
npm run dev      # serveur de développement (http://localhost:5173)
npm run build    # build de production dans dist/
npm run preview  # prévisualisation du build
npm run lint     # vérification ESLint
```

## Pile technique

- [Vite](https://vitejs.dev/) (build, dev server)
- [SheetJS / xlsx](https://sheetjs.com/) — lecture des fichiers Excel
- [docx](https://docx.js.org/) — génération des documents Word
- [JSZip](https://stuk.github.io/jszip/) + [FileSaver](https://github.com/eligrey/FileSaver.js) — archive ZIP et téléchargement

Le logo se trouve dans `src/assets/logo.png` (en-tête du Word) et `public/logo.png`
(interface). Pour le remplacer, fournissez un PNG aux mêmes emplacements.
