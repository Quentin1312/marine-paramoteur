# Connexion Google Search Console + Google Analytics — marineparamoteur.fr

Objectif : suivre ton référencement Google (Search Console) et les visites du site (Analytics).

⚠️ Important : utilise **le même compte Google** pour les deux.
Tu n'as rien à installer ni à coder — tu copies juste 2 infos et tu me les envoies (à Quentin), je m'occupe du reste sur le site.

---

## 1) Google Search Console (suivi du référencement)

1. Va sur **https://search.google.com/search-console**
2. Connecte-toi avec ton compte Google.
3. En haut à gauche, clique **« Ajouter une propriété »**.
4. Choisis la colonne de **droite : « Préfixe de l'URL »**.
   (Pas la colonne « Domaine » de gauche.)
5. Colle exactement : `https://marineparamoteur.fr`
6. Clique **Continuer**.
7. Dans la fenêtre de validation, choisis la méthode **« Balise HTML »**.
8. Tu vois une ligne qui ressemble à ça :
   `<meta name="google-site-verification" content="xxxxxxxxxxxxxxxxxxxx" />`
9. **Copie cette ligne en entier** et envoie-la à Quentin.
   ➡️ **NE CLIQUE PAS encore sur « Valider ».**
10. Quand Quentin te dit que c'est en place sur le site, reviens sur cette page et clique **« Valider »**. ✅

---

## 2) Google Analytics (suivi des visites — GA4)

1. Va sur **https://analytics.google.com**
2. Connecte-toi avec **le même compte Google**.
3. Si c'est ton premier compte : clique **« Commencer à mesurer »**.
   - Nom du compte : `Marine Paramoteur`
   - Nom de la propriété : `Marine Paramoteur`
   - Renseigne pays (France), devise (EUR), secteur (loisirs/voyages).
4. Crée un **flux de données** de type **« Web »** :
   - URL du site : `https://marineparamoteur.fr`
   - Nom du flux : `Site Marine Paramoteur`
5. Une fois créé, tu vois un **« ID de mesure »** qui commence par **`G-`**
   (exemple : `G-ABCD1234EF`).
6. **Copie ce `G-XXXXXXXXXX`** et envoie-le à Quentin.

---

## Ce que tu dois m'envoyer (à Quentin), en résumé

1. La balise `<meta name="google-site-verification" content="..." />` (étape 1.8)
2. Ton ID de mesure `G-XXXXXXXXXX` (étape 2.5)

Je les mets en place sur le site, je te préviens, et tu n'as plus qu'à cliquer « Valider » dans Search Console.

---

## Après (fait par Quentin)

- Insertion de la balise de validation + du script Analytics dans le site, puis mise en ligne.
- Envoi du **sitemap** `https://marineparamoteur.fr/sitemap.xml` dans Search Console (menu Sitemaps) pour accélérer l'indexation.
- Lien entre Analytics et Search Console pour croiser les données.
