# Back-end réservation — Marine Paramoteur

Le formulaire de réservation est déjà en place sur le site (section **Choisir son vol**).
Pour l'instant il tourne en **mode démo** : il affiche « demande envoyée » mais n'envoie
aucun mail. Pour l'activer pour de vrai, il faut brancher un petit script **Google Apps
Script** (gratuit, sur le compte Google de Steeve). Voici la marche à suivre.

---

## Ce que ça fait une fois branché

1. Le visiteur choisit un vol → remplit **prénom, nom, mail, téléphone, date, heure** → clique **Réserver mon vol**.
2. La réservation est **enregistrée dans une Google Sheet**.
3. Le script envoie **un mail à Steeve** avec tout le détail. S'il reconnaît le mail ou le
   téléphone d'un ancien client, il écrit **« ⚠️ déjà réservé X fois »** (info seulement).
4. Le script envoie **un mail de confirmation au client** (« demande bien reçue »).
5. Steeve recontacte le client pour **confirmer** le créneau (oui / non).

> La **fidélité** (tampons, 5ᵉ vol à −50 %) reste gérée dans l'appli **fidèle.**, pas ici.
> Ici, le « déjà venu X fois » sert juste à prévenir Steeve dans le mail.
> La **météo / reprogrammation** sera faite plus tard.

---

## Étape 1 — Créer la Google Sheet

1. Aller sur https://sheets.google.com → **Nouvelle feuille de calcul**.
2. La renommer par ex. **« Marine Paramoteur — Réservations »**.
3. Renommer le premier onglet (en bas) **`Reservations`** (le script crée l'en-tête tout seul).
4. Copier l'**ID** de la feuille : c'est la longue suite de caractères dans l'URL, entre
   `/d/` et `/edit` :
   `https://docs.google.com/spreadsheets/d/`**`CET_ID_ICI`**`/edit`

## Étape 2 — Coller le script

1. Dans la feuille : menu **Extensions → Apps Script**.
2. Effacer le code présent, coller le code ci-dessous (**`Code.gs`**).
3. Remplacer, tout en haut, `COLLER_ICI_ID_DE_LA_SHEET` par l'ID copié à l'étape 1.
4. Enregistrer (icône disquette).

```javascript
// ===== Marine Paramoteur — réception des réservations =====
var SHEET_ID     = 'COLLER_ICI_ID_DE_LA_SHEET';
var STEEVE_EMAIL = 'steeve18x.ms@gmail.com';

function doPost(e) {
  try {
    var p  = (e && e.parameter) ? e.parameter : {};
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName('Reservations') || ss.insertSheet('Reservations');

    // en-tête si feuille vide
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Reçu le','Prénom','Nom','Email','Téléphone','Formule','Date souhaitée','Heure','Statut']);
    }

    // combien de fois ce client (même mail OU même tél) a déjà réservé ?
    var email = (p.email || '').toString().toLowerCase().trim();
    var tel   = (p.tel   || '').toString().replace(/\D/g, '');
    var rows  = sh.getDataRange().getValues();
    var dejaVenu = 0;
    for (var i = 1; i < rows.length; i++) {
      var rEmail = (rows[i][3] || '').toString().toLowerCase().trim();
      var rTel   = (rows[i][4] || '').toString().replace(/\D/g, '');
      if ((email && rEmail === email) || (tel && rTel === tel)) dejaVenu++;
    }

    // enregistrer la ligne
    sh.appendRow([new Date(), p.prenom || '', p.nom || '', p.email || '', p.tel || '',
                  p.formule || '', p.date || '', p.heure || '', 'À confirmer']);

    // mail à Steeve
    var sujet = 'Réservation — ' + (p.prenom || '') + ' ' + (p.nom || '') + ' (' + (p.formule || '') + ')';
    var corps =
      'Nouvelle demande de réservation :\n\n' +
      'Nom : '              + (p.prenom || '') + ' ' + (p.nom || '') + '\n' +
      'Email : '            + (p.email || '') + '\n' +
      'Téléphone : '        + (p.tel || '') + '\n' +
      'Vol : '              + (p.formule || '') + '\n' +
      'Date souhaitée : '   + (p.date || '') + '   Heure : ' + (p.heure || '') + '\n\n' +
      (dejaVenu > 0 ? ('⚠️ Ce client a DÉJÀ réservé ' + dejaVenu + ' fois.\n') : 'Nouveau client.\n') +
      '\nÀ confirmer : recontacter le client pour valider le créneau.';
    MailApp.sendEmail(STEEVE_EMAIL, sujet, corps);

    // mail de confirmation au client
    if (email) {
      MailApp.sendEmail(p.email, 'Votre demande de vol — Marine Paramoteur',
        'Bonjour ' + (p.prenom || '') + ',\n\n' +
        'Nous avons bien reçu votre demande de réservation :\n' +
        '• Vol : ' + (p.formule || '') + '\n' +
        '• Date souhaitée : ' + (p.date || '') + (p.heure ? (' à ' + p.heure) : '') + '\n\n' +
        'Steeve vous recontacte très vite pour confirmer le créneau.\n\n' +
        'À bientôt dans les airs,\n' +
        'Marine Paramoteur — Aurillac · 06 67 53 73 35');
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
                         .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
                         .setMimeType(ContentService.MimeType.JSON);
  }
}
```

## Étape 3 — Déployer en application web

1. En haut à droite : **Déployer → Nouveau déploiement**.
2. Type (roue dentée) : **Application web**.
3. Réglages :
   - **Exécuter en tant que :** moi (ton compte)
   - **Qui a accès :** **Tout le monde**
4. **Déployer**. Google demande d'**autoriser** (c'est normal : « Autoriser l'accès »
   → choisir le compte → « Avancé » → « Accéder à (non sécurisé) » → Autoriser).
5. Copier l'**URL de l'application web** (elle finit par `/exec`).

## Étape 4 — M'envoyer l'URL

Colle-moi cette URL `.../exec`, je la mets dans le site (une seule ligne : `RESA_URL`),
je pousse, et la réservation envoie les vrais mails.

---

## À venir (plus tard)

- **Créneaux horaires** : quand tu me donnes les horaires possibles, je remplace le champ
  « heure » libre par une liste de créneaux.
- **Météo + reprogrammation** et **espace Steeve** (voir ses vols de la semaine, reprogrammer) :
  phase suivante, sur la même Google Sheet.
