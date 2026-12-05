# Back-end réservation — Marine Paramoteur (v2)

Version avec **mails stylés (logo + couleurs)** et **boutons Accepter / Refuser** pour Steeve.

## Ce que ça fait
1. Le visiteur réserve sur le site → la ligne est enregistrée dans la Google Sheet.
2. **Steeve reçoit un mail stylé** (logo, couleurs) avec les infos + 2 boutons **Accepter** / **Refuser**.
   S'il a déjà réservé, le mail affiche « ⚠️ déjà réservé X fois ».
3. Le client reçoit un **mail « demande bien reçue »**.
4. Quand Steeve clique **Accepter** → le client reçoit un mail **« vol confirmé »** et la Sheet passe à `Confirmé`.
   S'il clique **Refuser** → le client reçoit un mail pour **reprogrammer** et la Sheet passe à `Refusé`.

> `NOTIF_EMAIL` est sur **ton** mail pour les tests → remets `steeve18x.ms@gmail.com` à la mise en service.

---

## Mise à jour (tu as déjà la Sheet + le 1er script)

1. **Extensions → Apps Script**, efface tout, colle le code **`Code.gs`** ci-dessous.
2. **Enregistre** (disquette).
3. Menu déroulant des fonctions (en haut) → choisis **`autoriser`** → clique **Exécuter**.
   → Google redemande l'autorisation (cette fois pour **envoyer des mails**) : autorise.
   Tu dois recevoir un mail de test « Autorisation OK ». **C'est cette étape qui manquait** (pas de mail avant).
4. **Déployer → Gérer les déploiements** → crayon (modifier) → **Version : Nouvelle version** → **Déployer**.
   ⚠️ Indispensable : sans « Nouvelle version », l'URL `/exec` garde l'ancien code.
   L'URL ne change pas, pas besoin de me la renvoyer.

---

## Code.gs

```javascript
/*** Marine Paramoteur — réservations (v2) ***/
var SHEET_ID    = '1ZSSLnRa46FLOp7CpyGaTfS3huhKiren0oaOO5-4lJTo';
var NOTIF_EMAIL = 'quentincarriere1312@gmail.com';   // TEST — remettre steeve18x.ms@gmail.com en prod
var WEBAPP_URL  = 'https://script.google.com/macros/s/AKfycbwu64Y6PnFZlWKYkNln5snhgtaqL9gmzFYPstrVn0nVQfqIbSVN7zTtLgSPPMZLfi_c/exec';
var LOGO_URL    = 'https://quentin1312.github.io/marine-paramoteur/logo.png';
var NAVY='#0B1F3A', DEEP='#06162E', BLUE='#5DB8EC', CREAM='#F0E9DB';

function autoriser(){
  // À EXÉCUTER UNE FOIS pour autoriser l'envoi de mails.
  MailApp.sendEmail(NOTIF_EMAIL, 'Test Marine Paramoteur', 'Autorisation OK — les mails fonctionnent.');
  SpreadsheetApp.openById(SHEET_ID).getName();
}

function doPost(e){
  try{
    var p = parseBody(e);
    var sh = sheet_();
    var email=(p.email||'').toString().toLowerCase().trim();
    var tel=(p.tel||'').toString().replace(/\D/g,'');
    var rows=sh.getDataRange().getValues(), deja=0;
    for(var i=1;i<rows.length;i++){
      var re=(rows[i][3]||'').toString().toLowerCase().trim();
      var rt=(rows[i][4]||'').toString().replace(/\D/g,'');
      if((email&&re===email)||(tel&&rt===tel)) deja++;
    }
    var id=Utilities.getUuid();
    sh.appendRow([new Date(), p.prenom||'', p.nom||'', p.email||'', p.tel||'', p.formule||'', p.date||'', p.heure||'', 'En attente', id]);
    MailApp.sendEmail({ to:NOTIF_EMAIL, name:'Marine Paramoteur',
      subject:'✈️ Nouvelle réservation — '+(p.prenom||'')+' '+(p.nom||''), htmlBody: mailSteeve(p, deja, id) });
    if(email) MailApp.sendEmail({ to:p.email, name:'Marine Paramoteur',
      subject:'Votre demande de vol — Marine Paramoteur', htmlBody: mailRecu(p) });
    return json_({ok:true});
  }catch(err){ return json_({ok:false, error:String(err)}); }
}

function doGet(e){
  var p=(e&&e.parameter)||{};
  if(p.action && p.id) return HtmlService.createHtmlOutput(pageRetour(p.action, setStatut(p.id,p.action))).setTitle('Marine Paramoteur');
  return HtmlService.createHtmlOutput('<p style="font-family:sans-serif">Marine Paramoteur — réservations.</p>');
}

function sheet_(){
  var ss=SpreadsheetApp.openById(SHEET_ID);
  var sh=ss.getSheetByName('Reservations')||ss.insertSheet('Reservations');
  if(sh.getLastRow()===0) sh.appendRow(['Reçu le','Prénom','Nom','Email','Téléphone','Formule','Date souhaitée','Heure','Statut','ID']);
  if(sh.getRange(1,10).getValue()==='') sh.getRange(1,10).setValue('ID');
  return sh;
}
function parseBody(e){
  if(e&&e.postData&&e.postData.contents){ try{ return JSON.parse(e.postData.contents); }catch(x){} }
  return (e&&e.parameter)||{};
}
function json_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function setStatut(id, action){
  var sh=sheet_(), rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++){
    if((rows[i][9]||'')===id){
      var d={ prenom:rows[i][1], nom:rows[i][2], email:rows[i][3], formule:rows[i][5], date:rows[i][6], heure:rows[i][7] };
      var cur=(rows[i][8]||'').toString();
      if(cur==='Confirmé'||cur==='Refusé') return {found:true, already:true, statut:cur, d:d};
      var statut = action==='accept' ? 'Confirmé' : 'Refusé';
      sh.getRange(i+1,9).setValue(statut);
      if(d.email){
        if(action==='accept') MailApp.sendEmail({to:d.email, name:'Marine Paramoteur', subject:'✅ Votre vol est confirmé — Marine Paramoteur', htmlBody:mailOk(d)});
        else MailApp.sendEmail({to:d.email, name:'Marine Paramoteur', subject:'Votre demande de vol — Marine Paramoteur', htmlBody:mailNon(d)});
      }
      return {found:true, statut:statut, d:d};
    }
  }
  return {found:false};
}

function shell_(inner){
  return '<div style="margin:0;padding:24px 0;background:'+DEEP+';font-family:Arial,Helvetica,sans-serif;">'
   +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td align="center">'
   +'<table role="presentation" width="560" cellpadding="0" cellspacing="0" style="width:560px;max-width:92%;background:'+NAVY+';border-radius:18px;overflow:hidden;border:1px solid rgba(93,184,236,.25);">'
   +'<tr><td align="center" style="padding:26px 24px 10px;">'
   +'<img src="'+LOGO_URL+'" width="84" height="84" alt="Marine Paramoteur" style="display:block;border-radius:50%;">'
   +'<div style="color:'+CREAM+';font-size:20px;font-weight:bold;letter-spacing:2px;margin-top:12px;">MARINE PARAMOTEUR</div>'
   +'<div style="color:'+BLUE+';font-size:12px;letter-spacing:3px;text-transform:uppercase;margin-top:4px;">Aurillac · Cantal</div>'
   +'</td></tr><tr><td style="padding:8px 30px 30px;">'+inner+'</td></tr>'
   +'<tr><td style="padding:16px 30px;background:'+DEEP+';color:#6E869B;font-size:12px;" align="center">Marine Paramoteur — 06 67 53 73 35 · Aérodrome d\'Aurillac</td></tr>'
   +'</table></td></tr></table></div>';
}
function row_(label,val){
  return '<tr><td style="padding:7px 0;color:#9CC6DF;font-size:13px;width:140px;">'+label+'</td>'
   +'<td style="padding:7px 0;color:'+CREAM+';font-size:15px;font-weight:bold;">'+(val||'—')+'</td></tr>';
}
function mailSteeve(p, deja, id){
  var accept=WEBAPP_URL+'?action=accept&id='+encodeURIComponent(id);
  var refuse=WEBAPP_URL+'?action=refuse&id='+encodeURIComponent(id);
  var badge = deja>0
    ? '<div style="margin:0 0 18px;padding:12px 16px;background:rgba(255,170,0,.15);border:1px solid rgba(255,170,0,.5);border-radius:10px;color:#FFD38A;font-size:14px;">⚠️ Ce client a déjà réservé <b>'+deja+'</b> fois.</div>'
    : '<div style="margin:0 0 18px;padding:12px 16px;background:rgba(93,184,236,.12);border:1px solid rgba(93,184,236,.4);border-radius:10px;color:'+BLUE+';font-size:14px;">Nouveau client.</div>';
  var inner='<h1 style="color:'+CREAM+';font-size:22px;margin:6px 0 16px;">Nouvelle demande de réservation</h1>'+badge
    +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0">'
    +row_('Client',(p.prenom||'')+' '+(p.nom||''))+row_('Email',p.email)+row_('Téléphone',p.tel)
    +row_('Vol',p.formule)+row_('Date souhaitée',p.date)+row_('Heure',p.heure)+'</table>'
    +'<p style="color:#9CC6DF;font-size:14px;margin:22px 0 12px;">Peux-tu assurer ce créneau ?</p>'
    +'<table role="presentation" cellpadding="0" cellspacing="0"><tr>'
    +'<td style="padding-right:10px;"><a href="'+accept+'" style="display:inline-block;background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:15px;text-decoration:none;padding:14px 26px;border-radius:999px;">&#10003; Accepter</a></td>'
    +'<td><a href="'+refuse+'" style="display:inline-block;background:transparent;color:#FFB4A0;font-weight:bold;font-size:15px;text-decoration:none;padding:13px 24px;border-radius:999px;border:1px solid rgba(255,120,90,.6);">&#10007; Refuser</a></td>'
    +'</tr></table>'
    +'<p style="color:#6E869B;font-size:12px;margin:18px 0 0;">En cliquant, le client reçoit le mail correspondant et la feuille est mise à jour.</p>';
  return shell_(inner);
}
function mailRecu(p){
  var inner='<h1 style="color:'+CREAM+';font-size:22px;margin:6px 0 10px;">Merci '+(p.prenom||'')+' !</h1>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 18px;">Votre demande de vol est bien reçue. Steeve vérifie la disponibilité et vous recontacte très vite pour confirmer le créneau.</p>'
    +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0">'+row_('Vol',p.formule)+row_('Date souhaitée',p.date)+row_('Heure',p.heure)+'</table>'
    +'<p style="color:#9CC6DF;font-size:13px;margin:20px 0 0;">Une question ? Appelez le 06 67 53 73 35.</p>';
  return shell_(inner);
}
function mailOk(d){
  var inner='<div style="text-align:center;font-size:40px;">&#9989;</div>'
    +'<h1 style="color:'+CREAM+';font-size:23px;margin:8px 0 10px;text-align:center;">Votre vol est confirmé !</h1>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 18px;text-align:center;">Super '+(d.prenom||'')+', on vous attend. Voici votre réservation :</p>'
    +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0">'+row_('Vol',d.formule)+row_('Date',d.date)+row_('Heure',d.heure)+'</table>'
    +'<p style="color:#9CC6DF;font-size:13px;margin:20px 0 0;">Rendez-vous à l\'aérodrome d\'Aurillac. Vêtements chauds et chaussures fermées conseillés. À bientôt dans les airs !</p>';
  return shell_(inner);
}
function mailNon(d){
  var inner='<h1 style="color:'+CREAM+';font-size:22px;margin:6px 0 10px;">Au sujet de votre vol</h1>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 16px;">Bonjour '+(d.prenom||'')+', le créneau demandé ('+(d.date||'')+(d.heure?(' à '+d.heure):'')+') n\'est malheureusement pas possible (disponibilité ou météo).</p>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 18px;">Proposez-nous une autre date, on trouve une solution : répondez à ce mail ou appelez le 06 67 53 73 35.</p>';
  return shell_(inner);
}
function pageRetour(action, r){
  var ok=action==='accept', c=ok?BLUE:'#FF8A6A';
  var titre = !r.found ? 'Réservation introuvable' : r.already ? ('Déjà traité ('+r.statut+')') : ok ? 'Réservation confirmée' : 'Réservation refusée';
  var sous = !r.found ? 'Ce lien n\'est plus valide.' : r.already ? 'Cette demande a déjà été traitée.' : ok ? ('Le client '+(r.d.prenom||'')+' a reçu le mail de confirmation.') : ('Le client '+(r.d.prenom||'')+' a reçu le mail pour reprogrammer.');
  return '<div style="font-family:Arial;background:'+DEEP+';min-height:100vh;margin:0;display:flex;align-items:center;justify-content:center;">'
   +'<div style="background:'+NAVY+';border:1px solid rgba(93,184,236,.3);border-radius:18px;padding:40px;max-width:420px;text-align:center;">'
   +'<img src="'+LOGO_URL+'" width="70" height="70" style="border-radius:50%;">'
   +'<h1 style="color:'+c+';font-size:22px;margin:16px 0 8px;">'+titre+'</h1>'
   +'<p style="color:#C9D7E0;font-size:15px;">'+sous+'</p></div></div>';
}
```

---

## À venir
- **Créneaux horaires** fixes (remplacera le champ heure libre).
- **Espace Steeve** (voir ses vols de la semaine, reprogrammer) + **météo**.
