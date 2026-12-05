/*** Marine Paramoteur — réservations (v5 : créneaux + blocage réel) ***/
var SHEET_ID    = '1ZSSLnRa46FLOp7CpyGaTfS3huhKiren0oaOO5-4lJTo';
var NOTIF_EMAIL = 'quentincarriere1312@gmail.com';   // TEST — remettre steeve18x.ms@gmail.com en prod
var WEBAPP_URL  = 'https://script.google.com/macros/s/AKfycbwu64Y6PnFZlWKYkNln5snhgtaqL9gmzFYPstrVn0nVQfqIbSVN7zTtLgSPPMZLfi_c/exec';
var LOGO_URL    = 'https://quentin1312.github.io/marine-paramoteur/logo.png';
var NAVY='#0B1F3A', DEEP='#06162E', BLUE='#5DB8EC', CREAM='#F0E9DB', STUB='#081B33', LINE='rgba(93,184,236,.22)';

/* Dispos de Steeve (06/12/2026) : 7j/7, saison mars→début décembre,
   du lever au coucher du soleil SAUF 12h-15h, 6 vols/jour max, poids max 115 kg.
   Chaque vol bloque sa durée + 30 min (remballage). */
var AURILLAC_LAT = 44.926, AURILLAC_LNG = 2.444;
var MIDI_DEB = 12*60, MIDI_FIN = 15*60;   // créneau midi fermé
var MAX_VOLS_JOUR = 6;
var POIDS_MAX = 115;
var LEAD_MIN = 120;                        // délai mini avant un vol le jour même

/* Durée bloquée par formule (vol + 30 min de remballage), en minutes */
function blockFor_(formule){
  var f = String(formule||'').toLowerCase();
  if(/d.couverte/.test(f)) return 60;      // 20-25 min + 30
  if(/paysage/.test(f))    return 90;      // 45-50 min + 30
  if(/grand\s*cantal/.test(f)) return 90;  // 1 h + 30
  if(/mesure|prestige/.test(f)) return 150;// 1h30-2h + 30
  return 90;                               // accessible / inconnu
}

/** À EXÉCUTER UNE FOIS après déploiement : autorise feuille + mails, remplit une ligne, envoie les 2 mails. */
function test(){
  var fake = { prenom:'Test', nom:'Vol', email:NOTIF_EMAIL, tel:'0601020304',
    date:'2027-04-15', heure:'10:00', formule:'Vol Paysage (test)', poids:'78' };
  var out = doPost({ postData:{ contents: JSON.stringify(fake) } });
  Logger.log(out.getContent());
}
/** Pour vérifier le calcul des créneaux dans l'éditeur. */
function test_slots(){
  Logger.log(JSON.stringify(slotsFor_('2027-04-15','Découverte')));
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
    sh.appendRow([new Date(), p.prenom||'', p.nom||'', p.email||'', p.tel||'', p.formule||'', p.date||'', p.heure||'', 'En attente', id, p.poids||'']);
    sendMail_({ to:NOTIF_EMAIL, name:'Marine Paramoteur',
      subject:'✈️ Nouvelle réservation — '+(p.prenom||'')+' '+(p.nom||''), htmlBody: mailSteeve(p, deja, id) });
    if(email) sendMail_({ to:p.email, name:'Marine Paramoteur',
      subject:'Votre demande de vol — Marine Paramoteur', htmlBody: mailRecu(p) });
    return json_({ok:true});
  }catch(err){ return json_({ok:false, error:String(err)}); }
}

function doGet(e){
  var p=(e&&e.parameter)||{};
  // --- créneaux disponibles (JSONP si callback) ---
  if(p.action==='slots'){
    var out; try{ out=slotsFor_(p.date, p.formule); }catch(err){ out={ok:false, error:String(err)}; }
    var js=JSON.stringify(out);
    if(p.callback) return ContentService.createTextOutput(p.callback+'('+js+')').setMimeType(ContentService.MimeType.JAVASCRIPT);
    return json_(out);
  }
  if(p.action && p.id) return HtmlService.createHtmlOutput(pageRetour(p.action, setStatut(p.id,p.action))).setTitle('Marine Paramoteur');
  var feuille='?'; try{ feuille=SpreadsheetApp.openById(SHEET_ID).getName(); }catch(x){ feuille='ERREUR '+x; }
  return HtmlService.createHtmlOutput('<p style="font-family:sans-serif">Marine Paramoteur — back-end <b>v5</b> en ligne. Feuille : '+feuille+'</p>');
}

/* ===================== CRÉNEAUX ===================== */
function slotsFor_(dateStr, formule){
  dateStr = normDate_(dateStr);
  if(!/^\d{4}-\d{2}-\d{2}$/.test(dateStr||'')) return {ok:false, error:'date invalide'};
  var parts=dateStr.split('-'), y=+parts[0], mo=+parts[1], da=+parts[2];
  if(!inSeason_(mo,da)) return {ok:true, closed:true, reason:'saison', slots:[]};
  var dObj=new Date(y, mo-1, da, 12, 0, 0);
  var sun=sunTimes_(dObj);
  if(!sun) return {ok:true, slots:[]};
  var B=blockFor_(formule);

  // réservations déjà prises ce jour (tout sauf Refusé)
  var sh=sheet_(), rows=sh.getDataRange().getValues(), taken=[], count=0;
  for(var i=1;i<rows.length;i++){
    if(normDate_(rows[i][6])!==dateStr) continue;
    if((rows[i][8]||'').toString()==='Refusé') continue;
    count++;
    var hm=normHeure_(rows[i][7]);
    if(hm!=null) taken.push([hm, hm + blockFor_(rows[i][5])]);
  }
  if(count>=MAX_VOLS_JOUR) return {ok:true, full:true, slots:[], remaining:0};

  // délai mini si c'est aujourd'hui
  var minStart = -1;
  var today = Utilities.formatDate(new Date(),'Europe/Paris','yyyy-MM-dd');
  if(dateStr===today){
    var nowMin = toMin_(Utilities.formatDate(new Date(),'Europe/Paris','HH:mm'));
    minStart = nowMin + LEAD_MIN;
  }

  // fenêtres : [lever,12h) et [15h,coucher]
  var wins=[[sun.rise, MIDI_DEB],[MIDI_FIN, sun.set]];
  var step=30, slots=[];
  for(var w=0; w<wins.length; w++){
    var ws=wins[w][0], we=wins[w][1];
    var start=Math.ceil(ws/step)*step;
    for(var t=start; t+B<=we; t+=step){
      if(minStart>=0 && t<minStart) continue;
      var clash=false;
      for(var k=0;k<taken.length;k++){ if(t < taken[k][1] && taken[k][0] < t+B){ clash=true; break; } }
      if(!clash) slots.push(hhmm_(t));
    }
  }
  return {ok:true, slots:slots, remaining:MAX_VOLS_JOUR-count, rise:hhmm_(sun.rise), set:hhmm_(sun.set), block:B, poidsMax:POIDS_MAX};
}

function inSeason_(mo,da){ return (mo>=3 && mo<=11) || (mo===12 && da<=10); }

/* Lever / coucher du soleil pour Aurillac, en minutes locales (Europe/Paris). */
function sunTimes_(d){
  var rise=sunCalc_(d,true), set=sunCalc_(d,false);
  if(rise==null||set==null) return null;
  var off=parisOffset_(d); // heures
  return { rise: clampMin_(Math.round((rise+off)*60)), set: clampMin_(Math.round((set+off)*60)) };
}
function sunCalc_(d, isRise){
  var rad=Math.PI/180, lat=AURILLAC_LAT, lng=AURILLAC_LNG, zenith=90.833;
  var N=dayOfYear_(d);
  var lngHour=lng/15;
  var t = isRise ? N + ((6 - lngHour)/24) : N + ((18 - lngHour)/24);
  var M = (0.9856*t) - 3.289;
  var L = M + (1.916*Math.sin(M*rad)) + (0.020*Math.sin(2*M*rad)) + 282.634; L=mod_(L,360);
  var RA = Math.atan(0.91764*Math.tan(L*rad))/rad; RA=mod_(RA,360);
  RA = RA + ((Math.floor(L/90)*90) - (Math.floor(RA/90)*90)); RA=RA/15;
  var sinDec=0.39782*Math.sin(L*rad), cosDec=Math.cos(Math.asin(sinDec));
  var cosH=(Math.cos(zenith*rad) - (sinDec*Math.sin(lat*rad))) / (cosDec*Math.cos(lat*rad));
  if(cosH>1||cosH<-1) return null;
  var H = isRise ? 360 - (Math.acos(cosH)/rad) : (Math.acos(cosH)/rad); H=H/15;
  var T = H + RA - (0.06571*t) - 6.622;
  return mod_(T - lngHour, 24); // heures UTC
}
function parisOffset_(d){
  var z=Utilities.formatDate(d,'Europe/Paris','Z'); // ex +0200
  var sign = z.charAt(0)==='-' ? -1 : 1;
  return sign*(parseInt(z.substr(1,2),10) + parseInt(z.substr(3,2),10)/60);
}
function dayOfYear_(d){ var s=new Date(d.getFullYear(),0,0); return Math.floor((d - s)/86400000); }
function mod_(a,b){ return ((a%b)+b)%b; }
function clampMin_(m){ return Math.max(0, Math.min(1439, m)); }
function toMin_(hhmm){ var m=/^(\d{1,2}):(\d{2})/.exec(String(hhmm||'')); return m?(+m[1])*60+(+m[2]):0; }
function hhmm_(min){ var h=Math.floor(min/60), m=min%60; return (h<10?'0':'')+h+':'+(m<10?'0':'')+m; }
function normDate_(v){
  if(v instanceof Date) return Utilities.formatDate(v,'Europe/Paris','yyyy-MM-dd');
  var s=String(v||'').trim(); var m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s); return m?(m[1]+'-'+m[2]+'-'+m[3]):s;
}
function normHeure_(v){
  var s; if(v instanceof Date) s=Utilities.formatDate(v,'Europe/Paris','HH:mm'); else s=String(v||'').trim();
  var m=/^(\d{1,2}):(\d{2})/.exec(s); return m?((+m[1])*60+(+m[2])):null;
}

function sheet_(){
  var ss=SpreadsheetApp.openById(SHEET_ID);
  var sh=ss.getSheetByName('Reservations')||ss.insertSheet('Reservations');
  if(sh.getLastRow()===0) sh.appendRow(['Reçu le','Prénom','Nom','Email','Téléphone','Formule','Date souhaitée','Heure','Statut','ID','Poids (kg)']);
  if(sh.getRange(1,10).getValue()==='') sh.getRange(1,10).setValue('ID');
  if(sh.getRange(1,11).getValue()==='') sh.getRange(1,11).setValue('Poids (kg)');
  return sh;
}
function parseBody(e){
  if(e&&e.postData&&e.postData.contents){ try{ return JSON.parse(e.postData.contents); }catch(x){} }
  return (e&&e.parameter)||{};
}
function json_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sendMail_(m){ m.body = textOf_(m.htmlBody); MailApp.sendEmail(m); }
function textOf_(html){
  return String(html).replace(/<[^>]+>/g,' ').replace(/&#10003;/g,'OK').replace(/&#10007;/g,'X')
    .replace(/&nbsp;/g,' ').replace(/&amp;/g,'&').replace(/\s{2,}/g,' ').trim();
}

function setStatut(id, action){
  var sh=sheet_(), rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++){
    if((rows[i][9]||'')===id){
      var d={ prenom:rows[i][1], nom:rows[i][2], email:rows[i][3], formule:rows[i][5], date:rows[i][6], heure:rows[i][7], poids:rows[i][10] };
      var cur=(rows[i][8]||'').toString();
      if(cur==='Confirmé'||cur==='Refusé') return {found:true, already:true, statut:cur, d:d};
      var statut = action==='accept' ? 'Confirmé' : 'Refusé';
      sh.getRange(i+1,9).setValue(statut);
      if(d.email){
        if(action==='accept') sendMail_({to:d.email, name:'Marine Paramoteur', subject:'✅ Votre vol est confirmé — Marine Paramoteur', htmlBody:mailOk(d)});
        else sendMail_({to:d.email, name:'Marine Paramoteur', subject:'Votre demande de vol — Marine Paramoteur', htmlBody:mailNon(d)});
      }
      return {found:true, statut:statut, d:d};
    }
  }
  return {found:false};
}

/* ---------- Emails : carte d'embarquement ---------- */
function frDate_(s){
  var v = (s instanceof Date) ? Utilities.formatDate(s,'Europe/Paris','yyyy-MM-dd') : String(s||'');
  var m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(v);
  if(!m) return v||'';
  var mois=['janvier','février','mars','avril','mai','juin','juillet','août','septembre','octobre','novembre','décembre'];
  return parseInt(m[3],10)+' '+mois[parseInt(m[2],10)-1]+' '+m[1];
}
function barcode_(){
  var seq=[3,1,2,1,3,2,1,1,3,1,2,3,1,2,1,3,1,1,2,1,3,2,1,3,1,2,1,1,3,1,2,1,3,2,1,1,2,3,1,2], b='';
  for(var i=0;i<seq.length;i++){ b+='<td style="width:'+seq[i]+'px;background:'+(i%2?'transparent':CREAM)+';font-size:0;line-height:0;">&nbsp;</td>'; }
  return '<table role="presentation" cellpadding="0" cellspacing="0" style="height:44px;"><tr>'+b+'</tr></table>';
}
function stat_(l,v){
  return '<td style="padding:0 10px 0 0;vertical-align:top;"><div style="color:#6E8CA8;font-size:9px;letter-spacing:2px;text-transform:uppercase;">'+l+'</div>'
   +'<div style="color:'+CREAM+';font-size:15px;font-weight:bold;font-family:\'Courier New\',monospace;margin-top:3px;">'+(v||'—')+'</div></td>';
}
function path_(){
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:4px 0 2px;"><tr>'
   +'<td style="width:14px;color:'+BLUE+';font-size:16px;line-height:1;">&#9679;</td>'
   +'<td style="border-top:2px dotted '+LINE+';font-size:0;">&nbsp;</td>'
   +'<td style="width:34px;text-align:center;color:'+BLUE+';font-size:20px;line-height:1;">&#9992;&#65039;</td>'
   +'<td style="border-top:2px dotted '+LINE+';font-size:0;">&nbsp;</td>'
   +'<td style="width:14px;color:'+BLUE+';font-size:16px;line-height:1;text-align:right;">&#9873;</td></tr></table>';
}
function grid_(p){
  var passager=(p.prenom||'')+' '+(p.nom||'')+(p.poids?(' · '+p.poids+' kg'):'');
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:14px 0 4px;"><tr>'
   +stat_('Passager',passager)+stat_('Vol',p.formule)+'</tr>'
   +'<tr><td style="height:14px;font-size:0;">&nbsp;</td></tr>'
   +'<tr>'+stat_('Date',frDate_(p.date))+stat_('Heure',p.heure||'à définir')+'</tr></table>';
}
function stubline_(lab,val,col){
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>'
   +'<td style="vertical-align:middle;">'+barcode_()+'</td>'
   +'<td style="vertical-align:middle;text-align:right;"><div style="color:#5E7690;font-size:9px;letter-spacing:2px;">'+lab+'</div>'
   +'<div style="color:'+col+';font-size:13px;font-weight:bold;font-family:\'Courier New\',monospace;">'+val+'</div></td></tr></table>';
}
function shell_(eb, inner, stub){
  return '<div style="margin:0;padding:18px 0;background:'+DEEP+';font-family:Arial,Helvetica,sans-serif;">'
   +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td align="center">'
   +'<table role="presentation" width="540" cellpadding="0" cellspacing="0" style="width:540px;max-width:94%;background:'+NAVY+';border-radius:20px;overflow:hidden;border:1px solid '+LINE+';">'
   +'<tr><td style="padding:20px 26px 14px;border-bottom:1px solid '+LINE+';"><table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>'
     +'<td style="vertical-align:middle;width:50px;"><img src="'+LOGO_URL+'" width="50" height="50" alt="" style="display:block;border-radius:50%;"></td>'
     +'<td style="vertical-align:middle;padding-left:12px;"><div style="color:'+CREAM+';font-size:15px;font-weight:bold;letter-spacing:2px;">MARINE PARAMOTEUR</div>'
       +'<div style="color:'+BLUE+';font-size:10px;letter-spacing:3px;text-transform:uppercase;margin-top:2px;">'+eb+'</div></td>'
     +'<td style="vertical-align:middle;text-align:right;"><div style="color:#6E8CA8;font-size:9px;letter-spacing:2px;">FRÉQUENCE</div>'
       +'<div style="color:'+BLUE+';font-size:14px;font-weight:bold;font-family:\'Courier New\',monospace;">121.500</div></td>'
   +'</tr></table></td></tr>'
   +'<tr><td style="padding:22px 26px 10px;">'+inner+'</td></tr>'
   +'<tr><td style="padding:0;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>'
     +'<td style="width:16px;"><div style="width:26px;height:26px;background:'+DEEP+';border-radius:50%;margin-left:-13px;"></div></td>'
     +'<td style="border-top:2px dashed '+LINE+';font-size:0;">&nbsp;</td>'
     +'<td style="width:16px;"><div style="width:26px;height:26px;background:'+DEEP+';border-radius:50%;margin-right:-13px;"></div></td>'
   +'</tr></table></td></tr>'
   +'<tr><td style="padding:12px 26px 20px;background:'+STUB+';">'+stub+'</td></tr>'
   +'<tr><td style="padding:12px 26px;background:'+DEEP+';color:#5E7690;font-size:11px;text-align:center;">Marine Paramoteur · 06 67 53 73 35 · Aérodrome d\'Aurillac</td></tr>'
   +'</table></td></tr></table></div>';
}

function mailSteeve(p, deja, id){
  var accept=WEBAPP_URL+'?action=accept&id='+encodeURIComponent(id);
  var refuse=WEBAPP_URL+'?action=refuse&id='+encodeURIComponent(id);
  var badge = deja>0
    ? '<div style="margin:0 0 4px;padding:10px 14px;background:rgba(255,170,0,.14);border:1px solid rgba(255,170,0,.5);border-radius:12px;color:#FFD38A;font-size:13px;">&#9888;&#65039; Client fidèle — déjà <b>'+deja+'</b> vol(s) réservé(s).</div>'
    : '<div style="margin:0 0 4px;padding:10px 14px;background:rgba(93,184,236,.1);border:1px solid '+LINE+';border-radius:12px;color:'+BLUE+';font-size:13px;">&#10024; Nouveau passager.</div>';
  var inner='<div style="color:#6E8CA8;font-size:10px;letter-spacing:3px;text-transform:uppercase;">Demande de réservation</div>'
    +'<h1 style="color:'+CREAM+';font-size:22px;margin:6px 0 12px;line-height:1.15;">Un vol à valider</h1>'+badge+path_()+grid_(p)
    +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>'+stat_('Contact',(p.email||'')+(p.tel?('  ·  '+p.tel):''))+'</tr></table>'
    +'<p style="color:#9CC6DF;font-size:14px;margin:16px 0 10px;">Peux-tu assurer ce créneau ?</p>'
    +'<table role="presentation" cellpadding="0" cellspacing="0"><tr>'
    +'<td style="padding-right:10px;"><a href="'+accept+'" style="display:inline-block;background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:15px;text-decoration:none;padding:13px 26px;border-radius:999px;">&#10003;&nbsp; Accepter le vol</a></td>'
    +'<td><a href="'+refuse+'" style="display:inline-block;background:transparent;color:#FFB4A0;font-weight:bold;font-size:15px;text-decoration:none;padding:12px 22px;border-radius:999px;border:1px solid rgba(255,120,90,.6);">&#10007;&nbsp; Refuser</a></td>'
    +'</tr></table>';
  return shell_('Contrôle de vol', inner, stubline_('EMBARQUEMENT',(p.prenom||'').toUpperCase()+' / MP', CREAM));
}
function mailRecu(p){
  var inner='<div style="color:#6E8CA8;font-size:10px;letter-spacing:3px;text-transform:uppercase;">Demande enregistrée</div>'
    +'<h1 style="color:'+CREAM+';font-size:23px;margin:6px 0 10px;line-height:1.15;">Merci '+(p.prenom||'')+' !</h1>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 6px;">Votre demande est bien reçue. Steeve vérifie la disponibilité et vous confirme le créneau très vite.</p>'
    +path_()+grid_(p);
  return shell_('Carte d\'embarquement', inner, stubline_('STATUT','EN ATTENTE', BLUE));
}
function mailOk(d){
  var inner='<div style="color:'+BLUE+';font-size:10px;letter-spacing:3px;text-transform:uppercase;">&#9989; Vol confirmé</div>'
    +'<h1 style="color:'+CREAM+';font-size:23px;margin:6px 0 10px;line-height:1.15;">C\'est confirmé, '+(d.prenom||'')+' !</h1>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 6px;">On vous attend à l\'aérodrome d\'Aurillac. Vêtements chauds et chaussures fermées conseillés.</p>'
    +path_()+grid_(d);
  return shell_('Carte d\'embarquement', inner, stubline_('STATUT','CONFIRMÉ &#10003;', BLUE));
}
function mailNon(d){
  var inner='<div style="color:#FFB4A0;font-size:10px;letter-spacing:3px;text-transform:uppercase;">Vol à reprogrammer</div>'
    +'<h1 style="color:'+CREAM+';font-size:22px;margin:6px 0 10px;line-height:1.15;">Au sujet de votre vol</h1>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 10px;">Bonjour '+(d.prenom||'')+', le créneau du <b>'+frDate_(d.date)+(d.heure?(' à '+d.heure):'')+'</b> n\'est malheureusement pas possible (disponibilité ou météo).</p>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 14px;">Proposez-nous une autre date, on trouve une solution.</p>'
    +'<a href="tel:0667537335" style="display:inline-block;background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:15px;text-decoration:none;padding:13px 26px;border-radius:999px;">Reprogrammer mon vol</a>';
  return shell_('Carte d\'embarquement', inner, stubline_('STATUT','À REPROGRAMMER','#FFB4A0'));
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
