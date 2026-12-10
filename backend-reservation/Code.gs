var SHEET_ID    = '1ZSSLnRa46FLOp7CpyGaTfS3huhKiren0oaOO5-4lJTo';
var NOTIF_EMAIL = 'quentincarriere1312@gmail.com';
var WEBAPP_URL  = 'https://script.google.com/macros/s/AKfycbwu64Y6PnFZlWKYkNln5snhgtaqL9gmzFYPstrVn0nVQfqIbSVN7zTtLgSPPMZLfi_c/exec';
var LOGO_URL    = 'https://quentin1312.github.io/marine-paramoteur/logo.png';
var NAVY='#0B1F3A', DEEP='#050D1A', HEAD='#11284A', BLUE='#5DB8EC', CREAM='#F0E9DB', STUB='#07152A', MUT='#8CA7C2', LINE='rgba(93,184,236,.22)';

var ESPACE_CODE = 'A_DEFINIR';
var METEO_DAYS  = 3;

var VIDEO_INBOX = 'Marine Paramoteur - Videos a envoyer';
var VIDEO_SENT  = 'Marine Paramoteur - Videos envoyees';
function codeFor_(id){ return String(id||'').replace(/[^0-9A-Za-z]/g,'').slice(0,6).toUpperCase(); }

var AURILLAC_LAT = 44.926, AURILLAC_LNG = 2.444;
var MIDI_DEB = 12*60, MIDI_FIN = 15*60;
var MAX_VOLS_JOUR = 6;
var POIDS_MAX = 115;
var LEAD_MIN = 120;

function blockFor_(formule){
  var f = String(formule||'').toLowerCase();
  if(/d.couverte/.test(f)) return 60;
  if(/paysage/.test(f))    return 90;
  if(/grand\s*cantal/.test(f)) return 90;
  if(/mesure|prestige/.test(f)) return 150;
  return 90;
}

function test(){
  var fake = { prenom:'Test', nom:'Vol', email:NOTIF_EMAIL, tel:'0601020304',
    date:'2027-04-15', heure:'10:00', formule:'Vol Paysage (test)', poids:'78' };
  var out = doPost({ postData:{ contents: JSON.stringify(fake) } });
  Logger.log(out.getContent());
}
function test_slots(){
  Logger.log(JSON.stringify(slotsFor_('2027-04-15','Découverte')));
}

function doPost(e){
  try{
    var p = parseBody(e);
    if(String(p.type||'')==='notify') return handleNotify_(p);
    if(String(p.type||'')==='contact') return handleContact_(p);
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
    sh.appendRow([new Date(), p.prenom||'', p.nom||'', p.email||'', p.tel||'', p.formule||'', p.date||'', p.heure||'', 'En attente', id, p.poids||'', codeFor_(id), '']);
    sendMail_({ to:NOTIF_EMAIL, name:'Marine Paramoteur',
      subject:'✈️ Nouvelle réservation — '+(p.prenom||'')+' '+(p.nom||''), htmlBody: mailSteeve(p, deja, id) });
    if(email) sendMail_({ to:p.email, name:'Marine Paramoteur',
      subject:'Votre demande de vol — Marine Paramoteur', htmlBody: mailRecu(p) });
    return json_({ok:true});
  }catch(err){ return json_({ok:false, error:String(err)}); }
}

function ouvertureSheet_(){
  var ss=SpreadsheetApp.openById(SHEET_ID);
  var sh=ss.getSheetByName('Ouverture')||ss.insertSheet('Ouverture');
  if(sh.getLastRow()===0) sh.appendRow(['Inscrit le','Email','Prévenu le']);
  return sh;
}

function handleNotify_(p){
  try{
    var email=String(p.email||'').toLowerCase().trim();
    if(!/.+@.+\..+/.test(email)) return json_({ok:false, error:'email'});
    var sh=ouvertureSheet_();
    var rows=sh.getDataRange().getValues(), deja=false;
    for(var i=1;i<rows.length;i++){ if(String(rows[i][1]||'').toLowerCase().trim()===email){ deja=true; break; } }
    if(!deja) sh.appendRow([new Date(), email, '']);
    try{ sendMail_({ to:email, name:'Marine Paramoteur',
      subject:'Vous serez prévenu(e) — Marine Paramoteur', htmlBody: mailNotifyConfirm_() }); }catch(x){}
    return json_({ok:true});
  }catch(err){ return json_({ok:false, error:String(err)}); }
}

function mailNotifyConfirm_(){
  return ''
   +'<div style="background:'+DEEP+';padding:24px 0;font-family:Georgia,\'Times New Roman\',serif;">'
   +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td align="center">'
   +'<table role="presentation" width="520" cellpadding="0" cellspacing="0" style="width:520px;max-width:94%;background:'+NAVY+';border-radius:16px;overflow:hidden;border:1px solid '+LINE+';">'
   +'<tr><td style="background:'+HEAD+';padding:22px 26px;" align="center">'
     +'<img src="'+LOGO_URL+'" width="44" height="44" style="border-radius:50%;display:block;margin:0 auto 8px;">'
     +'<div style="color:'+CREAM+';font-size:13px;letter-spacing:.16em;text-transform:uppercase;">Marine Paramoteur</div></td></tr>'
   +'<tr><td style="padding:28px;color:'+CREAM+';text-align:center;">'
     +'<div style="font-size:24px;color:'+BLUE+';font-weight:bold;margin-bottom:12px;">C’est noté !</div>'
     +'<p style="font-size:15px;line-height:1.6;color:'+CREAM+';margin:0;">Vous êtes sur la liste. Dès l’ouverture des vols au-dessus du Cantal, vous recevrez un e-mail pour réserver votre baptême en paramoteur, au départ de l’aérodrome d’Aurillac.</p>'
     +'<p style="font-size:13px;color:'+MUT+';margin:18px 0 0;">À très vite dans le ciel. ✈️</p>'
   +'</td></tr></table></td></tr></table></div>';
}

function notifierOuverture(siteUrl){
  var url = siteUrl || 'https://quentin1312.github.io/marine-paramoteur/';
  var sh=ouvertureSheet_();
  var rng=sh.getDataRange(), vals=rng.getValues(), n=0;
  for(var i=1;i<vals.length;i++){
    var email=String(vals[i][1]||'').toLowerCase().trim();
    if(!email || vals[i][2]) continue;
    try{
      sendMail_({ to:email, name:'Marine Paramoteur',
        subject:'🪂 C’est ouvert — réservez votre vol', htmlBody: mailOuverture_(url) });
      sh.getRange(i+1,3).setValue(new Date()); n++;
    }catch(x){}
    Utilities.sleep(400);
  }
  Logger.log('Ouverture : '+n+' mails envoyés');
  return n;
}

function mailOuverture_(url){
  return ''
   +'<div style="background:'+DEEP+';padding:24px 0;font-family:Georgia,\'Times New Roman\',serif;">'
   +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td align="center">'
   +'<table role="presentation" width="520" cellpadding="0" cellspacing="0" style="width:520px;max-width:94%;background:'+NAVY+';border-radius:16px;overflow:hidden;border:1px solid '+LINE+';">'
   +'<tr><td style="background:'+HEAD+';padding:22px 26px;" align="center">'
     +'<img src="'+LOGO_URL+'" width="44" height="44" style="border-radius:50%;display:block;margin:0 auto 8px;">'
     +'<div style="color:'+CREAM+';font-size:13px;letter-spacing:.16em;text-transform:uppercase;">Marine Paramoteur</div></td></tr>'
   +'<tr><td style="padding:28px;color:'+CREAM+';text-align:center;">'
     +'<div style="font-size:26px;color:'+BLUE+';font-weight:bold;margin-bottom:12px;">Les vols sont ouverts !</div>'
     +'<p style="font-size:15px;line-height:1.6;color:'+CREAM+';margin:0 0 22px;">Le moment est venu de décoller. Réservez dès maintenant votre vol découverte en paramoteur au-dessus du Cantal, au départ de l’aérodrome d’Aurillac.</p>'
     +'<a href="'+esc_(url)+'" style="background:'+BLUE+';color:'+DEEP+';text-decoration:none;font-weight:bold;font-size:16px;padding:14px 30px;border-radius:999px;">Réserver mon vol</a>'
   +'</td></tr></table></td></tr></table></div>';
}

function handleContact_(p){
  try{
    sendMail_({ to:NOTIF_EMAIL, name:'Marine Paramoteur',
      subject:'✉️ Question site — '+(p.nom||'Visiteur'), htmlBody: mailContact_(p) });
    return json_({ok:true});
  }catch(err){ return json_({ok:false, error:String(err)}); }
}

function mailContact_(p){
  var nom=esc_(p.nom||'—'), contact=esc_(p.contact||'—'), formule=esc_(p.formule||'—'), msg=esc_(p.message||'').replace(/\n/g,'<br>');
  var reply = /@/.test(String(p.contact||'')) ? String(p.contact) : '';
  return ''
   +'<div style="background:'+DEEP+';padding:24px 0;font-family:Georgia,\'Times New Roman\',serif;">'
   +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td align="center">'
   +'<table role="presentation" width="540" cellpadding="0" cellspacing="0" style="width:540px;max-width:94%;background:'+NAVY+';border-radius:16px;overflow:hidden;border:1px solid '+LINE+';">'
   +'<tr><td style="background:'+HEAD+';padding:20px 26px;">'
     +'<img src="'+LOGO_URL+'" width="34" height="34" style="vertical-align:middle;border-radius:50%;"> '
     +'<span style="color:'+CREAM+';font-size:13px;letter-spacing:.14em;text-transform:uppercase;vertical-align:middle;">Message du site</span></td></tr>'
   +'<tr><td style="padding:26px 28px;color:'+CREAM+';">'
     +'<div style="font-size:22px;color:'+BLUE+';font-weight:bold;margin-bottom:16px;">Une question d’un visiteur</div>'
     +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="font-size:14px;color:'+CREAM+';">'
       +'<tr><td style="padding:6px 0;color:'+MUT+';width:120px;">Nom</td><td style="padding:6px 0;">'+nom+'</td></tr>'
       +'<tr><td style="padding:6px 0;color:'+MUT+';">Contact</td><td style="padding:6px 0;">'+contact+'</td></tr>'
       +'<tr><td style="padding:6px 0;color:'+MUT+';">Formule</td><td style="padding:6px 0;">'+formule+'</td></tr>'
     +'</table>'
     +'<div style="margin-top:16px;padding:16px 18px;background:'+STUB+';border-left:3px solid '+BLUE+';border-radius:0 10px 10px 0;font-size:15px;line-height:1.55;color:'+CREAM+';">'+msg+'</div>'
     +(reply?'<div style="margin-top:18px;"><a href="mailto:'+esc_(reply)+'" style="background:'+BLUE+';color:'+DEEP+';text-decoration:none;font-weight:bold;font-size:14px;padding:12px 22px;border-radius:999px;">Répondre</a></div>':'')
   +'</td></tr></table></td></tr></table></div>';
}

function doGet(e){
  var p=(e&&e.parameter)||{};
  if(p.action==='slots'){
    var out; try{ out=slotsFor_(p.date, p.formule); }catch(err){ out={ok:false, error:String(err)}; }
    var js=JSON.stringify(out);
    if(p.callback) return ContentService.createTextOutput(p.callback+'('+js+')').setMimeType(ContentService.MimeType.JAVASCRIPT);
    return json_(out);
  }
  if(p.action==='weather'){
    var wout={ok:true, days:weatherData_()};
    var wjs=JSON.stringify(wout);
    if(p.callback) return ContentService.createTextOutput(p.callback+'('+wjs+')').setMimeType(ContentService.MimeType.JAVASCRIPT);
    return json_(wout);
  }
  if(p.action==='espace'){
    var eout=espaceApi_(p);
    var ejs=JSON.stringify(eout);
    if(p.callback) return ContentService.createTextOutput(p.callback+'('+ejs+')').setMimeType(ContentService.MimeType.JAVASCRIPT);
    return json_(eout);
  }
  if(p.espace!==undefined){
    if(String(p.espace)!==ESPACE_CODE) return HtmlService.createHtmlOutput(espaceLogin_(String(p.espace)!=='')).setTitle('Espace Steeve');
    if(p.setdate) setWeather_(p.setdate, p.verdict, p.note);
    if(p.editid) editFlight_(p.editid, p.heure, p.tel);
    if(p.reschedid) reschedule_(p.reschedid, p.reason);
    if(p.addflight) addManualFlight_(p);
    return HtmlService.createHtmlOutput(espacePage_()).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT).setTitle('Espace Steeve — Marine Paramoteur');
  }
  if(p.action==='ics' && p.id){
    var ic=icsForId_(p.id);
    if(!ic) return ContentService.createTextOutput('').setMimeType(ContentService.MimeType.TEXT);
    return ContentService.createTextOutput(ic).setMimeType(ContentService.MimeType.ICAL).downloadAsFile('vol-paramoteur.ics');
  }
  if(p.action==='reschedule' && p.id) return HtmlService.createHtmlOutput(pageRetour('reschedule', reschedule_(p.id, p.reason))).setTitle('Marine Paramoteur');
  if(p.action && p.id) return HtmlService.createHtmlOutput(pageRetour(p.action, setStatut(p.id,p.action,p.reason))).setTitle('Marine Paramoteur');
  var feuille='?'; try{ feuille=SpreadsheetApp.openById(SHEET_ID).getName(); }catch(x){ feuille='ERREUR '+x; }
  return HtmlService.createHtmlOutput('<p style="font-family:sans-serif">Marine Paramoteur — back-end <b>v7</b> en ligne. Feuille : '+feuille+'</p>');
}

function slotsFor_(dateStr, formule){
  dateStr = normDate_(dateStr);
  if(!/^\d{4}-\d{2}-\d{2}$/.test(dateStr||'')) return {ok:false, error:'date invalide'};
  var parts=dateStr.split('-'), y=+parts[0], mo=+parts[1], da=+parts[2];
  if(!inSeason_(mo,da)) return {ok:true, closed:true, reason:'saison', slots:[]};
  var dObj=new Date(y, mo-1, da, 12, 0, 0);
  var sun=sunTimes_(dObj);
  if(!sun) return {ok:true, slots:[]};
  var B=blockFor_(formule);

  var sh=sheet_(), rows=sh.getDataRange().getValues(), taken=[], count=0;
  for(var i=1;i<rows.length;i++){
    if(normDate_(rows[i][6])!==dateStr) continue;
    if((rows[i][8]||'').toString()==='Refusé') continue;
    count++;
    var hm=normHeure_(rows[i][7]);
    if(hm!=null) taken.push([hm, hm + blockFor_(rows[i][5])]);
  }
  if(count>=MAX_VOLS_JOUR) return {ok:true, full:true, slots:[], remaining:0};

  var minStart = -1;
  var today = Utilities.formatDate(new Date(),'Europe/Paris','yyyy-MM-dd');
  if(dateStr===today){
    var nowMin = toMin_(Utilities.formatDate(new Date(),'Europe/Paris','HH:mm'));
    minStart = nowMin + LEAD_MIN;
  }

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

function sunTimes_(d){
  var rise=sunCalc_(d,true), set=sunCalc_(d,false);
  if(rise==null||set==null) return null;
  var off=parisOffset_(d);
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
  return mod_(T - lngHour, 24);
}
function parisOffset_(d){
  var z=Utilities.formatDate(d,'Europe/Paris','Z');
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
function heureStr_(v){
  if(v instanceof Date) return Utilities.formatDate(v,'Europe/Paris','HH:mm');
  var s=String(v||'').trim(); var m=/^(\d{1,2}):(\d{2})/.exec(s);
  return m?(('0'+m[1]).slice(-2)+':'+m[2]):'';
}

function sheet_(){
  var ss=SpreadsheetApp.openById(SHEET_ID);
  var sh=ss.getSheetByName('Reservations')||ss.insertSheet('Reservations');
  if(sh.getLastRow()===0) sh.appendRow(['Reçu le','Prénom','Nom','Email','Téléphone','Formule','Date souhaitée','Heure','Statut','ID','Poids (kg)','Code vidéo','Vidéo envoyée le','Rappel J-3 le']);
  if(sh.getRange(1,10).getValue()==='') sh.getRange(1,10).setValue('ID');
  if(sh.getRange(1,11).getValue()==='') sh.getRange(1,11).setValue('Poids (kg)');
  if(sh.getRange(1,12).getValue()==='') sh.getRange(1,12).setValue('Code vidéo');
  if(sh.getRange(1,13).getValue()==='') sh.getRange(1,13).setValue('Vidéo envoyée le');
  if(sh.getRange(1,14).getValue()==='') sh.getRange(1,14).setValue('Rappel J-3 le');
  return sh;
}
function parseBody(e){
  if(e&&e.postData&&e.postData.contents){ try{ return JSON.parse(e.postData.contents); }catch(x){} }
  return (e&&e.parameter)||{};
}
function json_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sendMail_(m){
  m.body = textOf_(m.htmlBody);
  m.htmlBody = '<!DOCTYPE html><html lang="fr"><head><meta charset="utf-8">'
    +'<meta name="viewport" content="width=device-width,initial-scale=1">'
    +'<meta name="color-scheme" content="dark">'
    +'<meta name="supported-color-schemes" content="dark">'
    +'<style>:root{color-scheme:dark;supported-color-schemes:dark;}body{margin:0;padding:0;background:'+NAVY+';}</style></head>'
    +'<body style="margin:0;padding:0;background:'+NAVY+';">'+m.htmlBody+'</body></html>';
  MailApp.sendEmail(m);
}
function textOf_(html){
  return String(html).replace(/<[^>]+>/g,' ').replace(/&#10003;/g,'OK').replace(/&#10007;/g,'X')
    .replace(/&nbsp;/g,' ').replace(/&amp;/g,'&').replace(/\s{2,}/g,' ').trim();
}

function setStatut(id, action, reason){
  var sh=sheet_(), rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++){
    if((rows[i][9]||'')===id){
      var d={ id:(rows[i][9]||''), prenom:rows[i][1], nom:rows[i][2], email:rows[i][3], formule:rows[i][5], date:rows[i][6], heure:rows[i][7], poids:rows[i][10] };
      var cur=(rows[i][8]||'').toString();
      if(cur==='Confirmé'||cur==='Refusé') return {found:true, already:true, statut:cur, d:d};
      var statut = action==='accept' ? 'Confirmé' : 'Refusé';
      sh.getRange(i+1,9).setValue(statut);
      if(d.email){
        if(action==='accept'){ var ics=icsBlob_(d); sendMail_({to:d.email, name:'Marine Paramoteur', subject:'✅ Votre vol est confirmé — Marine Paramoteur', htmlBody:mailOk(d), attachments: ics?[ics]:[]}); }
        else sendMail_({to:d.email, name:'Marine Paramoteur', subject:'Votre demande de vol — Marine Paramoteur', htmlBody:mailNon(d, reason)});
      }
      return {found:true, statut:statut, d:d};
    }
  }
  return {found:false};
}

function frDate_(s){
  var v = (s instanceof Date) ? Utilities.formatDate(s,'Europe/Paris','yyyy-MM-dd') : String(s||'');
  var m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(v);
  if(!m) return v||'';
  var mois=['janvier','février','mars','avril','mai','juin','juillet','août','septembre','octobre','novembre','décembre'];
  return parseInt(m[3],10)+' '+mois[parseInt(m[2],10)-1]+' '+m[1];
}
function barcode_(){
  var seq=[3,1,2,1,3,2,1,1,3,1,2,3,1,2,1,3,1,1,2,1,3,2,1,3,1,2,1,1,3,1,2,1,3,2], b='';
  for(var i=0;i<seq.length;i++){ b+='<td style="width:'+seq[i]+'px;background:'+(i%2?'transparent':CREAM)+';font-size:0;line-height:0;">&nbsp;</td>'; }
  return '<table role="presentation" cellpadding="0" cellspacing="0" style="height:40px;"><tr>'+b+'</tr></table>';
}
function stat_(l,v,col){
  return '<td width="50%" valign="top" style="padding:0 8px 0 0;">'
   +'<div style="color:'+MUT+';font-size:10px;letter-spacing:2px;text-transform:uppercase;font-family:Arial,sans-serif;">'+l+'</div>'
   +'<div style="color:'+(col||CREAM)+';font-size:16px;font-weight:bold;font-family:Georgia,\'Times New Roman\',serif;margin-top:4px;line-height:1.25;">'+(v||'—')+'</div></td>';
}
function path_(){
  var seg='<td valign="middle" style="font-size:0;line-height:0;padding:0 7px;"><div style="border-top:2px dotted '+LINE+';font-size:0;line-height:0;height:0;">&nbsp;</div></td>';
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:10px 0 4px;"><tr>'
   +'<td width="14" valign="middle" align="center" style="color:'+BLUE+';font-size:13px;line-height:14px;">&#9679;</td>'
   +seg
   +'<td width="26" valign="middle" align="center" style="color:'+BLUE+';font-size:16px;line-height:14px;">&#9992;</td>'
   +seg
   +'<td width="14" valign="middle" align="center" style="color:'+BLUE+';font-size:14px;line-height:14px;">&#9873;</td></tr></table>';
}
function grid_(p){
  var passager=(p.prenom||'')+' '+(p.nom||'')+(p.poids?('  ·  '+p.poids+' kg'):'');
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:16px 0 6px;">'
   +'<tr>'+stat_('Passager',passager)+stat_('Vol',p.formule)+'</tr>'
   +'<tr><td colspan="2" style="height:16px;font-size:0;line-height:0;">&nbsp;</td></tr>'
   +'<tr>'+stat_('Date',frDate_(p.date))+stat_('Heure',heureStr_(p.heure)||'à définir',BLUE)+'</tr></table>';
}
function pmrBlock_(p){
  if(!(p && (p.pmr==='oui' || p.pmr===true))) return '';
  var lines='';
  if(p.pmrMob)  lines+='Situation : '+p.pmrMob+'<br>';
  if(p.pmrAuto) lines+='Autonome pour s\'installer : '+p.pmrAuto+'<br>';
  if(p.pmrAcc)  lines+='Accompagnant sur place : '+p.pmrAcc;
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:4px 0 2px;"><tr>'
   +'<td bgcolor="#0E2238" style="background:#0E2238;border:1px solid '+LINE+';border-radius:12px;padding:12px 15px;font-family:Arial,sans-serif;">'
   +'<div style="color:'+BLUE+';font-size:12px;font-weight:bold;letter-spacing:1px;text-transform:uppercase;">&#9855; PMR / mobilité réduite</div>'
   +'<div style="color:#C9D7E0;font-size:13px;margin-top:6px;line-height:1.5;">'+(lines||'Passager à mobilité réduite.')+'</div></td></tr></table>';
}
function cameraBlock_(p){
  if(!(p && p.camera && /oui/i.test(String(p.camera)))) return '';
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:4px 0 2px;"><tr>'
   +'<td bgcolor="#0E2238" style="background:#0E2238;border:1px solid '+LINE+';border-radius:12px;padding:12px 15px;font-family:Arial,sans-serif;">'
   +'<div style="color:'+BLUE+';font-size:12px;font-weight:bold;letter-spacing:1px;text-transform:uppercase;">&#127909; Caméra embarquée — option +30 &euro;</div>'
   +'<div style="color:#C9D7E0;font-size:13px;margin-top:6px;line-height:1.5;">Le passager a demandé la vidéo et les photos embarquées de son vol.</div></td></tr></table>';
}
function stubline_(lab,val,col){
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>'
   +'<td valign="middle">'+barcode_()+'</td>'
   +'<td valign="middle" align="right" style="padding-left:12px;"><div style="color:'+MUT+';font-size:9px;letter-spacing:2px;font-family:Arial,sans-serif;">'+lab+'</div>'
   +'<div style="color:'+col+';font-size:14px;font-weight:bold;font-family:Georgia,serif;margin-top:2px;white-space:nowrap;">'+val+'</div></td></tr></table>';
}
function flightTimes_(d){
  var iso=(d.date instanceof Date)?Utilities.formatDate(d.date,'Europe/Paris','yyyy-MM-dd'):String(d.date||'');
  var mm=/^(\d{4})-(\d{2})-(\d{2})/.exec(iso); if(!mm) return null;
  var mins=normHeure_(d.heure); if(mins==null) return null;
  var dur=blockFor_(d.formule)||90;
  var start=new Date(+mm[1],+mm[2]-1,+mm[3],Math.floor(mins/60),mins%60,0);
  return { start:start, end:new Date(start.getTime()+dur*60000) };
}
function icsEsc_(s){ return String(s||'').replace(/([,;\\])/g,'\\$1').replace(/\r?\n/g,'\\n'); }
function icsText_(d){
  var ft=flightTimes_(d); if(!ft) return null;
  var z=function(x){ return Utilities.formatDate(x,'UTC',"yyyyMMdd'T'HHmmss'Z'"); };
  return ['BEGIN:VCALENDAR','VERSION:2.0','PRODID:-//Marine Paramoteur//FR','CALSCALE:GREGORIAN','METHOD:PUBLISH',
    'BEGIN:VEVENT','UID:'+(d.id||Utilities.getUuid())+'@marine-paramoteur','DTSTAMP:'+z(new Date()),
    'DTSTART:'+z(ft.start),'DTEND:'+z(ft.end),
    'SUMMARY:'+icsEsc_('Vol paramoteur — '+(d.formule||'Marine Paramoteur')),
    'LOCATION:'+icsEsc_('Aérodrome d\'Aurillac, Cantal'),
    'DESCRIPTION:'+icsEsc_('Votre vol découverte en paramoteur avec Marine Paramoteur. Contact : 06 67 53 73 35.'),
    'BEGIN:VALARM','TRIGGER:-P1D','ACTION:DISPLAY','DESCRIPTION:Rappel vol paramoteur','END:VALARM',
    'END:VEVENT','END:VCALENDAR'].join('\r\n');
}
function icsBlob_(d){
  var t=icsText_(d); if(!t) return null;
  return Utilities.newBlob(t,'text/calendar;charset=utf-8;method=PUBLISH','vol-paramoteur.ics');
}
function icsForId_(id){
  var sh=sheet_(), rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++){
    if((rows[i][9]||'')===id) return icsText_({ id:id, prenom:rows[i][1], nom:rows[i][2], formule:rows[i][5], date:rows[i][6], heure:rows[i][7] });
  }
  return null;
}
function gcalUrl_(d){
  var ft=flightTimes_(d); if(!ft) return '';
  var z=function(x){ return Utilities.formatDate(x,'UTC',"yyyyMMdd'T'HHmmss'Z'"); };
  var prm={action:'TEMPLATE', text:'Vol paramoteur — '+(d.formule||''), dates:z(ft.start)+'/'+z(ft.end),
    location:'Aérodrome d\'Aurillac, Cantal', details:'Vol découverte en paramoteur avec Marine Paramoteur. 06 67 53 73 35.'};
  return 'https://calendar.google.com/calendar/render?'+Object.keys(prm).map(function(k){return k+'='+encodeURIComponent(prm[k]);}).join('&');
}
function calBtn_(d){
  var ics = d.id ? (WEBAPP_URL+'?action=ics&id='+encodeURIComponent(d.id)) : '';
  var g=gcalUrl_(d);
  if(!ics && !g) return '';
  var primary = ics || g;
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:24px 0 2px;"><tr><td style="background:rgba(93,184,236,.06);border:1px solid '+LINE+';border-radius:16px;padding:22px 24px;">'
   +'<div style="color:'+BLUE+';font-size:10px;letter-spacing:2px;text-transform:uppercase;font-family:Arial,sans-serif;">Ne manquez pas votre vol</div>'
   +'<div style="color:'+CREAM+';font-size:17px;font-weight:bold;margin:7px 0 15px;font-family:Georgia,serif;">Ajoutez le rendez-vous à votre agenda</div>'
   +'<table role="presentation" cellpadding="0" cellspacing="0"><tr><td bgcolor="'+BLUE+'" style="background:'+BLUE+';border-radius:999px;">'
   +'<a href="'+primary+'" style="display:inline-block;color:'+DEEP+';font-weight:bold;font-size:15px;text-decoration:none;padding:14px 32px;font-family:Arial,sans-serif;">Ajouter à mon calendrier</a></td></tr></table>'
   +(ics&&g?('<div style="color:'+MUT+';font-size:12px;margin-top:13px;font-family:Arial,sans-serif;">Vous utilisez Google&#8239;? <a href="'+g+'" style="color:'+BLUE+';text-decoration:none;font-weight:bold;">Ajouter à Google Agenda</a></div>'):'')
   +'</td></tr></table>';
}

function shell_(eb, inner, stub){
  var BANNER='https://quentin1312.github.io/marine-paramoteur/mail-banner.jpg';
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="'+NAVY+'" style="background:'+NAVY+';margin:0;"><tr><td align="center" style="padding:0;">'
   +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="'+NAVY+'" style="width:100%;max-width:900px;background:'+NAVY+';">'
   +'<tr><td style="padding:0;font-size:0;line-height:0;"><img src="'+BANNER+'" width="100%" alt="Marine Paramoteur — le Cantal vu du ciel" style="display:block;width:100%;height:auto;border:0;"></td></tr>'
   +'<tr><td bgcolor="'+HEAD+'" style="background:'+HEAD+';padding:18px 30px;">'
     +'<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>'
       +'<td width="48" valign="middle"><img src="'+LOGO_URL+'" width="48" height="48" alt="" style="display:block;border-radius:50%;"></td>'
       +'<td valign="middle" style="padding-left:13px;"><div style="color:'+CREAM+';font-size:17px;font-weight:bold;letter-spacing:2px;font-family:Arial,sans-serif;">MARINE PARAMOTEUR</div>'
         +'<div style="color:'+BLUE+';font-size:10px;letter-spacing:3px;text-transform:uppercase;margin-top:3px;font-family:Arial,sans-serif;">'+eb+'</div></td>'
       +'<td valign="middle" align="right"><div style="color:'+MUT+';font-size:9px;letter-spacing:2px;font-family:Arial,sans-serif;">FRÉQUENCE</div>'
         +'<div style="color:'+BLUE+';font-size:15px;font-weight:bold;font-family:Georgia,serif;margin-top:2px;">121.500</div></td>'
     +'</tr></table></td></tr>'
   +'<tr><td style="padding:30px 30px 14px;">'+inner+'</td></tr>'
   +'<tr><td style="padding:4px 30px;"><div style="border-top:2px dashed '+LINE+';font-size:0;line-height:0;">&nbsp;</div></td></tr>'
   +'<tr><td bgcolor="'+STUB+'" style="background:'+STUB+';padding:20px 30px;">'+stub+'</td></tr>'
   +'<tr><td bgcolor="'+DEEP+'" style="background:'+DEEP+';padding:18px 30px;color:'+MUT+';font-size:11px;text-align:center;font-family:Arial,sans-serif;">Marine Paramoteur · <a href="tel:0667537335" style="color:'+MUT+';text-decoration:none;">06 67 53 73 35</a> · Aérodrome d\'Aurillac · Cantal'
     +'<div style="margin-top:9px;color:#4E6A86;font-size:10px;line-height:1.5;">Vos coordonnées servent uniquement à organiser votre vol. Elles ne sont ni revendues ni utilisées pour du démarchage. Correction ou suppression sur simple demande à steeve18x.ms@gmail.com.</div></td></tr>'
   +'</table></td></tr></table>';
}
function mailSteeve(p, deja, id){
  var accept=WEBAPP_URL+'?action=accept&id='+encodeURIComponent(id);
  var refuse=WEBAPP_URL+'?action=refuse&id='+encodeURIComponent(id);
  var badge = deja>0
    ? '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:2px 0 6px;"><tr><td width="4" bgcolor="#E6A94B" style="background:#E6A94B;font-size:0;line-height:0;">&nbsp;</td><td style="padding:9px 14px;color:#F0C98A;font-size:13px;font-family:Arial,sans-serif;">&#9873;&nbsp; Client fidèle — déjà <b>'+deja+'</b> vol(s) réservé(s).</td></tr></table>'
    : '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:2px 0 6px;"><tr><td width="4" bgcolor="'+BLUE+'" style="background:'+BLUE+';font-size:0;line-height:0;">&nbsp;</td><td style="padding:9px 14px;color:'+BLUE+';font-size:13px;font-family:Arial,sans-serif;">Nouveau passager.</td></tr></table>';
  var inner='<div style="color:'+MUT+';font-size:10px;letter-spacing:3px;text-transform:uppercase;font-family:Arial,sans-serif;">Demande de réservation</div>'
    +'<div style="color:'+CREAM+';font-size:24px;font-weight:bold;margin:7px 0 13px;font-family:Georgia,serif;">Un vol à valider</div>'
    +badge+path_()+grid_(p)+pmrBlock_(p)+cameraBlock_(p)
    +'<div style="margin-top:4px;"><div style="color:'+MUT+';font-size:10px;letter-spacing:2px;text-transform:uppercase;font-family:Arial,sans-serif;">Contact</div>'
      +'<div style="margin-top:4px;font-family:Georgia,serif;font-size:14px;">'
        +(p.email?('<a href="mailto:'+p.email+'" style="color:'+CREAM+';text-decoration:none;">'+p.email+'</a>'):'')
        +(p.tel?('<span style="color:'+MUT+';">&nbsp;&nbsp;&middot;&nbsp;&nbsp;</span><a href="tel:'+String(p.tel).replace(/[^0-9+]/g,'')+'" style="color:'+BLUE+';text-decoration:none;font-weight:bold;">'+p.tel+'</a>'):'')
      +'</div></div>'
    +'<div style="margin-top:10px;color:'+MUT+';font-size:11px;font-family:Arial,sans-serif;">Code vidéo (nom du fichier à déposer) : <b style="color:'+BLUE+';font-size:13px;font-family:Georgia,serif;letter-spacing:1px;">'+codeFor_(id)+'</b></div>'
    +'<p style="color:#A9C7DE;font-size:14px;margin:18px 0 12px;font-family:Arial,sans-serif;">Peux-tu assurer ce créneau ?</p>'
    +'<table role="presentation" cellpadding="0" cellspacing="0"><tr>'
    +'<td style="padding-right:10px;"><a href="'+accept+'" style="display:inline-block;background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:15px;text-decoration:none;padding:13px 26px;border-radius:999px;font-family:Arial,sans-serif;">&#10003;&nbsp; Accepter le vol</a></td>'
    +'<td><a href="'+refuse+'" style="display:inline-block;color:#FFB4A0;font-weight:bold;font-size:15px;text-decoration:none;padding:12px 22px;border-radius:999px;border:1px solid rgba(255,120,90,.6);font-family:Arial,sans-serif;">&#10007;&nbsp; Refuser</a></td>'
    +'</tr></table>';
  return shell_('Contrôle de vol', inner, stubline_('EMBARQUEMENT',(p.prenom||'').toUpperCase()+' / MP', CREAM));
}
function mailRecu(p){
  var inner='<div style="color:'+MUT+';font-size:10px;letter-spacing:3px;text-transform:uppercase;font-family:Arial,sans-serif;">Demande enregistrée</div>'
    +'<div style="color:'+CREAM+';font-size:25px;font-weight:bold;margin:7px 0 11px;font-family:Georgia,serif;">Merci '+(p.prenom||'')+' !</div>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 4px;font-family:Arial,sans-serif;">Votre demande est bien reçue. Steeve vérifie la disponibilité et vous confirme le créneau très vite.</p>'
    +path_()+grid_(p);
  return shell_('Carte d\'embarquement', inner, stubline_('STATUT','EN ATTENTE', BLUE));
}
function mailOk(d){
  var inner='<div style="color:'+BLUE+';font-size:10px;letter-spacing:3px;text-transform:uppercase;font-family:Arial,sans-serif;">&#10003; Vol confirmé</div>'
    +'<div style="color:'+CREAM+';font-size:24px;font-weight:bold;margin:7px 0 11px;font-family:Georgia,serif;">C\'est confirmé, '+(d.prenom||'')+' !</div>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 4px;font-family:Arial,sans-serif;">On vous attend à l\'aérodrome d\'Aurillac. Vêtements chauds et chaussures fermées conseillés.</p>'
    +path_()+grid_(d)+calBtn_(d);
  return shell_('Carte d\'embarquement', inner, stubline_('STATUT','CONFIRMÉ', BLUE));
}
function mailNon(d, reason){
  var rtxt = reason==='meteo' ? 'à cause de la météo' : reason==='technique' ? 'à cause d\'un imprévu technique' : 'pour des raisons de disponibilité ou de météo';
  var inner='<div style="color:#FFB4A0;font-size:10px;letter-spacing:3px;text-transform:uppercase;font-family:Arial,sans-serif;">Vol à reprogrammer</div>'
    +'<div style="color:'+CREAM+';font-size:23px;font-weight:bold;margin:7px 0 10px;font-family:Georgia,serif;">Au sujet de votre vol</div>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 10px;font-family:Arial,sans-serif;">Bonjour '+(d.prenom||'')+', le créneau du <b>'+frDate_(d.date)+(heureStr_(d.heure)?(' à '+heureStr_(d.heure)):'')+'</b> n\'est malheureusement pas possible '+rtxt+'.</p>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 14px;font-family:Arial,sans-serif;">Proposez-nous une autre date, on trouve une solution.</p>'
    +'<a href="tel:0667537335" style="display:inline-block;background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:15px;text-decoration:none;padding:13px 26px;border-radius:999px;font-family:Arial,sans-serif;">Reprogrammer mon vol</a>'
    +path_()+grid_(d);
  return shell_('Carte d\'embarquement', inner, stubline_('STATUT','À REPROGRAMMER','#FFB4A0'));
}

function meteoSheet_(){
  var ss=SpreadsheetApp.openById(SHEET_ID);
  var sh=ss.getSheetByName('Meteo')||ss.insertSheet('Meteo');
  if(sh.getLastRow()===0) sh.appendRow(['Date','Verdict','Note','Maj le']);
  return sh;
}
function meteoOverrides_(){
  var sh=meteoSheet_(), rows=sh.getDataRange().getValues(), o={};
  for(var i=1;i<rows.length;i++){ var d=normDate_(rows[i][0]); if(d) o[d]={verdict:normState_(rows[i][1]), note:String(rows[i][2]||'')}; }
  return o;
}
function setWeather_(date, verdict, note){
  date=normDate_(date); if(!/^\d{4}-\d{2}-\d{2}$/.test(date||'')) return;
  verdict=String(verdict||'').toLowerCase();
  var sh=meteoSheet_(), rows=sh.getDataRange().getValues(), found=-1;
  for(var i=1;i<rows.length;i++){ if(normDate_(rows[i][0])===date){ found=i; break; } }
  if(verdict==='auto'||verdict===''){ if(found>0) sh.deleteRow(found+1); return; }
  var row=[date, normState_(verdict), note||'', new Date()];
  if(found>0) sh.getRange(found+1,1,1,4).setValues([row]);
  else sh.appendRow(row);
}
function editFlight_(id, heure, tel){
  if(!id) return;
  var sh=sheet_(), rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++){
    if((rows[i][9]||'')===id){
      if(heure!=null && heure!==''){ var hm=normHeure_(heure); sh.getRange(i+1,8).setValue(hm!=null?hhmm_(hm):heure); }
      if(tel!=null && tel!=='') sh.getRange(i+1,5).setValue(tel);
      return;
    }
  }
}
function fetchForecast_(){
  var cache=CacheService.getScriptCache(), key='openmeteo_v1', c=cache.get(key);
  if(c) return JSON.parse(c);
  var url='https://api.open-meteo.com/v1/forecast?latitude='+AURILLAC_LAT+'&longitude='+AURILLAC_LNG
    +'&daily=windspeed_10m_max,windgusts_10m_max,precipitation_sum,weathercode&timezone=Europe%2FParis&forecast_days=7';
  try{
    var res=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
    if(res.getResponseCode()!==200) return null;
    var j=JSON.parse(res.getContentText());
    cache.put(key, JSON.stringify(j), 10800);
    return j;
  }catch(e){ return null; }
}
function autoVerdict_(wind,gust,precip){
  if(gust==null) return 'mid';
  precip=precip||0;
  if(gust>=35 || precip>=5) return 'no';
  if(gust<=20 && wind<=15 && precip<1) return 'ok';
  return 'mid';
}
function normState_(v){ v=String(v||'').toLowerCase(); if(v==='favorable')return 'ok'; if(v==='defavorable'||v==='défavorable')return 'no'; if(v==='limite')return 'mid'; return (v==='ok'||v==='mid'||v==='no')?v:'mid'; }
function stateLabel_(s){ s=normState_(s); return s==='ok'?'Favorable':s==='no'?'Non recommandé':'Conditions limites'; }
function esc_(s){ return String(s==null?'':s).replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function weatherData_(){
  var fc=fetchForecast_(), ov=meteoOverrides_(), tz='Europe/Paris', base=new Date(), days=[];
  var names=['','Lun','Mar','Mer','Jeu','Ven','Sam','Dim'];
  for(var i=0;i<METEO_DAYS;i++){
    var dt=new Date(base.getTime()); dt.setDate(base.getDate()+i);
    var ds=Utilities.formatDate(dt,tz,'yyyy-MM-dd');
    var dow=Number(Utilities.formatDate(dt,tz,'u')), dnum=Number(Utilities.formatDate(dt,tz,'d'));
    var wind=null,gust=null,precip=null,code=null,auto='mid';
    if(fc&&fc.daily&&fc.daily.time){
      var k=fc.daily.time.indexOf(ds);
      if(k>=0){ wind=Math.round(fc.daily.windspeed_10m_max[k]); gust=Math.round(fc.daily.windgusts_10m_max[k]); precip=fc.daily.precipitation_sum[k]; code=fc.daily.weathercode[k]; auto=autoVerdict_(wind,gust,precip); }
    }
    var state=auto, source='auto', note='';
    if(ov[ds]){ state=ov[ds].verdict; source='steeve'; note=ov[ds].note; }
    days.push({ date:ds, day:(names[dow]+' '+dnum), state:state, label:stateLabel_(state), wind:wind, gust:gust, precip:precip, code:code, note:note, source:source, _auto:auto });
  }
  return days;
}

function espaceApi_(p){
  if(String(p.code||'')!==ESPACE_CODE) return {ok:true, auth:false};
  if(p.setdate) setWeather_(p.setdate, p.verdict, p.note);
  if(p.editid) editFlight_(p.editid, p.heure, p.tel);
  return {ok:true, auth:true, metaDays:METEO_DAYS, days:weatherData_(), flights:flightsList_()};
}
function flightsList_(){
  var sh=sheet_(), rows=sh.getDataRange().getValues();
  var tz='Europe/Paris', today=Utilities.formatDate(new Date(),tz,'yyyy-MM-dd');
  var lim=new Date(); lim.setDate(lim.getDate()+7); var limS=Utilities.formatDate(lim,tz,'yyyy-MM-dd');
  var items=[];
  for(var r=1;r<rows.length;r++){
    var ds=normDate_(rows[r][6]); if(!ds||ds<today||ds>limS) continue;
    items.push({ds:ds, dateFr:frDate_(ds), hm:(normHeure_(rows[r][7])!=null?hhmm_(normHeure_(rows[r][7])):''), who:((rows[r][1]||'')+' '+(rows[r][2]||'')).trim(), formule:rows[r][5], statut:(rows[r][8]||''), tel:rows[r][4], id:(rows[r][9]||'')});
  }
  items.sort(function(a,b){ return (a.ds+(a.hm||'')).localeCompare(b.ds+(b.hm||'')); });
  return items;
}
function wbtn_(ds,val,lab,active,color){
  var href=WEBAPP_URL+'?espace='+encodeURIComponent(ESPACE_CODE)+'&setdate='+ds+'&verdict='+val;
  var bg=active?color:'transparent', fg=active?'#07152A':CREAM, bd=active?color:LINE;
  return '<a href="'+href+'" target="_top" style="display:inline-block;text-decoration:none;font-size:13px;font-weight:bold;padding:8px 12px;border-radius:999px;background:'+bg+';color:'+fg+';border:1px solid '+bd+';margin:4px 5px 0 0;font-family:Arial,sans-serif;">'+lab+'</a>';
}
function espacePage_(){
  var days=weatherData_(), wx='';
  for(var i=0;i<days.length;i++){
    var d=days[i], cur=(d.source==='steeve')?normState_(d.state):'auto';
    var mto=(d.gust!=null)?('Vent '+d.wind+' · rafales '+d.gust+' km/h'+(d.precip?(' · pluie '+d.precip+' mm'):'')):'Météo indisponible';
    wx+='<div style="background:'+HEAD+';border:1px solid '+LINE+';border-radius:14px;padding:14px 16px;margin-bottom:10px;">'
      +'<div style="display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:6px;">'
      +'<div style="color:'+CREAM+';font-size:16px;font-weight:bold;font-family:Georgia,serif;">'+d.day+'</div>'
      +'<div style="color:'+MUT+';font-size:12px;">'+mto+' · auto : '+stateLabel_(d._auto)+'</div></div>'
      +'<form action="'+WEBAPP_URL+'" method="get" target="_top" style="margin-top:10px;display:flex;flex-wrap:wrap;gap:8px;align-items:center;">'
      +'<input type="hidden" name="espace" value="'+esc_(ESPACE_CODE)+'">'
      +'<input type="hidden" name="setdate" value="'+d.date+'">'
      +'<select name="verdict" style="padding:9px 10px;border-radius:9px;border:1px solid '+LINE+';background:'+NAVY+';color:'+CREAM+';font-size:14px;">'
      +'<option value="auto"'+(cur==='auto'?' selected':'')+'>Auto (météo décide)</option>'
      +'<option value="ok"'+(cur==='ok'?' selected':'')+'>Favorable</option>'
      +'<option value="mid"'+(cur==='mid'?' selected':'')+'>Conditions limites</option>'
      +'<option value="no"'+(cur==='no'?' selected':'')+'>Non recommandé</option>'
      +'</select>'
      +'<input type="text" name="note" value="'+esc_(d.note)+'" maxlength="90" placeholder="Note (ex. vent fort le matin)" style="flex:1 1 180px;min-width:150px;padding:9px 12px;border-radius:9px;border:1px solid '+LINE+';background:'+NAVY+';color:'+CREAM+';font-size:14px;">'
      +'<button type="submit" style="background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:14px;border:0;padding:10px 18px;border-radius:999px;cursor:pointer;">Enregistrer</button>'
      +'</form>'
      +'<div style="color:'+MUT+';font-size:11px;margin-top:6px;">La note s\'affiche sur le site. « Auto » laisse la météo décider (efface ta note).</div>'
      +'</div>';
  }
  var sh=sheet_(), rows=sh.getDataRange().getValues();
  var tz='Europe/Paris', today=Utilities.formatDate(new Date(),tz,'yyyy-MM-dd');
  var lim=new Date(); lim.setDate(lim.getDate()+7); var limS=Utilities.formatDate(lim,tz,'yyyy-MM-dd');
  var items=[];
  for(var r=1;r<rows.length;r++){
    var ds=normDate_(rows[r][6]); if(!ds||ds<today||ds>limS) continue;
    items.push({ds:ds, hm:(normHeure_(rows[r][7])!=null?hhmm_(normHeure_(rows[r][7])):''), who:((rows[r][1]||'')+' '+(rows[r][2]||'')).trim(), formule:rows[r][5], statut:(rows[r][8]||''), tel:rows[r][4], id:(rows[r][9]||'')});
  }
  items.sort(function(a,b){ return (a.ds+(a.hm||'')).localeCompare(b.ds+(b.hm||'')); });
  var fl=items.length?'':'<div style="color:'+MUT+';font-size:14px;">Aucun vol prévu dans les 7 prochains jours.</div>';
  for(var k=0;k<items.length;k++){
    var it=items[k], col=it.statut==='Confirmé'?'#39C07E':it.statut==='Refusé'?'#FF8A6A':BLUE;
    fl+='<div style="padding:12px 0;border-bottom:1px solid '+LINE+';">'
      +'<div style="display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap;font-size:14px;">'
      +'<div style="color:'+CREAM+';"><b>'+frDate_(it.ds)+'</b>'+(it.hm?(' · '+it.hm):'')+' — '+esc_(it.who)
      +'<div style="color:'+MUT+';font-size:12px;">'+esc_(it.formule)+(it.tel?(' · '+esc_(it.tel)):'')+'</div></div>'
      +'<div style="color:'+col+';font-weight:bold;white-space:nowrap;">'+it.statut+'</div></div>'
      +'<form action="'+WEBAPP_URL+'" method="get" target="_top" style="display:flex;flex-wrap:wrap;gap:7px;align-items:center;margin-top:8px;">'
      +'<input type="hidden" name="espace" value="'+esc_(ESPACE_CODE)+'">'
      +'<input type="hidden" name="editid" value="'+esc_(it.id)+'">'
      +'<label style="color:'+MUT+';font-size:12px;">Heure <input type="time" name="heure" value="'+esc_(it.hm)+'" style="padding:7px 8px;border-radius:8px;border:1px solid '+LINE+';background:'+NAVY+';color:'+CREAM+';font-size:13px;"></label>'
      +'<label style="color:'+MUT+';font-size:12px;">Tél <input type="text" name="tel" value="'+esc_(it.tel)+'" style="width:130px;padding:7px 8px;border-radius:8px;border:1px solid '+LINE+';background:'+NAVY+';color:'+CREAM+';font-size:13px;"></label>'
      +'<button type="submit" style="background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:13px;border:0;padding:8px 14px;border-radius:999px;cursor:pointer;">Enregistrer</button>'
      +'</form>'
      +'<div style="margin-top:7px;">'
      +'<a href="'+WEBAPP_URL+'?espace='+encodeURIComponent(ESPACE_CODE)+'&reschedid='+encodeURIComponent(it.id)+'&reason=meteo" target="_top" style="color:#FFB45A;font-size:12px;text-decoration:none;margin-right:14px;">&#9851; Reprogrammer (météo)</a>'
      +'<a href="'+WEBAPP_URL+'?espace='+encodeURIComponent(ESPACE_CODE)+'&reschedid='+encodeURIComponent(it.id)+'&reason=technique" target="_top" style="color:#FFB45A;font-size:12px;text-decoration:none;">&#9851; Reprogrammer (problème technique)</a>'
      +'</div></div>';
  }
  fl = manualFlightForm_() + fl;
  return espaceShell_(wx, fl);
}
function manualFlightForm_(){
  function fld(name,ph,type,w){
    return '<input type="'+(type||'text')+'" name="'+name+'" placeholder="'+ph+'" style="flex:1 1 '+(w||'140px')+';min-width:120px;padding:9px 11px;border-radius:9px;border:1px solid '+LINE+';background:'+NAVY+';color:'+CREAM+';font-size:14px;">';
  }
  var fs='<select name="mformule" style="flex:1 1 150px;min-width:130px;padding:9px 10px;border-radius:9px;border:1px solid '+LINE+';background:'+NAVY+';color:'+CREAM+';font-size:14px;">'
    +'<option value="Vol Découverte">Découverte</option>'
    +'<option value="Vol Paysage">Paysage</option>'
    +'<option value="Grand Cantal">Grand Cantal</option>'
    +'<option value="Sur-mesure / Prestige">Sur-mesure / Prestige</option></select>';
  return '<form action="'+WEBAPP_URL+'" method="get" target="_top" style="background:'+HEAD+';border:1px solid '+LINE+';border-radius:14px;padding:15px 16px;margin-bottom:18px;">'
   +'<input type="hidden" name="espace" value="'+esc_(ESPACE_CODE)+'"><input type="hidden" name="addflight" value="1">'
   +'<div style="color:'+CREAM+';font-size:14px;font-weight:bold;margin-bottom:10px;">+ Ajouter un vol (client qui a appelé)</div>'
   +'<div style="display:flex;flex-wrap:wrap;gap:8px;">'
   +fld('mprenom','Prénom')+fld('mnom','Nom')+fld('mtel','Téléphone')+fld('memail','Email (facultatif)','email','170px')
   +fld('mdate','','date','150px')+fld('mheure','','time','120px')+fs+fld('mpoids','Poids (kg)','number','110px')
   +'<button type="submit" style="background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:14px;border:0;padding:10px 20px;border-radius:999px;cursor:pointer;">Ajouter le vol</button>'
   +'</div><div style="color:'+MUT+';font-size:11px;margin-top:7px;">Le vol est enregistré comme « Confirmé ». Si tu mets un email, le client reçoit sa carte d\'embarquement.</div></form>';
}
function addManualFlight_(p){
  var sh=sheet_(), id=Utilities.getUuid();
  var date=normDate_(p.mdate||''), heure='';
  var hm=normHeure_(p.mheure||''); if(hm!=null) heure=hhmm_(hm);
  sh.appendRow([new Date(), p.mprenom||'', p.mnom||'', p.memail||'', p.mtel||'', p.mformule||'', date, heure, 'Confirmé', id, p.mpoids||'', codeFor_(id), '']);
  var email=String(p.memail||'').trim();
  if(/.+@.+\..+/.test(email)){
    var d={ id:id, prenom:p.mprenom||'', nom:p.mnom||'', email:email, formule:p.mformule||'', date:date, heure:heure, poids:p.mpoids||'' };
    try{ var ics=icsBlob_(d); sendMail_({to:email, name:'Marine Paramoteur', subject:'✅ Votre vol est confirmé — Marine Paramoteur', htmlBody:mailOk(d), attachments: ics?[ics]:[]}); }catch(x){}
  }
}
function espaceShell_(weatherHtml, flightsHtml){
  return '<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
   +'<div style="font-family:Arial,sans-serif;background:'+DEEP+';min-height:100vh;margin:0;padding:24px 14px 60px;color:'+CREAM+';">'
   +'<div style="max-width:620px;margin:0 auto;">'
   +'<div style="display:flex;align-items:center;gap:12px;margin-bottom:6px;"><img src="'+LOGO_URL+'" width="44" height="44" style="border-radius:50%;"><div><div style="font-size:16px;font-weight:bold;letter-spacing:1px;">ESPACE STEEVE</div><div style="color:'+BLUE+';font-size:11px;letter-spacing:2px;text-transform:uppercase;">Marine Paramoteur</div></div></div>'
   +'<h2 style="font-size:17px;margin:22px 0 4px;color:'+CREAM+';">Météo des '+METEO_DAYS+' prochains jours</h2>'
   +'<p style="color:'+MUT+';font-size:12.5px;margin:0 0 12px;">Remplie toute seule. Touche un bouton pour forcer un jour ; « Auto » laisse la météo décider. Ton choix s\'affiche sur le site.</p>'
   +weatherHtml
   +'<h2 style="font-size:17px;margin:28px 0 8px;color:'+CREAM+';">Vols des 7 prochains jours</h2>'
   +flightsHtml
   +'<div style="margin-top:28px;color:#4E6A86;font-size:11px;text-align:center;">Marine Paramoteur · Espace privé</div>'
   +'</div></div>';
}
function espaceLogin_(err){
  return '<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
   +'<div style="font-family:Arial,sans-serif;background:'+DEEP+';min-height:100vh;margin:0;display:flex;align-items:center;justify-content:center;">'
   +'<form action="'+WEBAPP_URL+'" method="get" target="_top" style="background:'+NAVY+';border:1px solid '+LINE+';border-radius:18px;padding:34px;max-width:360px;width:90%;text-align:center;color:'+CREAM+';">'
   +'<img src="'+LOGO_URL+'" width="60" height="60" style="border-radius:50%;"><h1 style="font-size:19px;margin:14px 0 4px;">Espace Steeve</h1>'
   +'<p style="color:'+MUT+';font-size:13px;margin:0 0 16px;">Entre ton code d\'accès.</p>'
   +(err?'<div style="color:#FF8A6A;font-size:13px;margin-bottom:10px;">Code incorrect.</div>':'')
   +'<input name="espace" type="password" placeholder="Code" style="width:100%;box-sizing:border-box;padding:12px 14px;border-radius:10px;border:1px solid '+LINE+';background:'+HEAD+';color:'+CREAM+';font-size:15px;">'
   +'<button type="submit" style="margin-top:12px;width:100%;background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:15px;border:0;padding:13px;border-radius:999px;cursor:pointer;">Entrer</button>'
   +'</form></div>';
}

function installReminderTrigger(){
  var trigs=ScriptApp.getProjectTriggers();
  for(var i=0;i<trigs.length;i++){ if(trigs[i].getHandlerFunction()==='remindJ3') ScriptApp.deleteTrigger(trigs[i]); }
  ScriptApp.newTrigger('remindJ3').timeBased().everyDays(1).atHour(9).inTimezone('Europe/Paris').create();
  Logger.log('Rappel J-3 installé : tous les jours vers 9h.');
}

function test_remindJ3(){ Logger.log(remindJ3() + ' rappel(s) envoyé(s).'); }

function autoriser_meteo(){
  var r=UrlFetchApp.fetch('https://api.open-meteo.com/v1/forecast?latitude='+AURILLAC_LAT+'&longitude='+AURILLAC_LNG+'&daily=weathercode&timezone=Europe%2FParis');
  Logger.log('OK ' + r.getResponseCode());
}

function test_meteo(){
  CacheService.getScriptCache().remove('openmeteo_v1');
  var fc = fetchForecast_();
  if(!fc || !fc.daily){ Logger.log('Open-Meteo : aucune donnee.'); return; }
  weatherData_().forEach(function(d){
    Logger.log(d.day + ' -> ' + d.label + ' (vent ' + d.wind + ' / rafales ' + d.gust + ', pluie ' + d.precip + ', code ' + d.code + ')');
  });
}

function remindJ3(){
  var tz='Europe/Paris';
  var target=new Date(); target.setDate(target.getDate()+3);
  var targetStr=Utilities.formatDate(target, tz, 'yyyy-MM-dd');
  var sh=sheet_(), rows=sh.getDataRange().getValues(), n=0;
  for(var i=1;i<rows.length;i++){
    if((rows[i][8]||'').toString()!=='Confirmé') continue;
    if(normDate_(rows[i][6])!==targetStr) continue;
    if(String(rows[i][13]||'').trim()!=='') continue;
    var id=rows[i][9];
    var p={ prenom:rows[i][1], nom:rows[i][2], email:rows[i][3], tel:rows[i][4], formule:rows[i][5], date:rows[i][6], heure:rows[i][7], poids:rows[i][10] };
    sendMail_({ to:NOTIF_EMAIL, name:'Marine Paramoteur',
      subject:'🌤️ Vol dans 3 jours — '+(p.prenom||'')+' '+(p.nom||'')+' — vérifie la météo', htmlBody: mailJ3(p, id) });
    sh.getRange(i+1,14).setValue(new Date());
    n++;
  }
  Logger.log(n+' rappel(s) J-3 envoyé(s) pour le '+targetStr);
  return n;
}

function reschedule_(id, reason){
  var sh=sheet_(), rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++){
    if((rows[i][9]||'')===id){
      var d={ id:(rows[i][9]||''), prenom:rows[i][1], nom:rows[i][2], email:rows[i][3], formule:rows[i][5], date:rows[i][6], heure:rows[i][7], poids:rows[i][10] };
      var cur=(rows[i][8]||'').toString();
      if(cur==='Refusé') return {found:true, already:true, statut:cur, d:d};
      sh.getRange(i+1,9).setValue('Refusé');
      if(d.email) sendMail_({to:d.email, name:'Marine Paramoteur', subject:'Votre vol — proposez une autre date', htmlBody:mailNon(d, reason)});
      return {found:true, rescheduled:true, d:d};
    }
  }
  return {found:false};
}

function mailJ3(p, id){
  var resched=WEBAPP_URL+'?action=reschedule&id='+encodeURIComponent(id);
  var inner='<div style="color:'+MUT+';font-size:10px;letter-spacing:3px;text-transform:uppercase;font-family:Arial,sans-serif;">Rappel · J-3</div>'
    +'<div style="color:'+CREAM+';font-size:24px;font-weight:bold;margin:7px 0 12px;font-family:Georgia,serif;">Vol dans 3 jours</div>'
    +path_()+grid_(p)+pmrBlock_(p)
    +'<p style="color:#A9C7DE;font-size:14px;line-height:1.6;margin:16px 0 4px;font-family:Arial,sans-serif;">Jette un œil à la météo. <b style="color:'+CREAM+';">Si c\'est bon, rien à faire</b> — '+(p.prenom||'le client')+' est déjà confirmé.</p>'
    +'<p style="color:#A9C7DE;font-size:14px;line-height:1.6;margin:0 0 14px;font-family:Arial,sans-serif;">Si la météo ne le permet pas, préviens le client pour reprogrammer :</p>'
    +'<a href="'+resched+'&reason=meteo" style="display:inline-block;background:transparent;color:#FFB4A0;font-weight:bold;font-size:14px;text-decoration:none;padding:11px 20px;border-radius:999px;border:1px solid rgba(255,120,90,.6);font-family:Arial,sans-serif;margin:0 8px 8px 0;">&#9851;&nbsp; Reprogrammer — Météo</a>'
    +'<a href="'+resched+'&reason=technique" style="display:inline-block;background:transparent;color:#FFB4A0;font-weight:bold;font-size:14px;text-decoration:none;padding:11px 20px;border-radius:999px;border:1px solid rgba(255,120,90,.6);font-family:Arial,sans-serif;margin:0 8px 8px 0;">&#9851;&nbsp; Reprogrammer — Problème technique</a>'
    +'<div style="margin-top:14px;color:'+MUT+';font-size:12px;font-family:Arial,sans-serif;">Contact client : '+(p.email||'')+(p.tel?('  ·  '+p.tel):'')+'</div>';
  return shell_('Météo · J-3', inner, stubline_('DÉPART', (p.prenom||'').toUpperCase()+' / MP', BLUE));
}

function getOrCreateFolder_(name){
  var it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

function setupVideo(){
  var inbox = getOrCreateFolder_(VIDEO_INBOX);
  var sent  = getOrCreateFolder_(VIDEO_SENT);
  var trigs = ScriptApp.getProjectTriggers();
  for(var i=0;i<trigs.length;i++){ if(trigs[i].getHandlerFunction()==='deliverVideos') ScriptApp.deleteTrigger(trigs[i]); }
  ScriptApp.newTrigger('deliverVideos').timeBased().everyMinutes(15).create();
  Logger.log('Dossier de dépôt : ' + inbox.getUrl());
  Logger.log('Dossier envoyées : ' + sent.getUrl());
  Logger.log('Déclencheur installé : deliverVideos toutes les 15 min.');
}

function deliverVideos(){
  var inbox = getOrCreateFolder_(VIDEO_INBOX);
  var sent  = getOrCreateFolder_(VIDEO_SENT);
  var sh = sheet_(), rows = sh.getDataRange().getValues();
  var files = inbox.getFiles(), n = 0;
  while(files.hasNext()){
    var f = files.next();
    var base = f.getName().replace(/\.[^.]+$/,'');
    var token = base.split(/[\s_\-]/)[0].toUpperCase();
    var rowIdx = -1;
    for(var i=1;i<rows.length;i++){
      var stored = String(rows[i][11]||'').toUpperCase();
      var fromId = codeFor_(rows[i][9]);
      if(token && (token===stored || token===fromId)){ rowIdx = i; break; }
    }
    if(rowIdx < 0) continue;
    var email = rows[rowIdx][3];
    if(!email) continue;
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var d = { prenom:rows[rowIdx][1], nom:rows[rowIdx][2], email:email, formule:rows[rowIdx][5], date:rows[rowIdx][6] };
    sendMail_({ to:email, name:'Marine Paramoteur', subject:'🎥 Votre vidéo de vol est prête — Marine Paramoteur', htmlBody: mailVideo(d, f.getUrl()) });
    sh.getRange(rowIdx+1, 13).setValue(new Date());
    f.moveTo(sent);
    n++;
  }
  Logger.log(n + ' vidéo(s) envoyée(s).');
  return n;
}

function mailVideo(d, link){
  var inner='<div style="color:'+BLUE+';font-size:10px;letter-spacing:3px;text-transform:uppercase;font-family:Arial,sans-serif;">🎥 Votre vidéo est prête</div>'
    +'<div style="color:'+CREAM+';font-size:24px;font-weight:bold;margin:7px 0 11px;font-family:Georgia,serif;">Revivez votre vol, '+(d.prenom||'')+' !</div>'
    +'<p style="color:#C9D7E0;font-size:15px;line-height:1.6;margin:0 0 16px;font-family:Arial,sans-serif;">La vidéo embarquée de votre vol'+(d.date?(' du <b>'+frDate_(d.date)+'</b>'):'')+' est disponible. Cliquez pour la visionner et la télécharger.</p>'
    +'<a href="'+link+'" style="display:inline-block;background:'+BLUE+';color:'+DEEP+';font-weight:bold;font-size:15px;text-decoration:none;padding:14px 28px;border-radius:999px;font-family:Arial,sans-serif;">▶ Voir ma vidéo</a>'
    +'<p style="color:'+MUT+';font-size:12px;line-height:1.5;margin:18px 0 0;font-family:Arial,sans-serif;">Ce lien vous est personnel — gardez-le pour vous. Pensez à enregistrer la vidéo sur votre téléphone ou votre ordinateur.</p>';
  return shell_('Carte d\'embarquement', inner, stubline_('SOUVENIR', (d.prenom||'').toUpperCase()+' / MP', BLUE));
}

function pageRetour(action, r){
  var resc=action==='reschedule', ok=action==='accept', c=ok?BLUE:(resc?'#FFB45A':'#FF8A6A');
  var titre = !r.found ? 'Réservation introuvable' : r.already ? ('Déjà traité ('+r.statut+')') : ok ? 'Réservation confirmée' : resc ? 'Reprogrammation envoyée' : 'Réservation refusée';
  var sous = !r.found ? 'Ce lien n\'est plus valide.' : r.already ? 'Cette demande a déjà été traitée.' : ok ? ('Le client '+(r.d.prenom||'')+' a reçu le mail de confirmation.') : ('Le client '+(r.d.prenom||'')+' a reçu le mail pour reprogrammer.');
  return '<div style="font-family:Arial;background:'+DEEP+';min-height:100vh;margin:0;display:flex;align-items:center;justify-content:center;">'
   +'<div style="background:'+NAVY+';border:1px solid rgba(93,184,236,.3);border-radius:18px;padding:40px;max-width:420px;text-align:center;">'
   +'<img src="'+LOGO_URL+'" width="70" height="70" style="border-radius:50%;">'
   +'<h1 style="color:'+c+';font-size:22px;margin:16px 0 8px;">'+titre+'</h1>'
   +'<p style="color:#C9D7E0;font-size:15px;">'+sous+'</p></div></div>';
}
