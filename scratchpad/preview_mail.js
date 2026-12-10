const fs=require('fs');

function pad(n){return ('0'+n).slice(-2);}
function fmt(d,tz,pat){
  const Y=d.getFullYear(),Mo=pad(d.getMonth()+1),Da=pad(d.getDate()),H=pad(d.getHours()),Mi=pad(d.getMinutes()),S=pad(d.getSeconds());
  if(pat==='HH:mm') return H+':'+Mi;
  if(pat==='yyyy-MM-dd') return Y+'-'+Mo+'-'+Da;
  if(pat==="yyyyMMdd'T'HHmmss'Z'") return ''+Y+Mo+Da+'T'+H+Mi+S+'Z';
  return d.toString();
}
global.Utilities={
  formatDate:(d,tz,pat)=>fmt(d,tz,pat),
  getUuid:()=>'uuid-1234',
  newBlob:(a,b,c)=>({_blob:true,name:c})
};
global.SpreadsheetApp={openById:()=>({getName:()=>'Reservations',getSheetByName:()=>null,insertSheet:()=>({})})};
global.MailApp={sendEmail:()=>{}};
global.Logger={log:()=>{}};
global.ContentService={MimeType:{JSON:'json',JAVASCRIPT:'js',TEXT:'text',ICAL:'ical'},createTextOutput:()=>({setMimeType:()=>({downloadAsFile:()=>({})})})};
global.HtmlService={createHtmlOutput:()=>({setTitle:()=>({}),setXFrameOptionsMode:()=>({setTitle:()=>({})})}),XFrameOptionsMode:{DEFAULT:'d'}};

let code=fs.readFileSync('backend-reservation/Code.gs','utf8');
eval(code);

const heureDate=new Date(1899,11,30,10,0,0);
const d={ id:'01531B9C', prenom:'Quentin', nom:'Carriere', email:'test@example.com', formule:'Paysage', date:'2027-04-14', heure:heureDate, poids:55 };

let html=mailOk(d);
html=html.replace(/https:\/\/quentin1312\.github\.io\/marine-paramoteur\//g,'./');
fs.writeFileSync('scratchpad/_preview_mail.html','<!doctype html><meta charset=utf-8><body style="margin:0;background:#0B1F3A;">'+html+'</body>');
console.log('WROTE scratchpad/_preview_mail.html');
console.log('heureStr_ test =', heureStr_(heureDate));
console.log('ics url in button =', /action=ics&id=01531B9C/.test(html));
