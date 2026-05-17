// ============================================================
// KANCELARIA v12 — Code.gs
// Refactored: CacheService, cleaner helpers
// ============================================================

var BAZA="Baza",LOG_SHEET="Log",NOTES_SHEET="Notatki";
var CRM_LEADS="CRM_Leady",CRM_CONTACTS="CRM_Kontakty";
var CASES_SHEET="Sprawy",DICT_KLIENCI="Klienci_DMS",DICT_SADY="Sady_DMS",DICT_STRONY="Strony_DMS",DICT_PELN="Pelnomocnicy_DMS";
var MAIL_SHEET="Korespondencja",SUBTASKS_SHEET="Podzadania",TICKETS_SHEET="Tickety";
var CRM_DRIVE_PARENT_ID=PropertiesService.getScriptProperties().getProperty("CRM_DRIVE_PARENT_ID")||"";
var DMS_DRIVE_PARENT_ID=PropertiesService.getScriptProperties().getProperty("DMS_DRIVE_PARENT_ID")||"";
var GEMINI_API_KEY=PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY")||"";
var FIRM_DOMAIN=PropertiesService.getScriptProperties().getProperty("FIRM_DOMAIN")||"";
var GEMINI_MODEL="gemini-2.5-flash";

var PRAWNICY=[
  {nazwa:"Adam Piotrowski",email:"a.piotrowski@ktzr.pl"},
  {nazwa:"",email:""},
  {nazwa:"",email:""},
  {nazwa:"",email:""},
  {nazwa:"",email:""},
  {nazwa:"",email:""}
];
var DICT_PRAWNICY="Prawnicy_DMS";
function ensurePrawnicySheet(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(DICT_PRAWNICY);
  if(!sh){
    sh=ss.insertSheet(DICT_PRAWNICY);
    sh.getRange(1,1,1,2).setValues([["Nazwa","Email"]]);
    sh.getRange(1,1,1,2).setFontWeight("bold");
    sh.setFrozenRows(1);
    PRAWNICY.forEach(function(p){sh.appendRow([p.nazwa,p.email]);});
    return sh;
  }
  // Dosynchronizuj brakujące wpisy z PRAWNICY
  var d=sh.getDataRange().getDisplayValues();
  var existing={};
  for(var i=1;i<d.length;i++){var em=(d[i][1]||'').trim().toLowerCase();if(em)existing[em]=true;}
  PRAWNICY.forEach(function(p){if(!existing[p.email.toLowerCase()])sh.appendRow([p.nazwa,p.email]);});
  return sh;
}
function getPrawnicy(){
  try{
    var sh=ensurePrawnicySheet(),d=sh.getDataRange().getDisplayValues();
    if(d.length<=1)return PRAWNICY;
    var list=[];
    for(var i=1;i<d.length;i++){var _n=(d[i][0]||'').trim(),_e=(d[i][1]||'').trim();if(_n&&_e)list.push({nazwa:_n,email:_e});}
    return list.length?list:PRAWNICY;
  }catch(e){return PRAWNICY;}
}

// ============================================================
// 🔧 CACHE HELPER — invalidacja po zmianach
// ============================================================
function invalidateCache_(){
  try{CacheService.getScriptCache().remove('initData');}catch(e){}
}

// ============================================================
// WEB APP + SIDEBAR + MENU
// ============================================================
// External Google accounts (outside firm domain) with access
var ALLOWED_EXTERNAL=[
  'EMAIL_1@GMAIL.COM',
  'EMAIL_2@GMAIL.COM'
];
function doGet(e){
  var user='';try{user=Session.getActiveUser().getEmail().toLowerCase();}catch(x){}
  if(user){
    var ok=FIRM_DOMAIN&&user.endsWith('@'+FIRM_DOMAIN)||ALLOWED_EXTERNAL.some(function(em){return em.toLowerCase()===user;});
    if(!ok)return HtmlService.createHtmlOutput('<div style="font-family:Arial,sans-serif;display:flex;flex-direction:column;align-items:center;justify-content:center;height:100vh;background:#0b1120;color:#fff;gap:12px"><div style="font-size:2.5rem">⚖️</div><h2 style="margin:0">Brak dostępu</h2><p style="color:rgba(255,255,255,.6);font-size:.9rem">Twoje konto ('+user+') nie ma uprawnień.<br>Skontaktuj się z administratorem.</p></div>').setTitle('Brak dostępu');
  }
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Kancelaria').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL).addMetaTag('viewport','width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no');
}
function showSidebar(){SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('Kancelaria'));}
function onOpen(){SpreadsheetApp.getUi().createMenu('⚖️ Kancelaria').addItem('Dashboard','showSidebar').addItem('📧 Skanuj maile','autoScanEmails').addItem('Przypomnienia: zadania','przypTerminyEmail').addItem('Przypomnienia: CRM','przypFollowUpEmail').addToUi();}
var WEB_APP_URL="https://script.google.com/macros/s/WKLEJ_SWOJ_URL/exec";
function getWebAppUrl(){if(WEB_APP_URL&&WEB_APP_URL.indexOf("WKLEJ")<0)return WEB_APP_URL;try{return ScriptApp.getService().getUrl();}catch(e){return"https://script.google.com";}}

// ============================================================
// ✅ PODZADANIA (CHECKLIST)
// ============================================================
function ensureSubtasksSheet(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(SUBTASKS_SHEET);
  if(!sh){sh=ss.insertSheet(SUBTASKS_SHEET);sh.getRange(1,1,1,5).setValues([["ID_Podzadania","ID_Zadania","Tresc","Zrobione","Kolejnosc"]]);sh.getRange(1,1,1,5).setFontWeight("bold");sh.setFrozenRows(1);}
  return sh;
}
function generateSubId(){var sh=ensureSubtasksSheet(),d=sh.getDataRange().getValues(),mx=0;for(var i=1;i<d.length;i++){var m=String(d[i][0]).match(/SUB-(\d+)/);if(m){var n=parseInt(m[1],10);if(n>mx)mx=n;}}return"SUB-"+("0000"+(mx+1)).slice(-4);}
function addSubtask(taskId,tresc){var sh=ensureSubtasksSheet();var id=generateSubId();var data=sh.getDataRange().getValues(),cnt=0;for(var i=1;i<data.length;i++){if(data[i][1]===taskId)cnt++;}sh.appendRow([id,taskId,tresc,false,cnt+1]);return id;}
function getSubtasksForTask(taskId){var sh=ensureSubtasksSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],subs=[];for(var i=1;i<d.length;i++){if(d[i][1]===taskId){subs.push({id:d[i][0],taskId:d[i][1],tresc:d[i][2],zrobione:d[i][3]==='TRUE'||d[i][3]==='true',kolejnosc:parseInt(d[i][4])||0,rowNumber:i+1});}}subs.sort(function(a,b){return a.kolejnosc-b.kolejnosc;});return subs;}
function toggleSubtask(rowNumber){var sh=ensureSubtasksSheet();var cur=sh.getRange(rowNumber,4).getValue();sh.getRange(rowNumber,4).setValue(!cur);return"OK";}
function deleteSubtask(rowNumber){ensureSubtasksSheet().deleteRow(rowNumber);return"OK";}

// ============================================================
// 🎫 TICKETY
// ============================================================
function ensureTicketsSheet(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(TICKETS_SHEET);
  if(!sh){sh=ss.insertSheet(TICKETS_SHEET);sh.getRange(1,1,1,10).setValues([["ID_Ticketu","Data","Zlecajacy","Odbiorca","Tytul","Opis","Priorytet","Termin","Status","ID_Sprawy"]]);sh.getRange(1,1,1,10).setFontWeight("bold");sh.setFrozenRows(1);}
  return sh;
}
function generateTicketId(){var sh=ensureTicketsSheet(),d=sh.getDataRange().getValues(),y=new Date().getFullYear(),p="TIC-"+y+"-";if(d.length<=1)return p+"0001";for(var i=d.length-1;i>0;i--){var id=String(d[i][0]);if(id.indexOf(p)===0)return p+("0000"+(parseInt(id.replace(p,""),10)+1)).slice(-4);}return p+"0001";}
function addTicket(td){
  invalidateCache_();
  var sh=ensureTicketsSheet(),id=generateTicketId();
  var da=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm");
  var zlec="";try{zlec=Session.getActiveUser().getEmail();}catch(e){zlec="?";}
  sh.appendRow([id,da,td.Zlecajacy||zlec,td.Odbiorca||"",td.Tytul||"",td.Opis||"",td.Priorytet||"Średni",td.Termin||"","Nowy",td.Sprawa||""]);
  zapiszLog(id,"🎫 Ticket","→ "+(td.Odbiorca||"")+" | "+(td.Tytul||""));
  if(td.Odbiorca&&td.Odbiorca.indexOf("@")>=0){
    try{MailApp.sendEmail({to:td.Odbiorca,subject:"🎫 "+id+" — "+(td.Tytul||""),htmlBody:'<div style="font-family:Arial"><h3>🎫 '+id+'</h3><p><b>Od:</b> '+(td.Zlecajacy||zlec)+'<br><b>Priorytet:</b> '+(td.Priorytet||"Średni")+'<br><b>Termin:</b> '+(td.Termin||"—")+'</p><p>'+(td.Opis||"")+'</p><a href="'+getWebAppUrl()+'">Dashboard</a></div>'});}catch(e){}
  }
  return id;
}
function getTickets(filter){
  var sh=ensureTicketsSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];
  var h=d[0],ts=[];
  for(var i=d.length-1;i>=1;i--){
    if(!d[i][0])continue;
    var t={};for(var j=0;j<h.length;j++)t[h[j]]=d[i][j];t.rowNumber=i+1;
    if(filter){
      if(filter.status&&t['Status']!==filter.status)continue;
      if(filter.odbiorca&&(t['Odbiorca']||'').toLowerCase().indexOf(filter.odbiorca.toLowerCase())<0)continue;
    }
    ts.push(t);
  }
  return ts;
}
function changeTicketStatus(rn,ns){invalidateCache_();var sh=ensureTicketsSheet(),h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var si=h.indexOf("Status");sh.getRange(rn,si+1).setValue(ns);zapiszLog(sh.getRange(rn,1).getValue(),"🎫 Status","→ "+ns);return"OK";}

// ============================================================
// ✋ POTWIERDZENIE + 🕐 GODZINA
// ============================================================
function ensureHourColumn(){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)return;var hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];if(hd.indexOf("Godzina")<0)sh.getRange(1,hd.length+1).setValue("Godzina").setFontWeight("bold");}
function ensureOsoba2Column(){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)return;var hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];if(hd.indexOf("Osoba_2")<0)sh.getRange(1,hd.length+1).setValue("Osoba_2").setFontWeight("bold");}
function confirmTask(rn){
  invalidateCache_();
  var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)throw"!";
  var hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  var ci=hd.indexOf("Potwierdzone przyjęcie zadania");
  if(ci<0)throw"Brak kolumny Potwierdzone";
  var user="";try{user=Session.getActiveUser().getEmail();}catch(e){user="?";}
  sh.getRange(rn,ci+1).setValue(user+" "+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm"));
  zapiszLog(sh.getRange(rn,1).getValue(),"✋ Potwierdzone",user);
  return"OK";
}

// ============================================================
// 📋 KARTA ZADANIA
// ============================================================
function getTaskFullCard(rn){
  var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)return null;
  ensureCaseColumn();ensureHourColumn();
  var hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  var row=sh.getRange(rn,1,1,sh.getLastColumn()).getDisplayValues()[0];
  var task={};for(var j=0;j<hd.length;j++)task[hd[j]]=row[j];task.rowNumber=rn;
  var taskId=task['ID_Zadania']||'';
  var result={task:task,subtasks:[],notes:[],history:[],caseInfo:null};
  result.subtasks=getSubtasksForTask(taskId);
  try{var nsh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOTES_SHEET);if(nsh){var nd=nsh.getDataRange().getDisplayValues(),nh=nd[0],ti=nh.indexOf("ID_Zadania");for(var i=nd.length-1;i>=1;i--){if(ti>=0&&nd[i][ti]===taskId){var n={};for(var j=0;j<nh.length;j++)n[nh[j]]=nd[i][j];n.rowNumber=i+1;result.notes.push(n);}}}}catch(e){}
  try{var lsh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET);if(lsh){var ld=lsh.getDataRange().getDisplayValues();for(var i=ld.length-1;i>=1;i--){if(ld[i][2]===taskId)result.history.push({date:ld[i][0],user:ld[i][1],action:ld[i][3],details:ld[i][4]});}}}catch(e){}
  var caseId=task['ID_Sprawy']||'';
  if(caseId){try{var csh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CASES_SHEET);if(csh){var cd=csh.getDataRange().getDisplayValues(),ch=cd[0];for(var i=1;i<cd.length;i++){if(cd[i][0]===caseId){result.caseInfo={id:cd[i][0],klient:cd[i][ch.indexOf("Klient")]||"",stan:cd[i][ch.indexOf("Stan")]||"",rodzaj:cd[i][ch.indexOf("Rodzaj")]||""};break;}}}}catch(e){}}
  return result;
}

// ============================================================
// 🏛️ ROZPRAWY
// ============================================================
function getHearings(filters){
  var all=getPendingTasks(true);
  var _hn=new Date();_hn.setHours(0,0,0,0);
  var hearings=all.filter(function(t){
    if((t['Kategoria']||'').toLowerCase().indexOf('rozprawa')<0)return false;
    if((t['Status']||'').toLowerCase()==='zrobione')return false;
    var d=new Date(t['Termin']);if(isNaN(d))return true;
    var dd=new Date(d);dd.setHours(0,0,0,0);return dd>=_hn;
  });
  if(filters){
    if(filters.prawnik)hearings=hearings.filter(function(t){return(t['Osoba odpowiedzialna']||'').indexOf(filters.prawnik)>=0;});
    if(filters.miesiac){var m=parseInt(filters.miesiac);hearings=hearings.filter(function(t){try{return new Date(t['Termin']).getMonth()+1===m;}catch(e){return false;}});}
  }
  hearings.sort(function(a,b){var da=new Date(a['Termin']||'2099-12-31'),db=new Date(b['Termin']||'2099-12-31');if(da.getTime()!==db.getTime())return da-db;return(a['Godzina']||'00:00').localeCompare(b['Godzina']||'00:00');});
  return hearings;
}

// ============================================================
// 🤖 AI — NEXT STEPS + CASE SUMMARY + CHAT
// ============================================================
function aiNextSteps(taskId,rn){
  var card=getTaskFullCard(rn);if(!card)return{error:"Brak zadania"};
  var t=card.task;
  var context='ZADANIE:\nID: '+taskId+'\nKlient: '+(t['Klient_Sprawa']||'')+'\nCzynność: '+(t['Rodzaj_Czynnosci']||'')+'\nKategoria: '+(t['Kategoria']||'')+'\nTermin: '+(t['Termin']||'')+'\nStatus: '+(t['Status']||'')+'\nMiejsce: '+(t['Miejsce']||'');
  if(card.caseInfo)context+='\nSprawa: '+card.caseInfo.id+' ('+card.caseInfo.rodzaj+')';
  if(card.notes.length)context+='\nNotatki: '+card.notes.map(function(n){return n['Tytul']||'';}).join(', ');
  if(card.subtasks.length){var done=card.subtasks.filter(function(s){return s.zrobione;}).length;context+='\nChecklist: '+done+'/'+card.subtasks.length;context+='\nPunkty: '+card.subtasks.map(function(s){return(s.zrobione?'✓':'○')+' '+s.tresc;}).join('; ');}
  var prompt='Jesteś asystentem polskiej kancelarii prawnej. Na podstawie poniższego zadania zasugeruj KONKRETNE kolejne kroki.\n\n'+context+'\n\nZwróć JSON: {"steps":["krok 1","krok 2","krok 3"],"uwaga":"opcjonalna uwaga/ostrzeżenie"}\nZasady:\n- Max 5 kroków, konkretne i praktyczne\n- Uwzględnij kontekst prawny\n- Jeśli zbliża się termin, zaznacz pilność\n- TYLKO JSON';
  return callGeminiJSON(prompt);
}

function aiCaseSummary(caseId){
  var c=getCaseDetails(caseId);if(!c)return{error:"Brak sprawy"};
  var tl=getCaseTimeline(caseId);
  var context='SPRAWA:\nID: '+caseId+'\nKlient: '+(c['Klient']||'')+' vs '+(c['Strona_Przeciwna']||'')+'\nRodzaj: '+(c['Rodzaj']||'')+'\nStan: '+(c['Stan']||'')+'\nSąd: '+(c['Sad_I']||'')+' Sygn: '+(c['Sygnatura_I']||'')+'\nPrawnik: '+(c['Prawnik']||'')+'\nOpis: '+(c['Opis']||'');
  if(tl.length){context+='\n\nTIMELINE (ostatnie 15):\n';tl.slice(0,15).forEach(function(ev){context+=ev.date+' ['+ev.type+'] '+ev.title+(ev.desc?' — '+ev.desc:'')+'\n';});}
  try{var kb=getKnowledgeBase(caseId);if(kb.length>0){context+='\n\n📚 DOKUMENTY:\n';kb.slice(-5).forEach(function(k){context+='📄 '+k.nazwa+': '+k.streszczenie.substring(0,300)+'\n';});}}catch(e){}
  var prompt='Jesteś asystentem polskiej kancelarii prawnej. Przygotuj zwięzłe podsumowanie sprawy.\n\n'+context+'\n\nZwróć JSON:\n{"podsumowanie":"2-3 zdania","status":"krótki status","ryzyka":["r1","r2"],"nastepneKroki":["k1","k2","k3"],"pilne":"czy jest coś pilnego? null jeśli nie"}\nTYLKO JSON.';
  return callGeminiJSON(prompt);
}

// ============================================================
// 📚 BAZA WIEDZY
// ============================================================
var BAZA_WIEDZY_SHEET="BAZA_WIEDZY";

function ensureBazaWiedzySheet(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(BAZA_WIEDZY_SHEET);
  if(!sh){sh=ss.insertSheet(BAZA_WIEDZY_SHEET);sh.getRange(1,1,1,6).setValues([["ID_Sprawy","Nazwa_Pliku","Link","Streszczenie","Data_Indeksowania","File_ID"]]);sh.getRange(1,1,1,6).setFontWeight("bold");sh.setFrozenRows(1);}
  return sh;
}

function getCaseFolderLink(caseId){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CASES_SHEET);if(!sh)return null;var d=sh.getDataRange().getDisplayValues(),h=d[0],fi=h.indexOf("Link_Folder");if(fi<0)return null;for(var i=1;i<d.length;i++){if(d[i][0]===caseId)return d[i][fi]||null;}return null;}
function extractDriveFolderId(url){if(!url)return null;var m=url.match(/folders\/([a-zA-Z0-9_-]+)/);if(m)return m[1];m=url.match(/id=([a-zA-Z0-9_-]+)/);if(m)return m[1];if(url.length>20&&url.indexOf("/")<0)return url.trim();return null;}

function scanCaseFiles(caseId){
  var sh=ensureBazaWiedzySheet();
  var link=getCaseFolderLink(caseId);
  if(!link)return{scanned:0,error:"Brak folderu Drive dla tej sprawy."};
  var fId=extractDriveFolderId(link);
  if(!fId)return{scanned:0,error:"Nieprawidłowy link do folderu."};
  var existing={};var bd=sh.getDataRange().getDisplayValues();
  for(var i=1;i<bd.length;i++){if(bd[i][5])existing[bd[i][5]]=true;}
  var scanned=0,errors=[],allFiles=[];
  try{
    var folder=DriveApp.getFolderById(fId);
    var collectFiles=function(f){var files=f.getFiles();while(files.hasNext())allFiles.push(files.next());};
    collectFiles(folder);var subs=folder.getFolders();while(subs.hasNext())collectFiles(subs.next());
    for(var i=0;i<allFiles.length;i++){
      var plik=allFiles[i];if(existing[plik.getId()])continue;
      var mime=plik.getMimeType(),nazwa=plik.getName(),streszczenie="",ok=false;
      if(mime==="application/pdf"){
        try{var bytes=plik.getBlob().getBytes();if(bytes.length>10*1024*1024){streszczenie="Plik za duży (>10MB)";ok=true;}else{streszczenie=summarizePDFWithGemini(Utilities.base64Encode(bytes));ok=true;}}catch(e){streszczenie="Błąd PDF: "+e.message;errors.push(nazwa);}
      }else if(mime==="application/vnd.google-apps.document"||mime.indexOf("word")>=0){
        try{var docId=plik.getId(),czyUsunac=false;if(mime!=="application/vnd.google-apps.document"){var kopia=Drive.Files.copy({title:"_temp_read",mimeType:"application/vnd.google-apps.document"},plik.getId());docId=kopia.id;czyUsunac=true;}var tekst=DocumentApp.openById(docId).getBody().getText();if(czyUsunac)try{DriveApp.getFileById(docId).setTrashed(true);}catch(e){}if(tekst.length>50){streszczenie=summarizeTextWithGemini(tekst.substring(0,15000),nazwa);ok=true;}}catch(e){streszczenie="Błąd Doc: "+e.message;errors.push(nazwa);}
      }else if(mime.indexOf("image")>=0||mime.indexOf("spreadsheet")>=0){streszczenie="[Plik: "+mime.split("/").pop()+"]";ok=true;}
      if(ok){sh.appendRow([caseId,nazwa,plik.getUrl(),streszczenie,Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm"),plik.getId()]);scanned++;if(scanned%3===0)Utilities.sleep(1500);}
    }
  }catch(e){return{scanned:scanned,error:"Błąd Drive: "+e.message};}
  return{scanned:scanned,total:allFiles.length,errors:errors.length,msg:scanned>0?"✅ Zaindeksowano "+scanned+" plików":"Brak nowych plików"};
}

function summarizePDFWithGemini(base64Data){
  var r=UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/'+GEMINI_MODEL+':generateContent?key='+GEMINI_API_KEY,{method:"post",contentType:"application/json",payload:JSON.stringify({contents:[{parts:[{text:"Jesteś prawnikiem. Streszcz ten dokument. Wypisz: Data, Strony, Przedmiot, Kwoty, Sygnatury, Terminy. Max 5 zdań."},{inline_data:{mime_type:"application/pdf",data:base64Data}}]}],generationConfig:{temperature:0.1,maxOutputTokens:1024}}),muteHttpExceptions:true});
  var code=r.getResponseCode();if(code!==200){var em="HTTP "+code;try{em=JSON.parse(r.getContentText()).error.message;}catch(x){}throw new Error(em);}
  var j=JSON.parse(r.getContentText());if(j.candidates&&j.candidates[0]&&j.candidates[0].content)return j.candidates[0].content.parts[0].text;throw new Error("Brak odpowiedzi AI");
}

function summarizeTextWithGemini(text,fileName){
  var prompt='Jesteś prawnikiem. Streszcz poniższy dokument ("'+fileName+'") w max 5 zdaniach. Wypisz: daty, strony, przedmiot, kwoty, sygnatury.\n\n'+text;
  var r=UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/'+GEMINI_MODEL+':generateContent?key='+GEMINI_API_KEY,{method:"post",contentType:"application/json",payload:JSON.stringify({contents:[{parts:[{text:prompt}]}],generationConfig:{temperature:0.1,maxOutputTokens:1024}}),muteHttpExceptions:true});
  var j=JSON.parse(r.getContentText());if(j.candidates&&j.candidates[0]&&j.candidates[0].content)return j.candidates[0].content.parts[0].text;return"Nie udało się streścić";
}

function getKnowledgeBase(caseId){var sh=ensureBazaWiedzySheet();var d=sh.getDataRange().getDisplayValues();var items=[];for(var i=1;i<d.length;i++){if(d[i][0]===caseId&&d[i][3])items.push({nazwa:d[i][1],streszczenie:d[i][3],data:d[i][4],link:d[i][2]});}return items;}

function getNewestFileFromCase(caseId){
  var link=getCaseFolderLink(caseId);if(!link)return null;var fId=extractDriveFolderId(link);if(!fId)return null;
  try{var folder=DriveApp.getFolderById(fId);var newest=null,maxDate=new Date(0);
  var checkFiles=function(f){var files=f.getFiles();while(files.hasNext()){var p=files.next();var m=p.getMimeType();if(m==="application/pdf"||m==="application/vnd.google-apps.document"||m.indexOf("word")>=0){if(p.getDateCreated()>maxDate){maxDate=p.getDateCreated();newest=p;}}}};
  checkFiles(folder);var subs=folder.getFolders();while(subs.hasNext())checkFiles(subs.next());
  if(!newest)return null;return{id:newest.getId(),name:newest.getName(),url:newest.getUrl(),mime:newest.getMimeType(),date:Utilities.formatDate(maxDate,Session.getScriptTimeZone(),"yyyy-MM-dd")};}catch(e){return null;}
}

function getCaseFilesFromDrive(caseId){
  var link=getCaseFolderLink(caseId);var result={przychodzace:[],wychodzace:[],portal:[],dowody:[],inne:[]};
  if(!link)return result;var fid=extractDriveFolderId(link);if(!fid)return result;
  try{var folder=DriveApp.getFolderById(fid);var subs=folder.getFolders();
  while(subs.hasNext()){var sub=subs.next();var n=sub.getName();
  var target=n.indexOf("1.")===0||n.toLowerCase().indexOf("przychod")>=0?"przychodzace":n.indexOf("2.")===0||n.toLowerCase().indexOf("wychod")>=0?"wychodzace":n.indexOf("3.")===0||n.toLowerCase().indexOf("portal")>=0?"portal":n.indexOf("4.")===0||n.toLowerCase().indexOf("dowod")>=0?"dowody":"inne";
  var files=sub.getFiles();var cnt=0;while(files.hasNext()&&cnt<15){var f=files.next();result[target].push({nazwa:f.getName(),link:f.getUrl(),data:Utilities.formatDate(f.getDateCreated(),Session.getScriptTimeZone(),"yyyy-MM-dd")});cnt++;}
  result[target].sort(function(a,b){return b.data.localeCompare(a.data);});}}catch(e){}
  return result;
}

function scanAllCasesKnowledge(){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CASES_SHEET);if(!sh)return;var d=sh.getDataRange().getDisplayValues();for(var i=1;i<d.length;i++){if(!d[i][0])continue;if((d[i][12]||'').toLowerCase().indexOf('zakon')>=0)continue;try{scanCaseFiles(d[i][0]);}catch(e){console.log("Scan error "+d[i][0]+": "+e.message);}}}

// ============================================================
// 🤖 AI — CZAT z Bazą Wiedzy + Deep Mode
// ============================================================
function aiChat(question,contextType,contextId,deepMode){
  var context='',knowledgeContext='',deepResult='',caseIdForKB='';
  if(contextType==='case'&&contextId){
    caseIdForKB=contextId;var c=getCaseDetails(contextId);
    if(c){context='SPRAWA: '+contextId+'\nKlient: '+(c['Klient']||'')+' vs '+(c['Strona_Przeciwna']||'')+'\nRodzaj: '+(c['Rodzaj']||'')+' | Stan: '+(c['Stan']||'')+'\nSąd: '+(c['Sad_I']||'')+' Sygn: '+(c['Sygnatura_I']||'')+'\nPrawnik: '+(c['Prawnik']||'')+'\n';if(c._klientDane)context+='Tel: '+(c._klientDane['Telefon']||'-')+', Email: '+(c._klientDane['Email']||'-')+'\n';}
  }else if(contextType==='lead'&&contextId){
    var leads=getLeads();var l=null;for(var i=0;i<leads.length;i++){if(leads[i]['ID_Leada']===contextId){l=leads[i];break;}}
    if(l)context='Lead: '+contextId+' — '+(l['Nazwa_Leada']||'')+', '+(l['Kategoria_Leada']||'')+', '+(l['Status']||'')+'\n';
  }else if(contextType==='task'&&contextId){
    var tasks=getPendingTasks(true);var t=null;for(var i=0;i<tasks.length;i++){if(tasks[i]['ID_Zadania']===contextId){t=tasks[i];break;}}
    if(t){context='Zadanie: '+contextId+' — '+(t['Klient_Sprawa']||'')+', '+(t['Rodzaj_Czynnosci']||'')+', Termin: '+(t['Termin']||'')+'\n';if(t['ID_Sprawy'])caseIdForKB=t['ID_Sprawy'];}
  }
  if(caseIdForKB){try{var kb=getKnowledgeBase(caseIdForKB);if(kb.length>0){knowledgeContext='\n📚 BAZA WIEDZY:\n';var limit=Math.min(kb.length,8);for(var i=kb.length-limit;i<kb.length;i++)knowledgeContext+='📄 '+kb[i].nazwa+' ('+kb[i].data+'): '+kb[i].streszczenie.substring(0,200)+'\n';}}catch(e){}}
  if(deepMode&&caseIdForKB){
    try{var newest=getNewestFileFromCase(caseIdForKB);
    if(newest){var bw=getKnowledgeBase(caseIdForKB);var alreadyIndexed=false;for(var i=0;i<bw.length;i++){if(bw[i].link&&bw[i].link.indexOf(newest.id)>=0){alreadyIndexed=true;break;}}
    if(alreadyIndexed){deepResult='\n🕵️ DEEP: "'+newest.name+'" — już w bazie.\n';}
    else{deepResult='\n🕵️ DEEP: Czytam "'+newest.name+'"...\n';var streszczenie='';
    if(newest.mime==='application/pdf'){streszczenie=summarizePDFWithGemini(Utilities.base64Encode(DriveApp.getFileById(newest.id).getBlob().getBytes()));}
    else{var docId=newest.id,del=false;if(newest.mime!=='application/vnd.google-apps.document'){var kopia=Drive.Files.copy({title:"_temp",mimeType:"application/vnd.google-apps.document"},newest.id);docId=kopia.id;del=true;}var tekst=DocumentApp.openById(docId).getBody().getText();if(del)try{DriveApp.getFileById(docId).setTrashed(true);}catch(e){}streszczenie=tekst.substring(0,5000);}
    if(streszczenie){deepResult+='TREŚĆ:\n'+streszczenie.substring(0,2000)+'\n';try{ensureBazaWiedzySheet().appendRow([caseIdForKB,newest.name,newest.url,streszczenie.substring(0,3000),Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm"),newest.id]);}catch(e){}}}}
    else deepResult='\n🕵️ DEEP: Nie znaleziono plików.\n';}catch(e){deepResult='\n🕵️ DEEP: Błąd — '+e.message+'\n';}
  }
  var stats='';try{var s=getTaskStats();stats='Kancelaria: '+s.total+' zadań, '+s.przeterminowane+' przeterminowanych. ';}catch(e){}try{var ds=getCasesStats();stats+='Spraw: '+ds.aktywne+'.';}catch(e){}
  var prompt='Jesteś AI asystentem polskiej kancelarii prawnej. Odpowiadaj po polsku, zwięźle.\n\n'+context+knowledgeContext+deepResult+stats+'\n\nPytanie: '+question+'\n\nMax 300 słów. Odwołuj się do dokumentów jeśli istotne.';
  try{var r=UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/'+GEMINI_MODEL+':generateContent?key='+GEMINI_API_KEY,{method:"post",contentType:"application/json",payload:JSON.stringify({contents:[{parts:[{text:prompt}]}],generationConfig:{temperature:0.3,maxOutputTokens:1200}}),muteHttpExceptions:true});
  var j=JSON.parse(r.getContentText());if(j.error)return{answer:"Błąd AI: "+j.error.message};
  if(j.candidates&&j.candidates[0]&&j.candidates[0].content)return{answer:(deepMode?'🕵️ ':'⚡ ')+j.candidates[0].content.parts[0].text};
  return{answer:"Brak odpowiedzi"};}catch(e){return{answer:"Błąd: "+e.message};}
}

// ============================================================
// 🤖 GEMINI HELPER (JSON)
// ============================================================
function callGeminiJSON(prompt){
  try{var r=UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/'+GEMINI_MODEL+':generateContent?key='+GEMINI_API_KEY,{method:"post",contentType:"application/json",payload:JSON.stringify({contents:[{parts:[{text:prompt}]}],generationConfig:{temperature:0.15,maxOutputTokens:2048,response_mime_type:"application/json"}}),muteHttpExceptions:true});
  var code=r.getResponseCode();if(code===429||code===503)return{error:"Serwer zajęty ("+code+")"};
  if(code!==200){var em="HTTP "+code;try{em=JSON.parse(r.getContentText()).error.message;}catch(x){}return{error:em};}
  var j=JSON.parse(r.getContentText());if(j.error)return{error:j.error.message};
  if(!j.candidates||!j.candidates[0]||!j.candidates[0].content)return{error:"Brak odpowiedzi"};
  var t=j.candidates[0].content.parts[0].text.replace(/```json\s*/gi,"").replace(/```\s*/g,"").trim();
  try{var p=JSON.parse(t);return Array.isArray(p)?p[0]:p;}catch(e){
    try{var f=t;var o=(f.match(/{/g)||[]).length,c=(f.match(/}/g)||[]).length;if(o>c){if(f.lastIndexOf(':')>f.lastIndexOf('"'))f+='""';for(var i=0;i<o-c;i++)f+='}';}f=f.replace(/,\s*}/g,'}');var p=JSON.parse(f);return Array.isArray(p)?p[0]:p;}catch(e2){return{error:"Bad JSON: "+t.substring(0,80)};}
  }}catch(e){return{error:e.message};}
}

// ============================================================
// ZADANIA — CRUD
// ============================================================
function ensureCaseColumn(){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)return;var hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];if(hd.indexOf("ID_Sprawy")<0)sh.getRange(1,hd.length+1).setValue("ID_Sprawy").setFontWeight("bold");}
function getPendingTasks(showDone){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)throw"Brak Baza";ensureCaseColumn();ensureHourColumn();var d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],ts=[],si=h.indexOf("Status");for(var i=1;i<d.length;i++){var r=d[i];if(!r[0]&&!r[6])continue;var st=si>=0?r[si]:"";if(showDone||st.trim().toLowerCase()!=="zrobione"){var t={};for(var j=0;j<h.length;j++)t[h[j]]=r[j];t.rowNumber=i+1;ts.push(t);}}return ts;}
function getUpcomingTasks(limit){var a=getPendingTasks(false);a.sort(function(a,b){return new Date(a['Termin']||'2099-12-31')-new Date(b['Termin']||'2099-12-31');});return a.slice(0,limit||5);}
function getTaskStats(){var a=getPendingTasks(false),now=new Date();now.setHours(0,0,0,0);var s={total:a.length,procesowe:0,nieprocesowe:0,rozprawy:0,oczekujace:0,przeterminowane:0,wysokiPriorytet:0,dzisiaj:0};a.forEach(function(t){var k=(t['Kategoria']||'').toLowerCase();if(k.indexOf('procesowy')>=0&&k.indexOf('nie')<0)s.procesowe++;else if(k.indexOf('nieprocesowy')>=0)s.nieprocesowe++;else if(k.indexOf('rozprawa')>=0)s.rozprawy++;else s.oczekujace++;var d=new Date(t['Termin']);if(!isNaN(d)){d.setHours(0,0,0,0);if(d<now)s.przeterminowane++;if(d.getTime()===now.getTime())s.dzisiaj++;}if((t['Priorytet']||'').toLowerCase()==='wysoki')s.wysokiPriorytet++;});return s;}
function getStatusCounts(){var a=getPendingTasks(true),c={'Niezrobione':0,'W trakcie':0,'Do weryfikacji':0,'Zrobione':0};a.forEach(function(t){var s=(t['Status']||'').toLowerCase();if(s==='zrobione')c['Zrobione']++;else if(s.indexOf('trak')>=0)c['W trakcie']++;else if(s.indexOf('weryf')>=0)c['Do weryfikacji']++;else c['Niezrobione']++;});return c;}
function getWorkloadPerPerson(){var a=getPendingTasks(false),m={};a.forEach(function(t){var osoby=[(t['Osoba odpowiedzialna']||'').trim(),(t['Osoba_2']||'').trim()].filter(function(o){return o;});if(!osoby.length)osoby=['(brak)'];var now=new Date();now.setHours(0,0,0,0);var d=new Date(t['Termin']);var over=!isNaN(d)&&(function(){var dd=new Date(d);dd.setHours(0,0,0,0);return dd<now;})();var hi=(t['Priorytet']||'').toLowerCase()==='wysoki';osoby.forEach(function(o){if(!m[o])m[o]={total:0,przeterminowane:0,wysoki:0};m[o].total++;if(over)m[o].przeterminowane++;if(hi)m[o].wysoki++;});});return m;}
function generateTaskId(){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA),d=sh.getDataRange().getValues();var y=new Date().getFullYear(),p="ZAD-"+y+"-";if(d.length<=1)return p+"0001";for(var i=d.length-1;i>0;i--){var id=String(d[i][0]);if(id.indexOf(p)===0)return p+("0000"+(parseInt(id.replace(p,""),10)+1)).slice(-4);}return p+"0001";}
function addTask(td){
  invalidateCache_();
  var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)throw"!";ensureCaseColumn();ensureHourColumn();ensureOsoba2Column();var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var ci=h.indexOf("ID_Sprawy"),gi=h.indexOf("Godzina"),o2i=h.indexOf("Osoba_2");var id=generateTaskId(),da=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm");var row=[id,da,td.Kategoria||"Brak","Niezrobione",td.Osoba||"",td.Termin||"",td.Klient||"",td.Czynnosc||"",td.Miejsce||"",td.Uwagi||"","",td.Priorytet||"Średni"];while(row.length<h.length)row.push("");if(ci>=0)row[ci]=td.Sprawa||"";if(gi>=0)row[gi]=td.Godzina||"";if(o2i>=0)row[o2i]=td.Osoba2||"";sh.appendRow(row);zapiszLog(id,"Utworzono",(td.Klient||""));if(td.Osoba){try{wyslijPowiadomienie(td.Osoba,id,td);}catch(e){}}if(td.Osoba2&&td.Osoba2!==td.Osoba){try{wyslijPowiadomienie(td.Osoba2,id,td);}catch(e){}}return id;
}
function notifyTaskUpdate(rn,action,details){
  try{var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)return;
  var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var row=sh.getRange(rn,1,1,sh.getLastColumn()).getDisplayValues()[0];
  var tid=row[0]||'',osoba=(row[h.indexOf("Osoba odpowiedzialna")]||'').trim(),klient=row[h.indexOf("Klient_Sprawa")]||'',termin=row[h.indexOf("Termin")]||'';
  var o2i=h.indexOf("Osoba_2");var osoba2=o2i>=0?(row[o2i]||'').trim():'';
  var currentUser='';try{currentUser=Session.getActiveUser().getEmail();}catch(e){}
  var url=getWebAppUrl();
  var body='<div style="font-family:Arial,sans-serif;max-width:500px"><div style="background:#1a2332;color:#fff;padding:10px 14px;border-radius:8px 8px 0 0;font-weight:700">⚖️ '+tid+'</div><div style="background:#f1f5f9;padding:12px 14px;border:1px solid #e2e8f0;border-radius:0 0 8px 8px"><div style="font-size:14px;font-weight:700;color:#1a2332">'+klient+'</div><div style="font-size:13px;color:#64748b;margin-top:4px">📅 '+termin+'</div><div style="margin-top:8px;padding:8px;background:#e8f0fe;border-left:3px solid #3b6ce7;border-radius:4px"><b>'+action+'</b>'+(details?' — '+details:'')+'</div><div style="margin-top:10px"><a href="'+url+'" style="color:#3b6ce7;font-weight:600">→ Dashboard</a></div></div></div>';
  var seen={};[osoba,osoba2].forEach(function(em){if(em&&em.indexOf('@')>0&&!seen[em]){seen[em]=true;try{MailApp.sendEmail({to:em,subject:'📋 '+tid+' — '+action,htmlBody:body});}catch(e){console.log('Notify error: '+e.message);}}});
  }catch(e){console.log('Notify error: '+e.message);}
}
function editTask(rn,fields){invalidateCache_();var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)throw"!";ensureCaseColumn();ensureHourColumn();ensureOsoba2Column();var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var tid=sh.getRange(rn,1).getValue();if(fields['_expectedId']&&fields['_expectedId']!==tid)throw"ID mismatch: oczekiwano "+fields['_expectedId']+", znaleziono "+tid;var ch=[];Object.keys(fields).forEach(function(fn){if(fn==='_expectedId')return;var ci=h.indexOf(fn);if(ci>=0){var ov=sh.getRange(rn,ci+1).getDisplayValue(),nv=fields[fn];if(ov!==nv){sh.getRange(rn,ci+1).setValue(nv);ch.push(fn);}}});if(ch.length){zapiszLog(tid,"Edytowano",ch.join(", "));notifyTaskUpdate(rn,"Zadanie zaktualizowane",ch.join(", "));}return"OK";}
function markTaskAsDone(rn){invalidateCache_();var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)throw"!";var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];sh.getRange(rn,h.indexOf("Status")+1).setValue("Zrobione");zapiszLog(sh.getRange(rn,1).getValue(),"Status","→ Zrobione");notifyTaskUpdate(rn,"Oznaczone jako zrobione","");return"OK";}
function deleteTask(rn){invalidateCache_();var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)throw"!";var id=sh.getRange(rn,1).getValue();sh.deleteRow(rn);zapiszLog(id,"Usunięto","Zadanie usunięte");return"OK";}
function changeTaskStatus(rn,ns){invalidateCache_();var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)throw"!";var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];sh.getRange(rn,h.indexOf("Status")+1).setValue(ns);zapiszLog(sh.getRange(rn,1).getValue(),"Status","→ "+ns);notifyTaskUpdate(rn,"Zmiana statusu","→ "+ns);return"OK";}
function duplicateTask(rn){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(!sh)throw"!";var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0],row=sh.getRange(rn,1,1,sh.getLastColumn()).getDisplayValues()[0];var td={Kategoria:row[h.indexOf("Kategoria")]||"",Osoba:row[h.indexOf("Osoba odpowiedzialna")]||"",Termin:row[h.indexOf("Termin")]||"",Klient:row[h.indexOf("Klient_Sprawa")]||"",Czynnosc:row[h.indexOf("Rodzaj_Czynnosci")]||"",Miejsce:row[h.indexOf("Miejsce")]||"",Uwagi:row[h.indexOf("Uwagi_Linki")]||"",Priorytet:row[h.indexOf("Priorytet")]||"Średni",Sprawa:h.indexOf("ID_Sprawy")>=0?row[h.indexOf("ID_Sprawy")]||"":"",Godzina:h.indexOf("Godzina")>=0?row[h.indexOf("Godzina")]||"":""};return addTask(td);}
function getCasesForDropdown(){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CASES_SHEET);if(!sh)return[];var d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],l=[];for(var i=1;i<d.length;i++){if(!d[i][0])continue;if((d[i][h.indexOf("Stan")]||'').toLowerCase().indexOf('zakon')>=0)continue;l.push({id:d[i][0],klient:d[i][h.indexOf("Klient")]||"",strona:d[i][h.indexOf("Strona_Przeciwna")]||"",rodzaj:d[i][h.indexOf("Rodzaj")]||""});}return l;}

// ═══ BATCH LOAD z CacheService ═══
function getInitialData(){
  var cache=CacheService.getScriptCache();
  var cached=cache.get('initData');
  if(cached){try{var p=JSON.parse(cached);p._fromCache=true;return p;}catch(e){}}
  var result={};
  try{result.tasks=getPendingTasks(false);}catch(e){result.tasks=[];}
  try{result.caseDrop=getCasesForDropdown();}catch(e){result.caseDrop=[];}
  try{result.taskStats=getTaskStats();}catch(e){result.taskStats={total:0,przeterminowane:0,dzisiaj:0};}
  try{result.statusCounts=getStatusCounts();}catch(e){result.statusCounts={};}
  try{result.workload=getWorkloadPerPerson();}catch(e){result.workload={};}
  result.prawnicy=PRAWNICY;
  try{result.leads=getLeads();}catch(e){result.leads=[];}
  try{result.cases=getCases();}catch(e){result.cases=[];}
  try{result.crmPipeline=getCrmPipelineCounts();}catch(e){result.crmPipeline={};}
  try{result.crmStats=getCrmStats();}catch(e){result.crmStats={aktywne:0,konwersja:0};}
  try{result.casesStats=getCasesStats();}catch(e){result.casesStats={aktywne:0};}
  result._fromCache=false;result._timestamp=new Date().toISOString();
  try{var j=JSON.stringify(result);if(j.length<95000)cache.put('initData',j,300);}catch(e){}
  return result;
}
function clearDashboardCache(){CacheService.getScriptCache().remove('initData');return'OK';}

// ============================================================
// NOTATKI
// ============================================================
function ensureNotesSheet(){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(NOTES_SHEET);if(!sh){sh=ss.insertSheet(NOTES_SHEET);sh.getRange(1,1,1,10).setValues([["ID_Notatki","Data","Autor","Klient_Sprawa","ID_Zadania","Tytul","Tresc","Tagi","ID_Sprawy","ID_Leada"]]);sh.getRange(1,1,1,10).setFontWeight("bold");sh.setFrozenRows(1);}else{var hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];if(hd.indexOf("ID_Sprawy")<0)sh.getRange(1,hd.length+1).setValue("ID_Sprawy").setFontWeight("bold");hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];if(hd.indexOf("ID_Leada")<0)sh.getRange(1,hd.length+1).setValue("ID_Leada").setFontWeight("bold");}return sh;}
function generateNoteId(){var sh=ensureNotesSheet(),d=sh.getDataRange().getValues(),y=new Date().getFullYear(),p="NOT-"+y+"-";if(d.length<=1)return p+"0001";for(var i=d.length-1;i>0;i--){var id=String(d[i][0]);if(id.indexOf(p)===0)return p+("0000"+(parseInt(id.replace(p,""),10)+1)).slice(-4);}return p+"0001";}
function addNote(nd){invalidateCache_();var sh=ensureNotesSheet(),id=generateNoteId(),au="";try{au=Session.getActiveUser().getEmail();}catch(e){au="?";}var hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var row=[id,Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm"),au,nd.Klient||"",nd.TaskId||"",nd.Tytul||"",nd.Tresc||"",nd.Tagi||""];while(row.length<hd.length)row.push("");var si=hd.indexOf("ID_Sprawy");if(si>=0)row[si]=nd.Sprawa||"";var li=hd.indexOf("ID_Leada");if(li>=0)row[li]=nd.LeadId||"";sh.appendRow(row);return id;}
function getNotes(kf){var sh=ensureNotesSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],ns=[];for(var i=d.length-1;i>=1;i--){var r=d[i];if(!r[0])continue;var n={};for(var j=0;j<h.length;j++)n[h[j]]=r[j];n.rowNumber=i+1;if(kf&&(n['Klient_Sprawa']||'').toLowerCase().indexOf(kf.toLowerCase())<0)continue;ns.push(n);}return ns;}
function editNote(rn,fields){invalidateCache_();var sh=ensureNotesSheet(),h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];Object.keys(fields).forEach(function(fn){var ci=h.indexOf(fn);if(ci>=0)sh.getRange(rn,ci+1).setValue(fields[fn]);});return"OK";}
function deleteNote(rn){invalidateCache_();ensureNotesSheet().deleteRow(rn);return"OK";}

// ============================================================
// CRM — LEADY + KONTAKTY
// ============================================================
function ensureLeadsSheet(){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(CRM_LEADS);if(!sh){sh=ss.insertSheet(CRM_LEADS);sh.getRange(1,1,1,16).setValues([["ID_Leada","Data_Dodania","Nazwa_Leada","Email","Telefon","Zrodlo","Kategoria_Leada","Status","Data_Ostatniego_Kontaktu","Data_Nastepnego_Kontaktu","Przypisany_Do","Kwota_Roszczenia","Bank","Opis_Sprawy","Uwagi","Link_Folder"]]);sh.getRange(1,1,1,16).setFontWeight("bold");sh.setFrozenRows(1);}return sh;}
function ensureContactsSheet(){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(CRM_CONTACTS);if(!sh){sh=ss.insertSheet(CRM_CONTACTS);sh.getRange(1,1,1,7).setValues([["ID_Kontaktu","ID_Leada","Data","Osoba","Typ","Tresc","Status"]]);sh.getRange(1,1,1,7).setFontWeight("bold");sh.setFrozenRows(1);}return sh;}
function generateLeadId(){var sh=ensureLeadsSheet(),d=sh.getDataRange().getValues(),mx=0;for(var i=1;i<d.length;i++){var m=String(d[i][0]).match(/LEAD-(\d+)/);if(m){var n=parseInt(m[1],10);if(n>mx)mx=n;}}return"LEAD-"+("00000"+(mx+1)).slice(-5);}
function addLead(ld){invalidateCache_();var sh=ensureLeadsSheet(),id=generateLeadId(),da=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd");var fl="";try{fl=DriveApp.getFolderById(CRM_DRIVE_PARENT_ID).createFolder(id+" "+(ld.Nazwa||"")).getUrl();}catch(e){}sh.appendRow([id,da,ld.Nazwa||"",ld.Email||"",ld.Telefon||"",ld.Zrodlo||"",ld.Kategoria||"",ld.Status||"Nowy","",ld.DataNastepnego||"",ld.Przypisany||"",ld.Kwota||"",ld.Bank||"",ld.Opis||"",ld.Uwagi||"",fl]);zapiszLog(id,"CRM: Nowy",(ld.Nazwa||""));return{id:id,folderLink:fl};}
function getLeads(){var sh=ensureLeadsSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],ls=[];for(var i=1;i<d.length;i++){var r=d[i];if(!r[0])continue;var l={};for(var j=0;j<h.length;j++)l[h[j]]=r[j];l.rowNumber=i+1;var lC=l['Data_Ostatniego_Kontaktu'],nC=l['Data_Nastepnego_Kontaktu'];l._dsc=null;l._dtf=null;if(lC){try{var dd=new Date(lC),now=new Date();now.setHours(0,0,0,0);dd.setHours(0,0,0,0);l._dsc=Math.round((now-dd)/864e5);}catch(e){}}if(nC){try{var dd=new Date(nC),now=new Date();now.setHours(0,0,0,0);dd.setHours(0,0,0,0);l._dtf=Math.round((dd-now)/864e5);}catch(e){}}ls.push(l);}return ls;}
function editLead(rn,fields){invalidateCache_();var sh=ensureLeadsSheet(),h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var lid=sh.getRange(rn,1).getValue(),ch=[];Object.keys(fields).forEach(function(fn){var ci=h.indexOf(fn);if(ci>=0){var ov=sh.getRange(rn,ci+1).getDisplayValue(),nv=fields[fn];if(ov!==nv){sh.getRange(rn,ci+1).setValue(nv);ch.push(fn);}}});if(ch.length)zapiszLog(lid,"CRM: Edycja",ch.join(", "));return"OK";}
function changeLeadStatus(rn,ns){invalidateCache_();var sh=ensureLeadsSheet(),h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];sh.getRange(rn,h.indexOf("Status")+1).setValue(ns);zapiszLog(sh.getRange(rn,1).getValue(),"CRM: Status","→ "+ns);return"OK";}
function generateContactId(){var sh=ensureContactsSheet(),d=sh.getDataRange().getValues(),y=new Date().getFullYear(),p="KON-"+y+"-";if(d.length<=1)return p+"0001";for(var i=d.length-1;i>0;i--){var id=String(d[i][0]);if(id.indexOf(p)===0)return p+("0000"+(parseInt(id.replace(p,""),10)+1)).slice(-4);}return p+"0001";}
function addContact(cd){invalidateCache_();var sh=ensureContactsSheet(),id=generateContactId(),au="";try{au=Session.getActiveUser().getEmail();}catch(e){au="?";}var da=cd.Data||Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd");sh.appendRow([id,cd.LeadId||"",da,cd.Osoba||au,cd.Typ||"",cd.Tresc||"",cd.Status||"Completed"]);if(cd.LeadId){try{var lsh=ensureLeadsSheet(),ld=lsh.getDataRange().getDisplayValues(),lh=ld[0],di=lh.indexOf("Data_Ostatniego_Kontaktu");for(var i=1;i<ld.length;i++){if(ld[i][0]===cd.LeadId&&di>=0){lsh.getRange(i+1,di+1).setValue(da);break;}}}catch(e){}}return id;}
function getContactsForLead(leadId){var sh=ensureContactsSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],cs=[];for(var i=d.length-1;i>=1;i--){if(d[i][1]===leadId){var c={};for(var j=0;j<h.length;j++)c[h[j]]=d[i][j];cs.push(c);}}return cs;}
function getLeadFullCard(leadId){var leads=getLeads();var lead=null;for(var i=0;i<leads.length;i++){if(leads[i]['ID_Leada']===leadId){lead=leads[i];break;}}if(!lead)return null;var result={lead:lead,contacts:[],notes:[],tasks:[],emails:[],kpi:{}};result.contacts=getContactsForLead(leadId);var nsh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOTES_SHEET);if(nsh){var nd=nsh.getDataRange().getDisplayValues(),nh=nd[0],nli=nh.indexOf("ID_Leada");for(var i=nd.length-1;i>=1;i--){if(nli>=0&&nd[i][nli]===leadId){var n={};for(var j=0;j<nh.length;j++)n[nh[j]]=nd[i][j];n.rowNumber=i+1;result.notes.push(n);}}}var leadName=(lead['Nazwa_Leada']||'').toLowerCase().trim();if(leadName){var tsh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BAZA);if(tsh){var td=tsh.getDataRange().getDisplayValues(),th=td[0];for(var i=1;i<td.length;i++){if(!td[i][0])continue;if((td[i][th.indexOf("Klient_Sprawa")]||'').toLowerCase().indexOf(leadName)>=0){var t={};for(var j=0;j<th.length;j++)t[th[j]]=td[i][j];t.rowNumber=i+1;result.tasks.push(t);}}}}var leadEmail=(lead['Email']||'').toLowerCase().trim();if(leadEmail){var msh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MAIL_SHEET);if(msh){var md=msh.getDataRange().getDisplayValues(),mh=md[0];for(var i=md.length-1;i>=1;i--){var od=(md[i][mh.indexOf("Od")]||'').toLowerCase(),doo=(md[i][mh.indexOf("Do")]||'').toLowerCase();if(od.indexOf(leadEmail)>=0||doo.indexOf(leadEmail)>=0){var m={};for(var j=0;j<mh.length;j++)m[mh[j]]=md[i][j];result.emails.push(m);}}}}var dodany=lead['Data_Dodania']||'';var dwp=0;try{var dd=new Date(dodany),now=new Date();now.setHours(0,0,0,0);dd.setHours(0,0,0,0);dwp=Math.round((now-dd)/864e5);}catch(e){}result.kpi={dniWPipeline:dwp,liczbaKontaktow:result.contacts.length,ostatniKontakt:lead._dsc,liczbaMaili:result.emails.length,aktywneZadania:result.tasks.filter(function(t){return(t['Status']||'').toLowerCase()!=='zrobione';}).length,zrobioneZadania:result.tasks.filter(function(t){return(t['Status']||'').toLowerCase()==='zrobione';}).length};result.sprawa=null;var csh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CASES_SHEET);if(csh){var cd=csh.getDataRange().getDisplayValues(),ch=cd[0],cli=ch.indexOf("ID_Leada");for(var i=1;i<cd.length;i++){if(cli>=0&&cd[i][cli]===leadId){result.sprawa={id:cd[i][0],klient:cd[i][ch.indexOf("Klient")]||"",stan:cd[i][ch.indexOf("Stan")]||""};break;}}}return result;}
function getCrmStats(){var ls=getLeads(),s={total:ls.length,aktywne:0,umowa:0,odmowa:0,followUpDzisiaj:0,bezKontaktu7:0,konwersja:0};ls.forEach(function(l){var st=(l['Status']||'').toLowerCase();if(st.indexOf('umowa')>=0)s.umowa++;else if(st.indexOf('odmowa')>=0)s.odmowa++;else s.aktywne++;if(l._dsc!==null&&l._dsc>7&&st.indexOf('umowa')<0&&st.indexOf('odmowa')<0)s.bezKontaktu7++;if(l._dtf!==null&&l._dtf<=0&&st.indexOf('umowa')<0&&st.indexOf('odmowa')<0)s.followUpDzisiaj++;});s.konwersja=s.total>0?Math.round((s.umowa/s.total)*100):0;return s;}
function getCrmPipelineCounts(){var ls=getLeads(),c={'Nowy':0,'Kontakt':0,'Wysłana oferta':0,'Negocjacje':0,'Podpisana umowa':0,'Odmowa':0};ls.forEach(function(l){var st=(l['Status']||'').trim();if(c[st]!==undefined)c[st]++;else{var sl=st.toLowerCase();if(sl.indexOf('oferta')>=0)c['Wysłana oferta']++;else if(sl.indexOf('negocj')>=0)c['Negocjacje']++;else if(sl.indexOf('umowa')>=0)c['Podpisana umowa']++;else if(sl.indexOf('odmowa')>=0)c['Odmowa']++;else if(sl==='kontakt')c['Kontakt']++;else c['Nowy']++;}});return c;}
function przypFollowUpEmail(){var ls=getLeads(),al={};ls.forEach(function(l){var st=(l['Status']||'').toLowerCase();if(st.indexOf('umowa')>=0||st.indexOf('odmowa')>=0)return;var os=l['Przypisany_Do']||'';if(!os||os.indexOf('@')<0)return;var a=null;if(l._dtf!==null&&l._dtf<=0)a={type:'f',lead:l};else if(l._dsc!==null&&l._dsc>7)a={type:'n',days:l._dsc,lead:l};if(a){if(!al[os])al[os]=[];al[os].push(a);}});var url=getWebAppUrl();Object.keys(al).forEach(function(em){var items=al[em],lines=items.map(function(a){return(a.type==='f'?"📞":"⏰ "+a.days+"d")+" | "+a.lead['ID_Leada']+" | "+a.lead['Nazwa_Leada'];});try{MailApp.sendEmail(em,"🎯 "+items.length,lines.join("\n")+"\n\n"+url);}catch(e){}});}

// ============================================================
// 📧 KORESPONDENCJA + AUTO-SKAN
// ============================================================
function ensureMailSheet(){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(MAIL_SHEET);if(!sh){sh=ss.insertSheet(MAIL_SHEET);sh.getRange(1,1,1,11).setValues([["ID_Koresp","Data","Od","Do","Temat","Tresc","ID_Sprawy","Kierunek","MessageId","Matched_By","ID_Leada"]]);sh.getRange(1,1,1,11).setFontWeight("bold");sh.setFrozenRows(1);}else{var hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];if(hd.indexOf("ID_Leada")<0)sh.getRange(1,hd.length+1).setValue("ID_Leada").setFontWeight("bold");}return sh;}
function generateMailId(){var sh=ensureMailSheet(),d=sh.getDataRange().getValues(),y=new Date().getFullYear(),p="MAIL-"+y+"-";if(d.length<=1)return p+"0001";for(var i=d.length-1;i>0;i--){var id=String(d[i][0]);if(id.indexOf(p)===0)return p+("0000"+(parseInt(id.replace(p,""),10)+1)).slice(-4);}return p+"0001";}
function isMailDuplicate(msgId){if(!msgId)return false;var sh=ensureMailSheet(),d=sh.getDataRange().getValues(),h=d[0],mi=h.indexOf("MessageId");for(var i=1;i<d.length;i++){if(mi>=0&&d[i][mi]===msgId)return true;}return false;}
function addMailToCase(md){var sh=ensureMailSheet();if(md.MessageId&&isMailDuplicate(md.MessageId))return{id:"dup",duplicate:true};var id=generateMailId();var hd=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var row=[id,md.Data||"",md.Od||"",md.Do||"",md.Temat||"",md.Tresc||"",md.Sprawa||"",md.Kierunek||"Przychodzący",md.MessageId||"",md.MatchedBy||"manual"];var li=hd.indexOf("ID_Leada");while(row.length<hd.length)row.push("");if(li>=0)row[li]=md.LeadId||"";sh.appendRow(row);zapiszLog(md.Sprawa||id,"📧","Od: "+(md.Od||"").substring(0,30));return{id:id,duplicate:false};}
function getOrCreateLabel(n){var l=GmailApp.getUserLabelByName(n);if(!l)l=GmailApp.createLabel(n);return l;}
function applyGmailLabel(msg,caseId){try{var t=msg.getThread();getOrCreateLabel("Sprawy/"+caseId).addToThread(t);getOrCreateLabel("Sprawy").addToThread(t);}catch(e){}}
function extractEmail(s){if(!s)return"";var m=s.match(/<([^>]+)>/);return m?m[1]:s.indexOf("@")>=0?s.trim():"";}

function autoScanEmails(){var props=PropertiesService.getScriptProperties();var ls=props.getProperty("lastMailScan");var after;if(ls)after=new Date(ls);else{after=new Date();after.setDate(after.getDate()-1);}props.setProperty("lastMailScan",new Date().toISOString());var as=Utilities.formatDate(after,Session.getScriptTimeZone(),"yyyy/MM/dd");var threads=GmailApp.search("after:"+as+" -category:promotions -category:social -category:updates",0,50);if(!threads.length)return;var idx=buildMatchIndex();var added=0;for(var t=0;t<threads.length;t++){var msgs=threads[t].getMessages();for(var m=0;m<msgs.length;m++){var msg=msgs[m];if(msg.getDate()<after)continue;var mid=msg.getId();if(isMailDuplicate(mid))continue;var from=msg.getFrom()||"",to=msg.getTo()||"",subj=msg.getSubject()||"",body=(msg.getPlainBody()||"").substring(0,5000);var match=matchEmailToCase(from,to,subj,idx);if(!match.caseId)match=matchEmailWithAI(from,subj,body.substring(0,800),idx.caseIds);if(!match.caseId)continue;var fe=extractEmail(from).toLowerCase();var kier=(FIRM_DOMAIN&&fe.indexOf(FIRM_DOMAIN)>=0)?"Wychodzący":"Przychodzący";var r=addMailToCase({Data:Utilities.formatDate(msg.getDate(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm"),Od:from,Do:to,Temat:subj,Tresc:body,Sprawa:match.caseId,Kierunek:kier,MessageId:mid,MatchedBy:match.method});if(!r.duplicate){added++;applyGmailLabel(msg,match.caseId);}}}if(added)Logger.log("AutoScan: +"+added);}
function buildMatchIndex(){var ss=SpreadsheetApp.getActiveSpreadsheet(),idx={caseIds:[],clientEmails:{},stronyEmails:{},clientNames:{}};var csh=ss.getSheetByName(CASES_SHEET);if(csh){var cd=csh.getDataRange().getDisplayValues(),ch=cd[0];for(var i=1;i<cd.length;i++){var st=(cd[i][ch.indexOf("Stan")]||"").toLowerCase();if(st.indexOf("zakon")>=0)continue;var cid=cd[i][0],kl=cd[i][ch.indexOf("Klient")]||"";idx.caseIds.push({id:cid,klient:kl,strona:cd[i][ch.indexOf("Strona_Przeciwna")]||"",rodzaj:cd[i][ch.indexOf("Rodzaj")]||""});if(kl){var k=kl.toLowerCase().trim();if(!idx.clientNames[k])idx.clientNames[k]=[];idx.clientNames[k].push(cid);}}}var ksh=ss.getSheetByName(DICT_KLIENCI);if(ksh){var kd=ksh.getDataRange().getDisplayValues(),kh=kd[0];for(var i=1;i<kd.length;i++){var em=(kd[i][kh.indexOf("Email")]||"").toLowerCase().trim(),nz=(kd[i][0]||"").toLowerCase().trim();if(em&&nz)idx.clientEmails[em]=nz;}}var ssh=ss.getSheetByName(DICT_STRONY);if(ssh){var sd=ssh.getDataRange().getDisplayValues(),shh=sd[0];for(var i=1;i<sd.length;i++){var em=(sd[i][shh.indexOf("Email")]||"").toLowerCase().trim(),nz=(sd[i][0]||"").toLowerCase().trim();if(em&&nz)idx.stronyEmails[em]=nz;}}return idx;}
function matchEmailToCase(from,to,subject,idx){var idM=subject.match(/\b(SF|SK|SG|SC|SR|SEU|SP|SD|SX)\d{3,5}\b/i);if(idM){var fid=idM[0].toUpperCase();for(var i=0;i<idx.caseIds.length;i++){if(idx.caseIds[i].id===fid)return{caseId:fid,method:"subject_id"};}}var fe=extractEmail(from).toLowerCase();if(fe&&idx.clientEmails[fe]){var cn=idx.clientEmails[fe];if(idx.clientNames[cn]&&idx.clientNames[cn].length)return{caseId:idx.clientNames[cn][0],method:"client_email"};}if(fe&&idx.stronyEmails[fe]){var sn=idx.stronyEmails[fe];var ss2=SpreadsheetApp.getActiveSpreadsheet(),csh=ss2.getSheetByName(CASES_SHEET);if(csh){var cd=csh.getDataRange().getDisplayValues(),ch=cd[0];for(var i=1;i<cd.length;i++){if((cd[i][ch.indexOf("Stan")]||"").toLowerCase().indexOf("zakon")>=0)continue;if((cd[i][ch.indexOf("Strona_Przeciwna")]||"").toLowerCase().trim()===sn)return{caseId:cd[i][0],method:"strona_email"};}}}var te=extractEmail(to).toLowerCase();if(te&&idx.clientEmails[te]){var cn=idx.clientEmails[te];if(idx.clientNames[cn]&&idx.clientNames[cn].length)return{caseId:idx.clientNames[cn][0],method:"client_to"};}var sl=subject.toLowerCase();for(var n in idx.clientNames){var pts=n.split(/\s+/);for(var p=0;p<pts.length;p++){if(pts[p].length>3&&sl.indexOf(pts[p])>=0)return{caseId:idx.clientNames[n][0],method:"subject_name"};}}return{caseId:null,method:null};}
function matchEmailWithAI(from,subject,body,cases){if(!cases||!cases.length)return{caseId:null,method:null};var desc=cases.map(function(c){return c.id+": "+c.klient+(c.strona?" vs "+c.strona:"");}).join("\n");var prompt='Dopasuj email do sprawy.\nOd: '+from+'\nTemat: '+subject+'\nTreść: '+body+'\nSPRAWY:\n'+desc+'\nJSON: {"id":"SF0042","pewnosc":"wysoka|średnia"} lub {"id":null}\nTYLKO JSON.';try{var r=UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/'+GEMINI_MODEL+':generateContent?key='+GEMINI_API_KEY,{method:"post",contentType:"application/json",payload:JSON.stringify({contents:[{parts:[{text:prompt}]}],generationConfig:{temperature:0.05,maxOutputTokens:100}}),muteHttpExceptions:true});var j=JSON.parse(r.getContentText());if(j.candidates&&j.candidates[0]&&j.candidates[0].content){var t=j.candidates[0].content.parts[0].text.replace(/```json\s*/gi,"").replace(/```\s*/g,"").trim();try{var res=JSON.parse(t);if(res.id){for(var i=0;i<cases.length;i++){if(cases[i].id===res.id)return{caseId:res.id,method:"ai"+(res.pewnosc?"_"+res.pewnosc:"")};}}}catch(e){}}}catch(e){}return{caseId:null,method:null};}
// ============================================================
// GMAIL ADD-ON — v13.3 (3 osobne karty przypisania + lepsze etykiety zadań)
// ============================================================
// 🔄 INSTRUKCJA:
// Znajdź w Code.gs "// GMAIL ADD-ON", zaznacz wszystko do "// DMS — SPRAWY",
// usuń, wklej całość poniżej. Ctrl+S.
// ============================================================

function onGmailHomepage(e){return buildCard(null,null);}
function onGmailMessageOpen(e){var msgId=e&&e.gmail?e.gmail.messageId:null;var sE=null;if(msgId){try{sE=extractEmail(GmailApp.getMessageById(msgId).getFrom()||"").toLowerCase();}catch(err){}}return buildCard(msgId,sE);}

// ── HELPERS ──
function _sn_(email){return email?String(email).split('@')[0]:'';}
function _catIcon_(kat){if(!kat)return'📄';var k=kat.toLowerCase();if(k.indexOf('rozprawa')>=0)return'⚖️';if(k.indexOf('oczekuj')>=0)return'⏸️';if(k.indexOf('procesowy')>=0&&k.indexOf('nie')<0)return'📋';if(k.indexOf('nieprocesowy')>=0)return'📌';return'📄';}
function _catShort_(kat){if(!kat)return'';var k=kat.toLowerCase();if(k.indexOf('rozprawa')>=0)return'Rozprawa';if(k.indexOf('oczekuj')>=0)return'Oczekuj.';if(k.indexOf('procesowy')>=0&&k.indexOf('nie')<0)return'Proces.';if(k.indexOf('nieprocesowy')>=0)return'Niepr.';return kat.substring(0,10);}
function _dlInfo_(termin){var d=new Date(termin);if(isNaN(d))return{emoji:'📅',text:'—',color:'#94a3b8',urgent:false};var now=new Date();now.setHours(0,0,0,0);d.setHours(0,0,0,0);var days=Math.round((d-now)/864e5);if(days<0)return{emoji:'🔴',text:Math.abs(days)+'d temu',color:'#dc2626',urgent:true};if(days===0)return{emoji:'⚠️',text:'DZIŚ',color:'#d97706',urgent:true};if(days===1)return{emoji:'🟡',text:'jutro',color:'#d97706',urgent:false};if(days<=3)return{emoji:'🟠',text:'za '+days+'d',color:'#ea580c',urgent:false};if(days<=7)return{emoji:'🟢',text:'za '+days+'d',color:'#16a34a',urgent:false};return{emoji:'📅',text:termin,color:'#64748b',urgent:false};}
function _colorBold_(text,color){return '<b>'+text+'</b>';}
function _gtDate_(termin){if(!termin)return'brak terminu';var d=new Date(termin);if(isNaN(d))return'brak terminu';var now=new Date();now.setHours(0,0,0,0);var dd=new Date(d.getTime());dd.setHours(0,0,0,0);var days=Math.round((dd-now)/864e5);if(days<0)return'⚠️ '+Math.abs(days)+'d temu';if(days===0)return'Dziś';if(days===1)return'jutro';var dn=['nd','pn','wt','śr','cz','pt','sb'];var mn=['sty','lut','mar','kwi','maj','cze','lip','sie','wrz','paź','lis','gru'];return dn[d.getDay()]+', '+d.getDate()+' '+mn[d.getMonth()];}

function _withBackFooter_(cardBuilder){
  cardBuilder.setFixedFooter(CardService.newFixedFooter()
    .setPrimaryButton(CardService.newTextButton().setText("← Wróć").setOnClickAction(CardService.newAction().setFunctionName("onBack")))
    .setSecondaryButton(CardService.newTextButton().setText("🏠 Start").setOnClickAction(CardService.newAction().setFunctionName("onGoHome"))));
  return cardBuilder;
}
function onBack(e){return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().popCard()).build();}
function onGoHome(e){return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().popToRoot()).build();}

// ════════════════════════════════════════════
// 📧 ARKUSZ: Maile_Przypisane
// ════════════════════════════════════════════
var MAILE_PRZYPISANE_SHEET="Maile_Przypisane";
function ensureMailePrzypisaneSheet(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(MAILE_PRZYPISANE_SHEET);
  if(!sh){sh=ss.insertSheet(MAILE_PRZYPISANE_SHEET);sh.getRange(1,1,1,11).setValues([["ID_Przypisania","Data","Typ","ID_Obiektu","Od","Do","Temat","Tresc","Kierunek","MessageId","MatchedBy"]]);sh.getRange(1,1,1,11).setFontWeight("bold");sh.setFrozenRows(1);}
  return sh;
}
function generateMPId(){var sh=ensureMailePrzypisaneSheet(),d=sh.getDataRange().getValues(),y=new Date().getFullYear(),p="MP-"+y+"-";if(d.length<=1)return p+"0001";for(var i=d.length-1;i>0;i--){var id=String(d[i][0]);if(id.indexOf(p)===0)return p+("0000"+(parseInt(id.replace(p,""),10)+1)).slice(-4);}return p+"0001";}
function isMailPrzypisanyDuplicate(msgId,typ,idObiektu){if(!msgId)return false;var sh=ensureMailePrzypisaneSheet(),d=sh.getDataRange().getValues(),h=d[0];var mi=h.indexOf("MessageId"),ti=h.indexOf("Typ"),oi=h.indexOf("ID_Obiektu");for(var i=1;i<d.length;i++){if(mi>=0&&ti>=0&&oi>=0&&d[i][mi]===msgId&&d[i][ti]===typ&&d[i][oi]===idObiektu)return true;}return false;}
function addMailPrzypisany(md){if(md.MessageId&&isMailPrzypisanyDuplicate(md.MessageId,md.typ,md.idObiektu))return{id:"dup",duplicate:true};var sh=ensureMailePrzypisaneSheet(),id=generateMPId();sh.appendRow([id,md.Data||"",md.typ||"",md.idObiektu||"",md.Od||"",md.Do||"",md.Temat||"",md.Tresc||"",md.Kierunek||"Przychodzący",md.MessageId||"",md.MatchedBy||"manual"]);zapiszLog(md.idObiektu||id,"📧 Mail","Typ: "+md.typ+" | Od: "+(md.Od||"").substring(0,30));return{id:id,duplicate:false};}
function getMailePrzypisane(typ,idObiektu,limit){var sh=ensureMailePrzypisaneSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],ti=h.indexOf("Typ"),oi=h.indexOf("ID_Obiektu"),items=[];limit=limit||10;for(var i=d.length-1;i>=1&&items.length<limit;i--){if(d[i][ti]===typ&&d[i][oi]===idObiektu){var m={};for(var j=0;j<h.length;j++)m[h[j]]=d[i][j];items.push(m);}}return items;}

// ── DROPDOWN HELPERS ──
function getLeadsForDropdown(){try{var leads=getLeads();return leads.filter(function(l){var st=(l['Status']||'').toLowerCase();return st.indexOf('umowa')<0&&st.indexOf('odmowa')<0;}).sort(function(a,b){return new Date(b['Data_Dodania']||'1970-01-01')-new Date(a['Data_Dodania']||'1970-01-01');}).slice(0,50);}catch(e){return[];}}
function getTasksForDropdown(){try{var tasks=getPendingTasks(false);return tasks.sort(function(a,b){return new Date(a['Termin']||'2099-12-31')-new Date(b['Termin']||'2099-12-31');}).slice(0,60);}catch(e){return[];}}

// ════════════════════════════════════════════
// GŁÓWNA KARTA
// ════════════════════════════════════════════
function buildCard(messageId,senderEmail){
  var card=CardService.newCardBuilder();
  card.setHeader(CardService.newCardHeader().setTitle("⚖️ Kancelaria").setImageUrl("https://www.gstatic.com/images/branding/product/1x/apps_script_48dp.png"));

  // ── JEDEN ODCZYT BAZY — reużywany przez statystyki + listę ──
  var allTasks=[];try{allTasks=getPendingTasks(false);}catch(e){}
  var me="";try{me=Session.getActiveUser().getEmail();}catch(e){}
  var now=new Date();now.setHours(0,0,0,0);
  var over=0,today=0,mine=[];
  allTasks.forEach(function(t){
    var d=new Date(t['Termin']);
    if(!isNaN(d)){var dd=new Date(d);dd.setHours(0,0,0,0);if(dd<now)over++;if(dd.getTime()===now.getTime())today++;}
    if(me&&(t['Osoba odpowiedzialna']||'').trim().toLowerCase()===me.toLowerCase())mine.push(t);
  });
  mine.sort(function(a,b){return new Date(a['Termin']||'2099-12-31')-new Date(b['Termin']||'2099-12-31');});

  // ── ROZPOZNANY NADAWCA (pierwsza sekcja gdy mail otwarty) ──
  if(senderEmail&&senderEmail.indexOf("@")>=0){
    var rec=recognizeSender(senderEmail);
    if(rec.lead){
      var l=rec.lead;
      var ls=CardService.newCardSection().setHeader("🎯 "+(l['Nazwa_Leada']||''));
      ls.addWidget(CardService.newDecoratedText().setTopLabel(l['ID_Leada']+" · "+l['Status']).setText('<b>'+(l['Nazwa_Leada']||'')+'</b>').setBottomLabel((l['Kategoria_Leada']||'')+(l['Bank']?' · '+l['Bank']:'')+(l['Telefon']?' · 📞 '+l['Telefon']:'')).setWrapText(true));
      if(l['Opis_Sprawy'])ls.addWidget(CardService.newTextParagraph().setText("<i>"+l['Opis_Sprawy'].substring(0,120)+"</i>"));
      ls.addWidget(CardService.newButtonSet()
        .addButton(CardService.newTextButton().setText("🔍 Szczegóły").setOnClickAction(CardService.newAction().setFunctionName("onShowLeadDetail").setParameters({leadId:l['ID_Leada']})))
        .addButton(CardService.newTextButton().setText("📞 Kontakt").setOnClickAction(CardService.newAction().setFunctionName("onQuickContactFromGmail").setParameters({leadId:l['ID_Leada']})))
        .addButton(CardService.newTextButton().setText("📝 Notatka").setOnClickAction(CardService.newAction().setFunctionName("onQuickNoteCard").setParameters({leadId:l['ID_Leada'],leadName:l['Nazwa_Leada']||""}))));
      card.addSection(ls);
    }
    if(rec.sprawa){
      var sp=rec.sprawa;
      var sps=CardService.newCardSection().setHeader("⚖️ "+(sp['ID_Sprawy']||''));
      sps.addWidget(CardService.newDecoratedText().setTopLabel((sp['Rodzaj']||'')+' · '+(sp['Stan']||'')).setText('<b>'+(sp['Klient']||'')+" vs "+(sp['Strona_Przeciwna']||'')+'</b>').setBottomLabel((sp['Sad_I']||'')+(sp['Sygnatura_I']?' · '+sp['Sygnatura_I']:'')).setWrapText(true));
      if(sp['Prawnik'])sps.addWidget(CardService.newDecoratedText().setTopLabel("Prawnik").setText(_sn_(sp['Prawnik'])));
      var btns=CardService.newButtonSet().addButton(CardService.newTextButton().setText("🔍 Szczegóły").setOnClickAction(CardService.newAction().setFunctionName("onShowCaseDetail").setParameters({caseId:sp['ID_Sprawy']||''})));
      if(sp['Link_Folder']){btns.addButton(CardService.newTextButton().setText("📁 Folder").setOpenLink(CardService.newOpenLink().setUrl(sp['Link_Folder'])));}
      sps.addWidget(btns);
      card.addSection(sps);
    }
    if(!rec.lead&&!rec.sprawa){
      card.addSection(CardService.newCardSection().setHeader("👤 Nadawca")
        .addWidget(CardService.newDecoratedText().setTopLabel("Nieznany nadawca").setText(senderEmail).setWrapText(true))
        .addWidget(CardService.newTextButton().setText("🎯 Dodaj jako lead").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#10b981").setOnClickAction(CardService.newAction().setFunctionName("onExtractLeadFromGmail").setParameters({msgId:messageId||""}))));
    }
  }

  // ── PRZYPISZ EMAIL (ButtonSet = 1 widget zamiast 3 osobnych) ──
  if(messageId){
    var ae=CardService.newCardSection().setHeader("📧 Przypisz email").setCollapsible(true).setNumUncollapsibleWidgets(2);
    ae.addWidget(CardService.newButtonSet()
      .addButton(CardService.newTextButton().setText("⚖️ Sprawa").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#3b82f6").setOnClickAction(CardService.newAction().setFunctionName("onShowAssignToCase").setParameters({msgId:messageId})))
      .addButton(CardService.newTextButton().setText("🎯 Lead").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#0d9488").setOnClickAction(CardService.newAction().setFunctionName("onShowAssignToLead").setParameters({msgId:messageId})))
      .addButton(CardService.newTextButton().setText("📋 Zadanie").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#6366f1").setOnClickAction(CardService.newAction().setFunctionName("onShowAssignToTask").setParameters({msgId:messageId}))));
    ae.addWidget(CardService.newTextButton().setText("🤖 Sczytaj leada (AI)").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#10b981").setOnClickAction(CardService.newAction().setFunctionName("onExtractLeadFromGmail").setParameters({msgId:messageId})));
    card.addSection(ae);
  }

  // ── MOJE TERMINY vs ROZPRAWY (dwie sekcje) ──
  var mineTerminy=mine.filter(function(t){return (t['Kategoria']||'').toLowerCase().indexOf('rozprawa')<0;});
  var _now2=new Date();_now2.setHours(0,0,0,0);
  var mineRozprawy=mine.filter(function(t){if((t['Kategoria']||'').toLowerCase().indexOf('rozprawa')<0)return false;var d=new Date(t['Termin']);if(isNaN(d))return true;var dd=new Date(d);dd.setHours(0,0,0,0);return dd>=_now2;});
  var myOver=0,myToday=0;
  mineTerminy.forEach(function(t){var d=new Date(t['Termin']);if(isNaN(d))return;var dd=new Date(d);dd.setHours(0,0,0,0);if(dd<now)myOver++;if(dd.getTime()===now.getTime())myToday++;});

  // Helper: renderuje zadanie w stylu Google Tasks (2 linie, bez dividerów)
  function _taskRow_(section, t){
    var pri=(t['Priorytet']||'').toLowerCase()==='wysoki';
    var dateStr=_gtDate_(t['Termin']);
    var czyn=(t['Rodzaj_Czynnosci']||'').substring(0,40);
    var botLbl=dateStr+(t['Godzina']?' · '+t['Godzina']:'')+' · '+_catShort_(t['Kategoria'])+(czyn?' · '+czyn:'');
    section.addWidget(CardService.newDecoratedText()
      .setText((pri?'🔥 ':'')+(t['Klient_Sprawa']||'').substring(0,55))
      .setBottomLabel(botLbl)
      .setWrapText(true)
      .setOnClickAction(CardService.newAction().setFunctionName("onShowTaskDetail").setParameters({rn:String(t.rowNumber)})));
  }

  // Sekcja 1: Terminy (domyślnie rozwinięta, 3 uncollapsible = 3 zadania bez dividerów)
  var tHdr="📋 Moje terminy ("+mineTerminy.length+")";
  if(myOver>0||myToday>0)tHdr+="  ·  "+(myOver>0?"🔴 "+myOver:"")+(myOver>0&&myToday>0?" · ":"")+(myToday>0?"⚠️ "+myToday+" dziś":"");
  var terminSection=CardService.newCardSection().setHeader(tHdr).setCollapsible(true).setNumUncollapsibleWidgets(3);
  if(mineTerminy.length){
    mineTerminy.slice(0,7).forEach(function(t){_taskRow_(terminSection,t);});
    if(mineTerminy.length>7)terminSection.addWidget(CardService.newTextButton().setText("Wszystkie "+mineTerminy.length+" →").setOnClickAction(CardService.newAction().setFunctionName("onShowAllMyTasks")));
  }else{terminSection.addWidget(CardService.newTextParagraph().setText("🎉 Brak terminów!"));}
  card.addSection(terminSection);

  // Sekcja 2: Rozprawy (domyślnie zwinięta)
  var rHdr="⚖️ Moje rozprawy ("+mineRozprawy.length+")";
  var rozpSection=CardService.newCardSection().setHeader(rHdr).setCollapsible(true).setNumUncollapsibleWidgets(0);
  if(mineRozprawy.length){
    mineRozprawy.slice(0,7).forEach(function(t){
      var pri=(t['Priorytet']||'').toLowerCase()==='wysoki';
      var dateStr=_gtDate_(t['Termin']);
      var botLbl=dateStr+(t['Godzina']?' · '+t['Godzina']:' ')+(t['Miejsce']?' · 🏛️ '+(t['Miejsce']||'').substring(0,30):'');
      rozpSection.addWidget(CardService.newDecoratedText()
        .setText((pri?'🔥 ':'')+(t['Klient_Sprawa']||'').substring(0,55))
        .setBottomLabel(botLbl)
        .setWrapText(true)
        .setOnClickAction(CardService.newAction().setFunctionName("onShowTaskDetail").setParameters({rn:String(t.rowNumber)})));
    });
    if(mineRozprawy.length>7)rozpSection.addWidget(CardService.newTextButton().setText("Wszystkie "+mineRozprawy.length+" →").setOnClickAction(CardService.newAction().setFunctionName("onShowAllMyTasks")));
  }else{rozpSection.addWidget(CardService.newTextParagraph().setText("Brak rozpraw"));}
  card.addSection(rozpSection);

  // ── NOWE ZADANIE ──
  var as=CardService.newCardSection().setHeader("➕ Nowe zadanie").setCollapsible(true).setNumUncollapsibleWidgets(0);
  as.addWidget(CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Kategoria").setFieldName("t_kategoria").addItem("📋 Termin procesowy","Termin procesowy",true).addItem("📌 Termin nieprocesowy","Termin nieprocesowy",false).addItem("⏸️ Termin oczekujący","Termin oczekujący",false).addItem("⚖️ Rozprawa","Rozprawa",false));
  as.addWidget(CardService.newDatePicker().setTitle("Termin").setFieldName("t_termin"));
  as.addWidget(CardService.newTextInput().setFieldName("t_klient").setTitle("Klient / Sprawa"));
  as.addWidget(CardService.newTextInput().setFieldName("t_czynnosc").setTitle("Czynność"));
  var osobaDropdown=CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Osoba odpowiedzialna").setFieldName("t_osoba");
  var currentUser="";try{currentUser=Session.getActiveUser().getEmail();}catch(e){}
  var prawList=getPrawnicy();var isMeInList=false;
  prawList.forEach(function(p){if(p.email===currentUser)isMeInList=true;});
  if(currentUser&&!isMeInList){osobaDropdown.addItem("— Ja ("+_sn_(currentUser)+") —",currentUser,true);}
  prawList.forEach(function(p){osobaDropdown.addItem(p.nazwa,p.email,p.email===currentUser);});
  as.addWidget(osobaDropdown);
  as.addWidget(CardService.newTextInput().setFieldName("t_miejsce").setTitle("Miejsce / Sąd"));
  as.addWidget(CardService.newTextButton().setText("💾 Zapisz zadanie").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#3b82f6").setOnClickAction(CardService.newAction().setFunctionName("onSaveTaskFromGmail")));
  card.addSection(as);

  // ── NOWY LEAD ──
  var al=CardService.newCardSection().setHeader("🎯 Nowy lead").setCollapsible(true).setNumUncollapsibleWidgets(0);
  al.addWidget(CardService.newTextInput().setFieldName("ql_nazwa").setTitle("Imię i nazwisko *"));
  al.addWidget(CardService.newTextInput().setFieldName("ql_email").setTitle("Email"));
  al.addWidget(CardService.newTextInput().setFieldName("ql_telefon").setTitle("Telefon"));
  al.addWidget(CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Kategoria").setFieldName("ql_kategoria").addItem("SKD","SKD",false).addItem("CHF","CHF",false).addItem("WIBOR","WIBOR",false).addItem("Inne","Inne",true));
  al.addWidget(CardService.newTextInput().setFieldName("ql_opis").setTitle("Opis").setMultiline(true));
  al.addWidget(CardService.newTextButton().setText("💾 Zapisz lead").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#0d9488").setOnClickAction(CardService.newAction().setFunctionName("onSaveQuickLead")));
  card.addSection(al);

  card.addSection(CardService.newCardSection().addWidget(CardService.newTextButton().setText("🖥️ Dashboard").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#1a2332").setOpenLink(CardService.newOpenLink().setUrl(getWebAppUrl()).setOpenAs(CardService.OpenAs.FULL_SIZE))));
  return card.build();
}

// ════════════════════════════════════════════
// 📧 PRZYPISZ — 3 osobne karty
// ════════════════════════════════════════════
function onShowAssignToCase(e){
  var msgId=e.parameters.msgId;
  var card=CardService.newCardBuilder();
  card.setHeader(CardService.newCardHeader().setTitle("⚖️ Przypisz do sprawy"));
  var s=CardService.newCardSection();
  var cd=CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Wybierz sprawę").setFieldName("sel_sprawa");
  cd.addItem("— wybierz —","",true);
  try{getCasesForDropdown().forEach(function(c){cd.addItem(c.id+" · "+(c.klient||'').substring(0,40),c.id,false);});}catch(err){}
  s.addWidget(cd);
  s.addWidget(CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Kierunek").setFieldName("sel_kierunek").addItem("Przychodzący","Przychodzący",true).addItem("Wychodzący","Wychodzący",false));
  s.addWidget(CardService.newTextButton().setText("📧 PRZYPISZ DO SPRAWY").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#3b82f6").setOnClickAction(CardService.newAction().setFunctionName("onSaveAssignEmail").setParameters({msgId:msgId,typ:"sprawa"})));
  card.addSection(s);
  return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(card).build())).build();
}

function onShowAssignToLead(e){
  var msgId=e.parameters.msgId;
  var card=CardService.newCardBuilder();
  card.setHeader(CardService.newCardHeader().setTitle("🎯 Przypisz do leada"));
  var s=CardService.newCardSection();
  var ld=CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Wybierz leada").setFieldName("sel_lead");
  ld.addItem("— wybierz —","",true);
  try{
    getLeadsForDropdown().forEach(function(l){
      // Label: Imię Nazwisko · ID · Status
      var lbl=(l['Nazwa_Leada']||'').substring(0,35)+' · '+(l['Status']||'');
      ld.addItem(lbl,l['ID_Leada'],false);
    });
  }catch(err){}
  s.addWidget(ld);
  s.addWidget(CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Kierunek").setFieldName("sel_kierunek").addItem("Przychodzący","Przychodzący",true).addItem("Wychodzący","Wychodzący",false));
  s.addWidget(CardService.newTextButton().setText("📧 PRZYPISZ DO LEADA").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#0d9488").setOnClickAction(CardService.newAction().setFunctionName("onSaveAssignEmail").setParameters({msgId:msgId,typ:"lead"})));
  card.addSection(s);
  return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(card).build())).build();
}

function onShowAssignToTask(e){
  var msgId=e.parameters.msgId;
  var card=CardService.newCardBuilder();
  card.setHeader(CardService.newCardHeader().setTitle("📋 Przypisz do zadania"));
  var s=CardService.newCardSection();
  s.addWidget(CardService.newTextParagraph().setText("<i>Sortowane wg terminu — najpilniejsze na górze</i>"));
  var td=CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Wybierz zadanie").setFieldName("sel_zadanie");
  td.addItem("— wybierz —","",true);
  try{
    getTasksForDropdown().forEach(function(t){
      // Label: [termin] [icon kat] Klient — Czynność
      var dl=_dlInfo_(t['Termin']);
      var icon=_catIcon_(t['Kategoria']);
      var klient=(t['Klient_Sprawa']||'').substring(0,30);
      var czyn=(t['Rodzaj_Czynnosci']||'').substring(0,25);
      var lbl=dl.emoji+' '+dl.text+' '+icon+' '+klient+(czyn?' — '+czyn:'');
      td.addItem(lbl,t['ID_Zadania'],false);
    });
  }catch(err){}
  s.addWidget(td);
  s.addWidget(CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Kierunek").setFieldName("sel_kierunek").addItem("Przychodzący","Przychodzący",true).addItem("Wychodzący","Wychodzący",false));
  s.addWidget(CardService.newTextButton().setText("📧 PRZYPISZ DO ZADANIA").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#6366f1").setOnClickAction(CardService.newAction().setFunctionName("onSaveAssignEmail").setParameters({msgId:msgId,typ:"zadanie"})));
  card.addSection(s);
  return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(card).build())).build();
}

function onSaveAssignEmail(e){
  var msgId=e.parameters.msgId;var typ=e.parameters.typ;var f=e.formInput||{};
  var idObiektu='';
  if(typ==='sprawa')idObiektu=(f.sel_sprawa||'').trim();
  else if(typ==='lead')idObiektu=(f.sel_lead||'').trim();
  else if(typ==='zadanie')idObiektu=(f.sel_zadanie||'').trim();
  var kierunek=f.sel_kierunek||'Przychodzący';
  
  if(!idObiektu)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("⚠️ Wybierz z listy")).build();
  
  try{
    var msg=GmailApp.getMessageById(msgId);
    var data=Utilities.formatDate(msg.getDate(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm");
    var od=msg.getFrom()||"";var doo=msg.getTo()||"";var temat=msg.getSubject()||"";
    var tresc=(msg.getPlainBody()||"").substring(0,5000);
    
    if(typ==='sprawa'){
      var r=addMailToCase({Data:data,Od:od,Do:doo,Temat:temat,Tresc:tresc,Sprawa:idObiektu,Kierunek:kierunek,MessageId:msgId,MatchedBy:"manual"});
      if(r.duplicate)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("⚠️ Duplikat")).build();
      applyGmailLabel(msg,idObiektu);
      addMailPrzypisany({typ:'sprawa',idObiektu:idObiektu,Data:data,Od:od,Do:doo,Temat:temat,Tresc:tresc,Kierunek:kierunek,MessageId:msgId,MatchedBy:"manual"});
      return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("📧 → Sprawa "+idObiektu)).setNavigation(CardService.newNavigation().popCard()).build();
    }
    if(typ==='lead'){
      var r2=addMailPrzypisany({typ:'lead',idObiektu:idObiektu,Data:data,Od:od,Do:doo,Temat:temat,Tresc:tresc,Kierunek:kierunek,MessageId:msgId,MatchedBy:"manual"});
      if(r2.duplicate)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("⚠️ Duplikat")).build();
      try{getOrCreateLabel("Leady/"+idObiektu).addToThread(msg.getThread());}catch(lx){}
      return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("📧 → Lead "+idObiektu)).setNavigation(CardService.newNavigation().popCard()).build();
    }
    if(typ==='zadanie'){
      var r3=addMailPrzypisany({typ:'zadanie',idObiektu:idObiektu,Data:data,Od:od,Do:doo,Temat:temat,Tresc:tresc,Kierunek:kierunek,MessageId:msgId,MatchedBy:"manual"});
      if(r3.duplicate)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("⚠️ Duplikat")).build();
      try{getOrCreateLabel("Zadania/"+idObiektu).addToThread(msg.getThread());}catch(lx){}
      return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("📧 → Zadanie "+idObiektu)).setNavigation(CardService.newNavigation().popCard()).build();
    }
  }catch(err){
    return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd: "+err.message)).build();
  }
}

// ════════════════════════════════════════════
// TASK DETAIL
// ════════════════════════════════════════════
function onShowTaskDetail(e){var rn=parseInt(e.parameters.rn);if(!rn)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Brak zadania")).build();return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(buildTaskCard(rn))).build();}

function buildTaskCard(rn){
  var card=CardService.newCardBuilder();
  var data=getTaskFullCard(rn);
  if(!data||!data.task){card.setHeader(CardService.newCardHeader().setTitle("❌ Brak zadania"));card.addSection(CardService.newCardSection().addWidget(CardService.newTextParagraph().setText("Nie znaleziono zadania.")));return _withBackFooter_(card).build();}
  var t=data.task;var dl=_dlInfo_(t['Termin']);var icon=_catIcon_(t['Kategoria']);
  var isDone=(t['Status']||'').toLowerCase()==='zrobione';
  var conf=(t['Potwierdzone przyjęcie zadania']||'').trim();
  var pri=(t['Priorytet']||'').toLowerCase()==='wysoki';

  card.setHeader(CardService.newCardHeader().setTitle(icon+' '+(t['ID_Zadania']||'')).setSubtitle((t['Klient_Sprawa']||'').substring(0,50)));

  // ── GŁÓWNA SEKCJA — Google Tasks style: data → nazwa → meta ──
  var s1=CardService.newCardSection();

  var metaBot=icon+' '+_catShort_(t['Kategoria'])
    +' · 👤 '+_sn_(t['Osoba odpowiedzialna'])
    +(t['Osoba_2']?' & '+_sn_(t['Osoba_2']):'')
    +(conf?' · 🤝':' · ⏳')
    +(pri?' · 🔥':'')
    +(isDone?' · ✓ Zrobione':'');

  s1.addWidget(CardService.newDecoratedText()
    .setTopLabel(dl.emoji+' '+dl.text+(t['Godzina']?' · 🕐 '+t['Godzina']:''))
    .setText('<b>'+(t['Klient_Sprawa']||'')+'</b>')
    .setBottomLabel(metaBot)
    .setWrapText(true));

  if(t['Rodzaj_Czynnosci']){s1.addWidget(CardService.newDivider());s1.addWidget(CardService.newDecoratedText().setTopLabel("Czynność").setText(t['Rodzaj_Czynnosci']).setWrapText(true));}
  if(t['Miejsce']){s1.addWidget(CardService.newDecoratedText().setTopLabel("📍 Miejsce").setText(t['Miejsce']).setWrapText(true));}
  if(t['ID_Sprawy']){s1.addWidget(CardService.newDecoratedText().setTopLabel("⚖️ Sprawa").setText(t['ID_Sprawy']));}
  if(t['Uwagi_Linki']){
    var _uw=t['Uwagi_Linki']||'';
    var _urlM=_uw.match(/(https?:\/\/[^\s|]+)/);
    if(_urlM){
      var _urlTxt=_uw.replace(_urlM[0],'').replace(/\|\s*$/,'').replace(/^\s*\|\s*/,'').trim();
      if(_urlTxt)s1.addWidget(CardService.newTextParagraph().setText('<i>'+_urlTxt.substring(0,150)+'</i>'));
      s1.addWidget(CardService.newDivider());
      s1.addWidget(CardService.newTextButton().setText("📄 Otwórz plik").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#0d9488").setOpenLink(CardService.newOpenLink().setUrl(_urlM[0].trim()).setOpenAs(CardService.OpenAs.FULL_SIZE)));
    }else{
      s1.addWidget(CardService.newTextParagraph().setText('<i>'+_uw.substring(0,200)+'</i>'));
    }
  }

  // Akcje bezpośrednio w sekcji — bez osobnego nagłówka "Akcje"
  s1.addWidget(CardService.newDivider());
  var btns=CardService.newButtonSet();
  if(!isDone)btns.addButton(CardService.newTextButton().setText("✓ Zrobione").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#16a34a").setOnClickAction(CardService.newAction().setFunctionName("onMarkTaskDoneFromGmail").setParameters({rn:String(rn)})));
  if(!conf)btns.addButton(CardService.newTextButton().setText("✋ Potwierdź").setOnClickAction(CardService.newAction().setFunctionName("onConfirmTaskFromGmail").setParameters({rn:String(rn)})));
  if(t['ID_Sprawy'])btns.addButton(CardService.newTextButton().setText("⚖️ Sprawa").setOnClickAction(CardService.newAction().setFunctionName("onShowCaseDetail").setParameters({caseId:t['ID_Sprawy']})));
  s1.addWidget(btns);
  s1.addWidget(CardService.newTextButton().setText("🖥️ Otwórz w Kancelarii").setOpenLink(CardService.newOpenLink().setUrl(getWebAppUrl()).setOpenAs(CardService.OpenAs.FULL_SIZE)));
  card.addSection(s1);

  // ── CHECKLIST ──
  var subs=data.subtasks||[];
  if(subs.length){
    var done=subs.filter(function(s){return s.zrobione;}).length;
    var s2=CardService.newCardSection().setHeader("✅ Checklist ("+done+"/"+subs.length+")").setCollapsible(true).setNumUncollapsibleWidgets(3);
    subs.forEach(function(sb,idx){if(idx>0)s2.addWidget(CardService.newDivider());s2.addWidget(CardService.newDecoratedText().setText((sb.zrobione?'✓ ':'○ ')+(sb.tresc||'').substring(0,80)).setWrapText(true));});
    card.addSection(s2);
  }

  // ── NOTATKI ──
  var notes=data.notes||[];
  var s3=CardService.newCardSection().setHeader("📝 Notatki ("+notes.length+")").setCollapsible(true).setNumUncollapsibleWidgets(notes.length?2:0);
  if(notes.length){notes.slice(0,5).forEach(function(n,idx){if(idx>0)s3.addWidget(CardService.newDivider());s3.addWidget(CardService.newDecoratedText().setTopLabel((n['Data']||'')+' · '+_sn_(n['Autor']||'')).setText('<b>'+(n['Tytul']||'')+'</b>').setBottomLabel((n['Tresc']||'').substring(0,100)).setWrapText(true));});}
  s3.addWidget(CardService.newTextButton().setText("➕ Dodaj notatkę").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#6366f1").setOnClickAction(CardService.newAction().setFunctionName("onShowAddNoteForTask").setParameters({taskId:t['ID_Zadania']||'',rn:String(rn)})));
  card.addSection(s3);

  // ── MAILE (zwinięte domyślnie) ──
  var mails=getMailePrzypisane('zadanie',t['ID_Zadania']||'',10);
  if(mails.length){
    var s4=CardService.newCardSection().setHeader("📧 Maile ("+mails.length+")").setCollapsible(true).setNumUncollapsibleWidgets(0);
    mails.forEach(function(m,idx){var dir=(m['Kierunek']||'')==='Wychodzący'?'↗️':'↙️';if(idx>0)s4.addWidget(CardService.newDivider());s4.addWidget(CardService.newDecoratedText().setTopLabel(dir+' '+(m['Data']||'')+' · '+_sn_(m['Od']||'')).setText('<b>'+(m['Temat']||'(brak tematu)')+'</b>').setBottomLabel((m['Tresc']||'').substring(0,100).replace(/\n/g,' ')).setWrapText(true));});
    card.addSection(s4);
  }

  return _withBackFooter_(card).build();
}

function onMarkTaskDoneFromGmail(e){var rn=parseInt(e.parameters.rn);try{markTaskAsDone(rn);return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("✓ Oznaczono jako zrobione")).setNavigation(CardService.newNavigation().popToRoot()).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd: "+err.message)).build();}}
function onConfirmTaskFromGmail(e){var rn=parseInt(e.parameters.rn);try{confirmTask(rn);return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("✋ Potwierdzone")).setNavigation(CardService.newNavigation().updateCard(buildTaskCard(rn))).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd: "+err.message)).build();}}

// ════════════════════════════════════════════
// NOTATKA DO ZADANIA
// ════════════════════════════════════════════
function onShowAddNoteForTask(e){
  var taskId=e.parameters.taskId;var rn=e.parameters.rn;
  var c=CardService.newCardBuilder();
  c.setHeader(CardService.newCardHeader().setTitle("📝 Notatka → "+taskId));
  var s=CardService.newCardSection();
  s.addWidget(CardService.newTextInput().setFieldName("ntk_tytul").setTitle("Tytuł *"));
  s.addWidget(CardService.newTextInput().setFieldName("ntk_tresc").setTitle("Treść").setMultiline(true));
  s.addWidget(CardService.newTextInput().setFieldName("ntk_tagi").setTitle("Tagi (opcjonalnie)"));
  s.addWidget(CardService.newTextButton().setText("💾 Zapisz").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#6366f1").setOnClickAction(CardService.newAction().setFunctionName("onSaveNoteForTask").setParameters({taskId:taskId,rn:rn})));
  c.addSection(s);
  return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(c).build())).build();
}

function onSaveNoteForTask(e){var f=e.formInput||{};if(!f.ntk_tytul)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Tytuł wymagany!")).build();try{addNote({Tytul:f.ntk_tytul,Tresc:f.ntk_tresc||"",Tagi:f.ntk_tagi||"",TaskId:e.parameters.taskId});return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("📝 Zapisano")).setNavigation(CardService.newNavigation().popCard()).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd: "+err.message)).build();}}

// ════════════════════════════════════════════
// MOJE ZADANIA — PEŁNA LISTA
// ════════════════════════════════════════════
function onShowAllMyTasks(e){
  var card=CardService.newCardBuilder();
  card.setHeader(CardService.newCardHeader().setTitle("📋 Moje zadania"));
  try{
    var me="";try{me=Session.getActiveUser().getEmail();}catch(e){}
    var allT=getPendingTasks(false);
    var mine=allT.filter(function(t){return(t['Osoba odpowiedzialna']||'').trim().toLowerCase()===(me||'').toLowerCase();}).sort(function(a,b){return new Date(a['Termin']||'2099-12-31')-new Date(b['Termin']||'2099-12-31');});
    var mineTerminy=mine.filter(function(t){return (t['Kategoria']||'').toLowerCase().indexOf('rozprawa')<0;});
    var _n2=new Date();_n2.setHours(0,0,0,0);
    var mineRozprawy=mine.filter(function(t){if((t['Kategoria']||'').toLowerCase().indexOf('rozprawa')<0)return false;var d=new Date(t['Termin']);if(isNaN(d))return true;var dd=new Date(d);dd.setHours(0,0,0,0);return dd>=_n2;});

    function _addTaskRows_(section,tasks){
      tasks.forEach(function(t){
        var pri=(t['Priorytet']||'').toLowerCase()==='wysoki';
        var dateStr=_gtDate_(t['Termin']);
        var czyn=(t['Rodzaj_Czynnosci']||'').substring(0,40);
        var botLbl=dateStr+(t['Godzina']?' · '+t['Godzina']:'')+' · '+_catShort_(t['Kategoria'])+(czyn?' · '+czyn:'')+(t['Miejsce']?' · '+t['Miejsce'].substring(0,20):'');
        section.addWidget(CardService.newDecoratedText()
          .setText((pri?'🔥 ':'')+(t['Klient_Sprawa']||'').substring(0,55))
          .setBottomLabel(botLbl)
          .setWrapText(true)
          .setOnClickAction(CardService.newAction().setFunctionName("onShowTaskDetail").setParameters({rn:String(t.rowNumber)})));
      });
    }

    var sT=CardService.newCardSection().setHeader("📋 Terminy ("+mineTerminy.length+")").setCollapsible(true).setNumUncollapsibleWidgets(5);
    if(mineTerminy.length)_addTaskRows_(sT,mineTerminy);
    else sT.addWidget(CardService.newTextParagraph().setText("🎉 <b>Brak terminów!</b>"));
    card.addSection(sT);

    if(mineRozprawy.length){
      var sR=CardService.newCardSection().setHeader("⚖️ Rozprawy ("+mineRozprawy.length+")").setCollapsible(true).setNumUncollapsibleWidgets(0);
      _addTaskRows_(sR,mineRozprawy);
      card.addSection(sR);
    }
  }catch(err){
    card.addSection(CardService.newCardSection().addWidget(CardService.newTextParagraph().setText("Błąd: "+err.message)));
  }
  return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(card).build())).build();
}

// ════════════════════════════════════════════
// PODGLĄD SPRAWY
// ════════════════════════════════════════════
function onShowCaseDetail(e){var caseId=e.parameters.caseId;if(!caseId)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Brak ID sprawy")).build();return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(buildCaseCard(caseId))).build();}

function buildCaseCard(caseId){
  var card=CardService.newCardBuilder();
  card.setHeader(CardService.newCardHeader().setTitle("⚖️ "+caseId));
  var c=getCaseDetails(caseId);
  if(!c){card.addSection(CardService.newCardSection().addWidget(CardService.newTextParagraph().setText("Nie znaleziono sprawy.")));return _withBackFooter_(card).build();}
  var s1=CardService.newCardSection();
  s1.addWidget(CardService.newDecoratedText().setTopLabel("Klient vs Strona").setText(_colorBold_((c['Klient']||'')+" vs "+(c['Strona_Przeciwna']||''),'#1a2332')).setWrapText(true));
  if(c['Sygnatura_I'])s1.addWidget(CardService.newDecoratedText().setTopLabel("Sygnatura I").setText(_colorBold_(c['Sygnatura_I'],'#dc2626')));
  if(c['Sad_I'])s1.addWidget(CardService.newDecoratedText().setTopLabel("Sąd I").setText(c['Sad_I']).setWrapText(true));
  if(c['Sygnatura_II'])s1.addWidget(CardService.newDecoratedText().setTopLabel("Sygnatura II").setText(c['Sygnatura_II']));
  if(c['Prawnik'])s1.addWidget(CardService.newDecoratedText().setTopLabel("Prawnik").setText(_sn_(c['Prawnik'])));
  if(c['Stan'])s1.addWidget(CardService.newDecoratedText().setTopLabel("Stan").setText(c['Stan']));
  if(c['Rodzaj'])s1.addWidget(CardService.newDecoratedText().setTopLabel("Rodzaj").setText(c['Rodzaj']));
  if(c._klientDane){var kd=c._klientDane;var ktext=[];if(kd['Telefon'])ktext.push('📞 '+kd['Telefon']);if(kd['Email'])ktext.push('✉️ '+kd['Email']);if(ktext.length)s1.addWidget(CardService.newDecoratedText().setTopLabel("Dane klienta").setText(ktext.join(' · ')).setWrapText(true));}
  if(c['Opis'])s1.addWidget(CardService.newTextParagraph().setText("<i>"+c['Opis'].substring(0,200)+"</i>"));
  card.addSection(s1);

  var tsec=CardService.newCardSection().setHeader("📋 Zadania").setCollapsible(true).setNumUncollapsibleWidgets(3);
  try{var allTasks=getPendingTasks(true);var caseTasks=allTasks.filter(function(t){return t['ID_Sprawy']===caseId;}).sort(function(a,b){return new Date(b['Termin']||'1970-01-01')-new Date(a['Termin']||'1970-01-01');});if(caseTasks.length){caseTasks.slice(0,5).forEach(function(t){var done=(t['Status']||'').toLowerCase()==='zrobione';var dl=_dlInfo_(t['Termin']);var icon=_catIcon_(t['Kategoria']);tsec.addWidget(CardService.newDecoratedText().setTopLabel((done?'✓ ':dl.emoji+' ')+(done?'Zrobione':dl.text)+' · '+icon+' '+_catShort_(t['Kategoria'])).setText(_colorBold_((t['Rodzaj_Czynnosci']||'').substring(0,40),done?'#94a3b8':dl.color)).setBottomLabel(_sn_(t['Osoba odpowiedzialna'])).setWrapText(true).setOnClickAction(CardService.newAction().setFunctionName("onShowTaskDetail").setParameters({rn:String(t.rowNumber)})));});}else{tsec.addWidget(CardService.newTextParagraph().setText("Brak zadań"));}}catch(e){}
  card.addSection(tsec);

  var nsec=CardService.newCardSection().setHeader("📝 Notatki").setCollapsible(true).setNumUncollapsibleWidgets(2);
  try{var ss=SpreadsheetApp.getActiveSpreadsheet(),nsh=ss.getSheetByName(NOTES_SHEET);if(nsh){var nd=nsh.getDataRange().getDisplayValues(),nh=nd[0],nsi=nh.indexOf("ID_Sprawy"),cnt=0;for(var i=nd.length-1;i>=1&&cnt<5;i--){if(nsi>=0&&nd[i][nsi]===caseId){nsec.addWidget(CardService.newDecoratedText().setTopLabel(nd[i][1]+' · '+_sn_(nd[i][2])).setText(_colorBold_(nd[i][5]||'','#6366f1')).setBottomLabel((nd[i][6]||'').substring(0,80)).setWrapText(true));cnt++;}}if(cnt===0)nsec.addWidget(CardService.newTextParagraph().setText("Brak notatek"));}}catch(e){}
  card.addSection(nsec);

  var mailsP=getMailePrzypisane('sprawa',caseId,10);
  if(mailsP.length){var sm=CardService.newCardSection().setHeader("📧 Przypisane maile ("+mailsP.length+")").setCollapsible(true).setNumUncollapsibleWidgets(2);mailsP.forEach(function(m){var dir=(m['Kierunek']||'')==='Wychodzący'?'↗️':'↙️';sm.addWidget(CardService.newDecoratedText().setTopLabel(dir+' '+m['Data']+' · '+_sn_(m['Od'])).setText(_colorBold_(m['Temat']||'(brak tematu)','#0891b2')).setBottomLabel((m['Tresc']||'').substring(0,100).replace(/\n/g,' ')).setWrapText(true));});card.addSection(sm);}

  var actions=CardService.newCardSection().setHeader("⚡ Akcje");
  if(c['Link_Folder']){actions.addWidget(CardService.newTextButton().setText("📁 Folder Drive").setOpenLink(CardService.newOpenLink().setUrl(c['Link_Folder'])));}
  actions.addWidget(CardService.newTextButton().setText("➕ Zadanie do sprawy").setOnClickAction(CardService.newAction().setFunctionName("onShowAddTaskForCase").setParameters({caseId:caseId,klient:c['Klient']||''})));
  actions.addWidget(CardService.newTextButton().setText("📝 Notatka do sprawy").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#6366f1").setOnClickAction(CardService.newAction().setFunctionName("onShowAddNoteForCase").setParameters({caseId:caseId})));
  actions.addWidget(CardService.newTextButton().setText("🖥️ Otwórz w Kancelarii").setOpenLink(CardService.newOpenLink().setUrl(getWebAppUrl()).setOpenAs(CardService.OpenAs.FULL_SIZE)));
  card.addSection(actions);
  return _withBackFooter_(card).build();
}

// ════════════════════════════════════════════
// PODGLĄD LEADA
// ════════════════════════════════════════════
function onShowLeadDetail(e){var leadId=e.parameters.leadId;if(!leadId)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Brak ID leada")).build();return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(buildLeadCard(leadId))).build();}

function buildLeadCard(leadId){
  var card=CardService.newCardBuilder();
  card.setHeader(CardService.newCardHeader().setTitle("🎯 "+leadId));
  var data=getLeadFullCard(leadId);
  if(!data||!data.lead){card.addSection(CardService.newCardSection().addWidget(CardService.newTextParagraph().setText("Nie znaleziono leada.")));return _withBackFooter_(card).build();}
  var l=data.lead,k=data.kpi||{};
  var s1=CardService.newCardSection().setHeader("🎯 "+(l['Nazwa_Leada']||''));
  s1.addWidget(CardService.newDecoratedText().setTopLabel(l['Status']+' · '+(l['Kategoria_Leada']||'')).setText(_colorBold_((l['Email']||'—')+(l['Telefon']?' · '+l['Telefon']:''),'#0d9488')).setBottomLabel((l['Bank']||'')+(l['Kwota_Roszczenia']?' · '+l['Kwota_Roszczenia']:'')).setWrapText(true));
  if(l['Opis_Sprawy'])s1.addWidget(CardService.newTextParagraph().setText("<i>"+l['Opis_Sprawy']+"</i>"));
  if(l['Przypisany_Do'])s1.addWidget(CardService.newDecoratedText().setTopLabel("Przypisany").setText(_sn_(l['Przypisany_Do'])));
  card.addSection(s1);

  var s2=CardService.newCardSection().setHeader("📊 KPI");
  s2.addWidget(CardService.newDecoratedText().setTopLabel("Dni w pipeline").setText(_colorBold_(String(k.dniWPipeline||0),'#3b82f6')));
  s2.addWidget(CardService.newDecoratedText().setTopLabel("Liczba kontaktów").setText(String(k.liczbaKontaktow||0)));
  s2.addWidget(CardService.newDecoratedText().setTopLabel("Ostatni kontakt").setText(k.ostatniKontakt!==null&&k.ostatniKontakt!==undefined?k.ostatniKontakt+' dni temu':'—'));
  s2.addWidget(CardService.newDecoratedText().setTopLabel("Aktywne zadania").setText(String(k.aktywneZadania||0)));
  card.addSection(s2);

  if(data.contacts&&data.contacts.length){var s3=CardService.newCardSection().setHeader("📞 Ostatnie kontakty").setCollapsible(true).setNumUncollapsibleWidgets(2);data.contacts.slice(0,5).forEach(function(c){s3.addWidget(CardService.newDecoratedText().setTopLabel(c['Data']+' · '+(c['Typ']||'')).setText((c['Tresc']||'').substring(0,100)).setWrapText(true));});card.addSection(s3);}
  if(data.notes&&data.notes.length){var s4=CardService.newCardSection().setHeader("📝 Notatki").setCollapsible(true).setNumUncollapsibleWidgets(2);data.notes.slice(0,3).forEach(function(n){s4.addWidget(CardService.newDecoratedText().setTopLabel(n['Data']+' · '+(n['Tytul']||'')).setText((n['Tresc']||'').substring(0,100)).setWrapText(true));});card.addSection(s4);}

  var mailsL=getMailePrzypisane('lead',leadId,10);
  if(mailsL.length){var sml=CardService.newCardSection().setHeader("📧 Przypisane maile ("+mailsL.length+")").setCollapsible(true).setNumUncollapsibleWidgets(2);mailsL.forEach(function(m){var dir=(m['Kierunek']||'')==='Wychodzący'?'↗️':'↙️';sml.addWidget(CardService.newDecoratedText().setTopLabel(dir+' '+m['Data']+' · '+_sn_(m['Od'])).setText(_colorBold_(m['Temat']||'(brak tematu)','#0891b2')).setBottomLabel((m['Tresc']||'').substring(0,100).replace(/\n/g,' ')).setWrapText(true));});card.addSection(sml);}

  var actions=CardService.newCardSection().setHeader("⚡ Akcje");
  actions.addWidget(CardService.newTextButton().setText("📞 + Kontakt").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#f59e0b").setOnClickAction(CardService.newAction().setFunctionName("onQuickContactFromGmail").setParameters({leadId:leadId})));
  actions.addWidget(CardService.newTextButton().setText("📝 + Notatka").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#6366f1").setOnClickAction(CardService.newAction().setFunctionName("onQuickNoteCard").setParameters({leadId:leadId,leadName:l['Nazwa_Leada']||""})));
  if(l['Link_Folder']){actions.addWidget(CardService.newTextButton().setText("📁 Folder Drive").setOpenLink(CardService.newOpenLink().setUrl(l['Link_Folder'])));}
  actions.addWidget(CardService.newTextButton().setText("🖥️ Otwórz w Kancelarii").setOpenLink(CardService.newOpenLink().setUrl(getWebAppUrl()).setOpenAs(CardService.OpenAs.FULL_SIZE)));
  card.addSection(actions);
  return _withBackFooter_(card).build();
}

// ════════════════════════════════════════════
// NOTATKA DO SPRAWY
// ════════════════════════════════════════════
function onShowAddNoteForCase(e){var caseId=e.parameters.caseId;var c=CardService.newCardBuilder();c.setHeader(CardService.newCardHeader().setTitle("📝 Notatka → "+caseId));var s=CardService.newCardSection();s.addWidget(CardService.newTextInput().setFieldName("ncs_tytul").setTitle("Tytuł *"));s.addWidget(CardService.newTextInput().setFieldName("ncs_tresc").setTitle("Treść").setMultiline(true));s.addWidget(CardService.newTextInput().setFieldName("ncs_tagi").setTitle("Tagi (opcjonalnie)"));s.addWidget(CardService.newTextButton().setText("💾 Zapisz").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#6366f1").setOnClickAction(CardService.newAction().setFunctionName("onSaveNoteForCase").setParameters({caseId:caseId})));c.addSection(s);return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(c).build())).build();}
function onSaveNoteForCase(e){var f=e.formInput||{};if(!f.ncs_tytul)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Tytuł wymagany!")).build();try{addNote({Tytul:f.ncs_tytul,Tresc:f.ncs_tresc||"",Tagi:f.ncs_tagi||"",Sprawa:e.parameters.caseId});return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("📝 Zapisano")).setNavigation(CardService.newNavigation().popCard()).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd: "+err.message)).build();}}

// ════════════════════════════════════════════
// ZADANIE DO SPRAWY
// ════════════════════════════════════════════
function onShowAddTaskForCase(e){var caseId=e.parameters.caseId;var klient=e.parameters.klient||'';var c=CardService.newCardBuilder();c.setHeader(CardService.newCardHeader().setTitle("➕ Zadanie → "+caseId));var s=CardService.newCardSection();s.addWidget(CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Kategoria").setFieldName("t_kategoria").addItem("📋 Termin procesowy","Termin procesowy",true).addItem("📌 Termin nieprocesowy","Termin nieprocesowy",false).addItem("⏸️ Termin oczekujący","Termin oczekujący",false).addItem("⚖️ Rozprawa","Rozprawa",false));s.addWidget(CardService.newDatePicker().setTitle("Termin").setFieldName("t_termin"));s.addWidget(CardService.newTextInput().setFieldName("t_klient").setTitle("Klient / Sprawa").setValue(klient));s.addWidget(CardService.newTextInput().setFieldName("t_czynnosc").setTitle("Czynność"));var od=CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Osoba odpowiedzialna").setFieldName("t_osoba");var me="";try{me=Session.getActiveUser().getEmail();}catch(ex){}try{getPrawnicy().forEach(function(p){od.addItem(p.nazwa,p.email,p.email===me);});}catch(ex){}s.addWidget(od);s.addWidget(CardService.newTextInput().setFieldName("t_miejsce").setTitle("Miejsce / Sąd"));s.addWidget(CardService.newTextButton().setText("💾 Zapisz").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#3b82f6").setOnClickAction(CardService.newAction().setFunctionName("onSaveTaskFromGmailWithCase").setParameters({caseId:caseId})));c.addSection(s);return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(c).build())).build();}
function onSaveTaskFromGmailWithCase(e){var f=e.formInput||{};if(!f.t_klient)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Klient wymagany!")).build();try{var termin='';if(f.t_termin){try{var d=new Date(f.t_termin.msSinceEpoch);termin=Utilities.formatDate(d,Session.getScriptTimeZone(),"yyyy-MM-dd");}catch(x){termin=f.t_termin;}}var id=addTask({Kategoria:f.t_kategoria||"Termin procesowy",Termin:termin,Klient:f.t_klient,Czynnosc:f.t_czynnosc||"",Osoba:f.t_osoba||"",Miejsce:f.t_miejsce||"",Uwagi:"Z Gmail (sprawa "+e.parameters.caseId+")",Priorytet:"Średni",Sprawa:e.parameters.caseId,Godzina:""});return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("📋 "+id)).setNavigation(CardService.newNavigation().popCard()).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd: "+err.message)).build();}}

// ════════════════════════════════════════════
// FUNKCJE ISTNIEJĄCE
// ════════════════════════════════════════════
function recognizeSender(email){var result={lead:null,sprawa:null};if(!email)return result;email=email.toLowerCase().trim();try{var ss=SpreadsheetApp.getActiveSpreadsheet();var lsh=ss.getSheetByName("CRM_Leady");if(lsh){var ld=lsh.getDataRange().getDisplayValues();if(ld.length>1){var lh=ld[0],ei=lh.indexOf("Email");for(var i=1;i<ld.length;i++){if(ei>=0&&(ld[i][ei]||'').toLowerCase().trim()===email){var l={};for(var j=0;j<lh.length;j++)l[lh[j]]=ld[i][j];l.rowNumber=i+1;result.lead=l;break;}}}}}catch(e){}try{var ss=SpreadsheetApp.getActiveSpreadsheet();var ksh=ss.getSheetByName(DICT_KLIENCI);if(ksh){var kd=ksh.getDataRange().getDisplayValues(),kh=kd[0];var kn=null;for(var i=1;i<kd.length;i++){if((kd[i][kh.indexOf("Email")]||"").toLowerCase().trim()===email){kn=kd[i][0];break;}}if(kn){var csh=ss.getSheetByName(CASES_SHEET);if(csh){var cd=csh.getDataRange().getDisplayValues(),ch=cd[0];for(var i=1;i<cd.length;i++){if((cd[i][ch.indexOf("Stan")]||"").toLowerCase().indexOf("zakon")>=0)continue;if((cd[i][ch.indexOf("Klient")]||"").trim()===kn.trim()){result.sprawa={};for(var j=0;j<ch.length;j++)result.sprawa[ch[j]]=cd[i][j];break;}}}}}}catch(e){}if(result.lead&&!result.sprawa){try{var csh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CASES_SHEET);if(csh){var cd=csh.getDataRange().getDisplayValues(),ch=cd[0],li=ch.indexOf("ID_Leada");for(var i=1;i<cd.length;i++){if(li>=0&&cd[i][li]===result.lead['ID_Leada']){result.sprawa={};for(var j=0;j<ch.length;j++)result.sprawa[ch[j]]=cd[i][j];break;}}}}catch(e){}}return result;}
function onQuickContactFromGmail(e){var lid=e.parameters.leadId;var c=CardService.newCardBuilder();c.setHeader(CardService.newCardHeader().setTitle("📞 Kontakt"));var s=CardService.newCardSection();s.addWidget(CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Typ").setFieldName("qc_typ").addItem("Telefon","Telefon",true).addItem("Email","Email do klienta",false).addItem("Spotkanie","Spotkanie",false).addItem("Wysłana oferta","Wysłana oferta",false));s.addWidget(CardService.newTextInput().setFieldName("qc_tresc").setTitle("Treść *").setMultiline(true));s.addWidget(CardService.newTextButton().setText("💾").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#f59e0b").setOnClickAction(CardService.newAction().setFunctionName("onSaveQuickContact").setParameters({leadId:lid})));c.addSection(s);return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(c).build())).build();}
function onSaveQuickContact(e){var f=e.formInput||{};if(!f.qc_tresc)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Treść!")).build();try{addContact({LeadId:e.parameters.leadId,Typ:f.qc_typ||"Telefon",Tresc:f.qc_tresc});return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("📞 OK")).setNavigation(CardService.newNavigation().popCard()).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd")).build();}}
function onQuickNoteCard(e){var c=CardService.newCardBuilder();c.setHeader(CardService.newCardHeader().setTitle("📝 Notatka → "+(e.parameters.leadName||'Lead')));var s=CardService.newCardSection();s.addWidget(CardService.newTextInput().setFieldName("qn_tytul").setTitle("Tytuł *"));s.addWidget(CardService.newTextInput().setFieldName("qn_tresc").setTitle("Treść").setMultiline(true));s.addWidget(CardService.newTextButton().setText("💾").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#6366f1").setOnClickAction(CardService.newAction().setFunctionName("onSaveQuickNote").setParameters({leadId:e.parameters.leadId})));c.addSection(s);return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(c).build())).build();}
function onSaveQuickNote(e){var f=e.formInput||{};if(!f.qn_tytul)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Tytuł!")).build();try{addNote({Tytul:f.qn_tytul,Tresc:f.qn_tresc||"",Tagi:"",LeadId:e.parameters.leadId});return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("📝 OK")).setNavigation(CardService.newNavigation().popCard()).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd")).build();}}
function onExtractLeadFromGmail(e){var mid=e.parameters.msgId;if(!mid)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Brak msgId")).build();try{var msg=GmailApp.getMessageById(mid);if(!msg)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Nie mogę otworzyć maila")).build();var s=msg.getFrom()||"";var se=extractEmail(s);var sn=s.replace(/<[^>]+>/,"").replace(/"/g,"").trim();var bodyText=(msg.getPlainBody()||msg.getBody()||"").substring(0,3000).replace(/<[^>]+>/g," ");var ex=callGeminiExtract(msg.getSubject()||"(brak tematu)",bodyText,sn,se);if(!ex||ex.error)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("⚠️ "+(ex?ex.error:"Brak odpowiedzi AI"))).build();return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().pushCard(_withBackFooter_(buildAICardBuilder(ex)).build())).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd: "+err.message.substring(0,80))).build();}}
function callGeminiExtract(subj,body,sn,se){var p='Jesteś asystentem polskiej kancelarii prawnej. Wyciągnij dane potencjalnego klienta z emaila.\n\nOd: '+sn+' <'+se+'>\nTemat: '+subj+'\nTreść:\n'+body+'\n\nJeśli spam: {"error":"nie dotyczy"}\nJeśli klient: {"nazwa":"...","email":"'+se+'","telefon":"...","kategoria":"SKD|CHF|WIBOR|Inne","bank":"...","kwota":"...","opis":"max 2 zdania","pewnosc":"wysoka|średnia|niska"}';return callGeminiJSON(p);}
function buildAICardBuilder(d){var c=CardService.newCardBuilder();c.setHeader(CardService.newCardHeader().setTitle("🤖 AI"));var i=CardService.newCardSection();i.addWidget(CardService.newDecoratedText().setTopLabel("Pewność").setText((d.pewnosc==="wysoka"?"🟢":(d.pewnosc==="średnia"?"🟡":"🔴"))+" "+(d.pewnosc||"?")));if(d.opis)i.addWidget(CardService.newDecoratedText().setTopLabel("Opis").setText(d.opis).setWrapText(true));c.addSection(i);var f=CardService.newCardSection();f.addWidget(CardService.newTextInput().setFieldName("ai_nazwa").setTitle("Imię *").setValue(d.nazwa||""));f.addWidget(CardService.newTextInput().setFieldName("ai_email").setTitle("Email").setValue(d.email||""));f.addWidget(CardService.newTextInput().setFieldName("ai_telefon").setTitle("Telefon").setValue(d.telefon||""));var kd=CardService.newSelectionInput().setType(CardService.SelectionInputType.DROPDOWN).setTitle("Kategoria").setFieldName("ai_kategoria");["SKD","CHF","WIBOR","Kryptowaluty","Obsługa prawna","Medyczne","Nieruchomości","Cywilne","Inne"].forEach(function(k){kd.addItem(k,k,k===(d.kategoria||"Inne"));});f.addWidget(kd);f.addWidget(CardService.newTextInput().setFieldName("ai_bank").setTitle("Bank").setValue(d.bank||""));f.addWidget(CardService.newTextInput().setFieldName("ai_opis").setTitle("Opis").setValue(d.opis||""));f.addWidget(CardService.newTextButton().setText("💾 ZAPISZ").setTextButtonStyle(CardService.TextButtonStyle.FILLED).setBackgroundColor("#10b981").setOnClickAction(CardService.newAction().setFunctionName("onSaveAILead")));c.addSection(f);return c;}
function onSaveAILead(e){var f=e.formInput||{};if(!f.ai_nazwa)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Imię!")).build();try{var r=addLead({Nazwa:f.ai_nazwa,Email:f.ai_email||"",Telefon:f.ai_telefon||"",Kategoria:f.ai_kategoria||"Inne",Zrodlo:"Mail",Status:"Nowy",Przypisany:"",Kwota:"",Bank:f.ai_bank||"",Opis:f.ai_opis||"",Uwagi:"AI",DataNastepnego:""});return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("🎯 "+r.id)).setNavigation(CardService.newNavigation().popToRoot()).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd")).build();}}
function onSaveTaskFromGmail(e){var f=e.formInput||{};if(!f.t_klient)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Klient wymagany!")).build();try{var termin='';if(f.t_termin){try{var d=new Date(f.t_termin.msSinceEpoch);termin=Utilities.formatDate(d,Session.getScriptTimeZone(),"yyyy-MM-dd");}catch(e){termin=f.t_termin;}}var id=addTask({Kategoria:f.t_kategoria||"Termin procesowy",Termin:termin,Klient:f.t_klient,Czynnosc:f.t_czynnosc||"",Osoba:f.t_osoba||"",Miejsce:f.t_miejsce||"",Uwagi:"Z Gmail sidebar",Priorytet:"Średni",Sprawa:"",Godzina:""});return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("📋 "+id)).setNavigation(CardService.newNavigation().popToRoot()).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd: "+err.message)).build();}}
function onSaveQuickLead(e){var f=e.formInput||{};if(!f.ql_nazwa)return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Imię!")).build();try{var r=addLead({Nazwa:f.ql_nazwa,Email:f.ql_email||"",Telefon:f.ql_telefon||"",Kategoria:f.ql_kategoria||"Inne",Zrodlo:"Mail",Status:"Nowy",Przypisany:"",Kwota:"",Bank:"",Opis:f.ql_opis||"",Uwagi:"",DataNastepnego:""});return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("🎯 "+r.id)).setNavigation(CardService.newNavigation().popToRoot()).build();}catch(err){return CardService.newActionResponseBuilder().setNotification(CardService.newNotification().setText("Błąd: "+err.message)).build();}}

// 🔚 KONIEC SEKCJI GMAIL ADD-ON v13.3
// DMS — SPRAWY
// ============================================================
function ensureCasesSheet(){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(CASES_SHEET);if(!sh){sh=ss.insertSheet(CASES_SHEET);sh.getRange(1,1,1,16).setValues([["ID_Sprawy","Data_Utworzenia","Klient","Strona_Przeciwna","Pelnomocnik","Rodzaj","Opis","Sad_I","Sygnatura_I","Sad_II","Sygnatura_II","Prawnik","Stan","ID_Leada","Link_Folder","Data_Przyjecia"]]);sh.getRange(1,1,1,16).setFontWeight("bold");sh.setFrozenRows(1);}return sh;}
function getCasePrefix(r){return{"Sprawa frankowa":"SF","Sprawa frankowa pozew banku":"SF","SKD":"SD","Sprawa karna":"SK","Sprawa gospodarcza":"SG","Sprawa cywilna":"SC","WIBOR":"SR","EPU":"SEU","Inna":"SX"}[r]||"SX";}
function generateCaseId(r){var sh=ensureCasesSheet(),d=sh.getDataRange().getValues(),p=getCasePrefix(r),mx=0;for(var i=1;i<d.length;i++){var id=String(d[i][0]);if(id.indexOf(p)===0){var n=parseInt(id.replace(p,""),10);if(!isNaN(n)&&n>mx)mx=n;}}return p+("0000"+(mx+1)).slice(-4);}
function addCase(cd){invalidateCache_();var sh=ensureCasesSheet();var id=generateCaseId(cd.Rodzaj||"Inna");var da=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd");var fl="";try{var pid=DMS_DRIVE_PARENT_ID||CRM_DRIVE_PARENT_ID;if(pid){var f=DriveApp.getFolderById(pid).createFolder(id+" "+(cd.Klient||""));["1. Poczta przychodząca","2. Poczta wychodząca (wysłana)","3. Dokumenty z portalu","4. Dowody","5. Dokumenty finansowe i arkusze","6. Dokumenty z klientem","7. Inne"].forEach(function(n){f.createFolder(n);});fl=f.getUrl();}}catch(e){}sh.appendRow([id,da,cd.Klient||"",cd.Strona||"",cd.Pelnomocnik||"",cd.Rodzaj||"",cd.Opis||"",cd.Sad1||"",cd.Sygn1||"",cd.Sad2||"",cd.Sygn2||"",cd.Prawnik||"",cd.Stan||"W toku",cd.LeadId||"",fl,cd.DataPrzyjecia||da]);zapiszLog(id,"DMS: Nowa sprawa",(cd.Klient||""));return{id:id,folderLink:fl};}
function getCases(){var sh=ensureCasesSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],cs=[];for(var i=1;i<d.length;i++){if(!d[i][0])continue;var c={};for(var j=0;j<h.length;j++)c[h[j]]=d[i][j];c.rowNumber=i+1;cs.push(c);}return cs;}
function editCase(rn,fields){invalidateCache_();var sh=ensureCasesSheet(),h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var cid=sh.getRange(rn,1).getValue(),ch=[];Object.keys(fields).forEach(function(fn){var ci=h.indexOf(fn);if(ci>=0){var ov=sh.getRange(rn,ci+1).getDisplayValue(),nv=fields[fn];if(ov!==nv){sh.getRange(rn,ci+1).setValue(nv);ch.push(fn);}}});if(ch.length)zapiszLog(cid,"DMS: Edycja",ch.join(", "));return"OK";}
function getCaseDetails(caseId){var sh=ensureCasesSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return null;var h=d[0];for(var i=1;i<d.length;i++){if(d[i][0]===caseId){var c={};for(var j=0;j<h.length;j++)c[h[j]]=d[i][j];c.rowNumber=i+1;var ss=SpreadsheetApp.getActiveSpreadsheet();c._klientDane=lookupDict(ss,DICT_KLIENCI,c['Klient']);c._stronaDane=lookupDict(ss,DICT_STRONY,c['Strona_Przeciwna']);c._pelnDane=lookupDict(ss,DICT_PELN,c['Pelnomocnik']);c._sadDane=lookupDict(ss,DICT_SADY,c['Sad_I']);c._sad2Dane=lookupDict(ss,DICT_SADY,c['Sad_II']);return c;}}return null;}
function lookupDict(ss,sn,nz){if(!nz)return null;var sh=ss.getSheetByName(sn);if(!sh)return null;var d=sh.getDataRange().getDisplayValues(),h=d[0];for(var i=1;i<d.length;i++){if(d[i][0]&&d[i][0].trim()===nz.trim()){var o={};for(var j=0;j<h.length;j++)o[h[j]]=d[i][j];return o;}}return null;}
function getCasesStats(){var cs=getCases(),s={total:cs.length,aktywne:0,zakonczone:0,zawieszone:0};cs.forEach(function(c){var st=(c['Stan']||'').toLowerCase();if(st.indexOf('zakon')>=0)s.zakonczone++;else if(st.indexOf('zawiesz')>=0)s.zawieszone++;else s.aktywne++;});return s;}
function getCaseTimeline(caseId){var tl=[],ss=SpreadsheetApp.getActiveSpreadsheet();try{var sh=ss.getSheetByName(BAZA);if(sh){var d=sh.getDataRange().getDisplayValues(),h=d[0],ci=h.indexOf("ID_Sprawy");for(var i=1;i<d.length;i++){if(ci>=0&&d[i][ci]===caseId)tl.push({type:'task',date:d[i][h.indexOf("Termin")]||d[i][1],id:d[i][0],title:d[i][h.indexOf("Klient_Sprawa")]||"",desc:d[i][h.indexOf("Rodzaj_Czynnosci")]||"",status:d[i][h.indexOf("Status")]||"",osoba:d[i][h.indexOf("Osoba odpowiedzialna")]||""});}}}catch(e){}try{var nsh=ss.getSheetByName(NOTES_SHEET);if(nsh){var nd=nsh.getDataRange().getDisplayValues(),nh=nd[0],ni=nh.indexOf("ID_Sprawy");for(var i=1;i<nd.length;i++){if(ni>=0&&nd[i][ni]===caseId)tl.push({type:'note',date:nd[i][1],id:nd[i][0],title:nd[i][nh.indexOf("Tytul")]||"",desc:(nd[i][nh.indexOf("Tresc")]||"").substring(0,150),status:"",osoba:nd[i][2]||""});}}}catch(e){}try{var msh=ss.getSheetByName(MAIL_SHEET);if(msh){var md=msh.getDataRange().getDisplayValues(),mh=md[0];for(var i=1;i<md.length;i++){if(md[i][mh.indexOf("ID_Sprawy")]===caseId)tl.push({type:'email',date:md[i][mh.indexOf("Data")]||"",id:md[i][0],title:(md[i][mh.indexOf("Kierunek")]==="Wychodzący"?"📤":"📥")+" "+(md[i][mh.indexOf("Temat")]||""),desc:"Od: "+(md[i][mh.indexOf("Od")]||"").substring(0,40),status:md[i][mh.indexOf("Matched_By")]||"",osoba:""});}}}catch(e){}try{var csh2=ss.getSheetByName(CASES_SHEET);if(csh2){var cd=csh2.getDataRange().getDisplayValues(),ch=cd[0],li=ch.indexOf("ID_Leada");for(var i=1;i<cd.length;i++){if(cd[i][0]===caseId){var leadId=li>=0?cd[i][li]:"";if(leadId){getContactsForLead(leadId).forEach(function(c){tl.push({type:'contact',date:c['Data']||"",id:c['ID_Kontaktu']||"",title:c['Typ']||"",desc:c['Tresc']||"",status:"",osoba:c['Osoba']||""});});}break;}}}}catch(e){}try{var lsh=ss.getSheetByName(LOG_SHEET);if(lsh){var ld=lsh.getDataRange().getDisplayValues();for(var i=1;i<ld.length;i++){if(ld[i][2]===caseId)tl.push({type:'log',date:ld[i][0],id:'',title:ld[i][3]||"",desc:ld[i][4]||"",status:"",osoba:ld[i][1]||""});}}}catch(e){}try{var nads=ss.getSheetByName(NADAWCZA_SHEET);if(nads){var nadd=nads.getDataRange().getDisplayValues(),nadh=nadd[0];var nadsi=nadh.indexOf("ID_Sprawy"),naddi=nadh.indexOf("Data_Nadania"),nadni=nadh.indexOf("Nr_Nadania"),nadai=nadh.indexOf("Adresat"),nadroli=nadh.indexOf("Rodzaj_Pisma"),nadopisi=nadh.indexOf("Opis"),nadsti=nadh.indexOf("Status_PP"),nadli=nadh.indexOf("Link_Skan");for(var i=1;i<nadd.length;i++){if(nadsi>=0&&nadd[i][nadsi]===caseId){tl.push({type:'postal',date:nadd[i][naddi]||"",id:nadd[i][0]||"",title:(nadd[i][nadai]||"")+(nadd[i][nadroli]?' · '+nadd[i][nadroli]:''),desc:(nadd[i][nadni]?'Nr: '+nadd[i][nadni]:'')+(nadd[i][nadopisi]?' · '+nadd[i][nadopisi]:''),status:nadd[i][nadsti]||"Nowa",osoba:"",link:nadd[i][nadli]||""});}}}}catch(e){}
tl.sort(function(a,b){return new Date(b.date||'1970-01-01')-new Date(a.date||'1970-01-01');});return tl;}

// ============================================================
// SŁOWNIKI
// ============================================================
function ensureDictSheet(name,headers){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(name);if(!sh){sh=ss.insertSheet(name);sh.getRange(1,1,1,headers.length).setValues([headers]);sh.getRange(1,1,1,headers.length).setFontWeight("bold");sh.setFrozenRows(1);}return sh;}
function getDictData(sn){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(sn);if(!sh)return[];var d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],items=[];for(var i=1;i<d.length;i++){if(!d[i][0])continue;var o={rowNumber:i+1};for(var j=0;j<h.length;j++)o[h[j]]=d[i][j];items.push(o);}return items;}
function addDictEntry(sn,h,r){ensureDictSheet(sn,h).appendRow(r);return"OK";}
function editDictEntry(sn,rn,fields){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(sn);if(!sh)throw"!";var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];Object.keys(fields).forEach(function(fn){var ci=h.indexOf(fn);if(ci>=0)sh.getRange(rn,ci+1).setValue(fields[fn]);});return"OK";}
function deleteDictEntry(sn,rn){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(sn);if(!sh)throw"!";sh.deleteRow(rn);return"OK";}
function getDictKlienci(){ensureDictSheet(DICT_KLIENCI,["Nazwa","Email","Telefon","Adres","Rodzaj","PESEL_NIP","Grupa","Status","Opiekun","Zrodlo","Bank","Wysokosc_Kredytu_PLN","Wysokosc_Kredytu_CHF","Nr_Umowy_Kredytu","Data_Kredytu","WPS","Kwota_Roszczenia","Tagi","Uwagi"]);return getDictData(DICT_KLIENCI);}
function getClientContactsMap(){var d=getDictKlienci();var map={};d.forEach(function(k){if(k['Nazwa'])map[k['Nazwa'].trim()]={tel:(k['Telefon']||'').trim(),email:(k['Email']||'').trim(),bank:k['Bank']||'',kwota:k['Kwota_Roszczenia']||'',grupa:k['Grupa']||''};});return map;}
function getCaseCountPerClient(){var cases=getCases();var map={};cases.forEach(function(c){var kl=(c['Klient']||'').trim();if(!kl)return;if(!map[kl])map[kl]={aktywne:0,total:0};map[kl].total++;if((c['Stan']||'').toLowerCase().indexOf('zakon')<0&&(c['Stan']||'').toLowerCase().indexOf('zawiesz')<0)map[kl].aktywne++;});return map;}
function addDictKlient(d){return addDictEntry(DICT_KLIENCI,["Nazwa","Email","Telefon","Adres","Rodzaj","PESEL_NIP","Grupa","Status","Opiekun","Zrodlo","Bank","Wysokosc_Kredytu_PLN","Wysokosc_Kredytu_CHF","Nr_Umowy_Kredytu","Data_Kredytu","WPS","Kwota_Roszczenia","Tagi","Uwagi"],[d.Nazwa||"",d.Email||"",d.Telefon||"",d.Adres||"",d.Rodzaj||"",d.PESEL||"",d.Grupa||"",d.Status||"Aktywny",d.Opiekun||"",d.Zrodlo||"",d.Bank||"",d.Wysokosc_Kredytu_PLN||"",d.Wysokosc_Kredytu_CHF||"",d.Nr_Umowy_Kredytu||"",d.Data_Kredytu||"",d.WPS||"",d.Kwota_Roszczenia||"",d.Tagi||"",d.Uwagi||""]);}
function getClientFullCard(nazwa){var ss=SpreadsheetApp.getActiveSpreadsheet();var kl=lookupDict(ss,DICT_KLIENCI,nazwa);if(!kl)return null;var result={klient:kl,sprawy:[],zadania:[],notatki:[]};try{var csh=ss.getSheetByName(CASES_SHEET);if(csh){var cd=csh.getDataRange().getDisplayValues(),ch=cd[0];for(var i=1;i<cd.length;i++){if((cd[i][ch.indexOf("Klient")]||"").trim()===nazwa.trim()){var c={};for(var j=0;j<ch.length;j++)c[ch[j]]=cd[i][j];c.rowNumber=i+1;result.sprawy.push(c);}}}}catch(e){}try{var tsh=ss.getSheetByName(BAZA);if(tsh){var td=tsh.getDataRange().getDisplayValues(),th=td[0];for(var i=1;i<td.length;i++){if((td[i][th.indexOf("Klient_Sprawa")]||"").toLowerCase().indexOf(nazwa.toLowerCase())>=0){var t={};for(var j=0;j<th.length;j++)t[th[j]]=td[i][j];t.rowNumber=i+1;if((t['Status']||'').toLowerCase()!=='zrobione')result.zadania.push(t);}}}}catch(e){}try{var nsh=ss.getSheetByName(NOTES_SHEET);if(nsh){var nd=nsh.getDataRange().getDisplayValues(),nh=nd[0];for(var i=nd.length-1;i>=1;i--){if((nd[i][nh.indexOf("Klient_Sprawa")]||"").toLowerCase().indexOf(nazwa.toLowerCase())>=0){var n={};for(var j=0;j<nh.length;j++)n[nh[j]]=nd[i][j];n.rowNumber=i+1;result.notatki.push(n);if(result.notatki.length>=20)break;}}}}catch(e){}return result;}
function getDictSady(){ensureDictSheet(DICT_SADY,["Nazwa","Adres"]);return getDictData(DICT_SADY);}
function addDictSad(d){return addDictEntry(DICT_SADY,["Nazwa","Adres"],[d.Nazwa||"",d.Adres||""]);}
function getDictStrony(){ensureDictSheet(DICT_STRONY,["Nazwa","Typ","Adres","PESEL_NIP","Telefon","Email"]);return getDictData(DICT_STRONY);}
function addDictStrona(d){return addDictEntry(DICT_STRONY,["Nazwa","Typ","Adres","PESEL_NIP","Telefon","Email"],[d.Nazwa||"",d.Typ||"",d.Adres||"",d.PESEL||"",d.Telefon||"",d.Email||""]);}
function getDictPeln(){ensureDictSheet(DICT_PELN,["Nazwa","Tytul","Email","Adres","Telefon"]);return getDictData(DICT_PELN);}
function addDictPeln(d){return addDictEntry(DICT_PELN,["Nazwa","Tytul","Email","Adres","Telefon"],[d.Nazwa||"",d.Tytul||"",d.Email||"",d.Adres||"",d.Telefon||""]);}
function getAllDictionaries(){return{klienci:getDictKlienci(),sady:getDictSady(),strony:getDictStrony(),pelnomocnicy:getDictPeln()};}

// ============================================================
// 📬 ANALIZA POCZTY
// ============================================================
var ANALIZA_SHEET="Analizator_Poczty";
function ensureAnalizaSheet(){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(ANALIZA_SHEET);if(!sh){sh=ss.insertSheet(ANALIZA_SHEET);sh.getRange(1,1,1,16).setValues([["LP","Data skan","rodzaj","Sygn","Klient","Pismo","Data pisma","Streszczenie","historia","Działanie","Link drive","KTO","Kategoria","Tydzien","Przeniesione","Komentarz"]]);sh.getRange(1,1,1,16).setFontWeight("bold");sh.setFrozenRows(1);}return sh;}
function getAnalizaTygodnie(){var sh=ensureAnalizaSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],ti=h.indexOf("Tydzien"),weeks={};for(var i=1;i<d.length;i++){var w=ti>=0?d[i][ti]:'';if(!w){var ds=d[i][h.indexOf("Data skan")]||'';if(ds){try{var dd=new Date(ds);if(!isNaN(dd)){var yr=dd.getFullYear();var jan1=new Date(yr,0,1);var wk=Math.ceil(((dd-jan1)/864e5+jan1.getDay()+1)/7);w=yr+'-W'+String(wk).padStart(2,'0');}}catch(e){}}}if(w&&!weeks[w])weeks[w]=true;}return Object.keys(weeks).sort().reverse();}
function getAnalizaData(tydzien){var sh=ensureAnalizaSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],items=[];for(var i=1;i<d.length;i++){if(!d[i][0]&&!d[i][h.indexOf("Klient")])continue;var obj={};for(var j=0;j<h.length;j++)obj[h[j]]=d[i][j];obj.rowNumber=i+1;if(!obj['Tydzien']){var ds=obj['Data skan']||'';if(ds){try{var dd=new Date(ds);if(!isNaN(dd)){var yr=dd.getFullYear();var jan1=new Date(yr,0,1);var wk=Math.ceil(((dd-jan1)/864e5+jan1.getDay()+1)/7);obj['Tydzien']=yr+'-W'+String(wk).padStart(2,'0');}}catch(e){}}}if(tydzien&&obj['Tydzien']!==tydzien)continue;items.push(obj);}return items;}
function autoAssignKTO(){var sh=ensureAnalizaSheet();var d=sh.getDataRange().getDisplayValues();if(d.length<=1)return{assigned:0,total:0};var h=d[0];var sygCol=h.indexOf("Sygn"),ktoCol=h.indexOf("KTO"),kliCol=h.indexOf("Klient");if(sygCol<0||ktoCol<0)return{assigned:0,total:0};var ss=SpreadsheetApp.getActiveSpreadsheet();var sprawySheet=ss.getSheetByName("Sprawy");var sygMap={},kliMap={};if(sprawySheet){var sd=sprawySheet.getDataRange().getDisplayValues();var sh2=sd[0];var idxId=sh2.indexOf("ID_Sprawy"),idxS1=sh2.indexOf("Sygnatura_I"),idxS2=sh2.indexOf("Sygnatura_II"),idxPr=sh2.indexOf("Prawnik"),idxKl=sh2.indexOf("Klient");if(idxPr>=0){for(var i=1;i<sd.length;i++){var prawnik=sd[i][idxPr]||'';if(!prawnik)continue;var prawnikName=prawnik;for(var p=0;p<PRAWNICY.length;p++){if(PRAWNICY[p].email===prawnik){prawnikName=PRAWNICY[p].nazwa;break;}}var caseId=idxId>=0?sd[i][idxId]:'';if(idxS1>=0&&sd[i][idxS1])sygMap[sd[i][idxS1].trim().toUpperCase()]={prawnik:prawnikName,id:caseId};if(idxS2>=0&&sd[i][idxS2])sygMap[sd[i][idxS2].trim().toUpperCase()]={prawnik:prawnikName,id:caseId};if(idxKl>=0&&sd[i][idxKl]){var klName=sd[i][idxKl].trim().toLowerCase();if(klName)kliMap[klName]={prawnik:prawnikName,id:caseId};}}}}var assigned=0,total=0;for(var i=1;i<d.length;i++){var kto=(d[i][ktoCol]||'').trim();if(kto)continue;var syg=(d[i][sygCol]||'').trim().toUpperCase();var kli=(d[i][kliCol]||'').trim().toLowerCase();if(!syg&&!kli)continue;total++;var match=null;if(syg&&sygMap[syg])match=sygMap[syg];if(!match&&syg){var keys=Object.keys(sygMap);for(var k=0;k<keys.length;k++){if(keys[k].indexOf(syg)>=0||syg.indexOf(keys[k])>=0){match=sygMap[keys[k]];break;}}}if(!match&&kli){var kliKeys=Object.keys(kliMap);for(var k=0;k<kliKeys.length;k++){if(kli.indexOf(kliKeys[k])>=0||kliKeys[k].indexOf(kli)>=0){match=kliMap[kliKeys[k]];break;}}}if(match){sh.getRange(i+1,ktoCol+1).setValue(match.prawnik);assigned++;}}return{assigned:assigned,total:total};}
function updateAnalizaField(rn,field,value){var sh=ensureAnalizaSheet();var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var ci=h.indexOf(field);if(ci<0)throw"Brak kolumny "+field;sh.getRange(rn,ci+1).setValue(value);return"OK";}
function createTaskFromAnaliza(rn){var sh=ensureAnalizaSheet();var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var row=sh.getRange(rn,1,1,sh.getLastColumn()).getDisplayValues()[0];var obj={};for(var j=0;j<h.length;j++)obj[h[j]]=row[j];var katMap={'Rozprawa':'Rozprawa','Procesowy':'Termin procesowy','Nieprocesowy':'Termin nieprocesowy','Oczekujący':'Termin oczekujący'};var kto=(obj['KTO']||'').trim();var osobaEmail='';var prawnicy=getPrawnicy();for(var p=0;p<prawnicy.length;p++){if(prawnicy[p].nazwa===kto){osobaEmail=prawnicy[p].email;break;}}var _uwagi='LP: '+(obj['LP']||'')+(obj['Streszczenie']?' | '+obj['Streszczenie'].substring(0,80):'')+(obj['Link drive']?' | '+obj['Link drive']:'');var id=addTask({Kategoria:katMap[obj['Kategoria']]||'Termin procesowy',Termin:obj['Data pisma']||'',Klient:obj['Klient']||'',Czynnosc:(obj['Pismo']||'')+(obj['Działanie']?' — '+obj['Działanie']:''),Osoba:osobaEmail||kto,Miejsce:'',Uwagi:_uwagi,Priorytet:'Średni',Sprawa:'',Godzina:''});var pi=h.indexOf("Przeniesione");if(pi>=0)sh.getRange(rn,pi+1).setValue("TRUE");return id;}
function getWeeklyReport(tydzien){var items=getAnalizaData(tydzien);var report={tydzien:tydzien,prawnicy:{},nieprzypisane:[]};items.forEach(function(item){var kto=(item['KTO']||'').trim();var kat=(item['Kategoria']||'').trim();var entry={lp:item['LP']||'',klient:item['Klient']||'',sygn:item['Sygn']||'',pismo:item['Pismo']||'',termin:item['Data pisma']||'',streszczenie:item['Streszczenie']||'',dzialanie:item['Działanie']||'',rodzaj:item['rodzaj']||'',komentarz:item['Komentarz']||'',kat:kat};if(!kto){report.nieprzypisane.push(entry);return;}if(!report.prawnicy[kto])report.prawnicy[kto]={rozprawy:[],procesowe:[],nieprocesowe:[],oczekujace:[],inne:[],lps:[]};var p=report.prawnicy[kto];p.lps.push(entry.lp);if(kat==='Rozprawa')p.rozprawy.push(entry);else if(kat==='Procesowy')p.procesowe.push(entry);else if(kat==='Nieprocesowy')p.nieprocesowe.push(entry);else if(kat==='Oczekujący')p.oczekujace.push(entry);else p.inne.push(entry);});return report;}
function bulkCreateTasksFromAnaliza(tydzien){var items=getAnalizaData(tydzien);var sh=ensureAnalizaSheet();var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var pi=h.indexOf("Przeniesione");var created=0,skipped=0;var katMap={'Rozprawa':'Rozprawa','Procesowy':'Termin procesowy','Nieprocesowy':'Termin nieprocesowy','Oczekujący':'Termin oczekujący'};for(var i=0;i<items.length;i++){var item=items[i];if(item['Przeniesione']==='TRUE'){skipped++;continue;}var kto=(item['KTO']||'').trim();var kat=(item['Kategoria']||'').trim();if(!kto||!kat){skipped++;continue;}var osobaEmail='';var _pl=getPrawnicy();for(var p=0;p<_pl.length;p++){if(_pl[p].nazwa===kto){osobaEmail=_pl[p].email;break;}}var _bu='LP: '+(item['LP']||'')+(item['Komentarz']?' | '+item['Komentarz']:'')+(item['Link drive']?' | '+item['Link drive']:'');addTask({Kategoria:katMap[kat]||'Termin procesowy',Termin:item['Data pisma']||'',Klient:item['Klient']||'',Czynnosc:(item['Pismo']||'')+(item['Działanie']?' — '+item['Działanie']:''),Osoba:osobaEmail||kto,Miejsce:'',Uwagi:_bu,Priorytet:'Średni',Sprawa:'',Godzina:''});if(pi>=0)sh.getRange(item.rowNumber,pi+1).setValue("TRUE");created++;}return{created:created,skipped:skipped};}
function exportWeeklyReport(tydzien){var report=getWeeklyReport(tydzien);var ss=SpreadsheetApp.getActiveSpreadsheet();var shName="Raport "+tydzien;var sh=ss.getSheetByName(shName);if(sh)ss.deleteSheet(sh);sh=ss.insertSheet(shName);var row=1;sh.getRange(row,1,1,15).merge().setValue("📊 Raport tygodniowy — "+tydzien).setFontWeight("bold").setFontSize(12).setBackground("#1a2332").setFontColor("#fff");row+=2;var prawnicy=Object.keys(report.prawnicy).sort();prawnicy.forEach(function(kto){var p=report.prawnicy[kto];sh.getRange(row,1,1,15).merge().setValue(kto+" (LP: "+p.lps.join(', ')+")").setFontWeight("bold").setFontSize(10).setBackground("#e2e8f0");row++;var sections=[{items:p.rozprawy,label:"🏛️ Nowe terminy rozpraw",bg:"#dbeafe",col:"#1e40af"},{items:p.procesowe,label:"📋 Nowe terminy procesowe",bg:"#fce7f3",col:"#9d174d"},{items:p.nieprocesowe,label:"📌 Nowe terminy nieprocesowe",bg:"#fce7f3",col:"#9d174d"},{items:p.oczekujace,label:"⏸️ Terminy oczekujące",bg:"#fef3c7",col:"#92400e"},{items:p.inne,label:"📄 Inne",bg:"#f1f5f9",col:"#333"}];sections.forEach(function(s){if(!s.items.length)return;sh.getRange(row,1,1,5).setValues([["","",s.label,"",""]]).setFontWeight("bold").setBackground(s.bg).setFontColor(s.col);row++;sh.getRange(row,1,1,5).setValues([["LP","Klient","Pismo/Termin","Sygn","Komentarz"]]).setFontWeight("bold");row++;s.items.forEach(function(en){sh.getRange(row,1,1,5).setValues([[en.lp,en.klient,en.pismo+(en.dzialanie?' — '+en.dzialanie:''),en.sygn,en.komentarz]]);row++;});row++;});row++;});if(report.nieprzypisane.length){sh.getRange(row,1,1,15).merge().setValue("⚠️ NIEPRZYPISANE").setFontWeight("bold").setBackground("#fef2f2").setFontColor("#dc2626");row++;sh.getRange(row,1,1,5).setValues([["LP","Klient","Pismo","Sygn","Streszczenie"]]).setFontWeight("bold");row++;report.nieprzypisane.forEach(function(en){sh.getRange(row,1,1,5).setValues([[en.lp,en.klient,en.pismo,en.sygn,en.streszczenie]]);row++;});}try{sh.autoResizeColumns(1,5);}catch(e){}return shName;}

// ============================================================
// 📮 KSIĄŻKA NADAWCZA
// ============================================================
var NADAWCZA_SHEET="Ksiazka_Nadawcza";
function ensureNadawczaSheet(){var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(NADAWCZA_SHEET);if(!sh){sh=ss.insertSheet(NADAWCZA_SHEET);sh.getRange(1,1,1,12).setValues([["ID_Przesylki","Data_Nadania","Nr_Nadania","ID_Sprawy","Klient","Adresat","Rodzaj_Pisma","Opis","Status_PP","Ostatni_Status_Data","Link_Skan","Uwagi"]]);sh.getRange(1,1,1,12).setFontWeight("bold");sh.setFrozenRows(1);}return sh;}
function generateShipmentId(){var sh=ensureNadawczaSheet(),d=sh.getDataRange().getValues(),y=new Date().getFullYear(),p="PP-"+y+"-";if(d.length<=1)return p+"0001";for(var i=d.length-1;i>0;i--){var id=String(d[i][0]);if(id.indexOf(p)===0)return p+("0000"+(parseInt(id.replace(p,""),10)+1)).slice(-4);}return p+"0001";}
function addShipment(data){invalidateCache_();var sh=ensureNadawczaSheet();var id=generateShipmentId();var da=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd");sh.appendRow([id,data.data||da,data.nrNadania||"",data.idSprawy||"",data.klient||"",data.adresat||"",data.rodzaj||"",data.opis||"","Nowa","",data.linkSkan||"",data.uwagi||""]);zapiszLog(id,"📮 Wysyłka","→ "+data.adresat);return id;}
function getShipments(filter){var sh=ensureNadawczaSheet(),d=sh.getDataRange().getDisplayValues();if(d.length<=1)return[];var h=d[0],items=[];for(var i=d.length-1;i>=1;i--){if(!d[i][0])continue;var o={};for(var j=0;j<h.length;j++)o[h[j]]=d[i][j];o.rowNumber=i+1;if(filter){if(filter.sprawa&&o['ID_Sprawy']!==filter.sprawa)continue;if(filter.status&&o['Status_PP'].indexOf(filter.status)<0)continue;}items.push(o);}return items;}
function editShipment(rn,fields){var sh=ensureNadawczaSheet(),h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];Object.keys(fields).forEach(function(fn){var ci=h.indexOf(fn);if(ci>=0)sh.getRange(rn,ci+1).setValue(fields[fn]);});return"OK";}
function getPPTrackingUrl(nrNadania){if(!nrNadania)return"";return"https://śledzenie.poczta-polska.pl/?numer="+encodeURIComponent(nrNadania.trim());}
function updateShipmentStatus(rn,status){invalidateCache_();var sh=ensureNadawczaSheet(),h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];var si=h.indexOf("Status_PP"),di=h.indexOf("Ostatni_Status_Data");if(si>=0)sh.getRange(rn,si+1).setValue(status);if(di>=0)sh.getRange(rn,di+1).setValue(Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd"));return"OK";}
function generateShipmentReportPDF(idSprawy){var ss=SpreadsheetApp.getActiveSpreadsheet();var shipments=getShipments(idSprawy?{sprawa:idSprawy}:null);if(!shipments.length)return{error:"Brak przesyłek"};var tempName="_Raport_Poczta_"+(idSprawy||"ALL");var old=ss.getSheetByName(tempName);if(old)ss.deleteSheet(old);var rsh=ss.insertSheet(tempName);rsh.getRange(1,1,1,7).setValues([["📮 RAPORT PRZESYŁEK"+(idSprawy?" — "+idSprawy:""),"","","","","",Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd")]]);rsh.getRange(1,1,1,7).merge().setFontWeight("bold").setFontSize(12).setBackground("#1a2332").setFontColor("#fff").setHorizontalAlignment("center");rsh.getRange(3,1,1,7).setValues([["Data","Nr nadania","Sprawa","Adresat","Rodzaj","Status","Opis"]]);rsh.getRange(3,1,1,7).setFontWeight("bold").setBackground("#e2e8f0");var rows=shipments.map(function(s){return[s['Data_Nadania'],s['Nr_Nadania'],s['ID_Sprawy'],s['Adresat'],s['Rodzaj_Pisma'],s['Status_PP'],s['Opis']];});if(rows.length)rsh.getRange(4,1,rows.length,7).setValues(rows);rsh.setColumnWidth(1,90);rsh.setColumnWidth(2,140);rsh.setColumnWidth(3,80);rsh.setColumnWidth(4,160);rsh.setColumnWidth(5,120);rsh.setColumnWidth(6,120);rsh.setColumnWidth(7,200);rsh.getRange(4,1,rows.length,7).setBorder(true,true,true,true,true,true,"#ccc",SpreadsheetApp.BorderStyle.SOLID);SpreadsheetApp.flush();var ssId=ss.getId();var shId=rsh.getSheetId();var url="https://docs.google.com/spreadsheets/d/"+ssId+"/export?format=pdf&gid="+shId+"&size=A4&portrait=false&fitw=true&gridlines=false";try{var token=ScriptApp.getOAuthToken();var pdf=UrlFetchApp.fetch(url,{headers:{"Authorization":"Bearer "+token}});var blob=pdf.getBlob().setName("Raport_przesylek_"+(idSprawy||"ALL")+"_"+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyyMMdd")+".pdf");var file=DriveApp.createFile(blob);var link=file.getUrl();ss.deleteSheet(rsh);return{link:link,count:rows.length};}catch(e){return{error:"Błąd PDF: "+e.message};}}

// ============================================================
// LOG + EMAIL
// ============================================================
function zapiszLog(id,a,s){var ss=SpreadsheetApp.getActiveSpreadsheet(),ls=ss.getSheetByName(LOG_SHEET);if(!ls){ls=ss.insertSheet(LOG_SHEET);ls.getRange(1,1,1,5).setValues([["Timestamp","Użytkownik","ID","Akcja","Szczegóły"]]);ls.getRange(1,1,1,5).setFontWeight("bold");ls.setFrozenRows(1);}var u="";try{u=Session.getActiveUser().getEmail();}catch(e){u="?";}ls.appendRow([Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm:ss"),u,id,a,s]);}
function getRecentLogs(limit){var ls=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET);if(!ls)return[];var d=ls.getDataRange().getDisplayValues(),logs=[];for(var i=d.length-1;i>=1&&logs.length<(limit||30);i--)logs.push({timestamp:d[i][0],user:d[i][1],taskId:d[i][2],action:d[i][3],details:d[i][4]});return logs;}
function wyslijPowiadomienie(email,taskId,td){var url=getWebAppUrl();MailApp.sendEmail({to:email,subject:"📋 "+taskId+" — "+(td.Klient||""),htmlBody:'<div style="font-family:Arial"><h3>⚖️ '+taskId+'</h3><p>'+(td.Klient||'')+'<br>📅 '+(td.Termin||'')+'</p><a href="'+url+'">Dashboard</a></div>'});}
function przypTerminyEmail(){var a=getPendingTasks(false),now=new Date();now.setHours(0,0,0,0);var al={};a.forEach(function(t){var d=new Date(t['Termin']);if(isNaN(d))return;d.setHours(0,0,0,0);var o=t['Osoba odpowiedzialna'];if(!o)return;var days=Math.round((d-now)/864e5);if(days<=2&&days>=0){if(!al[o])al[o]=[];al[o].push({id:t['ID_Zadania'],klient:t['Klient_Sprawa'],days:days});}});var url=getWebAppUrl();Object.keys(al).forEach(function(em){var ts=al[em],lines=ts.map(function(t){return(t.days===0?"⚠️ DZIŚ":"📅 "+t.days+"d")+" | "+t.id+" | "+t.klient;});try{MailApp.sendEmail(em,"⚖️ "+ts.length,lines.join("\n")+"\n\n"+url);}catch(e){}});}