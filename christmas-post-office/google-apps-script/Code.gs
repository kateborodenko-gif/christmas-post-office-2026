const PEOPLE = ['Kate','Sonya','Lau','Laura'];
const RELEASE = Date.parse('2026-12-22T18:15:00+04:00');
const ORGANIZER = 'kate.borodenko@aidigital.com';
const LETTERS = 'Letters';
const MAILBOXES = 'Mailboxes';
function props_(){return PropertiesService.getScriptProperties()}
function book_(){const id=props_().getProperty('SPREADSHEET_ID');if(!id)throw Error('Set SPREADSHEET_ID first.');return SpreadsheetApp.openById(id)}
function locked_(fn){const lock=LockService.getScriptLock();lock.waitLock(15000);try{return fn()}finally{lock.releaseLock()}}
function setup(){locked_(()=>{
 const p=props_();if((p.getProperty('SUBMIT_SECRET')||'').length<32)throw Error('Set SUBMIT_SECRET (32+ characters) first.');
 const ss=book_();let l=ss.getSheetByName(LETTERS),m=ss.getSheetByName(MAILBOXES);
 if(!l){l=ss.insertSheet(LETTERS);l.getRange(1,1,1,4).setValues([['From','To','Message','Organizer notification']]);const rows=[];PEOPLE.forEach(s=>PEOPLE.filter(t=>t!==s).forEach(t=>rows.push([s,t,'',''])));l.getRange(2,1,12,4).setValues(rows);l.getRange('C2:C13').setNumberFormat('@').setWrap(true);l.setColumnWidth(3,560);l.setColumnWidth(4,190);style_(l,4)}
 if(!m){m=ss.insertSheet(MAILBOXES);m.getRange(1,1,1,5).setValues([['Name','Email','Private token','Personal link','Delivery status']]);m.getRange(2,1,4,5).setValues(PEOPLE.map(n=>[n,n==='Kate'?ORGANIZER:'',Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,''),'','Pending']));m.setColumnWidth(2,250);m.setColumnWidth(3,460);m.setColumnWidth(4,520);m.setColumnWidth(5,150);style_(m,5)}
 if(ss.getSheetByName(MAILBOXES).getLastRow()!==5||ss.getSheetByName(LETTERS).getLastRow()!==13)throw Error('Unexpected sheet layout; do not change the row structure.');
 // Request mail authorization during setup without sending anything.
 MailApp.getRemainingDailyQuota();SpreadsheetApp.flush();
 });}
function style_(s,n){s.setFrozenRows(1);s.getRange(1,1,1,n).setBackground('#742f3d').setFontColor('#f5e8d0').setFontWeight('bold');s.getRange(2,1,s.getLastRow()-1,n).setVerticalAlignment('top')}
function json_(value){return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON)}
function doGet(){return json_({ok:false,error:'Use the Christmas Post Office website.'})}
function doPost(e){try{
 const body=JSON.parse(e.postData.contents);const secret=props_().getProperty('SUBMIT_SECRET');if(!secret||body.secret!==secret)return json_({ok:false,error:'Unauthorized request.'});
 if(body.action==='submit')return json_(locked_(()=>submit_(body)));
 if(body.action==='inbox')return json_(locked_(()=>inbox_(body.token)));
 return json_({ok:false,error:'Invalid request.'});
 }catch(err){console.error(String(err));return json_({ok:false,error:'The post office is temporarily unavailable. Please try again.'})}}
function sheetRows_(){return book_().getSheetByName(LETTERS).getRange(2,1,12,4).getDisplayValues()}
function mailboxRows_(){return book_().getSheetByName(MAILBOXES).getRange(2,1,4,5).getDisplayValues()}
// Force literal text, including text beginning with a formula or apostrophe.
function cell_(s){return s?"'"+s:''}
function submit_(b){
 if(Date.now()>=RELEASE)return {ok:false,error:'Christmas Morning has begun. The writing desk is now closed.'};
 if(!PEOPLE.includes(b.sender)||!Array.isArray(b.letters)||b.letters.length!==3)return {ok:false,error:'Please write all three letters.'};
 const expected=PEOPLE.filter(n=>n!==b.sender), map=new Map();
 for(const x of b.letters){if(!x||!expected.includes(x.to)||map.has(x.to)||typeof x.message!=='string'||!x.message.trim()||x.message.length>3000)return {ok:false,error:'Please check all three letters.'};map.set(x.to,x.message.trim())}
 const sheet=book_().getSheetByName(LETTERS), rows=sheetRows_(), start=PEOPLE.indexOf(b.sender)*3;
 const current=rows.slice(start,start+3);if(current.some((r,i)=>r[0]!==b.sender||r[1]!==expected[i]))throw Error('Letters layout changed.');
 const unchanged=current.every(r=>r[2]===map.get(r[1]));
 if(!unchanged){sheet.getRange(start+2,3,3,2).setValues(expected.map(n=>[cell_(map.get(n)),'Pending']));SpreadsheetApp.flush()}
 if(!unchanged||current.some(r=>r[3]!=='Sent')){
  try{notify_(b.sender,expected.map(n=>({to:n,message:map.get(n)})));sheet.getRange(start+2,4,3,1).setValues([['Sent'],['Sent'],['Sent']]);SpreadsheetApp.flush()}
  catch(err){console.error('Organizer notification failed: '+err);return {ok:true,notification:false}}
 }
 return {ok:true,notification:true};
}
function inbox_(token){
 if(typeof token!=='string'||! /^[a-f0-9]{64}$/.test(token))return {ok:false,error:'This personal mailbox link is invalid.'};
 const mailbox=mailboxRows_().find(r=>r[2]===token);if(!mailbox)return {ok:false,error:'This personal mailbox link is invalid.'};
 const now=Date.now(), unlocked=now>=RELEASE;
 return {ok:true,name:mailbox[0],now,releaseAt:RELEASE,unlocked,messages:unlocked?messages_(mailbox):[]};
}
// Stable secret shuffle: no names, timestamps or sender IDs leave the server.
function messages_(mailbox){return sheetRows_().filter(r=>r[1]===mailbox[0]&&r[2].trim()).map(r=>({message:r[2],key:Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(r[0],mailbox[2]))})).sort((a,b)=>a.key<b.key?-1:a.key>b.key?1:0).map(r=>r.message)}
function esc_(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
function card_(heading,body,footer){return '<div style="background:#321a20;padding:26px;font-family:Georgia,serif"><div style="max-width:620px;margin:auto;background:#f5e8d0;border:2px solid #d1ae73;padding:28px;color:#54382d"><p style="text-align:center;color:#937144;letter-spacing:2px;font-size:11px">✦ NORTH POLE CHRISTMAS POST ✦</p><h1 style="color:#742f3d;text-align:center;font-size:26px;font-style:italic">'+esc_(heading)+'</h1>'+body+'<p style="border-top:1px solid #c6a36b;padding-top:16px;text-align:center;color:#82613c;font-style:italic">'+esc_(footer)+'</p></div></div>'}
function messageBlock_(title,message){return '<div style="border-top:1px solid #c6a36b;padding:14px 0"><h3 style="color:#742f3d;font-size:17px">'+esc_(title)+'</h3><p style="white-space:pre-wrap;overflow-wrap:anywhere;line-height:1.6">'+esc_(message).replace(/\n/g,'<br>')+'</p></div>'}
function notify_(sender,letters){MailApp.sendEmail({to:ORGANIZER,subject:'Jingle Bells call - Christmas Post Office',name:'Christmas Post Office',body:sender+' sent three letters.\n\n'+letters.map(l=>'To '+l.to+':\n'+l.message).join('\n\n'),htmlBody:card_(sender+' has sent three letters!',letters.map(l=>messageBlock_('To '+l.to,l.message)).join(''),'Organizer copy · keep the surprise safe.')})}
function site_(){const url=(props_().getProperty('SITE_URL')||'').replace(/\/+$/,'');if(!/^https:\/\/[a-z0-9-]+\.netlify\.app$/i.test(url))throw Error('Set SITE_URL to the published https://...netlify.app address.');return url}
function link_(row){return site_()+'/#mail='+row[2]}
// Run manually after adding all emails and SITE_URL. Does not send emails.
function setupDelivery(){locked_(()=>{
 const rows=mailboxRows_();site_();const emails=rows.map(r=>r[1].trim().toLowerCase());if(emails.some(e=>! /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(e))||new Set(emails).size!==4)throw Error('Enter four distinct valid email addresses in Mailboxes column B.');
 if(rows.some(r=>! /^[a-f0-9]{64}$/.test(r[2])))throw Error('Mailbox tokens are missing.');
 book_().getSheetByName(MAILBOXES).getRange(2,4,4,1).setValues(rows.map(r=>[link_(r)]));SpreadsheetApp.flush();
 ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='deliverChristmasMail').forEach(t=>ScriptApp.deleteTrigger(t));
 ScriptApp.newTrigger('deliverChristmasMail').timeBased().everyMinutes(1).create();
 });}
function deliverChristmasMail(){if(Date.now()<RELEASE)return;locked_(()=>{
 const m=book_().getSheetByName(MAILBOXES), rows=mailboxRows_();
 rows.forEach((r,i)=>{if(r[4]==='Sent')return;try{
  if(!r[1]||!r[3])throw Error('Missing mailbox configuration.');
  const messages=messages_(r),url=link_(r);
  const content=messages.length?messages.map((msg,j)=>messageBlock_('Letter '+(j+1)+' · Your Secret Santa',msg)).join(''):'<p>No letters have arrived yet.</p>';
  const button='<p style="text-align:center;margin:25px 0"><a style="background:#742f3d;color:#f5e8d0;padding:12px 20px;text-decoration:none;display:inline-block" href="'+esc_(url)+'">Open my Christmas mailbox ✧</a></p>';
  MailApp.sendEmail({to:r[1],subject:'Your Christmas letters have arrived! ✧',name:'Christmas Post Office',body:'Merry Christmas, '+r[0]+'!\n\n'+messages.map((msg,j)=>'Letter '+(j+1)+'\n'+msg+'\nWith Christmas love, Your Secret Santa').join('\n\n')+'\n\nYour mailbox: '+url,htmlBody:card_('Merry Christmas, '+r[0]+'!',content+button,'With Christmas love, Your Secret Santa')});
  m.getRange(i+2,5).setValue('Sent');SpreadsheetApp.flush();
 }catch(err){m.getRange(i+2,5).setValue('Retry pending');console.error('Delivery failed: '+String(err))}});
 if(mailboxRows_().every(r=>r[4]==='Sent'))ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='deliverChristmasMail').forEach(t=>ScriptApp.deleteTrigger(t));
 });}
// Optional manual check; no messages are sent by this function.
function checkReadiness(){const rows=sheetRows_();console.log('Letters ready: '+rows.filter(r=>r[2].trim()).length+'/12');console.log('Email configured: '+mailboxRows_().filter(r=>r[1]&&r[3]).length+'/4');console.log('Release: '+new Date(RELEASE).toISOString());console.log('Delivery triggers: '+ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='deliverChristmasMail').length)}
// Sends one synthetic preview ONLY to the organizer, without changing any delivery status.
function testDeliveryEmail(){const messages=['Wishing you a warm, wonderful Christmas and a happy new year!','Thank you for bringing a little extra kindness to our team.','May 2027 be filled with cozy moments and lovely surprises.'];const html=card_('Merry Christmas, Kate!',messages.map((msg,i)=>messageBlock_('Letter '+(i+1)+' · Your Secret Santa',msg)).join('')+'<p style="text-align:center;color:#742f3d">TEST ONLY · No real letters are included.</p>','With Christmas love, Your Secret Santa');MailApp.sendEmail({to:ORGANIZER,subject:'[TEST] Your Christmas letters have arrived! ✧',name:'Christmas Post Office',body:messages.join('\n\n')+'\n\nTEST ONLY',htmlBody:html})}
