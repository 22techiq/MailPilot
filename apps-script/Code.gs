/**
 * MailPilot by McOwino — Google Apps Script backend
 * Configure Script Properties before deployment. Never expose secrets in the frontend.
 */
const SHEETS = {
  USERS: 'Users', CONTACTS: 'Subscribers', CAMPAIGNS: 'Campaigns',
  EVENTS: 'Events', SUPPRESSIONS: 'Suppressions'
};
const SESSION_TTL = 21600;

function setupMailPilot() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SPREADSHEET_ID')) throw new Error('Set SPREADSHEET_ID in Script Properties first.');
  const ss = SpreadsheetApp.openById(p.getProperty('SPREADSHEET_ID'));
  const schemas = {
    Users: ['userId','name','email','passwordHash','salt','role','plan','status','createdAt'],
    Subscribers: ['contactId','tenantId','email','firstName','lastName','tags','status','createdAt'],
    Campaigns: ['campaignId','tenantId','name','subject','html','status','sentCount','createdAt','sentAt'],
    Events: ['eventId','tenantId','campaignId','email','eventType','createdAt'],
    Suppressions: ['tenantId','email','reason','createdAt']
  };
  Object.keys(schemas).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(schemas[name]);
  });
  return 'MailPilot sheets are ready.';
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'health';
  if (action === 'unsubscribe') return unsubscribePage_(e.parameter.t, e.parameter.e);
  return json_({ok:true, app:'MailPilot', status:'online'});
}

function doPost(e) {
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const action = body.action;
    let result;
    switch (action) {
      case 'register': result = register_(body); break;
      case 'login': result = login_(body); break;
      case 'logout': result = logout_(body); break;
      case 'dashboard': result = dashboard_(body.token); break;
      case 'addSubscriber': result = addSubscriber_(body.token, body.contact); break;
      case 'importSubscribers': result = importSubscribers_(body.token, body.contacts); break;
      case 'listSubscribers': result = listSubscribers_(body.token); break;
      case 'createCampaign': result = createCampaign_(body.token, body.campaign); break;
      case 'listCampaigns': result = listCampaigns_(body.token); break;
      case 'sendCampaign': result = sendCampaign_(body.token, body.campaignId); break;
      case 'adminOverview': result = adminOverview_(body.token); break;
      default: throw new Error('Unknown action.');
    }
    return json_({ok:true, data:result});
  } catch (err) {
    return json_({ok:false, error:String(err.message || err)});
  }
}

function props_(){ return PropertiesService.getScriptProperties(); }
function db_(){ return SpreadsheetApp.openById(props_().getProperty('SPREADSHEET_ID')); }
function sheet_(name){ const s=db_().getSheetByName(name); if(!s) throw new Error('Run setupMailPilot first.'); return s; }
function rows_(name){
  const v=sheet_(name).getDataRange().getValues();
  if(v.length<2) return [];
  const h=v.shift(); return v.filter(r=>r[0]).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]);return o;});
}
function append_(name,obj){
  const sh=sheet_(name), h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  sh.appendRow(h.map(k=>obj[k]===undefined?'':obj[k]));
}
function id_(){ return Utilities.getUuid(); }
function now_(){ return new Date().toISOString(); }
function email_(v){ return String(v||'').trim().toLowerCase(); }
function json_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function digest_(value){ return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,value).map(b=>(b+256).toString(16).slice(-2)).join(''); }
function hashPassword_(pw,salt){ return digest_(salt+'|'+pw); }

function register_(b){
  const name=String(b.name||'').trim(), email=email_(b.email), pw=String(b.password||'');
  if(name.length<2 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || pw.length<10) throw new Error('Enter a valid name, email and password of at least 10 characters.');
  if(rows_(SHEETS.USERS).some(u=>email_(u.email)===email)) throw new Error('An account with this email already exists.');
  const salt=id_(), role=email===email_(props_().getProperty('ADMIN_EMAIL'))?'admin':'customer';
  const user={userId:id_(),name,email,passwordHash:hashPassword_(pw,salt),salt,role,plan:'Free',status:'active',createdAt:now_()};
  append_(SHEETS.USERS,user);
  return sessionFor_(user);
}
function login_(b){
  const email=email_(b.email), pw=String(b.password||'');
  const u=rows_(SHEETS.USERS).find(x=>email_(x.email)===email);
  if(!u || u.passwordHash!==hashPassword_(pw,u.salt) || u.status!=='active') throw new Error('Invalid email or password.');
  return sessionFor_(u);
}
function sessionFor_(u){
  const token=id_()+id_();
  CacheService.getScriptCache().put('session:'+token,JSON.stringify({userId:u.userId,role:u.role}),SESSION_TTL);
  return {token,name:u.name,email:u.email,role:u.role,plan:u.plan};
}
function auth_(token){
  if(!token) throw new Error('Please sign in again.');
  const s=CacheService.getScriptCache().get('session:'+token);
  if(!s) throw new Error('Your session has expired. Please sign in again.');
  const session=JSON.parse(s), u=rows_(SHEETS.USERS).find(x=>x.userId===session.userId);
  if(!u || u.status!=='active') throw new Error('Account unavailable.');
  return {session,user:u};
}
function logout_(b){ CacheService.getScriptCache().remove('session:'+b.token); return true; }
function dashboard_(token){
  const a=auth_(token), tid=a.user.userId;
  const contacts=rows_(SHEETS.CONTACTS).filter(x=>x.tenantId===tid);
  const campaigns=rows_(SHEETS.CAMPAIGNS).filter(x=>x.tenantId===tid);
  return {user:{name:a.user.name,email:a.user.email,role:a.user.role,plan:a.user.plan},
    stats:{subscribers:contacts.filter(x=>x.status==='active').length,campaigns:campaigns.length,
      sent:campaigns.reduce((n,c)=>n+(Number(c.sentCount)||0),0)},
    recentCampaigns:campaigns.slice(-5).reverse()};
}
function addSubscriber_(token,c){
  const a=auth_(token), tid=a.user.userId, email=email_(c.email);
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Enter a valid subscriber email.');
  if(rows_(SHEETS.CONTACTS).some(x=>x.tenantId===tid && email_(x.email)===email)) throw new Error('This subscriber already exists.');
  if(rows_(SHEETS.SUPPRESSIONS).some(x=>x.tenantId===tid && email_(x.email)===email)) throw new Error('This address is suppressed.');
  const obj={contactId:id_(),tenantId:tid,email,firstName:String(c.firstName||''),lastName:String(c.lastName||''),tags:String(c.tags||''),status:'active',createdAt:now_()};
  append_(SHEETS.CONTACTS,obj); return obj;
}
function importSubscribers_(token,contacts){
  if(!Array.isArray(contacts)||contacts.length>500) throw new Error('Import up to 500 contacts per batch.');
  let added=0, skipped=0;
  contacts.forEach(c=>{try{addSubscriber_(token,c);added++;}catch(e){skipped++;}});
  return {added,skipped};
}
function listSubscribers_(token){
  const a=auth_(token);
  return rows_(SHEETS.CONTACTS).filter(x=>x.tenantId===a.user.userId).reverse().slice(0,1000);
}
function createCampaign_(token,c){
  const a=auth_(token);
  const name=String(c.name||'').trim(), subject=String(c.subject||'').trim(), html=String(c.html||'');
  if(!name||!subject||!html) throw new Error('Campaign name, subject and email content are required.');
  const obj={campaignId:id_(),tenantId:a.user.userId,name,subject,html,status:'Draft',sentCount:0,createdAt:now_(),sentAt:''};
  append_(SHEETS.CAMPAIGNS,obj); return obj;
}
function listCampaigns_(token){
  const a=auth_(token); return rows_(SHEETS.CAMPAIGNS).filter(x=>x.tenantId===a.user.userId).reverse();
}
function sendCampaign_(token,campaignId){
  const a=auth_(token), tid=a.user.userId;
  const c=rows_(SHEETS.CAMPAIGNS).find(x=>x.campaignId===campaignId && x.tenantId===tid);
  if(!c) throw new Error('Campaign not found.');
  if(c.status==='Sent') throw new Error('This campaign has already been sent.');
  const api=props_().getProperty('SENDGRID_API_KEY'), from=props_().getProperty('FROM_EMAIL');
  if(!api||!from) throw new Error('Email provider is not configured. Set SENDGRID_API_KEY and FROM_EMAIL.');
  const contacts=rows_(SHEETS.CONTACTS).filter(x=>x.tenantId===tid&&x.status==='active'&&!rows_(SHEETS.SUPPRESSIONS).some(s=>s.tenantId===tid&&email_(s.email)===email_(x.email)));
  if(!contacts.length) throw new Error('There are no active subscribers to receive this campaign.');
  // Send one recipient per request to avoid exposing recipient addresses.
  let sent=0, failed=0;
  contacts.forEach(contact=>{
    const unsub=ScriptApp.getService().getUrl()+'?action=unsubscribe&t='+encodeURIComponent(tid)+'&e='+encodeURIComponent(contact.email);
    const html=c.html+'<p style="font-size:12px;color:#777">You received this email because you subscribed to updates. <a href="'+unsub+'">Unsubscribe</a></p>';
    const payload={personalizations:[{to:[{email:contact.email}]}],from:{email:from},subject:c.subject,content:[{type:'text/html',value:html}]};
    try{
      const res=UrlFetchApp.fetch('https://api.sendgrid.com/v3/mail/send',{method:'post',contentType:'application/json',
        headers:{Authorization:'Bearer '+api},payload:JSON.stringify(payload),muteHttpExceptions:true});
      if(res.getResponseCode()>=200&&res.getResponseCode()<300){
        sent++; append_(SHEETS.EVENTS,{eventId:id_(),tenantId:tid,campaignId,email:contact.email,eventType:'sent',createdAt:now_()});
      } else failed++;
    }catch(e){failed++;}
  });
  updateCampaign_(c.campaignId,{status:sent?'Sent':'Failed',sentCount:sent,sentAt:now_()});
  return {sent,failed,total:contacts.length};
}
function updateCampaign_(campaignId,patch){
  const sh=sheet_(SHEETS.CAMPAIGNS), data=sh.getDataRange().getValues(), h=data[0], idx=h.indexOf('campaignId');
  for(let r=1;r<data.length;r++) if(data[r][idx]===campaignId){
    Object.keys(patch).forEach(k=>{const col=h.indexOf(k);if(col>=0)sh.getRange(r+1,col+1).setValue(patch[k]);}); return;
  }
}
function unsubscribePage_(tenantId,email){
  tenantId=String(tenantId||''); email=email_(email);
  if(!tenantId||!email) return HtmlService.createHtmlOutput('Invalid unsubscribe link.');
  append_(SHEETS.SUPPRESSIONS,{tenantId,email,reason:'unsubscribe',createdAt:now_()});
  const sh=sheet_(SHEETS.CONTACTS), data=sh.getDataRange().getValues(), h=data[0];
  const ti=h.indexOf('tenantId'), ei=h.indexOf('email'), si=h.indexOf('status');
  for(let r=1;r<data.length;r++) if(data[r][ti]===tenantId&&email_(data[r][ei])===email) sh.getRange(r+1,si+1).setValue('unsubscribed');
  return HtmlService.createHtmlOutput('<h2>You are unsubscribed</h2><p>You will no longer receive marketing emails from this list.</p>');
}
function adminOverview_(token){
  const a=auth_(token); if(a.user.role!=='admin') throw new Error('Administrator access required.');
  return {users:rows_(SHEETS.USERS).length,subscribers:rows_(SHEETS.CONTACTS).length,
    campaigns:rows_(SHEETS.CAMPAIGNS).length};
}
