const APP = {
  TITLE: 'Total Control Nigeria Limited',
  SHEETS: ['Users','Enquiries','Visits','Activity','Settings','Admins'],
  // Add the four approved administrator email addresses below before deployment.
  ADMIN_EMAILS: ['YOUR_EMAIL@example.com','ADMIN_TWO@example.com','ADMIN_THREE@example.com','ADMIN_FOUR@example.com']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP.TITLE)
    .addMetaTag('viewport','width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function setupSystem() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('DATABASE_ID');
  if (!id) {
    const ss = SpreadsheetApp.create('Total Control Nigeria Database');
    id = ss.getId();
    props.setProperty('DATABASE_ID', id);
  }
  const ss = SpreadsheetApp.openById(id);
  const headers = {
    Users:['id','name','email','passwordHash','createdAt','status'],
    Enquiries:['id','name','phone','email','service','message','createdAt','status'],
    Visits:['id','page','createdAt'],
    Activity:['id','event','detail','createdAt'],
    Settings:['key','value'],
    Admins:['email','passwordHash','salt','createdAt']
  };
  Object.keys(headers).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(headers[name]);
  });
  const adminSheet = ss.getSheetByName('Admins');
  const existing = adminSheet.getLastRow() > 1;
  if (!existing) {
    const password = Utilities.getUuid().replace(/-/g,'') + 'Aa!';
    const salt = Utilities.getUuid();
    const validEmails = APP.ADMIN_EMAILS.filter(e => e && !e.includes('YOUR_EMAIL') && !e.includes('ADMIN_TWO') && !e.includes('ADMIN_THREE') && !e.includes('ADMIN_FOUR'));
    if (!validEmails.length) {
      Logger.log('SETUP REQUIRED: Add your four administrator email addresses in APP.ADMIN_EMAILS, save, then run setupSystem again.');
    } else {
      validEmails.forEach(email => adminSheet.appendRow([email.toLowerCase(), hash_(password,salt), salt, new Date()]));
      props.setProperty('INITIAL_ADMIN_PASSWORD', password);
      Logger.log('INITIAL ADMIN PASSWORD (copy it now, then run clearInitialPasswordLog after securely saving it): ' + password);
    }
  }
  log_('system_setup','Database and application sheets verified.');
  return {ok:true,message:'Database ready. See Apps Script execution log for the one-time administrator password if initial admin accounts were created.',spreadsheetUrl:ss.getUrl()};
}

function clearInitialPasswordLog() {
  PropertiesService.getScriptProperties().deleteProperty('INITIAL_ADMIN_PASSWORD');
  Logger.log('Initial password property cleared. The password hash remains active for administrator sign-in.');
}

function db_() {
  const id = PropertiesService.getScriptProperties().getProperty('DATABASE_ID');
  if (!id) throw new Error('Database is not initialised. Run setupSystem once in Apps Script.');
  return SpreadsheetApp.openById(id);
}
function sheet_(name){const s=db_().getSheetByName(name);if(!s)throw new Error('Missing sheet: '+name);return s;}
function rows_(name){const s=sheet_(name),v=s.getDataRange().getValues();if(v.length<2)return [];const h=v.shift();return v.filter(r=>r.some(x=>x!=='')).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]);return o;});}
function id_(){return Utilities.getUuid();}
function iso_(){return new Date().toISOString();}
function hash_(value,salt){const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(salt)+'|'+String(value));return bytes.map(b=>(b+256).toString(16).slice(-2)).join('');}
function log_(event,detail){try{sheet_('Activity').appendRow([id_(),event,String(detail||''),iso_()]);}catch(e){}}
function clean_(v,max){return String(v==null?'':v).trim().slice(0,max||1000);}
function json_(o){return o;}
function getPublicSettings(){const a=rows_('Settings'),s={};a.forEach(x=>s[x.key]=x.value);return {ok:true,settings:s};}
function saveSettings(d){const admin=auth_(d.token);if(!admin.ok)return admin;const sh=sheet_('Settings'),old=rows_('Settings');['phone','email','address','whatsapp'].forEach(k=>{const row=old.findIndex(x=>x.key===k);if(row>=0)sh.getRange(row+2,2).setValue(clean_(d[k],250));else sh.appendRow([k,clean_(d[k],250)]);});log_('settings_updated',admin.email);return {ok:true,message:'Company settings saved.'};}
function submitEnquiry(d){
  const name=clean_(d.name,120),phone=clean_(d.phone,40),message=clean_(d.message,2500);
  if(!name||!phone||!message)return {ok:false,message:'Please complete your name, phone number and project details.'};
  sheet_('Enquiries').appendRow([id_(),name,phone,clean_(d.email,160),clean_(d.service,100),message,iso_(),'New']);
  log_('new_enquiry',name+' · '+phone);
  return {ok:true,message:'Enquiry received.'};
}
function customerRegister(d){
  const name=clean_(d.name,120),email=clean_(d.email,160).toLowerCase(),password=String(d.password||'');
  if(!name||!emailValid_(email)||password.length<8)return {ok:false,message:'Enter your name, a valid email and a password of at least 8 characters.'};
  if(rows_('Users').some(x=>String(x.email).toLowerCase()===email))return {ok:false,message:'An account with this email already exists.'};
  const salt=Utilities.getUuid();sheet_('Users').appendRow([id_(),name,email,hash_(password,salt)+'|'+salt,iso_(),'Active']);
  log_('customer_registered',email);return {ok:true,message:'Your account has been created. You can now sign in.'};
}
function customerLogin(d){
  const email=clean_(d.email,160).toLowerCase(),password=String(d.password||'');
  const u=rows_('Users').find(x=>String(x.email).toLowerCase()===email);
  if(!u||u.status!=='Active')return {ok:false,message:'Email or password is incorrect.'};
  const p=String(u.passwordHash).split('|');if(p.length!==2||hash_(password,p[1])!==p[0])return {ok:false,message:'Email or password is incorrect.'};
  log_('customer_login',email);return {ok:true,message:'Signed in successfully. Client account features can be expanded as the project grows.'};
}
function emailValid_(e){return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e);}
function adminLogin(d){
  const email=clean_(d.email,160).toLowerCase(),password=String(d.password||'');
  if(!emailValid_(email)||password.length<1)return {ok:false,message:'Enter your administrator email and password.'};
  const a=rows_('Admins').find(x=>String(x.email).toLowerCase()===email);
  if(!a||hash_(password,a.salt)!==a.passwordHash){log_('admin_login_failed',email);return {ok:false,message:'Email or password is incorrect.'};}
  const token=Utilities.getUuid()+Utilities.getUuid();
  CacheService.getScriptCache().put('admin_'+token,email,21600);
  log_('admin_login',email);return {ok:true,token:token,email:email};
}
function auth_(token){const email=CacheService.getScriptCache().get('admin_'+String(token||''));return email?{ok:true,email:email}:{ok:false,message:'Your administrator session has expired. Please sign in again.'};}
function adminLogout(d){CacheService.getScriptCache().remove('admin_'+String(d.token||''));return {ok:true};}
function getDashboard(d){
  const a=auth_(d.token);if(!a.ok)return a;
  const enquiries=rows_('Enquiries').reverse(),customers=rows_('Users').reverse(),activity=rows_('Activity').reverse();
  const settings={};rows_('Settings').forEach(x=>settings[x.key]=x.value);
  return {ok:true,stats:{enquiries:enquiries.length,customers:customers.length,visits:sheet_('Visits').getLastRow()-1},enquiries:enquiries.slice(0,100),customers:customers.slice(0,100).map(x=>({name:x.name,email:x.email,createdAt:x.createdAt,status:x.status})),activity:activity.slice(0,100),settings:settings};
}
function recordVisit(d){sheet_('Visits').appendRow([id_(),clean_(d.page,250),iso_()]);return {ok:true};}
function changeAdminPassword(d){
  const a=auth_(d.token);if(!a.ok)return a;
  const current=String(d.currentPassword||''),next=String(d.newPassword||'');
  if(next.length<12)return {ok:false,message:'Use at least 12 characters for the new password.'};
  const sh=sheet_('Admins'),data=sh.getDataRange().getValues();
  for(let i=1;i<data.length;i++){if(String(data[i][0]).toLowerCase()===a.email){if(hash_(current,data[i][2])!==data[i][1])return {ok:false,message:'Current password is incorrect.'};const salt=Utilities.getUuid();sh.getRange(i+1,2).setValue(hash_(next,salt));sh.getRange(i+1,3).setValue(salt);log_('admin_password_changed',a.email);return {ok:true,message:'Administrator password changed.'};}}
  return {ok:false,message:'Administrator account not found.'};
}