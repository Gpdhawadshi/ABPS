/**
 * ABPS – Google Apps Script (Code.gs)
 * प्रथम एकदा setup() फंक्शन Run करा (परवानगी द्या).
 *
 * ===== फाइल १: मास्टर फाइल (ही Sheet, जिच्याशी हा Script जोडलेला आहे) – संदर्भ यादी =====
 *   Workers  : तुमची मजूर यादी – १ मजूर = १ ओळ (१५,००० मजूर असले तरी चालेल; गाव फक्त एक स्तंभ आहे).
 *              A जिल्हा | B तालुका | C ग्रामपंचायत (English) | D ग्रामपंचायत (मराठी) | E गाव |
 *              F जॉबकार्ड क्रमांक (पूर्ण, उदा. MH-11-001-002-001/125) | G अर्जदार क्रमांक | H नाव (मराठी) | I नाव (English)
 *              ॲप ही शीट कधीही बदलत नाही (फक्त वाचते).
 *   GP_List  : ड्रॉपडाउनसाठी ठिकाणांची यादी (जिल्हा, तालुका, GP, गाव). स्वतः भरू नका –
 *              Workers भरल्यावर buildGpList() Run करा, ती आपोआप बनते.
 *   Banks    : A=बँकेचा प्रकार (Commercial Bank / Co-operative Bank / Post Office), B=बँकेचे नाव
 *   Users    : कर्मचारी ॲपमध्ये स्वतः Username/PIN/मोबाईल/गाव निवडून खाते बनवतात (नोंदणीला कोड लागत नाही); Admin करायचे असेल तर Role मध्ये admin लिहा.
 *              स्तंभ H = मोबाईल, I-L = जिल्हा/तालुका/ग्रामपंचायत/गाव. कर्मचारी फक्त त्याच्या गावाचा डेटा पाहतो/भरतो; Admin ला सर्व दिसते.
 *              कर्मचाऱ्याचे गाव बदलायचे असेल तर I-L स्तंभ रिकामे करा (किंवा ॲपमधून "गाव पुन्हा निवडायला लावा") – पुढच्या लॉगिनला तो नवीन गाव निवडतो.
 *   Settings : (आता वापरली जात नाही – नोंदणीला कोड लागत नाही.)
 *
 * ===== फाइल २: डेटा फाइल (ॲपने भरलेला सर्व डेटा) – setup() आपोआप बनवते, लिंक Logs मध्ये दिसते =====
 *   Aadhaar Data, Bank Data, Mobile Data, Log
 *   (Aadhaar/Bank मधील शेवटचे लपवलेले "(helper)" स्तंभ Excel मध्ये येत नाहीत.)
 *   आधीची फाइल वापरायची असेल तर तिचा ID खाली DATA_FILE_ID मध्ये लिहा.
 *
 * एकच नोंद = Panchayat + Village + Family ID + Applicant No.
 * चुकीची नोंद दुरुस्त करण्याचा अधिकार: ती नोंद करणारा व्यक्ती + admin.
 */
const DATA_FILE_ID = '';   // ऐच्छिक: वेगळ्या डेटा फाइलचा ID. रिकामा = setup() नवीन फाइल बनवते व लक्षात ठेवते.
const DATA_TABS = ['Aadhaar Data','Bank Data','Mobile Data','Log','Edit History'];
const VER = '2026-12-16-a';   // ॲपच्या Excel टॅबमध्ये दिसते – नवीन Code.gs Deploy झाली का ते तपासण्यासाठी
const GH = ['Jilha','Taluka','GP_English','GP_Marathi','Village'];
const BKH = ['Bank Type','Bank Name'];
const UH = ['Username','PIN','Name','Role','PIN Source','Recovery Question','Recovery Answer (hash)','Mobile No','Jilha','Taluka','GP_English','Village'];
// PIN Source: self = कर्मचाऱ्याने स्वतः ठेवलेला PIN (तोच PIN विसरल्यास स्वतः बदलू शकतो); admin/रिकामे = Admin ने दिलेला PIN (फक्त Admin बदलू शकतो).
const RQ_ = ['आईचे नाव','जन्मगावाचे नाव','पहिल्या शाळेचे नाव','सर्वात जवळच्या मित्राचे नाव','आवडत्या ठिकाणाचे नाव'];
const AH = ['Panchayat','Village','Family ID','Applicant No','Name','Aadhaar No','Name as per Aadhaar','Mobile No',
            'Entered By (helper)','Jilha (helper)','Taluka (helper)','Job Card (helper)','Edited (helper)','Updated (helper)'];
const BH = ['Panchayat','Family ID','Applicant No','Name','Bank','IFSC','Account No','Account Holder Name','Mobile No','Village (helper)','Edited (helper)','Job Card (helper)','Updated (helper)'];
const WH = ['Jilha','Taluka','GP_English','GP_Marathi','Village','Job Card No','Applicant No','Name (Marathi)','Name (English)'];
const MH = ['Jilha','Taluka','GP_English','GP_Marathi','Village','Job Card No','Applicant No','Name','Mobile No','Updated By','Updated On'];
const HH = ['Time','By','Reason','Panchayat','Village','Family ID','Applicant No','Name','Aadhaar No','Name as per Aadhaar','Mobile No','Bank','IFSC','Account No','Account Holder Name','Job Card (helper)'];
const LH = ['Time','User','Action','Panchayat','Village','Family ID','Applicant No','Name','Details'];

const s_ = x => String(x == null ? '' : x).trim();
const n_ = x => s_(x).toLowerCase();
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

let _dss = null;
function dataSS_(){
  if(_dss) return _dss;
  const props = PropertiesService.getScriptProperties();
  let id = DATA_FILE_ID || props.getProperty('DATA_SS_ID');
  if(!id){ const f = SpreadsheetApp.create('ABPS Data (app-entered)'); id = f.getId(); props.setProperty('DATA_SS_ID', id); }
  _dss = SpreadsheetApp.openById(id);
  return _dss;
}

function sh_(name, head){
  const ss = DATA_TABS.indexOf(name) > -1 ? dataSS_() : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if(!sh){
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,head.length).setFontWeight('bold').setBackground('#d9ead3');
    if(name === 'Users') sh.getRange('B:B').setNumberFormat('@');
    if(name === 'Workers'){ sh.getRange('F:G').setNumberFormat('@'); }
    if(name === 'Mobile Data'){ sh.getRange('F:G').setNumberFormat('@'); sh.getRange('I:I').setNumberFormat('@'); }
  }
  const cache = CacheService.getScriptCache();
  if(cache.get('mig5_' + name)) return sh;
  if(name === 'Aadhaar Data'){
    for(let c = 8; c <= 14; c++) if(s_(sh.getRange(1,c).getValue()) === '') sh.getRange(1,c).setValue(head[c-1]).setFontWeight('bold');
    [9, 10, 11, 12, 13, 14].forEach(c => { if(!sh.isColumnHiddenByUser(c)) sh.hideColumns(c); });
  }
  if(name === 'Users'){
    for(let c = 5; c <= 12; c++) if(s_(sh.getRange(1,c).getValue()) === '') sh.getRange(1,c).setValue(head[c-1]).setFontWeight('bold').setBackground('#d9ead3');
    sh.getRange('B:B').setNumberFormat('@'); sh.getRange('G:H').setNumberFormat('@');
  }
  if(name === 'Bank Data'){
    if(s_(sh.getRange(1,10).getValue()) !== 'Village (helper)'){
      if(s_(sh.getRange(1,9).getValue()) === 'Village (helper)'){ sh.insertColumnBefore(9); sh.showColumns(9); }
      sh.getRange(1,9).setValue('Mobile No').setFontWeight('bold');
      sh.getRange(1,10).setValue('Village (helper)').setFontWeight('bold');
    }
    if(s_(sh.getRange(1,11).getValue()) === '') sh.getRange(1,11).setValue('Edited (helper)').setFontWeight('bold');
    if(s_(sh.getRange(1,12).getValue()) === '') sh.getRange(1,12).setValue('Job Card (helper)').setFontWeight('bold');
    if(s_(sh.getRange(1,13).getValue()) === '') sh.getRange(1,13).setValue('Updated (helper)').setFontWeight('bold');
    [10, 11, 12, 13].forEach(c => { if(!sh.isColumnHiddenByUser(c)) sh.hideColumns(c); });
  }
  cache.put('mig5_' + name, '1', 21600);
  return sh;
}

function setup(){
  CacheService.getScriptCache().removeAll(['mig5_Aadhaar Data','mig5_Bank Data','mig5_Users']);
  sh_('Aadhaar Data', AH); sh_('Bank Data', BH); sh_('Mobile Data', MH); sh_('Log', LH); sh_('Edit History', HH);
  const d = dataSS_(), s1 = d.getSheetByName('Sheet1');
  if(s1 && d.getSheets().length > 1) d.deleteSheet(s1);
  Logger.log('डेटा फाइल (ॲपने भरलेला डेटा): ' + d.getUrl());
  const g = sh_('GP_List', GH);
  if(g.getLastRow() < 2) g.appendRow(['Satara','Satara','Sample GP','नमुना ग्रामपंचायत','Sample Village']);
  const u = sh_('Users', UH);
  if(u.getLastRow() < 2) u.appendRow(['admin','CHANGE-ME-9156','Admin','admin']);   // हा PIN बदला (किंवा नवीन admin ॲपमध्ये बनवून Role admin करा)
  const w = sh_('Workers', WH);
  if(w.getLastRow() < 2) w.appendRow(['Satara','Satara','Sample GP','नमुना ग्रामपंचायत','Sample Village','MH-11-001-002-001/1','1','सीता पाटील','Sita Patil']);
  const b = sh_('Banks', BKH);
  if(b.getLastRow() < 2){
    [['Commercial Bank','State Bank of India'],['Commercial Bank','Bank of Maharashtra'],['Commercial Bank','Bank of India'],
     ['Commercial Bank','Union Bank of India'],['Commercial Bank','Canara Bank'],['Commercial Bank','Bank of Baroda'],
     ['Commercial Bank','HDFC Bank'],['Commercial Bank','ICICI Bank'],['Commercial Bank','Axis Bank'],
     ['Co-operative Bank','Satara District Central Co-operative Bank'],
     ['Post Office','India Post Payments Bank'],['Post Office','Post Office Savings Bank']
    ].forEach(r => b.appendRow(r));
  }
}

function users_(){
  const m = {};
  sh_('Users', UH).getDataRange().getValues().slice(1).forEach((r, i) => {
    if(s_(r[0])) m[n_(r[0])] = {u:s_(r[0]), p:s_(r[1]), name:s_(r[2]) || s_(r[0]), role:n_(r[3]) === 'admin' ? 'admin' : 'user',
      src:n_(r[4]) === 'self' ? 'self' : 'admin', rq:s_(r[5]), ra:s_(r[6]), mob:s_(r[7]),
      loc:s_(r[11]) ? {j:s_(r[8]), t:s_(r[9]), g:s_(r[10]), v:s_(r[11])} : null, row:i + 2};
  });
  return m;
}

// ===== PIN / रिकव्हरी =====
const pinErr_ = p => !/^\d{4,6}$/.test(p) ? 'badpin' : ((/^(\d)\1+$/.test(p) || ['1234','12345','123456','4321','654321','2580'].indexOf(p) > -1) ? 'weak' : '');
const normAns_ = a => s_(a).toLowerCase().replace(/[\u200c\u200d\s.,\-_'"]/g, '');
function ansHash_(u, a){
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'abps|' + n_(u) + '|' + normAns_(a), Utilities.Charset.UTF_8);
  return b.map(x => ('0' + (x & 0xff).toString(16)).slice(-2)).join('');
}
function userUpdate_(usr, f){
  const sh = sh_('Users', UH);
  if(f.p !== undefined) sh.getRange(usr.row, 2).setNumberFormat('@').setValue(f.p);
  if(f.src !== undefined) sh.getRange(usr.row, 5).setValue(f.src);
  if(f.rq !== undefined) sh.getRange(usr.row, 6).setValue(f.rq);
  if(f.ra !== undefined) sh.getRange(usr.row, 7).setNumberFormat('@').setValue(f.ra);
  if(f.mob !== undefined) sh.getRange(usr.row, 8).setNumberFormat('@').setValue(f.mob);
  if(f.loc !== undefined) sh.getRange(usr.row, 9, 1, 4).setNumberFormat('@').setValues([[f.loc ? f.loc.j : '', f.loc ? f.loc.t : '', f.loc ? f.loc.g : '', f.loc ? f.loc.v : '']]);
}
// PIN विसरल्यावर: फक्त स्वतः PIN ठेवलेल्या व रिकव्हरी उत्तर सेट असलेल्या खात्यांसाठी. Admin ने दिलेल्या PIN साठी हा पर्याय नाही.
function resetinfo_(d){
  const usr = users_()[n_(d.u)];
  if(!usr) return {ok:false, error:'notfound'};
  if(usr.src !== 'self') return {ok:false, error:'admin'};
  if(!usr.rq || !usr.ra) return {ok:false, error:'norecovery'};
  return {ok:true, q:usr.rq, needMob:!!usr.mob};
}
function resetpin_(d){
  const cache = CacheService.getScriptCache(), fk = 'rfail_' + n_(d.u);
  if(+cache.get(fk) >= 5) return {ok:false, error:'locked'};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const usr = users_()[n_(d.u)];
    if(!usr) return {ok:false, error:'notfound'};
    if(usr.src !== 'self') return {ok:false, error:'admin'};
    if(!usr.rq || !usr.ra) return {ok:false, error:'norecovery'};
    const pe = pinErr_(s_(d.np)); if(pe) return {ok:false, error:pe === 'badpin' ? 'badpin' : 'weak'};
    if(usr.mob && s_(d.mob) !== usr.mob){ cache.put(fk, String((+cache.get(fk) || 0) + 1), 900); return {ok:false, error:'badmob'}; }
    if(ansHash_(usr.u, d.ra) !== usr.ra){ cache.put(fk, String((+cache.get(fk) || 0) + 1), 900); return {ok:false, error:'wrong'}; }
    userUpdate_(usr, {p:s_(d.np)});
    cache.remove(fk); cache.remove('fail_' + n_(d.u));
    return {ok:true};
  } finally { lock.releaseLock(); }
}
// माझे खाते: स्वतःचा नवीन PIN + रिकव्हरी प्रश्न/उत्तर. (PIN बदलल्यामुळे तो "स्वतःचा PIN" मानला जातो.)
function account_(d, usr){
  const np = s_(d.np), pe = pinErr_(np);
  if(pe) return {ok:false, error:pe === 'badpin' ? 'badpin' : 'weak'};
  if(np === usr.p) return {ok:false, error:'same'};
  if(RQ_.indexOf(s_(d.rq)) < 0) return {ok:false, error:'badrq'};
  if(normAns_(d.ra).length < 2) return {ok:false, error:'badans'};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{ userUpdate_(usr, {p:np, src:'self', rq:s_(d.rq), ra:ansHash_(usr.u, d.ra)}); return {ok:true}; }
  finally { lock.releaseLock(); }
}
// Admin: कर्मचाऱ्याला नवीन PIN देणे – तो PIN "Admin ने दिलेला" मानला जातो (त्याला स्वतः PIN-विसरला पर्याय मिळत नाही)
function adminsetpin_(d, me, users){
  if(me.role !== 'admin') return {ok:false, error:'forbidden'};
  const t = users[n_(d.user)]; if(!t) return {ok:false, error:'notfound'};
  const pe = pinErr_(s_(d.np)); if(pe) return {ok:false, error:pe === 'badpin' ? 'badpin' : 'weak'};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{ userUpdate_(t, {p:s_(d.np), src:'admin'}); CacheService.getScriptCache().remove('fail_' + n_(d.user)); return {ok:true, u:t.u}; }
  finally { lock.releaseLock(); }
}
function userslist_(me, users){
  if(me.role !== 'admin') return {ok:false, error:'forbidden'};
  return {ok:true, users:Object.keys(users).map(k => ({u:users[k].u, name:users[k].name, role:users[k].role, src:users[k].src, rec:!!(users[k].rq && users[k].ra), mob:users[k].mob, loc:users[k].loc}))};
}

// ===== कर्मचाऱ्याचे गाव (प्रत्येक कर्मचारी = एक गाव) =====
// GP_List मधून अचूक (जिल्हा, तालुका, ग्रामपंचायत, गाव) शोधतो – साठवताना GP_List मधील नेमके स्पेलिंग वापरतो.
function findLoc_(j, t, g, v){
  const row = sh_('GP_List', GH).getDataRange().getValues().slice(1).find(r => n_(r[0]) === n_(j) && n_(r[1]) === n_(t) && n_(r[2]) === n_(g) && n_(r[4]) === n_(v));
  return row ? {j:s_(row[0]), t:s_(row[1]), g:s_(row[2]), gm:s_(row[3]), v:s_(row[4])} : null;
}
const locOut_ = l => l ? {j:l.j, t:l.t, g:l.g, gm:s_(l.gm) || gpMr_(l.j, l.t, l.g), v:l.v} : null;
function gpMr_(j, t, g){
  const row = sh_('GP_List', GH).getDataRange().getValues().slice(1).find(r => n_(r[0]) === n_(j) && n_(r[1]) === n_(t) && n_(r[2]) === n_(g) && s_(r[3]));
  return row ? s_(row[3]) : '';
}
// Admin = सर्वत्र परवानगी. कर्मचारी = फक्त स्वतःच्या गावात (ग्रामपंचायत + गाव जुळले पाहिजे).
const inLoc_ = (me, gpE, vil) => me.role === 'admin' || !!(me.loc && n_(gpE) === n_(me.loc.g) && n_(vil) === n_(me.loc.v));
const WRONGVIL_ = me => ({ok:false, status:'wrongvillage', error: me.loc ? 'तुम्हाला फक्त तुमच्या गावाची (' + me.loc.v + ') नोंद करता येते' : 'तुमचे गाव निवडलेले नाही – पुन्हा लॉगिन करून गाव निवडा'});

// जुन्या कर्मचाऱ्यांसाठी (मोबाईल/गाव नसलेल्या): फक्त रिकाम्या गोष्टी भरता येतात. गाव एकदा ठरल्यावर फक्त Admin बदलू शकतात.
function profile_(d, usr){
  if(usr.role === 'admin') return {ok:true, mob:usr.mob, loc:locOut_(usr.loc)};
  const f = {};
  if(!usr.mob){
    if(!/^[6-9]\d{9}$/.test(s_(d.mob))) return {ok:false, error:'badmob'};
    f.mob = s_(d.mob);
  }
  if(!usr.loc){
    const l = findLoc_(d.j, d.t, d.g, d.v);
    if(!l) return {ok:false, error:'badloc'};
    f.loc = l;
  }
  if(Object.keys(f).length){
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try{ userUpdate_(usr, f); } finally { lock.releaseLock(); }
  }
  return {ok:true, mob:f.mob || usr.mob, loc:locOut_(f.loc || usr.loc)};
}
// Admin: कर्मचाऱ्याचे गाव काढून टाकतो – त्याला पुढच्या लॉगिनला पुन्हा गाव निवडावे लागते.
function adminclearloc_(d, me, users){
  if(me.role !== 'admin') return {ok:false, error:'forbidden'};
  const t = users[n_(d.user)]; if(!t) return {ok:false, error:'notfound'};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{ userUpdate_(t, {loc:null}); return {ok:true, u:t.u}; } finally { lock.releaseLock(); }
}

// फक्त GP/बँकेची यादी सार्वजनिक (संवेदनशील माहिती नाही)
function doGet(e){
  try{ return doGet_(e); } catch(err){ return out_({gp:[], banks:[], error:'सर्व्हर त्रुटी: ' + err}); }
}
function doGet_(e){
  const gp = sh_('GP_List', GH).getDataRange().getValues().slice(1).filter(r => r[0] && r[2])
    .map(r => ({j:s_(r[0]), t:s_(r[1]), e:s_(r[2]), m:s_(r[3]), v:s_(r[4])}));
  const bk = sh_('Banks', BKH).getDataRange().getValues().slice(1).filter(r => r[0] && r[1])
    .map(r => ({t:s_(r[0]), n:s_(r[1])}));
  return out_({gp:gp, banks:bk});
}

// ===== एकच नोंद = ग्रामपंचायत + जॉबकार्ड (Family ID) + अर्जदार क्रमांक. गाव/नाव/इतर स्तंभ पाहिले जात नाहीत. =====
// जॉबकार्डचा पहिला भाग (MH-11-001-051-001) दोन्हीकडे लिहिलेला असेल तर तोही जुळावा लागतो (दोन वेगळ्या गावांतील एकसारखे Family ID वेगळे राहतात).
const baseOk_ = (a, b) => !s_(a) || !s_(b) || n_(a) === n_(b);
const findA_ = (av, gp, base, fam, ap, skip, only) => { for(let i = 1; i < av.length; i++){ const r = av[i];
  if(i !== skip && (!only || only.has(i)) && n_(r[0]) === n_(gp) && n_(r[2]) === n_(fam) && n_(r[3]) === n_(ap) && baseOk_(r[11], base)) return i; } return -1; };
const findB_ = (bv, gpM, vil, base, fam, ap, skip, only) => { for(let i = 1; i < bv.length; i++){ const r = bv[i];
  if(i === skip || (only && !only.has(i)) || n_(r[1]) !== n_(fam) || n_(r[2]) !== n_(ap) || !baseOk_(r[11], base)) continue;
  if((s_(gpM) && n_(r[0]) === n_(gpM)) || (s_(vil) && n_(r[9]) === n_(vil))) return i; } return -1; };
const nowTs_ = () => Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');
const rowA_ = (d, owner, edited, ts) => [d.gpE, d.village, d.family, d.applicant, d.name, d.aadhaar, d.aadhaarName, d.mobile || '', owner, d.jilha, d.taluka, d.jobcard || '', edited ? 'Edited' : '', ts || ''];
const rowB_ = (d, edited, ts) => [d.gpM, d.family, d.applicant, d.name, d.bank, d.ifsc, d.account, d.accountName, d.mobile || '', d.village, edited ? 'Edited' : '', d.jobcard || '', ts || ''];

// ===== दुबार नोंदींचे दोन नियम (क्रमाने) =====
// नियम १: एकच ग्रामपंचायत + जॉबकार्ड + अर्जदार क्रमांक  → एकच नोंद.
// नियम २: एकच ग्रामपंचायत + जॉबकार्ड + तेच पूर्ण नाव (उदा. "Parshuram Namdev Pawar"), पण अर्जदार क्रमांक वेगळे → ती एकच व्यक्ती मानतो (चुकीचा अर्जदार क्र. टाकलेला).
// दोन्ही नियमांत "सर्वात शेवटी केलेला बदल" ग्राह्य: जिची Updated वेळ सर्वात नंतरची (वेळ नसलेल्या जुन्या ओळींत: "Edited" असलेली, नाहीतर शेवटची ओळ). बाकी ओळी वगळल्या जातात (Excel/यादी/PDF/अहवालात येत नाहीत) आणि "दुबार नोंदी काढा" ने कायमच्या काढता येतात.
// फक्त एकच शब्द असलेली/खूप छोटी नावे नियम २ मध्ये धरली जात नाहीत (दोन वेगळ्या व्यक्ती एकत्र होऊ नयेत म्हणून).
const nameKey_ = x => { const t = s_(x); if(t.indexOf(' ') < 1) return ''; const k = t.toLowerCase().replace(/[\u200c\u200d]/g, '').replace(/[^a-z\u0900-\u097f]/g, ''); return k.length >= 8 ? k : ''; };
const splitBase_ = (idxs, baseOf) => {
  const bases = [...new Set(idxs.map(i => n_(baseOf(i))).filter(Boolean))];
  return bases.length > 1 ? bases.map(b => idxs.filter(i => n_(baseOf(i)) === b || (!n_(baseOf(i)) && b === bases[bases.length - 1]))) : [idxs];
};
const bestOf_ = (idxs, rk) => idxs.reduce((b, i) => rk(i) > rk(b) ? i : b, idxs[0]);
function finishClusters_(win1, dups, nameGroupKey, base, rk){
  const keep = new Set(), g2 = new Map();
  win1.forEach(i => { const k = nameGroupKey(i); if(!k){ keep.add(i); return; } if(!g2.has(k)) g2.set(k, []); g2.get(k).push(i); });
  const fin = new Map();
  g2.forEach(idxs => splitBase_(idxs, base).forEach(c => { const b = bestOf_(c, rk); keep.add(b); c.forEach(i => { if(i !== b){ dups.push({i:i, keeper:b, why:'name'}); fin.set(i, b); } }); }));
  dups.forEach(d => { if(fin.has(d.keeper)) d.keeper = fin.get(d.keeper); });
  return {keep:keep, dups:dups};
}
function clusterA_(av){
  const rk = i => s_(av[i][13]) + '|' + (n_(av[i][12]) === 'edited' ? '1' : '0') + '|' + String(i).padStart(8, '0');
  const base = i => av[i][11], g1 = new Map(), dups = [], win1 = [];
  for(let i = 1; i < av.length; i++){ const r = av[i];
    if(!s_(r[0]) && !s_(r[2]) && !s_(r[4])) continue;
    const k = [r[0], r[2], r[3]].map(n_).join('|');
    if(!g1.has(k)) g1.set(k, []); g1.get(k).push(i);
  }
  g1.forEach(idxs => splitBase_(idxs, base).forEach(c => { const b = bestOf_(c, rk); win1.push(b); c.forEach(i => { if(i !== b) dups.push({i:i, keeper:b, why:'applicant'}); }); }));
  return finishClusters_(win1, dups, i => { const nk = nameKey_(av[i][4]); return nk ? [av[i][0], av[i][2], nk].map(n_).join('|') : ''; }, base, rk);
}
function clusterB_(bv){
  const rk = i => s_(bv[i][12]) + '|' + (n_(bv[i][10]) === 'edited' ? '1' : '0') + '|' + String(i).padStart(8, '0');
  const base = i => bv[i][11], groups = new Map(), dups = [], win1 = [], vmap = new Map(), pend = [];
  const vk = r => 'V|' + [r[9], r[1], r[2]].map(n_).join('|');
  for(let i = 1; i < bv.length; i++){ const r = bv[i];
    if(!s_(r[0]) && !s_(r[1]) && !s_(r[3])) continue;
    if(s_(r[0])){
      const k = 'G|' + [r[0], r[1], r[2]].map(n_).join('|');
      if(!groups.has(k)) groups.set(k, []); groups.get(k).push(i);
      if(s_(r[9]) && !vmap.has(vk(r))) vmap.set(vk(r), k);
    } else pend.push(i);
  }
  pend.forEach(i => { const r = bv[i], k = (s_(r[9]) && vmap.get(vk(r))) || vk(r);
    if(!groups.has(k)) groups.set(k, []); groups.get(k).push(i); });
  groups.forEach(idxs => splitBase_(idxs, base).forEach(c => { const b = bestOf_(c, rk); win1.push(b); c.forEach(i => { if(i !== b) dups.push({i:i, keeper:b, why:'applicant'}); }); }));
  return finishClusters_(win1, dups, i => { const r = bv[i], nk = nameKey_(r[3]); return nk ? [s_(r[0]) ? 'G|' + n_(r[0]) : 'V|' + n_(r[9]), r[1], nk].map(n_).join('|') : ''; }, base, rk);
}
// Bank ओळ शोधण्यासाठी (दुबार असले तरी योग्य/नवीन ओळ): बँक = f(मराठी GP, गाव, Family ID, अर्जदार)
function bankIdx_(bv){
  const g = new Map(), v = new Map();
  const add = (m, k, r) => { if(!m.has(k)) m.set(k, []); m.get(k).push(r); };
  clusterB_(bv).keep.forEach(i => { const r = bv[i];
    if(s_(r[0])) add(g, [r[0], r[1], r[2]].map(n_).join('|'), r);
    if(s_(r[9])) add(v, [r[9], r[1], r[2]].map(n_).join('|'), r); });
  const pick = (arr, base) => arr && (arr.find(r => s_(base) && n_(r[11]) === n_(base)) || arr.find(r => baseOk_(r[11], base)));
  return (gpM, vil, base, fam, ap) => pick(g.get([gpM, fam, ap].map(n_).join('|')), base) || pick(v.get([vil, fam, ap].map(n_).join('|')), base) || [];
}
// जुनी (बदलण्यापूर्वीची) माहिती "Edit History" शीटमध्ये सुरक्षित ठेवतो
function histRow_(me, reason, oa, ob){
  const a = oa || [], b = ob || [], t = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm');
  return [t, me.u, reason, a[0] || '', a[1] || '', a[2] || b[1] || '', a[3] || b[2] || '', a[4] || b[3] || '', a[5] || '', a[6] || '', a[7] || b[8] || '',
    b[4] || '', b[5] || '', b[6] || '', b[7] || '', a[11] || b[11] || ''].map(String);
}
function histAdd_(rows){
  if(!rows.length) return;
  const sh = sh_('Edit History', HH);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, HH.length).setNumberFormat('@').setValues(rows);
}

function put_(sh, idx, row){
  const r = idx >= 0 ? idx + 1 : sh.getLastRow() + 1;
  sh.getRange(r,1,1,row.length).setNumberFormat('@').setValues([row.map(String)]);
}
function log_(me, action, d, details){
  sh_('Log', LH).appendRow([new Date(), me.u, action, d.gpE, d.village, d.family, d.applicant, d.name, details || '']);
}
const nameOf_ = (users, key) => (users[n_(key)] || {}).name || key;

function doPost(e){
  try{ return doPost_(e); } catch(err){ return out_({ok:false, error:'सर्व्हर त्रुटी: ' + err}); }
}
function doPost_(e){
  let d;
  try{ d = JSON.parse(e.postData.contents); } catch(x){ return out_({ok:false, error:'bad request'}); }
  if(d.action === 'register') return out_(register_(d));
  if(d.action === 'resetinfo') return out_(resetinfo_(d));
  if(d.action === 'resetpin') return out_(resetpin_(d));
  const users = users_(), key = n_(d.u), cache = CacheService.getScriptCache(), fk = 'fail_' + key;
  if(+cache.get(fk) >= 8) return out_({ok:false, error:'locked'});
  const usr = users[key];
  if(!usr || usr.p !== s_(d.p)){ cache.put(fk, String((+cache.get(fk) || 0) + 1), 600); return out_({ok:false, error:'auth', reset:d.action === 'login' && !!(usr && usr.src === 'self' && usr.rq && usr.ra)}); }
  cache.remove(fk);
  const me = {key:key, u:usr.u, name:usr.name, role:usr.role, mob:usr.mob, loc:usr.loc};
  const adminUsers = me.role === 'admin' ? Object.keys(users).map(k => ({u:users[k].u, name:users[k].name})) : [];

  if(d.action === 'login'){
    let mig = null; if(me.role === 'admin'){ try{ mig = migrateLegacy_(); }catch(e){} try{ restoreLog_(false); }catch(e){} }
    return out_({ok:true, u:me.u, name:me.name, role:me.role, users:adminUsers, ver:VER, migrated:mig, src:usr.src, rec:!!(usr.rq && usr.ra), mob:usr.mob, loc:locOut_(usr.loc)});
  }
  if(d.action === 'account') return out_(account_(d, usr));
  if(d.action === 'profile') return out_(profile_(d, usr));
  if(d.action === 'adminclearloc') return out_(adminclearloc_(d, me, users));
  if(d.action === 'adminsetpin') return out_(adminsetpin_(d, me, users));
  if(d.action === 'users') return out_(userslist_(me, users));
  if(d.action === 'diag') return out_(diag_(me));
  if(d.action === 'dedupe') return out_(dedupe_(d, me));
  if(d.action === 'migrate'){ if(me.role !== 'admin') return out_({ok:false, error:'forbidden'}); return out_({ok:true, migrated:migrateLegacy_()}); }
  if(d.action === 'list') return out_({ok:true, entries:list_(d, me, users), users:adminUsers});
  if(d.action === 'export'){
    let mig = null; if(me.role === 'admin'){ try{ mig = migrateLegacy_(); }catch(e){} }   // जुन्या मास्टर टॅबमधील नोंदी (असतील तर) आधी एकत्र
    const r = export_(d, me); r.migrated = mig; return out_(r);
  }
  if(d.action === 'workers') return out_(workers_(d, me));
  if(d.action === 'myvillages') return out_(myvillages_(d, me));
  if(d.action === 'mypdf') return out_(mypdf_(d, me, users));
  if(d.action === 'report') return out_(report_(d, me, users));
  if(d.action === 'myedits') return out_(myedits_(d, me, users));
  if(d.action === 'mymobiles') return out_(mymobiles_(d, me, users));

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try{
    if(d.action === 'setmobile') return out_(setmobile_(d, me));
    if(d.action === 'update') return out_(update_(d, me, users));
    return out_(save_(d, me, users));
  } catch(err){
    return out_({ok:false, error:String(err)});
  } finally { lock.releaseLock(); }
}

// नवीन नोंद. तोच अर्जदार (ग्रामपंचायत + जॉबकार्ड + अर्जदार क्र.) आधी नोंदवलेला असेल तर काहीही लिहिले जात नाही – "आधीच नोंदवलेला" असा संदेश जातो.
// माहिती बदलायची असेल तर "दुरुस्ती" टॅब वापरायचा (तिथे जुनी ओळ बदलली जाते, नवी ओळ बनत नाही).
function save_(d, me, users){
  if(!inLoc_(me, d.gpE, d.village)) return WRONGVIL_(me);
  const A = sh_('Aadhaar Data', AH), B = sh_('Bank Data', BH);
  const av = A.getDataRange().getDisplayValues(), bv = B.getDataRange().getDisplayValues();
  const keepA = clusterA_(av).keep;
  const ai = findA_(av, d.gpE, d.jobcard, d.family, d.applicant, 0, keepA);      // फक्त ग्राह्य (वगळल्या न गेलेल्या) ओळी तपासतो
  if(ai >= 0){
    const r = av[ai], own = s_(r[8]);
    const mine = me.role === 'admin' || (own && n_(own) === me.key);
    return {ok:false, status:mine ? 'exists' : 'locked', by:own ? nameOf_(users, own) : 'Admin', name:s_(r[4]), village:s_(r[1]),
      family:s_(r[2]), applicant:s_(r[3]), edited:n_(r[12]) === 'edited'};
  }
  const bi = findB_(bv, d.gpM, d.village, d.jobcard, d.family, d.applicant, 0, clusterB_(bv).keep);   // Aadhaar शिवाय उरलेली Bank ओळ असेल तर तीच भरतो (दुबार होत नाही)
  // त्याच जॉबकार्डवर तेच नाव, पण वेगळा अर्जदार क्र. असलेल्या जुन्या नोंदी – आता ही नवी नोंद ग्राह्य (जुन्या वगळल्या जातात)
  const nk = nameKey_(d.name), sup = [];
  if(nk) for(const i of keepA){ const r = av[i];
    if(n_(r[0]) === n_(d.gpE) && n_(r[2]) === n_(d.family) && baseOk_(r[11], d.jobcard) && nameKey_(r[4]) === nk && n_(r[3]) !== n_(d.applicant)) sup.push({applicant:s_(r[3]), name:s_(r[4])});
  }
  const ts = nowTs_();
  put_(A, -1, rowA_(d, me.u, false, ts)); put_(B, bi, rowB_(d, false, ts));
  log_(me, 'new', d, sup.length ? 'जुनी (वगळलेली) नोंद: अर्जदार ' + sup.map(x => x.applicant).join(',') : ''); mobSync_(me, d);
  return {ok:true, status:'new', superseded:sup};
}

// चुकीची नोंद दुरुस्त करणे: जुनी ओळ नव्या माहितीने बदलते (नवी ओळ बनत नाही), जुनी माहिती "Edit History" मध्ये राहते, ओळीवर "Edited" खूण येते.
// Family ID / अर्जदार / गाव बदलले तरी चालते, पण दुसऱ्या मजुराची नोंद त्याने मोडता येत नाही (तसे असेल तर 'conflict').
function update_(d, me, users){
  if(!inLoc_(me, d.rec.gpE, d.rec.village) || !inLoc_(me, d.orig.gpE, d.orig.village)) return WRONGVIL_(me);
  const A = sh_('Aadhaar Data', AH), B = sh_('Bank Data', BH);
  const av = A.getDataRange().getDisplayValues(), bv = B.getDataRange().getDisplayValues();
  const o = d.orig, r = d.rec;
  const keepA = clusterA_(av).keep;
  let ai = findA_(av, o.gpE, o.jobcard, o.family, o.applicant, 0, keepA);
  if(ai < 0) ai = findA_(av, o.gpE, o.jobcard, o.family, o.applicant);
  if(ai < 0) return {ok:false, error:'जुनी नोंद सापडली नाही (कदाचित आधीच बदलली आहे) – यादी पुन्हा उघडा'};
  const own = s_(av[ai][8]);
  if(own && n_(own) !== me.key && me.role !== 'admin') return {ok:false, status:'locked', by:nameOf_(users, own)};
  const bi = findB_(bv, o.gpM, o.village, o.jobcard, o.family, o.applicant);
  if(findA_(av, r.gpE, r.jobcard, r.family, r.applicant, ai, keepA) >= 0) return {ok:false, status:'conflict'};

  const oa = av[ai], ob = bi >= 0 ? bv[bi] : null;
  const was = {name:oa[4], aadhaar:oa[5], aadhaarName:oa[6], mobile:oa[7] || (ob ? ob[8] : ''), bank:ob ? ob[4] : '', ifsc:ob ? ob[5] : '', account:ob ? ob[6] : '',
    accountName:ob ? ob[7] : '', village:oa[1], family:oa[2], applicant:oa[3], gpE:oa[0]};
  const changed = Object.keys(was).filter(k => s_(was[k]) !== s_(r[k]));
  histAdd_([histRow_(me, 'Edited (old version)', oa, ob)]);
  const ts = nowTs_();
  put_(A, ai, rowA_(r, own || me.u, true, ts)); put_(B, bi, rowB_(r, true, ts));
  log_(me, 'edit', r, 'आधी: ' + o.village + ' / ' + o.family + ' / ' + o.applicant + (changed.length ? ' ; बदललेले: ' + changed.join(', ') : ''));
  mobSync_(me, r);
  return {ok:true, status:'updated'};
}

function list_(d, me, users){
  const av = sh_('Aadhaar Data', AH).getDataRange().getDisplayValues(), bv = sh_('Bank Data', BH).getDataRange().getDisplayValues();
  const m3 = new Map(), m1 = new Map();
  sh_('GP_List', GH).getDataRange().getValues().slice(1).forEach(r => {
    m3.set(n_(r[0]) + '|' + n_(r[1]) + '|' + n_(r[2]), s_(r[3])); if(!m1.has(n_(r[2]))) m1.set(n_(r[2]), s_(r[3]));
  });
  const bank = bankIdx_(bv), keep = clusterA_(av).keep;
  const q = n_(d.q), by = n_(d.by), admin = me.role === 'admin', res = [];
  for(let i = av.length - 1; i >= 1 && res.length < 100; i--){
    if(!keep.has(i)) continue;
    const r = av[i], own = n_(r[8]);
    if(!admin && own !== me.key) continue;
    if(!inLoc_(me, r[0], r[1])) continue;                 // कर्मचारी: फक्त स्वतःच्या गावाच्या नोंदी
    if(admin && by && own !== by) continue;
    if(d.key && !(n_(r[0]) === n_(d.key.gpE) && n_(r[2]) === n_(d.key.family) && n_(r[3]) === n_(d.key.applicant))) continue;   // एकाच नोंदीसाठी अचूक शोध
    const gpM = m3.get(n_(r[9]) + '|' + n_(r[10]) + '|' + n_(r[0])) || m1.get(n_(r[0])) || '';
    const b = bank(gpM, r[1], r[11], r[2], r[3]);
    const e = {gpE:r[0], gpM:gpM, village:r[1], family:r[2], applicant:r[3], name:r[4], aadhaar:r[5], aadhaarName:r[6], mobile:r[7],
      by:s_(r[8]), byName:own ? nameOf_(users, own) : '', jilha:r[9], taluka:r[10], jobcard:r[11], edited:n_(r[12]) === 'edited',
      bank:s_(b[4]), ifsc:s_(b[5]), account:s_(b[6]), accountName:s_(b[7])};
    if(q && [e.name,e.aadhaarName,e.gpE,e.gpM,e.village,e.family,e.aadhaar,e.mobile].join(' ').toLowerCase().indexOf(q) < 0) continue;
    res.push(e);
  }
  return res;
}

// Excel साठी नोंदी. जिल्हा/तालुका/ग्रामपंचायत/गाव सर्व रिकामे = शीटमधील सर्व नोंदी.
// दुबार नोंदी (एकच ग्रामपंचायत + जॉबकार्ड + अर्जदार) कधीही दोनदा येत नाहीत: "Edited" असलेली (सुधारित) ओळ, नाहीतर सर्वात नवीन ओळ घेतली जाते.
// Excel चे स्तंभ ठरलेले आहेत (खाली पाहा).
// निवड केली असेल तर नोंद दोन प्रकारे जुळते: (१) ग्रामपंचायतीचे नाव GP_List मध्ये (लहान-मोठी अक्षरे/जागा दुर्लक्षित), किंवा (२) नोंदीवर लिहिलेला जिल्हा/तालुका जुळतो.
function export_(d, me){
  if(me.role !== 'admin') return {ok:false, error:'forbidden'};
  const jil = n_(d.jilha), tal = n_(d.taluka), gpSel = n_(d.gp), vil = n_(d.village);
  const locSel = !!(jil || tal), anySel = !!(locSel || gpSel || vil);
  const en = new Set(), mr = new Set(), known = new Set(), e2m = new Map(), m2e = new Map();
  sh_('GP_List', GH).getDataRange().getValues().slice(1).forEach(r => {
    known.add(n_(r[2]));
    if(s_(r[3])){ if(!e2m.has(n_(r[2]))) e2m.set(n_(r[2]), s_(r[3])); if(!m2e.has(n_(r[3]))) m2e.set(n_(r[3]), s_(r[2])); }
    if((!jil || n_(r[0]) === jil) && (!tal || n_(r[1]) === tal) && (!gpSel || n_(r[2]) === gpSel)){ en.add(n_(r[2])); mr.add(n_(r[3])); }
  });
  const av = sh_('Aadhaar Data', AH).getDataRange().getDisplayValues(), bv = sh_('Bank Data', BH).getDataRange().getDisplayValues();
  const matchA = r => {
    if(!anySel) return true;
    if(gpSel && n_(r[0]) !== gpSel) return false;
    if(vil && n_(r[1]) !== vil) return false;
    if(!locSel) return true;
    if(en.has(n_(r[0]))) return true;
    const hj = n_(r[9]), ht = n_(r[10]);
    if(hj || ht) return (!jil || hj === jil) && (!tal || ht === tal);
    return !known.has(n_(r[0]));
  };
  const ca = clusterA_(av), cb = clusterB_(bv);
  const bk = (v, f, a, n) => [v, f, a, n].map(n_).join('|'), bk2 = (f, a, n) => [f, a, n].map(n_).join('|');
  const keys = new Set(), keys2 = new Set(), miss = new Map(), pickA = new Set();
  for(let i = 1; i < av.length; i++){
    if(!ca.keep.has(i)) continue;                      // दुबार ओळ वगळली
    const r = av[i];
    if(!matchA(r)) continue;
    pickA.add(i);
    keys.add(bk(r[1], r[2], r[3], r[4])); keys2.add(bk2(r[2], r[3], r[4]));
    if(locSel && !en.has(n_(r[0])) && !n_(r[9]) && !n_(r[10])) miss.set(s_(r[0]), (miss.get(s_(r[0])) || 0) + 1);
  }
  const pickB = new Set();
  for(let i = 1; i < bv.length; i++){
    if(!cb.keep.has(i)) continue;
    const r = bv[i];
    const ok = !anySel || keys.has(bk(r[9], r[1], r[2], r[3])) || (!vil && keys2.has(bk2(r[1], r[2], r[3])))
      || ((locSel || gpSel) && mr.has(n_(r[0])) && (!vil || n_(r[9]) === vil));
    if(ok) pickB.add(i);
  }
  // ---- Excel चे स्तंभ (ठरलेल्या क्रमात) ----
  //  Aadhaar फाइल: Gram Panchayat, Village, Family Id, Applicant No, Aadhaar No, Name as per Aadhaar
  //  Account फाइल: Gram Panchayat, Bank Type, Bank Name, IFSC, Family Id, Applicant No, Account No, Name English
  // d.gpLang = 'mr' → ग्रामपंचायतीचे नाव मराठीत; नाहीतर English.
  const mrLang = d.gpLang === 'mr', nat = (x, y) => String(x).localeCompare(String(y), undefined, {numeric:true, sensitivity:'base'});
  const btype = new Map();
  sh_('Banks', BKH).getDataRange().getValues().slice(1).forEach(r => { if(s_(r[1])) btype.set(n_(r[1]), s_(r[0])); });
  const typeOf = (bank, ifsc) => btype.get(n_(bank)) || (/^IPOS/i.test(s_(ifsc)) ? 'Post Office' : '');
  const eng1 = new Map(), eng2 = new Map();
  ca.keep.forEach(i => { const r = av[i]; eng1.set(bk(r[1], r[2], r[3], r[4]), s_(r[0])); eng2.set(bk2(r[2], r[3], r[4]), s_(r[0])); });
  const rowsA = [], rowsB = [];
  pickA.forEach(i => { const r = av[i], gp = mrLang ? (e2m.get(n_(r[0])) || s_(r[0])) : s_(r[0]);
    rowsA.push({k:[gp, s_(r[1]), s_(r[2]), s_(r[3])], row:[gp, s_(r[1]), s_(r[2]), s_(r[3]), s_(r[5]), s_(r[6])]}); });
  pickB.forEach(i => { const r = bv[i];
    const eng = eng1.get(bk(r[9], r[1], r[2], r[3])) || eng2.get(bk2(r[1], r[2], r[3])) || m2e.get(n_(r[0])) || '';
    const gp = mrLang ? (s_(r[0]) || e2m.get(n_(eng)) || eng) : (eng || s_(r[0]));
    rowsB.push({k:[gp, s_(r[9]), s_(r[1]), s_(r[2])], row:[gp, typeOf(r[4], r[5]), s_(r[4]), s_(r[5]), s_(r[1]), s_(r[2]), s_(r[6]), s_(r[3])]}); });
  const srt = (x, y) => nat(x.k[0], y.k[0]) || nat(x.k[1], y.k[1]) || nat(x.k[2], y.k[2]) || nat(x.k[3], y.k[3]);
  const A = [['Gram Panchayat', 'Village', 'Family Id', 'Applicant No', 'Aadhaar No', 'Name as per Aadhaar']].concat(rowsA.sort(srt).map(x => x.row));
  const B = [['Gram Panchayat', 'Bank Type', 'Bank Name', 'IFSC', 'Family Id', 'Applicant No', 'Account No', 'Name English']].concat(rowsB.sort(srt).map(x => x.row));
  const dupA = ca.dups.filter(x => pickA.has(x.keeper)).length, dupB = cb.dups.filter(x => pickB.has(x.keeper)).length;
  const unknown = [...miss.entries()].sort((a, b) => b[1] - a[1]).slice(0, 15).map(x => ({gp:x[0], n:x[1]}));
  return {ok:true, ver:VER, a:A, b:B, totalA:ca.keep.size, totalB:cb.keep.size, unknown:unknown,
    dupes:{a:dupA, b:dupB}, dupAll:{a:ca.dups.length, b:cb.dups.length},
    dupName:{a:ca.dups.filter(x => x.why === 'name' && pickA.has(x.keeper)).length, b:cb.dups.filter(x => x.why === 'name' && pickB.has(x.keeper)).length}};
}

// ===== Admin: दुबार नोंदी तपासणे / काढणे =====
// d.dry = true → फक्त संख्या व नमुने. नाहीतर: आधी दोन्ही शीटचा बॅकअप टॅब, मग दुबार ओळी "Edit History" मध्ये (Reason = Duplicate removed) हलवून मुख्य शीटमधून काढतो.
function dedupe_(d, me){
  if(me.role !== 'admin') return {ok:false, error:'forbidden'};
  const A = sh_('Aadhaar Data', AH), B = sh_('Bank Data', BH);
  const av = A.getDataRange().getDisplayValues(), bv = B.getDataRange().getDisplayValues();
  const ca = clusterA_(av), cb = clusterB_(bv);
  if(d.dry) return {ok:true, dry:true, dupA:ca.dups.length, dupB:cb.dups.length,
    nameA:ca.dups.filter(x => x.why === 'name').length, nameB:cb.dups.filter(x => x.why === 'name').length,
    sample:ca.dups.slice(0, 25).map(x => ({gp:av[x.i][0], village:av[x.i][1], family:av[x.i][2], applicant:av[x.i][3], name:av[x.i][4], keepName:av[x.keeper][4], keepApplicant:av[x.keeper][3], why:x.why}))};
  if(!ca.dups.length && !cb.dups.length) return {ok:true, dupA:0, dupB:0, removed:{a:0, b:0}, backups:[]};
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try{
    const ts = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyyMMdd-HHmm'), ds = dataSS_(), backups = [];
    if(ca.dups.length){ const nm = 'Backup Aadhaar ' + ts; A.copyTo(ds).setName(nm); backups.push(nm); }
    if(cb.dups.length){ const nm = 'Backup Bank ' + ts; B.copyTo(ds).setName(nm); backups.push(nm); }
    const why = x => x.why === 'name' ? ' (same name, other applicant no)' : '';
    histAdd_(ca.dups.map(x => histRow_(me, 'Duplicate removed' + why(x), av[x.i], null)).concat(cb.dups.map(x => histRow_(me, 'Duplicate removed (Bank)' + why(x), null, bv[x.i]))));
    const rewrite = (sh, v, drop, width) => {
      const kept = [];
      for(let i = 1; i < v.length; i++) if(!drop.has(i)){ const r = v[i].slice(0, width); while(r.length < width) r.push(''); kept.push(r.map(String)); }
      const last = sh.getLastRow(); if(last > 1) sh.getRange(2, 1, last - 1, width).clearContent();
      if(kept.length) sh.getRange(2, 1, kept.length, width).setNumberFormat('@').setValues(kept);
    };
    if(ca.dups.length) rewrite(A, av, new Set(ca.dups.map(x => x.i)), AH.length);
    if(cb.dups.length) rewrite(B, bv, new Set(cb.dups.map(x => x.i)), BH.length);
    return {ok:true, removed:{a:ca.dups.length, b:cb.dups.length}, backups:backups};
  } finally { lock.releaseLock(); }
}

// कर्मचाऱ्याने स्वतः Username/PIN/मोबाईल/गाव निवडून खाते बनवणे – ओळ Users टॅबमध्ये आपोआप जाते (नोंदणी कोड लागत नाही)
function register_(d){
  const cache = CacheService.getScriptCache();
  if(+cache.get('regcnt') >= 60) return {ok:false, error:'limit'};
  const u = n_(d.u), p = s_(d.p), name = s_(d.name), mob = s_(d.mob);
  if(!/^[a-z0-9._]{3,20}$/.test(u)) return {ok:false, error:'badid'};
  if(pinErr_(p)) return {ok:false, error:'weak'};
  if(name.length < 3 || name.length > 40) return {ok:false, error:'badname'};
  if(!/^[6-9]\d{9}$/.test(mob)) return {ok:false, error:'badmob'};
  if(RQ_.indexOf(s_(d.rq)) < 0) return {ok:false, error:'badrq'};
  if(normAns_(d.ra).length < 2) return {ok:false, error:'badans'};
  const loc = findLoc_(d.j, d.t, d.g, d.v);
  if(!loc) return {ok:false, error:'badloc'};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try{
    const us = sh_('Users', UH);
    if(users_()[u]) return {ok:false, error:'exists'};
    const r = us.getLastRow() + 1;
    us.getRange(r,1,1,12).setNumberFormat('@').setValues([[u, p, name, 'user', 'self', s_(d.rq), ansHash_(u, d.ra), mob, loc.j, loc.t, loc.g, loc.v]]);
    cache.put('regcnt', String((+cache.get('regcnt') || 0) + 1), 3600);
    return {ok:true, u:u, name:name, role:'user', src:'self', rec:true, mob:mob, loc:locOut_(loc)};
  } finally { lock.releaseLock(); }
}

// मोबाईल नंबर: Mobile Data शीटमध्ये (मजूर = GP + पूर्ण जॉबकार्ड + अर्जदार) एक ओळ
function mobUpsert_(me, w, mobile){
  const sh = sh_('Mobile Data', MH), v = sh.getDataRange().getDisplayValues();
  const t = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm');
  for(let i = 1; i < v.length; i++){ const r = v[i];
    if(n_(r[2]) === n_(w.gpE) && n_(r[5]) === n_(w.jobcard) && n_(r[6]) === n_(w.applicant)){
      sh.getRange(i + 1, 9, 1, 3).setNumberFormat('@').setValues([[mobile, me.u, t]]); wMirror_(w, mobile, me, t); return; } }
  put_(sh, -1, [w.jilha, w.taluka, w.gpE, w.gpM, w.village, w.jobcard, w.applicant, w.name, mobile, me.u, t]);
  wMirror_(w, mobile, me, t);
}
// मोबाईल नंबर Workers शीटमध्येही दिसावा म्हणून: J = Mobile No, K = Mobile Updated By, L = Mobile Updated On (मजुराच्या ओळीत)
function wMirror_(w, mobile, me, t){
  try{
    const W = sh_('Workers', WH), last = W.getLastRow();
    if(last < 2) return;
    if(s_(W.getRange(1, 10).getValue()) === ''){
      W.getRange(1, 10, 1, 3).setValues([['Mobile No', 'Mobile Updated By', 'Mobile Updated On']]).setFontWeight('bold').setBackground('#d9ead3');
      W.getRange('J:J').setNumberFormat('@');
    }
    const fg = W.getRange(2, 6, last - 1, 2).getDisplayValues();   // F = जॉबकार्ड, G = अर्जदार
    for(let i = 0; i < fg.length; i++){
      if(n_(fg[i][0]) === n_(w.jobcard) && n_(fg[i][1]) === n_(w.applicant)){
        W.getRange(i + 2, 10, 1, 3).setNumberFormat('@').setValues([[mobile, mobile ? me.u : '', mobile ? t : '']]); return; } }
  } catch(e){}
}
// ABPS फॉर्ममध्ये मोबाईल भरला असेल तर तोही Mobile Data मध्ये जातो (मोबाईल टॅब/PDF मध्ये दिसावा म्हणून)
function mobSync_(me, d){
  try{
    if(!s_(d.mobile) || !s_(d.jobcard)) return;
    mobUpsert_(me, {jilha:d.jilha, taluka:d.taluka, gpE:d.gpE, gpM:d.gpM, village:d.village,
      jobcard:s_(d.jobcard) + '/' + s_(d.family), applicant:d.applicant, name:d.name}, s_(d.mobile));
  } catch(e){}
}

// निवडलेल्या ठिकाणचे मजूर (ग्रामपंचायत रिकामी = पूर्ण तालुका). प्रत्येक ओळ: [GP_E, GP_M, गाव, जॉबकार्ड, अर्जदार, नाव मराठी, नाव English, मोबाईल, नोंद झाली(1/0)]
// "नोंद झाली" = Aadhaar Data मध्ये त्या मजुराची नोंद आहे. ओळख: पूर्ण जॉबकार्ड+अर्जदार (नोंदीवर जॉबकार्ड असेल तर), किंवा ग्रामपंचायत+Family ID+अर्जदार –
// गावाचे नाव वेगळे लिहिले असले तरी नोंद चुकत नाही.
// d.extra = true (आणि ग्रामपंचायत दिलेली) असेल तर extra मध्ये त्या ग्रामपंचायतीच्या अशा नोंदी येतात ज्या मजूर यादीतील कोणाशीही जुळत नाहीत (PDF मध्ये दाखवण्यासाठी).
function workers_(d, me){
  if(me.role !== 'admin'){                              // कर्मचारी: विनंतीत काहीही असले तरी फक्त स्वतःचे गाव
    if(!me.loc) return {ok:false, error:'noloc'};
    d = Object.assign({}, d, {jilha:me.loc.j, taluka:me.loc.t, gp:me.loc.g, village:me.loc.v});
  }
  const j = n_(d.jilha), t = n_(d.taluka), g = n_(d.gp), v = n_(d.village);
  const W = sh_('Workers', WH), last = W.getLastRow();
  if(last < 2) return {ok:true, rows:[], extra:[]};
  // ९३,००० ओळी असल्या तरी वेगवान: आधी फक्त A:C वाचून त्या ग्रामपंचायतीच्या ओळींचा पट्टा शोधतो, मग तेवढाच पट्टा वाचतो
  const key = W.getRange(2, 1, last - 1, 3).getDisplayValues();
  let lo = -1, hi = -1;
  for(let i = 0; i < key.length; i++){ const k = key[i];
    if(n_(k[0]) === j && n_(k[1]) === t && (!g || n_(k[2]) === g)){ if(lo < 0) lo = i; hi = i; } }
  const wv = lo < 0 ? [] : W.getRange(2 + lo, 1, hi - lo + 1, 9).getDisplayValues();
  const mob = new Map(), M = sh_('Mobile Data', MH), ml = M.getLastRow();
  if(ml > 1) M.getRange(2, 1, ml - 1, 9).getDisplayValues().forEach(r => { if(s_(r[8])) mob.set(n_(r[2]) + '|' + n_(r[5]) + '|' + n_(r[6]), s_(r[8])); });
  const S1 = new Set(), S2 = new Set(), ent = [], A = sh_('Aadhaar Data', AH);
  const aav = A.getLastRow() > 1 ? A.getDataRange().getDisplayValues() : [AH], akeep = clusterA_(aav).keep;
  for(let i = 1; i < aav.length; i++){
    if(!akeep.has(i)) continue;                         // वगळलेल्या (दुबार/जुन्या) नोंदी "नोंद झाली" मानत नाही
    const r = aav[i], fam = s_(r[2]), ap = n_(r[3]), jb = s_(r[11]);
    if(jb) S1.add(n_(jb + '/' + fam) + '|' + ap);
    S2.add(n_(r[0]) + '|' + n_(fam) + '|' + ap);
    if(d.extra && g && n_(r[0]) === g && (!v || n_(r[1]) === v)) ent.push(r);
  }
  const rows = [], w1 = new Set(), w2 = new Set(); let gpM0 = '';
  wv.forEach(r => {
    if(n_(r[0]) !== j || n_(r[1]) !== t) return;
    if(g && n_(r[2]) !== g) return;
    if(v && n_(r[4]) !== v) return;
    const jc = s_(r[5]); if(!jc) return;
    const fam = jc.split('/')[1] || '';
    const k1 = n_(jc) + '|' + n_(r[6]), k2 = n_(r[2]) + '|' + n_(fam) + '|' + n_(r[6]);
    w1.add(k1); w2.add(k2); if(!gpM0) gpM0 = s_(r[3]);
    rows.push([s_(r[2]), s_(r[3]), s_(r[4]), jc, s_(r[6]), s_(r[7]), s_(r[8]),
      mob.get(n_(r[2]) + '|' + n_(jc) + '|' + n_(r[6])) || '',
      (S1.has(k1) || S2.has(k2)) ? 1 : 0]);
  });
  const extra = [];
  ent.forEach(r => {
    const fam = s_(r[2]), ap = n_(r[3]), jb = s_(r[11]);
    const hit = (jb && w1.has(n_(jb + '/' + fam) + '|' + ap)) || w2.has(n_(r[0]) + '|' + n_(fam) + '|' + ap);
    if(!hit) extra.push([s_(r[0]), gpM0, s_(r[1]), jb ? jb + '/' + fam : '/' + fam, s_(r[3]), s_(r[4]), s_(r[6]), s_(r[7]), 1]);
  });
  return {ok:true, rows:rows, extra:extra};
}

// मजुराचा मोबाईल नंबर साठवणे (रिकामा = नंबर काढणे). नोंद आधीच झाली असेल तर Aadhaar/Bank शीटमधील नंबरही बदलतो.
function setmobile_(d, me){
  if(!inLoc_(me, d.gpE, d.village)) return WRONGVIL_(me);
  const m = s_(d.mobile);
  if(m && !/^[6-9]\d{9}$/.test(m)) return {ok:false, error:'मोबाईल नंबर १० अंकी असावा'};
  mobUpsert_(me, {jilha:d.jilha, taluka:d.taluka, gpE:d.gpE, gpM:d.gpM, village:d.village, jobcard:d.jobcard, applicant:d.applicant, name:d.name}, m);
  if(d.reg){
    const fam = s_(d.jobcard).split('/')[1] || '';
    const A = sh_('Aadhaar Data', AH), B = sh_('Bank Data', BH);
    const ai = findA_(A.getDataRange().getDisplayValues(), d.gpE, s_(d.jobcard).split('/')[0], fam, d.applicant);
    if(ai >= 0) A.getRange(ai + 1, 8).setNumberFormat('@').setValue(m);
    const bi = findB_(B.getDataRange().getDisplayValues(), d.gpM, d.village, s_(d.jobcard).split('/')[0], fam, d.applicant);
    if(bi >= 0) B.getRange(bi + 1, 9).setNumberFormat('@').setValue(m);
  }
  log_(me, 'mobile', {gpE:d.gpE, village:d.village, family:d.jobcard, applicant:d.applicant, name:d.name}, m ? 'mobile set' : 'mobile cleared');
  return {ok:true};
}

// ===== युजरची स्वतःची PDF (गावनिहाय) =====
// ज्या नोंदी "मी" केल्या त्याच (Admin असेल तर निवडलेल्या कर्मचाऱ्याच्या / सर्व). गावांची यादी + प्रत्येक गावातील नोंदींची संख्या.
function ownerFilter_(d, me){
  if(me.role !== 'admin') return me.key;
  return n_(d.by);              // Admin: रिकामे = सर्व कर्मचारी
}
const NOVIL_ = '(गाव नाही)';
function myvillages_(d, me){
  const av = sh_('Aadhaar Data', AH).getDataRange().getDisplayValues(), who = ownerFilter_(d, me), cnt = new Map(), keep = clusterA_(av).keep;
  for(let i = 1; i < av.length; i++){ const r = av[i];
    if(!keep.has(i)) continue;
    if(who && n_(r[8]) !== who) continue;
    if(!inLoc_(me, r[0], r[1])) continue;
    if(!s_(r[0]) && !s_(r[1]) && !s_(r[2])) continue;
    const vname = s_(r[1]) || NOVIL_, k = n_(r[0]) + '||' + n_(vname);       // लहान/मोठ्या अक्षरांचा फरक एकच गाव मानतो
    if(!cnt.has(k)) cnt.set(k, {gpE:s_(r[0]), village:vname, n:0});
    cnt.get(k).n++;
  }
  const vil = [...cnt.values()].sort((a, b) => a.village.localeCompare(b.village, 'mr'));
  return {ok:true, villages:vil};
}
function mypdf_(d, me, users){
  if(!s_(d.village)) return {ok:false, error:'गाव निवडा'};
  const av = sh_('Aadhaar Data', AH).getDataRange().getDisplayValues(), bv = sh_('Bank Data', BH).getDataRange().getDisplayValues();
  const m3 = new Map(), m1 = new Map();
  sh_('GP_List', GH).getDataRange().getValues().slice(1).forEach(r => {
    m3.set(n_(r[0]) + '|' + n_(r[1]) + '|' + n_(r[2]), s_(r[3])); if(!m1.has(n_(r[2]))) m1.set(n_(r[2]), s_(r[3]));
  });
  const bank = bankIdx_(bv), keep = clusterA_(av).keep;
  const who = ownerFilter_(d, me), vil = s_(d.village) === NOVIL_ ? '' : n_(d.village), gp = n_(d.gpE), res = [];
  for(let i = 1; i < av.length; i++){
    const r = av[i];
    if(!keep.has(i)) continue;
    if(who && n_(r[8]) !== who) continue;
    if(!inLoc_(me, r[0], r[1])) continue;
    if(n_(r[1]) !== vil) continue;
    if(gp && n_(r[0]) !== gp) continue;
    const gpM = m3.get(n_(r[9]) + '|' + n_(r[10]) + '|' + n_(r[0])) || m1.get(n_(r[0])) || '';
    const b = bank(gpM, r[1], r[11], r[2], r[3]);
    res.push({gpE:r[0], gpM:gpM, village:r[1], family:r[2], applicant:r[3], name:r[4], aadhaar:r[5], mobile:r[7], edited:n_(r[12]) === 'edited',
      byName:nameOf_(users, r[8]), jilha:r[9], taluka:r[10], jobcard:r[11], bank:s_(b[4]), account:s_(b[6])});
  }
  return {ok:true, entries:res, userName:me.name, role:me.role};
}

// ===== Admin: झालेल्या कामांचे वेगवेगळे अहवाल (Excel साठी) =====
// d.from / d.to = 'yyyy-MM-dd' (ऐच्छिक). सर्व अहवाल Log शीट + Aadhaar Data वर आधारित.
const ACT_ = {'new':'नवीन नोंद', 'replace':'जुनी नोंद बदलली', 'edit':'दुरुस्ती', 'mobile':'मोबाईल नंबर'};
function report_(d, me, users){
  if(me.role !== 'admin') return {ok:false, error:'forbidden'};
  const tz = 'Asia/Kolkata', from = s_(d.from), to = s_(d.to);
  const lv = sh_('Log', LH).getDataRange().getValues().slice(1);
  const logs = [];
  lv.forEach(r => {
    const t = r[0] instanceof Date ? r[0] : new Date(r[0]);
    if(isNaN(t.getTime())) return;
    const day = Utilities.formatDate(t, tz, 'yyyy-MM-dd');
    if(from && day < from) return;
    if(to && day > to) return;
    logs.push({day:day, time:Utilities.formatDate(t, tz, 'yyyy-MM-dd HH:mm'), u:s_(r[1]), act:s_(r[2]), gp:s_(r[3]), vil:s_(r[4]),
      fam:s_(r[5]), ap:s_(r[6]), name:s_(r[7]), det:s_(r[8])});
  });
  const disp = u => nameOf_(users, u);
  const actKeys = Object.keys(ACT_);

  // १) कर्मचारीवार सारांश
  const byU = new Map();
  logs.forEach(l => { const k = n_(l.u); if(!byU.has(k)) byU.set(k, {u:l.u, c:{}, days:new Set(), total:0});
    const o = byU.get(k); o.c[l.act] = (o.c[l.act] || 0) + 1; o.days.add(l.day); o.total++; });
  const summary = [['कर्मचारी', 'Username'].concat(actKeys.map(k => ACT_[k])).concat(['एकूण कामे', 'काम केलेले दिवस'])];
  [...byU.values()].sort((a, b) => b.total - a.total).forEach(o =>
    summary.push([disp(o.u), o.u].concat(actKeys.map(k => o.c[k] || 0)).concat([o.total, o.days.size])));

  // २) गावनिहाय काम (ग्रामपंचायत → गाव → कर्मचारी: किती नोंदी झाल्या)
  const av = sh_('Aadhaar Data', AH).getDataRange().getDisplayValues(), g = new Map(), kA = clusterA_(av).keep;
  for(let i = 1; i < av.length; i++){ const r = av[i];
    if(!kA.has(i)) continue;
    const k = [r[9], r[10], r[0], r[1], n_(r[8])].join('|');
    if(!g.has(k)) g.set(k, {j:r[9], t:r[10], gp:r[0], v:r[1], u:s_(r[8]), n:0}); g.get(k).n++; }
  const area = [['जिल्हा', 'तालुका', 'ग्रामपंचायत', 'गाव', 'नोंद करणारा', 'नोंदी (संख्या)']];
  [...g.values()].sort((a, b) => (a.t + a.gp + a.v).localeCompare(b.t + b.gp + b.v, 'mr')).forEach(o =>
    area.push([o.j, o.t, o.gp, o.v, o.u ? disp(o.u) : '—', o.n]));

  // ३) दिवसवार काम
  const byD = new Map();
  logs.forEach(l => { const k = l.day + '|' + n_(l.u); if(!byD.has(k)) byD.set(k, {day:l.day, u:l.u, c:{}, total:0});
    const o = byD.get(k); o.c[l.act] = (o.c[l.act] || 0) + 1; o.total++; });
  const daily = [['दिनांक', 'कर्मचारी'].concat(actKeys.map(k => ACT_[k])).concat(['एकूण'])];
  [...byD.values()].sort((a, b) => a.day < b.day ? 1 : a.day > b.day ? -1 : 0).forEach(o =>
    daily.push([o.day, disp(o.u)].concat(actKeys.map(k => o.c[k] || 0)).concat([o.total])));

  // ४) सर्व कामांचा तपशील (Log)
  const log = [['वेळ', 'कर्मचारी', 'कृती', 'ग्रामपंचायत', 'गाव', 'Family ID', 'अर्जदार क्र.', 'नाव', 'तपशील']];
  logs.slice().reverse().forEach(l => log.push([l.time, disp(l.u), ACT_[l.act] || l.act, l.gp, l.vil, l.fam, l.ap, l.name, l.det]));

  // ५) प्रत्येक कर्मचाऱ्याच्या नोंदी (आधार क्रमांकाशिवाय) – कर्मचारीनिहाय वेगळी शीट
  const per = {}, ph = ['जिल्हा', 'तालुका', 'ग्रामपंचायत', 'गाव', 'Family ID', 'अर्जदार क्र.', 'नाव', 'आधारप्रमाणे नाव', 'मोबाईल'];
  for(let i = 1; i < av.length; i++){ if(!kA.has(i)) continue; const r = av[i], key = s_(r[8]) ? disp(r[8]) : 'अज्ञात';
    if(!per[key]) per[key] = [ph]; per[key].push([r[9], r[10], r[0], r[1], r[2], r[3], r[4], r[6], r[7]]); }

  return {ok:true, summary:summary, area:area, daily:daily, log:log, per:per, count:logs.length};
}

// ===== दुरुस्त केलेल्या नोंदी (Log मधून: edit + replace) =====
function myedits_(d, me, users){
  const who = ownerFilter_(d, me), tz = 'Asia/Kolkata', res = [];
  const lv = sh_('Log', LH).getDataRange().getValues().slice(1);
  for(let i = lv.length - 1; i >= 0; i--){
    const r = lv[i], act = s_(r[2]);
    if(act !== 'edit' && act !== 'replace') continue;
    if(who && n_(r[1]) !== who) continue;
    if(!inLoc_(me, r[3], r[4])) continue;
    const t = r[0] instanceof Date ? r[0] : new Date(r[0]);
    res.push({time: isNaN(t.getTime()) ? s_(r[0]) : Utilities.formatDate(t, tz, 'yyyy-MM-dd HH:mm'), by: nameOf_(users, r[1]),
      act: ACT_[act] || act, gp: s_(r[3]), village: s_(r[4]), family: s_(r[5]), applicant: s_(r[6]), name: s_(r[7]), details: s_(r[8])});
  }
  return {ok:true, entries:res, userName:me.name, role:me.role};
}

// ===== मोबाईल टॅबवर भरलेले नंबर (Mobile Data शीटमधून) =====
function mymobiles_(d, me, users){
  const who = ownerFilter_(d, me), M = sh_('Mobile Data', MH), ml = M.getLastRow(), res = [];
  let total = 0;
  if(ml > 1){
    const v = M.getRange(2, 1, ml - 1, 11).getDisplayValues();
    for(let i = v.length - 1; i >= 0; i--){
      const r = v[i];
      if(!s_(r[8])) continue;
      if(who && n_(r[9]) !== who) continue;
      if(!inLoc_(me, r[2], r[4])) continue;
      total++;
      if(res.length < 200) res.push({gpE:r[2], gpM:r[3], village:r[4], jobcard:r[5], applicant:r[6], name:r[7], mobile:r[8], by:nameOf_(users, r[9]), time:r[10]});
    }
  }
  return {ok:true, entries:res, total:total};
}

// Workers शीट भरल्यावर एकदा Run करा – GP_List (जिल्हा/तालुका/GP/गाव) आपोआप बनते
function buildGpList(){
  const W = sh_('Workers', WH), last = W.getLastRow();
  if(last < 2) return;
  const seen = new Map();
  W.getRange(2, 1, last - 1, 5).getDisplayValues().forEach(r => {
    if(!s_(r[2])) return;
    const k = [r[0], r[1], r[2], r[4]].map(n_).join('|');
    if(!seen.has(k)) seen.set(k, [s_(r[0]), s_(r[1]), s_(r[2]), s_(r[3]), s_(r[4])]);
  });
  const rows = [...seen.values()].sort((a, b) => a.slice(0,3).join('|').localeCompare(b.slice(0,3).join('|')) || a[4].localeCompare(b[4]));
  const g = sh_('GP_List', GH);
  if(g.getLastRow() > 1) g.getRange(2, 1, g.getLastRow() - 1, 5).clearContent();
  if(rows.length) g.getRange(2, 1, rows.length, 5).setValues(rows);
  Logger.log('GP_List मध्ये ' + rows.length + ' ओळी (जिल्हा/तालुका/GP/गाव) बनल्या');
}

// ===================== जुन्या नोंदी एकत्र करणे + डेटा तपासणी =====================
// पूर्वी नोंदी मास्टर फाइलच्या "Aadhaar Data / Bank Data / Mobile Data / Log" टॅबमध्ये साठत होत्या. आता सर्व नोंदी वेगळ्या डेटा फाइलमध्ये साठतात आणि
// ॲप (Excel, PDF, यादी) फक्त तीच फाइल वाचते. म्हणून मास्टर फाइलमधील जुन्या टॅबच्या नोंदी ॲपला दिसत नव्हत्या.
// migrateLegacy_() त्या नोंदी डेटा फाइलमध्ये (दुबार न करता) नेते आणि जुन्या टॅबचे नाव "OLD – ..." करते (टॅब डिलीट होत नाहीत).
function legacyTabs_(){
  const ms = SpreadsheetApp.getActiveSpreadsheet(), ds = dataSS_();
  if(ms.getId() === ds.getId()) return [];
  return DATA_TABS.filter(n => { const sh = ms.getSheetByName(n); return sh && sh.getLastRow() > 1; });
}
function legacyRows_(sh, head, raw){
  const v = raw ? sh.getDataRange().getValues() : sh.getDataRange().getDisplayValues();
  const h = v[0].map(s_), idx = head.map(name => h.indexOf(name));
  return v.slice(1).filter(r => r.some(c => s_(c) !== '')).map(r => idx.map(i => i < 0 ? '' : r[i]));
}
function migKey_(name, r){
  if(name === 'Aadhaar Data') return [r[0], r[2], r[3]].map(n_).join('|');
  if(name === 'Bank Data') return [r[0], r[1], r[2]].map(n_).join('|');
  if(name === 'Mobile Data') return [r[2], r[5], r[6]].map(n_).join('|');
  return [r[0] instanceof Date ? r[0].getTime() : r[0], r[1], r[2], r[5], r[6]].map(n_).join('|');
}
function migrateLegacy_(){
  const tabs = legacyTabs_(); if(!tabs.length) return null;
  const ms = SpreadsheetApp.getActiveSpreadsheet(), res = {};
  const heads = {'Aadhaar Data':AH, 'Bank Data':BH, 'Mobile Data':MH, 'Log':LH};
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try{
    tabs.forEach(name => {
      const old = ms.getSheetByName(name), head = heads[name], raw = name === 'Log';
      const rows = legacyRows_(old, head, raw), dst = sh_(name, head), dl = dst.getLastRow(), have = new Set();
      if(dl > 1) (raw ? dst.getRange(2, 1, dl - 1, head.length).getValues() : dst.getRange(2, 1, dl - 1, head.length).getDisplayValues()).forEach(r => have.add(migKey_(name, r)));
      const add = rows.filter(r => { const k = migKey_(name, r); if(have.has(k)) return false; have.add(k); return true; });
      if(add.length){
        const rg = dst.getRange(dst.getLastRow() + 1, 1, add.length, head.length);
        if(!raw) rg.setNumberFormat('@');
        rg.setValues(raw ? add : add.map(r => r.map(String)));
      }
      let nn = 'OLD – ' + name, k = 2; while(ms.getSheetByName(nn)) nn = 'OLD – ' + name + ' ' + (k++);
      old.setName(nn);
      res[name] = {found:rows.length, added:add.length};
    });
    CacheService.getScriptCache().removeAll(DATA_TABS.map(n => 'mig5_' + n));
  } finally { lock.releaseLock(); }
  return res;
}

// Admin: डेटा नेमका कुठे आहे ते दाखवते (कोणती फाइल वाचली जाते, प्रत्येक टॅबमध्ये किती ओळी, कोणत्या ग्रामपंचायत नावांच्या नोंदी)
function diag_(me){
  if(me.role !== 'admin') return {ok:false, error:'forbidden'};
  const ms = SpreadsheetApp.getActiveSpreadsheet(), ds = dataSS_(), same = ms.getId() === ds.getId();
  const cnt = (ss, n) => { const sh = ss.getSheetByName(n); return sh ? Math.max(0, sh.getLastRow() - 1) : 0; };
  const av = sh_('Aadhaar Data', AH).getDataRange().getDisplayValues();
  const gp = new Map(); let withHelper = 0, noOwner = 0, rows = 0;
  for(let i = 1; i < av.length; i++){ const r = av[i];
    if(!s_(r[0]) && !s_(r[2]) && !s_(r[4])) continue;
    rows++; gp.set(s_(r[0]), (gp.get(s_(r[0])) || 0) + 1);
    if(s_(r[9]) && s_(r[10])) withHelper++;
    if(!s_(r[8])) noOwner++;
  }
  const cA = clusterA_(av), dupNameA = cA.dups.filter(x => x.why === 'name').length, dupA = cA.dups.length, dupB = clusterB_(sh_('Bank Data', BH).getDataRange().getDisplayValues()).dups.length;
  const legacy = {}; if(!same) DATA_TABS.forEach(n => { const c = cnt(ms, n); if(c) legacy[n] = c; });
  const oldTabs = ms.getSheets().map(x => x.getName()).filter(n => n.indexOf('OLD – ') === 0);
  return {ok:true, ver:VER, same:same, dataFile:{name:ds.getName(), url:ds.getUrl()}, masterFile:{name:ms.getName(), url:ms.getUrl()},
    data:{aadhaar:cnt(ds,'Aadhaar Data'), bank:cnt(ds,'Bank Data'), mobile:cnt(ds,'Mobile Data'), log:cnt(ds,'Log')},
    entries:rows, dupA:dupA, dupNameA:dupNameA, dupB:dupB, withHelper:withHelper, noOwner:noOwner, legacy:legacy, oldTabs:oldTabs,
    gps:[...gp.entries()].sort((a, b) => b[1] - a[1]).slice(0, 15).map(x => ({gp:x[0], n:x[1]})), gpCount:gp.size};
}

// ===================== Log शीट गायब/रिकामी झाली तर पुन्हा बनवणे =====================
// कारण १: मास्टर फाइलमधील जुना \"Log\" टॅब migrateLegacy_ ने \"OLD – Log\" असे नाव बदलून ठेवला असू शकतो.
// कारण २: Log टॅब डिलीट झाला असेल तर तो रिकामा नवा बनतो आणि अहवाल (कामाचे अहवाल / दुरुस्त केलेल्या नोंदी) रिकामे दिसतात.
// ही फंक्शन्स Log रिकामी असेल तेव्हाच (दुबार न करता) (अ) \"OLD – Log\" टॅबमधील ओळी परत आणते, मग (आ) Aadhaar Data व Edit History वरून नोंदी पुन्हा बनवते.
// Aadhaar/Bank डेटाला हात लावत नाही. Admin लॉगिन करताच Log रिकामी असेल तर आपोआप चालते; हवे तर Apps Script मध्ये restoreLog() स्वतः Run करा.
function restoreLog(){ Logger.log(JSON.stringify(restoreLog_(true))); }
function restoreLog_(force){
  const lg = sh_('Log', LH);
  if(!force && lg.getLastRow() > 1) return {skipped:true};
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try{
    const have = new Set(), add = [], tz = 'Asia/Kolkata';
    const key = r => [r[0] instanceof Date ? r[0].getTime() : s_(r[0]), r[1], r[2], r[5], r[6]].map(n_).join('|');
    if(lg.getLastRow() > 1) lg.getRange(2, 1, lg.getLastRow() - 1, LH.length).getValues().forEach(r => have.add(key(r)));
    const push = r => { const k = key(r); if(!have.has(k)){ have.add(k); add.push(r); } };
    let fromOld = 0;
    SpreadsheetApp.getActiveSpreadsheet().getSheets().filter(x => /^OLD . Log/.test(x.getName())).forEach(o => {
      legacyRows_(o, LH, true).forEach(r => { push(r); fromOld++; });
    });
    let fromData = 0;
    if(!add.length && lg.getLastRow() <= 1){
      const av = sh_('Aadhaar Data', AH).getDataRange().getDisplayValues();
      for(let i = 1; i < av.length; i++){ const r = av[i];
        if(!s_(r[0]) && !s_(r[2]) && !s_(r[4])) continue;
        const t = s_(r[13]) ? new Date(s_(r[13]).replace(' ', 'T') + '+05:30') : new Date();
        push([isNaN(t.getTime()) ? new Date() : t, s_(r[8]), n_(r[12]) === 'edited' ? 'edit' : 'new', r[0], r[1], r[2], r[3], r[4],
          'Log पुन्हा बनवला (Aadhaar Data वरून)' + (s_(r[13]) ? '' : ' – वेळ माहीत नाही')]); fromData++; }
      const hv = sh_('Edit History', HH).getDataRange().getValues();
      for(let i = 1; i < hv.length; i++){ const r = hv[i];
        if(n_(r[2]).indexOf('edited') !== 0) continue;
        const t = new Date(s_(r[0]).replace(' ', 'T') + ':00+05:30');
        push([isNaN(t.getTime()) ? new Date() : t, s_(r[1]), 'edit', r[3], r[4], r[5], r[6], r[7], 'Edit History वरून']); fromData++; }
    }
    if(add.length) lg.getRange(lg.getLastRow() + 1, 1, add.length, LH.length).setValues(add);
    return {added:add.length, fromOldTab:fromOld, fromData:fromData};
  } finally { lock.releaseLock(); }
}
