// Run setup_ once from the bound script editor. The student roster is already filled.
const headers = {
 'Student list table':['Year','Name','Subject','Location','Subject list','StudentID','Status'],
 IE_Teachers:['Code','FullName'],
 IE_Classes:['ClassID','Subject','Day','Time','TeacherCode'],
 IE_Enrolments:['StudentID','ClassID'],
 IE_Attendance:['StudentID','ClassID','Month','Session','Mark','Reflection','UpdatedBy','UpdatedUTC'],
 IE_Accounts:['Username','Role','PasswordHash']
}
function doGet(){return HtmlService.createHtmlOutput(iePage_()).setTitle('IE attendance app').addMetaTag('viewport','width=device-width, initial-scale=1')}
function onOpen(){SpreadsheetApp.getUi().createMenu('IE attendance').addItem('Create or reset account','account_').addItem('Review weekly tabs','review_').addToUi()}
function setup_(){
 const ss=SpreadsheetApp.getActiveSpreadsheet()
 if(!ss||(PropertiesService.getScriptProperties().getProperty('sheet')&&ss.getId()!==PropertiesService.getScriptProperties().getProperty('sheet')))throw Error('Open Apps Script from the new spreadsheet.')
 const roster=ss.getSheetByName('Student list table')
 if(!roster||roster.getLastRow()<2)throw Error('Missing student roster')
 roster_(roster.getRange(2,1,roster.getLastRow()-1,7).getDisplayValues(),[],[])
 PropertiesService.getScriptProperties().setProperty('sheet',ss.getId())
 for(const [name,h] of Object.entries(headers)){
  const existing=ss.getSheetByName(name)
  if(existing){
   if(name==='Student list table'){
    const range=existing.getRange('A1:G1')
    const fields=range.getDisplayValues()[0]
    if(fields.some((v,i)=>v!==h[i]&&(i<5||v))||range.getFormulas()[0].slice(5).some(Boolean))throw Error('Check Student list table headers and reserve F/G for StudentID and Status')
    if(!fields[5]||!fields[6]){
     for(let i=5;i<7;i++)if(!fields[i]&&!existing.getRange(1,i+1,existing.getMaxRows(),1).isBlank())throw Error('Reserve empty columns F and G')
     existing.getRange('F1:G1').setValues([h.slice(5)])
    }
   }
   continue
  }
  const s=ss.insertSheet(name)
  s.getRange(1,1,s.getMaxRows(),h.length).setNumberFormat('@')
  s.appendRow(h)
  s.setFrozenRows(1)
  s.getRange(1,1,1,h.length).setBackground('#18453f').setFontColor('white')
  s.setColumnWidths(1,h.length,165)
 }
 onOpen()
}
function tab_(n){return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('sheet')).getSheetByName(n)}
function rows_(n){
 const a=tab_(n).getDataRange().getDisplayValues()
 if(JSON.stringify(a.shift())!==JSON.stringify(headers[n]))throw Error('Check headers in '+n)
 return a
}
function hash_(s){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s))}
function account_(){
 const ui=SpreadsheetApp.getUi(),u=ui.prompt('Username to create or reset').getResponseText().trim().toLowerCase()
 if(!/^[a-z0-9._-]{2,50}$/.test(u))return ui.alert('Invalid username')
 const role=ui.prompt('Enter teacher or viewer').getResponseText().trim()
 if(!['teacher','viewer'].includes(role))return
 const a=rows_('IE_Accounts'),i=a.findIndex(r=>r[0]===u)
 if(i>=0 && ui.alert('Reset '+u+'?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return
 const p=Utilities.getUuid().replace(/-/g,'')
 tab_('IE_Accounts').getRange(i<0?a.length+2:i+2,1,1,3).setValues([[u,role,protect_(p)]])
 ui.alert('Copy this password now and share privately with '+u+'\n'+p)
}
function login(user,p){
 if(!PropertiesService.getScriptProperties().getProperty('sheet'))throw Error('Administrator must run setup_ first.')
 const u=String(user).trim().toLowerCase(),a=rows_('IE_Accounts').find(r=>r[0]===u)
 if(!u||!a||!matches_(p,a[2]))throw Error('Check your IE username and app password or ask the administrator to reset your IE account.')
 const t=Utilities.getUuid()+Utilities.getUuid()
 CacheService.getScriptCache().put(t,JSON.stringify(a),14400)
 return t
}
function logout(t){CacheService.getScriptCache().remove(t)}
function sync(t,m,edit){
 const cache=CacheService.getScriptCache(),v=cache.get(t)
 if(!v||!/^\d{4}-(0[1-9]|1[012])$/.test(m))throw Error('Please sign in again')
 const a=rows_('IE_Accounts').find(r=>JSON.stringify(r)===v)
 if(!a||!['teacher','viewer'].includes(a[1]))throw Error('Please sign in again')
 const teacher=a[1]==='teacher'
 const lock=LockService.getScriptLock()
 lock.waitLock(10000)
 try{
 const read=n=>rows_(n).filter(r=>r[0])
 const classes=read('IE_Classes'),codes=read('IE_Teachers'),all=rows_('IE_Attendance')
 const {students,links}=roster_(rows_('Student list table'),classes,read('IE_Enrolments'))
 if(edit){
 const {s,c,k,mark,note,previous}=edit
 if(!teacher||!links.some(r=>r[0]===s&&r[1]===c)||![1,2,3,4].includes(k)||!['','Present','Absent','Late','Excused'].includes(mark)||typeof note!=='string'||note.length>2000)throw Error('Invalid edit')
 const i=all.findIndex(r=>r[0]===s&&r[1]===c&&r[2]===m&&r[3]===String(k))
 if(JSON.stringify(all[i]||null)!==JSON.stringify(previous))throw Error('Record changed. Close and refresh before editing.')
 const row=[s,c,m,String(k),mark,note,a[0],new Date().toISOString()]
 tab_('IE_Attendance').getRange(i<0?all.length+2:i+2,1,1,8).setValues([row.map(x=>/^[=']/.test(x)?"'"+x:x)])
 SpreadsheetApp.flush()
 all[i<0?all.length:i]=row
 }
 return {user:a[0],teacher,students,classes,codes,links,records:all.filter(r=>r[2]===m).map(r=>teacher?r:r.slice(0,5))}
 }finally{lock.releaseLock()}
}

// Read only the original weekly tabs. Never write back to these ranges.
function scan_(name,grid){
 const days={MO:'Monday',TU:'Tuesday',WE:'Wednesday',TH:'Thursday',FR:'Friday'}
 const id=name.trim(),day=days[id.slice(-2)]
 if(!day)return []
 const cell=(r,c)=>String(grid[r-1]?.[c-1]||'').trim()
 const flag=reason=>[[reason,id,day,'','','','','','','','']]
 if(id.startsWith('1TO1')||cell(10,3)!=='JANUARY'||!cell(12,2).includes("Student's Name"))return flag('Manual layout')
 const result=[]
 for(let r=13;r<=grid.length;r++){
  if(/^total|^reflection/i.test(cell(r,2)))return result.length?result:flag('Empty class')
  if(!cell(r,2))continue
  if(!Number.isInteger(Number(cell(r,1)))||Number(cell(r,1))<1)return flag('Check numbering')
  result.push([cell(1,4)===id?'Review':'Check class code',id,day,cell(2,4),cell(5,4),id.slice(0,-2),cell(4,4),cell(3,4),cell(6,4),cell(r,2),String(r)])
 }
 return flag('Missing total')
}
function review_(){
 const ss=SpreadsheetApp.getActiveSpreadsheet()
 const rows=[['Check','ClassID','Day','Subject','Time','Suggested code','Teacher in source','Class year','Venue','Student name','Source row']]
 for(const tab of ss.getSheets()){
  const name=tab.getName()
  if(!/^[A-Z0-9]+(MO|TU|WE|TH|FR)$/.test(name.trim()))continue
  rows.push(...scan_(name,tab.getRange(1,1,Math.min(100,tab.getMaxRows()),6).getDisplayValues()))
 }
 const dest=ss.insertSheet('IE_Review_'+Date.now())
 dest.getRange(1,1,rows.length,11).setNumberFormat('@').setValues(rows.map(row=>row.map(x=>/^[=']/.test(x)?"'"+x:x)))
 dest.setFrozenRows(1)
 dest.setColumnWidths(1,11,155)
 dest.getRange('A1:K1').setBackground('#18453f').setFontColor('white')
}

function roster_(rows,classes,enrolled){
 const towns=['Kluang','Batu Pahat','Yong Peng','Simpang Rengam']
 const key=v=>v.toLowerCase().replace(/\s/g,'')
 const students=[],links=[],seen=new Set()
 rows.forEach(([year,name,subject,home,list,id,status],i)=>{
  if(!name.trim())return
  id=id.trim()
  if(!id||seen.has(id))throw Error('Enter a unique StudentID in F'+(i+2))
  seen.add(id)
  const town=towns.find(t=>key(t)===key(home).replace('renggam','rengam'))
  
  students.push([id,name,year,town||home||'—',status||'Unconfirmed',subject||list])
  const ids=new Set(enrolled.filter(r=>r[0]===id).map(r=>r[1]))
  for(const code of list.split(/[,;\n]/)){
   const c=classes.find(r=>key(r[0])===key(code))
   if(c)ids.add(c[0])
  }
  for(const cid of ids)links.push([id,cid])
 })
 return {students,links}
}


function protect_(p){
 const lib=bcrypt_()
 const bytes=Utilities.getUuid().replace(/-/g,'').match(/../g).map(x=>parseInt(x,16))
 return 'v2:'+lib.hashSync(hash_(p),'$2b$10$'+lib.encodeBase64(bytes,16))
}
function matches_(p,stored){
 if(typeof p!=='string'||!p||p.length>256||!stored)return false
 return stored.startsWith('v2:')?bcrypt_().compareSync(hash_(p),stored.slice(3)):stored===hash_(p)
}
function changePassword(t,current,next){
 const cache=CacheService.getScriptCache()
 const session=cache.get(t)
 if(!session)throw Error('Session expired. Sign in again.')
 if(typeof next!=='string'||next.length<12||next.length>128||next.trim()!==next||next===current)throw Error('Choose a different password of 12–128 characters without leading or trailing spaces.')
 const find=()=>rows_('IE_Accounts').findIndex(r=>JSON.stringify(r)===session)
 if(find()<0)throw Error('Please sign in again.')
 if(!matches_(current,JSON.parse(session)[2]))throw Error('Current IE password is incorrect.')
 const value=protect_(next), lock=LockService.getScriptLock()
 lock.waitLock(10000)
 try{
  const i=find()
  if(i<0||cache.get(t)!==session)throw Error('Please sign in again.')
  tab_('IE_Accounts').getRange(i+2,3).setValue(value)
  SpreadsheetApp.flush()
  cache.remove(t)
  return true
 }finally{lock.releaseLock()}
}
function iePage_(){return [
"<!doctype html><html lang=en><head><meta charset=utf-8><meta name=viewport content=\"width=device-width,initial-scale=1\"><title>IE attendance app</title>",
"<style>",
"*{box-sizing:border-box}body{margin:0;background:#f4f6f5;color:#193631;font:15px/1.5 system-ui}header{background:#113d37;color:white}main,header div{max-width:1220px;padding:22px 4%;margin:auto}.flex,nav{display:flex;align-items:center;gap:12px;flex-wrap:wrap}.grow{flex:1}strong{background:#cafa86;color:#15392d;padding:7px 10px;border-radius:12px;font-size:19px}header b{font-size:18px}button,input,select,textarea{font:inherit;padding:10px 14px;border:1px solid #d8e1dd;border-radius:10px;background:white;color:inherit;max-width:100%}button,select{cursor:pointer}button:hover{border-color:#43876f}button:disabled{cursor:default}button.active,.primary{background:#176452;color:white;border-color:#176452}header button{background:transparent;border-color:#ffffff55}h1{font-size:32px;letter-spacing:-1px;margin:16px 0}small,.muted{color:#59736e;display:block}article,dialog,.panel{background:white;border:1px solid #dfe6e2;border-radius:16px;padding:22px}article{flex:1;min-width:135px}article b{display:block;font-size:30px}article:first-child{background:#def4cf}nav{margin:24px 0 14px}#days{margin:16px 0}#days button{font-size:14px;padding:7px 12px}.scroll{overflow:auto;padding:0}table{border-collapse:collapse;width:100%;text-align:left;white-space:nowrap}th,td{padding:15px 17px;border-bottom:1px solid #edf0ed}th{background:#e9efeb;color:#4a655f;font-size:13px}td button{padding:8px 10px;font-size:14px}.Present,.Active{background:#dcf6e9;color:#12664d}.Absent{background:#ffe5df;color:#a33322}.Late{background:#fff1cc;color:#865206}.Excused{background:#e6ebff;color:#304e98}span.badge{border-radius:20px;padding:5px 10px;font-size:13px}dialog,#loginBox{width:min(430px,94vw);margin:auto;color:inherit}dialog::backdrop{background:#102f2c77}label{display:block;margin:15px 0}label>*{width:100%;display:block;margin-top:5px}#loginBox{margin:8vh auto}#error,#problem{color:#ac3123}#codes{margin:20px 0}#codes span{margin-right:22px;display:inline-block}#query{min-width:190px}h2{margin:0}#hint{margin:12px 0} @media(max-width:650px){main{padding:12px}article{padding:12px;min-width:95px;font-size:12px}article b{font-size:24px}h1{font-size:26px}td,th{padding:10px}header b{font-size:15px}}",
"</style></head><body>",
"<header id=branding><div><strong>IE</strong> Attendance</div></header><section class=panel id=loginBox><h1>IE staff sign-in</h1><p>Use your IE username and the password issued by the attendance administrator. Never enter your Google password here.</p><small>IE \u00b7 Staff portal 2.5</small><label>Username<input id=username required autocomplete=username></label><label>Password<input id=password type=password required autocomplete=current-password></label><button type=button id=enter class=primary>Sign in</button><p role=status id=error>S0 \u00b7 If this stays visible, JavaScript did not start. Check Chrome site permissions for Apps Script.</p></section><script>",
";(function(){",
" var byId=function(id){return document.getElementById(id)};",
" var msg=byId('error');",
" msg.textContent='S1 \u00b7 Starting staff sign-in\u2026';",
" window.addEventListener('error',function(event){",
"  var box=byId('loginBox').hidden?byId('fault'):msg;",
"  if(box){box.hidden=false;box.textContent='S2 \u00b7 '+(event.message||'Script error')+' (line '+event.lineno+')';}",
" });",
" byId('enter').onclick=function(){msg.textContent='S3 \u00b7 Sign-in controls did not load.';};",
"})();",
"</script>",
"<script>",
";(function(){",
"const $=id=>document.getElementById(id),demo=false;",
"async function call(name,...args){",
" if(!demo)return new Promise((resolve,reject)=>{",
" const timer=setTimeout(()=>reject(Error('Request timed out. Refresh and check the latest records before retrying.')),45000)",
" const runner=window.google.script.run.withSuccessHandler(v=>{clearTimeout(timer);resolve(v)}).withFailureHandler(e=>{clearTimeout(timer);reject(e)})",
" if(name==='login')runner.login(...args)",
" else if(name==='sync')runner.sync(...args)",
" else if(name==='logout')runner.logout(...args)",
" else if(name==='changePassword')runner.changePassword(...args)",
" else reject(Error('Unknown operation'))",
" })",
"}",
"$('enter').onclick=async ()=>{",
" const btn=$('enter')",
" if(btn.disabled)return",
" if(!$('username').value.trim()||!$('password').value.trim()){",
"  $('error').textContent='Enter both your IE username and password.'",
"  return",
" }",
" btn.disabled=true",
" btn.textContent='Connecting\u2026'",
" $('error').textContent='Connecting to Google Apps Script\u2026'",
" try{",
"  for(let i=0;i<40;i++){",
"   if(window.google && window.google.script && window.google.script.run)break",
"   await new Promise(done=>setTimeout(done,200))",
"  }",
"  if(!(window.google && window.google.script && window.google.script.run))throw Error('Google connection unavailable. Open the school app link in Chrome and try again.')",
"  btn.textContent='Signing in\u2026'",
"  $('error').textContent='Checking IE account\u2026'",
"",
"  const session=await call('login',$('username').value,$('password').value.trim())",
"  $('error').textContent='Signed in. Loading student records\u2026'",
"  let startupError=''",
"  if(typeof window.startIE==='function'){",
"   try{",
"    await window.startIE(session)",
"    if(!$('app').hidden){",
"     $('error').textContent=''",
"     $('directory').click()",
"    }",
"    return",
"   }catch(err){",
"    startupError=String(err.message||err)",
"    clearInterval(window.ieRefresh)",
"    const failed=document.getElementById('ieWorkspace')",
"    if(failed)failed.remove()",
"    $('branding').hidden=false",
"    $('loginBox').hidden=false",
"   }",
"  }",
"  {",
"   const d=new Date()",
"   const month=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')",
"   const roster=await call('sync',session,month,null)",
"   const area=document.createElement('section')",
"   area.className='panel'",
"   const message=document.createElement('p')",
"   message.textContent='Student directory \u00b7 Read-only recovery view. Reload for attendance editing.'",
"   const search=document.createElement('input')",
"   search.placeholder='Search student or class'",
"   const results=document.createElement('div')",
"   const exit=document.createElement('button')",
"   exit.textContent='Sign out'",
"   area.append(message,search,exit,results)",
"   document.body.appendChild(area)",
"   const draw=function(){",
"    results.textContent=''",
"    for(const row of roster.students){",
"     const ids=roster.links.filter(pair=>pair[0]===row[0]).map(pair=>pair[1])",
"     const details=roster.classes.filter(c=>ids.includes(c[0])).map(c=>c.join(' ')).join(', ')",
"     const line=[row[1],row[2],row[3],details||row[5],row[4]].filter(Boolean).join(' \u00b7 ')",
"     if(line.toLowerCase().includes(search.value.toLowerCase())){",
"      const item=document.createElement('p')",
"      item.textContent=line",
"      results.appendChild(item)",
"     }",
"    }",
"   }",
"   search.oninput=draw",
"   const clear=function(){area.remove();$('loginBox').hidden=false;call('logout',session).catch(()=>{})}",
"   const timer=setTimeout(clear,60000)",
"   exit.onclick=function(){clearTimeout(timer);clear()}",
"   message.textContent+=' Signs out after one minute. '+startupError",
"   draw()",
"   $('loginBox').hidden=true",
"   return",
"  }",
" }catch(e){$('error').textContent='IE sign-in failed. '+(e.message||e)}",
" finally{btn.textContent='Sign in';btn.disabled=false;$('password').value=''}",
"}",
"$('loginBox').onkeydown=e=>{if(e.key==='Enter'&&e.target.tagName==='INPUT'){e.preventDefault();$('enter').click()}}",
"",
"$('error').textContent=''",
"})();",
"</script>",
"<script>",
"(function(){",
"var __defProp = Object.defineProperty;",
"var __defProps = Object.defineProperties;",
"var __getOwnPropDescs = Object.getOwnPropertyDescriptors;",
"var __getOwnPropSymbols = Object.getOwnPropertySymbols;",
"var __hasOwnProp = Object.prototype.hasOwnProperty;",
"var __propIsEnum = Object.prototype.propertyIsEnumerable;",
"var __defNormalProp = (obj, key, value) => key in obj ? __defProp(obj, key, { enumerable: true, configurable: true, writable: true, value }) : obj[key] = value;",
"var __spreadValues = (a, b) => {",
"  for (var prop in b || (b = {}))",
"    if (__hasOwnProp.call(b, prop))",
"      __defNormalProp(a, prop, b[prop]);",
"  if (__getOwnPropSymbols)",
"    for (var prop of __getOwnPropSymbols(b)) {",
"      if (__propIsEnum.call(b, prop))",
"        __defNormalProp(a, prop, b[prop]);",
"    }",
"  return a;",
"};",
"var __spreadProps = (a, b) => __defProps(a, __getOwnPropDescs(b));",
"window.startIE = async function(session) {",
"  if (window.ieRefresh) clearInterval(window.ieRefresh);",
"  const previous=document.getElementById('ieWorkspace');",
"  if(previous) previous.remove();",
"  const workspace=document.createElement('div');",
"  workspace.id='ieWorkspace';",
"  workspace.hidden=true;",
"  workspace.innerHTML=\"\\x3cheader>\\x3cdiv class=flex>\\x3cstrong>IE\\x3c/strong>\\x3cb class=grow>Attendance\\x3c/b>\\x3cspan id=who>\\x3c/span>\\x3cbutton id=out hidden>Sign out\\x3c/button>\\x3c/div>\\x3c/header>\\n\\x3cdialog id=pwDialog>\\x3cform id=pwForm>\\x3ch2>Change IE password\\x3c/h2>\\n\\x3cp>Use 12\\u2013128 characters. Choose a password unique to this app.\\x3c/p>\\n\\x3clabel>Current IE password\\x3cinput type=password id=pwOld required autocomplete=current-password>\\x3c/label>\\n\\x3clabel>New password\\x3cinput type=password id=pwNew required minlength=12 maxlength=128 autocomplete=new-password>\\x3c/label>\\n\\x3clabel>Confirm new password\\x3cinput type=password id=pwAgain required minlength=12 maxlength=128 autocomplete=new-password>\\x3c/label>\\n\\x3cp id=pwMsg role=alert>\\x3c/p>\\x3cbutton id=pwCancel type=button>Cancel\\x3c/button> \\x3cbutton class=primary id=pwSave>Save password\\x3c/button>\\x3c/form>\\x3c/dialog>\\n\\x3cmain hidden id=app>\\x3cbutton id=pwOpen>Change password\\x3c/button>\\n\\x3cdiv class=flex>\\x3ch1 class=grow id=titleText>Monthly attendance\\x3c/h1>\\x3cinput type=month id=month aria-label=Month>\\x3cbutton id=refresh>\\u21bb Refresh\\x3c/button>\\x3c/div>\\n\\x3cdiv class=flex id=stats>\\x3c/div>\\n\\x3cnav>\\x3cbutton class=active id=register>Attendance\\x3c/button>\\x3cbutton id=directory>Student directory\\x3c/button>\\x3c/nav>\\n\\x3cdiv class=flex>\\x3cinput class=grow type=search id=query placeholder=\\\"Search student, subject, location or teacher\\\" aria-label=Search>\\x3cselect id=town aria-label=\\\"Home location\\\">\\x3coption value=\\\"\\\">All home locations\\x3c/option>\\x3c/select>\\x3cselect id=subject aria-label=Subject>\\x3c/select>\\x3cselect id=statusFilter aria-label=Status>\\x3c/select>\\x3c/div>\\n\\x3cdiv class=flex id=days>\\x3c/div>\\x3cdiv class=\\\"scroll panel\\\" id=grid>\\x3c/div>\\x3csmall id=hint>\\x3c/small>\\n\\x3cdiv class=panel id=codes>\\x3c/div>\\x3c/main>\\n\\x3cdialog id=editor>\\x3cform id=editForm>\\x3ch2 id=student>\\x3c/h2>\\x3cp id=detail>\\x3c/p>\\x3clabel>Attendance\\x3cselect id=mark>\\x3coption value=\\\"\\\">Unmarked\\x3c/option>\\x3coption>Present\\x3c/option>\\x3coption>Absent\\x3c/option>\\x3coption>Late\\x3c/option>\\x3coption>Excused\\x3c/option>\\x3c/select>\\x3c/label>\\x3clabel>Teacher reflection\\x3ctextarea id=note rows=5 maxlength=2000>\\x3c/textarea>\\x3c/label>\\x3cp id=problem>\\x3c/p>\\x3cdiv class=flex>\\x3cbutton type=button id=cancel>Cancel\\x3c/button>\\x3cbutton class=primary id=save>Save changes\\x3c/button>\\x3c/div>\\x3c/form>\\x3c/dialog>\\n\";",
"  document.body.appendChild(workspace);",
"  const missing=[\"who\", \"out\", \"pwDialog\", \"pwForm\", \"pwOld\", \"pwNew\", \"pwAgain\", \"pwMsg\", \"pwCancel\", \"pwSave\", \"app\", \"pwOpen\", \"titleText\", \"month\", \"refresh\", \"stats\", \"register\", \"directory\", \"query\", \"town\", \"subject\", \"statusFilter\", \"days\", \"grid\", \"hint\", \"codes\", \"editor\", \"editForm\", \"student\", \"detail\", \"mark\", \"note\", \"problem\", \"cancel\", \"save\"].filter(id=>!workspace.querySelector('#'+id));",
"  if(missing.length) {",
"    workspace.remove();",
"    throw Error('Missing dashboard controls: '+missing.join(', '));",
"  }",
"",
"  const $ = (id) => document.getElementById(id), esc = (x) => String(x != null ? x : \"\").replaceAll(\"&\", \"&amp;\").replaceAll(\"\\x3c\", \"&lt;\").replaceAll(\">\", \"&gt;\").replaceAll('\"', \"&quot;\");",
"  const demo = false, days = [\"All days\", \"Monday\", \"Tuesday\", \"Wednesday\", \"Thursday\", \"Friday\"], slots = [1, 2, 3, 4];",
"  let token = session, data, day = days[0], list = false, selection, busy = false, updated = \"\";",
"  const today = /* @__PURE__ */ new Date(), initial = today.getFullYear() + \"-\" + String(today.getMonth() + 1).padStart(2, \"0\");",
"  $(\"month\").value = initial;",
"  const towns = [\"Kluang\", \"Batu Pahat\", \"Yong Peng\", \"Simpang Rengam\"];",
"  $(\"town\").options.length = 1;",
"  for (const town of towns) $(\"town\").add(new Option(town, town));",
"  async function call(name, ...args) {",
"    if (!demo) return new Promise((resolve, reject) => {",
"      const timer = setTimeout(() => reject(Error(\"Request timed out. Refresh and check the latest records before retrying.\")), 45e3);",
"      const runner = window.google.script.run.withSuccessHandler((v) => {",
"        clearTimeout(timer);",
"        resolve(v);",
"      }).withFailureHandler((e) => {",
"        clearTimeout(timer);",
"        reject(e);",
"      });",
"      if (name === \"login\") runner.login(...args);",
"      else if (name === \"sync\") runner.sync(...args);",
"      else if (name === \"logout\") runner.logout(...args);",
"      else if (name === \"changePassword\") runner.changePassword(...args);",
"      else reject(Error(\"Unknown operation\"));",
"    });",
"  }",
"  function options(id, values, label) {",
"    const old = $(id).value;",
"    $(id).innerHTML = '\\x3coption value=\"\">' + label + \"\\x3c/option>\" + [...new Set(values)].sort().map((v) => \"\\x3coption>\" + esc(v) + \"\\x3c/option>\").join(\"\");",
"    $(id).value = values.includes(old) ? old : \"\";",
"  }",
"  async function load(edit) {",
"    if (busy) return;",
"    busy = true;",
"    for (const id of [\"month\", \"refresh\", \"save\", \"cancel\", \"out\"]) $(id).disabled = true;",
"    try {",
"      const m = $(\"month\").value || initial;",
"      data = await call(\"sync\", token, m, edit != null ? edit : null);",
"      $(\"month\").value = m;",
"      $(\"editor\").close();",
"      $(\"who\").textContent = (demo ? \"Demo \\xB7 \" : \"\") + data.user + \" \\xB7 \" + (data.teacher ? \"Teacher\" : \"Viewer\");",
"      options(\"subject\", data.classes.map((c) => c[1]), \"All subjects\");",
"      options(\"statusFilter\", data.students.map((s) => s[4]), \"All statuses\");",
"      updated = (/* @__PURE__ */ new Date()).toLocaleTimeString();",
"      render();",
"      $(\"app\").hidden = $(\"out\").hidden = false;",
"      $(\"loginBox\").hidden = true;",
"      window.scrollTo(0, 0);",
"    } catch (err) {",
"      if (edit) $(\"problem\").textContent = err.message;",
"      else {",
"        $(\"error\").textContent = \"Could not load records. \" + (err.message || err);",
"        $(\"app\").hidden = true;",
"        $(\"loginBox\").hidden = false;",
"        token = null;",
"      }",
"    } finally {",
"      busy = false;",
"      for (const id of [\"month\", \"refresh\", \"save\", \"cancel\", \"out\"]) $(id).disabled = false;",
"    }",
"  }",
"  $(\"out\").onclick = () => {",
"    call(\"logout\", token).catch(() => {",
"    });",
"    token = data = null;",
"    $(\"grid\").innerHTML = $(\"codes\").innerHTML = $(\"who\").textContent = $(\"error\").textContent = \"\";",
"    $(\"app\").hidden = $(\"out\").hidden = true;",
"    $(\"loginBox\").hidden = false;",
"    $(\"query\").value = \"\";",
"    clearInterval(window.ieRefresh);",
"    $('branding').hidden=false;",
"    workspace.remove();",
"  };",
"  function render() {",
"    const { students, classes, codes, links, records, teacher } = data;",
"    const names = new Map(codes), byId = new Map(classes.map((c) => [c[0], c])), q = $(\"query\").value.trim().toLowerCase();",
"    const rec = (s, c, k) => records.find((r) => r[0] === s && r[1] === c && +r[3] === k);",
"    let rows = [], count = 0, total = 0, marked = 0, actions = [];",
"    for (const st of students) {",
"      const [s, n, y, l, status] = st;",
"      if ($(\"town\").value && l !== $(\"town\").value) continue;",
"      if ($(\"statusFilter\").value && status !== $(\"statusFilter\").value) continue;",
"      const cs = links.filter((a) => a[0] === s).map((a) => byId.get(a[1])).filter(Boolean);",
"      const match = (c) => [...st, ...c, names.get(c[4])].some((v) => String(v || \"\").toLowerCase().replace(/\\s/g, \"\").includes(q.replace(/\\s/g, \"\")));",
"      const filtered = cs.filter((c) => (day === days[0] || c[2] === day) && (!$(\"subject\").value || c[1] === $(\"subject\").value) && match(c));",
"      if (!filtered.length && !(list && !cs.length && day === days[0] && !$(\"subject\").value && match([]))) continue;",
"      count++;",
"      const base = \"\\x3ctd>\\x3cb>\" + esc(n) + \"\\x3c/b>\\x3csmall>\" + esc(s) + \" \\xB7 \" + esc(y) + \"\\x3c/small>\\x3c/td>\";",
"      const desc = (c) => esc(c[1]) + \"\\x3csmall>\" + esc(c.slice(2).join(\" \\xB7 \")) + \"\\x3c/small>\";",
"      if (list) rows.push(base + \"\\x3ctd>\" + esc(l) + \"\\x3c/td>\\x3ctd>\" + (cs.map(desc).join(\"\") || esc(st[5]) || \"\\u2014\") + '\\x3c/td>\\x3ctd>\\x3cspan class=\"badge ' + (status === \"Active\" ? \"Active\" : \"\") + '\">' + esc(status) + \"\\x3c/span>\\x3c/td>\");",
"      for (const c of filtered) {",
"        total++;",
"        const cells = slots.map((k) => {",
"          const r = rec(s, c[0], k), v = (r == null ? void 0 : r[4]) || \"\";",
"          if (v) marked++;",
"          const i = actions.push(() => {",
"            if (busy || !teacher) return;",
"            selection = { s, c: c[0], k, previous: r || null };",
"            $(\"student\").textContent = n;",
"            $(\"detail\").textContent = c[1] + \" \\xB7 \" + $(\"month\").value + \" \\xB7 Class \" + k;",
"            $(\"mark\").value = v;",
"            $(\"note\").value = (r == null ? void 0 : r[5]) || \"\";",
"            $(\"problem\").textContent = \"\";",
"            $(\"editor\").showModal();",
"          }) - 1;",
"          return \"\\x3ctd>\\x3cbutton \" + (teacher ? \"\" : \"disabled \") + 'data-i=\"' + i + '\" class=\"' + esc(v) + '\">' + esc(v || \"\\u2014\") + ((r == null ? void 0 : r[5]) ? \" \\u2022\" : \"\") + \"\\x3c/button>\\x3c/td>\";",
"        }).join(\"\");",
"        if (!list) rows.push(base + \"\\x3ctd>\" + desc(c) + \"\\x3c/td>\" + cells);",
"      }",
"    }",
"    $(\"stats\").innerHTML = [[\"Total students\", students.length], [\"Matching students\", count], [\"Class enrolments\", total], [\"Sessions marked\", marked + \" / \" + total * 4]].map(([l, v]) => \"\\x3carticle>\" + l + \"\\x3cb>\" + v + \"\\x3c/b>\\x3c/article>\").join(\"\");",
"    $(\"days\").innerHTML = days.map((d) => '\\x3cbutton class=\"' + (day === d ? \"active\" : \"\") + '\">' + d + \"\\x3c/button>\").join(\"\");",
"    $(\"grid\").innerHTML = rows.length ? \"\\x3ctable>\\x3cthead>\\x3ctr>\" + (list ? [\"Student\", \"Home location\", \"All subjects\", \"Status\"] : [\"Student\", \"Subject & teacher\", ...slots.map((k) => \"Class \" + k)]).map((h) => \"\\x3cth>\" + h + \"\\x3c/th>\").join(\"\") + \"\\x3c/tr>\\x3c/thead>\\x3ctbody>\" + rows.map((r) => \"\\x3ctr>\" + r + \"\\x3c/tr>\").join(\"\") + \"\\x3c/tbody>\\x3c/table>\" : \"\\x3carticle>No matching students\\x3c/article>\";",
"    $(\"grid\").onclick = (e) => {",
"      var _a;",
"      return (_a = actions[e.target.dataset.i]) == null ? void 0 : _a.call(actions);",
"    };",
"    $(\"hint\").textContent = (list ? \"Directory shows all classes for each matching student.\" : teacher ? \"Select a session to edit. A dot indicates a reflection.\" : \"Read-only attendance.\") + \" \\xB7 \" + (demo ? \"Local demo\" : \"Last refreshed \" + updated);",
"    $(\"codes\").innerHTML = \"\\x3cb>Teacher codes\\x3c/b>\\x3cp>\" + codes.map(([a, b]) => \"\\x3cspan>\\x3cb>\" + esc(a) + \"\\x3c/b> \\xB7 \" + esc(b) + \"\\x3c/span>\").join(\"\") + \"\\x3c/p>\";",
"  }",
"  $(\"days\").onclick = (e) => {",
"    if (e.target.tagName === \"BUTTON\") {",
"      day = e.target.textContent;",
"      render();",
"    }",
"  };",
"  for (const id of [\"directory\", \"register\"]) $(id).onclick = () => {",
"    list = id === \"directory\";",
"    $(\"directory\").classList.toggle(\"active\", list);",
"    $(\"register\").classList.toggle(\"active\", !list);",
"    $(\"titleText\").textContent = list ? \"Student directory\" : \"Monthly attendance\";",
"    render();",
"  };",
"  for (const id of [\"town\", \"query\", \"subject\", \"statusFilter\"]) $(id).oninput = render;",
"  $(\"month\").onchange = $(\"refresh\").onclick = () => load();",
"  $(\"cancel\").onclick = () => $(\"editor\").close();",
"  $(\"editor\").oncancel = (e) => {",
"    if (busy) e.preventDefault();",
"  };",
"  $(\"editForm\").onsubmit = (e) => {",
"    e.preventDefault();",
"    load(__spreadProps(__spreadValues({}, selection), { mark: $(\"mark\").value, note: $(\"note\").value }));",
"  };",
"  $(\"pwOpen\").onclick = () => {",
"    if (!busy) {",
"      $(\"pwMsg\").textContent = \"\";",
"      $(\"pwDialog\").showModal();",
"    }",
"  };",
"  $(\"pwCancel\").onclick = () => $(\"pwDialog\").close();",
"  $(\"pwDialog\").onclose = () => $(\"pwForm\").reset();",
"  $(\"pwDialog\").oncancel = (e) => {",
"    if ($(\"pwSave\").disabled) e.preventDefault();",
"  };",
"  $(\"pwForm\").onsubmit = async (e) => {",
"    e.preventDefault();",
"    if ($(\"pwNew\").value !== $(\"pwAgain\").value) {",
"      $(\"pwMsg\").textContent = \"New passwords do not match.\";",
"      return;",
"    }",
"    $(\"pwSave\").disabled = $(\"pwCancel\").disabled = true;",
"    $(\"pwMsg\").textContent = \"Saving\\u2026\";",
"    try {",
"      await call(\"changePassword\", token, $(\"pwOld\").value, $(\"pwNew\").value);",
"      $(\"pwDialog\").close();",
"      $(\"out\").click();",
"      $(\"error\").textContent = \"Password changed. Sign in with your new IE password.\";",
"    } catch (err) {",
"      $(\"pwMsg\").textContent = err.message || String(err);",
"    } finally {",
"      $(\"pwSave\").disabled = $(\"pwCancel\").disabled = false;",
"    }",
"  };",
"  if (window.ieRefresh) clearInterval(window.ieRefresh);",
"  window.ieRefresh = setInterval(() => {",
"    if (!$(\"pwDialog\").open && token && !document.hidden && !$(\"editor\").open) load();",
"  }, 6e4);",
"  await load();",
"  if(token){",
"   workspace.hidden=false;",
"   $('branding').hidden=true;",
"  }",
"};",
"",
"})();",
"</script>",
"<aside id=\"fault\" role=\"alert\" hidden style=\"background:white;padding:20px;color:#932818\"></aside>",
"</body></html>"].join('\n')}
/* bcryptjs 3.0.3
bcrypt.js
---------
Copyright (c) 2012 Nevins Bartolomeo <nevins.bartolomeo@gmail.com>
Copyright (c) 2012 Shane Girish <shaneGirish@gmail.com>
Copyright (c) 2025 Daniel Wirtz <dcode@dcode.io>

Redistribution and use in source and binary forms, with or without
modification, are permitted provided that the following conditions
are met:
1. Redistributions of source code must retain the above copyright
   notice, this list of conditions and the following disclaimer.
2. Redistributions in binary form must reproduce the above copyright
   notice, this list of conditions and the following disclaimer in the
   documentation and/or other materials provided with the distribution.
3. The name of the author may not be used to endorse or promote products
   derived from this software without specific prior written permission.

THIS SOFTWARE IS PROVIDED BY THE AUTHOR ``AS IS'' AND ANY EXPRESS OR
IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED WARRANTIES
OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE DISCLAIMED.
IN NO EVENT SHALL THE AUTHOR BE LIABLE FOR ANY DIRECT, INDIRECT,
INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING, BUT
NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES; LOSS OF USE,
DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY
THEORY OF LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT
(INCLUDING NEGLIGENCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF
THIS SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.
*/
function bcrypt_(){const globalThis={},setTimeout=()=>{throw Error("Async not supported")};const exports=undefined,define=undefined;
(function(e,r){function t(e){return e.default||e}if(typeof define==="function"&&define.amd){define(["crypto"],function(e){var n={};r(n,e);return t(n)})}else if(typeof exports==="object"){r(exports,require("crypto"));if(typeof module==="object")module.exports=t(exports)}else{(function(){var n={};r(n,e.crypto);e.bcrypt=t(n)})()}})(typeof globalThis!=="undefined"?globalThis:typeof self!=="undefined"?self:this,function(e,r){"use strict";Object.defineProperty(e,"__esModule",{value:true});e.compare=c;e.compareSync=h;e.decodeBase64=D;e.default=void 0;e.encodeBase64=_;e.genSalt=u;e.genSaltSync=i;e.getRounds=p;e.getSalt=g;e.hash=a;e.hashSync=l;e.setRandomFallback=f;e.truncates=y;r=t(r);function t(e){return e&&e.__esModule?e:{default:e}}var n=null;function o(e){try{return crypto.getRandomValues(new Uint8Array(e))}catch{}try{return r.default.randomBytes(e)}catch{}if(!n){throw Error("Neither WebCryptoAPI nor a crypto module is available. Use bcrypt.setRandomFallback to set an alternative")}return n(e)}function f(e){n=e}function i(e,r){e=e||E;if(typeof e!=="number")throw Error("Illegal arguments: "+typeof e+", "+typeof r);if(e<4)e=4;else if(e>31)e=31;var t=[];t.push("$2b$");if(e<10)t.push("0");t.push(e.toString());t.push("$");t.push(I(o(k),k));return t.join("")}function u(e,r,t){if(typeof r==="function")t=r,r=undefined;if(typeof e==="function")t=e,e=undefined;if(typeof e==="undefined")e=E;else if(typeof e!=="number")throw Error("illegal arguments: "+typeof e);function n(r){d(function(){try{r(null,i(e))}catch(e){r(e)}})}if(t){if(typeof t!=="function")throw Error("Illegal callback: "+typeof t);n(t)}else return new Promise(function(e,r){n(function(t,n){if(t){r(t);return}e(n)})})}function l(e,r){if(typeof r==="undefined")r=E;if(typeof r==="number")r=i(r);if(typeof e!=="string"||typeof r!=="string")throw Error("Illegal arguments: "+typeof e+", "+typeof r);return M(e,r)}function a(e,r,t,n){function o(t){if(typeof e==="string"&&typeof r==="number")u(r,function(r,o){M(e,o,t,n)});else if(typeof e==="string"&&typeof r==="string")M(e,r,t,n);else d(t.bind(this,Error("Illegal arguments: "+typeof e+", "+typeof r)))}if(t){if(typeof t!=="function")throw Error("Illegal callback: "+typeof t);o(t)}else return new Promise(function(e,r){o(function(t,n){if(t){r(t);return}e(n)})})}function s(e,r){var t=e.length^r.length;for(var n=0;n<e.length;++n){t|=e.charCodeAt(n)^r.charCodeAt(n)}return t===0}function h(e,r){if(typeof e!=="string"||typeof r!=="string")throw Error("Illegal arguments: "+typeof e+", "+typeof r);if(r.length!==60)return false;return s(l(e,r.substring(0,r.length-31)),r)}function c(e,r,t,n){function o(t){if(typeof e!=="string"||typeof r!=="string"){d(t.bind(this,Error("Illegal arguments: "+typeof e+", "+typeof r)));return}if(r.length!==60){d(t.bind(this,null,false));return}a(e,r.substring(0,29),function(e,n){if(e)t(e);else t(null,s(n,r))},n)}if(t){if(typeof t!=="function")throw Error("Illegal callback: "+typeof t);o(t)}else return new Promise(function(e,r){o(function(t,n){if(t){r(t);return}e(n)})})}function p(e){if(typeof e!=="string")throw Error("Illegal arguments: "+typeof e);return parseInt(e.split("$")[2],10)}function g(e){if(typeof e!=="string")throw Error("Illegal arguments: "+typeof e);if(e.length!==60)throw Error("Illegal hash length: "+e.length+" != 60");return e.substring(0,29)}function y(e){if(typeof e!=="string")throw Error("Illegal arguments: "+typeof e);return v(e)>72}var d=typeof setImmediate==="function"?setImmediate:typeof scheduler==="object"&&typeof scheduler.postTask==="function"?scheduler.postTask.bind(scheduler):setTimeout;function v(e){var r=0,t=0;for(var n=0;n<e.length;++n){t=e.charCodeAt(n);if(t<128)r+=1;else if(t<2048)r+=2;else if((t&64512)===55296&&(e.charCodeAt(n+1)&64512)===56320){++n;r+=4}else r+=3}return r}function b(e){var r=0,t,n;var o=new Array(v(e));for(var f=0,i=e.length;f<i;++f){t=e.charCodeAt(f);if(t<128){o[r++]=t}else if(t<2048){o[r++]=t>>6|192;o[r++]=t&63|128}else if((t&64512)===55296&&((n=e.charCodeAt(f+1))&64512)===56320){t=65536+((t&1023)<<10)+(n&1023);++f;o[r++]=t>>18|240;o[r++]=t>>12&63|128;o[r++]=t>>6&63|128;o[r++]=t&63|128}else{o[r++]=t>>12|224;o[r++]=t>>6&63|128;o[r++]=t&63|128}}return o}var m="./ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789".split("");var w=[-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,-1,0,1,54,55,56,57,58,59,60,61,62,63,-1,-1,-1,-1,-1,-1,-1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,-1,-1,-1,-1,-1,-1,28,29,30,31,32,33,34,35,36,37,38,39,40,41,42,43,44,45,46,47,48,49,50,51,52,53,-1,-1,-1,-1,-1];function I(e,r){var t=0,n=[],o,f;if(r<=0||r>e.length)throw Error("Illegal len: "+r);while(t<r){o=e[t++]&255;n.push(m[o>>2&63]);o=(o&3)<<4;if(t>=r){n.push(m[o&63]);break}f=e[t++]&255;o|=f>>4&15;n.push(m[o&63]);o=(f&15)<<2;if(t>=r){n.push(m[o&63]);break}f=e[t++]&255;o|=f>>6&3;n.push(m[o&63]);n.push(m[f&63])}return n.join("")}function A(e,r){var t=0,n=e.length,o=0,f=[],i,u,l,a,s,h;if(r<=0)throw Error("Illegal len: "+r);while(t<n-1&&o<r){h=e.charCodeAt(t++);i=h<w.length?w[h]:-1;h=e.charCodeAt(t++);u=h<w.length?w[h]:-1;if(i==-1||u==-1)break;s=i<<2>>>0;s|=(u&48)>>4;f.push(String.fromCharCode(s));if(++o>=r||t>=n)break;h=e.charCodeAt(t++);l=h<w.length?w[h]:-1;if(l==-1)break;s=(u&15)<<4>>>0;s|=(l&60)>>2;f.push(String.fromCharCode(s));if(++o>=r||t>=n)break;h=e.charCodeAt(t++);a=h<w.length?w[h]:-1;s=(l&3)<<6>>>0;s|=a;f.push(String.fromCharCode(s));++o}var c=[];for(t=0;t<o;t++)c.push(f[t].charCodeAt(0));return c}var k=16;var E=10;var C=16;var S=100;var $=[608135816,2242054355,320440878,57701188,2752067618,698298832,137296536,3964562569,1160258022,953160567,3193202383,887688300,3232508343,3380367581,1065670069,3041331479,2450970073,2306472731];var j=[3509652390,2564797868,805139163,3491422135,3101798381,1780907670,3128725573,4046225305,614570311,3012652279,134345442,2240740374,1667834072,1901547113,2757295779,4103290238,227898511,1921955416,1904987480,2182433518,2069144605,3260701109,2620446009,720527379,3318853667,677414384,3393288472,3101374703,2390351024,1614419982,1822297739,2954791486,3608508353,3174124327,2024746970,1432378464,3864339955,2857741204,1464375394,1676153920,1439316330,715854006,3033291828,289532110,2706671279,2087905683,3018724369,1668267050,732546397,1947742710,3462151702,2609353502,2950085171,1814351708,2050118529,680887927,999245976,1800124847,3300911131,1713906067,1641548236,4213287313,1216130144,1575780402,4018429277,3917837745,3693486850,3949271944,596196993,3549867205,258830323,2213823033,772490370,2760122372,1774776394,2652871518,566650946,4142492826,1728879713,2882767088,1783734482,3629395816,2517608232,2874225571,1861159788,326777828,3124490320,2130389656,2716951837,967770486,1724537150,2185432712,2364442137,1164943284,2105845187,998989502,3765401048,2244026483,1075463327,1455516326,1322494562,910128902,469688178,1117454909,936433444,3490320968,3675253459,1240580251,122909385,2157517691,634681816,4142456567,3825094682,3061402683,2540495037,79693498,3249098678,1084186820,1583128258,426386531,1761308591,1047286709,322548459,995290223,1845252383,2603652396,3431023940,2942221577,3202600964,3727903485,1712269319,422464435,3234572375,1170764815,3523960633,3117677531,1434042557,442511882,3600875718,1076654713,1738483198,4213154764,2393238008,3677496056,1014306527,4251020053,793779912,2902807211,842905082,4246964064,1395751752,1040244610,2656851899,3396308128,445077038,3742853595,3577915638,679411651,2892444358,2354009459,1767581616,3150600392,3791627101,3102740896,284835224,4246832056,1258075500,768725851,2589189241,3069724005,3532540348,1274779536,3789419226,2764799539,1660621633,3471099624,4011903706,913787905,3497959166,737222580,2514213453,2928710040,3937242737,1804850592,3499020752,2949064160,2386320175,2390070455,2415321851,4061277028,2290661394,2416832540,1336762016,1754252060,3520065937,3014181293,791618072,3188594551,3933548030,2332172193,3852520463,3043980520,413987798,3465142937,3030929376,4245938359,2093235073,3534596313,375366246,2157278981,2479649556,555357303,3870105701,2008414854,3344188149,4221384143,3956125452,2067696032,3594591187,2921233993,2428461,544322398,577241275,1471733935,610547355,4027169054,1432588573,1507829418,2025931657,3646575487,545086370,48609733,2200306550,1653985193,298326376,1316178497,3007786442,2064951626,458293330,2589141269,3591329599,3164325604,727753846,2179363840,146436021,1461446943,4069977195,705550613,3059967265,3887724982,4281599278,3313849956,1404054877,2845806497,146425753,1854211946,1266315497,3048417604,3681880366,3289982499,290971e4,1235738493,2632868024,2414719590,3970600049,1771706367,1449415276,3266420449,422970021,1963543593,2690192192,3826793022,1062508698,1531092325,1804592342,2583117782,2714934279,4024971509,1294809318,4028980673,1289560198,2221992742,1669523910,35572830,157838143,1052438473,1016535060,1802137761,1753167236,1386275462,3080475397,2857371447,1040679964,2145300060,2390574316,1461121720,2956646967,4031777805,4028374788,33600511,2920084762,1018524850,629373528,3691585981,3515945977,2091462646,2486323059,586499841,988145025,935516892,3367335476,2599673255,2839830854,265290510,3972581182,2759138881,3795373465,1005194799,847297441,406762289,1314163512,1332590856,1866599683,4127851711,750260880,613907577,1450815602,3165620655,3734664991,3650291728,3012275730,3704569646,1427272223,778793252,1343938022,2676280711,2052605720,1946737175,3164576444,3914038668,3967478842,3682934266,1661551462,3294938066,4011595847,840292616,3712170807,616741398,312560963,711312465,1351876610,322626781,1910503582,271666773,2175563734,1594956187,70604529,3617834859,1007753275,1495573769,4069517037,2549218298,2663038764,504708206,2263041392,3941167025,2249088522,1514023603,1998579484,1312622330,694541497,2582060303,2151582166,1382467621,776784248,2618340202,3323268794,2497899128,2784771155,503983604,4076293799,907881277,423175695,432175456,1378068232,4145222326,3954048622,3938656102,3820766613,2793130115,2977904593,26017576,3274890735,3194772133,1700274565,1756076034,4006520079,3677328699,720338349,1533947780,354530856,688349552,3973924725,1637815568,332179504,3949051286,53804574,2852348879,3044236432,1282449977,3583942155,3416972820,4006381244,1617046695,2628476075,3002303598,1686838959,431878346,2686675385,1700445008,1080580658,1009431731,832498133,3223435511,2605976345,2271191193,2516031870,1648197032,4164389018,2548247927,300782431,375919233,238389289,3353747414,2531188641,2019080857,1475708069,455242339,2609103871,448939670,3451063019,1395535956,2413381860,1841049896,1491858159,885456874,4264095073,4001119347,1565136089,3898914787,1108368660,540939232,1173283510,2745871338,3681308437,4207628240,3343053890,4016749493,1699691293,1103962373,3625875870,2256883143,3830138730,1031889488,3479347698,1535977030,4236805024,3251091107,2132092099,1774941330,1199868427,1452454533,157007616,2904115357,342012276,595725824,1480756522,206960106,497939518,591360097,863170706,2375253569,3596610801,1814182875,2094937945,3421402208,1082520231,3463918190,2785509508,435703966,3908032597,1641649973,2842273706,3305899714,1510255612,2148256476,2655287854,3276092548,4258621189,236887753,3681803219,274041037,1734335097,3815195456,3317970021,1899903192,1026095262,4050517792,356393447,2410691914,3873677099,3682840055,3913112168,2491498743,4132185628,2489919796,1091903735,1979897079,3170134830,3567386728,3557303409,857797738,1136121015,1342202287,507115054,2535736646,337727348,3213592640,1301675037,2528481711,1895095763,1721773893,3216771564,62756741,2142006736,835421444,2531993523,1442658625,3659876326,2882144922,676362277,1392781812,170690266,3921047035,1759253602,3611846912,1745797284,664899054,1329594018,3901205900,3045908486,2062866102,2865634940,3543621612,3464012697,1080764994,553557557,3656615353,3996768171,991055499,499776247,1265440854,648242737,3940784050,980351604,3713745714,1749149687,3396870395,4211799374,3640570775,1161844396,3125318951,1431517754,545492359,4268468663,3499529547,1437099964,2702547544,3433638243,2581715763,2787789398,1060185593,1593081372,2418618748,4260947970,69676912,2159744348,86519011,2512459080,3838209314,1220612927,3339683548,133810670,1090789135,1078426020,1569222167,845107691,3583754449,4072456591,1091646820,628848692,1613405280,3757631651,526609435,236106946,48312990,2942717905,3402727701,1797494240,859738849,992217954,4005476642,2243076622,3870952857,3732016268,765654824,3490871365,2511836413,1685915746,3888969200,1414112111,2273134842,3281911079,4080962846,172450625,2569994100,980381355,4109958455,2819808352,2716589560,2568741196,3681446669,3329971472,1835478071,660984891,3704678404,4045999559,3422617507,3040415634,1762651403,1719377915,3470491036,2693910283,3642056355,3138596744,1364962596,2073328063,1983633131,926494387,3423689081,2150032023,4096667949,1749200295,3328846651,309677260,2016342300,1779581495,3079819751,111262694,1274766160,443224088,298511866,1025883608,3806446537,1145181785,168956806,3641502830,3584813610,1689216846,3666258015,3200248200,1692713982,2646376535,4042768518,1618508792,1610833997,3523052358,4130873264,2001055236,3610705100,2202168115,4028541809,2961195399,1006657119,2006996926,3186142756,1430667929,3210227297,1314452623,4074634658,4101304120,2273951170,1399257539,3367210612,3027628629,1190975929,2062231137,2333990788,2221543033,2438960610,1181637006,548689776,2362791313,3372408396,3104550113,3145860560,296247880,1970579870,3078560182,3769228297,1714227617,3291629107,3898220290,166772364,1251581989,493813264,448347421,195405023,2709975567,677966185,3703036547,1463355134,2715995803,1338867538,1343315457,2802222074,2684532164,233230375,2599980071,2000651841,3277868038,1638401717,4028070440,3237316320,6314154,819756386,300326615,590932579,1405279636,3267499572,3150704214,2428286686,3959192993,3461946742,1862657033,1266418056,963775037,2089974820,2263052895,1917689273,448879540,3550394620,3981727096,150775221,3627908307,1303187396,508620638,2975983352,2726630617,1817252668,1876281319,1457606340,908771278,3720792119,3617206836,2455994898,1729034894,1080033504,976866871,3556439503,2881648439,1522871579,1555064734,1336096578,3548522304,2579274686,3574697629,3205460757,3593280638,3338716283,3079412587,564236357,2993598910,1781952180,1464380207,3163844217,3332601554,1699332808,1393555694,1183702653,3581086237,1288719814,691649499,2847557200,2895455976,3193889540,2717570544,1781354906,1676643554,2592534050,3230253752,1126444790,2770207658,2633158820,2210423226,2615765581,2414155088,3127139286,673620729,2805611233,1269405062,4015350505,3341807571,4149409754,1057255273,2012875353,2162469141,2276492801,2601117357,993977747,3918593370,2654263191,753973209,36408145,2530585658,25011837,3520020182,2088578344,530523599,2918365339,1524020338,1518925132,3760827505,3759777254,1202760957,3985898139,3906192525,674977740,4174734889,2031300136,2019492241,3983892565,4153806404,3822280332,352677332,2297720250,60907813,90501309,3286998549,1016092578,2535922412,2839152426,457141659,509813237,4120667899,652014361,1966332200,2975202805,55981186,2327461051,676427537,3255491064,2882294119,3433927263,1307055953,942726286,933058658,2468411793,3933900994,4215176142,1361170020,2001714738,2830558078,3274259782,1222529897,1679025792,2729314320,3714953764,1770335741,151462246,3013232138,1682292957,1483529935,471910574,1539241949,458788160,3436315007,1807016891,3718408830,978976581,1043663428,3165965781,1927990952,4200891579,2372276910,3208408903,3533431907,1412390302,2931980059,4132332400,1947078029,3881505623,4168226417,2941484381,1077988104,1320477388,886195818,18198404,3786409e3,2509781533,112762804,3463356488,1866414978,891333506,18488651,661792760,1628790961,3885187036,3141171499,876946877,2693282273,1372485963,791857591,2686433993,3759982718,3167212022,3472953795,2716379847,445679433,3561995674,3504004811,3574258232,54117162,3331405415,2381918588,3769707343,4154350007,1140177722,4074052095,668550556,3214352940,367459370,261225585,2610173221,4209349473,3468074219,3265815641,314222801,3066103646,3808782860,282218597,3406013506,3773591054,379116347,1285071038,846784868,2669647154,3771962079,3550491691,2305946142,453669953,1268987020,3317592352,3279303384,3744833421,2610507566,3859509063,266596637,3847019092,517658769,3462560207,3443424879,370717030,4247526661,2224018117,4143653529,4112773975,2788324899,2477274417,1456262402,2901442914,1517677493,1846949527,2295493580,3734397586,2176403920,1280348187,1908823572,3871786941,846861322,1172426758,3287448474,3383383037,1655181056,3139813346,901632758,1897031941,2986607138,3066810236,3447102507,1393639104,373351379,950779232,625454576,3124240540,4148612726,2007998917,544563296,2244738638,2330496472,2058025392,1291430526,424198748,50039436,29584100,3605783033,2429876329,2791104160,1057563949,3255363231,3075367218,3463963227,1469046755,985887462];var R=[1332899944,1700884034,1701343084,1684370003,1668446532,1869963892];function B(e,r,t,n){var o,f=e[r],i=e[r+1];f^=t[0];o=n[f>>>24];o+=n[256|f>>16&255];o^=n[512|f>>8&255];o+=n[768|f&255];i^=o^t[1];o=n[i>>>24];o+=n[256|i>>16&255];o^=n[512|i>>8&255];o+=n[768|i&255];f^=o^t[2];o=n[f>>>24];o+=n[256|f>>16&255];o^=n[512|f>>8&255];o+=n[768|f&255];i^=o^t[3];o=n[i>>>24];o+=n[256|i>>16&255];o^=n[512|i>>8&255];o+=n[768|i&255];f^=o^t[4];o=n[f>>>24];o+=n[256|f>>16&255];o^=n[512|f>>8&255];o+=n[768|f&255];i^=o^t[5];o=n[i>>>24];o+=n[256|i>>16&255];o^=n[512|i>>8&255];o+=n[768|i&255];f^=o^t[6];o=n[f>>>24];o+=n[256|f>>16&255];o^=n[512|f>>8&255];o+=n[768|f&255];i^=o^t[7];o=n[i>>>24];o+=n[256|i>>16&255];o^=n[512|i>>8&255];o+=n[768|i&255];f^=o^t[8];o=n[f>>>24];o+=n[256|f>>16&255];o^=n[512|f>>8&255];o+=n[768|f&255];i^=o^t[9];o=n[i>>>24];o+=n[256|i>>16&255];o^=n[512|i>>8&255];o+=n[768|i&255];f^=o^t[10];o=n[f>>>24];o+=n[256|f>>16&255];o^=n[512|f>>8&255];o+=n[768|f&255];i^=o^t[11];o=n[i>>>24];o+=n[256|i>>16&255];o^=n[512|i>>8&255];o+=n[768|i&255];f^=o^t[12];o=n[f>>>24];o+=n[256|f>>16&255];o^=n[512|f>>8&255];o+=n[768|f&255];i^=o^t[13];o=n[i>>>24];o+=n[256|i>>16&255];o^=n[512|i>>8&255];o+=n[768|i&255];f^=o^t[14];o=n[f>>>24];o+=n[256|f>>16&255];o^=n[512|f>>8&255];o+=n[768|f&255];i^=o^t[15];o=n[i>>>24];o+=n[256|i>>16&255];o^=n[512|i>>8&255];o+=n[768|i&255];f^=o^t[16];e[r]=i^t[C+1];e[r+1]=f;return e}function P(e,r){for(var t=0,n=0;t<4;++t)n=n<<8|e[r]&255,r=(r+1)%e.length;return{key:n,offp:r}}function T(e,r,t){var n=0,o=[0,0],f=r.length,i=t.length,u;for(var l=0;l<f;l++)u=P(e,n),n=u.offp,r[l]=r[l]^u.key;for(l=0;l<f;l+=2)o=B(o,0,r,t),r[l]=o[0],r[l+1]=o[1];for(l=0;l<i;l+=2)o=B(o,0,r,t),t[l]=o[0],t[l+1]=o[1]}function x(e,r,t,n){var o=0,f=[0,0],i=t.length,u=n.length,l;for(var a=0;a<i;a++)l=P(r,o),o=l.offp,t[a]=t[a]^l.key;o=0;for(a=0;a<i;a+=2)l=P(e,o),o=l.offp,f[0]^=l.key,l=P(e,o),o=l.offp,f[1]^=l.key,f=B(f,0,t,n),t[a]=f[0],t[a+1]=f[1];for(a=0;a<u;a+=2)l=P(e,o),o=l.offp,f[0]^=l.key,l=P(e,o),o=l.offp,f[1]^=l.key,f=B(f,0,t,n),n[a]=f[0],n[a+1]=f[1]}function F(e,r,t,n,o){var f=R.slice(),i=f.length,u;if(t<4||t>31){u=Error("Illegal number of rounds (4-31): "+t);if(n){d(n.bind(this,u));return}else throw u}if(r.length!==k){u=Error("Illegal salt length: "+r.length+" != "+k);if(n){d(n.bind(this,u));return}else throw u}t=1<<t>>>0;var l,a,s=0,h;if(typeof Int32Array==="function"){l=new Int32Array($);a=new Int32Array(j)}else{l=$.slice();a=j.slice()}x(r,e,l,a);function c(){if(o)o(s/t);if(s<t){var u=Date.now();for(;s<t;){s=s+1;T(e,l,a);T(r,l,a);if(Date.now()-u>S)break}}else{for(s=0;s<64;s++)for(h=0;h<i>>1;h++)B(f,h<<1,l,a);var p=[];for(s=0;s<i;s++)p.push((f[s]>>24&255)>>>0),p.push((f[s]>>16&255)>>>0),p.push((f[s]>>8&255)>>>0),p.push((f[s]&255)>>>0);if(n){n(null,p);return}else return p}if(n)d(c)}if(typeof n!=="undefined"){c()}else{var p;while(true)if(typeof(p=c())!=="undefined")return p||[]}}function M(e,r,t,n){var o;if(typeof e!=="string"||typeof r!=="string"){o=Error("Invalid string / salt: Not a string");if(t){d(t.bind(this,o));return}else throw o}var f,i;if(r.charAt(0)!=="$"||r.charAt(1)!=="2"){o=Error("Invalid salt version: "+r.substring(0,2));if(t){d(t.bind(this,o));return}else throw o}if(r.charAt(2)==="$")f=String.fromCharCode(0),i=3;else{f=r.charAt(2);if(f!=="a"&&f!=="b"&&f!=="y"||r.charAt(3)!=="$"){o=Error("Invalid salt revision: "+r.substring(2,4));if(t){d(t.bind(this,o));return}else throw o}i=4}if(r.charAt(i+2)>"$"){o=Error("Missing salt rounds");if(t){d(t.bind(this,o));return}else throw o}var u=parseInt(r.substring(i,i+1),10)*10,l=parseInt(r.substring(i+1,i+2),10),a=u+l,s=r.substring(i+3,i+25);e+=f>="a"?"\0":"";var h=b(e),c=A(s,k);function p(e){var r=[];r.push("$2");if(f>="a")r.push(f);r.push("$");if(a<10)r.push("0");r.push(a.toString());r.push("$");r.push(I(c,c.length));r.push(I(e,R.length*4-1));return r.join("")}if(typeof t=="undefined")return p(F(h,c,a));else{F(h,c,a,function(e,r){if(e)t(e,null);else t(null,p(r))},n)}}function _(e,r){return I(e,r)}function D(e,r){return A(e,r)}var N=e.default={setRandomFallback:f,genSaltSync:i,genSalt:u,hashSync:l,hash:a,compareSync:h,compare:c,getRounds:p,getSalt:g,truncates:y,encodeBase64:_,decodeBase64:D}});;return globalThis.bcrypt}
