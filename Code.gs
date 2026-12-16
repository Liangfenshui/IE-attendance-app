const headers = {
 'Student list table':['Year','Name','Subject','Location','Subject list','StudentID','Status'],
 IE_Teachers:['Code','FullName'],
 IE_Classes:['ClassID','Subject','Day','Time','TeacherCode'],
 IE_Enrolments:['StudentID','ClassID'],
 IE_Attendance:['StudentID','ClassID','Month','Session','Mark','Reflection','UpdatedBy','UpdatedUTC'],
 IE_Accounts:['Username','Role','PasswordHash']
}
function doGet(){return HtmlService.createHtmlOutputFromFile('index').setTitle('IE attendance app').addMetaTag('viewport','width=device-width, initial-scale=1')}
function onOpen(){SpreadsheetApp.getUi().createMenu('IE attendance').addItem('Create or reset account','account_').addItem('Review weekly tabs','review_').addToUi()}
function setup_(){
 const ss=SpreadsheetApp.getActiveSpreadsheet()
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
 tab_('IE_Accounts').getRange(i<0?a.length+2:i+2,1,3).setValues([[u,role,hash_(p)]])
 ui.alert('Copy this password now and share privately with '+u+'\n'+p)
}
function login(user,p){
 const u=String(user).trim().toLowerCase(),a=rows_('IE_Accounts').find(r=>r[0]===u)
 if(!u||!a||a[2]!==hash_(String(p)))throw Error('Invalid username or password')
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
 tab_('IE_Attendance').getRange(i<0?all.length+2:i+2,1,8).setValues([row.map(x=>/^[=']/.test(x)?"'"+x:x)])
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
  const town=towns.find(t=>key(t)===key(home))
  if(home.trim()&&!town)throw Error('Check home location in D'+(i+2))
  students.push([id,name,year,town||'—',status||'Active',subject||list])
  const ids=new Set(enrolled.filter(r=>r[0]===id).map(r=>r[1]))
  for(const code of list.split(/[,;\n]/)){
   const c=classes.find(r=>key(r[0])===key(code))
   if(c)ids.add(c[0])
  }
  for(const cid of ids)links.push([id,cid])
 })
 return {students,links}
}
