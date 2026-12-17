// Uses the existing local clasp installation. No credentials are sent to GitHub.
const fs = require('node:fs'), path = require('node:path'), {spawnSync} = require('node:child_process')
const prompt = require('node:readline/promises').createInterface({input:process.stdin,output:process.stdout})
const home = path.join(process.env.LOCALAPPDATA,'IE-Staff-Connect')
const cli = path.join(home,'tools/node_modules/@google/clasp/build/src/index.js')
const auth = path.join(home,'.clasprc.json')
const storage = path.join(process.env.LOCALAPPDATA,'IE-Staff-Backups')
const config = path.join(home,'school-project.txt')
const deployment = 'AKfycbyfGtxmuI-5RLp8hdXlGD2he9X6eBu6VAnXIYYCDoFqhnykoi9pQGw1XesosGiQ2LY'
function check(condition,message){if(!condition)throw Error(message)}
function run(dir,...args){
 const r=spawnSync(process.execPath,[cli,'--auth',auth,...args],{cwd:dir,encoding:'utf8',stdio:['ignore','pipe','inherit']})
 check(r.status===0,'Google clasp could not finish '+args.filter(a=>!a.startsWith('-'))[0]+'. See the Google error above.')
 return r.stdout
}
async function main(){
 check(fs.existsSync(cli)&&fs.existsSync(auth),'Run Connect IE.cmd first.')
 const saved=fs.existsSync(config)?fs.readFileSync(config,'utf8').trim():''
 const id=saved||(await prompt.question('In the working Sheet open Extensions > Apps Script > Project Settings. Paste the Script ID here: ')).trim()
 check(/^[\w-]{25,150}$/.test(id),'Use the Script ID from Project Settings.')
 fs.mkdirSync(storage,{recursive:true})
 const folder=fs.mkdtempSync(path.join(storage,'backup-'))
 const list=()=>JSON.parse(run(folder,'--json','list-deployments',id)).find(d=>d.deploymentId===deployment)
 const old=list()
 check(old?.versionNumber,'Wrong project. The school deployment was not found. Nothing changed.')
 fs.writeFileSync(config,id)
 run(folder,'clone',id)
 const files=fs.readdirSync(folder).filter(n=>!['.clasp.json','appsscript.json','.claspignore'].includes(n))
 check(files.length===1&&/^Code\.(gs|js)$/i.test(files[0]),'Unexpected project layout. Stopped to preserve the other files.')
 const file=files[0],source=fs.readFileSync(path.join(folder,file),'utf8')
 check(source.includes('IE_Accounts')&&source.includes('Student list table'),'Unexpected app. Stopping.')
 console.log('Local backup saved in',folder)
 const code=fs.readFileSync(path.join(__dirname,'..','Code.gs'),'utf8')
 check(code.includes('IE_Accounts')&&code.includes('function doGet(')&&spawnSync(process.execPath,['--check'],{input:code}).status===0,'GitHub source check failed.')
 const same=(x,y)=>x.replaceAll('\r','').trim()===y.replaceAll('\r','').trim()
 const version=x=>x.match(/Staff portal [0-9.]+/)?.[0]||'unknown version'
 console.log('Active Google version',old.versionNumber,'| Editor:',version(source),'| GitHub:',version(code))
 console.log('This replaces the Google editor Code.gs and updates the school web app. Any editor-only changes will be in your local backup.')
 if((await prompt.question('Type YES to publish this version: ')).trim()!=='YES')return console.log('Cancelled.')
 const stage=fs.mkdtempSync(path.join(storage,'stage-'))
 run(stage,'clone',id)
 check(fs.readdirSync(folder).sort().join()===fs.readdirSync(stage).sort().join()&&[file,'appsscript.json'].every(n=>fs.readFileSync(path.join(folder,n)).equals(fs.readFileSync(path.join(stage,n))))&&list()?.versionNumber===old.versionNumber,'Project changed. Run the updater again.')
 if(!same(source,code)){
  run(stage,'create-version','Backup before IE staff update')
  fs.writeFileSync(path.join(stage,file),code)
  run(stage,'push','--force')
 }
 const verify=fs.mkdtempSync(path.join(storage,'verify-'))
 run(verify,'clone',id)
 check(same(fs.readFileSync(path.join(verify,file),'utf8'),code),'Could not verify upload. Deployment stopped.')
 run(stage,'update-deployment',deployment,'-d','IE attendance '+version(code))
 const current=list()
 check(current?.versionNumber>old.versionNumber,'Check Google deployment history. Version change could not be verified.')
 console.log('Published Google version',current.versionNumber,'| Previous version',old.versionNumber)
}
main().catch(e=>{console.error(e.message);process.exitCode=1}).finally(()=>prompt.close())
