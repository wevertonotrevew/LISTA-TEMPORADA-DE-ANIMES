import {initializeApp} from 'https://www.gstatic.com/firebasejs/10.12.0/firebase-app.js';
import {getAuth,onAuthStateChanged,signInWithEmailAndPassword,signOut} from 'https://www.gstatic.com/firebasejs/10.12.0/firebase-auth.js';
import {getFirestore,doc,collection,getDocFromServer,getDocsFromServer,query,orderBy,runTransaction,writeBatch,onSnapshot} from 'https://www.gstatic.com/firebasejs/10.12.0/firebase-firestore.js';
import {firebaseConfig} from './firebase-config.js';

const app=initializeApp(firebaseConfig), auth=getAuth(app), db=getFirestore(app);
const revisions=new Map(), seasons=new Map(), seasonCache=new Map(), stops=[];
const users=['chuauzyn','aika'];
const gate=document.getElementById('authGate'), message=document.getElementById('authMessage');
const activeRef=u=>doc(db,'animes',u);
const seasonRef=id=>doc(db,'historicoTemporadas',id);
const revision=s=>s.exists()?(s.data().rev||s.data().ultimaAtualizacao||JSON.stringify(s.data().animes||[])):null;
const unique=()=>crypto.randomUUID();
const copy=x=>JSON.parse(JSON.stringify(x));
function canonical(value){
  if(Array.isArray(value))return '['+value.map(canonical).join(',')+']';
  if(value&&typeof value==='object')return '{'+Object.keys(value).sort().map(k=>JSON.stringify(k)+':'+canonical(value[k])).join(',')+'}';
  return JSON.stringify(value);
}
let busy=false, ready=false, loadedUser=null, timer;
function errorText(e){
  if(e?.code==='permission-denied'||e?.code==='firestore/permission-denied')return 'Acesso negado. Confira os UIDs nas regras do Firestore.';
  if(e?.code==='unavailable')return 'Sem conexão com o Firebase.';
  return e?.message||'Falha na conexão.';
}
function status(text,online=true){updateSyncStatus(online?'online':'offline',text);}
function ensure(){if(!auth.currentUser||!ready)throw Error('Entre e aguarde a sincronização.');}
function validateList(list){
  if(!Array.isArray(list)||!list.every(a=>a&&typeof a.nome==='string'))throw Error('Lista inválida.');
  const bytes=new TextEncoder().encode(JSON.stringify(list)).length;
  if(bytes>900000)throw Error('A lista atual é grande demais para o formato antigo do Firebase. Faça backup e divida a temporada.');
}
function validId(id){return typeof id==='string'&&/^[A-Za-z0-9_-]{1,128}$/.test(id);}
async function exclusive(fn){
  ensure();if(busy)throw Error('Aguarde a gravação em andamento.');
  busy=true;status('Salvando no Firebase…');
  try{return await fn();}catch(e){status(errorText(e),false);throw Error(errorText(e));}
  finally{busy=false;scheduleRefresh();}
}
function checkRevision(s,expected){
  if(revision(s)!==expected)throw Error('Os dados mudaram em outro aparelho. Exporte um backup do que precisar e sincronize antes de tentar novamente.');
}
async function saveActive(user,list){
  if(!users.includes(user))throw Error('Perfil inválido.');
  const snapshot=copy(list);validateList(snapshot);
  return exclusive(async()=>{
    const rev=unique(), expected=revisions.get(user);
    await runTransaction(db,async tx=>{
      const old=await tx.get(activeRef(user));checkRevision(old,expected);
      tx.set(activeRef(user),{usuario:user,animes:snapshot,rev,ultimaAtualizacao:new Date().toISOString()},{merge:true});
    });
    revisions.set(user,rev);status('Salvo no Firebase.');
  });
}
async function saveSeason(record,clearUser=null){
  const r=copy(record);
  if(!validId(r.id)||!users.includes(r.user)||!Array.isArray(r.animes)||!r.animes.every(a=>a&&typeof a.nome==='string'))throw Error('Temporada inválida.');
  if(clearUser!==null&&(clearUser!==r.user||!users.includes(clearUser)))throw Error('Perfil inválido.');
  if(clearUser)validateList(r.animes);
  return exclusive(async()=>{
    const version=unique(), expected=seasons.get(r.id)??null;
    // Stage each anime separately. Publish the version only after all writes succeed.
    let batch=writeBatch(db),count=0,bytes=0;
    for(let i=0;i<r.animes.length;i++){
      const anime=r.animes[i], size=new TextEncoder().encode(JSON.stringify(anime)).length;
      if(size>850000)throw Error('Uma capa é grande demais para o Firestore. Use uma URL de imagem menor.');
      if(count&&(count>=80||bytes+size>6000000)){await batch.commit();batch=writeBatch(db);count=0;bytes=0;}
      const ref=doc(db,'historicoTemporadas',r.id,'versoes',version,'animes',String(i).padStart(8,'0'));
      batch.set(ref,{ordem:i,anime});count++;bytes+=size;
    }
    if(count)await batch.commit();
    const activeRev=clearUser?unique():null;
    await runTransaction(db,async tx=>{
      const old=await tx.get(seasonRef(r.id));
      const oldVersion=old.exists()?old.data().versao:null;
      if(oldVersion!==expected)throw Error('Esta temporada mudou em outro aparelho. Sincronize e tente novamente.');
      if(clearUser){
        const current=await tx.get(activeRef(clearUser));checkRevision(current,revisions.get(clearUser));
        if(!current.exists()||canonical(current.data().animes)!==canonical(r.animes))throw Error('A lista atual mudou. Sincronize antes de arquivar.');
      }
      tx.set(seasonRef(r.id),{user:r.user,nome:r.nome,data:r.data,versao:version});
      if(clearUser)tx.set(activeRef(clearUser),{usuario:clearUser,animes:[],rev:activeRev,ultimaAtualizacao:new Date().toISOString()},{merge:true});
    });
    seasons.set(r.id,version);seasonCache.set(r.id,{version,record:copy(r)});if(clearUser)revisions.set(clearUser,activeRev);
    status('Temporada salva no Firebase.');
  });
}
async function readSeasons(){
  const meta=await getDocsFromServer(collection(db,'historicoTemporadas'));
  const records=[],versions=new Map();
  for(const entry of meta.docs){
    const m=entry.data();if(!users.includes(m.user)||!validId(m.versao))continue;
    const cached=seasonCache.get(entry.id);
    if(cached?.version===m.versao){records.push(copy(cached.record));versions.set(entry.id,m.versao);continue;}
    const parts=await getDocsFromServer(query(collection(db,'historicoTemporadas',entry.id,'versoes',m.versao,'animes'),orderBy('ordem')));
    const record={id:entry.id,user:m.user,nome:m.nome,data:m.data,animes:parts.docs.map(d=>d.data().anime)};
    records.push(record);seasonCache.set(entry.id,{version:m.versao,record:copy(record)});
    versions.set(entry.id,m.versao);
  }
  records.sort((a,b)=>String(a.data).localeCompare(String(b.data)));
  return {records,versions};
}
function editing(){return Boolean(document.querySelector('.form.open, dialog[open]'));}
async function refresh(){
  if(!auth.currentUser)return;
  if(busy||editing()){status('Feche a edição antes de sincronizar.',false);return;}
  busy=true;
  try{
    const [snapshots,history]=await Promise.all([Promise.all(users.map(u=>getDocFromServer(activeRef(u)))),readSeasons()]);
    if(!auth.currentUser)return;
    for(let i=0;i<users.length;i++){
      const u=users[i],snap=snapshots[i],list=snap.exists()?snap.data().animes:[];
      if(!Array.isArray(list))throw Error('Formato inesperado no perfil '+u);
      dados[u]=copy(list);revisions.set(u,revision(snap));salvarDados(u);
    }
    seasons.clear();for(const [id,v] of history.versions)seasons.set(id,v);
    HistoricoTeste.replaceFromCloud(history.records);renderizarTudo();
    ready=true;loadedUser=auth.currentUser.uid;gate.style.display='none';status('Sincronizado com o Firebase.');
  }catch(e){status(errorText(e),false);message.textContent=errorText(e);if(!ready)gate.style.display='grid';}
  finally{busy=false;}
}
function scheduleRefresh(){
  clearTimeout(timer);timer=setTimeout(()=>{if(ready&&!busy&&!editing())refresh();},1500);
}
async function importBackup(lists,records){
  for(const u of users)validateList(lists[u]);
  if(!records.every(r=>validId(r.id)&&users.includes(r.user)&&Array.isArray(r.animes)))throw Error('Histórico inválido.');
  // Existing seasons absent from the backup are kept. Each write is checked.
  for(const r of records)await saveSeason(r);
  for(const u of users)await saveActive(u,lists[u]);
}
function stopListeners(){while(stops.length)stops.pop()();clearTimeout(timer);}
function listen(){
  stopListeners();
  for(const u of users)stops.push(onSnapshot(activeRef(u),{includeMetadataChanges:false},s=>{
    if(!ready||busy||revision(s)===revisions.get(u))return;
    if(editing()){status('Há alterações em outro aparelho. Feche a edição e sincronize.',false);return;}
    scheduleRefresh();
  },e=>status(errorText(e),false)));
  stops.push(onSnapshot(collection(db,'historicoTemporadas'),()=>{
    if(ready&&!busy&&!editing())scheduleRefresh();
  },e=>status(errorText(e),false)));
}
window.CloudAnime={saveActive,saveSeason,refresh,importBackup};
document.getElementById('authForm').addEventListener('submit',async e=>{
  e.preventDefault();message.textContent='Entrando…';
  try{await signInWithEmailAndPassword(auth,document.getElementById('authEmail').value,document.getElementById('authPassword').value);}
  catch{message.textContent='Não foi possível entrar. Confira e-mail, senha e conexão.';}
});
const logout=document.createElement('button');logout.className='btn btn-secondary';logout.textContent='Sair';logout.onclick=()=>signOut(auth);
document.querySelector('.header-actions').append(logout);
onAuthStateChanged(auth,async user=>{
  stopListeners();ready=false;revisions.clear();seasons.clear();seasonCache.clear();
  if(!user){
    loadedUser=null;for(const u of users){dados[u]=[];salvarDados(u);}HistoricoTeste.replaceFromCloud([]);renderizarTudo();
    document.getElementById('authPassword').value='';gate.style.display='grid';message.textContent='Entre com uma conta autorizada.';return;
  }
  gate.style.display='grid';message.textContent='Carregando listas e histórico…';
  await refresh();
  if(ready&&loadedUser===user.uid)listen();
  else {message.textContent+=' Verifique as regras e entre novamente se necessário.';const retry=document.createElement('button');retry.type='button';retry.className='btn btn-secondary';retry.textContent='Sair desta conta';retry.onclick=()=>signOut(auth);document.getElementById('authForm').append(retry);}
});
