// Local test edition. No Firebase connection is made by this edition.
const HistoricoTeste = (() => {
  const key='historico_v1';
  let history;
  try { history=JSON.parse(testStorage.getItem(key)||'[]'); if(!Array.isArray(history)) throw Error(); }
  catch { history=[]; }
  const persist=()=>testStorage.setItem(key,JSON.stringify(history));
  const el=(tag,txt,cls)=>{const n=document.createElement(tag); if(txt!==undefined)n.textContent=txt;if(cls)n.className=cls;return n;};
  const button=(label,fn)=>{const b=el('button',label,'btn btn-secondary');b.type='button';b.onclick=fn;return b;};
  const clone=x=>JSON.parse(JSON.stringify(x));
  const fields=[['eps','EPS','number'],['qualidade','QUALIDADE','select'],['autor','AUTOR','text'],['estudio','ESTÚDIO','text']];
  const dialog=el('dialog');dialog.className='test-dialog';document.body.append(dialog);
  const title=el('h2'); const hint=el('p'); const body=el('div',undefined,'test-rows');const actions=el('div',undefined,'test-actions');
  dialog.append(title,hint,body,actions);
  let draft=[], target=null, page=0, query=''; const pageSize=30;
  function close(){dialog.close();}
  async function saveDraft(){
    if(target.kind==='current') {
      await CloudAnime.saveActive(target.user,draft);dados[target.user]=clone(draft);salvarDados(target.user);
      renderizarLista(target.user);renderizarCronograma(target.user);
    } else {
      const old=history.find(x=>x.id===target.id);if(!old)throw Error('Temporada não encontrada');
      const updated={...old,animes:clone(draft)};await CloudAnime.saveSeason(updated);old.animes=updated.animes;persist();
    }
  }
  function draw(){
    body.replaceChildren();
    const matches=draft.map((a,i)=>({a,i})).filter(({a})=>String(a.nome||'').toLocaleLowerCase('pt-BR').includes(query));
    const pages=Math.max(1,Math.ceil(matches.length/pageSize));page=Math.min(page,pages-1);
    const nav=el('div',undefined,'test-actions');nav.append(button('‹',()=>{if(page>0){page--;draw();}}),el('span',`Página ${page+1} de ${pages} · ${matches.length} animes`),button('›',()=>{if(page<pages-1){page++;draw();}}));body.append(nav);
    for(const {a,i} of matches.slice(page*pageSize,(page+1)*pageSize)) {
      const card=el('section',undefined,'test-card test-anime-card');
      const cover=el('div',undefined,'test-cover');
      const fallback=el('span','Sem capa');cover.append(fallback);
      if(a.imagem){const img=el('img');img.alt='Capa de '+(a.nome||'anime');img.loading='lazy';img.onload=()=>{fallback.hidden=true;};img.onerror=()=>{img.remove();fallback.hidden=false;};img.src=a.imagem;cover.append(img);}
      const details=el('div',undefined,'test-anime-details');details.append(el('strong',`${i+1}. ${a.nome||'Sem nome'}`));
      const continuation=el('label',undefined,'test-continuation');const check=el('input');check.type='checkbox';check.checked=Boolean(a.continuacao);continuation.append(check,document.createTextNode(' Continuação'));details.append(continuation);
      const grid=el('div',undefined,'test-fields');
      for(const [key,label,type] of fields){const wrap=el('label',label);let input;
        if(type==='select'){input=el('select');for(const v of ['', 'MUITO RUIM','RUIM','MAIS/MENOS','BOM','MUITO BOM']){const o=el('option',v||'Escolher');o.value=v;input.append(o);}}
        else {input=el('input');input.type=type;if(type==='number'){input.min='0';input.step='1';}}
        input.value=a[key]??'';input.oninput=()=>{ if(type==='number'){if(input.value===''){delete a[key];return;} const n=Number(input.value);if(Number.isInteger(n)&&n>=0)a[key]=n;}else a[key]=input.value; };wrap.append(input);grid.append(wrap);
      }const setEnabled=()=>{for(const field of grid.querySelectorAll('input,select'))field.disabled=check.checked;};
      check.onchange=()=>{a.continuacao=check.checked;setEnabled();};setEnabled();details.append(grid);card.append(cover,details);body.append(card);
    }
  }
  function openEditor(kind,user,id){
    target={kind,user,id};const record=kind==='history'?history.find(x=>x.id===id):null;
    draft=clone(record?record.animes:dados[user]);page=0;query='';
    title.textContent=record?record.nome:'Dados da temporada atual';hint.textContent='Preencha os campos que conhece. Campos vazios permanecem vazios na exportação.';
    actions.replaceChildren();
    const search=el('input');search.placeholder='Buscar anime';search.oninput=()=>{query=search.value.toLocaleLowerCase('pt-BR');page=0;draw();};actions.append(search);draw();
    const startLabel=el('label','Numeração inicial ');const start=el('input');start.type='number';start.min='1';start.step='1';start.value='1';start.style.width='85px';startLabel.append(start);actions.append(startLabel);
    const imageLabel=el('label');const imageCheck=el('input');imageCheck.type='checkbox';imageCheck.checked=true;imageLabel.append(imageCheck,document.createTextNode(' Incluir capas nas notas do Excel (baixa imagens)'));
    const status=el('span');status.setAttribute('role','status');const localFiles=new Map();
    actions.append(imageLabel,button('Salvar campos',async e=>{const b=e.currentTarget;b.disabled=true;try{await saveDraft();status.textContent='Campos salvos no Firebase.';}catch(e){status.textContent='Falha ao salvar: '+e.message;}finally{b.disabled=false;}}),button('Exportar Excel',async()=>{
      const b=actions.querySelector('[data-export]');b.disabled=true;status.textContent='Preparando arquivo…';
      try{const first=Number(start.value);if(!Number.isSafeInteger(first)||first<1)throw Error('Informe uma numeração inicial válida.');const result=await AnimeExcel.create(draft,{start:first,images:imageCheck.checked,localFiles,progress:(n,total)=>{status.textContent=`Capas: ${n}/${total}`;}});download(result.blob,`animes_${user}_${Date.now()}.xlsx`);status.textContent=result.failures.length?`Arquivo gerado. ${result.failures.length} capas não puderam ser incorporadas. Você pode baixá-las separadamente.`:'Arquivo gerado. Confira a aba Capas, se houver imagens incorporadas.';}catch(e){status.textContent='Falha na exportação: '+e.message;}finally{b.disabled=false;}
    }));actions.querySelectorAll('button')[1].dataset.export='1';
    const filesLabel=el('label','Usar capas salvas ');const files=el('input');files.type='file';files.accept='image/*';files.multiple=true;files.onchange=()=>{
      localFiles.clear();for(const file of files.files){const match=/^(\d{4,})\./.exec(file.name);if(match){const index=Number(match[1]);if(index>=1&&index<=draft.length)localFiles.set(index,file);}}
      imageCheck.checked=true;status.textContent=`${localFiles.size} capas locais selecionadas.`;
    };filesLabel.append(files);
    actions.append(button('Gerenciar capas',()=>AnimeCapas.open(draft,localFiles,n=>{imageCheck.checked=true;status.textContent=`${n} capas locais selecionadas.`;})),filesLabel,button('Fechar',close),status);dialog.showModal();
  }
  function download(blob,name){const url=URL.createObjectURL(blob);const a=el('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);}
  function render(user){const panel=document.getElementById('tab-historico-'+user);panel.replaceChildren();panel.append(el('h2','Histórico de temporadas'),el('p','Temporadas sincronizadas com o Firebase.'));
    panel.append(button('Preparar Excel da temporada atual',()=>openEditor('current',user)));
    const records=history.filter(x=>x.user===user).slice().reverse();if(!records.length)panel.append(el('p','Nenhuma temporada arquivada ainda. Use Nova Temporada para guardar a lista atual.'));
    for(const r of records){const card=el('section',undefined,'test-card');card.append(el('strong',r.nome),el('p',`${r.animes.length} animes · ${new Date(r.data).toLocaleDateString('pt-BR')}`),button('Consultar e exportar',()=>openEditor('history',user,r.id)));panel.append(card);}
  }
  async function archive(){const user=usuarioAtual;if(!dados[user].length){alert('A lista atual está vazia.');return;}
    const name=prompt('Nome da temporada a arquivar, por exemplo Inverno 2026');if(!name?.trim())return;
    if(!confirm(`Arquivar ${dados[user].length} animes em “${name.trim()}” e iniciar uma lista vazia?`))return;
    const record={id:crypto.randomUUID?.()||String(Date.now())+Math.random(),user,nome:name.trim(),data:new Date().toISOString(),animes:clone(dados[user])};
    try{await CloudAnime.saveSeason(record,user);}catch(e){alert('Não foi possível arquivar: '+e.message);return;}
    history.push(record);persist();dados[user]=[];salvarDados(user);
    renderizarLista(user);renderizarCronograma(user);render(user);showToast('Temporada arquivada no Firebase.','success');
  }
  for(const user of usuarios){const main=document.getElementById('main-'+user),tabs=main.querySelector('.tabs');const id='tab-historico-'+user;
    const tab=el('button','🗂 Histórico','tab-btn');tab.dataset.tab=id;tab.onclick=()=>{render(user);mudarAba(id);};tabs.append(tab);
    const panel=el('div',undefined,'tab-content');panel.id=id;main.append(panel);render(user);
  }
  function backup(){download(new Blob([JSON.stringify({versao:'2.0-teste',dataExportacao:new Date().toISOString(),usuarios:dados,historico:history},null,2)],{type:'application/json'}),'backup_animes_teste.json');}
  async function restore(event){const file=event.target.files[0];event.target.value='';if(!file)return;
    try{const data=JSON.parse(await file.text());if(!usuarios.every(u=>Array.isArray(data.usuarios?.[u])&&data.usuarios[u].every(a=>a&&typeof a.nome==='string')))throw Error('Formato inválido');
      const incoming=data.historico??[];if(!Array.isArray(incoming)||!incoming.every(r=>r&&usuarios.includes(r.user)&&typeof r.id==='string'&&typeof r.nome==='string'&&Array.isArray(r.animes)&&r.animes.every(a=>a&&typeof a.nome==='string')))throw Error('Histórico inválido');
      if(!confirm('Substituir as listas atuais no Firebase e mesclar as temporadas do backup pelo identificador? Faça um backup antes de continuar.'))return;
      await CloudAnime.importBackup(data.usuarios,incoming);location.reload();
    }catch(e){alert('Não foi possível importar: '+e.message+' Verifique seu backup.');}
  }
  function replaceFromCloud(records){history=clone(records);persist();usuarios.forEach(render);}
  return {archive,backup,restore,replaceFromCloud};
})();
window.novaTemporada=HistoricoTeste.archive;
window.exportarDados=HistoricoTeste.backup;
window.importarDados=HistoricoTeste.restore;
