// Browser-only cover manager. No operating-system scripts are generated.
const AnimeCapas = (() => {
  const el=(tag,text,cls)=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;};
  const key=i=>String(i+1).padStart(4,'0');
  const safeUrl=value=>typeof value==='string'&&/^(https?:\/\/|data:image\/(png|jpeg|jpg|gif|webp|avif);base64,)/i.test(value)?value:'';
  const button=(text,fn)=>{const b=el('button',text,'btn btn-secondary');b.type='button';b.onclick=fn;return b;};
  const extension=type=>({'image/jpeg':'jpg','image/png':'png','image/webp':'webp','image/gif':'gif','image/avif':'avif'})[type.split(';')[0].toLowerCase()];
  function save(blob,name){const url=URL.createObjectURL(blob);const a=el('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);}
  function open(items,localFiles,onClose) {
    const dialog=el('dialog',undefined,'test-dialog cover-dialog');const heading=el('h2','Capas para o Excel');
    const help=el('p','Se uma capa falhar na exportação, abra a imagem, use “Salvar imagem como” no navegador e selecione o arquivo neste cartão. Você também pode copiar a imagem e colar no cartão com Ctrl+V.');
    const toolbar=el('div',undefined,'test-actions'),list=el('div',undefined,'cover-list'),status=el('p');status.setAttribute('role','status');
    const search=el('input');search.placeholder='Buscar anime';let page=0,query='',urls=[];const limit=24;
    function clearUrls(){for(const url of urls)URL.revokeObjectURL(url);urls=[];}
    function draw(){
      clearUrls();list.replaceChildren();
      const matches=items.map((a,i)=>({a,i})).filter(({a})=>String(a.nome||'').toLocaleLowerCase('pt-BR').includes(query));
      const pages=Math.max(1,Math.ceil(matches.length/limit));page=Math.min(page,pages-1);
      const nav=el('div',undefined,'test-actions');nav.append(button('‹',()=>{if(page>0){page--;draw();}}),el('span',`Página ${page+1} de ${pages}`),button('›',()=>{if(page+1<pages){page++;draw();}}));list.append(nav);
      for(const {a,i} of matches.slice(page*limit,(page+1)*limit)){
        const card=el('section',undefined,'test-card test-anime-card');card.tabIndex=0;
        const cover=el('div',undefined,'test-cover'),img=el('img');img.alt='Capa de '+a.nome;
        const src=safeUrl(a.imagem);function preview(){const file=localFiles.get(i+1);if(file){const url=URL.createObjectURL(file);urls.push(url);img.src=url;}else if(src)img.src=src;else img.removeAttribute('src');}
        img.onerror=()=>{img.alt='Capa indisponível';};cover.append(img);preview();
        const detail=el('div',undefined,'test-anime-details');detail.append(el('strong',`${i+1}. ${a.nome||'Sem nome'}`));
        const state=el('p',localFiles.has(i+1)?'Capa local selecionada.':'Nenhuma capa local selecionada.');
        function use(file){if(!file||!file.type.startsWith('image/')){state.textContent='Selecione um arquivo de imagem.';return;}localFiles.set(i+1,file);state.textContent='Capa local selecionada.';preview();}
        if(src){const link=el('a','Abrir imagem original');link.href=src;link.target='_blank';link.rel='noopener noreferrer';detail.append(link);}
        const label=el('label',' Selecionar arquivo '),file=el('input');file.type='file';file.accept='image/*';file.onchange=()=>{use(file.files[0]);file.value='';};label.append(file);
        card.onpaste=e=>{const image=[...(e.clipboardData?.items||[])].find(x=>x.type.startsWith('image/'));if(image){e.preventDefault();use(image.getAsFile());}};
        detail.append(label,state);card.append(cover,detail);list.append(card);
      }
    }
    search.oninput=()=>{query=search.value.toLocaleLowerCase('pt-BR');page=0;draw();};
    const batch=button('Baixar capas disponíveis em ZIP',async()=>{
      batch.disabled=true;const files=[];let failed=0,next=0,done=0;
      try{
        await Promise.all(Array.from({length:4},async()=>{while(next<items.length){const i=next++;try{
          let blob=localFiles.get(i+1);if(!blob){const src=safeUrl(items[i].imagem);if(!src)throw Error();const r=await fetch(src,{mode:'cors',signal:AbortSignal.timeout(12000)});if(!r.ok)throw Error();blob=await r.blob();}
          const ext=extension(blob.type);if(!ext||blob.size>15*1024*1024)throw Error();files.push([key(i)+'.'+ext,new Uint8Array(await blob.arrayBuffer())]);
        }catch{failed++;}status.textContent=`Preparando ${++done}/${items.length} capas…`;}}));
        if(files.length)save(AnimeExcel.zip(files),'capas_disponiveis.zip');
        status.textContent=files.length?`ZIP com ${files.length} capas. ${failed} não puderam ser baixadas. Use os cartões para salvá-las manualmente.`:'O navegador não permitiu baixar as capas. Abra cada imagem e salve pelo navegador.';
      }catch(e){status.textContent='Falha ao preparar ZIP: '+e.message;}finally{batch.disabled=false;}
    });
    const multi=el('input');multi.type='file';multi.accept='image/*';multi.multiple=true;multi.onchange=()=>{
      let count=0;for(const f of multi.files){const match=/^(\d{4,})\./.exec(f.name);if(match&&f.type.startsWith('image/')){const i=Number(match[1]);if(i>=1&&i<=items.length){localFiles.set(i,f);count++;}}}
      status.textContent=`${count} capas selecionadas pelos nomes numéricos.`;multi.value='';draw();
    };
    const label=el('label','Selecionar várias capas numeradas ');label.append(multi);
    toolbar.append(search,batch,label,button('Voltar à exportação',()=>dialog.close()));
    dialog.append(heading,help,toolbar,status,list);document.body.append(dialog);
    dialog.addEventListener('close',()=>{clearUrls();dialog.remove();onClose?.(localFiles.size);},{once:true});
    draw();dialog.showModal();
  }
  return {open};
})();
