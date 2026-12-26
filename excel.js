// Minimal Open XML workbook writer. ZIP entries are stored without compression.
const AnimeExcel = (() => {
  const enc = new TextEncoder();
  const xml = s => String(s ?? '').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');
  const crcTable = Uint32Array.from({length:256}, (_,n) => { for(let k=0;k<8;k++) n=n&1 ? 0xedb88320^(n>>>1) : n>>>1; return n>>>0; });
  function crc(bytes) { let c=0xffffffff; for(const b of bytes) c=crcTable[(c^b)&255]^(c>>>8); return (c^0xffffffff)>>>0; }
  function zip(files,type='application/zip') {
    const chunks=[], central=[]; let offset=0, size=0;
    function header(n) { const b=new Uint8Array(n); return [b,new DataView(b.buffer)]; }
    for(const [name,value] of files) {
      const key=enc.encode(name), data=typeof value==='string'?enc.encode(value):value, sum=crc(data);
      const [h,v]=header(30); v.setUint32(0,0x04034b50,true); v.setUint16(4,20,true); v.setUint16(6,0x800,true); v.setUint16(12,33,true); v.setUint32(14,sum,true); v.setUint32(18,data.length,true); v.setUint32(22,data.length,true); v.setUint16(26,key.length,true);
      const [c,w]=header(46); w.setUint32(0,0x02014b50,true); w.setUint16(4,20,true); w.setUint16(6,20,true); w.setUint16(8,0x800,true); w.setUint16(14,33,true); w.setUint32(16,sum,true); w.setUint32(20,data.length,true); w.setUint32(24,data.length,true); w.setUint16(28,key.length,true); w.setUint32(42,offset,true);
      chunks.push(h,key,data); central.push(c,key); offset+=h.length+key.length+data.length; size+=c.length+key.length;
    }
    const [e,v]=header(22); v.setUint32(0,0x06054b50,true); v.setUint16(8,files.length,true); v.setUint16(10,files.length,true); v.setUint32(12,size,true); v.setUint32(16,offset,true);
    return new Blob([...chunks,...central,e],{type});
  }
  const relNS='http://schemas.openxmlformats.org/package/2006/relationships';
  const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const sheetNS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const decl='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const rel=(id,type,target)=>`<Relationship Id="${id}" Type="${office}/${type}" Target="${target}"/>`;
  const rels=s=>`${decl}<Relationships xmlns="${relNS}">${s}</Relationships>`;
  function cell(col,row,value) { const ref=col+row; return typeof value==='number' && Number.isFinite(value) ? `<c r="${ref}"><v>${value}</v></c>` : `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xml(value)}</t></is></c>`; }
  async function imageBytes(source) {
    let blob=source;
    if(typeof source==='string'){const response=await fetch(source,{mode:'cors',signal:AbortSignal.timeout(12000)});if(!response.ok)throw Error('Imagem indisponível');blob=await response.blob();}
    const bitmap=await createImageBitmap(blob);
    try { const canvas=document.createElement('canvas');canvas.width=800;canvas.height=500;const ctx=canvas.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,canvas.width,canvas.height);ctx.drawImage(bitmap,0,0,canvas.width,canvas.height);const blob=await new Promise(r=>canvas.toBlob(r,'image/jpeg',0.82));if(!blob)throw Error('Imagem inválida');return new Uint8Array(await blob.arrayBuffer()); } finally { bitmap.close(); }
  }
  async function create(items,options={}) {
    if(items.length>10000) throw Error('Exporte até 10.000 registros por vez.');
    items=items.map((a,i)=>({...a,coverKey:i+1}));
    const originals=items.filter(a=>!a.continuacao), continuations=items.filter(a=>a.continuacao);
    const gap=originals.length>0&&continuations.length>0?2:0;
    items=[...originals,...continuations];
    const images=new Map(), failures=[];
    if(options.images) {
      let next=0,done=0;
      await Promise.all(Array.from({length:4},async()=>{ while(next<items.length) { const i=next++; const source=options.localFiles?.get(items[i].coverKey)||items[i].imagem; if(source) { try { images.set(i,await imageBytes(source)); } catch { failures.push(items[i].nome); } } done++; options.progress?.(done,items.length); } }));
    }
    const files=[]; const add=(n,v)=>files.push([n,v]);
    const headers=['NUM.','NOME','EPS','TEMP',"OVA’S",'FILME','QUALIDADE','AUTOR','ESTÚDIO'];
    if(options.season) headers.push('TEMPORADA');
    const cols='ABCDEFGHIJ';
    let rows=`<row r="1">${headers.map((h,i)=>cell(cols[i],1,h)).join('')}</row>`;
    const notes=[], shapes=[], vmlRels=[];
    const pictures=[], pictureRels=[], coverRows=[];
    items.forEach((a,i)=>{
      const row=i+2+(i>=originals.length?gap:0); const values=[(options.start??1)+i,a.nome,a.eps??'',1,0,0,a.qualidade??'',a.autor??'',a.estudio??'']; if(options.season) values.push(a.temporada??'');
      rows+=`<row r="${row}">${values.map((v,j)=>cell(cols[j],row,v)).join('')}</row>`;
      if(images.has(i)) {
        notes.push(`<comment ref="B${row}" authorId="0"><text><t xml:space="preserve"> </t></text></comment>`);
        const image=images.get(i); let fill='<v:fill color2="#ffffff"/>';
        if(image) {
          const rid=`rId${i+1}`; add(`xl/media/capa${i+1}.jpeg`,image); vmlRels.push(rel(rid,'image',`../media/capa${i+1}.jpeg`)); fill=`<v:fill type="frame" o:relid="${rid}"/>`;
          // Standard DrawingML pictures remain visible in the Capas sheet even
          // when a spreadsheet viewer does not render picture-filled notes.
          const k=pictures.length, pictureId=k+1, pictureRid=`rId${pictureId}`;
          pictureRels.push(rel(pictureRid,'image',`../media/capa${i+1}.jpeg`));
          coverRows.push(`<row r="${k+2}" ht="141.73" customHeight="1">${cell('A',k+2,values[0])}${cell('B',k+2,a.nome)}</row>`);
          pictures.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${k+1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="2880000" cy="1800000"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${pictureId}" name="Capa ${pictureId}" descr="${xml(a.nome)}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${pictureRid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2880000" cy="1800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`);
        }
        const r=row-1; shapes.push(`<v:shape id="_x0000_s${1025+i}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:5pt;width:226.77pt;height:141.73pt;z-index:1;visibility:hidden" fillcolor="#ffffff" o:insetmode="auto">${fill}<v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto" inset="0,0,0,0"><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>2, 15, ${r}, 2, 5, 10, ${r+9}, 9</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>`);
      }
    });
    const hasNotes=notes.length>0;
    add('[Content_Types].xml',`${decl}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>${hasNotes?'<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>':''}${pictures.length?'<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>':''}</Types>`);
    add('_rels/.rels',rels(rel('rId1','officeDocument','xl/workbook.xml')));
    add('xl/workbook.xml',`${decl}<workbook xmlns="${sheetNS}" xmlns:r="${office}"><sheets><sheet name="Animes" sheetId="1" r:id="rId1"/>${pictures.length?'<sheet name="Capas" sheetId="2" r:id="rId2"/>':''}</sheets></workbook>`);
    add('xl/_rels/workbook.xml.rels',rels(rel('rId1','worksheet','worksheets/sheet1.xml')+(pictures.length?rel('rId2','worksheet','worksheets/sheet2.xml'):'')));
    add('xl/worksheets/sheet1.xml',`${decl}<worksheet xmlns="${sheetNS}" xmlns:r="${office}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="1" width="9" customWidth="1"/><col min="2" max="2" width="48" customWidth="1"/><col min="3" max="7" width="15" customWidth="1"/><col min="8" max="10" width="30" customWidth="1"/></cols><sheetData>${rows}</sheetData><autoFilter ref="A1:${options.season?'J':'I'}${items.length+gap+1}"/>${hasNotes?'<legacyDrawing r:id="rId2"/>':''}</worksheet>`);
    if(hasNotes) {
      add('xl/comments1.xml',`${decl}<comments xmlns="${sheetNS}"><authors><author>Organizador de Animes</author></authors><commentList>${notes.join('')}</commentList></comments>`);
      add('xl/worksheets/_rels/sheet1.xml.rels',rels(rel('rId1','comments','../comments1.xml')+rel('rId2','vmlDrawing','../drawings/vmlDrawing1.vml')));
      add('xl/drawings/vmlDrawing1.vml',`<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes.join('')}</xml>`);
      if(vmlRels.length) add('xl/drawings/_rels/vmlDrawing1.vml.rels',rels(vmlRels.join('')));
    }
    if(pictures.length) {
      add('xl/worksheets/sheet2.xml',`${decl}<worksheet xmlns="${sheetNS}" xmlns:r="${office}"><cols><col min="1" max="1" width="10" customWidth="1"/><col min="2" max="2" width="48" customWidth="1"/><col min="3" max="3" width="45" customWidth="1"/></cols><sheetData><row r="1">${cell('A',1,'NUM.')}${cell('B',1,'NOME')}${cell('C',1,'CAPA')}</row>${coverRows.join('')}</sheetData><drawing r:id="rId1"/></worksheet>`);
      add('xl/worksheets/_rels/sheet2.xml.rels',rels(rel('rId1','drawing','../drawings/drawing1.xml')));
      add('xl/drawings/drawing1.xml',`${decl}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${office}">${pictures.join('')}</xdr:wsDr>`);
      add('xl/drawings/_rels/drawing1.xml.rels',rels(pictureRels.join('')));
    }
    return {blob:zip(files,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),failures};
  }
  return {create,zip};
})();
