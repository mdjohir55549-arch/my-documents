/* চেপে ধরলে অপশন + Word ফাইল */
document.head.insertAdjacentHTML('beforeend','<style>.text{font-size:calc(min(95vw,595px)*.03)}</style>');

/* ---------- চেপে ধরার মেনু ---------- */
function options(list){
  open(list.map(()=>'<button></button>').join(''));
  [...sheet.children].forEach((b,i)=>{b.textContent=list[i][0];b.onpointerdown=e=>e.preventDefault();b.onclick=()=>{close();list[i][1]()}});
}
doc.addEventListener('pointerdown',e=>{
  const t=e.target.closest('.text'); if(!t||moving)return;
  const onPic=[...t.parentElement.querySelectorAll('.pic')].some(i=>{const r=i.getBoundingClientRect();return e.clientX>=r.left&&e.clientX<=r.right&&e.clientY>=r.top&&e.clientY<=r.bottom});
  if(onPic)return;
  const x=e.clientX,y=e.clientY,td=e.target.closest('td');
  const timer=setTimeout(()=>{
    cur=t;
    if(td){
      if(!range||!td.contains(range.startContainer)){range=document.createRange();range.selectNodeContents(td);range.collapse(false)}
      options([...M.Table.slice(1),['লেখা বোল্ড',()=>cmd('bold')],['লেখা মাঝে',()=>cmd('justifyCenter')],['বন্ধ',close]]);
    }else{
      options([['কাট',()=>cmd('cut')],['কপি',()=>cmd('copy')],...M.Format,['মন্তব্য',comment],['বন্ধ',close]]);
      sheet.style.maxHeight='35vh';sheet.style.overflowY='auto';
    }
  },600);
  const stop=ev=>{if(ev.type=='pointermove'&&Math.hypot(ev.clientX-x,ev.clientY-y)<8)return;clearTimeout(timer);['pointermove','pointerup','pointercancel'].forEach(n=>removeEventListener(n,stop))};
  ['pointermove','pointerup','pointercancel'].forEach(n=>addEventListener(n,stop));
});

/* ---------- Word (.docx) ---------- */
const esc=s=>s.replace(/[<>&"]/g,c=>({'<':'&lt;','>':'&gt;','&':'&amp;','"':'&quot;'}[c]));
const hex=c=>(c.match(/\d+/g)||[0,0,0]).slice(0,3).map(n=>(+n).toString(16).padStart(2,'0')).join('');
const enc=s=>new TextEncoder().encode(s);
function zip(files){
  const crc=d=>{let c=-1;for(const b of d){c^=b;for(let k=0;k<8;k++)c=(c>>>1)^(0xEDB88320&-(c&1))}return(c^-1)>>>0};
  const le=(...a)=>{const o=[];for(const [v,n] of a)for(let i=0;i<n;i++)o.push((v>>>(8*i))&255);return new Uint8Array(o)};
  const out=[],dir=[];let off=0;
  for(const [name,data] of files){
    const n=enc(name),info=[[20,2],[0x800,2],[0,2],[0,2],[33,2],[crc(data),4],[data.length,4],[data.length,4],[n.length,2],[0,2]];
    out.push(le([0x04034b50,4],...info),n,data);
    dir.push(le([0x02014b50,4],[20,2],...info,[0,2],[0,2],[0,2],[0,4],[off,4]),n);
    off+=30+n.length+data.length;
  }
  const size=dir.reduce((a,b)=>a+b.length,0);
  return new Blob([...out,...dir,le([0x06054b50,4],[0,4],[files.length,2],[files.length,2],[size,4],[off,4],[0,2])]);
}
function buildDocx(){
  const pages=[...doc.querySelectorAll('.page')],first=pages[0];
  const ratio=first.clientHeight/first.clientWidth;
  const W=ratio<1.35?12240:ratio>1.55?12240:11906, H=ratio<1.35?15840:ratio>1.55?20160:16838;
  const k=W/first.clientWidth, t0=first.firstChild;
  const mx=Math.round(t0.offsetLeft*k), my=Math.round(t0.offsetTop*k);
  const media=[],notes=[];let pid=1;

  function run(node){
    const el=node.parentElement,s=getComputedStyle(el),sz=Math.round(parseFloat(s.fontSize)*k/10);
    let hl='';for(let a=el;a&&!a.matches('.text,td');a=a.parentElement)if(a.style.backgroundColor){hl=hex(a.style.backgroundColor);break}
    const b=+s.fontWeight>=600?'<w:b/><w:bCs/>':'',i=s.fontStyle=='italic'?'<w:i/><w:iCs/>':'';
    const va=el.closest('sup')?'superscript':el.closest('sub')?'subscript':'';
    return '<w:r><w:rPr><w:rFonts w:ascii="Nirmala UI" w:hAnsi="Nirmala UI" w:cs="Nirmala UI"/>'+b+i+(el.closest('s,strike')?'<w:strike/>':'')+'<w:color w:val="'+hex(s.color)+'"/><w:sz w:val="'+sz+'"/><w:szCs w:val="'+sz+'"/>'+(el.closest('u')?'<w:u w:val="single"/>':'')+(hl?'<w:shd w:val="clear" w:fill="'+hl+'"/>':'')+(va?'<w:vertAlign w:val="'+va+'"/>':'')+'<w:lang w:bidi="bn-BD"/></w:rPr><w:t xml:space="preserve">'+esc(node.data)+'</w:t></w:r>';
  }
  function blocks(root,prefix){
    let out=[],runs='',pre=prefix||'';
    const align=el=>({center:'center',right:'right',justify:'both'}[getComputedStyle(el).textAlign]||'left');
    const flush=(el,force)=>{if(runs||force){out.push({el,xml:'<w:p><w:pPr><w:spacing w:after="'+Math.round(6*k)+'" w:line="312" w:lineRule="auto"/><w:jc w:val="'+align(el)+'"/></w:pPr>'+(pre?'<w:r><w:t xml:space="preserve">'+pre+'</w:t></w:r>':''),runs,end:'</w:p>'});runs='';pre=''}};
    const walk=(n,box)=>{
      if(n.nodeType==3){if(n.data)runs+=run(n);return}
      if(n.nodeName=='BR'){if(n.nextSibling)runs+='<w:r><w:br/></w:r>';return}
      if(n.nodeName=='TABLE'){flush(box);out.push({el:n,xml:table(n),runs:'',end:''});return}
      if(n.nodeName=='HR'){flush(box);out.push({el:n,xml:'<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="8" w:color="444444"/></w:pBdr></w:pPr>',runs:'',end:'</w:p>'});return}
      if(/^(P|DIV|LI|UL|OL|BLOCKQUOTE|H\d)$/.test(n.nodeName)){
        flush(box);
        if(n.nodeName=='LI')pre=n.parentElement.nodeName=='OL'?([...n.parentElement.children].indexOf(n)+1)+'. ':'• ';
        n.childNodes.forEach(c=>walk(c,n));flush(n,!n.querySelector('p,div,li,table'));return;
      }
      n.childNodes.forEach(c=>walk(c,box));
    };
    root.childNodes.forEach(c=>walk(c,root));flush(root);
    return out;
  }
  function table(tb){
    const rows=[...tb.rows],cols=Math.max(1,...rows.map(r=>r.cells.length)),cw=Math.floor((W-2*mx)/cols);
    const line=n=>'<w:'+n+' w:val="single" w:sz="6" w:color="444444"/>';
    return '<w:tbl><w:tblPr><w:tblW w:w="'+cw*cols+'" w:type="dxa"/><w:tblBorders>'+['top','left','bottom','right','insideH','insideV'].map(line).join('')+'</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'+('<w:gridCol w:w="'+cw+'"/>').repeat(cols)+'</w:tblGrid>'+rows.map(r=>'<w:tr>'+[...r.cells].map(c=>{
      const inner=blocks(c).map(p=>p.xml+p.runs+p.end).join('')||'<w:p/>';
      return '<w:tc><w:tcPr><w:tcW w:w="'+cw+'" w:type="dxa"/>'+(c.style.backgroundColor?'<w:shd w:val="clear" w:fill="'+hex(c.style.backgroundColor)+'"/>':'')+'</w:tcPr>'+inner+'</w:tc>';
    }).join('')+'</w:tr>').join('')+'</w:tbl>';
  }
  function picture(img){
    let src=img.src;
    if(!/^data:image\/(png|jpeg);/.test(src)){const c=document.createElement('canvas');c.width=img.naturalWidth;c.height=img.naturalHeight;c.getContext('2d').drawImage(img,0,0);src=c.toDataURL('image/png')}
    const ext=src.startsWith('data:image/png')?'png':'jpeg',n=media.length+1,id='img'+n;
    media.push({id,name:'image'+n+'.'+ext,data:Uint8Array.from(atob(src.split(',')[1]),c=>c.charCodeAt(0))});
    const E=v=>Math.round(v*k*635),cx=E(img.offsetWidth),cy=E(img.offsetHeight),rot=((+img.dataset.r||0)%360)*60000;
    const behind=img.classList.contains('behind')?1:0;
    const fx=(img.style.opacity?'<a:alphaModFix amt="'+Math.round(img.style.opacity*100000)+'"/>':'')+(img.style.filter?'<a:lum bright="30000"/>':'');
    return '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="'+pid+'" behindDoc="'+behind+'" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>'+E(img.offsetLeft)+'</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>'+E(img.offsetTop)+'</wp:posOffset></wp:positionV><wp:extent cx="'+cx+'" cy="'+cy+'"/><wp:wrapNone/><wp:docPr id="'+(pid++)+'" name="'+id+'"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="'+id+'"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="'+id+'">'+fx+'</a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm rot="'+rot+'"><a:off x="0" y="0"/><a:ext cx="'+cx+'" cy="'+cy+'"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
  }
  let body='';
  pages.forEach((page,pi)=>{
    const list=blocks(page.firstChild);
    if(!list.some(p=>p.end))list.push({el:page.firstChild,xml:'<w:p>',runs:'',end:'</w:p>'});
    const firstP=list.find(p=>p.end);
    if(pi)firstP.runs='<w:r><w:br w:type="page"/></w:r>'+firstP.runs;
    page.querySelectorAll('.pic').forEach(i=>firstP.runs+=picture(i));
    page.querySelectorAll('.pin').forEach(pin=>{
      const ps=list.filter(p=>p.end),p=ps.filter(p=>p.el.getBoundingClientRect().top<=pin.getBoundingClientRect().top+5).pop()||ps[0],id=notes.length;
      notes.push('<w:comment w:id="'+id+'" w:author="My Documents"><w:p><w:r><w:t>'+esc(pin.dataset.v)+'</w:t></w:r></w:p></w:comment>');
      p.runs='<w:commentRangeStart w:id="'+id+'"/>'+p.runs+'<w:commentRangeEnd w:id="'+id+'"/><w:r><w:commentReference w:id="'+id+'"/></w:r>';
    });
    body+=list.map(p=>p.xml+p.runs+p.end).join('');
  });
  const ns='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
  const head='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const rel=a=>head+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+a.map(([i,t,g])=>'<Relationship Id="'+i+'" Type="'+R+t+'" Target="'+g+'"/>').join('')+'</Relationships>';
  const M_='application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const sect='<w:sectPr><w:pgSz w:w="'+W+'" w:h="'+H+'"/><w:pgMar w:top="'+my+'" w:bottom="'+my+'" w:left="'+mx+'" w:right="'+mx+'" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
  const files=[
    ['[Content_Types].xml',enc(head+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="'+M_+'document.main+xml"/><Override PartName="/word/comments.xml" ContentType="'+M_+'comments+xml"/></Types>')],
    ['_rels/.rels',enc(rel([['r1','officeDocument','word/document.xml']]))],
    ['word/document.xml',enc(head+'<w:document '+ns+'><w:body>'+body+sect+'</w:body></w:document>')],
    ['word/comments.xml',enc(head+'<w:comments '+ns+'>'+notes.join('')+'</w:comments>')],
    ['word/_rels/document.xml.rels',enc(rel([['c1','comments','comments.xml'],...media.map(m=>[m.id,'image','media/'+m.name])]))],
    ...media.map(m=>['word/media/'+m.name,m.data])
  ];
  return zip(files);
}
function exportWord(){
  ask('ফাইলের নাম দিন',['যেমন: আবেদনপত্র'],async name=>{
    const file=(name.trim().replace(/[\\/:*?"<>|]/g,'')||'document')+'.docx';
    try{
      const blob=buildDocx(),P=window.Capacitor&&Capacitor.isNativePlatform()&&Capacitor.Plugins;
      if(!P){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=file;a.click();return}
      const data=await new Promise(ok=>{const r=new FileReader();r.onload=()=>ok(r.result.split(',')[1]);r.readAsDataURL(blob)});
      const saved=await P.Filesystem.writeFile({path:file,data,directory:'CACHE'});
      await P.Share.share({title:file,url:saved.uri});
    }catch(e){note('ফাইল বানানো যায়নি: '+e.message)}
  });
}
M.File.splice(2,0,['Word ফাইল বানান',exportWord]);
menus.children[0].click();

/* ---------- সেভ / সেভ এজ ---------- */
let fileName='';
const DIR={directory:'DOCUMENTS'};
const FS=()=>window.Capacitor&&Capacitor.isNativePlatform()&&Capacitor.Plugins.Filesystem;
const appOnly=()=>note('এই সুবিধা শুধু APK অ্যাপে কাজ করবে।');
async function writeDoc(name){
  const F=FS(); if(!F)return appOnly();
  try{
    const blob=buildDocx();
    const data=await new Promise(ok=>{const r=new FileReader();r.onload=()=>ok(r.result.split(',')[1]);r.readAsDataURL(blob)});
    await F.writeFile({...DIR,path:'MyDocuments/'+name+'.docx',data,recursive:true});
    await F.writeFile({...DIR,path:'MyDocuments/'+name+'.mydoc',data:doc.innerHTML,encoding:'utf8',recursive:true});
    fileName=name; note('সেভ হয়েছে: Documents/MyDocuments/'+name+'.docx');
  }catch(e){note('সেভ হয়নি: '+e.message)}
}
const saveAs=()=>ask('কোন নামে সেভ করবেন?',['ফাইলের নাম'],v=>{const n=v.trim().replace(/[\\/:*?"<>|]/g,'');if(n)writeDoc(n)});
const quickSave=()=>fileName?writeDoc(fileName):saveAs();
async function openDoc(){
  const F=FS(); if(!F)return appOnly();
  try{
    const {files}=await F.readdir({...DIR,path:'MyDocuments'});
    const list=files.map(f=>f.name).filter(n=>n.endsWith('.mydoc'));
    if(!list.length)return note('সেভ করা কোনো ফাইল নেই।');
    options([...list.map(n=>[n.slice(0,-6),async()=>{
      try{
        const r=await F.readFile({...DIR,path:'MyDocuments/'+n,encoding:'utf8'});
        doc.innerHTML=r.data; cur=doc.querySelector('.text'); range=null; fileName=n.slice(0,-6);
      }catch(e){note('খোলা যায়নি: '+e.message)}
    }]),['বন্ধ',close]]);
  }catch(e){note('সেভ করা কোনো ফাইল পাওয়া যায়নি।')}
}
function newDoc(){
  blank();
  const yes=sheet.querySelector('button'),old=yes.onclick;
  yes.onclick=()=>{old();fileName=''};
}
M.File=[['নতুন',newDoc],['সেভ',quickSave],['সেভ এজ',saveAs],['খুলুন',openDoc],...M.File.filter(x=>!['নতুন','সেভ','সেভ করা খুলুন'].includes(x[0]))];
menus.children[0].click();

/* ---------- অটো সেভ ---------- */
let autoTimer;
function autoSave(){
  clearTimeout(autoTimer);
  autoTimer=setTimeout(async()=>{
    const F=FS(); if(!F||!fileName)return;
    const path='MyDocuments/'+fileName;
    try{
      const blob=buildDocx();
      const data=await new Promise(ok=>{const r=new FileReader();r.onload=()=>ok(r.result.split(',')[1]);r.readAsDataURL(blob)});
      await F.writeFile({...DIR,path:path+'.docx',data});
      await F.writeFile({...DIR,path:path+'.mydoc',data:doc.innerHTML,encoding:'utf8'});
    }catch(e){note('অটো সেভ হয়নি: '+e.message)}
  },3000);
}
doc.addEventListener('input',autoSave);
addEventListener('pointerup',autoSave);
