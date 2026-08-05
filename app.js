const TEMPLATE_URL='templates/water-flow-template.xlsm';
const tbody=document.getElementById('dataRows');
const statusEl=document.getElementById('status');
const ocrStatus=document.getElementById('ocrStatus');
const keys=['position','depth','v20','v60','v80'];
const fields=['sampleNo','date','location','startTime','endTime'];
let files=[]; let records=[]; let activeIndex=0; let worker=null;
let alignImage=null, alignFileIndex=0, clickPoints=[];

for(let i=0;i<40;i++){
  const tr=document.createElement('tr');
  tr.innerHTML=`<td>${i}</td>${keys.map(k=>`<td><input inputmode="decimal" data-row="${i}" data-key="${k}"></td>`).join('')}`;
  tbody.appendChild(tr);
}
const emptyRows=()=>Array.from({length:40},()=>({position:'',depth:'',v20:'',v60:'',v80:'',confidence:{}}));
const blankRecord=(file)=>({file,sampleNo:'',date:'',location:'',startTime:'',endTime:'',rows:emptyRows(),rawText:'',box:null});

function syncCurrentFromUI(){
  if(!records.length)return; const r=records[activeIndex];
  fields.forEach(k=>r[k]=document.getElementById(k).value.trim());
  r.rows.forEach((row,i)=>keys.forEach(k=>row[k]=document.querySelector(`[data-row="${i}"][data-key="${k}"]`).value.trim()));
}
function loadRecord(i){
  syncCurrentFromUI(); activeIndex=i; const r=records[i];
  fields.forEach(k=>document.getElementById(k).value=r[k]||'');
  r.rows.forEach((row,n)=>keys.forEach(k=>{
    const el=document.querySelector(`[data-row="${n}"][data-key="${k}"]`);
    el.value=row[k]||''; el.classList.toggle('warn-input',(row.confidence?.[k]??100)<55 && !!row[k]);
  }));
  renderTabs();
}
function renderTabs(){
  const el=document.getElementById('recordTabs');el.innerHTML='';
  records.forEach((r,i)=>{const b=document.createElement('button');b.className='tab'+(i===activeIndex?' active':'');b.textContent=r.sampleNo||`照片 ${i+1}`;b.onclick=()=>loadRecord(i);el.appendChild(b);});
}
function fillRows(data){const r=records[activeIndex];r.rows=emptyRows();data.forEach((arr,i)=>keys.forEach((k,j)=>r.rows[i][k]=arr[j]??''));loadRecord(activeIndex);}
document.getElementById('deepBtn').onclick=()=>fillRows([[0,0,0,0,0],[4,0.93,0.33,'',0.29],[8,0.99,0.35,'',0.30],[12,0.98,0.37,'',0.32],[16,1.04,0.38,'',0.32],[17.6,0,0,0,0]]);
document.getElementById('shallowBtn').onclick=()=>fillRows([[0,0,'',0,''],[5,0.15,'',0.16,''],[10,0.20,'',0.09,''],[15,0.25,'',0.18,''],[20,0.30,'',0.23,''],[25,0,'',0,'']]);

const input=document.getElementById('photoInput');
input.onchange=async()=>{
  files=[...(input.files||[])];records=files.map(blankRecord);activeIndex=0;
  const list=document.getElementById('fileList');list.innerHTML='';
  files.forEach((f,idx)=>{const d=document.createElement('div');d.className='file-item';const img=document.createElement('img');img.src=URL.createObjectURL(f);const s=document.createElement('span');s.textContent=f.name;d.append(img,s);d.onclick=()=>showAlign(idx);list.appendChild(d);});
  document.getElementById('recognizeBtn').disabled=!files.length;
  document.getElementById('exportBtn').disabled=true;
  document.getElementById('resultCard').classList.add('hidden');
  document.getElementById('alignCard').classList.toggle('hidden',!files.length);
  if(files.length) await showAlign(0);
};

function loadImage(file){return new Promise((resolve,reject)=>{const img=new Image();img.onload=()=>resolve(img);img.onerror=reject;img.src=URL.createObjectURL(file);});}
async function showAlign(idx){
  alignFileIndex=idx; alignImage=await loadImage(files[idx]);
  if(!records[idx].box) records[idx].box={x:.065,y:.155,w:.875,h:.49};
  drawAlign();
}
function drawAlign(){
  const c=document.getElementById('alignCanvas'),ctx=c.getContext('2d');
  const maxW=Math.min(900,c.parentElement.clientWidth||900),scale=maxW/alignImage.width;
  c.width=Math.round(alignImage.width*scale);c.height=Math.round(alignImage.height*scale);
  ctx.drawImage(alignImage,0,0,c.width,c.height);
  const b=records[alignFileIndex].box;ctx.strokeStyle='#0b78d0';ctx.lineWidth=4;ctx.fillStyle='rgba(11,120,208,.08)';
  ctx.fillRect(b.x*c.width,b.y*c.height,b.w*c.width,b.h*c.height);ctx.strokeRect(b.x*c.width,b.y*c.height,b.w*c.width,b.h*c.height);
}
document.getElementById('alignCanvas').onclick=e=>{
  const c=e.currentTarget,r=c.getBoundingClientRect();clickPoints.push({x:(e.clientX-r.left)/r.width,y:(e.clientY-r.top)/r.height});
  if(clickPoints.length===2){const a=clickPoints[0],b=clickPoints[1];records[alignFileIndex].box={x:Math.min(a.x,b.x),y:Math.min(a.y,b.y),w:Math.abs(a.x-b.x),h:Math.abs(a.y-b.y)};clickPoints=[];drawAlign();}
};
document.getElementById('resetBoxBtn').onclick=()=>{records[alignFileIndex].box={x:.065,y:.155,w:.875,h:.49};clickPoints=[];drawAlign();};
window.addEventListener('resize',()=>{if(alignImage)drawAlign();});

function cropCanvas(img,box,rel,threshold=true){
  const sx=(box.x+rel.x*box.w)*img.width, sy=(box.y+rel.y*box.h)*img.height;
  const sw=rel.w*box.w*img.width, sh=rel.h*box.h*img.height;
  const scale=Math.max(1.5,Math.min(3,900/Math.max(sw,1)));
  const c=document.createElement('canvas');c.width=Math.max(1,Math.round(sw*scale));c.height=Math.max(1,Math.round(sh*scale));
  const ctx=c.getContext('2d');ctx.drawImage(img,sx,sy,sw,sh,0,0,c.width,c.height);
  if(threshold){
    const im=ctx.getImageData(0,0,c.width,c.height),d=im.data;
    let sum=0;for(let i=0;i<d.length;i+=4)sum+=(d[i]+d[i+1]+d[i+2])/3;const avg=sum/(d.length/4),cut=Math.min(220,avg*.88);
    for(let i=0;i<d.length;i+=4){const g=(d[i]*.3+d[i+1]*.59+d[i+2]*.11);const v=g<cut?0:255;d[i]=d[i+1]=d[i+2]=v;}
    ctx.putImageData(im,0,0);
  }
  return c;
}
function cleanNumber(text){
  let s=String(text||'').replace(/[,，]/g,'.').replace(/[OoＯ]/g,'0').replace(/[lI|]/g,'1').replace(/[^0-9.\-]/g,'');
  if((s.match(/\./g)||[]).length>1){const p=s.indexOf('.');s=s.slice(0,p+1)+s.slice(p+1).replace(/\./g,'');}
  if(/^\./.test(s))s='0'+s;if(/^-\./.test(s))s='-0'+s;
  return s;
}
function normalizeText(t){return t.replace(/[，]/g,'.').replace(/[ＯO]/g,'0').replace(/[ＩIl|]/g,'1').replace(/\s+/g,' ');}
function parseHeader(text){
  const t=normalizeText(text); const out={};
  const sample=t.match(/\b\d{5}\s*W\s*\d\s*[-–]\s*\d{1,2}\b/i)||t.match(/\b\d{5}W\d-\d{1,2}\b/i);
  if(sample)out.sampleNo=sample[0].replace(/\s/g,'').toUpperCase().replace(/-(\d)$/,'-0$1');
  const date=t.match(/1\d{2}[.\/-]\d{1,2}[.\/-]\d{1,2}/);if(date)out.date=date[0].replace(/[\/-]/g,'.').split('.').map((x,i)=>i?x.padStart(2,'0'):x).join('.');
  const times=[...t.matchAll(/(?:^|\D)([01]?\d|2[0-3])\s*[:：.]?\s*([0-5]\d)(?=\D|$)/g)].map(m=>`${m[1].padStart(2,'0')}:${m[2]}`);
  if(times[0])out.startTime=times[0];if(times[1])out.endTime=times[1];
  const loc=t.match(/[\u4e00-\u9fff]{2,}(?:排水|溪|河)[\u4e00-\u9fff\-－0-9]*(?:橋|路橋|巷橋)?/);if(loc)out.location=loc[0].replace(/－/g,'-');
  return out;
}
async function ensureWorker(){
  if(worker)return worker;
  worker=await Tesseract.createWorker('chi_tra+eng',1,{logger:m=>{if(m.status==='recognizing text')ocrStatus.textContent=`OCR 載入／辨識中 ${Math.round((m.progress||0)*100)}%`;}});
  return worker;
}
async function ocrRegion(canvas,whitelist=null,psm=7){
  const w=await ensureWorker();
  await w.setParameters({tessedit_pageseg_mode:String(psm),preserve_interword_spaces:'1',...(whitelist?{tessedit_char_whitelist:whitelist}:{})});
  const r=await w.recognize(canvas);return {text:(r.data.text||'').trim(),confidence:r.data.confidence||0};
}
async function recognizeRecord(i){
  const img=await loadImage(files[i]),box=records[i].box||{x:.065,y:.155,w:.875,h:.49},rec=records[i];
  // Header areas within selected table box.
  const headerAll=await ocrRegion(cropCanvas(img,box,{x:0,y:0,w:1,h:.18},false),null,6);
  rec.rawText=headerAll.text;Object.assign(rec,parseHeader(headerAll.text));
  if(!rec.sampleNo){const x=await ocrRegion(cropCanvas(img,box,{x:.10,y:0,w:.18,h:.10}), '0123456789Ww-',7);const p=parseHeader(x.text);if(p.sampleNo)rec.sampleNo=p.sampleNo;}
  if(!rec.date){const x=await ocrRegion(cropCanvas(img,box,{x:.57,y:0,w:.16,h:.10}), '0123456789./-',7);const p=parseHeader(x.text);if(p.date)rec.date=p.date;}
  if(!rec.location){const x=await ocrRegion(cropCanvas(img,box,{x:.28,y:0,w:.30,h:.10}),null,7);rec.location=x.text.replace(/\s/g,'').replace(/[|]/g,'');}
  if(!rec.startTime||!rec.endTime){const x=await ocrRegion(cropCanvas(img,box,{x:.74,y:0,w:.25,h:.12}), '0123456789:.-',6);const p=parseHeader(x.text);rec.startTime=rec.startTime||p.startTime||'';rec.endTime=rec.endTime||p.endTime||'';}
  // Fixed left-side grid. Process first 12 rows; stop after three blank rows after data begins.
  const col={position:[.045,.125],depth:[.125,.205],v20:[.205,.275],v60:[.275,.345],v80:[.345,.415]};
  const dataTop=.177,dataBottom=.79,rowH=(dataBottom-dataTop)/20;
  let seen=false,blankRun=0;
  for(let row=0;row<12;row++){
    ocrStatus.textContent=`第 ${i+1}/${files.length} 張：辨識第 ${row} 列…`;
    let nonblank=0;
    for(const k of keys){
      const [x1,x2]=col[k],pad=.008;
      const c=cropCanvas(img,box,{x:x1+pad,y:dataTop+row*rowH+.003,w:(x2-x1)-pad*2,h:rowH-.006});
      const r=await ocrRegion(c,'0123456789.-',7),val=cleanNumber(r.text);
      rec.rows[row][k]=val;rec.rows[row].confidence[k]=r.confidence;if(val!=='')nonblank++;
    }
    if(nonblank>=2){seen=true;blankRun=0;}else if(seen){blankRun++;if(blankRun>=3)break;}
  }
  // Apply depth rule, but do not overwrite values the OCR actually found.
  rec.rows.forEach(row=>{const d=Number(row.depth);if(Number.isFinite(d)&&row.depth!==''){
    if(d<.40){row.v20='';row.v80='';}else{row.v60='';}
  }});
}
async function recognize(){
  if(!files.length)return;document.getElementById('recognizeBtn').disabled=true;document.getElementById('exportBtn').disabled=true;
  try{
    for(let i=0;i<files.length;i++){ocrStatus.textContent=`準備辨識第 ${i+1}/${files.length} 張：${files[i].name}`;await recognizeRecord(i);}
    document.getElementById('resultCard').classList.remove('hidden');document.getElementById('exportBtn').disabled=false;loadRecord(0);renderTabs();
    ocrStatus.textContent='固定版型辨識完成。黃色欄位代表信心較低，請確認後產生 Excel。';
  }catch(e){console.error(e);ocrStatus.textContent='辨識失敗：'+e.message;}
  document.getElementById('recognizeBtn').disabled=false;
}
document.getElementById('recognizeBtn').onclick=recognize;

function xmlDoc(text){return new DOMParser().parseFromString(text,'application/xml');}
function xmlText(doc){return new XMLSerializer().serializeToString(doc);}
function firstByLocalName(root,name){return [...root.getElementsByTagNameNS('*',name)][0]||null;}
function allByLocalName(root,name){return [...root.getElementsByTagNameNS('*',name)];}
function setCell(doc,address,raw){
  if(raw===undefined||raw===null||String(raw).trim()==='') return;
  const sheetData=firstByLocalName(doc,'sheetData'),rowNum=Number(address.match(/\d+/)[0]);
  let row=allByLocalName(sheetData,'row').find(r=>Number(r.getAttribute('r'))===rowNum);
  if(!row){row=doc.createElementNS(sheetData.namespaceURI,'row');row.setAttribute('r',rowNum);const before=allByLocalName(sheetData,'row').find(r=>Number(r.getAttribute('r'))>rowNum);before?sheetData.insertBefore(row,before):sheetData.appendChild(row);}
  let cell=allByLocalName(row,'c').find(c=>c.getAttribute('r')===address);
  if(!cell){cell=doc.createElementNS(row.namespaceURI,'c');cell.setAttribute('r',address);row.appendChild(cell);}
  [...cell.childNodes].forEach(n=>{if(n.nodeType===1)cell.removeChild(n)});
  const normalized=String(raw).trim().replace(/，/g,'.'),n=Number(normalized);
  if(Number.isFinite(n)){cell.removeAttribute('t');const v=doc.createElementNS(cell.namespaceURI,'v');v.textContent=String(n);cell.appendChild(v);}
  else{cell.setAttribute('t','inlineStr');const is=doc.createElementNS(cell.namespaceURI,'is'),t=doc.createElementNS(cell.namespaceURI,'t');t.textContent=normalized;is.appendChild(t);cell.appendChild(is);}
}
async function worksheetPath(zip,sheetName){
  const wb=xmlDoc(await zip.file('xl/workbook.xml').async('text'));const sh=allByLocalName(wb,'sheet').find(s=>s.getAttribute('name')===sheetName);if(!sh)throw new Error(`找不到工作表 ${sheetName}`);
  const rid=sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')||sh.getAttribute('r:id');
  const rel=allByLocalName(xmlDoc(await zip.file('xl/_rels/workbook.xml.rels').async('text')),'Relationship').find(r=>r.getAttribute('Id')===rid);let target=rel.getAttribute('Target').replace(/^\//,'');return target.startsWith('xl/')?target:`xl/${target}`;
}
function sheetFromSample(sample){const m=String(sample).match(/-(\d{1,2})$/);if(!m)throw new Error(`採樣編號無法判斷工作表：${sample}`);return 'w'+Number(m[1]);}
async function exportFile(){
  syncCurrentFromUI();statusEl.className='';statusEl.textContent='正在複製公版並寫入資料…';
  try{
    const res=await fetch(TEMPLATE_URL+'?v=6');if(!res.ok)throw new Error('讀取內建公版失敗');const zip=await JSZip.loadAsync(await res.arrayBuffer());
    for(const r of records){
      if(!r.sampleNo)continue;const path=await worksheetPath(zip,sheetFromSample(r.sampleNo));const doc=xmlDoc(await zip.file(path).async('text'));
      setCell(doc,'D3',r.sampleNo);setCell(doc,'H3',r.location);setCell(doc,'L3',r.date);
      const [sh,sm]=(r.startTime||'').split(':'),[eh,em]=(r.endTime||'').split(':');setCell(doc,'R6',sh);setCell(doc,'R7',sm);setCell(doc,'R8',eh);setCell(doc,'R9',em);
      const left={position:'C',depth:'D',v20:'E',v60:'F',v80:'G'},right={position:'K',depth:'L',v20:'M',v60:'N',v80:'O'};
      r.rows.forEach((row,i)=>{const cols=i<20?left:right,rr=8+(i%20);keys.forEach(k=>setCell(doc,`${cols[k]}${rr}`,row[k]));});zip.file(path,xmlText(doc));
    }
    const wbPath='xl/workbook.xml',wb=xmlDoc(await zip.file(wbPath).async('text'));let calc=firstByLocalName(wb,'calcPr');if(!calc){calc=wb.createElementNS(wb.documentElement.namespaceURI,'calcPr');wb.documentElement.appendChild(calc);}calc.setAttribute('calcMode','auto');calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1');zip.file(wbPath,xmlText(wb));if(zip.file('xl/calcChain.xml'))zip.remove('xl/calcChain.xml');
    const blob=await zip.generateAsync({type:'blob',compression:'DEFLATE',mimeType:'application/vnd.ms-excel.sheet.macroEnabled.12'});const a=document.createElement('a');const project=(records.find(r=>r.sampleNo)?.sampleNo||'水量測定').replace(/W\d-\d+$/i,'W').replace(/[\\/:*?"<>|]/g,'_');a.href=URL.createObjectURL(blob);a.download=`${project}_流量測定.xlsm`;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),3000);statusEl.className='ok';statusEl.textContent='完成：已依採樣編號寫入對應 w 工作表。';
  }catch(e){console.error(e);statusEl.className='err';statusEl.textContent='失敗：'+e.message;}
}
document.getElementById('exportBtn').onclick=exportFile;
