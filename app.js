const TEMPLATE_URL='templates/water-flow-template.xlsm';
const tbody=document.getElementById('dataRows');
const statusEl=document.getElementById('status');
const ocrStatus=document.getElementById('ocrStatus');
const keys=['position','depth','v20','v60','v80'];
const fields=['sampleNo','date','location','startTime','endTime'];
let files=[]; let records=[]; let activeIndex=0;

for(let i=0;i<40;i++){
  const tr=document.createElement('tr');
  tr.innerHTML=`<td>${i}</td>${keys.map(k=>`<td><input inputmode="decimal" data-row="${i}" data-key="${k}"></td>`).join('')}`;
  tbody.appendChild(tr);
}
const emptyRows=()=>Array.from({length:40},()=>({position:'',depth:'',v20:'',v60:'',v80:''}));
const blankRecord=(file)=>({file,sampleNo:'',date:'',location:'',startTime:'',endTime:'',rows:emptyRows(),rawText:''});

function syncCurrentFromUI(){
  if(!records.length)return; const r=records[activeIndex];
  fields.forEach(k=>r[k]=document.getElementById(k).value.trim());
  r.rows.forEach((row,i)=>keys.forEach(k=>row[k]=document.querySelector(`[data-row="${i}"][data-key="${k}"]`).value.trim()));
}
function loadRecord(i){
  syncCurrentFromUI(); activeIndex=i; const r=records[i];
  fields.forEach(k=>document.getElementById(k).value=r[k]||'');
  r.rows.forEach((row,n)=>keys.forEach(k=>{document.querySelector(`[data-row="${n}"][data-key="${k}"]`).value=row[k]||'';}));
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
input.onchange=()=>{
  files=[...(input.files||[])];records=files.map(blankRecord);activeIndex=0;
  const list=document.getElementById('fileList');list.innerHTML='';
  files.forEach(f=>{const d=document.createElement('div');d.className='file-item';const img=document.createElement('img');img.src=URL.createObjectURL(f);const s=document.createElement('span');s.textContent=f.name;d.append(img,s);list.appendChild(d);});
  document.getElementById('recognizeBtn').disabled=!files.length;
  document.getElementById('exportBtn').disabled=true;
  document.getElementById('resultCard').classList.add('hidden');
};

function normalizeText(t){return t.replace(/[，]/g,'.').replace(/[ＯO]/g,'0').replace(/[ＩIl|]/g,'1').replace(/\s+/g,' ');}
function parseHeader(text){
  const t=normalizeText(text); const out={};
  const sample=t.match(/\b\d{5}\s*W\s*\d\s*[-–]\s*\d{1,2}\b/i)||t.match(/\b\d{5}W\d-\d{1,2}\b/i);
  if(sample)out.sampleNo=sample[0].replace(/\s/g,'').toUpperCase().replace(/-(\d)$/,'-0$1');
  const date=t.match(/1\d{2}[.\/-]\d{1,2}[.\/-]\d{1,2}/);if(date)out.date=date[0].replace(/[\/-]/g,'.').split('.').map((x,i)=>i?x.padStart(2,'0'):x).join('.');
  const times=[...t.matchAll(/(?:^|\D)([01]?\d|2[0-3])\s*[:：.]\s*([0-5]\d)(?=\D|$)/g)].map(m=>`${m[1].padStart(2,'0')}:${m[2]}`);
  if(times[0])out.startTime=times[0];if(times[1])out.endTime=times[1];
  const loc=t.match(/[\u4e00-\u9fff]{2,}(?:排水|溪|河|橋)[\u4e00-\u9fff\-－0-9]*/);if(loc)out.location=loc[0].replace(/－/g,'-');
  return out;
}
async function recognize(){
  if(!files.length)return; document.getElementById('recognizeBtn').disabled=true;
  document.getElementById('exportBtn').disabled=true;
  for(let i=0;i<files.length;i++){
    ocrStatus.textContent=`辨識第 ${i+1}/${files.length} 張：${files[i].name}`;
    try{
      const result=await Tesseract.recognize(files[i],'chi_tra+eng',{logger:m=>{if(m.status==='recognizing text')ocrStatus.textContent=`第 ${i+1}/${files.length} 張辨識中 ${Math.round((m.progress||0)*100)}%`;}});
      records[i].rawText=result.data.text||'';Object.assign(records[i],parseHeader(records[i].rawText));
    }catch(e){console.error(e);records[i].rawText='';}
  }
  document.getElementById('resultCard').classList.remove('hidden');document.getElementById('exportBtn').disabled=false;
  loadRecord(0);renderTabs();ocrStatus.textContent='表頭辨識完成。請確認欄位與量測資料後產生 Excel。';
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
    const res=await fetch(TEMPLATE_URL+'?v=5');if(!res.ok)throw new Error('讀取內建公版失敗');const zip=await JSZip.loadAsync(await res.arrayBuffer());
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
