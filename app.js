const TEMPLATE_URL='templates/water-flow-template.xlsm';
const tbody=document.getElementById('dataRows');
const statusEl=document.getElementById('status');
const keys=['position','depth','v20','v60','v80'];

for(let i=0;i<40;i++){
  const tr=document.createElement('tr');
  tr.innerHTML=`<td>${i}</td>${keys.map(k=>`<td><input inputmode="decimal" data-row="${i}" data-key="${k}"></td>`).join('')}`;
  tbody.appendChild(tr);
}

function val(row,key){return document.querySelector(`[data-row="${row}"][data-key="${key}"]`).value.trim();}
function clearRows(){document.querySelectorAll('tbody input').forEach(x=>x.value='');}
function fillDemo(){
  clearRows();
  const demo=[
    [0,0,0,0,0],
    [4,0.93,0.33,'',0.29],
    [8,0.99,0.35,'',0.30],
    [12,0.98,0.37,'',0.32],
    [16,1.04,0.38,'',0.32],
    [17.6,0,0,0,0]
  ];
  demo.forEach((r,i)=>keys.forEach((k,j)=>document.querySelector(`[data-row="${i}"][data-key="${k}"]`).value=r[j]));
}

function fillShallow(){
  clearRows();
  const demo=[
    [0,0,'',0,''],
    [5,0.15,'',0.16,''],
    [10,0.20,'',0.09,''],
    [15,0.25,'',0.18,''],
    [20,0.30,'',0.23,''],
    [25,0,'',0,'']
  ];
  demo.forEach((r,i)=>keys.forEach((k,j)=>document.querySelector(`[data-row="${i}"][data-key="${k}"]`).value=r[j]));
}
document.getElementById('deepBtn').onclick=fillDemo;
document.getElementById('shallowBtn').onclick=fillShallow;
fillDemo();

const photoInput=document.getElementById('photoInput');
const preview=document.getElementById('preview');
const previewWrap=document.getElementById('previewWrap');
let photoUrl='';
photoInput.addEventListener('change',()=>{
  const file=photoInput.files&&photoInput.files[0];
  if(!file)return;
  if(photoUrl)URL.revokeObjectURL(photoUrl);
  photoUrl=URL.createObjectURL(file);
  preview.src=photoUrl;
  previewWrap.classList.remove('hidden');
  statusEl.className='ok';
  statusEl.textContent='照片已載入。請先對照確認資料，再產生 Excel。';
});
document.getElementById('clearPhoto').onclick=()=>{
  photoInput.value='';
  preview.src='';
  previewWrap.classList.add('hidden');
  if(photoUrl)URL.revokeObjectURL(photoUrl);
  photoUrl='';
};


function xmlDoc(text){return new DOMParser().parseFromString(text,'application/xml');}
function xmlText(doc){return new XMLSerializer().serializeToString(doc);}
function firstByLocalName(root,name){return [...root.getElementsByTagNameNS('*',name)][0]||null;}
function allByLocalName(root,name){return [...root.getElementsByTagNameNS('*',name)];}

function setCell(doc,address,raw){
  if(raw===undefined||raw===null||String(raw).trim()==='') return; // 空白不碰公版
  const sheetData=firstByLocalName(doc,'sheetData');
  const rowNum=Number(address.match(/\d+/)[0]);
  let row=allByLocalName(sheetData,'row').find(r=>Number(r.getAttribute('r'))===rowNum);
  if(!row){
    row=doc.createElementNS(sheetData.namespaceURI,'row'); row.setAttribute('r',rowNum);
    const rows=allByLocalName(sheetData,'row');
    const before=rows.find(r=>Number(r.getAttribute('r'))>rowNum);
    before?sheetData.insertBefore(row,before):sheetData.appendChild(row);
  }
  let cell=allByLocalName(row,'c').find(c=>c.getAttribute('r')===address);
  if(!cell){cell=doc.createElementNS(row.namespaceURI,'c');cell.setAttribute('r',address);row.appendChild(cell);}
  [...cell.childNodes].forEach(n=>{if(n.nodeType===1)cell.removeChild(n)});
  const normalized=String(raw).trim().replace(/，/g,'.');
  const n=Number(normalized);
  if(Number.isFinite(n)){
    cell.removeAttribute('t');
    const v=doc.createElementNS(cell.namespaceURI,'v');v.textContent=String(n);cell.appendChild(v);
  }else{
    cell.setAttribute('t','inlineStr');
    const is=doc.createElementNS(cell.namespaceURI,'is');
    const t=doc.createElementNS(cell.namespaceURI,'t');t.textContent=normalized;
    is.appendChild(t);cell.appendChild(is);
  }
}

async function findWorksheetPath(zip,sheetName){
  const wbDoc=xmlDoc(await zip.file('xl/workbook.xml').async('text'));
  const sheet=allByLocalName(wbDoc,'sheet').find(s=>s.getAttribute('name')===sheetName);
  if(!sheet) throw new Error(`公版找不到工作表 ${sheetName}`);
  const rid=sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')||sheet.getAttribute('r:id');
  const relDoc=xmlDoc(await zip.file('xl/_rels/workbook.xml.rels').async('text'));
  const rel=allByLocalName(relDoc,'Relationship').find(r=>r.getAttribute('Id')===rid);
  if(!rel) throw new Error('找不到工作表關聯');
  let target=rel.getAttribute('Target').replace(/^\//,'');
  return target.startsWith('xl/')?target:`xl/${target}`;
}

async function exportFile(){
  statusEl.className='';statusEl.textContent='正在複製公版並寫入資料…';
  try{
    if(!window.JSZip) throw new Error('Excel 元件尚未載入，請確認網路連線');
    const res=await fetch(TEMPLATE_URL+'?v=4');
    if(!res.ok) throw new Error('讀取內建公版失敗');
    const original=await res.arrayBuffer();
    const zip=await JSZip.loadAsync(original);
    const path=await findWorksheetPath(zip,'w1');
    const sheetDoc=xmlDoc(await zip.file(path).async('text'));

    setCell(sheetDoc,'D3',document.getElementById('sampleNo').value);
    setCell(sheetDoc,'H3',document.getElementById('location').value);
    setCell(sheetDoc,'L3',document.getElementById('date').value);
    const [sh,sm]=(document.getElementById('startTime').value||'00:00').split(':');
    const [eh,em]=(document.getElementById('endTime').value||'00:00').split(':');
    setCell(sheetDoc,'R6',sh);setCell(sheetDoc,'R7',sm);setCell(sheetDoc,'R8',eh);setCell(sheetDoc,'R9',em);

    const left={position:'C',depth:'D',v20:'E',v60:'F',v80:'G'};
    const right={position:'K',depth:'L',v20:'M',v60:'N',v80:'O'};
    for(let i=0;i<40;i++){
      const cols=i<20?left:right;
      const row=8+(i%20);
      keys.forEach(k=>setCell(sheetDoc,`${cols[k]}${row}`,val(i,k)));
    }
    zip.file(path,xmlText(sheetDoc));

    // 要求 Excel 開啟時重新計算，但不重建任何版面或物件
    const wbPath='xl/workbook.xml';
    const wbDoc=xmlDoc(await zip.file(wbPath).async('text'));
    let calc=firstByLocalName(wbDoc,'calcPr');
    if(!calc){calc=wbDoc.createElementNS(wbDoc.documentElement.namespaceURI,'calcPr');wbDoc.documentElement.appendChild(calc);}
    calc.setAttribute('calcMode','auto');calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1');
    zip.file(wbPath,xmlText(wbDoc));
    if(zip.file('xl/calcChain.xml')) zip.remove('xl/calcChain.xml');

    const blob=await zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6},mimeType:'application/vnd.ms-excel.sheet.macroEnabled.12'});
    const a=document.createElement('a');
    const base=(document.getElementById('sampleNo').value||'水量測定').replace(/[\\/:*?"<>|]/g,'_');
    a.href=URL.createObjectURL(blob);a.download=`${base}_流量測定.xlsm`;a.click();
    setTimeout(()=>URL.revokeObjectURL(a.href),3000);
    statusEl.className='ok';statusEl.textContent='完成。已使用最新公版並保留右上時間公式、流量公式及原始版面。';
  }catch(e){console.error(e);statusEl.className='err';statusEl.textContent='失敗：'+e.message;}
}
document.getElementById('exportBtn').onclick=exportFile;
