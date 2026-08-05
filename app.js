const TEMPLATE_URL = 'templates/water-flow-template.xlsm';
const rowsEl = document.getElementById('dataRows');
const statusEl = document.getElementById('status');

function buildRows(){
  rowsEl.innerHTML='';
  for(let i=0;i<40;i++){
    const tr=document.createElement('tr');
    tr.innerHTML=`<td>${i}</td>${['position','depth','v20','v60','v80'].map(k=>`<td><input inputmode="decimal" data-row="${i}" data-key="${k}" aria-label="第${i}筆 ${k}"></td>`).join('')}`;
    rowsEl.appendChild(tr);
  }
}
function buildSheets(){
  const sel=document.getElementById('sheetSelect');
  for(let i=1;i<=24;i++){ const o=document.createElement('option');o.value=`w${i}`;o.textContent=`w${i}`;sel.appendChild(o); }
}
buildRows(); buildSheets();

document.getElementById('photoInput').addEventListener('change',e=>{
  const file=e.target.files?.[0]; if(!file)return;
  const img=document.getElementById('preview');
  img.src=URL.createObjectURL(file);
  document.getElementById('previewWrap').classList.remove('empty');
});

document.getElementById('clearBtn').addEventListener('click',()=>{
  document.querySelectorAll('#dataRows input').forEach(i=>i.value='');
});

document.getElementById('demoBtn').addEventListener('click',()=>{
  const demo=[
    [0,0,'',0,''],[4,0.93,0.33,'',0.29],[8,0.99,0.35,'',0.30],
    [12,0.98,0.37,'',0.32],[16,1.04,0.38,'',0.32],[17.6,0,'',0,'']
  ];
  document.querySelectorAll('#dataRows input').forEach(i=>i.value='');
  demo.forEach((r,idx)=>['position','depth','v20','v60','v80'].forEach((k,j)=>{
    document.querySelector(`[data-row="${idx}"][data-key="${k}"]`).value=r[j] ?? '';
  }));
  document.getElementById('sampleNo').value='15533W1-07';
  document.getElementById('location').value='大洲排水-新港橋';
  document.getElementById('date').value='115.08.05';
  document.getElementById('startTime').value='10:05';
  document.getElementById('endTime').value='10:27';
});

function setCell(ws, addr, raw){
  if(raw===undefined || raw===null || String(raw).trim()===''){
    delete ws[addr]; return;
  }
  const s=String(raw).trim().replace(/，/g,'.');
  const num=Number(s);
  ws[addr]=Number.isFinite(num) ? {t:'n',v:num} : {t:'s',v:s};
}
function timeParts(value){
  const [h='00',m='00']=(value||'00:00').split(':'); return [h.padStart(2,'0'),m.padStart(2,'0')];
}
function inputVal(row,key){ return document.querySelector(`[data-row="${row}"][data-key="${key}"]`).value; }

async function exportWorkbook(){
  statusEl.className='status'; statusEl.textContent='正在讀取內建公版…';
  try{
    if(typeof XLSX==='undefined') throw new Error('Excel 元件尚未載入，請確認網路連線後重新整理。');
    const res=await fetch(TEMPLATE_URL); if(!res.ok)throw new Error('讀取公版失敗。');
    const buf=await res.arrayBuffer();
    const wb=XLSX.read(buf,{type:'array',bookVBA:true,cellFormula:true,cellStyles:true});
    const sheetName=document.getElementById('sheetSelect').value;
    const ws=wb.Sheets[sheetName]; if(!ws)throw new Error(`公版中找不到 ${sheetName}`);

    setCell(ws,'D3',document.getElementById('sampleNo').value);
    setCell(ws,'H3',document.getElementById('location').value);
    setCell(ws,'L3',document.getElementById('date').value);
    const [sh,sm]=timeParts(document.getElementById('startTime').value);
    const [eh,em]=timeParts(document.getElementById('endTime').value);
    setCell(ws,'R6',sh); setCell(ws,'R7',sm); setCell(ws,'R8',eh); setCell(ws,'R9',em);

    const keys=['position','depth','v20','v60','v80'];
    const leftCols={position:'C',depth:'D',v20:'E',v60:'F',v80:'G'};
    const rightCols={position:'K',depth:'L',v20:'M',v60:'N',v80:'O'};
    for(let i=0;i<40;i++){
      const excelRow=8+(i%20), cols=i<20?leftCols:rightCols;
      keys.forEach(k=>setCell(ws,`${cols[k]}${excelRow}`,inputVal(i,k)));
    }
    wb.Workbook=wb.Workbook||{};
    wb.Workbook.CalcPr={calcMode:'auto',fullCalcOnLoad:true,forceFullCalc:true};
    const out=XLSX.write(wb,{bookType:'xlsm',type:'array',bookVBA:true,cellStyles:true,compression:true});
    const blob=new Blob([out],{type:'application/vnd.ms-excel.sheet.macroEnabled.12'});
    const a=document.createElement('a');
    const base=(document.getElementById('sampleNo').value||'水量測定').replace(/[\\/:*?"<>|]/g,'_');
    a.href=URL.createObjectURL(blob); a.download=`${base}_完成.xlsm`; a.click();
    setTimeout(()=>URL.revokeObjectURL(a.href),2000);
    statusEl.className='status ok'; statusEl.textContent=`完成：資料已寫入 ${sheetName}，Excel 開啟後會重新計算流量。`;
  }catch(err){
    console.error(err); statusEl.className='status err'; statusEl.textContent='失敗：'+err.message;
  }
}
document.getElementById('exportBtn').addEventListener('click',exportWorkbook);
