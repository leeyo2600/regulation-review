"use strict";
var modelReady=false;
const $ = id => document.getElementById(id);
const escapeHTML = value => String(value ?? "").replace(/[&<>"']/g, ch => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));
const kinds = {criteria:"판단기준",registry:"기존 등록규제",example:"검토사례",reference:"참고자료"};
let token = location.hash.slice(1) || sessionStorage.getItem("lawJudgeToken") || "";
if (location.hash) { sessionStorage.setItem("lawJudgeToken",token); history.replaceState(null,"",location.pathname); }
let current = null, selected = 0, working = false, stopped = false;
let activeOperation = null;
const operationStorageKey = 'lawJudgeActiveOperation';
let fileQueue = [], batch = null, resultCollection = [];
const resultStorageKey = 'lawJudgeResultCollection';
class CancelledJob extends Error {constructor(){super('작업을 중단했습니다.');this.cancelled=true;}}
/* Excel (XLSX) input and sample forms (2026-11-18).
   An uploaded .xlsx is read here (first sheet) and sent to the app as CSV, which the CSV reader already understands
   (현행·개정안 열 / 개정안 열 / 조문 내용 열). The sample forms are built here too, so no template file has to sit on disk. */
const Xlsx=(()=>{
  const CRC=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0;}return t;})();
  const crc32=bytes=>{let c=0xFFFFFFFF;for(const b of bytes)c=CRC[(c^b)&255]^(c>>>8);return (c^0xFFFFFFFF)>>>0;};
  const enc=new TextEncoder();
  /* Store-only ZIP (no compression): enough for small generated workbooks. */
  function zip(files){
    const parts=[],central=[];let offset=0;
    for(const [name,text] of files){
      const data=typeof text==='string'?enc.encode(text):text, nameBytes=enc.encode(name), crc=crc32(data);
      const local=new DataView(new ArrayBuffer(30));
      [[0,0x04034b50,4],[4,20,2],[6,0x0800,2],[8,0,2],[10,0,2],[12,0x21,2],[14,crc,4],[18,data.length,4],[22,data.length,4],[26,nameBytes.length,2],[28,0,2]]
        .forEach(([at,v,size])=>size===4?local.setUint32(at,v,true):local.setUint16(at,v,true));
      parts.push(new Uint8Array(local.buffer),nameBytes,data);
      const dir=new DataView(new ArrayBuffer(46));
      [[0,0x02014b50,4],[4,20,2],[6,20,2],[8,0x0800,2],[10,0,2],[12,0,2],[14,0x21,2],[16,crc,4],[20,data.length,4],[24,data.length,4],[28,nameBytes.length,2],[30,0,2],[32,0,2],[34,0,2],[36,0,2],[38,0,4],[42,offset,4]]
        .forEach(([at,v,size])=>size===4?dir.setUint32(at,v,true):dir.setUint16(at,v,true));
      central.push(new Uint8Array(dir.buffer),nameBytes);
      offset+=30+nameBytes.length+data.length;
    }
    const size=central.reduce((s,p)=>s+p.length,0), end=new DataView(new ArrayBuffer(22));
    [[0,0x06054b50,4],[4,0,2],[6,0,2],[8,files.length,2],[10,files.length,2],[12,size,4],[16,offset,4],[20,0,2]]
      .forEach(([at,v,s])=>s===4?end.setUint32(at,v,true):end.setUint16(at,v,true));
    return new Blob([...parts,...central,new Uint8Array(end.buffer)]);
  }
  /* Reads every entry of a ZIP (stored or deflated) with the browser's own decompressor. */
  async function unzip(buffer){
    const view=new DataView(buffer), bytes=new Uint8Array(buffer), out=new Map();
    let end=-1;for(let i=buffer.byteLength-22;i>=Math.max(0,buffer.byteLength-65557);i--)if(view.getUint32(i,true)===0x06054b50){end=i;break;}
    if(end<0)throw new Error('엑셀 파일을 읽지 못했습니다. .xlsx 형식인지 확인해 주세요.');
    let at=view.getUint32(end+16,true);const count=view.getUint16(end+10,true), dec=new TextDecoder();
    for(let k=0;k<count;k++){
      if(view.getUint32(at,true)!==0x02014b50)break;
      const method=view.getUint16(at+10,true), csize=view.getUint32(at+20,true), nlen=view.getUint16(at+28,true), xlen=view.getUint16(at+30,true), clen=view.getUint16(at+32,true), local=view.getUint32(at+42,true);
      const name=dec.decode(bytes.subarray(at+46,at+46+nlen));
      const start=local+30+view.getUint16(local+26,true)+view.getUint16(local+28,true), data=bytes.subarray(start,start+csize);
      out.set(name.replace(/^\/+/,''),{method,data});
      at+=46+nlen+xlen+clen;
    }
    return async name=>{
      const e=out.get(name);if(!e)return null;
      if(e.method===0)return dec.decode(e.data);
      if(e.method!==8)throw new Error('엑셀 파일의 압축 방식을 읽지 못했습니다. 엑셀에서 다시 저장해 주세요.');
      return await new Response(new Blob([e.data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
    };
  }
  const xml=text=>new DOMParser().parseFromString(text,'application/xml');
  const kids=(node,name)=>[...node.getElementsByTagNameNS('*',name)];
  const textOf=node=>kids(node,'t').filter(t=>!t.closest('rPh')).map(t=>t.textContent).join('');
  const colIndex=ref=>{let n=0;for(const ch of String(ref).replace(/\d+$/,''))n=n*26+ch.charCodeAt(0)-64;return n-1;};
  /* First sheet of an .xlsx file as CSV text (UTF-8 with BOM). */
  async function toCsv(file){
    if(typeof DecompressionStream!=='function')throw new Error('이 브라우저에서는 엑셀 파일을 읽을 수 없습니다. Edge 또는 Chrome에서 열어 주세요.');
    const read=await unzip(await file.arrayBuffer());
    const book=await read('xl/workbook.xml');if(!book)throw new Error('엑셀 통합 문서를 찾지 못했습니다. .xlsx 형식인지 확인해 주세요.');
    const sheet=kids(xml(book),'sheet').find(s=>s.getAttribute('state')!=='hidden');
    if(!sheet)throw new Error('엑셀 파일에 시트가 없습니다.');
    const rid=sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')||sheet.getAttribute('r:id');
    const rels=xml(await read('xl/_rels/workbook.xml.rels')||'<x/>');
    const target=(kids(rels,'Relationship').find(r=>r.getAttribute('Id')===rid)?.getAttribute('Target')||'worksheets/sheet1.xml');
    const path=target.startsWith('/')?target.slice(1):'xl/'+target.replace(/^\.\//,'');
    const sharedText=await read('xl/sharedStrings.xml'), shared=sharedText?kids(xml(sharedText),'si').map(textOf):[];
    const sheetXml=await read(path);if(!sheetXml)throw new Error('엑셀 시트를 읽지 못했습니다.');
    const rows=[];
    for(const row of kids(xml(sheetXml),'row')){
      const values=[];
      for(const c of kids(row,'c')){
        const type=c.getAttribute('t'), v=kids(c,'v')[0]?.textContent??'';
        const value=type==='s'?shared[Number(v)]??'':type==='inlineStr'?textOf(c):type==='b'?(v==='1'?'TRUE':'FALSE'):v;
        values[colIndex(c.getAttribute('r'))]=value;
      }
      const r=Number(row.getAttribute('r'))||rows.length+1;rows[r-1]=values;
    }
    const filled=rows.map(r=>Array.from(r||[],v=>String(v??'').replace(/\r\n?/g,'\n'))).filter(r=>r.some(v=>v.trim()));
    if(filled.length<2)throw new Error('엑셀 첫 번째 시트에 제목 줄과 내용이 없습니다. 첫 줄에 열 이름(예: 현행, 개정안), 둘째 줄부터 조문을 적어 주세요.');
    const width=Math.max(...filled.map(r=>r.length));
    return '﻿'+filled.map(r=>Array.from({length:width},(_,i)=>{const v=r[i]??'';return /[",\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v;}).join(',')).join('\r\n')+'\r\n';
  }
  const esc=v=>String(v).replace(/[&<>"]/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[ch]));
  const ref=(c,r)=>{let s='',n=c+1;while(n){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26);}return s+(r+1);};
  function sheetXml(rows,widths,{header=true}={}){
    const cells=rows.map((row,r)=>'<row r="'+(r+1)+'">'+row.map((v,c)=>'<c r="'+ref(c,r)+'" t="inlineStr" s="'+(header&&r===0?1:2)+'"><is><t xml:space="preserve">'+esc(v)+'</t></is></c>').join('')+'</row>').join('');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
      (header?'<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>':'<sheetViews><sheetView workbookViewId="0"/></sheetViews>')+
      '<cols>'+widths.map((w,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+w+'" customWidth="1"/>').join('')+'</cols><sheetData>'+cells+'</sheetData></worksheet>';
  }
  /* sheets: [{name, rows, widths, header}] → .xlsx Blob (first sheet is the one the app reads). */
  function build(sheets){
    const ct='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+
      sheets.map((_,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('')+'</Types>';
    const rels='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    const wb='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+
      sheets.map((s,i)=>'<sheet name="'+esc(s.name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets></workbook>';
    const wbRels='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
      sheets.map((_,i)=>'<Relationship Id="rId'+(i+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')+
      '<Relationship Id="rId'+(sheets.length+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
    const styles='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
      '<fonts count="2"><font><sz val="11"/><name val="맑은 고딕"/><family val="3"/><charset val="129"/></font><font><b/><sz val="11"/><color rgb="FF1F3A68"/><name val="맑은 고딕"/><family val="3"/><charset val="129"/></font></fonts>'+
      '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDCE6F7"/><bgColor indexed="64"/></patternFill></fill></fills>'+
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFB4BFD0"/></left><right style="thin"><color rgb="FFB4BFD0"/></right><top style="thin"><color rgb="FFB4BFD0"/></top><bottom style="thin"><color rgb="FFB4BFD0"/></bottom><diagonal/></border></borders>'+
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'+
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'+
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs>'+
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    return zip([['[Content_Types].xml',ct],['_rels/.rels',rels],['xl/workbook.xml',wb],['xl/_rels/workbook.xml.rels',wbRels],['xl/styles.xml',styles],
      ...sheets.map((s,i)=>['xl/worksheets/sheet'+(i+1)+'.xml',sheetXml(s.rows,s.widths,{header:s.header!==false})])]);
  }
  return {toCsv,build};
})();
const XLSX_TYPE='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
/* 견본 (양식 설명용 예시 — 실제 법령 문구가 아님). The first sheet is what the app reads; 작성 방법 sheet is ignored. */
const SAMPLE_GUIDE={
  paired:[['엑셀 신구 대비 목록 작성 방법'],[''],['1. 첫 번째 시트(양식)만 읽습니다. 첫 줄은 열 이름, 둘째 줄부터 한 줄에 조문 하나입니다.'],
    ['2. 꼭 필요한 열: 현행, 개정안. 있으면 좋은 열: 법령명, 조문번호, 조문제목.'],['3. 신설 조문은 현행 칸에 <신설>, 삭제 조문은 개정안 칸에 <삭제>라고 적습니다.'],
    ['4. 현행 칸을 비우고 개정안만 적으면(법령명·조문번호 필요) 국가법령정보센터에서 현행 조문을 찾아 비교합니다.'],['5. 한 파일에 최대 1,000줄까지 검토합니다.'],[''],['※ 양식의 조문은 설명을 위한 예시이며 실제 법령 문구가 아닙니다.']],
};
const SAMPLE_FORMS={
  paired:{file:'신구대비목록_양식.xlsx',sheets:[
    {name:'양식',widths:[16,11,14,60,60],rows:[['법령명','조문번호','조문제목','현행','개정안'],
      ['식품위생법','제39조','영업 승계','제39조(영업 승계) ① 영업자의 지위를 승계한 자는 1개월 이내에 식품의약품안전처장에게 신고하여야 한다.','제39조(영업 승계) ① 영업자의 지위를 승계한 자는 15일 이내에 식품의약품안전처장에게 신고하여야 한다.']]},
    {name:'작성 방법',widths:[100],header:false,rows:SAMPLE_GUIDE.paired}]},
};
/* 신·구조문대비표 견본 (한글 HWPX, 11KB): 식품위생법 제39조 1건(신고 기한 1개월 → 15일), 바뀐 부분 파란 밑줄. */
const SAMPLE_HWPX_B64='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';
function saveBlob(blob,name){const url=URL.createObjectURL(blob),link=document.createElement('a');link.href=url;link.download=name;document.body.append(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),10000);}
function downloadSample(kind){
  if(kind==='hwpx'){const bin=atob(SAMPLE_HWPX_B64),bytes=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)bytes[i]=bin.charCodeAt(i);saveBlob(new Blob([bytes],{type:'application/hwp+zip'}),'신구조문대비표_양식.hwpx');return;}
  const form=SAMPLE_FORMS[kind];if(form)saveBlob(new Blob([Xlsx.build(form.sheets)],{type:XLSX_TYPE}),form.file);
}

function rememberResult(value){
  const index=resultCollection.findIndex(r=>r.run_id===value.run_id);
  if(index<0)resultCollection.push(value);else resultCollection[index]=value;
  try{sessionStorage.setItem(resultStorageKey,JSON.stringify(resultCollection.map(r=>({run_id:r.run_id,filename:r.filename}))));}catch{}
  renderFilePicker();
}
function renderFilePicker(){
  $('result-file-picker').hidden=resultCollection.length<2;
  $('file-select').innerHTML=resultCollection.map((r,i)=>`<option value="${escapeHTML(r.run_id)}">${i+1}. ${escapeHTML(r.filename)}</option>`).join('');
  $('file-select').value=current?.run_id||'';
}
async function loadResultCollection(){
  let entries=[];
  try{entries=JSON.parse(sessionStorage.getItem(resultStorageKey)||'[]');}catch{}
  if(!Array.isArray(entries))return;
  const values=await Promise.allSettled(entries.filter(e=>typeof e?.run_id==='string').map(e=>api('/api/runs/'+encodeURIComponent(e.run_id))));
  for(const value of values)if(value.status==='fulfilled'&&Array.isArray(value.value.results))rememberResult(value.value);
}
const queueLabels={queued:'대기',running:'검토 중',complete:'완료',failed:'실패',cancelled:'중단'};
function renderQueue(){
  $('queue-count').textContent=`${fileQueue.length}개 파일`;
  $('file-queue').innerHTML=fileQueue.length?fileQueue.map(entry=>`<li class="queue-item"><div class="queue-file"><strong>${escapeHTML(entry.label||entry.file.name)}</strong><p class="small muted">${escapeHTML(entry.detail||`${((entry.size??entry.file.size)/1024).toFixed(1)} KB`)}</p></div><span class="queue-state state-${entry.warning?'needs-review':entry.status}">${entry.warning?'확인 필요':queueLabels[entry.status]}</span>${entry.run_id?`<button type="button" class="quiet" data-view-result="${entry.run_id}">결과 보기</button>`:`<button type="button" class="quiet" data-remove-file="${entry.id}" aria-label="${escapeHTML(entry.file.name)} 목록에서 제거" ${batch?.active?'disabled':''}>제거</button>`}</li>`).join(''):'<li class="queue-empty">아직 추가한 파일이 없습니다.</li>';
  $("progress-state").textContent=working||batch?.active?"진행 중":"대기";
  const complete=fileQueue.filter(e=>e.status==='complete').length, failed=fileQueue.filter(e=>e.status==='failed').length;
  const ready=fileQueue.filter(e=>['queued','failed','cancelled'].includes(e.status)).length;
  $('queue-summary').textContent=fileQueue.length?`완료 ${complete}개 · 실패 ${failed}개 · 대기/재시도 ${ready}개`:'파일을 추가해 주세요.';
  $('start-batch').disabled=working||Boolean(batch?.active)||!ready;
  $('start-batch').textContent=ready?`${ready}개 파일 검토 시작`:'검토 시작';
}
async function addFiles(files){
  if(working||batch?.active)return;
  const errors=[];
  for(const file of files){
    try{
      validateFile(file,['.hwpx','.xlsx']);
      let upload=file;
      /* Excel: the first sheet goes to the app as CSV (the CSV reader picks the flow from the column names). */
      if(file.name.toLowerCase().endsWith('.xlsx'))upload=new File([await Xlsx.toCsv(file)],file.name.replace(/\.xlsx$/i,'')+' (엑셀).csv',{type:'text/csv'});
      fileQueue.push({id:crypto.randomUUID(),file:upload,label:file.name,size:file.size,status:'queued',detail:''});
    }catch(error){errors.push(`${file.name}: ${error.message}`);}
  }
  renderQueue();notice(errors.join('\n'),errors.length?'error':'info');
}
function renderProgress(progress={}){
  const labels={preparing:'검토 준비',extracting:'문서 추출',aligning:'조문 정리',retrieving:'상위·관련 법령 조회',reviewing:'AI 검토·근거 확인',saving:'결과 저장',complete:'검토 완료'};
  const phase=progress.phase||'preparing';
  labels.overview='전체 검토 종합';labels.exporting='한글 문서 만들기';if(activeOperation?.kind==='synthesis'&&phase==='reviewing')labels.reviewing='조문별 사유 종합';
  if(!activeOperation?.cancelled)$('busy-title').textContent=labels[phase]||'작업 진행 중';
  $('batch-progress').textContent=batch?.active?`전체 파일 ${batch.processed}/${batch.total}개 처리 · ${Math.floor(batch.processed*100/batch.total)}% (파일 수 기준)`:'현재 작업';
  $('progress-file').textContent=batch?.active?`현재 ${batch.index+1}번째 파일 · ${batch.entry.label||batch.entry.file.name}`:progress.filename||activeOperation?.filename||'';
  const phases=['extracting','aligning','reviewing','saving'];
  const step=phase==='complete'?4:phases.indexOf(['overview','retrieving'].includes(phase)?'reviewing':phase==='exporting'?'saving':phase);
  document.querySelectorAll('#pipeline-stages [data-phase]').forEach((element,i)=>{element.className=i<step?'done':i===step?'active':'';element.setAttribute('aria-current',i===step?'step':'false');});
  const total=Number(progress.total_articles),done=Number(progress.completed_articles)||0;
  if(total>0){
    const percent=Math.min(100,Math.floor(done*100/total));
    $('article-progress').value=percent;
    $('progress-count').textContent=`조문 ${done}/${total}개 처리${progress.article_id&&done<total?' · 현재 '+progress.article_id:''}`;
    $('progress-percent').textContent=`${percent}% 완료 · ${100-percent}% 남음`;
  }else{
    $('article-progress').removeAttribute('value');
    $('progress-count').textContent='전체 조문 수를 확인하고 있습니다.';
    $('progress-percent').textContent='';
  }
  const detail=(progress.detail||'처리를 준비하고 있습니다.')+(progress.unavailable_articles?` · AI 판단 확인 필요 ${progress.unavailable_articles}개`:'');
  if($('progress-detail').textContent!==detail)$('progress-detail').textContent=detail;
  if(batch?.active){
    const text=total>0?`${labels[phase]||phase} · 조문 ${done}/${total}개 처리`:labels[phase]||phase;
    if(batch.entry.detail!==text){batch.entry.detail=text;renderQueue();}
  }
}
async function startBatch(){
  if(working||batch?.active)return;
  const entries=fileQueue.filter(e=>['queued','failed','cancelled'].includes(e.status));
  if(!entries.length)return;
  batch={active:true,cancelled:false,index:0,processed:0,total:entries.length,entry:entries[0]};
  renderQueue();let completed=0,failed=0,partialSaved=0,stopError="";if(window.WebBackend)WebBackend.prefetch(entries.map(e=>e.file));
  try{
    for(let i=0;i<entries.length;i++){
      if(batch.cancelled)break;
      const entry=entries[i];batch.index=i;batch.entry=entry;entry.status='running';entry.detail='문서를 준비하고 있습니다.';renderQueue();
      try{
        const value=await runJob(`/api/upload?filename=${encodeURIComponent(entry.file.name)}`,entry.file,'문서 추출',true);
        entry.status='complete';entry.run_id=value.run_id;
        entry.warning=ResultView.visibleIndices(value).some(i=>value.results[i].model==='not_connected');
        const blue=value.preprocessing?.blue_filter;
        entry.detail=`${ResultView.visibleIndices(value).length}개 조문 처리${blue?.applied?` · 개정안 파란 표시 조문만 검토 (${blue.skipped}개 제외)`:''}${entry.warning?' · 일부 AI 판단 확인 필요':''}`;
        rememberResult(value);current=value;selected=0;renderResults();completed++;
      }catch(error){
        if(error.cancelled||batch.cancelled){
          entry.status='cancelled';
          if(error.partial){partialSaved=error.partial.results.length;entry.run_id=error.partial.run_id;entry.detail=`중단됨 · 조문 ${partialSaved}개 저장`;}else if(!error.cancelled){stopError=error.message;entry.status='failed';entry.detail=error.message;}
          else entry.detail='중단됨 · 저장된 조문이 없습니다.';
          batch.cancelled=true;break;
        }
        entry.status='failed';entry.detail=error.message;failed++;
      }
      batch.processed=completed+failed;renderQueue();
    }
  }finally{
    const cancelled=batch.cancelled;batch.active=false;
    if(cancelled)for(const entry of entries)if(entry.status==='queued'){entry.status='cancelled';entry.detail='대기 중 중단됨';}
    renderQueue();await loadHistory();
    notice(cancelled?(stopError?`중단 결과를 저장하지 못했습니다. ${stopError}`:partialSaved?`검토를 중단했습니다. 완료된 파일 ${completed}개와 현재 파일의 조문 ${partialSaved}개를 저장했습니다. 결과에서 완료분 CSV를 받을 수 있습니다.`:completed?`검토를 중단했습니다. 완료된 파일 ${completed}개는 보관했습니다. 현재 파일에는 저장된 조문이 없습니다.`:'검토를 중단했습니다. 아직 완료된 조문이 없어 저장된 결과가 없습니다.'):`파일 ${completed}개 완료${failed?' · '+failed+'개 실패':''}`,cancelled?(stopError?'error':'info'):failed?'error':'success');
    if(completed||batch.entry.run_id)switchTab('results');
  }
}

async function api(path, options = {}) {
  let response;
  try { response = await fetch(path,{...options,headers:{Authorization:`Bearer ${token}`,...options.headers}}); }
  catch { throw new Error("연결하지 못했습니다. 페이지를 새로고침해 주세요."); }
  if (!response.ok) { const data = await response.json().catch(()=>({})); throw new Error(data.message || "요청을 처리하지 못했어요. 다시 시도해 주세요."); }
  return options.binary ? response.blob() : response.json();
}
const post = (path, body) => api(path,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(body)});
function notice(message, kind = "error") { $("notice").textContent=message; $("notice").className=`notice ${kind}`; $("notice").hidden=!message; }
function switchTab(name, focus = false) {
  document.querySelectorAll('[role="tab"]').forEach(tab=>{const active=tab.id===`tab-${name}`;tab.setAttribute("aria-selected",String(active));tab.tabIndex=active?0:-1;$(tab.getAttribute("aria-controls")).hidden=!active;});
  if (focus) $(`tab-${name}`).focus();
}
const disabledDuringWork = new Set();
function setBusy(value,title="문서를 확인하고 있습니다…") {
  working=value; $("busy").hidden=!value; $("progress-idle").hidden=value; $("busy-title").textContent=title; $("workspace").setAttribute("aria-busy",String(value));
  $('stop-job').hidden=!activeOperation;
  if(value) document.querySelectorAll('button,input,textarea,select').forEach(el=>{if(!el.disabled && !el.matches('[role="tab"],[data-close],[data-stop],[data-view-result],#file-select,#article-select,#help-open')){el.disabled=true;disabledDuringWork.add(el);}});
  else {disabledDuringWork.forEach(el=>el.disabled=false);disabledDuringWork.clear();}
  if(!value){renderQueue();renderSynthesis();document.querySelectorAll('[data-rerun-law]').forEach(el=>el.disabled=false);}
}
async function runJob(path,body,title,raw=false) {
  if(working) throw new Error("현재 작업이 끝난 후 다시 시도해 주세요.");
  const operation={id:crypto.randomUUID(),cancelled:false,kind:path==='/api/synthesize'?'synthesis':'review',filename:raw?body.name||'':body?.law_name||''};
  activeOperation=operation;
  sessionStorage.setItem(operationStorageKey,operation.id);
  $('stop-job').disabled=false;$('stop-job').textContent='작업 중단';
  setBusy(true,title); switchTab("progress"); $("busy-title").focus(); $("workspace").scrollIntoView({block:"start"}); notice("");
  renderProgress();
  try {
    const task=await api(path,{method:'POST',headers:{'Content-Type':raw?'application/octet-stream':'application/json',
      'X-LawJudge-Operation':operation.id},body:raw?body:JSON.stringify(body)});
    if(!task?.job_id)throw new Error('검토 작업을 시작하지 못했습니다. 입력 내용을 유지했으니 다시 시도해 주세요.');
    for(;;) {
      const job=await api(`/api/jobs/${task.job_id}`);
      if(!['running','complete','error','cancelled'].includes(job?.status))throw new Error('작업 상태를 확인하지 못했습니다. 입력 내용을 유지했으니 다시 시도해 주세요.');
      renderProgress(job.progress);
      if(job.status!=='running')$('last-progress-summary').textContent=job.status==='complete'?'작업을 완료했습니다. 결과·사유 종합에서 내용을 확인하세요.':job.status==='cancelled'?(job.message||'작업을 중단했습니다. 완료된 조문은 보관됩니다.'):job.message||'작업을 마치지 못했습니다.';
      if(job.status==='cancelled'){
        const error=new CancelledJob();
        if(job.value?.results?.length){error.partial=job.value;acceptResults(job.value);}
        throw error;
      }
      if(job.status==="complete") {return job.value;}
      if(job.status==="error") throw new Error(job.message);
      await new Promise(resolve=>setTimeout(resolve,document.hidden ? 3000 : 1200));
    }
  } finally {
    if(activeOperation===operation){activeOperation=null;sessionStorage.removeItem(operationStorageKey);setBusy(false);}
  }
}
async function stopJob(){
  if(batch?.active)batch.cancelled=true;
  if(!activeOperation||activeOperation.cancelled)return;
  const operation=activeOperation;operation.cancelled=true;
  $('stop-job').disabled=true;$('stop-job').textContent='중단 중…';
  $('busy-title').textContent='진행 중인 작업을 중단하고 있습니다';
  try{await post('/api/cancel',{operation_id:operation.id});}
  catch(error){operation.cancelled=false;$('stop-job').disabled=false;$('stop-job').textContent='작업 중단';notice(error.message);}
}
$('stop-job').onclick=stopJob;
window.addEventListener('pagehide',()=>{
  if(!activeOperation)return;
  fetch('/api/cancel',{method:'POST',keepalive:true,headers:{Authorization:`Bearer ${token}`,'Content-Type':'application/json'},
    body:JSON.stringify({operation_id:activeOperation.id})}).catch(()=>{});
});
async function cancelPreviousOperation(){
  for(const key of [operationStorageKey,'lawJudgeChatOperation']){
    const operation=sessionStorage.getItem(key);if(!operation)continue;
    const result=await post('/api/cancel',{operation_id:operation});
    if(result.job_id)for(;;){const job=await api(`/api/jobs/${result.job_id}`);if(job.status!=='running')break;await new Promise(resolve=>setTimeout(resolve,400));}
    sessionStorage.removeItem(key);notice('새로고침으로 이전 작업을 중단했습니다.','info');
  }
}
function clearResults(){current=null;selected=0;$("result-content").hidden=true;$("empty-results").hidden=false;}
function acceptResults(value, keepIndex=false){rememberResult(value);current=value;if(!keepIndex)selected=0;selected=Math.max(0,Math.min(selected,current.results.length-1));renderResults();switchTab("results");$("result-heading").focus();}
function validateFile(file, extensions) {
  if(!file) throw new Error("파일을 선택해 주세요.");
  if(file.size>50*1024*1024)throw new Error("파일은 최대 50MB까지 첨부할 수 있어요.");
  if(!file.size)throw new Error("비어 있는 파일입니다. 내용을 확인해 주세요.");
  const name=file.name.toLowerCase();
  if(!extensions.some(ext=>name.endsWith(ext))){
    if(name.endsWith('.hwp'))throw new Error("HWP 파일은 올릴 수 없습니다. 한글에서 [다른 이름으로 저장 → HWPX]로 저장한 뒤 올려 주세요.");
    if(/\.(xls|xlsm|csv)$/.test(name))throw new Error("엑셀은 .xlsx 형식만 올릴 수 있습니다. 엑셀에서 [다른 이름으로 저장 → Excel 통합 문서(.xlsx)]로 저장해 주세요.");
    throw new Error("한글(HWPX)과 엑셀(XLSX) 파일만 올릴 수 있습니다. 첫 화면의 ‘양식 받기’에서 견본을 받을 수 있습니다.");
  }
}
function sourceTitle(name){
  const base=String(name||'').split(/[\\/]/).pop().replace(/\.(hwpx|hwp|pdf|docx?|txt|json)$/i,'')
    .replace(/^\s*[\[(]?(참고|별첨|첨부|붙임|자료)\s*\d*[\])]?\s*[_.\-·)]?\s*/,'').replace(/^\d+\s*[_.\-]\s*/,'').replace(/_+/g,' ').trim();
  return base||'행정규제 판단기준';
}
/* Three outcomes only: 규제심사 대상 / 규제심사 비대상 / 판단 보류. Anything not fully decided is 판단 보류. */
function reviewOutcome(r){
  const hold={key:'uncertain',title:'판단 보류',detail:'담당자 확인 필요'};
  if(!r||r.model==='not_connected')return hold;
  const t=r.change_type,reg=r.is_administrative_regulation,n=r.norm_analysis||{};
  /* 2026-11-19: current and proposed texts are the same -> nothing changed; no classifier, no AI review. */
  if(n.identical_text)return {key:'non-target',title:'규제심사 비대상',detail:'현행과 개정안 동일 → 검토 생략'};
  if(n.input_mode==='regulation_only'){
    /* CSV of provisions: each row judged as it stands (행정규제 해당 / 미해당 / 판단 보류). */
    if(reg==='yes')return {key:'target',title:'행정규제 해당',detail:'조문 자체 판단'};
    if(reg==='no')return {key:'non-target',title:'행정규제 미해당',detail:'조문 자체 판단'+(n.non_target_type&&n.non_target_type_label?' · 비대상 유형 '+n.non_target_type+': '+n.non_target_type_label:'')};
    /* Neither the classifier nor the reviewer can settle it: 검토 필요 with both shown side by side. */
    if(n.classifier&&n.classifier.review_needed)return {key:'uncertain',title:'검토 필요',detail:String(n.classifier.review_label||'').split(' · ').filter(x=>!/규제확률/.test(x)).join(' · ')};
    return hold;
  }
  if(n.input_mode==='proposed_only'){
    /* Proposed-only CSV row whose current text could not be read: 비대상 when not a regulation, otherwise held. */
    if(reg==='no'&&!n.hold_reason&&r.review_scope==='non_target')return {key:'non-target',title:'규제심사 비대상',detail:'현행 미확인 · 개정안 규제 미해당'+(n.non_target_type&&n.non_target_type_label?' · 비대상 유형 '+n.non_target_type+': '+n.non_target_type_label:'')};
    return hold;
  }
  if(n.change_subtype==='unclear'||n.hold_reason||r.review_scope==='uncertain'||!['yes','no'].includes(reg))return hold;
  const regText=reg==='yes'?'규제 해당':'규제 미해당';
  const src={found:' · 현행: 국가법령정보 조회본',absent:' · 현행에 없는 조문(신설)'}[(n.current_lookup||{}).status]||'';
  const done=o=>src?Object.assign(o,{detail:o.detail+src}):o;
  if(['new','strengthened'].includes(t))return done(reg==='yes'?{key:'target',title:'규제심사 대상',detail:'신설·강화 · 규제 해당'}:{key:'non-target',title:'규제심사 비대상',detail:'신설·강화 · 규제 미해당'});
  if(['relaxed','abolished'].includes(t))return done({key:'non-target',title:'규제심사 비대상',detail:'폐지·완화 · '+regText});
  if(['editorial','unchanged','not_applicable'].includes(t))return done({key:'non-target',title:'규제심사 비대상',detail:'실질 변경 없음'});
  return hold;
}
function outcomeText(r){const o=reviewOutcome(r);return o.detail?o.title+' ('+o.detail+')':o.title;}
function articleName(result){return (result.article_id==="unknown"?"조문번호 확인 필요":result.article_id)+(result.article_title?` · ${result.article_title}`:"");}
function evidenceHTML(values){return values.length?values.map((e,i)=>`<article class="evidence"><strong>[${i+1}] ${escapeHTML(kinds[e.kind])} · ${escapeHTML(sourceTitle(e.source_file))}</strong><p class="small muted">${escapeHTML(e.source_section)} · 자료 기준일: ${escapeHTML(e.data_date||"미확인")}</p><p>${escapeHTML(e.original_excerpt)}</p></article>`).join(""):'<p class="muted">관련 근거자료를 찾지 못했어요. 참고자료를 추가하면 다시 확인할 수 있습니다.</p>';}
const regulationLabels = {yes:"규제",no:"비규제",uncertain:"판단 보류"};
const changeLabels = {new:"신설",strengthened:"강화",relaxed:"완화",abolished:"폐지",unchanged:"변경 없음",editorial:"문구 정비",not_applicable:"해당 없음",uncertain:"판단 보류"};
function regulationLabel(r){return regulationLabels[r.model==="not_connected"?"uncertain":r.is_administrative_regulation]||"판단 보류";}
function changeLabel(r){return changeLabels[r.model==="not_connected"?"uncertain":r.change_type]||"판단 보류";}
function captureReview(){}
function renderResults(){
  const visible=ResultView.visibleIndices(current);
  if(!visible.includes(selected))selected=visible.find(i=>i>=selected)??visible[0];
  $('partial-results-note').hidden=!['interrupted','in_progress'].includes(current.completion?.status);
  if(!$('partial-results-note').hidden)$('partial-results-count').textContent=`전체 ${current.completion.total_articles}개 중 완료된 ${visible.length}개 조문을 저장했습니다. 남은 조문은 결과에 포함되지 않습니다.`;
  renderFilePicker();renderSynthesis();
  const unavailable=visible.filter(i=>current.results[i].model==='not_connected');
  $('review-health').hidden=!unavailable.length;
  $('review-health-text').textContent=unavailable.length===visible.length?'이 결과에는 AI 검토가 없습니다. 연결 상태를 확인한 뒤 다시 검토해 주세요.':`조문 ${unavailable.length}개에서 AI 검토 결과를 받지 못했습니다. 각 조문의 판단결과에서 실패 사유를 확인하세요.`;
  $('empty-results').hidden=true;$('result-content').hidden=false;
  $('result-filename').textContent=current.filename+' · '+visible.length+'개 조문'+(current.completion?.status==='interrupted'?' · 중단됨':'');
  $('article-select').innerHTML=visible.map(i=>{const r=ResultView.displayReview(current,i);return '<option value="'+i+'">'+escapeHTML(articleName(r))+' · '+escapeHTML(outcomeText(r))+'</option>';}).join('');
  $('article-select').value=selected===undefined?'':String(selected);renderArticle();
}
/* The AI sometimes copies its input field names (current_text 등) into prose; show the names a reader knows. */
const PLAIN_NAMES=[
  [/whole_document(?:\.articles)?(?:\[[^\]]*\])?(?:\.(?:current|proposed))?/g,'신구조문대비표'],
  [/change_report(?:\.changes)?(?:\[[^\]]*\])?/g,'변경 부분 목록'],
  [/proposed_text_as_written/g,'개정안'],[/proposed_text(?:_restored)?/g,'개정안'],[/current_text(?:_for_reference)?/g,'현행'],
  [/law_documents(?:\[[^\]]*\])?/g,'조회 법령'],[/official_texts/g,'조회 법령'],[/marked_changes/g,'변경 표시'],
  [/not_comparable/g,'비교 불가'],[/related_context/g,'관련 맥락'],[/context_findings/g,'문서 맥락'],[/missing_context/g,'확인 필요 원문'],
  [/article_id/g,'조문 번호'],[/change_type/g,'변경 유형'],[/reference_fix/g,'인용·체계 정비'],
  [/(?<![A-Za-z_])documents(?![A-Za-z_])/g,'판단기준서'],[/(?<![A-Za-z_])proposed(?![A-Za-z_])/g,'개정안'],[/(?<![A-Za-z_])current(?![A-Za-z_])/g,'현행']];
const PARTICLE_PAIRS={'와':['와','과'],'과':['와','과'],'를':['를','을'],'을':['를','을'],'는':['는','은'],'은':['는','은'],'가':['가','이'],'이':['가','이'],'로':['로','으로'],'으로':['로','으로']};
function particleFor(label,particle){
  if(!particle)return '';
  const code=label.charCodeAt(label.length-1)-0xAC00, last=code>=0&&code<11172?code%28:0, [plain,afterConsonant]=PARTICLE_PAIRS[particle];
  if(particle==='로'||particle==='으로')return last===0||last===8?plain:afterConsonant;
  return last?afterConsonant:plain;
}
function plainNames(value){
  let text=String(value??'');
  for(const [pattern,label] of PLAIN_NAMES)
    text=text.replace(new RegExp('('+pattern.source+')(?:(와|과|를|을|는|은|가|이|으로|로)(?![가-힣]))?','g'),(m,name,particle)=>label+particleFor(label,particle));
  return text;
}
function decisionReason(r){
  if(r.model!=="not_connected")return plainNames(r.regulation_reason||r.reason||"판단 이유가 없습니다.");
  const detail=String(r.reason||"");
  if(detail.includes("근거")||detail.includes("인용")||detail.includes("일관성"))return "기준 문서와 답변의 근거를 검증하지 못해 판단을 보류했습니다.";
  return "AI 판단을 완료하지 못했습니다. 자료·연결 설정을 확인한 뒤 다시 분석해 주세요.";
}
function criteriaHTML(r){
  const citations=r.criteria_citations||[];
  if(!citations.length)return '<p class="muted">이 결과에는 검증된 기준 인용이 없습니다. 기준 자료를 등록한 상태에서 다시 분석해 주세요.</p>';
  return citations.map((c,i)=>{
    const e=(r.evidence||[]).find(e=>e.record_id===c.record_id&&e.original_excerpt===c.quote)||(r.evidence||[]).find(e=>e.record_id===c.record_id);
    const file=sourceTitle(e?.source_file);
    const supports=(c.supports||[]).map(k=>k==="regulation"?"규제 여부":"변경 유형").join(" · ");
    return '<article class="criterion"><div class="criterion-heading"><strong>'+escapeHTML(c.section)+'</strong><span class="criterion-purpose">'+escapeHTML(supports)+'</span></div><p class="criterion-file">'+escapeHTML(file)+'</p>'+((c.source_context||[]).length?'<p class="small">'+c.source_context.map(escapeHTML).join('<br>')+'</p>':'')+'<blockquote>'+escapeHTML(c.quote)+'</blockquote><p class="criterion-application"><strong>이 기준을 적용한 이유</strong><br>'+escapeHTML(c.application)+'</p></article>';
  }).join("");
}
function lawContextHTML(r){
  const status=r.law_context_status||'not_requested';
  const labels={complete:'필요한 조문 조회 완료',partial:'일부 확인 · 추가 확인 필요',failed:'법령 원문 확인 미완료',not_configured:'OC 미설정 · 법령 조회 안 함',disabled:'법령 조회 꺼짐',not_needed:'AI가 추가 법령 조회가 필요하지 않은 것으로 판단',not_requested:'이전 결과 · 법령 조회 기록 없음'};
  const sources=r.law_sources||[],citations=r.law_citations||[];
  const date=value=>/^\d{8}$/.test(value||'')?`${value.slice(0,4)}.${value.slice(4,6)}.${value.slice(6,8)}`:value||'미확인';
  const renderLawSource=d=>{
    const cited=citations.filter(c=>c.record_id===d.record_id);
    const link=String(d.source_url||'').startsWith('https://www.law.go.kr/LSW/')?`<a href="${escapeHTML(d.source_url)}" target="_blank" rel="noopener noreferrer">국가법령정보센터 원문 ↗</a>`:'';
    const versions=`<details><summary>조회 판본과 시행 예정 확인</summary><p class="small">기준일 ${escapeHTML(d.review_date||'이전 결과 · 미기록')} · 공포 ${escapeHTML(date(d.promulgation_date))} · 공포번호 ${escapeHTML(d.promulgation_number||'미확인')} · 법령 ID ${escapeHTML(d.law_id||'미확인')} / 판본 ${escapeHTML(d.mst||'미확인')}</p><p class="small">${escapeHTML(d.version_verification==='matched_metadata'?'검색 목록과 본문의 명칭·ID·시행일·공포정보 일치 확인':d.version_verification==='metadata_incomplete'?'일부 판본 정보 미확인':'이전 결과 · 판본 대조 미실시')}</p>${(d.version_notes||[]).map(n=>`<p class="small">${escapeHTML(n)}</p>`).join('')}${(d.upcoming_versions||[]).length?'<p class="small">기준일 이후 시행 판본: '+d.upcoming_versions.map(v=>escapeHTML(date(v.effective_date))+' (공포 '+escapeHTML(date(v.promulgation_date))+')').join(', ')+'</p>':''}<p class="small muted">API에 공개된 판본 확인 결과입니다. 미공표·미반영 개정안까지 최신임을 보장하지 않습니다.</p></details>`;
    return `<article class="criterion"><strong>${escapeHTML(d.law_name)} ${escapeHTML(d.article)}</strong><p class="small muted">시행 ${escapeHTML(date(d.effective_date))} · 조회 ${escapeHTML(String(d.retrieved_at||'').slice(0,10))} · ${link}</p>${versions}${cited.map(c=>`<blockquote>${escapeHTML(c.quote)}</blockquote><p>${escapeHTML(c.application)}</p>`).join('')}<details><summary>조회한 조문 전체</summary><pre class="law-original">${escapeHTML(d.original_excerpt)}</pre></details></article>`;
  };
  const primary=citations.length?sources.filter(d=>citations.some(c=>c.record_id===d.record_id)):sources.slice(0,2);
  const extra=sources.filter(d=>!primary.some(p=>p.record_id===d.record_id));
  const cards=primary.map(renderLawSource).join('')+(extra.length?`<details><summary>추가로 읽은 참조 조문 ${extra.length}개</summary>${extra.map(renderLawSource).join('')}</details>`:'');
  const graph=r.law_reference_graph;
  const graphHTML=graph&&Object.keys(graph).length?`<details><summary>참조 연결 기록 · 원문 ${Number(graph.fetched_articles)||0}개 · 미확인 ${Number(graph.unresolved_count)||0}개</summary><p>${graph.traversal_complete?'새로 발견된 참조 대기 목록을 모두 확인했습니다.':'참조 탐색이 완료되지 않았습니다. 확인하지 못한 연결을 살펴보세요.'}${graph.context_omitted_articles?' 최종 AI 판단에 원문 전체를 전달하지 못한 조문이 있습니다.':''}</p><ol>${(graph.edges||[]).map(e=>{const from=sources.find(d=>d.record_id===e.origin_record_id);return `<li>${escapeHTML(from?from.law_name+' '+from.article:'입력 조문')} → ${escapeHTML((e.law_name||'법령명 미확인')+' '+e.article+(e.paragraph?' 제'+e.paragraph+'항':''))} · ${escapeHTML(e.status==='resolved'?'원문 확인':e.status==='input_source'?'입력 원문 참조 · 순환 재조회 생략':'미확인')}</li>`;}).join('')}</ol></details>`:'';
  const trace=(r.law_tool_trace||[]).filter(t=>t.tool!=='finish');
  return `<section class="reason-card law-context"><h3>상위·관련 법령 검토</h3><p class="small muted">${escapeHTML(labels[status]||status)} · ${escapeHTML(r.law_version_context?.review_date?'검토 기준일 '+r.law_version_context.review_date:'이전 결과 · 조회 기준일 미기록')}</p>${r.law_context_analysis?'<p>'+escapeHTML(plainNames(r.law_context_analysis))+'</p>':''}${graphHTML}${cards}${['partial','failed','not_configured','disabled'].includes(status)?'<p class="small">상위법 위임·예외 중 확인하지 못한 내용이 있을 수 있습니다. 아래 확인 사항을 살펴보세요.</p>':''}${trace.length?`<details><summary>법령 조회 기록 (${trace.length}회)</summary><ol>${trace.map(t=>`<li>${escapeHTML(t.tool==='search_law'?'법령 검색':'조문 읽기')}: ${escapeHTML(t.arguments?.query||((t.law_name||t.arguments?.law_ref||'')+' '+(t.article||t.arguments?.article||'')))} · ${escapeHTML(t.outcome==='success'?'완료':t.message||'중단')}<p class="small muted">${escapeHTML(t.purpose||'')}</p></li>`).join('')}</ol></details>`:''}${r.model!=='not_connected'?'<button type="button" class="quiet" data-rerun-law>AI로 다시 검토</button>':''}</section>`;
}
/* Pure rendering: reuse saved decisions and evidence without another AI call. */
const ResultView = (() => {
  const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const regulation = {yes:'규제', no:'비규제', uncertain:'판단 보류'};
  const changes = {new:'신설',strengthened:'강화',relaxed:'완화',abolished:'폐지',unchanged:'변경 없음',editorial:'문구 정비',not_applicable:'해당 없음',uncertain:'판단 보류'};
  const unique = values => [...new Set(values.filter(v => typeof v === 'string' && v.trim()).map(v => v.trim()))];
  const array = value => Array.isArray(value) ? value : [];
  const comparable = value => String(value || '').replace(/\s+/g,'');
  const captionPattern = /^\s*\[?별표\s*\d+(?:의\s*\d+)?\s*\]?[^\r\n]*$/u;
  const isCaption = value => Boolean(String(value||'').trim()) && (captionPattern.test(String(value).trim())||comparable(value)==='부칙');

  function captionOnly(r) {
    const old=String(r?.old_text||'').trim(), next=String(r?.new_text||'').trim();
    if(r?.article_id && !isCaption(r.article_id))return false;
    // A real caption rename is still a change. Only equal captions or a
    // lone structural caption in a one-sided table belong to their children.
    return Boolean(old||next) && (!old||isCaption(old)) && (!next||isCaption(next)) &&
      (!old||!next||comparable(old)===comparable(next));
  }

  function visibleIndices(run) {
    return array(run?.results).map((r,i)=>captionOnly(r)?-1:i).filter(i=>i>=0);
  }

  function displayReview(run,index) {
    const rows=array(run?.results),r=rows[index];
    if(!r)return null;
    let context=null;
    const section=(row,i)=>row.document_context?.source?.section||row.source_section||run.amendments?.[i]?.source_section||'';
    for(let i=0;i<=index;i++) {
      const row=rows[i];
      if(captionOnly(row)){context={row,index:i,section:section(row,i)};continue;}
      if(context && ((context.section && section(row,i) && context.section!==section(row,i)) ||
         !/^(?:\d+(?:\.\d+)+|제\s*\d+조)/u.test(String(row.article_id||'').trim())))context=null;
    }
    if(!context || captionOnly(r))return r;
    const caption=context.row;
    const title=String(caption.new_text||caption.old_text).trim();
    const attach=(text,heading)=>!text||!heading||String(text).trimStart().startsWith(String(heading).trim())?text:String(heading).trim()+'\n'+text;
    const source=r.document_context?.source||{};
    const headingSource=caption.document_context?.source||{};
    const oldText=attach(r.old_text,caption.old_text),newText=attach(r.new_text,caption.new_text);
    const formatting={...source.formatting};
    for(const [side,text] of [['old_text',oldText],['new_text',newText]]){
      const shift=Array.from(text||'').length-Array.from(r[side]||'').length;
      if(shift>0 && (formatting[side]?.provenance==='hwpx_charPrIDRef'||headingSource.formatting?.[side]?.provenance==='hwpx_charPrIDRef')){
        formatting[side]={...formatting[side],provenance:'hwpx_charPrIDRef',offset_unit:'unicode_codepoints',
          ranges:[...array(headingSource.formatting?.[side]?.ranges),...array(formatting[side]?.ranges).map(s=>({...s,start:s.start+shift,end:s.end+shift}))]};
      }
    }
    return {...r,old_text:oldText,new_text:newText,
      article_title:r.article_title?.includes(title)?r.article_title:[title,r.article_title].filter(Boolean).join(' · '),
      document_context:{...r.document_context,source:{...source,
        rows:[...new Set([...array(headingSource.rows),...array(source.rows)])].sort((a,b)=>a-b),
        cells:[...array(headingSource.cells),...array(source.cells)],
        formatting,annex_heading:title,grouping_version:'annex-context-compat-v1'}}};
  }

  function reviewAmendments(amendments) {
    const run={results:array(amendments)};
    return visibleIndices(run).map(i=>displayReview(run,i));
  }

  function highlight(text, excerpts, className='source-focus') {
    text = String(text || '');
    const ranges=[];
    for (const excerpt of unique(excerpts)) {
      if (excerpt.length < 2) continue;
      let at=0, count=0;
      while ((at=text.indexOf(excerpt,at)) !== -1 && count++ < 30) {
        ranges.push([at,at+excerpt.length]); at+=excerpt.length;
      }
    }
    ranges.sort((a,b)=>a[0]-b[0]);
    const merged=[];
    for(const range of ranges) {
      const last=merged.at(-1);
      if(last && range[0]<=last[1]) last[1]=Math.max(last[1],range[1]);
      else merged.push([...range]);
    }
    let result='', at=0;
    for(const [start,end] of merged) {
      result+=esc(text.slice(at,start))+`<mark class="${className}">`+esc(text.slice(start,end))+'</mark>';at=end;
    }
    return result+esc(text.slice(at));
  }

  function originals(r, synthesisRow) {
    const old=String(r.old_text||''), next=String(r.new_text||'');
    const newFormat=r.document_context?.source?.formatting?.new_text;
    // The review restores the proposed column's dashes / "(현행과 같음)" from the current
    // column; show that full text, keeping the source's blue (changed) wording highlighted.
    const restoration=r.norm_analysis?.proposed_restoration, restored=restoration?.applied?String(restoration.text||''):'';
    return {old:old?sourceBlue(old,r.document_context?.source?.formatting?.old_text):'<span class="muted">현행 원문 미제공</span>',
      next:restored?restoredBlue(restored,next,newFormat):next?sourceBlue(next,newFormat):'<span class="muted">개정안 원문 미제공</span>',
      written:restored&&next?sourceBlue(next,newFormat):'', restored:!!restored,
      uncertain:array(restoration?.uncertain_lines).length,
      inherited:/[-─—－]{3,}|현행과\s*같음|생략/.test(restored||next)};
  }

  function blueSpans(text,formatting){
    if(formatting?.provenance!=='hwpx_charPrIDRef'||formatting.offset_unit!=='unicode_codepoints')return [];
    const chars=Array.from(text);
    return array(formatting.ranges).filter(s=>Number.isInteger(s.start)&&Number.isInteger(s.end)&&s.start>=0&&s.end>s.start&&s.end<=chars.length&&/^#[0-9A-Fa-f]{6}$/.test(s.color||'')&&chars.slice(s.start,s.end).join('')===s.text).sort((a,b)=>a.start-b.start);
  }

  function restoredBlue(restored,written,formatting){
    // Blue wording is text written out in the proposed column, so it appears in the restored
    // text in the same order; find each span from where the previous one ended (spacing may differ).
    const chars=Array.from(restored), plain=chars.join('');
    let html='',at=0;
    for(const span of blueSpans(written,formatting)){
      const parts=Array.from(String(span.text).replace(/\s+/g,''));
      if(!parts.length)continue;
      const pattern=new RegExp(parts.map(c=>c.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')).join('\\s*'),'gu');
      pattern.lastIndex=chars.slice(0,at).join('').length;
      const m=pattern.exec(plain);
      if(!m)continue;
      const start=Array.from(plain.slice(0,m.index)).length, end=start+Array.from(m[0]).length;
      html+=esc(chars.slice(at,start).join(''))+'<mark class="source-original-blue" style="color:'+span.color+'" title="원본 한글 파일의 파란 글자">'+esc(chars.slice(start,end).join(''))+'</mark>';
      at=end;
    }
    return html+esc(chars.slice(at).join(''));
  }

  function sourceBlue(text,formatting){
    if(formatting?.provenance!=='hwpx_charPrIDRef'||formatting.offset_unit!=='unicode_codepoints')return esc(text);
    const chars=Array.from(text),spans=array(formatting.ranges).filter(s=>Number.isInteger(s.start)&&Number.isInteger(s.end)&&s.start>=0&&s.end>s.start&&s.end<=chars.length&&/^#[0-9A-Fa-f]{6}$/.test(s.color||'')&&chars.slice(s.start,s.end).join('')===s.text).sort((a,b)=>a.start-b.start);
    let html='',at=0;
    for(const span of spans){if(span.start<at)continue;html+=esc(chars.slice(at,span.start).join(''))+'<mark class="source-original-blue" style="color:'+span.color+'" title="원본 한글 파일의 파란 글자">'+esc(span.text)+'</mark>';at=span.end;}
    return html+esc(chars.slice(at).join(''));
  }

  function evidence(r, row) {
    const result=[];
    if(row?.status==='complete') {
      for(const b of array(row.basis)) {
        if(array(row.explanation?.evidence_ids).includes(b.id) && b.quote)result.push({
          label:unique([b.kind==='law'?b.source_file:sourceTitle(b.source_file),b.section]).join(' · '), quote:b.quote,
          application:b.application||'', kind:b.kind, url:b.source_url});
      }
    }
    for(const c of array(r.criteria_citations)) {
      const source=array(r.evidence).find(e=>e.record_id===c.record_id);
      if(!c.quote)continue;
      result.push({label:unique([sourceTitle(source?.source_file),c.section]).join(' · '),
        quote:c.quote,application:c.application||'',kind:'criteria'});
    }
    for(const c of array(r.law_citations)) {
      const source=array(r.law_sources).find(s=>s.record_id===c.record_id);
      if(!source || !c.quote || !comparable(source.original_excerpt).includes(comparable(c.quote)))continue;
      result.push({label:unique([source.law_name,source.article,source.effective_date?'시행 '+source.effective_date:'']).join(' · '),
        quote:c.quote,application:c.application||'',kind:'law',url:source.source_url});
    }
    const seen=new Set();
    return result.filter(e=>{const key=e.label+'|'+e.quote+'|'+e.application;if(seen.has(key))return false;seen.add(key);return true;});
  }

  function judgment(r, row, opts={}) {
    const failed=r.model==='not_connected', n=r.norm_analysis||{};
    const e=row?.status==='complete'?row.explanation:null;
    const refs=evidence(r,row);
    const sentence=value=>{const text=plainNames(value||'').trim();return text && !/[.!?。]$/.test(text)?text+'.':text;};
    const join=values=>unique(values).map(sentence).join(' ');
    const paragraphs=failed?[]:e?[
      join([e.change_facts,e.public_effect]),join([e.reason,r.law_context_analysis])
    ]:[join([r.regulation_reason||r.reason,r.change_reason||r.change_summary,r.law_context_analysis])];
    const limits=unique([...array(r.missing_information),...array(e?.limitations),
      ...array(n.unresolved_context),...(row && row.status!=='complete' && row.error?[row.error]:[])]);
    const lookup={partial:'관련 법령 일부를 확인하지 못해 해당 위임·예외 관계는 추가 확인이 필요합니다.',
      failed:'관련 법령 원문 조회를 완료하지 못했습니다.',disabled:'관련 법령 조회가 꺼져 있어 위임·예외 관계를 조회 원문으로 확인하지 못했습니다.',
      not_configured:'관련 법령 조회가 설정되지 않아 위임·예외 관계를 조회 원문으로 확인하지 못했습니다.'};
    if(lookup[r.law_context_status])limits.push(lookup[r.law_context_status]);
    if(n.affair_analysis?.classification_calls===2 && !n.affair_analysis?.facts_forwarded && !String(n.workflow_version||'').startsWith('two-agent'))limits.push('이 결과는 추출 사실의 최종 판단 전달 경로가 수정되기 전에 생성된 기록입니다. 수정된 파이프라인에서 재검토하고 원문과 대조해야 합니다.');
    const proposedBasis=r.assessment_basis==='proposed_regulatory_relationship'||n.affair_analysis?.assessment_basis==='proposed_regulatory_relationship';
    if(!failed && !proposedBasis)limits.push('이 저장 결과는 현행 또는 개정안에 규제가 있으면 규제로 보던 이전 기준으로 생성됐습니다. 개정안 기준의 규제 여부는 재검토가 필요합니다.');
    if(n.identical_text)return '<div class="judgment-prose judgment-compact"><p>현행과 개정안 원문이 띄어쓰기·줄바꿈을 빼면 <mark class="conclusion-focus">글자 하나까지 같습니다</mark>. '+
      '바뀐 내용이 없으므로 규제의 신설·강화가 아니어서, AI 심사관 검토 없이 규제심사 비대상으로 정했습니다.</p>'+
      '<p class="muted">법령 조회와 AI 호출을 하지 않았으므로 이 조문에는 근거 인용이 없습니다.</p></div>';
    if(failed)return '<div class="judgment-prose" role="status"><p>이 조문은 검증된 AI 판단을 완료하지 못해 <mark class="conclusion-focus">판단을 보류</mark>했습니다. '+esc(sentence(r.reason||'AI 판단을 완료하지 못했습니다.'))+'</p>'+
      (limits.length?'<p>'+esc(join(limits.filter(l=>l!==r.reason)))+'</p>':'')+'</div>';
    const verdict=regulation[r.is_administrative_regulation]||regulation.uncertain;
    const hold=String(n.hold_reason||'');
    if(!refs.length)limits.push('이 기록에는 확인할 수 있는 근거 인용이 없어 판단 사유의 근거를 추가 확인해야 합니다.');
    // Compact view: the decision in a few lines; everything else folded under "근거 자세히 보기".
    const summary=compactSummary(r,n,e);
    let html='<div class="judgment-prose judgment-compact">';
    const outcome=reviewOutcome(r), checks=unique(limits.map(l=>plainNames(l).replace(/\s+/g,' ').trim()).filter(Boolean));
    const held=outcome.key==='uncertain'?holdItems(r,n,hold,summary):{items:[],used:new Set()};
    if(held.items.length)html+='<div class="hold-reason hold-checks"><strong>담당자 확인 필요</strong><ul>'+held.items.map(x=>'<li>'+(x.label?'<b>'+esc(x.label)+'</b> ':'')+esc(x.text)+'</li>').join('')+'</ul></div>';
    html+=answersHtml(r,n,summary);
    if(summary.change)html+='<dl class="judgment-summary"><dt>변경</dt><dd>'+esc(summary.change)+'</dd></dl>';
    
    if(summary.changes.length)html+='<div class="compact-block"><h5>바뀐 부분</h5><ul class="change-list">'+summary.changes.slice(0,5).map(c=>'<li><span class="change-kind">'+esc(c.kind)+'</span> '+esc(c.text)+'</li>').join('')+
      (summary.changes.length>5?'<li class="muted">외 '+(summary.changes.length-5)+'건</li>':'')+'</ul></div>';
    const rest=checks.filter(c=>!held.used.has(c)), restTitle=held.items.length?'참고':'확인 필요';
    if(rest.length)html+='<div class="compact-block"><h5>'+restTitle+'</h5><ul class="check-list">'+rest.slice(0,4).map(l=>'<li title="'+esc(l)+'">'+esc(clip(l,90))+'</li>').join('')+
      (rest.length>4?'<li class="muted">외 '+(rest.length-4)+'건</li>':'')+'</ul></div>';
    let detail=(hold?'<p class="hold-reason">'+esc(hold.replace(/^판단 보류 사유:\s*/,''))+'</p>':'')+paragraphs.filter(Boolean).map(p=>'<p>'+esc(p)+'</p>').join('');
    detail+=refs.map(ref=>{
      const url=ref.kind==='law' && /^https:\/\/www\.law\.go\.kr\/LSW\//.test(ref.url||'')?ref.url:null;
      return '<p class="prose-reference">이 판단에 사용한 '+esc(ref.label)+'에는 <mark class="basis-focus">“'+esc(ref.quote)+'”</mark>라고 되어 있습니다.'+
        (ref.application?' '+esc(sentence(ref.application)):'')+(url?' <a href="'+esc(url)+'" target="_blank" rel="noopener noreferrer">해당 원문 확인 ↗</a>':'')+'</p>';
    }).join('');
    if(rest.length>4)detail+='<p>'+restTitle+' 전체: '+esc(join(rest))+'</p>';
    detail+='<p class="muted">결론: '+(proposedBasis?'개정안의 규제 여부는 ':'이전 기준으로 저장된 규제 여부는 ')+esc(verdict)+', 변경 유형은 '+esc(outcomeText(r))+'.</p>';
    html+='<details class="judgment-detail"><summary>근거 자세히 보기</summary>'+detail+'</details>';
    return html+'</div>';
  }

  /* For 판단 보류: what exactly the reviewer has to check, most specific first. */
  const TRAVERSAL_NOISE=/^(참조 원문 보관량 한도|직접·간접 인용 \d+개를 확인하지 못했습니다|일부 인용이 원문과 일치하지 않아|별표 PDF|참조 원문 \d+개는 보관했지만)/;
  const HOLD_LABELS={'변경유형 판단에 필요한 원문':'필요한 원문','변경 부분 확인 필요':'변경 부분','현행 칸도 생략되어 비교 불가':'비교 불가'};
  function holdItems(r,n,hold,summary){
    const items=[], used=new Set(), seen=new Set();
    const add=(label,text)=>{text=String(text||'').replace(/규제확률\s*[\d.]+%\s*(·\s*)?/g,'').replace(/\s+/g,' ').trim();if(!text||seen.has(text))return;seen.add(text);items.push({label,text:clip(text,240)});};
    hold.split(/\r?\n/).map(h=>h.replace(/^판단 보류 사유:\s*/,'').trim()).filter(Boolean).forEach(h=>add('보류 사유',plainNames(h)));
    for(const raw of array(r.missing_information)){
      const text=plainNames(raw).replace(/\s+/g,' ').trim();
      if(!text||TRAVERSAL_NOISE.test(text))continue;
      const m=text.match(/^\[([^\]]+)\]\s*(.*)$/);
      add(m?(HOLD_LABELS[m[1]]||m[1]):'확인 사항',m?m[2]:text); used.add(text);
    }
    if(!items.length){
      if(!['yes','no'].includes(r.is_administrative_regulation))add('규제 여부',summary.regulation);
      if(n.change_subtype==='unclear'||r.review_scope==='uncertain')add('변경 방향',summary.change);
      if(!items.length)add('','AI 판단을 확정하지 못했습니다. 판단 사유와 원문을 대조해 주세요.');
    }
    return {items:items.slice(0,6),used};
  }

  function clip(text,max){text=String(text||'').replace(/\s+/g,' ').trim();return text.length>max?text.slice(0,max-1)+'…':text;}
  function firstSentences(text,count){
    const parts=plainNames(text).replace(/\s+/g,' ').trim().split(/(?<=[다요][.!?]|[.!?](?=\s+[「“(]?[가-힣]))\s+/);
    return parts.slice(0,count).join(' ');
  }
  /* Flowchart of the pipeline as shapes: pill = start/end, box = step, diamond = branch.
     state null draws the whole pipeline; with a state the path this article took is highlighted and the rest dimmed.
     provision state: {prob, band 0..3 (-1 = classifier not used), end 'no'|'review'|'yes'}
     amendment state: {prob, band, dir 'strengthen'|'same'|'hold', end 'target'|'non'|'hold'} */
  function pipelineSvg(mode,st){
    const on=flag=>st?(flag?' on':' off'):'';
    const text=(cx,cy,lines)=>{const h=17,y0=cy-(lines.length-1)*h/2;
      return lines.map((l,i)=>'<text class="pt'+(i===0&&lines.length>1?' pb':'')+'" x="'+cx+'" y="'+(y0+i*h)+'" text-anchor="middle" dominant-baseline="central">'+esc(l)+'</text>').join('');};
    const box=(cx,y,w,h,lines,cls,act)=>'<g class="pn '+(cls||'')+on(act)+'"><rect x="'+(cx-w/2)+'" y="'+y+'" width="'+w+'" height="'+h+'" rx="8"/>'+text(cx,y+h/2,lines)+'</g>';
    const pill=(cx,y,w,h,lines,cls,act)=>'<g class="pn '+(cls||'')+on(act)+'"><rect x="'+(cx-w/2)+'" y="'+y+'" width="'+w+'" height="'+h+'" rx="'+(h/2)+'"/>'+text(cx,y+h/2,lines)+'</g>';
    const diamond=(cx,y,w,h,lines,act)=>'<g class="pn pd'+on(act)+'"><polygon points="'+cx+','+y+' '+(cx+w/2)+','+(y+h/2)+' '+cx+','+(y+h)+' '+(cx-w/2)+','+(y+h/2)+'"/>'+text(cx,y+h/2,lines)+'</g>';
    const arrow=(d,act)=>'<path class="pa'+on(act)+'" d="'+d+'" marker-end="url(#pm'+(st&&act?'on':'')+')"/>';
    const label=(x,y,t,act)=>'<text class="pe'+on(act)+'" x="'+x+'" y="'+y+'" text-anchor="middle">'+esc(t)+'</text>';
    const defs='<defs><marker id="pm" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="#8492a8"/></marker>'+
      '<marker id="pmon" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="#2a56c6"/></marker></defs>';
    const any=!st, band=st?st.band:-9, used=any||band>=0, prob=st&&st.prob?st.prob:'';
    let g='', height;
    if(mode==='provision'){
      height=500;  /* the dashed boxes end at 484 */
      const xs=[122,374,626,878], names=['5% 미만','5% ~ 20%','20% ~ 70%','70% 이상'], cls=['plow','pmid','pmid','phigh'];
      const sub=[['분류모델이 바로 결과를 정함','(AI 심사관의 답과 관계없음)'],['분류모델만으로 정하지 않음','AI 심사관의 답으로 결정'],['답을 내지 않고 검토 필요로 보냄','(어느 쪽도 가려내지 못하는 구간)'],['분류모델이 바로 결과를 정함','(AI 심사관의 답과 관계없음)']];
      g+=pill(500,8,200,40,['조문 입력'],'',true)+arrow('M500 48V76',true);
      g+=box(500,78,300,46,used?['분류모델','규제확률 '+(prob||'계산')]:['판단기준서 적용','AI 심사관이 규제 여부 판단'],'',true);
      if(st&&band<0){
        g+=arrow('M500 124V160',true)+box(500,162,300,46,['AI 심사관','판단기준서로 규제 여부 판단'],'',true)+arrow('M500 208V244',true)+
          pill(500,246,220,40,[st.end==='yes'?'행정규제 해당':st.end==='no'?'행정규제 미해당':'판단 보류'],st.end==='yes'?'pyes':st.end==='no'?'pno':'prev',true);
        height=300;
      }else{
        g+=arrow('M500 124V152',true)+diamond(500,154,220,76,['확률 구간'],true);
        xs.forEach((x,i)=>{const a=any||band===i;
          g+=arrow('M500 230V246H'+x+'V260',a)+box(x,262,228,62,[names[i]].concat(sub[i]),cls[i],a);});
        /* These three bands go from the classifier straight to the result; the AI reviewer only writes the grounds. */
        [0,2,3].forEach(i=>{const a=any||band===i, x=xs[i];
          g+=arrow('M'+x+' 324V354',a)+pill(x,356,i===2?170:190,40,[i===0?'행정규제 미해당':i===2?'검토 필요':'행정규제 해당'],i===0?'pno':i===2?'prev':'pyes',a)+
            '<path class="pa pdash'+on(a)+'" d="M'+x+' 396V432"/>'+
            box(x,434,228,50,['AI 심사관',i===2?'양쪽 근거만 작성 · 결과는 그대로':'근거만 작성 · 결과는 그대로'],'pside',a);});
        const a1=any||band===1, no=any||a1&&st.end==='no', rev=any||a1&&st.end!=='no';
        g+=arrow('M374 324V344',a1)+diamond(374,346,196,64,['AI 심사관의 답'],a1)+
          arrow('M374 410V424H312V438',no)+arrow('M374 410V424H436V438',rev)+label(300,421,'미해당',no)+label(452,421,'해당·보류',rev)+
          pill(312,440,116,40,['미해당'],'pno',no)+pill(436,440,116,40,['검토 필요'],'prev',rev);
      }
    }else{
      height=556;
      const dir=st?st.dir:'', end=st?st.end:'';
      const rule=!st?['규제 여부를 확률 구간에 따라 결합','5% 미만·70% 이상은 분류모델 의견 반영']:
        band===0?['규제확률 5% 미만','심사관도 비규제면 비규제, 다르면 판단 보류']:
        band===3?['규제확률 70% 이상 (조문 전체 값)','달라진 내용은 AI 심사관의 답 사용']:
        band>0?['규제확률 5% ~ 70%','AI 심사관의 답 사용 · 양쪽 근거 표시']:['규제 여부는','AI 심사관의 판단 사용'];
      g+=pill(500,8,240,40,['현행 · 개정안 입력'],'',true)+arrow('M500 48V72',true)+box(500,74,300,40,['AI: 달라진 부분 파악'],'',true)+arrow('M500 114V138',true)+
        box(500,140,340,46,used?['분류모델','개정 후 조문의 규제확률 '+(prob||'계산')]:['판단기준서 적용','규제 여부 확인'],st?(band===0?'plow':band===3?'phigh':band>0?'pmid':''):'',true)+arrow('M500 186V210',true)+
        box(500,212,340,46,['AI 심사관','변경 방향 + 규제 여부 판단'],'',true)+arrow('M500 258V282',true)+diamond(500,284,220,76,['변경 방향'],true);
      const A=any||dir==='strengthen', B=any||dir==='same', C=any||dir==='hold';
      g+=arrow('M500 360V376H190V390',A)+arrow('M500 360V376H600V390',B)+arrow('M500 360V376H860V390',C);
      g+=box(190,392,348,62,['신설 · 강화'].concat(rule),'',A)+box(600,392,250,62,['폐지·완화 / 실질 변경 없음','규제 여부와 관계없이 비대상'],'',B)+box(860,392,230,62,['방향 확인 필요 등','인용·표준 변경 미확정 포함'],'',C);
      const e1=any||A&&end==='target', e2=any||A&&end==='non', e3=any||A&&end==='hold';
      g+=arrow('M190 454V470H62V498',e1)+arrow('M190 454V498',e2)+arrow('M190 454V470H322V498',e3)+
        label(38,489,'규제',e1)+label(216,489,'비규제',e2)+label(372,489,'불일치·미확정',e3)+
        pill(62,500,116,40,['규제심사 대상'],'pyes',e1)+pill(190,500,124,40,['규제심사 비대상'],'pno',e2)+pill(322,500,104,40,['판단 보류'],'prev',e3)+
        arrow('M600 454V498',B)+pill(600,500,200,40,['규제심사 비대상'],'pno',B)+arrow('M860 454V498',C)+pill(860,500,170,40,['판단 보류'],'prev',C);
    }
    return '<svg class="pipeline-svg" viewBox="0 0 1000 '+height+'" role="img" aria-label="판단 파이프라인" xmlns="http://www.w3.org/2000/svg">'+defs+g+'</svg>';
  }
  /* The pipeline this article went through, for the result screen. */
  function pipelineHtml(r,n){
    if(n.input_mode==='proposed_only'||n.identical_text||r.model==='not_connected')return '';
    const c=n.classifier, scored=!!c&&c.status==='scored';
    const x=scored?Math.round(Number(c.probability)*1000)/10:0, prob=scored?(x>0&&x<10&&x!==Math.round(x)?x.toFixed(1):String(Math.round(x)))+'%':'';
    const t=scored&&c.thresholds||{}, p=scored?Number(c.probability):0;
    const band=!scored?-1:p<(t.low==null?0.05:t.low)?0:p<(t.agree==null?0.2:t.agree)?1:p<(t.high==null?0.7:t.high)?2:3;
    const reg=r.is_administrative_regulation, real=reviewOutcome(r);
    let svg;
    if(n.input_mode==='regulation_only')svg=pipelineSvg('provision',{prob,band,end:reg==='yes'?'yes':reg==='no'?'no':'review'});
    else{
      const dir=n.change_subtype==='unclear'||n.hold_reason&&!(c&&c.conflict_hold)?'hold':['new','strengthened'].includes(r.change_type)||c&&c.conflict_hold?'strengthen':
        ['relaxed','abolished','editorial','unchanged','not_applicable'].includes(r.change_type)?'same':'hold';
      svg=pipelineSvg('amendment',{prob,band,dir,end:real.key==='target'?'target':real.key==='non-target'?'non':'hold'});
    }
    return '<section class="pipeline-block dp" aria-label="이 조문의 판단 과정"><h5 class="dp-title">이 조문은 이렇게 판단했습니다</h5>'+decisionPathHtml(r,n,c,scored,p,t,band,prob)+
      '<details class="dp-full"><summary>전체 판단 흐름도 보기</summary><p class="pipeline-legend">파란 테두리가 이 조문이 지나간 길입니다. 둥근 상자는 시작과 결과, 사각형은 처리, 마름모는 갈림길입니다.</p>'+svg+'</details></section>';
  }
  /* The decision path, built from what helps people read a probability (see 사용방법.txt 2026-11-18):
     1) one plain sentence first, 2) the steps lit up one after another with icons (click a step for its detail),
     3) where the probability sits among the three-way bands, 4) "N in 100" as a 10x10 icon array.
     The app's content policy blocks inline style attributes and inline handlers: everything is classes,
     and clicks are handled by one delegated listener (see dpBind). */
  const DP_ICON={
    doc:'<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 2h8l5 5v15H6z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/><path d="M14 2v5h5M9 12h7M9 16h7" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>',
    swap:'<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 8h14l-4-4M20 16H6l4 4" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    model:'<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="5" y="5" width="14" height="14" rx="3" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M9 1v4M15 1v4M9 19v4M15 19v4M1 9h4M1 15h4M19 9h4M19 15h4" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><path d="M9 14l2-4 2 3 2-2" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    split:'<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3v6M12 9L5 16M12 9l7 7M12 9v12" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/><circle cx="5" cy="18" r="2" fill="currentColor"/><circle cx="19" cy="18" r="2" fill="currentColor"/><circle cx="12" cy="21" r="1.6" fill="currentColor"/></svg>',
    judge:'<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3v18M7 21h10M4 7h16M6 7l-3 6a3 3 0 0 0 6 0zM18 7l-3 6a3 3 0 0 0 6 0z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    yes:'<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M8 12l3 3 5-6" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    no:'<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M8 12h8" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>',
    hold:'<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M12 7v6M12 16.5v.5" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>',
    replay:'<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 12a8 8 0 1 0 2.3-5.7M4 4v4h4" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    page:'<svg viewBox="0 0 12 14" aria-hidden="true"><path d="M1 1h7l3 3v9H1z"/></svg>'
  };
  /* The decision as pictures: an icon "equation" (classifier + reviewer = result, with the deciding side marked),
     then a 2D map (x = probability band shown as a coloured meter, y = the reviewer's answer) whose cells carry the
     result as an icon; this article is a dot where its two inputs meet. Cell rules = classifier_combine.
     The app's content policy blocks inline style attributes: SVG attributes and classes only. */
  const DM_SYM='<defs>'+
    '<symbol id="dm-i-no" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10" fill="none" stroke="currentColor" stroke-width="2"/><path d="M7 12h10" stroke="currentColor" stroke-width="2.6" stroke-linecap="round"/></symbol>'+
    '<symbol id="dm-i-yes" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10" fill="none" stroke="currentColor" stroke-width="2"/><path d="M7.5 12.5l3 3 6-7" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/></symbol>'+
    '<symbol id="dm-i-review" viewBox="0 0 24 24"><circle cx="10.5" cy="10.5" r="6.5" fill="none" stroke="currentColor" stroke-width="2.4"/><path d="M15.5 15.5L21 21" stroke="currentColor" stroke-width="2.8" stroke-linecap="round"/><path d="M10.5 7.5v3.5M10.5 13.4v.1" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"/></symbol>'+
    '<symbol id="dm-i-q" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10" fill="none" stroke="currentColor" stroke-width="2"/><path d="M9.3 9.3a2.8 2.8 0 1 1 3.9 2.6c-.8.4-1.2 1-1.2 1.9M12 16.8v.2" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"/></symbol>'+
    '<symbol id="dm-i-x" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10" fill="none" stroke="currentColor" stroke-width="2"/><path d="M8.5 8.5l7 7M15.5 8.5l-7 7" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"/></symbol>'+
    '<symbol id="dm-i-chip" viewBox="0 0 24 24"><rect x="5" y="5" width="14" height="14" rx="3" fill="none" stroke="currentColor" stroke-width="2"/><path d="M9 1.5v3.5M15 1.5v3.5M9 19v3.5M15 19v3.5M1.5 9h3.5M1.5 15h3.5M19 9h3.5M19 15h3.5" stroke="currentColor" stroke-width="2" stroke-linecap="round"/><path d="M9 14l2-4 2 3 2-2" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></symbol>'+
    '<symbol id="dm-i-judge" viewBox="0 0 24 24"><path d="M12 3v18M7 21h10M4 7h16M6 7l-3 6a3 3 0 0 0 6 0zM18 7l-3 6a3 3 0 0 0 6 0z" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></symbol>'+
    '<symbol id="dm-i-swap" viewBox="0 0 24 24"><path d="M4 8h14l-4-4M20 16H6l4 4" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></symbol>'+
    '<symbol id="dm-i-doc" viewBox="0 0 24 24"><path d="M6 2h8l5 5v15H6z" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"/><path d="M14 2v5h5M9 12h7M9 16h7" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></symbol>'+
    '<symbol id="dm-i-person" viewBox="0 0 24 24"><circle cx="12" cy="7.5" r="4" fill="none" stroke="currentColor" stroke-width="2"/><path d="M4 21a8 8 0 0 1 16 0" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></symbol>'+
    '<linearGradient id="dm-meter" x1="0" x2="1" y1="0" y2="0"><stop offset="0" stop-color="#8fd3a8"/><stop offset=".25" stop-color="#cfe9a8"/><stop offset=".5" stop-color="#ffd76a"/><stop offset=".75" stop-color="#ffb37a"/><stop offset="1" stop-color="#f08a5d"/></linearGradient>'+
    '</defs>';
  function dmIcon(id,x,y,s,cls){return '<use href="#dm-i-'+id+'" x="'+x+'" y="'+y+'" width="'+s+'" height="'+s+'" class="'+(cls||'')+'"/>';}
  function dpIconSvg(id,cls){return '<svg class="dq-ico '+(cls||'')+'" viewBox="0 0 24 24" aria-hidden="true"><use href="#dm-i-'+id+'"/></svg>';}
  /* The decision as a tree, left to right: input -> classifier bands -> (reviewer where it matters) -> result leaves.
     This article's branch is drawn in, a token travels along it to its leaf, the other branches stay faint.
     Leaf rules = classifier_combine. Inline style attributes are blocked: SVG attributes and classes only. */
  function dtTree(r,n,c,scored,p,t,band,prob,provision,strengthen,rowKey){
    const low=t.low==null?0.05:t.low, agree=t.agree==null?0.2:t.agree, high=t.high==null?0.7:t.high, pct=v=>Math.round(v*100)+'%';
    const names={yes:'해당',no:'미해당',uncertain:'보류'};
    const N={}, E=[];
    const node=(id,x,y,w,kind,icon,l1,l2,extra)=>{N[id]=Object.assign({id,x,y,w,h:kind==='leaf'?46:58,kind,icon,l1,l2},extra||{});};
    const edge=(a,b,label,spine,tip)=>E.push({a,b,label,spine,tip});
    let path=[], H;
    if(provision){
      H=420;
      node('in',8,210,138,'root','doc','조문 입력',r.article_id&&r.article_id!=='unknown'?r.article_id:'');
      node('clf',186,210,172,'node','chip','분류모델','규제확률 '+prob);
      node('rev',520,160,150,'node','judge','AI 심사관',band===1?'판단: '+names[rowKey]:'');
      node('L0',780,46,196,'leaf','no','행정규제 미해당','',{o:'no'});
      node('L1a',780,128,196,'leaf','no','행정규제 미해당','',{o:'no'});
      node('L1b',780,192,196,'leaf','review','검토 필요','',{o:'review'});
      node('L2',780,282,196,'leaf','review','검토 필요','양쪽 근거 제시',{o:'review'});
      node('L3',780,370,196,'leaf','yes','행정규제 해당','',{o:'yes'});
      edge('in','clf','',0);
      edge('clf','L0','0~'+pct(low),398,'분류모델이 바로 결정합니다');
      edge('clf','rev',pct(low)+'~'+pct(agree),398,'AI 심사관에게 확인합니다');
      edge('clf','L2',pct(agree)+'~'+pct(high),398,'어느 쪽으로도 확정하지 않습니다');
      edge('clf','L3',pct(high)+'~100%',398,'분류모델이 바로 결정합니다');
      edge('rev','L1a','미해당',688,'심사관도 미해당이면 확정');
      edge('rev','L1b','해당·보류',688,'심사관이 해당·보류면 사람이 검토');
      path=scored?['in','clf',...[['L0'],['rev',rowKey==='no'?'L1a':'L1b'],['L2'],['L3']][band]]:[];
    }else{
      H=446;
      const dir=['new','strengthened'].includes(r.change_type)||(c&&c.conflict_hold)?'up':['relaxed','abolished','editorial','unchanged','not_applicable'].includes(r.change_type)?'same':'hold';
      node('in',8,226,150,'root','swap','현행 ↔ 개정안','');
      node('dir',186,226,140,'node','judge','변경 방향','AI 심사관');
      node('clf',466,134,140,'node','chip','분류모델',dir==='up'&&scored?'규제확률 '+prob:'규제확률');
      node('rl',712,60,124,'node','judge','AI 심사관',dir==='up'&&band===0?names[rowKey]:'');
      node('rh',712,214,124,'node','judge','AI 심사관',dir==='up'&&band>0?names[rowKey]:'');
      node('A1',950,34,162,'leaf','review','판단 보류','',{o:'review'});
      node('A2',950,92,162,'leaf','no','규제심사 비대상','',{o:'no'});
      node('B1',950,160,162,'leaf','yes','규제심사 대상','',{o:'yes'});
      node('B2',950,214,162,'leaf','review','판단 보류','',{o:'review'});
      node('B3',950,268,162,'leaf','no','규제심사 비대상','',{o:'no'});
      node('C',950,342,162,'leaf','no','규제심사 비대상','',{o:'no'});
      node('D',950,404,162,'leaf','review','판단 보류','',{o:'review'});
      edge('in','dir','',0);
      edge('dir','clf','신설·강화',344,'규제가 새로 생기거나 강해짐');
      edge('dir','C','완화·변경 없음',344,'규제가 생기거나 강해지지 않아 비대상');
      edge('dir','D','확인 필요',344,'변경 방향을 정하지 못함');
      edge('clf','rl','0~'+pct(low),622,'규제확률이 매우 낮음');
      edge('clf','rh',pct(low)+' 이상',622,'규제 여부는 AI 심사관의 판단');
      edge('rl','A1','해당',852,'확률은 낮은데 심사관은 규제로 봄: 보류');
      edge('rl','A2','미해당·보류',852,'비대상');
      edge('rh','B1','해당',852,'규제심사 대상');
      edge('rh','B2','보류',852,'판단 보류');
      edge('rh','B3','미해당',852,'비대상');
      path=dir==='same'?['in','dir','C']:dir==='hold'?['in','dir','D']:
        !scored?['in','dir','clf']:band===0?['in','dir','clf','rl',rowKey==='yes'?'A1':'A2']:['in','dir','clf','rh',rowKey==='yes'?'B1':rowKey==='no'?'B3':'B2'];
    }
    const onNode=new Set(path), onEdge=new Set(path.slice(1).map((b,k)=>path[k]+'>'+b));
    const W=provision?990:1120;
    let edges='', labels='', token='';
    E.forEach(e=>{
      const a=N[e.a], b=N[e.b], x1=a.x+a.w, y1=a.y, x2=b.x, y2=b.y, s=e.spine||(x1+x2)/2;
      const on=onEdge.has(e.a+'>'+e.b), k=on?path.indexOf(e.b):0;
      const d=y1===y2?'M'+x1+' '+y1+'H'+x2:'M'+x1+' '+y1+'H'+(s-8)+'Q'+s+' '+y1+' '+s+' '+(y1+(y2>y1?8:-8))+'V'+(y2+(y2>y1?-8:8))+'Q'+s+' '+y2+' '+(s+8)+' '+y2+'H'+x2;
      edges+='<path class="dt-edge'+(on?' on s'+k:'')+'" d="'+d+'" pathLength="1"/>';
      if(e.label)labels+='<text class="dt-elab'+(on?' on':'')+'" x="'+(s+12)+'" y="'+(y2-8)+'">'+esc(e.label)+'</text>';
    });
    /* the token follows the whole branch, passing through each node */
    if(path.length>1){
      let d='M'+(N[path[0]].x+N[path[0]].w)+' '+N[path[0]].y;
      path.slice(1).forEach((id,k)=>{const a=N[path[k]], b=N[id], e=E.find(x=>x.a===a.id&&x.b===id), s=e&&e.spine||(a.x+a.w+b.x)/2;
        d+=(k?'H'+(a.x+a.w):'')+(a.y===b.y?'':'H'+s+'V'+b.y)+'H'+(b.x+(b.kind==='leaf'?18:0));});
      token='<circle class="dt-token" r="7" cx="0" cy="0"><animateMotion dur="'+(0.55*path.length).toFixed(2)+'s" begin="0.15s" fill="freeze" path="'+d+'"/></circle>';
    }
    let nodes='';
    Object.values(N).forEach(m=>{
      const on=onNode.has(m.id), cls='dt-'+m.kind+(m.o?' o-'+m.o:'')+(on?' on s'+path.indexOf(m.id):'')+(path.length&&!on?' off':'');
      const y0=m.y-m.h/2, icon=m.kind==='leaf'?20:24;
      nodes+='<g class="'+cls+'"><rect x="'+m.x+'" y="'+y0+'" width="'+m.w+'" height="'+m.h+'" rx="'+(m.kind==='leaf'?m.h/2:12)+'"/>'+
        dmIcon(m.icon,m.x+12,m.y-icon/2,icon,'dt-ico')+
        (m.l2?'<text class="dt-l1" x="'+(m.x+18+icon)+'" y="'+(m.y-9)+'" dominant-baseline="central">'+esc(m.l1)+'</text><text class="dt-l2" x="'+(m.x+18+icon)+'" y="'+(m.y+11)+'" dominant-baseline="central">'+esc(m.l2)+'</text>'
          :'<text class="dt-l1 solo" x="'+(m.x+18+icon)+'" y="'+m.y+'" dominant-baseline="central">'+esc(m.l1)+'</text>')+'</g>';
    });
    return '<div class="dp-map dt dp-play"><svg viewBox="0 0 '+W+' '+(H+12)+'" role="img" aria-label="판단 나무: 이 조문이 지난 가지가 파란색으로 표시됩니다" xmlns="http://www.w3.org/2000/svg">'+edges+labels+token+nodes+'</svg></div>';
  }
  /* 판단 과정 in words (2026-11-19): each step this article went through, with the rule that applied. */
  function dpSteps(r,n,c,scored,p,low,agree,high,band,prob,provision,strengthen,answerText,real){
    const pct=v=>Math.round(v*100)+'%', steps=[];
    const kinds={new:'신설',strengthened:'강화',relaxed:'완화',abolished:'폐지',editorial:'자구 수정',unchanged:'변경 없음',not_applicable:'해당 없음'};
    const add=(name,value,text)=>steps.push('<li><span class="st-name">'+esc(name)+'</span><span class="st-value">'+esc(value)+'</span>'+(text?'<p>'+esc(text)+'</p>':'')+'</li>');
    const why=clip(String(compactSummary(r,n,null).regulation||'').replace(/\s+/g,' ').trim(),150);
    if(provision){
      add('조문 입력',r.article_id&&r.article_id!=='unknown'?r.article_id:'조문','개정 전후 비교 없이, 조문 자체가 행정규제인지 판단합니다.');
      if(scored){
        const rule=[pct(low)+' 미만 구간: 분류모델이 바로 행정규제 미해당으로 정합니다.',
          pct(low)+'~'+pct(agree)+' 구간: AI 심사관이 미해당으로 보면 미해당, 해당·보류로 보면 담당자가 검토합니다.',
          pct(agree)+'~'+pct(high)+' 구간: 어느 쪽으로도 확정하지 않고 양쪽 근거를 함께 보여 줍니다.',
          pct(high)+' 이상 구간: 분류모델이 바로 행정규제 해당으로 정합니다.'][Math.max(0,Math.min(3,band))];
        add('분류모델','규제확률 '+prob,rule);
        if(band===1)add('AI 심사관',answerText,why);
      }else add('AI 심사관',answerText,why);
    }else{
      const change=r.change_type, same=['relaxed','abolished','editorial','unchanged','not_applicable'].includes(change);
      add('현행과 개정안 비교','달라진 내용: '+(kinds[change]||'확인 필요'),
        strengthen?'규제가 새로 생기거나 강해지는 변경으로 보고, 규제 여부를 확인하는 다음 단계로 넘어갑니다.'
        :same?'규제가 새로 생기거나 강해지는 변경이 아니어서, 다음 단계 없이 규제심사 비대상입니다.'
        :'변경 방향을 정하지 못해 판단 보류입니다.');
      if(strengthen){
        if(scored)add('분류모델','규제확률 '+prob,
          !scored?(c&&c.note?c.note:'분류모델 결과가 없어 AI 심사관의 판단으로 정합니다.')
          :p<low?'규제확률이 '+pct(low)+' 미만으로 매우 낮은 구간입니다. 이 구간에서는 AI 심사관이 규제로 보면 판단 보류, 아니면 비대상입니다.'
          :'규제확률이 '+pct(low)+' 이상이라, 규제인지는 AI 심사관의 판단을 따릅니다. 심사관이 규제로 보면 대상, 아니면 비대상, 정하지 못하면 판단 보류입니다.');
        add('AI 심사관',answerText,why);
      }
    }
    add('최종 결과',real.title+(real.detail?' ('+real.detail+')':''),real.key==='uncertain'?'담당자가 확인할 점은 ‘판단 이유’에 정리되어 있습니다.':'');
    return '<ol class="dp-steps">'+steps.join('')+'</ol>';
  }
  function decisionPathHtml(r,n,c,scored,p,t,band,prob){
    const provision=n.input_mode==='regulation_only', real=reviewOutcome(r);
    const low=t.low==null?0.05:t.low, agree=t.agree==null?0.2:t.agree, high=t.high==null?0.7:t.high;
    const names={yes:'행정규제 해당',no:'행정규제 미해당',uncertain:'판단 보류'};
    const reviewer=c&&c.reviewer_answer||r.is_administrative_regulation, answerText=names[reviewer]||'판단 보류';
    const end=real.key==='target'?'yes':real.key==='non-target'?'no':'review';
    const finalText=real.title||names[r.is_administrative_regulation]||'판단 보류';
    const pct=v=>Math.round(v*100)+'%';
    const kinds={new:'신설',strengthened:'강화',relaxed:'완화',abolished:'폐지',editorial:'자구 수정',unchanged:'변경 없음',not_applicable:'해당 없음'};
    const strengthen=['new','strengthened'].includes(r.change_type)||!!(c&&c.conflict_hold);
    const rows=['yes','uncertain','no'], rowNames={yes:'해당',uncertain:'보류',no:'미해당'}, rowIcon={yes:'yes',uncertain:'q',no:'x'};
    const short={no:provision?'미해당':'비대상',review:provision?'검토 필요':'보류',yes:provision?'해당':'대상'};
    const cell=(k,row)=>{
      if(provision)return k===0?'no':k===3?'yes':k===2?'review':row==='no'?'no':'review';
      if(!strengthen)return 'no';
      if(k===0)return row==='yes'?'review':'no';
      return row==='yes'?'yes':row==='no'?'no':'review';
    };
    const i=Math.max(0,Math.min(3,band)), rowKey=reviewer==='yes'||reviewer==='no'?reviewer:'uncertain', row=rows.indexOf(rowKey);
    const columnFixed=scored&&rows.every(rw=>cell(i,rw)===cell(i,rows[0]));
    /* who decided: the classifier when its column has one result, otherwise the reviewer */
    const decider=!scored?'rev':(!provision&&!strengthen)?'rev':columnFixed?'clf':'rev';

    /* 1) icon equation */
    const term=(icon,head,value,cls,decides)=>'<div class="dq-term '+cls+(decides?' decides':'')+'">'+(decides?'<span class="dq-badge">결정</span>':'')+
      dpIconSvg(icon)+'<span class="dq-txt"><span class="dq-h">'+esc(head)+'</span><span class="dq-v">'+esc(value)+'</span></span></div>';
    let html='<svg class="dm-defs" width="0" height="0" aria-hidden="true" focusable="false">'+DM_SYM+'</svg>';
    html+='<div class="dq-row">';
    if(!provision)html+=term('swap','현행 ↔ 개정안','달라진 내용: '+(kinds[r.change_type]||'확인 필요'),'chg',!strengthen)+'<span class="dq-op">·</span>';
    if(scored)html+=term('chip','분류모델 규제확률',prob,'clf',decider==='clf')+'<span class="dq-op">+</span>';
    html+=term('judge','AI 심사관 판단',answerText,'rev',decider==='rev'&&(provision||strengthen))+'<span class="dq-op">=</span>'+
      '<div class="dq-term res end-'+end+'">'+dpIconSvg(end)+'<span class="dq-txt"><span class="dq-h">최종 결과</span><span class="dq-v">'+esc(finalText)+'</span></span></div>'+
      '<button type="button" class="dp-replay" data-dp-replay title="판단 과정을 처음부터 다시 보여 줍니다">'+DP_ICON.replay+'<span>다시 보기</span></button></div>';
    const why=!scored?'AI 심사관이 판단기준서를 적용해 정했습니다.'
      :!provision&&!strengthen?'규제가 새로 생기거나 강해지지 않아 확률과 관계없이 비대상입니다.'
      :columnFixed?'이 규제확률 구간에서는 AI 심사관의 판단과 관계없이 결과가 정해집니다.'
      :'이 규제확률 구간에서는 AI 심사관의 판단에 따라 결과가 달라집니다.';
    html+='<p class="dq-why">'+esc(why)+'</p>';
    html+=dpSteps(r,n,c,scored,p,low,agree,high,band,prob,provision,strengthen,answerText,real);
    if(!scored)return html;

    /* 2) the tree */
    html+=dtTree(r,n,c,scored,p,t,band,prob,provision,strengthen,rowKey);
    html+='<div class="dm-legend">'+['no','review','yes'].map(o=>'<span class="lg o-'+o+'">'+dpIconSvg(o)+esc(short[o])+'</span>').join('')+
      '<span class="lg path"><i></i>이 조문이 지난 길</span></div>';
    return html;
  }
  /* The two answers side by side (both about one question: is this article a regulation?).
     - Classifier probability in the middle band and the result depends on the answer: two cards,
       "비규제로 보는 판단" (grounds + 비대상 유형) and "규제로 보는 판단" (grounds), written by the AI reviewer.
     - Otherwise one card with the single judgment. The probability is shown once, above, as a number only,
       with one sentence on why there are one or two answers. 규제심사 대상/비대상 stays in the 최종 결과 card. */
  /* 판단기준서 항 번호 → 항 제목 (참고1_행정규제 판단기준, criteria.json 에서 뽑음). */
  const CRITERIA_TITLES={"Ⅰ.": "행정규제의 개념", "Ⅰ.1.": "행정규제기본법령의 규정", "Ⅰ.2.": "행정규제의 구성 요소", "Ⅰ.2-1.": "행정규제의 주체", "Ⅰ.2-2.": "행정규제의 객체", "Ⅰ.2-3.": "행정규제의 목적", "Ⅰ.2-4.": "행정규제의 내용", "Ⅰ.2-5.": "행정규제의 형식", "Ⅱ.": "행정행위 유형별 판단기준", "Ⅱ.1.": "허가․인가․특허․면허․승인․지정․인정․시험․검사․검정․확인․…", "Ⅱ.1-1.": "허가 등의 기준․요건․결격사유 등은 기본적으로 행정규제임", "Ⅱ.1-1-1.": "허가 등을 면제해 주면서 면제기준을 마련하는 경우 등과 같이…", "Ⅱ.1-2.": "“~의 인가를 받아 협회․조합 등을 설립할 수 있다”와 같이…", "Ⅱ.1-2-1.": "인가를 받지 않고도 ｢민법｣ 또는 ｢공익법인의 설립․운영에…", "Ⅱ.1-2-2.": "인가를 받아 설립된 협회가 사업자 및 일반국민을 대상으로 한…", "Ⅱ.1-2-3.": "설립기준, 정관의 기재내용, 사업 범위 등에 대한 법령 및…", "Ⅱ.1-3.": "허가․등록 등은 행정규제이나, 이에 수반되는 절차 및 서식…", "Ⅱ.1-3-1.": "자격증 반납 또는 재교부, 증명․감정․확인 등과 관련한 증명…", "Ⅱ.1-3-2.": "영업장 변경 또는 사업 양수에 따른 지위승계 등으로 인한 변…", "Ⅱ.1-3-3.": "허가 등 요건과 직접적 관련성이 없거나, 새로운 비용부담을…", "Ⅱ.1-4.": "장려․육성을 위한 보조 또는 지원․공공부조 등은 기본적으로…", "Ⅱ.1-4-1.": "정부의 정책적 지원․육성 차원에서 보조금을 지원하는 경우,…", "Ⅱ.1-4-2.": "보조금 지급 목적과 지급 범위에 부합하는 지도․감독 및 자료…", "Ⅱ.1-5.": "각종 인증 및 검사 등에 관한 규정", "Ⅱ.1-5-1.": "인증 등은 정부 조달의 대상․정부 지원의 대상․시장에서의 인…", "Ⅱ.1-5-2.": "인증 등의 구체적인 시험․실험 방법 및 검사기준 등은 행정규…", "Ⅱ.1-5-3.": "다른 허가 또는 인증을 취득하는 경우 특정 인증을 받은 것으…", "Ⅱ.2.": "허가취소․영업정지․등록말소․시정명령․확인․조사․단속․과태료부…", "Ⅱ.2-1.": "허가․특허 등의 취소 및 취소 기준은 기본적으로 행정규제임", "Ⅱ.2-2.": "영업정지․등록취소․과태료․과징금 등의 경우, 법률에서 위반행…", "Ⅱ.2-3.": "행정지도(경고, 권고, 권장 등)는 실질적인 강제성이 있는지…", "Ⅱ.2-3-1.": "불응시 제재가 수반되는 등 이행을 강제하거나 사실상 강제력이…", "Ⅱ.2-3-2.": "기술․지식의 제공이나 지도 및 조언의 성격을 가지는 행정지도…", "Ⅱ.2-4.": "조사 및 확인, 점검, 단속 등", "Ⅱ.2-4-1.": "단속․점검 등의 주체가 행정기관이고 단속․점검이 국민의 권리…", "Ⅱ.2-4-2.": "단속․점검 등으로 인하여 대상자의 권리제한․의무부과가 발생하…", "Ⅱ.2-4-3.": "행정조사 등을 위한 사인토지 출입의 경우, 권리제한․의무부과…", "Ⅱ.2-4-4.": "행정조사 등을 이유로 영업장․사유지 등에 출입시 실력행사 규…", "Ⅱ.2-5.": "공용수용은 국민의 재산을 공익상의 필요를 이유로 강제 취득하…", "Ⅱ.2-5-1.": "토지 등의 수용․사용에 관한 일반법인 ｢공익사업을 위한 토지…", "Ⅱ.3.": "고용의무․신고의무․등록의무․보고의무․공급의무․출자금지․명의대…", "Ⅱ.3-1.": "계획수립 및 정보망 구축 등을 위한 자료제출 요청과 관련,…", "Ⅱ.3-1-1.": "당해 자료가 행정제재의 근거로 사용되지 않는 등 실질적 강제…", "Ⅱ.3-1-2.": "당해 자료 제출이 행정제재․감독․실태조사 등과 연계되어 실질…", "Ⅱ.3-1-3.": "자료제출이 행정규제인 경우 제출형태․제출방법․제출기간에 대한…", "Ⅱ.3-2.": "사용료(user charges)와 관련된 규정", "Ⅱ.3-2-1.": "일반적으로 국가․지자체가 영조물․재산 등의 사용 대가로 부과…", "Ⅱ.3-2-2.": "국가․지자체의 영조물․재산 등의 관람․견학 등에 대한 기준․…", "Ⅱ.3-2-3.": "사용승인 후 민법․상법과 동일한 수준이 아닌, 특정 행정목적…", "Ⅱ.3-2-4.": "국가․지자체의 영조물․재산을 민간에 위탁하여 관리하도록 하면…", "Ⅱ.3-2-5.": "사용료의 납부형태․납부방법․납부기간에 대한 규정은 원칙적으로…", "Ⅱ.3-3.": "수수료(fee)와 관련된 규정", "Ⅱ.3-3-1.": "원칙적으로 수익자부담원칙에 의해 부과되는 수수료의 부과및 요…", "Ⅱ.3-3-3.": "수입증지 등 특정한 형태로 수수료를 납부하도록 하면서, 수입…", "Ⅱ.3-3-4.": "수수료의 납부형태․납부방법․납부기간에 대한 규정은 원칙적으로…", "Ⅱ.3-4.": "부담․부담금․분담금 관련 규정", "Ⅱ.3-4-1.": "특정 행정목적의 소요경비 등에 충당하기 위해, 일반국민이 아…", "Ⅱ.3-4-2.": "국가․지자체의 영조물․재산 등의 파손 등으로 인한 손해를 실…", "Ⅱ.3-4-3.": "부담금의 납부형태․납부방법․납부기간에 대한 규정은 원칙적으로…", "Ⅱ.3-5.": "공법상 계약의 형식을 취하는 규정", "Ⅱ.3-5-1.": "행정기관이 우월적인 지위를 가지지 않고, 사경제주체의 지위에…", "Ⅱ.3-5-2.": "계약 상대방인 국민에게 ｢민법｣․｢상법｣에서 정하는 내용보다…", "Ⅱ.3-6.": "손실보상․국가배상", "Ⅱ.3-6-1.": "손실보상․국가배상은 권리침해․의무부과 그 자체가 아니며, 권…", "Ⅱ.3-6-2.": "보상․배상절차에 있어서 ｢민법｣이나 ｢국가배상법｣ 등의 일반…", "Ⅱ.3-6-3.": "국가가 아닌 자의 보상․배상에 국가가 개입하여 승인․보고․통…", "Ⅱ.3-7.": "저작권․실용신안권 등", "Ⅱ.3-7-1.": "저작권 등은 기본적으로 개인의 재산권인바 그 자체는 행정규제…", "Ⅱ.3-7-2.": "학교 교육 및 재판 등의 목적으로 저작권자의 허락 없이 복제…", "Ⅱ.3-8.": "기부금품 모집․행사 후원 등", "Ⅱ.3-8-1.": "사회단체 및 개인의 기부금품 모집에 대한 기준을 설정하고,…", "Ⅱ.3-8-2.": "사적 행사에 대한 행정기관의 후원 승인은, 후원과 무관하게…", "Ⅱ.4.": "기타 국민의 권리를 제한하거나 의무를 부과하는 행정행위(사실…", "Ⅱ.4-1.": "형식적 행정행위", "Ⅱ.4-1-1.": "공권력 행사의 실질을 가지지 않으면서, 법률관계의 처리를 위…", "Ⅱ.4-2.": "각종 행정계획의 경우, 당해 행정계획 자체가 국민의 권리제한…", "Ⅱ.4-2-1.": "행정계획이 국민의 재산권 행사에 영향을 미치나, 구체성이 없…", "Ⅱ.4-2-2.": "여타의 행정행위 없이 행정계획 자체가 직접적․구체적으로 국민…", "Ⅱ.4-3.": "상위법령에 따른 규제대상 선정 고시․공고", "Ⅱ.4-3-1.": "상위법령에서 구체적인 대상 선정기준이 제시된 상태로, 당해…", "Ⅱ.4-3-2.": "상위법령에서 구체적인 대상 선정기준을 마련하지 않은 상태에서…", "Ⅱ.4-4.": "정부 시행 보장제도(건강․고용․산재보험․국민연금)", "Ⅱ.4-4-1.": "사회보험 등의 강제가입 규정이나 보험가입자의 권리를 제한하는…", "Ⅱ.4-4-2.": "권리제한 및 의무부과의 성격이 없고, 보험 제도의 운영을 위…", "Ⅱ.4-4-3.": "보험요율, 연금 납부액의 결정 및 그 산정방법에 관한 규정은…", "Ⅱ.4-5.": "“~할 수 있다, ~권고할 수 있다” 등 임의적 규정 및 사…", "Ⅱ.4-5-1.": "집행을 위한 하위법령 등이 없고, 불응시 제재규정 없이 단순…", "Ⅱ.4-5-2.": "일반적 사회규범에 속하는 규정이라도, 이의 준수를 위해 비용…", "Ⅱ.4-6.": "정부기능을 위임․위탁하는 기관 등에 대한 규정", "Ⅱ.4-6-1.": "위임․위탁받은 기관은 위임․위탁 업무 범위 내에서 행정기관의…", "Ⅱ.4-6-2.": "위임․위탁업무 집행과 직접 관련된 지도․감독 규정은 원칙적으…", "Ⅱ.4-6-3.": "위임․위탁 업무와 직접적 연관이 없거나, 과도하게 포괄적인…", "Ⅱ.4-6-4.": "공적 업무 수행자에 대한 비밀유지의무의 부과는 행정내부 규제…", "Ⅱ.4-7.": "정부출자기관․공공기관에 관한 규정", "Ⅱ.4-7-1.": "기획재정부에서 지정․공시하는 공공기관에 대한 감독사항 및 투…", "Ⅱ.4-7-2.": "출자 범위에 비해, 해당 기관의 자율성을 과도하게 침해하는…", "Ⅱ.4-7-3.": "무자본특수법인으로 대부분의 재산을 국가로부터 무상사용, 관리…", "Ⅱ.4-8.": "정부가 민간에 대해 행하는 경영․서비스 평가* 등", "Ⅱ.4-8-1.": "평가대상의 선정이 행정기관에 의해 이루어지는 등, 평가를 수…", "Ⅱ.4-8-2.": "평가가 평가대상자의 신청에 의해 이루어지는 등, 당해 평가를…", "Ⅱ.4-9.": "기타", "Ⅱ.4-9-1.": "각종 자격․시험의 제한요건 설정은 행정규제이나, 시험과목의…", "Ⅱ.4-9-2.": "명의대여 금지, 등록증 대여 금지, 허위표시사용 금지, 유사…", "Ⅱ.4-9-3.": "기준․표준 등은 결과적으로 국민의 권리 제한․의무 부과의 성…", "Ⅱ.4-9-4.": "매뉴얼, 해설서, 수행지침서 등은 그 내용 중 준수의 강제성…"};
  /* 항별 본문(공백 제거) — 장 번호 없이 저장된 옛 결과의 인용문이 어느 항인지 찾는 데만 씁니다. */
  const CRITERIA_BODIES={"Ⅰ.": "Ⅰ.행정규제의개념", "Ⅰ.1.": "1.행정규제기본법령의규정ㅇ행정규제의정의(기본법제2조제1항제1호)▴행정규제라함은국가또는지방자치단체가특정한행정목적을실현하기위하여국민의권리를제한하거나의무를부과하는것으로서법령등또는조례․규칙에규정되는사항ㅇ행정규제의범위(시행령제2조제1항)▴허가․인가․특허․면허․승인․지정․인정․시험․검사․검정․확인․증명등일정한요건과기준을정하여놓고행정기관이국민으로부터신청을받아처리하는행정처분또는이와유사한사항▴허가취소․영업정지․등록말소․시정명령․확인․조사․단속․등행정의무의이행을확보하기위하여행정기관이행하는행정처분또는감독에관한사항▴고용의무․신고의무․등록의무․보고의무․공급의무․출자금지․명의대여금지기타영업등과관련하여일정한작위또는부작위의무를부과하는사항▴기타국민의권리를제한하거나의무를부과하는행정행위(사실행위를포함한다)에관한사항ㅇ행정규제기본법적용제외(기본법제3조제2항)▴국회․법원․헌법재판소․선거관리위원회및감사원이행하는사무▴형사․행형및보안처분에관한사무▴과징금,과태료의부과및징수에관한사항▴국가정보원법에의한정보․보안업무에관한사항▴병역법․통합방위법․예비군법․민방위기본법․비상대비자원관리법및재난및안전관리기본법의규정에의한징집․소집․동원․훈련에관한사항▴군사시설․군사기밀보호및방위사업에관한사항▴조세의종목․세율․부과및징수에관한사항", "Ⅰ.2.": "2.행정규제의구성요소▴행정규제는국가또는지자체(주체)가국민(객체)에대해특정행정목적을실현(목적)하기위하여권리를제한하거나의무를부여(내용)하는것으로법령등에규정(형식)된사항▴행정규제의주체․객체․목적․내용․형식에모두해당할때행정규제로판단주체내용󰁽국회‧법원‧헌재‧선관위‧감사원󰁿중앙행정기관‧지자체‧공무수탁사인󰁿권리제한‧의무부과󰁽국회‧법원‧헌재‧선관위‧감사원사무형사‧행형‧보안처분/정보‧보안과징금,과태료부과및징수징‧소집,동원‧훈련방위산업,군사시설,군사기밀조세종목‧세율‧부과‧징수󰁿특정한행정목적실현󰁽일반사회목적(민‧상사)󰁿내‧외국(법)인,법인격없는사단‧재단󰁽중앙행정기관‧지자체‧소속공무원공무수탁사인‧소속임직원󰁿법령‧조례‧조례규칙‧고시등󰁽지침‧지시‧매뉴얼‧교육자료목적객체형식", "Ⅰ.2-1.": "2-1.행정규제의주체◇행정규제의주체에해당하는자ㅇ중앙행정기관및소속기관:｢정부조직법｣상의중앙행정기관,특별지방행정기관,소속기관,합의제행정기관등ㅇ지자체:지자체및소속기관ㅇ행정권한을위임․위탁받은법인․단체또는그기관이나개인:법령등또는조례․규칙에의하여행정권한을위임또는위탁받은법인․단체또는그기관이나개인행정기관이라함은법령등또는조례․규칙에따라행정권한을가지는기관과그권한을위임또는위탁받은법인․단체또는그기관이나개인을말함(기본법제2조제1항제4호)◇행정규제의주체에해당하지아니하는자ㅇ국회․법원․헌재․선관위및감사원(기본법적용제외)", "Ⅰ.2-2.": "2-2.행정규제의객체◇행정규제의객체에해당하는자ㅇ자연인(내․외국인)또는법인(내․외국법인):행정규제의대상은내국인에한정되는것이아니며행정규제의근거가되는법령등의규율을받는내․외국(법)인을포함ㅇ법인격없는사단또는재단등:행정규제로인해권리제한또는의무부과의대상이되는경우법인격유무에관계없이행정규제의객체가됨◇행정규제의객체에해당하지아니하는자ㅇ중앙행정기관및소속기관,지자체및소속기관,소속임직원등은행정규제대상인국민의범위에포함되지않음-중앙행정기관,지자체,소속임직원등을대상으로하는행정규제는행정내부규제로｢행정규제기본법｣의적용을받지않음-행정기관또는지자체등에대한권리제한․의무부과가국민의권리제한․의무부과를가져오는경우실질적으로규제를받는국민이행정규제의객체가됨ㅇ행정권한을위임․위탁받은법인․단체또는그기관이나개인은위임․위탁업무수행과관련하여행정행위의주체의지위에있으며,위임․위탁업무수행과직접관련된범위내에서법인․단체또는그기관이나개인은행정규제대상인국민의범위에포함되지않음-행정권한을위임․위탁받은법인․단체또는그기관이나개인의위임․위탁업무수행과직접관련된행정규제는행정내부규제로｢행정규제기본법｣의적용을받지않음", "Ⅰ.2-3.": "2-3.행정규제의목적◇행정규제의목적에해당하는경우ㅇ특정한행정목적을실현하기위하여국민의권리를제한하거나의무를부과하는사항<특정한행정목적(예시)>▴｢119구조ㆍ구급에관한법률｣:국민의생명·신체및재산을보호하며삶의질향상에이바지함을목적▴｢독점규제및공정거래에관한법률｣:창의적인기업활동을조장하고소비자를보호함과아울러국민경제의균형있는발전을도모함을목적▴｢방송법｣:시청자의권익보호와민주적여론형성및국민문화의향상을도모하고방송의발전과공공복리의증진에이바지함을목적▴｢국토의계획및이용에관한법률｣:공공복리를증진시키고국민의삶의질을향상시키는것을목적▴｢사회복지사업법｣:사회복지를필요로하는사람에대하여인간의존엄성과인간다운생활을할권리를보장하고사회복지의전문성을높이며,사회복지사업의공정·투명·적정을도모하고,사회복지의증진에이바지함을목적▴｢식품위생법｣:국민보건의증진에이바지함을목적◇행정규제의목적에해당하지않는경우ㅇ국민의권리제한․의무부과의경우에도특정한행정목적을실현하기위한것이아닌경우행정규제에해당하지않음ㅇ국민의일반적인민사,상사법률관계를규율하는민법,상법은행정규제에해당하지않음-개별행정법령에서규율하고있는민법또는상법과동등한정도의규정도행정규제에해당하지않음-특정행정목적을위해서민법또는상법보다강화된권리제한․의무부과를개별행정법령에서규율하고있는경우는행정규제에해당", "Ⅰ.2-4.": "2-4.행정규제의내용◇행정규제의내용에해당하는경우ㅇ국민의권리제한또는의무부과에관한사항ㅇ국민에게“부담적이냐또는수익적이냐”가아닌국민의“권리제한또는의무부과”여부가행정규제내용에관한판단기준임-다수국민에게이익이되는행정규제(환경․생명․안전관련규제)는규제의필요성․타당성이높으나,이로인해행정규제가아닌것으로판단해서는안됨ㅇ법령이“강행규정이냐임의규정이냐”에따라규제여부를판단하는것이아니라실질적인“권리제한․의무부과”여부로판단-임의규정인경우에도하위법령또는고시등의규정,혜택정도에따라사실상의무화되거나강제가되는경우는행정규제에해당-최초선택(가입등)은임의규정인경우에도선택이후에는권리제한․의무부과를받는경우별도의규제임-강행규정인경우에도하위법령또는고시등에서이의집행을위한구체적인규정이마련되어있지않고일반화된사회규범에대한선언적규정은규제에해당하지않음◇행정규제의내용에해당하지않는경우ㅇ국민의권리제한또는의무부과경우중｢행정규제기본법｣의적용을제외토록한사무-국회․법원․헌법재판소․선거관리위원회및감사원이행하는사무-범죄수사등형사관련사무,확정된형을집행하는행형및보안처분등에관한사무[예시]｢형법｣,｢형사소송법｣,｢행형법｣,｢보안관찰법｣등의법령과개별행정법내의행정형벌(행정질서벌은제외)규정-과징금,과태료의부과및징수에관한사항-｢국가정보원법｣에의한정보․보안업무에관한사항-｢병역법｣,｢통합방위법｣,｢예비군법｣,｢민방위기본법｣,｢비상대비자원관리법｣에의한징집․소집․동원․훈련과직접관련된사항*징집등과직접적인관련이없는‘병역의무자귀국보증제도’등은행정규제에해당-방위산업에관한특별조치,군사시설,군사기밀보호에관한사항-조세의종목,세율,부과및징수와직접관련된사항*조세의종목,징수등과직접적인관련이없는주류사업면허,업종에따른신용카드가맹점가입의무등은행정규제에해당", "Ⅰ.2-5.": "2-5.행정규제의형식◇행정규제의형식에해당하는경우ㅇ국민의권리를제한하거나,의무를부과하는행정규제는반드시법률에근거가있어야하며,아울러법률에직접규정하는것이원칙임-대통령령,총리령,부령,조례,조례규칙에서는법률또는상위법령이구체적으로범위를정하여위임한바에따라행정규제의세부적인내용을정할수있음-조례,조례규칙의경우도｢헌법｣제117조제1항에의거법령의범위내에서행정규제사항을정할수있으며｢행정규제기본법｣,｢지방자치법｣및개별법률에서구체적으로범위를정하여위임한바에따라행정규제의세부적인내용을규정[사례]지자체조례에서“사기기타부정한수단으로부담금을면한원인자에대해서징수를면한금액의3~5배이내의과태료를징수”토록한조례는｢도로법｣의위임근거가없는규제법정주의위반사례임→｢도로법｣의위임근거가없을뿐만아니라｢지방자치법｣제22조에서지자체가주민의권리제한또는의무부과에관한사항이나벌칙을정할때에는법률의위임이있어야한다는규정과동법제27조에서조례에위반한행위에대하여조례로써1천만원이하의과태료를정할수있다는규정을위반하는등규제법정주의위배[사례]지자체조례에서“가축분뇨수집운반업,가축분뇨처리업,가축분뇨시설관리업등의영업허가를받고자하는자의자격을관할구역내주소를둔자로제한”한것은상위법인｢가축분뇨의관리및이용에관한법률｣의위임범위를일탈한규제법정주의위반사례임→｢가축분뇨의관리및이용에관한법률｣제28조제1항내지제5항및동법시행령제19조에서‘가축분뇨수집운반업’의경우에만영업구역등을필요시시장․군수․구청장이제한할수있도록범위를정하여위임하고있음ㅇ‘고시등’에는원칙적으로행정규제를규정할수없으며,법령이전문적․기술적사항이나경미한사항으로서업무의성질상위임이불가피한사항에관하여구체적으로범위를정하여위임한경우규율가능ㅇ규제법정주의(기본법제4조)▴규제는법률에근거하여야하며,그내용은알기쉬운용어로구체적이고명확하게규정되어야한다.▴규제는법률에직접규정하되,규제의세부적인내용은법률또는상위법령이구체적으로범위를정하여위임한바에따라대통령령․총리령․부령또는조례․규칙으로정할수있다.다만,법령이전문적․기술적사항이나경미한사항으로서업무의성질상위임이불가피한사항에관하여구체적으로범위를정하여위임한경우에는‘고시등’으로정할수있다.▴행정기관은법률에근거하지아니한규제로국민의권리를제한하거나의무를부과할수없다.◇행정규제의형식에해당하지않는경우ㅇ지침,지시,교육자료등에서는행정규제를규정할수없으며해당규제의운영․집행절차,내용의명확화등에관한해석적사항만정할수있음", "Ⅱ.": "Ⅱ.행정행위유형별판단기준(행정규제기본법시행령제2조제1항각호의해석례)", "Ⅱ.1.": "1.허가․인가․특허․면허․승인․지정․인정․시험․검사․검정․확인․증명등일정한요건과기준을정하여놓고행정기관이국민으로부터신청을받아처리하는행정처분또는이와유사한사항", "Ⅱ.1-1.": "1-1.허가등의기준․요건․결격사유등은기본적으로행정규제임", "Ⅱ.1-1-1.": "1-1-1.허가등을면제해주면서면제기준을마련하는경우등과같이행정규제적용을면제․완화해주기위한기준․요건등도행정규제에해당1-1-1-a.면제․완화의기준․요건이허가등의기준․요건․결격사유에해당하지않는새로운것이거나특정지역에한하여당해규제를완화하는경우등권리제한․의무부과설정적내용인경우는행정규제임[사례]①육상에만허용하던주유취급소를수상에도설치할수있게하면서,그설치기준을규정하는경우②수도권에공장신․증설을금지하면서평택시에일부업종의공장신․증설을허용하는경우1-1-1-b.면제․완화의기준․조건이허가등의기준․요건․결격사유에해당하거나단순히시설의규모를면제․완화의기준으로삼는경우등은행정규제이나신설·강화되었다고볼수없어,심사대상미해당[사례]음식점등에서소규모로게임기를두고영업할경우에한하여게임업장등록을면제해주되그대수를5대이하로제한", "Ⅱ.1-2.": "1-2.“~의인가를받아협회․조합등을설립할수있다”와같이설립등에대해임의적으로규정한경우", "Ⅱ.1-2-1.": "1-2-1.인가를받지않고도｢민법｣또는｢공익법인의설립․운영에관현법률｣등에따라사단법인등의형태로협회설립이가능하고협회에특정한권한이부여되지않는경우는행정규제가아님", "Ⅱ.1-2-2.": "1-2-2.인가를받아설립된협회가사업자및일반국민을대상으로한특정권한을부여받는경우,인가의조건등은사실상허가조건으로봄이타당하며행정규제임[사례]피규제자전반에게직무교육을의무화하고인가를받아설립된협회에당해교육의실시권한을부여하는경우등", "Ⅱ.1-2-3.": "1-2-3.설립기준,정관의기재내용,사업범위등에대한법령및고시등의규정내용이민법․상법상의법인또는회사에대한규정내용과동일하거나완화된수준인경우는행정규제가아님1-2-3-a.설립기준,정관의기재내용,사업범위등에대한법령및고시등의규정내용이민법․상법상의규제내용보다강화된수준인경우는행정규제임", "Ⅱ.1-3.": "1-3.허가․등록등은행정규제이나,이에수반되는절차및서식등을필요최소한의사항으로요구한경우신설·강화규제가아닌바심사대상에미해당[사례]피규제자에게허가요건사항의증명을위한서류를요구하는경우,허가요건은행정규제이나허가요건을증명하는서류를제출토록하는것은기존요건의종된규제로신설·강화규제에미해당", "Ⅱ.1-3-1.": "1-3-1.자격증반납또는재교부,증명․감정․확인등과관련한증명서등의발급․재발급절차규정등은행정규제가아님[사례]기존등록증의반납,신청서작성,제출기한등", "Ⅱ.1-3-2.": "1-3-2.영업장변경또는사업양수에따른지위승계등으로인한변경신고등의경우,신고의무는행정규제이나수반되는절차․서식은필요최소한이라인정되는경우별도의신설·강화규제가아님", "Ⅱ.1-3-3.": "1-3-3.허가등요건과직접적관련성이없거나,새로운비용부담을초래하는서류의제출등을요구하는경우는새로운의무를부과하는것으로행정규제임", "Ⅱ.1-4.": "1-4.장려․육성을위한보조또는지원․공공부조등은기본적으로행정규제가아님", "Ⅱ.1-4-1.": "1-4-1.정부의정책적지원․육성차원에서보조금을지원하는경우,지원대상을선정하기위한기준설정등은행정규제가아님1-4-1-a.보조금지급목적과직접관련된특정행위를지급요건으로요구하는경우등은지원대상의선정을위한기준설정에해당하여행정규제가아님[사례]보조금의지급요건으로관련분야의자격증및인증의취득을요구하는경우등1-4-1-b.보조금지급목적과직접관련되지않은특정행위를지급요건으로요구하는경우는행정규제임", "Ⅱ.1-4-2.": "1-4-2.보조금지급목적과지급범위에부합하는지도․감독및자료제출규정등과지원중단,환수조치등은행정규제가아님.[사례]보조금사용내역서제출의무부과등1-4-2-a.보조금의지급목적과지급범위를벗어나는지도․감독및지원중단,환수조치등은행정규제임[사례]부정수급시지원금의3배에해당하는금액을환수하게하거나,보조금을지원받은기관의임원선임시행정기관의승인을받게하는경우등", "Ⅱ.1-5.": "1-5.각종인증및검사등에관한규정", "Ⅱ.1-5-1.": "1-5-1.인증등은정부조달의대상․정부지원의대상․시장에서의인지도와우월적지위확보등과관련,기업이사실상의무적으로이행하게되므로행정규제임", "Ⅱ.1-5-2.": "1-5-2.인증등의구체적인시험․실험방법및검사기준등은행정규제임[사례]해양오염방지설비형식승인을위한성능시험및검정기준", "Ⅱ.1-5-3.": "1-5-3.다른허가또는인증을취득하는경우특정인증을받은것으로의제하는규정은행정규제가아님[사례]해외인증취득시국내인증취득으로의제하는규정등", "Ⅱ.2.": "2.허가취소․영업정지․등록말소․시정명령․확인․조사․단속․과태료부과․과징금부과등행정의무의이행을확보하기위하여행정기관이행하는행정처분또는감독에관한사항", "Ⅱ.2-1.": "2-1.허가․특허등의취소및취소기준은기본적으로행정규제임", "Ⅱ.2-2.": "2-2.영업정지․등록취소․과태료․과징금등의경우,법률에서위반행위유형과제재한도를규정하고하위법령에서제재기준을구체화하는경우,법률및하위법령이모두행정규제임[사례]법률에서과징금한도금액을정하고,시행령에서위법행위의종류별로구체적부과금액을정하는경우", "Ⅱ.2-3.": "2-3.행정지도(경고,권고,권장등)는실질적인강제성이있는지를기준으로판단", "Ⅱ.2-3-1.": "2-3-1.불응시제재가수반되는등이행을강제하거나사실상강제력이인정되는경우는행정규제임[사례]권고등에따르지않는경우제재처분이주어지거나,권고미이행등을사유로타처분이내려지는경우등", "Ⅱ.2-3-2.": "2-3-2.기술․지식의제공이나지도및조언의성격을가지는행정지도로상대방의자율적의사에의한선택이가능하다고인정되는경우는행정규제가아님", "Ⅱ.2-4.": "2-4.조사및확인,점검,단속등", "Ⅱ.2-4-1.": "2-4-1.단속․점검등의주체가행정기관이고단속․점검이국민의권리제한․의무부과와무관한경우점검등의기준․횟수설정은행정규제가아님[사례]급경사지의안전점검을위한계측횟수규정등", "Ⅱ.2-4-2.": "2-4-2.단속․점검등으로인하여대상자의권리제한․의무부과가발생하거나다른규제에연계되어권리제한․의무부과가발생하는경우단속․점검의횟수및등급분류등은행정규제임[사례]현장점검의실시로인해당해영업장의휴업이불가피한경우와,점검결과에따라정밀조사가진행되거나영업장통제등이행해지는경우등", "Ⅱ.2-4-3.": "2-4-3.행정조사등을위한사인토지출입의경우,권리제한․의무부과로보기어려운경우는행정규제가아님[사례]자연환경조사,습지조사,전기통신시설설치등을위한불가피하고경미한타인토지일시출입규정등", "Ⅱ.2-4-4.": "2-4-4.행정조사등을이유로영업장․사유지등에출입시실력행사규정을두거나,소유․점유자의동의없이장애물을제거하는등재산권침해를발생시키는경우는행정규제임[사례]기간통신사업자의식물등제거요구,습지보전․도서생태보전을위한임목등의제거규정등", "Ⅱ.2-5.": "2-5.공용수용은국민의재산을공익상의필요를이유로강제취득하는것인바,공용수용의대상을규정하는것은기본적으로행정규제임", "Ⅱ.2-5-1.": "2-5-1.토지등의수용․사용에관한일반법인｢공익사업을위한토지등의취득및보상에관한법률｣과동일한수준의절차규정등은행정규제이나규제심사대상은아님", "Ⅱ.3.": "3.고용의무․신고의무․등록의무․보고의무․공급의무․출자금지․명의대여금지,기타영업등과관련하여일정한작위또는부작위의무를부과하는사항", "Ⅱ.3-1.": "3-1.계획수립및정보망구축등을위한자료제출요청과관련,“특별한사유가없는한이에따라야한다”는규정외에불응시과태료부과등이행강제규정이없는경우", "Ⅱ.3-1-1.": "3-1-1.당해자료가행정제재의근거로사용되지않는등실질적강제성이없다고판단되는경우는행정규제가아님[사례]연간기본계획수립을위한정기적자료제출등", "Ⅱ.3-1-2.": "3-1-2.당해자료제출이행정제재․감독․실태조사등과연계되어실질적강제성이있다고판단되는경우는행정규제임[사례]｢응급의료에관한법률｣제22조의2:기금관리기관의장은의료기관등에게미수금심사,대지급금구상및결손처분등을위하여필요한자료의제공을요청할수있다.", "Ⅱ.3-1-3.": "3-1-3.자료제출이행정규제인경우제출형태․제출방법․제출기간에대한규정은신설·강화규제가아니나,자료제출형태․제출방법․제출기간등을지나치게제한하는경우는규제심사대상임", "Ⅱ.3-2.": "3-2.사용료(usercharges)와관련된규정", "Ⅱ.3-2-1.": "3-2-1.일반적으로국가․지자체가영조물․재산등의사용대가로부과하는사용료의경우는행정규제가아님[사례]공원․유원지입장료,박물관관람료,하천점․사용료등", "Ⅱ.3-2-2.": "3-2-2.국가․지자체의영조물․재산등의관람․견학등에대한기준․절차규정등은행정규제가아님[사례]박물관․수목원․숭례문등의관람규정", "Ⅱ.3-2-3.": "3-2-3.사용승인후민법․상법과동일한수준이아닌,특정행정목적을위한별도의의무를부과하는행위는행정규제임[사례]공원내매점부지를임대하였으나공공필요시점포를30일이내에비워야한다는규정등", "Ⅱ.3-2-4.": "3-2-4.국가․지자체의영조물․재산을민간에위탁하여관리하도록하면서사용료부과수준의결정에개입하는규정은행정규제임[사례]BTO(Build-Transfer-Operate)방식으로건설된사회간접자본의사용료결정에정부가개입하는행위등", "Ⅱ.3-2-5.": "3-2-5.사용료의납부형태․납부방법․납부기간에대한규정은원칙적으로행정규제가아니나,납부형태․납부방법․납부기간등을지나치게제한하는경우는행정규제임", "Ⅱ.3-3.": "3-3.수수료(fee)와관련된규정", "Ⅱ.3-3-1.": "3-3-1.원칙적으로수익자부담원칙에의해부과되는수수료의부과및요율은행정규제가아님[사례]농․축산물등급판정수수료등3-3-1.수수료의원인이되는검사․시험등이의무적인경우라도,수수료수준이검사․시험등에소요되는실비수준이하인경우,당해수수료규정은주된검사및시험의종된규제로신설·강화규제가아님[사례]검사․실험등을의무화하는규정이행정규제이며,이에대한실비수준의수수료규정은행정규제가아님", "Ⅱ.3-3-3.": "3-3-3.수입증지등특정한형태로수수료를납부하도록하면서,수입증지판매자를지정․제한하거나판매장소등을제한하는규정은별도의행정규제임", "Ⅱ.3-3-4.": "3-3-4.수수료의납부형태․납부방법․납부기간에대한규정은원칙적으로행정규제가아니나,납부형태․납부방법․납부기간등을지나치게제한하는규정은행정규제임", "Ⅱ.3-4.": "3-4.부담․부담금․분담금관련규정", "Ⅱ.3-4-1.": "3-4-1.특정행정목적의소요경비등에충당하기위해,일반국민이아닌특별한이해관계를가진자에대해부과하는경우의부담금또는분담금규정은일반적으로행정규제임[사례]개발부담금,농지전용부담금등", "Ⅱ.3-4-2.": "3-4-2.국가․지자체의영조물․재산등의파손등으로인한손해를실비범위내에서부담하도록하는규정은행정규제가아님[사례]교통시설의파손에따른원상회복을위한부담금부과등", "Ⅱ.3-4-3.": "3-4-3.부담금의납부형태․납부방법․납부기간에대한규정은원칙적으로행정규제가아니나,납부형태․납부방법․납부기간등을지나치게제한하는규정은행정규제임", "Ⅱ.3-5.": "3-5.공법상계약의형식을취하는규정", "Ⅱ.3-5-1.": "3-5-1.행정기관이우월적인지위를가지지않고,사경제주체의지위에서사법상계약과동등한수준의규정은행정규제가아님[사례]｢국가를당사자로하는계약에관한법률｣에따른일반적계약등", "Ⅱ.3-5-2.": "3-5-2.계약상대방인국민에게｢민법｣․｢상법｣에서정하는내용보다과도한내용(일방적계약해제시의수인의무,사정변경시의신고의무등)의권리제한․의무부과규정은행정규제임", "Ⅱ.3-6.": "3-6.손실보상․국가배상", "Ⅱ.3-6-1.": "3-6-1.손실보상․국가배상은권리침해․의무부과그자체가아니며,권리침해․의무부과에대한사후구제수단에해당하므로원칙적으로행정규제가아님", "Ⅱ.3-6-2.": "3-6-2.보상․배상절차에있어서｢민법｣이나｢국가배상법｣등의일반법에비해과다한권리제한․의무부과규정은행정규제이며,[사례]민법보다단축된청구소멸시효,손실보상금에대한양도및압류금지규정등", "Ⅱ.3-6-3.": "3-6-3.국가가아닌자의보상․배상에국가가개입하여승인․보고․통제등을행하는경우는행정규제임[사례]원자력사업자의손해배상시당해배상내용을국가에보고하도록하는규정등", "Ⅱ.3-7.": "3-7.저작권․실용신안권등", "Ⅱ.3-7-1.": "3-7-1.저작권등은기본적으로개인의재산권인바그자체는행정규제가아님", "Ⅱ.3-7-2.": "3-7-2.학교교육및재판등의목적으로저작권자의허락없이복제․게재등을허용하여저작권을제약하는규정은행정규제임[사례]학교수업에저작물사용시문체부장관이정하여고시하는사용료를수인하도록하는규정등", "Ⅱ.3-8.": "3-8.기부금품모집․행사후원등", "Ⅱ.3-8-1.": "3-8-1.사회단체및개인의기부금품모집에대한기준을설정하고,신청을받아예외적으로허용하는규정은행정규제임", "Ⅱ.3-8-2.": "3-8-2.사적행사에대한행정기관의후원승인은,후원과무관하게행사를개최할수있다는점이인정될경우행정규제가아님3-8-2-a.행사를후원․승인한후행사와관련된의무를부과하는규정은별도의행정규제임[사례]행사결과의보고,결산내역서제출등", "Ⅱ.4.": "4.기타국민의권리를제한하거나의무를부과하는행정행위(사실행위포함)에관한사항", "Ⅱ.4-1.": "4-1.형식적행정행위", "Ⅱ.4-1-1.": "4-1-1.공권력행사의실질을가지지않으면서,법률관계의처리를위해형식적으로만행정행위의형식을취하는경우는행정규제가아님[사례]생활보호대상자결정,보훈대상결정,국가유공자결정규정등", "Ⅱ.4-2.": "4-2.각종행정계획의경우,당해행정계획자체가국민의권리제한및의무부과를초래하는지를기준으로판단", "Ⅱ.4-2-1.": "4-2-1.행정계획이국민의재산권행사에영향을미치나,구체성이없고구속적행정행위가별도로이루어지는경우는원칙적으로행정규제가아님", "Ⅱ.4-2-2.": "4-2-2.여타의행정행위없이행정계획자체가직접적․구체적으로국민의권리제한․의무부과와연계되는경우는행정규제임[사례]도시관리계획등｢행정소송법｣상의처분성이인정되는경우", "Ⅱ.4-3.": "4-3.상위법령에따른규제대상선정고시․공고", "Ⅱ.4-3-1.": "4-3-1.상위법령에서구체적인대상선정기준이제시된상태로,당해기준에해당되는지여부에대한사실판단의결과인고시의경우,상위법령의기준이행정규제이며,고시자체는행정규제가아님[사례]유독물‧관찰물고시,주정차금지구역지정고시등", "Ⅱ.4-3-2.": "4-3-2.상위법령에서구체적인대상선정기준을마련하지않은상태에서사실상고시등에서규제대상을선정하는경우는행정규제임[사례]한약재수급조절대상품목고시,국외반출승인대상생물고시등", "Ⅱ.4-4.": "4-4.정부시행보장제도(건강․고용․산재보험․국민연금)", "Ⅱ.4-4-1.": "4-4-1.사회보험등의강제가입규정이나보험가입자의권리를제한하는규정은행정규제임[사례]보험가입대상,자격취득‧상실시기,수급권의박탈‧정지‧소멸‧양도금지규정,보험료징수의우선순위를국세․지방세다음으로정하는규정등은행정규제임", "Ⅱ.4-4-2.": "4-4-2.권리제한및의무부과의성격이없고,보험제도의운영을위한기술적규정은행정규제가아님[사례]사망의추정,가입기간계산,지급기간및시기,미납금공제지급,반납금납부,국민연금지급연령조정기준,요양금의일시보상,분할보상,고용보험및산재보상보험기준임금산정,보험의제가입등", "Ⅱ.4-4-3.": "4-4-3.보험요율,연금납부액의결정및그산정방법에관한규정은행정규제가아님", "Ⅱ.4-5.": "4-5.“~할수있다,~권고할수있다”등임의적규정및사회규범적규정", "Ⅱ.4-5-1.": "4-5-1.집행을위한하위법령등이없고,불응시제재규정없이단순히선언적으로규정한경우는행정규제가아님[사례]“~~하도록노력하여야한다”와같은규정", "Ⅱ.4-5-2.": "4-5-2.일반적사회규범에속하는규정이라도,이의준수를위해비용등실질적부담이요구되거나,임의적규정이라도사실상강제력이있는경우는행정규제임[사례]①사회규범적규정이나규제비용발생:장애인통행시설설치등②사실상강제력있는임의규정:화학물질제조자에게물질안전보건자료및관련자료를요청할수있도록한규정", "Ⅱ.4-6.": "4-6.정부기능을위임․위탁하는기관등에대한규정", "Ⅱ.4-6-1.": "4-6-1.위임․위탁받은기관은위임․위탁업무범위내에서행정기관의지위를가지는바,동기관의선정기준은행정객체의권리를제한하거나의무를부과한다고볼수없어행정규제가아님[사례]위임·위탁기관의선정기준으로자본금및인력기준등을요구하는경우", "Ⅱ.4-6-2.": "4-6-2.위임․위탁업무집행과직접관련된지도․감독규정은원칙적으로행정내부규제로행정규제가아님[사례]업무경과보고의무부과및현장점검등", "Ⅱ.4-6-3.": "4-6-3.위임․위탁업무와직접적연관이없거나,과도하게포괄적인지도․감독규정은행정규제임[사례]기관장임면,포괄적업무현황보고,자체업무에대한통제규정등", "Ⅱ.4-6-4.": "4-6-4.공적업무수행자에대한비밀유지의무의부과는행정내부규제로행정규제가아님", "Ⅱ.4-7.": "4-7.정부출자기관․공공기관에관한규정", "Ⅱ.4-7-1.": "4-7-1.기획재정부에서지정․공시하는공공기관에대한감독사항및투자비율에따라소유주의입장에서행하는감독사항은행정규제가아님[사례]출자범위내에서행하는일반적지도․감독,예산승인,업무보고,임원선임규정등", "Ⅱ.4-7-2.": "4-7-2.출자범위에비해,해당기관의자율성을과도하게침해하는지도․감독규정은행정규제임", "Ⅱ.4-7-3.": "4-7-3.무자본특수법인으로대부분의재산을국가로부터무상사용,관리하는경우,이에대한지도․감독은행정규제가아님[사례]한국환경자원공사,환경관리공단에대한지도․감독규정등", "Ⅱ.4-8.": "4-8.정부가민간에대해행하는경영․서비스평가*등*평가:합격/불합격을가르지않고,여러항목에대한종합적사실상태를적시한다는점에서인증과구분", "Ⅱ.4-8-1.": "4-8-1.평가대상의선정이행정기관에의해이루어지는등,평가를수인해야할강제성이인정되는경우는평가결과에따른지원이행해지더라도행정규제임[사례]대중교통운영자에대한경영및서비스평가:평가를위한자료제출을의무화하는등평가대상선정이행정기관에의해이루어짐", "Ⅱ.4-8-2.": "4-8-2.평가가평가대상자의신청에의해이루어지는등,당해평가를수인해야할강제성이인정되지않는경우는행정규제가아님", "Ⅱ.4-9.": "4-9.기타", "Ⅱ.4-9-1.": "4-9-1.각종자격․시험의제한요건설정은행정규제이나,시험과목의결정및배점등은행정규제가아님", "Ⅱ.4-9-2.": "4-9-2.명의대여금지,등록증대여금지,허위표시사용금지,유사명칭사용금지,민간기관임직원의겸직금지등의규정은행정규제임", "Ⅱ.4-9-3.": "4-9-3.기준․표준등은결과적으로국민의권리제한․의무부과의성격을가지는경우에한하여행정규제임[사례]학교용지등의공급가격기준", "Ⅱ.4-9-4.": "4-9-4.매뉴얼,해설서,수행지침서등은그내용중준수의강제성이있는경우에한하여행정규제임[사례]무선통신매뉴얼,항행안전감독관업무매뉴얼"};
  function criteriaTitle(section){
    let key=String(section||'').trim().replace(/\s+/g,'');
    if(key&&!key.endsWith('.'))key+='.';
    while(key){
      if(CRITERIA_TITLES[key])return CRITERIA_TITLES[key];
      const up=key.replace(/-\d+\.$/,'.'), next=up!==key?up:key.replace(/\d+\.$/,'');
      if(next===key)return '';
      key=next;
      if(/^[ⅠⅡⅢⅣⅤⅥ]\.$/.test(key))return CRITERIA_TITLES[key]||'';
    }
    return '';
  }
  /* 근거 in one line each (판단기준 Ⅰ.1. 제목 / 법령 이름 조문); the full quotes stay in 근거 자세히 보기. */
  function basisSection(c){
      let sec=String(c.section||'').trim().replace(/\s+/g,'');
      if(sec&&!/^[ⅠⅡⅢⅣⅤⅥ]/.test(sec)){
        // older results stored "2-4." without the chapter: use the one heading it can be
        const tail='.'+(sec.endsWith('.')?sec:sec+'.'), hits=Object.keys(CRITERIA_TITLES).filter(k=>k.endsWith(tail));
        const probe=plainNames(c.quote||'').replace(/\s+/g,'').slice(0,16);
        const found=hits.length===1?hits:hits.filter(k=>probe&&(CRITERIA_BODIES[k]||'').includes(probe));
        if(found.length===1)sec=found[0];
      }
      return sec;
  }
  /* 근거 line of the conclusion card: section numbers only (판단기준 Ⅰ.1., 법령 ○○법 제10조). */
  function basisRefsHtml(r){
    const out=[], seen=new Set();
    for(const c of array(r.criteria_citations)){
      const sec=basisSection(c);if(!sec||seen.has('c'+sec))continue;seen.add('c'+sec);
      out.push('<span class="basis-ref"><span class="basis-tag">판단기준</span>'+esc(sec)+'</span>');
    }
    for(const c of array(r.law_citations)){
      const src=array(r.law_sources).find(x=>x.record_id===c.record_id);if(!src)continue;
      const key='l'+src.law_name+src.article;if(seen.has(key))continue;seen.add(key);
      out.push('<span class="basis-ref"><span class="basis-tag law">법령</span>'+esc((src.law_name||'')+' '+(src.article||''))+'</span>');
    }
    return out.join('');
  }
  function basisListHtml(r){
    const items=[], seen=new Set();
    for(const c of array(r.criteria_citations)){
      const sec=basisSection(c);
      if(!sec||seen.has('c'+sec))continue;seen.add('c'+sec);
      const title=criteriaTitle(sec), quote=plainNames(c.quote||''), same=title&&quote.replace(/\s+/g,'').startsWith(title.replace(/…$/,'').replace(/\s+/g,'').slice(0,12));
      items.push('<li><span class="basis-tag">판단기준</span><b>'+esc(sec)+'</b> '+esc(title)+
        (quote&&!same?' <span class="basis-quote">“'+esc(clip(quote,38))+'”</span>':'')+'</li>');
    }
    for(const c of array(r.law_citations)){
      const src=array(r.law_sources).find(x=>x.record_id===c.record_id);if(!src)continue;
      const key='l'+src.law_name+src.article;if(seen.has(key))continue;seen.add(key);
      items.push('<li><span class="basis-tag law">법령</span><b>'+esc(src.law_name||'')+' '+esc(src.article||'')+'</b>'+
        (c.quote?' <span class="basis-quote">“'+esc(clip(plainNames(c.quote),38))+'”</span>':'')+'</li>');
    }
    if(!items.length)return '';
    return '<div class="answer-basis-list"><span class="answer-basis-label">근거</span><ul>'+items.join('')+'</ul>'+
      '<p class="basis-more">인용 문장과 적용 이유는 아래 ‘근거 자세히 보기’에서 볼 수 있습니다.</p></div>';
  }
  /* 규제확률 5%~70%: the classifier is not reliable enough here and the AI reviewer decides -> a person should check. */
  function midBand(r,n){
    const c=n&&n.classifier;if(!c||c.status!=='scored')return null;
    const p=Number(c.probability), t=c.thresholds||{}, low=t.low==null?0.05:t.low, high=t.high==null?0.7:t.high;
    const alone=n.input_mode==='regulation_only'||n.input_mode==='proposed_only';
    if(!alone&&!['new','strengthened','uncertain'].includes(r.change_type))return null;
    return p>=low&&p<high?{low:Math.round(low*100)+'%',high:Math.round(high*100)+'%'}:null;
  }
  function answersHtml(r,n,summary){
    const c=n&&n.classifier, scored=!!c&&c.status==='scored';
    const names={yes:'행정규제 해당',no:'행정규제 미해당',uncertain:'판단 보류'};
    const final=r.is_administrative_regulation, answer=(c&&c.reviewer_answer)||final, real=reviewOutcome(r);
    const percent=v=>{const x=Math.round(Number(v)*1000)/10;return (x>0&&x<10&&x!==Math.round(x)?x.toFixed(1):String(Math.round(x)))+'%';};
    const tail=w=>{const k=(String(w).charCodeAt(String(w).length-1)-0xAC00)%28;return k>0;};
    const ro=w=>w+(tail(w)&&(String(w).charCodeAt(String(w).length-1)-0xAC00)%28!==8?'으로':'로');
    const verdictTag=a=>'<strong class="answer-verdict answer-'+(a==='yes'||a==='no'?a:'uncertain')+'">'+esc(names[a]||'판단 보류')+'</strong>';
    const typeHtml=(id,label,why)=>id&&label?'<div class="answer-type"><span class="answer-type-tag">비대상 유형 '+esc(id)+'</span><strong>'+esc(plainNames(label))+'</strong>'+
        (why?'<span class="answer-type-why">'+esc(plainNames(why))+'</span>':'')+'</div>':
      '<div class="answer-type"><span class="answer-type-tag">비대상 유형</span><span class="answer-type-why">국조실 판단사례 31개 유형 중 해당 유형 없음</span></div>';
    const section=text=>text?'<div class="answer-section"><span class="answer-basis-label">근거</span>판단기준서 '+esc(plainNames(text))+'</div>':'';
    const card=(title,a,body,chosen)=>'<section class="answer-card'+(chosen?' answer-chosen':'')+'"><h5>'+esc(title)+(chosen?'<span class="answer-pick">AI 심사관의 판단</span>':'')+'</h5>'+
      '<div class="answer-main">'+verdictTag(a)+'</div>'+body+'</section>';
    const reasonHtml=(text,label)=>text?'<div class="answer-reason">'+(label?'<span class="answer-basis-label">'+esc(label)+'</span> ':'')+esc(plainNames(text))+'</div>':'';
    const finalType=()=>final==='no'?typeHtml(n.non_target_type,n.non_target_type_label,n.non_target_type_reason):
      final!=='yes'&&answer==='no'&&c?typeHtml(c.reviewer_non_target_type,c.reviewer_non_target_type_label,c.reviewer_non_target_type_reason):'';
    const mid=midBand(r,n), midNote=mid?'<p class="answer-mid-flag"><em class="conclusion-mid">사람 판단 필요</em></p>':'';
    const single=(note)=>midNote+'<div class="answer-pair answer-single">'+card('판단',final,
      reasonHtml(summary.regulation,scored&&c.applied&&!c.agreed||scored&&(c.review_needed||c.conflict_hold)?'AI 심사관 의견('+(names[answer]||'판단 보류')+')':'')+finalType()+basisListHtml(r),false)+'</div>';
    if(!scored)return (c&&c.note?'<div class="answer-head"><div class="answer-why"><b>분류모델</b>'+esc(c.note)+'</div></div>':'')+single();
    const t=c.thresholds||{}, low=percent(t.low==null?0.05:t.low), high=percent(t.high==null?0.7:t.high);
    const head=()=>'';
    const oldHead=(title,why,split)=>'<div class="answer-head'+(split?' answer-head-split':'')+'"><div class="answer-prob-box"><span class="answer-prob-label">규제확률</span>'+
      '<mark class="answer-prob answer-prob-'+esc(c.zone||'mid')+'">'+esc(percent(c.probability))+'</mark></div><div class="answer-why"><b>'+esc(title)+'</b>'+esc(why)+'</div></div>';
    const alone=n.input_mode==='regulation_only'||n.input_mode==='proposed_only';
    const depends=alone||['new','strengthened','uncertain'].includes(r.change_type);
    const band='규제확률이 '+low+'~'+high+' 사이라 분류모델만으로는 규제 여부를 확정하지 않습니다. ';
    if(!depends&&c.zone!=='low'){
      const kind=['relaxed','abolished'].includes(r.change_type)?'폐지·완화':'실질 변경 없음';
      return head('답이 하나인 이유','이번 개정은 '+kind+(tail(kind)?'이라서':'라서')+' 조문이 규제인지와 관계없이 '+real.title+'입니다. 규제 여부는 AI 심사관의 판단만 표시합니다.',false)+single();
    }
    const sides=c.both_sides;
    if(c.zone==='mid'&&sides&&sides.non_regulation&&sides.regulation){
      const non=sides.non_regulation, reg=sides.regulation;
      let end;
      if(c.review_needed)end='두 판단만으로는 확정할 수 없어 최종 결과를 검토 필요로 표시했습니다.';
      else if(alone)end='AI 심사관도 '+(names[final]||'판단 보류')+'으로 보아 최종 결과를 '+ro(real.title)+' 정했습니다.';
      else if(real.key==='uncertain')end='변경 방향 등 다른 사항도 확정되지 않아 최종 결과는 판단 보류입니다.';
      else end='신설·강화 개정이라 규제로 보면 규제심사 대상, 비규제로 보면 비대상입니다. 최종 결과('+real.title+')는 AI 심사관의 판단을 따랐으며, 담당자 확인을 권합니다.';
      return midNote+head('답이 두 개인 이유',band+'그래서 비규제로 보는 판단과 규제로 보는 판단을 함께 보여 드립니다. '+end,true)+
        '<div class="answer-pair">'+
        card('비규제로 보는 판단','no',reasonHtml(non.reason)+section(non.section)+typeHtml(non.non_target_type,non.non_target_type_label,non.non_target_type_reason),answer==='no')+
        card('규제로 보는 판단','yes',reasonHtml(reg.reason)+section(reg.section),answer==='yes')+'</div>'+basisListHtml(r);
    }
    let why;
    if(c.conflict_hold)why='분류모델은 규제가 아닐 가능성이 높다고 보았지만 AI 심사관은 신설·강화된 규제로 판단했습니다. 두 판단이 달라 판단 보류로 넘겼습니다.';
    else if(c.applied&&c.agreed)why='규제확률이 '+(c.zone==='high'?high+' 이상':c.zone==='low'?low+' 미만':'낮')+'이고 AI 심사관의 판단도 같아 '+(names[c.final_answer]||'')+'으로 확정했습니다.';
    else if(c.applied)why='규제확률이 '+(c.zone==='high'?high+' 이상':low+' 미만')+'이어서 '+(names[c.final_answer]||'')+'으로 확정했습니다. AI 심사관은 '+ro(names[answer]||'판단 보류')+' 보았으므로 담당자 확인을 권합니다.';
    else if(c.zone==='high')why='규제확률은 조문 전체에 대한 값이라, 신설·강화된 내용이 규제인지는 AI 심사관의 판단을 따랐습니다.';
    else why=band+'이 결과는 양쪽 근거를 함께 쓰기 전 방식으로 검토되어 AI 심사관의 판단만 있습니다. 다시 검토하면 비규제로 보는 판단과 규제로 보는 판단이 함께 나옵니다.';
    return head('답이 하나인 이유',why,c.conflict_hold||c.applied&&!c.agreed)+single();
  }
  const KIND_LABELS={modified:'수정',added:'추가',deleted:'삭제',merged:'통합',split:'분리',moved:'이동'};
  function compactSummary(r,n,e){
    const stripTag=text=>String(text||'').replace(/^\s*\[[^\]]*\]\s*/,'');
    if(e)return {change:firstSentences(e.change_facts,2),regulation:firstSentences(e.reason,2),changes:[]};
    const changeText=n.change_analysis?.change_reason||n.change_analysis?.reason||
      stripTag(r.change_reason||r.change_summary).split('\n').filter(l=>!/^\s*-\s/.test(l)&&!/^판단 보류 사유:/.test(l)).join(' ');
    /* The classifier line has its own row (분류모델); the reason row shows the reviewer's reason only. */
    const regulationText=String(n.regulation_review?.regulation_reason||stripTag(r.regulation_reason||r.reason)).split('\n')
      .filter(l=>!/^\s*\[분류모델\]/.test(l)).join(' ').replace(/^\s*AI 심사관 의견:\s*/,'');
    let list=array(n.change_report?.changes).map(c=>{
      const before=clip(plainNames(c.before),30), after=clip(plainNames(c.after),40);
      const text=c.kind==='added'||!before?'「'+after+'」':c.kind==='deleted'||!after?'「'+before+'」':'「'+before+'」 → 「'+after+'」';
      const where=clip(plainNames(c.location),24);
      return {kind:KIND_LABELS[c.kind]||'변경',text:(where?where+': ':'')+text};
    });
    if(!list.length)list=String(r.change_reason||'').split('\n').filter(l=>/^\s*-\s/.test(l)&&!/\[문서 맥락\]/.test(l))
      .map(l=>{const m=l.replace(/^\s*-\s*/,'').match(/^\[([^\]]+)\]\s*(.*)$/);return m?{kind:m[1],text:clip(plainNames(m[2].replace(/\s·\s.*$/,'')),80)}:{kind:'변경',text:clip(plainNames(l.replace(/^\s*-\s*/,'')),80)};});
    return {change:firstSentences(changeText,2),regulation:firstSentences(regulationText,2),changes:list};
  }

  /* Results tab (2026-11-18): only the final conclusion is shown; the reasons, the decision path and the original
     texts are folded and open on request. Which folds are open is kept while moving between articles. */
  function fold(key,title,hint,body){
    return '<details class="result-fold" data-fold="'+key+'"'+(openFolds.has(key)?' open':'')+'><summary><span class="fold-title">'+title+'</span><span class="fold-hint">'+hint+'</span></summary><div class="fold-body">'+body+'</div></details>';
  }
  function conclusionHtml(r,row,failed){
    const o=reviewOutcome(failed?{model:'not_connected'}:r), n=r.norm_analysis||{};
    const e=row?.status==='complete'?row.explanation:null;
    const basis=r.assessment_basis==='proposed_regulatory_relationship'||n.affair_analysis?.assessment_basis==='proposed_regulatory_relationship';
    let why=failed?decisionReason(r):compactSummary(r,n,e).regulation;
    why=clip(String(why||'').replace(/\s+/g,' ').trim(),160);
    const c=n.classifier||{}, p=Number(c.probability);
    const label=t=>'<dt><span class="cl-label">'+[...t.replace(/\s/g,'')].map(ch=>'<i>'+esc(ch)+'</i>').join('')+'</span></dt>';
    const human=!failed&&midBand(r,n)?' <em class="conclusion-mid">사람 판단 필요</em>':'';
    const refs=failed?'':basisRefsHtml(r);
    const icon={target:'✓',['non-target']:'−',uncertain:'?'}[o.key]||'?';
    return '<section class="conclusion-card conclusion-'+esc(o.key)+'" data-result-field="outcome" aria-label="최종 결론">'+
      '<span class="conclusion-icon" aria-hidden="true">'+icon+'</span><dl class="conclusion-main conclusion-lines">'+
      label('최종 결론')+'<dd><strong class="conclusion-title">'+esc(o.title)+'</strong>'+(o.detail?' <span class="conclusion-detail">('+esc(o.detail)+')</span>':'')+human+
      (!failed&&!basis?' <span class="muted">이전 기준 · 재검토 필요</span>':'')+'</dd>'+
      (why?label('이유')+'<dd class="conclusion-why">'+esc(why)+'</dd>':'')+(refs?label('근거')+'<dd class="conclusion-refs">'+refs+'</dd>':'')+'</dl><div class="conclusion-tail">'+
      (o.key==='uncertain'&&!failed?'<p class="conclusion-next">담당자가 확인할 점은 아래 ‘판단 이유’에서 볼 수 있습니다.</p>':'')+
      '</div></section>';
  }
  function render({review:r,synthesisRow:row,articleName}) {
    const failed=r.model==='not_connected', source=originals(r,row), n=r.norm_analysis||{};
    const texts='<div class="five-field-result result-sources">'+
      '<section class="result-field source-field" data-result-field="old"><h4>현행 원문</h4><pre>'+source.old+'</pre></section>'+
      '<section class="result-field source-field proposed-field" data-result-field="new"><h4>개정안 원문</h4><pre>'+source.next+'</pre>'+
      '<p class="highlight-key"><span>파랑: 원본 한글 파일에서 파란색으로 표시된 구간</span>'+(source.restored?' · 줄표·(현행과 같음)은 현행 문구로 채워 표시'+(source.uncertain?' · 〔새 문구 위치 확인 필요〕 줄은 원문 표기 그대로':''):(source.inherited?' · 줄표는 원문 그대로 표시':''))+'</p>'+
      (source.written?'<div class="written-proposed"><p class="written-title">한글 파일 표기 그대로</p><pre>'+source.written+'</pre></div>':'')+'</section></div>';
    const provision=n.input_mode==='regulation_only';
    return '<h3 class="decision-title">'+esc(articleName||r.article_id)+'</h3>'+texts+conclusionHtml(r,row,failed)+
      '<div class="result-folds">'+
      fold('reason','판단 이유','AI 심사관 판단, 근거 문장','<div class="five-field-result fold-judgment"><div id="judgment-result" tabindex="-1" class="judgment-field" data-result-field="judgment">'+judgment(r,row,{noPath:true})+'</div></div>')+
      
      '</div>';
  }
  return {render,highlight,evidence,originals,captionOnly,visibleIndices,displayReview,reviewAmendments};
})();

const openFolds=new Set();
$('article-detail').addEventListener('toggle',event=>{
  const box=event.target;if(!box.matches||!box.matches('details.result-fold'))return;
  if(box.open)openFolds.add(box.dataset.fold);else openFolds.delete(box.dataset.fold);
  if(box.open&&box.dataset.fold==='path')box.querySelector('[data-dp-replay]')?.click();
},true);
function renderArticle(){
  const visible=ResultView.visibleIndices(current);
  if(!visible.includes(selected))selected=visible.find(i=>i>=selected)??visible[0];
  if(selected===undefined){$('article-detail').textContent='별표 제목만 있고 비교할 하위 조문 본문이 없습니다.';return;}
  const r=ResultView.displayReview(current,selected);
  const row=currentSynthesis?.rows.find(row=>row.run_id===current.run_id&&row.index===selected);
  $('article-detail').innerHTML=ResultView.render({review:r,synthesisRow:row,articleName:articleName(r)});
}
async function loadHistory(){}
function applyConfig(config){
  if(config.ai_provider)renderAIProvider(config.ai_provider);
  if(config.law_api)renderLawOC(config.law_api);
  const on=config.consent&&config.model_configured!==false;
  $('model-status').className='model-status'+(on?' connected':' disconnected');
  const label=config.ai_provider?.label||'비즈라우터';
  $('model-status-text').textContent=!config.ai_provider?.key_configured?`${label} ${keyWord('을')} 입력하면 검토를 시작할 수 있습니다.`:on?(config.ai_provider?.active?`${label} · ${config.model} · 검토 사용 중 (외부 전송)`:config.local_auto_enabled?'내 PC의 AI 모델 자동 연결 · 검토 사용 중':'AI 검토 켜짐'):(config.model_configured===false?'AI 모델이 설정되지 않았습니다. 자료·연결 설정을 확인해 주세요.':'AI 검토가 꺼져 있습니다. 켠 뒤 검토를 시작하세요.');
  if(!config.features?.annex_pdf)$('model-status-text').textContent+=' · PDF 별표 자동 조회 미적용 (수정본 재실행 필요)';
modelReady=!!(config.consent&&config.ai_provider?.key_configured);}
async function download(format){try{const blob=await api(`/api/export?run_id=${encodeURIComponent(current.run_id)}&format=${format}`,{binary:true});const url=URL.createObjectURL(blob),link=document.createElement("a");link.href=url;link.download=`검토결과_${current.run_id.slice(0,8)}.${format}`;link.click();setTimeout(()=>URL.revokeObjectURL(url),10000);}catch(error){notice(error.message);}}

document.querySelectorAll('[role="tab"]').forEach((tab,i,tabs)=>{
  tab.addEventListener("click",()=>switchTab(tab.id.slice(4)));
  tab.addEventListener("keydown",event=>{let index;if(event.key==="ArrowRight")index=(i+1)%tabs.length;if(event.key==="ArrowLeft")index=(i+tabs.length-1)%tabs.length;if(event.key==="Home")index=0;if(event.key==="End")index=tabs.length-1;if(index!==undefined){event.preventDefault();switchTab(tabs[index].id.slice(4),true);}});
});
$("choose-file").onclick=()=>$("amendment-file").click();
$("amendment-file").onchange=event=>{const files=[...event.target.files];event.target.value="";addFiles(files);};
$('start-batch').onclick=startBatch;
$('file-queue').onclick=event=>{const button=event.target.closest('button');if(!button)return;if(button.dataset.removeFile&&!working&&!batch?.active){fileQueue=fileQueue.filter(e=>e.id!==button.dataset.removeFile);renderQueue();}if(button.dataset.viewResult){const value=resultCollection.find(r=>r.run_id===button.dataset.viewResult);if(value)acceptResults(value);}};
$('file-select').onchange=event=>{const value=resultCollection.find(r=>r.run_id===event.target.value);if(value)acceptResults(value);};
const dropzone=$("dropzone");
for(const name of ["dragenter","dragover"]){dropzone.addEventListener(name,event=>{event.preventDefault();if(!working)dropzone.classList.add("dragging");});}
for(const name of ["dragleave","drop"]){dropzone.addEventListener(name,event=>{event.preventDefault();dropzone.classList.remove("dragging");});}
dropzone.addEventListener("drop",event=>{if(working)return;addFiles([...event.dataTransfer.files]);});
document.addEventListener("dragover",event=>event.preventDefault());document.addEventListener("drop",event=>event.preventDefault());
function manualFeedback(message,error=false){
  const element=$('manual-feedback');element.hidden=!message;element.textContent=message;element.className='form-feedback'+(error?' error':'');
  if(error){element.focus();element.scrollIntoView({block:'nearest'});}
}
$('manual-form').onsubmit=async event=>{
  event.preventDefault();if(working)return;
  const body={law_name:$('law-name').value.trim(),old:$('old-text').value.trim(),new:$('new-text').value.trim()};
  if(!body.old&&!body.new){manualFeedback('현행 또는 개정안 내용을 입력해 주세요.',true);return;}
  if(body.law_name.length>200){manualFeedback('법령명은 200자 이내로 입력해 주세요.',true);return;}
  manualFeedback('검토를 시작합니다. 진행 화면에서 처리 상태를 확인할 수 있습니다.');
  $('manual-submit').textContent='검토 중…';
  try{const value=await runJob('/api/manual',body,'입력한 조문을 검토하고 있습니다.');acceptResults(value);manualFeedback(value.results.every(r=>r.model==='not_connected')?'AI 검토를 완료하지 못했습니다. 결과 화면에서 실패 사유를 확인하세요.':'검토 결과를 받았습니다. 결과 탭에서 내용을 확인하세요.');}
  catch(error){
    if(error.partial){acceptResults(error.partial);manualFeedback('중단 전 완료된 조문을 저장했습니다.');notice('검토를 중단하고 완료된 조문을 저장했습니다.','info');}
    else{switchTab('upload');$('manual-details').open=true;manualFeedback(error.message,true);}
  }
  finally{$('manual-submit').textContent='입력한 내용 검토하기';}
};
$("article-select").onchange=event=>{captureReview();selected=Number(event.target.value);renderArticle();};
$("help-open").onclick=()=>$("help-dialog").showModal();
document.addEventListener("click",async event=>{const button=event.target.closest("button");if(!button)return;if(button.dataset.close)$(button.dataset.close).close();if(button.dataset.go)switchTab(button.dataset.go,true);if(button.dataset.download&&current)download(button.dataset.download);if(button.dataset.restore){captureReview();try{acceptResults(await runJob("/api/restore",{run_id:button.dataset.restore},"저장된 결과를 불러오고 있습니다…"));}catch(error){notice(error.message);}}});
let aiProvider=null;
function providerLabel(){return aiProvider?.label||'비즈라우터';}
function keyWord(particle=''){const key=aiProvider?.mode==='openai';return (key?'API 키':'API 토큰')+({'을':key?'를':'을','이':key?'가':'이'}[particle]||'');}
function renderAIProvider(value){
  aiProvider=value;
  const mode=value.mode||'bizrouter',key=$('bizrouter-key');
  document.querySelectorAll('[data-ai-mode]').forEach(button=>{
    const active=button.dataset.aiMode===mode;
    button.classList.toggle('active',active);button.setAttribute('aria-pressed',String(active));
    button.title=(value.keys?.[button.dataset.aiMode]?'저장된 키 있음':'키 입력 필요')+' · '+((value.providers||[]).find(p=>p.mode===button.dataset.aiMode)?.model||'');
  });
  key.placeholder=`${providerLabel()} ${keyWord()} 입력 후 Enter`;
  key.setAttribute('aria-label',`${providerLabel()} ${keyWord()}`);
  $('bizrouter-change').textContent=mode==='openai'?'키 변경':'토큰 변경';
  key.hidden=!!value.key_configured;
  $('bizrouter-change').hidden=!value.key_configured||!!value.server_key;
  // One model on both connections (luna): shown next to the toggle, not chosen.
  const model=String(value.model||'gpt-6-luna').replace(/^openai\//,'');
  $('ai-model').innerHTML='<span class="ai-model-dot" aria-hidden="true"></span>모델 <b>'+escapeHTML(model)+'</b> 고정';
}
async function switchAIProvider(mode){
  if(!aiProvider||aiProvider.mode===mode)return;
  if(working||batch?.active){notice('진행 중인 검토가 끝난 뒤 AI 연결 방식을 바꿔 주세요.');return;}
  try{
    const value=await post('/api/ai-provider',{mode});
    applyConfig(value);
    if(value.ai_provider?.key_configured)await checkBizRouter();
    else{$('bizrouter-key').hidden=false;$('bizrouter-key').focus();}
  }catch(error){notice(error.message);}
}
async function saveBizRouterKey(key){
  try{
    const value=await post('/api/ai-provider',{api_key:key});
    $('bizrouter-key').value='';applyConfig(value);await checkBizRouter();
  }catch(error){notice(error.message);}
}
async function checkBizRouter(){
  $('model-status-text').textContent=`${providerLabel()} 연결을 확인하고 있습니다…`;
  try{
    const task=await post('/api/ai-provider/check',{});
    for(;;){
      const job=await api(`/api/jobs/${task.job_id}`);
      if(job.status==='complete'){notice(job.value.message,'success');break;}
      if(job.status!=='running')throw new Error(job.message||`${providerLabel()} 연결을 확인하지 못했습니다.`);
      await new Promise(resolve=>setTimeout(resolve,800));
    }
  }catch(error){notice(`${error.message} ${keyWord('을')} 다시 입력해 주세요.`);$('bizrouter-key').hidden=false;$('bizrouter-key').focus();}
  finally{try{applyConfig(await api('/api/config'));}catch{}}
}
document.querySelectorAll('[data-ai-mode]').forEach(button=>{button.onclick=()=>switchAIProvider(button.dataset.aiMode);});
/* 첫 화면 '양식 받기' and the results tab's '처음 화면으로'. */
document.addEventListener('click',event=>{const sample=event.target.closest('[data-sample]');if(sample)downloadSample(sample.dataset.sample);});
$('go-home').onclick=()=>{switchTab('upload',true);window.scrollTo({top:0,behavior:'smooth'});};
/* 국가법령정보센터 OC (2026-11-18): each PC enters its own OC; the server keeps it in law-api.json and never sends it back. */
let lawOC=null,lawOCFailed=false;
function renderLawOC(value){
  lawOC=value;
  const status=$('law-oc-status'),input=$('law-oc-key'),change=$('law-oc-change');
  const state=!value.configured?'missing':value.enabled===false?'off':lawOCFailed?'failed':'set';
  status.className='law-oc-status law-oc-'+state;
  status.innerHTML='<span class="law-oc-dot" aria-hidden="true"></span>'+
    {set:'법령 OC <b>설정됨</b>'+(value.credential_from_env?' (환경변수)':''),off:'법령 조회 <b>꺼짐</b>',missing:'법령 OC <b>없음</b>',failed:'법령 OC <b>확인 실패</b>'}[state];
  status.title=state==='missing'?'OC가 없으면 국가법령정보센터 조회 없이 검토합니다.':'국가법령정보센터 현행 법령 조회에 사용합니다.';
  // A value from the LAW_API_OC environment variable wins over the saved one, so there is nothing to change on screen.
  input.hidden=!(state==='missing'||state==='failed')||value.credential_from_env;
  change.hidden=!(state==='set'||state==='off')||value.credential_from_env;
}
async function waitJob(task){
  for(;;){
    const job=await api(`/api/jobs/${task.job_id}`);
    if(job.status==='complete')return job.value;
    if(job.status!=='running')throw new Error(job.message||'요청을 처리하지 못했습니다.');
    await new Promise(resolve=>setTimeout(resolve,800));
  }
}
async function saveLawOC(oc){
  const input=$('law-oc-key');
  try{
    renderLawOC(await post('/api/law-api',{oc,enabled:true}));
    input.value='';
    $('law-oc-status').innerHTML='<span class="law-oc-dot" aria-hidden="true"></span>법령 OC 확인 중…';
    const value=await waitJob(await post('/api/law-api/check',{}));
    lawOCFailed=false;notice(value.message||'국가법령정보 API 연결을 확인했습니다.','success');
  }catch(error){
    lawOCFailed=true;notice(`법령 OC 확인 실패: ${error.message} (OC 값과 국가법령정보센터에 등록한 IP 확인)`);
  }finally{try{applyConfig(await api('/api/config'));}catch{}if(lawOCFailed)$('law-oc-key').focus();}
}
$('law-oc-change').onclick=()=>{$('law-oc-key').hidden=false;$('law-oc-key').focus();};
$('law-oc-key').onkeydown=event=>{
  if(event.key==='Enter'&&event.target.value.trim()){event.preventDefault();saveLawOC(event.target.value.trim());}
  if(event.key==='Escape'&&lawOC?.configured){event.target.value='';event.target.hidden=true;}
};
$('bizrouter-change').onclick=()=>{$('bizrouter-key').hidden=false;$('bizrouter-key').focus();};
$('bizrouter-key').onkeydown=event=>{
  if(event.key==='Enter'&&event.target.value.trim()){event.preventDefault();saveBizRouterKey(event.target.value.trim());}
  if(event.key==='Escape'&&aiProvider?.key_configured){event.target.value='';event.target.hidden=true;}
};
async function retryReview(){
  if(!current||working)return;
  if(!modelReady){notice(`${providerLabel()} ${keyWord('을')} 먼저 입력해 주세요.`);$('bizrouter-key').hidden=false;$('bizrouter-key').focus();return;}
  const prior=current.run_id;
  try{
    const saved=await api('/api/runs/'+encodeURIComponent(prior));
    const value=await runJob('/api/realign',{run_id:prior,amendments:ResultView.reviewAmendments(saved.amendments)},'AI로 조문을 다시 검토하고 있습니다.');
    resultCollection=resultCollection.filter(item=>item.run_id!==prior);acceptResults(value);
  }catch(error){notice(error.message);}
}
$('retry-review').onclick=retryReview;
$('article-detail').addEventListener('click',event=>{if(event.target.closest('[data-rerun-law]'))retryReview();});
/* Decision path: a step shows its detail; "다시 보기" replays the step animation. */
function dpSelect(step){
  const box=step.closest('.dp');if(!box)return;
  box.querySelectorAll('.dp-step.open,.dp-detail.open').forEach(e=>e.classList.remove('open'));
  step.classList.add('open');
  const detail=box.querySelector('[data-dp-detail="'+step.dataset.dpStep+'"]');if(detail)detail.classList.add('open');
}
$('article-detail').addEventListener('click',event=>{
  const step=event.target.closest('[data-dp-step]');if(step){dpSelect(step);return;}
  const replay=event.target.closest('[data-dp-replay]');
  if(replay){const box=replay.closest('.dp');box.querySelectorAll('.dp-map').forEach(e=>{const svg=e.querySelector('svg');if(svg){const copy=svg.cloneNode(true);svg.replaceWith(copy);}e.classList.remove('dp-play');void e.offsetWidth;e.classList.add('dp-play');});}
});
$('article-detail').addEventListener('keydown',event=>{const step=event.target.closest('[data-dp-step]');if(step&&(event.key==='Enter'||event.key===' ')){event.preventDefault();dpSelect(step);}});

if($("exit"))$("exit").onclick=async()=>{try{await post("/api/shutdown",{});stopped=true;setBusy(false);notice("프로그램을 종료했습니다. 이 창을 닫아도 됩니다. 다시 사용하려면 실행 파일을 열어 주세요.","success");document.querySelectorAll("button,input,textarea,select").forEach(el=>el.disabled=true);}catch(error){notice(error.message);}};
setInterval(()=>{if(!stopped)post("/api/ping",{}).catch(()=>{});},20000);
async function initialize(){setBusy(true,"앱을 준비하고 있습니다…");try{await cancelPreviousOperation();const config=await api("/api/config");applyConfig(config);await loadResultCollection();if(config.current){rememberResult(config.current);current=config.current;}else if(resultCollection.length)current=resultCollection[resultCollection.length-1];if(current){renderResults();switchTab("results");}await loadHistory();}catch(error){notice(error.message);}finally{setBusy(false);renderQueue();}}
let currentSynthesis=null,synthesisLookupKey='',lastJobStatus='',synthesisVersion=0;
function selectedRunIds(){return $('synthesis-scope').value==='current'?(current?[current.run_id]:[]):resultCollection.map(r=>r.run_id);}
const synthesisKey=ids=>[...ids].sort().join(',');
function renderSynthesis(){
  const ids=selectedRunIds(),key=synthesisKey(ids);
  if(currentSynthesis&&synthesisKey(currentSynthesis.run_ids)!==key)currentSynthesis=null;
  const complete=currentSynthesis?.status==='complete';
  $('export-before').disabled=working||!ids.length;
  $('synthesize').disabled=working||!ids.length;
  $('synthesize').hidden=complete;
  $('synthesize').textContent=currentSynthesis?'검토서 다시 만들기':'검토서 만들기';
  $('export-after').hidden=!complete;$('export-after').disabled=working||!complete;
  $('rebuild-report').hidden=!complete;$('rebuild-report').disabled=working||!ids.length;
  $('synthesis-overview').hidden=true;
  const count=ids.reduce((sum,id)=>sum+(ResultView.visibleIndices(resultCollection.find(r=>r.run_id===id)).length),0);
  $('synthesis-status').textContent=currentSynthesis?(complete?`조문 ${currentSynthesis.rows.length}개의 사유를 작성했습니다. 내용을 확인한 뒤 한글 파일로 저장하세요.`:'일부 사유를 작성하지 못했습니다. 확인 사항을 검토하고 다시 만들어 주세요.'):ids.length?`${ids.length}개 파일 · ${count}개 조문을 현행·개정안·검토 사유 표로 정리합니다.`:'검토 결과가 생기면 검토서를 만들 수 있습니다.';
  if(currentSynthesis){
    $('synthesis-overview-text').textContent=currentSynthesis.overview||'전체 검토 의견을 아직 작성하지 못했습니다.';
    $('synthesis-errors').innerHTML=(currentSynthesis.errors||[]).map(e=>`<p class="synthesis-error">${escapeHTML(e.filename||'전체 검토')} ${escapeHTML(e.article_id||'')}: ${escapeHTML(e.message)}</p>`).join('');
  }
  if(key&&key!==synthesisLookupKey){synthesisLookupKey=key;loadLatestSynthesis(ids,key);}
}
async function loadLatestSynthesis(ids,key){
  const version=synthesisVersion;
  try{const value=await api('/api/synthesis?run_ids='+encodeURIComponent(ids.join(',')));
    if(version!==synthesisVersion||key!==synthesisKey(selectedRunIds()))return;
    if(value&&Array.isArray(value.rows)){currentSynthesis=value;renderSynthesis();if(current)renderArticle();}
  }catch{}
}
function explanationHTML(){
  const row=currentSynthesis?.rows.find(r=>r.run_id===current.run_id&&r.index===selected);
  if(!row)return '';
  if(row.status!=='complete')return `<section class="reason-card"><h3>종합 검토 사유</h3><p>${escapeHTML(row.error)}</p></section>`;
  const e=row.explanation;
  const basis=row.basis.filter(b=>e.evidence_ids.includes(b.id));
  return `<section class="explanation-card"><h3>검토서에 담을 사유</h3><div class="explanation-facts"><div><h4>변경 사실</h4><p>${escapeHTML(plainNames(e.change_facts))}</p></div><div><h4>권리·의무 영향</h4><p>${escapeHTML(plainNames(e.public_effect))}</p></div></div><p class="authored-reason">${escapeHTML(plainNames(e.reason))}</p><details><summary>사용한 원문 구절과 판단기준</summary><div class="explanation-source"><strong>현행 인용</strong><blockquote>${escapeHTML(e.old_excerpt||'현행 원문 없음')}</blockquote><strong>개정안 인용</strong><blockquote>${escapeHTML(e.new_excerpt||'개정안 원문 없음')}</blockquote>${basis.map(b=>`<strong>[${escapeHTML(b.id)}] ${escapeHTML(b.kind==='law'?b.source_file:sourceTitle(b.source_file))} · ${escapeHTML(b.section)}</strong><blockquote>${escapeHTML(b.quote)}</blockquote>`).join('')}</div></details>${e.limitations.length?'<div class="synthesis-limits"><strong>확인이 필요한 내용</strong><ul>'+e.limitations.map(x=>'<li>'+escapeHTML(x)+'</li>').join('')+'</ul></div>':''}</section>`;
}
async function exportReview(format,ids=selectedRunIds()){
  try{
    const path=format==='csv'?'/api/review-export?format=csv&run_ids='+encodeURIComponent(ids.join(',')):'/api/review-export?format=hwpx&id='+currentSynthesis.id;
    const blob=await api(path,{binary:true}),url=URL.createObjectURL(blob),link=document.createElement('a');
    link.href=url;link.download=format==='csv'?'사전검토_종합전.csv':'규제심사_종합검토서.hwpx';link.click();setTimeout(()=>URL.revokeObjectURL(url),10000);
  }catch(error){notice(error.message);}
}
async function synthesizeResults(){
  try{
    const ids=selectedRunIds();if(!ids.length)return;
    synthesisVersion++;
    const value=await runJob('/api/synthesize',{run_ids:ids},'원문과 사유를 담은 검토서를 만들고 있습니다.');
    currentSynthesis=value;synthesisLookupKey=synthesisKey(ids);renderSynthesis();if(current)renderArticle();
    switchTab('results');$('judgment-result').focus();
    notice(value.status==='complete'?'검토서를 만들었습니다. 내용을 확인한 뒤 아래에서 한글 파일을 저장하세요.':'일부 사유를 작성하지 못했습니다. 확인 사항을 검토해 주세요.',value.status==='complete'?'success':'error');
  }catch(error){notice(error.message);}
}
$('partial-export').onclick=()=>exportReview('csv',[current.run_id]);
$('synthesis-scope').onchange=()=>{synthesisVersion++;currentSynthesis=null;synthesisLookupKey='';renderSynthesis();if(current)renderArticle();};
$('export-before').onclick=()=>exportReview('csv');$('export-after').onclick=()=>exportReview('hwpx');$('synthesize').onclick=synthesizeResults;$('rebuild-report').onclick=synthesizeResults;

initialize();
