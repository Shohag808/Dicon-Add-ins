const SHEET='All_Discontinue';
const COLS={"Site ID": ["site id", "siteid", "site_id"], "Discontinue Status": ["discontinue status", "status", "discontinuation status"], "Zone": ["zone", "location"], "Priority": ["priority", "prioty", "prirty", "piority", "site priority", "priority level"], "taskId": ["task id", "taskid", "task_id", "task no", "task number"], "ring": ["ring id", "ringid", "ring_id", "ring number", "ring no", "ring no.", "ring name", "ring"], "area": ["district/area", "district / area", "district/ area", "district /area", "district area", "district", "area"], "spr": ["new bkb spr", "new bkbspr", "new bkb_spr", "new bkb", "bkb spr", "bkbspr", "new spr"], "scr": ["old scr", "old_scr", "old scr/spr", "ex. scr", "ex scr", "ex.scr", "ex_scr", "existing scr", "ex scr/spr", "ex. scr/spr"], "udd": ["udd", "udd id", "udd ids", "udd list", "udd no", "udd site", "udd sites", "unprotected", "unprotected sites"], "sched": ["schedule date", "scheduled date"], "actual": ["actual discontinue date", "actual discontinuation date", "actual date"], "ip": ["ip plan date"]};
const $=id=>document.getElementById(id);
const say=t=>$('msg').textContent=t;
let last=null;
const run=fn=>Excel.run(fn).catch(e=>say('Error: '+e.message));

async function readSheet(ctx){
  const ws=ctx.workbook.worksheets.getItemOrNullObject(SHEET);await ctx.sync();
  if(ws.isNullObject) throw new Error('No sheet named '+SHEET+'. Open your file.');
  const used=ws.getUsedRange(true);used.load('values,rowIndex,columnIndex');await ctx.sync();
  const h=1-used.rowIndex; // header is Excel row 2
  if(h<0||!used.values[h]) throw new Error('Header row 2 not found.');
  const head=used.values[h].map(v=>String(v).trim().replace(/\s+/g,' ').toLowerCase());
  const col={};for(const k in COLS) col[k]=head.findIndex(x=>COLS[k].includes(x));
  return {ws,used,col,rows:used.values.slice(h+1).filter(r=>r.some(v=>v!==''))};
}
const refresh=()=>run(async ctx=>{
  const {col,rows}=await readSheet(ctx);
  data={col,rows};reports();
  say('Data loaded at '+new Date().toLocaleTimeString());
});
Office.onReady(info=>{
  if(info.host!==Office.HostType.Excel) return say('Open this inside Excel.');
  $('refresh').onclick=refresh;
  const n=new Date();$('date').value=`${n.getFullYear()}-${p2(n.getMonth()+1)}-${p2(n.getDate())}`;
  $('date').onchange=reports;let wait;$('task').oninput=()=>{clearTimeout(wait);$('sms').value='';wait=setTimeout(()=>{if($('task').value.trim()) sms();},300);};
  $('copySch').onclick=copySchedule;
  for(const b of document.querySelectorAll('[data-copy]')) b.onclick=()=>copy(b.dataset.copy);
  refresh();
});

let data=null;
const MON='jan feb mar apr may jun jul aug sep oct nov dec'.split(' ');
const p2=n=>String(n).padStart(2,'0');
function ymd(v){
  if(typeof v==='number') return v>20000?new Date(Math.round((v-25569)*864e5)).toISOString().slice(0,10):'';
  const s=String(v).trim();let m;
  if(m=s.match(/^(\d{4})-(\d\d?)-(\d\d?)/)) return `${m[1]}-${p2(m[2])}-${p2(m[3])}`;
  if(m=s.match(/^(\d\d?)[-\/ ]([A-Za-z]{3,}|\d\d?)[-\/ ](\d{2}|\d{4})$/)){
    const mo=isNaN(m[2])?MON.indexOf(m[2].slice(0,3).toLowerCase())+1:+m[2];
    return mo?`${m[3].length===2?'20'+m[3]:m[3]}-${p2(mo)}-${p2(m[1])}`:'';
  }
  return '';
}
const get=(r,k)=>data.col[k]<0?'':String(r[data.col[k]]).trim();
const on=(r,k,d)=>data.col[k]>=0&&ymd(r[data.col[k]])===d;
function reports(){
  if(!data) return;
  const d=$('date').value,nice=d.split('-').reverse().join('-');
  const missing=['sched','actual','ip','taskId'].filter(k=>data.col[k]<0);
  const note=missing.length?'Column not found: '+missing.map(k=>COLS[k][0]).join(', ')+'\n':'';
  const sch=data.rows.filter(r=>on(r,'sched',d)).sort((a,b)=>get(a,'Priority').localeCompare(get(b,'Priority'))||get(a,'Site ID').localeCompare(get(b,'Site ID')));
  scheduleTable(sch,nice,note);
  const z=new Map(),total=[0,0,0];
  for(const r of data.rows){
    const f=[on(r,'sched',d),on(r,'actual',d),on(r,'ip',d)];if(!f.some(Boolean)) continue;
    const name=get(r,'Zone')||'(Blank)';
    if(!z.has(name)) z.set(name,{n:[0,0,0],ids:[]});
    const e=z.get(name);f.forEach((x,i)=>{if(x){e.n[i]++;total[i]++;}});
    if(f[0]||f[1]) e.ids.push(get(r,'Site ID'));
  }
  const line=n=>`Attended: ${n[0]}, Done: ${n[1]}, New IP Plan: ${n[2]}`;
  $('report').value=note+`Work Report ${nice}\nTotal - ${line(total)}\n`+[...z].map(([k,e])=>`\n${k}: ${line(e.n)}${e.ids.length?'\nSites: '+e.ids.join(', '):''}`).join('');
}
const sms=()=>run(async ctx=>{
  const {col,rows}=await readSheet(ctx);data={col,rows};
  if(col.taskId<0) return say('Task ID column not found.');
  const t=$('task').value.trim();if(!t) return say('Enter a Task ID.');
  const m=rows.filter(r=>get(r,'taskId')===t);
  if(!m.length){$('sms').value='';return say('Task ID not found!');}
  const uniq=k=>[...new Map(m.map(r=>get(r,k)).filter(Boolean).map(v=>[v.toLowerCase(),v])).values()].join(', ');
  const sites=m.map(r=>get(r,'Site ID')).filter(Boolean).join(', ');
  $('sms').value=[`Task ID: ${t}`,`Ring ID: ${get(m[0],'ring')}`,`Area: ${get(m[0],'area')||get(m[0],'Zone')}`,`Dicon Site: ${sites}`,`New BkB SPR: ${uniq('spr')}`,`Ex. SCR: ${uniq('scr')}`,`UDD : ${uniq('udd')}`,'',`${sites} ${m.length>1?'sites':'site'} will be discontinue. At that time All sites will be unprotected.`].join('\n');
  say('SMS ready.');
});
function copy(id){
  const el=$(id);if(!el.value) return say('Nothing to copy.');
  el.select();say(document.execCommand('copy')?'Copied.':'Copy blocked. Press Ctrl+C.');
}

function tableRows(end,days){
  const st=r=>get(r,'Discontinue Status').toLowerCase();
  const ip={},ex={};let carry=0,done=0,max=end;
  for(const r of data.rows){
    if(st(r)==='wip') carry++; if(st(r)==='done') done++;
    for(const [k,m] of [['ip',ip],['actual',ex]]){const d=data.col[k]<0?'':ymd(r[data.col[k]]);if(d){m[d]=(m[d]||0)+1;if(d>max) max=d;}}
  }
  const rows=[];
  for(let t=Date.parse(max);rows.length<days;t-=864e5){
    const d=new Date(t).toISOString().slice(0,10),n=ip[d]||0,e=ex[d]||0,from=carry+e-n;
    if(d<=end) rows.push([d,from,n,from+n,e,carry]);
    carry=from;
  }
  return {rows,done};
}
function draw(){
  if(!data) return say('Press Refresh first.');
  const end=$('date').value,{rows,done}=tableRows(end,+$('days').value||7);
  const W=[110,180,110,150,110,160,380],H=26,width=W.reduce((a,b)=>a+b),c=document.createElement('canvas');
  c.width=width*2;const probe=c.getContext('2d');probe.font='bold 14px Calibri,Arial';
  const lines=rows.map(r=>wrap(probe,remark(r[0]),W[6]-12));
  const RH=lines.map(l=>Math.max(H,l.length*17+8));
  c.height=(H*2+RH.reduce((a,b)=>a+b,0))*2;
  const g=c.getContext('2d');g.scale(2,2);g.textBaseline='middle';
  const box=(x,y,w,h,bg,text,fg,align='center')=>{
    g.fillStyle=bg;g.fillRect(x,y,w,h);g.strokeStyle='#000';g.strokeRect(x,y,w,h);
    g.fillStyle=fg;g.textAlign=align;g.fillText(text,align==='left'?x+6:x+w/2,y+h/2,w-8);
  };
  const nice=`${end.slice(8)}-${cap(MON[+end.slice(5,7)-1])}`;
  g.font='bold 17px Calibri,Arial';
  box(0,0,width,H,'#ffc000','','#000');
  g.fillStyle='#000';g.textAlign='left';g.fillText(`Report Date: ${nice}-${end.slice(0,4)} |`,4,H/2);
  g.textAlign='center';g.fillText('Overall Status of Telco Site Discontinuation',width*.4,H/2);
  g.textAlign='right';g.fillText(`| Total Done: ${done}|`,width-40,H/2);
  g.font='bold 14px Calibri,Arial';
  let x=0;
  ['Date','Forwarded from previous day','New IP Plan','Plan at Dashboard','Plan executed','Forwarded to next day','Remarks'].forEach((t,i)=>{
    const gold=i===4||i===6;box(x,H,W[i],H,gold?'#c99700':'#0b2a33',t,gold?'#000':'#ddd');x+=W[i];
  });
  let y=H*2;
  rows.forEach((r,k)=>{
    let x=0;r.forEach((v,i)=>{
      box(x,y,W[i],RH[k],i===4&&v?'#a6adb4':'#c9c9c9',i?String(v):`${v.slice(8)}-${cap(MON[+v.slice(5,7)-1])}`,'#000');x+=W[i];
    });
    box(x,y,W[6],RH[k],'#c9c9c9','','#000');
    g.fillStyle='#000';g.textAlign='center';
    lines[k].forEach((s,n)=>g.fillText(s,x+W[6]/2,y+RH[k]/2+(n-(lines[k].length-1)/2)*17));
    y+=RH[k];
  });
  $('pic').src=c.toDataURL('image/jpeg',.95);$('canvasCopy').onclick=()=>c.toBlob(async b=>{
    try{await navigator.clipboard.write([new ClipboardItem({'image/png':b})]);say('Image copied.');}
    catch(e){say('Copy blocked here. Right-click the picture and choose Copy image, or use Insert into sheet.');}
  });
  say('Picture ready.');
}
const cap=s=>s[0].toUpperCase()+s.slice(1);
const insert=()=>run(async ctx=>{
  if(!$('pic').src) return say('Make the picture first.');
  ctx.workbook.worksheets.getActiveWorksheet().shapes.addImage($('pic').src.split(',')[1]);await ctx.sync();
  say('Picture inserted into the active sheet. Select it and press Ctrl+C.');
});
function save(){
  if(!$('pic').src) return say('Make the picture first.');
  const a=document.createElement('a');a.href=$('pic').src;a.download=`Work_Report_${$('date').value}.jpg`;a.click();
}
document.addEventListener('DOMContentLoaded',()=>{$('draw').onclick=draw;$('ins').onclick=insert;$('save').onclick=save;});

function scheduleTable(sch,nice,note){
  const box=$('schedule');box.textContent='';
  const p=document.createElement('div');p.textContent=note+`Schedule ${nice}: ${sch.length} site(s)`;
  const t=document.createElement('table');t.id='schTable';t.style.cssText='border-collapse:collapse;width:100%';
  const add=(cells,head)=>{const tr=t.insertRow();cells.forEach(v=>{const c=tr.insertCell();c.textContent=v;
    c.style.cssText='border:1px solid #000;padding:3px 6px;text-align:left'+(head?';background:#ffc000;font-weight:bold':'');});};
  add(['SL','Site ID','Area','Task ID'],true);
  sch.forEach((r,i)=>add([i+1,get(r,'Site ID'),get(r,'area')||get(r,'Zone'),get(r,'taskId')||'-']));
  sch.forEach((r,i)=>{
    const id=get(r,'taskId'),c=t.rows[i+1].cells[3];if(!id) return;
    c.style.color='#0563c1';c.style.textDecoration='underline';c.style.cursor='pointer';c.title='Make SMS';
    c.onclick=()=>{$('task').value=id;$('sms').value='';sms();$('task').scrollIntoView({behavior:'smooth'});};
  });
  box.append(p,t);
}
function copySchedule(){
  const range=document.createRange();range.selectNode($('schTable'));
  const s=getSelection();s.removeAllRanges();s.addRange(range);
  say(document.execCommand('copy')?'Table copied.':'Copy blocked. Press Ctrl+C.');s.removeAllRanges();
}

function remark(date){
  const m=new Map();
  for(const r of data.rows){
    if(!on(r,'actual',date)) continue;
    const label=get(r,'area').replace(/\s+/g,' ')||'Unspecified area',k=label.toLowerCase();
    if(!m.has(k)) m.set(k,{label,n:0});
    m.get(k).n++;
  }
  return [...m.values()].sort((a,b)=>b.n-a.n||a.label.localeCompare(b.label)).map(e=>`${e.n} ${e.n===1?'site':'sites'} in ${e.label}`).join(', ');
}
function wrap(g,text,max){
  const out=[];let line='';
  for(const w of text.split(' ')){
    const next=line?line+' '+w:w;
    if(line&&g.measureText(next).width>max){out.push(line);line=w;}else line=next;
  }
  if(line) out.push(line);
  return out;
}

Office.onReady(()=>{
  const box=document.getElementById('auto'),s=Office.context.document&&Office.context.document.settings;
  if(!s) return;
  const KEY='Office.AutoShowTaskpaneWithDocument';
  box.checked=s.get(KEY)===true;
  box.onchange=()=>{s.set(KEY,box.checked);s.saveAsync(r=>say(r.status==='succeeded'?'Setting saved. Now save the workbook (Ctrl+S).':'Could not save the setting.'));};
});
