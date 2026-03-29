// ── STATE ──────────────────────────────────────
let roster=[], headers=[];
let selGroups=new Set(), selLevels=new Set(), selBranches=new Set();
let imgDataUrl=null, waLinks=[];

// ── GUIDE ──────────────────────────────────────
function openGuide(){document.getElementById('guideOverlay').classList.add('open');}
function closeGuide(){document.getElementById('guideOverlay').classList.remove('open');}
function closeGuideOutside(e){if(e.target===document.getElementById('guideOverlay'))closeGuide();}

// ── ACCORDION ──────────────────────────────────
function toggleAcc(id){
  const el=document.getElementById(id);
  const wasOpen=el.classList.contains('open');
  el.classList.toggle('open',!wasOpen);
}

// ── SOURCE TABS ────────────────────────────────
function switchSrc(src,btn){
  document.querySelectorAll('.src-tab').forEach(b=>b.classList.remove('on'));
  btn.classList.add('on');
  document.getElementById('srcFile').style.display=src==='file'?'':'none';
  document.getElementById('srcSheets').style.display=src==='sheets'?'':'none';
}

// ── ROSTER FILE ────────────────────────────────
document.getElementById('rFile').addEventListener('change',e=>loadFile(e.target.files[0]));
setupDrop('rDrop',f=>loadFile(f));

function loadFile(file){
  if(!file)return;
  const r=new FileReader();
  r.onload=e=>{
    const wb=XLSX.read(e.target.result,{type:'binary'});
    parseData(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1}));
    ok('rOk','rOkName',file.name);
  };
  r.readAsBinaryString(file);
}

// ── GOOGLE SHEETS ──────────────────────────────
async function loadSheets(){
  let url=document.getElementById('sheetsUrl').value.trim();
  if(!url)return alert('Paste your Google Sheets published URL first.');
  const m=url.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if(m) url=`https://docs.google.com/spreadsheets/d/${m[1]}/export?format=csv`;
  try{
    const txt=await(await fetch(url)).text();
    parseData(XLSX.utils.sheet_to_json(XLSX.read(txt,{type:'string'}).Sheets[XLSX.read(txt,{type:'string'}).SheetNames[0]],{header:1}));
    ok('sheetsOk','sheetsOkTxt','Google Sheet loaded ✓');
  }catch{alert('Could not load. Make sure the sheet is published to web as CSV.');}
}

// ── PARSE ──────────────────────────────────────
function parseData(data){
  if(data.length<2)return;
  headers=data[0].map(String);
  roster=data.slice(1).map(row=>{
    let o={};
    headers.forEach((h,i)=>o[h]=row[i]!==undefined?String(row[i]).trim():'');
    return o;
  }).filter(r=>Object.values(r).some(v=>v));
  ['cName','cPhone','cGroup','cLevel','cBranch'].forEach(id=>{
    const s=document.getElementById(id);
    const blank=id==='cName'||id==='cPhone'?'— select —':'— none —';
    s.innerHTML=`<option value="">${blank}</option>`;
    headers.forEach(h=>s.innerHTML+=`<option value="${h}">${h}</option>`);
  });
  guess('cName',['name','student','child','member','fullname']);
  guess('cPhone',['phone','mobile','number','contact','whatsapp','ph']);
  guess('cGroup',['group','class','batch','category']);
  guess('cLevel',['level','belt','rank','grade','role','type','veteran','stage']);
  guess('cBranch',['branch','location','center','centre','place','area','city']);
  document.getElementById('colMap').style.display='';
  document.getElementById('acc1').classList.add('done');
  document.getElementById('acc1sub').textContent=`${roster.length} students loaded`;
  buildPills();
}

function guess(id,kws){
  const s=document.getElementById(id);
  const opts=Array.from(s.options).map(o=>o.value.toLowerCase());
  for(const kw of kws){
    const i=opts.findIndex(o=>o.includes(kw));
    if(i>0){s.selectedIndex=i;return;}
  }
}

// ── PILLS ──────────────────────────────────────
function buildPills(){
  selGroups.clear();selLevels.clear();selBranches.clear();
  const cg=document.getElementById('cGroup').value;
  const cl=document.getElementById('cLevel').value;
  const cb=document.getElementById('cBranch').value;
  const hasAny=cg||cl||cb;
  document.getElementById('filterSection').style.display=hasAny?'':'none';
  makePillRow('frGroup','pillsGroup',cg,'group');
  makePillRow('frLevel','pillsLevel',cl,'level');
  makePillRow('frBranch','pillsBranch',cb,'branch');
}

function makePillRow(rowId,pillsId,col,type){
  const row=document.getElementById(rowId);
  const container=document.getElementById(pillsId);
  if(!col){row.style.display='none';container.innerHTML='';return;}
  row.style.display='';
  const counts={};
  roster.forEach(r=>{const v=(r[col]||'').trim();if(v)counts[v]=(counts[v]||0)+1;});
  const vals=Object.keys(counts).sort();
  container.innerHTML='';
  vals.forEach(v=>{
    const p=document.createElement('div');
    p.className='pill';
    p.dataset.val=v;p.dataset.type=type;
    p.innerHTML=`${v} <span class="pill-ct">${counts[v]}</span>`;
    p.onclick=()=>togglePill(p,type,v);
    container.appendChild(p);
  });
}

function togglePill(el,type,val){
  const set=type==='group'?selGroups:type==='level'?selLevels:selBranches;
  const cls=type==='branch'?'on-accent':'on';
  if(set.has(val)){set.delete(val);el.classList.remove('on','on-accent');}
  else{set.add(val);el.classList.add(cls);}
}

function clearFilter(type){
  const set=type==='group'?selGroups:type==='level'?selLevels:selBranches;
  const pillsId=type==='group'?'pillsGroup':type==='level'?'pillsLevel':'pillsBranch';
  set.clear();
  document.querySelectorAll(`#${pillsId} .pill`).forEach(p=>p.classList.remove('on','on-accent'));
}

// ── NAMES FILE ─────────────────────────────────
document.getElementById('nFile').addEventListener('change',e=>loadNamesFile(e.target.files[0]));

function loadNamesFile(file){
  if(!file)return;
  if(file.name.match(/\.txt$/i)){
    const r=new FileReader();
    r.onload=e=>document.getElementById('tNames').value=e.target.result.trim();
    r.readAsText(file);
  }else{
    const r=new FileReader();
    r.onload=e=>{
      const wb=XLSX.read(e.target.result,{type:'binary'});
      document.getElementById('tNames').value=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1}).flat().filter(Boolean).join('\n');
    };
    r.readAsBinaryString(file);
  }
  ok('nOk','nOkName',file.name);
}

// ── TEMPLATES ──────────────────────────────────
const tpls={
  belt:`Dear Parent, please quickly register {name} for the upcoming belt test — the link closes soon! 🥋 Don't miss this opportunity.`,
  fee:`Dear Parent, this is a gentle reminder that the monthly fee for {name} is now due. Kindly complete the payment at your earliest convenience. Thank you 🙏`,
  event:`Dear Parent, we're excited to invite {name} to our upcoming showcase! Full details coming soon — please save the date 🌟`,
  absent:`Dear Parent, we noticed {name} was absent recently. We hope all is well and look forward to seeing them back soon! 💪`,
  welcome:`Dear Parent, a very warm welcome to {name} and your family! We're thrilled to have you join our academy. See you on day one 🎉`,
  bday:`Wishing {name} a very Happy Birthday! 🎂🎊 The whole academy family sends their warmest wishes. Have a wonderful day!`
};

function applyTpl(key,el){
  document.querySelectorAll('.tpl-chip').forEach(c=>c.classList.remove('active'));
  el.classList.add('active');
  document.getElementById('msgTxt').value=tpls[key];
  updatePreview();
}

// ── PREVIEW ────────────────────────────────────
function updatePreview(){
  const raw=document.getElementById('msgTxt').value;
  const prev=raw.replace(/\{name\}/g,'<span class="ph">Arjun Kumar</span>');
  document.getElementById('bubblePrev').innerHTML=prev;
  document.getElementById('bubbleWrap').classList.toggle('on',raw.length>0);
  document.getElementById('bubbleMeta').textContent=raw.length?`${raw.length} characters`:'';
}
updatePreview();

// ── IMAGE ───────────────────────────────────────
document.getElementById('iFile').addEventListener('change',e=>handleImg(e.target.files[0]));
setupDrop('iDrop',f=>{if(f.type.startsWith('image/'))handleImg(f);});

function handleImg(file){
  if(!file)return;
  if(file.size>5*1024*1024){alert('Image too large — max 5MB.');return;}
  const r=new FileReader();
  r.onload=e=>{
    imgDataUrl=e.target.result;
    document.getElementById('iPrev').src=imgDataUrl;
    document.getElementById('iPrevWrap').classList.add('on');
    document.getElementById('iReady').style.display='';
    document.getElementById('iNote').style.display='none';
    document.getElementById('acc4').classList.add('done');
  };
  r.readAsDataURL(file);
}

function removeImg(){
  imgDataUrl=null;
  document.getElementById('iPrevWrap').classList.remove('on');
  document.getElementById('iReady').style.display='none';
  document.getElementById('iNote').style.display='';
  document.getElementById('iFile').value='';
  document.getElementById('acc4').classList.remove('done');
}

// ── DROP HELPER ─────────────────────────────────
function setupDrop(id,cb){
  const el=document.getElementById(id);
  if(!el)return;
  el.addEventListener('dragover',e=>{e.preventDefault();el.classList.add('over');});
  el.addEventListener('dragleave',()=>el.classList.remove('over'));
  el.addEventListener('drop',e=>{e.preventDefault();el.classList.remove('over');const f=e.dataTransfer.files[0];if(f)cb(f);});
}

function ok(rowId,nameId,txt){
  document.getElementById(rowId).classList.add('on');
  document.getElementById(nameId).textContent=txt;
}

// ── GENERATE ────────────────────────────────────
function generate(){
  const nameCol=document.getElementById('cName').value;
  const phoneCol=document.getElementById('cPhone').value;
  const groupCol=document.getElementById('cGroup').value;
  const levelCol=document.getElementById('cLevel').value;
  const branchCol=document.getElementById('cBranch').value;
  const code=document.getElementById('cCode').value;
  const msg=document.getElementById('msgTxt').value.trim();
  const rawNames=document.getElementById('tNames').value.trim();

  if(!roster.length){alert('Please upload your roster first (Step 1).');return;}
  if(!nameCol){alert('Please select the Name column in Step 1.');return;}
  if(!phoneCol){alert('Please select the Phone column in Step 1.');return;}
  if(!msg){alert('Please write a message in Step 3.');return;}

  // 1. Apply filter pills
  let pool=roster.filter(r=>{
    if(selGroups.size>0&&groupCol&&!selGroups.has((r[groupCol]||'').trim()))return false;
    if(selLevels.size>0&&levelCol&&!selLevels.has((r[levelCol]||'').trim()))return false;
    if(selBranches.size>0&&branchCol&&!selBranches.has((r[branchCol]||'').trim()))return false;
    return true;
  });

  // 2. Name override
  let notFound=[];
  if(rawNames){
    const targets=rawNames.split('\n').map(n=>n.trim().toLowerCase()).filter(Boolean);
    const matched=[];
    targets.forEach(t=>{
      const row=pool.find(r=>{
        const n=(r[nameCol]||'').toLowerCase().trim();
        return n===t||n.includes(t)||t.includes(n);
      });
      if(row)matched.push(row);
      else notFound.push(t);
    });
    pool=matched;
  }

  if(!pool.length){alert('No contacts matched. Check your filters or names list.');return;}

  // 3. Build cards
  const list=document.getElementById('contactList');
  list.innerHTML='';
  waLinks=[];

  pool.forEach((row,i)=>{
    const name=row[nameCol]||'';
    let phone=(row[phoneCol]||'').replace(/\D/g,'');
    if(code&&phone.length<=10)phone=code+phone;
    const group=groupCol?(row[groupCol]||''):'';
    const level=levelCol?(row[levelCol]||''):'';
    const branch=branchCol?(row[branchCol]||''):'';
    const finalMsg=msg.replace(/\{name\}/g,name);
    const link=`https://wa.me/${phone}?text=${encodeURIComponent(finalMsg)}`;
    waLinks.push(link);

    const initials=name.split(' ').map(w=>w[0]||'').slice(0,2).join('').toUpperCase()||'?';
    const tags=[group&&`<span class="cc-tag">${group}</span>`,level&&`<span class="cc-tag">${level}</span>`,branch&&`<span class="cc-tag branch">${branch}</span>`].filter(Boolean).join('');

    const card=document.createElement('div');
    card.className='cc';
    card.id=`cc${i}`;
    card.style.animationDelay=Math.min(i*25,300)+'ms';
    card.innerHTML=`
      <div class="cc-av">${initials}</div>
      <div class="cc-info">
        <div class="cc-name">${name}</div>
        <div class="cc-meta">📱 ${phone?'+'+phone:'No phone'}</div>
        ${tags?`<div class="cc-tags">${tags}</div>`:''}
      </div>
      <a class="wa-btn" href="${link}" target="_blank" onclick="markSent(${i},this)">
        <svg viewBox="0 0 24 24"><path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347zM12 0C5.373 0 0 5.373 0 12s5.373 12 12 12 12-5.373 12-12S18.627 0 12 0zm0 22C6.486 22 2 17.514 2 12S6.486 2 12 2s10 4.486 10 10-4.486 10-10 10z"/></svg>
        Open
      </a>`;
    list.appendChild(card);
  });

  document.getElementById('cntBadge').textContent=`${pool.length} contact${pool.length!==1?'s':''}`;

  if(notFound.length){
    const wb=document.getElementById('warnBox');
    wb.textContent=`⚠️ Not found in roster: ${notFound.map(n=>n.charAt(0).toUpperCase()+n.slice(1)).join(', ')}`;
    wb.classList.add('on');
  }else{
    document.getElementById('warnBox').classList.remove('on');
  }

  document.getElementById('results').classList.add('on');
  document.getElementById('results').style.display='block';
  document.getElementById('acc2').classList.add('done');
  document.getElementById('acc3').classList.add('done');
  setTimeout(()=>document.getElementById('results').scrollIntoView({behavior:'smooth',block:'start'}),80);
}

// ── MARK SENT ───────────────────────────────────
function markSent(i,btn){
  if(imgDataUrl)copyImg(imgDataUrl);
  setTimeout(()=>{
    const c=document.getElementById(`cc${i}`);
    if(c)c.classList.add('sent');
    if(btn){btn.textContent='✓ Opened';btn.style.pointerEvents='none';}
  },700);
}

// ── COPY IMG ────────────────────────────────────
async function copyImg(dataUrl){
  try{
    const blob=await(await fetch(dataUrl)).blob();
    await navigator.clipboard.write([new ClipboardItem({[blob.type]:blob})]);
  }catch{}
}

// ── SEND ALL ────────────────────────────────────
async function sendAll(){
  if(!waLinks.length)return;
  const btn=document.getElementById('saBtn');
  const track=document.getElementById('progTrack');
  const fill=document.getElementById('progFill');
  btn.disabled=true;btn.textContent='Sending…';
  track.classList.add('on');
  for(let i=0;i<waLinks.length;i++){
    if(imgDataUrl)await copyImg(imgDataUrl);
    window.open(waLinks[i],'_blank');
    fill.style.width=((i+1)/waLinks.length*100)+'%';
    document.getElementById(`cc${i}`)?.classList.add('sent');
    await new Promise(r=>setTimeout(r,2000));
  }
  btn.textContent='✅ All Done!';
}
