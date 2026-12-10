const select = (s) => document.querySelector(s);
const page = select('#page');
const livePreview = select('#live-preview');
const period = select('#month');
const status = select('#status');
const config = await fetch('/api/config').then(r=>r.json());
const sharedMode = config.shared === true;
const initialMonth = new URLSearchParams(location.search).get('period');
if(sharedMode && /^\d{4}-(0[1-9]|1[0-2])$/.test(initialMonth)) period.value=initialMonth;
let initialState;
if(sharedMode){
  document.querySelector('.local').textContent='Shared close';
  try {
    initialState=await response(await fetch('/api/shared/month?period='+encodeURIComponent(period.value)));
    Object.assign(config,await response(await fetch('/api/shared/config')));
  } catch(error) {
    document.querySelector('header').hidden=true;
    page.innerHTML=`<section class="panel"><h1>RLT staff sign-in</h1>
      <form id="staff-sign-in"><p><label>Email <input type="email" name="email" autocomplete="username" required></label></p>
      <p><label>Password <input type="password" name="password" autocomplete="current-password" required></label></p>
      <button class="action">Sign in</button></form></section>`;
    status.textContent=error.status===401?'':error.message;
    select('#staff-sign-in').addEventListener('submit',async event=>{
      event.preventDefault();
      const form=event.currentTarget;
      const button=form.querySelector('button');
      button.disabled=true;
      try {
        await sharedPost('sign-in',Object.fromEntries(new FormData(form)));
        location.reload();
      } catch(error) {
        status.textContent=error.message;
        button.disabled=false;
      }
    });
    await new Promise(()=>{});
  }
  const signOut=document.createElement('button');
  signOut.type='button';
  signOut.textContent='Sign out';
  document.querySelector('.local').append(' ',signOut);
  signOut.addEventListener('click',async()=>{
    try {
      await sharedPost('sign-out',{});
      location.reload();
    } catch(error) {
      status.textContent=error.message;
    }
  });
}
const tabs = ['FOB jobs','PowerPoint','Rates','Commodity billing','Reconciliation','Warehouse P&L','Cost by GL','Final reports'];
let fobView='job_matrix';
let tab = 'FOB jobs', view = 'warehouse_issues', runData, reviewId, workingId, finalId, busy = false, confirmed = false, finalReportEnd = '';
const files = {};
let journalDraft = {amounts:{},bc1:'',bc2:'1',date:''};
const labels = {fob:config.samples.fob};
let finalSourceOpen=false;
let liveSlideIndex=0;
let previewFormat='excel', previewSheet='pnl';
const saved = sharedMode ? {} : JSON.parse(localStorage.getItem('rlt-preview-close') || '{}');
if(saved.fobView==='jobs')fobView='jobs';
if(saved.previewFormat==='powerpoint')previewFormat='powerpoint';
if(Object.hasOwn(config.headers,saved.previewSheet))previewSheet=saved.previewSheet;
if(Number.isInteger(saved.liveSlideIndex))liveSlideIndex=saved.liveSlideIndex;
if(saved.month)period.value=saved.month;
const route=new URLSearchParams(location.hash.slice(1));
const activeTab=route.get('tab')??saved.tab;
const activeView=route.get('view')??saved.view;
if(tabs.includes(activeTab))tab=activeTab;
if(tab==='Reconciliation' && route.get('view')==='commodity_billing')tab='Commodity billing';
if(activeView!=='commodity_billing' && Object.hasOwn(config.headers,activeView))view=activeView;
Object.assign(files,saved.files);
Object.assign(labels,saved.labels);
({reviewId,workingId,finalId}=saved);
confirmed=saved.confirmed===true;
finalReportEnd=saved.finalReportEnd??'';
if(saved.journalDraft)journalDraft=saved.journalDraft;
if(!sharedMode && reviewId){
  try{
    const value=await response(await fetch(`/api/runs/${reviewId}`));
    if(value.result.month===period.value)runData=value.result;
  } catch {
    reviewId=workingId=finalId=null;
    status.textContent='The previous results are unavailable. Run the close again with your saved uploads.';
  }
}
function saveClose(){
  const route=new URLSearchParams({tab});
  if(tab==='Reconciliation')route.set('view',view);
  if(location.hash!==`#${route}`)history.replaceState(null,'',`#${route}`);
  if(sharedMode){
    const url=new URL(location.href);
    url.searchParams.set('period',period.value);
    if(url.href!==location.href) history.replaceState(null,'',url);
    return;
  }
  localStorage.setItem('rlt-preview-close',JSON.stringify({month:period.value,tab,view,files,labels,reviewId,workingId,finalId,confirmed,finalReportEnd,journalDraft,previewFormat,previewSheet,liveSlideIndex,fobView}));
}
const warehouseAssignments = sharedMode ? {} : JSON.parse(localStorage.getItem('rlt-preview-warehouses') || '{}');
const ratesByMonth = sharedMode ? {} : JSON.parse(localStorage.getItem('rlt-preview-rates') || '{}');
for(const rows of Object.values(ratesByMonth)){
  const equipment=rows.find(row=>row[0]==='TPA' && row[2]==='6340115' && row[3]==='Lift-on/lift-off' && row[5]==='Container');
  if(equipment)equipment[3]='Equipment TPA';
  const bagging=rows.find(row=>row[0]==='MOFED' && row[1]==='SULPHUR' && row[2]==='' && row[3]==='Bagging labour');
  if(bagging)bagging[2]='6360005';
}
if(!sharedMode)localStorage.setItem('rlt-preview-rates',JSON.stringify(ratesByMonth));
const esc = v => String(v ?? '').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const numberFormat = new Intl.NumberFormat('en',{maximumFractionDigits:2,minimumFractionDigits:2});
const amount = n => n<0 ? `(${numberFormat.format(-n)})` : numberFormat.format(n);
const rates = () => ratesByMonth[period.value] ??= structuredClone(config.rates);
let revisions=[], selectedRevision=null, ratesDirty=false;
async function sharedPost(action,data){
  return response(await fetch('/api/shared/'+action,{
    method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)
  }));
}
function selectRateRevision(id){
  selectedRevision=id||null;
  ratesByMonth[period.value]=structuredClone(revisions.find(row=>row.id===id)?.payload.rates ?? config.rates);
  ratesDirty=false;
}
async function openSharedMonth(state){
  state ??= await response(await fetch('/api/shared/month?period='+encodeURIComponent(period.value)));
  for(const slot of ['gl','fob','final']){
    files[slot]=state[slot]?.id;
    labels[slot]=state[slot]?.payload.name;
  }
  config.history=state.history;
  revisions=state.rates;
  selectRateRevision(revisions[0]?.id);
  workingId=state.working_run?.id;
  finalId=state.final_run?.id;
  reviewId=state.latest_run?.id;
  if(reviewId){
    runData=(await response(await fetch(`/api/runs/${reviewId}`))).result;
    warehouseAssignments[period.value]=runData.warehouse_assignments??{};
  }
  status.textContent=reviewId?'Showing the latest saved close. Refresh to use newly selected inputs.':'';
}
function sharedRateControls(){
  return `<div class="controls"><label>Saved revision <select id="rate-revision">
    <option value="" ${revisions.length?'disabled':''} ${selectedRevision?'':'selected'}>Default rates</option>
    ${revisions.map(row=>`<option value="${esc(row.id)}" ${row.id===selectedRevision?'selected':''}>${esc(new Date(row.created_at).toLocaleString())}</option>`).join('')}
    </select></label><button class="action" data-action="save-rates">Save rate revision</button></div>`;
}
const note = (text,warn=false) => `<p class="note ${warn?'warn':''}">${esc(text)}</p>`;
function title(head, subtitle) {
  return `<div class="intro"><h1>${esc(head)}</h1><p>${esc(subtitle)}</p></div>`;
}
const tablePrefs = new Map();
const collator = new Intl.Collator(undefined,{numeric:true,sensitivity:'base'});
let activeTable;
function table(key, rows, editable = false) {
  const journal = key==='proposed' && tab==='Reconciliation' && runData && !runData.final && period.value>='2026-11';
  if(journal) rows=rows.map(row=>[...row,journalDraft.amounts[`${row[0]}|${row[3]}`]??'']);
  const revenue = key==='revenue';
  if(revenue) rows=rows.map(row=>{
    const quantity=row[5];
    const perUnit=total=>quantity && Number.isFinite(total) ? total/quantity : null;
    return [...row, perUnit(row[7]), perUnit(row[8])];
  });
  const headers = journal ? [...config.headers[key],'Approved USD'] :
    revenue ? [...config.headers[key],'Posted USD per unit','Expected USD per unit'] : config.headers[key];
  const prefs = tablePrefs.get(key) ?? {filters:{}, query:'', sort:-1, direction:1};
  tablePrefs.set(key,prefs);
  activeTable = {rows,headers,prefs};
  const columnOrder=headers.map((_,index)=>index);
  if(key==='warehouse_issues')columnOrder.unshift(columnOrder.pop());
  if(revenue){
    const [postedRate,expectedRate]=columnOrder.splice(-2);
    columnOrder.splice(8,0,postedRate,expectedRate);
  }
  activeTable.key = key;
  activeTable.columnOrder = columnOrder;
  const body = rows.map((row,index) => `<tr data-row="${index}">${columnOrder.map(col=>{const v=row[col]; return `<td data-column="${col}">${editable && col===6
    ? `<input type="number" min="0" step="any" data-rate="${index}" aria-label="${esc(row.slice(0,6).join(' '))}" value="${esc(v)}" placeholder="Pending">`
    : key==='warehouse_issues' && col===6 && tab==='Reconciliation'
      ? `<select data-assignment="${esc(row[7])}" aria-label="Assign warehouse for ${esc(row[2] || row[1])} on ${esc(row[0])}"><option value="">Unassigned</option>${['TPA','AZIMIO','MOFED'].map(site=>`<option ${(warehouseAssignments[period.value]?.[row[7]]??v)===site?'selected':''}>${site}</option>`).join('')}</select>`
      : journal && col===8
        ? `<input type="number" step="0.01" inputmode="decimal" data-journal-amount="${esc(`${row[0]}|${row[3]}`)}" aria-label="Approved USD for ${esc(row[0])}, account ${esc(row[3])}" value="${esc(v)}" placeholder="Skip">`
        : esc(typeof v==='number' ? amount(v):v)}</td>`}).join('')}</tr>`).join('');
  const facets = key==='commodity_billing' ? ['Billing Type','Service','Type'] :
    editable ? ['Warehouse','Commodity','GL','Basis'] : ['Warehouse','Source warehouse','Commodity','GL','Account','Cost GL','Status','Job status','Area','Invoice status','Invoice month','Invoice GL date'];
  const filters = facets.flatMap(label=>{
    const col=headers.indexOf(label);
    if(col<0)return [];
    const values=[...new Set(rows.map(row=>String(row[col] ?? '')).filter(Boolean))].sort(collator.compare);
    if((!values.length && !label.startsWith('Invoice')) || (values.length>60 && label!=='Invoice GL date'))return [];
    if(!values.includes(prefs.filters[col])) delete prefs.filters[col];
    const id=`filter-${col}`;
    return [`<label class="filter-control" for="${id}">${esc(editable && label==='Basis'?'Billing type':label)}<select id="${id}" data-filter-column="${col}" name="${id}">
      <option value="">Any</option>${values.map(value=>`<option value="${esc(value)}" ${prefs.filters[col]===value?'selected':''}>${esc(editable && col===1 && value==='All'?'All commodities':value)}</option>`).join('')}</select></label>`];
  });
  return `<div class="controls filters ${editable?'rate-filters':''}" role="group" aria-label="Table filters">
    ${editable?filters[0]??'':''}
    ${editable?`<label class="filter-control" for="rate-type">Rate type<select id="rate-type" name="rate-type">
      ${[['','All rates'],['cost','Costs'],['revenue','Revenue'],['pending','Needs confirmation']].map(([value,label])=>`<option value="${value}" ${(prefs.rateType??'')===value?'selected':''}>${label}</option>`).join('')}
    </select></label>`:''}
    ${(editable?filters.slice(1):filters).join('')}
    <label class="filter-control filter-search" for="filter-query">Search<input id="filter-query" name="search" type="search" placeholder="${editable?'Search rates':'Search all columns'}" value="${esc(prefs.query)}"></label>
    <button type="button" class="secondary" data-clear-filter>Clear filters</button>
    <button type="button" class="secondary" data-action="export-table">Export visible CSV</button>
    <span id="row-count" class="small" role="status"></span>
    ${editable?`<button type="button" class="rate-pending" data-rate-pending aria-pressed="${prefs.rateType==='pending'}">${rows.filter(row=>row[6]===null).length} need confirmation</button>`:''}</div>
    <div class="scroll ${editable?'rates-table':key==='warehouse_issues'?'warehouse-table':key==='job_matrix'?'fob-workbook-table':''}" tabindex="0" role="region" aria-label="${key==='warehouse_issues'?'Warehouse exceptions':esc(key)}">
    <table><thead>${key==='job_matrix'&&config.fob_groups?`<tr class="fob-column-groups">${config.fob_groups.map(([label,cols])=>`<th scope="colgroup" colspan="${cols.length}">${esc(label)}</th>`).join('')}</tr>`:''}<tr>${columnOrder.map(col=>`<th scope="col" data-column="${col}"><button type="button" data-sort="${col}">${esc(headers[col])}<span aria-hidden="true"></span></button></th>`).join('')}</tr></thead>
    <tbody>${body}</tbody></table></div><p id="empty-table" class="note" hidden>No rows match these filters.</p>`;
}
function matchesRateType(row, type){
  const revenue=String(row[2]).startsWith('71');
  return type==='revenue'?revenue:type==='cost'?!revenue:type==='pending'?row[6]==null:true;
}
function syncRateFilters(rows,prefs){
  let eligible=rows.filter(row=>matchesRateType(row,prefs.rateType) && (!prefs.filters[0]||row[0]===prefs.filters[0]));
  for(const col of [1,2,5]){
    const dropdown=select(`[data-filter-column="${col}"]`);
    if(!dropdown)continue;
    const options=[...new Set(eligible.map(row=>String(row[col]??'')).filter(Boolean))].sort(collator.compare);
    if(!options.includes(prefs.filters[col]))delete prefs.filters[col];
    if([...dropdown.options].slice(1).map(o=>o.value).join('|')!==options.join('|')){
      dropdown.innerHTML='<option value="">Any</option>'+options.map(value=>`<option value="${esc(value)}">${esc(value==='All'?'All commodities':value)}</option>`).join('');
    }
    dropdown.value=prefs.filters[col]??'';
    dropdown.disabled=!options.length;
    if(prefs.filters[col])eligible=eligible.filter(row=>String(row[col])===prefs.filters[col]);
  }
}
function refreshTable(reorder = false) {
  const tbody = select('.scroll tbody');
  if (!tbody || !activeTable) return;
  const {rows,prefs} = activeTable;
  const nodes = [...tbody.rows];
  const query = prefs.query.trim().toLocaleLowerCase();
  if(select('#rate-type'))syncRateFilters(rows,prefs);
  const filters=Object.entries(prefs.filters);
  let count = 0;
  for (const node of nodes) {
    const row = rows[Number(node.dataset.row)];
    node.hidden = !matchesRateType(row,prefs.rateType) || !filters.every(([col,value])=>String(row[col] ?? '')===value)
      || !row.slice(0,activeTable.headers.length).some(v=>String(v ?? '').toLocaleLowerCase().includes(query));
    if (!node.hidden) count++;
  }
  if (reorder && prefs.sort >= 0) {
    const value = node => rows[Number(node.dataset.row)][prefs.sort];
    nodes.sort((a,b)=>{
      const x=value(a), y=value(b);
      if (x==null || y==null) return x==null ? (y==null ? 0 : 1) : -1;
      const cmp = typeof x==='number' && typeof y==='number' ? x-y : collator.compare(String(x),String(y));
      return prefs.direction*cmp || Number(a.dataset.row)-Number(b.dataset.row);
    });
    for (const node of nodes) tbody.append(node);
  }
  for (const th of [...tbody.parentElement.tHead.rows].at(-1).cells) {
    if (Number(th.dataset.column)===prefs.sort) th.setAttribute('aria-sort',prefs.direction===1?'ascending':'descending');
    else th.removeAttribute('aria-sort');
  }
  select('#empty-table').hidden=count>0;
  select('#row-count').textContent = `${count.toLocaleString()} of ${rows.length.toLocaleString()} rows`;
}
function upload(slot,title,description) {
  return `<section class="panel upload"><div><h2>${esc(title)}</h2><p>${esc(description)}</p>${labels[slot]?`<strong>${esc(labels[slot])}</strong>`:''}</div><label for="upload-${slot}">Choose .xlsx file</label><input id="upload-${slot}" name="${slot}" type="file" data-upload="${slot}" accept=".xlsx"></section>`;
}
function topUpload(slot,label){
  const selected=slot==='history'?config.history.join(', '):labels[slot];
  return `<label class="quick-upload" for="upload-${slot}" title="${esc(selected||label)}">
    ${esc(label)}<input id="upload-${slot}" type="file" name="${slot}" data-upload="${slot}" accept=".xlsx"></label>`;
}
function slideContent(slide,index){
  const [title,lines,rows,layout]=slide;
  const financial=layout==='pnl';
  const table=rows?`<div class="slide-table-scroll" tabindex="0" role="region" aria-label="${esc(title)} table">
      <table class="slide-table"><thead><tr>${rows[0].map(label=>`<th scope="col"${label==='Total'?' class="slide-total"':''}>${esc(label)}</th>`).join('')}</tr></thead>
      <tbody>${rows.slice(1).map(row=>`<tr${financial&&row[0]==='Net P&L'?' class="slide-net"':''}>${row.map(value=>`<td>${esc(value)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`:'';
  const content=financial?`<div class="slide-financial">${table}<section class="slide-comments"><h4>Comments</h4>${lines.map(line=>`<p>${esc(line)}</p>`).join('')}</section></div>`
    :rows?`<p>${esc(lines[0])}</p>${table}`
    :index?`<ul>${lines.map(line=>`<li>${esc(line)}</li>`).join('')}</ul>`:lines.map(line=>`<p>${esc(line)}</p>`).join('');
  return `<h3>${esc(title)}</h3>${content}`;
}
function reportPreview(mode){
  if(!runData)return '';
  const result=runData;
  const formatInView=mode??previewFormat;
  const previewTabs=['excel','powerpoint'].map(format=>`<button type="button" class="${format===previewFormat?'primary':'secondary'}" data-preview-format="${format}" aria-pressed="${format===previewFormat}">${format==='excel'?'Excel preview':'PowerPoint preview'}</button>`).join('');
  const scope=result.report_end
    ? `${result.partial_period?'Partial period':'Full month'} · ${result.report_start} to ${result.report_end}`
    : `Latest posting · ${result.through}`;
  const pending=result.warehouse_issues.filter(row=>!row[6]).length;
  const sheets={pnl:'Warehouse P&L',cost_gl:'Cost by GL',job_matrix:'FOB job matrix',jobs:'FOB jobs',combined_revenue:'Revenue checks',revenue:'Revenue posting lines',costs:'Cost review',reversals:'Reversals',warehouse_issues:'Warehouse exceptions',issues:'GL vs FOB',proposed:'Adjustment review',rates:'Rate snapshot'};
  let content,links;
  if(formatInView==='excel'){
    content=`<label class="preview-sheet" for="preview-sheet">Worksheet <select id="preview-sheet">
      ${Object.entries(sheets).map(([key,label])=>`<option value="${key}" ${key===previewSheet?'selected':''}>${esc(label)}</option>`).join('')}
      </select></label>`+table(previewSheet,result[previewSheet]);
    links=result.final && finalId?`<a class="action" href="/api/export/${finalId}/xlsx">Download Excel</a>`:
      workingId?`<a class="action" href="/api/export/${workingId}/xlsx">Download Working GL</a>`:'';
  }else{
    const slides=result.slides??[];
    const costIndex=slides.findIndex(slide=>slide[2] && slide[3]!=='pnl');
    content=slides.length?`<div class="controls deck-index"><span>${slides.length} slides</span>
      ${costIndex>=0?`<a href="#slide-preview-${costIndex+1}" data-jump-slide="${costIndex+1}">Jump to costs by GL</a>`:''}</div>
      <div class="slide-deck">${slides.map((slide,index)=>`<section class="slide-preview ${index===0?'cover-slide':''}" id="slide-preview-${index+1}">
      <img class="slide-logo" src="/report-logo.png" alt="Reload Logistics"><span class="slide-number">${index+1}</span>${slideContent(slide,index)}</section>`).join('')}</div>`
      :note('Run the close again to prepare the slide preview.');
    const deckId=result.final?finalId:workingId;
    links=deckId?`<a class="action" href="/api/export/${deckId}/pptx">Download ${result.month<'2026-11'?'historical ':result.final?'':'draft '}PowerPoint</a>`:'';
  }
  return `<section class="report-preview" aria-labelledby="report-preview-title">
    <div class="preview-heading"><div><h2 id="report-preview-title"> ${result.month<'2026-11'?'Historical report preview':result.final?'Confirmed report preview':'Draft report preview'}</h2><p>${esc(scope)}</p></div>${mode?'':`<div class="controls" role="group" aria-label="Report format">${previewTabs}</div>`}</div>
    ${!result.final && pending?note(`${pending} warehouse items still need assignment. The draft P&L excludes those items.`,true):''}
    ${content}
    ${links?`<div class="controls">${links}</div>`:''}</section>`;
}
function renderLivePreview(){
  const result=runData;
  const show=result && ['Rates','Reconciliation','Warehouse P&L'].includes(tab);
  livePreview.hidden=!show;
  livePreview.parentElement.classList.toggle('has-live-preview',Boolean(show));
  if(!show){
    livePreview.innerHTML='';
    return;
  }
  const slides=result.slides??[];
  const index=Math.min(Math.max(liveSlideIndex,0),slides.length-1);
  const slide=slides[index];
  const pending=result.warehouse_issues.filter(row=>!row[6]).length;
  const stale=!workingId&&!finalId;
  const scope=result.report_end?`${result.report_start} to ${result.report_end}`:`Latest posting ${result.through}`;
  livePreview.innerHTML=`<div class="live-preview-heading"><div><h2>Report previews</h2><p>${esc(result.final?'Confirmed GL':'Draft GL')} · ${esc(scope)}</p></div></div>
    ${stale?`<div class="live-preview-state"><p>Changes are saved. The preview still shows the last run.</p>
    <button type="button" class="secondary" data-action="refresh-preview">Refresh preview</button></div>`:''}
    ${pending?`<p class="live-preview-warning">${pending} warehouse items still need assignment.</p>`:''}
    <section class="live-preview-section" aria-labelledby="live-excel-title">
      <h3 id="live-excel-title">Excel · Warehouse P&amp;L</h3>
      <div class="live-excel-table" tabindex="0" role="region" aria-label="Excel warehouse P&L preview"><table><thead><tr>
        <th scope="col">Warehouse</th><th scope="col">Revenue</th><th scope="col">Total costs</th><th scope="col">Net</th>
        </tr></thead><tbody>${result.pnl.map(([site,revenue,cost,other,net])=>`<tr>
        <th scope="row">${esc(site)}</th><td>${amount(revenue)}</td><td>${amount(cost+other)}</td><td>${amount(net)}</td></tr>`).join('')}</tbody></table></div>
    </section>
    <section class="live-preview-section" aria-labelledby="live-powerpoint-title">
      <h3 id="live-powerpoint-title">PowerPoint</h3>
      ${slide?`<div class="live-slide">${slideContent(slide,index)}</div>
        <div class="live-slide-controls"><button type="button" class="secondary" data-live-slide="-1" ${index===0?'disabled':''}>Previous</button>
        <span>Slide ${index+1} of ${slides.length}</span><button type="button" class="secondary" data-live-slide="1" ${index===slides.length-1?'disabled':''}>Next</button></div>`
        :'<p>Run the close again to prepare the slides.</p>'}
    </section>
    <button type="button" class="secondary live-full-preview" data-tab="Final reports">Open full report previews</button>`;
}
function render() {
  if(select('.report-source'))finalSourceOpen=select('.report-source').open;
  saveClose();
  select('nav').innerHTML=tabs.map(name=>`<button data-tab="${name}" ${name===tab?'aria-current="page"':''}>${name}</button>`).join('');
  select('#quick-uploads').innerHTML=topUpload('gl','Upload GL')+topUpload('fob','Upload FOB')+topUpload('history','Upload history');
  if(tab==='PowerPoint'){
    page.innerHTML=title('PowerPoint','Preview the slides for the selected close.')
      +(runData?reportPreview('powerpoint'):note('Upload the current-month GL to prepare the slides.'));
  } else if(tab==='Rates'){
    page.innerHTML=title('Rates',`Edit rates for ${period.value}. The next close run uses the saved rates for this month.`)+(sharedMode?sharedRateControls():'')+table('rates',rates(),true);
  } else if(tab==='Commodity billing'){
    const rows=config.commodity_billing??[];
    page.innerHTML=title('Commodity billing','These billing rules apply across close periods.')
      +note('Revenue checks use the commodity billing type when the FOB quantity does not match a billing unit and a corresponding USD rate is configured.')
      +(rows.length?table('commodity_billing',rows):note('The commodity billing list has not been configured.'));
  } else if(tab==='Reconciliation'){
    const views={warehouse_issues:'Warehouse exceptions',issues:'GL vs FOB',combined_revenue:'Revenue rates',revenue:'Revenue posting lines',costs:'Cost review',reversals:'Reversals',cost_reversal_review:'Cost reversal review',human_review:'Human review',earlier_revenue:'Earlier revenue',proposed:'Adjustment review'};
    page.innerHTML=title('Reconciliation','Review differences and source evidence before making adjustments.')
      +`<div class="controls">${Object.entries(views).map(([key,label])=>{
        const count=runData?.[key]?.length;
        return `<button class="${key===view?'primary':'secondary'}" data-view="${key}">${label}${count===undefined?'':` · ${count}`}</button>`;
      }).join('')}</div>`
      +(runData && view==='warehouse_issues' ? `<section class="panel warehouse-actions">
        <div><h2>Warehouse assignments</h2><p id="assignment-count" role="status"></p><p>Edit the table or fill the <strong>Assign to</strong> column in Excel. Imported assignments are ready to review before you apply them.</p></div>
        <div class="controls"><button type="button" class="secondary" data-action="export-fixes">Export fixes</button>
        <label class="import-fixes" for="import-fixes">Import fixes <input id="import-fixes" type="file" accept=".xlsx"></label>
        <button type="button" class="primary" data-action="recheck">Apply assignments</button></div></section>` : '')
      +(runData && !runData.final && period.value>='2026-11' && view==='proposed' ? `<section class="panel">
        <h2>Accrual journal</h2><p>The CSV uses the suggested amounts on visible rows. Enter a different Approved USD amount to override it, or 0 to skip a row. Positive amounts accrue cost. Negative amounts reverse cost. The offset is account 4050002.</p>
        <div class="controls"><label>Posting date <input type="date" required data-journal-field="date" value="${esc(journalDraft.date)}"></label>
        <label>BC1 rate <input type="number" step="any" min="0.000000001" required data-journal-field="bc1" value="${esc(journalDraft.bc1)}"></label>
        <label>BC2 rate <input type="number" step="any" min="0.000000001" required data-journal-field="bc2" value="${esc(journalDraft.bc2)}"></label>
        <button type="button" class="primary" data-action="journal">Download journal CSV</button>
        <label>Reversal date <input type="date" required data-journal-field="reversal_date" min="${nextMonthStart(period.value)}" value="${esc(journalDraft.reversal_date ?? nextMonthStart(period.value))}"></label>
        <button type="button" class="secondary" data-action="reversal-journal">Download reversal CSV</button></div></section>` : '')
      +(view==='combined_revenue' ? note('The benchmark adds the saved USD per tonne rate to the saved USD per container rate divided by 25 tonnes. Tonne-billed jobs show USD/t, including both charges on combined FOB jobs. Container-only jobs show USD/container. The combined tonne benchmark applies to eligible 20-ft and 40-ft general-purpose jobs.')+`<div class="controls"><button class="secondary" data-action="refresh-revenue">Refresh revenue checks</button></div>` : '')
      +(view==='revenue' ? note('Posted USD per unit is the posted amount divided by billing quantity. Expected USD per unit is the expected amount divided by that same quantity, using the applicable saved rate and any billing percentage. A blank means the calculation is unavailable.')+`<div class="controls"><button class="secondary" data-tab="Commodity billing">View commodity billing rules</button><button class="secondary" data-action="refresh-revenue">Refresh revenue checks</button></div>` : '')
      +(runData && !runData.final && Array.isArray(runData.human_review) ? `<div class="controls">
        <button type="button" class="secondary" data-action="export-human-review">Export all human-review rows</button>
        ${runData.reversal_vj.length && !runData.partial_period && period.value>='2026-11' ? `<button type="button" class="secondary" data-action="open-reversal-vj">Reversal VJ · ${runData.reversal_vj.length}</button>` : ''}
        </div>` : '')
      +(runData && view==='cost_reversal_review' ? note('Reviews costs for jobs with earlier revenue and no revenue in the selected month. The net cost band for current invoice evidence is (USD 1,000) through USD 500. The USD 100 absolute cutoff applies to pairs without current invoice evidence.') : '')
      +(runData && view==='cost_reversal_review' && !runData.final && !runData.partial_period && runData.reversal_vj?.length && period.value>='2026-11' ? `<section class="panel">
        <h2>Reversal VJ</h2><p>The export includes all eligible job and GL pairs in this close and balances against account 4050002.</p>
        <div class="controls">
        <label>Reversal date <input type="date" required data-journal-field="reversal_date" min="${nextMonthStart(period.value)}" value="${esc(journalDraft.reversal_date ?? nextMonthStart(period.value))}"></label>
        <label>BC1 rate <input type="number" step="any" min="0.000000001" required data-journal-field="bc1" value="${esc(journalDraft.bc1)}"></label>
        <label>BC2 rate <input type="number" step="any" min="0.000000001" required data-journal-field="bc2" value="${esc(journalDraft.bc2)}"></label>
        <button type="button" class="primary" data-action="reversal-vj">Export reversal VJ</button></div></section>` : '')
      +(runData && Array.isArray(runData[view]) ? table(view,runData[view]) : (runData ? note('Refresh the close to calculate this review.')+`<button type="button" class="secondary" data-action="refresh-preview">Refresh close</button>` : note('Run a working close to see reconciliation results.')));
  } else if(tab==='FOB jobs'){
    page.innerHTML=title('FOB jobs','Matched job totals, margins, and costs per tonne or container.')
      +(period.value<'2026-11'?note('Historical preview. Adjustments and final closes start in November 2026.'):'')
      +(runData?note(runData.invoice_history_complete===false?'Run the close again to include earlier invoices in the saved history.':'Invoice month and date use the latest customer invoice reference found in the handling GL through this close.'):'')
      +(runData?`<div class="controls fob-layout-bar" role="group" aria-label="FOB job view">
        <button type="button" class="${fobView==='job_matrix'?'primary':'secondary'}" data-fob-view="job_matrix" aria-pressed="${fobView==='job_matrix'}">Workbook view</button>
        <button type="button" class="${fobView==='jobs'?'primary':'secondary'}" data-fob-view="jobs" aria-pressed="${fobView==='jobs'}">Compact view</button>
        ${workingId?`<a class="action" href="/api/export/${workingId}/xlsx">Download Working GL</a>`:''}
        ${!runData.final && period.value>='2026-11'?`<button type="button" class="secondary" data-open-journal>Accrual journal</button>`:''}</div>`:'')
      +(runData?table(fobView,runData[fobView]):note(sharedMode?'Upload the GL and FOB workbooks for this period.':'Upload the current-month GL to see job totals. The close uses the saved FOB export until you upload a newer one.'));
  } else if(tab==='Cost by GL'){
    page.innerHTML=title('Cost by GL','Posted cost by warehouse and account, with unit costs based on the rates matrix.')
      +(runData?table('cost_gl',runData.cost_gl):note('Upload a GL or choose a historical month to see costs by account.'));
  } else if(tab==='Warehouse P&L'){
    page.innerHTML=title('Warehouse P&L','Revenue, cost of sales, other P&L costs, and notes by GL warehouse or project.')
      +(runData?.warehouse_issues.some(row=>!row[6])?note('This P&L excludes unresolved warehouse items. Assign them under Reconciliation → Warehouse exceptions.',true):'')
      +note('November is the first comparison baseline.')
      +(runData?table('pnl',runData.pnl):note('Run a working close to see the warehouse P&L.'));
  } else if(period.value<'2026-11'){
    page.innerHTML=title('Historical reports','Final closes start in November 2026.')+reportPreview();
  } else {
    page.innerHTML=title('Final reports','Review the draft after uploading the working files. Confirm the GL to preview the reports you will export.')
      +reportPreview()
      +`<details class="panel report-source" ${!runData||finalSourceOpen?'open':''}><summary>Use a final GL</summary>`
      +upload('final','Final GL','Excel and PowerPoint use this confirmed ledger and the saved rates.')
      +`<div class="controls"><label for="final-report-end">GL report end date</label><input id="final-report-end" type="date" value="${esc(finalReportEnd)}" aria-describedby="report-end-hint"></div>
      <p id="report-end-hint">Fill this in only if the workbook has no reporting date range.</p>
      <p><label><input id="confirmed" type="checkbox" ${confirmed?'checked':''}> Use this GL for the reporting dates it covers.</label></p>
      <button class="primary" data-action="final">Preview final reports</button></details>`;
  }
  document.querySelectorAll('button[data-action],input[data-upload],#import-fixes').forEach(el=>el.disabled=busy);
  refreshTable(true);
  showAssignmentCount();
  renderLivePreview();
}
function showAssignmentCount(){
  const label=select('#assignment-count');
  if(!label)return;
  const rows=runData.warehouse_issues;
  const choices=warehouseAssignments[period.value]??{};
  const assigned=rows.filter(row=>choices[row[7]]??row[6]).length;
  const changed=rows.some(row=>Object.hasOwn(choices,row[7]) && choices[row[7]]!==(row[6]??''));
  label.textContent=`${rows.length-assigned} need assignment · ${assigned} assigned${changed?' · changes ready to apply':''}`;
}
function stageAssignments(choices){
  Object.assign(warehouseAssignments[period.value]??={},choices);
  if(!sharedMode)localStorage.setItem('rlt-preview-warehouses',JSON.stringify(warehouseAssignments));
  workingId=null;
  finalId=null;
  showAssignmentCount();
  renderLivePreview();
  saveClose();
}
function nextMonthStart(month){
  const [year,number]=month.split('-').map(Number);
  return new Date(Date.UTC(year,number,1)).toISOString().slice(0,10);
}
function visibleJournalAmounts(rows, nodes, overrides){
  const amounts={};
  for(const node of nodes){
    const [job,,,account,,,suggestion]=rows[Number(node.dataset.row)];
    if(!/^JOB\d+$/.test(job) || !/^63\d{5}$/.test(account))continue;
    const key=`${job}|${account}`;
    const value=overrides[key] ?? suggestion;
    if(value==null || Number(value)===0)continue;
    amounts[key]=value;
  }
  return amounts;
}
function exportTableCsv(key, headers, rows){
  const cell = value => {
    let text = String(value ?? '');
    if (typeof value === 'string' && /^[\s]*[=+@-]|^[\t\r\n]/.test(text)) text = "'" + text;
    return '"' + text.replaceAll('"','""') + '"';
  };
  const csv = [headers,...rows].map(row=>row.map(cell).join(',')).join('\r\n');
  download(new Blob(['\ufeff',csv],{type:'text/csv;charset=utf-8'}),`RLT_${period.value}_${key}.csv`);
}
async function downloadJournal(reversal, reversalDate, reversalVj = false){
  const nodes=page.querySelectorAll('tbody tr[data-row]:not([hidden])');
  const amounts=reversalVj ? {} : visibleJournalAmounts(activeTable.rows,nodes,journalDraft.amounts);
  if(!reversalVj && !Object.keys(amounts).length)throw new Error('No journal amounts to download for the visible rows.');
  const file=await fetch(`/api/journal/${reviewId}`,{
    method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({...journalDraft,amounts,reversal,reversal_vj:reversalVj,reversal_date:reversalDate})
  });
  if(!file.ok)await response(file);
  download(await file.blob(),`UploadGeneralLedger_${reversal ? reversalDate+(reversalVj?'_Reversal_VJ':'_Reversal') : period.value}.csv`);
  status.textContent=reversal?'Balanced reversal journal downloaded.':'Balanced accrual journal downloaded.';
}
function download(blob,name){
  const url=URL.createObjectURL(blob);
  const link=document.createElement('a');
  link.href=url;
  link.download=name;
  link.click();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
}
async function exportFixes(){
  const file=await fetch(`/api/warehouse-fixes/${reviewId}/export`,{
    method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify(warehouseAssignments[period.value]??{})
  });
  if(!file.ok)await response(file);
  download(await file.blob(),`Warehouse fixes ${period.value}.xlsx`);
  status.textContent='Fixes workbook downloaded.';
}
async function response(res){
  const value=await res.json();
  if(!res.ok){
    const error=new Error(value.error || 'Request failed.');
    error.status=res.status;
    throw error;
  }
  return value;
}
async function execute(final = false, destination = 'FOB jobs'){
  if(sharedMode && ratesDirty)throw new Error('Save the rate revision before refreshing the close.');

  const value=await response(await fetch('/api/run',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({month:period.value,files,rates:sharedMode?undefined:rates(),rate_revision:selectedRevision,warehouse_assignments:warehouseAssignments,final,confirmed,final_report_end:finalReportEnd})}));
  runData=value.result;
  journalDraft={amounts:{},bc1:'',bc2:'1',date:''};
  reviewId=value.id;
  finalId=final?value.id:null;
  workingId=final?workingId:value.id;
  tab=final?'Final reports':destination;
  status.textContent=final?'Final report preview is ready.':destination==='Final reports'?'Draft report preview is ready.':`Working GL ready through ${runData.through}.`;
}
async function perform(message,task){
  if(busy)return;
  busy=true;
  status.textContent=message;
  period.disabled=true;
  render();
  try{await task();}
  catch(error){status.textContent=error.message;}
  finally{busy=false;period.disabled=false;render();}
}
document.addEventListener('click',event=>{
  const jump=event.target.closest('[data-jump-slide]');
  if(jump){
    event.preventDefault();
    select(`#slide-preview-${jump.dataset.jumpSlide}`)?.scrollIntoView({block:'start'});
    return;
  }
  const b=event.target.closest('button');
  if(!b)return;
  if(b.hasAttribute('data-rate-pending')){
    const input=select('#rate-type');
    input.value=input.value==='pending'?'':'pending';
    input.dispatchEvent(new Event('change',{bubbles:true}));
    return;
  }
  if(b.dataset.fobView){fobView=b.dataset.fobView;render();return;}
  if(b.hasAttribute('data-open-journal')){tab='Reconciliation';view='proposed';render();return;}
  if(b.dataset.liveSlide){
    liveSlideIndex+=Number(b.dataset.liveSlide);
    saveClose();
    renderLivePreview();
    const control=livePreview.querySelector(`[data-live-slide="${b.dataset.liveSlide}"]:not(:disabled)`)??livePreview.querySelector('[data-live-slide]:not(:disabled)');
    control?.focus();
    return;
  }
  if(b.dataset.previewFormat){
    previewFormat=b.dataset.previewFormat;
    render();
    return;
  }
  if(b.dataset.sort!==undefined){
    const prefs=activeTable.prefs;
    const column=Number(b.dataset.sort);
    prefs.direction=prefs.sort===column ? -prefs.direction : 1;
    prefs.sort=column;
    refreshTable(true);
    return;
  }
  if(b.hasAttribute('data-clear-filter')){
    Object.assign(activeTable.prefs,{query:'',filters:{},rateType:''});
    if(select('#rate-type')){
      select('#rate-type').value='';
      select('[data-rate-pending]').setAttribute('aria-pressed','false');
    }
    select('#filter-query').value='';
    document.querySelectorAll('[data-filter-column]').forEach(el=>el.value='');
    refreshTable();
    select('#filter-query').focus();
    return;
  }
  if(b.dataset.tab){tab=b.dataset.tab;render();}
  if(b.dataset.view){view=b.dataset.view;render();}
  if(b.dataset.action==='save-rates')perform('Saving rate revision…',async()=>{
    const value=await sharedPost('rates',{month:period.value,rates:rates()});
    const state=await response(await fetch('/api/shared/month?period='+encodeURIComponent(period.value)));
    revisions=state.rates;
    selectRateRevision(value.id);
    status.textContent='Rate revision saved. Refresh the preview to apply it.';
  });
  if(b.dataset.action==='export-table'){
    const {key, headers, rows, columnOrder}=activeTable;
    const visible=[...page.querySelectorAll('tbody tr[data-row]:not([hidden])')].map(node=>
      columnOrder.map(col=>node.querySelector(`td[data-column="${col}"] input, td[data-column="${col}"] select`)?.value ?? rows[Number(node.dataset.row)][col]));
    exportTableCsv(key,columnOrder.map(col=>headers[col]),visible);
    return;
  }
  if(b.dataset.action==='export-human-review'){
    exportTableCsv('human_review',config.headers.human_review,runData.human_review);
    return;
  }
  if(b.dataset.action==='open-reversal-vj'){view='cost_reversal_review';render();return;}
  if(['journal','reversal-journal','reversal-vj'].includes(b.dataset.action)){
    const reversalVj=b.dataset.action==='reversal-vj';
    const reversal=reversalVj || b.dataset.action==='reversal-journal';
    const dateField=page.querySelector(`[data-journal-field="${reversal?'reversal_date':'date'}"]`);
    for(const field of [dateField,...page.querySelectorAll('[data-journal-field="bc1"],[data-journal-field="bc2"]')]){
      if(!field.reportValidity())return;
    }
    perform(reversal?'Preparing the reversal journal…':'Preparing the accrual journal…',()=>downloadJournal(reversal,dateField.value,reversalVj));
  }
  if(b.dataset.action==='export-fixes')perform('Preparing the fixes workbook…',exportFixes);
  if(b.dataset.action==='recheck')perform('Applying warehouse assignments…',()=>execute(false,'Reconciliation'));
  if(b.dataset.action==='refresh-revenue')perform('Refreshing revenue checks…',()=>execute(false,'Reconciliation'));
  if(b.dataset.action==='refresh-preview')perform('Refreshing the report previews…',()=>execute(false,tab));
  if(b.dataset.action==='run')perform('Reconciling current-month transactions…',()=>execute());
  if(b.dataset.action==='final')perform('Preparing the final report preview…',async()=>{
    await execute(true);
    const panel=select('.report-source');
    if(panel)panel.open=false;
  });
});
document.addEventListener('input',event=>{
  const field=event.target.dataset.journalField;
  const key=event.target.dataset.journalAmount;
  if(field) journalDraft[field]=event.target.value;
  if(key){
    if(event.target.value==='')delete journalDraft.amounts[key];
    else journalDraft.amounts[key]=event.target.value;
  }
  if(field || key)saveClose();
  if(event.target.id==='filter-query'){
    activeTable.prefs.query=event.target.value;
    refreshTable();
  }
});
document.addEventListener('change',event=>{
  const el=event.target;
  if(el.dataset.assignment){
    stageAssignments({[el.dataset.assignment]:el.value});
    status.textContent='Assignment saved. Apply assignments to refresh the P&L.';
  }
  if(el.id==='preview-sheet'){previewSheet=el.value;render();}
  if(el.id==='rate-type'){
    activeTable.prefs.rateType=el.value;
    select('[data-rate-pending]').setAttribute('aria-pressed',String(el.value==='pending'));
    refreshTable();
  }
  if(el.dataset.filterColumn!==undefined){
    if(el.value) activeTable.prefs.filters[el.dataset.filterColumn]=el.value;
    else delete activeTable.prefs.filters[el.dataset.filterColumn];
    refreshTable();
  }
  if(el===period){
    if(!period.value){period.value=saved.month||'2026-11';return;}
    runData=null; reviewId=null; workingId=null; finalId=null; confirmed=false; finalReportEnd='';
    if(sharedMode){
      for(const slot of ['gl','fob','final']){delete files[slot];delete labels[slot];}
      revisions=[];selectRateRevision(null);
      perform('Loading the selected reporting month…',()=>openSharedMonth());
    } else if(period.value<'2026-11'||files.gl)perform('Loading the selected reporting month…',()=>execute(false,tab));
    else render();
  }
  if(el.id==='final-report-end'){finalReportEnd=el.value;finalId=null;saveClose();}
  if(el.id==='confirmed'){confirmed=el.checked;finalId=null;render();}
  if(el.id==='rate-revision'){
    selectRateRevision(el.value);
    render();
  }
  if(el.dataset.rate!==undefined){
    if(!el.reportValidity())return;
    rates()[Number(el.dataset.rate)][6]=el.value===''?null:el.valueAsNumber;
    if(!sharedMode)localStorage.setItem('rlt-preview-rates',JSON.stringify(ratesByMonth));
    finalId=null;
    workingId=null;
    const pending=rates().filter(row=>row[6]===null).length;
    select('[data-rate-pending]').textContent=`${pending} need confirmation`;
    refreshTable(true);
    if(sharedMode)ratesDirty=true;
    status.textContent=sharedMode?'Save a rate revision to share these changes.':'Rate saved for this period. Refresh the preview to apply it.';
    renderLivePreview();
    saveClose();
  }
  if(el.id==='import-fixes' && el.files.length){
    const form=new FormData();
    form.append('file',el.files[0]);
    perform('Reading warehouse fixes…',async()=>{
      const value=await response(await fetch(`/api/warehouse-fixes/${reviewId}/import`,{method:'POST',body:form}));
      const count=Object.keys(value.assignments).length;
      if(count)stageAssignments(value.assignments);
      status.textContent=count?`${count} assignments imported. Review them, then apply assignments.`:'No completed assignments to import.';
    });
  }
  if(el.dataset.upload && el.files.length){
    const slot=el.dataset.upload,form=new FormData();
    form.append('file',el.files[0]);
    if(sharedMode){
      form.append('month',period.value);
      form.append('slot',slot);
    }
    perform('Uploading workbook…',async()=>{
      const value=await response(await fetch(slot==='history'?'/api/history':'/api/upload',{method:'POST',body:form}));
      if(slot==='history')config.history=sharedMode?[...config.history,value.name]:value.history;
      else { files[slot]=value.token; labels[slot]=value.name; }
      finalId=null;
      if(slot==='final'){confirmed=false;finalReportEnd='';}
      else {runData=null;reviewId=null;workingId=null;}
      status.textContent=`${value.name} uploaded.`;
      if((slot==='gl'||slot==='fob'||slot==='history')&&(files.gl||period.value<'2026-11')){
        status.textContent='Preparing the draft report preview…';
        await execute(false,tab==='PowerPoint'?'PowerPoint':'FOB jobs');
      }
    });
  }
});
if(sharedMode){
  try { await openSharedMonth(initialState); }
  catch(error){ status.textContent=error.message; }
}
render();
