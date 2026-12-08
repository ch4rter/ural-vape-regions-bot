'use strict';
const $ = id => document.getElementById(id);
const tg = window.Telegram?.WebApp;
const auth = tg?.initData || '';
let state, owner, historyRows = [], currentMonth, activeTab = 'overview', poll, dirty = false, loadSequence = 0;
const rub = value => new Intl.NumberFormat('ru-RU', {maximumFractionDigits:2}).format(Number(value)) + ' ₽';
const fmt = value => new Intl.NumberFormat('ru-RU', {maximumFractionDigits:1}).format(value);
const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const monthName = m => new Date(m+'-01T12:00:00').toLocaleDateString('ru-RU',{month:'long',year:'numeric'});
let noticeTimer;
function notify(text) { clearTimeout(noticeTimer);$('notice').textContent=text; $('notice').hidden=false;noticeTimer=setTimeout(clearNotice,6500); }
function clearNotice() { $('notice').hidden=true; }
async function api(path, body) {
  const response = await fetch('/api/'+path, {method:body?'POST':'GET', headers:{'Authorization':'tma '+auth, ...(body?{'Content-Type':'application/json'}:{})}, ...(body?{body:JSON.stringify(body)}:{})});
  const result = await response.json();
  if (!response.ok) throw new Error(result.error || 'Сервис временно недоступен.');
  return result;
}
function context() { return {owner:state.owner, month:state.month, version:state.version}; }
function tab(name) {
  activeTab=name;
  for (const section of document.querySelectorAll('.view')) section.hidden=section.id!==name;
  for (const button of document.querySelectorAll('.salary-tabs button')) {button.classList.toggle('active',button.dataset.tab===name);button.setAttribute('aria-pressed',String(button.dataset.tab===name));}
  tg?.BackButton?.[name==='overview'?'hide':'show']();
  if (name==='history') renderHistory();
}
document.querySelectorAll('[data-tab]').forEach(button=>button.addEventListener('click',()=>tab(button.dataset.tab)));
$('salary-home').addEventListener('click',()=>{tab('overview');window.scrollTo(0,0);});
tg?.BackButton?.onClick(()=>tab('overview'));
function render() {
  const r=state.result, fetched=Boolean(r.updated_at);
  $('manager').textContent=state.channel;
  $('salary').textContent=fetched?rub(r.salary):'80 000 ₽';
  $('premium').textContent=fetched?rub(r.premium):'—';
  $('closed-badge').textContent=state.closed?'Зафиксировано':'';
  $('closed-badge').hidden=!state.closed;
  monthButtons();
  $('revenue').textContent=(fetched?fmt(Number(r.revenue)/1e6):'—')+' / '+fmt(Number(r.plan_total)/1e6)+' млн ₽';
  $('updated').textContent=state.refreshing?'Загружаем отгрузки. Можно продолжать работу…':fetched?'Обновлено '+new Date(r.updated_at).toLocaleString('ru-RU',{timeZone:'Europe/Moscow',day:'2-digit',month:'2-digit',hour:'2-digit',minute:'2-digit'})+' МСК':'Отгрузки ещё не загружены. Нажмите «Обновить расчёт».';
  $('refresh').disabled=state.closed || state.refreshing || !state.classification;
  $('refresh').textContent=state.refreshing?'Расчёт обновляется…':'Обновить расчёт';
  $('actual-value').textContent=state.actual===null?'Не указана':rub(state.actual);
  $('actual-comment').textContent=state.comment || 'Итог руководителя с дополнительными премиями и штрафами.';
  $('actual-open').textContent=state.actual===null?'Зафиксировать зарплату':'Изменить фактическую сумму';
  $('actual-open').disabled=state.refreshing || state.month>currentMonth;
  $('reopen').hidden=!state.closed;
  const warnings=[];
  if(!state.classification) warnings.push('Для этого месяца ещё нет классификации. Загрузите её через премиальный отчёт в боте. Прошлую фактическую зарплату можно внести и без отгрузок.');
  if(state.inherited) warnings.push('Планы и ставки подставлены из предыдущего месяца. Проверьте и сохраните их.');
  if(r.rows.some(row=>!row.configured && !row.readonly && Number(row.revenue)>0)) warnings.push('Для части категорий ставка ещё не задана — премия по ним пока равна нулю.');
  if(r.unknown.length) warnings.push('Есть товары без категории: '+r.unknown.length+'. Они показаны отдельно без начисления премии.');
  if(Math.abs(Number(r.difference))>.01) warnings.push('Суммы документов и товарных строк расходятся на '+rub(r.difference)+'. Проверьте отгрузки перед фиксацией.');
  if(state.closed && !fetched) warnings.push('Сохранена фактическая зарплата без снимка отгрузок. Расчётной суммы в истории пока нет.');
  $('warnings').innerHTML=warnings.map(w=>'<div class="warning">'+esc(w)+'</div>').join('');
  $('contributions').innerHTML=[...r.rows].sort((a,b)=>Number(b.premium)-Number(a.premium)).map(row=>`<div class="contribution"><span>${esc(row.name)}</span><b>${fetched?rub(row.premium):'—'}</b></div>`).join('') || '<p class="hint">Категории появятся после загрузки классификации.</p>';
  if(!dirty) renderCategories();
  if(state.refresh_error) notify(state.refresh_error);
  clearTimeout(poll);
  if(state.refreshing) poll=setTimeout(()=>loadMonth(true),3000);
}
function renderCategories() {
  const r=state.result;
  $('category-list').innerHTML=r.rows.map((row,index)=>{
    const docs=r.documents.filter(d=>Number(d.categories[row.name]||0)!==0);
    const percent=Number(row.plan)>0?Number(row.revenue)/Number(row.plan)*100:0;
    return `<article class="category" data-index="${index}"><div class="category-head"><h2>${esc(row.name)}</h2><b class="earned">${rub(row.premium)}</b></div><p class="hint">Выручка ${rub(row.revenue)}</p><div class="fields"><label>План, ₽<input class="plan-input" inputmode="decimal" type="text" maxlength="15" value="${esc(row.plan)}" ${state.closed||row.readonly?'disabled':''}></label><label>Ставка, %<input class="rate-input" inputmode="decimal" type="text" maxlength="9" value="${esc(row.rate)}" ${state.closed||row.readonly?'disabled':''}></label></div><div class="progress"><i style="width:${Math.min(100,percent)}%"></i></div><div class="formula"><span>${rub(row.revenue)} × ${fmt(Number(row.rate))}%</span><span>${Number(row.plan)?fmt(percent)+'% плана':'Без плана'}</span></div>${docs.length?`<details class="documents"><summary>Отгрузки · ${docs.length}</summary>${docs.map(d=>`<div class="doc"><strong>${rub(d.categories[row.name])}</strong>№ ${esc(d.name)}<small>${esc(d.date.slice(0,10))} · ${esc(d.client)}</small></div>`).join('')}</details>`:''}</article>`;
  }).join('');
  $('save-settings').disabled=state.closed || !state.classification;
  updateDraft(false);
}
function numeric(raw) { const n=Number(String(raw).replaceAll(' ','').replace(',','.')); return Number.isFinite(n)&&n>=0?n:NaN; }
function draft() {
  const settings={};
  document.querySelectorAll('.category').forEach(card=>{
    const row=state.result.rows[Number(card.dataset.index)];
    const plan=numeric(card.querySelector('.plan-input').value), rate=numeric(card.querySelector('.rate-input').value);
    if(!Number.isFinite(plan)||!Number.isFinite(rate)||rate>100||plan>1e11) throw new Error('Проверьте планы и ставки: план неотрицательный, ставка от 0 до 100%.');
    settings[row.name]={plan:String(plan),rate:String(rate)};
  });
  return settings;
}
function updateDraft(mark=true) {
  if(mark) {dirty=true; tg?.enableClosingConfirmation?.();}
  try {
    const settings=draft(); let target=0;
    state.result.rows.forEach((row,index)=>{
      const cfg=settings[row.name]; target+=Number(cfg.plan)*Number(cfg.rate)/100;
      const card=document.querySelector(`.category[data-index="${index}"]`);
      card.querySelector('.earned').textContent=rub(Number(row.revenue)*Number(cfg.rate)/100);
      const pc=Number(cfg.plan)?Number(row.revenue)/Number(cfg.plan)*100:0;
      card.querySelector('.progress i').style.width=Math.min(pc,100)+'%';
      card.querySelector('.formula').innerHTML=`<span>${rub(row.revenue)} × ${fmt(Number(cfg.rate))}%</span><span>${Number(cfg.plan)?fmt(pc)+'% плана':'Без плана'}</span>`;
    });
    $('plan-income').textContent=rub(target);
    $('target-note').textContent=Math.abs(target-200000)<.01?'Планы и ставки соответствуют целевому доходу 200 000 ₽.':'Целевой доход — 200 000 ₽. Отклонение: '+rub(target-200000)+'. Проверьте ставки руководителя.';
  } catch(e) { $('target-note').textContent=e.message; }
}
$('settings-form').addEventListener('input',()=>updateDraft());
$('settings-form').addEventListener('submit',async e=>{
  e.preventDefault(); const b=$('save-settings'); b.disabled=true;
  try {state=await api('settings',{...context(),settings:draft()});dirty=false;tg?.disableClosingConfirmation?.();render();await loadHistory();notify('Планы и ставки сохранены.');}
  catch(e){notify(e.message);}finally{b.disabled=Boolean(state?.closed);}
});
async function loadMonth(quiet=false) {
  const sequence=++loadSequence;
  try { const result=await api('month?owner='+owner+'&month='+$('month').value);if(sequence!==loadSequence)return;state=result;render();if(!result.refreshing) await loadHistory(); }
  catch(e) {if(sequence===loadSequence){if(state)$('month').value=state.month;monthButtons();notify(e.message);}}
}
async function loadHistory() { const target=owner;const result=await api('history?owner='+target);if(target!==owner)return;historyRows=result.rows;renderHistory(); }
function renderHistory() {
  const count=Number($('range').value);
  const end=new Date(currentMonth+'-01T12:00:00');end.setMonth(end.getMonth()-1);
  const months=[];
  for(let i=count-1;i>=0;i--){const d=new Date(end);d.setMonth(d.getMonth()-i);months.push(d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0'));}
  const series=months.map(month=>historyRows.find(r=>r.month===month)||{month,plan:null,revenue:null,salary:null,actual:null});
  const paid=series.filter(r=>r.actual!==null && r.actual!==undefined);
  $('average').textContent=paid.length?rub(paid.reduce((a,r)=>a+Number(r.actual),0)/paid.length):'—';
  $('average-note').textContent=paid.length?`По ${paid.length} заполненным мес. из последних ${count}`:'Добавьте итоговую зарплату за прошлые месяцы';
  $('sales-chart').innerHTML=chart(series,'plan','revenue',1e6,false);
  $('salary-chart').innerHTML=chart(series,'salary','actual',1000,true);
  $('history-list').innerHTML=[...series].reverse().map(r=>`<button class="history-row" data-month="${r.month}"><strong>${esc(monthName(r.month))}<b>${r.actual!==null&&r.actual!==undefined?rub(r.actual):'—'}</b></strong><span>План ${r.plan!==null?rub(r.plan):'—'} · выручка ${r.revenue!==null?rub(r.revenue):'—'}</span><span>Расчётная: ${r.salary!==null?rub(r.salary):'—'}${r.closed?' · зафиксировано':''}</span></button>`).join('');
}
function chart(rows,a,b,unit,guarantee) {
  const W=440,H=210,L=42,R=12,T=16,B=36,plotH=H-T-B,step=(W-L-R)/rows.length;
  const max=Math.max(guarantee?100000:unit,...rows.flatMap(r=>[Number(r[a]||0),Number(r[b]||0)]))*1.18;
  const y=v=>T+plotH*(1-v/max);
  let svg=`<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${guarantee?'Расчётная и фактическая зарплата':'План и фактическая выручка'}">`;
  for(let i=0;i<4;i++){const value=max*i/3;svg+=`<line x1="${L}" x2="${W-R}" y1="${y(value)}" y2="${y(value)}" stroke="#e1e7ee"/><text x="${L-6}" y="${y(value)+4}" text-anchor="end" font-size="11" fill="#66768b">${fmt(value/unit)}</text>`;}
  if(guarantee)svg+=`<line x1="${L}" x2="${W-R}" y1="${y(80000)}" y2="${y(80000)}" stroke="#8d9aaa" stroke-dasharray="4 4"/><text x="${W-R}" y="${y(80000)-5}" text-anchor="end" font-size="10" fill="#66768b">Гарантия 80</text>`;
  rows.forEach((r,i)=>{
    const x=L+step*(i+.5),bw=Math.min(16,step*.28);
    [a,b].forEach((key,j)=>{if(r[key]===null||r[key]===undefined)return;const v=Number(r[key]);svg+=`<rect x="${x+(j?2:-bw-2)}" y="${y(v)}" width="${bw}" height="${Math.max(.5,plotH*v/max)}" rx="2" fill="${guarantee?(j?'#32846d':'#3e6086'):(j?'#3e6086':'#c5ceda')}"><title>${esc(monthName(r.month))}: ${esc(rub(v))}</title></rect>`;});
    svg+=`<text x="${x}" y="${H-16}" text-anchor="middle" font-size="10" fill="#66768b">${r.month.slice(5)}.${r.month.slice(2,4)}</text>`;
  });
  return svg+'</svg>';
}
$('range').addEventListener('change',renderHistory);
function monthButtons() {
  const input=$('month');
  $('month-prev').disabled=input.value<=input.min;
  $('month-next').disabled=input.value>=input.max;
}
async function selectMonth(value) {
  const input=$('month');
  if(!/^20\d{2}-(0[1-9]|1[0-2])$/.test(value)||value<input.min||value>input.max){input.value=state.month;monthButtons();return false;}
  if(dirty&&!confirm('Перейти без сохранения изменений?')){input.value=state.month;return false;}
  dirty=false;tg?.disableClosingConfirmation?.();clearTimeout(poll);input.value=value;monthButtons();await loadMonth();return true;
}
function shiftMonth(delta) {
  const [year,month]=$('month').value.split('-').map(Number);
  const date=new Date(year,month-1+delta,1);
  return selectMonth(date.getFullYear()+'-'+String(date.getMonth()+1).padStart(2,'0'));
}
$('month-prev').addEventListener('click',()=>shiftMonth(-1));
$('month-next').addEventListener('click',()=>shiftMonth(1));
$('history-list').addEventListener('click',async e=>{const b=e.target.closest('[data-month]');if(b&&await selectMonth(b.dataset.month)){tab('overview');window.scrollTo(0,0);}});
$('month').addEventListener('change',()=>selectMonth($('month').value));
$('owner').addEventListener('change',async()=>{if(dirty&&!confirm('Перейти без сохранения изменений?')){$('owner').value=owner;return;}owner=Number($('owner').value);dirty=false;clearTimeout(poll);await loadMonth();});
$('refresh').addEventListener('click',async()=>{clearNotice();$('refresh').disabled=true;try{state=await api('refresh',context());render();}catch(e){notify(e.message);$('refresh').disabled=false;}});
$('actual-open').addEventListener('click',()=>{if(dirty){notify('Сначала сохраните планы и ставки.');return;}$('actual-input').value=state.actual ?? '';$('comment-input').value=state.comment;$('actual-dialog').showModal();});
$('actual-cancel').addEventListener('click',()=>$('actual-dialog').close());
$('actual-form').addEventListener('submit',async e=>{e.preventDefault();const button=e.submitter;button.disabled=true;try{state=await api('actual',{...context(),actual:$('actual-input').value,comment:$('comment-input').value});$('actual-dialog').close();render();await loadHistory();notify('Фактическая зарплата и снимок расчёта сохранены.');}catch(e){notify(e.message);}finally{button.disabled=false;}});
$('reopen').addEventListener('click',async()=>{if(!confirm('Открыть расчёт месяца для изменений? Фактическая выплата сохранится, прежний снимок останется в журнале.'))return;try{state=await api('reopen',context());render();}catch(e){notify(e.message);}});
async function init() {
  tg?.ready();tg?.expand();
  try{tg?.setHeaderColor('#eef2f6');tg?.setBackgroundColor('#eef2f6');}catch(_){}
  if(!auth){$('loading').textContent='Откройте «Моя зарплата» в личном чате с @uralvape_bot. Данные доступны только сотрудникам.';return;}
  try {
    const setup=await api('bootstrap');currentMonth=setup.month;owner=setup.user.id;$('month').value=currentMonth;
    if(setup.users.length){$('owner-label').hidden=false;$('owner').innerHTML=setup.users.map(u=>`<option value="${u.id}">${esc(u.name)}</option>`).join('');if(!setup.has_channel) owner=setup.users[0].id;$('owner').value=owner;}
    await loadMonth();if(!state)throw new Error('Не удалось открыть расчёт. Проверьте привязку канала продаж.');
    $('loading').hidden=true;$('app').hidden=false;
  }catch(e){$('loading').textContent=e.message;}
}
init();
