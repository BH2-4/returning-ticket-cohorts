(function(){
  "use strict";
  const workbook=window.COHORT_DATA;
  const $=(id)=>document.getElementById(id);
  const state={datasetId:"field",orders:[],from:"",to:"",compare:[],age:1,focusCohort:"",toastTimer:null,scenario:""};
  const monthNames=["一月","二月","三月","四月","五月","六月","七月","八月","九月","十月","十一月","十二月"];
  const clone=value=>JSON.parse(JSON.stringify(value));
  const monthOf=date=>String(date).slice(0,7);
  const monthNumber=key=>{const p=key.split("-").map(Number);return p[0]*12+p[1]-1;};
  const monthAt=(key,offset)=>{const n=monthNumber(key)+offset,y=Math.floor(n/12),m=n%12+1;return `${y}-${String(m).padStart(2,"0")}`;};
  const prettyMonth=key=>{const p=key.split("-").map(Number);return `${p[0]}年${String(p[1]).padStart(2,"0")}月`;};
  const compareMonth=(key,other)=>key.slice(0,4)===other.slice(0,4)?`${Number(key.slice(5))}月`:prettyMonth(key);
  const compactMonth=key=>{const p=key.split("-").map(Number);return `${String(p[0]).slice(2)}.${String(p[1]).padStart(2,"0")}`;};
  const ageName=age=>age===1?"次月":`第 ${age} 个月`;
  const ageLong=age=>age===1?"次月":`首购后的第 ${age} 个月`;
  const monthLast=key=>{const p=key.split("-").map(Number);return new Date(p[0],p[1],0).getDate();};
  const esc=value=>String(value).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;","\"":"&quot;","'":"&#39;"}[c]));
  function dataset(){return workbook.datasets.find(d=>d.id===state.datasetId);}
  function completeMonth(key,cutoff){return cutoff>=`${key}-${String(monthLast(key)).padStart(2,"0")}`;}
  function validOrderDate(day){
    if(typeof day!=="string"||!/^\d{4}-\d{2}-\d{2}$/.test(day))return false;
    const at=new Date(day+"T00:00:00Z");
    return Number.isFinite(at.getTime())&&at.toISOString().slice(0,10)===day;
  }
  function prepare(){
    const d=dataset(),unique=[],byTicket=new Map();let duplicateCount=0,conflicts=0,invalid=0;
    for(const raw of state.orders){
      if(!raw||typeof raw.ticket!=="string"||!raw.ticket.trim()||typeof raw.customer!=="string"||!raw.customer.trim()||!validOrderDate(raw.date)){invalid++;continue;}
      if(raw.date>d.observedThrough)continue;
      const row={ticket:raw.ticket.trim(),customer:raw.customer.trim(),date:raw.date};
      if(byTicket.has(row.ticket)){duplicateCount++;const prior=byTicket.get(row.ticket);if(prior.customer!==row.customer||prior.date!==row.date)conflicts++;continue;}
      byTicket.set(row.ticket,row);unique.push(row);
    }
    const first=new Map();
    for(const row of unique){const prev=first.get(row.customer);if(!prev||row.date<prev.date||(row.date===prev.date&&row.ticket<prev.ticket))first.set(row.customer,row);}
    const cohorts=new Map();
    for(const [customer,row] of first){const key=monthOf(row.date);if(!cohorts.has(key))cohorts.set(key,[]);cohorts.get(key).push(customer);}
    const keys=[...cohorts.keys()].sort();
    const cells=new Map();
    for(const cohort of keys){
      const members=new Set(cohorts.get(cohort));
      for(const row of unique){
        if(!members.has(row.customer))continue;
        const age=monthNumber(monthOf(row.date))-monthNumber(cohort);
        if(age<1||age>d.maxAge)continue;
        const key=`${cohort}|${age}`;
        if(!cells.has(key))cells.set(key,new Map());
        const people=cells.get(key);if(!people.has(row.customer))people.set(row.customer,[]);people.get(row.customer).push(row.ticket);
      }
    }
    for(const people of cells.values())for(const tickets of people.values())tickets.sort();
    return {d,unique,first,cohorts,keys,cells,duplicateCount,conflicts,invalid};
  }
  function cell(model,cohort,age){
    const month=monthAt(cohort,age),members=model.cohorts.get(cohort)||[],people=model.cells.get(`${cohort}|${age}`)||new Map();
    return {cohort,age,month,members,people,complete:completeMonth(month,model.d.observedThrough),tickets:[...people.values()].reduce((sum,ids)=>sum+ids.length,0)};
  }
  function visibleKeys(model){return model.keys.filter(key=>key>=state.from&&key<=state.to);}
  function rate(model,cohort,age){const d=cell(model,cohort,age);if(!d.complete||!d.members.length)return null;return d.people.size/d.members.length*100;}
  function notify(message){const t=$("toast");t.textContent=message;t.classList.add("show");clearTimeout(state.toastTimer);state.toastTimer=setTimeout(()=>t.classList.remove("show"),2300);}
  function setDataset(id){
    state.datasetId=id;const d=dataset();state.orders=clone(d.orders);state.from=d.defaultFrom;state.to=d.defaultTo;state.compare=[...d.defaultCompare];state.age=1;state.focusCohort=d.defaultCompare[0]||d.defaultFrom;state.scenario="";render();
  }
  function renderFilterOptions(model){
    const keys=model.keys,from=$("from-month"),to=$("to-month");
    const opts=keys.map(k=>`<option value="${esc(k)}">${esc(prettyMonth(k))}</option>`).join("");
    from.innerHTML=opts;to.innerHTML=opts;
    if(!keys.includes(state.from))state.from=keys[0]||"";if(!keys.includes(state.to))state.to=keys[keys.length-1]||"";
    if(state.from>state.to)state.to=state.from;
    from.value=state.from;to.value=state.to;
  }
  function renderTop(model,visible){
    const d=model.d;
    $("cutoff-label").textContent=d.observedThrough;
    $("dataset-summary").textContent=`${d.label}　·　${model.first.size} 位去重客户　·　${model.unique.length} 张有效票`;
    const notes=[];if(model.duplicateCount)notes.push(`${model.duplicateCount} 张重复票号已折叠`);if(model.conflicts)notes.push(`${model.conflicts} 个冲突票号`);if(model.invalid)notes.push(`${model.invalid} 行输入无效`);if(state.scenario)notes.push(state.scenario);
    $("message").textContent=notes.length?notes.join("　/　"):"先按完整订单历史确定首购月份；上方范围只筛选显示的客群。";
    $("matrix-count").textContent=String(visible.length);
    const select=$("dataset-select");if(select.options.length!==workbook.datasets.length){select.innerHTML=workbook.datasets.map(x=>`<option value="${esc(x.id)}">${esc(x.label)}</option>`).join("");}select.value=state.datasetId;
    $("sample-actions").hidden=d.id!=="acceptance";
    $("from-month").disabled=!model.keys.length;$("to-month").disabled=!model.keys.length;
  }
  function heat(rateValue){if(rateValue===null)return "";const alpha=Math.min(.39,Math.max(.045,rateValue/100*.47));return `background:linear-gradient(135deg,rgba(89,39,131,${alpha}),rgba(186,139,211,${alpha*.7}));`;}
  function renderAgeTabs(model){
    const host=$("age-tabs");host.innerHTML=Array.from({length:model.d.maxAge},(_,i)=>{const age=i+1;return `<button type="button" role="tab" aria-selected="${age===state.age}" class="age-tab ${age===state.age?"is-active":""}" data-age="${age}">${ageName(age)}</button>`;}).join("");
    host.querySelectorAll("button").forEach(btn=>btn.addEventListener("click",()=>{state.age=Number(btn.dataset.age);render();}));
  }
  function compareStatus(model,visible){
    const have=state.compare.filter(key=>visible.includes(key));
    if(have.length!==state.compare.length){state.compare=have.slice(0,2);}
    if(!state.focusCohort||!visible.includes(state.focusCohort))state.focusCohort=visible[0]||"";
  }
  function pathFor(values,ageCount,width,height,pad){
    const x=i=>pad.left+(i/(Math.max(1,ageCount-1)))*(width-pad.left-pad.right);
    const y=v=>height-pad.bottom-(v/100)*(height-pad.top-pad.bottom);
    const segments=[];let current=[];
    for(let i=0;i<values.length;i++){if(values[i]===null){if(current.length)segments.push(current);current=[];}else current.push([x(i),y(values[i])]);}
    if(current.length)segments.push(current);
    return segments.map(points=>points.map((p,i)=>`${i?"L":"M"}${p[0].toFixed(1)},${p[1].toFixed(1)}`).join(" ")).join(" ");
  }
  function renderChart(model,visible){
    const svg=$("curve-chart"),names=state.compare.filter(k=>visible.includes(k)).slice(0,2),w=920,h=180,pad={left:38,right:18,top:12,bottom:27};svg.setAttribute("viewBox",`0 0 ${w} ${h}`);
    if(names.length<2){svg.innerHTML=`<text x="${w/2}" y="${h/2}" text-anchor="middle" class="svg-empty">在矩阵选择两批新客后，这里会显示对比曲线。</text>`;$("curve-legend").innerHTML="";return;}
    const vals=names.map(k=>Array.from({length:model.d.maxAge},(_,i)=>rate(model,k,i+1)));
    const x=i=>pad.left+(i/(Math.max(1,model.d.maxAge-1)))*(w-pad.left-pad.right),y=v=>h-pad.bottom-(v/100)*(h-pad.top-pad.bottom);
    const grid=[0,25,50,75,100].map(v=>`<line x1="${pad.left}" y1="${y(v)}" x2="${w-pad.right}" y2="${y(v)}" class="gridline"/><text x="${pad.left-8}" y="${y(v)+3}" text-anchor="end" class="axislabel">${v}</text>`).join("");
    const axes=Array.from({length:model.d.maxAge},(_,i)=>`<text x="${x(i)}" y="${h-8}" text-anchor="middle" class="axislabel">${i===0?"次月":"第"+(i+1)+"个月"}</text>`).join("");
    const styles=["series-a","series-b"];
    const lines=vals.map((v,index)=>{const path=pathFor(v,model.d.maxAge,w,h,pad);const dots=v.map((value,i)=>value===null?"":`<circle cx="${x(i)}" cy="${y(value)}" r="${i+1===state.age?5:3.4}" class="${styles[index]} ${i+1===state.age?"focus-dot":""}" data-age="${i+1}"/>`).join("");return `<path d="${path}" class="${styles[index]}-line"/>${dots}`;}).join("");
    svg.innerHTML=`${grid}${axes}${lines}`;
    svg.querySelectorAll("circle[data-age]").forEach(dot=>dot.addEventListener("click",()=>{state.age=Number(dot.dataset.age);render();}));
    $("curve-legend").innerHTML=names.map((key,i)=>`<span><i class="legend-line ${styles[i]}"></i><b>第 ${i+1} 批</b> ${esc(prettyMonth(key))} · ${model.cohorts.get(key).length} 位新客</span>`).join("");
  }
  function renderDelta(model,visible){
    const host=$("delta-block"),names=state.compare.filter(k=>visible.includes(k)).slice(0,2);
    if(names.length<2){host.innerHTML=`<div class="delta-eyebrow">比较结果 · ${ageName(state.age)}</div><strong class="delta-empty">先选两批新客</strong><p>在矩阵行首分别加入第一批和第二批，再看相同观察期的差异。</p>`;$("compare-readout").innerHTML="";return;}
    const [a,b]=names,ra=rate(model,a,state.age),rb=rate(model,b,state.age);
    let statement="",kind="pending";
    if(ra===null||rb===null){const pending=[ra===null?a:null,rb===null?b:null].filter(Boolean).map(prettyMonth).join("、");statement=`暂时没有高低结论。${pending}新客${ageLong(state.age)}仍在观察中。`;}
    else{const delta=rb-ra;if(Math.abs(delta)<0.005){statement=`${compareMonth(a,b)}和${compareMonth(b,a)}新客${ageName(state.age)}复购率相同。`;kind="flat";}else if(delta>0){statement=`${compareMonth(b,a)}新客${ageName(state.age)}复购率比${compareMonth(a,b)}高 ${delta.toFixed(2)} 个百分点。`;kind="up";}else{statement=`${compareMonth(a,b)}新客${ageName(state.age)}复购率比${compareMonth(b,a)}高 ${Math.abs(delta).toFixed(2)} 个百分点。`;kind="down";}}
    host.innerHTML=`<div class="delta-eyebrow">相同观察期 · ${ageName(state.age)}</div><strong class="delta-sentence ${kind}">${esc(statement)}</strong><div class="delta-denominator"><span>${esc(prettyMonth(a))}：${ra===null?"仍在观察中":ra.toFixed(2)+"%"}</span><span>${esc(prettyMonth(b))}：${rb===null?"仍在观察中":rb.toFixed(2)+"%"}</span></div><small class="no-cause">只描述样本读数，不推断差异原因。</small>`;
    const rows=[{key:a,label:"一",v:ra},{key:b,label:"二",v:rb}];
    $("compare-readout").innerHTML=rows.map(r=>`<div class="compare-chip"><span class="chip-letter ${r.label==="一"?"a":"b"}">对照${r.label}</span><span class="chip-cohort">${esc(prettyMonth(r.key))}<small>首购新客 · ${model.cohorts.get(r.key).length} 人</small></span><b>${r.v===null?"未观察完":r.v.toFixed(2)+"%"}</b><span class="chip-tally">${r.v===null?"不作比较":`${cell(model,r.key,state.age).people.size} 人回来`}</span></div>`).join("");
  }
  function renderMatrix(model,visible){
    const head=$("table-head"),body=$("table-body");
    head.innerHTML=`<tr><th scope="col" class="cohort-head">首购月份<span>这批新客有多少人</span></th>${Array.from({length:model.d.maxAge},(_,i)=>`<th scope="col" class="age-head ${i+1===state.age?"age-focus":""}" data-age-head="${i+1}"><button type="button" data-age="${i+1}" aria-label="比较${ageLong(i+1)}">${ageName(i+1)}<span>首购后的第 ${i+1} 个日历月</span></button></th>`).join("")}</tr>`;
    head.querySelectorAll("button[data-age]").forEach(btn=>btn.addEventListener("click",()=>{state.age=Number(btn.dataset.age);render();}));
    if(!visible.length){body.innerHTML=`<tr><td colspan="${model.d.maxAge+1}" class="no-rows">当前首购月份范围没有新客批次。可调宽月份范围。</td></tr>`;return;}
    body.innerHTML=visible.map(cohort=>{
      const n=model.cohorts.get(cohort).length,ci=state.compare.indexOf(cohort),tag=ci>=0?(ci===0?"一":"二"):"";
      const first=state.focusCohort===cohort;
      const row=`<th scope="row" class="row-head ${ci>=0?"row-compared":""}"><div class="row-top"><span class="cohort-month">${esc(prettyMonth(cohort))}</span><span class="new-count">${n}<small>位新客</small></span></div><button type="button" class="compare-toggle ${ci>=0?"chosen":""}" data-cohort="${esc(cohort)}" aria-label="${ci>=0?`移除${prettyMonth(cohort)}对照`:`将${prettyMonth(cohort)}加入对照`}" aria-pressed="${ci>=0}">${ci>=0?`<b>对照${tag}</b> · 已选`:"＋ 加入对照"}</button></th>`;
      const cells=Array.from({length:model.d.maxAge},(_,i)=>{
        const age=i+1,d=cell(model,cohort,age),key=`${cohort}|${age}`,selected=state.focusCohort===cohort&&state.age===age;
        if(!d.complete){const seen=d.people.size,orders=d.tickets;return `<td class="matrix-cell incomplete-col ${selected?"selected-cell":""}"><button type="button" class="matrix-button pending-cell" data-cohort="${esc(cohort)}" data-age="${age}" aria-label="${esc(prettyMonth(cohort))} 新客，${ageLong(age)}，未观察完整"><span class="cell-status">未观察完</span><span class="cell-main">${seen?`${seen} 人 · ${orders} 票 已见`:"尚无完整月份"}</span><span class="cell-sub">截至 ${esc(model.d.observedThrough)} · 不按零计算</span></button></td>`;}
        const percentage=n?d.people.size/n*100:0;
        return `<td class="matrix-cell ${percentage===0?"zero-cell":""} ${selected?"selected-cell":""}" style="${heat(percentage)}"><button type="button" class="matrix-button" data-cohort="${esc(cohort)}" data-age="${age}" aria-label="${esc(prettyMonth(cohort))} 新客，${ageLong(age)}，${percentage.toFixed(2)}%，${d.people.size} 人，${n} 人首购，${d.tickets} 票"><span class="cell-rate">${percentage.toFixed(2)}%</span><span class="cell-main">${d.people.size} / ${n} 人 · ${d.tickets} 票</span><span class="cell-sub">${percentage===0?"完整 · 零复购":"打开客户与票据"}</span></button></td>`;
      }).join("");
      return `<tr class="matrix-row ${first?"focus-row":""}" data-row="${esc(cohort)}">${row}${cells}</tr>`;
    }).join("");
    body.querySelectorAll("button.compare-toggle").forEach(btn=>btn.addEventListener("click",()=>toggleCompare(btn.dataset.cohort,visible)));
    body.querySelectorAll("button.matrix-button").forEach(btn=>btn.addEventListener("click",()=>{state.focusCohort=btn.dataset.cohort;state.age=Number(btn.dataset.age);render();$("detail-content").scrollIntoView({block:"nearest"});}));
  }
  function renderDetail(model,visible){
    const host=$("detail-content");
    if(!visible.length||!state.focusCohort){$("detail-location").textContent="没有可查看的新客批次";host.innerHTML=`<div class="detail-empty">筛选范围里没有首购批次。放宽上方月份范围后再选一格。</div>`;return;}
    const d=cell(model,state.focusCohort,state.age),n=d.members.length,complete=d.complete,percent=complete&&n?d.people.size/n*100:null;
    $("detail-location").textContent=`${prettyMonth(d.cohort)}　/　首购后${ageName(d.age)}　/　${prettyMonth(d.month)}`;
    const people=[...d.people.entries()].sort((a,b)=>a[0].localeCompare(b[0]));
    const cutoff=model.d.observedThrough;
    const started=d.month<=monthOf(cutoff);
    const seen=people.length?`已见 ${people.length} 人、${d.tickets} 张票`:(started?"暂未见复购票":"观察月尚未开始");
    const header=`<div class="detail-summary"><div class="detail-primary"><span class="detail-kicker">${esc(prettyMonth(d.cohort))} · 首购新客</span><strong>${complete?percent.toFixed(2)+"%":"未观察完"}</strong><span>${complete?`${d.people.size} 位回来 / ${n} 位首购 · ${d.tickets} 张复购票`:`截至 ${esc(cutoff)} · ${seen}`}</span></div><div class="detail-legend"><span><b>${n}</b>首购客户</span><span><b>${complete||people.length?d.people.size:"—"}</b>${complete?"复购客户":"已见客户"}</span><span><b>${complete||people.length?d.tickets:"—"}</b>${complete?"复购票数":"已见票数"}</span></div></div>`;
    let body="";
    if(!complete){
      const note=started?"本月尚未结束，已见票据只供核账。":"观察截止日早于该月，暂无票据可查。";
      body=`<div class="pending-explain"><span class="pending-slash"></span><div><b>${prettyMonth(d.month)}还不能报整月复购率</b><p>${note}本列不排高低，也不按零复购计算。</p></div></div>`;
    }
    else if(!people.length){body=`<div class="zero-explain"><span class="zero-mark">0</span><div><b>完整观察期内，暂未发现复购。</b><p>该月明确计为 0 人、0 张票；它与上方带斜纹的未成熟月份不同。</p></div></div>`;}
    if(people.length)body+=`<div class="people-table-wrap${complete?"":" partial-orders"}"><table class="people-table"><thead><tr><th>客户代号</th><th>${complete?"复购票据":"截止日内已见票号"}</th><th>票数</th></tr></thead><tbody>${people.map(([id,tickets])=>`<tr><td><span class="person-bullet"></span>${esc(id)}</td><td>${tickets.map(ticket=>`<code>${esc(ticket)}</code>`).join(" ")}</td><td>${tickets.length}</td></tr>`).join("")}</tbody></table></div>`;
    host.innerHTML=header+body+`<div class="detail-source">记录来自当前本地输入。复购人数按客户代号去重；票数按票号去重，双字段不互相替代。</div>`;
  }
  function toggleCompare(cohort,visible){
    if(state.compare.includes(cohort)){state.compare=state.compare.filter(k=>k!==cohort);notify(`${prettyMonth(cohort)} 已从对照移除。`);}
    else if(state.compare.length>=2){notify("当前已选两批。先移除一批，再加入另一批新客。");return;}
    else{state.compare.push(cohort);notify(`${prettyMonth(cohort)} 已加入对照。`);}
    render();
  }
  function render(){
    const model=prepare();renderFilterOptions(model);const visible=visibleKeys(model);compareStatus(model,visible);renderTop(model,visible);renderAgeTabs(model);renderChart(model,visible);renderDelta(model,visible);renderMatrix(model,visible);renderDetail(model,visible);
  }
  $("dataset-select").addEventListener("change",e=>setDataset(e.target.value));
  $("from-month").addEventListener("change",e=>{state.from=e.target.value;if(state.from>state.to)state.to=state.from;render();});
  $("to-month").addEventListener("change",e=>{state.to=e.target.value;if(state.to<state.from)state.from=state.to;render();});
  $("add-ticket").addEventListener("click",()=>{
    const extra=dataset().mutations.extraOrder,existing=state.orders.some(o=>o.ticket===extra.ticket);
    state.orders.push(clone(extra));state.scenario=existing?"重复导入 A05 · 已去重":"新增 A05 · 一张不同票号";render();notify(existing?"重复票号被折叠，复购票数没有增加。":"新增票已计入复购订单，人数不变。");
  });
  $("move-first").addEventListener("click",()=>{
    const mutation=dataset().mutations.changeFirstOrder;const row=state.orders.find(o=>o.ticket===mutation.ticket);
    if(row){row.date=mutation.date;state.scenario="C01 首购移至 2025 年 12 月";render();notify("已先重算完整历史，再筛选 2026 年首购新客。");}
  });
  $("reset-sample").addEventListener("click",()=>{const d=dataset();state.orders=clone(d.orders);state.from=d.defaultFrom;state.to=d.defaultTo;state.compare=[...d.defaultCompare];state.age=1;state.focusCohort=d.defaultCompare[0]||d.defaultFrom;state.scenario="";render();notify("验收小样已恢复到原始输入。");});
  if(!workbook||!Array.isArray(workbook.datasets)||!workbook.datasets.length){document.body.innerHTML="<main style='padding:24px;font:16px sans-serif'>输入文件 data.js 缺失或结构不完整。请按 README 恢复本地数据。</main>";return;}
  setDataset(workbook.datasets[0].id);
})();
