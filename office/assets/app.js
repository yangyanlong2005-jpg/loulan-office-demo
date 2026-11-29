'use strict';
const data = window.officeData;
const $ = (selector, root = document) => root.querySelector(selector);
const routes = {home:['首页总览','home'],team:['数字员工','team'],board:['任务看板','board'],sales:['销售详情','coin'],stock:['库存供应链','cube'],products:['产品与竞品','rising'],finance:['财务分析','ledger'],files:['交付物库','file'],inbox:['消息通知','bell']};
const bizRoutes = ['sales','stock','products','finance'];
const paths = {
  chevron:'M6 9l6 6 6-6',
  home:'M3 10l9-7 9 7v10H3z M9 20v-7h6v7',
  team:'M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2 M22 21v-2a4 4 0 0 0-3-4 M13 7a4 4 0 1 1-8 0 4 4 0 0 1 8 0 M17 3a4 4 0 0 1 0 8',
  board:'M3 4h18v16H3z M9 4v16 M15 4v16',
  file:'M3 6a2 2 0 0 1 2-2h5l2 3h7a2 2 0 0 1 2 2v10H3z',
  spark:'M10 2l2 5 5 2-5 2-2 5-2-5-5-2 5-2z M18 13v7m-3.5-3.5h7',
  rising:'M3 17l6-6 4 4 8-8m-6 0h6v6',
  cube:'M12 3l8 4.5v9L12 21l-8-4.5v-9z M4 7.5l8 4.5 8-4.5M12 12v9',
  bell:'M5 17h14l-2-4V9a5 5 0 0 0-10 0v4z M10 20a2 2 0 0 0 4 0',
  search:'M16 10a6 6 0 1 1-12 0 6 6 0 0 1 12 0 M15 15l5 5',
  check:'m5 12 4 4L19 6', close:'m6 6 12 12 M18 6 6 18', right:'M4 12h15m-6-6 6 6-6 6',
  plus:'M12 5v14M5 12h14', clock:'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0 M12 7v5l3 2',
  tool:'M8 8h8v8H8z M4 9h4m-4 6h4m8-6h4m-4 6h4M9 4v4m6-4v4m-6 8v4m6-4v4',
  table:'M4 5h16v14H4z M4 10h16M4 14h16M10 5v14',
  ledger:'M4 5h16v14H4z M8 9h8M8 13h5',
  script:'M5 4h14v16H5z M9 9l5 3-5 3z',
  bag:'M5 8h14l2 13H3z M8 9V6a4 4 0 0 1 8 0v3',
  coin:'M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20 M7 8h10M7 11h10M12 11v7',
  shelf:'M3 4v16M21 4v16M3 11h18M3 18h18M6 6h5v5m2 2h5v5',
  linen:'M4 6q0-2 2-2h12q2 0 2 2v3q0 2-2 2H6q-2 0-2-2z M4 13h15a2 2 0 0 1 0 4H4m0 3h16',
  close:'M6 6l12 12M18 6L6 18',
  warning:'M12 3 2 20h20z M12 9v5m0 3v1',
  pin:'M12 21s-7-6.2-7-11.5a7 7 0 0 1 14 0C19 14.8 12 21 12 21z M12 12.5a3 3 0 1 0 0-6 3 3 0 0 0 0 6',
};
const icon = name => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="${paths[name]}"/></svg>`;
const escape = value => String(value).replace(/[&<>"']/g, char => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[char]));
const button = (label, act, id = '', cls = 'button', attrs = '') => `<button class="${cls}" data-act="${act}" data-id="${id}" ${attrs}>${label}</button>`;
const employee = id => data.employees[id];
const employeeIds = new Map(data.employees.map((row,id) => [row[9],id]));
const employeeLabel = id => `${employee(id)[9]} · ${employee(id)[1]}`;
const employeeTone = id => id === 0 ? 'employee-leader' : '';
const employeeStatuses = ['工作中','待命','待上线'];
const statusCounts = rows => employeeStatuses.map(value => rows.filter(row => row[3] === value).length);
const teamCounts = statusCounts(data.employees);
const avatar = id => {
  if (id < 0) return '<span class="avatar" aria-hidden="true">楼</span>';
  const row = employee(id);
  return `<span class="avatar staff-avatar ${employeeTone(id)}" data-status="${row[3]}" aria-hidden="true">
    <span>${escape(row[10])}</span><img alt="" src="${row[11].photo}" data-photo="${row[11].photo}" decoding="async" onerror="this.removeAttribute('src')"><i></i></span>`;
};
const photoRequests = new Map();
function loadStaffPhotos(root) {
  for (const image of root.querySelectorAll('img[data-photo]')) {
    const path = image.dataset.photo;
    if (!photoRequests.has(path)) {
      const probe = new Image();
      probe.src = path;
      photoRequests.set(path, probe.decode().then(() => true, () => false));
    }
    photoRequests.get(path).then(loaded => {
      if (!image.isConnected) return;
      if (loaded) { if (image.getAttribute('src') !== path) image.src = path; }
      else image.removeAttribute('src');
    });
  }
}
const numeric = value => String(value).split(/(₸?[0-9]+(?:[ :./-][0-9]+)*%?)/g)
  .map((part,index) => index % 2 ? '<b>'+part+'</b>' : escape(part)).join('');
const demoTag = () => badge('示意','demo-tag');
const badge = (text, cls = '') => `<span class="badge ${cls}">${numeric(text)}</span>`;
const status = value => `<span class="status ${({'工作中':'live','进行中':'live','有风险':'risk','实时':'live','已完成':'completed'})[value] || ''}">${value === '已完成' ? icon('check') : '<i></i>'}${value}</span>`;
const toolTags = id => `<div class="tool-tags" aria-label="能力标签">${data.TOOLS[id].map(name => `<span class="tool-tag" title="${name}：${data.toolDescriptions[name]}">${icon('tool')}${name}</span>`).join('')}</div>`;
const time = () => new Intl.DateTimeFormat('zh-CN',{timeZone:'Asia/Almaty',hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).format();
const day = () => new Intl.DateTimeFormat('en-US',{timeZone:'Asia/Almaty',month:'2-digit',day:'2-digit'}).format().replace('/','-');
const number = n => String(n).replace(/\B(?=(\d{3})+(?!\d))/g,' ');
const clockFormat = new Intl.DateTimeFormat('zh-CN',{
  timeZone:'Asia/Almaty', hour:'2-digit', minute:'2-digit', second:'2-digit', hourCycle:'h23'
});
const counters = (value, prefix = '', suffix = '', decimals = 0) => {
  const final = prefix + number(value.toFixed(decimals)) + suffix;
  return `<span class="counter" data-number="${value}" data-prefix="${prefix}" data-suffix="${suffix}" data-decimals="${decimals}"><span aria-hidden="true">${final}</span><span class="counter-value">${final}</span></span>`;
};
const demoToday = '2026-11-29';
const isOverdue = due => Boolean(due && (due.length === 5 ? `2026-${due}` : due) < demoToday);
const confirmClass = ({priority,due}) => 'confirm'+(priority === 2 || isOverdue(due) ? ' confirm-emphasis' : '');
const columns = ['待办','进行中','待确认','已完成'];
const departments = [...new Set(data.employees.map(row => row[0]))];
let state, route, toastTimer, focusBack, modalFocusBack;
let modal = null, drawer = null, dragId = null;

function init() {
  state = {
    demo:true, chartDays:30, lang:'zh', dept:'全部', taskDept:'', taskEmp:'', taskPriority:'', taskPeriod:'week', details:false, type:'全部', layout:'grid', query:'',
    approvalsExpanded:false, approvals:data.approvals.map(([title,desc,emp,due,priority],id) => ({id,title,desc,emp:employeeIds.get(emp),due,priority})), opinions:{}, feed:data.feed.map(([name,...row]) => [employeeIds.get(name),...row]),
    tasks:data.tasks.map(([title,emp,col,due,priority,file],id) => ({id,title,emp:employeeIds.get(emp),col,due,priority,file})),
    files:data.files.map(([title,type,emp,date,size],id) => ({id,title,type,emp:employeeIds.get(emp),date,size})),
    notices:data.notices.map(([type,title,date,to,name,due],id) => ({id,type,title,date,to,due,emp:employeeIds.get(name),unread:true})),
    chats:{}, done:{}, serial:100,
  };
}
const matches = (...parts) => parts.filter(Boolean).join(' ').toLowerCase().includes(state.query.toLowerCase());
const empty = message => `<div class="empty">${icon('check')}<p>${message}</p></div>`;
const heading = (title, details = '', actions = '') => `<div class="page-heading"><div><h1>${title}</h1>${details ? `<p>${details}</p>` : ''}</div><div class="page-actions">${actions}</div></div>`;
const sectionHead = (title, action = '') => `<div class="section-head"><h2>${title}</h2>${action}</div>`;
const segment = (items, selected, act) => `<div class="segment">${items.map(([id,label]) => button(label,act,id,id === selected ? 'active' : '',`aria-pressed="${id === selected}"`)).join('')}</div>`;

function toast(message) {
  const item = $('#toast');
  clearTimeout(toastTimer);
  item.hidden = false;
  item.innerHTML = `${icon('check')}<span>${escape(message)}</span>`;
  item.classList.remove('appear');
  void item.offsetWidth;
  item.classList.add('appear');
  toastTimer = setTimeout(() => { item.hidden = true; }, 2700);
}

const isOverdueNotice = notice => isOverdue(notice.due);

function renderNav() {
  const unreadNotices = state.notices.filter(n => n.unread);
  const unread = unreadNotices.length;
  $('#route-title').textContent = route === 'home' ? '下午好，楼兰团队' : routes[route][0];
  $('#weekly-items').innerHTML = [[3,'等待机构回复'],[4,'标识安排待核实'],[8,'审核中']].map(([id,label]) =>
    button('<i></i><span><strong>'+data.milestones[id][0]+'</strong><small>'+numeric(label)+'</small></span>','milestone',id,'weekly-item')).join('');
  const urgent = unread > 9 || unreadNotices.some(isOverdueNotice);
  $('#nav').innerHTML = Object.entries(routes).map(([key,[label,glyph]]) => `${key === 'sales' ? '<div class="nav-group" role="presentation">经营数据</div>' : key === 'files' ? '<div class="nav-sep" role="presentation"></div>' : ''}<a href="#${key}" ${route === key ? 'aria-current="page"' : ''}>${icon(glyph)}<span>${label}</span>${key === 'inbox' && unread ? badge(unread,'count notice-count'+(urgent ? ' urgent' : '')) : ''}</a>`).join('');
  $('#bell').innerHTML = icon('bell') + (unread ? `<i class="bell-dot${urgent ? ' urgent' : ''}"></i>` : '');
  document.querySelectorAll('.languages button').forEach(item => {
    item.classList.toggle('active', item.dataset.id === state.lang);
    item.setAttribute('aria-pressed', item.dataset.id === state.lang);
  });
}

function platforms() {
  const rows = data.platforms.filter(([name,real,demo]) => matches(name,real,demo));
  return `<section class="panel platforms">${sectionHead('各平台',state.demo ? '' : badge('当前实况','subtle'))}
    <table><thead><tr><th>平台</th><th>状态</th><th>上架数</th><th>本周订单</th><th>库存</th></tr></thead><tbody>
    ${rows.map(([name,real,demo,products,orders,stock]) => `<tr><th scope="row"><span class="platform-mark">${({线下门店:'店','Kaspi.kz':'K',Ozon:'O',Wildberries:'W',品牌官网:'网'})[name]}</span>${name}</th><td>${badge(state.demo ? demo : real,state.demo && products ? 'tinted' : 'subtle')}</td><td><b>${state.demo ? products : 0}</b></td><td><b>${state.demo ? orders : 0}</b></td><td><b>${state.demo ? stock : 0}</b> 件</td></tr>`).join('')}</tbody></table>${rows.length ? '' : empty('未找到相关平台')}</section>`;
}

function approvals() {
  const results = state.approvals.filter(item => matches(item.title,item.desc,employeeLabel(item.emp)));
  const expanded = state.approvalsExpanded;
  const rows = expanded ? results : results.slice(0,4);
  const toggle = results.length > 4 ? button(expanded ? '收起' : '查看全部 '+results.length+' 条 ›','toggle-approvals','','button small flat approval-toggle',`aria-expanded="${expanded}" aria-controls="approval-list"`) : '';
  return `<section class="panel approvals" id="approvals">${sectionHead('待您确认 '+badge(state.approvals.length,'count'),toggle)}
    <div id="approval-list">${rows.length ? rows.map(item => `<article class="approval ${item.finishing ? 'finishing' : ''}"><div class="approval-main">${item.finishing ? `<span class="avatar">${icon('check')}</span>` : avatar(item.emp)}<div><h3>${escape(item.title)}</h3><p>${escape(item.desc)}</p><p class="${employeeTone(item.emp)}">${employeeLabel(item.emp)}</p></div></div>
      <div class="approval-actions">${button('确认','approve',item.id,'button small '+confirmClass(item))}${button('提意见','opinion',item.id,'button small flat',`aria-expanded="${Object.hasOwn(state.opinions,item.id)}"`)}</div>
      ${Object.hasOwn(state.opinions,item.id) ? `<form data-form="opinion" data-id="${item.id}"><textarea name="opinion" rows="2" maxlength="500" placeholder="输入您的意见" aria-label="您的意见" required>${escape(state.opinions[item.id])}</textarea>${button('提交','submit-opinion','','button small','type="submit"')}</form>` : ''}</article>`).join('') : empty(state.query ? '未找到相关事项' : '全部处理完毕')}</div></section>`;
}

function milestones() {
  const rows = data.milestones.map((row,id) => [row,id]).filter(([[title,value,date,desc]]) => matches(title,value,date,desc));
  return `<section class="panel milestones">${sectionHead('关键里程碑',badge('截至 2026-11-29','subtle'))}
    ${rows.length ? `<div class="milestone-grid" aria-label="项目里程碑时间轴">${rows.map(([[title,value,date,desc],id]) => `<button class="mile ${({'已完成':'done','进行中':'active-milestone','有风险':'risk-milestone'})[value] || ''}" data-act="milestone" data-id="${id}" title="${escape(desc)}"><strong><i class="milestone-node" aria-hidden="true">${value === '已完成' ? icon('check') : value === '有风险' ? icon('warning') : ''}</i>${title}</strong><small>${numeric(date)}</small>${value === '已完成' ? `<span class="status completed">${icon('check')}已完成</span>` : status(value)}</button>`).join('')}</div>` : empty('未找到相关里程碑')}</section>`;
}

function renderFeed() {
  const root = $('#feed-list');
  if (!root) return;
  const rows = state.feed.filter(([emp,action]) => matches(action,emp < 0 ? '您' : employeeLabel(emp),emp < 0 ? '客户团队' : employee(emp)[0]));
  root.innerHTML = rows.length ? rows.map(([emp,action,date,recent]) => `<div class="feed-row ${recent ? 'appear' : ''}">${avatar(emp)}<div class="feed-content"><div class="feed-author"><strong class="${employeeTone(emp)}">${emp < 0 ? '西域楼兰团队' : employeeLabel(emp)}</strong><small>${emp < 0 ? '客户团队' : employee(emp)[0]}</small></div><p title="${escape(action)}">${escape(action)}</p></div><time>${date}</time></div>`).join('') : empty('未找到相关动态');
}

const chartData = data.charts;
const rangeButtons = () => segment([['7','7 天'],['30','30 天']],String(state.chartDays),'chart-range');
const chartEmpty = () => '<div class="chart-empty"><svg viewBox="0 0 200 40" aria-hidden="true"><path d="M0 39h200 M0 20h200 M0 1h200" fill="none" stroke="#A89480" stroke-dasharray="4 5"/></svg><p>开卖后显示 · 当前暂无现货</p></div>';

const trendX = (index,count) => 3 + 246*index/(count-1);
const trendY = sales => 60 - sales*59/800;

function trendChart() {
  const count = state.chartDays;
  const sales = chartData.sales.slice(-count);
  const orders = chartData.orders.slice(-count);
  const points = sales.map((value,i) => [trendX(i,count),trendY(value)]);
  const curve = smooth(points);
  const bars = orders.map((value,i) => `<path style="--step:${i}" d="M${trendX(i,count)} 73V${73-value*1.6}"/>`).join('');
  return `<section class="panel chart-card trend-chart">${sectionHead('销售额与订单趋势',demoTag())}
    ${state.demo ? `<div class="chart-key"><span><i></i>销售额</span><span><i></i>订单数</span></div>
    <div class="trend-plot" tabindex="0" role="group" aria-label="销售额与订单，使用左右方向键查看日期">
      <svg class="trend-svg" viewBox="0 0 252 74" aria-hidden="true">
       <defs><linearGradient id="sales-area" x2="0" y2="1"><stop stop-color="#B99054" stop-opacity=".38"/><stop offset="1" stop-color="#B99054" stop-opacity="0"/></linearGradient></defs>
       <g class="chart-grid"><path d="M0 12h252M0 33h252M0 54h252"/></g>
       <g class="trend-bars">${bars}</g>
       <path d="${curve} L249 74 H3 Z" class="chart-area" fill="url(#sales-area)"/><path class="sales-line draw-line" pathLength="1" d="${curve}"/>
       <circle class="sales-end" cx="249" cy="${points.at(-1)[1]}" r="3.5"/>
       <g class="chart-cursor" visibility="hidden"><path/><circle r="4"/></g>
      </svg><div class="chart-tooltip" hidden></div>
    </div><div class="chart-dates"><b>${chartDate(0)}</b><b>${chartDate(count === 30 ? 15 : 3)}</b><b>${chartDate(count-1)}</b></div>` : chartEmpty()}
  </section>`;
}

function chartDate(index) {
  const date = new Date(Date.UTC(2026,9,31+(30-state.chartDays)+index));
  return date.toISOString().slice(5,10);
}

function ringChart(title, rows, isPlatform) {
  const total = rows.reduce((sum,[,value]) => sum+value,0);
  const radius = isPlatform ? 44 : 50;
  let offset = 0;
  const percentages = rows.map(([,value]) => value*100/total);
  const arcs = rows.map(([,value,color],index) => {
    if (!value) return '';
    const share = percentages[index];
    const arc = `<circle data-slice="${index}" style="--arc:${share-.65}" cx="56" cy="56" r="${radius}" pathLength="100" stroke="${color}" stroke-dasharray="${share-.65} 100" stroke-dashoffset="${-offset}" transform="rotate(-90 56 56)"/>`;
    offset += share;
    return arc;
  }).join('');
  const viewBox = isPlatform ? '4 4 104 104' : '0 0 112 112';
  return `<section class="panel ring-card ${isPlatform ? 'platform-ring' : 'inventory-ring'}">${sectionHead(title,demoTag())}
    ${state.demo ? `<div class="ring-body"><div class="ring-figure">
       <svg viewBox="${viewBox}" aria-hidden="true"><g class="ring-arcs">${arcs}</g></svg>
       <div class="ring-center"><strong>${isPlatform ? counters(total/10000,'₸','万') : counters(total)}</strong><small>${isPlatform ? '近 <b>30</b> 天' : '库存可售（件）'}</small></div>
     </div><div class="ring-legend">${rows.map(([name,value,color],index) => `<div tabindex="0" data-ring-key="${index}">
       <span><i style="--series:${color}"></i>${name}</span><strong>${isPlatform ? '' : `${value} <small>件 · </small>`}${percentages[index].toFixed(1)}%</strong></div>`).join('')}
       ${isPlatform ? '<div class="unopened"><span><i></i>Ozon · WB 未开通</span></div>' : ''}</div></div>` : chartEmpty()}
  </section>`;
}

function barsChart(title, rows, format, kind = '') {
  const top = Math.max(1,...rows.map(([,value]) => value));
  const show = state.demo || kind === 'workload';
  const tones = ['#F3DDB0','#B99054'];
  const products = ['p_sijiantao','p_beizi','p_zhenxin','p_maotan','p_cansibei'];
  const peak = rows.findIndex(([,value]) => value === top);
  return `<section class="panel chart-card bars-card ${kind}">${sectionHead(title)}${show ? `<div class="bar-list${kind ? '' : ' category-bars'}">${rows.map(([name,value],i) => `<div class="bar-row">${!kind ? `<img class="product-thumb" src="assets/img/${products[i]}.jpg" alt="">` : ''}<div class="bar-content"><div><span>${name}${kind && i === peak ? ' <small>最高</small>' : ''}</span><strong>${format(value)}</strong></div>${!kind ? `<svg aria-hidden="true"><rect width="100%" height="6" rx="3" fill="#4B4036"/><rect class="chart-bar" width="${value*100/top}%" height="6" rx="3" fill="${i ? '#B99054' : '#C8161D'}"/></svg>` : `<svg viewBox="0 0 100 5" preserveAspectRatio="none" aria-hidden="true"><rect width="100" height="5" rx="2.5" fill="#4B4036"/><rect class="chart-bar" x="${kind === 'funnel' ? (100-value*100/top)/2 : 0}" width="${value*100/top}" height="5" rx="2.5" fill="${i === peak ? '#C8161D' : tones[i%tones.length]}"/></svg>`}</div></div>`).join('')}</div>` : chartEmpty()}</section>`;
}

function workloadChart() {
  const rows = departments.map(dept => [dept,data.employees.reduce((sum,row,id) => sum+(row[0] === dept ? row[5]+(state.done[id] || 0) : 0),0)]);
  return barsChart('今日各部门完成任务',rows,value => value+' 项','workload');
}

function stageRail() {
  return `<section class="stage-rail" aria-label="项目阶段">
    ${button('项目阶段<strong>1 / 5</strong>','roadmap','','rail-copy','title="查看完整路线图"')}
    <ol class="stage-track">${data.stages.map(([name,desc],i) => `<li class="${i === 0 ? 'current' : ''}" title="${escape(desc)}" ${i === 0 ? 'aria-current="step"' : ''}><i></i><span>${name}</span></li>`).join('')}</ol>
  </section>`;
}

const smooth = points => points.reduce((path,[px,py],i) => {
  if (!i) return `M${px.toFixed(1)} ${py.toFixed(1)}`;
  const [qx,qy] = points[i-1];
  const mid = (qx+px)/2;
  return path+` C${mid.toFixed(1)} ${qy.toFixed(1)} ${mid.toFixed(1)} ${py.toFixed(1)} ${px.toFixed(1)} ${py.toFixed(1)}`;
},'');

function kpiArea() {
  const values = chartData.salesSpark;
  const max = Math.max(...values);
  const points = values.map((v,i) => [3+i*249/(values.length-1),50-v*40/max]);
  const [px,py] = points.at(-1);
  const curve = smooth(points);
  return `<svg class="kpi-chart" viewBox="0 0 256 52" aria-hidden="true"><defs><linearGradient id="kpi-area-fill" x2="0" y2="1"><stop stop-color="#B99054" stop-opacity=".30"/><stop offset="1" stop-color="#B99054" stop-opacity="0"/></linearGradient></defs>
    <path d="${curve} L252 52 L3 52Z" class="chart-area" fill="url(#kpi-area-fill)"/><path class="kpi-line draw-line" pathLength="1" d="${curve}"/><circle class="kpi-peak" cx="${px}" cy="${py}" r="4"/></svg>
    <span class="peak-bubble">₸${max/10}万</span>`;
}
function kpiBars() {
  const values = chartData.orders.slice(-18);
  const max = Math.max(...values);
  return `<svg class="kpi-chart kpi-bars" viewBox="0 0 256 52" aria-hidden="true"><defs><linearGradient id="kpi-bar-fill" x2="0" y2="1"><stop stop-color="#B99054" stop-opacity=".72"/><stop offset="1" stop-color="#B99054" stop-opacity=".18"/></linearGradient><linearGradient id="kpi-bar-peak" x2="0" y2="1"><stop stop-color="#F3DDB0"/><stop offset="1" stop-color="#B99054" stop-opacity=".33"/></linearGradient></defs>
    ${values.map((v,i) => { const h = 5+v*43/max; return `<rect style="--step:${i}" x="${i*14.52}" y="${52-h}" width="9" height="${h}" rx="4.5" class="${v === max ? 'peak' : ''}"/>`; }).join('')}</svg>`;
}
function kpiProgress() {
  return `<svg class="shelf-chart" viewBox="0 0 256 23" aria-label="已上架 22 款，在册 34 款" role="img"><defs><linearGradient id="shelf-fill" x2="0" y2="1"><stop stop-color="#F3DDB0"/><stop offset="1" stop-color="#B99054"/></linearGradient></defs>${Array.from({length:34},(_,i) => `<rect style="--step:${i}" x="${i*7.55}" width="5" height="23" rx="2" class="${i < 22 ? 'on' : ''}"/>`).join('')}</svg><div class="kpi-progress-legend"><span>已上架 <b>22</b> 款</span><span>在册 <b>34</b> 款 · <b>65%</b></span></div>`;
}
function kpis() {
  const items = [
    ['销售额（近 30 天）',3860000,'₸','','12.4%','rising','sales'],
    ['订单数（近 30 天）',128,'','','8.5%','bag','orders'],
    ['商品上架',22,'','/ <b>34</b> 款','','cube','listing'],
  ];
  return `<div class="kpis">${items.map(([label,value,prefix,suffix,trend,glyph,kind],i) => `<article class="panel kpi kpi-${kind}">
    <div class="kpi-head"><span class="kpi-icon">${icon(glyph)}</span><span>${numeric(label)}</span>${demoTag()}</div>
    <div class="metric"><strong>${counters(state.demo ? value : 0,prefix)}</strong>${suffix ? `<small>${suffix}</small>` : ''}${state.demo && trend ? `<b class="trend">↑ ${trend}</b>` : ''}</div>
    ${state.demo ? `<div class="kpi-visual">${[kpiArea,kpiBars,kpiProgress][i]()}</div>` : '<div class="kpi-foot">到货前筹备 · 暂无现货</div>'}
  </article>`).join('')}</div>`;
}
function topProducts() {
  const products = ['p_sijiantao','p_beizi','p_zhenxin','p_maotan','p_cansibei'];
  const rows = chartData.categories;
  const total = rows.reduce((sum,[,value]) => sum+value,0);
  return `<section class="panel chart-card top-products">${sectionHead('品类排行 Top <b>5</b>','<span class="head-note">近 <b>30</b> 天 · 示意</span>')}
    ${state.demo ? `<ol class="product-list">${rows.map(([name,value],i) => `<li>
      <img class="product-thumb" src="assets/img/${products[i]}.jpg" alt=""><div><p>${name}<b>${counters(value*100/total,'','%',1)}</b></p><i></i></div></li>`).join('')}</ol>` : chartEmpty()}
  </section>`;
}
const activityLine = ([,action,date]) => `<li title="${escape(action)}"><b>${date}</b> ${escape(action)}</li>`;
const plaqueRows = 5;
const activityRows = () => state.feed.concat(state.feed.slice(0,plaqueRows)).map(activityLine).join('');

function plaques() {
  const first = state.approvals.slice(0,plaqueRows).map(({title}) => `<li title="${escape(title)}">${escape(title)}</li>`);
  const staffing = teamCounts.map((count,i) => `<b>${count}</b> 位${employeeStatuses[i]}`).join(' · ');
  const departmentRows = departments.map(dept => `<span>${dept} <b>${data.employees.filter(([group]) => group === dept).length}</b></span>`);
  const groups = [
    ['待您确认',state.approvals.length,first.join(''),'查看全部 '+state.approvals.length+' 条','jump-approvals'],
    ['今日动态',state.feed.length,activityRows(),'查看全部动态','jump-feed'],
    ['数字员工',data.employees.length,`<li>${staffing}</li><li class="plaque-departments">${departmentRows.join('')}</li>`,'一键派活','dispatch'],
  ];
  const scenes = [['shelf','床品陈列'],['warehouse','被子仓储'],['orders','订单包裹']];
  return `<div class="plaques">${groups.map(([title,count,rows,label,action],index) => `<section class="panel plaque-base"><figure class="plaque-scene"><img src="assets/img/scene_${scenes[index][0]}.jpg" alt=""><figcaption>${scenes[index][1]} · 示意</figcaption></figure><div class="plaque">
    <h2>${title}<b>${counters(count)}</b></h2>${action === 'jump-feed'
      ? `<div class="activity-window" aria-hidden="true"><ul>${rows}</ul></div>`
      : `<ul>${rows}</ul>`}
    ${button(numeric(label)+icon('right'),action,'','plaque-link')}</div></section>`).join('')}</div>`;
}
function searchResults() {
  if (!state.query) return '';
  const groups = [
    ['board','任务',state.tasks.filter(task => matches(task.title,employeeLabel(task.emp))).length],
    ['files','交付物',state.files.filter(file => matches(file.title,file.type,employeeLabel(file.emp))).length],
    ['team','数字员工',data.employees.filter((row,id) => matches(employeeLabel(id),...row.slice(0,11))).length],
  ].filter(([, ,count]) => count);
  return `<section class="panel search-results">${sectionHead('跨页面搜索')}
    ${groups.length ? `<ul>${groups.map(([route,label,count]) => `<li>${button(label+' <b>'+count+'</b> 项', 'search-route',route,'button small')}</li>`).join('')}</ul>`
      : empty('未找到相关任务、交付物或数字员工')}</section>`;
}
const slogan = () => `<footer class="slogan"><span>WEST LOULAN</span><i></i>Elvin团队数字员工 · 陪品牌在中亚稳稳落地<i></i>页面经营数据均为示意</footer>`;

function heroMap() {
  const {outline,almaty:[x,y]} = data.kazakhstan;
  return `<div class="hero-map">
    <svg viewBox="0 0 235 130" aria-hidden="true">
      <path class="kz-outline" d="${outline}"/>
      <g transform="translate(${x} ${y})">
        <circle class="city-ring" r="5"/><circle class="city-ring" r="5"/>
        <ellipse class="city-shadow" rx="5" ry="2" cy="2"/>
        <g class="city-pin"><path d="M0-3C-9-11 9-11 0-3Z"/><circle cy="-7.3" r="1.2"/></g>
        <circle class="city-dot" r="2.5"/>
      </g>
    </svg>
    <span>阿拉木图 · 示意</span>
  </div>`;
}

function home() {
  return `<div class="overview">
    ${kpis()}
    <section class="panel hero" aria-labelledby="hero-title">
      <img class="hero-image" src="assets/img/hero_store_warm.jpg" alt="WEST LOULAN 门店三维示意">
      <div class="hero-fade"></div><div class="hero-glow"></div>
      ${heroMap()}
      <div class="hero-copy"><span class="hero-location">线下门店 · <b>3D</b> 示意</span>
        <h2 id="hero-title" class="wordmark">WEST LOULAN</h2><p class="wordmark-cn">西域楼兰</p><p>床品 · 被子 · 枕芯 · 毛毯</p></div>
      <div class="hero-ad"><img src="assets/img/hero_bedding_ad.jpg" alt=""><p>暖冬家纺 · 新品陈列<small>广告示意图</small></p></div>
      ${stageRail()}
    </section>
    ${ringChart('各平台销售占比',chartData.platforms.slice(0,3),true)}${trendChart()}${topProducts()}${ringChart('库存健康度',chartData.inventory,false)}
  </div>${plaques()}${slogan()}
  <details id="home-details" class="home-details" ${state.details || state.query ? 'open' : ''}>
    <summary>查看经营明细</summary>${searchResults()}
    <div class="detail-controls">${segment([['live','筹备情景'],['demo','开卖后示意']],state.demo ? 'demo' : 'live','scenario')}${rangeButtons()}</div>
    <div class="home-grid"><div class="grid-a">${approvals()}<section class="panel feed">${sectionHead('今日数字员工动态')}<div class="feed-window"><div id="feed-list" tabindex="0"></div></div></section></div>
    <div class="grid-b">${barsChart('转化漏斗',chartData.funnel,number,'funnel')}${workloadChart()}</div>
    ${platforms()}${milestones()}</div></details>`;
}

const officeTask = id => state.tasks.find(item => item.emp === id && item.col === 1 && item.auto)?.title || employee(id)[4];
// 办公室场景 B：工位坐标为底图（16:9）上的百分比，缩放时热区与画面保持对齐
const officeSeats = {
  'Hobi':[50.2,24.1],'小兰':[10.4,46.2],'小D':[15.6,50.5],'小韩':[15.7,40.0],'小渠':[8.2,66.6],'小客':[14.4,70.7],'小图':[20.6,74.9],'小站':[26.8,79.0],'小美':[22.4,34.1],'小X':[27.3,38.3],'小艺':[21.3,44.6],'小达':[39.7,69.5],'小法':[34.4,44.0],'小审':[40.0,48.6],'小证':[32.1,57.4],'小价':[56.5,53.4],'财务':[61.9,43.1],'小关':[60.3,71.9],'小楠':[71.5,36.4],'翻译秘书':[79.5,41.0],'小U':[85.9,45.8],'小文':[79.9,51.6]
};
const officeZones = [['总控室',50.2,8.2],['运营部',9.7,32.4],['内容与设计部',26.3,24.7],['合规与财务部',46.9,63.0],['行政支持部',81.0,27.0]];
const officeStaticBubbles = new Set(['Hobi','小D','小法','翻译秘书']);
const officeTaskList = id => {
  const row = employee(id);
  return [...new Set([officeTask(id), row[7], row[8]].filter(text => text && text !== '—'))];
};

function workstation(row, id, index) {
  const [dept, role, , status] = row;
  const pending = status === '待上线';
  const working = status === '工作中';
  const name = row[9];
  const [x, y] = officeSeats[name] || [50,50];
  const label = escape(`${name} · ${role} · ${status}`);
  const tasks = working ? officeTaskList(id) : [];
  const pos = `style="--x:${x}%;--y:${y}%;--seat-delay:${index * -1.9}s"`;
  return button(`
    ${pending ? '<span class="office-slot" aria-hidden="true"></span>' : avatar(id)}
    <span class="office-name">${escape(name)}</span>
  `, 'employee', id, `office-seat ${id === 0 ? 'office-chief ' : ''}${working ? 'working' : pending ? 'unavailable' : 'idle'}`,
  `type="button" title="${label}" aria-label="${label}" data-dept="${escape(dept)}" ${pos}`)
  + (working && id !== 0 ? `<span class="office-screen" aria-hidden="true" ${pos}></span>` : '')
  + (working ? `<span class="office-task ${id === 0 ? 'office-chief-task ' : ''}${officeStaticBubbles.has(name) ? 'static-show' : ''}" data-seat="${id}" data-tasks="${escape(JSON.stringify(tasks))}" aria-hidden="true" ${pos}>${escape(tasks[0] || '')}</span>` : '');
}

function officeOverview() {
  const seats = data.employees.map((row, id) => workstation(row, id, id)).join('');
  const zones = officeZones.map(([name,x,y]) => {
    const count = name === '总控室' ? 1 : data.employees.filter(row => row[0] === name).length;
    return `<span class="office-zone" style="--x:${x}%;--y:${y}%">${name}<b>${count} 人</b></span>`;
  }).join('');
  return `<section class="office-overview" aria-labelledby="office-title">
    <header><h2 id="office-title">办公室实时俯视</h2><small>实时状态为示意</small></header>
    <div class="office-stage"><div class="office-canvas">
      <img class="office-bg" src="assets/img/office_scene_b.webp" alt="" decoding="async">
      ${zones}${seats}
    </div></div>
  </section>`;
}

function team() {
  const groups = (state.dept === '全部' ? departments : [state.dept]).map(dept => {
    const rows = data.employees.map((row,id) => [row,id]).filter(([[g,job,nick,working,current],id]) => g === dept && matches(g,employeeLabel(id),nick,working,current,...data.TOOLS[id]));
    return rows.length ? `<section class="team-group">${sectionHead(dept,badge(rows.length+' 位','subtle'))}<div class="team-grid">${rows.map(([[g,job,nick,working,current,done],id]) => `<article class="panel employee ${nick === '筹建中' ? 'pending' : ''}" data-employee="${id}"><div class="employee-top">${avatar(id)}<div><h3 class="${employeeTone(id)}">${employeeLabel(id)}</h3><p>${nick === '筹建中' ? '筹建中' : g}</p></div>${status(working)}</div>
      ${toolTags(id)}<p class="employee-task" title="${current}">${current}</p><div class="employee-foot"><span>今日完成 <b>${done + (state.done[id] || 0)}</b> 项</span>${button(nick === '筹建中' ? '预约上线' : '打开对话 '+icon('right'),nick === '筹建中' ? 'reserve' : 'employee',id,'button small '+(nick === '筹建中' ? '' : 'tinted'))}</div></article>`).join('')}</div></section>` : '';
  }).filter(Boolean);
  return heading('数字员工','按部门查看员工状态，或直接发起对话。',badge('原型演示 · 经营数据为示意','prototype')) +
    `<div class="tool-note">${icon('tool')}Elvin团队负责调度与审核 · 员工状态为示意</div>
    <div class="filters">${segment(['全部',...departments].map(d => [d,d]),state.dept,'department')}</div>${officeOverview()}${groups.join('') || empty('未找到相关数字员工')}`;
}

function select(label, field, items, current) {
  return `<label><select aria-label="${label}" data-field="${field}">${items.map(([key,name]) => `<option value="${key}" ${String(key) === current ? 'selected' : ''}>${name}</option>`).join('')}</select>${icon('chevron')}</label>`;
}
const columnTones = ['todo','doing','review','done'];
const boardDepts = ['运营部','内容与设计部','合规与财务部','行政支持部'];
const boardDay = offset => { const d = new Date(Date.UTC(2026,10,29 + offset)); return String(d.getUTCMonth()+1).padStart(2,'0')+'-'+String(d.getUTCDate()).padStart(2,'0'); };
function boardOverview(rows) {
  const total = rows.length, done = rows.filter(t => t.col === 3).length;
  const rate = total ? Math.round(done / total * 100) : 0;
  const R = 34, C = 2 * Math.PI * R;
  const ring = `<svg class="ov-ring" viewBox="0 0 84 84" aria-hidden="true"><circle cx="42" cy="42" r="${R}" class="ov-ring-track"/>
    <circle cx="42" cy="42" r="${R}" class="ov-ring-value" style="--len:${(C * rate / 100).toFixed(1)};--circ:${C.toFixed(1)}"/></svg>`;
  const deptRows = boardDepts.map(dept => {
    const list = rows.filter(t => employee(t.emp)[0] === dept);
    const n = list.length, ok = list.filter(t => t.col === 3).length;
    const segs = n ? [3,2,1,0].map(col => { const k = list.filter(t => t.col === col).length; return k ? `<i class="tone-${columnTones[col]}" style="--w:${(k / n * 100).toFixed(2)}%" title="${columns[col]} ${k}"></i>` : ''; }).join('') : '';
    return `<div class="ov-dept"><span>${dept}</span><div class="ov-bar">${segs}</div><b>${ok}/${n}</b></div>`;
  }).join('');
  const trend = [...data.taskDoneTrend, done];
  const max = Math.max(...trend, 1);
  const bars = trend.map((v, i) => `<div class="ov-col ${i === trend.length - 1 ? 'is-today' : ''}"><b>${v}</b><i style="--h:${(v / max * 100).toFixed(1)}%"></i><span>${i === trend.length - 1 ? '今天' : boardDay(i - 6).slice(3)}</span></div>`).join('');
  const open = rows.filter(t => t.col < 3);
  const pri = [2,1,0].map(p => [p, open.filter(t => t.priority === p).length]);
  const priBar = pri.map(([p,k]) => k ? `<i class="pri-${p}" style="--w:${(k / Math.max(open.length,1) * 100).toFixed(2)}%"></i>` : '').join('');
  const priLegend = pri.map(([p,k]) => `<li class="pri-${p}"><i></i>${['常规','优先','紧急'][p]}<b>${k}</b></li>`).join('');
  const overdue = open.filter(t => isOverdue(t.due)).length;
  const soon = open.filter(t => !isOverdue(t.due) && t.due >= boardDay(0) && t.due <= boardDay(3)).length;
  const animate = !state.boardOverviewSeen && motionAllowed();
  state.boardOverviewSeen = true;
  return `<section class="board-overview ${animate ? 'ov-enter' : ''}" aria-label="任务数据概览">
    <article class="ov-card ov-rate"><h3>本周完成率</h3><div class="ov-rate-body"><div class="ov-ring-wrap">${ring}<strong>${rate}<small>%</small></strong></div><div class="ov-rate-meta"><b>${done}<small>/${total}</small></b><p>项已完成</p></div></div></article>
    <article class="ov-card ov-depts"><h3>各部门任务进度</h3>${deptRows}<ul class="ov-legend">${columns.map((name,col) => `<li class="tone-${columnTones[col]}"><i></i>${name}</li>`).join('')}</ul></article>
    <article class="ov-card ov-trend"><h3>近 7 天完成</h3><div class="ov-cols">${bars}</div></article>
    <article class="ov-card ov-pri"><h3>未完成任务优先级</h3><div class="ov-stack">${priBar}</div><ul class="ov-pri-legend">${priLegend}</ul></article>
    <article class="ov-card ov-due"><h3>截止提醒</h3><div class="ov-due-row ${overdue ? 'has-overdue' : ''}"><strong>${overdue}</strong><span>已逾期</span></div><div class="ov-due-row"><strong>${soon}</strong><span>3 天内截止</span></div></article>
  </section>`;
}
function board() {
  const rows = state.tasks.filter(task => {
    const [dept,,nick] = employee(task.emp);
    return (!state.taskEmp || String(task.emp) === state.taskEmp) && (!state.taskDept || dept === state.taskDept)
      && (!state.taskPriority || String(task.priority) === state.taskPriority)
      && (state.taskPeriod !== 'due' || task.due >= '11-29' && task.due <= '12-05')
      && matches(task.title,dept,employeeLabel(task.emp),nick);
  });
  const filters = [
    select('负责人','taskEmp',[['','全部负责人'],...data.employees.map((_,id) => [id,employeeLabel(id)])],state.taskEmp),
    select('优先级','taskPriority',[['','全部优先级'],[2,'紧急'],[1,'优先'],[0,'常规']],state.taskPriority),
    select('日期范围','taskPeriod',[['week','本周'],['due','本周截止'],['all','全部日期']],state.taskPeriod),
  ];
  return `${boardOverview(rows)}<div class="board-head"><p>共 <b>${rows.length}</b> 项任务 · 待确认 <b>${rows.filter(t => t.col === 2).length}</b> 项 · 数据为示意</p><div class="board-filters">${filters.join('')}</div></div>
    <div class="board-grid">${columns.map((name,col) => {
      const tasks = rows.filter(task => task.col === col);
      return `<section class="board-col tone-${columnTones[col]}" data-col="${col}">${sectionHead('<i class="col-dot" aria-hidden="true"></i>'+name+badge(tasks.length,'column-count'))}<div class="task-list">
      ${tasks.map(({id,title,emp,due,priority,auto}) => `<article class="panel task priority-${priority}" draggable="${!auto}" data-task="${id}">
        <div class="task-top">${badge(['常规','优先','紧急'][priority],'priority-tag')}<small><b>${escape(due)}</b> 截止</small></div>
        ${button(numeric(title),'task',id,'task-title')}
        <div class="task-person">${avatar(emp)}<span class="${employeeTone(emp)}" title="${employeeLabel(emp)}">${numeric(employeeLabel(emp))}</span>
          <div class="task-foot">${auto ? '<span>处理中</span>' : col < 3 ? button(col === 2 ? '确认' : icon('right'),'advance',id,'button small '+(col === 2 ? 'confirm' : 'advance-icon'),col < 2 ? 'aria-label="推进任务"' : '') : `<span>${icon('check')}已完成</span>`}</div>
        </div></article>`).join('') || '<p class="column-empty">暂无任务</p>'}</div></section>`;
    }).join('')}</div>
    ${slogan()}<details class="board-extra"><summary>按部门筛选</summary><div class="board-filters">${select('部门','taskDept',[['','全部部门'],...departments.map(d => [d,d])],state.taskDept)}</div></details>`;
}

let artworkSerial = 0;
function artwork() {
  const gradient = 'fabric-'+artworkSerial++;
  return `<svg class="artwork" viewBox="0 0 480 235" role="img" aria-label="红白商品主图示意"><defs><linearGradient id="${gradient}" x2="1" y2="1"><stop stop-color="#fff"/><stop offset="1" stop-color="#B3A08E"/></linearGradient></defs><rect width="480" height="235" fill="#E8DFD5"/><path d="M324 0h156v235H252z" fill="#B99054"/><path d="M318 0h8l-72 235h-8z" fill="#C8161D"/><ellipse cx="324" cy="189" rx="101" ry="13" fill="#5A4535" opacity=".14"/><g transform="translate(219 73) skewX(-10)"><rect width="154" height="86" rx="18" fill="#D2C4B5" stroke="#B3A08E"/><rect y="-12" width="154" height="86" rx="18" fill="url(#${gradient})" stroke="#B3A08E"/><path d="M19 6h116M19 55h116M23 7v48m108-48v48" stroke="#B3A08E" fill="none"/></g><text x="27" y="93" fill="#6E5020" font-size="14" letter-spacing="2">WEST LOULAN</text><text x="25" y="129" fill="#2A211B" font-size="36" font-weight="600">西域楼兰</text><text x="27" y="158" fill="#5A4D43" font-size="14">家纺主图示意样张</text></svg>`;
}
function fileActions(id) {
  return `<div class="file-actions">${button('预览','preview',id,'button small tinted')}${button('下载','download',id,'button small')}</div>`;
}
function files() {
  const rows = state.files.filter(f => (state.type === '全部' || state.type === f.type) && matches(f.title,f.type,employeeLabel(f.emp)));
  return heading('交付物库','预览各部门整理的文档、表格、图片和脚本。',badge('原型演示 · 经营数据为示意','prototype')) +
    `<div class="filters file-filters">${segment(['全部','文档','表格','图片','视频脚本'].map(t => [t,t]),state.type,'type')}${segment([['grid','网格'],['list','列表']],state.layout,'layout')}</div>
    <div class="file-grid ${state.layout === 'list' ? 'list' : ''}">${rows.map(f => `<article class="panel library-file"><div class="file-cover ${f.type === '图片' ? 'image' : ''}">${f.type === '图片' ? artwork() : icon(({文档:'file',表格:'table',视频脚本:'script'})[f.type])}<span class="cover-type">${({文档:'DOC',表格:'SHEET',图片:'IMAGE',视频脚本:'SCRIPT'})[f.type]}</span></div><div class="file-body"><div>${badge(f.type,'subtle')} ${f.fresh ? badge('新','tinted') : ''}</div><h3>${escape(f.title)}</h3><p><strong class="file-owner ${employeeTone(f.emp)}">${employeeLabel(f.emp)}</strong> · ${numeric(f.date)} · ${numeric(f.size)}（示意）</p>${fileActions(f.id)}</div></article>`).join('')}</div>${rows.length ? '' : empty('未找到相关交付物')}`;
}

const noticeIcons = {'待确认':'check','交付完成':'file','进度更新':'clock','风险提醒':'warning'};
function noticeRows(rows) {
  return rows.map(n => button(`<span class="notice-icon ${n.type === '风险提醒' ? 'risk' : n.type === '待确认' ? 'requires-action' : ''}">${icon(noticeIcons[n.type])}</span><span class="notice-text"><small>${n.type} · <span class="${employeeTone(n.emp)}">${employeeLabel(n.emp)}</span></small><span>${escape(n.title)}</span></span><time>${n.date}</time><i class="notice-dot" aria-label="${n.unread ? '未读' : '已读'}"></i>`,'notice',n.id,`notice ${n.unread ? 'unread' : ''}`)).join('');
}
function inbox() {
  const rows = state.notices.filter(n => matches(n.type,n.title,employeeLabel(n.emp)));
  return heading('消息通知','查看待确认事项、交付与项目进度。',badge('原型演示 · 经营数据为示意','prototype')+button('全部已读','read-all')) +
    `<section class="panel inbox">${rows.length ? noticeRows(rows) : empty('未找到相关通知')}</section>`;
}
function showPopover(open) {
  const target = $('#popover');
  target.hidden = !open;
  $('#bell').setAttribute('aria-expanded', open);
  if (open) target.innerHTML = sectionHead('最近通知',button('查看全部 ›','open-inbox','','button small flat')) + noticeRows(state.notices.slice(0,5));
  else target.replaceChildren();
}

function render(animate = false) {
  stopCounters();
  activityAnimation?.cancel();
  renderNav();
  document.body.dataset.route = route;
  $('#view').classList.remove('chart-intro','first-view','route-enter','bz-intro','bz-swap');
  $('#view').innerHTML = ({home,team,board,files,inbox,sales:salesPage,stock:stockPage,products:productsPage,finance:financePage})[route]();
  if (!['home','board',...bizRoutes].includes(route)) $('#view').insertAdjacentHTML('beforeend',slogan());
  renderFeed();
  if (motionAllowed()) {
    startActivity();
    if (animate) enterView();
  }
}
function loadRoute() {
  if (modal) closeModal();
  if (drawer !== null) closeDrawer();
  const value = ({tasks:'board',employees:'team',deliverables:'files'})[location.hash.slice(1)] ?? location.hash.slice(1);
  route = Object.hasOwn(routes,value) ? value : 'home';
  const carrySearch = state.searchRoute === route;
  state.searchRoute = null;
  if (!carrySearch) state.query = '';
  $('#search').value = state.query;
  showPopover(false);
  window.scrollTo(0,0);
  render(true);
}
function go(to) {
  if (location.hash === '#'+to) loadRoute();
  else location.hash = to;
}
function addFeed(emp,action) {
  state.feed = [[emp,action,time(),true],...state.feed.slice(0,9).map(row => row.slice(0,3))];
  renderFeed();
  const current = $('.plaque-base:nth-child(2)');
  if (current) {
    $('h2 b',current).innerHTML = counters(state.feed.length);
    $('ul',current).innerHTML = activityRows();
    startActivity();
  }
}
function addNotice(type,title,to,emp) {
  state.notices.unshift({id:state.serial++,type,title,date:time(),to,emp,unread:true});
  renderNav();
  if (!$('#popover').hidden) showPopover(true);
  if (route === 'inbox') render();
}

function openModal(title,body,footer = '') {
  if (!modal) modalFocusBack = document.activeElement;
  modal = title;
  $('#modal-root').innerHTML = `<div class="shade modal-shade${footer ? ' dispatch-shade' : ''}" data-act="close-modal"></div><section class="dialog panel appear${footer ? ' dispatch-dialog' : ''}" role="dialog" aria-modal="true" aria-labelledby="modal-title"><div class="dialog-head"><h2 id="modal-title">${title}</h2>${button(icon('close'),'close-modal','','icon-button','aria-label="关闭弹窗"')}</div><div class="dialog-body">${body}</div>${footer}</section>`;
  syncOverlay();
  $('[data-act="close-modal"].icon-button').focus();
}
function closeModal() {
  modal = null;
  $('#modal-root').replaceChildren();
  syncOverlay();
  if (modalFocusBack?.isConnected) modalFocusBack.focus();
}
function syncOverlay() {
  const locked = modal !== null || drawer !== null;
  document.body.classList.toggle('locked',locked);
  $('.shell').inert = locked;
  $('.sidebar').inert = locked;
  $('#drawer-root').inert = modal !== null;
}
function preview(id) {
  const f = state.files.find(file => file.id === id);
  let body;
  if (f.type === '图片') body = artwork();
  else {
    const weekly = /周报/.test(f.title);
    const notes = f.summary || (weekly ? '现货到货日期和数量待核实。开卖前继续跟进 EAC、商标或授权，以及收款计数。' : '供项目团队核对材料与工作节点，待客户确认后补齐。');
    const fields = data.filePreviews[id] || {headers:['项目','示意说明'],rows:[['交付类型',f.type],['当前流程','待确认']]};
    const table = `<table><thead><tr>${fields.headers.map(label => `<th scope="col">${label}</th>`).join('')}</tr></thead><tbody>${fields.rows.map(row => `<tr>${row.map(text => `<td>${numeric(text)}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
    body = `<div class="document-preview">${badge('示意预览','tinted')}<h3>${escape(f.title)}</h3><p>西域楼兰 · <span class="${employeeTone(f.emp)}">${employeeLabel(f.emp)}</span> · ${numeric(f.date)}</p>
      ${weekly ? '<table><thead><tr><th>经营指标</th><th>开卖后示意</th></tr></thead><tbody><tr><td>本周订单（示意）</td><td><b>128</b> 单</td></tr><tr><td>本周销售额（示意）</td><td><b>₸3 860 000</b></td></tr><tr><td>商品上架（示意）</td><td><b>22 / 34</b></td></tr><tr><td>可售库存（示意）</td><td><b>1 460</b> 件</td></tr></tbody></table>' : table}
      <h4>${weekly ? '小结' : '工作摘要'}</h4><p>${escape(notes)}</p></div>`;
  }
  openModal('交付物预览',body + fileActions(id));
}

function taskDetail(id) {
  const task = state.tasks.find(item => item.id === id);
  const emp = employee(task.emp);
  const steps = task.steps || ['核对资料与前置条件','整理任务内容','复核并确认结果'];
  const file = state.files.find(item => item.id === task.file);
  openModal(escape(task.title),`<p class="detail-meta"><span class="${employeeTone(task.emp)}">${employeeLabel(task.emp)}</span> · ${emp[0]} · ${numeric(task.due)} 截止 · ${columns[task.col]}</p><h3>任务描述</h3><p>${escape(task.desc || '根据当前筹备阶段推进'+task.title+'，整理已确认信息和待补充事项。')}</p><h3>子步骤</h3><ol class="detail-steps">${steps.map(step => `<li>${step}</li>`).join('')}</ol><h3>相关交付物</h3>${file ? button(escape(file.title),'preview',file.id) : '<p>暂无关联交付物</p>'}`);
}

function dispatchCard(id) {
  const [,job,phase,working,,,,,,name] = employee(id);
  return `<article class="org-person ${id === 0 ? 'org-leader' : ''}">${avatar(id)}<div class="org-person-info">
    <strong class="${employeeTone(id)}">${name} · ${job}</strong><div>${status(working)} ${phase}</div></div>
    ${button('派活','dispatch-select',id,'button small','type="button" aria-pressed="false" aria-label="派活给 '+employeeLabel(id)+'"')}</article>`;
}

function openDispatch() {
  const columns = departments.slice(1).map((dept,index) => {
    const rows = data.employees.map((row,id) => [row,id]).filter(([row]) => row[0] === dept);
    const summary = [rows.length+' 人', ...statusCounts(rows.map(([row]) => row)).map((count,i) => count ? count+' '+employeeStatuses[i] : '').filter(Boolean)].join(' · ');
    const expanded = dept === '运营部';
    return `<section class="org-branch">
      ${button(`<span><strong>${dept}</strong><small>${summary}</small></span>${icon('chevron')}`,'dispatch-toggle',index,'org-toggle','type="button" aria-expanded="'+expanded+'" aria-controls="org-members-'+index+'"')}
      <div class="org-members" id="org-members-${index}" ${expanded ? '' : 'inert aria-hidden="true"'}><div>${rows.map(([,id]) => dispatchCard(id)).join('')}</div></div>
    </section>`;
  });
  const footer = `<form class="dispatch-form" data-form="dispatch"><p id="dispatch-recipient" aria-live="polite">请选择派活对象</p>
    <div><input name="message" aria-label="派活指令" aria-describedby="dispatch-recipient" placeholder="输入派活指令" maxlength="300" required disabled>
    <button class="button tinted" type="submit" disabled>发送</button></div></form>`;
  openModal('一键派活 · 组织架构',`<p class="org-caption">${data.employees.length} 位数字员工 · 状态为示意</p>${dispatchCard(0)}<div class="org-tree">${columns.join('')}</div>`,footer);
}

function selectDispatch(target,id) {
  const dialog = target.closest('.dispatch-dialog');
  $('.org-person.selected',dialog)?.classList.remove('selected');
  $('[data-act="dispatch-select"][aria-pressed="true"]',dialog)?.setAttribute('aria-pressed','false');
  target.setAttribute('aria-pressed','true');
  target.closest('.org-person').classList.add('selected');
  const form = $('.dispatch-form',dialog);
  form.dataset.id = id;
  $('#dispatch-recipient',form).textContent = '派给：'+employeeLabel(id);
  form.elements.message.disabled = false;
  $('button',form).disabled = false;
  form.elements.message.focus({preventScroll:true});
}

function toggleDispatch(target) {
  const expanded = target.getAttribute('aria-expanded') === 'true';
  target.setAttribute('aria-expanded',String(!expanded));
  const members = document.getElementById(target.getAttribute('aria-controls'));
  members.inert = expanded;
  members.setAttribute('aria-hidden',String(expanded));
}

function openDrawer(id) {
  focusBack = document.activeElement;
  drawer = id;
  state.chats[id] ??= [];
  const [dept,,,working,,,duty,guidance,second] = employee(id);
  const chips = ['出本周销售周报','梳理当前进度','列出下一步事项',guidance,second];
  $('#drawer-root').innerHTML = `<div class="shade" data-act="close-drawer"></div><section class="drawer" role="dialog" aria-modal="true" aria-labelledby="drawer-title">
    <header class="drawer-head">${avatar(id)}<div><h2 id="drawer-title" class="${employeeTone(id)}">${employeeLabel(id)}</h2><p>${dept} · ${status(working)} ${badge('原型演示','prototype')}</p></div>${button(icon('close'),'close-drawer','','icon-button','aria-label="关闭聊天"')}${toolTags(id)}</header>
    <div class="chat-scroll"><div class="chat-welcome"><div class="bubble"><strong class="chat-name ${employeeTone(id)}">${employeeLabel(id)}</strong>向您问好。<br>${duty}</div><div class="chips" aria-label="快捷指令">${chips.map(chip => button(chip,'chip',chips.indexOf(chip),'button chip',`data-command="${chip}"`)).join('')}</div></div><div id="chat-feed"></div></div>
    <form data-form="chat" class="chat-form"><span class="prompt" aria-hidden="true">›</span><input name="message" placeholder="输入指令，按回车发送" aria-label="输入指令" required maxlength="300">${button('发送','send','','button','type="submit"')}</form></section>`;
  syncOverlay();
  renderChat();
  $('.drawer-head .icon-button').focus();
}
function closeDrawer() {
  drawer = null;
  $('#drawer-root').replaceChildren();
  syncOverlay();
  if (focusBack?.isConnected) focusBack.focus();
}

function renderChat() {
  if (drawer === null) return;
  const root = $('#chat-feed');
  const previousWidths = [...root.querySelectorAll('.chat-entry')].map(entry => $('.meter span',entry)?.style.width);
  root.innerHTML = state.chats[drawer].map(chat => {
    const file = state.files.find(f => f.id === chat.file);
    return `<div class="chat-entry"><div class="bubble user-bubble">${escape(chat.text)}</div><div class="bubble ${chat.phase === -1 ? 'typing' : ''}">${chat.phase === -1 ? '<span>思考中</span><span class="thinking-dots" aria-hidden="true"><i></i><i></i><i></i></span>' : escape(chat.reply)}</div>
    ${chat.phase >= 0 && chat.steps ? `<div class="chat-progress"><div><strong>任务进度</strong><b>${Math.round(chat.phase / chat.steps.length * 100)}%</b></div><div class="meter"><span style="width:${chat.phase / chat.steps.length * 100}%"></span></div><ul>${chat.steps.map((step,i) => `<li class="${i < chat.phase ? 'completed' : ''}">${i < chat.phase ? icon('check') : '<i></i>'}${step}</li>`).join('')}</ul></div>` : ''}
    ${file ? `<article class="chat-file">${file.type === '图片' ? artwork() : ''}<div class="chat-file-name">${icon('file')}<div><strong>${escape(file.title)}</strong><small>${numeric(file.size)} · 示意</small></div></div>${fileActions(file.id)}</article>` : ''}</div>`;
  }).join('');
  root.querySelectorAll('.chat-entry').forEach((entry,index) => {
    const bar = $('.meter span',entry);
    const previous = previousWidths[index];
    if (bar && previous && bar.style.width !== previous && motionAllowed()) {
      const scale = parseFloat(previous) / parseFloat(bar.style.width);
      bar.animate([{transform:`scaleX(${scale})`},{transform:'scaleX(1)'}],{duration:350,easing:'ease-out'});
    }
  });
  const scroll = $('.chat-scroll');
  scroll.scrollTop = scroll.scrollHeight;
}

function approvalDone(id,opinion) {
  const item = state.approvals.find(row => row.id === id);
  if (!item || item.finishing) return;
  item.finishing = true;
  const session = state;
  const card = $('.approval [data-act="approve"][data-id="'+id+'"]')?.closest('.approval');
  if (card) {
    $('.avatar',card).innerHTML = icon('check');
    card.classList.add('finishing');
  }
  setTimeout(() => {
    if (state !== session) return;
    state.approvals = state.approvals.filter(row => row !== item);
    delete state.opinions[id];
    if (route === 'home') render();
    addFeed(-1, opinion ? '您已提交意见：'+item.title+' · '+opinion : '您已确认：'+item.title);
    toast(opinion ? '意见已记录' : '已确认');
  }, 280);
}

function taskPlan(text) {
  if (/周报|本周销售/.test(text)) return {title:'本周经营周报',type:'文档',reply:'我会按示意口径整理本周经营周报，汇总渠道表现和开卖筹备事项。',steps:['读取门店与平台示意数据','汇总本周指标','排版周报','合规自检']};
  if (/EAC|认证进度/i.test(text)) return {title:'认证进度纪要',type:'文档',reply:'示意进度为等待机构回复，目标 12-10 前定稿。',steps:['读取筹备阶段记录','整理待跟进事项','复核措辞']};
  if (/主图|样张|封面/.test(text)) return {title:'商品主图样张',type:'图片',reply:'我会制作红白配色的商品主图样张，供您确认版式。',steps:['整理主图需求','生成版式样张','检查展示效果']};
  if (/清关|到货/.test(text)) return {title:'清关与到货核对清单',type:'表格',reply:'现货到货日期和数量待核实。门店样品的清关和可售状态待核实。',steps:['读取到货阶段记录','整理待核对信息','汇总项目节点']};
  if (/俄语|标题/.test(text)) return {title:'商品文案核对稿',type:'文档',reply:'我会整理商品文案草稿。规格和原文需由您补充确认。',steps:['梳理商品字段','整理俄语文案结构','检查待补资料']};
  if (/脚本/.test(text)) return {title:'开箱脚本提纲',type:'视频脚本',reply:'我会整理开箱镜头与商品资料的待确认项。',steps:['梳理镜头','整理脚本提纲','复核商品信息']};
  return {title:'工作事项记录',type:'文档',reply:'我会整理您的指令、已知筹备阶段和待补充资料，供您确认。',steps:['整理指令','核对现有信息','汇总待确认事项']};
}

function send(text) {
  text = text.trim();
  if (!text || drawer === null) return;
  const id = drawer;
  const session = state;
  const chat = {text,phase:-1};
  state.chats[id].push(chat);
  renderChat();
  if (/发(?:送|给|邮件|消息)|寄给|回复|转发|发布|联系|通知(?:客户|机构)|提交.{0,12}(?:客户|机构|平台|审核|认证|上架)|付款|签字|对外|\b(?:send|reply|publish|contact|submit|email|forward)\b/i.test(text)) {
    setTimeout(() => {
      if (state !== session) return;
      chat.phase = 0;
      chat.reply = '对外发送需您确认';
      state.approvals.unshift({id:state.serial++,title:'确认对外发送请求',desc:text,emp:id});
      addNotice('待确认','有一条对外发送请求待您确认','home',id);
      if (route === 'home') render();
      renderChat();
    },420);
    return;
  }
  const plan = taskPlan(text);
  const task = {id:state.serial++,title:plan.title,emp:id,col:1,due:day(),priority:1,desc:text,steps:plan.steps,auto:true};
  state.tasks.unshift(task);
  const officeBubble = $(`.office-task[data-seat="${id}"]`);
  if (officeBubble) { officeBubble.textContent = officeTask(id); officeBubble.dataset.tasks = JSON.stringify(officeTaskList(id)); }
  if (route === 'board') render();
  setTimeout(() => {
    if (state !== session) return;
    Object.assign(chat,{phase:0,reply:plan.reply,steps:plan.steps});
    renderChat();
    const timer = setInterval(() => {
      if (state !== session) { clearInterval(timer); return; }
      chat.phase++;
      if (chat.phase === plan.steps.length) {
        clearInterval(timer);
        const extension = plan.type === '图片' ? 'svg' : plan.type === '表格' ? 'xlsx' : 'pdf';
        const file = {id:state.serial++,title:'西域楼兰_'+plan.title+'_示意.'+extension,type:plan.type,emp:id,date:day(),size:plan.type === '图片' ? '420 KB' : '268 KB',fresh:true,summary:!plan.title.includes('周报') ? plan.reply : null};
        chat.file = file.id;
        task.file = file.id;
        task.col = 2;
        task.auto = false;
        state.files.unshift(file);
        state.done[id] = (state.done[id] || 0) + 1;
        addNotice('交付完成',plan.title+'已生成，待您确认','files',id);
        addFeed(id,'完成'+plan.title+'（示意）');
        if (['team','board','files'].includes(route)) render();
      }
      renderChat();
    },400);
  },430);
}

const actions = {
  ...bizActions,
  'jump-approvals':() => {
    state.details = true;
    $('#home-details').open = true;
    const target = $('#approvals');
    target?.scrollIntoView({behavior:motionAllowed() ? 'smooth' : 'auto',block:'center'});
    $('#approvals button')?.focus({preventScroll:true});
  },
  'jump-feed':() => {
    state.details = true;
    $('#home-details').open = true;
    $('#feed-list').scrollIntoView({block:'center'});
    $('#feed-list').focus({preventScroll:true});
  },
  'search-route':el => {
    state.searchRoute = el.dataset.id;
    go(state.searchRoute);
  },
  bell:() => showPopover($('#popover').hidden),
  lang:el => { state.lang = el.dataset.id; renderNav(); if (state.lang === 'ru') toast('俄文版筹备中（原型占位）'); else toast('已切换为中文'); },
  'chart-range':el => {
    state.chartDays = Number(el.dataset.id);
    $('.trend-chart').outerHTML = trendChart();
    el.parentElement.querySelectorAll('button').forEach(item => {
      item.classList.toggle('active',item === el);
      item.setAttribute('aria-pressed', item === el);
    });
  },
  scenario:el => { state.demo = el.dataset.id === 'demo'; render(true); },
  roadmap:() => openModal('完整路线图',`<ol class="roadmap-list">${data.stages.map(([name,desc],i) => `<li><span><b>${i+1}</b></span><div><h3>${name} ${i === 0 ? badge('当前阶段','tinted') : ''}</h3><p>${numeric(desc)}</p></div></li>`).join('')}</ol>`),
  milestone:(el,id) => { const [title,value,date,desc] = data.milestones[id]; openModal(title,`<p class="detail-meta">${status(value)} · ${numeric(date)}</p><p>${desc}</p>`); },
  approve:(el,id) => approvalDone(id,''),
  'toggle-approvals':() => {
    state.approvalsExpanded = !state.approvalsExpanded;
    render();
    $('.approval-toggle')?.focus({preventScroll:true});
  },
  opinion:(el,id) => {
    if (Object.hasOwn(state.opinions,id)) delete state.opinions[id];
    else state.opinions[id] = '';
    render();
    $('form[data-form="opinion"][data-id="'+id+'"] textarea')?.focus();
  },
  dispatch:openDispatch,
  'dispatch-select':selectDispatch,
  'dispatch-toggle':toggleDispatch,
  employee:(el,id) => { if (modal) closeModal(); openDrawer(id); },
  reserve:() => toast('已记录，方案定稿后由 Elvin团队与您确认上线时间'),
  department:el => { state.dept = el.dataset.id; render(); },
  type:el => { state.type = el.dataset.id; render(); },
  layout:el => { state.layout = el.dataset.id; render(); },
  task:(el,id) => taskDetail(id),
  advance:(el,id) => {
    const task = state.tasks.find(item => item.id === id);
    if (task && !task.auto && task.col < 3) {
      task.col++;
      render();
      toast('任务已移至'+columns[task.col]);
    }
  },
  preview:(el,id) => preview(id),
  download:() => toast('原型演示：正式版将下载文件'),
  'close-modal':closeModal,
  'close-drawer':closeDrawer,
  chip:el => send(el.dataset.command),
  'open-inbox':() => { showPopover(false); go('inbox'); },
  notice:(el,id) => { const item = state.notices.find(row => row.id === id); item.unread = false; go(item.to); },
  'read-all':() => { state.notices.forEach(n => { n.unread = false; }); render(); toast('通知已全部标为已读'); },
};

document.addEventListener('click',event => {
  const action = event.target.closest('[data-act]');
  if (!$('#popover').hidden && !event.target.closest('#popover, #bell')) showPopover(false);
  if (action && Object.hasOwn(actions,action.dataset.act)) actions[action.dataset.act](action,Number(action.dataset.id));
  else if (!action) {
    const card = event.target.closest('.employee:not(.pending), .task');
    if (card && !event.target.closest('.tool-tag')) {
      if (card.dataset.employee !== undefined) openDrawer(Number(card.dataset.employee));
      else taskDetail(Number(card.dataset.task));
    }
  }
});
function showChartPoint(plot,index) {
  plot.dataset.point = index;
  $('.trend-bars .highlighted',plot)?.classList.remove('highlighted');
  $('.trend-bars',plot).children[index].classList.add('highlighted');
  const count = state.chartDays;
  const sales = chartData.sales[30-count+index];
  const orders = chartData.orders[30-count+index];
  const x = trendX(index,count);
  const cursor = $('.chart-cursor',plot);
  cursor.setAttribute('visibility','visible');
  $('path',cursor).setAttribute('d',`M${x} 0V74`);
  $('circle',cursor).setAttribute('cx',x);
  $('circle',cursor).setAttribute('cy',trendY(sales));
  const tip = $('.chart-tooltip',plot);
  tip.innerHTML = `<strong>${chartDate(index)}</strong><span>销售额 <b>₸${number(sales*1000)}</b></span><span>订单 <b>${orders}</b> 单</span>`;
  tip.hidden = false;
  const box = plot.getBoundingClientRect();
  const width = tip.offsetWidth;
  const scale = box.width / plot.clientWidth;
  const point = x/252*plot.clientWidth;
  const left = Math.max(0,(8-box.left)/scale);
  const right = Math.min(plot.clientWidth,(innerWidth-8-box.left)/scale);
  tip.style.left = Math.max(left,Math.min(right-width,point+(point+width+12 < right ? 12 : -width-12)))+'px';
  tip.style.top = Math.max((8-box.top)/scale,Math.min(8,(innerHeight-8-box.top)/scale-tip.offsetHeight))+'px';
}
function hideChartPoint(plot) {
  $('.trend-bars .highlighted',plot)?.classList.remove('highlighted');
  $('.chart-cursor',plot).setAttribute('visibility','hidden');
  $('.chart-tooltip',plot).hidden = true;
  delete plot.dataset.point;
}
document.addEventListener('pointermove',event => {
  const plot = event.target.closest('.trend-plot');
  if (!plot) return;
  const box = plot.getBoundingClientRect();
  const x = (event.clientX-box.left)*252/box.width;
  const index = Math.max(0,Math.min(state.chartDays-1,Math.round((x-3)*(state.chartDays-1)/246)));
  showChartPoint(plot,index);
});
document.addEventListener('pointerout',event => {
  const plot = event.target.closest('.trend-plot');
  if (plot && !plot.contains(event.relatedTarget)) hideChartPoint(plot);
});
document.addEventListener('focusout',event => {
  if (event.target.matches('.trend-plot')) hideChartPoint(event.target);
});
document.addEventListener('keydown',event => {
  const plot = event.target.closest('.trend-plot');
  if (!plot) return;
  if (event.key === 'Escape') hideChartPoint(plot);
  if (!['ArrowLeft','ArrowRight'].includes(event.key)) return;
  event.preventDefault();
  const next = Number(plot.dataset.point ?? 0)+(event.key === 'ArrowRight' ? 1 : -1);
  showChartPoint(plot,Math.max(0,Math.min(state.chartDays-1,next)));
});

document.addEventListener('submit',event => {
  event.preventDefault();
  const form = event.target;
  if (form.id === 'search-form') {
    state.query = $('#search').value.trim();
    render();
    if (state.query && route === 'home') $('.search-results').scrollIntoView({block:'start'});
  }
  if (form.dataset.form === 'opinion' && form.elements.opinion.value.trim()) approvalDone(Number(form.dataset.id),form.elements.opinion.value.trim());
  if (form.dataset.form === 'dispatch' && form.dataset.id && form.elements.message.value.trim()) {
    const text = form.elements.message.value;
    const id = Number(form.dataset.id);
    closeModal();
    openDrawer(id);
    send(text);
  }
  if (form.dataset.form === 'chat' && form.elements.message.value.trim()) {
    send(form.elements.message.value);
    form.reset();
  }
});
document.addEventListener('input',event => {
  if (event.target.name === 'opinion') state.opinions[event.target.form.dataset.id] = event.target.value;
  if (event.target.id === 'search' && !event.target.value && state.query) { state.query = ''; render(); }
});
document.addEventListener('toggle',event => {
  if (event.target.id === 'home-details' && event.target.isConnected && !state.query) state.details = event.target.open;
},true);
document.addEventListener('change',event => {
  const field = event.target.dataset.field;
  if (['taskEmp','taskDept','taskPriority','taskPeriod'].includes(field)) {
    const departmentOpen = $('.board-extra').open;
    state[field] = event.target.value;
    render();
    $('.board-extra').open = departmentOpen;
    $(`select[data-field="${field}"]`).focus({preventScroll:true});
  }
});
document.addEventListener('keydown',event => {
  if (event.key === 'Escape') {
    if (modal) closeModal();
    else if (drawer !== null) closeDrawer();
    else if (!$('#popover').hidden) showPopover(false);
  }
  if (event.key === 'Tab' && (modal || drawer !== null)) {
    const root = modal ? $('.dialog') : $('.drawer');
    const controls = [...root.querySelectorAll('button,input,textarea,select,a[href]')]
      .filter(control => !control.disabled && !control.closest('[inert]') && control.getClientRects().length);
    const edge = event.shiftKey ? controls[0] : controls.at(-1);
    if (document.activeElement === edge) {
      event.preventDefault();
      (event.shiftKey ? controls.at(-1) : controls[0]).focus();
    }
  }
});
document.addEventListener('dragstart',event => {
  const card = event.target.closest('[data-task][draggable="true"]');
  if (!card) return;
  dragId = Number(card.dataset.task);
  event.dataTransfer.effectAllowed = 'move';
  event.dataTransfer.setData('text/plain',String(dragId));
});
document.addEventListener('dragover',event => {
  const col = event.target.closest('[data-col]');
  if (!col || dragId === null) return;
  event.preventDefault();
  event.dataTransfer.dropEffect = 'move';
  document.querySelectorAll('.drop-target').forEach(node => { if (node !== col) node.classList.remove('drop-target'); });
  col.classList.add('drop-target');
});
function clearDrag() {
  dragId = null;
  document.querySelectorAll('.drop-target').forEach(node => node.classList.remove('drop-target'));
}
document.addEventListener('dragleave',event => {
  const col = event.target.closest('[data-col]');
  if (col && !col.contains(event.relatedTarget)) col.classList.remove('drop-target');
});
document.addEventListener('dragend',clearDrag);
document.addEventListener('drop',event => {
  const col = event.target.closest('[data-col]');
  if (!col || dragId === null) return;
  event.preventDefault();
  const task = state.tasks.find(row => row.id === dragId);
  clearDrag();
  if (task && !task.auto) {
    task.col = Number(col.dataset.col);
    render();
    toast('任务已移至'+columns[task.col]);
  }
});
const reducedMotion = matchMedia('(prefers-reduced-motion: reduce)');
const params = new URLSearchParams(location.search);
const motionAllowed = () => !reducedMotion.matches && params.get('static') !== '1' && params.get('motion') !== '0';
let initialView = true;
let counterFrame, counterNodes = [];
let activityAnimation, activityVisible = false;
const clock = $('.clock');

function updateClock() {
  clock.firstChild.data = clockFormat.format(new Date());
}

function stopCounters() {
  cancelAnimationFrame(counterFrame);
  for (const {text, final} of counterNodes) text.data = final;
  counterNodes = [];
}

function startCounters() {
  counterNodes = [...document.querySelectorAll('#view [data-number]')].map(node => ({
    ...node.dataset, text:$('.counter-value', node).firstChild,
    final:$('.counter-value', node).textContent
  }));
  let elapsed = 0;
  let painted = -Infinity;
  let previous;
  function tick(now) {
    if (!document.hidden && previous !== undefined) elapsed += now - previous;
    previous = document.hidden ? undefined : now;
    const progress = Math.min(1, elapsed/1100);
    if (elapsed - painted >= 30 || progress === 1) {
      painted = elapsed;
      const eased = 1-(1-progress)**3;
      for (const {text, number:target, prefix, suffix, decimals} of counterNodes) {
        const value = prefix + number((Number(target)*eased).toFixed(Number(decimals))) + suffix;
        if (text.data !== value) text.data = value;
      }
    }
    if (progress < 1) counterFrame = requestAnimationFrame(tick);
    else stopCounters();
  }
  tick(performance.now());
}

function enterView() {
  if (initialView && route === 'home') {
    const panels = ['.sidebar','.top','.kpi-sales','.hero','.top-products','.kpi-orders',
      '.kpi-listing','.platform-ring','.trend-chart','.inventory-ring',
      '.plaque-base:nth-child(1)','.plaque-base:nth-child(2)','.plaque-base:nth-child(3)','#view .slogan'];
    panels.forEach((selector,index) => {
      const panel = $(selector);
      panel.style.setProperty('--entrance-delay', `${index*55}ms`);
      panel.classList.add('enter-panel');
      panel.addEventListener('animationend', event => {
        if (event.animationName === 'panel-enter') panel.classList.remove('enter-panel');
      });
    });
    $('#view').classList.add('chart-intro','first-view');
    $('#bell').classList.add('first-bell');
    $('#bell').addEventListener('animationend', () => $('#bell').classList.remove('first-bell'), {once:true});
    startCounters();
  } else if (bizRoutes.includes(route)) {
    $('#view').classList.add('bz-intro');
    startCounters();
  } else {
    $('#view').classList.add('route-enter');
  }
}

function syncActivity() {
  if (!activityAnimation) return;
  const window = $('.activity-window');
  if (motionAllowed() && !document.hidden && activityVisible && !window?.matches(':hover')) activityAnimation.play();
  else activityAnimation.pause();
}

document.addEventListener('animationiteration', event => {
  const bubble = event.target;
  if (!bubble.matches?.('.office-task[data-tasks]')) return;
  let tasks; try { tasks = JSON.parse(bubble.dataset.tasks); } catch { return; }
  if (tasks.length < 2) return;
  const next = (tasks.indexOf(bubble.textContent) + 1) % tasks.length;
  bubble.textContent = tasks[next];
});
const loopSelector = '.hero, .activity-window, .status.live i, .office-overview, .thinking-dots i';
const loopObserver = new IntersectionObserver(entries => {
  for (const {target,isIntersecting} of entries) {
    target.classList.toggle('offscreen-motion', !isIntersecting);
    if (target.matches('.activity-window')) {
      activityVisible = isIntersecting;
      syncActivity();
    }
  }
});

function observeLoops(root) {
  root.querySelectorAll(loopSelector).forEach(node => loopObserver.observe(node));
}

function startActivity() {
  activityAnimation?.cancel();
  activityAnimation = null;
  const window = $('.activity-window');
  if (!window || !motionAllowed()) return;
  const list = $('ul',window);
  const rows = state.feed.length;
  if (rows < 2) return;
  const rowHeight = list.children[1].offsetTop - list.firstElementChild.offsetTop;
  const step = index => ({transform:`translateY(${-rowHeight*index}px)`});
  const frames = [step(0)];
  for (let i = 0; i < rows; i++) {
    frames.push({...step(i), offset:(i+0.90)/rows, easing:'cubic-bezier(.2,.7,.2,1)'});
    frames.push({...step(i+1), offset:(i+1)/rows});
  }
  activityVisible = false;
  loopObserver.unobserve(window);
  loopObserver.observe(window);
  window.onpointerenter = syncActivity;
  window.onpointerleave = () => queueMicrotask(syncActivity);
  activityAnimation = list.animate(frames,{duration:rows*3500,iterations:Infinity});
  syncActivity();
}

function syncMotion() {
  document.documentElement.classList.toggle('motion-off', !motionAllowed());
  if (motionAllowed()) observeLoops(document);
  else stopCounters();
  startActivity();
}

reducedMotion.addEventListener('change',syncMotion);
document.addEventListener('visibilitychange',() => {
  document.documentElement.classList.toggle('page-hidden',document.hidden);
  if (!document.hidden) updateClock();
  syncActivity();
});
new MutationObserver(records => {
  for (const record of records) {
    for (const node of record.removedNodes) {
      if (!(node instanceof Element)) continue;
      if (node.matches(loopSelector)) loopObserver.unobserve(node);
      node.querySelectorAll(loopSelector).forEach(item => loopObserver.unobserve(item));
    }
    for (const node of record.addedNodes) {
      if (!(node instanceof Element)) continue;
      loadStaffPhotos(node);
      if (!motionAllowed()) continue;
      if (node.matches(loopSelector)) loopObserver.observe(node);
      observeLoops(node);
    }
  }
}).observe(document.body,{childList:true,subtree:true});
function syncSidebarHeight() {
  const zoom = parseFloat(getComputedStyle(document.body).zoom) || Math.min(1, innerWidth / 1440);
  const height = window.visualViewport?.height ?? innerHeight;
  document.documentElement.style.setProperty('--app-vh', `${height / zoom}px`);
  document.documentElement.style.setProperty('--dispatch-width', `${Math.min(1120,innerWidth * (innerWidth <= 900 ? .94 : .78)) / zoom}px`);
  document.documentElement.style.setProperty('--dispatch-height', `${Math.min(760,height - 48) / zoom}px`);
}

syncSidebarHeight();
window.addEventListener('load', syncSidebarHeight);
window.addEventListener('resize', syncSidebarHeight);
window.visualViewport?.addEventListener('resize', syncSidebarHeight);
window.addEventListener('hashchange',loadRoute);
$('#search-icon').innerHTML = icon('search');
$('.dispatch').insertAdjacentHTML('afterbegin',icon('spark'));
init();
$('#team-summary').innerHTML = `数字员工 <b>${data.employees.length}</b> 位<br><b>${teamCounts[0]}</b> 位工作中 · <b>${teamCounts[1]}</b> 位待命`;
document.documentElement.classList.toggle('page-hidden',document.hidden);
syncMotion();
updateClock();
setInterval(updateClock,1000);
loadRoute();
initialView = false;
