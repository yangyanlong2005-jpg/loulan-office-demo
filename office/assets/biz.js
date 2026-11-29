'use strict';
// 经营数据四页：销售详情 / 库存供应链 / 产品与竞品 / 财务分析。依赖 app.js 的全局工具函数（调用时才使用）。数据全部来自 data.js 的 officeData.biz。
const bizState = {salesType:'全部', salesPeriod:'本周', salesDetailAll:false, wh:'全部仓', skuAll:false,
  prodPeriod:'本周', prodChannel:'全渠道', prodMetric:'销售额', feedType:'全部', deferred:{},
  finPeriod:'本月', finType:'全部'};
const bizMoney = v => '₸ ' + number(Math.round(v));
const bizPct = (v, d = 1) => (v * 100).toFixed(d) + '%';
const bizDelta = (v, goodWhenDown = false) => {
  const up = v >= 0, good = goodWhenDown ? !up : up;
  return `<span class="${good ? 'bz-up' : 'bz-dn'}">${up ? '↑' : '↓'} ${Math.abs(v).toFixed(1)}%</span>`;
};
const bizSeg = (items, selected, act, label) => `<div class="segment" role="group" aria-label="${label}">${items.map(item => button(item, act, item, item === selected ? 'active' : '', `aria-pressed="${item === selected}"`)).join('')}</div>`;
const bizDot = color => `<i class="bz-dot" style="background:${color}"></i>`;
const bizBar = (pct, color, cls = '') => `<div class="bz-bar ${cls}"><i style="width:${Math.max(0, Math.min(100, pct)).toFixed(1)}%;background:${color}"></i></div>`;
const bizThumb = img => `<img class="bz-thumb" src="assets/img/${img}.jpg" alt="" loading="lazy">`;
const bizTag = (text, tone = '') => `<span class="bz-tag ${tone}">${text}</span>`;
const bizHead = (title, note = '') => `<h2 class="bz-h">${title}${note ? `<small>${note}</small>` : ''}</h2>`;
const bizDemo = () => badge('数据为示意','prototype');
const bizCounter = (value, prefix = '', suffix = '') => counters(Math.round(value), prefix, suffix);

function bizDonut(parts, size, width, center, dim = -1) {
  const r = (size - width) / 2, c = 2 * Math.PI * r, total = parts.reduce((s, p) => s + p[1], 0) || 1;
  let offset = 0;
  const arcs = parts.map(([, value, color], i) => {
    const len = c * value / total;
    const arc = `<circle cx="${size/2}" cy="${size/2}" r="${r}" fill="none" stroke="${color}" stroke-width="${width}" stroke-dasharray="${Math.max(len - 3, 0).toFixed(1)} ${c.toFixed(1)}" stroke-dashoffset="${(-offset).toFixed(1)}" style="--i:${i}" ${dim >= 0 && dim !== i ? 'opacity=".28"' : ''}/>`;
    offset += len;
    return arc;
  }).join('');
  return `<div class="bz-donut" style="width:${size}px;height:${size}px"><svg width="${size}" height="${size}" viewBox="0 0 ${size} ${size}" aria-hidden="true"><circle cx="${size/2}" cy="${size/2}" r="${r}" fill="none" stroke="rgba(255,240,225,.06)" stroke-width="${width}"/><g class="bz-arcs">${arcs}</g></svg><div class="bz-donut-center">${center}</div></div>`;
}

function bizLine(series, labels, W = 740, H = 250) {
  const pl = 64, pr = 18, pt = 26, pb = 30, iw = W - pl - pr, ih = H - pt - pb;
  const peak = Math.max(...series.flatMap(s => s.values));
  const step = [50000,100000,150000,200000,250000,500000,750000,1000000].find(s => s * 4 >= peak * 1.12) || Math.ceil(peak / 4 / 1e6) * 1e6;
  const ymax = step * 4, n = labels.length;
  const fmtY = v => v >= 1e6 ? (v / 1e6).toFixed(v % 1e6 ? 1 : 0) + 'M' : v ? Math.round(v / 1000) + 'K' : '0';
  const out = [];
  for (let i = 0; i <= 4; i++) {
    const y = pt + ih * i / 4;
    out.push(`<line x1="${pl}" x2="${W - pr}" y1="${y}" y2="${y}" stroke="rgba(255,240,225,.07)"/><text x="${pl - 10}" y="${y + 4}" text-anchor="end" class="bz-axis">${fmtY(ymax * (1 - i / 4))}</text>`);
  }
  labels.forEach((label, i) => out.push(`<text x="${pl + iw * i / (n - 1)}" y="${H - 8}" text-anchor="middle" class="bz-axis">${label}</text>`));
  series.forEach(({key, values, color, fill}) => {
    const pts = values.map((v, i) => [pl + iw * i / (n - 1), pt + ih * (1 - v / ymax)]);
    const d = 'M' + pts.map(([x, y]) => x.toFixed(1) + ',' + y.toFixed(1)).join(' L');
    if (fill) out.push(`<defs><linearGradient id="bzg-${key}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="${color}" stop-opacity=".18"/><stop offset="1" stop-color="${color}" stop-opacity="0"/></linearGradient></defs><path class="bz-area" d="${d} L${pts[n-1][0].toFixed(1)},${pt + ih} L${pts[0][0].toFixed(1)},${pt + ih} Z" fill="url(#bzg-${key})"/>`);
    out.push(`<path class="bz-line" d="${d}" pathLength="1" fill="none" stroke="${color}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`);
    const [x, y] = pts[n - 1];
    out.push(`<g class="bz-end"><circle cx="${x}" cy="${y}" r="4" fill="${color}" stroke="#1E1A17" stroke-width="2"/><text x="${x - 8}" y="${y - 10}" text-anchor="end" class="bz-endlabel">${bizMoney(values[n - 1])}</text></g>`);
  });
  return `<svg class="bz-linechart" viewBox="0 0 ${W} ${H}" role="img" aria-label="销售趋势折线图">${out.join('')}</svg>`;
}

function bizSpark(values, color, W = 104, H = 30) {
  const max = Math.max(...values), min = Math.min(...values), n = values.length;
  const pts = values.map((v, i) => `${(W * i / (n - 1)).toFixed(1)},${(H - 4 - (H - 8) * (v - min) / ((max - min) || 1)).toFixed(1)}`).join(' ');
  return `<svg class="bz-spark" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" aria-hidden="true"><polyline class="bz-line" pathLength="1" points="${pts}" fill="none" stroke="${color}" stroke-width="1.6"/></svg>`;
}

// 把派活弹窗打开到指定数字员工，并预填指令
function bizDispatch(name, message) {
  openDispatch();
  const id = employeeIds.get(name);
  const dialog = $('.dispatch-dialog');
  const target = dialog && $(`[data-act="dispatch-select"][data-id="${id}"]`, dialog);
  if (!target) return;
  const members = target.closest('.org-members');
  if (members?.inert) {
    const toggle = $(`[aria-controls="${members.id}"]`, dialog);
    if (toggle) toggleDispatch(toggle);
  }
  selectDispatch(target, id);
  const form = $('.dispatch-form', dialog);
  form.elements.message.value = message;
  target.scrollIntoView({block:'nearest'});
}

/* ---------- 销售详情 ---------- */
function salesPage() {
  const B = data.biz, P = B.sales[bizState.salesPeriod], type = bizState.salesType;
  const all = B.channels.map(([name, kind]) => ({name, kind, color:B.colors[name], v:P.byChannel[name]}));
  const rows = all.filter(c => type === '全部' || c.kind === type);
  const sum = list => list.reduce((s, c) => s + c.v[0], 0);
  const prev = list => list.reduce((s, c) => s + c.v[0] / (1 + c.v[3] / 100), 0);
  const total = sum(rows), orders = rows.reduce((s, c) => s + c.v[1], 0), grand = sum(all);
  const online = all.filter(c => c.kind === '线上'), offline = all.filter(c => c.kind === '线下');
  const onSum = sum(online), offSum = sum(offline);
  const kpi = (cls, label, value, meta, muted = false) => `<section class="panel bz-card bz-kpi ${cls} ${muted ? 'muted' : ''}"><div class="bz-lab">${label}</div><div class="bz-big">${value}</div><div class="bz-meta">${meta}</div></section>`;
  const kpis = `<div class="bz-grid bz-kpis">
    ${kpi('lead', `${P.range} · ${type === '全部' ? '总' : type}销售额`, bizCounter(total,'₸ '), `${bizDelta((total / prev(rows) - 1) * 100)}${P.compare} · 订单 <b>${number(orders)}</b>`)}
    ${kpi('', `${bizDot(B.colors.Kaspi)}线上销售额`, bizCounter(onSum,'₸ '), `${bizDelta((onSum / prev(online) - 1) * 100)}占比 <b>${bizPct(onSum / grand)}</b>`, type === '线下')}
    ${kpi('', `${bizDot(B.colors['门店'])}线下销售额`, bizCounter(offSum,'₸ '), `${bizDelta((offSum / prev(offline) - 1) * 100)}占比 <b>${bizPct(offSum / grand)}</b>`, type === '线上')}
    ${kpi('', '客单价', bizCounter(total / orders,'₸ '), `${bizDelta(P.aovChange)}退货率 <b>${P.returnRate}</b>`)}</div>`;
  const series = [];
  if (type !== '线下') series.push({key:'on', values:P.online, color:B.colors.Kaspi, fill:true});
  if (type !== '线上') series.push({key:'off', values:P.offline, color:B.colors['门店'], fill:type === '线下'});
  const totals = P.labels.map((_, i) => (type !== '线下' ? P.online[i] : 0) + (type !== '线上' ? P.offline[i] : 0));
  const peakAt = totals.indexOf(Math.max(...totals));
  const trend = `<section class="panel bz-card">${bizHead('销售趋势', `${type === '全部' ? '线上 / 线下' : type} · ${P.trendNote}（₸）`)}
    <div class="bz-legend">${type !== '线下' ? `<span>${bizDot(B.colors.Kaspi)}线上</span>` : ''}${type !== '线上' ? `<span>${bizDot(B.colors['门店'])}线下</span>` : ''}<span class="bz-note">峰值 ${P.labels[peakAt]} · ${bizMoney(totals[peakAt])}</span></div>
    ${bizLine(series, P.labels)}</section>`;
  const share = `<section class="panel bz-card">${bizHead('渠道占比', P.range)}
    <div class="bz-share">${bizDonut(rows.map(c => [c.name, c.v[0], c.color]), 172, 24, `<div><b class="bz-donut-num">${rows.length}</b><small>个渠道</small></div>`)}
    <div class="bz-share-rows">${rows.map(c => `<div class="bz-share-row">${bizDot(c.color)}<span>${c.name}</span><b>${bizPct(c.v[0] / total)}</b></div>`).join('')}</div></div>
    ${type === '全部' ? `<div class="bz-split"><i style="flex:${onSum};background:${B.colors.Kaspi}"></i><i style="flex:${offSum};background:${B.colors['门店']}"></i></div><div class="bz-split-label"><span>线上 ${bizPct(onSum / grand)}</span><span>线下 ${bizPct(offSum / grand)}</span></div>` : `<p class="bz-note bz-filter-note">已筛选：仅${type}渠道 · 占全部 ${bizPct(total / grand)}</p>`}</section>`;
  const maxV = Math.max(...rows.map(c => c.v[0]));
  const spark = c => {
    const base = c.kind === '线上' ? P.online : P.offline;
    return base.map((v, i) => v * (1 + Math.sin(i * 1.7 + c.name.length) * 0.06));
  };
  const table = `<section class="panel bz-card">${bizHead('渠道明细', `${bizState.salesPeriod} · ${P.range}`)}
    <table class="bz-table"><thead><tr><th>渠道</th><th>类型</th><th class="r">销售额</th><th>占比</th><th class="r">订单</th><th class="r">客单价</th><th class="r">转化率</th><th class="r">${P.compare.replace('较','环比 ')}</th><th>走势</th></tr></thead><tbody>
    ${rows.map(c => `<tr><td><span class="bz-name">${bizDot(c.color)}<b>${c.name}</b></span></td><td>${bizTag(c.kind, c.kind === '线上' ? 'gold' : 'green')}</td><td class="r"><b>${bizMoney(c.v[0])}</b></td>
      <td class="bz-share-cell"><div>${bizBar(c.v[0] / maxV * 100, c.color)}<span>${bizPct(c.v[0] / total)}</span></div></td><td class="r">${c.v[1]}</td><td class="r">${bizMoney(c.v[0] / c.v[1])}</td><td class="r">${c.v[2]}</td><td class="r">${bizDelta(c.v[3])}</td><td>${bizSpark(spark(c), c.color)}</td></tr>`).join('')}
    </tbody><tfoot><tr><td><b>合计</b></td><td></td><td class="r"><b>${bizMoney(total)}</b></td><td></td><td class="r"><b>${number(orders)}</b></td><td class="r">${bizMoney(total / orders)}</td><td></td><td class="r">${bizDelta((total / prev(rows) - 1) * 100)}</td><td></td></tr></tfoot></table></section>`;
  const idx = P.labels.map((_, i) => i).reverse();
  const shown = bizState.salesDetailAll ? idx : idx.slice(0, 4);
  const detail = `<section class="panel bz-card">${bizHead(P.detailTitle, bizState.salesDetailAll ? `全部 ${idx.length} 段` : `最近 4 段 · 共 ${idx.length} 段`)}
    <table class="bz-table"><thead><tr><th>时间</th><th class="r">线上</th><th class="r">线下</th><th class="r">合计</th><th class="r">订单</th></tr></thead><tbody>
    ${shown.map(i => `<tr><td><b>${P.labels[i]}</b></td><td class="r ${type === '线下' ? 'dim' : ''}">${bizMoney(P.online[i])}</td><td class="r ${type === '线上' ? 'dim' : ''}">${bizMoney(P.offline[i])}</td><td class="r"><b>${bizMoney(P.online[i] + P.offline[i])}</b></td><td class="r">${P.orders[i]}</td></tr>`).join('')}</tbody></table>
    <div class="bz-actions">${button(bizState.salesDetailAll ? '收起' : `查看全部 ${idx.length} 段`, 'biz-sales-detail', '', 'button small flat', `aria-expanded="${bizState.salesDetailAll}"`)}${button('导出表格', 'biz-export', '', 'button small flat')}</div></section>`;
  const bestMax = P.best[0][2];
  const best = `<section class="panel bz-card">${bizHead('畅销商品', `${bizState.salesPeriod} · 按销售额`)}
    ${P.best.map(([img, name, v], k) => `<div class="bz-best">${bizThumb(img)}<div><p>${name}</p>${bizBar(v / bestMax * 100, k ? 'rgba(255,240,225,.28)' : B.colors.Kaspi)}</div><b>${bizMoney(v)}</b></div>`).join('')}
    <div class="bz-actions"><a class="button small flat" href="#products">完整排行见「产品与竞品」</a></div></section>`;
  const tools = bizSeg(['全部','线上','线下'], type, 'biz-sales-type', '渠道类型') + bizSeg(['昨日','本周','本月'], bizState.salesPeriod, 'biz-sales-period', '时间范围') + bizDemo();
  return `<div class="bz-page">${heading('销售详情','线上（Kaspi / Ozon / Wildberries）与线下（门店 / 批发）分开统计 · 阿拉木图时间',tools)}
    ${kpis}<div class="bz-grid bz-g-16-1">${trend}${share}</div><div class="bz-grid">${table}</div><div class="bz-grid bz-g-16-1">${detail}${best}</div></div>`;
}

/* ---------- 库存供应链 ---------- */
function stockRows() {
  const B = data.biz, wi = B.warehouses.findIndex(w => w[0] === bizState.wh);
  return B.skus.map(([img, name, code, split, transit, daily, suggest, reason]) => {
    const qty = wi < 0 ? split.reduce((a, b) => a + b, 0) : split[wi];
    const rate = wi < 0 ? daily : daily * B.warehouseSales[wi];
    const days = Math.round(qty / rate);
    return {img, name, code, qty, transit:wi <= 0 ? transit : 0, rate, days, suggest, reason};
  }).sort((a, b) => a.days - b.days);
}
const turnColor = d => d < 20 ? '#D92D33' : d <= 90 ? '#D4A85A' : '#7A8EA8';
const turnTag = d => d < 20 ? bizTag('! 急需补货','red') : d <= 90 ? bizTag('健康','gold') : bizTag('积压','blue');

function stockPage() {
  const B = data.biz, wh = bizState.wh, [value, units, transit, skuCount, turn, turnDelta] = B.stockKpi[wh];
  const rows = stockRows(), alerts = rows.filter(r => r.days < 20), soon = alerts.filter(r => r.days <= 10).length;
  const kpi = (label, value, meta, cls = '') => `<section class="panel bz-card bz-kpi ${cls}"><div class="bz-lab">${label}</div><div class="bz-big">${value}</div><div class="bz-meta">${meta}</div></section>`;
  const kpis = `<div class="bz-grid bz-kpis">
    ${kpi(`${wh === '全部仓' ? '' : wh + ' · '}库存总货值`, bizCounter(value,'₸ '), `在库 <b>${number(units)}</b> 件 · 在途 <b>${number(transit)}</b> 件`, 'lead')}
    ${kpi('在售 SKU', bizCounter(skuCount,'',' 款'), `其中 <b>${alerts.length}</b> 款低于安全库存`)}
    ${kpi('平均周转天数', bizCounter(turn,'',' 天'), `<span class="bz-up">↓ ${Math.abs(turnDelta)} 天</span>较上月（越低越好）`)}
    ${kpi(`${bizDot('#D92D33')}补货预警`, bizCounter(alerts.length,'',' 款'), soon ? `<span class="bz-dn">! ${soon} 款 10 天内售罄</span>` : '暂无 10 天内售罄', 'alert')}</div>`;
  const shown = bizState.skuAll ? rows : rows.slice(0, 6);
  const table = `<section class="panel bz-card">${bizHead('SKU 库存与周转', `${wh} · 按周转天数 · 显示 ${shown.length} / ${rows.length} 款`)}
    <div class="bz-legend"><span>${bizDot('#D92D33')}&lt; 20 天 需补货</span><span>${bizDot('#D4A85A')}20–90 天 健康</span><span>${bizDot('#7A8EA8')}&gt; 90 天 积压</span></div>
    <table class="bz-table"><thead><tr><th>商品 / SKU</th><th class="r">可用库存</th><th class="r">在途</th><th class="r">日均销量</th><th>周转天数</th><th>状态</th></tr></thead><tbody>
    ${shown.map(r => `<tr><td><span class="bz-name">${bizThumb(r.img)}<span><b>${r.name}</b><small>${r.code}</small></span></span></td><td class="r"><b>${number(r.qty)}</b></td><td class="r">${r.transit ? number(r.transit) : '—'}</td><td class="r">${r.rate.toFixed(1)}</td>
      <td class="bz-turn"><div>${bizBar(Math.min(r.days, 180) / 180 * 100, turnColor(r.days))}<span>${r.days} 天</span></div></td><td>${turnTag(r.days)}</td></tr>`).join('')}</tbody></table>
    <div class="bz-actions">${button(bizState.skuAll ? '收起' : `展开全部 ${rows.length} 款`, 'biz-sku-all', '', 'button small flat', `aria-expanded="${bizState.skuAll}"`)}</div></section>`;
  const alert = `<section class="panel bz-card bz-alerts">${bizHead(`${bizDot('#D92D33')}补货预警`, '按可售天数')}
    <div>${alerts.length ? alerts.map(r => `<div class="bz-alert"><b>${r.name}</b><span class="${r.days < 15 ? 'bz-dn' : 'bz-warn'}">${r.days} 天</span><small>${r.reason}</small><small>建议补 <b>${r.suggest}</b></small></div>`).join('') : '<p class="bz-note">当前仓库暂无补货预警</p>'}</div>
    <div class="bz-actions">${button('生成补货单','biz-restock','','button small primary')}${button('派给小价核成本','biz-cost','','button small ghost')}</div></section>`;
  const steps = B.transit.map(([name, date, s], k) => `<li class="bz-step ${s}" style="--i:${k}"><i></i><b>${name}</b><small>${date}</small></li>`).join('');
  const transitCard = `<section class="panel bz-card">${bizHead('在途货物与到货节点', '批次 LL-2611-02 · 1 240 件')}
    <ol class="bz-steps">${steps}</ol>
    ${B.batches.map(([a, b, s, tone, eta]) => `<div class="bz-batch"><b>${a}</b><span>${b}</span>${bizTag(s, tone)}<span class="bz-eta">ETA ${eta}</span></div>`).join('')}</section>`;
  const wi = B.warehouses.findIndex(w => w[0] === wh);
  const whCard = `<section class="panel bz-card">${bizHead('库存分布', '按仓 · 件')}
    <div class="bz-share">${bizDonut(B.warehouses.map(w => [w[1], w[2], w[3]]), 150, 20, `<div><b class="bz-donut-num">${number(wi < 0 ? 6820 : B.warehouses[wi][2])}</b><small>${wi < 0 ? '件在库' : wh + '在库'}</small></div>`, wi)}
    <div class="bz-share-rows">${B.warehouses.map((w, i) => `<button class="bz-share-row bz-wh ${wi === i ? 'on' : ''}" data-act="biz-wh" data-id="${w[0]}" aria-pressed="${wi === i}">${bizDot(w[3])}<span>${w[1]}</span><b>${number(w[2])}</b></button>`).join('')}</div></div></section>`;
  const supplier = `<section class="panel bz-card">${bizHead('供应商交期', '近 90 天')}
    <table class="bz-table"><thead><tr><th>供应商（占位名）</th><th class="r">平均交期</th><th>准时率</th><th>下一批</th></tr></thead><tbody>
    ${B.suppliers.map(([n, c, d, p, x]) => `<tr><td><b>${n}</b><small class="bz-sub">${c}</small></td><td class="r"><b>${d}</b> 天</td><td class="bz-turn"><div>${bizBar(p, p >= 90 ? '#9CC0A4' : p >= 80 ? '#D4A85A' : '#D92D33')}<span>${p}%</span></div></td><td>${x}</td></tr>`).join('')}</tbody></table></section>`;
  const tools = bizSeg(['全部仓','中心仓','门店','平台仓'], wh, 'biz-wh', '仓库') + bizDemo();
  return `<div class="bz-page">${heading('库存供应链','库存、周转、在途与补货 · 每日 09:00 更新',tools)}
    ${kpis}<div class="bz-grid bz-g-175-1">${table}${alert}</div><div class="bz-grid bz-g-125-1">${transitCard}${whCard}</div><div class="bz-grid">${supplier}</div></div>`;
}

/* ---------- 产品与竞品 ---------- */
function productsPage() {
  const B = data.biz, f = B.periodFactor[bizState.prodPeriod], ch = bizState.prodChannel, metric = bizState.prodMetric;
  const items = B.products.map(([img, name, channel, price, qty, onShare, move]) => {
    const share = ch === '全渠道' ? 1 : ch === '线上' ? onShare : 1 - onShare;
    const units = Math.max(1, Math.round(qty * f * share));
    return {img, name, channel, price, units, revenue:units * price, move};
  }).sort((a, b) => metric === '销量' ? b.units - a.units || b.revenue - a.revenue : b.revenue - a.revenue);
  const max = metric === '销量' ? items[0].units : items[0].revenue;
  const moveCls = m => m.startsWith('↑') ? 'bz-up' : m.startsWith('↓') ? 'bz-dn' : 'bz-note';
  const rank = `<section class="panel bz-card">${bizHead('产品排行榜', `${bizState.prodPeriod} · ${ch}`)}
    <div class="bz-rank-tools">${bizSeg(['销售额','销量'], metric, 'biz-metric', '排行指标')}<span class="bz-note">名次变化较上期</span></div>
    <ol class="bz-rank">${items.map((it, k) => `<li class="${k < 3 ? 'top' : ''}"><span class="bz-no">${k + 1}</span>${bizThumb(it.img)}<div class="bz-rank-name"><p>${it.name}</p><small>${it.channel} · 单价 ${bizMoney(it.price)}</small></div>
      ${bizBar((metric === '销量' ? it.units : it.revenue) / max * 100, k === 0 ? B.colors.Kaspi : 'rgba(255,240,225,.26)', 'thick')}
      <b>${metric === '销量' ? number(it.units) + ' 件' : bizMoney(it.revenue)}</b><small class="bz-sub">${metric === '销量' ? bizMoney(it.revenue) : number(it.units) + ' 件'}</small><span class="${moveCls(it.move)}">${it.move}</span></li>`).join('')}</ol></section>`;
  const types = ['促销','内容','新品','活动'];
  const feed = B.competitorFeed.filter(r => bizState.feedType === '全部' || r[3] === bizState.feedType);
  const toneColor = {gold:'#D4A85A',purple:'#C7B3E3',blue:'#7A8EA8',green:'#9CC0A4'};
  const comp = `<section class="panel bz-card">${bizHead('竞品营销动态', '近 7 天 · 4 个竞品（代称）')}
    <div class="bz-chips" role="group" aria-label="动态类型">${['全部', ...types].map(t => { const n = t === '全部' ? B.competitorFeed.length : B.competitorFeed.filter(r => r[3] === t).length; return `<button class="bz-tag ${t === '全部' ? '' : B.feedTone[t]} ${bizState.feedType === t ? 'on' : ''}" data-act="biz-feed" data-id="${t}" aria-pressed="${bizState.feedType === t}">${t} ${n}</button>`; }).join('')}</div>
    <ol class="bz-feed">${feed.map(([d, who, where, t, x, y]) => `<li><time>${d}</time><i style="background:${toneColor[B.feedTone[t]]}"></i><div><p class="bz-feed-head"><b>${who}</b>${bizTag(where)}${bizTag(t, B.feedTone[t])}</p><p>${x}</p><small>${y}</small></div></li>`).join('')}</ol></section>`;
  const sugg = B.suggestions.map(([p, tone, title, basis, advice, owner, helper, order], k) => {
    const deferred = bizState.deferred[k];
    return `<section class="panel bz-card bz-sugg ${deferred ? 'deferred' : ''}"><div class="bz-sugg-top">${bizTag((tone === 'red' ? '! ' : '') + '优先级 ' + p, tone)}<small class="bz-note">依据 竞品动态 + ${bizState.prodPeriod}销售</small></div>
      <h3>${title}</h3><p class="bz-basis">${basis}</p><p class="bz-advice">${advice}</p>
      <div class="bz-owner">${avatar(employeeIds.get(owner))}<span>负责人 <b>${employeeLabel(employeeIds.get(owner))}</b><small>协作 ${helper}</small></span></div>
      <div class="bz-actions">${button(icon('spark') + '一键派活','biz-suggest',String(k),'button small ' + (k === 0 ? 'primary' : 'ghost'))}${button(deferred ? '已稍后 · 撤销' : '稍后','biz-defer',String(k),'button small flat',`aria-pressed="${!!deferred}"`)}</div></section>`;
  }).join('');
  const price = `<section class="panel bz-card">${bizHead('价格对比', '同平台同规格')}
    ${B.prices.map(([name, list]) => `<div class="bz-price"><p>${name}</p>${list.map(([who, v]) => `<div class="bz-price-row"><span>${who}</span>${bizBar(v / 46000 * 100, who === '我方' ? B.colors.Kaspi : 'rgba(255,240,225,.3)')}<b>${bizMoney(v)}</b></div>`).join('')}</div>`).join('')}</section>`;
  const voice = `<section class="panel bz-card">${bizHead('本周关注', '竞品声量')}
    ${B.voice.map(([who, v]) => `<div class="bz-price-row bz-voice"><span>${who}</span>${bizBar(v, who === '我方' ? B.colors.Kaspi : 'rgba(255,240,225,.3)', 'thick')}<b>${v}</b></div>`).join('')}
    <p class="bz-note bz-voice-note">声量 = 近 7 天促销 + 内容条数加权（0–100）</p></section>`;
  const tools = bizSeg(['昨日','本周','本月'], bizState.prodPeriod, 'biz-prod-period', '时间范围') + bizSeg(['全渠道','线上','线下'], ch, 'biz-prod-channel', '渠道') + bizDemo();
  return `<div class="bz-page">${heading('产品与竞品','产品排行、竞品营销动态与营销建议',tools)}
    <div class="bz-grid bz-g-155-1">${rank}${comp}</div>
    <div class="bz-sugg-head"><h2>营销建议</h2><span class="bz-note">数字员工根据销售与竞品动态整理，Elvin团队审核后执行</span></div>
    <div class="bz-grid bz-g-3">${sugg}</div><div class="bz-grid bz-g-2">${price}${voice}</div></div>`;
}

const bizRerender = () => { render(); $('#view').classList.add('bz-swap'); if (motionAllowed()) startCounters(); };
const bizActions = {
  'biz-sales-type':el => { bizState.salesType = el.dataset.id; bizRerender(); },
  'biz-sales-period':el => { bizState.salesPeriod = el.dataset.id; bizState.salesDetailAll = false; bizRerender(); },
  'biz-sales-detail':() => { bizState.salesDetailAll = !bizState.salesDetailAll; render(); $('[data-act="biz-sales-detail"]')?.focus({preventScroll:true}); },
  'biz-export':() => toast('表格已整理（示意），正式版可导出 Excel'),
  'biz-wh':el => { bizState.wh = bizState.wh === el.dataset.id && el.classList.contains('bz-wh') ? '全部仓' : el.dataset.id; bizState.skuAll = false; bizRerender(); },
  'biz-sku-all':() => { bizState.skuAll = !bizState.skuAll; render(); $('[data-act="biz-sku-all"]')?.focus({preventScroll:true}); },
  'biz-restock':() => toast('补货单草稿已生成（示意），待 Elvin团队确认'),
  'biz-cost':() => bizDispatch('小价', '核算补货成本：' + stockRows().filter(r => r.days < 20).map(r => r.name + ' ' + r.suggest).join('、')),
  'biz-prod-period':el => { bizState.prodPeriod = el.dataset.id; bizRerender(); },
  'biz-prod-channel':el => { bizState.prodChannel = el.dataset.id; bizRerender(); },
  'biz-metric':el => { bizState.prodMetric = el.dataset.id; bizRerender(); },
  'biz-feed':el => { bizState.feedType = el.dataset.id; render(); $(`[data-act="biz-feed"][data-id="${el.dataset.id}"]`)?.focus({preventScroll:true}); },
  'biz-suggest':el => { const s = data.biz.suggestions[Number(el.dataset.id)]; bizDispatch(s[5], s[7]); },
  'biz-defer':el => {
    const k = Number(el.dataset.id);
    bizState.deferred[k] = !bizState.deferred[k];
    render();
    $(`[data-act="biz-defer"][data-id="${k}"]`)?.focus({preventScroll:true});
    toast(bizState.deferred[k] ? '已标记稍后处理' : '已恢复为待处理');
  },
  'biz-fin-period':el => { bizState.finPeriod = el.dataset.id; bizRerender(); },
  'biz-fin-type':el => { bizState.finType = el.dataset.id; bizRerender(); },
};

/* ---------- 财务分析 ---------- */
function financeScope() {
  const F = data.biz.finance, colors = data.biz.colors;
  const period = bizState.finPeriod, type = bizState.finType, season = period !== '本月';
  const chans = F.ch.filter(([, typ]) => type === '全部' || typ === type).map(([name, typ, sm, om, sq, oq]) => {
    const sales = season ? sq : sm, orders = season ? oq : om;
    const fee = Math.round(sales * F.feeRate[name] / 100);
    return {name, typ, sales, orders, fee, color: colors[name], rate: F.feeRate[name]};
  });
  const sales = chans.reduce((s, c) => s + c.sales, 0);
  const orders = chans.reduce((s, c) => s + c.orders, 0);
  const fees = chans.reduce((s, c) => s + c.fee, 0);
  const cogs = Math.round(sales * F.cogsRate);
  const adsRows = F.ads.filter(([, typ]) => type === '全部' || typ === type).map(([name, typ, am, aa, qm, qa]) => {
    const spend = season ? qm : am, attr = season ? qa : aa;
    return {name, typ, spend, attr, roas: spend ? attr / spend : 0};
  });
  const ads = adsRows.reduce((s, c) => s + c.spend, 0);
  const attr = adsRows.reduce((s, c) => s + c.attr, 0);
  const first = Math.round(sales * F.firstMileRate);
  const last = Math.round(sales * F.lastMileRate);
  const fullSales = F.ch.reduce((s, c) => s + (season ? c[4] : c[2]), 0);
  const share = sales / (fullSales || 1);
  const importValue = Math.round(F.purchases[period].total * share);
  const outputVat = Math.round(sales * F.vatRate);
  const netSales = sales - outputVat;
  const inputVat = Math.round(importValue * F.importVatRate);
  const vatPayable = outputVat - inputVat;
  const other = Math.round(F.periodFixed[period] * share);
  const pbt = netSales - cogs - first - last - fees - ads - other;
  const cit = pbt > 0 ? Math.round(pbt * F.citRate) : 0;
  const tax = cit + Math.max(0, vatPayable);
  const profit = pbt - cit;
  const costs = cogs + first + last + fees + ads + other + tax;
  const roi = costs ? profit / costs * 100 : 0;
  const variable = cogs + first + last + fees;
  const cm = sales ? netSales / sales - variable / sales : 0;
  const be = cm > 0 ? Math.round((other + ads) / cm) : 0;
  const pieces = Math.max(1, Math.round(F.pieces[period] * share));
  const perOrder = orders ? Math.round(costs / orders) : 0;
  const perPiece = Math.round(costs / pieces);
  const mediaShare = (type === '全部') ? 1 : ads / (season
    ? F.ads.reduce((s, r) => s + r[4], 0)
    : F.ads.reduce((s, r) => s + r[2], 0) || 1);
  const scaleRows = (rows, k) => rows.map(([n, v]) => [n, Math.max(0, Math.round(v * k))]);
  let media = F.media[period];
  let web = type === '线下' ? null : F.web[period];
  if (type !== '全部' && media) media = scaleRows(media, mediaShare);
  return {F, period, type, chans, sales, orders, fees, cogs, ads, adsRows, attr,
    first, last, other, importValue, outputVat, netSales, inputVat, vatPayable, tax, cit,
    pbt, profit, costs, roi, be, pieces, perOrder, perPiece,
    purch: F.purchases[period], stock: F.stock, media, web, compare: F.compare[period], range: F.range[period]};
}

function fnGauge(pct, label, value, tone, size = 100, track = 12, tick) {
  const r = (size - 22) / 2, c = 2 * Math.PI * r, mid = size / 2;
  const off = c * (1 - Math.max(0, Math.min(pct, 1)));
  let mark = '';
  if (tick != null) {
    const ang = (-90 + 360 * tick) * Math.PI / 180;
    const x1 = mid + (r - track / 2 - 2) * Math.cos(ang), y1 = mid + (r - track / 2 - 2) * Math.sin(ang);
    const x2 = mid + (r + track / 2 + 4) * Math.cos(ang), y2 = mid + (r + track / 2 + 4) * Math.sin(ang);
    mark = `<line x1="${x1.toFixed(1)}" y1="${y1.toFixed(1)}" x2="${x2.toFixed(1)}" y2="${y2.toFixed(1)}" stroke="#F7EFE6" stroke-width="2" stroke-linecap="round"/>`;
  }
  return `<div class="fn-gauge"><svg width="${size}" height="${size}" viewBox="0 0 ${size} ${size}" aria-hidden="true">
    <circle cx="${mid}" cy="${mid}" r="${r}" fill="none" stroke="#2A2421" stroke-width="${track}"/>
    <circle cx="${mid}" cy="${mid}" r="${r}" fill="none" stroke="${tone}" stroke-width="${track}" stroke-linecap="round"
      stroke-dasharray="${c.toFixed(2)}" stroke-dashoffset="${off.toFixed(2)}" transform="rotate(-90 ${mid} ${mid})"/>${mark}</svg>
    <div class="fn-gv">${value}</div><div class="fn-gl">${label}</div></div>`;
}

function fnForecast(F, W = 520, H = 248) {
  const labels = F.forecast.labels, vals = F.forecast.values, n = labels.length;
  const pl = 44, pr = 28, pt = 22, pb = 26, iw = W - pl - pr, ih = H - pt - pb;
  const ymin = F.forecast.ymin || -50e6, ymax = F.forecast.ymax || 12e6;
  const X = i => pl + iw * i / (n - 1);
  const Y = v => pt + ih * (1 - (v - ymin) / (ymax - ymin));
  const g = [];
  for (const tick of [-40e6, -20e6, 0, 10e6]) {
    const y = Y(tick);
    g.push(`<line x1="${pl}" x2="${W - pr}" y1="${y.toFixed(1)}" y2="${y.toFixed(1)}" stroke="#2A2421" stroke-width="1"/>`);
    g.push(`<text x="${pl - 6}" y="${y + 4}" text-anchor="end" class="fn-axis">${tick ? tick / 1e6 + 'M' : '0'}</text>`);
  }
  const z = Y(0);
  g.push(`<line x1="${pl}" x2="${W - pr}" y1="${z.toFixed(1)}" y2="${z.toFixed(1)}" stroke="#D9C8B4" stroke-width="1" stroke-dasharray="4 3"/>`);
  const path = 'M' + vals.map((v, i) => `${X(i).toFixed(1)},${Y(v).toFixed(1)}`).join(' L');
  g.push(`<path d="${path} L${X(n - 1).toFixed(1)},${z.toFixed(1)} L${X(0).toFixed(1)},${z.toFixed(1)} Z" fill="#D4A85A" fill-opacity=".22"/>`);
  g.push(`<path class="bz-line" d="${path}" pathLength="1" fill="none" stroke="#D4A85A" stroke-width="3" stroke-linejoin="round"/>`);
  labels.forEach((lab, i) => g.push(`<text x="${X(i).toFixed(1)}" y="${H - 6}" text-anchor="middle" class="fn-axis fn-axis-sm">${i === n - 1 ? '28年1月' : lab}</text>`));
  const iNov = 1, x = X(iNov), y = Y(vals[iNov]);
  g.push(`<circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="4.5" fill="#D4A85A" stroke="#1A1613" stroke-width="2"/>`);
  let i0 = vals.findIndex((v, i) => i && v >= 0);
  if (i0 < 0) i0 = n - 1;
  const iNeg = Math.max(0, i0 - 1), den = Math.abs(vals[iNeg]) + Math.max(vals[i0], 1);
  const t = den ? Math.abs(vals[iNeg]) / den : 1;
  const xc = X(iNeg) + (X(i0) - X(iNeg)) * t;
  g.push(`<line x1="${xc.toFixed(1)}" x2="${xc.toFixed(1)}" y1="${pt}" y2="${pt + ih}" stroke="#9AD3AB" stroke-width="1.5" stroke-dasharray="3 3"/>`);
  g.push(`<circle cx="${xc.toFixed(1)}" cy="${z.toFixed(1)}" r="5.5" fill="#9AD3AB" stroke="#1A1613" stroke-width="2"/>`);
  const xe = X(i0), ye = Y(vals[i0]);
  g.push(`<circle cx="${xe.toFixed(1)}" cy="${ye.toFixed(1)}" r="3.5" fill="#9AD3AB" stroke="#1A1613" stroke-width="2"/>`);
  g.push(`<text x="${(xe - 10).toFixed(1)}" y="${(ye - 8).toFixed(1)}" text-anchor="end" class="fn-lab">${bizMoney(F.forecast.end)}</text>`);
  return `<svg class="fn-chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="累计资金回本预测">${g.join('')}</svg>`;
}

function fnFunnel(title, steps, color) {
  const top = Math.max(...steps.map(s => s[1]), 1);
  const rows = steps.map(([name, val]) => {
    const w = Math.max(16, val / top * 100);
    return `<span class="fn-fn">${name}</span><div class="fn-track"><i style="width:${w.toFixed(1)}%;background:${color}"></i></div><b class="num">${number(val)}</b>`;
  }).join('');
  return `<div class="fn-funnel"><div class="fn-k">${title}</div><div class="fn-fun">${rows}</div></div>`;
}

function fnRoiSpark(rows, W = 280, H = 52) {
  const vals = rows.map(r => r[1]);
  const max = Math.max(...vals, 0), min = Math.min(...vals, 0), span = (max - min) || 1;
  const n = vals.length;
  const pts = vals.map((v, i) => `${(W * i / (n - 1)).toFixed(1)},${(H - 6 - (H - 12) * (v - min) / span).toFixed(1)}`);
  const zero = (H - 6 - (H - 12) * (0 - min) / span).toFixed(1);
  const labels = rows.map((r, i) => `<text x="${(W * i / (n - 1)).toFixed(1)}" y="${H}" text-anchor="middle" class="fn-axis fn-axis-sm">${r[0]}</text>`).join('');
  return `<svg class="fn-spark" viewBox="0 0 ${W} ${H + 12}" width="100%" height="64" aria-hidden="true">
    <line x1="0" x2="${W}" y1="${zero}" y2="${zero}" stroke="#2A2421" stroke-dasharray="3 3"/>
    <polyline class="bz-line" pathLength="1" points="${pts.join(' ')}" fill="none" stroke="#D4A85A" stroke-width="2" stroke-linejoin="round"/>
    ${labels}</svg>`;
}

function financePage() {
  const M = financeScope(), F = M.F, type = M.type;
  const salesMeta = M.compare != null && type === '全部'
    ? `${bizDelta(M.compare)}较上月同期 · 订单 ${number(M.orders)}`
    : `订单 ${number(M.orders)}`;
  const kpis = `<div class="fn-kpis">
    <div class="fn-inner"><div class="fn-k">本月净利润 ${M.profit >= 0 ? '<span class="fn-tag">盈利 ↑</span>' : '<span class="fn-tag down">亏损 ↓</span>'}</div>
      <div class="fn-big ${M.profit >= 0 ? 'profit' : 'loss'}"><small>₸</small>${bizCounter(M.profit)}</div>
      <div class="fn-meta">税前 ${bizMoney(M.pbt)} · ROI ${M.roi.toFixed(1)}%${M.be && M.sales >= M.be ? ' · 已过盈亏平衡' : ''}</div></div>
    <div class="fn-inner"><div class="fn-k">${bizDot('#D4A85A')}销售额（含税）</div>
      <div class="fn-big gold"><small>₸</small>${bizCounter(M.sales)}</div>
      <div class="fn-meta">${salesMeta}</div></div>
    <div class="fn-inner"><div class="fn-k">本期进货（含在途 ${number(F.stock.transitQty)} 件）</div>
      <div class="fn-big"><small>₸</small>${bizCounter(M.purch.total)}</div>
      <div class="fn-meta">已入库 ${number(M.purch.inbound)} · 在途 ${number(M.purch.transit)}</div></div>
    <div class="fn-inner"><div class="fn-k">${bizDot('#9CC0A4')}库存货值</div>
      <div class="fn-big"><small>₸</small>${bizCounter(M.stock.value)}</div>
      <div class="fn-meta">在库 ${number(M.stock.qty)} 件 · 周转 ${M.stock.turn} 天</div></div>
  </div>`;

  let run = 0;
  const wfSteps = [
    ['销售额', M.sales, 0, '#D4A85A', false],
    ['销项税', M.outputVat, M.sales - M.outputVat, '#C7B3E3', true],
    ['货品成本', M.cogs, M.netSales - M.cogs, '#7A8EA8', true],
    ['头程物流', M.first, M.netSales - M.cogs - M.first, '#C4924A', true],
    ['尾程配送', M.last, M.netSales - M.cogs - M.first - M.last, '#D4A85A', true],
    ['平台扣点', M.fees, M.netSales - M.cogs - M.first - M.last - M.fees, '#8C8178', true],
    ['广告费', M.ads, M.netSales - M.cogs - M.first - M.last - M.fees - M.ads, '#B99054', true],
    ['其他费用', M.other, M.pbt, '#A89480', true],
    ['税前利润', M.pbt, 0, '#9CC0A4', false],
    ['所得税', M.cit, M.profit, '#C7B3E3', true],
    ['净利润', M.profit, 0, '#9AD3AB', false],
  ];
  const wf = `<div class="fn-wf">${wfSteps.map(([name, amt, start, col, minus]) => {
    const left = M.sales ? Math.max(0, start) / M.sales * 100 : 0;
    const width = M.sales ? Math.abs(amt) / M.sales * 100 : 0;
    const hi = name === '销售额' || name === '税前利润' || name === '净利润';
    const cls = (name === '净利润' || name === '税前利润') ? (amt >= 0 ? 'profit' : 'loss') : '';
    return `<span class="fn-wl${hi ? ' hi' : ''}">${name}</span>
      <div class="fn-wtrack"><i class="bz-bar-i" style="left:${left.toFixed(1)}%;width:${width.toFixed(1)}%;background:${col}"></i></div>
      <b class="num ${cls}">${minus ? '− ' : ''}${bizMoney(Math.abs(amt))}</b>
      <span class="fn-wp num">${M.sales ? (Math.abs(amt) / M.sales * 100).toFixed(1) : '0.0'}%</span>`;
  }).join('')}</div>`;

  const costParts = [
    ['货品成本', M.cogs, '#7A8EA8'],
    ['头程物流', M.first, '#C4924A'],
    ['尾程配送', M.last, '#D4A85A'],
    ['平台扣点', M.fees, '#8C8178'],
    ['广告费', M.ads, '#B99054'],
    ['其他费用', M.other, '#A89480'],
    ['所得税', M.cit, '#C7B3E3'],
  ];
  if (M.vatPayable > 0) costParts.push(['应缴增值税', M.vatPayable, '#C4924A']);
  const donut = `<div class="fn-donut">${bizDonut(costParts.filter(([, v]) => v > 0).map(([n, v, c]) => [n, v, c]), 160, 18,
    `<div><b class="bz-donut-num">${number(M.costs)}</b><small>本期成本</small></div>`)}</div>`;
  const costRows = costParts.map(([n, v, c]) => {
    const pct = M.costs ? v / M.costs * 100 : 0;
    return `<div class="fn-crow"><span class="fn-clab">${bizDot(c)} ${n}</span>
      ${bizBar(pct, c, 'thick')}<b class="num">${bizMoney(v)}</b><span class="fn-wp num">${pct.toFixed(1)}%</span></div>`;
  }).join('');
  const vatStay = M.vatPayable < 0;
  const vatBox = `<div class="fn-vat">
    <div><span>销项税</span><b class="num">${bizMoney(M.outputVat)}</b></div>
    <div><span>进项税</span><b class="num">${bizMoney(M.inputVat)}</b></div>
    <div><span>${vatStay ? '增值税留抵' : '应缴增值税'}</span><b class="num">${bizMoney(Math.abs(M.vatPayable))}</b></div>
    <div><span>所得税</span><b class="num">${bizMoney(M.cit)}</b></div>
  </div>
  <p class="fn-cap">进项按本期进货 ${bizMoney(M.importValue)} × 16% 全额计提。销售额为含税口径，销项按 × 16/116。</p>`;
  const costBlock = `<div class="fn-cost">
    ${donut}
    <div class="fn-crows">${costRows}${vatBox}</div>
    <div class="fn-units">
      <div class="fn-inner"><div class="fn-k">每单成本</div><div class="fn-big"><small>₸</small>${bizCounter(M.perOrder)}</div><div class="fn-meta">${number(M.orders)} 单</div></div>
      <div class="fn-inner"><div class="fn-k">每件成本</div><div class="fn-big"><small>₸</small>${bizCounter(M.perPiece)}</div><div class="fn-meta">${number(M.pieces)} 件</div></div>
    </div>
  </div>`;

  const roas = M.ads ? M.attr / M.ads : 0;
  const bePct = M.be ? M.sales / M.be * 100 : 0;
  const margin = M.sales - M.be;
  const scale = Math.max(M.sales, M.be) * 1.08 || 1;
  const salesW = M.sales / scale * 100;
  const beW = M.be / scale * 100;
  const gauges = `<div class="fn-return">
    <div class="fn-gauges">
      ${fnGauge(Math.min(Math.abs(M.roi) / 20, 1), '综合 ROI', M.roi.toFixed(1) + '%', M.roi >= 0 ? '#D4A85A' : '#C8161D')}
      ${fnGauge(Math.min(roas / 5, 1), '广告 ROI（ROAS）', roas.toFixed(2), '#C4924A')}
      ${fnGauge(Math.min(bePct / 200, 1), '盈亏平衡完成度', (bePct || 0).toFixed(0) + '%', '#9AD3AB', 100, 12, 0.5)}
    </div>
    <div class="fn-gmeta">
      <div>净利润 / 本期成本</div>
      <div>归因销售 / 广告费</div>
      <div>本期销售 / 平衡点</div>
    </div>
    <div class="fn-bebox">
      <div class="fn-k">盈亏平衡进度 · 平衡点 ${bizMoney(M.be)}</div>
      <div class="fn-betrack" aria-hidden="true"><i style="width:${salesW.toFixed(1)}%"></i><em style="left:${beW.toFixed(1)}%"></em></div>
      <div class="fn-beaxis"><span>0</span><span>当前 ${bizMoney(M.sales)}</span><span>平衡点</span></div>
      <p class="fn-bemargin">${margin >= 0 ? '安全边际（已超出平衡点）' : '距平衡点还差'} <b class="num">${bizMoney(Math.abs(margin))}</b>（${M.sales ? (Math.abs(margin) / M.sales * 100).toFixed(1) : '0.0'}%）</p>
    </div>
    <div class="fn-roit">
      <div class="fn-k">ROI 近月趋势（含后续示意）</div>
      ${fnRoiSpark(F.roiTrend)}
    </div>
  </div>`;

  const feeRows = M.chans.map(c => `<tr><td>${bizDot(c.color)} <b>${c.name}</b></td><td>${c.typ}</td>
    <td class="r num">${bizMoney(c.sales)}</td><td class="r num">${c.rate}%</td>
    <td class="r num"><b>${bizMoney(c.fee)}</b></td></tr>`).join('');
  const fees = `<div><div class="fn-k">平台扣点 ${bizMoney(M.fees)}</div>
    <div class="fn-scroll"><table class="fn-table"><thead><tr><th>渠道</th><th>类型</th><th class="r">销售额</th><th class="r">费率</th><th class="r">扣点</th></tr></thead>
    <tbody>${feeRows}</tbody>
    <tfoot><tr><td><b>合计</b></td><td></td><td class="r num"><b>${bizMoney(M.sales)}</b></td><td></td><td class="r num"><b>${bizMoney(M.fees)}</b></td></tr></tfoot></table></div></div>`;
  const adMax = Math.max(...M.adsRows.map(r => r.spend), 1);
  const adColors = ['#D4A85A','#7A8EA8','#C7B3E3','#8C8178'];
  const ads = `<div><div class="fn-k">广告费 ${bizMoney(M.ads)} · 归因 ${bizMoney(M.attr)}</div>
    ${M.adsRows.map((r, i) => `<div class="fn-adrow"><span>${r.name}</span>${bizBar(r.spend / adMax * 100, adColors[i % adColors.length], 'thick')}<span class="num">${bizMoney(r.spend)}</span><b class="num">${r.roas.toFixed(2)}</b></div>`).join('')}</div>`;

  const mediaTitle = '媒体线索' + (M.media && M.media[0] ? ' · 曝光 ' + number(M.media[0][1]) : '');
  const mediaSteps = M.media ? M.media.filter(([n]) => n !== '曝光') : [];
  const funnels = type === '线下'
    ? `<div class="fn-funnels">${fnFunnel('线下成交', M.chans.map(c => [c.name === '批发 / 经销' ? '批发' : c.name, c.orders]), '#9CC0A4')}</div>`
    : `<div class="fn-funnels">${fnFunnel(mediaTitle, mediaSteps, '#7A8EA8')}${fnFunnel('店铺转化', M.web, '#D4A85A')}</div>`;

  const tools = bizSeg(['本月','本季','累计'], M.period, 'biz-fin-period', '时间范围')
    + bizSeg(['全部','线上','线下'], M.type, 'biz-fin-type', '渠道类型') + bizDemo();
  const kpiLabel = M.period === '本月' ? '本月净利润' : (M.period + '净利润');

  return `<div class="bz-page fn-page">${heading('财务分析', M.period + ' · ' + M.range, tools)}
    <section class="fn-block" data-tone="gold"><div class="fn-h"><span>01</span><h2>本期总览</h2></div>${kpis.replace('本月净利润', kpiLabel)}</section>
    <div class="fn-pair">
      <section class="fn-block" data-tone="amber"><div class="fn-h"><span>02</span><h2>损益结构</h2></div>${wf}</section>
      <section class="fn-block" data-tone="steel"><div class="fn-h"><span>03</span><h2>成本构成</h2></div>${costBlock}</section>
    </div>
    <div class="fn-mid">
      <section class="fn-block" data-tone="mint"><div class="fn-h"><span>04</span><h2>回报与平衡</h2></div>${gauges}</section>
      <section class="fn-block" data-tone="gold"><div class="fn-h"><span>05</span><h2>回本预测 · ${F.forecast.when}</h2></div><div class="fn-k" style="margin:-4px 0 6px">11 月末资金缺口 ${bizMoney(F.forecast.gap)}</div>${fnForecast(F)}</section>
    </div>
    <div class="fn-bot">
      <section class="fn-block" data-tone="lilac"><div class="fn-h"><span>06</span><h2>费用明细</h2></div><div class="fn-fees">${fees}${ads}</div></section>
      <section class="fn-block" data-tone="steel"><div class="fn-h"><span>07</span><h2>转化漏斗</h2></div>${funnels}</section>
    </div>
  </div>`;
}
