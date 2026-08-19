/* Supply Chain Analytics — data-driven rendering + live Excel connect */

let DEFAULT_DATA = null;   // precomputed snapshot, keyed by warehouse
let LIVE_ROWS = null;      // raw rows parsed from an uploaded Excel file (or null = using default)
let currentWarehouse = 'All';
let charts = {};

const CYAN = '#34c3e6';
const GOLD = '#e8b94a';
const GREEN = '#3ecf8e';
const RED = '#e2607a';
const PALETTE = ['#34c3e6', '#e8b94a', '#3ecf8e', '#e2607a', '#8fa0bd', '#7fdcf0', '#5a7ba8', '#c084fc'];

Chart.defaults.color = '#8fa0bd';
Chart.defaults.font.family = "'IBM Plex Mono', monospace";
Chart.defaults.font.size = 11;
Chart.defaults.borderColor = '#1a3358';

const REQUIRED_COLUMNS = [
  'OrderID','OrderDate','ProductID','ProductName','Category','Supplier','Warehouse',
  'CustomerCity','Quantity','Unit Price','Sales','Cost','Profit','Inventory Stock',
  'Reorder Level','Shipping Status','Delivery Days','Payment Method','Order Priority'
];

function fmtNum(n){
  if (Math.abs(n) >= 1e6) return (n/1e6).toFixed(2) + 'M';
  if (Math.abs(n) >= 1e3) return (n/1e3).toFixed(1) + 'K';
  return Math.round(n).toLocaleString();
}
function fmtMoney(n){ return '$' + fmtNum(n); }
function toast(msg, type=''){
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.className = 'toast show ' + type;
  clearTimeout(toast._t);
  toast._t = setTimeout(()=> el.classList.remove('show'), 3800);
}

/* ---------------- init ---------------- */
async function init(){
  const res = await fetch('assets/data/supplychain_data.json');
  DEFAULT_DATA = await res.json();

  const sel = document.getElementById('warehouseFilter');
  DEFAULT_DATA.meta.warehouses.forEach(w => {
    const opt = document.createElement('option');
    opt.value = w; opt.textContent = w === 'All' ? 'All Warehouses' : w;
    sel.appendChild(opt);
  });
  sel.addEventListener('change', e => {
    currentWarehouse = e.target.value;
    render();
  });

  document.getElementById('dateRange').textContent =
    DEFAULT_DATA.meta.date_range[0] + ' \u2192 ' + DEFAULT_DATA.meta.date_range[1];

  document.getElementById('connectBtn').addEventListener('click', () => document.getElementById('excelInput').click());
  document.getElementById('excelInput').addEventListener('change', handleFileUpload);
  document.getElementById('templateBtn').addEventListener('click', downloadTemplate);
  document.getElementById('resetBtn').addEventListener('click', resetToDefault);

  render();
}

/* ---------------- Excel upload + client-side recompute ---------------- */
function handleFileUpload(e){
  const file = e.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = (evt) => {
    try {
      const wb = XLSX.read(evt.target.result, { type:'array', cellDates:true });
      const sheetName = wb.SheetNames.find(n => /supplychain|data/i.test(n)) || wb.SheetNames[0];
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval:null });

      const missing = REQUIRED_COLUMNS.filter(c => !(c in (rows[0]||{})));
      if (missing.length){
        toast('Missing columns: ' + missing.slice(0,3).join(', ') + (missing.length>3?'…':''), 'error');
        return;
      }

      LIVE_ROWS = rows.map(r => ({
        ...r,
        OrderDate: r.OrderDate instanceof Date ? r.OrderDate : new Date(r.OrderDate),
      }));

      currentWarehouse = 'All';
      document.getElementById('warehouseFilter').value = 'All';
      updateWarehouseOptionsFromLive();

      document.getElementById('fileBadge').textContent = file.name;
      document.getElementById('fileBadge').classList.remove('default');
      document.getElementById('resetBtn').style.display = 'inline-flex';

      render();
      toast(`Loaded ${rows.length.toLocaleString()} rows from ${file.name} — dashboard updated`, 'success');
    } catch (err) {
      console.error(err);
      toast('Could not read that file. Make sure it\'s a valid .xlsx export.', 'error');
    }
  };
  reader.readAsArrayBuffer(file);
  e.target.value = ''; // allow re-selecting the same file later
}

function updateWarehouseOptionsFromLive(){
  const sel = document.getElementById('warehouseFilter');
  sel.innerHTML = '';
  const warehouses = ['All', ...new Set(LIVE_ROWS.map(r => r.Warehouse).filter(Boolean))].sort((a,b)=> a==='All'?-1:a.localeCompare(b));
  warehouses.forEach(w => {
    const opt = document.createElement('option');
    opt.value = w; opt.textContent = w === 'All' ? 'All Warehouses' : w;
    sel.appendChild(opt);
  });
}

function resetToDefault(){
  LIVE_ROWS = null;
  currentWarehouse = 'All';
  const sel = document.getElementById('warehouseFilter');
  sel.innerHTML = '';
  DEFAULT_DATA.meta.warehouses.forEach(w => {
    const opt = document.createElement('option');
    opt.value = w; opt.textContent = w === 'All' ? 'All Warehouses' : w;
    sel.appendChild(opt);
  });
  document.getElementById('fileBadge').textContent = 'Supply_Chain_Dataset.xlsx (sample)';
  document.getElementById('fileBadge').classList.add('default');
  document.getElementById('resetBtn').style.display = 'none';
  render();
  toast('Reset to the original sample dataset', '');
}

function downloadTemplate(){
  const ws = XLSX.utils.json_to_sheet([{
    OrderID:'ORD000001', OrderDate:'2026-01-15', ProductID:'P001', ProductName:'Product 1',
    Category:'Electronics', Supplier:'Supplier A', Warehouse:'Dubai', CustomerCity:'Dubai',
    Quantity:10, 'Unit Price':500, Sales:5000, Cost:3200, Profit:1800,
    'Inventory Stock':1200, 'Reorder Level':300, 'Shipping Status':'Delivered',
    'Delivery Days':5, 'Payment Method':'Card', 'Order Priority':'Medium'
  }]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'SupplyChain_Data');
  XLSX.writeFile(wb, 'SupplyChain_Template.xlsx');
}

/* ---------------- aggregation (mirrors the server-side Python logic) ---------------- */
function monthKey(d){
  return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0');
}

function computeFromRows(rows, warehouse){
  const d = warehouse === 'All' ? rows : rows.filter(r => r.Warehouse === warehouse);
  if (!d.length) return null;

  const sum = (arr, key) => arr.reduce((a,r) => a + (Number(r[key]) || 0), 0);
  const avg = (arr, key) => arr.length ? sum(arr,key)/arr.length : 0;

  const total_sales = sum(d,'Sales');
  const total_profit = sum(d,'Profit');
  const total_orders = d.length;
  const total_quantity = sum(d,'Quantity');
  const avg_delivery = avg(d,'Delivery Days');

  // latest snapshot per product
  const byProduct = {};
  d.forEach(r => {
    const pid = r.ProductID;
    const t = new Date(r.OrderDate).getTime();
    if (!byProduct[pid] || t > byProduct[pid]._t) byProduct[pid] = { ...r, _t: t };
  });
  const latest = Object.values(byProduct);
  const inventory_stock = sum(latest, 'Inventory Stock');
  const low_stock_table = latest
    .filter(r => Number(r['Inventory Stock']) < Number(r['Reorder Level']))
    .sort((a,b) => a['Inventory Stock'] - b['Inventory Stock'])
    .slice(0,8)
    .map(r => ({ ProductID:r.ProductID, ProductName:r.ProductName, Category:r.Category, Warehouse:r.Warehouse, Stock:r['Inventory Stock'], Reorder:r['Reorder Level'] }));

  const groupSum = (arr, keyFn, valKey) => {
    const m = {};
    arr.forEach(r => { const k = keyFn(r); m[k] = (m[k]||0) + (Number(r[valKey])||0); });
    return m;
  };
  const groupCount = (arr, keyFn) => {
    const m = {};
    arr.forEach(r => { const k = keyFn(r); m[k] = (m[k]||0) + 1; });
    return m;
  };
  const sortedEntries = (obj) => Object.entries(obj).sort((a,b)=>b[1]-a[1]);

  const salesByMonth = groupSum(d, r => monthKey(new Date(r.OrderDate)), 'Sales');
  const profitByMonth = groupSum(d, r => monthKey(new Date(r.OrderDate)), 'Profit');
  const months = Object.keys(salesByMonth).sort();

  const salesByCat = sortedEntries(groupSum(d, r=>r.Category, 'Sales'));
  const shipStatus = sortedEntries(groupCount(d, r=>r['Shipping Status']));
  const invByWarehouse = sortedEntries(groupSum(latest, r=>r.Warehouse, 'Inventory Stock'));
  const salesBySupplier = sortedEntries(groupSum(d, r=>r.Supplier, 'Sales'));

  const priorityOrder = ['Low','Medium','High'];
  const priCounts = groupCount(d, r=>r['Order Priority']);
  const priDelivery = {};
  priorityOrder.forEach(p => {
    const rows_p = d.filter(r => r['Order Priority'] === p);
    priDelivery[p] = avg(rows_p, 'Delivery Days');
  });

  return {
    kpis: {
      total_sales: Math.round(total_sales), total_profit: Math.round(total_profit),
      total_orders, total_quantity: Math.round(total_quantity),
      avg_delivery_days: Math.round(avg_delivery*10)/10, inventory_stock: Math.round(inventory_stock),
    },
    sales_trend: { labels: months, values: months.map(m => Math.round(salesByMonth[m])) },
    profit_trend: { labels: months, values: months.map(m => Math.round(profitByMonth[m])) },
    sales_by_category: { labels: salesByCat.map(e=>e[0]), values: salesByCat.map(e=>Math.round(e[1])) },
    shipping_status: { labels: shipStatus.map(e=>e[0]), values: shipStatus.map(e=>e[1]) },
    inventory_by_warehouse: { labels: invByWarehouse.map(e=>e[0]), values: invByWarehouse.map(e=>e[1]) },
    sales_by_supplier: { labels: salesBySupplier.map(e=>e[0]), values: salesBySupplier.map(e=>Math.round(e[1])) },
    orders_by_priority: {
      labels: priorityOrder,
      counts: priorityOrder.map(p => priCounts[p]||0),
      avg_delivery: priorityOrder.map(p => Math.round((priDelivery[p]||0)*10)/10)
    },
    low_stock_table
  };
}

/* ---------------- render ---------------- */
function getCurrentData(){
  if (LIVE_ROWS) return computeFromRows(LIVE_ROWS, currentWarehouse);
  return DEFAULT_DATA[currentWarehouse];
}

function render(){
  const d = getCurrentData();
  if (!d){ toast('No rows for that filter.', 'error'); return; }

  const k = d.kpis;
  document.getElementById('kpis').innerHTML = `
    ${kpi('Total Sales', fmtMoney(k.total_sales))}
    ${kpi('Total Profit', fmtMoney(k.total_profit))}
    ${kpi('Total Orders', k.total_orders.toLocaleString())}
    ${kpi('Total Quantity', k.total_quantity.toLocaleString())}
    ${kpi('Avg Delivery Days', k.avg_delivery_days + ' days')}
    ${kpi('Inventory Stock', k.inventory_stock.toLocaleString())}
  `;

  lineChart('sales-trend', d.sales_trend.labels, d.sales_trend.values, CYAN, 'Sales', v=>fmtMoney(v));
  lineChart('profit-trend', d.profit_trend.labels, d.profit_trend.values, GREEN, 'Profit', v=>fmtMoney(v));
  donutChart('sales-category', d.sales_by_category.labels, d.sales_by_category.values);
  donutChart('shipping-status', d.shipping_status.labels, d.shipping_status.values);
  barChart('inventory-warehouse', d.inventory_by_warehouse.labels, d.inventory_by_warehouse.values, GOLD, true);
  pieChart('sales-supplier', d.sales_by_supplier.labels, d.sales_by_supplier.values);
  comboChart('orders-priority', d.orders_by_priority);
  renderTable(d.low_stock_table);
}

function destroyChart(id){ if (charts[id]){ charts[id].destroy(); delete charts[id]; } }

function lineChart(id, labels, values, color, label, yfmt){
  destroyChart(id);
  const ctx = document.getElementById(id).getContext('2d');
  charts[id] = new Chart(ctx, {
    type:'line',
    data:{ labels, datasets:[{ data:values, label, borderColor:color, backgroundColor:color+'22', fill:true, tension:0.35, pointRadius:0, borderWidth:2 }]},
    options:{ responsive:true, maintainAspectRatio:false,
      plugins:{legend:{display:false}, tooltip:{mode:'index', intersect:false}},
      scales:{ x:{grid:{display:false}, ticks:{maxRotation:0, autoSkip:true, maxTicksLimit:7}},
                y:{grid:{color:'#122340'}, ticks:{callback: v=> yfmt?yfmt(v):v}} } }
  });
}
function barChart(id, labels, values, color, horizontal=false){
  destroyChart(id);
  const ctx = document.getElementById(id).getContext('2d');
  charts[id] = new Chart(ctx, {
    type:'bar',
    data:{ labels, datasets:[{ data:values, backgroundColor:color, borderRadius:4, maxBarThickness:28 }]},
    options:{ indexAxis: horizontal?'y':'x', responsive:true, maintainAspectRatio:false,
      plugins:{legend:{display:false}},
      scales:{ x:{grid:{display:!horizontal, color:'#122340'}}, y:{grid:{display:horizontal, color:'#122340'}} } }
  });
}
function donutChart(id, labels, values){
  destroyChart(id);
  const ctx = document.getElementById(id).getContext('2d');
  charts[id] = new Chart(ctx, {
    type:'doughnut',
    data:{ labels, datasets:[{ data:values, backgroundColor:PALETTE, borderColor:'#0a1830', borderWidth:2 }]},
    options:{ responsive:true, maintainAspectRatio:false, cutout:'62%',
      plugins:{legend:{position:'right', labels:{boxWidth:10, padding:10, font:{size:10.5}}}} }
  });
}
function pieChart(id, labels, values){
  destroyChart(id);
  const ctx = document.getElementById(id).getContext('2d');
  charts[id] = new Chart(ctx, {
    type:'pie',
    data:{ labels, datasets:[{ data:values, backgroundColor:PALETTE, borderColor:'#0a1830', borderWidth:2 }]},
    options:{ responsive:true, maintainAspectRatio:false,
      plugins:{legend:{position:'right', labels:{boxWidth:10, padding:10, font:{size:10.5}}}} }
  });
}
function comboChart(id, data){
  destroyChart(id);
  const ctx = document.getElementById(id).getContext('2d');
  charts[id] = new Chart(ctx, {
    data:{
      labels: data.labels,
      datasets:[
        { type:'bar', label:'Orders', data:data.counts, backgroundColor:CYAN, borderRadius:4, yAxisID:'y', maxBarThickness:44 },
        { type:'line', label:'Avg Delivery Days', data:data.avg_delivery, borderColor:GOLD, backgroundColor:GOLD, tension:0.3, yAxisID:'y1', pointRadius:3 }
      ]
    },
    options:{ responsive:true, maintainAspectRatio:false,
      plugins:{legend:{position:'top', labels:{boxWidth:10, font:{size:10.5}}}},
      scales:{
        x:{grid:{display:false}},
        y:{position:'left', grid:{color:'#122340'}, title:{display:true, text:'Orders', font:{size:10}}},
        y1:{position:'right', grid:{display:false}, title:{display:true, text:'Days', font:{size:10}}}
      } }
  });
}

function renderTable(rows){
  const el = document.getElementById('lowStockTable');
  if (!rows.length){ el.innerHTML = '<p style="color:var(--slate-500); font-size:12px;">No products below reorder level for this filter.</p>'; return; }
  let html = '<table class="data-table"><thead><tr><th>Product</th><th>Category</th><th>Warehouse</th><th>Stock</th><th>Reorder Lvl</th></tr></thead><tbody>';
  rows.forEach(r => {
    html += `<tr><td>${r.ProductName||r.ProductID}</td><td>${r.Category}</td><td>${r.Warehouse}</td><td class="low">${r.Stock}</td><td>${r.Reorder}</td></tr>`;
  });
  html += '</tbody></table>';
  el.innerHTML = html;
}

function kpi(label, value){
  return `<div class="kpi"><div class="k">${label}</div><div class="v">${value}</div></div>`;
}

document.addEventListener('DOMContentLoaded', init);
