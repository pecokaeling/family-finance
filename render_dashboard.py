#!/usr/bin/env python3
"""
render_dashboard.py — 从家庭财务Excel生成可视化仪表盘HTML。
独立运行，无需额外文件。依赖: openpyxl (pip install openpyxl)

Usage:
    python3 render_dashboard.py 家庭财务记账表.xlsx
    python3 render_dashboard.py 家庭财务记账表.xlsx -o dashboard.html
"""

import argparse
import json
import os
import sys
import datetime

import openpyxl

# ===========================================================================
# 纯 Python XIRR 实现 (内嵌，无需 _xirr.py)
# ===========================================================================

def _xirr_npv(rate, cashflows):
    total = 0.0
    d0 = cashflows[0][0]
    for d, amt in cashflows:
        years = (d - d0).days / 365.0
        total += amt / ((1.0 + rate) ** years)
    return total

def _xirr_npv_deriv(rate, cashflows):
    total = 0.0
    d0 = cashflows[0][0]
    for d, amt in cashflows:
        years = (d - d0).days / 365.0
        total -= years * amt / ((1.0 + rate) ** (years + 1.0))
    return total

def calc_xirr(cashflows, tol=1e-6, max_iter=1000):
    """计算年化收益率 (XIRR)。cashflows: [(date, amount), ...]"""
    if len(cashflows) < 2:
        return None
    cashflows = sorted(cashflows, key=lambda x: x[0])
    pos = sum(1 for _, a in cashflows if a > 0)
    neg = sum(1 for _, a in cashflows if a < 0)
    if pos == 0 or neg == 0:
        return None
    rate = 0.1
    for _ in range(max_iter):
        npv = _xirr_npv(rate, cashflows)
        if abs(npv) < tol:
            return rate
        deriv = _xirr_npv_deriv(rate, cashflows)
        if abs(deriv) < 1e-12:
            rate = rate * 1.5 if npv > 0 else rate * 0.5
            continue
        rate = rate - npv / deriv
        if rate <= -0.999:
            rate = -0.5
    if abs(_xirr_npv(rate, cashflows)) < tol * 100:
        return rate
    return None

# ===========================================================================
# HTML 模板 (内嵌)
# ===========================================================================

_HTML_TEMPLATE = r'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>家庭财务仪表盘</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Noto+Sans+SC:wght@300;400;500;600;700&display=swap');

  * { margin: 0; padding: 0; box-sizing: border-box; }

  body {
    font-family: 'Noto Sans SC', -apple-system, sans-serif;
    background: #f1f5f9;
    color: #1e293b;
    min-height: 100vh;
  }

  .topbar {
    background: #fff;
    border-bottom: 1px solid #e2e8f0;
    padding: 20px 32px;
    display: flex;
    align-items: center;
    justify-content: space-between;
  }

  .topbar h1 { font-size: 22px; font-weight: 700; color: #0f172a; }
  .topbar .meta { font-size: 13px; color: #64748b; }

  .dashboard { max-width: 1440px; margin: 0 auto; padding: 24px 32px; }

  /* KPI */
  .kpi-row {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 16px;
    margin-bottom: 20px;
  }

  .kpi {
    background: #fff;
    border-radius: 14px;
    padding: 20px 24px;
    box-shadow: 0 1px 3px rgba(0,0,0,0.04);
    transition: box-shadow 0.2s;
    position: relative;
    overflow: hidden;
  }

  .kpi:hover { box-shadow: 0 4px 16px rgba(0,0,0,0.08); }

  .kpi .icon-row { display: flex; align-items: center; gap: 10px; margin-bottom: 10px; }
  .kpi .icon-dot { width: 10px; height: 10px; border-radius: 50%; flex-shrink: 0; }
  .kpi .kpi-label { font-size: 13px; color: #64748b; font-weight: 500; }

  .kpi .kpi-value { font-size: 30px; font-weight: 700; letter-spacing: -0.5px; }
  .kpi .kpi-sub { font-size: 12px; margin-top: 6px; display: flex; align-items: center; gap: 6px; }
  .kpi .kpi-sub .tag { padding: 2px 8px; border-radius: 6px; font-weight: 500; font-size: 11px; }

  .dot-blue   { background: #3b82f6; }
  .dot-amber  { background: #f59e0b; }
  .dot-emerald{ background: #10b981; }
  .dot-purple { background: #8b5cf6; }
  .c-blue   { color: #3b82f6; }
  .c-amber  { color: #d97706; }
  .c-emerald{ color: #059669; }
  .c-purple { color: #7c3aed; }

  .tag-up   { background: #ecfdf5; color: #059669; }
  .tag-down { background: #fef2f2; color: #dc2626; }
  .tag-warn { background: #fffbeb; color: #d97706; }

  /* Section header */
  .section-title {
    font-size: 16px; font-weight: 600; color: #334155;
    margin: 28px 0 14px 0; padding-left: 12px; border-left: 3px solid #3b82f6;
  }

  /* Charts */
  .chart-row { display: grid; gap: 16px; margin-bottom: 16px; }
  .col-2 { grid-template-columns: 1fr 1fr; }
  .col-3 { grid-template-columns: repeat(3, 1fr); }
  .col-1 { grid-template-columns: 1fr; }

  .card {
    background: #fff;
    border-radius: 14px;
    padding: 20px 24px;
    box-shadow: 0 1px 3px rgba(0,0,0,0.04);
  }

  .card h3 { font-size: 15px; font-weight: 600; color: #1e293b; margin-bottom: 14px; }

  .chart-wrap { position: relative; width: 100%; }
  .chart-wrap canvas { width: 100% !important; }

  /* Summary text grid */
  .summary-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 12px;
  }
  .summary-item {
    text-align: center;
    padding: 12px;
    background: #f8fafc;
    border-radius: 10px;
  }
  .summary-item .sv { font-size: 20px; font-weight: 700; }
  .summary-item .sl { font-size: 12px; color: #64748b; margin-top: 4px; }

  .footer-note {
    text-align: center;
    color: #94a3b8;
    font-size: 12px;
    padding: 20px 0 8px;
  }

  @media (max-width: 1000px) {
    .kpi-row { grid-template-columns: repeat(2, 1fr); }
    .col-2, .col-3 { grid-template-columns: 1fr; }
    .summary-grid { grid-template-columns: repeat(2, 1fr); }
    .dashboard { padding: 16px; }
  }
</style>
</head>
<body>

<div class="topbar">
  <div>
    <h1>家庭财务仪表盘</h1>
  </div>
  <div class="meta">__META_TEXT__</div>
</div>

<div class="dashboard">

  <!-- KPI -->
  <div class="kpi-row">
    <div class="kpi">
      <div class="icon-row"><span class="icon-dot dot-blue"></span><span class="kpi-label">总资产</span></div>
      <div class="kpi-value c-blue" id="kpi-assets">--</div>
      <div class="kpi-sub"><span id="kpi-assets-delta">--</span>较年初</div>
    </div>
    <div class="kpi">
      <div class="icon-row"><span class="icon-dot dot-amber"></span><span class="kpi-label">总负债</span></div>
      <div class="kpi-value c-amber" id="kpi-liab">--</div>
      <div class="kpi-sub"><span id="kpi-liab-delta">--</span>较年初</div>
    </div>
    <div class="kpi">
      <div class="icon-row"><span class="icon-dot dot-emerald"></span><span class="kpi-label">净资产</span></div>
      <div class="kpi-value c-emerald" id="kpi-equity">--</div>
      <div class="kpi-sub"><span id="kpi-equity-delta">--</span>较年初</div>
    </div>
    <div class="kpi">
      <div class="icon-row"><span class="icon-dot dot-purple"></span><span class="kpi-label">资产负债率</span></div>
      <div class="kpi-value c-purple" id="kpi-ratio">--</div>
      <div class="kpi-sub"><span id="kpi-ratio-delta">--</span>较年初</div>
    </div>
  </div>

  <!-- Section: 资产与负债 -->
  <div class="section-title">资产与负债</div>
  <div class="chart-row col-2">
    <div class="card">
      <h3>资产 & 负债 月度趋势</h3>
      <div class="chart-wrap"><canvas id="cAssetLiab"></canvas></div>
    </div>
    <div class="card">
      <h3>净资产 & 资产负债率</h3>
      <div class="chart-wrap"><canvas id="cEquityRatio"></canvas></div>
    </div>
  </div>

  <!-- Section: 收支分析 -->
  <div class="section-title">收支分析</div>
  <div class="chart-row col-2">
    <div class="card">
      <h3>收入 vs 支出</h3>
      <div class="chart-wrap"><canvas id="cIncExp"></canvas></div>
    </div>
    <div class="card">
      <h3>月度结余 & 储蓄率</h3>
      <div class="chart-wrap"><canvas id="cSurplus"></canvas></div>
    </div>
  </div>

  <div class="chart-row col-2">
    <div class="card">
      <h3>收入构成堆叠</h3>
      <div class="chart-wrap"><canvas id="cIncomeStack"></canvas></div>
    </div>
    <div class="card">
      <h3>支出构成堆叠</h3>
      <div class="chart-wrap"><canvas id="cExpenseStack"></canvas></div>
    </div>
  </div>

  <!-- Section: 现金流 -->
  <div class="section-title">现金流</div>
  <div class="chart-row col-2">
    <div class="card">
      <h3>月度现金流对比</h3>
      <div class="chart-wrap"><canvas id="cCfCompare"></canvas></div>
    </div>
    <div class="card">
      <h3>月度净现金流</h3>
      <div class="chart-wrap"><canvas id="cCashflow"></canvas></div>
    </div>
  </div>

  <!-- Section: 结构分布 -->
  <div class="section-title">结构分布</div>
  <div class="chart-row col-3">
    <div class="card">
      <h3>资产结构</h3>
      <div class="chart-wrap"><canvas id="cAssetPie"></canvas></div>
    </div>
    <div class="card">
      <h3>负债结构</h3>
      <div class="chart-wrap"><canvas id="cLiabPie"></canvas></div>
    </div>
    <div class="card">
      <h3>__EXPENSE_PIE_TITLE__</h3>
      <div class="chart-wrap"><canvas id="cExpPie"></canvas></div>
    </div>
  </div>

  <!-- Section: 投资表现 -->
  <div class="section-title">投资表现</div>
  <div class="chart-row col-1">
    <div class="card">
      <h3>持仓市值月度变化（权益类）</h3>
      <div class="chart-wrap"><canvas id="cStock"></canvas></div>
      <div class="summary-grid" style="margin-top:14px;">
        <div class="summary-item">
          <div class="sl">累计投入</div><div class="sv c-amber" id="sum-invest">--</div>
        </div>
        <div class="summary-item">
          <div class="sl">累计收回</div><div class="sv c-emerald" id="sum-back">--</div>
        </div>
        <div class="summary-item">
          <div class="sl">当前市值</div><div class="sv c-blue" id="sum-mv">--</div>
        </div>
        <div class="summary-item">
          <div class="sl">总盈亏</div><div class="sv" id="sum-pnl">--</div>
        </div>
      </div>
    </div>
  </div>

  <div class="footer-note">__FOOTER_TEXT__</div>
</div>

<script>
__DATA_BLOCK__

// ============ HELPERS ============
const fmtW = v => Math.abs(v)>=1e4 ? (v/1e4).toFixed(v%1e4===0?0:1)+'万' : v.toLocaleString();
const fmtPct = v => v.toFixed(1)+'%';
const deltaTag = (cur, prev) => {
  const d = cur - prev;
  const cls = d >= 0 ? 'tag-up' : 'tag-down';
  const sign = d >= 0 ? '+' : '';
  return `<span class="tag ${cls}">${sign}${fmtW(d)}</span>`;
};
const deltaTagR = (cur, prev) => {
  const d = cur - prev;
  const cls = d > 0 ? 'tag-down' : 'tag-up';
  return `<span class="tag ${cls}">${d>=0?'+':''}${d.toFixed(1)}pp</span>`;
};

// ============ KPI ============
document.getElementById('kpi-assets').textContent = '¥'+fmtW(totalAssets[lastValid]);
document.getElementById('kpi-assets-delta').innerHTML = deltaTag(totalAssets[lastValid], totalAssets[0]);
document.getElementById('kpi-liab').textContent = '¥'+fmtW(totalLiab[lastValid]);
document.getElementById('kpi-liab-delta').innerHTML = deltaTag(totalLiab[lastValid], totalLiab[0]);
document.getElementById('kpi-equity').textContent = '¥'+fmtW(netEquity[lastValid]);
document.getElementById('kpi-equity-delta').innerHTML = deltaTag(netEquity[lastValid], netEquity[0]);
document.getElementById('kpi-ratio').textContent = fmtPct(debtPct[lastValid]);
document.getElementById('kpi-ratio-delta').innerHTML = deltaTagR(debtPct[lastValid], debtPct[0]);

// 投资统计
document.getElementById('sum-invest').textContent = '¥'+fmtW(totalInvested);
document.getElementById('sum-back').textContent = '¥'+fmtW(totalReturned);
document.getElementById('sum-mv').textContent = '¥'+fmtW(currentMv);
const pnlEl = document.getElementById('sum-pnl');
pnlEl.textContent = (totalPnl>=0?'+':'')+'¥'+fmtW(totalPnl);
pnlEl.className = 'sv ' + (totalPnl>=0?'c-emerald':'tag-down');
pnlEl.style.color = totalPnl>=0 ? '#059669' : '#dc2626';

// ============ CHART CONFIG ============
Chart.defaults.font.family = "'Noto Sans SC',sans-serif";
Chart.defaults.color = '#64748b';
Chart.defaults.plugins.tooltip.backgroundColor = 'rgba(15,23,42,0.85)';
Chart.defaults.plugins.tooltip.padding = 10;
Chart.defaults.plugins.tooltip.cornerRadius = 8;

const gridC = '#e2e8f0';

function lineOpts(yFmt) { return {
  responsive:true, maintainAspectRatio:true, aspectRatio:2.2,
  interaction:{intersect:false,mode:'index'},
  plugins:{legend:{labels:{usePointStyle:true,padding:18,font:{size:12},color:'#475569'}}},
  scales:{y:{grid:{color:gridC},ticks:{callback:v=>yFmt==='w'?v/1e4+'万':yFmt==='pct'?v+'%':v.toLocaleString(),font:{size:11}}}}};
}

function barOpts(yFmt) { return {
  responsive:true, maintainAspectRatio:true, aspectRatio:2.2,
  interaction:{intersect:false,mode:'index'},
  plugins:{legend:{labels:{usePointStyle:true,padding:18,font:{size:12},color:'#475569'}}},
  scales:{y:{grid:{color:gridC},ticks:{callback:v=>yFmt==='w'?v/1e4+'万':v.toLocaleString(),font:{size:11}}}}};
}

// ============ 1. 资产vs负债 ============
new Chart(document.getElementById('cAssetLiab'),{type:'line',data:{labels:months,datasets:[
  {label:'总资产',data:totalAssets,borderColor:'#3b82f6',backgroundColor:'rgba(59,130,246,0.06)',fill:true,tension:0.35,pointRadius:5,pointBackgroundColor:'#3b82f6',borderWidth:2.5},
  {label:'总负债',data:totalLiab,borderColor:'#f59e0b',backgroundColor:'rgba(245,158,11,0.04)',fill:true,tension:0.35,pointRadius:5,pointBackgroundColor:'#f59e0b',borderWidth:2.5},
]},options:lineOpts('w')});

// ============ 2. 净资产+负债率 ============
new Chart(document.getElementById('cEquityRatio'),{type:'line',data:{labels:months,datasets:[
  {label:'净资产',data:netEquity,borderColor:'#10b981',tension:0.35,pointRadius:5,pointBackgroundColor:'#10b981',borderWidth:2.5,yAxisID:'y'},
  {label:'资产负债率',data:debtPct,borderColor:'#8b5cf6',borderDash:[6,3],tension:0.35,pointRadius:5,pointBackgroundColor:'#8b5cf6',borderWidth:2.5,yAxisID:'y1'},
]},options:{...lineOpts('w'),scales:{y:{type:'linear',position:'left',grid:{color:gridC},ticks:{callback:v=>v/1e4+'万',font:{size:11}}},y1:{type:'linear',position:'right',grid:{drawOnChartArea:false},ticks:{callback:v=>v+'%',font:{size:11}},min:35,max:52}}}});

// ============ 3. 收支柱状 ============
new Chart(document.getElementById('cIncExp'),{type:'bar',data:{labels:months,datasets:[
  {label:'收入',data:totalIncome,backgroundColor:'#10b981',borderRadius:6,barPercentage:0.7},
  {label:'支出',data:totalExpense,backgroundColor:'#f97316',borderRadius:6,barPercentage:0.7},
]},options:barOpts('')});

// ============ 4. 结余+储蓄率 ============
const surplusColors = surplus.map(v=>v>=0?'#10b981':'#ef4444');
new Chart(document.getElementById('cSurplus'),{type:'bar',data:{labels:months,datasets:[
  {label:'月度结余',data:surplus,backgroundColor:surplusColors,borderRadius:6,yAxisID:'y'},
  {label:'储蓄率',data:saveRate,type:'line',borderColor:'#8b5cf6',pointRadius:5,pointBackgroundColor:'#8b5cf6',borderWidth:2.5,yAxisID:'y1'},
]},options:{...barOpts(''),scales:{y:{type:'linear',position:'left',grid:{color:gridC},ticks:{font:{size:11}}},y1:{type:'linear',position:'right',grid:{drawOnChartArea:false},ticks:{callback:v=>v+'%',font:{size:11}}}}}});

// ============ 5. 收入堆叠 ============
const incColors = ['#3b82f6','#60a5fa','#93c5fd','#c084fc','#a78bfa','#7c3aed'];
new Chart(document.getElementById('cIncomeStack'),{type:'bar',data:{labels:months,datasets:incLabels.map((l,i)=>({label:l,data:incDetail.map(m=>m[i]),backgroundColor:incColors[i],borderRadius:i===5?6:0}))},options:{responsive:true,maintainAspectRatio:true,aspectRatio:2.2,plugins:{legend:{labels:{usePointStyle:true,padding:12,font:{size:11},color:'#475569'}}},scales:{x:{stacked:true},y:{stacked:true,grid:{color:gridC},ticks:{font:{size:11}}}}}});

// ============ 6. 支出堆叠 ============
const expColors24 = ['#3b82f6','#60a5fa','#93c5fd','#a5b4fc','#818cf8','#6366f1','#a78bfa','#c084fc','#e879f9','#f472b6','#fb7185','#f87171','#fb923c','#fbbf24'];
new Chart(document.getElementById('cExpenseStack'),{type:'bar',data:{labels:months,datasets:expLabels.slice(0,8).map((l,i)=>({label:l,data:expDetail.map(m=>m[i]),backgroundColor:expColors24[i],borderRadius:i===7?6:0})).concat(expLabels.slice(8).map((l,i)=>({label:l,data:expDetail.map(m=>m[i+8]),backgroundColor:expColors24[i+8],borderRadius:i===5?6:0})))},options:{responsive:true,maintainAspectRatio:true,aspectRatio:2.2,plugins:{legend:{labels:{usePointStyle:true,padding:10,font:{size:10},color:'#475569'}}},scales:{x:{stacked:true},y:{stacked:true,grid:{color:gridC},ticks:{font:{size:11}}}}}});

// ============ 7. 现金流对比 ============
new Chart(document.getElementById('cCfCompare'),{type:'bar',data:{labels:months,datasets:[
  {label:'经营流入',data:cfOpIn,backgroundColor:'#10b981',borderRadius:6,barPercentage:0.7},
  {label:'投资流入',data:cfInvIn,backgroundColor:'#34d399',borderRadius:6,barPercentage:0.7},
  {label:'经营流出',data:cfOpOut.map(v=>-v),backgroundColor:'#f97316',borderRadius:6,barPercentage:0.7},
  {label:'投资流出',data:cfInvOut.map(v=>-v),backgroundColor:'#fb923c',borderRadius:6,barPercentage:0.7},
]},options:barOpts('')});

// ============ 8. 净现金流 ============
new Chart(document.getElementById('cCashflow'),{type:'bar',data:{labels:months,datasets:[{label:'净现金流',data:netCf,backgroundColor:netCf.map(v=>v>=0?'#10b981':'#ef4444'),borderRadius:6,barPercentage:0.7}]},options:barOpts('')});

// ============ 9. 资产饼图 ============
new Chart(document.getElementById('cAssetPie'),{type:'doughnut',data:{labels:assetLabels,datasets:[{data:assetVals,backgroundColor:assetColors,borderColor:'#fff',borderWidth:2}]},options:{responsive:true,maintainAspectRatio:true,aspectRatio:1.5,plugins:{legend:{position:'bottom',labels:{padding:12,usePointStyle:true,font:{size:10}}},tooltip:{callbacks:{label:ctx=>`${ctx.label}: ¥${(ctx.raw/1e4).toFixed(1)}万 (${(ctx.raw/assetVals.reduce((a,b)=>a+b)*100).toFixed(1)}%)`}}}}})

// ============ 10. 负债饼图 ============
new Chart(document.getElementById('cLiabPie'),{type:'doughnut',data:{labels:liabLabels,datasets:[{data:liabVals,backgroundColor:liabColors,borderColor:'#fff',borderWidth:2}]},options:{responsive:true,maintainAspectRatio:true,aspectRatio:1.5,plugins:{legend:{position:'bottom',labels:{padding:12,usePointStyle:true,font:{size:10}}},tooltip:{callbacks:{label:ctx=>`${ctx.label}: ¥${(ctx.raw/1e4).toFixed(1)}万 (${(ctx.raw/liabVals.reduce((a,b)=>a+b)*100).toFixed(1)}%)`}}}}})

// ============ 11. 支出饼图 ============
new Chart(document.getElementById('cExpPie'),{type:'doughnut',data:{labels:expLabels,datasets:[{data:expDetail[lastValid],backgroundColor:expColors24,borderColor:'#fff',borderWidth:2}]},options:{responsive:true,maintainAspectRatio:true,aspectRatio:1.5,plugins:{legend:{position:'bottom',labels:{padding:10,usePointStyle:true,font:{size:10}}},tooltip:{callbacks:{label:ctx=>`${ctx.label}: ¥${ctx.raw.toLocaleString()}`}}}}})

// ============ 12. 持仓市值 ============
new Chart(document.getElementById('cStock'),{type:'line',data:{labels:months,datasets:[{label:'股票持仓市值',data:stockMv,borderColor:'#7c3aed',backgroundColor:'rgba(124,58,237,0.06)',fill:true,tension:0.35,pointRadius:5,pointBackgroundColor:'#7c3aed',borderWidth:2.5}]},options:lineOpts('w')});
</script>
</body>
</html>'''

# ===========================================================================
# Excel 读取
# ===========================================================================

def _raw_value(ws, row, col):
    cell = ws.cell(row=row, column=col)
    v = cell.value
    if v is None:
        return 0
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, str):
        return 0
    return v


def read_balance_sheet(wb):
    ws = wb["资产负债表"]
    assets = {}
    liab = {}
    total_assets = 0
    total_liab = 0
    section = None
    for r in range(4, ws.max_row + 1):
        cat = str(ws.cell(row=r, column=1).value or "")
        item = str(ws.cell(row=r, column=2).value or "").strip()
        val = _raw_value(ws, r, 3)
        if "资产总计" in cat or "资产总计" in item:
            total_assets = val
            continue
        if "负债总计" in cat or "负债总计" in item:
            total_liab = val
            continue
        if cat.startswith("一") or cat.startswith("二"):
            section = "assets" if "资产" in cat else "liab"
            continue
        if cat in ("流动资产", "固定资产", "其他资产", "流动负债", "长期负债"):
            continue
        if "净资产" in cat or "财务健康" in cat or "资产负债率" in cat:
            continue
        if item and section:
            (assets if section == "assets" else liab)[item] = val
    return assets, liab, total_assets, total_liab


def read_income_statement(wb):
    ws = wb["收支利润表"]
    inc_labels = [str(ws.cell(row=3, column=c).value or "") for c in range(2, 8)]
    exp_labels = [str(ws.cell(row=3, column=c).value or "") for c in range(9, 23)]
    months = []
    inc_detail = []
    exp_detail = []
    for r in range(4, ws.max_row + 1):
        dt = _raw_value(ws, r, 1)
        if isinstance(dt, datetime.date):
            months.append(f"{dt.month}月")
            inc_detail.append([_raw_value(ws, r, c) for c in range(2, 8)])
            exp_detail.append([_raw_value(ws, r, c) for c in range(9, 23)])
        else:
            break
    return months, inc_detail, exp_detail, inc_labels, exp_labels


def read_cashflow_statement(wb):
    ws = wb["现金流量表"]
    cf_op_in, cf_inv_in, cf_op_out, cf_inv_out = [], [], [], []
    for r in range(4, ws.max_row + 1):
        dt = _raw_value(ws, r, 1)
        if isinstance(dt, datetime.date):
            cf_op_in.append(_raw_value(ws, r, 2))
            cf_inv_in.append(_raw_value(ws, r, 3))
            cf_op_out.append(_raw_value(ws, r, 5))
            cf_inv_out.append(_raw_value(ws, r, 6))
        else:
            break
    return cf_op_in, cf_inv_in, cf_op_out, cf_inv_out


def read_monthly_tracker(wb):
    ws = wb["资产月度跟踪"]
    ta, tl, sm = [], [], []
    for r in range(4, ws.max_row + 1):
        dt = _raw_value(ws, r, 1)
        if isinstance(dt, datetime.date):
            ta.append(_raw_value(ws, r, 2))
            tl.append(_raw_value(ws, r, 3))
            sm.append(_raw_value(ws, r, 5))
        else:
            break
    return ta, tl, sm


def read_total_investment_ledger(wb):
    ws = wb["总资产投资台账"]
    cashflows = []
    current_mv = 0
    for r in range(4, ws.max_row + 1):
        dt = _raw_value(ws, r, 1)
        amt = _raw_value(ws, r, 4)
        if not isinstance(dt, datetime.date) or amt == 0:
            op = str(ws.cell(row=r, column=3).value or "")
            if "当前总市值" in op and amt > 0:
                current_mv = amt
                last_date = cashflows[-1][0] if cashflows else datetime.date.today()
                cashflows.append((dt if isinstance(dt, datetime.date) else last_date, amt))
            continue
        cashflows.append((dt, amt))

    total_invested = abs(sum(a for _, a in cashflows if a < 0))
    total_returned = sum(a for _, a in cashflows if a > 0)
    if current_mv > 0:
        total_returned -= current_mv

    xirr_value = calc_xirr(cashflows) if len(cashflows) >= 2 else None
    return total_invested, total_returned, current_mv, xirr_value


# ===========================================================================
# 生成数据块
# ===========================================================================

def build_data_block(wb):
    months, inc_detail, exp_detail, inc_labels, exp_labels = read_income_statement(wb)
    n = len(months)

    ta, tl, sm = read_monthly_tracker(wb)
    ta, tl, sm = ta[:n], tl[:n], sm[:n]

    cf_op_in, cf_inv_in, cf_op_out, cf_inv_out = read_cashflow_statement(wb)
    cf_op_in, cf_inv_in = cf_op_in[:n], cf_inv_in[:n]
    cf_op_out, cf_inv_out = cf_op_out[:n], cf_inv_out[:n]

    assets, liab, _, _ = read_balance_sheet(wb)
    total_invested, total_returned, current_mv, xirr_value = read_total_investment_ledger(wb)

    total_income = [sum(m) for m in inc_detail]
    total_expense = [sum(m) for m in exp_detail]
    surplus_vals = [total_income[i] - total_expense[i] for i in range(n)]
    save_rate = [surplus_vals[i] / total_income[i] * 100 if total_income[i] > 0 else 0 for i in range(n)]
    net_equity = [ta[i] - tl[i] for i in range(n)]
    debt_pct = [tl[i] / ta[i] * 100 if ta[i] > 0 else 0 for i in range(n)]
    net_cf = [cf_op_in[i] + cf_inv_in[i] - cf_op_out[i] - cf_inv_out[i] for i in range(n)]
    total_pnl = total_returned + current_mv - total_invested

    # 找到最后一个有实际数据的月份索引（总资产>0）
    last_valid_idx = n - 1
    for i in range(n - 1, -1, -1):
        if ta[i] > 0 and total_income[i] > 0:
            last_valid_idx = i
            break

    asset_labels = list(assets.keys())
    asset_vals = list(assets.values())
    asset_colors = ['#3b82f6','#2563eb','#1d4ed8','#7c3aed','#f59e0b','#d97706','#fbbf24','#10b981','#059669','#84cc16']
    while len(asset_colors) < len(asset_labels):
        asset_colors.append('#94a3b8')

    liab_labels = list(liab.keys())
    liab_vals = list(liab.values())
    liab_colors = ['#f87171','#ef4444','#f59e0b','#d97706','#fbbf24']
    while len(liab_colors) < len(liab_labels):
        liab_colors.append('#94a3b8')

    lines = [
        f"const months = {json.dumps(months)};",
        f"const lastValid = {last_valid_idx};",
        "",
        f"const totalAssets = {json.dumps(ta)};",
        f"const totalLiab   = {json.dumps(tl)};",
        f"const stockMv     = {json.dumps(sm)};",
        "",
        f"const netEquity = {json.dumps(net_equity)};",
        f"const debtPct   = {json.dumps(debt_pct)};",
        "",
        f"const incDetail = {json.dumps(inc_detail)};",
        f"const expDetail = {json.dumps(exp_detail)};",
        f"const incLabels = {json.dumps(inc_labels, ensure_ascii=False)};",
        f"const expLabels = {json.dumps(exp_labels, ensure_ascii=False)};",
        "",
        f"const totalIncome  = {json.dumps(total_income)};",
        f"const totalExpense = {json.dumps(total_expense)};",
        f"const surplus = {json.dumps(surplus_vals)};",
        f"const saveRate = {json.dumps(save_rate)};",
        "",
        f"const cfOpIn  = {json.dumps(cf_op_in)};",
        f"const cfInvIn = {json.dumps(cf_inv_in)};",
        f"const cfOpOut = {json.dumps(cf_op_out)};",
        f"const cfInvOut= {json.dumps(cf_inv_out)};",
        f"const netCf = {json.dumps(net_cf)};",
        "",
        f"const assetLabels = {json.dumps(asset_labels, ensure_ascii=False)};",
        f"const assetVals = {json.dumps(asset_vals)};",
        f"const assetColors = {json.dumps(asset_colors)};",
        "",
        f"const liabLabels = {json.dumps(liab_labels, ensure_ascii=False)};",
        f"const liabVals = {json.dumps(liab_vals)};",
        f"const liabColors = {json.dumps(liab_colors)};",
        "",
        f"const totalInvested = {total_invested};",
        f"const totalReturned  = {total_returned};",
        f"const currentMv = {current_mv};",
        f"const totalPnl = {total_pnl};",
    ]

    meta_text = f"{months[0]} — {months[last_valid_idx]} · 月度追踪"
    if xirr_value is not None:
        meta_text += f" · XIRR {xirr_value*100:.1f}%"
    footer_text = f"数据截止 {months[last_valid_idx]} · 由家庭财务记账表自动生成"
    expense_pie_title = f"{months[last_valid_idx]}支出构成"

    return "\n".join(lines), meta_text, footer_text, expense_pie_title


# ===========================================================================
# main
# ===========================================================================

def main():
    parser = argparse.ArgumentParser(description="从家庭财务Excel生成可视化仪表盘HTML")
    parser.add_argument("excel_path", help="Excel文件路径")
    parser.add_argument("--output", "-o", default=None,
                        help="输出HTML路径 (默认: Excel同目录/dashboard.html)")
    args = parser.parse_args()

    if not os.path.exists(args.excel_path):
        print(f"错误：找不到文件 {args.excel_path}")
        sys.exit(1)

    wb = openpyxl.load_workbook(args.excel_path)

    required = ["资产负债表", "收支利润表", "现金流量表", "资产月度跟踪", "总资产投资台账"]
    for s in required:
        if s not in wb.sheetnames:
            print(f"错误：Excel中缺少「{s}」工作表")
            sys.exit(1)

    data_block, meta_text, footer_text, expense_pie_title = build_data_block(wb)

    html = _HTML_TEMPLATE
    html = html.replace("__DATA_BLOCK__", data_block)
    html = html.replace("__META_TEXT__", meta_text)
    html = html.replace("__FOOTER_TEXT__", footer_text)
    html = html.replace("__EXPENSE_PIE_TITLE__", expense_pie_title)

    if args.output:
        out_path = args.output
    else:
        out_path = os.path.join(os.path.dirname(os.path.abspath(args.excel_path)),
                                "dashboard.html")

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"仪表盘已生成：{os.path.abspath(out_path)}")
    print(f"  数据范围：{meta_text}")


if __name__ == "__main__":
    main()
