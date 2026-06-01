# 家庭财务记账表

一个基于 Python 的家庭财务管理工具，包含 Excel 模板生成和可视化仪表盘。

## 功能概览

| 功能 | 说明 |
|------|------|
| **Excel 模板生成** | 一键生成包含 7 个 Sheet 的家庭财务记账 Excel 模板 |
| **可视化仪表盘** | 从记账数据生成交互式 HTML 仪表盘，含图表和 KPI 卡片 |

### Excel 模板包含的 Sheet

1. **资产负债表** — 记录资产、负债，自动计算净资产
2. **收支利润表** — 记录月度/年度收入与支出
3. **现金流量表** — 追踪现金流入与流出
4. **股票投资台账** — 股票买卖记录，XIRR 收益率计算
5. **总资产投资台账** — 整体投资组合的 XIRR 年化收益率
6. **资产月度跟踪** — 跨年资产变动趋势记录
7. **使用说明** — 各 Sheet 的填写指引

## 环境准备

### 安装 Python3

**macOS**

```bash
# 方式一：Homebrew 安装（推荐）
brew install python3

# 方式二：官网下载安装包
# 访问 https://www.python.org/downloads/ 下载 macOS 安装包
```

**Windows**

访问 https://www.python.org/downloads/ 下载安装包，安装时勾选 **"Add Python to PATH"**。

**Linux (Ubuntu/Debian)**

```bash
sudo apt update
sudo apt install python3 python3-pip
```

安装完成后验证：

```bash
python3 --version
```

### 安装项目依赖

```bash
pip3 install openpyxl
```

## 使用方法

### 1. 生成 Excel 模板

```bash
python3 generate_template.py
```

运行后会在当前目录生成 `家庭财务记账表.xlsx`，直接用 Excel / WPS / Numbers 打开即可开始记账。

### 2. 填写数据

打开生成的 Excel 文件，按照每个 Sheet 顶部的说明填写你的财务数据：

- **资产负债表**：填入各项资产（现金、存款、股票、基金、房产等）和负债（房贷、信用卡等）
- **收支利润表**：记录每月收入（工资、投资收益等）和支出
- **股票投资台账**：记录每一笔股票的买入、卖出日期和金额
- **资产月度跟踪**：每月更新一次各类资产市值

### 3. 生成可视化仪表盘

填好数据后，运行以下命令生成交互式仪表盘：

```bash
python3 render_dashboard.py 家庭财务记账表.xlsx
```

仪表盘会生成为 `dashboard.html`，用浏览器打开即可查看：

```bash
open dashboard.html
```

你也可以指定输出文件名：

```bash
python3 render_dashboard.py 家庭财务记账表.xlsx -o my_dashboard.html
```

### 仪表盘包含的内容

- **KPI 卡片**：总资产、净资产、月收支、年化收益率
- **资产占比饼图**：各类资产在总资产中的比例
- **资产负债趋势图**：资产、负债、净资产的历史走势
- **月度收支柱状图**：每月收入、支出、结余对比
- **投资收益率图表**：各投资标的的 XIRR 年化收益率
- **资产月度热力图**：各类资产逐月变动一览

## 文件说明

| 文件 | 作用 |
|------|------|
| `generate_template.py` | 生成 Excel 记账模板 |
| `render_dashboard.py` | 从 Excel 数据生成 HTML 仪表盘 |
| `generate_excel.py` | 旧版 Excel 生成脚本 |
| `家庭财务记账表.xlsx` | 生成的 Excel 模板（你的财务数据） |
| `dashboard.html` | 生成的可视化仪表盘 |

## 常见问题

**Q: 打开 Excel 后字体显示异常？**
A: 模板使用"微软雅黑"字体，macOS 用户建议安装该字体，或在 WPS/Numbers 中打开。

**Q: 仪表盘图表不显示？**
A: 仪表盘依赖 Chart.js CDN，需要网络连接。如需离线使用，可下载 Chart.js 到本地并修改 `render_dashboard.py` 中的 CDN 引用。

**Q: XIRR 计算报错？**
A: 确保投资台账中至少有一笔买入（负值）和一笔卖出/现值（正值），否则无法计算收益率。
