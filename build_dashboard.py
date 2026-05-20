import json
import re

with open(r'C:\Users\22754\Desktop\数据看板\excel_data.json', 'r', encoding='utf-8-sig') as f:
    raw = json.load(f)

def parse_sheet(name):
    if name not in raw: return None
    return [line.split('\t') for line in raw[name]['data']]

# ========== Parse platform-level 大盘数据 ==========
print("=== Parsing platform data ===")
dapan_rows = parse_sheet('抖音大盘情况')
platform_kanbo = {}  # date_str -> total_viewership
if dapan_rows:
    for row in dapan_rows[1:]:  # skip header
        if len(row) >= 2:
            date_str = row[0].strip()
            val_str = row[1].strip()
            if date_str and val_str:
                # Normalize date format: "2025/1/1" -> "2025/01/01"
                m = re.match(r'(\d{4})/(\d{1,2})/(\d{1,2})', date_str)
                if m:
                    date_str = f"{m.group(1)}/{int(m.group(2)):02d}/{int(m.group(3)):02d}"
                    try:
                        platform_kanbo[date_str] = float(val_str.replace(',', ''))
                    except:
                        pass

print(f"Platform 大盘看播 dates: {len(platform_kanbo)}")
# Show relevant date range
relevant_dates = sorted([d for d in platform_kanbo if d >= '2026/0'], key=lambda d: tuple(map(int, d.split('/'))))
print(f"Dates from 2026/3: {len(relevant_dates)}")
if relevant_dates:
    print(f"  First: {relevant_dates[0]} = {platform_kanbo[relevant_dates[0]]:,.0f}")
    print(f"  Last: {relevant_dates[-1]} = {platform_kanbo[relevant_dates[-1]]:,.0f}")

# Parse 游戏活跃
huoyue_rows = parse_sheet('游戏活跃')
game_active = {}
if huoyue_rows:
    for row in huoyue_rows[1:]:
        if len(row) >= 2:
            date_str = row[0].strip()
            val_str = row[1].strip()
            if date_str and val_str:
                m = re.match(r'(\d{4})/(\d{1,2})/(\d{1,2})', date_str)
                if m:
                    date_str = f"{m.group(1)}/{int(m.group(2)):02d}/{int(m.group(3)):02d}"
                    try:
                        game_active[date_str] = int(float(val_str.replace(',', '')))
                    except:
                        pass
print(f"游戏活跃 dates: {len(game_active)}")

# ========== Parse anchor list ==========
anchor_list = parse_sheet('主播名单')
id_to_name, name_to_id = {}, {}
official_anchors = []
if anchor_list:
    for row in anchor_list[1:]:
        if len(row) >= 2:
            name = row[0].strip()
            uid = row[1].strip()
            if name and uid:
                name_to_id[name] = uid
                id_to_name[uid] = name
                id_to_name[uid.lower()] = name
                official_anchors.append(name)
print(f"Official anchors: {len(official_anchors)}")

# ========== Parse weekly sheets (anchor-level data) ==========
def is_number_like(s):
    if not s or not s.strip(): return False
    try:
        float(s.strip().replace(',', '').replace('，', ''))
        return True
    except: return False

def parse_weekly_sheet(rows):
    if not rows or len(rows) < 2:
        return {'dates': [], 'anchors': {}}

    primary_header_idx = None
    for i in range(min(5, len(rows))):
        dc = sum(1 for c in rows[i] if re.match(r'\d{4}/\d{1,2}/\d{1,2}', c.strip()))
        if dc >= 3:
            primary_header_idx = i
            break
    if primary_header_idx is None:
        return {'dates': [], 'anchors': {}}

    header = rows[primary_header_idx]
    date_map = {}
    for i, cell in enumerate(header):
        m = re.match(r'(\d{4}/\d{1,2}/\d{1,2})', cell.strip())
        if m:
            parts = m.group(1).split('/')
            date_map[i] = f"{parts[0]}/{int(parts[1]):01d}/{int(parts[2]):01d}"

    dates = sorted(set(date_map.values()), key=lambda d: tuple(map(int, d.split('/'))))

    # Find secondary header
    secondary_header_idx = None
    secondary_date_map = {}
    for i in range(primary_header_idx + 1, len(rows)):
        if len(rows[i]) > 0 and rows[i][0].strip() == '抖音id 前端展示抖音号':
            for j, cell in enumerate(rows[i]):
                m = re.match(r'(\d{4}/\d{1,2}/\d{1,2})', cell.strip())
                if m:
                    parts = m.group(1).split('/')
                    ds = f"{parts[0]}/{int(parts[1]):01d}/{int(parts[2]):01d}"
                    secondary_date_map[j] = ds
                    if ds not in dates:
                        dates.append(ds)
            secondary_header_idx = i
            dates.sort(key=lambda d: tuple(map(int, d.split('/'))))
            break

    anchor_data = {}
    seen_in_main = set()

    # PASS 1: Main table
    for row_idx in range(primary_header_idx + 1, len(rows)):
        if secondary_header_idx and row_idx >= secondary_header_idx:
            break
        row = rows[row_idx]
        if len(row) < 2: continue
        raw_name = row[0].strip()
        second_col = row[1].strip() if len(row) > 1 else ''
        if not raw_name or raw_name in ('主播昵称', '抖音id 前端展示抖音号', '名称', '抖音id'):
            continue

        is_main = False
        display_name = raw_name

        if raw_name in name_to_id:
            is_main = True
        elif raw_name in id_to_name:
            display_name = id_to_name[raw_name]
            is_main = not (is_number_like(second_col) and second_col)
        elif second_col in id_to_name:
            is_main = True
        elif second_col in name_to_id:
            display_name = second_col
            is_main = True

        if is_main:
            seen_in_main.add(display_name)
            values = {}
            for col_idx, date_str in date_map.items():
                if col_idx < len(row) and row[col_idx].strip():
                    values[date_str] = row[col_idx].strip()
            anchor_data.setdefault(display_name, {}).update(values)
        else:
            if display_name not in seen_in_main:
                values = {}
                for col_idx, date_str in date_map.items():
                    shifted = col_idx - 1
                    if 0 <= shifted < len(row) and row[shifted].strip():
                        values[date_str] = row[shifted].strip()
                anchor_data.setdefault(display_name, {}).update(values)

    # PASS 2: Secondary table
    if secondary_header_idx and secondary_date_map:
        for row in rows[secondary_header_idx + 1:]:
            if len(row) < 2: continue
            raw_name = row[0].strip()
            if not raw_name or raw_name in ('抖音id 前端展示抖音号', '主播昵称'):
                continue
            display_name = id_to_name.get(raw_name, raw_name)
            if display_name in seen_in_main: continue
            values = {}
            for col_idx, date_str in secondary_date_map.items():
                if col_idx < len(row) and row[col_idx].strip():
                    values[date_str] = row[col_idx].strip()
            anchor_data.setdefault(display_name, {}).update(values)

    return {'dates': dates, 'anchors': anchor_data}

may_acu_data = parse_weekly_sheet(parse_sheet('5月ACU'))
may_kanbo_data = parse_weekly_sheet(parse_sheet('5月贡献看播'))
may_duration_data = parse_weekly_sheet(parse_sheet('5月开播时长'))
may_pcu_data = parse_weekly_sheet(parse_sheet('5月日PCU'))
apr_acu_data = parse_weekly_sheet(parse_sheet('4月ACU'))
apr_kanbo_data = parse_weekly_sheet(parse_sheet('4月贡献看播'))
apr_duration_data = parse_weekly_sheet(parse_sheet('4月开播时长'))
apr_pcu_data = parse_weekly_sheet(parse_sheet('4月日PCU'))

def merge(d1, d2):
    m = dict(d1['anchors'])
    for n, v in d2['anchors'].items():
        m.setdefault(n, {}).update(v)
    return m

all_acu = merge(apr_acu_data, may_acu_data)
all_kanbo = merge(apr_kanbo_data, may_kanbo_data)
all_duration = merge(apr_duration_data, may_duration_data)
all_pcu = merge(apr_pcu_data, may_pcu_data)

all_dates = sorted(set(list(apr_acu_data['dates']) + list(may_acu_data['dates'])),
                   key=lambda d: tuple(map(int, d.split('/'))))

# Filter anchors
all_data_anchors = set(all_acu.keys()) | set(all_kanbo.keys()) | set(all_duration.keys()) | set(all_pcu.keys())
all_data_anchors.discard('抖音id 前端展示抖音号')
all_data_anchors.discard('主播昵称')

main_anchors = ['小杰', '战神特', '梦求真', '鸽哥', '温存', '仙人浩', '老雷', '琦琦', '阿帅', '刘杨杨', '染花香', '王小安', '鸡神吆']
main_anchors = [a for a in main_anchors if a in all_data_anchors]
other_anchors = sorted(a for a in official_anchors if a not in main_anchors and a in all_data_anchors and a.strip())

print(f"Anchors: {len(main_anchors)} main + {len(other_anchors)} other = {len(main_anchors)+len(other_anchors)} total")

# Verify
for a in ['小杰', '战神特']:
    if a in all_acu:
        print(f"{a}: 5/9 ACU={all_acu[a].get('2026/5/9','?')}, 5/16 ACU={all_acu[a].get('2026/5/16','?')}")

# ========== Weekly summary using platform data ==========
def get_weekly_summary():
    """Build weekly summary using platform 大盘 data."""
    def nd(y, m, d):
        return f"{y}/{int(m):02d}/{int(d):02d}"
    weeks_def = [
        ('4月W1', '3.30-4.5', [nd(2026,3,30),nd(2026,3,31),nd(2026,4,1),nd(2026,4,2),nd(2026,4,3),nd(2026,4,4),nd(2026,4,5)]),
        ('4月W2', '4.6-4.12', [nd(2026,4,d) for d in range(6,13)]),
        ('4月W3', '4.13-4.19', [nd(2026,4,d) for d in range(13,20)]),
        ('4月W4', '4.20-4.26', [nd(2026,4,d) for d in range(20,27)]),
        ('5月W1', '4.27-5.3', [nd(2026,4,d) for d in range(27,31)] + [nd(2026,5,d) for d in range(1,4)]),
        ('5月W2', '5.4-5.10', [nd(2026,5,d) for d in range(4,11)]),
        ('5月W3', '5.11-5.17', [nd(2026,5,d) for d in range(11,18)]),
    ]
    weeks = []
    for name, drange, date_list in weeks_def:
        total = 0; days = 0
        for d in date_list:
            if d in platform_kanbo:
                total += platform_kanbo[d]
                days += 1
        weeks.append({'name': name, 'range': drange, 'total': total, 'days': days,
                       'avg': total/days if days > 0 else 0})
    return weeks

weekly_data = get_weekly_summary()
print("\n=== Weekly Platform 大盘看播 ===")
for w in weekly_data:
    print(f"  {w['name']} ({w['range']}): {w['total']:,.0f} ({w['days']} days, avg {w['avg']:,.0f})")

# ========== Helpers ==========
def sf(v):
    try: return float(v.replace(',', '').replace('，', ''))
    except: return None

def cg(v1, v2):
    if v1 is None or v2 is None or v1 == 0: return None
    return (v2 - v1) / v1 * 100

def cf(g):
    if g is None: return ''
    return 'color:#e53e3e;font-weight:bold' if g > 0 else ('color:#38a169;font-weight:bold' if g < 0 else '')

def fv(v):
    if v is None: return '-'
    if v >= 10000: return f'{v:,.0f}'
    if v >= 1000: return f'{v:,.1f}'
    if v >= 1: return f'{v:,.2f}'
    return f'{v:.3f}'

def fg(g):
    if g is None: return '-'
    return ('↑' if g > 0 else ('↓' if g < 0 else '→')) + f' {abs(g):.2f}%'

# ========== Build HTML ==========
html = '<!DOCTYPE html>\n<html lang="zh-CN">\n<head>\n<meta charset="UTF-8">\n'
html += '<meta name="viewport" content="width=device-width,initial-scale=1.0">\n'
html += '<title>暗区突围直播数据看板</title>\n'
html += '<script src="xlsx.full.min.js"></script>\n'
html += '<style>\n'
html += '*{margin:0;padding:0;box-sizing:border-box}\n'
html += 'body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei",sans-serif;background:#f0f2f5;color:#1a1a2e}\n'
html += '.header{background:linear-gradient(135deg,#1a1a2e,#16213e,#0f3460);color:#fff;padding:18px 32px;display:flex;justify-content:space-between;align-items:center}\n'
html += '.header h1{font-size:22px;font-weight:700}\n.header .sub{font-size:13px;opacity:.8;margin-top:2px}\n'
html += '.container{max-width:1500px;margin:0 auto;padding:16px}\n'
html += '.panel{background:#fff;border-radius:12px;padding:20px;margin-bottom:16px;box-shadow:0 1px 3px rgba(0,0,0,.08)}\n'
html += '.panel-title{font-size:15px;font-weight:700;margin-bottom:14px;color:#1a1a2e}\n'
html += '.row{display:flex;gap:12px;align-items:center;flex-wrap:wrap;margin-bottom:10px}\n'
html += '.row:last-child{margin-bottom:0}\n'
html += '.row label{font-weight:600;font-size:13px;color:#555;min-width:50px}\n'
html += 'select,input[type=text]{padding:7px 10px;border:1px solid #d9d9d9;border-radius:6px;font-size:13px;background:#fff}\n'
html += 'select:focus,input:focus{border-color:#1890ff;outline:none;box-shadow:0 0 0 2px rgba(24,144,255,.15)}\n'
html += '.btn{padding:7px 16px;border:none;border-radius:6px;font-size:13px;cursor:pointer;font-weight:600;transition:all .2s}\n'
html += '.btn-primary{background:#1890ff;color:#fff}.btn-primary:hover{background:#40a9ff}\n'
html += '.btn-outline{background:#fff;color:#1890ff;border:1px solid #1890ff}.btn-outline:hover{background:#e6f7ff}\n'
html += '.btn-sm{padding:4px 10px;font-size:12px}\n'
html += '.anchor-wrap{border:1px solid #e8e8e8;border-radius:8px;padding:12px;max-height:260px;overflow-y:auto;flex:1}\n'
html += '.anchor-tags{display:flex;flex-wrap:wrap;gap:5px}\n'
html += '.anchor-tag{padding:5px 10px;border:1px solid #d9d9d9;border-radius:16px;font-size:12px;cursor:pointer;transition:all .15s;white-space:nowrap;user-select:none;background:#fff}\n'
html += '.anchor-tag.selected{background:#1890ff;color:#fff;border-color:#1890ff}\n'
html += '.anchor-tag:hover:not(.selected){border-color:#40a9ff;background:#e6f7ff}\n'
html += '.anchor-tag.hidden{display:none}\n'
html += '.anchor-tag.main{font-weight:600;border-color:#91d5ff;background:#f0f9ff}\n'
html += '.anchor-tag.main.selected{background:#1890ff;color:#fff}\n'
html += '.stats-cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin-bottom:16px}\n'
html += '.stat-card{background:#fff;border-radius:10px;padding:16px;box-shadow:0 1px 3px rgba(0,0,0,.08)}\n'
html += '.stat-card .label{font-size:12px;color:#888;margin-bottom:6px}\n'
html += '.stat-card .value{font-size:23px;font-weight:700;color:#1a1a2e}\n'
html += '.stat-card .change{font-size:12px;margin-top:2px}\n'
html += '.tab-nav{display:flex;gap:3px;margin-bottom:16px;background:#fff;border-radius:10px;padding:3px;box-shadow:0 1px 3px rgba(0,0,0,.08)}\n'
html += '.tab-btn{flex:1;padding:9px 16px;border:none;background:transparent;border-radius:7px;font-size:13px;cursor:pointer;font-weight:600;transition:all .2s;color:#666}\n'
html += '.tab-btn.active{background:#1890ff;color:#fff}\n'
html += '.tab-btn:hover:not(.active){background:#f0f0f0}\n'
html += '.table-wrap{background:#fff;border-radius:12px;padding:20px;box-shadow:0 1px 3px rgba(0,0,0,.08);overflow-x:auto;margin-bottom:16px}\n'
html += '.table-wrap h3{font-size:15px;margin-bottom:14px;color:#1a1a2e}\n'
html += 'table{width:100%;border-collapse:collapse;font-size:13px}\n'
html += 'th{background:#fafafa;padding:9px 10px;text-align:right;border-bottom:2px solid #e8e8e8;font-weight:600;white-space:nowrap}\n'
html += 'th:first-child,th:nth-child(2){text-align:left}\n'
html += 'td{padding:7px 10px;text-align:right;border-bottom:1px solid #f0f0f0;white-space:nowrap}\n'
html += 'td:first-child,td:nth-child(2){text-align:left}\n'
html += 'tr:hover td{background:#fafafa}\n'
html += '.summary-row{font-weight:bold;border-top:2px solid #e8e8e8;background:#fafafa}\n'
html += '.red{color:#e53e3e;font-weight:bold}.green{color:#38a169;font-weight:bold}\n'
html += '.note{font-size:11px;color:#999;margin-top:8px}\n'
html += '.legend{display:flex;gap:16px;align-items:center;font-size:12px}\n'
html += '.dot{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:3px}\n'
html += '.dot.red{background:#e53e3e}.dot.green{background:#38a169}\n'
html += '.file-zone{border:2px dashed #d9d9d9;border-radius:8px;padding:12px 16px;display:flex;gap:16px;align-items:center;flex-wrap:wrap;background:#fafafa}\n'
html += '.file-zone input[type=file]{font-size:12px}\n'
html += '.file-zone .status{font-size:12px;color:#888}\n'
html += '.file-zone .status.ok{color:#38a169;font-weight:600}\n'
html += '</style>\n</head>\n<body>\n'

html += '<div class="header"><div><h1>暗区突围直播数据看板</h1><div class="sub">数据范围：2026年3月30日 - 5月17日 | 抖音三端直播间</div></div></div>\n'
html += '<div class="container">\n'

# File loading panel
html += '<div class="panel"><div class="panel-title">数据加载 <span style="font-weight:400;font-size:12px;color:#888">（加载本地Excel文件更新数据）</span></div>\n'
html += '<div class="file-zone">\n'
html += '<label style="font-weight:600;font-size:13px">主播数据:</label><input type="file" id="anchorFile" accept=".xlsx" onchange="checkFiles()">\n'
html += '<label style="font-weight:600;font-size:13px">大盘数据:</label><input type="file" id="platformFile" accept=".xlsx" onchange="checkFiles()">\n'
html += '<button class="btn btn-primary btn-sm" id="loadBtn" onclick="loadExcelFiles()" disabled>加载数据</button>\n'
html += '<span class="status" id="loadStatus">请选择两个Excel文件</span>\n'
html += '<button class="btn btn-outline btn-sm" onclick="resetData()" style="margin-left:auto">恢复默认数据</button>\n'
html += '</div></div>\n'

# Control Panel
html += '<div class="panel"><div class="panel-title">数据查询条件</div>\n'
html += '<div class="row"><label>日期1:</label><select id="date1">'
for d in all_dates:
    sel = ' selected' if d == '2026/5/9' else ''
    html += f'<option value="{d}"{sel}>{d}</option>'
html += '</select>\n<label>日期2:</label><select id="date2">'
for d in all_dates:
    sel = ' selected' if d == '2026/5/16' else ''
    html += f'<option value="{d}"{sel}>{d}</option>'
html += '</select>\n<label>指标:</label><select id="metric" onchange="switchTab(this.value)">'
html += '<option value="acu" selected>ACU</option><option value="pcu">PCU</option><option value="kanbo">贡献看播</option><option value="duration">开播时长(h)</option>'
html += '</select>\n<button class="btn btn-primary" onclick="updateTable()">查询</button>\n'
html += '<div class="legend"><span><span class="dot red"></span>上涨</span><span><span class="dot green"></span>下降</span></div></div>\n'

html += '<div class="row"><label>搜索:</label><input type="text" id="searchBox" placeholder="输入主播名筛选..." oninput="filterAnchors()" style="width:200px">\n'
html += '<button class="btn btn-outline btn-sm" onclick="selectMain()">仅主要主播</button>\n'
html += '<button class="btn btn-outline btn-sm" onclick="selectAll()">全选</button>\n'
html += '<button class="btn btn-outline btn-sm" onclick="clearAll()">清空</button></div>\n'

html += '<div class="row"><label>主播:</label><div class="anchor-wrap"><div class="anchor-tags" id="anchorTags">'
for a in main_anchors:
    html += f'<span class="anchor-tag main selected" data-anchor="{a}" onclick="toggle(this)">{a}</span>'
for a in other_anchors:
    html += f'<span class="anchor-tag" data-anchor="{a}" onclick="toggle(this)">{a}</span>'
html += '</div></div></div></div>\n'

# Stats Cards
html += '<div class="stats-cards" id="statsCards"></div>\n'

# Tabs
html += '<div class="tab-nav">'
html += '<button class="tab-btn active" onclick="switchTab(\'acu\')">ACU</button>'
html += '<button class="tab-btn" onclick="switchTab(\'pcu\')">PCU</button>'
html += '<button class="tab-btn" onclick="switchTab(\'kanbo\')">贡献看播</button>'
html += '<button class="tab-btn" onclick="switchTab(\'duration\')">开播时长 (h)</button>'
html += '</div>\n'

# Data Table
html += '<div class="table-wrap"><h3 id="tableTitle">ACU 对比表</h3>'
html += '<table><thead id="tableHead"></thead><tbody id="tableBody"></tbody></table>'
html += '<div class="note" id="tableNote"></div></div>\n'

# ========== Daily Platform Chart Section ==========
platform_dates_sorted = sorted(platform_kanbo.keys(), key=lambda d: tuple(map(int, d.split('/'))))
default_chart_start = '2026/03/30'
default_chart_end = '2026/05/17'
if default_chart_start not in platform_kanbo:
    default_chart_start = platform_dates_sorted[0] if platform_dates_sorted else ''
if default_chart_end not in platform_kanbo:
    default_chart_end = platform_dates_sorted[-1] if platform_dates_sorted else ''

html += '<div class="table-wrap"><h3>大盘每日贡献看播人数趋势</h3>'
html += '<div class="row" style="margin-bottom:12px"><label>起始:</label><select id="chartStart" onchange="drawPlatformChart()">'
for d in platform_dates_sorted:
    sel = ' selected' if d == default_chart_start else ''
    html += f'<option value="{d}"{sel}>{d}</option>'
html += '</select>\n<label>结束:</label><select id="chartEnd" onchange="drawPlatformChart()">'
for d in platform_dates_sorted:
    sel = ' selected' if d == default_chart_end else ''
    html += f'<option value="{d}"{sel}>{d}</option>'
html += '</select>\n<button class="btn btn-outline btn-sm" onclick="resetChartRange()">重置</button></div>\n'
html += '<div style="position:relative;width:100%;height:360px" id="chartContainer">'
html += '<canvas id="platformChart" style="width:100%;height:100%"></canvas>'
html += '<div id="chartTooltip" style="position:absolute;pointer-events:none;display:none;background:rgba(31,31,45,0.92);color:#fff;padding:7px 12px;border-radius:6px;font-size:12px;white-space:nowrap;box-shadow:0 2px 8px rgba(0,0,0,.3);z-index:10"></div>'
html += '</div></div>\n'

# ========== Weekly 大盘 Section (dynamic with date range) ==========
default_weekly_start = '2026/03/30'
default_weekly_end = '2026/05/17'
if default_weekly_start not in platform_kanbo:
    default_weekly_start = platform_dates_sorted[0] if platform_dates_sorted else ''
if default_weekly_end not in platform_kanbo:
    default_weekly_end = platform_dates_sorted[-1] if platform_dates_sorted else ''

html += '<div class="table-wrap"><h3>每周大盘数据汇总 <span style="font-weight:400;font-size:13px;color:#888">（数据源：大盘主播贡献看播人数）</span></h3>'
html += '<div class="row" style="margin-bottom:14px"><label>起始:</label><select id="weeklyStart" onchange="updateWeekly()">'
for d in platform_dates_sorted:
    sel = ' selected' if d == default_weekly_start else ''
    html += f'<option value="{d}"{sel}>{d}</option>'
html += '</select>\n<label>结束:</label><select id="weeklyEnd" onchange="updateWeekly()">'
for d in platform_dates_sorted:
    sel = ' selected' if d == default_weekly_end else ''
    html += f'<option value="{d}"{sel}>{d}</option>'
html += '</select>\n<button class="btn btn-outline btn-sm" onclick="resetWeekly()">重置</button></div>\n'
html += '<table><thead><tr><th>周</th><th>日期范围</th><th style="text-align:right">大盘贡献看播</th><th style="text-align:right">天数</th><th style="text-align:right">日均看播</th><th style="text-align:right">环比变化</th></tr></thead><tbody id="weeklyBody"></tbody></table></div>\n'
html += '</div>\n'

# ========== JavaScript ==========
html += '<script>\n'
html += 'let ACU_DATA=' + json.dumps(all_acu, ensure_ascii=False) + ';\n'
html += 'let KANBO_DATA=' + json.dumps(all_kanbo, ensure_ascii=False) + ';\n'
html += 'let DURATION_DATA=' + json.dumps(all_duration, ensure_ascii=False) + ';\n'
html += 'let PCU_DATA=' + json.dumps(all_pcu, ensure_ascii=False) + ';\n'
html += 'let ALL_DATES=' + json.dumps(all_dates) + ';\n'
html += 'let MAIN_ANCHORS=' + json.dumps(main_anchors, ensure_ascii=False) + ';\n'
html += 'let PLATFORM_KANBO=' + json.dumps(platform_kanbo, ensure_ascii=False) + ';\n'
html += 'let PLATFORM_DATES=' + json.dumps(platform_dates_sorted) + ';\n'
html += 'let WSRC="' + default_weekly_start + '";\n'
html += 'let WEND="' + default_weekly_end + '";\n'
html += 'let DM={acu:ACU_DATA,pcu:PCU_DATA,kanbo:KANBO_DATA,duration:DURATION_DATA};\n'
html += 'const MN={acu:"ACU",pcu:"PCU",kanbo:"贡献看播",duration:"开播时长(h)"};\n'
html += '// Backup of initial data for reset\n'
html += 'const INIT_ACU_DATA=JSON.parse(JSON.stringify(ACU_DATA));\n'
html += 'const INIT_KANBO_DATA=JSON.parse(JSON.stringify(KANBO_DATA));\n'
html += 'const INIT_DURATION_DATA=JSON.parse(JSON.stringify(DURATION_DATA));\n'
html += 'const INIT_PCU_DATA=JSON.parse(JSON.stringify(PCU_DATA));\n'
html += 'const INIT_ALL_DATES=[...ALL_DATES];\n'
html += 'const INIT_MAIN_ANCHORS=[...MAIN_ANCHORS];\n'
html += 'const INIT_PLATFORM_KANBO=JSON.parse(JSON.stringify(PLATFORM_KANBO));\n'
html += 'const INIT_PLATFORM_DATES=[...PLATFORM_DATES];\n'
html += 'const INIT_WSRC=WSRC;\n'
html += 'const INIT_WEND=WEND;\n'
html += 'const INIT_OTHER_ANCHORS=' + json.dumps(other_anchors, ensure_ascii=False) + ';\n'
html += 'const INIT_OFFICIAL_ANCHORS=' + json.dumps(official_anchors, ensure_ascii=False) + ';\n'
html += '''
function getSel(){return Array.from(document.querySelectorAll('#anchorTags .anchor-tag.selected')).map(function(t){return t.getAttribute('data-anchor')})}
function toggle(el){el.classList.toggle('selected');updateTable()}
function selectMain(){document.querySelectorAll('#anchorTags .anchor-tag').forEach(function(t){t.classList.toggle('selected',MAIN_ANCHORS.includes(t.getAttribute('data-anchor')))});updateTable()}
function selectAll(){document.querySelectorAll('#anchorTags .anchor-tag:not(.hidden)').forEach(function(t){t.classList.add('selected')});updateTable()}
function clearAll(){document.querySelectorAll('#anchorTags .anchor-tag').forEach(function(t){t.classList.remove('selected')});updateTable()}
function filterAnchors(){var q=document.getElementById('searchBox').value.toLowerCase();document.querySelectorAll('#anchorTags .anchor-tag').forEach(function(t){t.classList.toggle('hidden',t.getAttribute('data-anchor').toLowerCase().indexOf(q)===-1)})}
function sf(v){if(!v||v==='-'||v==='')return null;var n=parseFloat(String(v).replace(/,/g,'').replace(/，/g,''));return isNaN(n)?null:n}
function fv(v,m){if(v===null||v===undefined)return'-';if(m==='duration')return v.toFixed(2);if(v>=10000)return Math.round(v).toLocaleString();if(v>=1000)return v.toFixed(1);if(v>=1)return v.toFixed(2);return v.toFixed(3)}
function cg(v1,v2){if(v1===null||v2===null||v1===0)return null;return(v2-v1)/v1*100}
function fg(g){if(g===null)return'-';return(g>0?'↑':(g<0?'↓':'→'))+' '+Math.abs(g).toFixed(2)+'%'}
function gs(g){if(g===null)return'';if(g>0)return'color:#e53e3e;font-weight:bold';if(g<0)return'color:#38a169;font-weight:bold';return'color:#999'}

function updateTable(){
var d1=document.getElementById('date1').value,d2=document.getElementById('date2').value;
var m=document.getElementById('metric').value,sel=getSel(),data=DM[m];
document.getElementById('tableTitle').textContent=MN[m]+' 对比 ('+d1+' vs '+d2+')';
document.getElementById('tableNote').innerHTML='<span class="dot red"></span>上涨（红） <span class="dot green"></span>下降（绿） 环比=(日期2-日期1)/日期1×100%';
document.getElementById('tableHead').innerHTML='<tr><th>#</th><th>主播</th><th style="text-align:right">'+d1+'</th><th style="text-align:right">'+d2+'</th><th style="text-align:right">增长值</th><th style="text-align:right">环比</th></tr>';
var rows=[],t1=0,t2=0;
for(var i=0;i<sel.length;i++){
var a=sel[i];if(!data[a])continue;
var v1=sf(data[a][d1]),v2=sf(data[a][d2]);
if(v1===null&&v2===null)continue;
var g=cg(v1,v2),df=(v1!==null&&v2!==null)?(v2-v1):null;
rows.push({a:a,v1:v1,v2:v2,df:df,g:g});
if(v1!==null)t1+=v1;if(v2!==null)t2+=v2;
}
rows.sort(function(a,b){return Math.abs(b.g||0)-Math.abs(a.g||0)});
var h='';
rows.forEach(function(r,i){
var s=gs(r.g);
h+='<tr><td>'+(i+1)+'</td><td>'+r.a+'</td><td>'+fv(r.v1,m)+'</td><td>'+fv(r.v2,m)+'</td>';
h+='<td style="'+s+'">'+(r.df!==null?(r.df>=0?'+':'')+fv(r.df,m):'-')+'</td>';
h+='<td style="'+s+'">'+fg(r.g)+'</td></tr>';
});
var tg=cg(t1,t2),ts=gs(tg);
h+='<tr class="summary-row"><td>-</td><td>合计('+rows.length+'位)</td><td>'+fv(t1,m)+'</td><td>'+fv(t2,m)+'</td>';
h+='<td style="'+ts+'">'+(t2>=t1?'+':'')+fv(t2-t1,m)+'</td><td style="'+ts+'">'+fg(tg)+'</td></tr>';
document.getElementById('tableBody').innerHTML=h;

var up=0,dn=0,fl=0;rows.forEach(function(r){if(r.g&&r.g>0)up++;else if(r.g&&r.g<0)dn++;else if(r.g===0)fl++});
var mu=null,md=null;
rows.forEach(function(r){if(r.g!==null&&r.g>0&&(!mu||r.g>mu.g))mu=r;if(r.g!==null&&r.g<0&&(!md||r.g<md.g))md=r});
document.getElementById('statsCards').innerHTML=
'<div class="stat-card"><div class="label">'+d1+' 总'+MN[m]+'</div><div class="value">'+fv(t1,m)+'</div></div>'+
'<div class="stat-card"><div class="label">'+d2+' 总'+MN[m]+'</div><div class="value">'+fv(t2,m)+'</div><div class="change" style="'+gs(tg)+'">环比 '+fg(tg)+'</div></div>'+
'<div class="stat-card"><div class="label">主播变动</div><div class="value"><span class="red">'+up+'↑</span> / <span class="green">'+dn+'↓</span> / '+fl+'→</div><div class="change">'+rows.length+'位主播</div></div>'+
'<div class="stat-card"><div class="label">涨幅最大</div><div class="value" style="color:#e53e3e">'+(mu?mu.a:'-')+'</div><div class="change" style="color:#e53e3e">'+(mu?fg(mu.g):'-')+'</div></div>'+
'<div class="stat-card"><div class="label">降幅最大</div><div class="value" style="color:#38a169">'+(md?md.a:'-')+'</div><div class="change" style="color:#38a169">'+(md?fg(md.g):'-')+'</div></div>';

document.querySelectorAll('.tab-btn').forEach(function(b){
b.classList.remove('active');
var t=b.textContent;
if((m==='acu'&&t==='ACU')||(m==='pcu'&&t==='PCU')||(m==='kanbo'&&t.indexOf('看播')>=0)||(m==='duration'&&t.indexOf('时长')>=0))b.classList.add('active');
});
}

function switchTab(m){document.getElementById('metric').value=m;updateTable()}
function resetWeekly(){document.getElementById('weeklyStart').value=WSRC;document.getElementById('weeklyEnd').value=WEND;updateWeekly()}
function parseDate(s){var p=s.split('/');return new Date(parseInt(p[0]),parseInt(p[1])-1,parseInt(p[2]))}
function fmtDate(dt){return dt.getFullYear()+'/'+String(dt.getMonth()+1).padStart(2,'0')+'/'+String(dt.getDate()).padStart(2,'0')}
function updateWeekly(){
var sd=parseDate(document.getElementById('weeklyStart').value);
var ed=parseDate(document.getElementById('weeklyEnd').value);
// Move sd back to Monday
var dow=sd.getDay();var toMon=dow===0?-6:1-dow;
var cur=new Date(sd);cur.setDate(cur.getDate()+toMon);
var weeks=[];
while(cur<=ed){
var ws=new Date(cur),we=new Date(cur);we.setDate(we.getDate()+6);
// Generate week label: N月WN
var m=ws.getMonth()+1;
var firstOfMonth=new Date(ws.getFullYear(),ws.getMonth(),1);
var firstMon=new Date(firstOfMonth);firstMon.setDate(firstMon.getDate()+(firstMon.getDay()===0?-6:1-firstMon.getDay()));
var wkNum=Math.floor((ws-firstMon)/(7*86400000))+1;
var wname=m+'月W'+wkNum;
var rng=(ws.getMonth()+1)+'.'+ws.getDate()+'-'+(we.getMonth()+1)+'.'+we.getDate();
var total=0,days=0;
var d=new Date(ws<sd?sd:ws);var endD=new Date(we>ed?ed:we);
while(d<=endD){
var key=fmtDate(d);
if(PLATFORM_KANBO[key]!==undefined){total+=PLATFORM_KANBO[key];days++}
d.setDate(d.getDate()+1);
}
if(days>0)weeks.push({name:wname,range:rng,total:total,days:days,avg:total/days});
cur.setDate(cur.getDate()+7);
}
var h='';
for(var i=0;i<weeks.length;i++){
var w=weeks[i],chg='';
if(i>0&&weeks[i-1].total>0){
var ch=(w.total-weeks[i-1].total)/weeks[i-1].total*100;
var st=ch>0?'color:#e53e3e;font-weight:bold':(ch<0?'color:#38a169;font-weight:bold':'');
var ar=ch>0?'↑':(ch<0?'↓':'→');
chg='<td style="text-align:right;'+st+'">'+ar+' '+Math.abs(ch).toFixed(2)+'%</td>';
}else{chg='<td style="text-align:right">-</td>'}
h+='<tr><td style="font-weight:600;text-align:left">'+w.name+'</td><td style="text-align:left">'+w.range+'</td><td style="text-align:right">'+Math.round(w.total).toLocaleString()+'</td><td style="text-align:right">'+w.days+'</td><td style="text-align:right">'+Math.round(w.avg).toLocaleString()+'</td>'+chg+'</tr>';
}
document.getElementById('weeklyBody').innerHTML=h;
drawPlatformChart();
}
document.getElementById('searchBox').addEventListener('keyup',function(e){filterAnchors();if(e.key==='Enter')updateTable()});

// ========== Daily Platform Chart ==========
function resetChartRange(){
document.getElementById('chartStart').value=WSRC;
document.getElementById('chartEnd').value=WEND;
drawPlatformChart();
}
function updateChartDropdowns(){
var cs=document.getElementById('chartStart'),ce=document.getElementById('chartEnd');
var cvs=cs.value,cve=ce.value;
cs.innerHTML='';ce.innerHTML='';
PLATFORM_DATES.forEach(function(d){
cs.innerHTML+='<option value="'+d+'"'+(d===cvs?' selected':'')+'>'+d+'</option>';
ce.innerHTML+='<option value="'+d+'"'+(d===cve?' selected':'')+'>'+d+'</option>';
});
}
var _chartRaf=null;
function drawPlatformChart(){
if(_chartRaf){cancelAnimationFrame(_chartRaf);_chartRaf=null}
_chartRaf=requestAnimationFrame(function(){
var canvas=document.getElementById('platformChart');
var tooltip=document.getElementById('chartTooltip');
var container=document.getElementById('chartContainer');
if(!canvas||!container)return;
var rect=container.getBoundingClientRect();
var W=rect.width,H=rect.height;
var dpr=window.devicePixelRatio||1;
canvas.width=W*dpr;canvas.height=H*dpr;
canvas.style.width=W+'px';canvas.style.height=H+'px';
var ctx=canvas.getContext('2d');
ctx.setTransform(dpr,0,0,dpr,0,0);
ctx.clearRect(0,0,W,H);

var sd=document.getElementById('chartStart').value;
var ed=document.getElementById('chartEnd').value;
var dates=[],values=[];
for(var i=0;i<PLATFORM_DATES.length;i++){
var d=PLATFORM_DATES[i];
if(d>=sd&&d<=ed&&PLATFORM_KANBO[d]!==undefined){dates.push(d);values.push(PLATFORM_KANBO[d])}
}
if(dates.length===0){ctx.fillStyle='#999';ctx.font='14px -apple-system,BlinkMacSystemFont,"Microsoft YaHei",sans-serif';ctx.textAlign='center';ctx.fillText('No data in range',W/2,H/2);return}
if(dates.length===1){dates.push(dates[0]);values.push(values[0])}

var pad={top:20,right:24,bottom:44,left:72};
var pw=W-pad.left-pad.right,ph=H-pad.top-pad.bottom;

var minV=Math.min.apply(null,values),maxV=Math.max.apply(null,values);
minV=Math.floor(minV/100000)*100000;
maxV=Math.ceil(maxV/100000)*100000;
if(maxV===minV){maxV+=200000;minV-=200000}
var yRange=maxV-minV;

function xPos(i){return pad.left+(i/(dates.length-1))*pw}
function yPos(v){return pad.top+ph-((v-minV)/yRange)*ph}

var yTicks=5;
ctx.textAlign='right';ctx.textBaseline='middle';
for(var ti=0;ti<=yTicks;ti++){
var yv=minV+(yRange*ti/yTicks);
var y=yPos(yv);
ctx.strokeStyle=ti===0?'#e0e0e0':'#f0f0f0';ctx.lineWidth=1;
ctx.beginPath();ctx.moveTo(pad.left,y);ctx.lineTo(W-pad.right,y);ctx.stroke();
ctx.fillStyle='#888';ctx.font='11px -apple-system,BlinkMacSystemFont,"Microsoft YaHei",sans-serif';
ctx.fillText((yv/10000).toFixed(0)+'万',pad.left-8,y);
}

ctx.textAlign='center';ctx.textBaseline='top';
var xStep=Math.max(1,Math.floor(dates.length/12));
var lastLabelX=-999;
for(var i=0;i<dates.length;i+=xStep){
var parts=dates[i].split('/');
var label=parseInt(parts[1])+'/'+parseInt(parts[2]);
var lx=xPos(i);
if(lx-lastLabelX<40)continue;
lastLabelX=lx;
ctx.fillStyle='#888';ctx.font='10px -apple-system,BlinkMacSystemFont,"Microsoft YaHei",sans-serif';
ctx.fillText(label,lx,pad.top+ph+8);
}
if(dates.length>1){
var lp=dates[dates.length-1].split('/');
var ll=parseInt(lp[1])+'/'+parseInt(lp[2]);
ctx.fillText(ll,xPos(dates.length-1),pad.top+ph+8);
}

var grad=ctx.createLinearGradient(0,pad.top,0,pad.top+ph);
grad.addColorStop(0,'rgba(24,144,255,0.28)');
grad.addColorStop(0.5,'rgba(24,144,255,0.08)');
grad.addColorStop(1,'rgba(24,144,255,0.01)');
ctx.beginPath();
ctx.moveTo(xPos(0),yPos(values[0]));
for(var i=1;i<dates.length;i++){ctx.lineTo(xPos(i),yPos(values[i]))}
ctx.lineTo(xPos(dates.length-1),pad.top+ph);
ctx.lineTo(xPos(0),pad.top+ph);
ctx.closePath();
ctx.fillStyle=grad;ctx.fill();

ctx.beginPath();
ctx.moveTo(xPos(0),yPos(values[0]));
for(var i=1;i<dates.length;i++){ctx.lineTo(xPos(i),yPos(values[i]))}
ctx.strokeStyle='#1890ff';ctx.lineWidth=2.2;ctx.lineJoin='round';ctx.lineCap='round';
ctx.stroke();

ctx.beginPath();ctx.arc(xPos(dates.length-1),yPos(values[values.length-1]),4.5,0,Math.PI*2);
ctx.fillStyle='#1890ff';ctx.fill();
ctx.strokeStyle='#fff';ctx.lineWidth=2;ctx.stroke();

canvas._cd={dates:dates,values:values,pad:pad,pw:pw,ph:ph,minV:minV,yRange:yRange,W:W,H:H};

if(!canvas._hoverSet){
canvas._hoverSet=true;
canvas.addEventListener('mousemove',function(e){
var cd=canvas._cd;if(!cd)return;
var mx=(e.clientX-canvas.getBoundingClientRect().left);
var closest=0,minDist=Infinity;
for(var i=0;i<cd.dates.length;i++){
var dist=Math.abs(cd.pad.left+(i/(cd.dates.length-1))*cd.pw-mx);
if(dist<minDist){minDist=dist;closest=i}
}
if(minDist>30){tooltip.style.display='none';canvas.style.cursor='default';return}
canvas.style.cursor='crosshair';
var cx=cd.pad.left+(closest/(cd.dates.length-1))*cd.pw;
var cy=cd.pad.top+cd.ph-((cd.values[closest]-cd.minV)/cd.yRange)*cd.ph;
var val=Math.round(cd.values[closest]).toLocaleString();
tooltip.textContent=cd.dates[closest]+'  '+val;
tooltip.style.display='block';
var tx=cx+14,ty=cy-36;
if(tx+tooltip.offsetWidth>cd.W-8)tx=cx-tooltip.offsetWidth-14;
if(ty<4)ty=cy+14;
tooltip.style.left=tx+'px';tooltip.style.top=ty+'px';
});
canvas.addEventListener('mouseleave',function(){tooltip.style.display='none';canvas.style.cursor='default'});
}
});
}
// ========== Excel Loading Functions ==========
function checkFiles(){
var af=document.getElementById('anchorFile').files[0];
var pf=document.getElementById('platformFile').files[0];
var btn=document.getElementById('loadBtn');
var st=document.getElementById('loadStatus');
if(af&&pf){btn.disabled=false;st.textContent='已选择: '+af.name+' / '+pf.name;st.className='status ok'}
else if(af||pf){btn.disabled=true;st.textContent='还需选择'+(af?'大盘数据':'主播数据')+'文件';st.className='status'}
else{btn.disabled=true;st.textContent='请选择两个Excel文件';st.className='status'}
}

function normDate1(y,m,d){return y+'/'+parseInt(m)+'/'+parseInt(d)}  // 2026/5/9 (anchor data)
function normDate2(y,m,d){return y+'/'+String(parseInt(m)).padStart(2,'0')+'/'+String(parseInt(d)).padStart(2,'0')}  // 2026/05/09 (platform data)
var NAME_TO_ID={},ID_TO_NAME={},OFFICIAL_ANCHORS=[];

function parseWeeklySheet(sheetData){
// sheetData: array of arrays from SheetJS (raw:false)
if(!sheetData||sheetData.length<2)return{dates:[],anchors:{}};
// Find primary header - first row with 3+ date patterns
var primaryIdx=-1;
for(var i=0;i<Math.min(5,sheetData.length);i++){
var row=sheetData[i];var dc=0;
for(var j=0;j<row.length;j++){var t=String(row[j]).trim();if(/^\\d{4}\\/\\d{1,2}\\/\\d{1,2}$/.test(t)||/^\\d{1,2}\\/\\d{1,2}\\/\\d{2}$/.test(t))dc++}
if(dc>=3){primaryIdx=i;break}
}
if(primaryIdx<0)return{dates:[],anchors:{}};
var header=sheetData[primaryIdx];
var dateMap={};
for(var j=0;j<header.length;j++){
var m=String(header[j]).trim().match(/^(\\d{4})\/(\\d{1,2})\/(\\d{1,2})$/);
if(!m)m=String(header[j]).trim().match(/^(\\d{1,2})\/(\\d{1,2})\/(\\d{2})$/);
if(m){var y=m[1].length===4?m[1]:'20'+m[3],mo=m[1].length===4?m[2]:m[1],d2=m[1].length===4?m[3]:m[2];dateMap[j]=normDate1(y,mo,d2)}
}
var dates=[];
var ds={};for(var k in dateMap){var d=dateMap[k];if(!ds[d]){ds[d]=true;dates.push(d)}}
dates.sort();

// Find secondary header
var secIdx=-1,secDateMap={};
for(var i=primaryIdx+1;i<sheetData.length;i++){
var row=sheetData[i];
if(row.length>0&&String(row[0]).trim()==='抖音id 前端展示抖音号'){
for(var j=0;j<row.length;j++){
var m=String(row[j]).trim().match(/^(\\d{4})\/(\\d{1,2})\/(\\d{1,2})$/);
if(!m)m=String(row[j]).trim().match(/^(\\d{1,2})\/(\\d{1,2})\/(\\d{2})$/);
if(m){var y2=m[1].length===4?m[1]:'20'+m[3],mo2=m[1].length===4?m[2]:m[1],d3=m[1].length===4?m[3]:m[2];var dt=normDate1(y2,mo2,d3);secDateMap[j]=dt;if(!ds[dt]){ds[dt]=true;dates.push(dt)}}
}
secIdx=i;dates.sort();break;
}
}

var anchorData={},seenInMain={};

function isNumLike(s){if(!s||!String(s).trim())return false;var n=String(s).trim().replace(/,/g,'').replace(/，/g,'');return!isNaN(parseFloat(n))&&isFinite(n)}

// PASS 1: Main table
for(var ri=primaryIdx+1;ri<sheetData.length;ri++){
if(secIdx>=0&&ri>=secIdx)break;
var row=sheetData[ri];if(row.length<2)continue;
var rawName=String(row[0]).trim();
var secCol=row.length>1?String(row[1]).trim():'';
if(!rawName||rawName==='主播昵称'||rawName==='抖音id 前端展示抖音号'||rawName==='名称'||rawName==='抖音id')continue;
var isMain=false,displayName=rawName;
if(NAME_TO_ID[rawName]){isMain=true}
else if(ID_TO_NAME[rawName]){displayName=ID_TO_NAME[rawName];isMain=!(isNumLike(secCol)&&secCol)}
else if(ID_TO_NAME[secCol]){isMain=true}
else if(NAME_TO_ID[secCol]){displayName=secCol;isMain=true}
if(isMain){
seenInMain[displayName]=true;
var vals={};
for(var ci in dateMap){if(ci<row.length&&String(row[ci]).trim())vals[dateMap[ci]]=String(row[ci]).trim()}
if(!anchorData[displayName])anchorData[displayName]={};
for(var k in vals)anchorData[displayName][k]=vals[k];
}else{
if(!seenInMain[displayName]){
var vals2={};
for(var ci2 in dateMap){var sc=parseInt(ci2)-1;if(sc>=0&&sc<row.length&&String(row[sc]).trim())vals2[dateMap[ci2]]=String(row[sc]).trim()}
if(!anchorData[displayName])anchorData[displayName]={};
for(var k2 in vals2)anchorData[displayName][k2]=vals2[k2];
}
}
}

// PASS 2: Secondary table
if(secIdx>=0){
for(var ri2=secIdx+1;ri2<sheetData.length;ri2++){
var row2=sheetData[ri2];if(row2.length<2)continue;
var rawName2=String(row2[0]).trim();
if(!rawName2||rawName2==='抖音id 前端展示抖音号'||rawName2==='主播昵称')continue;
var dn2=ID_TO_NAME[rawName2]||rawName2;
if(seenInMain[dn2])continue;
var vals3={};
for(var ci3 in secDateMap){if(ci3<row2.length&&String(row2[ci3]).trim())vals3[secDateMap[ci3]]=String(row2[ci3]).trim()}
if(!anchorData[dn2])anchorData[dn2]={};
for(var k3 in vals3)anchorData[dn2][k3]=vals3[k3];
}
}
return{dates:dates,anchors:anchorData};
}

function loadAnchorExcel(wb){
console.log('Anchor sheets:',Object.keys(wb.Sheets).join(', '));
// Parse 主播名单
var anchorSheet=wb.Sheets['主播名单'];
if(!anchorSheet)return alert('找不到工作表: 主播名单');
var anchorRows=XLSX.utils.sheet_to_json(anchorSheet,{header:1,raw:false});
NAME_TO_ID={};ID_TO_NAME={};OFFICIAL_ANCHORS=[];
for(var i=1;i<anchorRows.length;i++){
var r=anchorRows[i];if(r.length<2)continue;
var name=String(r[0]).trim(),uid=String(r[1]).trim();
if(name&&uid){NAME_TO_ID[name]=uid;ID_TO_NAME[uid]=name;ID_TO_NAME[uid.toLowerCase()]=name;OFFICIAL_ANCHORS.push(name)}
}
// Parse metric sheets
var months=['4月','5月'];
var metrics=[['ACU','ACU_DATA'],['贡献看播','KANBO_DATA'],['开播时长','DURATION_DATA'],['日PCU','PCU_DATA']];
var merged={};
for(var mi=0;mi<metrics.length;mi++){
merged[metrics[mi][1]]={};
for(var moi=0;moi<months.length;moi++){
var sn=months[moi]+metrics[mi][0];
var sheet=wb.Sheets[sn];
if(!sheet){console.warn('Sheet not found: '+sn);continue}
var rows=XLSX.utils.sheet_to_json(sheet,{header:1,raw:false});
var parsed=parseWeeklySheet(rows);
var ad=parsed.anchors;
for(var a in ad){if(!merged[metrics[mi][1]][a])merged[metrics[mi][1]][a]={};for(var d in ad[a])merged[metrics[mi][1]][a][d]=ad[a][d]}
}
}
ACU_DATA=merged['ACU_DATA'];
KANBO_DATA=merged['KANBO_DATA'];
DURATION_DATA=merged['DURATION_DATA'];
PCU_DATA=merged['PCU_DATA'];
// Build ALL_DATES
var allDs={};
[ACU_DATA,KANBO_DATA,DURATION_DATA,PCU_DATA].forEach(function(dd){for(var a in dd)for(var d in dd[a])allDs[d]=true});
ALL_DATES=Object.keys(allDs).sort();
// Build anchor lists
var allDataAnchors={};
[ACU_DATA,KANBO_DATA,DURATION_DATA,PCU_DATA].forEach(function(dd){for(var a in dd)allDataAnchors[a]=true});
delete allDataAnchors['抖音id 前端展示抖音号'];
delete allDataAnchors['主播昵称'];
var pref=['小杰','战神特','梦求真','鸽哥','温存','仙人浩','老雷','琦琦','阿帅','刘杨杨','染花香','王小安','鸡神吆'];
MAIN_ANCHORS=pref.filter(function(a){return allDataAnchors[a]});
var maSet={};MAIN_ANCHORS.forEach(function(a){maSet[a]=true});
var otherAnchors=OFFICIAL_ANCHORS.filter(function(a){return !maSet[a]&&allDataAnchors[a]&&String(a).trim()}).sort();
// Update global OFFICIAL_ANCHORS ref
OFFICIAL_ANCHORS=OFFICIAL_ANCHORS.filter(function(a){return allDataAnchors[a]});
// Store other for rebuild
window._otherAnchors=otherAnchors;
rebuildUI();
}

function loadPlatformExcel(wb){
// Debug
console.log('Platform sheets:',Object.keys(wb.Sheets).join(', '));
// Try exact match first, then fuzzy
var sheet=wb.Sheets['抖音大盘情况'];
if(!sheet){
var names=Object.keys(wb.Sheets);
for(var ni=0;ni<names.length;ni++){if(names[ni].indexOf('抖音大盘')>=0||names[ni].indexOf('大盘情况')>=0){sheet=wb.Sheets[names[ni]];console.log('Fuzzy match:',names[ni]);break}}
}
if(!sheet)return alert('找不到工作表: 抖音大盘情况\\n可用: '+Object.keys(wb.Sheets).join(', '));
var rows=XLSX.utils.sheet_to_json(sheet,{header:1,raw:false});
console.log('Platform rows:',rows.length,'header cols:',rows[0]?rows[0].length:0);
// Find column with 大盘主播贡献看播人数
var header=rows[0];
var valCol=-1;
for(var j=0;j<header.length;j++){
var h=String(header[j]||'');
if(h.indexOf('大盘主播贡献看播人数')>=0||h.indexOf('贡献看播人数')>=0){valCol=j;break}
}
if(valCol<0){alert('找不到列: 大盘主播贡献看播人数\\n表头: '+JSON.stringify(header).substring(0,200));return}
PLATFORM_KANBO={};
for(var i=1;i<rows.length;i++){
var r=rows[i];if(r.length<=valCol)continue;
var ds=String(r[0]).trim();
var vs=String(r[valCol]).trim();
if(!ds||!vs)continue;
var m=ds.match(/^(\\d{4})\/(\\d{1,2})\/(\\d{1,2})$/);
if(!m)m=ds.match(/^(\\d{1,2})\/(\\d{1,2})\/(\\d{2})$/);
if(m){
var y,mo,d2;
if(m[1].length===4){y=m[1];mo=m[2];d2=m[3]}
else{y='20'+m[3];mo=m[1];d2=m[2]}
var key=normDate2(y,mo,d2);
var v=parseFloat(vs.replace(/,/g,''));
if(!isNaN(v))PLATFORM_KANBO[key]=v;
}
}
PLATFORM_DATES=Object.keys(PLATFORM_KANBO).sort();
console.log('PLATFORM_KANBO entries:',PLATFORM_DATES.length,'first:',PLATFORM_DATES[0],'last:',PLATFORM_DATES[PLATFORM_DATES.length-1]);
// Set default weekly range
if(PLATFORM_DATES.length>0){
WSRC=PLATFORM_DATES[0];WEND=PLATFORM_DATES[PLATFORM_DATES.length-1];
// Try to find 3/30 and 5/17
for(var di=0;di<PLATFORM_DATES.length;di++){
if(PLATFORM_DATES[di].indexOf('2026/03/30')>=0)WSRC=PLATFORM_DATES[di];
if(PLATFORM_DATES[di].indexOf('2026/05/17')>=0)WEND=PLATFORM_DATES[di];
}
}
rebuildUI();
}

function loadExcelFiles(){
if(typeof XLSX==='undefined'){alert('XLSX库加载失败，请检查网络连接。可尝试刷新页面。');return}
var af=document.getElementById('anchorFile').files[0];
var pf=document.getElementById('platformFile').files[0];
if(!af||!pf){alert('请先选择两个Excel文件');return}
var st=document.getElementById('loadStatus');st.textContent='正在读取...';st.className='status';
var loaded=0,hasErr=false;
function checkDone(){
loaded++;
if(loaded>=2){
if(!hasErr){st.textContent='数据加载完成';st.className='status ok'}
setTimeout(function(){if(!hasErr){st.textContent='数据加载完成';st.className='status ok'}},2000);
}
}
function loadFile(file,type){
var reader=new FileReader();
reader.onload=function(e){
try{
var wb=XLSX.read(new Uint8Array(e.target.result),{type:'array'});
if(type==='anchor')loadAnchorExcel(wb);
else loadPlatformExcel(wb);
checkDone();
}catch(err){hasErr=true;alert(type==='anchor'?'主播':'大盘'+'数据解析失败: '+err.message);checkDone();st.textContent='解析失败';st.className='status'}
};
reader.onerror=function(){hasErr=true;alert('文件读取失败: '+file.name);checkDone();st.textContent='读取失败';st.className='status'};
reader.readAsArrayBuffer(file);
}
loadFile(af,'anchor');
loadFile(pf,'platform');
}

function rebuildUI(){
console.log('rebuildUI called. PLATFORM_DATES:',PLATFORM_DATES.length,'WSRC:',WSRC,'WEND:',WEND);
// Rebuild DM
DM={acu:ACU_DATA,pcu:PCU_DATA,kanbo:KANBO_DATA,duration:DURATION_DATA};
// Rebuild anchor tags
var otherAnchors=window._otherAnchors||[];
var tagsHtml='';
MAIN_ANCHORS.forEach(function(a){tagsHtml+='<span class="anchor-tag main selected" data-anchor="'+a+'" onclick="toggle(this)">'+a+'</span>'});
otherAnchors.forEach(function(a){tagsHtml+='<span class="anchor-tag" data-anchor="'+a+'" onclick="toggle(this)">'+a+'</span>'});
document.getElementById('anchorTags').innerHTML=tagsHtml;
// Rebuild date dropdowns
var d1=document.getElementById('date1'),d2=document.getElementById('date2');
var d1v=d1.value,d2v=d2.value;
d1.innerHTML='';d2.innerHTML='';
ALL_DATES.forEach(function(d){
d1.innerHTML+='<option value="'+d+'"'+(d===d1v?' selected':'')+'>'+d+'</option>';
d2.innerHTML+='<option value="'+d+'"'+(d===d2v?' selected':'')+'>'+d+'</option>';
});
// Rebuild weekly date dropdowns (use WSRC/WEND globals to set selected)
var ws=document.getElementById('weeklyStart'),we=document.getElementById('weeklyEnd');
ws.innerHTML='';we.innerHTML='';
PLATFORM_DATES.forEach(function(d){
ws.innerHTML+='<option value="'+d+'"'+(d===WSRC?' selected':'')+'>'+d+'</option>';
we.innerHTML+='<option value="'+d+'"'+(d===WEND?' selected':'')+'>'+d+'</option>';
});
// Update header range
var hd=ALL_DATES.length>0?ALL_DATES[0]:'?',ht=ALL_DATES.length>0?ALL_DATES[ALL_DATES.length-1]:'?';
document.querySelector('.header .sub').textContent='数据范围：'+hd+' - '+ht+' | 抖音三端直播间 | 主播：'+OFFICIAL_ANCHORS.length+'位';
updateTable();updateWeekly();
updateChartDropdowns();drawPlatformChart();
}

function resetData(){
ACU_DATA=JSON.parse(JSON.stringify(INIT_ACU_DATA));
KANBO_DATA=JSON.parse(JSON.stringify(INIT_KANBO_DATA));
DURATION_DATA=JSON.parse(JSON.stringify(INIT_DURATION_DATA));
PCU_DATA=JSON.parse(JSON.stringify(INIT_PCU_DATA));
ALL_DATES=[...INIT_ALL_DATES];
MAIN_ANCHORS=[...INIT_MAIN_ANCHORS];
PLATFORM_KANBO=JSON.parse(JSON.stringify(INIT_PLATFORM_KANBO));
PLATFORM_DATES=[...INIT_PLATFORM_DATES];
WSRC=INIT_WSRC;WEND=INIT_WEND;
window._otherAnchors=[...INIT_OTHER_ANCHORS];
OFFICIAL_ANCHORS=[...INIT_OFFICIAL_ANCHORS];
document.getElementById('loadStatus').textContent='请选择两个Excel文件';document.getElementById('loadStatus').className='status';
document.getElementById('anchorFile').value='';document.getElementById('platformFile').value='';
document.getElementById('loadBtn').disabled=true;
rebuildUI();
}

// Initialize other anchors ref
window._otherAnchors=' + json.dumps(other_anchors, ensure_ascii=False) + ';

updateTable();
updateWeekly();
drawPlatformChart();
</script>
</body>
</html>'''

output_path = r'C:\Users\22754\Desktop\数据看板\暗区突围直播数据看板.html'
with open(output_path, 'w', encoding='utf-8') as f:
    f.write(html)

print(f"\nSaved: {output_path}")
print(f"Size: {len(html):,} chars")
print("Done!")
