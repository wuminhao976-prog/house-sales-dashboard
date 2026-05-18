"""
美澳区销售看板数据刷新脚本
每次运行时从最新的 CSV 文件重新生成 dashboard_data.json 并注入 HTML
数据目录: D:/常用软件/下载/
"""
import pandas as pd
import numpy as np
import json
import os
from datetime import datetime

# ============ 路径配置 ============
# 自动检测运行环境（Windows 原生 vs Cowork Linux VM）
_WIN_DATA = r"D:/常用软件/下载"
_WIN_KB = r"C:/Users/wmh/AppData/Local/Packages/Claude_pzs8sxrjxfjjc/LocalCache/Roaming/Claude/knowledge"
if os.path.isdir(_WIN_DATA):
    DATA_DIR = _WIN_DATA
    KB_DIR = _WIN_KB
else:
    # Cowork Linux VM 路径映射
    import glob as _glob
    _candidates = _glob.glob("/sessions/*/mnt/下载")
    DATA_DIR = _candidates[0] if _candidates else _WIN_DATA
    _kb_candidates = _glob.glob("/sessions/*/mnt/knowledge")
    KB_DIR = _kb_candidates[0] if _kb_candidates else _WIN_KB
ROSTER_FILE = os.path.join(DATA_DIR, "海外销售员工架构表.xlsx")

SALES_FILE = os.path.join(DATA_DIR, "益智海外用户销售明细_末次渠道 (1).csv")
SALARY_DIR = os.path.join(DATA_DIR, "薪酬数据全集")
CALL_DIR = os.path.join(DATA_DIR, "通时通次数据")

RECENT_MONTHS = ['2026-02', '2026-03', '2026-04']  # 更新时修改这里

# ============ 工具函数 ============
def clean_number(x):
    if pd.isna(x): return None
    s = str(x).strip().replace(',', '').replace(' ', '')
    if s in ['-', '']: return None
    try: return float(s)
    except: return None

def clean_percent(x):
    if pd.isna(x): return None
    s = str(x).strip().replace(' ', '')
    if s in ['-', '']: return None
    if '%' in s:
        try: return float(s.replace('%', '')) / 100
        except: return None
    try: return float(s)
    except: return None

def norm_channel(c):
    if pd.isna(c): return '其他'
    c = str(c)
    if '投放' in c: return '投放'
    if '转介绍' in c: return '转介绍'
    if '商务' in c: return '商务'
    if '拓科' in c: return '拓科'
    return '其他'

# ============ 1. 读取花名册 ============
print("读取花名册...")
roster = pd.read_excel(ROSTER_FILE, skiprows=5, header=None,
    names=['大区','团队','小组','姓名','工号','豌豆老师ID','入职日期','离职时间','是否在职','月在职天数','折算在职人数','职级1','职级2'])
roster['工号'] = roster['工号'].astype(str).str.strip()
roster['入职日期'] = pd.to_datetime(roster['入职日期'], errors='coerce')

active_cc = roster[(roster['是否在职']=='是') & (roster['职级2']=='CC') & (roster['团队']=='美澳益智销售区')].copy()
active_cc['在职天数'] = (pd.Timestamp('today') - active_cc['入职日期']).dt.days
cc_ids = active_cc['工号'].tolist()

# 豌豆老师ID → 工号映射
id_map_df = roster[roster['豌豆老师ID'].notna() & roster['工号'].notna()].copy()
id_map_df['豌豆老师ID_str'] = id_map_df['豌豆老师ID'].apply(lambda x: str(int(float(x))) if pd.notna(x) else '')
id_map = dict(zip(id_map_df['豌豆老师ID_str'], id_map_df['工号'].astype(str)))

# 姓名 → 工号映射
name_map = dict(zip(roster['姓名'].astype(str).str.strip(), roster['工号'].astype(str)))

print(f"  美澳在职CC: {len(active_cc)} 人")

# ============ 2. 读取销售明细 ============
print("读取销售明细...")
dist_chunks, deal_chunks = [], []
for chunk in pd.read_csv(SALES_FILE,
    usecols=['首发CC工号剔除总监','首发CC剔除总监分配时间','渠道一级分类',
             '成交cc','首签时间','首签金额','首次体验课约课时间','首次体验课出席时间'],
    chunksize=50000, low_memory=False):

    chunk['dt'] = pd.to_datetime(chunk['首发CC剔除总监分配时间'], errors='coerce')
    chunk = chunk[chunk['dt'].notna()].copy()
    chunk['cc_id'] = chunk['首发CC工号剔除总监'].astype(str)
    chunk['month'] = chunk['dt'].dt.to_period('M').astype(str)
    chunk['渠道'] = chunk['渠道一级分类'].apply(norm_channel)
    chunk['has_book'] = chunk['首次体验课约课时间'].notna().astype(int)
    chunk['has_attend'] = chunk['首次体验课出席时间'].notna().astype(int)

    dist_chunks.append(chunk.groupby(['cc_id','month','渠道']).agg(
        分发数=('cc_id','count'), 约课数=('has_book','sum'), 到课数=('has_attend','sum')
    ).reset_index())

    deals = chunk[chunk['成交cc'].notna() & chunk['首签时间'].notna()].copy()
    if len(deals):
        deals['sign_time'] = pd.to_datetime(deals['首签时间'], errors='coerce')
        deals = deals[deals['sign_time'].notna()]
        deals['sign_month'] = deals['sign_time'].dt.to_period('M').astype(str)
        deals['deal_cc'] = deals['成交cc'].apply(lambda x: str(int(float(x)))).map(id_map)
        deals = deals[deals['deal_cc'].notna()]
        deals['sign_amount'] = pd.to_numeric(deals['首签金额'], errors='coerce').fillna(0)
        deal_chunks.append(deals.groupby(['deal_cc','sign_month','渠道']).agg(
            成交单量=('deal_cc','count'), GMV=('sign_amount','sum')
        ).reset_index().rename(columns={'deal_cc':'cc_id','sign_month':'month'}))

dist = pd.concat(dist_chunks).groupby(['cc_id','month','渠道']).sum().reset_index()
deal = pd.concat(deal_chunks).groupby(['cc_id','month','渠道']).sum().reset_index()

# 合并分发+成交
metrics_all = dist.merge(deal, on=['cc_id','month','渠道'], how='left')
metrics_all[['成交单量','GMV']] = metrics_all[['成交单量','GMV']].fillna(0)
metrics_all['转化率'] = (metrics_all['成交单量'] / metrics_all['分发数']).round(3)

# 整体指标（不分渠道）
metrics = metrics_all.groupby(['cc_id','month']).agg(
    分发数=('分发数','sum'), 约课数=('约课数','sum'), 到课数=('到课数','sum'),
    成交单量=('成交单量','sum'), GMV=('GMV','sum')
).reset_index()
metrics['分发约课率'] = (metrics['约课数'] / metrics['分发数']).round(3)
metrics['分发转化率'] = (metrics['成交单量'] / metrics['分发数']).round(3)
metrics['到课转化率'] = np.where(metrics['到课数']>0, (metrics['成交单量']/metrics['到课数']).round(3), 0)

print(f"  销售明细处理完成: {len(metrics)} 行")

# ============ 3. 读取薪酬 ============
print("读取薪酬数据...")
import glob, re
salary_files = sorted(glob.glob(os.path.join(SALARY_DIR, '副本*.csv')))
salary_chunks = []
for f in salary_files:
    match = re.search(r'(\d{4})年(\d+)月', f)
    if not match: continue
    year, month = match.groups()
    df = pd.read_csv(f, encoding='utf-8-sig', low_memory=False)
    df.columns = df.columns.str.strip()
    df['月份'] = f"{year}-{int(month):02d}"
    for col in ['确认底薪','浮动月薪','总收入','个人提成','退费扣款','质检扣款',
                '本月总业绩','本月加权总单量','应出勤天数','实出勤天数']:
        if col in df.columns: df[col] = df[col].apply(clean_number)
    for col in ['个人业绩达标率','个人加权单量达标率','专员产能达标率']:
        if col in df.columns: df[col] = df[col].apply(clean_percent)
    salary_chunks.append(df)

salary = pd.concat(salary_chunks, ignore_index=True)
salary['总薪资'] = salary['确认底薪'].fillna(0) + salary['浮动月薪'].fillna(0) + salary['总收入'].fillna(0)
salary['出勤率'] = salary['实出勤天数'] / salary['应出勤天数']
salary['工号'] = salary['工号'].astype(str).str.strip()
print(f"  薪酬数据: {len(salary)} 行")

# ============ 4. 读取通时通次 ============
print("读取通时通次...")
call_files = sorted(glob.glob(os.path.join(CALL_DIR, '益智CC通时通次*.xlsx')))
call_chunks = []
for f in call_files:
    match = re.search(r'(\d+)年(\d+)月', f)
    if not match: continue
    year, month = match.groups()
    year = int(year) + 2000 if int(year) < 100 else int(year)
    month_str = f"{year}-{int(month):02d}"
    df = pd.read_excel(f, header=None, skiprows=4)
    df.columns = ['序号','小组','CC','拨打次数','接通时长_分','生均拨打次数','日均拨打次数','日均接通时长_分'] + [f'col_{i}' for i in range(8, len(df.columns))]
    df = df[df['CC'].notna() & (df['CC'] != '汇总')].copy()
    df['月份'] = month_str
    for col in ['拨打次数','接通时长_分']:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    call_chunks.append(df[['月份','CC','拨打次数','接通时长_分']])

call = pd.concat(call_chunks, ignore_index=True)
call['cc_id'] = call['CC'].astype(str).str.strip().map(name_map)
call = call[call['cc_id'].notna()]
print(f"  通时通次: {len(call)} 行")

# ============ 5. 生成每个CC的数据 ============
print("生成CC数据...")

def get_cc_data(cc_id, cc_name, 在职天数):
    r = {'cc_id': cc_id, 'name': cc_name}

    # 最近3月业绩
    m = metrics[(metrics['cc_id']==cc_id) & (metrics['month'].isin(RECENT_MONTHS))].sort_values('month')
    if len(m):
        latest = m.iloc[-1]
        r.update({
            'latest_month': latest['month'],
            '分发数': int(latest['分发数']), '约课数': int(latest['约课数']),
            '到课数': int(latest['到课数']), '成交单量': int(latest['成交单量']),
            'GMV': int(latest['GMV']),
            '分发约课率': round(float(latest['分发约课率']),3),
            '分发转化率': round(float(latest['分发转化率']),3),
            '约课率': round(float(latest['约课数']/latest['分发数']) if latest['分发数']>0 else 0,3),
            '到课率': round(float(latest['到课数']/latest['约课数']) if latest['约课数']>0 else 0,3),
            '到课转化率': round(float(latest['到课转化率']),3),
            'GMV_trend': [int(x) for x in m['GMV'].tolist()],
            'months_trend': m['month'].tolist(),
        })
    else:
        for k in ['分发数','约课数','到课数','成交单量','GMV','分发约课率','分发转化率','约课率','到课率','到课转化率']:
            r[k] = 0
        r['GMV_trend'] = []; r['months_trend'] = []

    # 行为（T+N 从 metrics_all 里取）
    e = metrics_all[(metrics_all['cc_id']==cc_id) & (metrics_all['month'].isin(RECENT_MONTHS))]
    if len(e):
        latest_e = e.sort_values('month').iloc[-1]
        r['流转次数'] = 0  # 需要额外字段，暂用0
        r['T3转化率'] = 0
        r['T7转化率'] = 0
    else:
        r['流转次数'] = 0; r['T3转化率'] = 0; r['T7转化率'] = 0

    # 薪酬
    s = salary[(salary['工号']==cc_id) & (salary['月份'].isin(RECENT_MONTHS))].sort_values('月份')
    if len(s):
        ls = s.iloc[-1]
        r.update({
            '总薪资': int(ls['总薪资']) if pd.notna(ls['总薪资']) else 0,
            '个人提成': int(ls['个人提成']) if pd.notna(ls['个人提成']) else 0,
            '退费扣款': int(ls['退费扣款']) if pd.notna(ls['退费扣款']) else 0,
            '单量达标率': round(float(ls['个人加权单量达标率']) if pd.notna(ls['个人加权单量达标率']) else 0,3),
            '业绩达标率': round(float(ls['个人业绩达标率']) if pd.notna(ls['个人业绩达标率']) else 0,3),
            '出勤率': round(float(ls['出勤率']) if pd.notna(ls['出勤率']) else 1,3),
            '实出勤天数': int(ls['实出勤天数']) if pd.notna(ls['实出勤天数']) else 0,
            '应出勤天数': int(ls['应出勤天数']) if pd.notna(ls['应出勤天数']) else 0,
            '薪资_trend': [int(x) for x in s['总薪资'].fillna(0).tolist()],
        })
    else:
        for k in ['总薪资','个人提成','退费扣款','实出勤天数','应出勤天数']:
            r[k] = 0
        r['单量达标率'] = 0; r['业绩达标率'] = 0; r['出勤率'] = 1; r['薪资_trend'] = []

    # 通时通次
    c = call[(call['cc_id']==cc_id) & (call['月份'].isin(RECENT_MONTHS))].sort_values('月份')
    if len(c):
        lc = c.iloc[-1]
        r['拨打次数'] = int(lc['拨打次数'])
        r['接通时长_分'] = int(lc['接通时长_分'])
        r['平均每通_秒'] = round(float(lc['接通时长_分']*60/lc['拨打次数']) if lc['拨打次数']>0 else 0,1)
    else:
        r['拨打次数'] = 0; r['接通时长_分'] = 0; r['平均每通_秒'] = 0

    # 分渠道数据
    ch_data = {}
    for ch in ['投放','转介绍','商务','拓科','其他']:
        ch_rows = metrics_all[(metrics_all['cc_id']==cc_id) & (metrics_all['渠道']==ch) & (metrics_all['month'].isin(RECENT_MONTHS))]
        if len(ch_rows):
            agg = ch_rows.agg({'分发数':'sum','约课数':'sum','到课数':'sum','成交单量':'sum','GMV':'sum'})
            ch_data[ch] = {
                '分发数': int(agg['分发数']), '约课数': int(agg['约课数']),
                '到课数': int(agg['到课数']), '成交单量': int(agg['成交单量']),
                'GMV': int(agg['GMV']),
                '转化率': round(float(agg['成交单量']/agg['分发数']) if agg['分发数']>0 else 0,3)
            }
    r['渠道数据'] = ch_data

    # 在职信息
    r['在职天数'] = int(在职天数) if pd.notna(在职天数) else 0
    r['群组'] = '新人' if r['在职天数'] < 60 else '老人'

    # 风险评分
    score = 0
    if r['群组'] == '老人':
        if r['单量达标率'] < 0.70: score += 1
        if r['总薪资'] < 12000: score += 1
        if r['流转次数'] > 2.5: score += 1
        if r['成交单量'] < 20: score += 1
        if r['个人提成'] < 8000: score += 1
    else:
        if r['成交单量'] == 0: score += 1
        if r['流转次数'] > 3: score += 1
        if r['分发数'] < 40 and r['约课率'] < 0.50: score += 1
        if r['单量达标率'] < 0.50: score += 1

    r['风险评分'] = score
    if score >= 4: r['风险等级'] = '极高'; r['风险颜色'] = '#ef4444'
    elif score >= 3: r['风险等级'] = '中高'; r['风险颜色'] = '#f97316'
    elif score >= 2: r['风险等级'] = '关注'; r['风险颜色'] = '#eab308'
    else: r['风险等级'] = '正常'; r['风险颜色'] = '#22c55e'

    return r

all_cc_data = []
for _, row in active_cc.iterrows():
    data = get_cc_data(row['工号'], row['姓名'], row['在职天数'])
    all_cc_data.append(data)

# 团队汇总
active_data = [d for d in all_cc_data if d['GMV'] > 0 or d['总薪资'] > 0]
team_summary = {
    'total': len(all_cc_data),
    'high_risk': sum(1 for d in all_cc_data if d['风险评分'] >= 3),
    'avg_gmv': int(np.mean([d['GMV'] for d in active_data])) if active_data else 0,
    'avg_达标率': round(np.mean([d['单量达标率'] for d in active_data if d['单量达标率']>0]), 3) if active_data else 0,
    'avg_出勤率': round(np.mean([d['出勤率'] for d in active_data if d['出勤率']>0]), 3) if active_data else 0,
    'status_dist': {
        '正常': sum(1 for d in all_cc_data if d['风险等级']=='正常'),
        '关注': sum(1 for d in all_cc_data if d['风险等级']=='关注'),
        '中高': sum(1 for d in all_cc_data if d['风险等级']=='中高'),
        '极高': sum(1 for d in all_cc_data if d['风险等级']=='极高'),
    },
    'last_update': datetime.now().strftime('%Y-%m-%d %H:%M')
}

output = {'team': team_summary, 'cc_list': all_cc_data}

# ============ 6. 注入 HTML ============
print("注入 HTML...")
data_json = json.dumps(output, ensure_ascii=False)
html_path = os.path.join(KB_DIR, 'sales_dashboard.html')

with open(html_path, 'r', encoding='utf-8') as f:
    html = f.read()

# 替换数据（找到 const DATA = ... 这一行）
import re
html = re.sub(r'const DATA = \{.*?\};', f'const DATA = {data_json};', html, flags=re.DOTALL)

with open(html_path, 'w', encoding='utf-8') as f:
    f.write(html)

print(f"✅ 看板已更新: {team_summary['last_update']}")
print(f"   在职CC: {team_summary['total']} | 高危: {team_summary['high_risk']}")
= \{.*?\};', f'const DATA = {data_json};', html, flags=re.DOTALL)

with open(html_path, 'w', encoding='utf-8') as f:
    f.write(html)

print(f"✅ 看板已更新: {team_summary['last_update']}")
print(f"   在职CC: {team_summary['total']} | 高危: {team_summary['high_risk']}")
