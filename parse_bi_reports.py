"""
parse_bi_reports.py - 解析BI报表生成标准JSON
"""

import pandas as pd
import json
import os
from datetime import datetime, date
from pathlib import Path

# ============================================================
# 配置
# ============================================================
RAW_DIR = Path(__file__).parent / 'raw' / '2026-05'
OUTPUT_PATH = Path(__file__).parent / 'data' / '2026-05.json'

REPORTS = {
    'progress': '思维销售业绩进度播报.xlsx',
    'team_channel': '益智海外团队渠道业绩达成 (2).xlsx',
    'personal': '益智海外销售个人业绩达成.xlsx',
    'roster': '海外销售员工架构表 (1).xlsx',
}

# 一级渠道列表(BI报表中的实际细分渠道,作为第一级)
# - 投放父级(投放=主投+辅投)需跳过,只保留子级
# - 商务无父级,4个子类各自独立
# - 转介绍 和 转介绍联投 各为独立一级渠道
# - 拓科导流、其他 单独存在
FIRST_LEVEL_CHANNELS = [
    '投放-主投', '投放-辅投',
    '海外商务', '海外港澳商务', '海外台湾商务', '海外Local商务',
    '转介绍', '转介绍联投',
    '拓科导流',
    '其他',
]

# BI块名 → 标准渠道名 (跳过父级"投放")
CHANNEL_MAP = {ch: ch for ch in FIRST_LEVEL_CHANNELS}
# 注意: BI报表里的"投放"块是父级(=主投+辅投),会自动被跳过(不在CHANNEL_MAP里)

# 美澳区组
US_AU_GROUPS = ['CC01组', 'CC11组', 'CC16组']
GROUP_TL_MAP = {"CC01组": "赵帅/时晗", "CC11组": "刘小琴", "CC16组": "李云凡"}

DEFAULT_THRESHOLDS = {ch: {"约课率":{"p50":0.5,"p75":0.6},"到课率":{"p50":0.8,"p75":0.85},"到课转化率":{"p50":0.3,"p75":0.4},"滚转":{"p50":0.15,"p75":0.2}} for ch in FIRST_LEVEL_CHANNELS}
# 注意:阈值需要后续基于历史数据重新计算,目前用占位值


def parse_team_channel_targets():
    """从团队渠道业绩达成报表提取每个渠道的目标值
    注意:此报表里渠道名在col2(不是col1), 汇总在col3
    """
    df = pd.read_excel(RAW_DIR / REPORTS['team_channel'], sheet_name='Sheet1', header=None)
    n = len(df)
    targets = {}
    blocks = []
    for i in range(20, n):
        col2 = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else None
        # 团队报表用"拓科",映射为"拓科导流"
        if col2 == '拓科':
            col2 = '拓科导流'
        if col2 in CHANNEL_MAP:
            blocks.append((col2, i))
    for ch_name, start in blocks:
        for i in range(start, min(start+15, n)):
            col3 = df.iloc[i, 3] if pd.notna(df.iloc[i, 3]) else None
            if col3 == '汇总':
                t = {
                    '分发约课率_目标': float(df.iloc[i, 14]) if pd.notna(df.iloc[i, 14]) else 0,
                    '约课到课率_目标': float(df.iloc[i, 17]) if pd.notna(df.iloc[i, 17]) else 0,
                    '到课转化率_目标': float(df.iloc[i, 21]) if pd.notna(df.iloc[i, 21]) else 0,
                    '滚转_目标': float(df.iloc[i, 24]) if pd.notna(df.iloc[i, 24]) else 0,
                    'ASP_目标': float(df.iloc[i, 33]) if pd.notna(df.iloc[i, 33]) else 0,
                }
                targets[ch_name] = t
                break
    return targets


def detect_blocks(df):
    """识别报表的分块结构,返回 {block_name: (header_row, data_start, data_end)}"""
    blocks = {}
    n_rows = len(df)
    i = 0
    current_block = None
    block_start = None

    while i < n_rows:
        row = df.iloc[i]
        first_col = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ''

        # 渠道分块标题(单独一行,只有第一列有值)
        if first_col in CHANNEL_MAP:
            non_null = row.dropna().tolist()
            if len(non_null) == 1:
                # 是渠道块标题
                if current_block:
                    blocks[current_block] = (blocks[current_block][0], blocks[current_block][1], i)
                current_block = first_col
                # 下一行可能是标题,再下一行是数据
                if i+1 < n_rows and '小组' in str(df.iloc[i+1, 1] if pd.notna(df.iloc[i+1, 1]) else ''):
                    blocks[current_block] = (i+1, i+2, n_rows)
                else:
                    blocks[current_block] = (i, i+1, n_rows)
        i += 1

    # 闭合最后一个块
    if current_block and blocks[current_block][2] == n_rows:
        pass  # 已经设了

    return blocks


def parse_personal_report():
    """解析个人业绩达成报表,返回 {(group, name): {...}}"""
    df = pd.read_excel(RAW_DIR / REPORTS['personal'], sheet_name='Sheet1', header=None)

    cc_data = {}

    # 总目标达成块: 行6标题, 行7-69数据
    # 列: 1=小组, 2=个人, 3=GMV月目标, 4=MTD GMV, 5=完成率, 7=月单量目标, 8=MTD单量, 11=当月滚转目标, 12=滚转达成
    current_group = None
    valid_groups = ['CC01组','CC11组','CC16组','港澳CC02组','港澳CC03组','台湾CC02组','英语CC组']

    for i in range(7, 70):
        row = df.iloc[i]
        col1 = row.iloc[1] if pd.notna(row.iloc[1]) else None
        col2 = row.iloc[2] if pd.notna(row.iloc[2]) else None

        # 组名只可能在col1
        if col1 and isinstance(col1, str) and col1 in valid_groups:
            current_group = col1

        # 跳过汇总行和空行
        if col1 == '汇总' or col2 == '汇总':
            continue
        if not col2 or not isinstance(col2, str):
            continue
        if not current_group:
            continue

        name = col2
        cc_data[(current_group, name)] = {
            'team_group': current_group, 'name': name,
            'GMV目标': row.iloc[3] if pd.notna(row.iloc[3]) else 0,
            'MTD_GMV': row.iloc[4] if pd.notna(row.iloc[4]) else 0,
            'GMV_MTD完成率': row.iloc[5] if pd.notna(row.iloc[5]) else 0,
            '单量目标': row.iloc[7] if pd.notna(row.iloc[7]) else 0,
            'MTD_单量': row.iloc[8] if pd.notna(row.iloc[8]) else 0,
            '滚转': row.iloc[12] if pd.notna(row.iloc[12]) else 0,
        }

    return cc_data, df


def parse_personal_channels(df, cc_data):
    """解析个人渠道分块数据"""
    n = len(df)
    valid_groups = ['CC01组','CC11组','CC16组','港澳CC02组','港澳CC03组','台湾CC02组','英语CC组']

    # 找到所有渠道分块: col1是渠道名,其他列空
    blocks = []
    for i in range(n):
        col1 = df.iloc[i, 1] if pd.notna(df.iloc[i, 1]) else None
        col2 = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else None
        if col1 in CHANNEL_MAP and col2 is None:
            blocks.append((col1, i))

    print(f"  发现渠道分块: {[b[0] for b in blocks]}")

    # 初始化channels (使用一级渠道列表)
    for key in cc_data:
        cc_data[key]['channels'] = {ch: {'分发':0,'约课':0,'到课':0,'成交':0,'GMV':0} for ch in FIRST_LEVEL_CHANNELS}

    # 解析每个块
    for bi, (raw_ch, start) in enumerate(blocks):
        std_ch = CHANNEL_MAP[raw_ch]
        end = blocks[bi+1][1] if bi+1 < len(blocks) else n
        # 标题行=start+1, 数据从start+2开始
        # 列: 1=小组, 2=个人, 3=分发数, 4=分发转化率, 6=分发约课率, 15=约课到课率, 17=到课转化率, 22=ASP
        current_group = None
        for i in range(start+2, end):
            row = df.iloc[i]
            col1 = row.iloc[1] if pd.notna(row.iloc[1]) else None
            col2 = row.iloc[2] if pd.notna(row.iloc[2]) else None

            if col1 == '汇总' or col2 == '汇总':
                continue

            if col1 and isinstance(col1, str) and col1 in valid_groups:
                current_group = col1

            if not col2 or not isinstance(col2, str):
                continue
            if not current_group:
                continue

            name = col2
            key = (current_group, name)
            if key not in cc_data:
                continue

            try:
                分发 = row.iloc[3] if pd.notna(row.iloc[3]) else 0
                分发约课率 = row.iloc[6] if pd.notna(row.iloc[6]) else 0
                约课到课率 = row.iloc[15] if pd.notna(row.iloc[15]) else 0
                到课转化率 = row.iloc[17] if pd.notna(row.iloc[17]) else 0
                ASP = row.iloc[22] if pd.notna(row.iloc[22]) else 0

                分发 = int(分发) if 分发 else 0
                约课 = round(分发 * 分发约课率) if 分发约课率 and 0 < 分发约课率 <= 1 else 0
                到课 = round(约课 * 约课到课率) if 约课到课率 and 0 < 约课到课率 <= 1 else 0
                成交 = round(到课 * 到课转化率) if 到课转化率 and 0 < 到课转化率 <= 1 else 0
                GMV = round(成交 * ASP) if ASP and ASP > 0 else 0

                ch_data = cc_data[key]['channels'][std_ch]
                ch_data['分发'] += 分发
                ch_data['约课'] += 约课
                ch_data['到课'] += 到课
                ch_data['成交'] += 成交
                ch_data['GMV'] += GMV
            except (IndexError, TypeError, ValueError):
                pass


def parse_roster():
    """解析花名册"""
    df = pd.read_excel(RAW_DIR / REPORTS['roster'], sheet_name=0, header=4)
    # 列: 大区, 团队, 小组, 姓名, 工号, 豌豆老师ID, 入职日期, 离职时间, 是否在职, 月在职天数
    roster = {}  # {name: {...}}
    for _, row in df.iterrows():
        if pd.isna(row.get('姓名')):
            continue
        is_active = row.get('是否在职') == '是'
        if not is_active:
            continue
        name = row['姓名']
        roster[name] = {
            'cc_id': row.get('工号', ''),
            'name': name,
            '团队': row.get('团队', ''),
            '小组': row.get('小组', ''),
            '入职日期': row.get('入职日期'),
            '月在职天数': row.get('月在职天数', 0),
        }
    return roster


def calc_days(join_date, today=None):
    """计算在职天数"""
    if not join_date or pd.isna(join_date):
        return 0
    if today is None:
        today = datetime.now().date()
    if isinstance(join_date, datetime):
        join_date = join_date.date()
    return (today - join_date).days


def calc_risk_score(cc):
    """计算离职风险分(简化版)"""
    score = 0
    sal = cc.get('salary', {})
    month = cc.get('month', {})
    days = cc.get('days', 0)
    if sal.get('GMV目标', 0) > 0:
        achieve = month.get('GMV', 0) / sal['GMV目标']
        if achieve < 0.5: score += 2
        elif achieve < 0.8: score += 1
    if days <= 90 and score > 0:
        score += 1
    return min(score, 5)


def get_risk_level(score):
    if score >= 4: return "极高", "#ef4444"
    elif score >= 3: return "中高", "#f97316"
    elif score >= 2: return "关注", "#eab308"
    else: return "正常", "#22c55e"


# ============================================================
# 薪酬预测引擎(欧美澳CC)
# ============================================================

def load_april_data():
    """从4月JSON加载薪酬基础数据(Y值+各CC上月单量)"""
    april_path = Path(__file__).parent / 'data' / '2026-04.json'
    if not april_path.exists():
        return None, {}
    with open(april_path, 'r', encoding='utf-8') as f:
        D = json.load(f)
    # Y值 = 4月老人单量目标均值
    old_ccs = [c for c in D['cc_list'] if c.get('group') == '老人' and c['salary'].get('单量目标',0) > 0]
    Y = sum(c['salary']['单量目标'] for c in old_ccs) / len(old_ccs) if old_ccs else 23
    # 每个CC的4月单量达成
    last_month_units = {c['name']: c['month']['成交'] for c in D['cc_list']}
    return Y, last_month_units


def calc_base_salary(last_month_units, Y, days):
    """基本月薪(欧美澳): 上月单量/Y值 → 档位"""
    if days <= 90:
        return 4000  # 保护期保底
    if Y <= 0:
        return 5000
    pct = last_month_units / Y
    if pct >= 1.6: return 9000
    if pct >= 1.4: return 8000
    if pct >= 1.2: return 7000
    if pct >= 1.0: return 6000
    if pct >= 0.8: return 5000
    if pct >= 0.6: return 4000
    return 3000


def calc_weighted_units_rate(wu):
    """加权单量提点(欧美澳)"""
    if wu >= 65: return 0.12
    if wu >= 51: return 0.115
    if wu >= 37: return 0.11
    if wu >= 28: return 0.10
    if wu >= 23: return 0.09
    if wu >= 19: return 0.08
    if wu >= 14: return 0.06
    if wu >= 9: return 0.04
    return 0


def calc_completion_rate(wu_pct):
    """完成率提点(欧美澳: 100-120%档为1%)"""
    if wu_pct >= 1.5: return 0.0175
    if wu_pct >= 1.3: return 0.015
    if wu_pct >= 1.1: return 0.01
    if wu_pct >= 1.0: return 0.01
    if wu_pct >= 0.9: return -0.01
    if wu_pct >= 0.8: return -0.02
    return -0.03


def predict_salary(cc, Y, last_month_units, progress_day):
    """预测CC的5月月底薪资各组成部分

    progress_day: 当前进度日(已过/总工作日), 用于把MTD推算到月底
    """
    name = cc['name']
    days = cc.get('days', 0)
    ch = cc.get('channels', {})
    sal = cc.get('salary', {})
    month = cc.get('month', {})

    # 1. 基本月薪 (基于4月单量)
    last_units = last_month_units.get(name, 0)
    base_salary = calc_base_salary(last_units, Y, days)

    # 2. 加权单量(MTD)
    wu_touFa = (ch.get('投放-主投',{}).get('成交',0) or 0) + (ch.get('投放-辅投',{}).get('成交',0) or 0)
    wu_zhuanJie = (ch.get('转介绍',{}).get('成交',0) or 0) + (ch.get('转介绍联投',{}).get('成交',0) or 0)
    wu_other = sum((ch.get(c,{}).get('成交',0) or 0) for c in ['海外商务','海外港澳商务','海外台湾商务','海外Local商务','拓科导流','其他'])
    wu_mtd = wu_touFa * 1.25 + wu_zhuanJie * 0.8 + wu_other * 1

    # 3. 月底预估加权单量(按进度日线性外推)
    wu_predicted = wu_mtd / progress_day if progress_day > 0 else wu_mtd
    wu_target = sal.get('单量目标', 0) or 1
    wu_pct = wu_predicted / wu_target if wu_target > 0 else 0

    # 4. 提成提点
    wu_rate = calc_weighted_units_rate(wu_predicted)
    cp_rate = calc_completion_rate(wu_pct)
    total_rate = max(0, wu_rate + cp_rate)

    # 5. 月底预估GMV
    gmv_mtd = month.get('GMV', 0)
    gmv_predicted = gmv_mtd / progress_day if progress_day > 0 else gmv_mtd

    # 6. 个人提成
    commission = round(gmv_predicted * total_rate)

    # 7. 浮动月薪(简化:按完成率推算系数)
    if wu_pct >= 1.0: float_coef = 1.0
    elif wu_pct >= 0.7: float_coef = 0.7
    elif wu_pct >= 0.4: float_coef = 0.4
    else: float_coef = 0
    float_salary = round(1000 * float_coef)

    # 8. 退费扣款 - 无法预测,设为0(或参考4月平均)
    refund = 0

    # 9. 总薪资
    total_salary = base_salary + float_salary + commission - refund

    return {
        '基本月薪': base_salary,
        '浮动月薪': float_salary,
        '个人提成': commission,
        '退费扣款': refund,
        '预估总薪资': total_salary,
        '加权单量_MTD': round(wu_mtd, 1),
        '加权单量_预估': round(wu_predicted, 1),
        '加权单量_完成率': round(wu_pct, 3),
        '加权单量_提点': round(wu_rate, 4),
        '完成率_提点': round(cp_rate, 4),
        '总提点': round(total_rate, 4),
        '4月单量': last_units,
        '4月Y值': round(Y, 1),
        '预估GMV': round(gmv_predicted),
    }


def build_cc_list(cc_data, roster, Y=23, last_month_units=None, progress_day=18/22):
    """合并花名册和业绩数据,生成cc_list (只保留美澳区)"""
    if last_month_units is None:
        last_month_units = {}
    cc_list = []
    today = datetime.now().date()

    for (group, name), data in cc_data.items():
        if group not in US_AU_GROUPS:
            continue
        roster_info = roster.get(name, {})
        join_date = roster_info.get('入职日期')
        days = calc_days(join_date, today)

        # 计算month (从渠道数据汇总,优先使用,缺失则用整体)
        channels = data.get('channels', {})
        total_分发 = sum(c['分发'] for c in channels.values())
        total_约课 = sum(c['约课'] for c in channels.values())
        total_到课 = sum(c['到课'] for c in channels.values())
        total_成交 = sum(c['成交'] for c in channels.values())
        total_GMV = sum(c['GMV'] for c in channels.values())

        # 用报表的MTD GMV覆盖(更准),如果有
        mtd_gmv = data.get('MTD_GMV', 0) or total_GMV
        mtd_单量 = data.get('MTD_单量', 0) or total_成交

        cc = {
            'cc_id': roster_info.get('cc_id', name),
            'name': name,
            'team_group': group,
            'days': days,
            'group': '新人' if days <= 90 else '老人',
            'month': {
                '分发': total_分发,
                '约课': total_约课,
                '到课': total_到课,
                '成交': int(mtd_单量),
                'GMV': float(mtd_gmv),
                '约课率': total_约课/total_分发 if total_分发 else 0,
                '到课率': total_到课/total_约课 if total_约课 else 0,
                '到课转化率': mtd_单量/total_到课 if total_到课 else 0,
                '滚转': mtd_单量/total_分发 if total_分发 else 0,
                'ASP': round(mtd_gmv/mtd_单量) if mtd_单量 else 0,
            },
            'channels': channels,
            'salary': {
                'GMV目标': float(data.get('GMV目标', 0)),
                '单量目标': int(data.get('单量目标', 0)),
                '总薪资': 0,  # 占位,下面用预测覆盖
                '个人提成': 0,
                '退费扣款': 0,
                '出勤率': roster_info.get('月在职天数', 1),
                '实出勤': 0,
                '应出勤': 0,
            },
            'call': {'拨打次数': 0, '接通时长_分': 0, '平均每通_秒': 0},
            'diagnose': {'summary': '', 'level': 'normal', 'tree': [], 'actions': []},
        }
        risk = calc_risk_score(cc)
        cc['risk_score'] = risk
        cc['risk_level'], cc['risk_color'] = get_risk_level(risk)

        # 薪酬预测(欧美澳CC)
        salary_pred = predict_salary(cc, Y, last_month_units, progress_day)
        cc['salary'].update({
            '总薪资': salary_pred['预估总薪资'],
            '基本月薪': salary_pred['基本月薪'],
            '浮动月薪': salary_pred['浮动月薪'],
            '个人提成': salary_pred['个人提成'],
            '退费扣款': salary_pred['退费扣款'],
        })
        cc['salary_prediction'] = salary_pred  # 完整预测明细

        # 简单诊断
        if cc['salary']['GMV目标'] > 0:
            achieve = cc['month']['GMV'] / cc['salary']['GMV目标']
            if achieve >= 1:
                cc['diagnose']['summary'] = f"✅ 已达成 ({achieve*100:.0f}%)"
            elif achieve >= 0.8:
                cc['diagnose']['summary'] = f"⚠️ GMV达成 {achieve*100:.0f}%, 需冲刺"
                cc['diagnose']['level'] = 'warning'
            else:
                cc['diagnose']['summary'] = f"🔴 GMV达成 {achieve*100:.0f}%, 落后明显"
                cc['diagnose']['level'] = 'critical'
            cc['diagnose']['actions'] = ['关注本月剩余leads跟进', '强化课前/课后跟进']

        cc_list.append(cc)

    return cc_list


def build_groups(cc_list):
    groups = {}
    for g in US_AU_GROUPS:
        ccs = [c for c in cc_list if c['team_group'] == g]
        if not ccs: continue
        s_fafa = sum(c['month']['分发'] for c in ccs)
        s_cj = sum(c['month']['成交'] for c in ccs)
        s_gmv = sum(c['month']['GMV'] for c in ccs)
        s_t = sum(c['salary']['GMV目标'] for c in ccs)
        groups[g] = {
            '分发': s_fafa,
            '约课': sum(c['month']['约课'] for c in ccs),
            '到课': sum(c['month']['到课'] for c in ccs),
            '成交': s_cj, 'GMV': s_gmv, 'GMV目标': s_t,
            '单量目标': sum(c['salary']['单量目标'] for c in ccs),
            'CC数': len(ccs),
            '滚转': s_cj/s_fafa if s_fafa else 0,
            'ASP': round(s_gmv/s_cj) if s_cj else 0,
            'GMV达成率': s_gmv/s_t if s_t else 0,
        }
    return groups


def build_team(cc_list):
    s_fafa = sum(c['month']['分发'] for c in cc_list)
    s_yk = sum(c['month']['约课'] for c in cc_list)
    s_dk = sum(c['month']['到课'] for c in cc_list)
    s_cj = sum(c['month']['成交'] for c in cc_list)
    s_gmv = sum(c['month']['GMV'] for c in cc_list)
    s_t = sum(c['salary']['GMV目标'] for c in cc_list)
    return {
        '分发': s_fafa, '约课': s_yk, '到课': s_dk, '成交': s_cj,
        'GMV': s_gmv, 'GMV目标': s_t,
        '单量目标': sum(c['salary']['单量目标'] for c in cc_list),
        '约课率': s_yk/s_fafa if s_fafa else 0,
        '到课率': s_dk/s_yk if s_yk else 0,
        '到课转化率': s_cj/s_dk if s_dk else 0,
        '滚转': s_cj/s_fafa if s_fafa else 0,
        'ASP': round(s_gmv/s_cj) if s_cj else 0,
        'GMV达成率': s_gmv/s_t if s_t else 0,
    }


def build_team_channels(cc_list):
    chs = {ch: {'分发':0,'约课':0,'到课':0,'成交':0,'GMV':0} for ch in FIRST_LEVEL_CHANNELS}
    for c in cc_list:
        for ch_name, ch_data in c['channels'].items():
            if ch_name not in chs: continue
            for k in ['分发','约课','到课','成交','GMV']:
                chs[ch_name][k] += ch_data.get(k, 0)
    for d in chs.values():
        d['约课率'] = d['约课']/d['分发'] if d['分发'] else 0
        d['到课率'] = d['到课']/d['约课'] if d['约课'] else 0
        d['到课转化率'] = d['成交']/d['到课'] if d['到课'] else 0
        d['滚转'] = d['成交']/d['分发'] if d['分发'] else 0
        d['ASP'] = round(d['GMV']/d['成交']) if d['成交'] else 0
    return chs


def main():
    print('解析 5月 BI 报表...')
    cc_data, personal_df = parse_personal_report()
    print(f'  发现 {len(cc_data)} 名CC')
    parse_personal_channels(personal_df, cc_data)
    channel_targets = parse_team_channel_targets()
    print(f'  渠道目标: {list(channel_targets.keys())}')
    roster = parse_roster()
    print(f'  在职CC: {len(roster)} 人')
    Y, last_units = load_april_data()
    Y = Y or 23
    print(f'  4月Y值: {Y:.1f}')
    progress_day = 18/22
    cc_list = build_cc_list(cc_data, roster, Y=Y, last_month_units=last_units, progress_day=progress_day)
    print(f'  美澳区CC: {len(cc_list)} 人')
    output = {
        'meta': {
            'month': '2026-05',
            'updated': datetime.now().strftime('%Y-%m-%d %H:%M'),
            'today': datetime.now().strftime('%Y-%m-%d'),
            'progress_day': progress_day,
            'data_source': 'bi_report',
            'Y_value': round(Y, 1),
        },
        'team': build_team(cc_list),
        'team_channels': build_team_channels(cc_list),
        'channel_targets': channel_targets,
        'thresholds': DEFAULT_THRESHOLDS,
        'groups': build_groups(cc_list),
        'group_list': US_AU_GROUPS,
        'tl_map': GROUP_TL_MAP,
        'cc_list': cc_list,
    }
    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    with open(OUTPUT_PATH, 'w', encoding='utf-8') as f:
        json.dump(output, f, ensure_ascii=False, indent=2, default=str)
    print(f'\n输出 {OUTPUT_PATH} ({os.path.getsize(OUTPUT_PATH)} bytes)')

    # 生成独立HTML(内嵌数据,可直接双击打开)
    html_template_path = Path(__file__).parent / 'sales_dashboard.html'
    standalone_path = Path(__file__).parent / f'sales_dashboard_{output["meta"]["month"]}.html'
    with open(html_template_path, 'r', encoding='utf-8') as f:
        html = f.read()
    # 替换fetch加载逻辑为内嵌数据
    json_str = json.dumps(output, ensure_ascii=False, default=str)
    embed_code = f'''let D = {json_str};
let ALL_CCS = D.cc_list;
let TH = D.thresholds;
document.getElementById('meta').textContent = `${{D.meta.month}} · ${{ALL_CCS.length}}人 · 更新${{D.meta.updated}}`;
function loadData() {{ setTimeout(render, 0); }}
'''
    # 把 async function loadData() {...} loadData(); 替换为内嵌
    import re as _re
    html = _re.sub(
        r'let D, ALL_CCS, TH;\s*async function loadData\(\) \{.*?\}\s*loadData\(\);',
        embed_code + 'loadData();',
        html,
        flags=_re.DOTALL
    )
    with open(standalone_path, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f'独立HTML(可直接打开): {standalone_path} ({standalone_path.stat().st_size} bytes)')


if __name__ == '__main__':
    main()
