"""
build_data.py - 看板数据生成脚本
从原始数据文件生成标准 dashboard JSON

用法:
  python build_data.py --month 2026-05 --output ./data/2026-05.json

数据源配置在 DATA_SOURCES 字典中修改路径。
后续接 API 时，替换 load_* 函数的实现即可。
"""

import json
import os
import sys
import argparse
from datetime import datetime, date
from pathlib import Path

# ============================================================
# 数据源配置 - 修改这里的路径指向你的原始文件
# ============================================================
DATA_SOURCES = {
    # 销售明细（每条leads的漏斗数据）
    'sales_detail': {
        'path': None,  # 例: 'D:/常用软件/下载/销售明细_202605.csv'
        'type': 'csv',  # csv 或 excel
        'encoding': 'utf-8-sig',
    },
    # 薪酬数据
    'salary': {
        'path': None,  # 例: 'D:/常用软件/下载/薪酬数据/202605薪酬.xlsx'
        'type': 'excel',
        'sheet': 0,
    },
    # 通时通次
    'call': {
        'path': None,  # 例: 'D:/常用软件/下载/通时通次数据/202605.csv'
        'type': 'csv',
        'encoding': 'utf-8-sig',
    },
    # 花名册
    'roster': {
        'path': None,  # 例: '海外销售员工架构表.xlsx'
        'type': 'excel',
        'sheet': 0,
    },
}

# 阈值配置（基于历史数据，可按需更新）
DEFAULT_THRESHOLDS = {
    "投放": {
        "约课率": {"p50": 0.555, "p75": 0.599},
        "到课率": {"p50": 0.791, "p75": 0.805},
        "到课转化率": {"p50": 0.395, "p75": 0.403},
        "滚转": {"p50": 0.164, "p75": 0.179}
    },
    "转介绍": {
        "约课率": {"p50": 0.881, "p75": 0.888},
        "到课率": {"p50": 0.894, "p75": 0.897},
        "到课转化率": {"p50": 0.347, "p75": 0.389},
        "滚转": {"p50": 0.274, "p75": 0.312}
    },
    "商务": {
        "约课率": {"p50": 0.902, "p75": 0.906},
        "到课率": {"p50": 0.847, "p75": 0.904},
        "到课转化率": {"p50": 0.286, "p75": 0.371},
        "滚转": {"p50": 0.232, "p75": 0.274}
    },
    "拓科": {
        "约课率": {"p50": 0.713, "p75": 0.731},
        "到课率": {"p50": 0.833, "p75": 0.847},
        "到课转化率": {"p50": 0.186, "p75": 0.243},
        "滚转": {"p50": 0.118, "p75": 0.129}
    },
    "其他": {
        "约课率": {"p50": 0.579, "p75": 0.589},
        "到课率": {"p50": 0.818, "p75": 0.921},
        "到课转化率": {"p50": 0.333, "p75": 0.578},
        "滚转": {"p50": 0.158, "p75": 0.260}
    }
}

# 组-TL映射
GROUP_TL_MAP = {
    "CC01组": "赵帅/时晗",
    "CC11组": "刘小琴",
    "CC16组": "李云凡",
}

# ============================================================
# 数据加载函数 - 后续接API时替换这些函数
# ============================================================

def load_sales_detail(config, month):
    """加载销售明细数据，返回 DataFrame

    期望列: cc_id, 渠道, 分发日期, 约课日期, 到课日期, 成交日期, GMV
    """
    import pandas as pd

    if not config['path']:
        return None

    path = config['path']
    if config['type'] == 'csv':
        df = pd.read_csv(path, encoding=config.get('encoding', 'utf-8'))
    else:
        df = pd.read_excel(path, sheet_name=config.get('sheet', 0))

    return df


def load_salary(config, month):
    """加载薪酬数据，返回 DataFrame

    期望列: cc_id/工号, 总薪资, 个人提成, 退费扣款, GMV目标, 单量目标, 出勤率, 实出勤, 应出勤
    """
    import pandas as pd

    if not config['path']:
        return None

    path = config['path']
    if config['type'] == 'csv':
        df = pd.read_csv(path, encoding=config.get('encoding', 'utf-8'))
    else:
        df = pd.read_excel(path, sheet_name=config.get('sheet', 0))

    return df


def load_call(config, month):
    """加载通时通次数据，返回 DataFrame

    期望列: cc_id/工号, 拨打次数, 接通时长_分, 平均每通_秒
    """
    import pandas as pd

    if not config['path']:
        return None

    path = config['path']
    if config['type'] == 'csv':
        df = pd.read_csv(path, encoding=config.get('encoding', 'utf-8'))
    else:
        df = pd.read_excel(path, sheet_name=config.get('sheet', 0))

    return df


def load_roster(config):
    """加载花名册，返回 DataFrame

    期望列: cc_id/工号, 姓名, 组别, 入职日期
    """
    import pandas as pd

    if not config['path']:
        return None

    path = config['path']
    if config['type'] == 'csv':
        df = pd.read_csv(path, encoding=config.get('encoding', 'utf-8'))
    else:
        df = pd.read_excel(path, sheet_name=config.get('sheet', 0))

    return df


# ============================================================
# 数据处理逻辑
# ============================================================

def calc_risk_score(cc):
    """计算离职风险分（简化版）"""
    score = 0
    sal = cc.get('salary', {})
    month = cc.get('month', {})
    days = cc.get('days', 0)

    # 业绩达标率低
    if sal.get('GMV目标', 0) > 0:
        achieve = month.get('GMV', 0) / sal['GMV目标']
        if achieve < 0.5:
            score += 2
        elif achieve < 0.8:
            score += 1

    # 新人(90天内)且业绩差
    if days <= 90 and score > 0:
        score += 1

    # 退费占比高
    if sal.get('个人提成', 0) > 0:
        refund_ratio = sal.get('退费扣款', 0) / sal['个人提成']
        if refund_ratio > 1:
            score += 2
        elif refund_ratio > 0.5:
            score += 1

    return min(score, 5)


def get_risk_level(score):
    """风险等级"""
    if score >= 4:
        return "极高", "#ef4444"
    elif score >= 3:
        return "中高", "#f97316"
    elif score >= 2:
        return "关注", "#eab308"
    else:
        return "正常", "#22c55e"


def build_dashboard_json(month_str, sales_df=None, salary_df=None, call_df=None, roster_df=None):
    """
    核心函数：从各数据源构建标准 JSON

    如果某个数据源为 None，对应模块填充空值/默认值
    """

    now = datetime.now()

    output = {
        "meta": {
            "month": month_str,
            "updated": now.strftime("%Y-%m-%d %H:%M"),
            "today": now.strftime("%Y-%m-%d"),
            "progress_day": 1.0,  # TODO: 计算实际进度日
            "data_source": "file"
        },
        "team": {},
        "team_channels": {},
        "thresholds": DEFAULT_THRESHOLDS,
        "groups": {},
        "group_list": list(GROUP_TL_MAP.keys()),
        "tl_map": GROUP_TL_MAP,
        "cc_list": []
    }

    # TODO: 当有实际数据时，在这里实现聚合逻辑
    # 示例伪代码:
    #
    # for cc_id in roster:
    #     cc = build_cc_record(cc_id, sales_df, salary_df, call_df, roster_df)
    #     output['cc_list'].append(cc)
    #
    # output['team'] = aggregate_team(output['cc_list'])
    # output['team_channels'] = aggregate_channels(output['cc_list'])
    # output['groups'] = aggregate_groups(output['cc_list'])

    print(f"[build_data] Generated {len(output['cc_list'])} CC records for {month_str}")
    return output


# ============================================================
# 主入口
# ============================================================

def main():
    parser = argparse.ArgumentParser(description='生成看板数据JSON')
    parser.add_argument('--month', required=True, help='数据月份 YYYY-MM')
    parser.add_argument('--output', default=None, help='输出路径 (默认 ./data/{month}.json)')
    parser.add_argument('--config', default=None, help='数据源配置JSON文件')
    args = parser.parse_args()

    # 输出路径
    if args.output:
        output_path = args.output
    else:
        output_path = f'./data/{args.month}.json'

    # 确保输出目录存在
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    # 加载配置
    config = DATA_SOURCES
    if args.config and os.path.exists(args.config):
        with open(args.config, 'r', encoding='utf-8') as f:
            config.update(json.load(f))

    # 加载数据
    print(f"[build_data] Building data for {args.month}...")

    sales_df = load_sales_detail(config['sales_detail'], args.month)
    salary_df = load_salary(config['salary'], args.month)
    call_df = load_call(config['call'], args.month)
    roster_df = load_roster(config['roster'])

    loaded = sum(1 for x in [sales_df, salary_df, call_df, roster_df] if x is not None)
    print(f"[build_data] Loaded {loaded}/4 data sources")

    if loaded == 0:
        print("[build_data] WARNING: No data sources configured. Output will be empty.")
        print(f"[build_data] Configure paths in DATA_SOURCES or pass --config file")

    # 构建 JSON
    result = build_dashboard_json(
        args.month,
        sales_df=sales_df,
        salary_df=salary_df,
        call_df=call_df,
        roster_df=roster_df
    )

    # 写入文件
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    size = os.path.getsize(output_path)
    print(f"[build_data] Output: {output_path} ({size:,} bytes)")
    print(f"[build_data] Done!")


if __name__ == '__main__':
    main()
