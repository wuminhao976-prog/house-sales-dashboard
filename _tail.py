_TAIL_PART = """\
def build_groups(cc_list):
    groups = {}
    for g in US_AU_GROUPS:
        ccs = [c for c in cc_list if c['team_group'] == g]
        if not ccs: continue
        s_fafa = sum(c['month']['分发'] for c in ccs)
        s_chengjiao = sum(c['month']['成交'] for c in ccs)
        s_GMV = sum(c['month']['GMV'] for c in ccs)
        s_target = sum(c['salary']['GMV目标'] for c in ccs)
        groups[g] = {
            '分发': s_fafa,
            '约课': sum(c['month']['约课'] for c in ccs),
            '到课': sum(c['month']['到课'] for c in ccs),
            '成交': s_chengjiao,
            'GMV': s_GMV,
            'GMV目标': s_target,
            '单量目标': sum(c['salary']['单量目标'] for c in ccs),
            'CC数': len(ccs),
            '滚转': s_chengjiao/s_fafa if s_fafa else 0,
            'ASP': round(s_GMV/s_chengjiao) if s_chengjiao else 0,
            'GMV达成率': s_GMV/s_target if s_target else 0,
        }
    return groups
"""
