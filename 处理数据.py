import sys
import os
import re
import json
import pandas as pd
import html

# -------- 配置与工具 --------
FIELD_ALIASES = {
    '违规类型': ['违规类型'],
    '违规行为': ['违规行为'],
    '处分类型': ['处分类型'],
    '所属行业': ['Wind行业'],
    '处理人':   ['处理人'],
    '处罚案号': ['处罚案号'],
    '处罚金额(万元)': ['处罚金额(万元)'],
    '名称': ['名称'],
}

def map_fields(columns):
    cols = list(columns)
    mapping = {}
    for std, aliases in FIELD_ALIASES.items():
        for a in aliases:
            if a in cols:
                mapping[std] = a
                break
    return mapping

def split_multi(v):
    if pd.isna(v):
        return []
    s = html.unescape(str(v))
    s = re.sub(r'<[^>]+>', ' ', s)
    items = [t.strip() for t in re.split(r'[，,、/；;]\s*', s) if t.strip()]
    tag_like = {'div','span','p','br','font','script','style','a','table','tr','td','th','tbody','thead','ul','li'}
    def keep_token(t):
        tl = t.lower()
        if tl in tag_like:
            return False
        if re.fullmatch(r'[A-Za-z]+', t):
            return False
        return True
    return [t for t in items if keep_token(t)]

def find_excel_path():
    # 优先命令行参数，其次当前目录首个xlsx/xls
    if len(sys.argv) > 1:
        return sys.argv[1]
    for fn in os.listdir('.'):
        if fn.lower().endswith(('.xlsx','.xls')):
            return os.path.abspath(fn)
    raise FileNotFoundError('未找到Excel文件，请将2017行政处罚Excel放到当前目录或通过命令行参数传入路径')

# -------- 读取与清洗 --------
excel_path = find_excel_path()
# 读取首个工作表
df_raw = pd.read_excel(excel_path)
original_count = len(df_raw)

# 字段映射
field_map = map_fields(df_raw.columns)
required = ['违规类型','处分类型','所属行业','处理人']
missing = [f for f in required if f not in field_map]
if missing:
    print('字段识别失败，缺少：', ', '.join(missing))
    print('已识别映射：', field_map)
    sys.exit(1)

# 重命名为标准字段名，便于后续处理
df = df_raw.rename(columns={v:k for k,v in field_map.items()})

# 空行与重复行剔除（分别统计）
df_no_empty = df.dropna(how='all')
empty_rows_removed = original_count - len(df_no_empty)

df_clean = df_no_empty.drop_duplicates()
duplicate_rows_removed = len(df_no_empty) - len(df_clean)

# 处理人关键词过滤
keywords = ['证券','证监','交易','中小','股转','创业板']
pat = '|'.join(keywords)
mask_handler = df_clean['处理人'].astype(str).str.contains(pat, na=False)
df_handler = df_clean[mask_handler]
handler_filtered_removed = len(df_clean) - len(df_handler)

# 模块1-3使用的数据副本
df_pref = df_handler.copy()
# 清洗文本字段，去除HTML标签与多余空白
for col in ['违规类型','处分类型','违规行为','所属行业','处理人']:
    if col in df_pref.columns:
        df_pref[col] = df_pref[col].astype(str).apply(lambda s: re.sub(r'\s+', ' ', re.sub(r'<[^>]+>', ' ', html.unescape(s))).strip())

# -------- 模块1：处分类型统计 --------
pt_series = df_pref['处分类型'].apply(split_multi)
df_pt = df_pref.assign(处分类型=pt_series).explode('处分类型')
penalty_counts = df_pt['处分类型'].value_counts().to_dict()

# -------- 模块2：违规类型统计 --------
vt_series = df_pref['违规类型'].apply(split_multi)
df_vt = df_pref.assign(违规类型=vt_series).explode('违规类型')
violation_counts = df_vt['违规类型'].value_counts().to_dict()

# -------- 模块3：违规类型与处分类型关联 --------
df_corr = df_pref.copy()
df_corr = df_corr.assign(违规类型=df_corr['违规类型'].apply(split_multi)).explode('违规类型')
df_corr = df_corr.assign(处分类型=df_corr['处分类型'].apply(split_multi)).explode('处分类型')
vt_totals = df_corr.groupby('违规类型').size()
combo = df_corr.groupby(['违规类型','处分类型']).size()
violation_penalty_correlation = {}
for (vt, pt), cnt in combo.items():
    total = vt_totals.get(vt, 1)
    pct = float(cnt) / float(total) * 100.0
    violation_penalty_correlation.setdefault(vt, {})[pt] = {
        'count': int(cnt),
        'percentage': pct
    }

# 公开处罚筛选（处分类型拆分后含“公开处罚”）
df_pref['__pt_tokens'] = df_pref['处分类型'].apply(split_multi)
mask_public = df_pref['__pt_tokens'].apply(lambda xs: isinstance(xs, list) and ('公开处罚' in xs))
df_public = df_pref[mask_public].copy()
public_cases = len(df_public)
public_cases_m1 = int(penalty_counts.get('公开处罚', 0))
if public_cases != public_cases_m1:
    print(f"[校验] 公开处罚计数不一致：筛选={public_cases}，模块1={public_cases_m1}")
public_penalty_removed = len(df_pref) - public_cases

# -------- 模块2（公开处罚）：违规类型统计（公开处罚） --------
public_vt_series = df_public['违规类型'].apply(split_multi)
df_public_vt = df_public.assign(违规类型=public_vt_series).explode('违规类型')
public_violation_counts = df_public_vt['违规类型'].value_counts().to_dict()

# -------- 模块4：财务类违规行业分布 --------
mask_financial = df_public['违规类型'].astype(str).str.contains('财务', na=False)
df_fin = df_public[mask_financial].copy()
industry_stats_list = []
if not df_fin.empty:
    ind_counts = df_fin['所属行业'].value_counts()
    total_fin = int(ind_counts.sum())
    rank = 1
    for ind, c in ind_counts.items():
        industry_stats_list.append({
            'industry': ind,
            'count': int(c),
            'percentage': (float(c)/total_fin*100.0) if total_fin else 0.0,
            'rank': rank
        })
        rank += 1

# -------- 模块5：财务类公开处罚案件深度拆解 --------
fraud_keywords = [
    '虚假记载','虚增收入','虚增利润','虚减成本','重大遗漏','误导性陈述',
    '资金占用','违规担保','虚构交易','会计差错','财务造假','内幕交易','操纵市场'
]

def extract_methods(text):
    s = str(text)
    methods = [k for k in fraud_keywords if k in s]
    # 兜底关键词
    if ('占用' in s) and ('资金占用' not in methods):
        methods.append('资金占用')
    if ('虚构' in s) and ('虚构交易' not in methods):
        methods.append('虚构交易')
    if ('担保' in s) and ('违规担保' not in methods):
        methods.append('违规担保')
    return list(dict.fromkeys(methods))

def extract_amount_wan(text):
    s = str(text)
    # 提取“xxxx万元”或“xxxx元”
    m_wan = re.findall(r'(\d+(?:\.\d+)?)\s*万?元', s)
    if m_wan:
        # 若写“万元”，直接取；若“元”，按万元换算
        amt = float(m_wan[0])
        if '万元' in s:
            return amt
        else:
            return amt/10000.0
    return None

fraud_method_counts = {}
representative_cases = []
if not df_fin.empty:
    df_fin['__methods'] = df_fin['违规行为'].apply(extract_methods)
    # 频次统计
    all_methods = df_fin.explode('__methods')['__methods'].dropna()
    fraud_method_counts = all_methods.value_counts().to_dict()
    # 代表性案例：按涉案金额或罚款金额择大
    name_col = '名称' if '名称' in df_fin.columns else ('违规主体' if '违规主体' in df_fin.columns else None)
    fine_col = '处罚金额(万元)' if '处罚金额(万元)' in df_fin.columns else None
    case_col = '处罚案号' if '处罚案号' in df_fin.columns else None
    for method in fraud_method_counts.keys():
        sub = df_fin[df_fin['__methods'].apply(lambda xs: isinstance(xs, list) and method in xs)]
        if sub.empty:
            continue
        # 计算评分
        scores = []
        for idx, row in sub.iterrows():
            amt = extract_amount_wan(row.get('违规行为')) or 0.0
            fine = float(row.get(fine_col)) if fine_col and pd.notna(row.get(fine_col)) else 0.0
            score = max(amt, fine)
            scores.append((score, idx))
        scores.sort(reverse=True)
        _, best_idx = scores[0]
        best = sub.loc[best_idx]
        representative_cases.append({
            'fraud_method': method,
            'subject': best.get(name_col) if name_col else '未知',
            'violation_behavior': str(best.get('违规行为')),
            'penalty_amount': (best.get(fine_col) if fine_col else None),
            'case_number': best.get(case_col) if case_col else None,
            'count': int(fraud_method_counts.get(method, 0))
        })

# -------- 数据校验输出 --------
valid_after_cleaning = len(df_handler)
print(f"本次分析基于 Excel 文件中有效案件共 {valid_after_cleaning} 例，其中剔除空行 {empty_rows_removed} 例，剔除重复行 {duplicate_rows_removed} 例，剔除处理人 {handler_filtered_removed} 例，剔除非公开处罚案件 {public_penalty_removed} 例")

# 模块结果打印（简要）
print('\n模块1：处分类型统计')
print(pd.DataFrame(list(penalty_counts.items()), columns=['处分类型','案例数量']).to_string(index=False))
print('\n模块2：违规类型统计')
print(pd.DataFrame(list(violation_counts.items()), columns=['违规类型','案例数量']).to_string(index=False))
print('\n模块2：违规类型统计（公开处罚）')
print(pd.DataFrame(list(public_violation_counts.items()), columns=['违规类型','案例数量']).to_string(index=False))
print('\n模块3：违规类型与处分类型关联分析（占比）')
rows = []
for vt, d in violation_penalty_correlation.items():
    items = [f"{pt}({v['percentage']:.1f}%)" for pt, v in d.items()]
    rows.append({'违规类型': vt, '对应处分类型（占比）': ', '.join(items)})
print(pd.DataFrame(rows).to_string(index=False))
print('\n模块3：违规类型与处分类型关联分析（占比，公开处罚）')
# 已按要求删除该变量及其计算逻辑
# df_public_corr = df_public.copy()
# df_public_corr = df_public_corr.assign(违规类型=df_public_corr['违规类型'].apply(split_multi)).explode('违规类型')
# df_public_corr = df_public_corr.assign(处分类型=df_public_corr['处分类型'].apply(split_multi)).explode('处分类型')
# vt_totals_pub = df_public_corr.groupby('违规类型').size()
# combo_pub = df_public_corr.groupby(['违规类型','处分类型']).size()
# violation_penalty_correlation_public = {}
# for (vt, pt), cnt in combo_pub.items():
#     total = vt_totals_pub.get(vt, 1)
#     pct = float(cnt) / float(total) * 100.0
#     violation_penalty_correlation_public.setdefault(vt, {})[pt] = {
#         'count': int(cnt),
#         'percentage': pct
#     }
# print('\n模块3：违规类型与处分类型关联分析（占比，公开处罚）')
# rows_pub = []
# for vt, d in violation_penalty_correlation_public.items():
#     items = [f"{pt}({v['percentage']:.1f}%)" for pt, v in d.items()]
#     rows_pub.append({'违规类型': vt, '对应处分类型（占比）': ', '.join(items)})
# print(pd.DataFrame(rows_pub).to_string(index=False))

if df_fin.empty:
    print('\n警告：没有符合条件的财务类违规公开处罚案件')
else:
    print(f"\n模块4：财务类违规行业分布（总数 {sum([x['count'] for x in industry_stats_list])}）")
    print(pd.DataFrame(industry_stats_list).rename(columns={'industry':'所属行业','count':'案例数量','percentage':'占比(%)','rank':'排名'}).to_string(index=False))
    print('\n模块5：造假手段频次与代表性案例')
    print(pd.DataFrame(list(fraud_method_counts.items()), columns=['造假手段','出现频次']).to_string(index=False))
    if representative_cases:
        print('\n代表性案例：')
        for c in representative_cases:
            print(f"- 造假手段: {c['fraud_method']}｜主体: {c['subject']}｜罚款金额(万元): {c['penalty_amount']}｜案号: {c['case_number']}")

# -------- 导出 analysis_results.json 供网页使用 --------
output = {
    'data_summary': {
        'original_count': original_count,
        'empty_rows_removed': empty_rows_removed,
        'duplicate_rows_removed': duplicate_rows_removed,
        'handler_filtered': handler_filtered_removed,
        'after_cleaning': valid_after_cleaning,
        'public_penalty_filtered': public_penalty_removed
    },
    'penalty_types': {
        'total_cases': valid_after_cleaning,
        'penalty_counts': penalty_counts,
        'public_cases': public_cases
    },
    'violation_types': {
        'violation_counts': violation_counts,
        'public_violation_counts': public_violation_counts
    },
    'violation_penalty_correlation': violation_penalty_correlation,
    'financial_industry_distribution': industry_stats_list,
    'financial_violation_details': {
        'fraud_method_counts': fraud_method_counts,
        'representative_cases': representative_cases
    }
}
with open('analysis_results.json', 'w', encoding='utf-8') as f:
    json.dump(output, f, ensure_ascii=False, indent=2)
print('\n已生成 analysis_results.json，可打开 index.html 查看可视化报告。')