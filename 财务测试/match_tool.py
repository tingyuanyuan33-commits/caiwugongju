import pandas as pd
import re
from datetime import datetime, timedelta

import sys

if len(sys.argv) >= 3:
    src_file = sys.argv[1]
    tpl_file = sys.argv[2]
    out_file = sys.argv[3] if len(sys.argv) >= 4 else "整理结果.xlsx"
else:
    src_file = "6.3客服报账（入账）.xlsx"
    tpl_file = "6.3入账金额.xls"
    out_file = "6.3入账金额_整理结果.xlsx"

print(f"源数据: {src_file}")
print(f"模板:   {tpl_file}")
print(f"输出:   {out_file}")
print()
# ==================== 1. 读取数据 ====================
df_src = pd.read_excel(src_file)
df_tpl = pd.read_excel(tpl_file)

df_tpl['单表'] = df_tpl['单表'].astype(object)
df_tpl['单名'] = df_tpl['单名'].astype(object)

# ==================== 2. 工具函数 ====================
def parse_tpl_time(t):
    """解析模板交易时间，格式: '2026年06月03日 00:38'"""
    if pd.isna(t):
        return None
    try:
        return datetime.strptime(str(t).strip(), '%Y年%m月%d日 %H:%M')
    except:
        return None

def extract_author(account):
    """从账户列提取作者名，格式: 'SK02358@Woo[D]' -> 'Woo'"""
    if pd.isna(account):
        return None
    account = str(account).strip()
    match = re.search(r'@(.+?)\[D\]\s*$', account)
    if match:
        return match.group(1).strip()
    return None

def is_cell_empty(val):
    """判断模板单元格是否为空"""
    if pd.isna(val):
        return True
    s = str(val).strip()
    return s in ('', 'nan', 'NaN')

def determine_danming(text):
    """根据截图文本判断单名：存->预存, 赠->补赠, 其他->三角洲
       61/六一活动特殊处理：六一预存 / 六一补赠"""
    if pd.isna(text) or str(text).strip() in ('', 'nan', 'NaN'):
        return "三角洲"
    text = str(text)
    if '交抽' in text:
        return "抽成"
    is_61 = bool(re.search(r'(?<!\d)61(?!\d)|六一', text))
    if '存' in text:
        return "六一预存" if is_61 else "预存"
    elif '赠' in text:
        return "六一补赠" if is_61 else "VIP补赠"
    else:
        return "三角洲"

def extract_amounts_from_text(text):
    """从截图文本提取可能的入账金额（排除扣款、余额等）

    示例: "扣450 存300 剩950" → 只提取 300（排除扣款450和余额950）
          "存6000 赠150" → 提取 6000, 150
          "588女仆护航 588 vip" → 提取 588
    """
    if pd.isna(text) or str(text).strip() in ('', 'nan'):
        return []
    text = str(text)

    # 匹配 2-5位数字（含小数如22.5），但不能是更长数字的一部分
    matches = re.finditer(r'(?<!\d)(\d{2,5}(?:\.\d{1,2})?)(?!\d)', text)

    exclude_words = ['扣', '剩', '升级', '升v', '累存', '累计', '扣掉', '消耗',
                     '升vip', '升 vip', '升级vip']

    candidates = []
    for m in matches:
        num_str = m.group(1)
        num = float(num_str)
        if not (10 <= num <= 99999):
            continue

        # 取数字前最多3个字符作为上下文
        start = m.start()
        prefix = text[max(0, start-3):start]

        # 排除：前缀含"扣"、"剩"等
        excluded = False
        for ew in exclude_words:
            if ew in prefix:
                excluded = True
                break
        if excluded:
            continue

        candidates.append(num)

    seen = set()
    result = []
    for n in candidates:
        if n not in seen:
            seen.add(n)
            result.append(n)
    return result

def match_name(a, b):
    """模糊匹配两个名字"""
    if pd.isna(a) or pd.isna(b):
        return False
    a, b = str(a).strip(), str(b).strip()
    if not a or not b:
        return False
    if a == b:
        return True
    if len(a) >= 2 and len(b) >= 2:
        if a in b or b in a:
            return True
    return False

def check_time_proximity(src_time, tpl_time_str, min_diff=0.5, max_diff=10):
    """检查充值日期是否在交易时间之后 min_diff~max_diff 分钟内"""
    if pd.isna(src_time):
        return False
    tpl_time = parse_tpl_time(tpl_time_str)
    if tpl_time is None:
        return False
    diff_minutes = (src_time - tpl_time).total_seconds() / 60
    return min_diff <= diff_minutes <= max_diff

def get_time_diff(src_time, tpl_time_str):
    """获取充值日期与交易时间的分钟差"""
    if pd.isna(src_time):
        return 9999
    tpl_time = parse_tpl_time(tpl_time_str)
    if tpl_time is None:
        return 9999
    return (src_time - tpl_time).total_seconds() / 60

def validate_screenshot_amount(ss_text, expected_amount):
    """验证收款截图中是否包含预期金额"""
    amounts = extract_amounts_from_text(ss_text)
    return expected_amount in amounts

def extract_members_from_ss(ss_text):
    """从截图文本提取成员名（kook接待XXX, （XXX）中的名字）"""
    if pd.isna(ss_text) or str(ss_text).strip() in ('', 'nan'):
        return set()
    s = str(ss_text)
    members = set()
    # kook接待XXX
    for m in re.findall(r'kook接待(.+?)(?:\s|$)', s):
        for n in re.split(r'[、，,]', m):
            n = n.strip()
            if n and not n.isdigit() and len(n) >= 1:
                members.add(n)
    # kook接待 到最后
    m = re.search(r'kook接待(.+)$', s)
    if m:
        for n in re.split(r'[、，,]', m.group(1).strip()):
            n = n.strip()
            if n and not n.isdigit() and len(n) >= 1:
                members.add(n)
    # （XXX）中文括号
    for m in re.findall(r'（(.+?)）', s):
        for n in re.split(r'[、，,\s]+', m):
            n = n.strip()
            if n and not n.isdigit() and len(n) >= 1:
                members.add(n)
    return members

def match_member(ss_members, tpl_member_str):
    """检查截图成员名是否出现在模板成员列中"""
    if not ss_members or pd.isna(tpl_member_str):
        return False
    tpl_str = str(tpl_member_str)
    for sm in ss_members:
        if sm in tpl_str:
            return True
    return False

def extract_username_from_ss(ss_text):
    """从收款截图中提取用户名"""
    if pd.isna(ss_text) or str(ss_text).strip() in ('', 'nan'):
        return None
    clean_ss = str(ss_text).strip()
    clean_ss = re.sub(r'^派单表[：:]?\s*', '', clean_ss)
    clean_ss = re.sub(r'^派\s*', '', clean_ss)

    # "6.3 <name> pc" 或 "6.3 <name> 手"
    m = re.match(r'6\.\d\s+(.+?)\s+(?:pc|手)\s', clean_ss)
    if m:
        return m.group(1).strip()

    # "6.3 pc <name>"
    m = re.match(r'6\.\d\s+pc\s+(.+?)\s+\d', clean_ss)
    if m:
        return m.group(1).strip()

    # "6.3<name> pc" (无空格 between date and name)
    m = re.match(r'6\.\d(.+?)\s+(?:pc|手)\s', clean_ss)
    if m:
        return m.group(1).strip()

    return None


# 预解析模板交易时间为datetime
df_tpl['_交易时间_dt'] = df_tpl['交易时间'].apply(parse_tpl_time)
df_tpl['_has_time'] = df_tpl['_交易时间_dt'].notna()
df_tpl['_has_customer'] = df_tpl['客户'].notna() & (df_tpl['客户'].astype(str).str.strip().str.lower() != 'nan')

# 过滤掉汇总行
df_src = df_src[df_src['账户'].notna() & ~df_src['账户'].astype(str).str.contains('求和')].copy()
df_src = df_src.reset_index(drop=True)

# ==================== 3. 匹配引擎 ====================
already_matched_tpl = set()
all_matches = []  # (src_idx, tpl_idx, round_num)

def fill_tpl(tpl_idx, ss_text, src_idx, round_num):
    """填充模板行"""
    df_tpl.at[tpl_idx, '单表'] = ss_text
    df_tpl.at[tpl_idx, '单名'] = determine_danming(ss_text)
    already_matched_tpl.add(tpl_idx)
    all_matches.append((src_idx, tpl_idx, round_num))

# --- 第一轮：时间窗口(1-5分钟严格) + 作者名 + 金额 + 截图金额验证 ---
print("=" * 80)
print("R1: 时间窗口(1-5min) + 作者名 + 金额 + 截图金额验证")
print("=" * 80)

r1_unmatched = []
for src_idx, src_row in df_src.iterrows():
    author = extract_author(src_row['账户'])
    amount = src_row['充值金额']
    screenshot = src_row['收款截图']
    src_time = src_row['充值日期']

    if not author or pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r1_unmatched.append(src_idx)
        continue
    if pd.isna(src_time):
        r1_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    ss_members = extract_members_from_ss(ss_text)
    best = None
    best_score = 9999

    for tpl_idx, tpl_row in df_tpl.iterrows():
        if tpl_idx in already_matched_tpl:
            continue
        if not is_cell_empty(tpl_row['单表']):
            continue
        if not tpl_row['_has_time']:
            continue
        if not check_time_proximity(src_time, tpl_row['交易时间'], min_diff=0.5, max_diff=5):
            continue
        if not match_name(author, tpl_row['客户']):
            continue
        if tpl_row['金额'] != amount:
            continue
        if not validate_screenshot_amount(ss_text, amount):
            continue

        diff = get_time_diff(src_time, tpl_row['交易时间'])
        # 成员名匹配加分：时差相同优先选有成员匹配的
        member_bonus = -0.5 if match_member(ss_members, tpl_row['成员']) else 0
        score = diff + member_bonus
        if score < best_score:
            best_score = score
            best = tpl_idx

    if best is not None:
        fill_tpl(best, ss_text, src_idx, 1)
        cnt = len([x for x in all_matches if x[2]==1])
        member_info = " +成员" if match_member(ss_members, df_tpl.at[best, '成员']) else ""
        print(f"  [{cnt:2d}] 作者={author:20s} 金额={amount:>6} 时差={get_time_diff(src_time, df_tpl.at[best,'交易时间']):.0f}min{member_info} -> 行{best+2} ({df_tpl.at[best,'客户']})")
    else:
        r1_unmatched.append(src_idx)

r1_total = len([x for x in all_matches if x[2]==1])
print(f"  R1匹配: {r1_total} 条, 剩余未匹配: {len(r1_unmatched)}")

# --- 第1.5轮：作者名匹配 + 金额浮动±4 + 时间窗口(1-10min) + 截图验证 ---
# 同一作者名下，金额允许±4元浮动（如充值金额130，截图显示128也算匹配）
print(f"\n{'='*80}")
print("R1.5: 作者名匹配 + 金额浮动±4 + 时间窗口(1-10min) + 截图验证")
print("=" * 80)

r15_unmatched = []
r15_total = 0
for src_idx in r1_unmatched:
    src_row = df_src.loc[src_idx]
    author = extract_author(src_row['账户'])
    amount = src_row['充值金额']
    screenshot = src_row['收款截图']
    src_time = src_row['充值日期']

    if not author or pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r15_unmatched.append(src_idx)
        continue
    if pd.isna(src_time) or amount == 0:
        r15_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    ss_amounts = extract_amounts_from_text(ss_text)
    best = None
    best_diff = 9999

    for tpl_idx, tpl_row in df_tpl.iterrows():
        if tpl_idx in already_matched_tpl:
            continue
        if not is_cell_empty(tpl_row['单表']):
            continue
        if not tpl_row['_has_time']:
            continue
        if not check_time_proximity(src_time, tpl_row['交易时间'], min_diff=0.5, max_diff=10):
            continue
        if not match_name(author, tpl_row['客户']):
            continue

        # 金额精确匹配 或 浮动±4
        amt_diff = abs(tpl_row['金额'] - amount)
        if amt_diff != 0 and (amt_diff > 4):
            continue
        # 截图金额验证：精确匹配 或 ±4浮动匹配
        ss_amt_ok = (validate_screenshot_amount(ss_text, tpl_row['金额']) or
                     tpl_row['金额'] in ss_amounts)
        if not ss_amt_ok:
            # 允许截图金额与模板金额差±4（如截图128，模板130）
            ss_amt_ok = any(abs(sa - tpl_row['金额']) <= 4 for sa in ss_amounts)
        if not ss_amt_ok:
            continue

        diff = get_time_diff(src_time, tpl_row['交易时间'])
        if diff < best_diff:
            best_diff = diff
            best = tpl_idx

    if best is not None:
        fill_tpl(best, ss_text, src_idx, 1.5)
        r15_total += 1
        tpl_amt = df_tpl.at[best, '金额']
        amt_note = f" 差额={abs(tpl_amt-amount)}" if tpl_amt != amount else ""
        print(f"  [{r15_total:2d}] 作者={author:20s} 源金额={amount:>6} 模板金额={tpl_amt:>6}{amt_note} 时差={best_diff:.0f}min -> 行{best+2} ({df_tpl.at[best,'客户']})")
    else:
        r15_unmatched.append(src_idx)

print(f"  R1.5匹配: {r15_total} 条, 剩余未匹配: {len(r15_unmatched)}")

# --- 第二轮：时间窗口(1-10分钟宽松) + 截图金额唯一匹配 ---
print(f"\n{'='*80}")
print("R2: 时间窗口(1-10min) + 截图金额唯一匹配")
print("=" * 80)

r2_unmatched = []
r2_total = 0
for src_idx in r15_unmatched:
    src_row = df_src.loc[src_idx]
    screenshot = src_row['收款截图']
    src_time = src_row['充值日期']

    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r2_unmatched.append(src_idx)
        continue
    if pd.isna(src_time):
        r2_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    amounts = extract_amounts_from_text(ss_text)
    if not amounts:
        r2_unmatched.append(src_idx)
        continue

    # 优先匹配源充值金额
    src_amount = src_row['充值金额']
    if src_amount in amounts:
        amounts.remove(src_amount)
        amounts.insert(0, src_amount)

    found = False
    for amt in amounts:
        candidates = [i for i, r in df_tpl.iterrows()
                      if i not in already_matched_tpl
                      and is_cell_empty(r['单表'])
                      and r['_has_time']
                      and r['金额'] == amt
                      and check_time_proximity(src_time, r['交易时间'], min_diff=0.5, max_diff=10)]

        if len(candidates) == 1:
            tpl_idx = candidates[0]
            fill_tpl(tpl_idx, ss_text, src_idx, 2)
            r2_total += 1
            diff = get_time_diff(src_time, df_tpl.at[tpl_idx, '交易时间'])
            print(f"  [{r2_total:2d}] 截图金额={amt:>6} 时差={diff:.0f}min -> 行{tpl_idx+2} ({df_tpl.at[tpl_idx,'客户']})")
            found = True
            break
        elif len(candidates) > 1:
            src_author = extract_author(df_src.loc[src_idx, '账户'])
            best = min(candidates, key=lambda i: abs(get_time_diff(src_time, df_tpl.at[i, '交易时间'])) - (100 if src_author and match_name(src_author, df_tpl.at[i, '客户']) else 0))
            bd = abs(get_time_diff(src_time, df_tpl.at[best, '交易时间']))
            od = [abs(get_time_diff(src_time, df_tpl.at[i, '交易时间'])) for i in candidates if i != best]
            if all(bd < d - 1 for d in od):
                fill_tpl(best, ss_text, src_idx, 2)
                r2_total += 1
                print(f"  [{r2_total:2d}] 截图金额={amt:>6} 时差={bd:.0f}min -> 行{best+2} ({df_tpl.at[best,'客户']}) [优]")
                found = True
                break

    if not found:
        r2_unmatched.append(src_idx)

print(f"  R2匹配: {r2_total} 条, 剩余未匹配: {len(r2_unmatched)}")

# --- 第三轮：时间窗口(1-10分钟) + 截图用户名 + 金额(含截图提取) ---
print(f"\n{'='*80}")
print("R3: 时间窗口(1-10min) + 截图用户名 + 金额匹配(含截图金额)")
print("=" * 80)

r3_unmatched = []
r3_total = 0
for src_idx in r2_unmatched:
    src_row = df_src.loc[src_idx]
    screenshot = src_row['收款截图']
    amount = src_row['充值金额']
    src_time = src_row['充值日期']

    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r3_unmatched.append(src_idx)
        continue
    if pd.isna(src_time):
        r3_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    ss_username = extract_username_from_ss(ss_text)
    if not ss_username or len(ss_username) < 2:
        r3_unmatched.append(src_idx)
        continue

    ss_amounts = extract_amounts_from_text(ss_text)
    best = None
    best_diff = 9999

    for tpl_idx, tpl_row in df_tpl.iterrows():
        if tpl_idx in already_matched_tpl:
            continue
        if not is_cell_empty(tpl_row['单表']):
            continue
        if not tpl_row['_has_time']:
            continue
        if not check_time_proximity(src_time, tpl_row['交易时间'], min_diff=0.5, max_diff=10):
            continue
        if not match_name(ss_username, tpl_row['客户']):
            continue

        # 金额匹配：充值金额 或 截图提取金额
        if tpl_row['金额'] != amount and tpl_row['金额'] not in ss_amounts:
            continue

        diff = get_time_diff(src_time, tpl_row['交易时间'])
        if diff < best_diff:
            best_diff = diff
            best = tpl_idx

    if best is not None:
        fill_tpl(best, ss_text, src_idx, 3)
        r3_total += 1
        print(f"  [{r3_total:2d}] 截图用户={ss_username:20s} 金额={amount:>6} 时差={best_diff:.0f}min -> 行{best+2} ({df_tpl.at[best,'客户']})")
    else:
        r3_unmatched.append(src_idx)

print(f"  R3匹配: {r3_total} 条, 剩余未匹配: {len(r3_unmatched)}")

# --- 第四轮：纯时间窗口(1-5分钟严格) + 金额匹配 + 截图验证 ---
print(f"\n{'='*80}")
print("R4: 纯时间窗口(1-5min严格) + 金额匹配 + 截图验证")
print("=" * 80)

r4_unmatched = []
r4_total = 0
for src_idx in r3_unmatched:
    src_row = df_src.loc[src_idx]
    screenshot = src_row['收款截图']
    amount = src_row['充值金额']
    src_time = src_row['充值日期']

    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r4_unmatched.append(src_idx)
        continue
    if pd.isna(src_time) or amount == 0:
        r4_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    ss_amounts = extract_amounts_from_text(ss_text)
    best = None
    best_diff = 9999

    for tpl_idx, tpl_row in df_tpl.iterrows():
        if tpl_idx in already_matched_tpl:
            continue
        if not is_cell_empty(tpl_row['单表']):
            continue
        if not tpl_row['_has_time']:
            continue
        if not check_time_proximity(src_time, tpl_row['交易时间'], min_diff=0.5, max_diff=5):
            continue
        if tpl_row['金额'] != amount and tpl_row['金额'] not in ss_amounts:
            continue

        diff = get_time_diff(src_time, tpl_row['交易时间'])
        if diff < best_diff:
            best_diff = diff
            best = tpl_idx

    if best is not None:
        fill_tpl(best, ss_text, src_idx, 4)
        r4_total += 1
        print(f"  [{r4_total:2d}] 金额={amount:>6} 时差={best_diff:.0f}min -> 行{best+2} ({df_tpl.at[best,'客户']})")
    else:
        r4_unmatched.append(src_idx)

print(f"  R4匹配: {r4_total} 条, 剩余未匹配: {len(r4_unmatched)}")

# 先找出模板中所有无交易时间的正负配对（供R4.5和R5.5使用）
no_time_unfilled = [i for i in df_tpl.index
                    if i not in already_matched_tpl
                    and is_cell_empty(df_tpl.at[i, '单表'])
                    and not df_tpl.at[i, '_has_time']]

# 构建正负配对：金额相同、一正一负、行号相近（差距<=3行）
no_time_pairs = []
for i in no_time_unfilled:
    amt_i = df_tpl.at[i, '金额']
    if amt_i <= 0:
        continue
    for j in no_time_unfilled:
        if j <= i:
            continue
        if df_tpl.at[j, '金额'] == -amt_i and abs(j - i) <= 3:
            no_time_pairs.append((i, j, amt_i))

# --- 第4.2轮：无匹配作者 → 金额+时间(30min)降级匹配 ---
# 对于有交易时间但数据源中找不到匹配作者的模板行，
# 降级为纯金额+交易时间匹配（30分钟以内），优先时间最接近的
print(f"\n{'='*80}")
print("R4.2: 无匹配作者 → 金额+时间(30min)匹配")
print("=" * 80)

# 收集数据源中所有作者名，用于判断模板客户是否有匹配作者
all_src_authors = set()
for src_idx, src_row in df_src.iterrows():
    author = extract_author(src_row['账户'])
    if author:
        all_src_authors.add(author)

r42_unmatched = []
r42_total = 0

for src_idx in r4_unmatched:
    src_row = df_src.loc[src_idx]
    amount = src_row['充值金额']
    src_time = src_row['充值日期']
    screenshot = src_row['收款截图']

    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r42_unmatched.append(src_idx)
        continue
    if pd.isna(src_time) or amount == 0:
        r42_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()

    best = None
    best_diff = 9999

    for tpl_idx, tpl_row in df_tpl.iterrows():
        if tpl_idx in already_matched_tpl:
            continue
        if not is_cell_empty(tpl_row['单表']):
            continue
        if not tpl_row['_has_time']:
            continue
        if tpl_row['金额'] != amount:
            continue

        # 时间必须在30分钟以内
        diff = abs(get_time_diff(src_time, tpl_row['交易时间']))
        if diff > 30:
            continue

        # 关键：模板行的客户在源数据中有匹配作者 → 留给作者匹配逻辑处理
        tpl_customer = str(tpl_row['客户']).strip()
        has_author_in_src = any(match_name(sa, tpl_customer) for sa in all_src_authors)
        if has_author_in_src:
            continue

        if diff < best_diff:
            best_diff = diff
            best = tpl_idx

    if best is not None:
        fill_tpl(best, ss_text, src_idx, 4.2)
        r42_total += 1
        print(f"  [{r42_total:2d}] 金额={amount:>6} 时差={best_diff:.0f}min -> 行{best+2} ({df_tpl.at[best,'客户']})")
    else:
        r42_unmatched.append(src_idx)

# R4.2 处理完后，未匹配的源行流入R4.5
print(f"  R4.2匹配: {r42_total} 条, 剩余未匹配: {len(r42_unmatched)}")

# --- 第4.3轮：无匹配作者+时间不对 → 截图成员名匹配模板成员 ---
# 客户名没对上、交易时间也没对上，但收款截图中有模板行的成员名，且金额一致
print(f"\n{'='*80}")
print("R4.3: 无匹配作者+时间不对 → 截图成员名+金额匹配")
print("=" * 80)

r43_unmatched = []
r43_total = 0

for src_idx in r42_unmatched:
    src_row = df_src.loc[src_idx]
    screenshot = src_row['收款截图']
    amount = src_row['充值金额']

    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r43_unmatched.append(src_idx)
        continue
    if amount == 0:
        r43_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    ss_amounts = extract_amounts_from_text(ss_text)
    ss_members = extract_members_from_ss(ss_text)
    if not ss_amounts or not ss_members:
        r43_unmatched.append(src_idx)
        continue

    best = None
    best_diff = 9999

    for tpl_idx, tpl_row in df_tpl.iterrows():
        if tpl_idx in already_matched_tpl:
            continue
        if not is_cell_empty(tpl_row['单表']):
            continue
        if not tpl_row['_has_time']:
            continue

        # 模板客户在源数据中有匹配作者 → 留给作者匹配逻辑，不走这里
        tpl_customer = str(tpl_row['客户']).strip()
        if any(match_name(sa, tpl_customer) for sa in all_src_authors):
            continue

        # 金额必须匹配（截图金额 或 源充值金额）
        if tpl_row['金额'] != amount and tpl_row['金额'] not in ss_amounts:
            continue

        # 截图成员名必须匹配模板成员
        if not match_member(ss_members, tpl_row['成员']):
            continue

        diff = abs(get_time_diff(src_row['充值日期'], tpl_row['交易时间']))
        if diff < best_diff:
            best_diff = diff
            best = tpl_idx

    if best is not None:
        fill_tpl(best, ss_text, src_idx, 4.3)
        r43_total += 1
        tpl_member = str(df_tpl.at[best, '成员'])
        print(f"  [{r43_total:2d}] 金额={amount:>6} +成员={ss_members} -> 行{best+2} ({df_tpl.at[best,'客户']}, 成员={tpl_member})")
    else:
        r43_unmatched.append(src_idx)

print(f"  R4.3匹配: {r43_total} 条, 剩余未匹配: {len(r43_unmatched)}")

# --- 第四点五轮：充值金额=0 → 正负金额配对 ---
# 数据源充值金额为0时，截图对应模板中金额互为相反数的一组行
print(f"\n{'='*80}")
print("R4.5: 充值金额=0 → 正负金额配对（同截图填正负两行）")
print("=" * 80)

r45_total = 0
r4_zero_amount = []
r4_nonzero = []

for src_idx in r43_unmatched:
    if df_src.loc[src_idx, '充值金额'] == 0:
        r4_zero_amount.append(src_idx)
    else:
        r4_nonzero.append(src_idx)

r45_unmatched = []
for src_idx in r4_zero_amount:
    src_row = df_src.loc[src_idx]
    screenshot = src_row['收款截图']

    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r45_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    ss_amounts = extract_amounts_from_text(ss_text)
    if not ss_amounts:
        r45_unmatched.append(src_idx)
        continue

    found = False
    for amt in ss_amounts:
        for pos_idx, neg_idx, pair_amt in no_time_pairs:
            if pos_idx in already_matched_tpl or neg_idx in already_matched_tpl:
                continue
            if pair_amt != amt:
                continue

            fill_tpl(pos_idx, ss_text, src_idx, 4.5)
            fill_tpl(neg_idx, ss_text, src_idx, 4.5)
            r45_total += 2
            print(f"  [{r45_total-1:2d}] 充值金额=0 + 正负配对 {pair_amt}/{-pair_amt} -> 行{pos_idx+2}+行{neg_idx+2}")
            found = True
            break
        if found:
            break

    if not found:
        r45_unmatched.append(src_idx)

r5_input = r4_nonzero + r45_unmatched
print(f"  R4.5匹配: {r45_total} 条, 剩余流入R5: {len(r5_input)} 条")

# --- 第五轮：无时间约束 + 截图内容匹配（针对模板末尾无客户/无时间的行）---
print(f"\n{'='*80}")
print("R5: 无时间约束 + 截图内容匹配（模板无客户名/无交易时间行）")
print("=" * 80)

# 收集模板中所有"特定"成员名（非通用客服名），用于精确匹配
all_tpl_members = set()
generic_members = {'客服小鱼4', '客服鹿鹿', '客服小怡3', '一家小店', 'kook接待杰驰、秋秋'}
for i, row in df_tpl.iterrows():
    m = str(row['成员']) if not pd.isna(row['成员']) else ''
    if m and m not in generic_members:
        all_tpl_members.add(m)

r5_unmatched = []
r5_total = 0
for src_idx in r5_input:
    src_row = df_src.loc[src_idx]
    screenshot = src_row['收款截图']
    amount = src_row['充值金额']
    src_time = src_row['充值日期']

    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r5_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    ss_amounts = extract_amounts_from_text(ss_text)
    # 优先匹配源充值金额
    if amount in ss_amounts:
        ss_amounts.remove(amount)
        ss_amounts.insert(0, amount)
    ss_username = extract_username_from_ss(ss_text)
    ss_members = extract_members_from_ss(ss_text)
    # 截图中是否有"特定"成员名（如木宝、玖辛奈、喃音）
    specific_members_in_ss = ss_members & all_tpl_members
    found = False

    # 策略A: 截图金额匹配 + 成员名验证
    for amt in ss_amounts:
        candidates = [i for i, r in df_tpl.iterrows()
                      if i not in already_matched_tpl
                      and is_cell_empty(r['单表'])
                      and r['金额'] == amt]

        # 时间过滤：模板有交易时间时，源充值日期必须接近（同一天2小时内）
        candidates = [c for c in candidates
                      if not df_tpl.at[c, '_has_time']
                      or abs(get_time_diff(src_time, df_tpl.at[c, '交易时间'])) <= 30]

        if specific_members_in_ss:
            # 截图有特定成员名 → 必须匹配模板成员列
            candidates = [c for c in candidates
                          if match_member(specific_members_in_ss, df_tpl.at[c, '成员'])]

        if len(candidates) == 1:
            fill_tpl(candidates[0], ss_text, src_idx, 5)
            r5_total += 1
            member_tag = f' +成员{specific_members_in_ss}' if specific_members_in_ss else ''
            print(f"  [{r5_total:2d}] 截图金额={amt:>6}{member_tag} 唯一匹配 -> 行{candidates[0]+2} ({df_tpl.at[candidates[0],'客户']})")
            found = True
            break
        elif len(candidates) > 1 and specific_members_in_ss:
            # 有成员名约束后仍多个候选，优先无客户名的行
            no_cust = [c for c in candidates if not df_tpl.at[c, '_has_customer']]
            if len(no_cust) == 1:
                fill_tpl(no_cust[0], ss_text, src_idx, 5)
                r5_total += 1
                print(f"  [{r5_total:2d}] 截图金额={amt:>6} +成员{specific_members_in_ss} -> 行{no_cust[0]+2} (无客户名)")
                found = True
                break

    if found:
        continue

    # 策略B: 截图用户名 + 截图金额 + 成员验证
    if ss_username and len(ss_username) >= 2:
        for amt in ss_amounts:
            candidates = [i for i, r in df_tpl.iterrows()
                          if i not in already_matched_tpl
                          and is_cell_empty(r['单表'])
                          and r['金额'] == amt]

            # 时间过滤：模板有交易时间时，源充值日期必须接近
            candidates = [c for c in candidates
                          if not df_tpl.at[c, '_has_time']
                          or abs(get_time_diff(src_time, df_tpl.at[c, '交易时间'])) <= 30]

            if specific_members_in_ss:
                candidates = [c for c in candidates
                              if match_member(specific_members_in_ss, df_tpl.at[c, '成员'])]

            if len(candidates) >= 1:
                src_author = extract_author(df_src.loc[src_idx, '账户'])
                best_c = candidates[0]
                if len(candidates) > 1 and src_author:
                    for c in candidates:
                        if match_name(src_author, df_tpl.at[c, '客户']):
                            best_c = c; break
                fill_tpl(best_c, ss_text, src_idx, 5)
                r5_total += 1
                print(f"  [{r5_total:2d}] 用户={ss_username:15s} 金额={amt:>6} -> 行{candidates[0]+2}")
                found = True
                break

    if not found:
        # 策略C: 用源充值金额（非截图金额）匹配无客户名的模板行
        if amount > 0:
            candidates = [i for i, r in df_tpl.iterrows()
                          if i not in already_matched_tpl
                          and is_cell_empty(r['单表'])
                          and r['金额'] == amount
                          and not r['_has_customer']]
            if len(candidates) == 1:
                fill_tpl(candidates[0], ss_text, src_idx, 5)
                r5_total += 1
                print(f"  [{r5_total:2d}] 源金额={amount:>6} 匹配无客户行 -> 行{candidates[0]+2}")
                found = True

    if not found:
        # 策略D: 成员名 + 金额匹配（截图中的成员名匹配模板成员列）
        ss_members = extract_members_from_ss(ss_text)
        if ss_members and amount > 0:
            candidates = []
            for tpl_idx, tpl_row in df_tpl.iterrows():
                if tpl_idx in already_matched_tpl:
                    continue
                if not is_cell_empty(tpl_row['单表']):
                    continue
                if tpl_row['金额'] != amount:
                    continue
                # 时间过滤：模板有交易时间时，源充值日期必须接近
                if tpl_row['_has_time'] and abs(get_time_diff(src_time, tpl_row['交易时间'])) > 30:
                    continue
                if match_member(ss_members, tpl_row['成员']):
                    candidates.append(tpl_idx)

            if len(candidates) == 1:
                fill_tpl(candidates[0], ss_text, src_idx, 5)
                r5_total += 1
                print(f"  [{r5_total:2d}] 成员={ss_members} + 金额={amount:>6} -> 行{candidates[0]+2} ({df_tpl.at[candidates[0],'客户']})")
                found = True
            elif len(candidates) > 1:
                # 成员名匹配多个，优先无客户名的行，其次选金额精确匹配的
                no_cust = [c for c in candidates if not df_tpl.at[c, '_has_customer']]
                if len(no_cust) >= 1:
                    fill_tpl(no_cust[0], ss_text, src_idx, 5)
                    r5_total += 1
                    print(f"  [{r5_total:2d}] 成员={ss_members} + 金额={amount:>6} -> 行{no_cust[0]+2} (无客户名)")
                    found = True

    if not found:
        r5_unmatched.append(src_idx)

print(f"  R5匹配: {r5_total} 条, 剩余未匹配: {len(r5_unmatched)}")

# --- 第5.5轮：无交易时间 + 正负金额配对 ---
# 当模板中无交易时间的行存在金额互为相反数（如+190和-190）、位置相近的配对时，
# 用同一段截图文本同时填充两行
print(f"\n{'='*80}")
print("R5.5: 无交易时间 + 正负金额配对（同截图填两行）")
print("=" * 80)

r55_unmatched = []
r55_total = 0

for src_idx in r5_unmatched:
    src_row = df_src.loc[src_idx]
    screenshot = src_row['收款截图']
    amount = src_row['充值金额']

    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r55_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    ss_amounts = extract_amounts_from_text(ss_text)
    if not ss_amounts:
        r55_unmatched.append(src_idx)
        continue

    # 正负配对仅适用于预存+VIP补赠场景：单表必须同时包含vip和赠
    has_vip = bool(re.search(r"vip", ss_text, re.IGNORECASE))
    has_zeng = '赠' in ss_text
    if not (has_vip and has_zeng):
        r55_unmatched.append(src_idx)
        continue

    found = False
    for amt in ss_amounts:
        # 查找该金额对应的正负配对
        for pos_idx, neg_idx, pair_amt in no_time_pairs:
            if pos_idx in already_matched_tpl or neg_idx in already_matched_tpl:
                continue
            if pair_amt != amt:
                continue

            # 匹配到！同时填充正数行和负数行
            fill_tpl(pos_idx, ss_text, src_idx, 5.5)
            fill_tpl(neg_idx, ss_text, src_idx, 5.5)
            r55_total += 2
            print(f"  [{r55_total-1:2d}] 正负配对 {pair_amt}/{-pair_amt} -> 行{pos_idx+2}+行{neg_idx+2} (预存+VIP补赠)")
            found = True
            break
        if found:
            break

    if not found:
        r55_unmatched.append(src_idx)

print(f"  R5.5匹配: {r55_total} 条, 剩余未匹配: {len(r55_unmatched)}")

# --- 第五点七五轮：同作者 + 同金额（不限时间） ---
# 同一作者名下，源充值金额与模板金额精确匹配，直接填截图
print(f"\n{'='*80}")
print("R5.75: 同作者 + 同金额（不限时间窗口）")
print("=" * 80)

r575_unmatched = []
r575_total = 0
for src_idx in r55_unmatched:
    src_row = df_src.loc[src_idx]
    author = extract_author(src_row['账户'])
    amount = src_row['充值金额']
    screenshot = src_row['收款截图']

    if not author or pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r575_unmatched.append(src_idx)
        continue
    if amount == 0:
        r575_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    best = None
    best_time_diff = 9999

    for tpl_idx, tpl_row in df_tpl.iterrows():
        if tpl_idx in already_matched_tpl:
            continue
        if not is_cell_empty(tpl_row['单表']):
            continue
        if not match_name(author, tpl_row['客户']):
            continue
        if tpl_row['金额'] != amount:
            continue

        # 优先时间最接近的
        diff = get_time_diff(src_row['充值日期'], tpl_row['交易时间'])
        if diff < best_time_diff:
            best_time_diff = diff
            best = tpl_idx

    if best is not None:
        fill_tpl(best, ss_text, src_idx, 5.75)
        r575_total += 1
        ts = '无时间' if not df_tpl.at[best, '_has_time'] else f'{best_time_diff:.0f}min'
        print(f"  [{r575_total:2d}] 作者={author:20s} 金额={amount:>6} 时差={ts} -> 行{best+2} ({df_tpl.at[best,'客户']})")
    else:
        r575_unmatched.append(src_idx)

print(f"  R5.75匹配: {r575_total} 条, 剩余未匹配: {len(r575_unmatched)}")

# --- 第六轮：特殊处理 - 金额近似匹配（模板金额与源金额差<20，时间相近） ---
print(f"\n{'='*80}")
print("R6: 金额近似匹配（模板金额≈源金额，时间窗口1-10min）")
print("=" * 80)

r6_unmatched = []
r6_total = 0
for src_idx in r575_unmatched:
    src_row = df_src.loc[src_idx]
    screenshot = src_row['收款截图']
    amount = src_row['充值金额']
    src_time = src_row['充值日期']
    author = extract_author(src_row['账户'])

    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        r6_unmatched.append(src_idx)
        continue
    if pd.isna(src_time) or amount == 0:
        r6_unmatched.append(src_idx)
        continue

    ss_text = str(screenshot).strip()
    ss_amounts = extract_amounts_from_text(ss_text)
    found = False

    # 找模板中金额接近的行（差<20），且有交易时间
    for tpl_idx, tpl_row in df_tpl.iterrows():
        if tpl_idx in already_matched_tpl:
            continue
        if not is_cell_empty(tpl_row['单表']):
            continue
        if not tpl_row['_has_time']:
            continue

        amt_diff = abs(tpl_row['金额'] - amount)
        if amt_diff >= 20 or amt_diff == 0:  # 精确匹配已在前面处理
            continue

        # 时间必须接近
        if not check_time_proximity(src_time, tpl_row['交易时间'], min_diff=0.5, max_diff=10):
            continue

        # 截图金额必须包含模板金额 或 源金额
        if tpl_row['金额'] in ss_amounts or amount in ss_amounts:
            # 额外检查：作者名 或 截图用户名 与模板客户匹配
            ss_username = extract_username_from_ss(ss_text)
            if match_name(author, tpl_row['客户']) or (ss_username and match_name(ss_username, tpl_row['客户'])):
                fill_tpl(tpl_idx, ss_text, src_idx, 6)
                r6_total += 1
                diff = get_time_diff(src_time, tpl_row['交易时间'])
                print(f"  [{r6_total:2d}] 源金额={amount} 模板金额={tpl_row['金额']} 差={amt_diff} 时差={diff:.0f}min -> 行{tpl_idx+2} ({df_tpl.at[tpl_idx,'客户']})")
                found = True
                break

    if not found:
        r6_unmatched.append(src_idx)

print(f"  R6匹配: {r6_total} 条, 剩余未匹配: {len(r6_unmatched)}")

# --- 第七轮：跳过（无客户名/时间的行歧义太大，手动处理）---
r7_total = 0
print(f"\n{'='*80}")
print("R7: 已跳过 - 无客户名/无交易时间的行建议手动匹配")
print("=" * 80)

# --- 第八轮：拆分金额匹配（截图两金额之和 = 模板金额，预存+赠金模式） ---
print(f"\n{'='*80}")
print("R8: 拆分金额匹配（截图两金额之和=模板金额，如预存+赠金）")
print("=" * 80)

r8_total = 0
for src_idx, src_row in df_src.iterrows():
    screenshot = src_row['收款截图']
    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        continue
    ss_text = str(screenshot).strip()
    ss_amounts = extract_amounts_from_text(ss_text)

    if len(ss_amounts) < 2:
        continue

    # 检查任意两数之和是否等于某个未匹配模板行的金额
    for i, a1 in enumerate(ss_amounts):
        for a2 in ss_amounts[i+1:]:
            sum_amt = a1 + a2
            if sum_amt <= 0:
                continue

            # 排除重叠金额：如果存在第三个提取金额c使得a1+c==a2或a2+c==a1，
            # 说明a1和a2是包含关系（如70+30=100），不是独立的拆分
            overlap = False
            for c in ss_amounts:
                if c == a1 or c == a2:
                    continue
                if a1 + c == a2 or a2 + c == a1:
                    overlap = True
                    break
            if overlap:
                continue

            candidates = [idx for idx, r in df_tpl.iterrows()
                          if idx not in already_matched_tpl
                          and is_cell_empty(r['单表'])
                          and r['金额'] == sum_amt
                          and r['金额'] > 0]

            for tpl_idx in candidates:
                fill_tpl(tpl_idx, ss_text, src_idx, 8)
                r8_total += 1
                print(f"  [{r8_total:2d}] {a1}+{a2}={sum_amt} -> 行{tpl_idx+2} (源{src_idx})")

                # 同时检查是否有对应的负数调整行需要填充（仅限无客户名的行）
                for neg_idx, neg_row in df_tpl.iterrows():
                    if neg_idx not in already_matched_tpl and is_cell_empty(neg_row['单表']):
                        if not neg_row['_has_customer']:  # 只填充无客户名的调整行
                            if neg_row['金额'] == -a1 or neg_row['金额'] == -a2:
                                fill_tpl(neg_idx, ss_text, src_idx, 8)
                                r8_total += 1
                                print(f"  [{r8_total:2d}] 负数调整 {-neg_row['金额']} -> 行{neg_idx+2} (与上同源)")

print(f"  R8匹配: {r8_total} 条")

# --- 第九轮：负数调整行继承（优先从配对正数行继承，正负同组） ---
print(f"\n{'='*80}")
print("R9: 负数调整行继承（优先配对正数行，正负是一组）")
print("=" * 80)

r9_total = 0

def find_paired_positive(tpl_idx, neg_amount):
    """查找与负数行配对的正数行（金额互为相反数，行号差≤3，正数在前）"""
    for offset in [-1, -2, -3, 1, 2, 3]:
        candidate = tpl_idx + offset
        if 0 <= candidate < len(df_tpl):
            if df_tpl.at[candidate, '金额'] == -neg_amount:
                return candidate
    return None

# 第一遍：处理无客户名的负数行
unfilled_neg_no_customer = [i for i in df_tpl.index
                if i not in already_matched_tpl
                and is_cell_empty(df_tpl.at[i, '单表'])
                and df_tpl.at[i, '金额'] < 0
                and not df_tpl.at[i, '_has_customer']]

for tpl_idx in unfilled_neg_no_customer:
    neg_amt = df_tpl.at[tpl_idx, '金额']
    # 优先查找配对的就近正数行
    paired_pos = find_paired_positive(tpl_idx, neg_amt)

    if paired_pos is not None and paired_pos in already_matched_tpl:
        # 配对正数行已匹配 → 从配对行继承
        neighbor_ss = df_tpl.at[paired_pos, '单表']
        if not is_cell_empty(neighbor_ss):
            fill_tpl(tpl_idx, str(neighbor_ss), -2, 9)
            r9_total += 1
            print(f"  [{r9_total:2d}] 行{tpl_idx+2} 金额={neg_amt:>6} <- 配对行{paired_pos+2} (正负同组)")
            continue
    elif paired_pos is not None:
        # 配对正数行存在但未匹配 → 跳过，等正数行先匹配，两个一起保持未填充
        continue

    # 无配对正数行 → 用相邻已匹配行
    for offset in [-1, 1, -2, 2]:
        neighbor = tpl_idx + offset
        if 0 <= neighbor < len(df_tpl) and neighbor in already_matched_tpl:
            neighbor_ss = df_tpl.at[neighbor, '单表']
            if not is_cell_empty(neighbor_ss):
                fill_tpl(tpl_idx, str(neighbor_ss), -2, 9)
                r9_total += 1
                print(f"  [{r9_total:2d}] 行{tpl_idx+2} 金额={df_tpl.at[tpl_idx,'金额']:>6} <- 继承行{neighbor+2} (无客户名)")
                break

# 第二遍：处理有客户名的负数行（优先配对，否则同客户验证）
unfilled_neg_with_customer = [i for i in df_tpl.index
                if i not in already_matched_tpl
                and is_cell_empty(df_tpl.at[i, '单表'])
                and df_tpl.at[i, '金额'] < 0
                and df_tpl.at[i, '_has_customer']]

for tpl_idx in unfilled_neg_with_customer:
    tpl_customer = str(df_tpl.at[tpl_idx, '客户']).strip()
    neg_amt = df_tpl.at[tpl_idx, '金额']
    # 优先查找配对的就近正数行
    paired_pos = find_paired_positive(tpl_idx, neg_amt)

    if paired_pos is not None and paired_pos in already_matched_tpl:
        n_customer = str(df_tpl.at[paired_pos, '客户']).strip()
        if n_customer == tpl_customer or not df_tpl.at[paired_pos, '_has_customer']:
            neighbor_ss = df_tpl.at[paired_pos, '单表']
            if not is_cell_empty(neighbor_ss):
                fill_tpl(tpl_idx, str(neighbor_ss), -2, 9)
                r9_total += 1
                print(f"  [{r9_total:2d}] 行{tpl_idx+2} 金额={neg_amt:>6} <- 配对行{paired_pos+2} (正负同组, 同客户={tpl_customer})")
                continue
    elif paired_pos is not None:
        # 配对正数行存在但未匹配 → 跳过
        continue

    # 无配对正数行 → 用相邻已匹配行（需同客户验证）
    for offset in [-1, 1, -2, 2]:
        neighbor = tpl_idx + offset
        if 0 <= neighbor < len(df_tpl) and neighbor in already_matched_tpl:
            n_customer = str(df_tpl.at[neighbor, '客户']).strip()
            if n_customer == tpl_customer or not df_tpl.at[neighbor, '_has_customer']:
                neighbor_ss = df_tpl.at[neighbor, '单表']
                if not is_cell_empty(neighbor_ss):
                    fill_tpl(tpl_idx, str(neighbor_ss), -2, 9)
                    r9_total += 1
                    print(f"  [{r9_total:2d}] 行{tpl_idx+2} 金额={df_tpl.at[tpl_idx,'金额']:>6} <- 继承行{neighbor+2} (同客户={tpl_customer})")
                    break

print(f"  R9匹配: {r9_total} 条")

# --- 第九点五轮：相邻未匹配行金额相加匹配 ---
# 模板中相邻两行都未匹配，金额之和匹配截图提取金额
print(f"\n{'='*80}")
print("R9.5: 相邻未匹配行金额相加匹配")
print("=" * 80)

r95_total = 0
# 收集当前所有未匹配的模板行
unfilled_now = [i for i in df_tpl.index
                if i not in already_matched_tpl
                and is_cell_empty(df_tpl.at[i, '单表'])]

# R9.5 用到的源行：之前所有的未匹配源行（R6 之后的 r6_unmatched 最后流出）
# 从全局来看，用所有还没匹配掉的源行
r95_sources = r6_unmatched  # R6之后的未匹配源

for src_idx in r95_sources:
    src_row = df_src.loc[src_idx]
    screenshot = src_row['收款截图']
    if pd.isna(screenshot) or str(screenshot).strip() in ('nan', ''):
        continue
    ss_text = str(screenshot).strip()
    ss_amounts = extract_amounts_from_text(ss_text)
    if not ss_amounts:
        continue

    found = False
    for amt in ss_amounts:
        # 重新读当前未匹配列表（可能前面已填了一些）
        unfilled_now = [i for i in df_tpl.index
                        if i not in already_matched_tpl
                        and is_cell_empty(df_tpl.at[i, '单表'])]
        # 找相邻两行金额之和等于amt
        for idx in unfilled_now:
            next_idx = idx + 1
            if next_idx not in unfilled_now:
                # 也试间隔1行
                next_idx = idx + 2
            if next_idx in unfilled_now and next_idx < len(df_tpl):
                sum_amt = df_tpl.at[idx, '金额'] + df_tpl.at[next_idx, '金额']
                if sum_amt == amt:
                    fill_tpl(idx, ss_text, src_idx, 9.5)
                    fill_tpl(next_idx, ss_text, src_idx, 9.5)
                    r95_total += 2
                    a1 = df_tpl.at[idx, '金额']
                    a2 = df_tpl.at[next_idx, '金额']
                    print(f"  [{r95_total-1:2d}] 相邻行{idx+2}({a1})+行{next_idx+2}({a2})={sum_amt} 匹配截图金额{amt} (源{src_idx})")
                    found = True
                    break
        if found:
            break

print(f"  R9.5匹配: {r95_total} 条")

# --- 第十轮：负数行单名修正 ---
# 金额为负数的行：单表中同时包含"vip"和"赠"→VIP补赠，否则→已退款
print(f"\n{'='*80}")
print("负数行单名修正: 金额<0 的行根据单表内容区分 VIP补赠 vs 已退款")
print("=" * 80)

neg_fixed = 0
for tpl_idx in sorted(already_matched_tpl):
    amount = df_tpl.at[tpl_idx, '金额']
    if amount >= 0:
        continue
    ss_text = str(df_tpl.at[tpl_idx, '单表'])
    has_vip = bool(re.search(r'vip', ss_text, re.IGNORECASE))
    has_zeng = '赠' in ss_text
    is_61 = bool(re.search(r'(?<!\d)61(?!\d)|六一', ss_text))
    if is_61 and has_zeng:
        df_tpl.at[tpl_idx, '单名'] = "六一补赠"
    elif has_vip and has_zeng:
        df_tpl.at[tpl_idx, '单名'] = "VIP补赠"
    else:
        df_tpl.at[tpl_idx, '单名'] = "已退款"
    neg_fixed += 1
    print(f"  行{tpl_idx+2:<4} 金额={amount:>8} → 单名={df_tpl.at[tpl_idx, '单名']:6s}  | {ss_text[:80]}")

print(f"  负数行修正: {neg_fixed} 条")

# --- 正负配对正数行修正：负数行是补赠 → 正数行改为预存 ---
print(f"\n{'='*80}")
print("正负配对正数行修正")
print("=" * 80)
pair_fix = 0
for tpl_idx in sorted(already_matched_tpl):
    amt = df_tpl.at[tpl_idx, '金额']
    if amt <= 0: continue
    dm = str(df_tpl.at[tpl_idx, '单名'])
    if '预存' in dm: continue
    for offset in [-1, 1, -2, 2]:
        n = tpl_idx + offset
        if 0 <= n < len(df_tpl) and n in already_matched_tpl:
            n_amt = df_tpl.at[n, '金额']; n_dm = str(df_tpl.at[n, '单名'])
            if n_amt == -amt and '补赠' in n_dm:
                new_dm = '六一预存' if '六一' in n_dm else '预存'
                df_tpl.at[tpl_idx, '单名'] = new_dm; pair_fix += 1
                print(f"  行{tpl_idx+2} {dm} -> {new_dm} (配对行{n+2})")
                break
print(f"  正负配对修正: {pair_fix} 条")

# --- 备注退款修正：源数据备注="已退款" → 单名="退款"，单表="/" ---
print(f"\n{'='*80}")
print("备注退款修正: 源数据备注='已退款' → 单名=退款")
print("=" * 80)

refund_count = 0
for src_idx, tpl_idx, rnd in all_matches:
    if src_idx < 0:  # 跳过拆分/继承等非直接匹配
        continue
    remark = str(df_src.loc[src_idx, '备注']).strip()
    if remark != '已退款':
        continue
    old_ss = str(df_tpl.at[tpl_idx, '单表'])[:60]
    df_tpl.at[tpl_idx, '单表'] = '/'
    df_tpl.at[tpl_idx, '单名'] = '退款'
    refund_count += 1
    print(f"  行{tpl_idx+2:<4} 源{src_idx} 原单表={old_ss}")

print(f"  备注退款修正: {refund_count} 条")

# --- 第十轮：同客户多行模板(正+负) + 数据源单条 → 部分退款/已退款 ---
# 模板中同一客户有正负多行，数据源只有一条截图时，一条截图填所有行
# 同时检查未匹配和已匹配的源行：只要该客户模板有正有负且还有未填充行，就用该截图补上
print(f"\n{'='*80}")
print("R10: 同客户多行(正+负) + 数据源单条 → 部分退款/已退款")
print("=" * 80)

r10_total = 0

# 统计每个作者在数据源中的行数
author_src_count = {}
author_src_info = {}  # author -> (src_idx, ss_text)
for src_idx, src_row in df_src.iterrows():
    author = extract_author(src_row['账户'])
    screenshot = src_row['收款截图']
    if not author:
        continue
    author_src_count[author] = author_src_count.get(author, 0) + 1
    if author not in author_src_info:
        if not pd.isna(screenshot) and str(screenshot).strip() not in ('nan', ''):
            author_src_info[author] = (src_idx, str(screenshot).strip())

for author, (src_idx, ss_text) in author_src_info.items():
    # 只处理数据源中只有1条的作者（多条说明是独立交易，不合并）
    if author_src_count.get(author, 0) != 1:
        continue

    # 找模板中该客户所有相关行（已填充 + 未填充）
    all_tpl_rows = []
    unfilled_rows = []
    for i, r in df_tpl.iterrows():
        if match_name(author, r['客户']):
            all_tpl_rows.append(i)
            if i not in already_matched_tpl and is_cell_empty(r['单表']):
                unfilled_rows.append(i)

    # 检查是否有正有负（含已填充+未填充）
    pos_rows_all = [i for i in all_tpl_rows if df_tpl.at[i, '金额'] > 0]
    neg_rows_all = [i for i in all_tpl_rows if df_tpl.at[i, '金额'] < 0]

    if not pos_rows_all or not neg_rows_all:
        continue

    # 1) 填充未填充行
    for idx in unfilled_rows:
        fill_tpl(idx, ss_text, src_idx, 10)
        if df_tpl.at[idx, '金额'] > 0:
            df_tpl.at[idx, '单名'] = "部分退款"
        else:
            df_tpl.at[idx, '单名'] = "已退款"
        r10_total += 1
        print(f"  [{r10_total:2d}] 行{idx+2} 金额={df_tpl.at[idx,'金额']:>6} → 单名={'部分退款' if df_tpl.at[idx,'金额']>0 else '已退款':6s} | 客户={author}")

    # 2) 修正已填充正数行的单名（不管有没有未填充行都检查）
    #    "三角洲"等非预存类型 + 有负同行 → 改为"部分退款"
    for src_idx2, tpl_idx2, rnd in all_matches:
        if src_idx2 < 0:
            continue
        tpl_author = str(df_tpl.at[tpl_idx2, '客户']).strip()
        if match_name(author, tpl_author) and df_tpl.at[tpl_idx2, '金额'] > 0:
            old_dm = df_tpl.at[tpl_idx2, '单名']
            # 排除已经是退款/预存/抽成的（预存+补赠是正常的存赠配对，不是退款）
            if old_dm not in ('部分退款', '已退款', '退款', '预存', '六一预存', '抽成'):
                df_tpl.at[tpl_idx2, '单名'] = '部分退款'
                print(f"  [修正] 行{tpl_idx2+2} 金额={df_tpl.at[tpl_idx2,'金额']:>6}: {old_dm} → 部分退款 | 客户={author}")

print(f"  R10匹配: {r10_total} 条 (含同作者修正)")

# --- 第十一轮：无客户名行重分配 ---
# 对于无客户名+无交易时间的模板行，如果填充它的源行也被用于其他有客户名的行，
# 优先换为未被匹配过的源行（同样的截图金额），避免一条源数据被重复使用
print(f"\n{'='*80}")
print("R11: 无客户名行重分配 — 已被占用的源行换为未匹配源行")
print("=" * 80)

r11_total = 0

# 找所有"无客户名+无交易时间"的已填充模板行
no_cust_filled = [i for i in df_tpl.index
                  if i in already_matched_tpl
                  and not df_tpl.at[i, '_has_customer']
                  and not df_tpl.at[i, '_has_time']]

# 找所有未被匹配的源行及其截图金额
unmatched_src_amounts = {}  # amount -> [(src_idx, ss_text), ...]
for src_idx in df_src.index:
    if src_idx in set(x[0] for x in all_matches if x[0] >= 0):
        continue
    ss = df_src.loc[src_idx, '收款截图']
    if pd.isna(ss) or str(ss).strip() in ('nan', ''):
        continue
    ss_text = str(ss).strip()
    amounts = extract_amounts_from_text(ss_text)
    for amt in amounts:
        if amt not in unmatched_src_amounts:
            unmatched_src_amounts[amt] = []
        unmatched_src_amounts[amt].append((src_idx, ss_text))

# 统计每个源行被使用的次数
src_usage = {}
for s, t, r in all_matches:
    if s >= 0:
        src_usage[s] = src_usage.get(s, 0) + 1

for tpl_idx in no_cust_filled:
    tpl_amt = df_tpl.at[tpl_idx, '金额']

    # 找这个模板行对应的源行
    matched_src_idx = None
    for s, t, r in all_matches:
        if t == tpl_idx and s >= 0:
            matched_src_idx = s
            break
    if matched_src_idx is None:
        continue

    # 这个源行只用了1次 → 不重复，跳过
    if src_usage.get(matched_src_idx, 0) <= 1:
        continue

    # 检查该源行是否也用于有客户名的模板行（被"占用"）
    committed = False
    src_author = extract_author(df_src.loc[matched_src_idx, '账户'])
    for s, t, r in all_matches:
        if s == matched_src_idx and t != tpl_idx:
            if df_tpl.at[t, '_has_customer']:
                committed = True
                break

    if not committed:
        continue

    # 找未匹配源行中金额相同的替代品
    if tpl_amt not in unmatched_src_amounts or not unmatched_src_amounts[tpl_amt]:
        continue

    alt_src_idx, alt_ss_text = unmatched_src_amounts[tpl_amt][0]
    unmatched_src_amounts[tpl_amt] = unmatched_src_amounts[tpl_amt][1:]  # 移除已用的

    # 替换模板单表/单名
    old_ss = str(df_tpl.at[tpl_idx, '单表'])[:60]
    df_tpl.at[tpl_idx, '单表'] = alt_ss_text
    df_tpl.at[tpl_idx, '单名'] = determine_danming(alt_ss_text)

    # 更新 all_matches 中的源行索引，轮次改为11
    for j, (s, t, r) in enumerate(all_matches):
        if t == tpl_idx:
            all_matches[j] = (alt_src_idx, tpl_idx, 11)
            break

    src_usage[matched_src_idx] -= 1
    src_usage[alt_src_idx] = src_usage.get(alt_src_idx, 0) + 1

    r11_total += 1
    print(f"  [{r11_total:2d}] 行{tpl_idx+2} 金额={tpl_amt:>6}: 源{matched_src_idx}→源{alt_src_idx}")
    print(f"        旧: {old_ss}")
    print(f"        新: {alt_ss_text[:80]}")

print(f"  R11重分配: {r11_total} 条")

# ==================== 4. 统计 ====================
r_counts = {}
for rnd in range(1, 10):
    r_counts[rnd] = len([x for x in all_matches if x[2] == rnd])
r_counts[1.5] = len([x for x in all_matches if x[2] == 1.5])
r_counts[4.2] = len([x for x in all_matches if x[2] == 4.2])
r_counts[4.3] = len([x for x in all_matches if x[2] == 4.3])
r_counts[4.5] = len([x for x in all_matches if x[2] == 4.5])
r_counts[5.5] = len([x for x in all_matches if x[2] == 5.5])
r_counts[5.75] = len([x for x in all_matches if x[2] == 5.75])
r_counts[9.5] = len([x for x in all_matches if x[2] == 9.5])
r_counts[10] = len([x for x in all_matches if x[2] == 10])
r_counts[11] = len([x for x in all_matches if x[2] == 11])
total = len(all_matches)

print("\n" + "=" * 80)
print("匹配统计")
print("=" * 80)
print(f"总计: {total} 条 (R1={r_counts[1]} R1.5={r_counts[1.5]} R2={r_counts[2]} R3={r_counts[3]} R4={r_counts[4]} R4.2={r_counts[4.2]} R4.3={r_counts[4.3]} R4.5={r_counts[4.5]} R5={r_counts[5]} R5.5={r_counts[5.5]} R5.75={r_counts[5.75]} R6={r_counts[6]} R7={r_counts[7]} R8={r_counts[8]} R9={r_counts[9]} R9.5={r_counts[9.5]} R10={r_counts[10]} R11={r_counts[11]})")
print(f"模板已填充: {len(already_matched_tpl)} / {len(df_tpl)} 行")
print(f"模板未填充: {len(df_tpl) - len(already_matched_tpl)} 行")

# 未匹配源行
matched_src = set(x[0] for x in all_matches if x[0] >= 0)
unmatched_src = [i for i in df_src.index if i not in matched_src]
if unmatched_src:
    print(f"\n未匹配数据源行 ({len(unmatched_src)}条):")
    for src_idx in unmatched_src:
        row = df_src.loc[src_idx]
        author = extract_author(row['账户'])
        amt = row['充值金额']
        ss = str(row['收款截图'])[:120] if not pd.isna(row['收款截图']) else "N/A"
        src_time = row['充值日期']
        ts = src_time.strftime('%H:%M') if not pd.isna(src_time) else 'N/A'
        print(f"  [{src_idx:>2}] 时间={ts} 作者={author or 'N/A':20s} 金额={amt:>6} | {ss}")

# 未填充模板行
unfilled = [i for i in df_tpl.index if i not in already_matched_tpl]
if unfilled:
    print(f"\n模板未填充行 ({len(unfilled)}条):")
    for tpl_idx in unfilled:
        row = df_tpl.loc[tpl_idx]
        print(f"  行{tpl_idx+2:>3} 金额={row['金额']:>8} 客户={str(row['客户']):20s} 时间={str(row['交易时间'])}")

# ==================== 5. 导出 ====================
df_tpl_output = df_tpl.drop(columns=['_交易时间_dt', '_has_time', '_has_customer'], errors='ignore')

output_path = out_file
try:
    df_tpl_output.to_excel(output_path, index=False, engine='openpyxl')
    print(f"\n结果已导出到: {output_path}")
except PermissionError:
    output_path2 = out_file.replace(".xlsx", "_v2.xlsx")
    df_tpl_output.to_excel(output_path2, index=False, engine='openpyxl')
    print(f"\n原文件被占用，结果已导出到: {output_path2}")

print(f"\n单名分布:")
print(df_tpl['单名'].value_counts(dropna=False).to_string())

# 完整列表
print(f"\n{'='*80}")
print("全部已填充行（按模板行号排序）：")
print("=" * 80)
for src_idx, tpl_idx, rnd in sorted(all_matches, key=lambda x: x[1]):
    row = df_tpl.loc[tpl_idx]
    ss = str(row['单表'])[:80]
    label = f"源{src_idx}" if src_idx >= 0 else "拆分"
    print(f"  行{tpl_idx+2:<4} R{rnd} [{label:5s}] 客户={str(row['客户']):22s} 金额={row['金额']:>8}  单名={row['单名']:4s}  {ss}")
