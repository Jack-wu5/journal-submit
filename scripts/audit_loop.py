#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
通用投稿稿件格式自检（17类检查，R1-R19，R5/R8 已移除）

固化自2026-10-29~11-03两篇实稿的自检实践。通用化改造说明：
原版为第一稿硬编码版（文件路径/地名锚点/作者字段/表引出语/缩写检查均写死），
不可直接复用于新稿——本版将稿件专属项参数化，格式通用项保留。
R5/R8 已在通用化时移除，编号保留原位（防止外部引用错位）。

用法：
    python audit_loop.py <稿件.docx> [--must-contain 词1,词2] [--refs-min 10]
                         [--refs-max 14] [--chars-min 3800] [--chars-max 8000]
                         [--min-cites 8] [--spoken-density 2.0]

--must-contain：稿件专属必含词（地名/机构锚点、作者简介要素、表引出语等，逗号分隔）
--spoken-density：R19 语体标记密度上限（每千字，默认 2.0；超阈值说明全文语体偏移）
退出码：0=全部PASS  1=有FAIL  2=文件/参数错误
原则：FAIL先甄别真伪再动稿——工具也会误报（协议名≠缩写、文献条目编号≠漏上标）。

⚠ R17/R19 只查"显性口语标记"，查不了全部语体问题（换说法、句子节奏、段落组织都会漏）。
  这两项是提示层，科技语体的最终判断靠 quality-control.md 内容一致性通读第 16 项的语义通读。

⚠ 参数来源提醒（2026-11-23 血案）：--abs-min/--abs-max（摘要字数）、--refs-min/max、
--chars-min/max 等数字必须从**官网原始稿约**核对后填写，不能照抄第三方截图或凭印象。
血案：把官网"摘要150-300字"误录为"300-350字"，自检参数也照错数字设，成稿327字超标
却全 PASS。工具只按给定参数检查，参数错了工具看不出来——填参数前先回官网原文核对。

v1.3.4 修正（均为实测复现的误报/漏检）：
  R2 摘要识别覆盖"摘要标题独立成段"的排法（旧版会算出负字数）；
  R2 新增英文摘要提示项 [INFO]（存在性 + 篇幅量级，不计入 FAIL、不影响退出码）；
  R3/R7/R16 跳过年份写法（[2016-2020]、[2020]），不再把年份当引用编号；
  R6 单位表补 km/kg/kWh/kN/MPa/Hz/dB/min（单字母单位与中文单位刻意不收，避免型号误报）；
  R9 文献条目只在「参考文献」区内抓（旧版扫全文，正文 [n] 开头段落会被当文献）；
  R9 类型标识补全 GB/T 7714-2015 全集（[R]/[P]/[DB]/[CP]/[A]/[CM]/[DS]）；
  R9 期刊类尾部接受文章号与 DOI 收尾（旧版只认"数字-数字."，与 2.5 硬规则第 5 条冲突）；
  R10 只认 1–30 的编号且编号后非年月日季周期（旧版把"2025 年 3 月…"当一级标题）。

v1.3.5 修正（v1.3.4 反向验证时发现的两处边界）：
  R2 英文摘要补"Abstract 标题独立成段"的排法；只认同行带冒号或整段只有标题两种形态，
      避免把正文里以 Abstract 开头的句子误判成摘要；
  R9 页码区间连接符放宽到 － — ~ ～（旧版只认 - 与 –，15～22 会被误报"缺页码"），
      放宽后非半角连接符另打 [INFO] 提示，不计入 FAIL、不影响退出码。

v1.3.6 修正（同源缺陷：各检查各写字面正则，合法变体被整条跳过）：
  方括号形态统一归一 —— 半角 [ ] 与全角 ［ ］、类型字母大小写、括号内空格、
      引用组内的非半角连接符/顿号，一律先识别为同一形态再判定；
  R9 期刊类改用 J_TYPE_RE 认复合标识（旧版字面 '[J]' 使 [J/OL] 整条跳过，
      同样格式错误写成 [J] 报 FAIL、写成 [J/OL] 却全 PASS）；
  R3/R7/R16 共用 CITE_GROUP_RE（旧版 R3 含 \s、R7/R16 不含，[1, 2] 被 R7/R16 漏读，
      漏读被呈现成"上标 0 个"）；
  R3 新增「引用标注可识别」子检查 —— 正文与文献表均解析不到编号时显式 FAIL，
      旧版空集比较会让两个方向都静默 PASS；
  非规范写法（全角括号/小写类型/括号内空格/非半角连接符）统一打 [INFO]，
      判定合法、不计入 FAIL、不影响退出码，17 类口径不变。

v1.3.8 修正（v1.3.7 复检发现的回归与既有问题，并新增回归基线 tests/regression.py）：
  R19 统计范围 —— v1.3.7 把独立成段的 Abstract 当终止条件，而它在正文之前，
      中文正文整段被丢弃（实测 307 字只统计到 71 字，R19 永远 SKIP）；
      改为「跳过英文块」而非终止，题目/中文摘要/中文关键词/各级标题移出分母；
  类型标识判据重做 —— v1.3.6 无位置约束、v1.3.7 后置约束过严，两版都选错判据；
      真正能区分的是「标识之后还有没有出版项要素」（年份/URL/出版地冒号），
      实测 15 条合法零漏判、6 条无标识零误认；
  文献区标题识别改归一化 —— 旧版死字符串白名单，「参 考 文 献」「references」
      「参考文献（References）」漏判，连锁炸 R3/R7/R15/R9 四个检查；
  R10 补量词排除 —— 「5 种材料参与比较。」等正文句被当一级标题；
  R18 图题识别收紧 + 引用形态放宽 —— 正文句被当表题；「由图1可知」等七八种
      常见说法旧版全部漏判；
  R2 摘要判据改「有无冒号」—— 旧版按「≥20 字」判断，短摘要被误判为独立成段；
  R2 关键词补独立成段；R9 期刊类年份前不限于逗号；
  R3 新增「文献编号无重复」—— 旧版集合去重，两个 [2] 完全静默；
  R15 半角括号与引号纳入 —— R1 配对只统计全角。

v1.3.7 修正（v1.3.6 复检发现的回归与既有问题）：
  R9 类型标识加位置约束 —— v1.3.6 放宽形态后 TYPE_RE/PURE_FILE_RE/J_TYPE_RE/ELEC_RE
      都是全文 search，条目里任意位置的 [s]/[a]/[ j ]/[n]/[p] 被当成类型标识。
      实测同一份稿 v1.3.5 正确报"缺类型标识"，v1.3.6 漏检放行，同时多出两条误报。
      现要求标识后必须紧跟句点或 //（GB/T 7714 类型标识紧跟题名、以句点收尾）；
  R19 统计范围补"标题独立成段" —— 旧版只认带冒号的 Abstract，独立成段时英文摘要
      被计入中文正文分母，实测稀释 235 字、密度腰斩；
  R2 关键词改用正则 —— 旧版只认 startswith('关键词')，"关 键 词："识别为 0 个；
  R10 补无空格标题写法 —— "1.引言""2、框架"旧版整条漏读，一级标题序列残缺误报；
  R7/R14 改用 iter_inner_content 遍历 —— 旧版只走 p.runs，标注包在超链接里时
      文本与标志长度不一致而整段跳过，与 R3（用 p.text）口径不一。
"""
import re
import sys
import argparse
from pathlib import Path

from docx import Document


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--must-contain', default='')
    ap.add_argument('--refs-min', type=int, default=10)
    ap.add_argument('--refs-max', type=int, default=14)
    ap.add_argument('--chars-min', type=int, default=3800)
    ap.add_argument('--chars-max', type=int, default=8000)
    ap.add_argument('--min-cites', type=int, default=8)
    ap.add_argument('--abs-min', type=int, default=0)
    ap.add_argument('--abs-max', type=int, default=250)
    ap.add_argument('--allow-half-punct', action='store_true',
                    help='允许中文区半角标点（默认检查全角，个别刊例外的放行开关）')
    ap.add_argument('--spoken-density', type=float, default=2.0,
                    help='R19 语体标记密度上限（每千字，默认 2.0）')
    args = ap.parse_args()

    if not Path(args.docx).exists():
        print(f"文件不存在: {args.docx}")
        sys.exit(2)

    d = Document(args.docx)
    paras = [p for p in d.paragraphs if p.text.strip()]
    full = '\n'.join(p.text for p in paras)
    tbl_text = '\n'.join(c.text for t in d.tables for row in t.rows for c in row.cells)
    allt = full + '\n' + tbl_text
    issues = []

    # 文献区标题识别。R3/R7/R14/R15/R18/R19 共用，避免某处漏判
    # 把文献表误当正文（会造成虚引检测失效、上标误报等连锁错误）。
    # v1.3.8：旧版是死字符串白名单，「参 考 文 献」（中文期刊常见排法）、
    #   「references」小写、「参考文献（References）」中英并列全部漏判。
    #   漏判会连锁炸四个检查：R3 报缺文献、R7 报非上标、R15 报文献区半角标点、
    #   R9 退回全文扫描。改为归一化后比对：去全部空白（含全角空格）、去尾部括号注记、
    #   英文大小写不敏感。
    def is_ref_heading(text):
        t = text.strip().rstrip('：:').strip()
        t = re.sub(r'[\s　]', '', t)
        t = re.sub(r'[（(][^）)]*[）)]$', '', t)
        return t.lower() in ('参考文献', 'references', 'reference', 'bibliography')

    # 方括号内 ≥1900 的数字一律视为年份/编号写法（[2016-2020]、[2020]），不是引用标注。
    # 引用序号通常 < 100，年份写法若被当成引用，会连锁造成 R3「缺文献」、R7「漏上标」误报。
    YEAR_MIN = 1900

    # v1.3.6：方括号形态统一归一。
    # 旧版各检查各写字面正则，只认半角 [ ]、大写类型字母、括号内无空格，
    # 遇到 ［1］、[j]、[J/OL ]、[1, 2] 这类合法变体就整条跳过 —— 同一处格式错误
    # 换个写法就能蒙混过关。这里把形态差异收敛到一处，判定口径保持不变。
    BR_L, BR_R = r'[\[［]', r'[\]］]'
    # 引用标注组：[1] / [1,2] / [1，2] / [1、2] / [1-3] / [1 - 3]，半角全角括号均认
    CITE_GROUP_RE = re.compile(BR_L + r'([\d,，、\-－–—\s]+)' + BR_R)
    # 相邻独立标注：[1][2]（R16 合并规范用）
    CITE_ADJ_RE = re.compile(BR_L + r'(\d+)' + BR_R + r'\s*' + BR_L + r'(\d+)' + BR_R)
    # 文献条目起始序号：[1] / ［1］ / [ 1 ]
    ENTRY_RE = re.compile(r'^\s*' + BR_L + r'\s*(\d+)\s*' + BR_R)
    # 访问日期 [YYYY-MM-DD]，括号全角半角均认
    ACCESS_DATE_RE = re.compile(BR_L + r'\s*\d{4}-\d{2}-\d{2}\s*' + BR_R)

    # v1.3.8：类型标识改用「出版项要素」锚定。
    # v1.3.6 放宽形态后无位置约束，条目里任意位置的 [s]/[a]/[ j ] 都被当类型标识；
    # v1.3.7 加后置约束「标识后须紧跟句点或 //」，又误报了合法写法 ——
    # 「题名[J] 刊名」「题名[J], 刊名」「题名[EB/OL] (2018-03-20)」在真实稿件里很常见。
    # 两版都选错了判据：真正能区分的不是「标识后跟什么标点」（句末方括号天然跟句点），
    # 而是「标识之后还有没有出版项要素」—— 年份 / URL / 出版地冒号。
    # 句末的正文方括号（参见附录 [a]. / 详见 [p]. / 样本量 [n] 为 120）之后没有这些要素。
    # 实测 15 条合法条目零漏判、6 条无标识条目零误认。
    PUB_AFTER = r'(?=.*?(?:(?:19|20)\d{2}|https?://|[：:]\s*\S))'
    TYPE_RE = re.compile(
        BR_L + r'\s*(?:DB|CP|EB|CM|DS|M|C|N|J|D|R|S|P|A|Z)'
        r'(?:\s*/\s*[A-Z]+)*\s*' + BR_R + PUB_AFTER, re.I)
    # 纯 [S]/[Z]/[M]（不含 /OL 等载体标识）
    PURE_FILE_RE = re.compile(BR_L + r'\s*(?:S|Z|M)\s*' + BR_R + PUB_AFTER, re.I)
    # 期刊类标识：[J] / [J/OL] / [J / OL]
    J_TYPE_RE = re.compile(BR_L + r'\s*J(?:\s*/\s*[A-Z]+)*\s*' + BR_R + PUB_AFTER, re.I)
    # 电子资源标识：含 /OL 载体
    ELEC_RE = re.compile(
        BR_L + r'\s*(?:DB|CP|EB|CM|DS|M|C|N|J|D|R|S|P|A|Z)'
        r'(?:\s*/\s*[A-Z]+)*\s*/\s*OL\s*' + BR_R + PUB_AFTER, re.I)

    def _parse_inner(inner):
        """解析标注内部编号，返回 (编号列表, 是否含范围写法)。跳过年份写法。"""
        nums, has_range = [], False
        for part in re.split(r'[,，、]', inner):
            part = part.strip()
            if not part:
                continue
            rng = re.match(r'^(\d+)\s*[\-－–—]\s*(\d+)$', part)
            if rng:
                a, b = rng.group(1), rng.group(2)
                if int(a) >= YEAR_MIN or int(b) >= YEAR_MIN:
                    continue  # 年份区间，非引用
                has_range = True
                nums.extend(range(int(a), int(b) + 1))
            elif part.isdigit():
                if int(part) >= YEAR_MIN:
                    continue  # 年份，非引用
                nums.append(int(part))
        return nums, has_range

    def check(name, cond, msg=''):
        status = 'PASS' if cond else 'FAIL'
        print(f"[{status}] {name}" + (f' — {msg}' if msg and not cond else ''))
        if not cond:
            issues.append(f"{name}: {msg}")

    def heading_match(t):
        """返回标题匹配对象；非标题返回 None。
        v1.3.7：补「1.引言」「1．引言」「2、框架」这类无空格写法。
        旧版要求编号后必须是空白，"1.引言"/"2、框架"整条漏读 → 一级标题序列残缺误报。
        (?!\d) 排除 "2 020 年" 这类数字串被拆开误认。
        """
        m = re.match(r'^(\d{1,2})(?:\.\d{1,2})?(?:\s+|[.．、]\s*)(?!\d)(\S)', t)
        if not m:
            return None
        if int(m.group(1)) > 30:
            return None
        # v1.3.8：量词排除表扩充。
        # 旧版只有「年月日季周期间」，于是「5 种材料参与比较。」「30 个样本纳入分析。」
        # 「15 万元投资规模。」「3 类方案」「12 组试验」「8 台设备」全被判为一级标题，
        # 实测一级标题序列被冲成 [0, 1, 5, 30, 15, 2] 而误报 FAIL。
        if m.group(2) in '年月日季周期间种个元件类组台项条次批次倍度份名位套件辆根米万千百十亿':
            return None
        # 段首带小数的数值（「25.3 kV 牵引供电。」「13.5 万元。」）是正文，不是标题
        if re.match(r'^\d{1,2}[.．]\d', t):
            return None
        return m

    # R1 低级错误模式
    for pat, name in [(r'(的的|了了|是是|在在|和和|了着)', '叠字'),
                      (r'([，。；：、])\1', '双标点'), (r'“\s*”', '空引号')]:
        m = re.findall(pat, allt)
        check(f'R1 {name}', not m, str(m[:3]))
    check('R1 引号配对', allt.count('“') == allt.count('”'),
          f"左{allt.count('“')}右{allt.count('”')}")
    check('R1 括号配对', allt.count('（') == allt.count('）'))

    # R2 摘要/关键词/字数
    # 摘要识别要覆盖两种排法：①「摘要：正文」同一段；②「摘要」独立成标题、正文在下一段。
    # 旧写法只取 startswith('摘') 的第一段，遇到②会取到标题行并按兜底减 5 算出负字数。
    # v1.3.8：判据由「rest 长度 ≥20」改为「标题后是否带冒号」——
    #   旧判据会把「摘要：目的明确，方法得当。」（10 字）误判为标题独立成段，
    #   转而去取下一段，实测取到的是「0 引言」，字数检查失去意义。
    #   真正的区分特征是：带冒号 = 同行；不带冒号且 rest 为空 = 独立成段。
    abs_body, abs_hit = '', False
    for i, p in enumerate(paras):
        t = p.text.strip()
        m = re.match(r'^摘\s*要\s*([：:])?\s*(.*)$', t)
        if not m:
            continue
        abs_hit = True
        rest = m.group(2).strip()
        if m.group(1) or rest:  # 带冒号，或无冒号但同行有内容 → 同行
            abs_body = rest
        else:  # 整段只有「摘要」标题 → 取其后第一段有实质内容的文字
            for q in paras[i + 1:i + 4]:
                qt = q.text.strip()
                if qt and not re.match(r'^关\s*键\s*词', qt) and not is_ref_heading(qt):
                    abs_body = qt
                    break
        break
    n_abs = len(re.sub(r'\s', '', abs_body))
    if abs_hit and n_abs > 0:
        check(f'R2 摘要{args.abs_min}-{args.abs_max}字',
              args.abs_min <= n_abs <= args.abs_max, f'当前{n_abs}字')
    else:
        check('R2 存在摘要', False, '未找到「摘要」段，或摘要标题后无正文')
    # v1.3.8：关键词补「标题独立成段」排法（与摘要同一坑，摘要那侧 v1.3.4 已修）。
    # 旧版只认带冒号的同行写法，「关键词」单独一行时识别为 0 个。
    kw = ''
    for i, p in enumerate(paras):
        t = p.text.strip()
        m = re.match(r'^关\s*键\s*词\s*([：:])?\s*(.*)$', t)
        if not m:
            continue
        rest = m.group(2).strip()
        if m.group(1) or rest:
            kw = rest
        else:
            for q in paras[i + 1:i + 3]:
                qt = q.text.strip()
                if qt and not is_ref_heading(qt):
                    kw = qt
                    break
        break
    nkw = kw.count('；') + kw.count(';') + 1 if kw else 0
    check('R2 关键词3-5个', 3 <= nkw <= 5, f'当前{nkw}个')
    body_chars = len(re.sub(r'\s', '', allt))
    check(f'R2 总字符{args.chars_min}-{args.chars_max}',
          args.chars_min <= body_chars <= args.chars_max, f'当前{body_chars}')

    # R2 英文摘要（v1.3.4 新增，提示项，不计入 FAIL、不影响退出码）
    # 中英摘要是否逐句同步只能人工核对；脚本只做存在性与篇幅量级粗判，
    # 用来拦住"改了中文摘要、英文摘要还是旧版"这类漏到交付的问题。
    # v1.3.5：补"Abstract 标题独立成段"的排法（与中文摘要同一坑）。
    # 只认两种形态，避免把正文里以 Abstract 开头的句子误判成摘要：
    #   A 同行且带冒号；B 整段只有标题（可带句点），正文在下一段。
    en_abs = ''
    for i, p in enumerate(paras):
        t = p.text.strip()
        m_inline = re.match(r'^(?:Abstract|ABSTRACT)\s*[：:]\s*(.+)$', t)
        if m_inline:
            en_abs = m_inline.group(1).strip()
            break
        if re.match(r'^(?:Abstract|ABSTRACT)\s*[.．]?\s*$', t):
            for q in paras[i + 1:i + 4]:
                qt = q.text.strip()
                if qt and not re.match(r'^Key\s*words', qt, re.I) and not is_ref_heading(qt):
                    en_abs = qt
                    break
            break
    if not en_abs:
        print('[INFO] R2 英文摘要 — 未发现 Abstract 段（该刊不要求英文摘要时可忽略）')
    else:
        en_words = len(re.findall(r'[A-Za-z][A-Za-z\-]*', en_abs))
        if n_abs > 0:
            ratio = en_words / n_abs
            note = '' if 0.35 <= ratio <= 1.5 else '  ← 篇幅量级与中文摘要明显不符，疑为旧版未同步'
            print(f'[INFO] R2 英文摘要 — {en_words} 词 / 中文摘要 {n_abs} 字（比值 {ratio:.2f}）{note}')
        else:
            print(f'[INFO] R2 英文摘要 — {en_words} 词（中文摘要未识别，无法比对）')

    # R3 引用标注双向对应
    # 关键：cited 只能从正文区抓。若把文献表也计入，文献表自带的 [n] 会被误认成
    # 正文引用，导致「列了文献但正文没引」的虚引检测永久 PASS（实测假阴性）。
    # 正文区 = 首次出现「参考文献」行之前的段落；之后为文献区。
    body_for_cite, ref_start = [], False
    for p in paras:
        if is_ref_heading(p.text):
            ref_start = True
            continue
        if not ref_start:
            body_for_cite.append(p.text)
    body_cite_text = '\n'.join(body_for_cite)

    def parse_cite_nums(s):
        """解析 [2] / [2-4] / [2,3] / [2,3,5-7] 为编号集合。
        审稿规范要求连续引用合并标注（[2][3]→[2,3]、[2][3][4]→[2-4]）；
        旧正则只认 [n] 与 [n-m]，遇 [2,3] 会整段漏读，造成虚引误判。
        v1.3.4：跳过年份写法（[2016-2020]、[2020]），避免把年份当引用编号。
        v1.3.6：改用 CITE_GROUP_RE，与 R7/R16 共用同一形态口径
                （旧版 R3 含 \s、R7/R16 不含，[1, 2] 会被后两者漏读）。"""
        nums = set()
        for m in CITE_GROUP_RE.finditer(s):
            got, _ = _parse_inner(m.group(1))
            nums.update(got)
        return nums

    cited = parse_cite_nums(body_cite_text)
    # v1.3.8：文献编号按出现顺序收进列表，另留集合供子集比较。
    # 旧版只收集合，两个 [2] 被去重成 1 个 —— R3「编号连续」反而 PASS，
    # 重复编号完全静默；同时 R3 报「未被引用: [2]」，文案指向正文没引，真实原因是编号重复。
    refnum_list, in_refs = [], False
    for p in paras:
        if is_ref_heading(p.text):
            in_refs = True
            continue
        if in_refs:
            m = ENTRY_RE.match(p.text.strip())
            if m:
                refnum_list.append(int(m.group(1)))
    refnums = set(refnum_list)
    # v1.3.6 新增：两侧都解析不到编号时，两个方向的子集比较都是空集比较 → 静默 PASS。
    # 全角括号/异常写法会让 R3 整条失效而不报错，故显式拦住。
    check('R3 引用标注可识别', bool(cited) or bool(refnums),
          '正文与文献表均未解析到任何引用编号（R3 双向检查实际未生效）；'
          '若使用全角 ［］ 等非常规写法，请改为半角 [ ]')
    check('R3 正文引用⊆文献表', cited <= refnums, f'缺文献: {sorted(cited - refnums)}')
    check('R3 文献表⊆正文引用', refnums <= cited, f'未被引用: {sorted(refnums - cited)}')
    check('R3 文献编号连续', sorted(refnums) == list(range(1, len(refnums) + 1)),
          f'{sorted(refnums)}')
    dup = sorted({x for x in refnum_list if refnum_list.count(x) > 1})
    check('R3 文献编号无重复', not dup, f'重复编号: {dup}')

    # R4 表格完整
    for i, t in enumerate(d.tables, 1):
        empty = [(r, c) for r, row in enumerate(t.rows)
                 for c, cell in enumerate(row.cells) if not cell.text.strip()]
        check(f'R4 表{i}无空单元格', not empty, str(empty))
        check(f'R4 表{i}行列≥2', len(t.rows) >= 2 and len(t.columns) >= 2)

    # R6 数字单位空格规范
    # v1.3.4 扩充单位表：补 km/kg/kWh/kN/MPa/Hz/dB/min（多字母或强特征单位）。
    # 刻意不收单字母单位（m/g/t/s/h/V/A/L）：车号与型号（CRH5A、HXD3B、DC600V）会误报；
    # 也不收中文单位（元/万元）与 %：中文惯例数字与汉字单位之间不加空格，% 另有"多空格"检查。
    for pat, name in [(r'\d(?:ms|mm|cm|km|kg|kWh|kN|kVA|kV|kW|MW|MPa|Pa|Hz|dB|min|℃)(?![a-zA-Z])',
                       '单位前缺空格'),
                      (r'\d %', '百分号前多空格')]:
        m = re.findall(pat, allt)
        check(f'R6 {name}', not m, str(m[:5]))

    # R7 引用标注上标渲染（仅正文区；文献条目编号不算）
    # 兼容引用与正文混排在同一 run、或 [n] 被切成多个 run 的情况：
    # 逐 run 展开成「字符→是否上标」的标志串，再按 [n] 在段中的位置取对应标志。
    # v1.3.7：改用 iter_inner_content 遍历 —— 旧版只走 p.runs，标注被包在超链接里时
    #   （如引用链接到 DOI）文本与标志长度不一致而整段跳过，R3 用 p.text 却能读到，
    #   两处口径不一，R7 会报"未识别到任何引用标注"并把原因指向全角括号。
    def iter_runs(p):
        for item in p.iter_inner_content():
            if hasattr(item, 'runs'):
                for r in item.runs:
                    yield r
            else:
                yield item

    def char_sup_flags(p):
        flags = []
        for r in iter_runs(p):
            flags.extend([bool(r.font.superscript)] * len(r.text or ''))
        return flags

    sup_ok, sup_bad, in_refs_zone = 0, 0, False
    for p in paras:
        if is_ref_heading(p.text):
            in_refs_zone = True
        if in_refs_zone:
            continue
        text = ''.join(r.text or '' for r in iter_runs(p))
        flags = char_sup_flags(p)
        if len(flags) != len(text):
            continue
        for m in CITE_GROUP_RE.finditer(text):
            nums, _ = _parse_inner(m.group(1))
            if not nums:
                continue  # 年份写法不是引用标注，不参与上标检查
            seg = flags[m.start():m.end()]
            if seg and all(seg):
                sup_ok += 1
            else:
                sup_bad += 1
    # v1.3.6：漏读与"真的没上标"必须区分开，否则使用者会去查格式而查不出原因
    if sup_ok == 0 and sup_bad == 0:
        check('R7 引用标注上标渲染', False,
              '未识别到任何引用标注（标注可能用了全角括号等非常规写法，或正文区为空），无法判断上标渲染')
    else:
        check('R7 引用标注上标渲染', sup_bad == 0 and sup_ok >= args.min_cites,
              f'上标{sup_ok}个, 非上标{sup_bad}个')

    # R14 文献表序号不得上标（2026-11-23 踩坑固化）
    # R7 故意跳过文献区，但若生成脚本用同一函数处理正文与文献表，会把 [n] 一并转上标，
    # 而 R7 看不见 → 自检全 PASS 却带着错误交付。此检查专补该盲区：文献表里的
    # [n] 是 GB/T 7714 的序号（正文格式），不是引用标注，必须为非上标。
    ref_super_bad = 0
    ref_entries = 0
    in_refs_zone = False
    for p in paras:
        if is_ref_heading(p.text):
            in_refs_zone = True
            continue
        if not in_refs_zone:
            continue
        if not ENTRY_RE.match(p.text.strip()):
            continue
        ref_entries += 1
        text = ''.join(r.text or '' for r in iter_runs(p))
        flags = char_sup_flags(p)
        m = ENTRY_RE.match(text)
        if m and len(flags) == len(text) and any(flags[m.start():m.end()]):
            ref_super_bad += 1
    check('R14 文献表序号非上标', ref_super_bad == 0,
          f'文献{ref_entries}条, 序号误上标{ref_super_bad}条')

    # R15 中文区标点全角（2026-11-23 踩坑固化，可用 --allow-half-punct 关闭）
    # 中文正文/摘要/关键词/标题里的逗号、分号、冒号应为全角（GB/T 15834，
    # 中文科技期刊通行规范）。生成脚本默认用半角标点易踩坑，而 R1~R14 都不查此项。
    # 英文摘要、Key words、参考文献著录（GB/T 7714 用半角）、英文图题表题不在此检查范围。
    if not args.allow_half_punct:
        half_bad = []
        in_refs_zone = False
        for p in paras:
            t = p.text.strip()
            if is_ref_heading(t):
                in_refs_zone = True
                continue
            if in_refs_zone:
                continue
            if t.startswith(('Abstract:', 'Key words:', 'Keywords:', 'KeyWords:',
                             'Fig.', 'Tab.', 'Table ', 'http')):
                continue
            # 只在该段确实含中文时检查
            if not re.search(r'[\u4e00-\u9fff]', t):
                continue
            # v1.3.8：半角括号与半角引号纳入检查。
            # 旧版只查 [,;:]，而 R1 的括号/引号配对只统计全角（）与“”，
            # 于是中文正文里的半角 () 与 "" 落在所有检查之外。
            for m in re.finditer(r'[,;:()"]', t):
                i = m.start()
                prev = t[i-1] if i > 0 else ''
                nxt = t[i+1] if i+1 < len(t) else ''
                prev_cn = bool(re.match(r'[\u4e00-\u9fff]', prev))
                next_cn = bool(re.match(r'[\u4e00-\u9fff]', nxt))
                if prev_cn or next_cn:
                    half_bad.append(t[max(0, i-10):i+10])
        check('R15 中文标点全角', not half_bad,
              f'半角误用{len(half_bad)}处: {half_bad[:3]}')

    # R9 文献格式统一
    # 类型标识按 GB/T 7714-2015 全集识别，兼容复合标识：[Z/OL] [N/OL] [EB/OL] [J/OL] [DB/OL] 等。
    # （2026-12-09 修正：原正则 \[[SJZ]\] 只认单字母，会把 [Z/OL]/[N/OL]/[EB/OL] 全部误报。
    #   v1.3.4 补全：M C N J D R S P DB CP EB A CM DS Z，报告[R]/专利[P]/数据集[DS]/数据库[DB] 不再漏判。
    #   v1.3.6：TYPE_RE / PURE_FILE_RE / J_TYPE_RE / ELEC_RE 上移为全局共用，
    #   并兼容全角括号、类型字母大小写、括号内空格 —— 旧版只认半角大写无空格，
    #   [j]、［J/OL］、[J/OL ] 会整条跳过检查。）

    # 文献条目只在「参考文献」标题之后的区域抓。
    # 旧写法扫全文，正文里以 [n] 开头的段落会被当成文献条目 → 条数虚高 + 误报"缺类型标识"。
    # 未找到文献区标题时退回全文扫描并显式告警（此时 R3 也会因文献表为空而 FAIL，不会静默放行）。
    refs_list, has_ref_zone = [], False
    for p in paras:
        t = p.text.strip()
        if is_ref_heading(t):
            has_ref_zone = True
            continue
        if has_ref_zone and ENTRY_RE.match(t):
            refs_list.append(t)
    if not has_ref_zone:
        refs_list = [p.text.strip() for p in paras if ENTRY_RE.match(p.text.strip())]
        print('[WARN] R9 — 未找到「参考文献」标题行，退回全文扫描；'
              '正文以 [n] 开头的段落可能被误当文献条目')

    check(f'R9 文献{args.refs_min}-{args.refs_max}条',
          args.refs_min <= len(refs_list) <= args.refs_max, f'{len(refs_list)}条')

    # 标准/文件类（纯 [S]/[Z]/[M]，非电子资源形式）须以"年份."结尾
    non_j = [r for r in refs_list
             if PURE_FILE_RE.search(r) and not re.search(r'(19|20)\d{2}\.$', r)]
    check('R9 标准/文件类年份句点结尾', not non_j, str([r[:25] for r in non_j]))

    # 期刊类尾部：页码范围（15-22）、单页（15）、文章号（e2022SW003385 / 109824）均可，
    # 允许条目以 DOI 段收尾（先剥掉 DOI 再判）。
    # 旧正则只认"数字-数字."结尾，带文章号或带 DOI 的条目必报 FAIL，
    # 与 workflow-detail 2.5 硬规则第 5 条"文章号按核验页面抄"直接冲突（v1.3.4 修正）。
    # v1.3.5：页码区间连接符放宽到全角连字符/破折号/波浪号（－ — ~ ～），
    #   旧版只认 - 与 –，中文稿件里 15～22 这类写法会被误报为"缺页码"。
    #   放宽后不静默放行：非半角连接符另打 [INFO] 提示（GB/T 7714 规定用半角 '-'），
    #   判定合法、不计入 FAIL、不影响退出码。
    # v1.3.6：判定改用 J_TYPE_RE 认复合标识 —— 旧版字面 '[J]' 不含于 '[J/OL]'，
    #   整类条目被跳过：同样格式错误写成 [J] 报 FAIL，写成 [J/OL] 却全 PASS（实测复现）。
    j_bad = []
    for r in refs_list:
        mj = J_TYPE_RE.search(r)
        if not mj:
            continue
        body = r[mj.end():]
        tail = re.sub(r'\s*DOI\s*[：:]\s*\S+\s*[.．]?\s*$', '', body, flags=re.I).strip()
        # v1.3.6：电子资源条目尾部带 URL 与访问日期，先剥掉再判页码。
        # 旧版 [J/OL] 整条被跳过所以没暴露；纳入检查后若不剥，合规条目会被误报"缺页码"。
        tail = re.sub(r'\s*https?://\S+\s*[.．]?\s*$', '', tail, flags=re.I).strip()
        tail = ACCESS_DATE_RE.sub('', tail)
        tail = re.sub(r'\s*[.．]\s*$', '', tail).strip()
        # v1.3.8：年份前不限于逗号 —— 「刊名. 2020」「刊名 2021」「Journal of X. 2019」
        # 旧版只认逗号，这三种写法全部误报格式错。
        has_year = re.search(r'[，,.．\s]\s*(19|20)\d{2}', body)
        has_tail = re.search(
            r'[：:]\s*(?:\d+\s*[\-–－—~～]\s*\d+|[A-Za-z]{0,3}\d[\w\-]*)\s*[.．]?\s*$', tail)
        if not (has_year and has_tail):
            j_bad.append(r)
    check("R9 期刊类'年,卷(期):页.'格式", not j_bad, str([r[:35] for r in j_bad]))

    # 非半角页码连接符提示（v1.3.5，提示项，不计入 FAIL）
    sep_bad = [r for r in refs_list
               if re.search(r'[：:]\s*\d+\s*[－—~～]\s*\d+', r)]
    if sep_bad:
        print(f'[INFO] R9 页码区间连接符 — {len(sep_bad)} 处使用非半角连字符'
              f'（如 {sep_bad[0][-24:].strip()}），GB/T 7714 规定用半角 "-"，'
              f'按目标刊例核对后统一；不计入 FAIL')

    no_type = [r for r in refs_list if not TYPE_RE.search(r)]
    check('R9 文献类型标识', not no_type, str([r[:25] for r in no_type]))

    # 电子资源类（复合标识含 /OL）须带可核访问日期与 URL
    el_bad = []
    for r in refs_list:
        if not ELEC_RE.search(r):
            continue
        if not (ACCESS_DATE_RE.search(r) and re.search(r'https?://', r)):
            el_bad.append(r)
    check('R9 电子资源类含访问日期与URL', not el_bad, str([r[:35] for r in el_bad]))

    # 非规范书写形态提示（v1.3.6，提示项，不计入 FAIL、不影响退出码）
    # v1.3.6 把全角括号/小写类型字母/括号内空格纳入识别，但"能识别"不等于"符合规范"：
    # GB/T 7714 要求半角方括号、大写类型字母、括号内无空格。放宽而不留信号，
    # 等于把真问题一起放走，故统一在此提示，由作者按目标刊例核对后统一。
    form_bad = []
    for r in refs_list:
        kinds = []
        if re.search(r'[［］]', r):
            kinds.append('全角括号')
        for tm in re.finditer(BR_L + r'([^］\]]{0,20})' + BR_R, r):
            inner = tm.group(1)
            if not re.search(r'[\dA-Za-z]', inner):
                continue
            if re.search(r'^\s|\s$|\s{2,}', inner):
                kinds.append('括号内空格')
            letters = re.sub(r'[^A-Za-z]', '', inner)
            if letters and letters != letters.upper():
                kinds.append('类型字母小写')
        if kinds:
            form_bad.append((sorted(set(kinds)), r[:40]))
    if form_bad:
        print(f'[INFO] R9 书写形态 — {len(form_bad)} 条文献使用非规范写法'
              f'（{"、".join(sorted({k for ks, _ in form_bad for k in ks}))}），'
              f'如 {form_bad[0][1]}；GB/T 7714 要求半角 [ ]、大写类型字母、括号内无空格，'
              f'按目标刊例核对后统一；不计入 FAIL')

    # R10 标题结构连续性（1..N连续，不限定N）
    # 一级标题 = 编号后无小数部分（"1 引言""1.引言""2、框架"）；
    # "1.1 概述" 属二级，不参与一级序列连续性。
    # 旧版 lvl1 用字面 ^\d{1,2}\s 过滤、h.split()[0] 取号，无空格写法在第二道过滤又被丢掉。
    nums = []
    for p in paras:
        t = p.text.strip()
        hm = heading_match(t)
        if hm is None:
            continue
        if re.match(r'^\d{1,2}\.\d', t):
            continue  # 二级标题
        nums.append(int(hm.group(1)))
    expect0 = nums == [0] + list(range(1, len(nums)))
    check('R10 一级标题连续', (nums == list(range(1, len(nums) + 1)) or expect0) and len(nums) >= 3,
          f'{nums}')

    # R11 稿件专属必含词（地名/机构锚点/作者要素/表引出语，由调用者按稿提供）
    if args.must_contain:
        for w in [w.strip() for w in args.must_contain.split(',') if w.strip()]:
            check(f'R11 必含[{w[:16]}]', w in allt)

    # R12 常见错字词典
    wrong_words = ['做为', '既使', '登陆了', '其它', '帐号', '予与', '按装', '欢渡',
                   '急待', '克苦']
    found = [w for w in wrong_words if w in allt]
    check('R12 错字词典', not found, str(found))

    # R13 AI味模式
    ai_pats = [r'首先[，,].{0,30}其次[，,]', r'值得注意的是', r'不得不说', r'综上所述[，,]']
    for pat in ai_pats:
        m = re.findall(pat, allt)
        check(f'R13 无AI套话[{pat[:6]}]', not m, str(m[:2]))

    # R16 引用标注合并规范（审稿高频意见固化）
    # 规范：1 个 → [n]；2 个 → [n,m]；3 个及以上连续 → [n-m]（范围写法）。
    # 不连续序号（如 [1,3,5]）按 GB/T 7714 保留逗号列举，不强制改范围。
    # 正文区检测：既抓相邻独立标注 [1][2]，也查单个标注组内部写法是否合规。
    def parse_group(inner):
        return _parse_inner(inner)

    r16_bad = []
    adj_pairs = CITE_ADJ_RE.findall(body_cite_text)
    adj_cites = [f'[{a}][{b}]' for a, b in adj_pairs
                 if int(a) < YEAR_MIN and int(b) < YEAR_MIN]
    if adj_cites:
        r16_bad.append(f'相邻独立标注{adj_cites[:3]}（应合并）')
    # v1.3.6：改用 CITE_GROUP_RE，与 R3/R7 同口径。
    # 旧版用 \[([\d,，\-]+)\] 不含 \s，[1, 2] 整组漏读 → 同一规则两种写法待遇不同。
    for m in CITE_GROUP_RE.finditer(body_cite_text):
        nums, has_range = parse_group(m.group(1))
        if len(nums) < 2:
            continue
        continuous = sorted(set(nums)) == list(range(min(nums), max(nums) + 1))
        if len(nums) == 2 and has_range:
            r16_bad.append(f'{m.group(0)}（2 条应用逗号 [n,m]）')
        elif len(nums) >= 3 and continuous and not has_range:
            r16_bad.append(f'{m.group(0)}（{len(nums)} 条连续应用范围 [a-b]）')
    check('R16 引用标注合并规范', not r16_bad,
          f'{len(r16_bad)}处: {r16_bad[:5]}')

    # R17 口语化表达（审稿高频意见固化 + 2026-12-02 扩充 + 2026-12-07 句式级扩充）
    # 原则：收录"口语标记词/句式"，避开学术 hedging（可能/一定程度上/在一定程度上/
    # 本文认为/可以看出 等合法表述一律不收录），避免误伤科技语体。
    # 2026-12-07 扩充缘由：真实退稿意见"全文口语化严重，不符合科技论文表达"。该稿 R17 全 PASS，
    # 复盘发现口语化是降 AIGC 改写引入的（"各有各的限制""仍要算账""便宜、轻""行不通"
    # "都得照顾""过两关""拆开看"等），原词库只收"说白了/大家都知道"这类固定说法，对换说法零覆盖。
    spoken_pats = [
        # 批注原句与近义变体
        # "另外，在技术上…" 本身是合规学术衔接，真正的口语在"有…的嫌疑"，
        # 故不再单列"另外，在技术/实践/实际/管理上"模式（v1.3.2 去重去误报）
        r'有(?:产生|造成)?[^。；]{1,12}的嫌疑',
        r'说白了', r'大白话', r'其实吧', r'说到底', r'说实话', r'老实讲',
        # 第一人称主观判断（学术写作应为客观陈述）
        r'(?:我们|我)(?:觉得|认为|感觉)(?:这|那)?[^。；，]{0,8}(?:挺|还|比较|很)[^。；，]{0,4}',
        r'我们(?:不妨|可以)想想', r'大家(?:都)?知道', r'大家都知道',
        # 反问句与语气词结尾
        r'不是更[^。；]{0,12}吗[？?]', r'难道[^。；]{0,12}吗[？?]',
        r'呢[？?]', r'吧[。！]',
        # 口语程度词与叠词
        r'非常非常', r'特别特别', r'挺(?:好|不错|方便|靠谱)的',
        r'比较(?:靠谱|到位|省事)', r'还挺[^。；]{0,6}',
        # 口语连接与泛指
        r'这样一来[，,]', r'这么一来[，,]', r'这块(?:做|还|就)',
        r'就不多说了', r'这里就不[，,]', r'总的来说[，,]',
        # 评价性套话（"有…嫌疑"外的另一类）
        r'有[^。；]{1,10}(?:的感觉|的味道)',
        # ── 句式级扩充（v1.3.0）：口语情态与义务 ──
        # 科技论文应直接陈述条件或要求，不写"都得/还得/能不能/要说明白"
        r'(?:都得|还得|就得)[^。；，]{0,8}',
        r'(?:能不能|行不行|可不可以)[^。；，]{0,8}',
        r'(?:要|得)(?:说明白|讲清楚|弄清楚|算进来|照顾|算账)',
        # ── 句式级扩充（v1.3.0）：口语评价句 ──
        r'(?:行不通|走不通|意义不大|用处不大)',
        r'没什么(?:用|意义|价值|必要)',
        r'各有各的[^。；，]{0,8}',
        r'(?:未必|不一定)[^。；，]{0,6}(?:划算|合适|够用)',
        r'(?:便宜|贵)(?:的)?(?:材料|方案|做法|路线)',
        # ── 句式级扩充（v1.3.0）：口语动词短语 ──
        r'(?:算账|算笔账|拆开看|过两关|过几关|借来|照搬|跟不上)',
        # "先看/先分清/先弄清" 须在句首或标点后才是口语用法；
        # "首先看得出/当先看" 一类连续词不属口语（v1.3.2 修误报）
        r'(?:^|[，。；：、\n])(?:先看|先分清|先弄清)[^。；，]{0,8}',
    ]
    spoken_hits = []
    for pat in spoken_pats:
        spoken_hits.extend(re.findall(pat, allt))
    # 同一句可能被多个模式命中，按命中文本去重；显示时截断，避免长片段刷屏
    spoken_hits = list(dict.fromkeys(s[:16] for s in spoken_hits))
    # 命中后仍需人工/语义复核：本检查是"提示"而非"判决"，见 quality-control.md
    check('R17 无口语化表达', not spoken_hits,
          f'口语化{len(spoken_hits)}处: {spoken_hits[:3]}（先甄别语境再改）')

    # R18 图表正文引用标识（审稿高频意见固化：图/表在段落中没有标识）
    # 凡有图题/表题，正文须出现"如图N/表N所示"一类的引用标识；无图无表则 PASS。
    # 图题识别：段落以"图N"/"表N"开头（可有空格），如"图1 系统架构"。
    # v1.3.8：图题/表题识别收紧 + 引用形态放宽。
    # ① 旧版只要段落以「图N/表N」开头就算图题，于是「表 2 列出了三种材料的成本构成。」
    #   这种正文句被当成表题，报「未在正文引用」而误报 FAIL。
    #   真图题的特征：短（≤40 字）、不以句号结尾、不含动词性叙述。
    # ② 旧版正文引用只认「如图N所示 / 见图N / 图N所示」三种，
    #   「由图1可知」「图1给出了」「从图1可以看出」「图1中」「根据图1」「图1的架构」
    #   「图1和图2」全部漏判 —— 中文里至少七八种常见说法。
    #   改为「正文区出现该编号即算引用」，并排除图题/表题段自身。
    cap_nums = {'图': set(), '表': set()}
    cap_paras = set()
    for idx, p in enumerate(paras):
        t = p.text.strip()
        m = re.match(r'^(图|表)\s*(\d+)\s*(\S.*)?$', t)
        if not m:
            continue
        tail = (m.group(3) or '').strip()
        # 标题性判定：短且不以句末标点结尾
        if len(t) <= 40 and not re.search(r'[。；]$', t):
            cap_nums[m.group(1)].add(m.group(2))
            cap_paras.add(idx)
    body_wo_caps = '\n'.join(p.text for i, p in enumerate(paras) if i not in cap_paras)
    missing_refs = []
    for kind, nums in cap_nums.items():
        for num in nums:
            if not re.search(rf'{kind}\s*{num}(?!\d)', body_wo_caps):
                missing_refs.append(f'{kind}{num}')
    check('R18 图表正文标识', not missing_refs,
          f'图题/表题未在正文引用: {missing_refs[:8]}')

    # R19 科技语体标记密度（v1.3.0 新增）
    # R17 查"固定说法"，命中即报；本项查"密度"：统计口语情态词、评价性形容词、口语动词短语
    # 的总量，按每千字计。即便 R17 零命中，只要密度偏高就说明全文语体已偏移。
    # 缘由：真实退稿意见"全文口语化严重"，该稿 R17 全 PASS——逐条看都算不上固定说法，
    # 放在一起看密度明显超标。改写（尤其降 AIGC 改写）最容易把语体推向口语而不触发词库。
    spoken_markers = [
        # (显示标签, 正则) —— 标签用于报告，正则用于统计
        # 口语情态与义务
        ('都得/还得/就得', r'(?:都得|还得|就得)'),
        ('能不能/行不行', r'(?:能不能|行不行|可不可以)'),
        ('说明白/讲清楚', r'(?:说明白|讲清楚|弄清楚|算进来)'),
        # 口语评价与比较（v1.3.2 修误报：单字"贵"会误伤"贵金属/昂贵"，
        # 裸词"未必"属合法学术 hedging，均改为带边界的写法）
        ('便宜', r'便宜'), ('贵(非贵金属/昂贵)', r'(?<!昂)贵(?!金属)'),
        ('麻烦', r'麻烦'), ('省事', r'省事'), ('划算', r'划算'),
        ('行不通', r'行不通'), ('意义不大', r'意义不大'), ('用处不大', r'用处不大'),
        ('各有各的', r'各有各的'), ('没什么', r'没什么'),
        ('好处', r'好处'), ('坏处', r'坏处'),
        # 口语动词短语（"要算"须后接 账/进/清，避免误伤"需要算出"；
        # "得算"排除"所得算法"；"先看"须在句首或标点后）
        ('算账', r'算账'), ('拆开看', r'拆开看'),
        ('过两关/过几关', r'过[两几]关'), ('借来/照搬', r'(?:借来|照搬)'),
        ('跟不上', r'跟不上'),
        ('先看/先分清', r'(?:^|[，。；：、\n])(?:先看|先分清|先弄清)'),
        ('要算账/要算进', r'(?<!需)要算(?:账|进|清)'), ('得算', r'得算(?!法)'),
    ]
    # 统计范围：中文正文区（参考文献之前、英文摘要之前），表格文本不计入以免稀释
    # v1.3.7：终止条件补"标题独立成段"的排法 —— 旧版只认带冒号的 Abstract，
    #   Abstract 独立成段时英文摘要被计入中文正文分母，实测一份稿计入 443 字、
    #   仅中文段 208 字，英文稀释 235 字，密度直接腰斩（v1.3.5 已在 R2 侧支持该排法）。
    # v1.3.8：修正 v1.3.7 引入的严重回归。
    # v1.3.7 为修「英文摘要被计入分母」，把独立成段的 Abstract 当成终止条件（break）——
    # 但 Abstract 在正常稿件里位于正文之前，于是中文正文整段被丢弃。
    # 实测：一份正文 307 字的稿子只统计到 71 字，R19 永远 SKIP，密度检查完全失效。
    # 正确做法是「跳过英文块」而非「终止」：遇到英文标题/摘要/关键词段落时跳过该段，
    # 并继续跳过紧随其后的纯英文段落，直到遇到含中文的段落为止。
    cn_body_parts = []
    skip_en_block = False
    for p in paras:
        t = p.text.strip()
        if is_ref_heading(t):
            break
        if re.match(r'^(?:Title|Abstract|ABSTRACT|Keywords|Key\s*words)\s*[.．]?\s*$', t):
            skip_en_block = True          # 独立成段的英文标题 → 其后英文正文一并跳过
            continue
        if re.match(r'^(?:Title|Abstract|ABSTRACT|Keywords|Key\s*words)\s*[：:]', t):
            continue                      # 同行英文标题 → 只跳本段
        if skip_en_block:
            # 纯英文段落（无中文）属于英文摘要块，跳过；遇到含中文的段落即回到正文
            if not re.search(r'[\u4e00-\u9fff]', t):
                continue
            skip_en_block = False
        # 题目/中文摘要/中文关键词/各级标题不计入分母，避免系统性压低密度
        if re.match(r'^摘\s*要\s*[：:]?', t) or re.match(r'^关\s*键\s*词\s*[：:]?', t):
            continue
        if heading_match(t) is not None:
            continue
        cn_body_parts.append(t)
    cn_body = '\n'.join(cn_body_parts)
    cn_len = len(re.sub(r'\s', '', cn_body))
    marker_hits = []
    total_markers = 0
    for label, pat in spoken_markers:
        found = re.findall(pat, cn_body)
        if found:
            total_markers += len(found)
            marker_hits.append(f'{label}×{len(found)}')
    if cn_len < 300:
        # 短样本静默按 0 处理会把问题藏起来，改为显式跳过并说明原因
        print(f'[SKIP] R19 语体标记密度 — 正文仅 {cn_len} 字（<300），样本过短，'
              f'密度不具判别力，本项跳过；请人工通读（命中 {total_markers} 处）')
    else:
        denom = max(cn_len, 500)  # 分母下限 500，避免极短正文把密度放大
        density = total_markers / (denom / 1000)
        check(f'R19 语体标记密度≤{args.spoken_density}/千字',
              density <= args.spoken_density,
              f'当前{density:.1f}/千字（正文{cn_len}字，{total_markers}处: {", ".join(marker_hits[:12])}）— 先甄别语境再改')

    print('\n' + '=' * 50)
    if issues:
        print(f'共 {len(issues)} 项问题：')
        for i in issues:
            print(' ✗', i)
        sys.exit(1)
    print('全部检查 PASS，零问题。')
    sys.exit(0)


if __name__ == '__main__':
    main()
