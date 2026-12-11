#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_loop.py 回归基线

为什么需要它：v1.3.3~v1.3.7 连续出现「修掉一处、引入另一处」，根因是每次只测新用例、
没有把历史用例一起回跑。放宽某条正则时，没人知道它会不会破坏三个版本前修好的东西。
本文件把全部已知边界固化为固定用例，改脚本后全量回跑，任何一条不符即拦住。

**期望值写的是正确行为，不是当前行为** —— 因此首次运行会有失败项，那些就是待修缺陷。
全部转绿才算修完。

用法：
    python tests/regression.py          # 全量
    python tests/regression.py R9       # 只跑名称含 R9 的用例
    python tests/regression.py -v       # 打印每条用例的全部检查项
退出码：0=全部符合期望  1=有用例不符
"""
import os
import re
import subprocess
import sys
import tempfile

from docx import Document
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPT = os.path.normpath(os.path.join(HERE, '..', 'scripts', 'audit_loop.py'))

DEFAULT_ARGS = [
    '--refs-min', '1', '--refs-max', '12',
    '--chars-min', '10', '--chars-max', '9000',
    '--min-cites', '0', '--abs-min', '0', '--abs-max', '400',
]

ABSTRACT = ("摘要：目的：针对铁路贯通地线材料选型问题。方法：采用文献比较与全寿命成本构成拆解。"
            "结果：构建了材料适配框架并给出选型建议。结论：该框架可为工程选型提供依据。")
KEYWORDS = "关键词：贯通地线；全寿命成本；材料适配"

# 不含任何 R17/R19 语体标记、R12 错字、R13 AI 套话、R15 半角标点的中性正文
LONG_PARAS = [
    "铁路贯通地线材料选型需要综合考虑初始投资、运行维护与更换成本。现有研究多聚焦单一指标，缺乏全寿命成本视角下的系统比较，难以支撑工程决策。",
    "铜、铝、钢三种材料在导电性能、机械强度与耐腐蚀性方面存在差异，需要结合工程实际条件进行综合判断，不能仅凭单一指标定优劣。",
    "全寿命成本由初始购置、安装施工、运行损耗、维护检修与报废处置等环节构成，各环节的权重随线路条件与运营年限变化。",
    "接地系统的可靠性直接影响信号与通信设备的正常工作，材料选型需要兼顾电气性能与长期服役稳定性，并考虑腐蚀环境差异。",
    "既有线路改造与新建线路在施工条件、停电窗口与投资约束方面存在差别，适配框架需覆盖这两类场景并给出差异化建议。",
    "牵引负荷波动会改变接地系统的热稳定裕度，材料截面选择需按最大持续电流校核，并留出必要的安全储备。",
    "土壤电阻率与腐蚀性是影响接地材料寿命的关键环境因素，不同区段的差异需要在适配框架中作为独立维度加以考虑。",
    "运维阶段的检测与更换成本在总成本中占比可观，却常在选型阶段被低估，框架据此设置了成本构成的逐项拆解。",
]

CASES = []


def case(name, expect, args=None, msg=()):
    """注册一条用例。
    expect: [(检查项名称正则, 期望状态)]，状态 ∈ PASS/FAIL/INFO/SKIP/WARN/ABSENT
    msg:    [(检查项名称正则, 期望消息子串)]，用于断言具体数值
    """
    def deco(fn):
        CASES.append((name, fn, expect, args, msg))
        return fn
    return deco


# ───────────────────────── 构造工具 ─────────────────────────

def ref_j(i):
    return f"[{i}] 作者{i}. 题名{i}[J]. 刊名, 2020, 42({i}): 1{i}-2{i}."


def add_cite(d, segs, prefix="依据文献"):
    p = d.add_paragraph()
    if prefix:
        p.add_run(prefix)
    for text, sup in segs:
        r = p.add_run(text)
        r.font.superscript = sup
    p.add_run("。")
    return p


def good(title="回归用例", refs=None, cite=("[1]", True), abstract=ABSTRACT,
         keywords=KEYWORDS, intro="0 引言", tail=("1 框架", "2 结论"),
         ref_head="参考文献", body=(), mid=None):
    """标准合格稿，各检查项应全 PASS。

    body: 追加在正文区（引用段之后、标题与参考文献之前）的纯文本段落
    mid:  可调用对象，接收 d，在正文区位置自定义构造段落（含 run 级设置）
    注意：正文内容必须落在参考文献区之前，否则 R3/R7/R15/R16/R18/R19 都看不到。
    """
    d = Document()
    d.add_paragraph(title)
    if abstract is not None:
        d.add_paragraph(abstract)
    if keywords is not None:
        d.add_paragraph(keywords)
    d.add_paragraph(intro)
    if cite:
        add_cite(d, [cite])
    if mid is not None:
        mid(d)
    for para in body:
        d.add_paragraph(para)
    for h in tail:
        d.add_paragraph(h)
    if ref_head is not None:
        d.add_paragraph(ref_head)
    for r in (refs if refs is not None else [ref_j(1)]):
        d.add_paragraph(r)
    return d


def add_long_body(d):
    """在正文区（引用段之后、标题之前）插入长正文。"""
    anchor = None
    for p in d.paragraphs:
        if p.text.strip().startswith('依据文献'):
            anchor = p
            break
    if anchor is None:
        anchor = d.paragraphs[1]
    prev = anchor._p
    for para in LONG_PARAS:
        new = d.add_paragraph(para)
        prev.addnext(new._p)
        prev = new._p


def add_hyperlink_run(p, text):
    link = OxmlElement('w:hyperlink')
    r = OxmlElement('w:r')
    t = OxmlElement('w:t')
    t.text = text
    r.append(t)
    link.append(r)
    p._p.append(link)


# ───────────────────────── R1 低级错误 ─────────────────────────

@case('R1 基准全通过', [
    (r'R1 叠字', 'PASS'), (r'R1 双标点', 'PASS'), (r'R1 空引号', 'PASS'),
    (r'R1 引号配对', 'PASS'), (r'R1 括号配对', 'PASS'),
])
def _r1_ok():
    return good()


@case('R1 叠字', [(r'R1 叠字', 'FAIL')])
def _r1_dup():
    return good(body=["这是的的错误。"])


@case('R1 引号不配对', [(r'R1 引号配对', 'FAIL')])
def _r1_quote():
    return good(body=["他说“这样可行。"])


@case('R1 全角括号不配对', [(r'R1 括号配对', 'FAIL')])
def _r1_paren():
    return good(body=["该方案（含三种材料。"])


# ───────────────────────── R2 摘要 / 关键词 ─────────────────────────

@case('R2 摘要同行', [(r'R2 摘要\d', 'PASS'), (r'R2 存在摘要', 'ABSENT')])
def _r2_inline():
    return good()


@case('R2 摘要标题独立成段', [(r'R2 摘要\d', 'PASS'), (r'R2 存在摘要', 'ABSENT')])
def _r2_block():
    d = good(abstract=None)
    # 在题目后插入「摘要」标题 + 正文段
    body = d.paragraphs[0]._p
    h = d.add_paragraph("摘要")
    t = d.add_paragraph(ABSTRACT.replace("摘要：", ""))
    body.addnext(t._p)
    body.addnext(h._p)
    return d


@case('R2 摘要标题带空格', [(r'R2 摘要\d', 'PASS')])
def _r2_space():
    return good(abstract="摘 要：" + ABSTRACT.replace("摘要：", ""))


@case('R2 短摘要同行不得取下一段', [(r'R2 摘要\d', 'FAIL')],
      args=DEFAULT_ARGS[:8] + ['--abs-min', '20'],
      msg=[(r'R2 摘要\d', '当前10字')])
def _r2_short():
    # 摘要与标题同行、正文仅 10 字：必须按同行计 10 字，
    # 旧实现因 <20 字误判为「标题独立成段」而去取下一段（取到「0 引言」）。
    return good(abstract="摘要：目的明确，方法得当。")


@case('R2 关键词同行', [(r'R2 关键词', 'PASS')])
def _r2_kw():
    return good()


@case('R2 关键词带空格', [(r'R2 关键词', 'PASS')])
def _r2_kw_space():
    return good(keywords="关 键 词：贯通地线；全寿命成本；材料适配")


@case('R2 关键词独立成段', [(r'R2 关键词', 'PASS')])
def _r2_kw_block():
    d = good(keywords=None)
    body = d.paragraphs[0]._p
    h = d.add_paragraph("关键词")
    t = d.add_paragraph("贯通地线；全寿命成本；材料适配")
    body.addnext(t._p)
    body.addnext(h._p)
    return d


@case('R2 关键词数量越界', [(r'R2 关键词', 'FAIL')])
def _r2_kw_count():
    return good(keywords="关键词：A；B")


@case('R2 英文摘要同行', [(r'R2 英文摘要', 'INFO')],
      msg=[(r'R2 英文摘要', '词 / 中文摘要')])
def _r2_en_inline():
    d = good()
    body = d.paragraphs[1]._p
    p = d.add_paragraph("Abstract: This paper addresses the material selection problem of railway "
                        "grounding wire and builds an adaptation framework based on life cycle cost.")
    body.addnext(p._p)
    return d


@case('R2 英文摘要独立成段', [(r'R2 英文摘要', 'INFO')],
      msg=[(r'R2 英文摘要', '词 / 中文摘要')])
def _r2_en_block():
    d = good()
    body = d.paragraphs[1]._p
    h = d.add_paragraph("Abstract")
    t = d.add_paragraph("This paper addresses the material selection problem of railway grounding "
                        "wire and builds an adaptation framework based on life cycle cost.")
    body.addnext(t._p)
    body.addnext(h._p)
    return d


@case('R2 正文以 Abstract 开头的句子不得当摘要', [(r'R2 英文摘要', 'INFO')],
      msg=[(r'R2 英文摘要', '未发现')])
def _r2_en_guard():
    return good(body=["Abstract concepts are widely used in this field and the framework is built accordingly."])


# ───────────────────────── R3 引用双向对应 ─────────────────────────

@case('R3 基准全通过', [
    (r'R3 引用标注可识别', 'PASS'), (r'R3 正文引用', 'PASS'),
    (r'R3 文献表', 'PASS'), (r'R3 文献编号连续', 'PASS'), (r'R3 文献编号无重复', 'PASS'),
])
def _r3_ok():
    return good()


@case('R3 正文引用了不存在的文献', [(r'R3 正文引用', 'FAIL')])
def _r3_missing():
    return good(cite=("[5]", True))


@case('R3 文献未被正文引用', [(r'R3 文献表', 'FAIL')])
def _r3_uncited():
    return good(refs=[ref_j(1), ref_j(2)])


@case('R3 文献编号跳号', [(r'R3 文献编号连续', 'FAIL')])
def _r3_gap():
    d = good(cite=None)
    d.add_paragraph("参考文献")
    d.add_paragraph(ref_j(1))
    d.add_paragraph(ref_j(3))
    return d


@case('R3 文献编号重复', [(r'R3 文献编号无重复', 'FAIL')])
def _r3_dup():
    # 两个 [2]：R3 用集合去重，编号连续性反而 PASS，重复完全静默。
    d = good(cite=None)
    d.add_paragraph("参考文献")
    d.add_paragraph(ref_j(1))
    d.add_paragraph(ref_j(2))
    d.add_paragraph("[2] 王五. 题名[J]. 刊名, 2021, 44(1): 5-9.")
    return d


@case('R3 两侧均无标注', [(r'R3 引用标注可识别', 'FAIL')])
def _r3_nocite():
    d = good(cite=None, refs=[])
    d.add_paragraph("张三. 题名[J]. 刊名, 2020, 42(3): 15-22.")
    return d


@case('R3 年份方括号不得当引用', [
    (r'R3 正文引用', 'PASS'), (r'R3 文献表', 'PASS'), (r'R3 引用标注可识别', 'PASS'),
])
def _r3_year():
    return good(body=["十三五期间[2016-2020]投资持续增长。"])


@case('R3 合并标注带空格', [
    (r'R3 正文引用', 'PASS'), (r'R3 文献表', 'PASS'), (r'R7', 'PASS'),
])
def _r3_space():
    return good(cite=None, refs=[ref_j(1), ref_j(2)],
                mid=lambda d: add_cite(d, [("[1, 2]", True)]))


# ───────────────────────── R4 表格 ─────────────────────────

@case('R4 表格正常', [(r'R4 表1无空单元格', 'PASS'), (r'R4 表1行列', 'PASS')])
def _r4_ok():
    d = good()
    t = d.add_table(rows=2, cols=2)
    t.cell(0, 0).text = "材料"
    t.cell(0, 1).text = "成本"
    t.cell(1, 0).text = "铜"
    t.cell(1, 1).text = "120"
    return d


@case('R4 空单元格', [(r'R4 表1无空单元格', 'FAIL')])
def _r4_empty():
    d = good()
    t = d.add_table(rows=2, cols=2)
    t.cell(0, 0).text = "材料"
    t.cell(0, 1).text = "成本"
    t.cell(1, 0).text = "铜"
    return d


@case('R4 单行表', [(r'R4 表1行列', 'FAIL')])
def _r4_onerow():
    d = good()
    t = d.add_table(rows=1, cols=2)
    t.cell(0, 0).text = "材料"
    t.cell(0, 1).text = "成本"
    return d


# ───────────────────────── R6 数字单位 ─────────────────────────

@case('R6 单位前有空格', [(r'R6 单位前缺空格', 'PASS')])
def _r6_ok():
    return good(body=["线路全长约 300 km，牵引负荷 25 kV，耗电 1200 kWh，噪声 85 dB。"])


@case('R6 单位前缺空格', [(r'R6 单位前缺空格', 'FAIL')])
def _r6_bad():
    return good(body=["线路全长约300km，牵引负荷25kV，耗电1200kWh，噪声85dB。"])


@case('R6 车型型号不得误报', [(r'R6 单位前缺空格', 'PASS')])
def _r6_model():
    return good(body=["该线路采用 CRH5A 与 HXD3B 型机车，供电制式为 DC600V。"])


@case('R6 百分号前多空格', [(r'R6 百分号前多空格', 'FAIL')])
def _r6_pct():
    return good(body=["成本下降 12 %。"])


# ───────────────────────── R7 上标渲染 ─────────────────────────

@case('R7 标注已上标', [(r'R7', 'PASS')])
def _r7_ok():
    return good()


@case('R7 标注未上标', [(r'R7', 'FAIL')])
def _r7_bad():
    return good(cite=("[1]", False))


@case('R7 标注包在超链接内须能读到', [(r'R7', 'FAIL')],
      msg=[(r'R7', '非上标')])
def _r7_link():
    def mid(d):
        p = d.add_paragraph()
        p.add_run("依据文献")
        add_hyperlink_run(p, "[1]")
        p.add_run("。")
    return good(cite=None, mid=mid)


@case('R7 段落含超链接但标注在普通 run', [(r'R7', 'FAIL')])
def _r7_link_mixed():
    def mid(d):
        p = d.add_paragraph()
        p.add_run("依据文献")
        p.add_run("[1]")          # 故意不上标
        p.add_run("，详见")
        add_hyperlink_run(p, "https://example.org")
        p.add_run("。")
    return good(cite=None, mid=mid)


@case('R7 全角括号标注应能识别', [(r'R7', 'PASS'), (r'R3 正文引用', 'PASS')])
def _r7_fullwidth():
    return good(cite=None, mid=lambda d: add_cite(d, [("［1］", True)]))


# ───────────────────────── R9 文献格式 ─────────────────────────

@case('R9 基准全通过', [
    (r'R9 文献\d', 'PASS'), (r'R9 标准', 'PASS'), (r'R9 期刊类', 'PASS'),
    (r'R9 文献类型标识', 'PASS'), (r'R9 电子资源', 'PASS'),
])
def _r9_ok():
    return good()


@case('R9 类型标识全集应识别', [
    (r'R9 文献类型标识', 'PASS'), (r'R9 电子资源', 'PASS'), (r'R9 期刊类', 'PASS'),
])
def _r9_types():
    refs = [
        "[1] 张三. 题名[J]. 刊名, 2020, 42(1): 11-21.",
        "[2] 李四. 题名[J/OL]. 刊名, 2021, 43(2): 12-22[2026-12-01]. https://x.org/a.",
        "[3] 王五. 题名[R]. 北京: 铁科院, 2019.",
        "[4] 赵六. 一种接地装置: 202110123456.7[P]. 2021-06-08.",
        "[5] 孙八. 会议论文[C]// Proceedings. 2018: 33-40.",
        "[6] 周九. 轨道交通能耗数据集[DS/OL]. (2023-05-01)[2026-12-01]. https://data.org/x.",
        "[7] 国家铁路局. 铁路安全管理条例[Z/OL]. (2018-03-20)[2026-12-01]. https://nra.gov.cn/x.pdf.",
        "[8] 钱七. 铁路电力设计规范: TB 10008—2015[S]. 北京: 中国铁道出版社, 2015.",
        "[9] 孙十. 高速铁路信号系统[M]. 北京: 中国铁道出版社, 2019.",
    ]
    return good(refs=refs)


@case('R9 标识后空格分隔不得误报', [(r'R9 文献类型标识', 'PASS')])
def _r9_space_after():
    # v1.3.7 回归：TYPE_TAIL 要求标识后紧跟句点，空格/逗号分隔被误报缺类型标识
    refs = [
        "[1] 张三. 题名[J] 刊名, 2020, 42(1): 11-21.",
        "[2] 李四. 题名[J], 刊名, 2021, 43(2): 12-22.",
        "[3] 王五. 题名[EB/OL] (2018-03-20)[2026-12-01]. https://x.org/a.",
    ]
    return good(refs=refs)


@case('R9 正文方括号内容不得误认类型标识', [
    (r'R9 文献类型标识', 'FAIL'), (r'R9 标准', 'PASS'), (r'R9 期刊类', 'PASS'),
])
def _r9_tail_bracket():
    # 条目本身无类型标识，句末的 [a] [p] [s] [m] 不得被当成类型标识
    refs = [
        "[1] 张三. 题名. 刊名, 2020, 42(3): 15-22. 参见附录 [a].",
        "[2] 李四. 题名. 刊名, 2021, 43(4): 20-30. 详见 [p].",
        "[3] 王五. 题名. 刊名, 2021, 24(5): 30-35. 见 [s] 与 [m].",
    ]
    return good(refs=refs)


@case('R9 无类型标识应报', [(r'R9 文献类型标识', 'FAIL')])
def _r9_notype():
    return good(refs=["[1] 张三. 题名. 刊名, 2020, 42(3): 15-22."])


@case('R9 期刊类缺页码', [(r'R9 期刊类', 'FAIL')])
def _r9_nopage():
    return good(refs=["[1] 张三. 题名[J]. 刊名, 2020, 42(3)."])


@case('R9 期刊类缺年份', [(r'R9 期刊类', 'FAIL')])
def _r9_noyear():
    return good(refs=["[1] 张三. 题名[J]. 刊名, 42(3): 15-22."])


@case('R9 期刊类格式全错的 J/OL 须拦住', [(r'R9 期刊类', 'FAIL')])
def _r9_jol_bad():
    # v1.3.6 核心修复：字面 '[J]' 不含于 '[J/OL]'，整条被跳过
    return good(refs=["[1] 张三. 格式全错无年卷期页码[J/OL]. 刊名, [2026-12-01]. https://x.org/a."])


@case('R9 期刊类年份前非逗号不得误报', [(r'R9 期刊类', 'PASS')])
def _r9_year_sep():
    refs = [
        "[1] 张三. 题名[J]. 刊名. 2020, 42(3): 15-22.",
        "[2] 李四. 题名[J]. 刊名 2021, 43(4): 20-30.",
        "[3] Wang S. Title[J]. Journal of X. 2019, 12(3): 5-9.",
    ]
    return good(refs=refs)


@case('R9 期刊类文章号收尾', [(r'R9 期刊类', 'PASS')])
def _r9_artno():
    refs = [
        "[1] 张三. 题名[J]. 刊名, 2022, 45(2): e2022SW003385.",
        "[2] 李四. 题名[J]. 刊名, 2022, 45(2): 109824.",
    ]
    return good(refs=refs)


@case('R9 期刊类 DOI 收尾', [(r'R9 期刊类', 'PASS')])
def _r9_doi():
    return good(refs=["[1] 张三. 题名[J]. 刊名, 2020, 42(3): 15-22. DOI:10.1000/xyz123."])


@case('R9 页码波浪号应放行并提示', [(r'R9 期刊类', 'PASS'), (r'R9 页码区间连接符', 'INFO')])
def _r9_wave():
    return good(refs=["[1] 张三. 题名[J]. 刊名, 2020, 42(3): 15～22."])


@case('R9 标准类年份句点', [(r'R9 标准', 'PASS')])
def _r9_std_ok():
    return good(refs=["[1] 钱七. 铁路电力设计规范: TB 10008—2015[S]. 北京: 中国铁道出版社, 2015."])


@case('R9 标准类缺年份句点', [(r'R9 标准', 'FAIL')])
def _r9_std_bad():
    return good(refs=["[1] 钱七. 铁路电力设计规范: TB 10008—2015[S]. 北京: 中国铁道出版社."])


@case('R9 电子资源缺访问日期', [(r'R9 电子资源', 'FAIL')])
def _r9_elec_nodate():
    return good(refs=["[1] 张三. 题名[J/OL]. 刊名, 2020, 42(3): 15-22. https://x.org/a."])


@case('R9 电子资源缺 URL', [(r'R9 电子资源', 'FAIL')])
def _r9_elec_nourl():
    return good(refs=["[1] 张三. 题名[EB/OL]. (2018-03-20)[2026-12-01]."])


@case('R9 全角括号应识别并提示', [
    (r'R9 文献类型标识', 'PASS'), (r'R9 书写形态', 'INFO'),
])
def _r9_fullwidth():
    return good(cite=None, refs=["［1］张三. 题名［J］. 刊名, 2020, 42(3): 15-22."],
                mid=lambda d: add_cite(d, [("［1］", True)]))


@case('R9 小写类型字母应识别并提示', [
    (r'R9 文献类型标识', 'PASS'), (r'R9 书写形态', 'INFO'),
])
def _r9_lower():
    return good(refs=["[1] 张三. 题名[j]. 刊名, 2020, 42(3): 15-22."])


@case('R9 正文段以 [n] 开头不得当文献条目', [
    (r'R9 文献\d', 'PASS'), (r'R9 文献类型标识', 'PASS'),
])
def _r9_body_bracket():
    return good(body=["[1] 这一点在工程实践中已有体现。"])


@case('R9 文献区标题带空格须识别', [
    (r'R9 文献\d', 'PASS'), (r'R3 正文引用', 'PASS'), (r'R3 文献表', 'PASS'),
    (r'R7', 'PASS'), (r'R15', 'PASS'), (r'R9 — 未找到', 'ABSENT'),
])
def _r9_refhead_space():
    # 「参 考 文 献」是中文期刊常见排法；漏判会连锁炸 R3/R7/R15/R9
    return good(ref_head="参 考 文 献")


@case('R9 文献区标题小写 references 须识别', [
    (r'R3 正文引用', 'PASS'), (r'R9 — 未找到', 'ABSENT'),
])
def _r9_refhead_lower():
    return good(ref_head="references")


@case('R9 文献区标题中英并列须识别', [
    (r'R3 正文引用', 'PASS'), (r'R9 — 未找到', 'ABSENT'),
])
def _r9_refhead_both():
    return good(ref_head="参考文献（References）")


@case('R9 文献区标题缺失须告警', [(r'R9 — 未找到', 'WARN')])
def _r9_refhead_missing():
    return good(ref_head=None)


# ───────────────────────── R10 标题结构 ─────────────────────────

@case('R10 基准连续', [(r'R10', 'PASS')])
def _r10_ok():
    return good()


@case('R10 无空格标题写法', [(r'R10', 'PASS')])
def _r10_nospace():
    return good(tail=("1.框架", "2、结论"))


@case('R10 混合标题写法', [(r'R10', 'PASS')])
def _r10_mixed():
    return good(tail=("1 引言", "2.框架", "3、结论"))


@case('R10 段首年份不得当标题', [(r'R10', 'PASS')])
def _r10_year():
    return good(body=["2025 年 3 月，某线路完成改造。"])


@case('R10 段首数字加量词不得当标题', [(r'R10', 'PASS')])
def _r10_quant():
    # 「5 种材料参与比较。」被当一级标题，序列被冲成 [0,1,5,30,15,2]
    return good(body=["5 种材料参与比较。", "30 个样本纳入分析。", "15 万元投资规模。"])


@case('R10 段首带小数数值不得当标题', [(r'R10', 'PASS')])
def _r10_decimal():
    return good(body=["25.3 kV 牵引供电。", "13.5 万元。"])


@case('R10 真断裂须拦住', [(r'R10', 'FAIL')])
def _r10_break():
    return good(tail=("1 框架", "2 结论", "5 展望"))


@case('R10 二级标题不参与一级序列', [(r'R10', 'PASS')])
def _r10_lvl2():
    return good(body=["1.1 概述", "1.2 构成"])


# ───────────────────────── R11 / R12 / R13 ─────────────────────────

@case('R11 必含词命中', [(r'R11 必含', 'PASS')],
      args=DEFAULT_ARGS + ['--must-contain', '贯通地线'])
def _r11_ok():
    return good()


@case('R11 必含词缺失', [(r'R11 必含', 'FAIL')],
      args=DEFAULT_ARGS + ['--must-contain', '量子隧穿'])
def _r11_bad():
    return good()


@case('R12 错字词典命中', [(r'R12', 'FAIL')])
def _r12_bad():
    return good(body=["该方案做为参考。"])


@case('R12 无错字', [(r'R12', 'PASS')])
def _r12_ok():
    return good()


@case('R13 AI 套话命中', [(r'R13 无AI套话\[首先', 'FAIL')])
def _r13_bad():
    return good(body=["首先，成本较低；其次，施工方便。"])


@case('R13 无 AI 套话', [(r'R13', 'PASS')])
def _r13_ok():
    return good()


# ───────────────────────── R14 文献序号上标 ─────────────────────────

@case('R14 文献序号非上标', [(r'R14', 'PASS')])
def _r14_ok():
    return good()


@case('R14 文献序号误上标', [(r'R14', 'FAIL')])
def _r14_bad():
    d = good(refs=[])
    d.add_paragraph("参考文献")
    p = d.add_paragraph()
    r = p.add_run("[1]")
    r.font.superscript = True
    p.add_run(" 张三. 题名[J]. 刊名, 2020, 42(3): 15-22.")
    return d


# ───────────────────────── R15 中文标点 ─────────────────────────

@case('R15 全角标点', [(r'R15', 'PASS')])
def _r15_ok():
    return good()


@case('R15 半角逗号', [(r'R15', 'FAIL')])
def _r15_bad():
    return good(body=["该方案成本较低,施工方便。"])


@case('R15 中文段落半角括号', [(r'R15', 'FAIL')])
def _r15_paren():
    # R1 只统计全角（）与“”，中文正文里的半角 () 不在任何检查范围
    return good(body=["该方案(含三种材料)的成本较低。"])


@case('R15 文献区半角标点不得报', [(r'R15', 'PASS')])
def _r15_refzone():
    return good()


# ───────────────────────── R16 引用合并规范 ─────────────────────────

@case('R16 基准合规', [(r'R16', 'PASS')])
def _r16_ok():
    return good()


@case('R16 相邻独立标注', [(r'R16', 'FAIL')])
def _r16_adj():
    return good(cite=None, refs=[ref_j(1), ref_j(2)],
                mid=lambda d: add_cite(d, [("[1]", True), ("[2]", True)]))


@case('R16 两条用范围', [(r'R16', 'FAIL')])
def _r16_range2():
    return good(cite=None, refs=[ref_j(1), ref_j(2)],
                mid=lambda d: add_cite(d, [("[1-2]", True)]))


@case('R16 三条连续用逗号', [(r'R16', 'FAIL')])
def _r16_comma3():
    return good(cite=None, refs=[ref_j(1), ref_j(2), ref_j(3)],
                mid=lambda d: add_cite(d, [("[1,2,3]", True)]))


@case('R16 三条连续用范围', [(r'R16', 'PASS')])
def _r16_range3():
    return good(cite=None, refs=[ref_j(1), ref_j(2), ref_j(3)],
                mid=lambda d: add_cite(d, [("[1-3]", True)]))


@case('R16 不连续列举合规', [(r'R16', 'PASS')])
def _r16_noncontig():
    return good(cite=None, refs=[ref_j(1), ref_j(2), ref_j(3)],
                mid=lambda d: add_cite(d, [("[1,3]", True)]))


@case('R16 带空格标注应被检查到', [(r'R16', 'FAIL')],
      msg=[(r'R16', '3 条连续应用范围')])
def _r16_space():
    return good(cite=None, refs=[ref_j(1), ref_j(2), ref_j(3)],
                mid=lambda d: add_cite(d, [("[1, 2, 3]", True)]))


# ───────────────────────── R17 口语化 ─────────────────────────

@case('R17 无口语化', [(r'R17', 'PASS')])
def _r17_ok():
    return good()


@case('R17 固定说法命中', [(r'R17', 'FAIL')])
def _r17_bad():
    return good(body=["说白了，这种方案成本偏高。"])


@case('R17 句式级口语命中', [(r'R17', 'FAIL')])
def _r17_sentence():
    return good(body=["三种材料都得照顾到。"])


@case('R17 合法 hedging 不得误伤', [(r'R17', 'PASS')])
def _r17_hedge():
    return good(body=["该结论未必适用于全部线路条件，一定程度上受投资约束影响。"])


@case('R17 贵金属/昂贵不得误伤', [(r'R17', 'PASS')])
def _r17_expensive():
    return good(body=["贵金属材料价格昂贵，需要核算全寿命成本。"])


@case('R17 需要算出不得误伤', [(r'R17', 'PASS')])
def _r17_needcalc():
    return good(body=["需要算出各方案的等年值成本。"])


# ───────────────────────── R18 图表引用 ─────────────────────────

@case('R18 无图无表', [(r'R18', 'PASS')])
def _r18_none():
    return good()


@case('R18 引用形态全覆盖', [(r'R18', 'PASS')])
def _r18_forms():
    # 由图1可知 / 图1给出了 / 从图1可以看出 / 图1中 / 根据图1 / 图1的架构 / 图1和图2
    return good(body=[
        "表2 成本构成",
        "由表2可知，成本由三部分构成。",
        "图1 系统架构",
        "图1给出了整体架构。",
        "图2 成本对比",
        "从图2可以看出，铜方案成本最低。",
        "图3 灵敏度",
        "图3中给出了敏感性分析结果。",
        "图4 方案比选",
        "根据图4，选型建议如下。",
        "图5 运维成本",
        "图5的架构决定了运维成本。",
        "图6 寿命曲线",
        "图6和图7给出了寿命曲线。",
        "图7 更换周期",
    ])


@case('R18 图表真未引用须拦住', [(r'R18', 'FAIL')])
def _r18_missing():
    return good(body=["表2 成本构成", "成本由三部分构成。"])


@case('R18 正文句以表N开头不得当表题', [(r'R18', 'PASS')])
def _r18_body_sentence():
    # 「表 2 列出了…」是正文句，不是表题
    return good(body=["表 2 列出了三种材料的成本构成。"])


# ───────────────────────── R19 语体密度 ─────────────────────────

@case('R19 长正文无标记', [(r'R19', 'PASS')])
def _r19_ok():
    d = good()
    add_long_body(d)
    return d


@case('R19 长正文标记超标', [(r'R19', 'FAIL')])
def _r19_bad():
    d = good()
    add_long_body(d)
    for para in ["三种材料都得照顾到，拆开看各有各的限制。",
                 "便宜的材料行不通，贵金属方案意义不大。"]:
        new = d.add_paragraph(para)
        # 插到最后一个正文段之后（标题之前）
        for p in d.paragraphs:
            if p.text.strip() == LONG_PARAS[-1]:
                p._p.addnext(new._p)
                break
    return d


@case('R19 短正文显式跳过', [(r'R19', 'SKIP')])
def _r19_skip():
    return good()


@case('R19 Abstract 独立成段不得终止统计', [(r'R19', 'PASS')])
def _r19_en_excluded():
    d = good()
    body = d.paragraphs[1]._p
    h = d.add_paragraph("Abstract")
    t = d.add_paragraph("This paper addresses the material selection problem of railway grounding wire "
                        "and builds an adaptation framework based on life cycle cost decomposition, "
                        "comparing copper, aluminum and steel options in detail across installation, "
                        "operation and maintenance stages.")
    body.addnext(t._p)
    body.addnext(h._p)
    add_long_body(d)
    return d


@case('R19 英文摘要不得稀释分母', [(r'R19', 'PASS')])
def _r19_en_dilute():
    # 英文摘要独立成段时不得计入中文正文分母。
    # 用「命中数固定、正文长度仅靠英文摘要补足」的设计：若英文被计入则分母虚高、密度被压低。
    d = good(abstract=ABSTRACT)
    body = d.paragraphs[1]._p
    h = d.add_paragraph("Abstract")
    t = d.add_paragraph("This paper addresses the material selection problem of railway grounding wire "
                        "and builds an adaptation framework based on life cycle cost decomposition, "
                        "comparing copper, aluminum and steel options in detail across installation, "
                        "operation and maintenance stages, with sensitivity analysis and field validation.")
    body.addnext(t._p)
    body.addnext(h._p)
    add_long_body(d)
    return d


@case('R19 统计范围不得含题目摘要关键词', [(r'R19', 'PASS')])
def _r19_scope():
    # 分母只应含正文段落；题目/摘要/关键词/标题计入会把密度系统性压低
    d = good()
    add_long_body(d)
    return d


# ───────────────────────── 运行器 ─────────────────────────

LINE_RE = re.compile(r'^\[(PASS|FAIL|INFO|SKIP|WARN)\]\s*(.+?)(?:\s+—\s+(.*))?$')


def run_script(path, args):
    env = dict(os.environ)
    env['PYTHONIOENCODING'] = 'utf-8'
    r = subprocess.run([sys.executable, SCRIPT, path] + list(args),
                       capture_output=True, text=True, encoding='utf-8', env=env)
    out = r.stdout + r.stderr
    results = []
    for line in out.splitlines():
        raw = line.strip()
        m = LINE_RE.match(raw)
        if m:
            results.append((m.group(1), m.group(2), m.group(3) or '', raw))
    return results, out


def evaluate(name, build, expect, args, msg_checks):
    d = build()
    tmpdir = tempfile.mkdtemp(prefix='audit_reg_')
    path = os.path.join(tmpdir, name.replace(' ', '_').replace('/', '_') + '.docx')
    d.save(path)
    results, raw = run_script(path, args or DEFAULT_ARGS)

    problems = []
    for pat, want in expect:
        hits = [x for x in results if re.search(pat, x[1]) or re.search(pat, x[3])]
        if want == 'ABSENT':
            if hits:
                problems.append(f'  期望不出现 [{pat}]，实际出现: {hits[0][0]} {hits[0][1]}')
            continue
        if not hits:
            problems.append(f'  期望 [{pat}] = {want}，实际未出现该检查项')
            continue
        bad = [x for x in hits if x[0] != want]
        if bad:
            problems.append(f'  期望 [{pat}] = {want}，实际 {bad[0][0]} — {bad[0][1]} {bad[0][2][:60]}')

    for pat, sub in msg_checks:
        hits = [x for x in results if re.search(pat, x[1]) or re.search(pat, x[3])]
        if not hits:
            problems.append(f'  期望 [{pat}] 消息含 "{sub}"，实际无该检查项')
            continue
        if not any(sub in x[2] for x in hits):
            got = ' | '.join(x[2][:60] for x in hits)
            problems.append(f'  期望 [{pat}] 消息含 "{sub}"，实际: {got}')

    return problems, results


def main():
    argv = [a for a in sys.argv[1:] if not a.startswith('-')]
    verbose = '-v' in sys.argv
    filt = argv[0] if argv else ''

    selected = [c for c in CASES if filt in c[0]]
    if not selected:
        print(f'无用例匹配 "{filt}"')
        return 1

    failed = []
    for name, build, expect, args, msg_checks in selected:
        problems, results = evaluate(name, build, expect, args, msg_checks)
        mark = 'OK  ' if not problems else 'FAIL'
        print(f'[{mark}] {name}')
        if problems:
            failed.append((name, problems))
            for p in problems:
                print(p)
        if verbose:
            for st, nm, m, _raw in results:
                print(f'        [{st}] {nm}' + (f' — {m[:70]}' if m else ''))

    print('\n' + '=' * 56)
    print(f'用例 {len(selected)} 条，符合期望 {len(selected) - len(failed)} 条，不符 {len(failed)} 条')
    if failed:
        print('\n不符期望的用例（这些就是待修缺陷）：')
        for name, _ in failed:
            print(f'  · {name}')
        return 1
    print('全部符合期望。')
    return 0


if __name__ == '__main__':
    sys.exit(main())
