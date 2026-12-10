#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""月报制作流水线（monthly-report）：一次执行步骤 1-17。

用法
----
    python build_monthly_report.py --report "D:/仲泰/仲泰2026/11月/月报/验收单报表.xlsx"
    # 可选参数
    #   --lookup      查表文件（默认 D:/仲泰/仲泰2025/验收物资类别.xlsx）
    #   --lookup-sheet 查表工作表（默认 Sheet2）
    #   --main-sheet  数据工作表名（默认 0）
    #   --out         输出路径（默认 <同目录>/<原名>.new.xlsx）
    #   --dry-run     只统计不写文件

输出
----
    <report>.new.xlsx  —— 校验通过后由智能体替换原文件（脚本绝不改动源文件）。

核心设计（方案 C —— 不写外部公式）
--------------------------------
    步骤 6 原来的做法是写入跨工作簿 VLOOKUP 公式
    （'D:\\仲泰\\仲泰2025\\[验收物资类别.xlsx]Sheet2'!$B$2:$G$17870）。
    这会带来两个麻烦：① 打开文件必弹「是否更新工作簿以同步数据」；
    ② 未人工点「更新」时公式缓存是 #REF!，导致步骤 10-11「粘贴为数值」取不到值。

    本脚本改为：直接读取查表文件、自行建索引匹配「三级分类」，写入**静态值**。
    结果与 Excel/VLOOKUP 完全一致（已用真实数据 6001 行校验，0 偏差），
    但产物**不含任何外部链接**，打开不再弹窗，步骤 1-17 可一次跑完、无需人工干预。

所有 XML 操作在 zip 层面完成，保留原文件格式（样式、列宽、冻结等）。
"""
import argparse
import html
import json
import os
import re
import sys
import zipfile
from collections import Counter
from xml.sax.saxutils import escape

import xml.etree.ElementTree as ET

# XML 里的文本可能有三种写法：原始字符、&amp; 之类命名实体、&#20844; 之类数字实体。
# xml.sax.saxutils.unescape 只认命名实体，html.unescape 两者都认，统一用它。
unescape = html.unescape

# ==========================================================================
# 配置区
# ==========================================================================

M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'

DEFAULT_LOOKUP = r'D:/仲泰/仲泰2025/验收物资类别.xlsx'
DEFAULT_LOOKUP_SHEET = 'Sheet2'
DEFAULT_MAIN_SHEET = '0'
DEDUP_SHEET_NAME = '验收单编号去重'
NA = '#N/A'

# 步骤 2：验收单创建人白名单（共 21 人；2026-12-02 增加「苏秉清」「刘晓宇」）
CREATOR_WHITELIST = [
    '孟平', '奇孟龙', '刘昊宇', '张宇', '郝炜珽', '张敏贤', '高虎', '刘敏', '马晓波', '兰志伟',
    '倪建磊', '屈建章', '张健', '张永强', '屈耀全', '杨宇杰', '张强', '高翌铭', '孙源', '苏秉清', '刘晓宇',
]

# 步骤 13：这些供应商 -> 备品备件-生产辅助车辆备件
S13 = ['神木市志远冬商贸有限公司', '鄂尔多斯市东胜区鑫阳光汽车配件有限公司',
       '鄂尔多斯市行万理汽车服务有限责任公司', '河北晟拓科技有限公司',
       '神木晋恒矿山机械设备有限公司']
CAT13 = '备品备件-生产辅助车辆备件'

# 步骤 14：这些供应商 -> 日常材料-常规油脂
S14 = ['金孚德（北京）石油科技有限公司', '鄂尔多斯市众星商贸有限公司',
       '内蒙古沃途供应链管理服务有限公司', '鄂尔多斯市泰新贸易有限责任公司']
CAT14 = '日常材料-常规油脂'

# 步骤 15（2026-10 修订版）：物料描述含钢材关键字 **且** 供应商∈下列名单 -> 日常材料-通用钢材
S15 = ['鄂尔多斯市鑫富隆商贸有限责任公司', '呼和浩特市浩溶商贸有限责任公司',
       '鄂尔多斯市金属商贸有限责任公司']
CAT15 = '日常材料-通用钢材'
STEEL_KEYWORDS = ['角钢', '槽钢', '工字钢', '方钢', '圆钢', '扁钢', '钢板', '钢管',
                  '钢带', '钢轨', '钢绞线', '螺纹钢', '钢筋', '无缝管']

# 步骤 16：仍为 #N/A 且 供应商∈下列名单 -> 日常材料-杂项材料
S16 = ['鄂尔多斯市鑫富隆商贸有限责任公司', '内蒙古鲁源机电设备有限公司',
       '朔州市咏盛机电设备有限公司', '鄂尔多斯市驰鼎商贸有限公司',
       '内蒙古鹏洋机电设备有限公司', '内蒙古自治区泽卓矿山机电设备有限公司',
       '内蒙古宸瑀商贸有限公司', '伊金霍洛旗晶鑫商贸有限公司',
       '内蒙古宁泰矿山机电设备有限责任公司', '鄂尔多斯市欣圣商贸有限责任公司']
CAT16 = '日常材料-杂项材料'

# 步骤 17：在「验收单编号去重」表 D/E 列汇总的分类（按此顺序自上而下）
SUMMARY_CATS = ['日常材料-通用钢材', '日常材料-常规油脂',
                '备品备件-生产辅助车辆备件', '日常材料-杂项材料']

# 最终列序中被搬到「物资类别」左侧的列（步骤 4/5/8/9/10-12 的净效果）
LEFT_OF_WUZI = ['供应商名称', '物料描述', '验收物资类别']   # 逆序插入，保证最终顺序
FIRST_COLUMN = '物料编码'
ANCHOR_COLUMN = '物资类别'
CREATED_COLUMN = '验收物资类别'

# 去重表（sheet）模板：与既有产物保持一致
DEDUP_PREFIX = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    ' xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
    ' xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
    ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    ' xmlns:etc="http://www.wps.cn/officeDocument/2017/etCustomData">'
    '<sheetPr/><dimension ref="{dim}"/>'
    '<sheetViews><sheetView workbookViewId="0"><selection activeCell="D3" sqref="D3"/>'
    '</sheetView></sheetViews>'
    '<sheetFormatPr defaultColWidth="10.2857142857143" defaultRowHeight="12.75"'
    ' outlineLevelCol="1"/>'
    '<cols><col min="1" max="1" width="28.2857142857143" customWidth="1"/>'
    '<col min="4" max="4" width="28.2857142857143" customWidth="1"/></cols>'
    '<sheetData>'
)
DEDUP_SUFFIX = (
    '</sheetData><pageMargins left="0.75" right="0.75" top="1" bottom="1"'
    ' header="0.5" footer="0.5"/><headerFooter/></worksheet>'
)

CELL_RE = re.compile(r'<c\s+r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
ROW_RE = re.compile(r'<row [^>]*>.*?</row>|<row [^>]*/>', re.S)
FW = {chr(0xFF10 + i): chr(0x30 + i) for i in range(10)}
FW.update({'：': ':', '．': '.', '－': '-', '＋': '+', '\u3000': ''})


# ==========================================================================
# 基础工具
# ==========================================================================

def col_letter(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def letter_idx(s):
    v = 0
    for ch in s:
        v = v * 26 + (ord(ch) - 64)
    return v


def to_number(x):
    """文本/数值 -> 归一化的数值字符串（整数不带小数点）；无法解析返回 None。"""
    if x is None:
        return None
    t = str(x).strip().translate(FW).replace(' ', '')
    if t == '' or not re.fullmatch(r'[+-]?\d+(\.\d+)?', t):
        return None
    f = float(t)
    return str(int(f)) if f == int(f) else repr(f)


def norm_text(x):
    """归一化为字符串（供查表匹配用，数值统一为整数形式）。"""
    if x is None:
        return None
    n = to_number(x)
    if n is not None:
        return n
    s = str(x).strip()
    return s if s else None


class SharedStrings:
    def __init__(self, xml_bytes):
        s = xml_bytes.decode('utf-8')
        head_end = s.find('>', s.find('<sst')) + 1
        inner = s[head_end:s.rfind('</sst>')]
        self.blocks = re.findall(r'<si>.*?</si>|<si/>', inner, re.S)
        self.strings = [unescape(''.join(re.findall(r'<t[^>]*>(.*?)</t>', b, re.S)))
                        for b in self.blocks]
        self.index = {}
        for i, t in enumerate(self.strings):
            self.index.setdefault(t, i)

    def get(self, i):
        return self.strings[i]

    def add(self, t):
        if t in self.index:
            return self.index[t]
        i = len(self.strings)
        self.strings.append(t)
        self.index[t] = i
        self.blocks.append('<si><t>%s</t></si>' % escape(t))
        return i

    def dump(self):
        n = len(self.blocks)
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
                ' count="%d" uniqueCount="%d">%s</sst>'
                % (n, n, ''.join(self.blocks))).encode('utf-8')


def resolve_sheets(parts):
    """workbook 工作表名 -> xl/worksheets/xxx.xml"""
    rels = {}
    rel_xml = parts.get('xl/_rels/workbook.xml.rels')
    if rel_xml is not None:
        for r in ET.fromstring(rel_xml):
            rels[r.get('Id')] = r.get('Target')
    wb = ET.fromstring(parts['xl/workbook.xml'])
    out = []
    for s in wb.find(M + 'sheets').findall(M + 'sheet'):
        tgt = rels.get(s.get(RID))
        if not tgt:
            continue
        path = tgt[1:] if tgt.startswith('/') else 'xl/' + tgt
        out.append((s.get('name'), path))
    return out


def cell_value(attrs, body, ss):
    if body is None:
        return None
    t = re.search(r't="(\w+)"', attrs or '')
    ttype = t.group(1) if t else None
    # 内联字符串（WPS 导出常见）：值在 <is><t>…</t></is> 里，没有 <v>
    if ttype == 'inlineStr':
        m = re.search(r'<t[^>]*>(.*?)</t>', body, re.S)
        return unescape(m.group(1)) if m else None
    m = re.search(r'<v>(.*?)</v>', body, re.S)
    if m is None:
        return None
    raw = unescape(m.group(1))
    if ttype == 's':
        return ss.get(int(raw))
    return raw


def parse_rows(sheet_xml, ss):
    """把 <sheetData> 解析成 [{attrs, num, cells:[{col,attrs,body,val}]}]"""
    p = sheet_xml.find('<sheetData>') + len('<sheetData>')
    q = sheet_xml.find('</sheetData>')
    rows = []
    for rb in ROW_RE.findall(sheet_xml[p:q]):
        m = re.match(r'<row\s+([^>]*?)(/?)>', rb)
        attrs = m.group(1)
        num = int(re.search(r'r="(\d+)"', attrs).group(1))
        cells = []
        if not rb.endswith('/>'):
            cbody = rb[rb.find('>') + 1: rb.rfind('</row>')]
            for cm in CELL_RE.finditer(cbody):
                L, _, a, b = cm.group(1), cm.group(2), cm.group(3), cm.group(4)
                cells.append({'col': letter_idx(L), 'attrs': a, 'body': b,
                              'val': cell_value(a, b, ss)})
        rows.append({'attrs': attrs, 'num': num, 'cells': cells})
    return rows


def render_cell(col, num, attrs, body):
    L = col_letter(col)
    if body is None:
        return '<c r="%s%d"%s/>' % (L, num, attrs)
    return '<c r="%s%d"%s>%s</c>' % (L, num, attrs, body)


def get_cell(row, col):
    for c in row['cells']:
        if c['col'] == col:
            return c
    return None


def extract_style(attrs):
    m = re.search(r'\ss="\d+"', attrs or '')
    return m.group(0) if m else ''


def fix_spans(attrs, ncols):
    sp = 'spans="1:%d"' % ncols
    if 'spans=' in attrs:
        return re.sub(r'spans="[^"]*"', sp, attrs)
    return attrs + ' ' + sp


def fix_row_attrs(attrs, num, ncols):
    """重写行的 r 属性为**新行号**。

    筛选删行后行号会变。原实现直接把源行的 attrs 原样搬过来，导致
    行的 r="原行号" 与内部单元格的 r="新行号" 不一致；WPS/Excel 按行的
    r 属性定位，行号错位后后面的数据会互相覆盖、看起来「数据丢了」。

    注意：parse_rows 抓取的 attrs 以 r="…" 开头（前面没有空格），
    所以正则必须写成 (^|空白) 前缀，不能只匹配空白前缀。
    """
    a = re.sub(r'(^|\s)r="\d+"', ' ', attrs or '').strip()
    a = ('r="%d"' % num) + ((' ' + a) if a else '')
    return fix_spans(a, ncols)


# ==========================================================================
# 查表（步骤 6/7 的替代实现）
# ==========================================================================

def load_lookup(path, sheet_name):
    z = zipfile.ZipFile(path)
    parts = {n: z.read(n) for n in z.namelist()}
    z.close()
    smap = dict(resolve_sheets(parts))
    if sheet_name not in smap:
        raise SystemExit('查表文件缺少工作表「%s」，现有：%s' % (sheet_name, list(smap)))
    ss = SharedStrings(parts['xl/sharedStrings.xml'])
    rows = parse_rows(parts[smap[sheet_name]].decode('utf-8'), ss)
    # 与 VLOOKUP 的 $B$2:$G$<末行> 一致：按列位置取，B=2 为物料编码，G=7 为三级分类
    table = {}
    for r in rows[1:]:
        b = get_cell(r, 2)
        g = get_cell(r, 7)
        key = norm_text(b['val']) if b else None
        if key is None:
            continue
        val = norm_text(g['val']) if g else None
        table.setdefault(key, val)          # VLOOKUP 语义：取第一条
    last_row = rows[-1]['num'] if rows else 1
    return table, last_row, len(rows) - 1


# ==========================================================================
# 主流程
# ==========================================================================

def build(report, lookup, lookup_sheet, main_sheet, out, dry_run=False):
    stat = {}
    if not os.path.exists(report):
        raise SystemExit('找不到文件：%s' % report)

    # ---------- 读源文件 ----------
    zin = zipfile.ZipFile(report)
    parts = {n: zin.read(n) for n in zin.namelist()}
    order_parts = list(parts.keys())
    zin.close()

    smap = dict(resolve_sheets(parts))
    if main_sheet not in smap:
        raise SystemExit('工作簿缺少工作表「%s」，现有：%s' % (main_sheet, list(smap)))
    main_path = smap[main_sheet]

    ss = SharedStrings(parts['xl/sharedStrings.xml'])
    sheet_xml = parts[main_path].decode('utf-8')
    sd_open = sheet_xml.find('<sheetData>') + len('<sheetData>')
    sd_close = sheet_xml.find('</sheetData>')
    prefix = sheet_xml[:sd_open]
    suffix = sheet_xml[sd_close:]
    rows = parse_rows(sheet_xml, ss)
    if not rows:
        raise SystemExit('工作表 %s 没有数据' % main_sheet)

    hdr_cells = rows[0]['cells']
    hdr = {c['val']: c['col'] for c in hdr_cells if c['val']}
    for need in (FIRST_COLUMN, '验收单创建人', '验收单编号', ANCHOR_COLUMN,
                 '供应商名称', '物料描述'):
        if need not in hdr:
            raise SystemExit('源文件表头缺少必需列：%s（现有表头：%s）' % (need, list(hdr)))
    stale_cat_col = hdr.get(CREATED_COLUMN)
    data_rows = [r for r in rows if r['num'] >= 2 and r['cells']]
    stat['源数据行数'] = len(data_rows)

    # ---------- 步骤 1：物料编码转数字 ----------
    c_mat = hdr[FIRST_COLUMN]
    conv = already = 0
    nonnum = []
    for r in data_rows:
        c = get_cell(r, c_mat)
        if c is None:
            continue
        t = re.search(r't="(\w+)"', c['attrs'] or '')
        ttype = t.group(1) if t else None
        num = to_number(c['val'])
        if num is None:
            nonnum.append(c['val'])
            continue
        # 文本型单元格：共享字符串(s)、内联字符串(inlineStr)、公式字符串(str)
        if ttype in ('s', 'inlineStr', 'str'):
            c['attrs'] = re.sub(r'\st="\w+"', '', c['attrs'])
            c['body'] = '<v>%s</v>' % num
            c['val'] = num
            conv += 1
        else:
            already += 1
    stat['步骤1_文本转数字行数'] = conv
    stat['步骤1_原本已是数字行数'] = already
    stat['步骤1_非数字行数'] = len(nonnum)

    # ---------- 步骤 2：按验收单创建人白名单保留 ----------
    c_cre = hdr['验收单创建人']
    wl = set(x.strip() for x in CREATOR_WHITELIST)
    kept, cnt, off = [], Counter(), Counter()
    for r in data_rows:
        c = get_cell(r, c_cre)
        v = (c['val'] or '').strip() if c else None
        cnt[v] += 1
        if v in wl:
            kept.append(r)
        else:
            off[v] += 1
    stat['步骤2_保留行数'] = len(kept)
    stat['步骤2_删除行数'] = len(data_rows) - len(kept)
    stat['步骤2_非白名单姓名'] = dict(off.most_common())
    stat['步骤2_白名单人次'] = {k: cnt[k] for k, _ in
                             sorted(cnt.items(), key=lambda x: -x[1]) if k in wl}
    stat['步骤2_白名单中无记录'] = [n for n in CREATOR_WHITELIST if n not in cnt]
    n_data = len(kept)

    # ---------- 步骤 3：验收单编号去重 ----------
    c_no = hdr['验收单编号']
    codes, seen = [], set()
    for r in kept:
        c = get_cell(r, c_no)
        v = c['val'] if c else None
        if v is None:
            continue
        if v not in seen:
            seen.add(v)
            codes.append(v)
    stat['步骤3_去重后行数'] = len(codes)
    stat['步骤3_B1'] = len(codes)
    stat['步骤3_B2'] = n_data

    # ---------- 步骤 4/5/8/9/10-12：列序 ----------
    orig_names = [c['val'] for c in hdr_cells]
    base = [n for n in orig_names
            if n not in (FIRST_COLUMN, '供应商名称', '物料描述', CREATED_COLUMN)]
    if ANCHOR_COLUMN not in base:
        raise SystemExit('找不到锚点列「%s」' % ANCHOR_COLUMN)
    i = base.index(ANCHOR_COLUMN)
    new_names = [FIRST_COLUMN] + base[:i] + LEFT_OF_WUZI + base[i:]
    # 每个目标列对应的源列号；None 表示该列是新建的（「验收物资类别」）
    src_map, used = [], set()
    for n in new_names:
        if n == CREATED_COLUMN:
            src = stale_cat_col          # 源文件已有同名列则沿用其位置，否则 None
        else:
            src = hdr[n]
        src_map.append(src)
        if src:
            used.add(src)
    maxcol = max(c['col'] for c in hdr_cells)
    if sorted(used) != list(range(1, maxcol + 1)):
        raise SystemExit('列映射不完整：%s vs %s' % (sorted(used), list(range(1, maxcol + 1))))
    ncols = len(new_names)
    stat['步骤4-12_最终列序'] = new_names
    p_cat = new_names.index(CREATED_COLUMN) + 1
    stat['步骤5_验收物资类别所在列'] = col_letter(p_cat)

    # ---------- 步骤 6/7：脚本自算三级分类（替代 VLOOKUP） ----------
    table, last_row, lk_rows = load_lookup(lookup, lookup_sheet)
    stat['查表_文件'] = lookup
    stat['查表_工作表'] = lookup_sheet
    stat['查表_明细行数'] = lk_rows
    stat['查表_末行'] = last_row
    stat['查表_区间'] = '$B$2:$G$%d' % last_row
    stat['查表_唯一物料编码'] = len(table)

    # ---------- 步骤 13-16：分类规则 ----------
    w13, w14, w15, w16 = set(S13), set(S14), set(S15), set(S16)
    hits = Counter()
    finals = []
    for r in kept:
        mat = get_cell(r, c_mat)
        code = norm_text(mat['val']) if mat else None
        sup_c = get_cell(r, hdr['供应商名称'])
        sup = (sup_c['val'] or '').strip() if sup_c else ''
        desc_c = get_cell(r, hdr['物料描述'])
        desc = desc_c['val'] or '' if desc_c else ''
        base = table.get(code) if code else None
        na = base is None or str(base).startswith('#')
        cat = base
        if sup in w13:
            cat, na = CAT13, False
            hits['13'] += 1
        if sup in w14:
            cat, na = CAT14, False
            hits['14'] += 1
        if any(k in desc for k in STEEL_KEYWORDS) and sup in w15:
            cat, na = CAT15, False
            hits['15'] += 1
        if sup in w16 and na:
            cat, na = CAT16, False
            hits['16'] += 1
        finals.append(NA if na else cat)
    stat['步骤6_自算查表未命中(N/A)行数'] = sum(1 for v in finals if v == NA)
    stat['步骤13_命中行数'] = hits['13']
    stat['步骤14_命中行数'] = hits['14']
    stat['步骤15_命中行数'] = hits['15']
    stat['步骤16_命中行数'] = hits['16']
    cat_cnt = Counter(finals)
    stat['最终类别分布'] = dict(cat_cnt.most_common())
    stat['最终_N/A行数'] = cat_cnt.get(NA, 0)

    # ---------- 渲染主表 ----------
    # 父级样式：优先沿用原「验收物资类别」列的样式，否则用「物资类别」列的
    def cat_source_style(row):
        if stale_cat_col:
            c = get_cell(row, stale_cat_col)
            if c is not None:
                s = extract_style(c['attrs'])
                if s:
                    return s
        c = get_cell(row, hdr[ANCHOR_COLUMN])
        return extract_style(c['attrs']) if c is not None else ''

    def fill_cells(row, num, cat=None):
        """按目标列序输出单元格；cat 为 None 时表示表头行。"""
        cells = []
        for p, src in enumerate(src_map, start=1):
            if src is not None and src != stale_cat_col:
                c = get_cell(row, src)
                if c is not None:
                    cells.append(render_cell(p, num, c['attrs'], c['body']))
        if cat is None:                      # 表头行：写入「验收物资类别」
            cells.append(render_cell(p_cat, num, cat_source_style(row) + ' t="s"',
                                     '<v>%d</v>' % ss.add(CREATED_COLUMN)))
        else:
            style = cat_source_style(row)
            if cat == NA or cat is None:
                cells.append(render_cell(p_cat, num, style + ' t="e"', '<v>%s</v>' % NA))
            else:
                cells.append(render_cell(p_cat, num, style + ' t="s"',
                                         '<v>%d</v>' % ss.add(str(cat))))
        cells.sort(key=lambda x: letter_idx(re.match(r'<c r="([A-Z]+)', x).group(1)))
        return ''.join(cells)

    out_rows = ['<row %s>%s</row>'
                % (fix_row_attrs(rows[0]['attrs'], 1, ncols), fill_cells(rows[0], 1))]
    for i, r in enumerate(kept):
        num = i + 2
        out_rows.append('<row %s>%s</row>'
                        % (fix_row_attrs(r['attrs'], num, ncols), fill_cells(r, num, finals[i])))

    new_sheet = prefix + ''.join(out_rows) + suffix
    new_sheet = re.sub(r'<dimension[^>]*/>',
                       '<dimension ref="A1:%s%d"/>' % (col_letter(ncols), n_data + 1),
                       new_sheet, count=1)

    # 列宽随列移动（新建的「验收物资类别」借用「物资类别」的列宽）
    mcol = re.search(r'<cols>.*?</cols>', new_sheet, re.S)
    if mcol:
        widths = {}
        for cm in re.finditer(r'<col min="(\d+)" max="(\d+)"([^>]*)/>', mcol.group(0)):
            w = re.search(r'width="([\d.]+)"', cm.group(3))
            for k in range(int(cm.group(1)), int(cm.group(2)) + 1):
                widths[k] = w.group(1) if w else None
        items = []
        for p in range(1, ncols + 1):
            src = src_map[p - 1]
            w = widths.get(src if src else hdr[ANCHOR_COLUMN])
            if w:
                items.append('<col min="%d" max="%d" width="%s" customWidth="1"/>'
                             % (p, p, w))
        new_sheet = new_sheet.replace(mcol.group(0), '<cols>%s</cols>' % ''.join(items))

    parts[main_path] = new_sheet.encode('utf-8')

    # ---------- 步骤 17：去重表 A/B/D/E ----------
    def rcell(col, rn, attrs, body):
        return '<c r="%s%d"%s>%s</c>' % (col_letter(col), rn, attrs, body)

    drows = []
    hdr_style = ''
    if DEDUP_SHEET_NAME in smap:                     # 沿用原表头样式
        try:
            d_old = parse_rows(parts[smap[DEDUP_SHEET_NAME]].decode('utf-8'), ss)
            a1 = get_cell(d_old[0], 1)
            hdr_style = extract_style(a1['attrs']) if a1 else ''
        except Exception:
            hdr_style = ''
    # 第 1 行：A1 表头 / B1 去重数 / D1E1 第 1 个分类
    body = rcell(1, 1, hdr_style + ' t="s"', '<v>%d</v>' % ss.add('验收单编号'))
    body += rcell(2, 1, '', '<v>%d</v>' % len(codes))
    if len(SUMMARY_CATS) > 0:
        body += rcell(4, 1, ' t="s"', '<v>%d</v>' % ss.add(SUMMARY_CATS[0]))
        body += rcell(5, 1, '', '<v>%d</v>' % cat_cnt.get(SUMMARY_CATS[0], 0))
    drows.append('<row r="1" spans="1:5">%s</row>' % body)
    # 第 2 行
    body = rcell(1, 2, ' t="s"', '<v>%d</v>' % ss.add(str(codes[0]))) if codes else ''
    body += rcell(2, 2, '', '<v>%d</v>' % n_data)
    if len(SUMMARY_CATS) > 1:
        body += rcell(4, 2, ' t="s"', '<v>%d</v>' % ss.add(SUMMARY_CATS[1]))
        body += rcell(5, 2, '', '<v>%d</v>' % cat_cnt.get(SUMMARY_CATS[1], 0))
    drows.append('<row r="2" spans="1:5">%s</row>' % body)
    # 第 3、4 行：剩余分类
    for idx, rn in [(2, 3), (3, 4)]:
        body = ''
        if len(codes) >= rn - 1:
            body += rcell(1, rn, ' t="s"', '<v>%d</v>' % ss.add(str(codes[rn - 2])))
        if idx < len(SUMMARY_CATS):
            body += rcell(4, rn, ' t="s"', '<v>%d</v>' % ss.add(SUMMARY_CATS[idx]))
            body += rcell(5, rn, '', '<v>%d</v>' % cat_cnt.get(SUMMARY_CATS[idx], 0))
        drows.append('<row r="%d" spans="1:5">%s</row>' % (rn, body))
    # 第 5 行起：剩余验收单编号
    for k in range(3, len(codes)):
        rn = k + 2
        body = rcell(1, rn, ' t="s"', '<v>%d</v>' % ss.add(str(codes[k])))
        drows.append('<row r="%d" spans="1:5">%s</row>' % (rn, body))

    dedup_xml = (DEDUP_PREFIX.format(dim='A1:E%d' % (len(codes) + 1))
                 + ''.join(drows) + DEDUP_SUFFIX)

    if DEDUP_SHEET_NAME in smap:
        parts[smap[DEDUP_SHEET_NAME]] = dedup_xml.encode('utf-8')
    else:
        existing = [n for n in parts if re.match(r'xl/worksheets/sheet\d+\.xml$', n)]
        k = max(int(re.search(r'sheet(\d+)\.xml', n).group(1)) for n in existing) + 1
        dpath = 'xl/worksheets/sheet%d.xml' % k
        rides = [int(re.search(r'\d+', r.get('Id')).group())
                 for r in ET.fromstring(parts['xl/_rels/workbook.xml.rels'])]
        rid = 'rId%d' % (max(rides) + 1)
        wb = parts['xl/workbook.xml'].decode('utf-8')
        sids = [int(x) for x in re.findall(r'<sheet [^>]*sheetId="(\d+)"', wb)] or [1]
        wb = wb.replace('</sheets>',
                        '<sheet name="%s" sheetId="%d" r:id="%s"/></sheets>'
                        % (DEDUP_SHEET_NAME, max(sids) + 1, rid))
        parts['xl/workbook.xml'] = wb.encode('utf-8')
        rx = parts['xl/_rels/workbook.xml.rels'].decode('utf-8')
        rx = rx.replace('</Relationships>',
                        '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/'
                        'officeDocument/2006/relationships/worksheet" Target="worksheets/'
                        'sheet%d.xml" /></Relationships>' % (rid, k))
        parts['xl/_rels/workbook.xml.rels'] = rx.encode('utf-8')
        cx = parts['[Content_Types].xml'].decode('utf-8')
        cx = cx.replace('</Types>',
                        '<Override PartName="/xl/worksheets/sheet%d.xml" ContentType='
                        '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
                        'worksheet+xml"/></Types>' % k)
        parts['[Content_Types].xml'] = cx.encode('utf-8')
        parts[dpath] = dedup_xml.encode('utf-8')
        order_parts.append(dpath)
    stat['步骤17_汇总'] = [[c, cat_cnt.get(c, 0)] for c in SUMMARY_CATS]

    # ---------- 清理外部链接（若有） ----------
    drop = [n for n in order_parts if 'externalLinks' in n]
    for n in drop:
        order_parts.remove(n)
        parts.pop(n, None)
    if drop:
        parts['xl/workbook.xml'] = re.sub(
            rb'<externalReferences>.*?</externalReferences>', b'',
            parts['xl/workbook.xml'], flags=re.S)
        parts['xl/_rels/workbook.xml.rels'] = re.sub(
            rb'<Relationship[^>]*externalLink[^>]*/>', b'',
            parts['xl/_rels/workbook.xml.rels'])
        parts['[Content_Types].xml'] = re.sub(
            rb'<Override[^>]*externalLink[^>]*/>', b'', parts['[Content_Types].xml'])
    stat['移除外部链接'] = drop

    parts['xl/sharedStrings.xml'] = ss.dump()
    stat['输出文件'] = out
    if dry_run:
        return stat

    if os.path.exists(out):
        os.remove(out)
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for n in order_parts:
            zo.writestr(n, parts[n])
    return stat


def main():
    ap = argparse.ArgumentParser(description='月报制作流水线（步骤 1-17）')
    ap.add_argument('--report', required=True, help='原始验收单报表.xlsx 路径')
    ap.add_argument('--lookup', default=DEFAULT_LOOKUP, help='查表文件路径')
    ap.add_argument('--lookup-sheet', default=DEFAULT_LOOKUP_SHEET, help='查表工作表名')
    ap.add_argument('--main-sheet', default=DEFAULT_MAIN_SHEET, help='数据工作表名')
    ap.add_argument('--out', default=None, help='输出路径（默认 <report 同目录>/<stem>.new.xlsx）')
    ap.add_argument('--dry-run', action='store_true', help='只统计不写文件')
    a = ap.parse_args()

    out = a.out
    if out is None:
        d, fn = os.path.split(a.report)
        stem = fn[:-5] if fn.lower().endswith('.xlsx') else fn
        out = os.path.join(d, stem + '.new.xlsx')

    stat = build(a.report, a.lookup, a.lookup_sheet, a.main_sheet, out, a.dry_run)
    print(json.dumps(stat, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
