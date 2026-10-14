# -*- coding: utf-8 -*-
"""monthly-report 产物严格校验器（独立实现，不复用 build_monthly_report.py）

用法:
    python scripts/validate_monthly_report.py <源文件> <产物文件>

检查项:
  1. 全部 XML / rels 能被 ElementTree 解析
  2. 无 externalLinks 部件、无 <f> 公式
  3. 工作表为 ['0', '验收单编号去重']
  4. **行号完整性**：每个 <row> 的 r 必须是连续行号 1..N，
     每个 <c> 的行号必须等于其所属 <row> 的 r，行内无重复列
     —— WPS/Excel 按行的 r 属性定位，这项不一致会直接导致「数据丢了」
  5. 主表表头为约定的 30 列顺序
  6. 保留行数 = 白名单筛选后的期望行数
  7. 除「验收物资类别」外，逐行逐列与源文件比对应 0 差异
  8. 「验收物资类别」与独立重算的期望值应 0 差异
  9. 去重表 A 列编号、B1/B2、D/E 汇总正确

退出码 0 = 全部通过；1 = 有问题（明细打印到标准输出）。
"""
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, OrderedDict

import openpyxl

WHITELIST = ['孟平', '奇孟龙', '刘昊宇', '张宇', '郝炜珽', '张敏贤', '高虎', '刘敏', '马晓波', '兰志伟',
             '倪建磊', '屈建章', '张健', '张永强', '屈耀全', '杨宇杰', '张强', '高翌铭', '孙源']
S13 = ['神木市志远冬商贸有限公司', '鄂尔多斯市东胜区鑫阳光汽车配件有限公司',
       '鄂尔多斯市行万理汽车服务有限责任公司', '河北晟拓科技有限公司', '神木晋恒矿山机械设备有限公司']
S14 = ['金孚德（北京）石油科技有限公司', '鄂尔多斯市众星商贸有限公司',
       '内蒙古沃途供应链管理服务有限公司', '鄂尔多斯市泰新贸易有限责任公司']
S15 = ['鄂尔多斯市鑫富隆商贸有限责任公司', '呼和浩特市浩溶商贸有限责任公司', '鄂尔多斯市金属商贸有限责任公司']
S16 = ['鄂尔多斯市鑫富隆商贸有限责任公司', '内蒙古鲁源机电设备有限公司', '朔州市咏盛机电设备有限公司',
       '鄂尔多斯市驰鼎商贸有限公司', '内蒙古鹏洋机电设备有限公司', '内蒙古自治区泽卓矿山机电设备有限公司',
       '内蒙古宸瑀商贸有限公司', '伊金霍洛旗晶鑫商贸有限公司', '内蒙古宁泰矿山机电设备有限责任公司',
       '鄂尔多斯市欣圣商贸有限责任公司']
STEEL = ['角钢', '槽钢', '工字钢', '方钢', '圆钢', '扁钢', '钢板', '钢管', '钢带', '钢轨', '钢绞线', '螺纹钢', '钢筋', '无缝管']
SUMCATS = ['日常材料-通用钢材', '日常材料-常规油脂', '备品备件-生产辅助车辆备件', '日常材料-杂项材料']
NA = '#N/A'
LK = r'D:/仲泰/仲泰2025/验收物资类别.xlsx'
EXPECT_HDR = ['物料编码', '公司', 'SAP订单号', '供应商名称', '物料描述', '验收物资类别', '物资类别',
              '合同/订货函编号', '协议编号', '合同创建人', '协议类型', '需求计划编号', '采购数量', '单位',
              '验收数量', '验收金额', '库存地', '验收记录', '是否入库', '使用单位', '验收单创建人',
              '编制验收单时间', '验收申请编号', '验收单编号', '验收状态', '验收进度', '验收申请时间',
              '合同到货时间', '实际到货日期', '逾期天数']

problems = []


def norm(x):
    if x is None:
        return None
    s = str(x).strip()
    if not s:
        return None
    try:
        f = float(s)
        return str(int(f)) if f == int(f) else repr(f)
    except ValueError:
        return s


def check_row_integrity(path, sheet_part, label):
    """核心：行号必须连续且与单元格行号一致。"""
    z = zipfile.ZipFile(path)
    s = z.read(sheet_part).decode('utf-8')
    sd = s[s.find('<sheetData>'):s.find('</sheetData>')]
    rows = re.findall(r'<row [^>]*?(?:/>|>).*?</row>|<row [^>]*/>', sd, re.S)
    nums, bad, dup = [], 0, 0
    for rb in rows:
        m = re.search(r'<row r="(\d+)"', rb)
        if not m:
            problems.append('%s %s: 有 <row> 缺少 r 属性' % (label, sheet_part))
            continue
        rr = int(m.group(1))
        nums.append(rr)
        cells = re.findall(r'<c r="([A-Z]+)(\d+)"', rb)
        sub = {int(c[1]) for c in cells}
        cols = [c[0] for c in cells]
        if cols and len(cols) != len(set(cols)):
            dup += 1
        if sub and (sub != {rr}):
            bad += 1
            if bad <= 3:
                problems.append('%s %s: <row r="%d"> 内单元格行号是 %s'
                                % (label, sheet_part, rr, sorted(sub)[:4]))
    if nums != list(range(1, len(nums) + 1)):
        problems.append('%s %s: 行号不连续或不是从 1 开始（%d 行，范围 %s-%s）'
                        % (label, sheet_part, len(nums), min(nums), max(nums)))
    if bad:
        problems.append('%s %s: %d 行的行号与单元格行号不一致' % (label, sheet_part, bad))
    if dup:
        problems.append('%s %s: %d 行内存在重复列' % (label, sheet_part, dup))
    return len(rows)


def check_basic(path, label):
    z = zipfile.ZipFile(path)
    for n in z.namelist():
        if n.endswith('.xml') or n.endswith('.rels'):
            try:
                ET.fromstring(z.read(n))
            except Exception as e:
                problems.append('%s: %s XML 解析失败 %s' % (label, n, e))
        if 'externalLink' in n:
            problems.append('%s: 含 extarnalLink 部件 %s' % (label, n))
        if n.startswith('xl/worksheets/') and re.search(r'<f[ >]', z.read(n).decode('utf-8')):
            problems.append('%s: %s 含公式 <f>' % (label, n))


def load(path, sheet=None):
    wb = openpyxl.load_workbook(path, data_only=False)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    return wb, [list(r) for r in ws.iter_rows(values_only=True)]


def main(src, new):
    print('源: %s' % src)
    print('产物: %s' % new)

    check_basic(src, '源')
    check_basic(new, '产物')

    n1 = check_row_integrity(new, 'xl/worksheets/sheet1.xml', '产物')
    n2 = check_row_integrity(new, 'xl/worksheets/sheet2.xml', '产物')

    wb_n, nrows = load(new, '0')
    print('工作表: %s | 主表 %d 行 × %d 列 | 去重表 %d 行'
          % (wb_n.sheetnames, len(nrows), len(nrows[0]), n2))
    if wb_n.sheetnames != ['0', '验收单编号去重']:
        problems.append('产物工作表名不符: %s' % wb_n.sheetnames)

    hdr_s = [str(x).strip() if x is not None else '' for x in nrows[0]]
    is_src = {n: i for i, n in enumerate(hdr_s)}

    wb_s, srows = load(src, '0')
    hdr_s = [str(x).strip() if x is not None else '' for x in srows[0]]
    is_src = {n: i for i, n in enumerate(hdr_s)}
    print('源表头列数: %d' % len(srows[0]))
    if len(srows[0]) != 29:
        problems.append('源表头列数不是 29: %d' % len(srows[0]))

    hdr_n = [str(x).strip() if x is not None else '' for x in nrows[0]]
    if hdr_n != EXPECT_HDR:
        problems.append('产物表头不符:\n  实际=%s\n  期望=%s' % (hdr_n, EXPECT_HDR))
    else:
        print('产物表头 30 列顺序 正确')

    wl = set(WHITELIST)
    kept = [r for r in srows[1:]
            if r[is_src['验收单创建人']] is not None
            and str(r[is_src['验收单创建人']]).strip() in wl]
    print('源数据 %d 行 -> 期望保留 %d 行（删 %d）'
          % (len(srows) - 1, len(kept), len(srows) - 1 - len(kept)))
    if len(nrows) - 1 != len(kept):
        problems.append('行数不符: 产物 %d vs 期望 %d' % (len(nrows) - 1, len(kept)))

    wb_l, lrows = load(LK, 'Sheet2')
    tbl = OrderedDict()
    for r in lrows[1:]:
        k = norm(r[1]) if len(r) > 1 else None
        if k is None:
            continue
        tbl.setdefault(k, norm(r[6]) if len(r) > 6 else None)

    w13, w14, w15, w16 = set(S13), set(S14), set(S15), set(S16)
    hits = Counter()
    exp_cat = []
    for r in kept:
        code = norm(r[is_src['物料编码']])
        sup = str(r[is_src['供应商名称']] or '').strip()
        desc = str(r[is_src['物料描述']] or '')
        base = tbl.get(code) if code else None
        na = base is None or str(base).startswith('#')
        cat = base
        if sup in w13:
            cat, na = '备品备件-生产辅助车辆备件', False
            hits['13'] += 1
        if sup in w14:
            cat, na = '日常材料-常规油脂', False
            hits['14'] += 1
        if any(k in desc for k in STEEL) and sup in w15:
            cat, na = '日常材料-通用钢材', False
            hits['15'] += 1
        if sup in w16 and na:
            cat, na = '日常材料-杂项材料', False
            hits['16'] += 1
        exp_cat.append(NA if na else cat)
    print('期望 13/14/15/16 命中: %s | #N/A %d'
          % (dict(hits), exp_cat.count(NA),))

    cat_i = hdr_n.index('验收物资类别')
    diff_other = diff_cat = 0
    ex1, ex2 = [], []
    for ri in range(len(kept)):
        srow, nrow = kept[ri], nrows[ri + 1]
        for ci in range(len(hdr_n)):
            got = nrow[ci]
            if ci == cat_i:
                if str(got).strip() != exp_cat[ri]:
                    diff_cat += 1
                    if len(ex1) < 5:
                        ex1.append((ri + 2, exp_cat[ri], got))
                continue
            want = srow[is_src[hdr_n[ci]]]
            if norm(want) != norm(got):
                diff_other += 1
                if len(ex2) < 5:
                    ex2.append((ri + 2, hdr_n[ci], want, got))
    print('非分类列差异 %d | 分类列差异 %d' % (diff_other, diff_cat))
    if diff_other:
        problems.append('非分类列差异示例: %s' % ex2)
    if diff_cat:
        problems.append('分类列差异示例: %s' % ex1)

    ws_d = wb_n['验收单编号去重']
    dvals = [list(r) for r in ws_d.iter_rows(values_only=True)]
    codes, seen = [], set()
    for r in kept:
        v = r[is_src['验收单编号']]
        if v is None:
            continue
        v = str(v).strip()
        if v not in seen:
            seen.add(v)
            codes.append(v)
    if dvals[0][0] != '验收单编号' or dvals[0][1] != len(codes):
        problems.append('去重表 A1/B1 异常: %r %r' % (dvals[0][0], dvals[0][1]))
    if dvals[1][1] != len(kept):
        problems.append('去重表 B2 异常: %r vs %d' % (dvals[1][1], len(kept)))
    got_codes = [str(r[0]).strip() for r in dvals[1:] if r[0] is not None]
    if got_codes != codes:
        problems.append('去重表 A 列编号不符（期望 %d，实际 %d）'
                        % (len(codes), len(got_codes)))
    cnt = Counter(exp_cat)
    for i, c in enumerate(SUMCATS):
        rn = i + 1
        if dvals[rn - 1][3] != c or dvals[rn - 1][4] != cnt.get(c, 0):
            problems.append('去重表 D%d/E%d 异常: %r %r（期望 %s %d）'
                            % (rn, rn, dvals[rn - 1][3], dvals[rn - 1][4], c, cnt.get(c, 0)))
    print('去重表: A1=%r B1=%r B2=%r | D/E 汇总=%s'
          % (dvals[0][0], dvals[0][1], dvals[1][1],
             [(dvals[i][3], dvals[i][4]) for i in range(4)]))
    print('编号数 %d；步骤17 期望 %s' % (len(codes), [(c, cnt.get(c, 0)) for c in SUMCATS]))

    print()
    if problems:
        print('❌ 校验未通过（%d 项）：' % len(problems))
        for p in problems:
            print('  -', p)
        return 1
    print('✅ 全部通过：行号连续且与单元格一致、无外部链接/公式、表头 30 列正确、'
          '非分类列 0 差异、分类列 0 差异、去重表 A/B/D/E 正确。')
    return 0


if __name__ == '__main__':
    if len(sys.argv) != 3:
        sys.exit('用法: python _validate_monthly.py <源文件> <产物文件>')
    sys.exit(main(sys.argv[1], sys.argv[2]))
