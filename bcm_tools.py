#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BCM-D W02B 覆盖率分析工具  v1.0
────────────────────────────────────────────────────────────────
功能:
  · 加载 BCM-D EOL 测试规范（FBCM / RBCM Sheet）
  · 加载 FBCM / RBCM 台架测试报告（.xlsx）
  · 按管脚匹配规范与报告，统计覆盖率 / Pass / Fail
  · 在界面展示明细，支持按状态筛选
  · 一键导出完整覆盖率 Excel（6个 Sheet）

依赖: pip install PyQt5 openpyxl
"""

import sys, os, re, traceback

try:
    import openpyxl
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGridLayout, QLabel, QLineEdit, QPushButton, QComboBox,
    QTableWidget, QTableWidgetItem, QFileDialog, QProgressBar,
    QStatusBar, QGroupBox, QHeaderView, QMessageBox,
    QAbstractItemView, QTabWidget, QSizePolicy, QFrame,
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QBrush, QPalette


# ══════════════════════════════════════════════════════════════════
#  Excel 样式常量
# ══════════════════════════════════════════════════════════════════
if openpyxl:
    _FILL_PASS  = PatternFill('solid', fgColor='C6EFCE')
    _FILL_FAIL  = PatternFill('solid', fgColor='FFC7CE')
    _FILL_SKIP  = PatternFill('solid', fgColor='FFEB9C')
    _FILL_UNCOV = PatternFill('solid', fgColor='D9D9D9')
    _FILL_HDR   = PatternFill('solid', fgColor='1F4E79')
    _FILL_HDR2  = PatternFill('solid', fgColor='2E75B6')
    _FONT_HDR   = Font(bold=True, color='FFFFFF', size=10)
    _FONT_BOLD  = Font(bold=True, size=10)
    _AL_C = Alignment(horizontal='center', vertical='center', wrap_text=True)
    _AL_L = Alignment(horizontal='left',   vertical='center', wrap_text=True)
    _thin = Side(style='thin', color='BBBBBB')
    _BD   = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

    def _xl_cell(ws, r, c, v='', fill=None, font=None, align=None):
        cl = ws.cell(r, c, v)
        if fill:  cl.fill  = fill
        if font:  cl.font  = font
        cl.alignment = align if align else _AL_L
        cl.border = _BD
        return cl


# ══════════════════════════════════════════════════════════════════
#  核心数据函数
# ══════════════════════════════════════════════════════════════════

def _is_num(v):
    try: float(v); return True
    except: return False


def load_spec_sheet(spec_path: str, sheet_name: str) -> list:
    """
    从规范 Excel 读取指定 sheet (FBCM/RBCM) 的 W02B=YES 条目。
    · 使用 read_only=False 模式，正确解析合并单元格（merged cells）的期望值。
    · 对 O_Hbri 型 H-桥配对管脚自动继承上一个有期望值的行。
    返回 list[dict]: type/desc/pin/pin_raw/expect/sheet
    """
    wb = load_workbook(spec_path, data_only=True)   # read_only=False 才能读合并单元格
    if sheet_name not in wb.sheetnames:
        wb.close()
        raise ValueError(f'规范文件中未找到 Sheet "{sheet_name}"')
    ws = wb[sheet_name]

    # 构建合并单元格补全表：非锚点格 (row,col) → 锚点值
    merged_lookup: dict = {}
    for mr in ws.merged_cells.ranges:
        anchor_val = ws.cell(mr.min_row, mr.min_col).value
        for row in range(mr.min_row, mr.max_row + 1):
            for col in range(mr.min_col, mr.max_col + 1):
                if (row, col) != (mr.min_row, mr.min_col):
                    merged_lookup[(row, col)] = anchor_val

    hdr = [str(ws.cell(1, c).value or '').strip()
           for c in range(1, ws.max_column + 1)]

    def ci(name): return hdr.index(name) if name in hdr else -1
    w02b_ci = ci('W02B'); pin_ci  = ci('连接器管脚')
    type_ci = ci('接口类型'); desc_ci = ci('功能描述')
    exp_ci  = ci('期望值')

    def _cv(row_num: int, col_idx: int) -> str:
        """读取单元格值，自动补全合并单元格。"""
        c = col_idx + 1   # 转为 1-indexed
        val = ws.cell(row_num, c).value
        if val is None:
            val = merged_lookup.get((row_num, c))
        return str(val or '').strip()

    items = []; prev_type = ''; prev_ohbri_exp = ''
    for ri in range(2, ws.max_row + 1):
        itype = _cv(ri, type_ci) if type_ci >= 0 else ''
        if itype: prev_type = itype
        else:     itype = prev_type

        exp = _cv(ri, exp_ci) if exp_ci >= 0 else ''

        # 在 W02B 过滤前跟踪 O_Hbri 前驱期望值（含 W02B=NO 行）
        desc_raw = _cv(ri, desc_ci) if desc_ci >= 0 else ''
        is_ohbri = 'O_Hbri' in itype or 'O_Hbri' in desc_raw
        if is_ohbri and exp:
            prev_ohbri_exp = exp

        if w02b_ci >= 0 and _cv(ri, w02b_ci).upper() != 'YES':
            continue

        desc = desc_raw or (_cv(ri, desc_ci) if desc_ci >= 0 else '')
        pin  = _cv(ri, pin_ci) if pin_ci >= 0 else ''

        # O_Hbri H-桥配对管脚继承期望值
        if is_ohbri and not exp and prev_ohbri_exp:
            exp = prev_ohbri_exp

        pin_n = pin.upper() if pin and pin not in ('NA', 'nan', 'None', '') else 'NA'
        items.append(dict(sheet=sheet_name, type=itype, desc=desc,
                          pin=pin_n, pin_raw=pin, expect=exp))
    wb.close()
    return items


def load_report(path: str, fname: str) -> tuple:
    """
    读取报告 Excel 第2个 sheet，返回 (cases_dict, na_cases_list)。
    cases_dict  : { pin_upper → [case_entry, ...] }
    na_cases    : 无管脚的 case 列表（用于 NA 管脚项匹配）
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    sn = wb.sheetnames[1]
    ws = wb[sn]
    next(ws.iter_rows(max_row=1, values_only=True))  # skip header

    def _sv(v):
        """None-safe str: preserves 0/0.0, converts None to ''."""
        return '' if v is None else str(v).strip()

    cases = {}; na_cases = []; cur = None
    for r in ws.iter_rows(min_row=2, values_only=True):
        case_no = _sv(r[0])
        pin_raw = _sv(r[1])
        name    = _sv(r[3])
        method  = _sv(r[4])
        upper   = _sv(r[5])
        lower   = _sv(r[6])
        data    = _sv(r[7])
        result  = _sv(r[8])

        if case_no:
            pin_n = pin_raw.upper() if pin_raw else 'NA'
            cur = dict(file=fname, case_no=case_no, case_name=name,
                       pin_raw=pin_raw, result=result, steps=[])
            if pin_n == 'NA' or not pin_raw:
                na_cases.append(cur)
            else:
                for p in re.split(r'[/、,\s]+', pin_n):
                    p = p.strip()
                    if p:
                        cases.setdefault(p, []).append(cur)
        elif cur is not None:
            has_num = _is_num(upper) or _is_num(lower)
            has_eq  = '==' in method and lower not in ('', 'NA', 'None', 'nan')
            is_freq = (('频率' in name or '占空比' in name) and
                       data not in ('', 'None', 'nan'))
            if has_num or has_eq or is_freq:
                cur['steps'].append(dict(
                    name=name, method=method,
                    upper=upper, lower=lower,
                    data=data, result=result))
    wb.close()
    return cases, na_cases


_RANK = {'fail': 3, 'pass': 2, 'skipped': 1, 'done': 0, '': 0}


def _best_case(cases_list):
    return max(cases_list, key=lambda x: _RANK.get(str(x['result']).lower().strip(), 0))


def _match_na(desc: str, na_cases: list):
    kw = re.sub(r'[（(（].*?[)）)]', '', desc).strip()[:10]
    if not kw or len(kw) < 2:
        return None
    for entry in na_cases:
        if kw in entry['case_name']:
            return entry
    for char in kw:
        if '\u4e00' <= char <= '\u9fff':
            for entry in na_cases:
                if kw[:4] in entry['case_name']:
                    return entry
            break
    return None


def do_match(spec_items: list, cases: dict, na_cases: list) -> list:
    """返回 [(spec_item, matched_entry_or_None, status_str)]"""
    results = []
    for item in spec_items:
        pin = item['pin']
        if pin == 'NA':
            matched = _match_na(item['desc'], na_cases)
        else:
            pins = re.split(r'[/、,\s]+', pin)
            matched_list = []
            for p in pins:
                p = p.strip()
                if p and p in cases:
                    matched_list.extend(cases[p])
            if matched_list:
                best = _best_case(matched_list)
                # 合并所有 case 的步骤（去重），用于 IDL 高/低电平等多 case 场景
                seen_s: set = set()
                all_steps: list = []
                for c in matched_list:
                    for s in c.get('steps', []):
                        if s['name'] not in seen_s:
                            seen_s.add(s['name'])
                            all_steps.append(s)
                matched = dict(file=best['file'], case_no=best['case_no'],
                               case_name=best['case_name'], pin_raw=best['pin_raw'],
                               result=best['result'], steps=all_steps)
            else:
                matched = None

        if matched:
            res = str(matched['result']).lower()
            status = 'Pass' if res == 'pass' else \
                     'Fail' if res == 'fail' else '已测试'
        else:
            status = '未覆盖'
        results.append((item, matched, status))
    return results


def calc_stats(results: list) -> dict:
    total   = len(results)
    covered = sum(1 for _, m, _ in results if m)
    passed  = sum(1 for _, _, s in results if s == 'Pass')
    failed  = sum(1 for _, _, s in results if s == 'Fail')
    uncov   = total - covered
    return dict(total=total, covered=covered, passed=passed,
                failed=failed, tested=covered - passed - failed, uncov=uncov)


def _is_freq_step(s: dict) -> bool:
    return '频率' in s['name'] or '占空比' in s['name']


def fmt_threshold(steps: list) -> str:
    """输出数值阈值比较行，以及频率/占空比采样实测值"""
    lines = []
    for s in steps:
        lo = s['lower']; hi = s['upper']
        d = s['data']; res = s['result']
        if _is_num(lo) and _is_num(hi):
            lines.append(f"[{lo} ≤ 实测 ≤ {hi}]  实测={d}  {res}")
        elif _is_num(lo):
            lines.append(f"[实测 ≥ {lo}]  实测={d}  {res}")
        elif _is_num(hi):
            lines.append(f"[实测 ≤ {hi}]  实测={d}  {res}")
        elif _is_freq_step(s):
            lines.append(f"[频率/占空比]  实测={d}  {res}")
    return '\n'.join(lines)


def fmt_step_names(steps: list) -> str:
    """返回有数值阈值或频率/占空比采样的步骤名称"""
    return '\n'.join(s['name'] for s in steps
                     if _is_num(s['lower']) or _is_num(s['upper'])
                     or _is_freq_step(s))


def run_coverage(spec_path: str, fbcm_path: str, rbcm_path: str,
                 progress_cb=None) -> dict:
    """
    主分析函数，返回 dict:
      fbcm_results / rbcm_results : [(item, matched, status), ...]
      fbcm_stats   / rbcm_stats   : dict
    """
    def _cb(p, msg):
        if progress_cb: progress_cb(p, msg)

    _cb(5,  '读取规范 FBCM ...')
    spec_fbcm = load_spec_sheet(spec_path, 'FBCM')
    _cb(15, f'规范 FBCM: {len(spec_fbcm)} 项   读取规范 RBCM ...')
    spec_rbcm = load_spec_sheet(spec_path, 'RBCM')
    _cb(25, f'规范 RBCM: {len(spec_rbcm)} 项   读取 FBCM 报告 ...')

    cases_fbcm, na_fbcm = ({}, [])
    if fbcm_path and os.path.isfile(fbcm_path):
        cases_fbcm, na_fbcm = load_report(fbcm_path, os.path.basename(fbcm_path))
    _cb(45, f'FBCM 报告 case 数: {sum(len(v) for v in cases_fbcm.values())}  '
            f'读取 RBCM 报告 ...')

    cases_rbcm, na_rbcm = ({}, [])
    if rbcm_path and os.path.isfile(rbcm_path):
        cases_rbcm, na_rbcm = load_report(rbcm_path, os.path.basename(rbcm_path))
    _cb(65, f'RBCM 报告 case 数: {sum(len(v) for v in cases_rbcm.values())}  '
            f'匹配中 ...')

    res_fbcm = do_match(spec_fbcm, cases_fbcm, na_fbcm)
    _cb(80, '匹配 RBCM ...')
    res_rbcm = do_match(spec_rbcm, cases_rbcm, na_rbcm)
    _cb(100, '分析完成')

    return dict(
        fbcm_results=res_fbcm, rbcm_results=res_rbcm,
        fbcm_stats=calc_stats(res_fbcm), rbcm_stats=calc_stats(res_rbcm),
    )


# ══════════════════════════════════════════════════════════════════
#  Excel 导出
# ══════════════════════════════════════════════════════════════════

def export_coverage_excel(res_fbcm: list, res_rbcm: list, out_path: str):
    """将覆盖率分析结果导出为多 Sheet Excel（6个 Sheet）"""
    sf = calc_stats(res_fbcm); sr = calc_stats(res_rbcm)

    wb = Workbook()

    # ── Sheet 1: 统计汇总 ──────────────────────────────────────────
    ws0 = wb.active; ws0.title = '统计汇总'
    ws0.column_dimensions['A'].width = 26
    for col in 'BCD': ws0.column_dimensions[col].width = 10

    def _pct(n, d): return f'{n/d*100:.1f}%' if d else '-'
    stat_rows = [
        ('统计项目',         'FBCM',                  'RBCM',                  '合计'),
        ('规范W02B总项数',   sf['total'],              sr['total'],              sf['total']+sr['total']),
        ('已覆盖（有记录）', sf['covered'],            sr['covered'],            sf['covered']+sr['covered']),
        ('  Pass',           sf['passed'],             sr['passed'],             sf['passed']+sr['passed']),
        ('  Fail',           sf['failed'],             sr['failed'],             sf['failed']+sr['failed']),
        ('  已测试(非P/F)',  sf['tested'],             sr['tested'],             sf['tested']+sr['tested']),
        ('未覆盖（无记录）', sf['uncov'],               sr['uncov'],               sf['uncov']+sr['uncov']),
        ('覆盖率',           _pct(sf['covered'],sf['total']),
                             _pct(sr['covered'],sr['total']),
                             _pct(sf['covered']+sr['covered'], sf['total']+sr['total'])),
        ('Pass率',           _pct(sf['passed'],sf['total']),
                             _pct(sr['passed'],sr['total']),
                             _pct(sf['passed']+sr['passed'], sf['total']+sr['total'])),
    ]
    stat_fills = [_FILL_HDR, None, None, _FILL_PASS, _FILL_FAIL, _FILL_SKIP, _FILL_UNCOV, None, None]
    for ri, (row_d, fill) in enumerate(zip(stat_rows, stat_fills), 1):
        for ci, v in enumerate(row_d, 1):
            c = ws0.cell(ri, ci, v)
            c.alignment = _AL_C; c.border = _BD
            if ri == 1: c.font = _FONT_HDR; c.fill = _FILL_HDR
            elif fill:  c.fill = fill

    # ── Sheet 2/3: FBCM/RBCM 明细 ──────────────────────────────────
    DETAIL_HDR = ['序号', '接口类型', '功能描述', '规范管脚',
                  '规范期望值', '测试状态', '报告案例名称', '报告管脚',
                  '报告测试步骤名称', '阈值比较（下限 ≤ 实测 ≤ 上限）']
    DETAIL_W   = [6, 16, 28, 12, 22, 10, 35, 10, 38, 40]

    def _write_detail(ws, results, title):
        ws.title = title
        for ci, (h, w) in enumerate(zip(DETAIL_HDR, DETAIL_W), 1):
            ws.column_dimensions[get_column_letter(ci)].width = w
            c = ws.cell(1, ci, h)
            c.fill = _FILL_HDR; c.font = _FONT_HDR
            c.alignment = _AL_C; c.border = _BD
        ws.row_dimensions[1].height = 20
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = f'A1:{get_column_letter(len(DETAIL_HDR))}1'

        for ri, (item, matched, status) in enumerate(results, 2):
            fill_row = (_FILL_PASS  if status == 'Pass'  else
                        _FILL_FAIL  if status == 'Fail'  else
                        _FILL_SKIP  if status == '已测试' else _FILL_UNCOV)
            steps     = matched.get('steps', []) if matched else []
            threshold = fmt_threshold(steps)
            step_names = fmt_step_names(steps)
            vals = [ri-1, item['type'], item['desc'], item['pin_raw'],
                    item['expect'], status,
                    matched['case_name'] if matched else '',
                    matched['pin_raw']   if matched else '',
                    step_names, threshold]
            row_h = max(15, min(15 * max(1, threshold.count('\n') + 1), 90))
            ws.row_dimensions[ri].height = row_h
            for ci, v in enumerate(vals, 1):
                c = ws.cell(ri, ci, v)
                c.border = _BD
                c.alignment = _AL_L if ci > 2 else _AL_C
                if ci == 6:
                    c.fill = fill_row; c.alignment = _AL_C

    ws_fbcm = wb.create_sheet('FBCM明细')
    _write_detail(ws_fbcm, res_fbcm, 'FBCM明细')
    ws_rbcm = wb.create_sheet('RBCM明细')
    _write_detail(ws_rbcm, res_rbcm, 'RBCM明细')

    # ── Sheet 4: 未覆盖项 ──────────────────────────────────────────
    ws_unc = wb.create_sheet('未覆盖项')
    UNC_HDR = ['来源', '接口类型', '功能描述', '规范管脚', '规范期望值']
    UNC_W   = [8, 16, 35, 14, 30]
    for ci, (h, w) in enumerate(zip(UNC_HDR, UNC_W), 1):
        ws_unc.column_dimensions[get_column_letter(ci)].width = w
        c = ws_unc.cell(1, ci, h)
        c.fill = _FILL_HDR; c.font = _FONT_HDR; c.alignment = _AL_C; c.border = _BD
    ws_unc.freeze_panes = 'A2'
    unc_ri = 2
    for item, matched, _ in res_fbcm + res_rbcm:
        if matched: continue
        for ci, v in enumerate([item['sheet'], item['type'], item['desc'],
                                  item['pin_raw'], item['expect']], 1):
            c = ws_unc.cell(unc_ri, ci, v)
            c.fill = _FILL_UNCOV; c.alignment = _AL_L; c.border = _BD
        unc_ri += 1

    # ── Sheet 5: 失败项 ────────────────────────────────────────────
    ws_fail = wb.create_sheet('失败项')
    FAIL_HDR = ['来源', '接口类型', '功能描述', '规范管脚', '规范期望值',
                '报告案例名称', '步骤名称', '下限', '上限', '实测值', '步骤结果']
    FAIL_W   = [8, 14, 28, 12, 22, 35, 38, 12, 12, 14, 10]
    for ci, (h, w) in enumerate(zip(FAIL_HDR, FAIL_W), 1):
        ws_fail.column_dimensions[get_column_letter(ci)].width = w
        c = ws_fail.cell(1, ci, h)
        c.fill = _FILL_HDR; c.font = _FONT_HDR; c.alignment = _AL_C; c.border = _BD
    ws_fail.freeze_panes = 'A2'
    ws_fail.auto_filter.ref = f'A1:{get_column_letter(len(FAIL_HDR))}1'
    fail_ri = 2
    for item, matched, status in res_fbcm + res_rbcm:
        if status != 'Fail' or not matched: continue
        steps = matched.get('steps', [])
        fail_steps = [s for s in steps if str(s['result']).lower() == 'fail']
        rows_to_write = fail_steps if fail_steps else [None]
        first = True
        for s in rows_to_write:
            lo = hi = dat = sname = sres = ''
            if s:
                lo = s['lower']; hi = s['upper']; dat = s['data']
                sname = s['name']; sres = s['result']
            base  = [item['sheet'], item['type'], item['desc'],
                     item['pin_raw'], item['expect'],
                     matched['case_name'] if first else '']
            thresh = [sname, lo, hi, dat, sres]
            sf2 = _FILL_FAIL if s else _FILL_SKIP
            for ci, v in enumerate(base + thresh, 1):
                c = ws_fail.cell(fail_ri, ci, v)
                c.fill = sf2; c.alignment = _AL_L; c.border = _BD
            fail_ri += 1; first = False

    # ── Sheet 6: 阈值明细 ─────────────────────────────────────────
    ws_thr = wb.create_sheet('阈值明细')
    THR_HDR = ['来源', '接口类型', '功能描述', '规范管脚', '规范期望值',
               '测试状态', '报告案例名称', '步骤名称',
               '判定方法', '下限值', '上限值', '实测值', '步骤结果']
    THR_W   = [8, 14, 26, 12, 22, 10, 35, 38, 12, 14, 14, 14, 10]
    for ci, (h, w) in enumerate(zip(THR_HDR, THR_W), 1):
        ws_thr.column_dimensions[get_column_letter(ci)].width = w
        c = ws_thr.cell(1, ci, h)
        c.fill = _FILL_HDR; c.font = _FONT_HDR; c.alignment = _AL_C; c.border = _BD
    ws_thr.freeze_panes = 'A2'
    ws_thr.auto_filter.ref = f'A1:{get_column_letter(len(THR_HDR))}1'
    thr_ri = 2
    for item, matched, status in res_fbcm + res_rbcm:
        if not matched: continue
        steps = matched.get('steps', [])
        if not steps: continue
        for s in steps:
            s_res = str(s['result']).lower()
            sf2 = _FILL_FAIL if s_res == 'fail' else \
                  _FILL_PASS if s_res == 'pass' else _FILL_SKIP
            vals = [item['sheet'], item['type'], item['desc'],
                    item['pin_raw'], item['expect'], status,
                    matched['case_name'], s['name'],
                    s['method'], s['lower'], s['upper'], s['data'], s['result']]
            for ci, v in enumerate(vals, 1):
                c = ws_thr.cell(thr_ri, ci, v)
                c.alignment = _AL_L if ci > 2 else _AL_C; c.border = _BD
                if ci in (6, 13): c.fill = sf2
            thr_ri += 1

    wb.save(out_path)
    return thr_ri - 2  # 返回阈值明细行数


# ══════════════════════════════════════════════════════════════════
#  后台工作线程
# ══════════════════════════════════════════════════════════════════

class BcmWorker(QThread):
    progress = pyqtSignal(int, str)
    finished = pyqtSignal(dict)    # run_coverage 返回的 dict
    error    = pyqtSignal(str)

    def __init__(self, spec_path, fbcm_path, rbcm_path):
        super().__init__()
        self.spec_path  = spec_path
        self.fbcm_path  = fbcm_path
        self.rbcm_path  = rbcm_path

    def run(self):
        try:
            result = run_coverage(
                self.spec_path, self.fbcm_path, self.rbcm_path,
                progress_cb=lambda p, m: self.progress.emit(p, m),
            )
            self.finished.emit(result)
        except Exception:
            self.error.emit(traceback.format_exc())


# ══════════════════════════════════════════════════════════════════
#  GUI 样式常量
# ══════════════════════════════════════════════════════════════════

_BTN_RUN    = ('background:#0078d7;color:white;font-weight:bold;'
               'border-radius:4px;padding:4px 18px;font-size:13px;')
_BTN_EXPORT = ('background:#107c10;color:white;font-weight:bold;'
               'border-radius:4px;padding:4px 18px;font-size:13px;')
_BTN_DIS    = ('background:#aaa;color:white;border-radius:4px;'
               'padding:4px 18px;font-size:13px;')

_GUI_PASS  = QColor('#C6EFCE')
_GUI_FAIL  = QColor('#FFC7CE')
_GUI_TEST  = QColor('#FFEB9C')
_GUI_UNCOV = QColor('#D9D9D9')

_STATUS_COLOR = {
    'Pass':  _GUI_PASS,
    'Fail':  _GUI_FAIL,
    '已测试': _GUI_TEST,
    '未覆盖': _GUI_UNCOV,
}


# ══════════════════════════════════════════════════════════════════
#  可复用控件
# ══════════════════════════════════════════════════════════════════

class FilePicker(QWidget):
    """带标签、输入框、浏览按钮的文件选择控件"""
    def __init__(self, label: str, placeholder: str, filter_str: str,
                 save_mode: bool = False, parent=None):
        super().__init__(parent)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0); lay.setSpacing(4)
        lbl = QLabel(label); lbl.setFixedWidth(100)
        lay.addWidget(lbl)
        self.edit = QLineEdit(); self.edit.setPlaceholderText(placeholder)
        lay.addWidget(self.edit, 1)
        self._filter    = filter_str
        self._save_mode = save_mode
        btn = QPushButton('浏览...'); btn.setFixedWidth(64)
        btn.clicked.connect(self._browse)
        lay.addWidget(btn)

    def _browse(self):
        if self._save_mode:
            path, _ = QFileDialog.getSaveFileName(
                self, '保存文件', self.edit.text() or '', self._filter)
        else:
            path, _ = QFileDialog.getOpenFileName(
                self, '选择文件', self.edit.text() or '', self._filter)
        if path:
            self.edit.setText(path)

    def text(self):       return self.edit.text().strip()
    def setText(self, t): self.edit.setText(t)


class SummaryPanel(QWidget):
    """
    统计摘要面板，显示 FBCM/RBCM 的
    规范项数 / 覆盖率 / Pass / Fail / 未覆盖
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        lay = QGridLayout(self)
        lay.setContentsMargins(4, 4, 4, 4); lay.setSpacing(6)

        def _lbl(text, bold=False, color=None):
            lb = QLabel(text)
            style = ''
            if bold:  style += 'font-weight:bold;'
            if color: style += f'color:{color};'
            if style: lb.setStyleSheet(style)
            return lb

        lay.addWidget(_lbl('', bold=True), 0, 0)
        for ci, txt in enumerate(['规范项', '已覆盖', 'Pass', 'Fail', '已测试', '未覆盖', '覆盖率', 'Pass率'], 1):
            lay.addWidget(_lbl(txt, bold=True), 0, ci)

        self._rows = {}
        for ri, name in enumerate(['FBCM', 'RBCM', '合计'], 1):
            lay.addWidget(_lbl(name, bold=True), ri, 0)
            cells = []
            for ci in range(8):
                lb = QLabel('—')
                lb.setAlignment(Qt.AlignCenter)
                lay.addWidget(lb, ri, ci + 1)
                cells.append(lb)
            self._rows[name] = cells

    def update_stats(self, sf: dict, sr: dict):
        combined = {
            'total':   sf['total']   + sr['total'],
            'covered': sf['covered'] + sr['covered'],
            'passed':  sf['passed']  + sr['passed'],
            'failed':  sf['failed']  + sr['failed'],
            'tested':  sf['tested']  + sr['tested'],
            'uncov':   sf['uncov']   + sr['uncov'],
        }

        def _pct(n, d): return f'{n/d*100:.1f}%' if d else '—'

        for name, stats in [('FBCM', sf), ('RBCM', sr), ('合计', combined)]:
            cells = self._rows[name]
            vals = [str(stats['total']),
                    str(stats['covered']),
                    str(stats['passed']),
                    str(stats['failed']),
                    str(stats['tested']),
                    str(stats['uncov']),
                    _pct(stats['covered'], stats['total']),
                    _pct(stats['passed'],  stats['total'])]
            colors = [None, None,
                      '#107c10', '#c00000', '#e67e00', '#888', None, None]
            for lb, v, col in zip(cells, vals, colors):
                lb.setText(v)
                lb.setStyleSheet(f'color:{col};font-weight:bold;' if col else '')


# ══════════════════════════════════════════════════════════════════
#  主 Tab
# ══════════════════════════════════════════════════════════════════

class BcmCoverageTab(QWidget):
    status_msg = pyqtSignal(str)

    # 表格列定义: (标题, 宽度)
    _COLS = [
        ('序号',         45),
        ('接口类型',    110),
        ('功能描述',    220),
        ('规范管脚',     80),
        ('规范期望值',  170),
        ('测试状态',     80),
        ('报告案例名称', 240),
        ('报告管脚',     80),
        ('报告步骤名称', 200),
        ('阈值比较（下限 ≤ 实测 ≤ 上限）', 280),
    ]

    def __init__(self, parent=None):
        super().__init__(parent)
        self._data     = None    # run_coverage 返回 dict
        self._worker   = None
        self._setup_ui()

    # ── 布局 ──────────────────────────────────────────────────────

    def _setup_ui(self):
        root = QVBoxLayout(self)
        root.setSpacing(6); root.setContentsMargins(8, 6, 8, 6)

        # 配置面板
        cfg_box = QGroupBox('文件配置')
        cfg = QGridLayout(cfg_box)
        cfg.setSpacing(6); cfg.setColumnStretch(1, 1)

        self.spec_picker = FilePicker(
            '测试规范:', '选择 BCM-D EOL 测试规范 Excel (.xlsx)...',
            'Excel 文件 (*.xlsx *.xls *.xlsm)')
        self.spec_picker.edit.textChanged.connect(self._on_spec_changed)
        cfg.addWidget(self.spec_picker, 0, 0, 1, 2)

        self.fbcm_picker = FilePicker(
            'FBCM 报告:', '选择 FBCM 台架测试报告 Excel (文件名含 FBCM)...',
            'Excel 文件 (*.xlsx *.xls *.xlsm)')
        cfg.addWidget(self.fbcm_picker, 1, 0, 1, 2)

        self.rbcm_picker = FilePicker(
            'RBCM 报告:', '选择 RBCM 台架测试报告 Excel (文件名含 RBCM)...',
            'Excel 文件 (*.xlsx *.xls *.xlsm)')
        cfg.addWidget(self.rbcm_picker, 2, 0, 1, 2)

        self.out_picker = FilePicker(
            '输出文件:', '导出 Excel 路径（不填则弹窗选择）...',
            'Excel 文件 (*.xlsx)', save_mode=True)
        cfg.addWidget(self.out_picker, 3, 0, 1, 2)

        root.addWidget(cfg_box)

        # 操作栏
        act = QHBoxLayout(); act.setSpacing(8)

        self.btn_run = QPushButton('▶  开始分析')
        self.btn_run.setFixedHeight(34)
        self.btn_run.setStyleSheet(_BTN_RUN)
        self.btn_run.clicked.connect(self._run)
        act.addWidget(self.btn_run)

        self.btn_exp = QPushButton('📊  导出 Excel')
        self.btn_exp.setFixedHeight(34)
        self.btn_exp.setEnabled(False)
        self.btn_exp.setStyleSheet(_BTN_DIS)
        self.btn_exp.clicked.connect(self._export)
        act.addWidget(self.btn_exp)

        act.addSpacing(16)

        self.lbl_filter = QLabel('筛选:')
        act.addWidget(self.lbl_filter)
        self.filter_sheet = QComboBox()
        self.filter_sheet.addItems(['全部', 'FBCM', 'RBCM'])
        self.filter_sheet.currentIndexChanged.connect(self._apply_filter)
        act.addWidget(self.filter_sheet)

        self.filter_status = QComboBox()
        self.filter_status.addItems(['全部状态', 'Pass', 'Fail', '未覆盖', '已测试'])
        self.filter_status.currentIndexChanged.connect(self._apply_filter)
        act.addWidget(self.filter_status)

        act.addStretch(1)
        self.prog = QProgressBar()
        self.prog.setFixedHeight(18); self.prog.setVisible(False)
        act.addWidget(self.prog, 2)
        root.addLayout(act)

        # 摘要面板
        self.summary = SummaryPanel()
        self.summary.setVisible(False)
        root.addWidget(self.summary)

        # 明细表格
        self.table = QTableWidget()
        self.table.setColumnCount(len(self._COLS))
        self.table.setHorizontalHeaderLabels([h for h, _ in self._COLS])
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        vh = self.table.verticalHeader()
        vh.setDefaultSectionSize(24)
        vh.setMinimumSectionSize(16)
        vh.setSectionResizeMode(QHeaderView.Interactive)
        hh = self.table.horizontalHeader()
        hh.setStretchLastSection(False)
        for i in range(len(self._COLS)):
            hh.setSectionResizeMode(i, QHeaderView.Interactive)
        for i, (_, w) in enumerate(self._COLS):
            self.table.setColumnWidth(i, w)
        root.addWidget(self.table, 1)

    # ── 规范文件变更 → 自动填充输出路径 ──────────────────────────

    def _on_spec_changed(self, path):
        path = path.strip()
        if not path or not os.path.isfile(path): return
        # 自动设置同目录输出路径
        if not self.out_picker.text():
            out = os.path.join(os.path.dirname(path), 'BCM_W02B_覆盖率.xlsx')
            self.out_picker.setText(out)

    # ── 运行 ──────────────────────────────────────────────────────

    def _run(self):
        if not openpyxl:
            QMessageBox.critical(self, '缺少依赖', '请先安装 openpyxl\npip install openpyxl')
            return
        spec  = self.spec_picker.text()
        fbcm  = self.fbcm_picker.text()
        rbcm  = self.rbcm_picker.text()
        if not spec:
            QMessageBox.warning(self, '提示', '请选择测试规范 Excel'); return
        if not fbcm and not rbcm:
            QMessageBox.warning(self, '提示', '请至少选择一份报告（FBCM 或 RBCM）'); return

        self.btn_run.setEnabled(False); self.btn_run.setStyleSheet(_BTN_DIS)
        self.btn_exp.setEnabled(False); self.btn_exp.setStyleSheet(_BTN_DIS)
        self.prog.setValue(0); self.prog.setVisible(True)
        self.table.setRowCount(0)
        self.summary.setVisible(False)

        self._worker = BcmWorker(spec, fbcm, rbcm)
        self._worker.progress.connect(
            lambda p, m: (self.prog.setValue(p), self.status_msg.emit(m)))
        self._worker.finished.connect(self._on_done)
        self._worker.error.connect(self._on_err)
        self._worker.start()

    # ── 分析完成 ──────────────────────────────────────────────────

    def _on_done(self, data: dict):
        self._data = data
        self.prog.setVisible(False)
        self.btn_run.setEnabled(True); self.btn_run.setStyleSheet(_BTN_RUN)
        self.btn_exp.setEnabled(True); self.btn_exp.setStyleSheet(_BTN_EXPORT)

        # 更新摘要面板
        self.summary.update_stats(data['fbcm_stats'], data['rbcm_stats'])
        self.summary.setVisible(True)

        self._apply_filter()

        sf = data['fbcm_stats']; sr = data['rbcm_stats']
        total   = sf['total']   + sr['total']
        covered = sf['covered'] + sr['covered']
        passed  = sf['passed']  + sr['passed']
        failed  = sf['failed']  + sr['failed']
        uncov   = sf['uncov']   + sr['uncov']
        self.status_msg.emit(
            f'分析完成 — 总{total}  覆盖{covered}  Pass✅{passed}  '
            f'Fail❌{failed}  未覆盖{uncov}')

    def _on_err(self, err: str):
        self.btn_run.setEnabled(True); self.btn_run.setStyleSheet(_BTN_RUN)
        self.prog.setVisible(False)
        QMessageBox.critical(self, '分析出错', err)
        self.status_msg.emit('分析出错')

    # ── 筛选 & 填表 ───────────────────────────────────────────────

    def _apply_filter(self):
        if not self._data: return
        sheet_f  = self.filter_sheet.currentText()   # 全部/FBCM/RBCM
        status_f = self.filter_status.currentText()  # 全部状态/Pass/Fail/未覆盖/已测试

        rows = []
        for label, key in [('FBCM', 'fbcm_results'), ('RBCM', 'rbcm_results')]:
            if sheet_f not in ('全部', label): continue
            for item, matched, status in self._data[key]:
                if status_f != '全部状态' and status != status_f: continue
                rows.append((label, item, matched, status))

        self.table.setRowCount(len(rows))
        for ri, (sheet_lbl, item, matched, status) in enumerate(rows):
            steps      = matched.get('steps', []) if matched else []
            threshold  = fmt_threshold(steps)
            step_names = fmt_step_names(steps)
            n_lines = max(1, threshold.count('\n') + 1,
                          step_names.count('\n') + 1,
                          item['expect'].count('\n') + 1)
            row_h = max(24, min(n_lines * 20, 150))

            vals = [
                str(ri + 1),
                item['type'],
                item['desc'],
                item['pin_raw'],
                item['expect'],
                status,
                matched['case_name'] if matched else '',
                matched['pin_raw']   if matched else '',
                step_names,
                threshold,
            ]
            for ci, v in enumerate(vals):
                cell = QTableWidgetItem(v)
                cell.setTextAlignment(Qt.AlignTop | Qt.AlignLeft)
                if ci == 5:  # 测试状态列着色
                    bg = _STATUS_COLOR.get(status)
                    if bg: cell.setBackground(QBrush(bg))
                self.table.setItem(ri, ci, cell)
            self.table.setRowHeight(ri, row_h)

    # ── 导出 ──────────────────────────────────────────────────────

    def _export(self):
        if not self._data:
            QMessageBox.warning(self, '提示', '请先运行分析'); return

        out = self.out_picker.text()
        if not out:
            out, _ = QFileDialog.getSaveFileName(
                self, '保存覆盖率报告', 'BCM_W02B_覆盖率.xlsx',
                'Excel 文件 (*.xlsx)')
        if not out: return

        try:
            n_thr = export_coverage_excel(
                self._data['fbcm_results'],
                self._data['rbcm_results'],
                out)
            QMessageBox.information(
                self, '导出成功',
                f'覆盖率报告已保存：\n{out}\n\n阈值明细行数: {n_thr}')
            self.status_msg.emit(f'已导出 → {out}')
        except Exception as e:
            QMessageBox.critical(self, '导出失败', str(e))


# ══════════════════════════════════════════════════════════════════
#  主窗口
# ══════════════════════════════════════════════════════════════════

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('BCM-D 覆盖率分析工具  v1.0')
        self.resize(1400, 860)
        self._setup_ui()
        self._check_deps()
        self._load_defaults()

    def _setup_ui(self):
        tabs = QTabWidget()
        tabs.setTabPosition(QTabWidget.North)
        tabs.setStyleSheet(
            'QTabBar::tab { min-width: 180px; padding: 6px 20px; font-size: 13px; }'
            'QTabBar::tab:selected { font-weight: bold; }'
        )

        self.tab_cov = BcmCoverageTab()
        self.tab_cov.status_msg.connect(self._on_status)
        tabs.addTab(self.tab_cov, '📊  BCM 覆盖率分析')

        self.setCentralWidget(tabs)
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.status_bar.showMessage('就绪 — 请配置规范和报告文件后点击"开始分析"')

    def _on_status(self, msg: str):
        self.status_bar.showMessage(msg)

    def _check_deps(self):
        if not openpyxl:
            QMessageBox.warning(
                self, '缺少依赖',
                '未检测到 openpyxl，无法运行。\n\n'
                '请执行: pip install openpyxl')

    def _load_defaults(self):
        """尝试填充已知默认路径（路径存在才填充）"""
        spec_default = (r'D:\wy_wangbo\WorkSpace\Work\BCM-D\测试规范'
                        r'\BCM-D EOL测试规范 C样 V2.7.1.xlsx')
        fbcm_default = (r'D:\wy_wangbo\WorkSpace\Work\BCM-D'
                        r'\W02B新增车型EOL台架测试结果'
                        r'\LAC-70050023-8AA-25C0400614-M01--FBCM.xlsx')
        rbcm_default = (r'D:\wy_wangbo\WorkSpace\Work\BCM-D'
                        r'\W02B新增车型EOL台架测试结果'
                        r'\LAC-70050024-8AA-25C0400244-M01--RBCM.xlsx')
        out_default  = (r'D:\wy_wangbo\WorkSpace\Work\BCM-D'
                        r'\BCM_W02B_覆盖率.xlsx')

        if os.path.isfile(spec_default):
            self.tab_cov.spec_picker.setText(spec_default)
        if os.path.isfile(fbcm_default):
            self.tab_cov.fbcm_picker.setText(fbcm_default)
        if os.path.isfile(rbcm_default):
            self.tab_cov.rbcm_picker.setText(rbcm_default)
        self.tab_cov.out_picker.setText(out_default)


# ══════════════════════════════════════════════════════════════════
#  入口
# ══════════════════════════════════════════════════════════════════

def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    palette = app.palette()
    palette.setColor(QPalette.Window,     QColor(245, 245, 248))
    palette.setColor(QPalette.WindowText, QColor(30,  30,  30))
    app.setPalette(palette)
    win = MainWindow()
    win.show()
    sys.exit(app.exec_())


if __name__ == '__main__':
    main()
