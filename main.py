#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
气缸锁止响应时间分析工具
功能：读取文件夹内所有CSV文件，计算气缸锁止指令下发到对应锁定传感器信号反应的间隔时间。
      检测指令信号0→1的上升沿，索引该时刻后最近的传感器信号0→1上升沿，计算时间差。
      支持1~3组指令-传感器对应关系（可只勾选并分析其中任意1组或2组），结果输出为Excel。

两种时间口径：
      1) Timestamp 差值：传感器时间戳 - 指令时间戳；
      2) 行数差值：传感器行号 - 指令行号。
      由于 Timestamp 的绝对单位不确定，界面中手工填写单位：
      “1 Timestamp = ? 秒”“1 行 = ? 秒”，两种口径相互独立，留空则只输出原始差值。
"""

import math
import os
import sys
import glob
import traceback
from datetime import datetime

import pandas as pd

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, scrolledtext
except ImportError:
    print("错误：未找到 tkinter，请确保 Python 安装时包含了 tcl/tk 支持。")
    sys.exit(1)

from openpyxl.styles import Font, Alignment, PatternFill


# ==================== 列定义 ====================

# 明细表列名（导出Excel时按此顺序）
DETAIL_COLUMNS = [
    '文件名',
    '对应关系',
    '序号',
    '指令上升沿时间(Timestamp)',
    '传感器上升沿时间(Timestamp)',
    'Timestamp差值(Timestamp)',
    'Timestamp响应间隔(ms)',
    '指令上升沿行号',
    '传感器上升沿行号',
    '行数差值(行)',
    '行数响应间隔(ms)',
    '状态',
]

# 汇总表列名
SUMMARY_COLUMNS = [
    '文件名',
    '对应关系',
    '有效次数',
    'Timestamp平均响应(ms)',
    'Timestamp最大响应(ms)',
    'Timestamp最小响应(ms)',
    '行数平均差值(行)',
    '行数最大差值(行)',
    '行数最小差值(行)',
    '行数平均响应(ms)',
    '行数最大响应(ms)',
    '行数最小响应(ms)',
]


# ==================== 核心计算逻辑 ====================

def parse_unit_seconds(text, label):
    """
    解析界面输入的“1 <label> = ? 秒”。
    留空返回 (None, None)，表示不换算该口径的响应时间；非法输入返回 (None, 错误信息)。
    """
    text = (text or '').strip()
    if not text:
        return None, None
    try:
        value = float(text)
    except ValueError:
        return None, f"{label}单位格式错误：{text}，请输入正数（秒）或留空。"
    if not math.isfinite(value) or value <= 0:
        return None, f"{label}单位必须为正数（秒）或留空。"
    return value, None


def format_unit_text(unit_seconds, label):
    """将单位数值格式化为报告中的说明文字。"""
    if unit_seconds is None:
        return '未设置（该口径只输出原始差值，不换算响应时间）'
    return f'1 {label} = {unit_seconds:g} 秒'


def make_record(filename, map_name, status, seq='-'):
    """构造一条明细记录（各数值列默认填充 '-'）。"""
    return {
        '文件名': filename,
        '对应关系': map_name,
        '序号': seq,
        '指令上升沿时间(Timestamp)': '-',
        '传感器上升沿时间(Timestamp)': '-',
        'Timestamp差值(Timestamp)': '-',
        'Timestamp响应间隔(ms)': '-',
        '指令上升沿行号': '-',
        '传感器上升沿行号': '-',
        '行数差值(行)': '-',
        '行数响应间隔(ms)': '-',
        '状态': status,
    }


def parse_timestamp_to_int64(series):
    """
    将 timestamp 列安全转换为 int64（原始数值）。
    支持科学计数法字符串（如 4.815901363412421e+18）和纯数字。
    避免 float64 精度丢失。
    """
    def safe_convert(val):
        if pd.isna(val):
            return pd.NaT
        s = str(val).strip()
        if not s:
            return pd.NaT
        try:
            if 'e' in s.lower():
                from decimal import Decimal
                return int(Decimal(s))
            else:
                return int(float(s))
        except (ValueError, TypeError):
            return pd.NaT

    return series.apply(safe_convert)


def detect_rising_edges(timestamps, values, row_numbers):
    """
    检测 0→1 的上升沿。
    返回 [(时间戳, 行号), ...]；行号为该行在 CSV 数据中的序号（不含表头，从 1 开始）。
    """
    rising_edges = []
    prev_val = None
    for ts, val, row_no in zip(timestamps, values, row_numbers):
        if pd.isna(ts) or pd.isna(val):
            continue
        try:
            val_int = int(val)
        except (ValueError, TypeError):
            continue
        if val_int == 1:
            if prev_val is None or prev_val == 0:
                rising_edges.append((int(ts), row_no))
        prev_val = val_int
    return rising_edges


def find_next_rising_edge(rising_edges, after_time):
    """
    在 rising_edges 列表中找到第一个大于 after_time 的 (时间戳, 行号)。
    """
    for ts, row_no in rising_edges:
        if ts > after_time:
            return ts, row_no
    return None


def build_mappings(raw_items):
    """
    由原始配置构造需要分析的映射列表，支持只分析其中1~3组。

    raw_items: 每项包含 name / cmd_col / sensor_col / enabled（enabled 缺省视为 True）。
    返回 (mappings, error_message)：成功时 error_message 为 None。

    规则：
      - enabled 为 False 的组直接跳过（勾选状态优先，与是否选择列无关）；
      - 启用但指令列/传感器列只填了一半 → 返回错误；
      - 启用且两列都未选择 → 视为未配置，跳过；
      - 最终至少需要一组完整映射。
    """
    mappings = []
    for item in raw_items:
        name = item.get('name', '')
        if not item.get('enabled', True):
            continue

        cmd_col = (item.get('cmd_col') or '').strip()
        sensor_col = (item.get('sensor_col') or '').strip()

        if not cmd_col and not sensor_col:
            continue
        if not cmd_col or not sensor_col:
            missing = '指令列' if not cmd_col else '传感器列'
            return [], f"{name} 已启用但缺少{missing}，请补全该组或取消勾选。"

        mappings.append({'name': name, 'cmd_col': cmd_col, 'sensor_col': sensor_col})

    if not mappings:
        return [], "请至少勾选并配置一组完整的指令列-传感器列对应关系。"

    return mappings, None


def analyze_single_file(file_path, mappings, ts_unit_seconds=None, row_unit_seconds=None):
    """
    分析单个CSV文件。

    ts_unit_seconds: 1 个 Timestamp 等于多少秒；None 表示不换算。
    row_unit_seconds: 1 行等于多少秒；None 表示不换算。
    """
    results = []
    filename = os.path.basename(file_path)

    # 读取CSV，timestamp列先按字符串读取以保留精度
    try:
        df = pd.read_csv(file_path, dtype=str, encoding='utf-8-sig')
    except UnicodeDecodeError:
        try:
            df = pd.read_csv(file_path, dtype=str, encoding='gbk')
        except Exception as e:
            results.append(make_record(filename, '-', f'文件读取失败: {str(e)[:50]}'))
            return results
    except Exception as e:
        results.append(make_record(filename, '-', f'文件读取失败: {str(e)[:50]}'))
        return results

    # 检查 timestamp 列是否存在（默认第一列）
    if len(df.columns) == 0:
        results.append(make_record(filename, '-', '文件为空或缺少列'))
        return results

    ts_col = df.columns[0]  # A列
    # 行号：CSV 数据行序号（不含表头，从1开始）；排序后仍跟随原始行
    df['__row_no'] = range(1, len(df) + 1)
    df['timestamp_int'] = parse_timestamp_to_int64(df[ts_col])

    # 按时间排序（使用稳定排序，相同时间戳保持原始行顺序）
    df = df.sort_values('timestamp_int', kind='mergesort').reset_index(drop=True)
    timestamps = df['timestamp_int'].tolist()
    row_numbers = df['__row_no'].tolist()

    for mapping in mappings:
        cmd_col = mapping['cmd_col']
        sensor_col = mapping['sensor_col']
        map_name = mapping['name']

        # 检查列是否存在
        if cmd_col not in df.columns:
            results.append(make_record(filename, map_name, f'缺少指令列: {cmd_col}'))
            continue
        if sensor_col not in df.columns:
            results.append(make_record(filename, map_name, f'缺少传感器列: {sensor_col}'))
            continue

        # 转数值
        cmd_vals = pd.to_numeric(df[cmd_col], errors='coerce').tolist()
        sensor_vals = pd.to_numeric(df[sensor_col], errors='coerce').tolist()

        # 检测上升沿（同时保留行号）
        cmd_rising = detect_rising_edges(timestamps, cmd_vals, row_numbers)
        sensor_rising = detect_rising_edges(timestamps, sensor_vals, row_numbers)

        if not cmd_rising:
            results.append(make_record(filename, map_name, '指令列无0→1跳变'))
            continue

        # 对每个指令上升沿，找最近的后续传感器上升沿
        for idx, (cmd_time, cmd_row) in enumerate(cmd_rising, start=1):
            next_edge = find_next_rising_edge(sensor_rising, cmd_time)
            if next_edge is not None:
                sensor_time, sensor_row = next_edge
                ts_diff = sensor_time - cmd_time
                row_diff = sensor_row - cmd_row

                record = make_record(filename, map_name, '正常', idx)
                record.update({
                    '指令上升沿时间(Timestamp)': cmd_time,
                    '传感器上升沿时间(Timestamp)': sensor_time,
                    'Timestamp差值(Timestamp)': ts_diff,
                    'Timestamp响应间隔(ms)': (
                        round(ts_diff * ts_unit_seconds * 1000.0, 3)
                        if ts_unit_seconds is not None else '-'
                    ),
                    '指令上升沿行号': cmd_row,
                    '传感器上升沿行号': sensor_row,
                    '行数差值(行)': row_diff,
                    '行数响应间隔(ms)': (
                        round(row_diff * row_unit_seconds * 1000.0, 3)
                        if row_unit_seconds is not None else '-'
                    ),
                })
                results.append(record)
            else:
                record = make_record(filename, map_name, '指令后无传感器上升沿', idx)
                record.update({
                    '指令上升沿时间(Timestamp)': cmd_time,
                    '传感器上升沿时间(Timestamp)': '未找到',
                    '指令上升沿行号': cmd_row,
                    '传感器上升沿行号': '未找到',
                })
                results.append(record)

    return results


def compute_summary(detail_records):
    """
    根据明细记录计算统计汇总（Timestamp 与行数两种口径分别统计）。
    """
    valid = [r for r in detail_records if r['状态'] == '正常']
    if not valid:
        return pd.DataFrame(columns=SUMMARY_COLUMNS)

    df = pd.DataFrame(valid)
    df['_有效'] = 1
    for col in ['Timestamp响应间隔(ms)', '行数差值(行)', '行数响应间隔(ms)']:
        df[col] = pd.to_numeric(df[col], errors='coerce')

    summary = df.groupby(['文件名', '对应关系']).agg(
        有效次数=('_有效', 'count'),
        Timestamp平均响应_ms=('Timestamp响应间隔(ms)', 'mean'),
        Timestamp最大响应_ms=('Timestamp响应间隔(ms)', 'max'),
        Timestamp最小响应_ms=('Timestamp响应间隔(ms)', 'min'),
        行数平均差值_行=('行数差值(行)', 'mean'),
        行数最大差值_行=('行数差值(行)', 'max'),
        行数最小差值_行=('行数差值(行)', 'min'),
        行数平均响应_ms=('行数响应间隔(ms)', 'mean'),
        行数最大响应_ms=('行数响应间隔(ms)', 'max'),
        行数最小响应_ms=('行数响应间隔(ms)', 'min'),
    ).reset_index()

    summary = summary.rename(columns={
        'Timestamp平均响应_ms': 'Timestamp平均响应(ms)',
        'Timestamp最大响应_ms': 'Timestamp最大响应(ms)',
        'Timestamp最小响应_ms': 'Timestamp最小响应(ms)',
        '行数平均差值_行': '行数平均差值(行)',
        '行数最大差值_行': '行数最大差值(行)',
        '行数最小差值_行': '行数最小差值(行)',
        '行数平均响应_ms': '行数平均响应(ms)',
        '行数最大响应_ms': '行数最大响应(ms)',
        '行数最小响应_ms': '行数最小响应(ms)',
    })
    summary = summary[SUMMARY_COLUMNS]

    ms_cols = [c for c in SUMMARY_COLUMNS if c.endswith('(ms)')]
    row_cols = [c for c in SUMMARY_COLUMNS if c.endswith('(行)')]
    for col in ms_cols:
        summary[col] = summary[col].round(3)
    for col in row_cols:
        if '平均' in col:
            summary[col] = summary[col].round(2)
        else:
            # 最大/最小行数差值保持整数
            summary[col] = summary[col].apply(lambda v: int(v) if pd.notna(v) else v)

    # 对应单位未设置时，相关数值列为 NaN，统一显示为 '-'
    for col in ms_cols + row_cols:
        summary[col] = summary[col].apply(lambda v: '-' if pd.isna(v) else v)

    return summary


def export_to_excel(detail_records, summary_df, output_path, folder_path, mappings,
                    ts_unit_seconds=None, row_unit_seconds=None):
    """
    导出结果到 Excel，包含配置、明细、汇总三张表。
    """
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # ===== Sheet1: 配置 =====
        config_data = []
        config_data.append(['分析时间', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
        config_data.append(['数据文件夹', folder_path])
        config_data.append(['Timestamp单位', format_unit_text(ts_unit_seconds, 'Timestamp')])
        config_data.append(['行数单位', format_unit_text(row_unit_seconds, '行')])
        config_data.append([])
        config_data.append(['对应关系', '指令列', '传感器列'])
        for m in mappings:
            config_data.append([m['name'], m['cmd_col'], m['sensor_col']])
        config_data.append([])
        config_data.append([
            '计算口径',
            '检测指令信号0→1上升沿，索引该时刻后最近的传感器信号0→1上升沿；'
            'Timestamp差值 = 传感器时刻 - 指令时刻，行数差值 = 传感器行号 - 指令行号；'
            '响应间隔(ms) = 差值 × 单位（秒）× 1000'
        ])
        config_data.append(['行号说明', '行号为CSV数据行序号（不含表头，从1开始）'])

        config_df = pd.DataFrame(config_data)
        config_df.to_excel(writer, sheet_name='配置', index=False, header=False)

        # ===== Sheet2: 响应间隔明细 =====
        detail_df = pd.DataFrame(detail_records, columns=DETAIL_COLUMNS)
        detail_df.to_excel(writer, sheet_name='响应间隔明细', index=False)

        # ===== Sheet3: 统计汇总 =====
        summary_df.to_excel(writer, sheet_name='统计汇总', index=False)

        # ===== 格式化 =====
        wb = writer.book

        # 配置表格式
        ws_config = wb['配置']
        ws_config.column_dimensions['A'].width = 18
        ws_config.column_dimensions['B'].width = 70
        ws_config.column_dimensions['C'].width = 50
        for row in ws_config.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical='center', wrap_text=True)

        # 明细表格式
        ws_detail = wb['响应间隔明细']
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        header_font = Font(color='FFFFFF', bold=True)
        error_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

        for cell in ws_detail[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')

        col_widths = {
            'A': 30, 'B': 12, 'C': 6,
            'D': 24, 'E': 24,
            'F': 20, 'G': 20,
            'H': 12, 'I': 12,
            'J': 14, 'K': 18, 'L': 22,
        }
        for col, width in col_widths.items():
            ws_detail.column_dimensions[col].width = width

        # 时间戳、行号、差值为大整数，避免Excel显示为科学计数法
        for row_idx in range(2, ws_detail.max_row + 1):
            for col_idx in (4, 5, 6, 8, 9, 10):
                ws_detail.cell(row=row_idx, column=col_idx).number_format = '#,##0'

        # 异常行标红
        status_col_idx = None
        for idx, cell in enumerate(ws_detail[1], start=1):
            if cell.value == '状态':
                status_col_idx = idx
                break
        if status_col_idx:
            for row_idx in range(2, ws_detail.max_row + 1):
                status_val = ws_detail.cell(row=row_idx, column=status_col_idx).value
                if status_val and status_val != '正常':
                    for col_idx in range(1, ws_detail.max_column + 1):
                        ws_detail.cell(row=row_idx, column=col_idx).fill = error_fill

        # 汇总表格式
        ws_summary = wb['统计汇总']
        for cell in ws_summary[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        for col in 'ABCDEFGHIJKL':
            ws_summary.column_dimensions[col].width = 18

# ==================== GUI 界面 ====================

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("气缸锁止响应时间分析工具")
        self.root.geometry("900x780")
        self.root.minsize(860, 700)

        self.folder_path = tk.StringVar()
        self.csv_files = []
        self.column_names = []

        self._build_ui()

    def _build_ui(self):
        # ===== 文件夹选择区 =====
        frame_folder = ttk.LabelFrame(self.root, text="1. 选择数据文件夹", padding=10)
        frame_folder.pack(fill='x', padx=10, pady=5)

        ttk.Entry(frame_folder, textvariable=self.folder_path, width=70).pack(side='left', fill='x',
                                                                              expand=True)
        ttk.Button(frame_folder, text="浏览...", command=self.select_folder).pack(side='left', padx=5)
        ttk.Button(frame_folder, text="扫描CSV", command=self.scan_csv).pack(side='left', padx=5)

        # ===== 列名预览与映射区 =====
        frame_map = ttk.LabelFrame(self.root, text="2. 配置指令-传感器对应关系（选择列名）", padding=10)
        frame_map.pack(fill='both', expand=True, padx=10, pady=5)

        # 预览文件选择
        frame_preview = ttk.Frame(frame_map)
        frame_preview.pack(fill='x', pady=5)
        ttk.Label(frame_preview, text="预览文件（用于加载列名）：").pack(side='left')
        self.preview_file_var = tk.StringVar()
        self.preview_combo = ttk.Combobox(frame_preview, textvariable=self.preview_file_var, width=40,
                                          state='readonly')
        self.preview_combo.pack(side='left', padx=5)
        self.preview_combo.bind('<<ComboboxSelected>>', self.load_columns)
        ttk.Button(frame_preview, text="加载列名", command=self.load_columns).pack(side='left', padx=5)

        # 提示：支持只分析部分关系对
        ttk.Label(frame_map, text="提示：勾选需要分析的气缸，可只勾选1组或2组；未勾选的组会被跳过。",
                  foreground='#666666').pack(fill='x', pady=(0, 4))

        # 三组映射（每组可通过勾选框决定是否参与分析）
        self.mapping_vars = []
        for i in range(3):
            frame_row = ttk.Frame(frame_map, padding=5)
            frame_row.pack(fill='x', pady=3)

            enabled_var = tk.BooleanVar(value=(i == 0))
            chk = ttk.Checkbutton(frame_row, text=f"气缸{i + 1}", variable=enabled_var, width=10,
                                  command=lambda idx=i: self._toggle_mapping_row(idx))
            chk.pack(side='left')

            ttk.Label(frame_row, text="指令列：").pack(side='left')
            cmd_var = tk.StringVar()
            cmd_combo = ttk.Combobox(frame_row, textvariable=cmd_var, width=35, state='readonly')
            cmd_combo.pack(side='left', padx=3)

            ttk.Label(frame_row, text="→ 传感器列：").pack(side='left', padx=(10, 3))
            sensor_var = tk.StringVar()
            sensor_combo = ttk.Combobox(frame_row, textvariable=sensor_var, width=35, state='readonly')
            sensor_combo.pack(side='left', padx=3)

            self.mapping_vars.append({'cmd': cmd_var, 'sensor': sensor_var, 'combo_cmd': cmd_combo,
                                      'combo_sensor': sensor_combo, 'enabled': enabled_var})

        # 未勾选的组初始为禁用状态，避免误以为必须填写
        for idx in range(3):
            self._toggle_mapping_row(idx)

        # 预填气缸1（根据你之前提供的示例列名）
        self.mapping_vars[0]['cmd'].set('LIR RS_LS_VAL_LOK_SWAP1_STATUS')
        self.mapping_vars[0]['sensor'].set('LIR RS_LS_RH_LOK_SWAP1_REACH')

        # ===== 时间单位区 =====
        frame_unit = ttk.LabelFrame(self.root, text="3. 时间单位（手工填写，两个口径相互独立）", padding=10)
        frame_unit.pack(fill='x', padx=10, pady=5)

        frame_unit_row = ttk.Frame(frame_unit)
        frame_unit_row.pack(fill='x')

        ttk.Label(frame_unit_row, text="1 Timestamp =").pack(side='left')
        self.ts_unit_var = tk.StringVar(value='1e-9')
        ttk.Entry(frame_unit_row, textvariable=self.ts_unit_var, width=14).pack(side='left', padx=4)
        ttk.Label(frame_unit_row, text="秒").pack(side='left')

        ttk.Label(frame_unit_row, text="1 行 =").pack(side='left', padx=(30, 0))
        self.row_unit_var = tk.StringVar(value='')
        ttk.Entry(frame_unit_row, textvariable=self.row_unit_var, width=14).pack(side='left', padx=4)
        ttk.Label(frame_unit_row, text="秒").pack(side='left')

        ttk.Label(frame_unit,
                  text="留空表示不换算该口径的响应时间（仍输出原始差值）；默认 Timestamp 按 1e-9 秒（纳秒）处理。",
                  foreground='#666666').pack(fill='x', pady=(4, 0))

        # ===== 操作区 =====
        frame_action = ttk.Frame(self.root, padding=10)
        frame_action.pack(fill='x', padx=10, pady=5)

        self.btn_run = ttk.Button(frame_action, text="开始计算并导出Excel", command=self.run_analysis,
                                  state='disabled')
        self.btn_run.pack(side='left', padx=5)

        ttk.Button(frame_action, text="清空日志", command=self.clear_log).pack(side='right', padx=5)

        # ===== 日志区 =====
        frame_log = ttk.LabelFrame(self.root, text="运行日志", padding=5)
        frame_log.pack(fill='both', expand=True, padx=10, pady=5)

        self.log_text = scrolledtext.ScrolledText(frame_log, height=12, font=('Consolas', 9),
                                                  state='disabled')
        self.log_text.pack(fill='both', expand=True)

    def _toggle_mapping_row(self, idx):
        """根据勾选状态启用/禁用该组列选择框。"""
        mv = self.mapping_vars[idx]
        state = 'readonly' if mv['enabled'].get() else 'disabled'
        mv['combo_cmd'].configure(state=state)
        mv['combo_sensor'].configure(state=state)

    def log(self, msg):
        self.log_text.configure(state='normal')
        self.log_text.insert('end', f"[{datetime.now().strftime('%H:%M:%S')}] {msg}\n")
        self.log_text.see('end')
        self.log_text.configure(state='disabled')

    def clear_log(self):
        self.log_text.configure(state='normal')
        self.log_text.delete('1.0', 'end')
        self.log_text.configure(state='disabled')

    def select_folder(self):
        path = filedialog.askdirectory(title="选择包含CSV文件的文件夹")
        if path:
            self.folder_path.set(path)
            self.scan_csv()

    def scan_csv(self):
        folder = self.folder_path.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("提示", "请先选择有效的文件夹。")
            return

        self.csv_files = sorted(glob.glob(os.path.join(folder, '*.csv')))
        if not self.csv_files:
            self.csv_files = sorted(glob.glob(os.path.join(folder, '*.CSV')))

        if not self.csv_files:
            messagebox.showinfo("提示", "该文件夹下未找到CSV文件。")
            self.log(f"未在 {folder} 找到CSV文件。")
            return

        self.preview_combo['values'] = [os.path.basename(f) for f in self.csv_files]
        if self.csv_files:
            self.preview_combo.current(0)
            self.load_columns()

        self.log(f"扫描到 {len(self.csv_files)} 个CSV文件。")
        self.btn_run.configure(state='normal')

    def load_columns(self, event=None):
        idx = self.preview_combo.current()
        if idx < 0 or idx >= len(self.csv_files):
            return
        file_path = self.csv_files[idx]
        try:
            df = pd.read_csv(file_path, nrows=0, encoding='utf-8-sig')
        except UnicodeDecodeError:
            df = pd.read_csv(file_path, nrows=0, encoding='gbk')
        except Exception as e:
            self.log(f"读取表头失败: {e}")
            return

        self.column_names = list(df.columns)
        self.log(f"已加载列名（共{len(self.column_names)}列）：{self.column_names[:5]}...")

        for mv in self.mapping_vars:
            mv['combo_cmd']['values'] = self.column_names
            mv['combo_sensor']['values'] = self.column_names

    def run_analysis(self):
        folder = self.folder_path.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("提示", "请先选择有效的文件夹。")
            return

        # 解析手工填写的单位（两个口径独立，留空表示不换算）
        ts_unit, err_ts = parse_unit_seconds(self.ts_unit_var.get(), 'Timestamp')
        if err_ts:
            messagebox.showwarning("提示", err_ts)
            return
        row_unit, err_row = parse_unit_seconds(self.row_unit_var.get(), '行数')
        if err_row:
            messagebox.showwarning("提示", err_row)
            return

        # 收集映射配置（允许只勾选/配置其中1组或2组）
        raw_items = []
        for i, mv in enumerate(self.mapping_vars):
            raw_items.append({
                'name': f'气缸{i + 1}',
                'cmd_col': mv['cmd'].get(),
                'sensor_col': mv['sensor'].get(),
                'enabled': mv['enabled'].get(),
            })
        mappings, error = build_mappings(raw_items)
        if error:
            messagebox.showwarning("提示", error)
            return

        if not self.csv_files:
            messagebox.showwarning("提示", "没有可分析的CSV文件。")
            return

        self.btn_run.configure(state='disabled')
        self.log(f"开始分析 {len(self.csv_files)} 个文件...")
        self.log("本次分析的关系对：" + "；".join(
            f"{m['name']}（{m['cmd_col']} → {m['sensor_col']}）" for m in mappings))
        self.log(f"Timestamp单位：{format_unit_text(ts_unit, 'Timestamp')}")
        self.log(f"行数单位：{format_unit_text(row_unit, '行')}")

        all_details = []
        try:
            for i, file_path in enumerate(self.csv_files, start=1):
                self.log(f"[{i}/{len(self.csv_files)}] 正在处理: {os.path.basename(file_path)}")
                details = analyze_single_file(file_path, mappings, ts_unit, row_unit)
                all_details.extend(details)
                normal_count = sum(1 for d in details if d['状态'] == '正常')
                self.log(f"  -> 提取到 {normal_count} 条有效响应记录。")

            self.log("正在计算统计汇总...")
            summary_df = compute_summary(all_details)

            # 导出Excel
            output_filename = f"气缸响应时间分析_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            output_path = os.path.join(folder, output_filename)
            self.log(f"正在导出Excel: {output_filename}")
            export_to_excel(all_details, summary_df, output_path, folder, mappings,
                            ts_unit, row_unit)

            self.log("✅ 分析完成！")
            messagebox.showinfo("完成", f"分析完成！\n结果已保存至:\n{output_path}")

        except Exception as e:
            error_msg = f"分析过程中发生错误:\n{str(e)}\n\n{traceback.format_exc()}"
            self.log(f"❌ {error_msg}")
            messagebox.showerror("错误", error_msg)
        finally:
            self.btn_run.configure(state='normal')

if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()