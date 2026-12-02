#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
气缸锁止响应时间分析工具
功能：读取文件夹内所有CSV文件，计算气缸锁止指令下发到对应锁定传感器信号反应的间隔时间。
      检测指令信号0→1的上升沿，索引该时刻后最近的传感器信号0→1上升沿，计算时间差。
      支持1~3组指令-传感器对应关系（可只勾选并分析其中任意1组或2组），结果输出为Excel。
时间戳单位：纳秒（ns），输出间隔单位：毫秒（ms）
"""

import os
import sys
import glob
import traceback
from datetime import datetime

import pandas as pd
import numpy as np

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, scrolledtext
except ImportError:
    print("错误：未找到 tkinter，请确保 Python 安装时包含了 tcl/tk 支持。")
    sys.exit(1)

from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows


# ==================== 核心计算逻辑 ====================

def parse_timestamp_to_int64(series):
    """
    将 timestamp 列安全转换为 int64（纳秒）。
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


def detect_rising_edges(timestamps, values):
    """
    检测 0→1 的上升沿。
    返回上升沿发生的时间戳列表（int64 纳秒）。
    """
    rising_times = []
    prev_val = None
    for ts, val in zip(timestamps, values):
        if pd.isna(ts) or pd.isna(val):
            continue
        try:
            val_int = int(val)
        except (ValueError, TypeError):
            continue
        if val_int == 1:
            if prev_val is None or prev_val == 0:
                rising_times.append(int(ts))
        prev_val = val_int
    return rising_times


def find_next_rising_edge(rising_edges, after_time):
    """
    在 rising_edges 列表中找到第一个大于 after_time 的值。
    """
    for t in rising_edges:
        if t > after_time:
            return t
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


def analyze_single_file(file_path, mappings):
    """
    分析单个CSV文件。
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
            results.append({
                '文件名': filename, '对应关系': '-', '序号': '-',
                '指令上升沿时间(ns)': '-', '传感器上升沿时间(ns)': '-',
                '响应间隔(ms)': '-', '状态': f'文件读取失败: {str(e)[:50]}'
            })
            return results
    except Exception as e:
        results.append({
            '文件名': filename, '对应关系': '-', '序号': '-',
            '指令上升沿时间(ns)': '-', '传感器上升沿时间(ns)': '-',
            '响应间隔(ms)': '-', '状态': f'文件读取失败: {str(e)[:50]}'
        })
        return results

    # 检查 timestamp 列是否存在（默认第一列）
    if len(df.columns) == 0:
        results.append({
            '文件名': filename, '对应关系': '-', '序号': '-',
            '指令上升沿时间(ns)': '-', '传感器上升沿时间(ns)': '-',
            '响应间隔(ms)': '-', '状态': '文件为空或缺少列'
        })
        return results

    ts_col = df.columns[0]  # A列
    df['timestamp_int'] = parse_timestamp_to_int64(df[ts_col])

    # 按时间排序（确保时序正确）
    df = df.sort_values('timestamp_int').reset_index(drop=True)
    timestamps = df['timestamp_int'].tolist()

    for mapping in mappings:
        cmd_col = mapping['cmd_col']
        sensor_col = mapping['sensor_col']
        map_name = mapping['name']

        # 检查列是否存在
        if cmd_col not in df.columns:
            results.append({
                '文件名': filename, '对应关系': map_name, '序号': '-',
                '指令上升沿时间(ns)': '-', '传感器上升沿时间(ns)': '-',
                '响应间隔(ms)': '-', '状态': f'缺少指令列: {cmd_col}'
            })
            continue
        if sensor_col not in df.columns:
            results.append({
                '文件名': filename, '对应关系': map_name, '序号': '-',
                '指令上升沿时间(ns)': '-', '传感器上升沿时间(ns)': '-',
                '响应间隔(ms)': '-', '状态': f'缺少传感器列: {sensor_col}'
            })
            continue

        # 转数值
        cmd_vals = pd.to_numeric(df[cmd_col], errors='coerce').tolist()
        sensor_vals = pd.to_numeric(df[sensor_col], errors='coerce').tolist()

        # 检测上升沿
        cmd_rising = detect_rising_edges(timestamps, cmd_vals)
        sensor_rising = detect_rising_edges(timestamps, sensor_vals)

        if not cmd_rising:
            results.append({
                '文件名': filename, '对应关系': map_name, '序号': '-',
                '指令上升沿时间(ns)': '-', '传感器上升沿时间(ns)': '-',
                '响应间隔(ms)': '-', '状态': '指令列无0→1跳变'
            })
            continue

        # 对每个指令上升沿，找最近的后续传感器上升沿
        for idx, cmd_time in enumerate(cmd_rising, start=1):
            sensor_time = find_next_rising_edge(sensor_rising, cmd_time)
            if sensor_time is not None:
                diff_ns = sensor_time - cmd_time
                diff_ms = diff_ns / 1_000_000.0  # 纳秒 → 毫秒
                results.append({
                    '文件名': filename, '对应关系': map_name, '序号': idx,
                    '指令上升沿时间(ns)': cmd_time, '传感器上升沿时间(ns)': sensor_time,
                    '响应间隔(ms)': round(diff_ms, 3), '状态': '正常'
                })
            else:
                results.append({
                    '文件名': filename, '对应关系': map_name, '序号': idx,
                    '指令上升沿时间(ns)': cmd_time, '传感器上升沿时间(ns)': '未找到',
                    '响应间隔(ms)': '-', '状态': '指令后无传感器上升沿'
                })

    return results


def compute_summary(detail_records):
    """
    根据明细记录计算统计汇总。
    """
    valid = [r for r in detail_records if r['状态'] == '正常']
    if not valid:
        return pd.DataFrame(columns=['文件名', '对应关系', '有效次数', '平均响应(ms)', '最大响应(ms)', '最小响应(ms)'])

    df = pd.DataFrame(valid)
    df['响应间隔(ms)'] = pd.to_numeric(df['响应间隔(ms)'], errors='coerce')

    # 注意：SeriesGroupBy 的命名聚合只接受函数名（pandas 3 不再接受
    # ('列名', 'mean') 这种元组写法，否则会抛出 TypeError）。
    summary = df.groupby(['文件名', '对应关系'])['响应间隔(ms)'].agg(
        有效次数='count',
        平均响应_ms='mean',
        最大响应_ms='max',
        最小响应_ms='min'
    ).reset_index()

    summary['平均响应(ms)'] = summary['平均响应_ms'].round(3)
    summary['最大响应(ms)'] = summary['最大响应_ms'].round(3)
    summary['最小响应(ms)'] = summary['最小响应_ms'].round(3)
    summary = summary[['文件名', '对应关系', '有效次数', '平均响应(ms)', '最大响应(ms)', '最小响应(ms)']]

    return summary


def export_to_excel(detail_records, summary_df, output_path, folder_path, mappings):
    """
    导出结果到 Excel，包含配置、明细、汇总三张表。
    """
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # ===== Sheet1: 配置 =====
        config_data = []
        config_data.append(['分析时间', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
        config_data.append(['数据文件夹', folder_path])
        config_data.append(['时间戳单位', '纳秒（ns）'])
        config_data.append(['输出间隔单位', '毫秒（ms）'])
        config_data.append([])
        config_data.append(['对应关系', '指令列', '传感器列'])
        for m in mappings:
            config_data.append([m['name'], m['cmd_col'], m['sensor_col']])
        config_data.append([])
        config_data.append(['计算口径', '检测指令信号0→1上升沿，索引该时刻后最近的传感器信号0→1上升沿，取时间差（传感器时刻 - 指令时刻）'])

        config_df = pd.DataFrame(config_data)
        config_df.to_excel(writer, sheet_name='配置', index=False, header=False)

        # ===== Sheet2: 响应间隔明细 =====
        detail_df = pd.DataFrame(detail_records)
        detail_df.to_excel(writer, sheet_name='响应间隔明细', index=False)

        # ===== Sheet3: 统计汇总 =====
        summary_df.to_excel(writer, sheet_name='统计汇总', index=False)

        # ===== 格式化 =====
        wb = writer.book

        # 配置表格式
        ws_config = wb['配置']
        ws_config.column_dimensions['A'].width = 18
        ws_config.column_dimensions['B'].width = 50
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

        col_widths = {'A': 30, 'B': 12, 'C': 8, 'D': 22, 'E': 22, 'F': 15, 'G': 22}
        for col, width in col_widths.items():
            ws_detail.column_dimensions[col].width = width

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
        for col in ['A', 'B', 'C', 'D', 'E', 'F']:
            ws_summary.column_dimensions[col].width = 18

# ==================== GUI 界面 ====================

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("气缸锁止响应时间分析工具")
        self.root.geometry("800x650")
        self.root.minsize(750, 600)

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

        all_details = []
        try:
            for i, file_path in enumerate(self.csv_files, start=1):
                self.log(f"[{i}/{len(self.csv_files)}] 正在处理: {os.path.basename(file_path)}")
                details = analyze_single_file(file_path, mappings)
                all_details.extend(details)
                normal_count = sum(1 for d in details if d['状态'] == '正常')
                self.log(f"  -> 提取到 {normal_count} 条有效响应记录。")

            self.log("正在计算统计汇总...")
            summary_df = compute_summary(all_details)

            # 导出Excel
            output_filename = f"气缸响应时间分析_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            output_path = os.path.join(folder, output_filename)
            self.log(f"正在导出Excel: {output_filename}")
            export_to_excel(all_details, summary_df, output_path, folder, mappings)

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