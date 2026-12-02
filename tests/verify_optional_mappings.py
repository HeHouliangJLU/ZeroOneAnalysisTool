#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
验证 main.py 已解耦“必须配置全部3组关系对”的限制。

功能：
  1. 在 test_data/ 下生成测试 CSV（含3组关系对、缺列、科学计数法时间戳等场景）；
  2. 验证只分析1组、2组、3组时，analyze_single_file / compute_summary 的结果；
  3. 验证 build_mappings 的勾选/留空/半填规则；
  4. 验证 Excel 导出的配置页只包含本次实际分析的关系对。

运行：
  .venv/Scripts/python.exe tests/verify_optional_mappings.py
"""

import sys
from pathlib import Path

# 避免 Windows 控制台默认 GBK 导致中文输出乱码
try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
except AttributeError:
    pass

PROJECT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_DIR))

import main as app  # noqa: E402  （导入核心逻辑，不会启动 GUI）


# ==================== 测试数据定义 ====================
C1_CMD = 'LIR RS_LS_VAL_LOK_SWAP1_STATUS'
C1_SEN = 'LIR RS_LS_RH_LOK_SWAP1_REACH'
C2_CMD = 'LIR RS_LS_VAL_LOK_SWAP2_STATUS'
C2_SEN = 'LIR RS_LS_RH_LOK_SWAP2_REACH'
C3_CMD = 'LIR RS_LS_VAL_LOK_SWAP3_STATUS'
C3_SEN = 'LIR RS_LS_RH_LOK_SWAP3_REACH'

ALL_COLUMNS = [C1_CMD, C1_SEN, C2_CMD, C2_SEN, C3_CMD, C3_SEN]

# (相对毫秒, 该时刻信号变化)，按时间升序排列
EVENTS = [
    (0.0, {}),
    (100.0, {C1_CMD: 1}),
    (108.5, {C1_SEN: 1}),      # 气缸1 第1次：108.5 - 100 = 8.5 ms
    (200.0, {C2_CMD: 1}),
    (212.0, {C2_SEN: 1}),      # 气缸2 第1次：212 - 200 = 12 ms
    (300.0, {C3_CMD: 1}),      # 气缸3：指令上升但传感器始终无上升沿
    (350.0, {C1_CMD: 0, C1_SEN: 0}),
    (400.0, {C1_CMD: 1}),
    (403.25, {C1_SEN: 1}),     # 气缸1 第2次：403.25 - 400 = 3.25 ms
    (450.0, {C2_CMD: 0, C2_SEN: 0}),
    (500.0, {C2_CMD: 1}),
    (505.75, {C2_SEN: 1}),     # 气缸2 第2次：505.75 - 500 = 5.75 ms
]

BASE_NS = 5_000_000_000  # 起始时间戳 5s，模拟真实数据

EXPECTED = {
    '气缸1': [8.5, 3.25],
    '气缸2': [12.0, 5.75],
    '气缸3': [],  # 无有效响应，仅有一条“指令后无传感器上升沿”
}

DATA_DIR = PROJECT_DIR / 'test_data'


def ms_to_ns(ms):
    return BASE_NS + int(round(ms * 1_000_000))


def build_rows(columns):
    """按事件序列生成 (timestamp_ns, 各行值) 列表，未变化的信号保持上一状态。"""
    state = {c: 0 for c in ALL_COLUMNS}
    rows = []
    for ms, updates in sorted(EVENTS, key=lambda item: item[0]):
        state.update(updates)
        rows.append((ms_to_ns(ms), [state[c] for c in columns]))
    return rows


def write_csv(file_name, columns, timestamp_fmt='int'):
    rows = build_rows(columns)
    path = DATA_DIR / file_name
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        f.write('timestamp,' + ','.join(columns) + '\n')
        for ts, values in rows:
            ts_str = str(ts) if timestamp_fmt == 'int' else f'{ts:.10e}'
            f.write(ts_str + ',' + ','.join(str(v) for v in values) + '\n')
    return path


def generate_test_csvs():
    DATA_DIR.mkdir(exist_ok=True)
    files = {
        'all_three': write_csv('case_all_three.csv', ALL_COLUMNS),
        'all_three_sci': write_csv('case_all_three_sci.csv', ALL_COLUMNS, timestamp_fmt='sci'),
        'only_pair2': write_csv('case_only_pair2.csv', [C2_CMD, C2_SEN]),
        'missing_sensor3': write_csv('case_missing_sensor3.csv',
                                     [C1_CMD, C1_SEN, C2_CMD, C2_SEN, C3_CMD]),
    }
    return files


# ==================== 断言框架 ====================
class Checker:
    def __init__(self):
        self.passed = 0
        self.failed = []

    def check(self, condition, message):
        if condition:
            self.passed += 1
            print(f'  [PASS] {message}')
        else:
            self.failed.append(message)
            print(f'  [FAIL] {message}')

    def close(self, name):
        ok = not self.failed
        print(f'  -> 通过 {self.passed} 项，失败 {len(self.failed)} 项')


def mapping(name, cmd_col, sensor_col, enabled=True):
    return {'name': name, 'cmd_col': cmd_col, 'sensor_col': sensor_col, 'enabled': enabled}


def normal_diffs(records):
    return [r['响应间隔(ms)'] for r in records if r['状态'] == '正常']


def approx_equal(a, b, tol=1e-9):
    return abs(a - b) <= tol


# ==================== 测试用例 ====================
def test_build_mappings(c):
    print('\n[1] build_mappings：勾选/留空/半填规则')

    mappings, err = app.build_mappings([mapping('气缸1', C1_CMD, C1_SEN)])
    c.check(err is None and len(mappings) == 1 and mappings[0]['name'] == '气缸1',
            '仅启用1组 -> 得到1组映射')

    mappings, err = app.build_mappings([
        mapping('气缸1', C1_CMD, C1_SEN),
        mapping('气缸2', C2_CMD, C2_SEN, enabled=False),
        mapping('气缸3', C3_CMD, C3_SEN, enabled=False),
    ])
    c.check(err is None and [m['name'] for m in mappings] == ['气缸1'],
            '只勾选气缸1（其余组即使已选列）-> 只分析气缸1')

    mappings, err = app.build_mappings([
        mapping('气缸1', C1_CMD, C1_SEN),
        mapping('气缸2', '', '', enabled=False),
        mapping('气缸3', C3_CMD, C3_SEN),
    ])
    c.check(err is None and [m['name'] for m in mappings] == ['气缸1', '气缸3'],
            '勾选气缸1和气缸3 -> 得到2组映射')

    mappings, err = app.build_mappings([
        mapping('气缸1', C1_CMD, C1_SEN),
        mapping('气缸2', C2_CMD, C2_SEN),
        mapping('气缸3', C3_CMD, C3_SEN),
    ])
    c.check(err is None and len(mappings) == 3, '3组全勾选 -> 得到3组映射')

    mappings, err = app.build_mappings([mapping('气缸1', '', '', enabled=False)])
    c.check(err is not None and '至少' in err, '一组都未勾选 -> 提示至少配置一组')

    mappings, err = app.build_mappings([
        mapping('气缸1', C1_CMD, C1_SEN),
        mapping('气缸2', C2_CMD, ''),
    ])
    c.check(err is not None and '气缸2' in err and '传感器列' in err,
            '启用但只选了指令列 -> 提示气缸2缺少传感器列')

    mappings, err = app.build_mappings([
        mapping('气缸1', C1_CMD, C1_SEN),
        mapping('气缸2', '', C2_SEN),
    ])
    c.check(err is not None and '气缸2' in err and '指令列' in err,
            '启用但只选了传感器列 -> 提示气缸2缺少指令列')

    # 未提供 enabled 字段时默认启用
    mappings, err = app.build_mappings([
        {'name': '气缸1', 'cmd_col': C1_CMD, 'sensor_col': C1_SEN},
    ])
    c.check(err is None and len(mappings) == 1, '未提供 enabled 字段 -> 默认启用')


def test_analyze_subsets(c, files):
    print('\n[2] 仅分析1组 / 2组 / 3组（case_all_three.csv）')
    all_file = str(files['all_three'])
    m1 = mapping('气缸1', C1_CMD, C1_SEN)
    m2 = mapping('气缸2', C2_CMD, C2_SEN)
    m3 = mapping('气缸3', C3_CMD, C3_SEN)

    rec = app.analyze_single_file(all_file, [m1])
    c.check(sum(1 for r in rec if r['状态'] == '正常') == 2 and
            [r['对应关系'] for r in rec] == ['气缸1'] * 2,
            '只分析气缸1 -> 2条记录且全部属于气缸1')
    c.check(normal_diffs(rec) == EXPECTED['气缸1'],
            f'气缸1 响应间隔 = {EXPECTED["气缸1"]} ms（实际 {normal_diffs(rec)}）')

    rec = app.analyze_single_file(all_file, [m2])
    c.check([r['对应关系'] for r in rec] == ['气缸2'] * 2 and
            normal_diffs(rec) == EXPECTED['气缸2'],
            f'只分析气缸2 -> 响应间隔 = {EXPECTED["气缸2"]} ms（实际 {normal_diffs(rec)}）')

    rec = app.analyze_single_file(all_file, [m3])
    c.check(len(rec) == 1 and rec[0]['状态'] == '指令后无传感器上升沿' and
            rec[0]['传感器上升沿时间(ns)'] == '未找到',
            '只分析气缸3 -> 1条“指令后无传感器上升沿”')

    rec = app.analyze_single_file(all_file, [m1, m2])
    names = [r['对应关系'] for r in rec]
    c.check(len(rec) == 4 and '气缸3' not in names and
            names.count('气缸1') == 2 and names.count('气缸2') == 2,
            '分析气缸1+气缸2 -> 共4条记录，不含气缸3')

    rec = app.analyze_single_file(all_file, [m1, m3])
    c.check(len(rec) == 3 and [r['对应关系'] for r in rec] == ['气缸1', '气缸1', '气缸3'],
            '分析气缸1+气缸3（跳过气缸2）-> 共3条记录')

    rec = app.analyze_single_file(all_file, [m1, m2, m3])
    c.check(len(rec) == 5, '3组全分析 -> 共5条记录')


def test_single_file_and_missing(c, files):
    print('\n[3] 单组数据文件 / 缺少列的场景')
    m1 = mapping('气缸1', C1_CMD, C1_SEN)
    m2 = mapping('气缸2', C2_CMD, C2_SEN)
    m3 = mapping('气缸3', C3_CMD, C3_SEN)

    rec = app.analyze_single_file(str(files['only_pair2']), [m2])
    c.check(normal_diffs(rec) == EXPECTED['气缸2'],
            '只含气缸2列的文件 -> 仅分析气缸2仍正常出结果')

    rec = app.analyze_single_file(str(files['only_pair2']), [m1])
    c.check(len(rec) == 1 and rec[0]['状态'].startswith('缺少指令列'),
            '只含气缸2列的文件 -> 分析气缸1时提示缺少指令列（不中断其它组）')

    rec = app.analyze_single_file(str(files['missing_sensor3']), [m3])
    c.check(len(rec) == 1 and rec[0]['状态'].startswith('缺少传感器列'),
            '缺少气缸3传感器列 -> 提示缺少传感器列')


def test_scientific_timestamps(c, files):
    print('\n[4] 科学计数法时间戳精度')
    m1 = mapping('气缸1', C1_CMD, C1_SEN)
    rec = app.analyze_single_file(str(files['all_three_sci']), [m1])
    c.check(normal_diffs(rec) == EXPECTED['气缸1'],
            '科学计数法时间戳下气缸1结果仍为 8.5 / 3.25 ms')


def test_summary(c, files):
    print('\n[5] 统计汇总（仅包含本次分析的关系对）')
    m2 = mapping('气缸2', C2_CMD, C2_SEN)
    rec = app.analyze_single_file(str(files['all_three']), [m2])
    summary = app.compute_summary(rec)
    c.check(len(summary) == 1 and summary.iloc[0]['对应关系'] == '气缸2',
            '只分析气缸2 -> 汇总表只有气缸2一行')
    row = summary.iloc[0]
    c.check(row['有效次数'] == 2 and
            approx_equal(row['平均响应(ms)'], 8.875) and
            approx_equal(row['最大响应(ms)'], 12.0) and
            approx_equal(row['最小响应(ms)'], 5.75),
            '气缸2 汇总 = 次数2 / 平均8.875 / 最大12 / 最小5.75')

    m1 = mapping('气缸1', C1_CMD, C1_SEN)
    m3 = mapping('气缸3', C3_CMD, C3_SEN)
    rec2 = app.analyze_single_file(str(files['all_three']), [m1, m3])
    summary2 = app.compute_summary(rec2)
    c.check(set(summary2['对应关系']) == {'气缸1'},
            '分析气缸1+气缸3 -> 汇总表只出现有有效数据的气缸1')


def test_excel_export(c, files):
    print('\n[6] Excel 导出：配置页只记录实际分析的关系对')
    m2 = mapping('气缸2', C2_CMD, C2_SEN)
    rec = app.analyze_single_file(str(files['all_three']), [m2])
    summary = app.compute_summary(rec)
    output = DATA_DIR / '验证输出_仅气缸2.xlsx'
    if output.exists():
        output.unlink()
    app.export_to_excel(rec, summary, str(output), str(DATA_DIR), [m2])

    import pandas as pd
    with pd.ExcelFile(output) as xls:
        c.check(set(xls.sheet_names) == {'配置', '响应间隔明细', '统计汇总'},
                'Excel 包含配置/明细/统计汇总三张表')
        config = pd.read_excel(xls, sheet_name='配置', header=None)
    text = '\n'.join(str(v) for v in config.values.flatten())
    c.check(C2_CMD in text and C2_SEN in text and C1_CMD not in text and C3_CMD not in text,
            '配置页只包含气缸2映射，不含未选中的气缸1/气缸3')


def main():
    print('=' * 70)
    print('生成测试 CSV 并验证“可选1~3组关系对”改动')
    print('=' * 70)

    files = generate_test_csvs()
    print(f'\n测试 CSV 已生成：{DATA_DIR}')
    for name, path in files.items():
        print(f'  - {path.name}')

    c = Checker()
    test_build_mappings(c)
    test_analyze_subsets(c, files)
    test_single_file_and_missing(c, files)
    test_scientific_timestamps(c, files)
    test_summary(c, files)
    test_excel_export(c, files)

    print('\n' + '=' * 70)
    if c.failed:
        print(f'结果：失败 {len(c.failed)} 项 / 通过 {c.passed} 项')
        for msg in c.failed:
            print(f'  - {msg}')
        return 1
    print(f'结果：全部通过（{c.passed} 项）')
    return 0


if __name__ == '__main__':
    sys.exit(main())