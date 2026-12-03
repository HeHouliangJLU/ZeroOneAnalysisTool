#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
验证 main.py 的以下能力：

  1. 可只分析任意 1~3 组“指令列 → 传感器列”关系对；
  2. 在 Timestamp 差值之外，新增行号差值口径（传感器行号 - 指令行号）；
  3. Timestamp 与行数单位相互独立：手工填写“1 Timestamp = ? 秒”“1 行 = ? 秒”，
     留空则只输出原始差值；
  4. Excel 报告表头与配置页同步更新。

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
PAD = 'PAD_SIGNAL'

ALL_COLUMNS = [C1_CMD, C1_SEN, C2_CMD, C2_SEN, C3_CMD, C3_SEN, PAD]

# (相对毫秒, 该时刻信号变化)，按时间升序排列
# 104/206 两个 PAD 变化用于制造“指令与传感器之间隔了若干行”的场景，验证行数差值。
EVENTS = [
    (0.0, {}),
    (100.0, {C1_CMD: 1}),
    (104.0, {PAD: 1}),
    (108.5, {C1_SEN: 1}),      # 气缸1 第1次：108.5 - 100 = 8.5 ms，行数差 2
    (200.0, {C2_CMD: 1}),
    (206.0, {PAD: 0}),
    (212.0, {C2_SEN: 1}),      # 气缸2 第1次：212 - 200 = 12 ms，行数差 2
    (300.0, {C3_CMD: 1}),      # 气缸3：指令上升但传感器始终无上升沿
    (350.0, {C1_CMD: 0, C1_SEN: 0}),
    (400.0, {C1_CMD: 1}),
    (403.25, {C1_SEN: 1}),     # 气缸1 第2次：403.25 - 400 = 3.25 ms，行数差 1
    (450.0, {C2_CMD: 0, C2_SEN: 0}),
    (500.0, {C2_CMD: 1}),
    (505.75, {C2_SEN: 1}),     # 气缸2 第2次：505.75 - 500 = 5.75 ms，行数差 1
]

BASE_NS = 5_000_000_000  # 起始时间戳 5s，模拟真实数据

TS_UNIT = 1e-9   # 1 Timestamp = 1e-9 秒（纳秒）
ROW_UNIT = 1e-3  # 1 行 = 1e-3 秒（测试用）

EXPECTED = {
    '气缸1': [8.5, 3.25],
    '气缸2': [12.0, 5.75],
    '气缸3': [],  # 无有效响应，仅有一条“指令后无传感器上升沿”
}
EXPECTED_ROWS = {
    '气缸1': [2, 1],
    '气缸2': [2, 1],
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


def analyze(file_path, mappings, ts_unit=TS_UNIT, row_unit=ROW_UNIT):
    return app.analyze_single_file(file_path, mappings, ts_unit, row_unit)


def normal_records(records):
    return [r for r in records if r['状态'] == '正常']


def normal_diffs(records):
    return [r['Timestamp响应间隔(ms)'] for r in normal_records(records)]


def normal_row_diffs(records):
    return [r['行数差值(行)'] for r in normal_records(records)]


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

    rec = analyze(all_file, [m1])
    c.check(len(normal_records(rec)) == 2 and
            [r['对应关系'] for r in rec] == ['气缸1'] * 2,
            '只分析气缸1 -> 2条记录且全部属于气缸1')
    c.check(normal_diffs(rec) == EXPECTED['气缸1'],
            f'气缸1 Timestamp响应间隔 = {EXPECTED["气缸1"]} ms（实际 {normal_diffs(rec)}）')
    c.check(normal_row_diffs(rec) == EXPECTED_ROWS['气缸1'],
            f'气缸1 行数差值 = {EXPECTED_ROWS["气缸1"]} 行（实际 {normal_row_diffs(rec)}）')

    rec = analyze(all_file, [m2])
    c.check([r['对应关系'] for r in rec] == ['气缸2'] * 2 and
            normal_diffs(rec) == EXPECTED['气缸2'],
            f'只分析气缸2 -> 响应间隔 = {EXPECTED["气缸2"]} ms（实际 {normal_diffs(rec)}）')
    c.check(normal_row_diffs(rec) == EXPECTED_ROWS['气缸2'],
            f'气缸2 行数差值 = {EXPECTED_ROWS["气缸2"]} 行（实际 {normal_row_diffs(rec)}）')

    rec = analyze(all_file, [m3])
    c.check(len(rec) == 1 and rec[0]['状态'] == '指令后无传感器上升沿' and
            rec[0]['传感器上升沿时间(Timestamp)'] == '未找到' and
            rec[0]['传感器上升沿行号'] == '未找到',
            '只分析气缸3 -> 1条“指令后无传感器上升沿”，时间/行号均为“未找到”')
    c.check(rec[0]['指令上升沿行号'] == 8,
            f'气缸3 指令上升沿位于第8行（实际 {rec[0]["指令上升沿行号"]}）')

    rec = analyze(all_file, [m1, m2])
    names = [r['对应关系'] for r in rec]
    c.check(len(rec) == 4 and '气缸3' not in names and
            names.count('气缸1') == 2 and names.count('气缸2') == 2,
            '分析气缸1+气缸2 -> 共4条记录，不含气缸3')

    rec = analyze(all_file, [m1, m3])
    c.check(len(rec) == 3 and [r['对应关系'] for r in rec] == ['气缸1', '气缸1', '气缸3'],
            '分析气缸1+气缸3（跳过气缸2）-> 共3条记录')

    rec = analyze(all_file, [m1, m2, m3])
    c.check(len(rec) == 5, '3组全分析 -> 共5条记录')


def test_single_file_and_missing(c, files):
    print('\n[3] 单组数据文件 / 缺少列的场景')
    m1 = mapping('气缸1', C1_CMD, C1_SEN)
    m2 = mapping('气缸2', C2_CMD, C2_SEN)
    m3 = mapping('气缸3', C3_CMD, C3_SEN)

    rec = analyze(str(files['only_pair2']), [m2])
    c.check(normal_diffs(rec) == EXPECTED['气缸2'] and
            normal_row_diffs(rec) == EXPECTED_ROWS['气缸2'],
            '只含气缸2列的文件 -> Timestamp/行数两种口径均正常')

    rec = analyze(str(files['only_pair2']), [m1])
    c.check(len(rec) == 1 and rec[0]['状态'].startswith('缺少指令列'),
            '只含气缸2列的文件 -> 分析气缸1时提示缺少指令列（不中断其它组）')

    rec = analyze(str(files['missing_sensor3']), [m3])
    c.check(len(rec) == 1 and rec[0]['状态'].startswith('缺少传感器列'),
            '缺少气缸3传感器列 -> 提示缺少传感器列')


def test_scientific_timestamps(c, files):
    print('\n[4] 科学计数法时间戳精度')
    m1 = mapping('气缸1', C1_CMD, C1_SEN)
    rec = analyze(str(files['all_three_sci']), [m1])
    c.check(normal_diffs(rec) == EXPECTED['气缸1'],
            '科学计数法时间戳下气缸1结果仍为 8.5 / 3.25 ms')
    c.check(normal_row_diffs(rec) == EXPECTED_ROWS['气缸1'],
            '科学计数法时间戳下行数差值仍为 2 / 1 行')


def test_summary(c, files):
    print('\n[5] 统计汇总（Timestamp 与行数两种口径）')
    m2 = mapping('气缸2', C2_CMD, C2_SEN)
    rec = analyze(str(files['all_three']), [m2])
    summary = app.compute_summary(rec)
    c.check(len(summary) == 1 and summary.iloc[0]['对应关系'] == '气缸2',
            '只分析气缸2 -> 汇总表只有气缸2一行')
    row = summary.iloc[0]
    c.check(row['有效次数'] == 2 and
            approx_equal(row['Timestamp平均响应(ms)'], 8.875) and
            approx_equal(row['Timestamp最大响应(ms)'], 12.0) and
            approx_equal(row['Timestamp最小响应(ms)'], 5.75),
            'Timestamp 口径 = 次数2 / 平均8.875 / 最大12 / 最小5.75')
    c.check(approx_equal(row['行数平均差值(行)'], 1.5) and
            row['行数最大差值(行)'] == 2 and row['行数最小差值(行)'] == 1,
            '行数差值 = 平均1.5 / 最大2 / 最小1')
    c.check(approx_equal(row['行数平均响应(ms)'], 1.5) and
            approx_equal(row['行数最大响应(ms)'], 2.0) and
            approx_equal(row['行数最小响应(ms)'], 1.0),
            '行数响应间隔(1行=1e-3秒) = 平均1.5 / 最大2 / 最小1 ms')

    m1 = mapping('气缸1', C1_CMD, C1_SEN)
    m3 = mapping('气缸3', C3_CMD, C3_SEN)
    rec2 = analyze(str(files['all_three']), [m1, m3])
    summary2 = app.compute_summary(rec2)
    c.check(set(summary2['对应关系']) == {'气缸1'},
            '分析气缸1+气缸3 -> 汇总表只出现有有效数据的气缸1')


def test_units(c, files):
    print('\n[6] 单位解析与两种口径独立换算')
    m1 = mapping('气缸1', C1_CMD, C1_SEN)
    file_path = str(files['all_three'])

    value, err = app.parse_unit_seconds('1e-9', 'Timestamp')
    c.check(err is None and approx_equal(value, 1e-9), '解析 1e-9 -> 有效单位')
    value, err = app.parse_unit_seconds('', '行数')
    c.check(value is None and err is None, '留空 -> 不换算且不报错')
    value, err = app.parse_unit_seconds('-1', '行数')
    c.check(value is None and err is not None, '负数 -> 报错')
    value, err = app.parse_unit_seconds('abc', 'Timestamp')
    c.check(value is None and err is not None, '非数字 -> 报错')
    value, err = app.parse_unit_seconds('inf', '行数')
    c.check(value is None and err is not None, '无穷大 -> 报错')

    rec = app.analyze_single_file(file_path, [m1])
    c.check(all(r['Timestamp响应间隔(ms)'] == '-' and r['行数响应间隔(ms)'] == '-'
                for r in normal_records(rec)),
            '两个单位都留空 -> 响应间隔列均为 "-"，原始差值仍保留')
    c.check([r['Timestamp差值(Timestamp)'] for r in normal_records(rec)] == [8_500_000, 3_250_000],
            '单位留空时 Timestamp 原始差值仍正常输出')

    rec = app.analyze_single_file(file_path, [m1], ts_unit_seconds=1e-9)
    c.check(normal_diffs(rec) == EXPECTED['气缸1'] and
            all(r['行数响应间隔(ms)'] == '-' for r in normal_records(rec)),
            '仅设置 Timestamp 单位 -> 只换算 Timestamp 口径')

    rec = app.analyze_single_file(file_path, [m1], row_unit_seconds=1e-3)
    c.check([r['行数响应间隔(ms)'] for r in normal_records(rec)] == [2.0, 1.0] and
            all(r['Timestamp响应间隔(ms)'] == '-' for r in normal_records(rec)),
            '仅设置行数单位 -> 只换算行数口径（2 / 1 ms）')


def test_excel_export(c, files):
    print('\n[7] Excel 导出：新表头、独立单位与配置页')
    m2 = mapping('气缸2', C2_CMD, C2_SEN)
    rec = analyze(str(files['all_three']), [m2])
    summary = app.compute_summary(rec)
    output = DATA_DIR / '验证输出_仅气缸2.xlsx'
    if output.exists():
        output.unlink()
    app.export_to_excel(rec, summary, str(output), str(DATA_DIR), [m2], TS_UNIT, ROW_UNIT)

    import pandas as pd
    with pd.ExcelFile(output) as xls:
        c.check(set(xls.sheet_names) == {'配置', '响应间隔明细', '统计汇总'},
                'Excel 包含配置/明细/统计汇总三张表')
        config = pd.read_excel(xls, sheet_name='配置', header=None)
        detail = pd.read_excel(xls, sheet_name='响应间隔明细')
        summary_sheet = pd.read_excel(xls, sheet_name='统计汇总')
    text = '\n'.join(str(v) for v in config.values.flatten())
    c.check(C2_CMD in text and C2_SEN in text and C1_CMD not in text and C3_CMD not in text,
            '配置页只包含气缸2映射，不含未选中的气缸1/气缸3')
    c.check('Timestamp单位' in text and '行数单位' in text and '1 Timestamp = 1e-09 秒' in text,
            '配置页记录 Timestamp 与行数两个独立单位')

    c.check(list(detail.columns) == app.DETAIL_COLUMNS,
            f'明细表头与列定义一致（实际 {list(detail.columns)}）')
    c.check(list(summary_sheet.columns) == app.SUMMARY_COLUMNS,
            '汇总表头包含 Timestamp 与行数两套统计列')
    c.check('行数差值(行)' in detail.columns and '指令上升沿行号' in detail.columns,
            '明细表包含行号与行数差值列')


def main():
    print('=' * 70)
    print('生成测试 CSV 并验证：可选1~3组关系对 + 行数差值 + 独立单位')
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
    test_units(c, files)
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