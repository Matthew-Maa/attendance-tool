#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
根据扫码签到导出的 Excel，把出勤情况填进总表（默认 签到总表.xlsx）。

最简单的用法 —— 在文件夹里开 PowerShell，敲：
    py fill_attendance.py

它会自动扫描目录下所有签到表，先把"确定的人"填好，然后弹出四步向导：
    第 1 步 · 确认存疑的姓名
        把"对不上 / 有多个可能"的姓名逐条列出来，后面跟着可能正确的人；
        用鼠标点一下就能确认（自动判定好的已经预选，可直接下一步）。
    第 2 步 · 人工补签
        把"实际到场、但没走电子签到"的人（比如私信过你的）补录进去；
        总表里你之前手工标的"已签到"会自动带出来，不会被冲掉。
    第 3 步 · 标注请假 / 事假 / 病假 等
        没来但请了假的，在这里选个状态标上（请假 / 事假 / 病假 / 公假 / 迟到 / 早退，
        也可以自己输入别的）；总表里已有的特殊标记也会自动带出来，可以直接改。
    第 4 步 · 停课确认与汇总设置
        夹在两次签到之间、整列空白的日期会被推断为停课，勾选后整列标「停课」。
        下面可以开关自动汇总，点「修改分数 / 排序…」改各状态分数和是否排序。
        点「确认完成，写入总表」即完成填表。

总表缺列会自动补：
    · 新课的签到日期如果超出总表现有表头，会按时间顺序自动加一列并填写，
      不用再手工加列（停课顺延后的课就靠这个）。

自动汇总：
    · 在最后一天后面加一列「汇总分」，按每种状态的分数累加。
    · 停课不计分，空单元格也不计分；未签到可以设成负数当倒扣。
    · 分数和是否排序存在总表同目录的「汇总设置.csv」，可以直接用 Excel 改，
      也可以在向导第 4 步点「修改分数 / 排序…」。
    · 默认写入后按汇总分从高到低重排（同分保持原顺序，序号重新编号）；
      不想要重排就把「自动排序」改成"否"。

其它用法：
    py fill_attendance.py --no-gui                   # 不开窗口，纯命令行
    py fill_attendance.py -d 某目录                   # 指定扫描目录
    py fill_attendance.py -m 总表.xlsx -o 输出.xlsx
    py fill_attendance.py 签到表-2025-09-12.xlsx 签到表-2025-09-19.xlsx   # 手动指定签到表（不给就自动扫描）
    py fill_attendance.py --dates 2025.10.17          # 只填这一天，其它列不动
    py fill_attendance.py --dry-run                   # 只预览会改什么，不写文件
    py fill_attendance.py --keep                      # 不覆盖总表里已有的非空单元格
    py fill_attendance.py --keep-manual               # 命令行模式下也保留手工标的"已签到"
    py fill_attendance.py --no-fuzzy                  # 关闭姓名容错（只认完全一致）
    py fill_attendance.py --suspend "10.24 11.7"      # 手动指定停课日期
    py fill_attendance.py --no-suspend                # 不自动推断停课
    py fill_attendance.py --no-summary                # 不计算汇总分
    py fill_attendance.py --summary-sort              # 按汇总分排序
    py fill_attendance.py --no-summary-sort           # 不自动排序

特殊记录台账（人工补签 / 请假·事假·病假 …）：
    py fill_attendance.py --list-special                      # 只看台账
    py fill_attendance.py --makeup "10.17 张三"                # 登记一条补签
    py fill_attendance.py --mark "10.17 李四 病假"             # 登记一条请假类
    py fill_attendance.py --no-special-file                    # 不读台账，退回旧逻辑

    · 台账就是总表同目录下的「特殊记录.csv」，四列：日期,姓名,类型,备注
    · 第一次运行会「自动生成」：脚本扫一遍总表，把
        - 所有非标准值（请假/事假/病假/迟到…）→ 记为对应类型
        - 所有"已签到"但电子签到表里没有的人 → 记为「补签」
      全部写进台账。之后每次运行都自动套用，不再需要重新点一遍向导。
    · 类型填「补签」→ 总表写"已签到"；填任何别的文字 → 原样写进总表（请假/事假/病假…）
    · 日期随便写：2025.10.17 / 2025-10-17 / 10月17日 / 10.17（年份自动补全）
    · 可以直接用 Excel 打开台账增删改；删掉一条补签记录，下次运行这格会变回"未签到"
    · 向导第 2、3 页会自动带出台账内容，改完点「确认完成」会回写台账

说明：
    · 签到表里出现过的姓名 => "已签到"，否则 => "未签到"
    · 自动决定填到总表的哪一列：旧小程序读"活动信息"的开始日期；
      新小程序（参与数据）读"提交时间"里出现最多的那天；都没有就读文件名日期
    · 同一天有多份签到表时自动合并去重
    · 签到表格式自动识别：除两种小程序导出外，普通 xlsx / csv 散表也尽量认
      —— 表头不在第一行、列名叫"真实姓名/提交答卷时间"、没有表头、姓名横排、
      带"签到状态"列（只取已到的）、一天一个 sheet、按文件名/工作表名带日期 …
    · 自动忽略姓名末尾的 * 号（如"张三*"）和学号后缀（如"李四20260001"）
    · 自动忽略"1.张三""张三（已签到）""张三 已签到"这类写法
    · 总表里没有对应日期签到数据的列保持原样不动
    · 停课日期整列写「停课」，不算缺勤；以后重跑也不会覆盖
    · 写入后统一整理总表外观：微软雅黑加粗、表头深蓝、斑马纹、细边框、
      冻结前两列 + 首行、自动筛选
    · 原地更新总表前，会先把旧总表备份到 ./备份/ 目录

姓名容错（防错机制）：
    · 允许"错 1 个字 / 多 1 个字 / 少 1 个字"（编辑距离 <= 1），例如 王小明 → 王晓明
    · 但只在完全无歧义时才自动生效，满足以下全部条件才认：
        ① 姓名至少 2 个字
        ② 两个字的名字只允许多/少 1 个字，不允许错字（错 1 个就变了一半）
        ③ 在总表里的候选必须唯一 —— 有 2 个以上可能的一律不猜，交给向导让你点
    · 向导里每一条都可以改；命令行模式会打印"容错匹配 / 有歧义 / 未匹配"三张清单
    · 拿不准就加 --no-fuzzy，退回"只认完全一致"

其它防错检查：
    · 手工标记保护 —— 总表里你手工标成"已签到"、但电子签到里没有的人，会被识别出来
      并自动带进补签清单；有台账之后会直接落成台账记录，重跑永不丢
    · 特殊标记保护 —— 脚本只会写"已签到 / 未签到"两个值。总表里任何别的非空值
      （请假 / 迟到 / 事假 / 病假 / 公假 …）都视为你手工填的，一律原样保留、绝不覆盖，
      并会在窗口顶部和运行报告里列出来给你核对
    · 覆盖提醒 —— 会列出所有"总表里已有值被改写"的单元格；若有"已签到 → 未签到"
      会单独标出来提示（通常是缺了当天的签到表），写入前还会再问你一次
    · 日期对齐 —— 签到表读到的日期在总表里没有对应列时，自动补列；太离谱的日期不补并告警
    · 日期错位 —— 归集日期与明细里各行的签到日期不一致时给出告警
    · 台账校验 —— 台账里总表找不到的姓名、同一天既补签又请假的冲突，都会报出来
    · 一致性自检 —— 校验 已签到 + 未签到 + 保留 + 特殊 + 停课 == 总表人数
"""

import argparse
import copy
import csv
import os
import re
import shutil
import sys
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("缺少依赖，请先执行：pip install openpyxl")


# ----------------------------------------------------------------------
# 常量
# ----------------------------------------------------------------------
DEFAULT_MASTER = '签到总表.xlsx'
BACKUP_DIR = '备份'

# 扫码签到导出文件里常见的 sheet 名（只影响打印，不再依赖固定名字）
#   签到数据 / 签到明细 —— 旧小程序，两列：签到日期、姓名（另有「活动信息」sheet）
#   参与数据          —— 新小程序，表头：序号、昵称、姓名、定位、提交时间（没有活动信息）
SIGNIN_SHEETS = ('签到数据', '签到明细', '参与数据')

# 表头识别：列名只要求"包含"关键字，能容忍 姓名（必填）、真实姓名、提交答卷时间 等写法
NAME_HEADER_KEYS = ('姓名', '名字', '学生姓名', '真实姓名', '参与人', '参与者',
                    '成员', '人员', '签到人', '签退人')
NAME_HEADER_EXCLUDE = ('昵称', '微信', '学号', '序号', '编号', '单位', '部门',
                       '地点', '定位', '电话', '手机', '邮箱', '备注')
DATE_HEADER_KEYS = ('签到日期', '提交时间', '签到时间', '填写时间', '打卡时间',
                    '答卷时间', '提交日期', '创建时间', '报名时间', '日期', '时间')
STATUS_HEADER_KEYS = ('签到状态', '是否签到', '参与状态', '打卡状态', '状态')

# 判断"签到了没有"：优先整词匹配，判断不了就当到场（不轻易丢人）
ABSENT_WORDS = ('未签到', '未打卡', '未参与', '未到', '未出勤', '缺席', '缺勤',
                '请假', '病假', '事假', '公假', '取消', '否', '×', 'x', 'X')
SKIP_HEADER_WORDS = ('姓名', '名字', '序号', '编号', '合计', '总计', '人数', '统计')

# 表头不一定在第 1 行（新格式第 1 行是课程名标题），往下多找几行
SIGNIN_HEADER_SCAN_ROWS = 30

NAME_SUFFIX_RE = re.compile(r'[A-Za-z]*\d{5,}$')            # 学号后缀，如 20250001
DATE_HEADER_RE = re.compile(r'(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})')

# 脚本自动填写时只会写这两个值；除此之外的任何非空值都视为"你手工填的"
# 特殊标记（请假 / 迟到 / 事假 / 病假 / 公假 …），一律原样保留、绝不覆盖。
STANDARD_VALUES = ('已签到', '未签到')

# 整列停课的标记（停课那周没有签到表，也不该算谁缺勤）
SUSPENDED = '停课'


def is_manual_value(v):
    """判断单元格里的值是不是"手工填的非标准标记"（需要保护、不许覆盖）。"""
    if v is None:
        return False
    s = str(v).strip()
    return s != '' and s not in STANDARD_VALUES

# Excel 序列号日期的起点
EXCEL_EPOCH = datetime(1899, 12, 30)


# ----------------------------------------------------------------------
# 工具函数
# ----------------------------------------------------------------------
def normalize_name(raw):
    """姓名规范化：去空白、去首尾星号/间隔号、去末尾学号后缀。"""
    if raw is None:
        return ''
    s = str(raw)
    s = re.sub(r'[\s\u3000]+', '', s)      # 去掉所有空白（含全角空格）
    s = s.strip('*＊·・')
    s = NAME_SUFFIX_RE.sub('', s)          # 去掉末尾学号
    return s.strip()


def to_datetime(v):
    """把单元格值转成 datetime，失败返回 None。"""
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if v is None or isinstance(v, bool):
        return None
    # Excel 序列号（1900 日期系统）
    if isinstance(v, (int, float)) and 20000 < float(v) < 80000:
        try:
            return EXCEL_EPOCH + timedelta(days=float(v))
        except (OverflowError, ValueError):
            return None

    s = str(v).strip()
    s = (s.replace('年', '-').replace('月', '-')
          .replace('日', '').replace('T', ' ').strip())
    for fmt in ('%Y-%m-%d %H:%M:%S.%f', '%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M',
                '%Y-%m-%d', '%Y/%m/%d %H:%M:%S', '%Y/%m/%d %H:%M', '%Y/%m/%d',
                '%Y.%m.%d %H:%M:%S', '%Y.%m.%d %H:%M', '%Y.%m.%d',
                '%m/%d/%Y %H:%M:%S', '%m/%d/%Y %H:%M', '%m/%d/%Y'):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue

    m = DATE_HEADER_RE.search(s)           # 兜底：从字符串里抠出 2025.9.12
    if m:
        y, mo, d = (int(x) for x in m.groups())
        try:
            return datetime(y, mo, d)
        except ValueError:
            return None
    return None


def dkey_of(dt):
    """datetime -> 总表表头风格的日期键，如 2025.9.12"""
    return f'{dt.year}.{dt.month}.{dt.day}'


def dkey_sort_key(dkey):
    return tuple(int(x) for x in dkey.split('.'))


# ----------------------------------------------------------------------
# 识别 & 读取签到表（尽量兼容各种"散表"）
# ----------------------------------------------------------------------
def _cell_str(v):
    if v is None:
        return ''
    if isinstance(v, datetime):
        return v.strftime('%Y-%m-%d %H:%M:%S')
    return str(v).strip()


def _norm_header(v):
    """表头规范化：去空白、去括号注释、去冒号星号。"""
    s = re.sub(r'[\s\u3000]+', '', _cell_str(v))
    s = re.sub(r'[（(【\[].*?[）)】\]]', '', s)
    return s.strip('*＊:：')


NAME_BAD_VALUES = set(SKIP_HEADER_WORDS) | {
    '已签到', '未签到', '签到', '签退', '未签', '请假', '病假', '事假', '公假',
    '迟到', '早退', '停课', '微信用户', '匿名', '无', '空', '是', '否', '出勤',
    '缺勤', '缺席', '正常', '成功', '失败', '参与', '已参与', '未参与', '已打卡',
    '未打卡', '已到', '未到', '已填写', '未填写', '提交', '未提交', '名单',
    '签到表', '签到名单', '学生姓名', '真实姓名', '名字',
}


def clean_name_cell(v):
    """从姓名单元格里去掉序号前缀、括号备注、星号、学号尾巴和状态后缀。"""
    s = normalize_name(v)
    s = re.sub(r'^(姓名|名字|学生|签名|签到人)[:：]?', '', s)
    s = re.sub(r'^[0-9０-９]{1,4}[.、,，:：\-]?', '', s)
    s = re.sub(r'[（(][^）)]*[）)]$', '', s)
    # "张三已签到" / "张三（未签到）"这类把状态粘在名字后面的写法
    s = re.sub(r'(已签到|未签到|已打卡|未打卡|已参与|未参与|签到|请假|病假|'
               r'事假|缺勤|缺席|迟到|早退)$', '', s)
    return s.strip()


def looks_like_name(v):
    """判断一个单元格像不像人名（用于无表头/乱表时定位姓名列）。"""
    s = clean_name_cell(v)
    if not s or s in NAME_BAD_VALUES:
        return False
    if len(s) < 2 or len(s) > 10:
        return False
    if re.search(r'\d', s):
        return False
    if not re.search(r'[\u3400-\u9fff\uf900-\ufaff]', s):
        return False
    if any(ch in s for ch in '@/\\,_;；，。:：<>'):
        return False
    # 标题行/说明行常见的词，避免把"XX课签到"当成一个人
    if any(w in s for w in ('签到', '签退', '名单', '统计', '课程', '课堂',
                            '班级', '出勤', '花名册', '登记', '导出', '表格')):
        return False
    if not re.fullmatch(r'[\u3400-\u9fff\uf900-\ufaff·•．\.A-Za-z]+', s):
        return False
    return True


def _is_absent(v):
    """签到状态是不是"没来"。判断不了的一律算到场。"""
    s = re.sub(r'[\s\u3000]+', '', _cell_str(v))
    if not s:
        return False
    if s in ABSENT_WORDS:
        return True
    return any(w in s for w in ('未签到', '未打卡', '未参与', '缺勤', '缺席',
                                '未到', '请假', '病假', '事假'))


def _is_status_value(v):
    s = re.sub(r'[\s\u3000]+', '', _cell_str(v))
    if not s or len(s) > 8:
        return False
    if s in ('√', '✓', '✔', '×', '✗', '✘'):
        return True
    return any(w in s for w in ('签到', '打卡', '参与', '出勤', '缺勤', '缺席',
                                '请假', '病假', '事假', '正常', '未到', '已到',
                                '是', '否'))


def _find_header(rows):
    """在前十几行里找表头；返回 {row,name,date,status}，找不到返回 None。"""
    limit = min(len(rows), SIGNIN_HEADER_SCAN_ROWS)
    for r in range(limit):
        cells = rows[r] or ()
        norm = [_norm_header(c) for c in cells]
        # 总表式的"多日期网格"不当作签到明细，避免把总表自己读进来
        if sum(1 for n in norm if DATE_HEADER_RE.fullmatch(n)) >= 2:
            continue
        name_idx = next((i for i, n in enumerate(norm)
                         if n and any(k in n for k in NAME_HEADER_KEYS)
                         and not any(x in n for x in NAME_HEADER_EXCLUDE)), None)
        if name_idx is None:
            continue
        date_idx = next((i for i, n in enumerate(norm)
                         if n and any(k in n for k in DATE_HEADER_KEYS)), None)
        status_idx = next((i for i, n in enumerate(norm)
                           if n and i != date_idx
                           and any(k in n for k in STATUS_HEADER_KEYS)), None)
        if status_idx is None:
            # 状态列不一定叫"状态"，比如放在"备注"里；按内容再认一次
            for c in range(len(norm)):
                if c in (name_idx, date_idx):
                    continue
                vals = [_cell_str(rows[i][c]) for i in range(r + 1, min(len(rows), r + 40))
                        if c < len(rows[i])]
                vals = [v for v in vals if v]
                if len(vals) >= 2:
                    hit = sum(1 for v in vals if _is_status_value(v))
                    if hit >= 0.6 * len(vals):
                        status_idx = c
                        break
        below = sum(1 for row in rows[r + 1:r + 16]
                    if name_idx < len(row) and looks_like_name(row[name_idx]))
        if below:
            return {'row': r, 'name': name_idx, 'date': date_idx,
                    'status': status_idx, 'norm': norm}
    return None


def _detect_columns(rows, min_names=3):
    """没有表头时，按内容猜姓名列、日期列、状态列。"""
    limit = min(len(rows), 120)
    ncols = max((len(r) for r in rows[:limit]), default=0)
    best = None
    for c in range(ncols):
        vals = [_cell_str(rows[i][c]) for i in range(limit) if c < len(rows[i])]
        vals = [v for v in vals if v]
        if len(vals) < min_names:
            continue
        good = [v for v in vals if looks_like_name(v)]
        if len(good) < min_names:
            continue
        distinct = len({clean_name_cell(v) for v in good})
        # 姓名列应该"每个人都不一样"；校区/单位这种常量列会被排除
        if distinct < max(min_names, int(0.3 * len(good))):
            continue
        if len(good) / len(vals) < 0.6:
            continue
        if best is None or len(good) > best[1]:
            best = (c, len(good))
    if best is None:
        return None

    name_idx = best[0]
    date_idx, best_dates = None, 0
    for c in range(ncols):
        if c == name_idx:
            continue
        cnt = sum(1 for i in range(limit)
                  if c < len(rows[i]) and to_datetime(rows[i][c]))
        if cnt > best_dates:
            date_idx, best_dates = c, cnt

    status_idx, best_status = None, 0
    for c in range(ncols):
        if c in (name_idx, date_idx):
            continue
        cnt = sum(1 for i in range(limit)
                  if c < len(rows[i]) and _is_status_value(rows[i][c]))
        if cnt > best_status:
            status_idx, best_status = c, cnt
    if best_status < 2 or best_status < 0.3 * limit:
        status_idx = None

    return {'row': None, 'name': name_idx, 'date': date_idx,
            'status': status_idx, 'norm': None}


def _detect_row_names(rows):
    """整行横着排姓名（转置表）的兜底：找一行里有 3 个以上像姓名的。"""
    for row in rows[:30]:
        ns = [clean_name_cell(v) for v in row if looks_like_name(v)]
        if len(ns) >= 3 and len(set(ns)) >= 3:
            return ns
    return None


def _extract_items(rows, header):
    """按表头/推断出的列号，抽取 (姓名, 该行日期)。"""
    start = 0 if header['row'] is None else header['row'] + 1
    nidx, didx, sidx = header['name'], header['date'], header['status']
    items = []
    last_dt = None
    for row in rows[start:]:
        if not row:
            continue
        raw = row[nidx] if nidx < len(row) else None
        if _is_absent(raw):          # 姓名格里直接写着"未签到/请假"的，跳过
            continue
        if not looks_like_name(raw):
            continue
        if sidx is not None and sidx < len(row) and _is_absent(row[sidx]):
            continue
        dt = (to_datetime(row[didx])
              if didx is not None and didx < len(row) else None)
        if dt is not None:
            last_dt = dt
        elif didx is not None:
            dt = last_dt          # 日期只写在组首一行时，往下沿用
        items.append((clean_name_cell(raw), dt))
    return items


def date_from_filename(path):
    """从文件名里抠日期，如 课程名-2025-09-12.xlsx → 2025.9.12。"""
    m = DATE_HEADER_RE.search(os.path.basename(path))
    if not m:
        return None
    y, mo, d = (int(x) for x in m.groups())
    try:
        return dkey_of(datetime(y, mo, d))
    except ValueError:
        return None


def date_from_sheetname(title, default_year=None):
    """从 sheet 名里抠日期：2025-09-12 / 9.12 / 9月12日签到 都认。"""
    t = _cell_str(title)
    m = DATE_HEADER_RE.search(t)
    if m:
        y, mo, d = (int(x) for x in m.groups())
        try:
            return dkey_of(datetime(y, mo, d))
        except ValueError:
            return None
    m = re.search(r'(?<!\d)(\d{1,2})\s*[.\-/月]\s*(\d{1,2})(?!\d)', t)
    if m:
        y = default_year or date.today().year
        try:
            return dkey_of(datetime(y, int(m.group(1)), int(m.group(2))))
        except ValueError:
            return None
    return None


def _activity_date(wb):
    """旧格式「活动信息」sheet 里的开始日期。"""
    if '活动信息' not in wb.sheetnames:
        return None
    for row in wb['活动信息'].iter_rows(values_only=True):
        if row and row[0] is not None:
            if _norm_header(row[0]) in ('开始日期', '签到开始日期', '活动开始日期'):
                dt = to_datetime(row[1]) if len(row) > 1 else None
                if dt:
                    return dkey_of(dt)
    return None


def _read_csv_rows(path):
    """读 CSV；台账/统计类 CSV 返回 None。"""
    rows = None
    for enc in ('utf-8-sig', 'gb18030', 'gbk', 'utf-8'):
        try:
            with open(path, encoding=enc, newline='') as fh:
                rows = list(csv.reader(fh))
            break
        except (UnicodeDecodeError, UnicodeError):
            continue
    if rows is None:
        return None
    head = _find_header(rows)
    # 台账（日期,姓名,类型,备注）看起来也有姓名列，不能当签到表
    if head and any('类型' in n for n in head['norm']):
        return None
    return rows


def _looks_like_master_grid(rows):
    """一行里同时有"姓名"和多个纯日期表头 —— 这多半是总表/网格，不是签到名单。"""
    for row in rows[:6]:
        norm = [_norm_header(c) for c in (row or [])]
        if (sum(1 for n in norm if DATE_HEADER_RE.fullmatch(n)) >= 2
                and '姓名' in norm):
            return True
    return False


def _sheet_rows(ws):
    """读出整张 sheet，并把合并单元格的值填满整个合并区域（便于读日期/表头）。"""
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    for rng in list(ws.merged_cells.ranges):
        v = ws.cell(row=rng.min_row, column=rng.min_col).value
        for ri in range(rng.min_row - 1, min(rng.max_row, len(rows))):
            for ci in range(rng.min_col - 1, min(rng.max_col, len(rows[ri]))):
                rows[ri][ci] = v
    return rows


def _assemble_days(sheets, file_date, file_year, activity=None):
    """把各 sheet 抽出的 (姓名, 日期) 汇总成 {日期键: {姓名}}。"""
    per_day = defaultdict(set)
    row_day_hits = Counter()
    n_rows = 0
    used_row_dates = used_sheet_dates = False

    for title, rows in sheets:
        if not rows or _looks_like_master_grid(rows):
            continue
        header = _find_header(rows)
        if header is not None:
            items = _extract_items(rows, header)
        else:
            cols = _detect_columns(rows, 2 if file_date else 3)
            if cols is not None:
                items = _extract_items(rows, cols)
            else:
                names = _detect_row_names(rows)
                items = [(nm, None) for nm in (names or [])]
        if not items:
            continue

        n_rows += len(items)
        sheet_date = date_from_sheetname(title, file_year) or file_date
        sheet_dates = {dkey_of(dt) for _, dt in items if dt is not None}
        sheet_major = next(iter(sheet_dates)) if len(sheet_dates) == 1 else None
        for nm, dt in items:
            if dt is not None:
                row_day_hits[dkey_of(dt)] += 1
            if activity is not None:
                dk = activity
            elif dt is not None:
                dk = dkey_of(dt)
                used_row_dates = True
            elif sheet_date:
                dk = sheet_date
                used_sheet_dates = True
            elif sheet_major:
                dk = sheet_major
                used_row_dates = True
            else:
                dk = None
            if dk:
                per_day[dk].add(nm)

    if not per_day:
        return None

    if activity is not None:
        merged = set()
        for v in per_day.values():
            merged |= v
        days = {activity: merged} if merged else {}
    else:
        days = dict(per_day)

    if activity is not None:
        source = '活动信息'
    elif used_row_dates:
        source = '明细日期'
    elif used_sheet_dates:
        source = '工作表名/文件名'
    else:
        source = None

    return {'days': days, 'n_rows': n_rows,
            'activity': activity if activity is not None else
                        (next(iter(days)) if len(days) == 1 else None),
            'row_days': dict(row_day_hits), 'date_source': source}


def read_signin_file(path):
    """
    读取一份签到表（xlsx / xlsm / csv），尽量兼容各种排布：

      · 表头不在第 1 行（前面有标题、说明）
      · 列名写成 姓名（必填）/ 真实姓名 / 提交时间 / 签到日期 …
      · 没有表头：按内容猜姓名列（含转置成一行的人名）
      · 带"签到状态"列：只取状态为已到的人
      · 日期来自 活动信息 / 行内时间 / sheet 名 / 文件名
      · 多 sheet、多天合并去重

    不是签到表时返回 None。返回 dict 的字段同以前：
        days / n_rows / activity / row_days / date_source
    """
    ext = os.path.splitext(path)[1].lower()
    file_date = date_from_filename(path)
    file_year = int(file_date.split('.')[0]) if file_date else None

    if ext == '.csv':
        rows = _read_csv_rows(path)
        if not rows:
            return None
        return _assemble_days([('', rows)], file_date, file_year)

    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        activity = _activity_date(wb)
        sheets = []
        for ws in wb.worksheets:
            if _norm_header(ws.title) in ('活动信息', '签到信息', '说明',
                                          '使用说明', '统计'):
                continue
            rows = _sheet_rows(ws)
            if rows:
                sheets.append((ws.title, rows))
        return _assemble_days(sheets, file_date, file_year, activity)
    finally:
        wb.close()


def discover_signin_files(directory, exclude_paths):
    """扫描目录，返回所有签到表路径（xlsx / xlsm / csv，按文件名排序）。"""
    found = []
    hinted_xls = False
    for name in sorted(os.listdir(directory)):
        low = name.lower()
        if low.endswith('.xls') and not low.endswith('.xlsx'):
            if not hinted_xls:
                print('[提示] 旧版 .xls 读不了，请用 Excel 另存为 .xlsx 后重试')
                hinted_xls = True
            continue
        if not low.endswith(('.xlsx', '.xlsm', '.csv')):
            continue
        if name.startswith('~$') or name in (SPECIAL_FILE, SUMMARY_FILE):
            continue
        full = os.path.abspath(os.path.join(directory, name))
        if full in exclude_paths:
            continue
        try:
            info = read_signin_file(full)
        except Exception as exc:                        # 坏文件不该中断扫描
            print(f'[跳过] {name}：无法读取（{exc}）')
            continue
        if info and info['days']:
            found.append(full)
    return found


# ----------------------------------------------------------------------
# 姓名对齐（容错 1 个字，但只在无歧义时生效）
# ----------------------------------------------------------------------
def edit_distance_le1(a, b):
    """
    只判断编辑距离是否 <= 1（错 1 个字 / 多 1 个字 / 少 1 个字）。
    是则返回距离 1，完全相同返回 0，否则返回 None。
    """
    if a == b:
        return 0
    if abs(len(a) - len(b)) > 1:
        return None

    if len(a) == len(b):                       # 替换：只有 1 个位置不同
        diff = sum(1 for x, y in zip(a, b) if x != y)
        return 1 if diff <= 1 else None

    if len(a) > len(b):                        # 保证 a 是短的那个
        a, b = b, a

    # 长度差 1：短的必须能由长的删掉恰好 1 个字符得到
    i = j = 0
    skipped = False
    while i < len(a) and j < len(b):
        if a[i] == b[j]:
            i += 1
            j += 1
        elif skipped:
            return None                        # 已经跳过 1 个，还差 => 距离 >= 2
        else:
            skipped = True
            j += 1
    return 1


def fuzzy_match_name(name, master_names):
    """
    为一个对不上的签到姓名，在总表里找"容错 1 个字"的候选。

    安全约束（任一不满足就不给候选，交人工确认）：
      · 姓名至少 2 个字
      · 两个字的名字只允许"多 1 个字 / 少 1 个字"，不允许错字（错 1 个就变了一半）
      · 候选必须唯一 —— 有 2 个以上可能的一律判为有歧义，不猜
    """
    if len(name) < 2:
        return []

    cands = []
    for m in master_names:
        d = edit_distance_le1(name, m)
        if d is None:
            continue
        if len(name) == len(m) and len(name) < 3:   # 两字名错字，太容易撞人
            continue
        cands.append(m)
    return sorted(cands)


def resolve_names(signin_names, master_names, fuzzy=True):
    """
    把签到表姓名对齐到总表姓名。

    返回 dict：
        alias      : {签到表写法: 总表写法} —— 容错匹配成功、唯一无歧义
        matched    : 直接对上的姓名
        unresolved : 完全对不上的姓名（无候选）
        ambiguous  : {姓名: [候选...]} —— 有多个候选，拒绝自动匹配
    """
    matched = signin_names & master_names
    rest = sorted(signin_names - master_names)
    alias, ambiguous, unresolved = {}, {}, []

    if not fuzzy:
        return {'alias': alias, 'matched': matched,
                'unresolved': rest, 'ambiguous': ambiguous}

    for n in rest:
        cands = fuzzy_match_name(n, master_names)
        if len(cands) == 1:
            alias[n] = cands[0]
        elif len(cands) > 1:
            ambiguous[n] = cands
        else:
            unresolved.append(n)

    return {'alias': alias, 'matched': matched,
            'unresolved': unresolved, 'ambiguous': ambiguous}


# ----------------------------------------------------------------------
# 写入总表
# ----------------------------------------------------------------------
def scan_date_cols(sheet):
    """扫描总表表头，返回 {列号: 日期键} 和姓名列列号。"""
    name_col = None
    date_cols = {}
    for col in range(1, sheet.max_column + 1):
        v = sheet.cell(row=1, column=col).value
        if v is None:
            continue
        s = str(v).strip()
        if s == '姓名' and name_col is None:
            name_col = col
            continue
        m = DATE_HEADER_RE.fullmatch(s)
        if m:
            y, mo, d = (int(x) for x in m.groups())
            date_cols[col] = f'{y}.{mo}.{d}'
    if name_col is None:
        name_col = 2
    return date_cols, name_col


def load_master(master_path):
    """打开总表并解析表头，返回 (wb, sheet, name_col, date_cols, master_names)。"""
    wb = openpyxl.load_workbook(master_path)
    sheet = wb['签到'] if '签到' in wb.sheetnames else wb[wb.sheetnames[0]]

    date_cols, name_col = scan_date_cols(sheet)
    if not date_cols:
        raise RuntimeError('总表表头中未找到日期列（形如 2025.9.12）')

    master_names = set()
    for row in range(2, sheet.max_row + 1):
        n = normalize_name(sheet.cell(row=row, column=name_col).value)
        if n:
            master_names.add(n)

    return wb, sheet, name_col, date_cols, master_names


def column_all_empty(sheet, col, name_col):
    """某一列在总表所有学生行上是否全空。"""
    for row in range(2, sheet.max_row + 1):
        if not normalize_name(sheet.cell(row=row, column=name_col).value):
            continue
        v = sheet.cell(row=row, column=col).value
        if v not in (None, ''):
            return False
    return True


def find_suspended_columns(sheet, name_col, date_cols):
    """找出已经整列标成「停课」的日期，重跑时继续按停课统计。"""
    out = []
    for col, dkey in date_cols.items():
        seen = False
        ok = True
        for row in range(2, sheet.max_row + 1):
            if not normalize_name(sheet.cell(row=row, column=name_col).value):
                continue
            seen = True
            v = sheet.cell(row=row, column=col).value
            s = '' if v is None else str(v).strip()
            if s != SUSPENDED:
                ok = False
                break
        if seen and ok:
            out.append(dkey)
    return out


def ensure_date_columns(sheet, name_col, date_cols, needed, today=None):
    """
    签到表里有、总表表头没有的日期：自动按时间顺序补一列。

    课因停课顺延后，后面的课会超出原表头，这里就不用再手工加列。
    太离谱的日期（早于最早列 30 天以上，或晚于今天 90 天以上）拒绝自动补，
    交给人看。返回 (新 date_cols, 新增日期, 被拒绝日期)。
    """
    today = today or date.today()
    existing = set(date_cols.values())
    if not existing:
        return date_cols, [], sorted(needed)
    lo = min(dkey_sort_key(d) for d in existing)
    hi = today + timedelta(days=90)
    hi_key = (hi.year, hi.month, hi.day)

    added, rejected = [], []
    for dkey in sorted(set(needed) - existing, key=dkey_sort_key):
        k = dkey_sort_key(dkey)
        if k < lo or k > hi_key:
            rejected.append(dkey)
            continue
        later = [c for c, d in date_cols.items() if dkey_sort_key(d) > k]
        pos = min(later) if later else max(date_cols) + 1
        sheet.insert_cols(pos)
        sheet.cell(row=1, column=pos).value = dkey
        date_cols = {(c + 1 if c >= pos else c): d for c, d in date_cols.items()}
        date_cols[pos] = dkey
        added.append(dkey)
    return date_cols, added, rejected


def detect_suspended_dates(sheet, name_col, date_cols, electronic_dkeys, busy_dkeys=()):
    """
    推断"停课"日期：夹在首、末两次电子签到之间，且整列没有任何记录的日期。

    只在这种"中间缺了一周"的情况下推断，首份签到表之前和最后一次之后的空白
    不猜（可能是没收集，也可能课还没上）。返回 (候选日期, 其中与台账冲突的日期)。
    """
    if len(electronic_dkeys) < 2:
        return [], []
    lo = min(dkey_sort_key(d) for d in electronic_dkeys)
    hi = max(dkey_sort_key(d) for d in electronic_dkeys)
    cands, conflicts = [], []
    for col, d in sorted(date_cols.items(), key=lambda x: dkey_sort_key(x[1])):
        k = dkey_sort_key(d)
        if d in electronic_dkeys or not (lo < k < hi):
            continue
        if not column_all_empty(sheet, col, name_col):
            continue
        cands.append(d)
        if d in busy_dkeys:
            conflicts.append(d)
    return cands, conflicts


# ----------------------------------------------------------------------
# 总表美化
# ----------------------------------------------------------------------
HEAD_FILL = PatternFill('solid', fgColor='2F5597')
ZEBRA_FILL = PatternFill('solid', fgColor='F4F7FB')
GRID_SIDE = Side(style='thin', color='D5DCE6')
GRID_BORDER = Border(left=GRID_SIDE, right=GRID_SIDE,
                     top=GRID_SIDE, bottom=GRID_SIDE)
HEAD_FONT = Font(name='Microsoft YaHei', size=11, bold=True, color='FFFFFF')
BODY_FONT = Font(name='Microsoft YaHei', size=11, bold=True, color='1D2939')
ID_FONT = Font(name='Microsoft YaHei', size=11, bold=True, color='344054')
CENTER = Alignment(horizontal='center', vertical='center')

VALUE_COLORS = {
    '已签到': '1A7F37',      # 绿
    '未签到': '667085',      # 灰
    SUSPENDED: '6941C6',     # 紫
    '请假': 'B54708', '事假': 'B54708', '病假': 'B54708',
    '公假': 'B54708', '迟到': 'B54708', '早退': 'B54708',
}


def style_master(sheet, name_col, date_cols, extra_cols=()):
    """统一总表的字体（加粗）、表头、斑马纹、边框、冻结窗格和筛选。"""
    if not date_cols:
        return
    all_cols = set(date_cols) | set(extra_cols)
    last_col = max(all_cols)
    last_row = sheet.max_row

    for col in range(1, last_col + 1):
        cell = sheet.cell(row=1, column=col)
        cell.font = HEAD_FONT
        cell.fill = HEAD_FILL
        cell.border = GRID_BORDER
        cell.alignment = CENTER

    for row in range(2, last_row + 1):
        zebra = (row % 2 == 0)
        for col in range(1, last_col + 1):
            cell = sheet.cell(row=row, column=col)
            cell.border = GRID_BORDER
            cell.alignment = CENTER
            cell.fill = ZEBRA_FILL if zebra else PatternFill(fill_type=None)
            if col in date_cols:
                v = '' if cell.value is None else str(cell.value).strip()
                color = VALUE_COLORS.get(v)
                if color is None and is_manual_value(v):
                    color = 'B54708'
                cell.font = Font(name='Microsoft YaHei', size=11, bold=True,
                                 color=color or '1D2939')
            else:
                cell.font = ID_FONT

    sheet.row_dimensions[1].height = 29
    for row in range(2, last_row + 1):
        sheet.row_dimensions[row].height = 22

    # 先清掉旧的列定义：openpyxl 会按样式把列分成多段，旧样式叠在一起会生成
    # 互相重叠的 <col>，Excel 打开时列宽/列位置容易错乱（看起来像被"吞掉"）
    for key in list(sheet.column_dimensions):
        del sheet.column_dimensions[key]
    sheet.column_dimensions['A'].width = 6.5
    sheet.column_dimensions[get_column_letter(name_col)].width = 20
    for col in date_cols:
        sheet.column_dimensions[get_column_letter(col)].width = 13.5
    for col in extra_cols:
        sheet.column_dimensions[get_column_letter(col)].width = 12

    sheet.freeze_panes = 'C2'
    sheet.auto_filter.ref = f'A1:{get_column_letter(last_col)}{last_row}'
    sheet.sheet_view.showGridLines = False

    # 打开文件时回到左上角：否则 Excel 会沿用上次的滚动位置（比如停在 D30），
    # 冻结窗格之外的前几列就被滚出视野，看起来像"ABC 列不见了"
    view = sheet.sheet_view
    view.topLeftCell = 'A1'
    try:
        view.selection = []
    except Exception:
        pass
    try:
        view.zoomScale = 100
        view.zoomScaleNormal = 100
    except Exception:
        pass


def write_summary(sheet, name_col, date_cols, cfg):
    """
    在最后一天后面写"汇总分"，返回汇总列号列表（未启用返回 []）。

    计分：按「汇总设置.csv」里每种状态的分数相加；
    停课不计分，空单元格也不计分（没记录的日期不冤枉人）。
    """
    if not cfg or not cfg.get('enabled') or not date_cols:
        return []
    last_date = max(date_cols)
    sum_col = None
    for c in range(1, sheet.max_column + 1):
        if str(sheet.cell(row=1, column=c).value or '').strip() == SUMMARY_HEADER:
            sum_col = c
            break
    if sum_col is None:
        sum_col = last_date + 1
        sheet.insert_cols(sum_col)
        sheet.cell(row=1, column=sum_col).value = SUMMARY_HEADER

    scores = cfg.get('scores') or {}
    other = cfg.get('other', 0)
    for row in range(2, sheet.max_row + 1):
        if not normalize_name(sheet.cell(row=row, column=name_col).value):
            continue
        total = 0.0
        for col, _dkey in date_cols.items():
            v = sheet.cell(row=row, column=col).value
            s = '' if v is None else str(v).strip()
            if not s or s == SUSPENDED:
                continue
            try:
                total += float(scores.get(s, other))
            except (TypeError, ValueError):
                pass
        cell = sheet.cell(row=row, column=sum_col)
        cell.value = round(total, 2)
        cell.number_format = '0.##'
    return [sum_col]


def sort_by_summary(sheet, name_col, sum_col):
    """按汇总分从高到低移动整行；同分保持原来的顺序；序号重新编号。"""
    if not sum_col:
        return
    last_row = sheet.max_row
    last_col = sheet.max_column
    rows = []
    for r in range(2, last_row + 1):
        vals = [sheet.cell(row=r, column=c).value for c in range(1, last_col + 1)]
        name = normalize_name(vals[name_col - 1] if name_col - 1 < len(vals) else None)
        try:
            key = float(vals[sum_col - 1])
        except (TypeError, ValueError):
            key = -1e9
        rows.append((0 if name else 1, -key, vals))
    rows.sort(key=lambda x: (x[0], x[1]))
    for i, (_empty, _key, vals) in enumerate(rows, start=2):
        for c, v in enumerate(vals, start=1):
            sheet.cell(row=i, column=c).value = v
    if str(sheet.cell(row=1, column=1).value or '').strip() == '序号':
        seq = 0
        for r in range(2, last_row + 1):
            if normalize_name(sheet.cell(row=r, column=name_col).value):
                seq += 1
                sheet.cell(row=r, column=1).value = seq


def summary_report(sheet, name_col):
    """汇总列的粗略统计，用于命令行/向导结束后的提示。"""
    col = None
    for c in range(1, sheet.max_column + 1):
        if str(sheet.cell(row=1, column=c).value or '').strip() == SUMMARY_HEADER:
            col = c
            break
    if not col:
        return None
    rows = []
    for r in range(2, sheet.max_row + 1):
        n = normalize_name(sheet.cell(row=r, column=name_col).value)
        if not n:
            continue
        try:
            rows.append((n, float(sheet.cell(row=r, column=col).value)))
        except (TypeError, ValueError):
            continue
    if not rows:
        return None
    top = max(rows, key=lambda x: x[1])
    low = min(rows, key=lambda x: x[1])
    avg = sum(v for _, v in rows) / len(rows)
    return len(rows), low[1], top[1], avg, top[0], low[0]


def fill_master(wb, sheet, name_col, date_cols, signin_map, out_path,
                keep=False, dry_run=False, partial_dates=(), specials=None,
                suspend_dates=(), summary_cfg=None):
    """
    把签到结果写进总表。

    partial_dates: 这些日期只把"已签到"写进去，其余人保持原样（用于没有电子
                   签到表、只做人工补签的日期，避免把整列刷成"未签到"）。
    specials     : {日期键: {姓名: 状态}}，如 {'2025.10.17': {'王小明': '病假'}}。
                   这是你在向导第 3 步主动标注的，优先级最高，直接写进总表。
    suspend_dates: 停课的日期，整列写"停课"，不再按签到名单填。
    """
    partial_dates = set(partial_dates)
    suspend_dates = set(suspend_dates)
    specials = specials or {}
    stats = defaultdict(lambda: {'yes': 0, 'no': 0, 'kept': 0,
                                 'special': 0, 'suspend': 0})
    changes = defaultdict(list)        # 日期键 -> [(姓名, 原值, 新值), ...]
    protected = defaultdict(list)      # 日期键 -> [(姓名, 原值)]  手工填的特殊标记
    applied = defaultdict(list)        # 日期键 -> [(姓名, 状态)]  本次写入的特殊状态

    for row in range(2, sheet.max_row + 1):
        raw = sheet.cell(row=row, column=name_col).value
        n = normalize_name(raw)
        if not n:
            continue

        for col, dkey in date_cols.items():
            if dkey not in signin_map and dkey not in suspend_dates \
                    and dkey not in specials:
                continue                      # 没有这天的任何数据，留空
            cell = sheet.cell(row=row, column=col)
            old = cell.value

            # —— 停课：整列统一写"停课"，请假等手工标记仍然保留
            if dkey in suspend_dates:
                if is_manual_value(old) and str(old).strip() != SUSPENDED:
                    stats[dkey]['kept'] += 1
                    protected[dkey].append((n, old))
                else:
                    if old not in (None, '') and str(old).strip() != SUSPENDED:
                        changes[dkey].append((n, old, SUSPENDED))
                    cell.value = SUSPENDED
                    stats[dkey]['suspend'] += 1
                continue

            sp = specials.get(dkey, {})
            # —— 你在向导第 3 步标的状态（请假/事假/病假…）：以你的选择为准
            if n in sp:
                cell.value = sp[n]
                stats[dkey]['special'] += 1
                applied[dkey].append((n, sp[n]))
                continue

            if dkey not in signin_map:
                continue

            # —— 防错（最重要）：你手工填的"非标准值"（请假/迟到…）一律原样保留，
            #    无论有没有加 --keep 都不许覆盖。
            if is_manual_value(old):
                stats[dkey]['kept'] += 1
                protected[dkey].append((n, old))
                continue

            if dkey in partial_dates and n not in signin_map[dkey]:
                continue                      # 人工补签日期：没点名的人不动

            if keep and old not in (None, ''):
                stats[dkey]['kept'] += 1
                continue

            new = '已签到' if n in signin_map[dkey] else '未签到'
            # —— 防错：记录"已有值被改写"的情况，尤其是 已签到 -> 未签到
            if old not in (None, '') and old != new:
                changes[dkey].append((n, old, new))

            cell.value = new
            stats[dkey]['yes' if new == '已签到' else 'no'] += 1

    summary_cols = []
    if summary_cfg and summary_cfg.get('enabled'):
        summary_cols = write_summary(sheet, name_col, date_cols, summary_cfg)
        if summary_cfg.get('sort') and summary_cols:
            sort_by_summary(sheet, name_col, summary_cols[0])

    if not dry_run:
        style_master(sheet, name_col, date_cols, summary_cols)
        if summary_cfg and summary_cfg.get('enabled') \
                and summary_cfg.get('sort') and summary_cols:
            col = get_column_letter(summary_cols[0])
            try:
                sheet.auto_filter.add_sort_condition(
                    f'{col}2:{col}{sheet.max_row}', descending=True)
            except Exception:
                pass
        try:
            wb.save(out_path)
        except PermissionError:
            sys.exit(f'无法写入 {out_path}：文件可能正在 Excel 中打开，'
                     f'请关闭后再运行。')
    return stats, changes, protected, applied


def preview_changes(sheet, name_col, date_cols, signin_map,
                    keep=False, partial_dates=(), specials=None):
    """只读地算出"哪些已有单元格会被改写"，不修改任何东西。"""
    partial_dates = set(partial_dates)
    specials = specials or {}
    changes = defaultdict(list)
    for row in range(2, sheet.max_row + 1):
        n = normalize_name(sheet.cell(row=row, column=name_col).value)
        if not n:
            continue
        for col, dkey in date_cols.items():
            if dkey not in signin_map:
                continue
            if n in specials.get(dkey, {}):     # 这一格将由特殊状态覆盖，是你主动的操作
                continue
            old = sheet.cell(row=row, column=col).value
            if is_manual_value(old):            # 手工填的特殊标记（请假…）不会被覆盖
                continue
            if dkey in partial_dates and n not in signin_map[dkey]:
                continue
            if keep and old not in (None, ''):
                continue
            new = '已签到' if n in signin_map[dkey] else '未签到'
            if old not in (None, '') and old != new:
                changes[dkey].append((n, old, new))
    return changes


def append_new_students(sheet, name_col, names):
    """把总表里还没有的人追加到末尾，返回 {姓名: 行号}。"""
    added = {}
    row = sheet.max_row
    # 跳过尾部空行
    while row > 1 and normalize_name(sheet.cell(row=row, column=name_col).value) == '':
        row -= 1
    seq = None
    for c in range(1, name_col):
        v = sheet.cell(row=row, column=c).value
        if isinstance(v, (int, float)):
            seq = int(v)
    for name in names:
        row += 1
        if seq is not None:
            seq += 1
            sheet.cell(row=row, column=1).value = seq
        sheet.cell(row=row, column=name_col).value = name
        added[name] = row
    return added


def backup_master(master_path):
    """把旧总表备份到 ./备份/ 目录，返回备份路径。"""
    folder = os.path.join(os.path.dirname(os.path.abspath(master_path)), BACKUP_DIR)
    os.makedirs(folder, exist_ok=True)
    base, ext = os.path.splitext(os.path.basename(master_path))
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    dst = os.path.join(folder, f'{base}_{stamp}{ext}')
    shutil.copy2(master_path, dst)
    return dst


def find_manual_marks(sheet, name_col, date_cols, signin_map):
    """
    找出总表里"已经手工标成已签到、但电子签到数据里没有"的人。

    这些多半是你自己补录的（实际到场但没扫码），重跑脚本时必须保留，
    否则会被当成"未签到"覆盖掉。
    """
    marks = defaultdict(list)
    for row in range(2, sheet.max_row + 1):
        n = normalize_name(sheet.cell(row=row, column=name_col).value)
        if not n:
            continue
        for col, dkey in date_cols.items():
            if dkey not in signin_map:
                continue
            if sheet.cell(row=row, column=col).value == '已签到' and n not in signin_map[dkey]:
                marks[dkey].append(n)
    return marks


def find_protected_cells(sheet, name_col, date_cols):
    """
    找出总表里手工填的"非标准值"（请假 / 迟到 / 事假 / 病假 / 公假 …）。

    脚本只会写"已签到 / 未签到"两个值，其余一律视为你手工标注的特殊状态，
    重跑时原样保留、绝不覆盖。
    """
    protected = defaultdict(list)
    for row in range(2, sheet.max_row + 1):
        n = normalize_name(sheet.cell(row=row, column=name_col).value)
        if not n:
            continue
        for col, dkey in date_cols.items():
            v = sheet.cell(row=row, column=col).value
            if is_manual_value(v) and str(v).strip() != SUSPENDED:
                protected[dkey].append((n, v))
    return protected


# ----------------------------------------------------------------------
# 特殊记录台账（人工补签 / 请假·事假·病假 …）
#
# 目的：把"人工补签"和"请假类"这两种非电子签到的记录，从"散落在总表格子里、
#       每次重跑靠猜"变成一份独立、可编辑、可累积的台账。
#   · 首次运行自动从总表生成（自动识别 补签 / 请假类）
#   · 之后每次运行自动套用，不受 --keep、不受缺签到表影响
#   · 向导里改完会回写台账；也可以直接编辑 CSV，或用命令行登记
# ----------------------------------------------------------------------
SPECIAL_FILE = '特殊记录.csv'

# 这些类型算"补签"（总表里写成 MAKEUP_CELL_VALUE）
MAKEUP_KINDS = ('补签', '人工补签', '补录', '补签（私信）')
# 补签在总表里显示成什么；想让它显示成"补签"改这里就行
MAKEUP_CELL_VALUE = '已签到'
# 下拉建议值（也可以填任意别的文字）
SUGGEST_KINDS = ('请假', '事假', '病假', '公假', '迟到', '早退')


def is_makeup_kind(kind):
    """判断一条记录是不是"补签"类型。"""
    k = str(kind or '').strip()
    return k in MAKEUP_KINDS or k.startswith('补签') or k.startswith('补录')


def kind_cell_value(kind):
    """把台账里的"类型"翻译成总表单元格里该写的值。"""
    k = str(kind or '').strip()
    return MAKEUP_CELL_VALUE if is_makeup_kind(k) else k


def parse_special_date(text, master_dkeys=()):
    """
    把台账里的日期写法统一成 '2025.10.17' 这种键。

    支持：2025.10.17 / 2025-10-17 / 2025/10/17 / 2025年10月17日 /
         20251017 / 10.17（年份按总表日期列推断）
    """
    if text is None:
        return None
    t = str(text).strip()
    if not t:
        return None
    t = (t.replace('/', '.').replace('-', '.').replace('年', '.')
          .replace('月', '.').replace('日', '').replace('号', ''))
    t = re.sub(r'\s+', '', t)
    t = re.sub(r'\.+', '.', t).strip('.')

    if t.isdigit() and len(t) == 8:
        y, m, d = int(t[:4]), int(t[4:6]), int(t[6:])
        return f'{y}.{m}.{d}'

    parts = [p for p in t.split('.') if p]
    try:
        if len(parts) == 3:
            y, m, d = (int(x) for x in parts)
            if y < 100:
                y += 2000
            return f'{y}.{m}.{d}'
        if len(parts) == 2:
            m, d = (int(x) for x in parts)
            suffix = f'.{m}.{d}'
            hits = sorted(k for k in master_dkeys if k.endswith(suffix))
            if hits:
                return hits[-1]
            # 总表里没有这一列：退化成今年的写法，后面会提示"总表无此列"
            return f'{datetime.now().year}.{m}.{d}'
    except (TypeError, ValueError):
        return None
    return None


def special_file_path(master_path):
    return os.path.join(os.path.dirname(os.path.abspath(master_path)), SPECIAL_FILE)


def load_special_records(path, master_dkeys=()):
    """读取台账 CSV，返回 [{'date','name','kind','note'}, ...]。"""
    recs = []
    if not os.path.exists(path):
        return recs
    with open(path, encoding='utf-8-sig', newline='') as f:
        for i, row in enumerate(csv.reader(f)):
            if not row or not any(str(x).strip() for x in row):
                continue
            cells = [str(x).strip() for x in row]
            if i == 0 and cells and cells[0] in ('日期', 'date', 'Date'):
                continue                      # 表头
            if len(cells) < 3:
                continue
            dkey = parse_special_date(cells[0], master_dkeys)
            name = normalize_name(cells[1])
            kind = cells[2]
            if not dkey or not name or not kind:
                continue
            recs.append({'date': dkey, 'name': name, 'kind': kind,
                         'note': cells[3] if len(cells) > 3 else ''})
    return recs


def save_special_records(path, recs):
    """把台账写回 CSV（UTF-8 带 BOM，Excel 双击打开不会乱码）。"""
    uniq = {}
    for r in recs:
        key = (r['date'], normalize_name(r['name']))
        if key not in uniq or (not uniq[key].get('note') and r.get('note')):
            uniq[key] = {'date': r['date'], 'name': normalize_name(r['name']),
                         'kind': str(r['kind']).strip(), 'note': r.get('note', '')}
    rows = sorted(uniq.values(), key=lambda r: (dkey_sort_key(r['date']), r['name']))
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow(['日期', '姓名', '类型', '备注'])
        for r in rows:
            w.writerow([r['date'], r['name'], r['kind'], r['note']])
    return rows


# ----------------------------------------------------------------------
# 自动汇总（最后一天后面加一列"汇总分"）
#
# 设置存在总表同目录的「汇总设置.csv」，可以直接用 Excel 改，也可以在
# 向导第 4 步点「汇总设置…」改。分数可以填小数或负数（负数就是倒扣）。
# 「停课」永远不计分；空单元格也不计分。
# ----------------------------------------------------------------------
SUMMARY_FILE = '汇总设置.csv'
SUMMARY_HEADER = '汇总分'
SUMMARY_STATUSES = ('已签到', '迟到', '早退', '请假', '事假', '病假', '公假', '未签到')
DEFAULT_SUMMARY = {
    'enabled': True,
    'sort': True,
    'scores': {'已签到': 1.0, '迟到': 0.5, '早退': 0.5, '请假': 1.0,
               '事假': 1.0, '病假': 1.0, '公假': 1.0, '未签到': 0.0},
    'other': 0.0,
}
YES_WORDS = ('是', '1', 'true', 'yes', 'y', '开', '启用')


def fmt_num(v):
    """1.0 -> '1'，1.5 -> '1.5'，方便写进 CSV 和界面。"""
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v)
    return str(int(f)) if f == int(f) else f'{f:g}'


def summary_file_path(master_path):
    return os.path.join(os.path.dirname(os.path.abspath(master_path)), SUMMARY_FILE)


def load_summary_settings(path):
    cfg = {'enabled': DEFAULT_SUMMARY['enabled'],
           'sort': DEFAULT_SUMMARY['sort'],
           'scores': dict(DEFAULT_SUMMARY['scores']),
           'other': DEFAULT_SUMMARY['other']}
    if not os.path.exists(path):
        return cfg
    try:
        with open(path, encoding='utf-8-sig', newline='') as f:
            for i, row in enumerate(csv.reader(f)):
                if not row:
                    continue
                cells = [str(x).strip() for x in row]
                if len(cells) < 2:
                    continue
                key, val = cells[0], cells[1]
                if i == 0 and key in ('项目', '设置', 'key', 'Key'):
                    continue
                if key in ('启用汇总', '自动汇总'):
                    cfg['enabled'] = val.lower() in YES_WORDS
                elif key in ('自动排序', '排序'):
                    cfg['sort'] = val.lower() in YES_WORDS
                elif key in ('其它状态', '其他状态', '其它'):
                    try:
                        cfg['other'] = float(val)
                    except ValueError:
                        pass
                elif key in cfg['scores']:
                    try:
                        cfg['scores'][key] = float(val)
                    except ValueError:
                        pass
    except OSError:
        pass
    return cfg


def save_summary_settings(path, cfg):
    rows = [('项目', '值'),
            ('启用汇总', '是' if cfg.get('enabled') else '否'),
            ('自动排序', '是' if cfg.get('sort') else '否')]
    for k in SUMMARY_STATUSES:
        rows.append((k, fmt_num(cfg['scores'].get(k, 0))))
    rows.append(('其它状态', fmt_num(cfg.get('other', 0))))
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        csv.writer(f).writerows(rows)


def generate_special_records(sheet, name_col, date_cols, signin_map):
    """
    从总表现有内容反推台账 —— 这就是"自动生成特殊记录"。

    · 非标准值（请假/事假/病假/迟到…）→ 记为对应类型
    · 有电子签到表的那天，"已签到"但电子签到里没有的人 → 记为"补签"

    只在"有电子签到表"的日期里找补签：没签到表的日子整列"已签到"多半是手工/历史
    数据，全记成补签会瞬间生成上千条垃圾记录。那些手工标记由
    find_manual_marks 在运行向导时直接带出来，不需要台账兜底。
    """
    recs, seen = [], set()
    for col, dkey in date_cols.items():
        has_data = dkey in signin_map
        for row in range(2, sheet.max_row + 1):
            n = normalize_name(sheet.cell(row=row, column=name_col).value)
            if not n:
                continue
            v = sheet.cell(row=row, column=col).value
            if v is None or str(v).strip() == '':
                continue
            s = str(v).strip()
            if s == SUSPENDED:            # 整列停课，不进请假台账
                continue
            if is_manual_value(s):
                kind = s
            elif s == '已签到' and has_data and n not in signin_map[dkey]:
                kind = '补签'
            else:
                continue
            if (dkey, n) in seen:
                continue
            seen.add((dkey, n))
            recs.append({'date': dkey, 'name': n, 'kind': kind,
                         'note': '首次自动生成'})
    return recs


def split_records(recs, master_names, fuzzy=True):
    """
    把台账拆成"补签"和"请假类"两堆，并把姓名对齐到总表。

    返回 (makeup, specials, unknown, conflicts)：
        makeup    : {日期: {姓名}}          补签（总表写"已签到"）
        specials  : {日期: {姓名: 类型}}     请假/事假/病假…
        unknown   : 总表里对不上、被跳过的记录
        conflicts : 同一天同一个人既补签又请假（以请假为准）
    """
    makeup = defaultdict(set)
    specials = defaultdict(dict)
    unknown, conflicts = [], []
    for r in recs:
        nm = normalize_name(r['name'])
        if not nm:
            continue
        target = nm
        if nm not in master_names:
            cands = fuzzy_match_name(nm, master_names) if fuzzy else []
            if len(cands) == 1:
                target = cands[0]
            else:
                unknown.append(r)
                continue
        if is_makeup_kind(r['kind']):
            if target in specials.get(r['date'], {}):
                conflicts.append((r['date'], target, specials[r['date']][target]))
                continue
            makeup[r['date']].add(target)
        else:
            if target in makeup.get(r['date'], ()):
                makeup[r['date']].discard(target)
                conflicts.append((r['date'], target, r['kind']))
            specials[r['date']][target] = str(r['kind']).strip()
    return makeup, specials, unknown, conflicts


def merge_ledger_after_gui(ledger, touched, pending, specials):
    """
    向导确认完之后回写台账。

    本次处理过的日期（touched）以界面上的清单为准 —— 你在第 2/3 页删掉的记录
    会被移除；其它日期原样保留。
    """
    new_led = [r for r in ledger if r['date'] not in touched]
    for dkey, nm, _src in pending:
        new_led.append({'date': dkey, 'name': nm, 'kind': '补签', 'note': ''})
    for dkey, nm, st in specials:
        new_led.append({'date': dkey, 'name': nm, 'kind': st, 'note': ''})
    return new_led


def print_special_report(ledger, makeup, specials, unknown, conflicts,
                         signin_map, title='特殊记录台账'):
    """打印台账概览（每次运行都会显示，方便核对）。"""
    print(f'\n{"-" * 62}')
    print(title)
    print('-' * 62)
    if not ledger:
        print('  台账为空。')
        return
    n_mk = sum(len(v) for v in makeup.values())
    n_sp = sum(len(v) for v in specials.values())
    print(f'  共 {len(ledger)} 条记录：补签 {n_mk} 条，请假类 {n_sp} 条')

    # 补签：如果这人其实电子签到过，就不需要补签了
    redundant = defaultdict(list)
    for dkey in sorted(makeup, key=dkey_sort_key):
        if dkey in signin_map:
            for nm in sorted(makeup[dkey] & set(signin_map[dkey])):
                redundant[dkey].append(nm)
        names = sorted(makeup[dkey] - set(signin_map.get(dkey, ())))
        if names:
            print(f'    {dkey}  补签 {len(names)} 人：{"、".join(names)}')
    if redundant:
        print('    （以下已电子签到，补签记录可删：'
              + '；'.join(f'{d} {"、".join(ns)}' for d, ns in redundant.items()) + '）')

    for dkey in sorted(specials, key=dkey_sort_key):
        items = [f'{nm}={k}' for nm, k in sorted(specials[dkey].items())]
        print(f'    {dkey}  请假类 {len(items)} 人：{"、".join(items)}')

    # 请假类：如果这人当天其实电子签到过，多半是台账登记错了
    odd = defaultdict(list)
    for dkey, mp in specials.items():
        for nm in mp:
            if nm in signin_map.get(dkey, ()):
                odd[dkey].append(nm)
    if odd:
        print('    [注意] 以下标了请假，但当天的电子签到名单里也有他们，'
              '确认一下是不是登记错了：')
        for dkey in sorted(odd, key=dkey_sort_key):
            print(f'        {dkey}  {"、".join(sorted(odd[dkey]))}')

    if conflicts:
        print('    [冲突] 同一天同一人既补签又请假，已按请假处理：')
        for dkey, nm, kind in conflicts:
            print(f'        {dkey}  {nm} → {kind}')

    if unknown:
        print(f'    [未匹配] 台账里有 {len(unknown)} 条在总表中找不到对应姓名，已跳过：')
        for r in unknown:
            print(f'        {r["date"]}  {r["name"]}  {r["kind"]}')


# ----------------------------------------------------------------------
# 图形界面向导
# ----------------------------------------------------------------------
FONT = ('Microsoft YaHei UI', 10)
FONT_B = ('Microsoft YaHei UI', 10, 'bold')
FONT_H = ('Microsoft YaHei UI', 13, 'bold')
FONT_S = ('Microsoft YaHei UI', 9)
SKIP = '跳过（不计入）'

# 向导里"特殊状态"下拉的常用值（可以直接选，也可以自己输入）
COMMON_STATUSES = ('请假', '事假', '病假', '公假', '迟到', '早退')


def _load_tk():
    try:
        import tkinter as tk
        from tkinter import ttk, messagebox
        return tk, ttk, messagebox
    except Exception:
        return None


class SigninWizard:
    """四步向导：① 确认存疑姓名  ② 人工补签  ③ 标注请假/事假  ④ 缺表日期停课"""

    def __init__(self, tk, ttk, messagebox, state):
        self.tk, self.ttk, self.mb = tk, ttk, messagebox
        self.st = state
        self.cancelled = False
        self.page = 0
        self.decisions = {}                  # 日期 -> {签到表写法: 总表写法 or None}
        self.makeup = defaultdict(set)       # 日期 -> {姓名}
        self.new_students = []               # 需要新增到总表的人
        self.partial_dates = set()           # 只标已签到、其余留空的日期
        self.pending = []                    # 补签清单 [(日期, 姓名, 来源)]
        self.src_of = {}                     # (日期, 姓名) -> '台账' / '总表' / '新增'
        self.specials = []                   # 特殊状态清单 [(日期, 姓名, 状态)]
        self.special_of = {}                 # (日期, 姓名) -> 状态
        self.suspend_items = []              # [(日期, BooleanVar)] 停课勾选
        self.summary_cfg = copy.deepcopy(state.get('summary') or DEFAULT_SUMMARY)
        self.summary_path = state.get('summary_path')

        self.rows = self._collect_rows()

        # 台账 / 总表里已有的补签记录预填进第 2 页，避免每次重新点
        src_map = state.get('existing_src') or {}
        for dkey in sorted(state.get('existing_marks', {}), key=dkey_sort_key):
            for nm in sorted(state['existing_marks'][dkey]):
                src = src_map.get((dkey, nm), '台账')
                self.pending.append((dkey, nm, src))
                self.src_of[(dkey, nm)] = src

        # 台账里的请假类记录预填进第 3 页
        for dkey in sorted(state.get('protected', {}), key=dkey_sort_key):
            for nm, val in state['protected'][dkey]:
                self.specials.append((dkey, nm, str(val)))
                self.special_of[(dkey, nm)] = str(val)

        self.root = tk.Tk()
        self.root.title('签到总表填写助手')
        self.root.geometry('1000x680')
        self.root.minsize(860, 580)
        self.root.protocol('WM_DELETE_WINDOW', self._on_close)
        self._setup_style()

        self._build_header()
        self._build_banner()
        # 先把底部按钮条占住，窗口再矮也不会把"下一步"挤到屏幕外
        self._build_footer()
        self.body = ttk.Frame(self.root)
        self.body.pack(fill='both', expand=True)
        self.page1 = ttk.Frame(self.body)
        self.page2 = ttk.Frame(self.body)
        self.page3 = ttk.Frame(self.body)
        self.page4 = ttk.Frame(self.body)
        self._build_page1()
        self._build_page2()
        self._build_page3()
        self._build_page4()
        self._goto(0)
        self._center()

    # ------------------------------------------------------------------
    def _setup_style(self):
        """统一 ttk 主题与配色，避免默认控件灰扑扑、按钮太小。"""
        tk, ttk = self.tk, self.ttk
        self.root.configure(bg='#ffffff')
        style = ttk.Style(self.root)
        try:
            style.theme_use('clam')
        except tk.TclError:
            pass
        style.configure('.', background='#ffffff', foreground='#1d2939',
                        font=('Microsoft YaHei UI', 10))
        for name in ('TFrame', 'TLabel', 'TCheckbutton', 'TLabelframe',
                     'TRadiobutton'):
            style.configure(name, background='#ffffff')
        style.configure('TLabelframe.Label', foreground='#344054', font=FONT_B)
        style.configure('Accent.TButton', background='#1f6feb',
                        foreground='white', font=FONT_B, padding=(18, 8),
                        borderwidth=0, focusthickness=0)
        style.map('Accent.TButton',
                  background=[('disabled', '#d0d5dd'), ('active', '#1557b0')],
                  foreground=[('disabled', '#475467')])
        style.configure('Ghost.TButton', background='#f2f4f7',
                        foreground='#344054', font=FONT, padding=(10, 6),
                        borderwidth=0)
        style.map('Ghost.TButton', background=[('active', '#e4e7ec')])
        style.configure('Treeview', rowheight=28, font=FONT,
                        background='white', fieldbackground='white',
                        borderwidth=0)
        try:                    # 行高必须跟着字体走，否则高 DPI 下字会被上下切掉
            import tkinter.font as tkfont
            line_px = tkfont.Font(root=self.root, font=FONT).metrics('linespace')
            style.configure('Treeview', rowheight=max(28, line_px + 12))
        except Exception:
            pass
        style.configure('Treeview.Heading', font=FONT_B, background='#f2f4f7',
                        foreground='#344054', relief='flat', padding=(4, 6))
        style.configure('TEntry', padding=(5, 4), font=FONT)
        style.configure('TCombobox', padding=(6, 6), font=FONT)
        style.map('TCombobox', fieldbackground=[('readonly', '#f8fafc')])

    # ------------------------------------------------------------------
    def _collect_rows(self):
        """整理待确认列表：自动容错判定 + 有歧义 + 完全对不上。"""
        rows = []
        for dkey in sorted(self.st.get('auto_alias', {}), key=dkey_sort_key):
            for name, dst in sorted(self.st['auto_alias'][dkey].items()):
                rows.append({'dkey': dkey, 'name': name, 'cands': [dst],
                             'why': '已自动判定', 'auto': dst})
        for dkey in sorted(self.st['ambiguous'], key=dkey_sort_key):
            for name, cands in sorted(self.st['ambiguous'][dkey].items()):
                rows.append({'dkey': dkey, 'name': name, 'cands': list(cands),
                             'why': '有多个可能', 'auto': ''})
        for dkey in sorted(self.st['unresolved'], key=dkey_sort_key):
            for name in self.st['unresolved'][dkey]:
                rows.append({'dkey': dkey, 'name': name, 'cands': [],
                             'why': '总表里找不到', 'auto': ''})
        return rows

    # ------------------------------------------------------------------
    def _build_header(self):
        tk, ttk = self.tk, self.ttk
        head = tk.Frame(self.root, bg='#1f6feb')
        head.pack(fill='x')

        left = tk.Frame(head, bg='#1f6feb')
        left.pack(side='left', padx=20, pady=10)
        tk.Label(left, text='签到总表填写助手', font=('Microsoft YaHei UI', 15, 'bold'),
                 bg='#1f6feb', fg='white').pack(anchor='w')
        tk.Label(left, text=f'总表 {self.st["master_rows"]} 人 · '
                            f'本次填 {len(self.st["signin_map"])} 个日期',
                 font=FONT_S, bg='#1f6feb', fg='#cfe0ff').pack(anchor='w')

        self.steps = tk.Label(head, text='', font=FONT_B, bg='white',
                              fg='#1f6feb', padx=12, pady=4)
        self.steps.pack(side='right', padx=20, pady=18)

    def _build_banner(self):
        """顶部提示：台账里登记的请假类记录（请假/病假…）。"""
        tk = self.tk
        prot = self.st.get('protected') or {}
        if not prot:
            return
        n = sum(len(v) for v in prot.values())
        groups = sorted(prot.items(), key=lambda x: dkey_sort_key(x[0]))
        detail = '；'.join(
            f'{d}: {"、".join(f"{nm}={val}" for nm, val in items[:4])}'
            + ('…' if len(items) > 4 else '')
            for d, items in groups[:3])
        if len(groups) > 3:
            detail += f' …（共 {len(groups)} 天）'
        bar = tk.Frame(self.root, bg='#fff8c5')
        bar.pack(fill='x')
        lbl = tk.Label(
            bar,
            text=f'⚠ 台账里登记了 {n} 条请假类记录（请假/病假…），会原样写进总表：{detail}',
            font=FONT_S, bg='#fff8c5', fg='#7d4e00', anchor='w', justify='left')
        lbl.pack(fill='x', padx=10, pady=4)
        bar.bind('<Configure>',
                 lambda e: lbl.config(wraplength=max(240, e.width - 24)))

    # ------------------------------------------------------------------
    # 第 1 步：确认存疑姓名
    # ------------------------------------------------------------------
    def _build_page1(self):
        tk, ttk = self.tk, self.ttk
        f = self.page1
        ttk.Label(f, text='第 1 步 · 确认存疑的姓名', font=FONT_H).pack(anchor='w', padx=18, pady=(14, 2))

        if not self.rows:
            ttk.Label(f, text='本次没有存疑的姓名，全部姓名都已和总表完全一致。',
                      foreground='#1a7f37').pack(anchor='w', padx=18, pady=8)
            self.next1_enabled = True
            return

        n_auto = sum(1 for r in self.rows if r['auto'])
        ttk.Label(f, text='下面这些姓名和总表对不上。带「已自动判定」的我已经猜好了（可直接下一步），'
                          '其余的需要你点一下确认；\n选「' + SKIP + '」表示不计入本次签到。',
                  foreground='#57606a', font=FONT_S, justify='left').pack(anchor='w', padx=18)

        bar = ttk.Frame(f)
        bar.pack(fill='x', padx=18, pady=(8, 4))
        ttk.Button(bar, text='全部设为跳过', command=self._skip_all).pack(side='left')
        if n_auto:
            ttk.Label(bar, text=f'（其中 {n_auto} 条是自动容错判定）', font=FONT_S,
                      foreground='#8c959f').pack(side='left', padx=10)
        self.p1_status = ttk.Label(bar, text='', font=FONT_S, foreground='#57606a')
        self.p1_status.pack(side='left', padx=12)

        # 可滚动的列表
        wrap = ttk.Frame(f)
        wrap.pack(fill='both', expand=True, padx=18, pady=(0, 8))
        self.canvas = tk.Canvas(wrap, highlightthickness=0, bg='white')
        sb = ttk.Scrollbar(wrap, orient='vertical', command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        self.canvas.pack(side='left', fill='both', expand=True)
        inner = ttk.Frame(self.canvas, style='Card.TFrame')
        self.canvas.create_window((0, 0), window=inner, anchor='nw')
        inner.bind('<Configure>',
                   lambda e: self.canvas.configure(scrollregion=self.canvas.bbox('all')))
        self.canvas.bind('<MouseWheel>',
                         lambda e: self.canvas.yview_scroll(int(-e.delta / 120), 'units'))
        self.p1_inner = inner

        for i, r in enumerate(self.rows):
            self._build_row(inner, i, r)

        self.next1_enabled = False
        self._refresh_p1_status()

    def _build_row(self, parent, idx, r):
        tk, ttk = self.tk, self.ttk
        bg = '#f6f8fa' if idx % 2 == 0 else 'white'
        rowf = tk.Frame(parent, bg=bg)
        rowf.pack(fill='x')

        tk.Label(rowf, text=r['dkey'], font=FONT_S, bg=bg, fg='#57606a', width=11,
                 anchor='w').pack(side='left', padx=(6, 0), pady=4)
        tk.Label(rowf, text=r['name'], font=FONT_B, bg=bg, width=10,
                 anchor='w').pack(side='left')
        tk.Label(rowf, text=f"({r['why']})", font=FONT_S, bg=bg,
                 fg='#1a7f37' if r['auto'] else '#8c959f',
                 width=11, anchor='w').pack(side='left')

        var = tk.StringVar(value=r.get('auto', ''))
        r['var'] = var
        for c in r['cands']:
            tk.Radiobutton(rowf, text=c, variable=var, value=c, bg=bg,
                           font=FONT, activebackground=bg,
                           command=self._refresh_p1_status).pack(side='left', padx=3)
        tk.Radiobutton(rowf, text=SKIP, variable=var, value=SKIP, bg=bg,
                       font=FONT, activebackground=bg, fg='#8c959f',
                       command=self._refresh_p1_status).pack(side='left', padx=3)
        ttk.Button(rowf, text='其它…', width=7,
                   command=lambda rr=r: self._pick_other(rr)).pack(side='left', padx=4)

    def _skip_all(self):
        for r in self.rows:
            r['var'].set(SKIP)
        self._refresh_p1_status()

    def _pick_other(self, r):
        name = self._pick_master_name(f'为「{r["name"]}」选择总表里的人')
        if name:
            r['var'].set(name)
            self._refresh_p1_status()

    def _dlg_geometry(self, w, h, off_y=120):
        """弹窗尺寸按系统缩放走，高 DPI 下不会挤成一团。"""
        try:
            s = min(max(self.root.winfo_fpixels('1i') / 96.0, 1.0), 2.0)
        except Exception:
            s = 1.0
        return f'{int(w * s)}x{int(h * s)}+{max(0, (self.root.winfo_screenwidth() - int(w * s)) // 2)}+{off_y}'

    def _pick_master_name(self, title):
        """弹出一个可搜索的总表姓名选择框。"""
        tk, ttk = self.tk, self.ttk
        win = tk.Toplevel(self.root)
        win.title(title)
        win.geometry(self._dlg_geometry(360, 460))
        win.transient(self.root)
        win.grab_set()

        result = {'name': None}
        ttk.Label(win, text='输入几个字筛选，双击选中：', font=FONT_S).pack(anchor='w', padx=10, pady=(10, 4))
        ent = ttk.Entry(win, font=FONT)
        ent.pack(fill='x', padx=10)
        lb = tk.Listbox(win, font=FONT, activestyle='none')
        lb.pack(fill='both', expand=True, padx=10, pady=8)
        all_names = sorted(self.st['master_names'])

        def refill(*_):
            kw = ent.get().strip()
            lb.delete(0, 'end')
            for n in all_names:
                if not kw or kw in n:
                    lb.insert('end', n)

        def choose(_=None):
            sel = lb.curselection()
            if sel:
                result['name'] = lb.get(sel[0])
                win.destroy()

        ent.bind('<KeyRelease>', refill)
        lb.bind('<Double-Button-1>', choose)
        ttk.Button(win, text='确定', command=choose).pack(pady=(0, 10))
        refill()
        ent.focus_set()
        self.root.wait_window(win)
        return result['name']

    def _refresh_p1_status(self):
        if not self.rows:
            return
        todo = [r for r in self.rows if not r['var'].get()]
        n = len(todo)
        if n:
            self.p1_status.config(
                text=f'还有 {n} 个没确认（直接点「下一步」会提醒）',
                foreground='#9a6700')
        else:
            self.p1_status.config(text='已全部确认 ✓', foreground='#1a7f37')
        self._refresh_nav()

    # ------------------------------------------------------------------
    # 第 2 步：人工补签
    # ------------------------------------------------------------------
    def _build_page2(self):
        tk, ttk = self.tk, self.ttk
        f = self.page2
        ttk.Label(f, text='第 2 步 · 人工补签', font=FONT_H).pack(anchor='w', padx=18, pady=(14, 2))
        ttk.Label(f, text='把"实际到场、但没走电子签到"的人补录进来（比如私信过你的）。'
                          '左边选人，右边确认清单，然后点下面的「确认完成，写入总表」。',
                  foreground='#57606a', font=FONT_S).pack(anchor='w', padx=18)

        cols = ttk.Frame(f)
        cols.pack(fill='both', expand=True, padx=18, pady=(10, 6))

        # 左：选日期 + 搜人
        left = ttk.LabelFrame(cols, text=' 选择补签的人 ', padding=8)
        left.pack(side='left', fill='both', expand=True)
        r0 = ttk.Frame(left)
        r0.pack(fill='x')
        ttk.Label(r0, text='补签日期：', font=FONT).pack(side='left')
        self.date_var = tk.StringVar(value=self.st['default_dkey'])
        self.date_box = ttk.Combobox(r0, textvariable=self.date_var, state='readonly',
                                     values=sorted(self.st['master_dkeys'], key=dkey_sort_key),
                                     width=14, font=FONT)
        self.date_box.pack(side='left')
        ttk.Label(left, text='搜姓名（可只输入一个字）：', font=FONT_S).pack(anchor='w', pady=(8, 2))
        self.search_var = tk.StringVar()
        ent = ttk.Entry(left, textvariable=self.search_var, font=FONT)
        ent.pack(fill='x')

        # 固定高度的按钮条先占住底部，再让名单列表占剩余空间；
        # 否则窗口偏矮时，最后 pack 的按钮会被挤掉一半
        btns = ttk.Frame(left)
        btns.pack(side='bottom', fill='x', pady=(6, 0))
        ttk.Button(btns, text='加入补签 →', command=self._add_pending).pack(side='left')
        ttk.Label(btns, text='（双击姓名也可加入）', font=FONT_S,
                  foreground='#8c959f').pack(side='left', padx=8)

        self.name_lb = tk.Listbox(left, font=FONT, activestyle='none', height=8)
        self.name_lb.pack(fill='both', expand=True, pady=(6, 0))
        self.search_var.trace_add('write', lambda *_: self._refill_names())
        self.name_lb.bind('<Double-Button-1>', lambda e: self._add_pending())
        self._refill_names()

        # 右：待补签清单
        right = ttk.LabelFrame(cols, text=' 本次将补录 ', padding=8)
        right.pack(side='left', fill='both', expand=True, padx=(12, 0))
        self.tree = ttk.Treeview(right, columns=('d', 'n', 's'), show='headings', height=10)
        self.tree.heading('d', text='日期')
        self.tree.heading('n', text='姓名')
        self.tree.heading('s', text='来源')
        self.tree.column('d', width=110, anchor='center')
        self.tree.column('n', width=110, anchor='center')
        self.tree.column('s', width=80, anchor='center')
        b2 = ttk.Frame(right)
        b2.pack(side='bottom', fill='x', pady=(6, 0))
        ttk.Button(b2, text='删除选中', command=self._del_pending).pack(side='left')
        ttk.Button(b2, text='清空', command=self._clear_pending).pack(side='left', padx=6)
        self.p2_hint = ttk.Label(right, text='', font=FONT_S, foreground='#57606a',
                                 wraplength=600, justify='left')
        self.p2_hint.pack(side='bottom', anchor='w', pady=(6, 0))
        self.tree.pack(fill='both', expand=True)

        # 把预填的手工标记显示出来
        for dkey, name, src in self.pending:
            self.tree.insert('', 'end', values=(dkey, name, src))
        self._refresh_p2_hint()

    def _refill_names(self):
        kw = self.search_var.get().strip()
        self.name_lb.delete(0, 'end')
        for n in sorted(self.st['master_names']):
            if not kw or kw in n:
                self.name_lb.insert('end', n)

    def _add_pending(self):
        kw = self.search_var.get().strip()
        sel = self.name_lb.curselection()
        name = self.name_lb.get(sel[0]) if sel else kw
        if not name:
            return
        dkey = self.date_var.get()
        if not dkey:
            return

        name = self._resolve_name(name)
        if not name:
            return
        self._refill_names()

        if (dkey, name) in self.src_of:
            self.mb.showinfo('已存在', f'{dkey} 的补签清单里已经有「{name}」了。')
            return
        if (dkey, name) in self.special_of:
            if not self.mb.askyesno('提醒', f'「{name}」已经在第 3 步被标注为'
                                            f'「{self.special_of[(dkey, name)]}」了。\n\n'
                                            f'改成补签为"已签到"吗？（会从标注清单移除）'):
                return
            for item in list(self.specials):
                if (item[0], item[1]) == (dkey, name):
                    self.specials.remove(item)
            self.special_of.pop((dkey, name), None)
            for iid in self.tree3.get_children():
                if tuple(self.tree3.item(iid, 'values')[:2]) == (dkey, name):
                    self.tree3.delete(iid)
            self._refresh_p3_hint()
        self.pending.append((dkey, name, '新增'))
        self.src_of[(dkey, name)] = '新增'
        self.tree.insert('', 'end', values=(dkey, name, '新增'))
        self.search_var.set('')
        self._refresh_p2_hint()

    def _del_pending(self):
        for iid in self.tree.selection():
            vals = self.tree.item(iid, 'values')
            key = (vals[0], vals[1])
            for item in list(self.pending):
                if (item[0], item[1]) == key:
                    self.pending.remove(item)
            self.src_of.pop(key, None)
            self.tree.delete(iid)
        self._refresh_p2_hint()

    def _clear_pending(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        self.pending.clear()
        self.src_of.clear()
        self._refresh_p2_hint()

    def _refresh_p2_hint(self):
        if self.pending:
            n_manual = sum(1 for *_, s in self.pending if s in ('台账', '总表'))
            extra = f'（其中 {n_manual} 条是之前记录/手工标记，已自动保留）' if n_manual else ''
            self.p2_hint.config(text='共补录 %d 条%s' % (len(self.pending), extra),
                                foreground='#1a7f37')
        else:
            self.p2_hint.config(text='还没有补录任何人（没有就点「确认完成」直接结束）',
                                foreground='#57606a')

    # ------------------------------------------------------------------
    # 第 3 步：标注请假 / 事假 / 病假 等特殊状态
    # ------------------------------------------------------------------
    def _build_page3(self):
        tk, ttk = self.tk, self.ttk
        f = self.page3
        ttk.Label(f, text='第 3 步 · 标注请假 / 事假 / 病假 等', font=FONT_H).pack(
            anchor='w', padx=18, pady=(14, 2))
        ttk.Label(f, text='没来但请了假的，在这里标一下（请假 / 事假 / 病假 / 公假 / 迟到 / 早退，'
                          '也可以自己输入）。\n标好后这些人就不会被当成"未签到"，重跑脚本也会原样保留。',
                  foreground='#57606a', font=FONT_S, justify='left').pack(anchor='w', padx=18)

        cols = ttk.Frame(f)
        cols.pack(fill='both', expand=True, padx=18, pady=(10, 6))

        # 左：选日期 + 选状态 + 搜人
        left = ttk.LabelFrame(cols, text=' 选择要标注的人 ', padding=8)
        left.pack(side='left', fill='both', expand=True)
        r0 = ttk.Frame(left)
        r0.pack(fill='x')
        ttk.Label(r0, text='日期：', font=FONT).pack(side='left')
        self.date3_var = tk.StringVar(value=self.st['default_dkey'])
        self.date3_box = ttk.Combobox(r0, textvariable=self.date3_var, state='readonly',
                                      values=sorted(self.st['master_dkeys'], key=dkey_sort_key),
                                      width=13, font=FONT)
        self.date3_box.pack(side='left', padx=(0, 10))
        ttk.Label(r0, text='状态：', font=FONT).pack(side='left')
        self.status_var = tk.StringVar(value=COMMON_STATUSES[0])
        self.status_box = ttk.Combobox(r0, textvariable=self.status_var,
                                       values=list(COMMON_STATUSES), width=10, font=FONT)
        self.status_box.pack(side='left')
        ttk.Label(left, text='搜姓名（可只输入一个字）：', font=FONT_S).pack(anchor='w', pady=(8, 2))
        self.search3_var = tk.StringVar()
        ent3 = ttk.Entry(left, textvariable=self.search3_var, font=FONT)
        ent3.pack(fill='x')

        btns = ttk.Frame(left)
        btns.pack(side='bottom', fill='x', pady=(6, 0))
        ttk.Button(btns, text='加入标注 →', command=self._add_special).pack(side='left')
        ttk.Label(btns, text='（双击姓名也可加入）', font=FONT_S,
                  foreground='#8c959f').pack(side='left', padx=8)

        self.name3_lb = tk.Listbox(left, font=FONT, activestyle='none', height=8)
        self.name3_lb.pack(fill='both', expand=True, pady=(6, 0))
        self.search3_var.trace_add('write', lambda *_: self._refill_names3())
        self.name3_lb.bind('<Double-Button-1>', lambda e: self._add_special())
        self._refill_names3()

        # 右：待标注清单
        right = ttk.LabelFrame(cols, text=' 本次将标注 ', padding=8)
        right.pack(side='left', fill='both', expand=True, padx=(12, 0))
        self.tree3 = ttk.Treeview(right, columns=('d', 'n', 's'), show='headings', height=10)
        self.tree3.heading('d', text='日期')
        self.tree3.heading('n', text='姓名')
        self.tree3.heading('s', text='状态')
        self.tree3.column('d', width=110, anchor='center')
        self.tree3.column('n', width=110, anchor='center')
        self.tree3.column('s', width=80, anchor='center')
        b3 = ttk.Frame(right)
        b3.pack(side='bottom', fill='x', pady=(6, 0))
        ttk.Button(b3, text='删除选中', command=self._del_special).pack(side='left')
        ttk.Button(b3, text='清空', command=self._clear_special).pack(side='left', padx=6)
        ttk.Label(b3, text='（双击某行可改状态）', font=FONT_S,
                  foreground='#8c959f').pack(side='left', padx=8)
        self.tree3.bind('<Double-Button-1>', lambda e: self._edit_special())
        self.p3_hint = ttk.Label(right, text='', font=FONT_S, foreground='#57606a',
                                 wraplength=600, justify='left')
        self.p3_hint.pack(side='bottom', anchor='w', pady=(6, 0))
        self.tree3.pack(fill='both', expand=True)
        for dkey, name, status in self.specials:
            self.tree3.insert('', 'end', values=(dkey, name, status))
        self._refresh_p3_hint()

    def _refill_names3(self):
        kw = self.search3_var.get().strip()
        self.name3_lb.delete(0, 'end')
        for n in sorted(self.st['master_names']):
            if not kw or kw in n:
                self.name3_lb.insert('end', n)

    def _resolve_name(self, name):
        """把输入/选中的名字对齐到总表；返回最终姓名，取消返回 None。"""
        if not name:
            return None
        if name in self.st['master_names']:
            return name
        cands = fuzzy_match_name(name, self.st['master_names'])
        if len(cands) == 1:
            if self.mb.askyesno('确认姓名', f'总表里没有「{name}」。\n\n'
                                            f'最接近的是「{cands[0]}」，是这个人吗？'):
                return cands[0]
            return None
        if not self.mb.askyesno(
                '新增同学',
                f'总表里没有「{name}」，也找不到相近的姓名。\n\n'
                f'要把他/她作为新同学追加到总表末尾吗？'):
            return None
        if name not in self.new_students:
            self.new_students.append(name)
            self.st['master_names'].add(name)
        return name

    def _add_special(self):
        kw = self.search3_var.get().strip()
        sel = self.name3_lb.curselection()
        name = self.name3_lb.get(sel[0]) if sel else kw
        dkey = self.date3_var.get()
        status = self.status_var.get().strip()
        if not name or not dkey:
            return
        if not status:
            self.mb.showwarning('没有状态', '请先选或输入一个状态（如 请假 / 病假）。')
            return

        name = self._resolve_name(name)
        if not name:
            return
        self._refill_names3()

        if (dkey, name) in self.special_of:
            self.mb.showinfo('已存在', f'{dkey} 的标注清单里已经有「{name}」了。')
            return
        # 已经在补签清单里的话，提示一下（同一格不能既是补签又是请假）
        if (dkey, name) in self.src_of:
            if not self.mb.askyesno('提醒', f'「{name}」已经在第 2 步的补签清单里了。\n\n'
                                            f'改成标注为「{status}」吗？（会从补签清单移除）'):
                return
            for item in list(self.pending):
                if (item[0], item[1]) == (dkey, name):
                    self.pending.remove(item)
            self.src_of.pop((dkey, name), None)
            for iid in self.tree.get_children():
                if tuple(self.tree.item(iid, 'values')[:2]) == (dkey, name):
                    self.tree.delete(iid)
            self._refresh_p2_hint()

        self.specials.append((dkey, name, status))
        self.special_of[(dkey, name)] = status
        self.tree3.insert('', 'end', values=(dkey, name, status))
        self.search3_var.set('')
        self._refresh_p3_hint()

    def _del_special(self):
        for iid in self.tree3.selection():
            vals = self.tree3.item(iid, 'values')
            key = (vals[0], vals[1])
            for item in list(self.specials):
                if (item[0], item[1]) == key:
                    self.specials.remove(item)
            self.special_of.pop(key, None)
            self.tree3.delete(iid)
        self._refresh_p3_hint()

    def _clear_special(self):
        for iid in self.tree3.get_children():
            self.tree3.delete(iid)
        self.specials.clear()
        self.special_of.clear()
        self._refresh_p3_hint()

    def _edit_special(self):
        """双击清单某行，改它的状态。"""
        sel = self.tree3.selection()
        if not sel:
            return
        iid = sel[0]
        dkey, name, status = self.tree3.item(iid, 'values')
        win = self.tk.Toplevel(self.root)
        win.title(f'改「{name}」的状态')
        win.geometry(self._dlg_geometry(300, 130))
        win.transient(self.root)
        win.grab_set()
        ttk = self.ttk
        ttk.Label(win, text=f'{dkey}  {name}', font=FONT_B).pack(anchor='w', padx=12, pady=(12, 4))
        var = self.tk.StringVar(value=status)
        box = ttk.Combobox(win, textvariable=var, values=list(COMMON_STATUSES), font=FONT)
        box.pack(fill='x', padx=12)
        box.focus_set()

        def ok(_=None):
            v = var.get().strip()
            if not v:
                return
            self.special_of[(dkey, name)] = v
            for i, item in enumerate(self.specials):
                if (item[0], item[1]) == (dkey, name):
                    self.specials[i] = (dkey, name, v)
            self.tree3.item(iid, values=(dkey, name, v))
            self._refresh_p3_hint()
            win.destroy()

        ttk.Button(win, text='确定', command=ok).pack(pady=8)
        win.bind('<Return>', ok)
        self.root.wait_window(win)

    def _refresh_p3_hint(self):
        if self.specials:
            kinds = defaultdict(int)
            for _, _, s in self.specials:
                kinds[s] += 1
            kind_txt = '、'.join(f'{k} {v} 人' for k, v in kinds.items())
            self.p3_hint.config(
                text='共标注 %d 条（%s）' % (len(self.specials), kind_txt),
                foreground='#1a7f37')
        else:
            self.p3_hint.config(text='还没有标注任何人（没有就点「下一步」/「确认完成」）',
                                foreground='#57606a')

    # ------------------------------------------------------------------
    # 第 4 步：缺表日期（停课）
    # ------------------------------------------------------------------
    def _build_page4(self):
        tk, ttk = self.tk, self.ttk
        f = self.page4
        ttk.Label(f, text='第 4 步 · 停课确认与汇总设置', font=FONT_H).pack(
            anchor='w', padx=18, pady=(14, 2))
        ttk.Label(f, text='缺表日期勾上会整列标「停课」；下面可以开启自动汇总，'
                          '在最后一天后面加一列「汇总分」。',
                  foreground='#57606a', font=FONT_S, justify='left').pack(anchor='w', padx=18)

        card = ttk.LabelFrame(f, text=' 待确认的日期 ', padding=12)
        card.pack(fill='both', expand=True, padx=18, pady=(10, 8))

        items = self.st.get('suspend') or []
        if not items:
            ttk.Label(card, text='没有发现缺表日期，无需处理。',
                      foreground='#1a7f37', font=FONT_B).pack(anchor='w')
            self.p4_hint = ttk.Label(card, text='', font=FONT_S, foreground='#57606a')
            self.p4_hint.pack(anchor='w', pady=(8, 0))
        else:
            for it in items:
                row = tk.Frame(card, bg='#ffffff')
                row.pack(fill='x', pady=3)
                var = tk.BooleanVar(value=it.get('mark', True))
                chk = tk.Checkbutton(row, text=f'{it["dkey"]}   停课', variable=var,
                                     bg='#ffffff', activebackground='#ffffff',
                                     font=FONT_B, anchor='w',
                                     command=self._refresh_p4_hint)
                chk.pack(side='left')
                note = it.get('reason') or ''
                if note:
                    tk.Label(row, text=note, font=FONT_S, bg='#ffffff',
                             fg='#9a6700' if it.get('conflict') else '#667085',
                             anchor='w').pack(side='left', padx=12)
                self.suspend_items.append((it['dkey'], var))

            bar = ttk.Frame(card)
            bar.pack(fill='x', pady=(8, 0))
            ttk.Button(bar, text='全部勾选', style='Ghost.TButton',
                       command=lambda: self._set_all_suspend(True)).pack(side='left')
            ttk.Button(bar, text='全部取消', style='Ghost.TButton',
                       command=lambda: self._set_all_suspend(False)).pack(side='left', padx=6)
            self.p4_hint = ttk.Label(card, text='', font=FONT_S, foreground='#57606a')
            self.p4_hint.pack(anchor='w', pady=(8, 0))
            self._refresh_p4_hint()

        # ---- 自动汇总 ----
        scard = ttk.LabelFrame(f, text=' 自动汇总 ', padding=12)
        scard.pack(fill='x', padx=18, pady=(0, 10))
        srow = tk.Frame(scard, bg='#ffffff')
        srow.pack(fill='x')
        self.summary_var = tk.BooleanVar(value=bool(self.summary_cfg.get('enabled')))
        tk.Checkbutton(srow, text='在最后一天后面加「汇总分」',
                       variable=self.summary_var, bg='#ffffff',
                       activebackground='#ffffff', font=FONT_B, anchor='w',
                       command=self._on_summary_toggle).pack(side='left')
        ttk.Button(srow, text='修改分数 / 排序…', style='Ghost.TButton',
                   command=self._open_summary_settings).pack(side='right')
        self.summary_hint = ttk.Label(scard, text='', font=FONT_S,
                                      foreground='#57606a', wraplength=780,
                                      justify='left')
        self.summary_hint.pack(anchor='w', pady=(6, 0))
        self._refresh_summary_hint()

    def _on_summary_toggle(self):
        self.summary_cfg['enabled'] = bool(self.summary_var.get())
        self._refresh_summary_hint()

    def _refresh_summary_hint(self):
        if not hasattr(self, 'summary_hint'):
            return
        sc = self.summary_cfg.get('scores') or {}
        txt = '；'.join(f'{k} {fmt_num(sc.get(k, 0))}' for k in SUMMARY_STATUSES)
        if self.summary_cfg.get('enabled'):
            extra = '写入后按汇总分从高到低排序。' if self.summary_cfg.get('sort') \
                else '不自动排序，可在 Excel 里点表头排。'
            self.summary_hint.config(
                text=f'已开启。计分：{txt}；停课不计分、空格不计分。{extra}',
                foreground='#1a7f37')
        else:
            self.summary_hint.config(text='已关闭，不会新增或更新「汇总分」列。',
                                     foreground='#57606a')

    def _open_summary_settings(self):
        tk, ttk = self.tk, self.ttk
        win = tk.Toplevel(self.root)
        win.title('汇总设置')
        win.geometry(self._dlg_geometry(640, 400))
        win.configure(bg='white')
        win.transient(self.root)
        win.grab_set()

        cfg = copy.deepcopy(self.summary_cfg)
        enable_var = tk.BooleanVar(value=bool(cfg.get('enabled')))
        sort_var = tk.BooleanVar(value=bool(cfg.get('sort')))
        tk.Checkbutton(win, text='启用自动汇总', variable=enable_var,
                       bg='white', activebackground='white', font=FONT_B,
                       anchor='w').pack(anchor='w', padx=16, pady=(12, 2))
        tk.Checkbutton(win, text='写入后按汇总分从高到低排序（序号会重新编号）',
                       variable=sort_var, bg='white', activebackground='white',
                       font=FONT, anchor='w').pack(anchor='w', padx=16)

        grid = ttk.Frame(win)
        grid.pack(fill='x', padx=16, pady=(12, 4))
        entries = {}
        keys = list(SUMMARY_STATUSES) + ['其它状态']
        for i, k in enumerate(keys):
            r, c = divmod(i, 3)
            ttk.Label(grid, text=k, font=FONT).grid(row=r, column=c * 2,
                                                    sticky='w', padx=(0, 6), pady=4)
            if k == '其它状态':
                val = cfg.get('other', 0)
            else:
                val = cfg['scores'].get(k, 0)
            var = tk.StringVar(value=fmt_num(val))
            ttk.Spinbox(grid, from_=-20, to=20, increment=0.5, width=6,
                        textvariable=var, font=FONT).grid(
                            row=r, column=c * 2 + 1, sticky='w', padx=(0, 22), pady=4)
            entries[k] = var
        ttk.Label(win, text='停课不计分；空单元格不计分；分数可为负数（倒扣）。',
                  font=FONT_S, foreground='#57606a').pack(anchor='w', padx=16)

        btns = ttk.Frame(win)
        btns.pack(fill='x', padx=16, pady=14)

        def reset():
            for k in keys:
                entries[k].set(fmt_num(DEFAULT_SUMMARY['scores'].get(
                    k, DEFAULT_SUMMARY['other'])))

        def ok(_=None):
            try:
                for k in SUMMARY_STATUSES:
                    cfg['scores'][k] = float(entries[k].get())
                cfg['other'] = float(entries['其它状态'].get())
            except ValueError:
                self.mb.showwarning('数字不对', '分数要填数字，可以是小数或负数。')
                return
            cfg['enabled'] = bool(enable_var.get())
            cfg['sort'] = bool(sort_var.get())
            self.summary_cfg = cfg
            self.summary_var.set(cfg['enabled'])
            self._refresh_summary_hint()
            if self.summary_path:
                save_summary_settings(self.summary_path, cfg)
            win.destroy()

        ttk.Button(btns, text='恢复默认', style='Ghost.TButton',
                   command=reset).pack(side='left')
        ttk.Button(btns, text='保存', style='Accent.TButton',
                   command=ok).pack(side='right')
        ttk.Button(btns, text='取消', style='Ghost.TButton',
                   command=win.destroy).pack(side='right', padx=8)
        win.bind('<Return>', ok)
        self.root.wait_window(win)

    def _set_all_suspend(self, on):
        for _, var in self.suspend_items:
            var.set(on)
        self._refresh_p4_hint()

    def _refresh_p4_hint(self):
        if not hasattr(self, 'p4_hint'):
            return
        n = sum(1 for _, var in self.suspend_items if var.get())
        if n:
            names = '、'.join(d for d, var in self.suspend_items if var.get())
            self.p4_hint.config(text=f'将把 {n} 天整列标为停课：{names}',
                                foreground='#1a7f37')
        else:
            self.p4_hint.config(text='没有勾选任何日期（这些日期保持空白）',
                                foreground='#57606a')

    # ------------------------------------------------------------------
    # 页脚 / 切页
    # ------------------------------------------------------------------
    def _build_footer(self):
        tk, ttk = self.tk, self.ttk
        bar = tk.Frame(self.root, bg='#eef2f6')
        bar.pack(fill='x', side='bottom')
        ttk.Separator(self.root, orient='horizontal').pack(fill='x', side='bottom')
        self.btn_back = ttk.Button(bar, text='← 上一步', style='Ghost.TButton',
                                   command=self._prev)
        self.btn_back.pack(side='left', padx=14, pady=10)
        # 第 2~4 步都可直接跳过其余标注，省点击
        self.btn_skip = ttk.Button(bar, text='跳过标注，直接写入总表',
                                   style='Ghost.TButton', command=self._finish)
        self.btn_next = ttk.Button(bar, text='下一步 →', style='Accent.TButton',
                                   command=self._next)
        self.btn_next.pack(side='right', padx=14, pady=10)
        self.foot_hint = ttk.Label(bar, text='', font=FONT_S, foreground='#57606a')
        self.foot_hint.pack(side='right', padx=6)

    def _prev(self):
        if self.page > 0:
            self._goto(self.page - 1)

    def _goto(self, idx):
        self.page = idx
        pages = (self.page1, self.page2, self.page3, self.page4)
        for p in pages:
            p.pack_forget()
        pages[idx].pack(fill='both', expand=True)
        self.steps.config(text=f'步骤 {idx + 1} / 4')
        self.btn_back.state(['disabled'] if idx == 0 else ['!disabled'])
        if idx < 3:
            self.btn_next.config(text='下一步 →', command=self._next)
        else:
            self.btn_next.config(text='确认完成，写入总表', command=self._finish)
        if 1 <= idx <= 2:
            self.btn_skip.pack(side='left', padx=(0, 6), pady=10)
        else:
            self.btn_skip.pack_forget()
        self._refresh_nav()

    def _refresh_nav(self):
        if not hasattr(self, 'btn_next'):      # 页面还没搭好
            return
        # 按钮始终可点：没确认完就点，会提示还差谁，而不是把按钮变灰看不见
        self.btn_next.state(['!disabled'])
        if self.page == 0 and self.rows:
            todo = [r for r in self.rows if not r['var'].get()]
            self.foot_hint.config(
                text=f'还有 {len(todo)} 个待确认' if todo else '可以进入下一步了')
        else:
            self.foot_hint.config(text='')

    def _next(self):
        if self.page == 0 and self.rows:
            todo = [r for r in self.rows if not r['var'].get()]
            if todo:
                self.mb.showwarning(
                    '还没确认完',
                    f'还有 {len(todo)} 个姓名没确认：'
                    + '、'.join(r['name'] for r in todo[:8])
                    + (' …' if len(todo) > 8 else '')
                    + '\n\n每个都要选一个人，或点「' + SKIP + '」。')
                return
        if self.page < 3:
            self._goto(self.page + 1)

    # ------------------------------------------------------------------
    def _finish(self):
        """收集所有决定，做最后确认，然后关闭窗口交给主流程写盘。"""
        # 1) 存疑姓名
        for r in self.rows:
            v = r['var'].get()
            if not v:
                self.mb.showwarning('还没确认完', f'「{r["name"]}」还没有选择。')
                self._goto(0)
                return
            if v == SKIP:
                continue
            self.decisions.setdefault(r['dkey'], {})[r['name']] = v

        # 2) 补签
        for dkey, name, _src in self.pending:
            self.makeup[dkey].add(name)

        # 3) 特殊状态（请假 / 事假 / 病假 …）
        special_map = defaultdict(dict)
        for dkey, name, status in self.specials:
            special_map[dkey][name] = status

        # 4) 停课日期（整列）
        suspend_set = {d for d, var in self.suspend_items if var.get()}

        # 5) 计算最终 signin_map，并做覆盖预检
        final = defaultdict(set)
        for dkey, names in self.st['signin_map'].items():
            final[dkey] |= names
        for dkey, mp in self.decisions.items():
            final[dkey] |= set(mp.values())
        for dkey, names in self.makeup.items():
            final[dkey] |= names
        # 被标成"请假/病假…"的人不再算作签到
        for dkey, mp in special_map.items():
            final[dkey] -= set(mp)

        # 补签的日期若本来没有电子签到表，则只标"已签到"，其余留空
        for dkey in self.makeup:
            if dkey not in self.st['signin_map']:
                self.partial_dates.add(dkey)

        changes = preview_changes(self.st['sheet'], self.st['name_col'],
                                  self.st['date_cols'], final,
                                  keep=self.st['keep'],
                                  partial_dates=self.partial_dates,
                                  specials=special_map)
        loss = [(d, n) for d, items in changes.items()
                for (n, o, w) in items if o == '已签到' and w == '未签到']
        if loss:
            by = defaultdict(list)
            for d, n in loss:
                by[d].append(n)
            msg = ['有 %d 个已经标着"已签到"的单元格会被改成"未签到"：\n' % len(loss)]
            for d in sorted(by, key=dkey_sort_key):
                msg.append(f'  {d}：{"、".join(by[d][:12])}'
                           + (' …' if len(by[d]) > 12 else ''))
            msg.append('\n通常是因为缺了当天的签到表。确定要覆盖吗？')
            if not self.mb.askyesno('覆盖提醒', '\n'.join(msg), icon='warning'):
                return

        n_manual = sum(1 for *_, s in self.pending if s in ('台账', '总表'))
        n_new = len(self.pending) - n_manual
        n_prot = sum(len(v) for v in (self.st.get('protected') or {}).values())
        if not self.mb.askyesno('确认写入',
                                '即将写入总表：\n\n'
                                f'· 自动填充 {len(self.st["signin_map"])} 个日期\n'
                                f'· 确认存疑姓名 {sum(len(v) for v in self.decisions.values())} 条\n'
                                f'· 人工补签 {n_new} 条'
                                + (f'（另保留已有的 {n_manual} 条）' if n_manual else '') + '\n'
                                + (f'· 标记停课 {len(suspend_set)} 天'
                                   f'（{"、".join(sorted(suspend_set, key=dkey_sort_key))}）\n'
                                   if suspend_set else '')
                                + (f'· 标注特殊状态 {len(self.specials)} 条'
                                   f'（{"、".join(sorted({s for *_, s in self.specials}))}）\n'
                                   if self.specials else '')
                                + (f'· 新增同学 {len(self.new_students)} 人\n' if self.new_students else '')
                                + (f'· 台账里的请假类记录 {n_prot} 条（请假/病假…）\n'
                                   if n_prot else '')
                                + (f'· 汇总分（已签到 {fmt_num(self.summary_cfg["scores"]["已签到"])}、'
                                   f'未签到 {fmt_num(self.summary_cfg["scores"]["未签到"])}'
                                   + ('，按分数排序' if self.summary_cfg.get('sort') else '') + '）\n'
                                   if self.summary_cfg.get('enabled') else '')
                                + '\n原总表会自动备份到「备份」文件夹。确定写入吗？'):
            return

        self.final_map = final
        self.special_map = special_map
        self.suspend_set = suspend_set
        self.root.destroy()

    def _on_close(self):
        self.cancelled = True
        self.root.destroy()

    def _center(self):
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        try:                        # 按系统缩放放大窗口，但绝不超过屏幕
            scale = min(max(self.root.winfo_fpixels('1i') / 96.0, 1.0), 2.0)
        except Exception:
            scale = 1.0
        w = max(760, min(int(1000 * scale), sw - 80))
        h = max(500, min(int(680 * scale), sh - 130))
        self.root.minsize(min(int(820 * scale), w), min(int(540 * scale), h))
        self.root.geometry(f'{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 3)}')

    def run(self):
        self.root.mainloop()
        if self.cancelled:
            return None
        return {'signin_map': self.final_map,
                'decisions': self.decisions,
                'makeup': self.makeup,
                'pending': self.pending,
                'new_students': self.new_students,
                'partial_dates': self.partial_dates,
                'specials': dict(self.special_map),
                'suspend': getattr(self, 'suspend_set', set()),
                'summary': self.summary_cfg}


# ----------------------------------------------------------------------
# 主程序
# ----------------------------------------------------------------------
def locate_master(explicit):
    """确定总表路径：-m 指定 > 当前目录 > 脚本所在目录。"""
    if explicit:
        if not os.path.exists(explicit):
            sys.exit(f'总表不存在：{explicit}')
        return os.path.abspath(explicit)

    here = os.path.dirname(os.path.abspath(__file__))
    for d in (os.getcwd(), here):
        cand = os.path.join(d, DEFAULT_MASTER)
        if os.path.exists(cand):
            return os.path.abspath(cand)
    sys.exit(f'找不到总表 {DEFAULT_MASTER}，请用 -m 指定，或把它放到脚本所在目录。')


def _enable_dpi_awareness():
    """Windows 高分屏：避免窗口被系统整体放大后底部按钮跑到屏幕外。"""
    if sys.platform != 'win32':
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def main():
    _enable_dpi_awareness()
    ap = argparse.ArgumentParser(
        description='把扫码签到表填进总表（默认 签到总表.xlsx）',
        formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('files', nargs='*', help='签到表文件；留空则自动扫描目录')
    ap.add_argument('-m', '--master', help=f'总表路径（默认 {DEFAULT_MASTER}）')
    ap.add_argument('-d', '--dir', help='自动扫描签到表的目录（默认总表所在目录）')
    ap.add_argument('-o', '--out', help='输出路径（默认原地更新总表）')
    ap.add_argument('--dates', help='只填这些日期（如 2025.10.17 或 10.17，逗号分隔）')
    ap.add_argument('--keep', action='store_true',
                    help='不覆盖总表里已有的非空单元格（保留人工修正）')
    ap.add_argument('--dry-run', action='store_true',
                    help='只预览会改动什么，不写文件、不备份')
    ap.add_argument('--no-gui', action='store_true',
                    help='不开图形界面，直接用命令行方式填写')
    ap.add_argument('--keep-manual', action='store_true',
                    help='保留总表里手工标的"已签到"（命令行模式下，向导模式默认就保留）')
    ap.add_argument('--no-fuzzy', action='store_true',
                    help='关闭姓名容错匹配（只认完全一致的姓名）')
    ap.add_argument('--makeup', action='append', metavar='日期 姓名',
                    help='登记一条人工补签，如 --makeup "10.17 张三"（可重复）')
    ap.add_argument('--mark', action='append', metavar='日期 姓名 类型',
                    help='登记一条请假类记录，如 --mark "10.17 李四 病假"（可重复）')
    ap.add_argument('--list-special', action='store_true',
                    help='只打印特殊记录台账，不填表')
    ap.add_argument('--no-special-file', action='store_true',
                    help='不使用 特殊记录.csv 台账（退回旧逻辑）')
    ap.add_argument('--suspend', metavar='日期',
                    help='手动指定停课日期，如 --suspend "10.24 11.7"（可重复）')
    ap.add_argument('--no-suspend', action='store_true',
                    help='不自动推断停课日期（整列空白也不再自动标停课）')
    ap.add_argument('--no-summary', action='store_true',
                    help='不计算/不更新最后一天后面的「汇总分」列')
    ap.add_argument('--summary-sort', action='store_true',
                    help='汇总后按分数从高到低排序（序号会重排）')
    ap.add_argument('--no-summary-sort', action='store_true',
                    help='不自动排序（仍可在 Excel 里点表头排序）')
    args = ap.parse_args()

    master_path = locate_master(args.master)
    out_path = os.path.abspath(args.out) if args.out else master_path

    # ---------- 打开总表，拿到表头结构 & 总表里的姓名 ----------
    wb, sheet, name_col, date_cols, master_names = load_master(master_path)
    master_rows = sheet.max_row - 1
    master_dkeys = set(date_cols.values())

    # ---------- 自动汇总设置 ----------
    sum_path = summary_file_path(master_path)
    summary_cfg = load_summary_settings(sum_path)
    if not os.path.exists(sum_path) and not args.dry_run:
        save_summary_settings(sum_path, copy.deepcopy(DEFAULT_SUMMARY))
        print(f'[汇总] 已生成默认设置：{os.path.basename(sum_path)}')
    if args.no_summary:
        summary_cfg['enabled'] = False
    if args.summary_sort:
        summary_cfg['sort'] = True
    if args.no_summary_sort:
        summary_cfg['sort'] = False
    if summary_cfg['enabled']:
        sc = summary_cfg['scores']
        print(f'[汇总] 已启用：已签到 {fmt_num(sc["已签到"])}、'
              f'请假 {fmt_num(sc["请假"])}、未签到 {fmt_num(sc["未签到"])}'
              + ('，写入后按汇总分排序' if summary_cfg['sort'] else ''))

    # ---------- 收集签到表 ----------
    if args.files:
        signin_files = [os.path.abspath(f) for f in args.files]
        for f in signin_files:
            if not os.path.exists(f):
                sys.exit(f'签到表不存在：{f}')
    else:
        scan_dir = os.path.abspath(args.dir) if args.dir else os.path.dirname(master_path)
        if not os.path.isdir(scan_dir):
            sys.exit(f'目录不存在：{scan_dir}')
        signin_files = discover_signin_files(
            scan_dir, {master_path, out_path})

    if not signin_files:
        sys.exit('没有找到任何签到表（*.xlsx）。')

    print(f'总表：{master_path}（{master_rows} 人，{len(master_dkeys)} 个日期列）')
    print(f'扫描到 {len(signin_files)} 份签到表\n')

    # ---------- 读取并合并 ----------
    signin_map = defaultdict(set)          # 日期键 -> 姓名集合
    sources = defaultdict(list)            # 日期键 -> 来源文件名
    problems = []                          # 防错检查发现的问题
    for f in signin_files:
        name = os.path.basename(f)
        try:
            info = read_signin_file(f)
        except Exception as exc:
            problems.append(f'{name}：无法读取（{exc}）')
            continue
        if not info or not info['days']:
            problems.append(f'{name}：不是签到表，或无法确定签到日期')
            continue

        # —— 防错 2：归集用的日期与明细里各行的日期是否一致
        if info['activity'] and info['row_days']:
            others = {d: n for d, n in info['row_days'].items()
                      if d != info['activity']}
            if others:
                detail = '、'.join(f'{d}（{n} 行）'
                                   for d, n in sorted(others.items()))
                problems.append(
                    f'{name}：按 {info["activity"]} 归集，但明细里还有 {detail}，'
                    f'可能是跨天导出，请人工核对')

        for dkey, names in info['days'].items():
            signin_map[dkey] |= names
            sources[dkey].append(f'{name}({len(names)}人)')
        src_note = ''
        if info.get('date_source') and info['date_source'] != '活动信息':
            src_note = f'（日期取自{info["date_source"]}）'
        print(f'[读取] {name:<24} → {"、".join(sorted(info["days"]))}{src_note}'
              f'，去重后 {len(set().union(*info["days"].values()))} 人 / {info["n_rows"]} 行')

    if not signin_map:
        for p in problems:
            print(f'[问题] {p}')
        sys.exit('没有读到任何有效的签到数据。')

    # ---------- 只保留指定日期 ----------
    if args.dates:
        specs = [s for s in re.split(r'[,，\s]+', args.dates.strip()) if s]
        wanted = []
        for spec in specs:
            s = spec.replace('/', '.').replace('-', '.')
            if s.count('.') == 1:                    # 10.17 -> 匹配任意年份
                wanted.append(('suffix', '.' + s))
            else:
                wanted.append(('exact', s))

        def wanted_ok(dkey):
            return any(dkey == v if k == 'exact' else dkey.endswith(v)
                       for k, v in wanted)

        hit = {k: v for k, v in signin_map.items() if wanted_ok(k)}
        miss = [s for s in specs if not any(wanted_ok(k) for k in hit)]
        if miss:
            print(f'[警告] 指定日期没有对应签到表：{"、".join(miss)}')
        if not hit:
            sys.exit('指定的日期没有可用签到数据。')
        signin_map = defaultdict(set, hit)
        sources = defaultdict(list, {k: sources[k] for k in hit})
        print()

    # ---------- 总表缺列：新课超出原表头时自动补日期列 ----------
    needed = set(signin_map) - master_dkeys
    if needed:
        date_cols, added_cols, rejected_cols = ensure_date_columns(
            sheet, name_col, date_cols, needed)
        if added_cols:
            master_dkeys |= set(added_cols)
            print(f'[补列] 签到表里有新日期，已在总表按时间顺序新增列：'
                  f'{"、".join(sorted(added_cols, key=dkey_sort_key))}')
        for d in sorted(rejected_cols, key=dkey_sort_key):
            problems.append(
                f'签到日期 {d} 距现有课程表太远（或早于第一列），'
                f'没有自动补列，也没有写入')
            signin_map.pop(d, None)
            sources.pop(d, None)
        if not signin_map:
            sys.exit('所有签到日期都无法对应到总表。')

    # ---------- 姓名对齐：容错 1 个字，只合并唯一无歧义的 ----------
    alias_all, ambiguous_all, unresolved_all = {}, {}, {}
    for dkey in list(signin_map):
        res = resolve_names(signin_map[dkey], master_names,
                            fuzzy=not args.no_fuzzy)
        if res['alias']:
            alias_all[dkey] = res['alias']
        if res['ambiguous']:
            ambiguous_all[dkey] = res['ambiguous']
        if res['unresolved']:
            unresolved_all[dkey] = res['unresolved']

    # ---------- 特殊记录台账（人工补签 / 请假·事假·病假 …） ----------
    electronic_dkeys = set(signin_map)       # 真正有电子签到表的日期
    merged_for_ledger = defaultdict(set)     # 容错匹配之后的电子签到口径
    for dkey, names in signin_map.items():
        merged_for_ledger[dkey] |= names
    for dkey, mp in alias_all.items():
        merged_for_ledger[dkey] |= set(mp.values())

    sp_path = special_file_path(master_path)
    ledger, ledger_generated = [], False
    if args.no_special_file:
        print('\n[特殊记录] 已用 --no-special-file 跳过台账')
    elif os.path.exists(sp_path):
        ledger = load_special_records(sp_path, master_dkeys)
        print(f'\n[特殊记录] 读取台账 {len(ledger)} 条：{os.path.basename(sp_path)}')
    else:
        ledger = generate_special_records(sheet, name_col, date_cols,
                                          merged_for_ledger)
        ledger_generated = True
        print(f'\n[特殊记录] 首次运行，已从总表自动生成台账'
              f'（{len(ledger)} 条）：{os.path.basename(sp_path)}')
        if not args.dry_run:
            save_special_records(sp_path, ledger)

    # —— 命令行登记：--makeup "10.17 张三" / --mark "10.17 李四 病假"
    added_cli = 0
    for spec, default_kind in ([(s, '补签') for s in (args.makeup or [])]
                               + [(s, '请假') for s in (args.mark or [])]):
        parts = [p for p in re.split(r'[,，\s]+', str(spec).strip()) if p]
        if len(parts) < 2:
            print(f'[警告] 无法解析：{spec}（格式：日期 姓名 [类型]）')
            continue
        dkey = parse_special_date(parts[0], master_dkeys)
        name = normalize_name(parts[1])
        kind = (' '.join(parts[2:]) or default_kind).strip()
        if not dkey or not name:
            print(f'[警告] 无法解析：{spec}')
            continue
        ledger.append({'date': dkey, 'name': name, 'kind': kind,
                       'note': '命令行登记'})
        added_cli += 1
        print(f'[登记] {dkey}  {name} = {kind}')
    if added_cli and not args.dry_run and not args.no_special_file:
        save_special_records(sp_path, ledger)

    led_makeup, led_special, led_unknown, led_conflicts = split_records(
        ledger, master_names, fuzzy=not args.no_fuzzy)

    if args.list_special:
        print_special_report(ledger, led_makeup, led_special, led_unknown,
                             led_conflicts, merged_for_ledger)
        print(f'\n台账文件：{sp_path}')
        return

    # ---------- 停课日期：两次签到之间整列空白的，自动推断 ----------
    busy_dkeys = set(led_makeup) | set(led_special)
    auto_suspend, suspend_conflicts = [], []
    if not args.no_suspend:
        auto_suspend, suspend_conflicts = detect_suspended_dates(
            sheet, name_col, date_cols, electronic_dkeys, busy_dkeys)

    forced_suspend = []
    for spec in re.split(r'[,，\s]+', (args.suspend or '').strip()):
        if not spec:
            continue
        d = parse_special_date(spec, master_dkeys)
        if not d or d not in master_dkeys:
            print(f'[警告] --suspend 无法识别或总表里没有这一列：{spec}')
        elif d in electronic_dkeys:
            print(f'[警告] {d} 有电子签到数据，不能标停课（请先删掉当天的签到表）')
        else:
            forced_suspend.append(d)

    existing_suspend = find_suspended_columns(sheet, name_col, date_cols)

    suspend_all = sorted(set(auto_suspend) | set(forced_suspend)
                         | set(existing_suspend), key=dkey_sort_key)
    if existing_suspend:
        print(f'\n[停课] 总表里已整列标停课：'
              f'{"、".join(sorted(existing_suspend, key=dkey_sort_key))}')
    if auto_suspend:
        print(f'\n[停课推断] 整列空白、且夹在两次签到之间，将标为停课：'
              f'{"、".join(auto_suspend)}')
    if suspend_conflicts:
        print('[停课提醒] 以下日期将标停课，但台账里有当天的补签/请假记录，'
              '这些记录本次不写入：')
        for d in suspend_conflicts:
            mk = sorted(led_makeup.get(d, ()))
            sp = [f'{n}={k}' for n, k in sorted(led_special.get(d, {}).items())]
            print(f'        {d}  台账：{"、".join(mk + sp)}')
        print('        如果那天其实上了课，请用 --no-suspend，或在向导里取消勾选。')

    # 停课优先：这些日期不再套用补签 / 请假记录
    for d in suspend_all:
        mk = sorted(led_makeup.get(d, ()))
        sp = [f'{n}={k}' for n, k in sorted(led_special.get(d, {}).items())]
        if mk or sp:
            print(f'[停课优先] {d} 标为停课，台账里的记录不再写入：'
                  f'{"、".join(mk + sp)}')
        led_makeup.pop(d, None)
        led_special.pop(d, None)

    mods = None if args.no_gui else _load_tk()
    use_gui = mods is not None

    partial_dates = set()
    special_map = {}
    suspend_final = set(suspend_all)

    if not use_gui:
        if not args.no_gui:
            print('[提示] 本机没有 tkinter，改用命令行模式。')
        for dkey, mp in alias_all.items():     # 命令行模式下容错匹配直接生效
            signin_map[dkey] |= set(mp.values())

        # —— 台账里的补签 / 请假类：命令行模式下也自动生效，不用再加 --keep-manual
        for dkey, names in led_makeup.items():
            signin_map[dkey] |= set(names)
            if dkey not in electronic_dkeys:
                partial_dates.add(dkey)        # 没签到表的日期只标这几个人，其余留空
        for dkey, items in led_special.items():
            special_map[dkey] = dict(items)

        if args.keep_manual:                   # 保留手工标的"已签到"
            marks = find_manual_marks(sheet, name_col, date_cols, signin_map)
            for dkey, names in marks.items():
                signin_map[dkey] |= set(names)
            n = sum(len(v) for v in marks.values())
            if n:
                print(f'[保留手工标记] {n} 条')

    # ---------- 图形界面向导（确认存疑姓名 + 人工补签 + 标注特殊状态） ----------
    if use_gui:
        tk, ttk, mb = mods
        with_days = [d for d in signin_map if d in master_dkeys]
        if with_days:
            default_dkey = max(with_days, key=dkey_sort_key)
        elif dkey_of(datetime.now()) in master_dkeys:
            default_dkey = dkey_of(datetime.now())
        else:
            default_dkey = sorted(master_dkeys, key=dkey_sort_key)[0]

        # 手工标记要按"容错匹配之后"的口径找，否则容错补全后的名字会被误判成手工标记
        merged = defaultdict(set)
        for dkey, names in signin_map.items():
            merged[dkey] |= names
        for dkey, mp in alias_all.items():
            merged[dkey] |= set(mp.values())

        # 台账里的补签 / 请假类预填进第 2、3 页（不用每次重新点一遍）
        src_map = {}
        if args.no_special_file:
            existing_marks = find_manual_marks(sheet, name_col, date_cols, merged)
            for d, names in existing_marks.items():
                for n in names:
                    src_map[(d, n)] = '总表'
            protected_cells = find_protected_cells(sheet, name_col, date_cols)
        else:
            existing_marks = {d: sorted(v) for d, v in led_makeup.items()}
            for d, names in existing_marks.items():
                for n in names:
                    src_map[(d, n)] = '台账'
            # 总表里手工标了"已签到"、台账却没记的，也自动带出来，防止被刷成未签到
            for d, names in find_manual_marks(sheet, name_col, date_cols,
                                              merged).items():
                for n in names:
                    if d in suspend_all:
                        continue
                    bucket = existing_marks.setdefault(d, [])
                    if n not in bucket:
                        bucket.append(n)
                        src_map[(d, n)] = '总表'
            protected_cells = {d: [(nm, k) for nm, k in sorted(v.items())]
                               for d, v in led_special.items()}

        # 停课候选：默认全部勾选；和台账冲突的给出提醒，仍可取消
        suspend_state = {}
        for d in auto_suspend:
            suspend_state[d] = {'dkey': d, 'mark': True,
                                'reason': '整列空白，推断为停课'}
        for d in suspend_conflicts:
            mk = sorted(led_makeup.get(d, ()))
            sp = [f'{n}={k}' for n, k in sorted(led_special.get(d, {}).items())]
            suspend_state[d] = {
                'dkey': d, 'mark': True, 'conflict': True,
                'reason': f'注意：台账里有 {"、".join(mk + sp)}，勾选后不写入'} 
        for d in forced_suspend:
            suspend_state[d] = {'dkey': d, 'mark': True, 'reason': '命令行指定'}

        wiz = SigninWizard(tk, ttk, mb, {
            'master_rows': master_rows, 'master_names': master_names,
            'date_cols': date_cols, 'master_dkeys': master_dkeys,
            'signin_map': signin_map, 'ambiguous': ambiguous_all,
            'unresolved': unresolved_all, 'default_dkey': default_dkey,
            'sheet': sheet, 'name_col': name_col, 'keep': args.keep,
            'auto_alias': alias_all,
            'existing_marks': existing_marks,
            'existing_src': src_map,
            'protected': protected_cells,
            'suspend': [suspend_state[d] for d in sorted(suspend_state,
                                                        key=dkey_sort_key)],
            'summary': summary_cfg, 'summary_path': sum_path,
        })
        out = wiz.run()
        if out is None:
            print('\n已取消，未改动任何文件。')
            return

        summary_cfg = out.get('summary') or summary_cfg
        if not args.dry_run:
            save_summary_settings(sum_path, summary_cfg)
        signin_map = out['signin_map']
        partial_dates = out['partial_dates']
        special_map = out.get('specials') or {}
        suspend_final = set(out.get('suspend') or ()) | set(existing_suspend)
        if out['decisions']:
            print('\n[人工确认] 姓名对应关系：')
            for dkey in sorted(out['decisions'], key=dkey_sort_key):
                for src, dst in sorted(out['decisions'][dkey].items()):
                    print(f'        {dkey}  {src}  →  {dst}')
        if out['new_students']:
            append_new_students(sheet, name_col, out['new_students'])
            master_names |= set(out['new_students'])
            master_rows = sheet.max_row - 1
            print('\n[新增同学] ' + '、'.join(out['new_students']))
        kept = [(d, n) for d, n, s in out['pending'] if s in ('台账', '总表')]
        added = [(d, n) for d, n, s in out['pending'] if s == '新增']
        if kept:
            print('\n[原有补签保留] %d 条（之前登记过的补签，本次原样保留）：' % len(kept))
            for dkey in sorted({d for d, _ in kept}, key=dkey_sort_key):
                print(f'        {dkey}：' + '、'.join(n for d, n in kept if d == dkey))
        if added:
            print('\n[人工补签] %d 条：' % len(added))
            for dkey in sorted({d for d, _ in added}, key=dkey_sort_key):
                print(f'        {dkey}：' + '、'.join(n for d, n in added if d == dkey))
        if special_map:
            n_sp = sum(len(v) for v in special_map.values())
            print(f'\n[特殊状态] %d 条（请假 / 事假 / 病假 …）：' % n_sp)
            for dkey in sorted(special_map, key=dkey_sort_key):
                for nm, st in sorted(special_map[dkey].items()):
                    print(f'        {dkey}  {nm} = {st}')

        # ---------- 回写台账：本次处理过的日期以界面为准，其他日期原样保留 ----------
        if not args.no_special_file and not args.dry_run:
            sp_items = [(d, n, k) for d, mp in (out['specials'] or {}).items()
                        for n, k in mp.items()]
            touched = (set(signin_map)
                       | {d for d, _, _ in out['pending']}
                       | {d for d, _, _ in sp_items}
                       | set(suspend_final))
            new_led = merge_ledger_after_gui(ledger, touched,
                                             out['pending'], sp_items)
            saved = save_special_records(sp_path, new_led)
            ledger = new_led
            led_makeup, led_special, led_unknown, led_conflicts = split_records(
                ledger, master_names, fuzzy=not args.no_fuzzy)
            print(f'\n[特殊记录] 台账已更新：{os.path.basename(sp_path)}'
                  f'（{len(saved)} 条）')

    # 只有请假标注、没有电子签到表的日期：也算部分填写，其余人保持原样
    partial_dates |= set(special_map) - set(signin_map)

    # ---------- 备份（放在真正写盘之前，取消的话不留垃圾备份） ----------
    if out_path == master_path and not args.dry_run:
        bak = backup_master(master_path)
        print(f'\n[备份] 旧总表已备份到 {os.path.relpath(bak, os.path.dirname(master_path))}')

    # ---------- 写入 ----------
    stats, changes, protected, applied = fill_master(
        wb, sheet, name_col, date_cols, signin_map, out_path,
        keep=args.keep, dry_run=args.dry_run,
        partial_dates=partial_dates, specials=special_map,
        suspend_dates=suspend_final, summary_cfg=summary_cfg)

    if summary_cfg.get('enabled'):
        rep = summary_report(sheet, name_col)
        if rep:
            n, lo, hi, avg, top, low = rep
            print(f'\n[汇总] 已写入「汇总分」{n} 人：最高 {fmt_num(hi)}（{top}），'
                  f'最低 {fmt_num(lo)}（{low}），平均 {fmt_num(round(avg, 2))}')
            print(f'       设置可在「{SUMMARY_FILE}」里改，或在向导第 4 步点「修改分数 / 排序…」')

    # ---------- 汇总输出 ----------
    print('\n' + '=' * 62)
    print('填写结果汇总')
    print('=' * 62)
    for dkey in sorted(set(signin_map) | set(special_map) | set(suspend_final),
                       key=dkey_sort_key):
        st = stats[dkey]
        if dkey not in master_dkeys:
            print(f'{dkey:>12}   总表里没有这一列，未写入   '
                  f'（签到表里有 {len(signin_map.get(dkey, ()))} 人）')
            if dkey in sources:
                print(f'{"":>14}来源：{"、".join(sources[dkey])}')
            continue
        if dkey in suspend_final:
            print(f'{dkey:>12}   停课 {st["suspend"]:>3} 人'
                  + (f'   （保留原值 {st["kept"]} 个）' if st['kept'] else ''))
            continue
        line = f'{dkey:>12}   已签到 {st["yes"]:>3} 人   未签到 {st["no"]:>3} 人'
        if st['kept']:
            line += f'   （保留原值 {st["kept"]} 个）'
        if st['special']:
            line += f'   （特殊状态 {st["special"]} 个）'
        print(line)
        if dkey in sources:
            print(f'{"":>14}来源：{"、".join(sources[dkey])}')

    # —— 本次写入的特殊状态
    if applied:
        n_sp = sum(len(v) for v in applied.values())
        print(f'\n[特殊状态] 已写入 {n_sp} 条（请假 / 事假 / 病假 …）：')
        for dkey in sorted(applied, key=dkey_sort_key):
            for nm, st in applied[dkey]:
                print(f'        {dkey}  {nm} = {st}')

    no_data = sorted(master_dkeys - set(signin_map) - set(suspend_final),
                     key=dkey_sort_key)
    if no_data and not args.dates:
        print(f'\n[提示] 以下日期没有签到表，保持原样未动：{"、".join(no_data)}')
    if suspend_final:
        print(f'\n[停课] 已整列标记：{"、".join(sorted(suspend_final, key=dkey_sort_key))}')

    # —— 特殊记录台账（补签 / 请假类）
    if not args.no_special_file:
        print_special_report(ledger, led_makeup, led_special, led_unknown,
                             led_conflicts, merged_for_ledger)

    # ---------- 防错报告 ----------
    print('\n' + '-' * 62)
    print('防错检查')
    print('-' * 62)

    # —— 覆盖提醒：总表里已有的值会被改写时，逐条列出来
    n_changed = sum(len(v) for v in changes.values())
    if n_changed:
        print(f'\n[覆盖提醒] 有 {n_changed} 个已有单元格会被改写，请确认：')
        for dkey in sorted(changes, key=dkey_sort_key):
            items = changes[dkey]
            loss = [x for x in items if x[1] == '已签到' and x[2] == '未签到']
            gain = [x for x in items if x not in loss]
            if loss:
                names = '、'.join(n for n, _, _ in loss[:15])
                if len(loss) > 15:
                    names += f' …等 {len(loss)} 人'
                print(f'        ! {dkey}：{len(loss)} 人 由"已签到"变成"未签到"')
                print(f'          {names}')
                print('          （多半是缺了当天的签到表，或是你手工补签的人；')
                print('            别急着覆盖 —— 走向导会自动保留，命令行请加 --keep-manual）')
            if gain:
                names = '、'.join(n for n, _, _ in gain[:15])
                if len(gain) > 15:
                    names += f' …等 {len(gain)} 人'
                print(f'        · {dkey}：{len(gain)} 人 由"未签到"补正为"已签到"')
                print(f'          {names}')
    else:
        print('\n[覆盖提醒] 没有已有数据被改写。')

    # —— 手工特殊标记（请假/迟到…）：脚本只写"已签到/未签到"，其余一律原样保留
    if protected:
        n_prot = sum(len(v) for v in protected.values())
        print(f'\n[原样保留] 检测到你手工填的 {n_prot} 个特殊标记，脚本不会覆盖它们：')
        for dkey in sorted(protected, key=dkey_sort_key):
            for nm, val in protected[dkey]:
                print(f'        {dkey}  {nm} = {val!r}')
    else:
        if special_map:
            print('\n[原样保留] 特殊标记已由台账统一管理（见上方「特殊记录台账」）。')
        else:
            print('\n[原样保留] 总表里没有手工填的特殊标记。')

    if use_gui:
        print('\n[姓名核对] 已在向导中逐条确认完毕。')
    else:
        n_alias = sum(len(v) for v in alias_all.values())
        if n_alias:
            print(f'\n[容错匹配] 共 {n_alias} 人（只错/漏 1 个字，且在总表中唯一）：')
            for dkey in sorted(alias_all, key=dkey_sort_key):
                for src, dst in sorted(alias_all[dkey].items()):
                    print(f'        {dkey}  {src}  →  {dst}')
        else:
            print('\n[容错匹配] 无需容错，全部姓名完全一致。')

        if ambiguous_all:
            print('\n[有歧义·未自动匹配] 以下姓名有多个可能的人，已按"未签到"处理，请人工确认：')
            for dkey in sorted(ambiguous_all, key=dkey_sort_key):
                for n, cands in sorted(ambiguous_all[dkey].items()):
                    print(f'        {dkey}  {n}  →  候选：{"、".join(cands)}')

        if unresolved_all:
            print('\n[未匹配] 以下姓名在总表里找不到（连容错也匹配不上），已按"未签到"处理：')
            for dkey in sorted(unresolved_all, key=dkey_sort_key):
                print(f'        {dkey}  ' + '、'.join(unresolved_all[dkey]))

    if problems:
        print('\n[数据问题] 需要你人工核对：')
        for p in problems:
            print(f'        · {p}')

    # ---------- 一致性自检 ----------
    print('\n' + '-' * 62)
    print('一致性自检')
    print('-' * 62)
    ok = True
    for dkey in sorted(set(signin_map) | set(special_map) | set(suspend_final),
                       key=dkey_sort_key):
        st = stats[dkey]
        if dkey not in master_dkeys:
            print(f'  – {dkey:>12}  总表无此列，未写入')
            continue
        if dkey in suspend_final:
            total = st['suspend'] + st['kept']
            flag = '✓' if total == master_rows else '✗'
            if total != master_rows:
                ok = False
            print(f'  {flag} {dkey:>12}  停课 {st["suspend"]} + 保留 {st["kept"]} '
                  f'= {total}  /  总表 {master_rows} 人')
            continue
        if dkey in partial_dates:
            print(f'  – {dkey:>12}  部分填写（没有电子签到表，只标了补签/请假，'
                  f'其余保持原样）：已签到 {st["yes"]} + 特殊 {st["special"]}')
            continue
        total = (st['yes'] + st['no'] + st['kept']
                 + st['special'] + st['suspend'])
        flag = '✓' if total == master_rows else '✗'
        if total != master_rows:
            ok = False
        extra = f'（其中特殊状态 {st["special"]}）' if st['special'] else ''
        print(f'  {flag} {dkey:>12}  已签到+未签到+保留+特殊 = {total}  /  '
              f'总表 {master_rows} 人{extra}')
    if not ok:
        print('  [警告] 存在行数不一致，请检查总表是否有空姓名行或合并单元格。')

    if args.dry_run:
        print('\n（--dry-run：只预览，未写入任何文件）')
    else:
        print(f'\n已保存：{out_path}')
    if args.keep:
        print('（--keep 已开启：总表中原有的非空单元格未被覆盖）')


if __name__ == '__main__':
    main()
