# -*- coding: utf-8 -*-
"""BOM 二供识别工具（单文件版 v2.1）
================================================================
任意 BOM + 最新采购订单表  ->  输出「硬件 / 非硬件 / 总览」三个 sheet 的二供识别结果。

识别规则
--------
1. 硬件 = PCBA 及其全部下级物料（PCBA 子树）
     · PCBA（贴片总成）/ PCB（裸板）-> 列出 供应商1 / 供应商2
     · 其余硬件电子料（电阻/电容/IC…）-> 供应商列留空，只判「是否有替代料」
2. 非硬件 = 其余全部行 -> 四列全留：本项目是否有二供/替代料 | 备注 | 供应商1 | 供应商2
3. 供应商取值：按下单日期倒序回溯
     · 供应商1 = 最近一次下单的供应商
     · 供应商2 = 倒序中第一家不同的供应商；没有则留空；从未下单则「无采购记录」
4. 备注（非硬件；口径以《二供识别规则.xlsx》为准）
     · 有两个供应商 -> 「已验证」
     · 没有二供（供应商家数 < 2）-> 依次查：
          ① 供应商表：命中该单供供应商（如 -> 「开模件」）
          ② 料号表  ：按料号前缀（品类代码）最长匹配（如 1AC*/1PA* -> 「选型前置」）
          ③ 历史知识库兜底；仍无 -> 留空
5. 跳过（整体留空，不识别）
     · 料号以 4 开头 + 规格含「电池」+ 下有字母开头的子项  -> 电池总成
     · 料号「-」前部分超过 7 位                          -> 成品/半成品顶层码
6. 公共列仅保留：行号 展开级别 料品编码 子项类型 料品名称 规格 单位名称 标准用量 生效日期
7. 输出格式：列宽 + 每格字体/对齐/边框/填充全部沿用输入 BOM 原表（不套用自己的表头样式）
     · 新增的四列套用原表「料品名称」列的单元格样式，列宽单独给定
8. 标色：仅「硬件」sheet 把判定结果为「否」的整行标黄；「非硬件」sheet 不着色

打包 EXE
--------
本文件不依赖任何同目录 .py 文件，可直接：
    pyinstaller -F -w BOM二供识别工具.py
若同目录存在 part_prefixes.json / remark_rules.json / remark_library.json /
second_source_config.json，会作为可选项覆盖内置默认，删掉也能跑。
"""
import json
import os
import queue
import re
import sys
import threading
import time
import traceback
import warnings
from copy import copy as _copy
from datetime import date, datetime, timedelta

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# ---------------------------------------------------------------- 运行环境
# pythonw.exe（无控制台）下 sys.stdout / sys.stderr 为 None，任何 print 都可能触发
# AttributeError 导致窗口一闪就没。这里先兜底成空流。
if sys.stdout is None:
    sys.stdout = open(os.devnull, 'w', encoding='utf-8')
if sys.stderr is None:
    sys.stderr = open(os.devnull, 'w', encoding='utf-8')

# 冻结（PyInstaller）后以 exe 所在目录为工作目录，网络/拖放等资源取 _MEIPASS
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
    RESOURCE_DIR = getattr(sys, '_MEIPASS', BASE_DIR)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    RESOURCE_DIR = BASE_DIR

APP_TITLE = 'BOM 二供识别工具'
CONFIG_FILE = os.path.join(BASE_DIR, 'second_source_config.json')

# Windows 高 DPI 感知
try:
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# ================================================================ 内置配置
# 以下均可在同目录放同名 json 覆盖；没有 json 也能独立运行。

# 企业物料编码前缀库（BOM 中出现的料号前缀）
BUILTIN_PART_PREFIXES = [
    '1ACAD', '1ACBM', '1ACCR', '1ACDE', '1ACDG', '1ACGE', '1ACGT', '1ACMC',
    '1ACME', '1ACMS', '1ACPM', '1ACSC', '1ACSE', '1ACSP', '1ACTR',
    '1PACA', '1PACE', '1PACN', '1PALC', '1PAMA', '1PAPC', '1PAQT', '1PARE',
    '1PARF', '1PARY', '1PASW', '1PATM',
    '2PCB0', '2PCBA', '2PCBO',
    '3EQAB', '3EQAC', '3EQAS', '3EQCA', '3EQCC', '3EQCD', '3EQCM', '3EQCT',
    '3EQEM', '3EQET', '3EQEW', '3EQFS', '3EQHC', '3EQPW', '3EQTG',
    '3SYBU', '3SYEE', '3SYFA', '3SYQF', '3SYSE', '3SYSF', '3SYSG', '3SYSP', '3SYSS',
    '4ACF0', '4BAPA', '4CACL',
    '5PMAS', '5PMPA',
    '5STAS', '5STFA', '5STMD', '5STPA', '5STPT', '5STTM',
    '5WRPY', '5WRWM',
]

# 备注状态模板（remark_rules.json 可覆盖）
BUILTIN_REMARK_RULES = {
    'has_second': '',
    'alt_only': '本项目已有替代料：{alt}',
    'only_one': '仅识别到一家供应商（{s1}），本项目暂无二供/替代料',
    'no_po': '采购订单库中未检索到该料号的下单记录',
    'not_target': '',
    'hw_alt': '本项目已有替代料：{alt}',
    'hw_no_alt': '本项目暂无替代料',
}

# ---- 备注规则表（《二供识别规则.xlsx》，2026-09 版；以该表为准）
# 用法：仅当「没有二供」（供应商家数 < 2）时才填备注，顺序为
#   ① 供应商表：单供的那家供应商命中 -> 用表中文案（开模件）
#   ② 料号表  ：按料号前缀（品类代码）最长匹配 -> 用该品类文案
#   ③ 都未命中 -> 回退历史知识库；仍无 -> 留空
BUILTIN_SUPPLIER_REMARKS = {
    '苏州浩博电子科技有限公司': '开模件',
    '苏州普莱斯特模塑科技有限公司': '开模件',
    '安徽壹太电气有限公司': '开模件',
    '昆山维诺电子科技有限公司': '开模件',
}

# 品类代码（料号前缀） -> 没有二供时备注栏文案；空字符串表示明确不填
BUILTIN_CATEGORY_REMARKS = {
    '1ACAD01': '选型前置',
    '1ACAD02': '选型前置',
    '1ACAD03': '选型前置',
    '1ACAD04': '选型前置',
    '1ACAD05': '选型前置',
    '1ACAD06': '选型前置',
    '1ACBM': '选型前置',
    '1ACBM01': '选型前置',
    '1ACBM02': '选型前置',
    '1ACCR': '选型前置',
    '1ACCR01': '选型前置',
    '1ACCR02': '选型前置',
    '1ACCR03': '选型前置',
    '1ACCR04': '选型前置',
    '1ACDE': '选型前置',
    '1ACDE01': '选型前置',
    '1ACDE02': '选型前置',
    '1ACDE03': '选型前置',
    '1ACDE04': '选型前置',
    '1ACDE05': '选型前置',
    '1ACDE06': '选型前置',
    '1ACDE07': '选型前置',
    '1ACDE08': '选型前置',
    '1ACDG': '选型前置',
    '1ACDG01': '选型前置',
    '1ACDG02': '选型前置',
    '1ACDG03': '选型前置',
    '1ACGE': '选型前置',
    '1ACGE01': '选型前置',
    '1ACGE02': '选型前置',
    '1ACGT': '选型前置',
    '1ACGT01': '选型前置',
    '1ACGT02': '选型前置',
    '1ACMC': '选型前置',
    '1ACMC01': '选型前置',
    '1ACME': '选型前置',
    '1ACME01': '选型前置',
    '1ACME02': '选型前置',
    '1ACMS': '选型前置',
    '1ACMS01': '选型前置',
    '1ACMS02': '选型前置',
    '1ACMS03': '选型前置',
    '1ACMS04': '选型前置',
    '1ACMS05': '选型前置',
    '1ACPM': '选型前置',
    '1ACPM01': '选型前置',
    '1ACPM02': '选型前置',
    '1ACPM03': '选型前置',
    '1ACPM04': '选型前置',
    '1ACPM05': '选型前置',
    '1ACPM06': '选型前置',
    '1ACSC': '选型前置',
    '1ACSC01': '选型前置',
    '1ACSE': '选型前置',
    '1ACSE01': '选型前置',
    '1ACSE02': '选型前置',
    '1ACSE03': '选型前置',
    '1ACSP': '选型前置',
    '1ACSP01': '选型前置',
    '1ACSP02': '选型前置',
    '1ACSP03': '选型前置',
    '1ACSP04': '选型前置',
    '1ACSP05': '选型前置',
    '1ACSP06': '选型前置',
    '1ACSP07': '选型前置',
    '1ACTR': '选型前置',
    '1ACTR01': '选型前置',
    '1PACA': '选型前置',
    '1PACA01': '选型前置',
    '1PACA02': '选型前置',
    '1PACA03': '选型前置',
    '1PACA04': '选型前置',
    '1PACA05': '选型前置',
    '1PACE': '选型前置',
    '1PACE01': '选型前置',
    '1PACE02': '选型前置',
    '1PACE03': '选型前置',
    '1PACE04': '选型前置',
    '1PACE05': '选型前置',
    '1PACN': '选型前置',
    '1PACN01': '选型前置',
    '1PACN02': '选型前置',
    '1PACN03': '选型前置',
    '1PACN04': '选型前置',
    '1PALC': '选型前置',
    '1PALC01': '选型前置',
    '1PAMA': '选型前置',
    '1PAMA01': '选型前置',
    '1PAMA02': '选型前置',
    '1PAMA03': '选型前置',
    '1PAMA04': '选型前置',
    '1PAMA05': '选型前置',
    '1PAMA06': '选型前置',
    '1PAMA07': '选型前置',
    '1PAMA08': '选型前置',
    '1PAPC': '选型前置',
    '1PAPC01': '选型前置',
    '1PAPC02': '选型前置',
    '1PAPC03': '选型前置',
    '1PAPC04': '选型前置',
    '1PAQT': '选型前置',
    '1PAQT01': '选型前置',
    '1PAQT02': '选型前置',
    '1PAQT03': '选型前置',
    '1PAQT04': '选型前置',
    '1PAQT05': '选型前置',
    '1PAQT06': '选型前置',
    '1PAQT07': '选型前置',
    '1PARE': '选型前置',
    '1PARE01': '选型前置',
    '1PARE02': '选型前置',
    '1PARE03': '选型前置',
    '1PARE04': '选型前置',
    '1PARE05': '选型前置',
    '1PARE06': '选型前置',
    '1PARF': '选型前置',
    '1PARF01': '选型前置',
    '1PARF02': '选型前置',
    '1PARF03': '选型前置',
    '1PARF04': '选型前置',
    '1PARF05': '选型前置',
    '1PARF06': '选型前置',
    '1PARY': '选型前置',
    '1PARY01': '选型前置',
    '1PARY02': '选型前置',
    '1PASW': '选型前置',
    '1PASW01': '选型前置',
    '1PASW02': '选型前置',
    '1PASW03': '选型前置',
    '1PASW04': '选型前置',
    '1PATM': '选型前置',
    '1PATM01': '选型前置',
    '1PATM02': '选型前置',
    '2PCB0': '',
    '2PCB001': '',
    '2PCBA': '',
    '2PCBA01': '',
    '3EQAB': '选型前置',
    '3EQAB01': '选型前置',
    '3EQAC': '选型前置',
    '3EQAC01': '选型前置',
    '3EQAS': '选型前置',
    '3EQAS01': '选型前置',
    '3EQAS02': '选型前置',
    '3EQAS03': '选型前置',
    '3EQCA': '未验证，转产前需要验证',
    '3EQCA01': '未验证，转产前需要验证',
    '3EQCA02': '未验证，转产前需要验证',
    '3EQCC': '未验证，转产前需要验证',
    '3EQCC01': '未验证，转产前需要验证',
    '3EQCC02': '未验证，转产前需要验证',
    '3EQCD': '未验证，转产前需要验证',
    '3EQCD01': '未验证，转产前需要验证',
    '3EQCD02': '未验证，转产前需要验证',
    '3EQCM': '未验证，转产前需要验证',
    '3EQCM01': '未验证，转产前需要验证',
    '3EQCM02': '未验证，转产前需要验证',
    '3EQCT': '选型前置',
    '3EQCT01': '选型前置',
    '3EQCT02': '选型前置',
    '3EQEM': '选型前置',
    '3EQEM01': '选型前置',
    '3EQEM02': '选型前置',
    '3EQEM03': '选型前置',
    '3EQEM04': '选型前置',
    '3EQEM05': '选型前置',
    '3EQEM06': '选型前置',
    '3EQEM07': '选型前置',
    '3EQEM08': '选型前置',
    '3EQEM09': '选型前置',
    '3EQEM10': '选型前置',
    '3EQEM11': '选型前置',
    '3EQEM12': '选型前置',
    '3EQEM13': '选型前置',
    '3EQEM14': '选型前置',
    '3EQET': '选型前置',
    '3EQET01': '选型前置',
    '3EQEW': '转产前可不验证，转产后如有验证需求需配合验证。',
    '3EQEW01': '转产前可不验证，转产后如有验证需求需配合验证。',
    '3EQEW02': '转产前可不验证，转产后如有验证需求需配合验证。',
    '3EQEW03': '转产前可不验证，转产后如有验证需求需配合验证。',
    '3EQFS': '选型前置',
    '3EQFS01': '选型前置',
    '3EQFS02': '选型前置',
    '3EQFS03': '选型前置',
    '3EQFS04': '选型前置',
    '3EQFS05': '选型前置',
    '3EQFS06': '选型前置',
    '3EQFS07': '选型前置',
    '3EQFS08': '选型前置',
    '3EQHC': '未验证，转产前需要验证',
    '3EQHC01': '未验证，转产前需要验证',
    '3EQHC02': '未验证，转产前需要验证',
    '3EQPW': '选型前置',
    '3EQPW01': '选型前置',
    '3EQPW02': '选型前置',
    '3EQPW03': '选型前置',
    '3EQPW04': '选型前置',
    '3EQPW05': '选型前置',
    '3EQPW06': '选型前置',
    '3EQPW07': '选型前置',
    '3EQPW08': '选型前置',
    '3EQPW09': '选型前置',
    '3EQPW10': '选型前置',
    '3EQPW11': '选型前置',
    '3EQPW12': '选型前置',
    '3EQPW13': '选型前置',
    '3EQPW14': '选型前置',
    '3EQPW15': '选型前置',
    '3EQTG': '未验证，转产前需要验证',
    '3EQTG01': '未验证，转产前需要验证',
    '3EQTG02': '未验证，转产前需要验证',
    '3SYBU': '选型前置',
    '3SYBU01': '选型前置',
    '3SYBU02': '选型前置',
    '3SYBU03': '选型前置',
    '3SYBU04': '选型前置',
    '3SYEE': '选型前置',
    '3SYEE01': '选型前置',
    '3SYEE02': '选型前置',
    '3SYEE03': '选型前置',
    '3SYFA': '选型前置',
    '3SYFA01': '选型前置',
    '3SYFA02': '选型前置',
    '3SYQF': '选型前置',
    '3SYQF01': '选型前置',
    '3SYQF02': '选型前置',
    '3SYQF03': '选型前置',
    '3SYQF04': '选型前置',
    '3SYSE': '选型前置',
    '3SYSE01': '选型前置',
    '3SYSE02': '选型前置',
    '3SYSE03': '选型前置',
    '3SYSE04': '选型前置',
    '3SYSE05': '选型前置',
    '3SYSE06': '选型前置',
    '3SYSE07': '选型前置',
    '3SYSE08': '选型前置',
    '3SYSE09': '选型前置',
    '3SYSE10': '选型前置',
    '3SYSE11': '选型前置',
    '3SYSE12': '选型前置',
    '3SYSE13': '选型前置',
    '3SYSF': '选型前置',
    '3SYSF01': '选型前置',
    '3SYSG': '选型前置',
    '3SYSG01': '选型前置',
    '3SYSG02': '选型前置',
    '3SYSP': '选型前置',
    '3SYSP01': '选型前置',
    '3SYSP02': '选型前置',
    '3SYSS': '选型前置',
    '3SYSS01': '选型前置',
    '4CACL': '选型前置',
    '4CACL01': '选型前置',
    '5PMAS': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5PMAS01': '未验证，转产前需要验证',
    '5PMAS02': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5PMAS03': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5PMPA': '未验证，转产前需要验证',
    '5PMPA01': '未验证，转产前需要验证',
    '5PMPA02': '未验证，转产前需要验证',
    '5PMPA03': '未验证，转产前需要验证',
    '5PMPA04': '未验证，转产前需要验证',
    '5PMPA05': '开模件',
    '5PMPA06': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5PMPA07': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5PMPA08': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5PMPA09': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5PMPA10': '未验证，转产前需要验证',
    '5STAS': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STAS01': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STAS05': '未验证，转产前需要验证',
    '5STAS08': '未验证，转产前需要验证',
    '5STAS09': '选型前置',
    '5STAS11': '转产前可不验证，转产后如有验证需求需配合验证。',
    '5STAS13': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA01': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA02': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA03': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA04': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA05': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA06': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA07': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA08': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STFA09': '转产前可不验证，转产后如有验证需求平台需配合验证。',
    '5STMD': '未验证，转产前需要验证',
    '5STMD01': '未验证，转产前需要验证',
    '5STMD02': '未验证，转产前需要验证',
    '5STMD03': '未验证，转产前需要验证',
    '5STMD04': '未验证，转产前需要验证',
    '5STMD05': '未验证，转产前需要验证',
    '5STMD06': '未验证，转产前需要验证',
    '5STMD07': '未验证，转产前需要验证',
    '5STMD08': '未验证，转产前需要验证',
    '5STMD09': '未验证，转产前需要验证',
    '5STMD10': '未验证，转产前需要验证',
    '5STPA': '未验证，转产前需要验证',
    '5STPA01': '未验证，转产前需要验证',
    '5STPA02': '未验证，转产前需要验证',
    '5STPA03': '未验证，转产前需要验证',
    '5STPA04': '未验证，转产前需要验证',
    '5STPT': '未验证，转产前需要验证',
    '5STPT01': '未验证，转产前需要验证',
    '5STPT02': '未验证，转产前需要验证',
    '5STPT03': '未验证，转产前需要验证',
    '5STPT04': '未验证，转产前需要验证',
    '5STPT05': '未验证，转产前需要验证',
    '5STPT06': '未验证，转产前需要验证',
    '5STTM': '未验证，转产前需要验证',
    '5STTM01': '选型前置',
    '5STTM02': '未验证，转产前需要验证',
    '5STTM03': '未验证，转产前需要验证',
    '5STTM04': '选型前置',
    '5STTM05': '未验证，转产前需要验证',
    '5STTM06': '未验证，转产前需要验证',
    '5TATA01': '未验证，转产前需要验证',
    '5WRPY': '未验证，转产前需要验证',
    '5WRPY01': '未验证，转产前需要验证',
    '5WRPY02': '未验证，转产前需要验证',
    '5WRPY03': '未验证，转产前需要验证',
    '5WRPY04': '未验证，转产前需要验证',
    '5WRWM': '未验证，转产前需要验证',
    '5WRWM01': '未验证，转产前需要验证',
    '5WRWM02': '未验证，转产前需要验证',
    'BPRHP': '',
    'BSTEL': '',
}

# 前缀按长度倒序，保证最长匹配优先
CATEGORY_PREFIXES_DESC = sorted(BUILTIN_CATEGORY_REMARKS, key=len, reverse=True)

DEFAULT_TWO_SUPPLIER_REMARK = '已验证'

# 备注知识库（由历史二供情况核实表抽取；remark_library.json 可覆盖）
BUILTIN_REMARK_LIBRARY = {
    'by_code': {
        '1ACBM0100001': '保留ADBMS1818ASWAZ-RL',
        '1ACDE0100019': '重复物料，推荐使用1ACDE01-00051',
        '1ACDG0100001': '推荐1ACDG01-20001',
        '1ACME0100024': '1ACME01-00024物料已于2023.09.14日解除物料隔离，原厂更新软件代码。',
        '1ACME0100036': '库存MPN  GD25Q64ESJGR',
        '1ACMS0200011': '高压电源板Q4/Q5故障率高的问题，禁用。 其他功能的电路可以使用',
        '1ACPM0200045': '重复物料：1ACPM02-00017',
        '1PACA0100114': '多品牌',
        '1PACN0100019': '选型前置',
        '1PACN0100021': '选型前置',
        '1PACN0100042': '选型前置',
        '1PACN0100043': '选型前置',
        '1PACN0100065': '选型前置',
        '1PACN0100066': '选型前置',
        '1PACN0200016': '选型前置',
        '1PACN0200017': '选型前置',
        '1PACN0200019': '选型前置',
        '1PACN0200020': '选型前置',
        '1PACN0220000': '选型前置',
        '1PACN0220010': '选型前置',
        '1PACN0300032': '选型前置',
        '1PACN0300033': '选型前置',
        '1PACN0300049': '选型前置',
        '1PACN0300064': '选型前置',
        '1PACN0300065': '选型前置',
        '1PACN0300077': '选型前置',
        '1PACN0300078': '选型前置',
        '1PACN0320030': '选型前置',
        '1PACN0320031': '选型前置',
        '1PACN0320054': '选型前置',
        '1PACN0320055': '选型前置',
        '1PACN0320057': '选型前置',
        '1PACN0320058': '选型前置',
        '1PACN0420002': '选型前置',
        '1PAPC0100032': '选型前置',
        '1PAPC0100039': '选型前置',
        '1PAPC0100040': '选型前置',
        '1PAPC0120004': '选型前置',
        '1PAPC0120005': '选型前置',
        '1PAPC0120006': '选型前置',
        '1PAPC0120007': '选型前置',
        '1PAPC0120008': '选型前置',
        '1PAPC0120009': '选型前置',
        '1PAPC0120010': '选型前置',
        '1PAPC0120011': '选型前置',
        '1PAPC0120013': '选型前置',
        '1PAPC0220002': '选型前置',
        '1PAPC0300046': '选型前置',
        '1PAPC0300052': '选型前置',
        '1PAPC0320000': '选型前置',
        '1PAPC0320013': '选型前置',
        '1PAPC0320018': '选型前置',
        '1PAPC0320021': '选型前置',
        '1PAPC0320023': '选型前置',
        '1PAPC0400012': '选型前置',
        '1PAPC0400014': '选型前置',
        '1PAPC0400018': '选型前置',
        '1PAPC0400023': '选型前置',
        '1PAQT0100048': '温度保险丝',
        '1PARE0100212': '后续全局替代导入',
        '1PASW0320002': 'H 5.0mm',
        '1PATM0100005': '不可豁免',
        '1PATM0120000': '不可豁免',
        '1PATM0200012': '不可豁免',
        '1PATM0200020': '不可豁免',
        '1PATM0200021': '不可豁免',
        '1PATM0200022': '不可豁免',
        '1PATM0200027': '不可豁免',
        '1PATM0200028': '不可豁免',
        '1PATM0200029': '不可豁免',
        '1PATM0200030': '不可豁免',
        '1PATM0200032': '不可豁免',
        '1PATM0200034': '不可豁免',
        '1PATM0200035': '不可豁免',
        '1PATM0200043': '不可豁免',
        '1PATM0200048': '不可豁免',
        '1PATM0200049': '不可豁免',
        '1PATM0200050': '不可豁免',
        '1PATM0200059': '不可豁免',
        '1PATM0200063': '不可豁免',
        '1PATM0200073': '不可豁免',
        '1PATM0200075': '不可豁免',
        '1PATM0200077': '不可豁免',
        '1PATM0220011': '不可豁免',
        '1PATM0220012': '不可豁免',
        '2PCBA0120194': '选型前置',
        '3EQAS0200003': '不可豁免',
        '3EQAS0300033': '不可豁免',
        '3EQEM1000004': '选型前置',
        '3EQEM1020003': '选型前置',
        '3EQEW0100007': '不可豁免',
        '3EQEW0200003': '不可豁免',
        '3EQEW0200004': '不可豁免',
        '3EQEW0200005': '不可豁免',
        '3EQEW0200006': '不可豁免',
        '3EQEW0200020': '不可豁免',
        '3EQEW0200023': '不可豁免',
        '3EQEW0200024': '不可豁免',
        '3EQEW0200025': '不可豁免',
        '3EQEW0200026': '不可豁免',
        '3EQEW0200027': '不可豁免',
        '3EQFS0200011': '选型前置',
        '3EQFS0200014': '不可豁免',
        '3EQFS0200020': '不可豁免',
        '3EQFS0200021': '不可豁免',
        '3EQFS0200022': '不可豁免',
        '3EQFS0200023': '不可豁免',
        '3EQFS0200024': '不可豁免',
        '3EQFS0200025': '不可豁免',
        '3EQFS0200026': '不可豁免',
        '3EQFS0200027': '不可豁免',
        '3EQFS0200028': '不可豁免',
        '3EQFS0200029': '不可豁免',
        '3EQFS0200030': '不可豁免',
        '3EQFS0300005': '不可豁免',
        '3EQFS0300009': '不可豁免',
        '3EQFS0300023': '不可豁免',
        '3EQFS0300027': '不可豁免',
        '3EQFS0320015': '选型前置',
        '3EQFS0500007': '不可豁免',
        '3EQFS0600007': '不可豁免',
        '3EQFS0600008': '不可豁免',
        '3EQPW0100016': '不可豁免',
        '3EQPW0300025': '选型前置',
        '3EQPW0620017': '不可豁免',
        '3SYBU0100012': '不可豁免',
        '3SYBU0100014': '不可豁免',
        '3SYBU0300006': '不可豁免',
        '3SYBU0300007': '不可豁免',
        '3SYBU0300008': '不可豁免',
        '3SYEE0100032': '选型前置',
        '3SYEE0100033': '选型前置',
        '3SYEE0200044': '选型前置',
        '3SYFA0220004': '不可豁免',
        '3SYQF0100034': '选型前置',
        '3SYQF0200059': '选型前置',
        '3SYQF0200060': '选型前置',
        '3SYQF0200061': '选型前置',
        '3SYQF0200062': '选型前置',
        '3SYQF0200063': '选型前置',
        '3SYSE0220000': '选型前置',
        '3SYSE0820000': '选型前置',
        '3SYSG0100003': '不可豁免',
        '3SYSP0100001': '选型前置',
        '3SYSS0100005': '选型前置',
        '4AAA0KD20000': '选型前置',
        '4ACEHBJ20000': '选型前置',
        '4ACF0AJ20000': '选型前置',
        '4CACL0120008': '选型前置',
        '5PMAS0100002': '不可豁免',
        '5PMAS0300017': '可豁免',
        '5PMAS0320001': '转产前可不验证，转产后如有验证需求再验证',
        '5PMPA0120025': '已验证',
        '5PMPA0420048': '待办验证',
        '5PMPA0420066': '不可豁免',
        '5PMPA0420109': '不可豁免',
        '5PMPA0500164': '不可豁免',
        '5PMPA0520028': '不可豁免',
        '5PMPA0520029': '待办验证',
        '5PMPA0520044': '选型前置',
        '5PMPA0520045': '选型前置',
        '5PMPA0520078': '不可豁免',
        '5PMPA0620002': '可豁免',
        '5PMPA0620015': '转产前可不验证，转产后如有验证需求再验证',
        '5PMPA0700043': '可豁免',
        '5PMPA0700440': '可豁免',
        '5PMPA0720082': '可豁免',
        '5PMPA0720086': '可豁免',
        '5PMPA0720138': '不可豁免',
        '5PMPA0720176': '可豁免',
        '5PMPA0720179': '可豁免',
        '5PMPA0720192': '转产前可不验证，转产后如有验证需求再验证',
        '5PMPA0720206': '转产前可不验证，转产后如有验证需求再验证',
        '5PMPA0820052': '可豁免',
        '5PMPA0820076': '可豁免',
        '5PMPA0820083': '转产前可不验证，转产后如有验证需求再验证',
        '5PMPA0820084': '待办验证',
        '5PMPA0900119': '可豁免',
        '5PMPA0900122': '不可豁免',
        '5PMPA0900123': '不可豁免',
        '5PMPA0920019': '不可豁免',
        '5PMPA0920024': '转产前可不验证，转产后如有验证需求再验证',
        '5PMPA1020023': '不可豁免',
        '5PMPA1020026': '待办验证',
        '5STAS0100003': '转产前可不验证，转产后如有验证需求平台验证',
        '5STAS0100005': '转产前可不验证，转产后如有验证需求平台验证',
        '5STAS0100011': '可豁免',
        '5STAS0500146': '正在安排供应商送样，项目反馈预计8/15前验证完成',
        '5STAS0520161': '正在安排供应商送样，项目反馈预计8/15前验证完成',
        '5STAS0520162': '开模件',
        '5STAS0520172': '正在安排供应商送样，项目反馈预计8/15前验证完成',
        '5STAS0520173': '待办验证',
        '5STAS0520174': '待办验证',
        '5STAS0520210': '不可豁免',
        '5STAS0520298': '已验证',
        '5STAS0520319': '选型前置',
        '5STAS0520321': '不可豁免',
        '5STAS0820113': '不可豁免',
        '5STAS0820274': '不可豁免',
        '5STAS0820290': '不可豁免',
        '5STAS0820291': '待办验证',
        '5STAS0820292': '待办验证',
        '5STAS0820400': '不可豁免',
        '5STAS0820458': '不可豁免',
        '5STAS0820503': '不可豁免',
        '5STAS0820514': '待办验证',
        '5STAS0820617': '正在安排供应商送样，项目反馈预计8/15前验证完成',
        '5STAS0820619': '正在安排供应商送样，项目反馈预计8/15前验证完成',
        '5STAS0900019': '选型前置',
        '5STAS0920004': '选型前置',
        '5STAS0920005': '选型前置',
        '5STAS1120021': '未验证，无二供请购',
        '5STAS1120030': '未验证，无二供请购',
        '5STAS1120031': '未验证，无二供请购',
        '5STAS1120032': '未验证，无二供请购',
        '5STAS1200009': '选型前置',
        '5STAS1300015': '平台已验证',
        '5STAS1300016': '平台已验证',
        '5STAS1320007': '平台替代',
        '5STAS1320008': '平台替代',
        '5STAS1320020': '平台替代',
        '5STAS1320021': '平台替代',
        '5STAS1400015': '选型前置',
        '5STAS1400020': '平台替代',
        '5STAS1400029': '选型前置',
        '5STAS1420002': '选型前置',
        '5STAS1420006': '转产前可不验证，平台验证',
        '5STAS1900001': '不可豁免',
        '5STAS1900002': '不可豁免',
        '5STAS1900003': '不可豁免',
        '5STAS1900007': '不可豁免',
        '5STAS2000001': '不可豁免',
        '5STAS2000002': '不可豁免',
        '5STAS2400002': '可豁免',
        '5STFA0100010': '可豁免',
        '5STFA0100019': '可豁免',
        '5STFA0100034': '可豁免',
        '5STFA0100036': '已验证',
        '5STFA0100046': '可豁免',
        '5STFA0100050': '已有二供',
        '5STFA0100052': '可豁免',
        '5STFA0100057': '可豁免',
        '5STFA0100064': '转产前可不验证，平台验证',
        '5STFA0100065': '可豁免',
        '5STFA0100075': '可豁免',
        '5STFA0100077': '可不验证',
        '5STFA0100091': '可豁免',
        '5STFA0100094': '可豁免',
        '5STFA0100117': '转产前可不验证，平台验证',
        '5STFA0100118': '转产前可不验证，平台验证',
        '5STFA0100119': '转产前可不验证，平台验证',
        '5STFA0100120': '转产前可不验证，平台验证',
        '5STFA0100131': '转产前可不验证，转产后如有验证需求平台验证',
        '5STFA0100143': '可豁免',
        '5STFA0100171': '已有二供',
        '5STFA0100173': '不可豁免',
        '5STFA0100176': '转产前可不验证，平台验证',
        '5STFA0120017': '转产前可不验证，转产后如有验证需求平台验证',
        '5STFA0200004': '已有二供',
        '5STFA0200101': '转产前可不验证，平台验证',
        '5STFA0200106': '可豁免',
        '5STFA0220012': '可豁免',
        '5STFA0220021': '可豁免',
        '5STFA0220022': '可豁免',
        '5STFA0300001': '可豁免',
        '5STFA0300003': '转产前可不验证，平台验证',
        '5STFA0300006': '可豁免',
        '5STFA0300017': '转产前可不验证，平台验证',
        '5STFA0300019': '转产前可不验证，平台验证',
        '5STFA0320003': '可豁免',
        '5STFA0700006': '转产前可不验证，转产后如有验证需求平台验证',
        '5STFA0720001': '转产前可不验证，转产后如有验证需求平台验证',
        '5STFA0800007': '可豁免',
        '5STFA0820005': '转产前可不验证，平台验证',
        '5STFA0920024': '转产前可不验证，平台验证',
        '5STMD0200468': '已有二供',
        '5STMD0220057': '已验证',
        '5STMD0220128': '不可豁免',
        '5STMD0220129': '选型前置',
        '5STMD0400002': '可豁免',
        '5STMD0920028': '已有二供',
        '5STPA0120078': '选型前置',
        '5STPA0120079': '选型前置',
        '5STPA0220007': '不可豁免',
        '5STPA0220011': '不可豁免',
        '5STPA0300013': '可豁免',
        '5STPA0420005': '开模件',
        '5STPT0100347': '开模件',
        '5STPT0120176': '已验证',
        '5STPT0120177': '已验证',
        '5STPT0120178': '已验证',
        '5STPT0120180': '已验证',
        '5STPT0120187': '已验证',
        '5STPT0120199': '计划四月底前完成二供验证。',
        '5STPT0120299': '不可豁免',
        '5STPT0120300': '不可豁免',
        '5STPT0120301': '不可豁免',
        '5STPT0120302': '不可豁免',
        '5STPT0120303': '不可豁免',
        '5STPT0120304': '不可豁免',
        '5STPT0120305': '不可豁免',
        '5STPT0120306': '选型前置',
        '5STPT0120307': '已验证',
        '5STPT0120308': '已验证',
        '5STPT0120309': '已验证',
        '5STPT0120310': '已验证',
        '5STPT0120311': '已验证',
        '5STPT0120312': '已验证',
        '5STPT0120313': '选型前置',
        '5STPT0120314': '已验证',
        '5STPT0120315': '送样中',
        '5STPT0120322': '不可豁免',
        '5STPT0120323': '不可豁免',
        '5STPT0120324': '不可豁免',
        '5STPT0200115': '开模件',
        '5STPT0200238': '选型前置',
        '5STPT0200300': '开模件',
        '5STPT0200304': '开模件',
        '5STPT0200327': '转产前可不验证，平台验证',
        '5STPT0220037': '开模件',
        '5STPT0220048': '选型前置',
        '5STPT0220057': '开模件',
        '5STPT0220082': '开模件',
        '5STPT0220083': '开模件',
        '5STPT0220088': '开模件',
        '5STPT0220090': '开模件',
        '5STPT0220092': '不可豁免',
        '5STPT0220104': '选型前置',
        '5STPT0220118': '选型前置',
        '5STPT0220119': '选型前置',
        '5STPT0220120': '选型前置',
        '5STPT0220122': '选型前置',
        '5STPT0220124': '选型前置',
        '5STPT0320060': '开模件',
        '5STPT0320085': '已验证',
        '5STPT0400328': '已验证',
        '5STPT0420357': '计划四月底前完成二供验证。',
        '5STPT0420358': '计划四月底前完成二供验证。',
        '5STPT0420502': '不可豁免',
        '5STPT0420503': '不可豁免',
        '5STPT0420504': '不可豁免',
        '5STPT0420505': '不可豁免',
        '5STPT0420506': '不可豁免',
        '5STPT0420507': '不可豁免',
        '5STPT0420508': '不可豁免',
        '5STPT0420509': '不可豁免',
        '5STPT0420510': '不可豁免',
        '5STPT0420582': '已验证',
        '5STPT0420583': '已验证',
        '5STPT0420584': '已验证',
        '5STPT0420585': '已验证',
        '5STPT0420586': '已验证',
        '5STPT0420630': '不可豁免',
        '5STPT0420631': '不可豁免',
        '5STTM0400034': '不可豁免',
        '5STTM0520000': '已验证',
        '5STTM0520001': '已验证',
        '5STTM0520002': '不可豁免',
        '5STTM0520003': '不可豁免',
        '5STTM0520004': '不可豁免',
        '5STTM0620026': '已验证',
        '5STTM0620030': '不可豁免',
        '5STTM0620033': '已验证',
        '5WRPY0100094': '不可豁免',
        '5WRPY0100097': '不可豁免',
        '5WRPY0100138': '不可豁免',
        '5WRPY0101000': '不可豁免',
        '5WRPY0101001': '不可豁免',
        '5WRPY0101102': '不可豁免',
        '5WRPY0120005': '选型前置',
        '5WRPY0120008': '已验证',
        '5WRPY0120009': '已验证',
        '5WRPY0120011': '已验证',
        '5WRPY0120012': '已验证',
        '5WRPY0120051': '不可豁免',
        '5WRPY0120290': '不可豁免',
        '5WRPY0120291': '已有二供',
        '5WRPY0120436': '正在验证旭翊克 计划四月上旬完成验证',
        '5WRPY0120437': '已验证',
        '5WRPY0120438': '已验证',
        '5WRPY0120702': '已请购，送样中',
        '5WRPY0120703': '已请购，送样中',
        '5WRPY0120704': '已请购，送样中',
        '5WRPY0120705': '已请购，送样中',
        '5WRPY0120706': '已请购，送样中',
        '5WRPY0120707': '已请购，送样中',
        '5WRPY0120708': '已请购，送样中',
        '5WRPY0120729': '不可豁免',
        '5WRPY0120730': '不可豁免',
        '5WRPY0120751': '已请购，送样中',
        '5WRPY0120783': '已验证',
        '5WRPY0201825': '不可豁免',
        '5WRPY0201828': '不可豁免',
        '5WRPY0201832': '不可豁免',
        '5WRPY0202255': '不可豁免',
        '5WRPY0202256': '不可豁免',
        '5WRPY0202257': '不可豁免',
        '5WRPY0202258': '不可豁免',
        '5WRPY0202259': '不可豁免',
        '5WRPY0202260': '不可豁免',
        '5WRPY0202261': '不可豁免',
        '5WRPY0202262': '不可豁免',
        '5WRPY0202352': '不可豁免',
        '5WRPY0202353': '不可豁免',
        '5WRPY0202354': '不可豁免',
        '5WRPY0220311': '不可豁免',
        '5WRPY0220312': '不可豁免',
        '5WRPY0220714': '已验证',
        '5WRPY0220715': '已验证',
        '5WRPY0220716': '已验证',
        '5WRPY0220861': '不可豁免',
        '5WRPY0220862': '不可豁免',
        '5WRPY0221174': '不可豁免',
        '5WRPY0221175': '不可豁免',
        '5WRPY0320012': '已请购，送样中',
    },
    'by_keyword': [
        {'keyword': '开模', 'remark': '开模件'},
        {'keyword': '电芯', 'remark': '电芯平台件'},
    ],
}

# 默认采购订单库（首次打开时预填；文件不存在会自动忽略）
BUILTIN_PO_LIST = [
    r'D:\工作\采购请购单\PurchaseOrder20260826上海.xlsx',
    r'D:\工作\采购请购单\PurchaseOrder20260826仪征委外.xlsx',
    r'D:\工作\采购请购单\PurchaseOrder20260826合肥.xlsx',
    r'D:\工作\采购请购单\PurchaseOrder20260826合肥委外.xlsx',
    r'D:\工作\采购请购单\PurchaseOrder20260826仪征.xlsx',
]
BUILTIN_BOM_INPUT_DIR = r'D:\工作\在研项目\M9PACK\TR5\原始数据'
BUILTIN_OUTPUT_DIR = r'D:\工作\在研项目\M9PACK\TR5'

# ================================================================ 通用常量
COL_HAS = '本项目是否有二供/替代料'
COL_REMARK = '备注'
COL_F1 = '供应商1'
COL_F2 = '供应商2'

# 第二家供应商未识别到时留空（旧版会写「无不同值」）
NO_SECOND_TEXT = ''
NO_PO_TEXT = '无采购记录'

# 输出 sheet 公共保留列（顺序即列序）
KEEP_COLS = ['行号', '展开级别', '料品编码', '子项类型', '料品名称', '规格', '单位名称', '标准用量', '生效日期']

HEADER_KEYWORDS = ['料', '编码', '编号', '单价', '数量', '规格', '名称', '单位',
                   '订单', '供应商', '厂商', '供方', '税', '金额', '单据', '日期']

CODE_HEADER_KEYS = ['料号', '料號', '物料编码', '物料编号', '料品编码', '子项编码', '存货编码',
                    '物料代码', '物料号', '品号', '零件号', '编码', '编号', '代码',
                    'partno', 'partnumber', 'mpn', 'item', 'material']
# 强特征词：命中即优先，避免把「单据编号」「订单编号」误判成料号列
CODE_STRONG_KEYS = ['料号', '料號', '料品编码', '物料编码', '物料编号', '物料代码',
                    '物料号', '品号', '零件号', '子项编码', '存货编码', '存货代码']
CODE_EXCLUDE_KEYS = ['替代', '供应商', '客户', '厂商', '单据', '订单', '请购']
CODE_LIKE_KEYS = ['编码', '代碼', '代码', '编号', '編號', 'id', 'code', 'no', '序号']
SUPPLIER_HEADER_KEYS = ['供应商名称', '供應商名稱', '供应商简称', '供应商', '供應商',
                        '厂商名称', '廠商名稱', '厂商', '供方', '供货商',
                        'supplier', 'vendor', 'maker']
DATE_HEADER_KEYS = ['下单日期', '訂單日期', '订单日期', '采购日期', '订购日期', '制单日期',
                    '单据日期', '采购订单日期', '创建日期', '建立日期', '录入日期', '业务日期',
                    '日期', 'date', 'orderdate', 'podate']

# 替代料识别用到的列名
ALT_CODE_KEYS = ['替代料物料编码', '替代料编码', '替代料料号', '替代编码', '替代料']
SUB_TYPE_KEYS = ['子项类型']
SUB_NO_KEYS = ['子项项次', '项次', '位置号']
LEVEL_KEYS = ['展开级别', '展开层级', '层级']

FILL_WARN = PatternFill(start_color='FFF3CD', end_color='FFF3CD', fill_type='solid')
FILL_HEAD = PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid')
FILL_OV = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
HEAD_FONT = Font(bold=True)
TITLE_FONT = Font(bold=True, size=12)
CENTER = Alignment(horizontal='center', vertical='center')
_THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

# 界面配色（卡片式）
C_BG, C_CARD, C_BORDER = '#F8FAFC', '#FFFFFF', '#E2E8F0'
C_SUB, C_SUB2, C_LINE = '#F1F5F9', '#F8FAFC', '#CBD5E1'
C_TEXT, C_TEXT2, C_MUTED, C_HINT = '#0F172A', '#1E293B', '#64748B', '#94A3B8'
C_PRIMARY, C_PRIM_HI = '#0284C7', '#0369A1'
F_TITLE, F_TEXT, F_SMALL = ('微软雅黑', 10, 'bold'), ('微软雅黑', 9), ('微软雅黑', 8)
# 各分区强调色
ACC_BLUE, ACC_GREEN, ACC_AMBER, ACC_SLATE = '#0EA5E9', '#10B981', '#F59E0B', '#64748B'

PART_PREFIX_SET = set(BUILTIN_PART_PREFIXES)
PART_CODE_PATTERN = re.compile(r'^[1-5][A-Z]{4}')


# ================================================================ 基础工具
def normalize_text(text) -> str:
    """表头归一化：小写、全角括号转半角、去空格与 ._- 。"""
    if not text:
        return ''
    s = str(text).lower().replace('（', '(').replace('）', ')')
    return re.sub(r'[\s\._\-]+', '', s)


def norm_part_code(val) -> str:
    """料号归一化：大写、去空格与常见分隔符（判定用）。"""
    if val is None:
        return ''
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    s = str(val).strip().upper().replace('\u3000', '')
    return re.sub(r'[\s\-_/\\.,;；，、]+', '', s)


def is_corporate_material_code(val, loose=False) -> bool:
    if val is None:
        return False
    s = str(val).strip().upper()
    if not s:
        return False
    if any(s.startswith(p) for p in PART_PREFIX_SET):
        return True
    return bool(loose and PART_CODE_PATTERN.match(s))


def parse_col_letter(option_str: str) -> str:
    """从下拉选项（形如 "[F] 料号编码"）解析列标。"""
    if not option_str:
        return ''
    s = str(option_str).strip()
    if s.startswith('[') and ']' in s:
        return s[1:s.index(']')].strip().upper()
    parts = s.replace('列', ' ').split()
    return parts[0].upper() if parts else ''


def col_letter_to_index(letter: str) -> int:
    try:
        return openpyxl.utils.column_index_from_string(letter)
    except Exception:
        return 0


def parse_date_value(val, number_format=''):
    """兼容 datetime / date / Excel 序列号 / 文本日期 / yyyymmdd 数字。"""
    if val is None or val == '':
        return None
    if isinstance(val, datetime):
        return val
    if isinstance(val, date):
        return datetime(val.year, val.month, val.day)

    if isinstance(val, (int, float)):
        num = float(val)
        if 19000101 <= num <= 21001231 and len(str(int(num))) == 8:
            s = str(int(num))
        elif 20000 <= num <= 60000:
            return datetime(1899, 12, 30) + timedelta(days=num)
        else:
            return None
        try:
            return datetime(int(s[:4]), int(s[4:6]), int(s[6:8]))
        except ValueError:
            return None

    s = str(val).strip()
    if not s:
        return None
    for pat, order in ((r'(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})', (1, 2, 3)),
                       (r'(\d{4})(\d{2})(\d{2})', (1, 2, 3)),
                       (r'(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})', (3, 2, 1))):
        m = re.search(pat, s)
        if m:
            try:
                a, b, c = (int(m.group(i)) for i in order)
                return datetime(a, b, c)
            except ValueError:
                continue
    return None


def find_actual_header_row(ws, max_scan_rows=60) -> int:
    """扫描前 N 行，取最像表头的一行（系统导出的 BOM 表头常在第 38 行）。"""
    best_row, max_score = 1, 0
    n_col = ws.max_column or 60
    n_row = ws.max_row or 0
    scan_end = min(n_row, max_scan_rows) if n_row > 1 else max_scan_rows
    for r in range(1, scan_end + 1):
        vals = [str(ws.cell(row=r, column=c).value or '').strip()
                for c in range(1, min(n_col, 60) + 1)]
        nonempty = [v for v in vals if v]
        if len(nonempty) < 3:
            continue
        score = sum(1 for v in nonempty if any(k in v for k in HEADER_KEYWORDS))
        if score >= 2 and score > max_score:
            max_score, best_row = score, r
    return best_row


def find_col_by_keys(ws, header_row, keys):
    """按表头关键词找列（先精确匹配整名，再包含匹配），返回列索引，0=未找到。"""
    best, best_len = 0, -1
    for c in range(1, (ws.max_column or 0) + 1):
        h = str(ws.cell(row=header_row, column=c).value or '').strip()
        if not h:
            continue
        nh = normalize_text(h)
        for k in keys:
            nk = normalize_text(k)
            if nk and nk in nh and len(k) > best_len:
                best, best_len = c, len(k)
    return best


# ================================================================ 配置读写
def _read_json(path):
    try:
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return None


def load_config():
    """界面配置（上次的目录、采购订单库清单等），文件缺失时用内置默认。"""
    cfg = {
        'last_bom_input_dir': BUILTIN_BOM_INPUT_DIR,
        'last_output_dir': BUILTIN_OUTPUT_DIR,
        'bom_files': [],
        'po_db_list': [{'path': p} for p in BUILTIN_PO_LIST],
        'remark_two_supplier': DEFAULT_TWO_SUPPLIER_REMARK,
        'add_suffix': True,
        'only_target': True,
    }
    data = _read_json(CONFIG_FILE) if os.path.exists(CONFIG_FILE) else None
    if isinstance(data, dict):
        for k, v in data.items():
            if not k.startswith('_'):
                cfg[k] = v
    return cfg


def save_config(cfg):
    try:
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(cfg, f, ensure_ascii=False, indent=4)
    except Exception:
        pass


def load_remark_rules():
    """备注状态模板：内置默认 + remark_rules.json 覆盖。"""
    rules = dict(BUILTIN_REMARK_RULES)
    path = os.path.join(BASE_DIR, 'remark_rules.json')
    data = _read_json(path) if os.path.exists(path) else None
    if isinstance(data, dict):
        for k, v in data.items():
            if k in BUILTIN_REMARK_RULES and isinstance(v, str):
                rules[k] = v
    return rules


def load_remark_library():
    """备注知识库：内置 + remark_library.json 覆盖。"""
    lib = {'by_code': dict(BUILTIN_REMARK_LIBRARY.get('by_code', {})),
           'by_keyword': list(BUILTIN_REMARK_LIBRARY.get('by_keyword', []))}
    path = os.path.join(BASE_DIR, 'remark_library.json')
    data = _read_json(path) if os.path.exists(path) else None
    if isinstance(data, dict):
        if isinstance(data.get('by_code'), dict):
            lib['by_code'].update(data['by_code'])
        if isinstance(data.get('by_keyword'), list):
            lib['by_keyword'] = list(data['by_keyword'])
    return lib


def lookup_remark(lib, code, name='', spec=''):
    """先按料号精确匹配，再按关键词匹配；命中返回文案，否则 None。"""
    code_n = norm_part_code(code)
    if code_n:
        for k, v in lib.get('by_code', {}).items():
            if norm_part_code(k) == code_n:
                return str(v).strip()
    text = '%s %s' % (name or '', spec or '')
    for rule in lib.get('by_keyword', []):
        kw = str(rule.get('keyword', '')).strip()
        if kw and (kw in text or kw in code_n):
            return str(rule.get('remark', '')).strip()
    return None


def make_remark(rules, status, s1='', s2='', alt=''):
    """按状态套用备注模板。"""
    tpl = rules.get(status) or ''
    try:
        return tpl.format(s1=s1 or '', s2=s2 or '', alt=alt or '').strip()
    except Exception:
        return tpl


# ---------------- 备注规则表匹配（《二供识别规则.xlsx》口径） ----------------
def norm_company(name) -> str:
    """公司名归一化：去空白/括号/横杠/点，便于容错比对。"""
    return re.sub(r'[\s　\(\)（）\[\]【】\-\._,，、]', '', str(name or '')).upper()


def load_rule_tables():
    """备注规则表：内置 + 同目录 remark_rule_tables.json 覆盖（换规则不必重新打包）。"""
    cat = dict(BUILTIN_CATEGORY_REMARKS)
    sup = dict(BUILTIN_SUPPLIER_REMARKS)
    path = os.path.join(BASE_DIR, 'remark_rule_tables.json')
    data = _read_json(path) if os.path.exists(path) else None
    if isinstance(data, dict):
        if isinstance(data.get('category'), dict):
            cat.update({str(k).strip(): str(v).strip()
                        for k, v in data['category'].items() if str(k).strip()})
        if isinstance(data.get('supplier'), dict):
            sup.update({str(k).strip(): str(v).strip()
                        for k, v in data['supplier'].items() if str(k).strip()})
    return cat, sup


def build_remark_tables(cat=None, sup=None):
    """预编译匹配表：品类前缀按长度倒序、公司名归一化。"""
    cat = dict(cat if cat is not None else BUILTIN_CATEGORY_REMARKS)
    sup = dict(sup if sup is not None else BUILTIN_SUPPLIER_REMARKS)
    return cat, sorted(cat, key=len, reverse=True), {norm_company(k): v for k, v in sup.items()}


def lookup_category_remark(code, cat=None, keys=None):
    """按料号前缀（品类代码）最长匹配；返回 (是否命中, 文案)。命中且空串 = 明确不填。"""
    cat = cat if cat is not None else BUILTIN_CATEGORY_REMARKS
    keys = keys if keys is not None else CATEGORY_PREFIXES_DESC
    c = norm_part_code(code)
    if not c:
        return False, ''
    for p in keys:
        if c.startswith(p):
            return True, cat.get(p, '')
    return False, ''


def resolve_no_second_remark(code, supplier='', library=None, name='', spec='', r_two='',
                             cat=None, keys=None, smap=None):
    """【没有二供】时的备注：供应商表 -> 料号品类表 -> 历史知识库 -> 空。

    注意：只有「有二供」（两家不同供应商）时才由调用方直接填 r_two（默认「已验证」）。
    """
    smap = smap if smap is not None else _SUPPLIER_REMARK_MAP
    sup = str(supplier or '').strip()
    if sup and sup not in (NO_PO_TEXT, NO_SECOND_TEXT):
        hit = smap.get(norm_company(sup))
        if hit:
            return hit, 'supplier'
    ok, rem = lookup_category_remark(code, cat, keys)
    if ok:
        return rem, 'category'
    if library:
        lib_hit = lookup_remark(library, code, name, spec)
        if lib_hit and lib_hit != (r_two or DEFAULT_TWO_SUPPLIER_REMARK):
            return lib_hit, 'library'
    return '', ''


_CATEGORY_REMARKS, _CATEGORY_KEYS, _SUPPLIER_REMARK_MAP = build_remark_tables()


# ================================================================ 采购订单索引
def build_supplier_index(db_config_list, log=None):
    """读取多个采购订单库，构建 {归一化料号: [(日期, 供应商), ...]}（已按时间倒序）。

    db_config_list: [{'path','code_col','supplier_col','date_col'}, ...]，列表顺序即库优先级。
    排序策略（稳定排序，从低到高逐级应用）：库优先级升序 -> 行号降序 -> 下单日期降序。
    """
    raw = {}
    for rank, db in enumerate(db_config_list or []):
        path = str(db.get('path', '')).strip()
        c_idx = col_letter_to_index(db.get('code_col', ''))
        s_idx = col_letter_to_index(db.get('supplier_col', ''))
        d_idx = col_letter_to_index(db.get('date_col', ''))
        if not path or not os.path.exists(path) or min(c_idx, s_idx) <= 0:
            if log and path:
                log('  ⚠ 跳过订单库（缺列或文件不存在）：%s' % os.path.basename(path))
            continue
        wb = None
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            h_row = find_actual_header_row(ws, max_scan_rows=8)
            max_idx = max(c_idx, s_idx, d_idx) - 1
            for r_i, row in enumerate(ws.iter_rows(min_row=h_row + 1, values_only=True), start=h_row + 1):
                if len(row) <= max_idx:
                    continue
                code = norm_part_code(row[c_idx - 1])
                supplier = str(row[s_idx - 1]).strip() if row[s_idx - 1] is not None else ''
                if not code or not supplier:
                    continue
                dt = parse_date_value(row[d_idx - 1]) if d_idx > 0 else None
                raw.setdefault(code, []).append((dt, supplier, rank, r_i))
        except Exception as e:
            if log:
                log('  ⚠ 加载订单库失败 %s：%s' % (os.path.basename(path), e))
        finally:
            if wb:
                try:
                    wb.close()
                except Exception:
                    pass

    index = {}
    floor = datetime.min
    for code, records in raw.items():
        records.sort(key=lambda x: x[2])
        records.sort(key=lambda x: x[3], reverse=True)
        records.sort(key=lambda x: x[0] if x[0] else floor, reverse=True)
        index[code] = [(dt, sup) for dt, sup, _r, _i in records]
    return index


_SUPPLIER_RENAMES = {
    norm_company(name): '旭翊克'
    for name in ('雁琼', '上海雁琼电子有限公司', '旭翊克',
                 '句容旭翊克电子科技有限公司', '昆山旭翊克电子有限公司')
}


def supplier_identity(name):
    normalized = norm_company(name)
    return _SUPPLIER_RENAMES.get(normalized, normalized)


def pick_suppliers(records):
    """按时间倒序取 供应商1 / 供应商2；只有一家或没有记录时，供应商2 留空。"""
    if not records:
        return NO_PO_TEXT, ''
    first = records[0][1]
    first_identity = supplier_identity(first)
    for _dt, sup in records[1:]:
        if supplier_identity(sup) != first_identity:
            return first, sup
    return first, ''


def detect_po_columns(path):
    """自动识别采购单的 料号列 / 供应商列 / 日期列（直接匹配表头行）。"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        h_row = find_actual_header_row(ws, max_scan_rows=8)
        header = [str(ws.cell(row=h_row, column=c).value or '').strip()
                  for c in range(1, (ws.max_column or 0) + 1)]
    finally:
        wb.close()

    def scan(keys, exclude=()):
        best, bscore = '', 0
        for idx, h in enumerate(header, start=1):
            if not h or any(x in h for x in exclude):
                continue
            nh = normalize_text(h)
            for k in keys:
                nk = normalize_text(k)
                if nk and nk in nh:
                    score = len(k) + (50 if nh == nk else 0)
                    if score > bscore:
                        bscore, best = score, get_column_letter(idx)
        return best

    code = scan(CODE_STRONG_KEYS, CODE_EXCLUDE_KEYS) or scan(CODE_HEADER_KEYS, CODE_EXCLUDE_KEYS)
    sup = scan(SUPPLIER_HEADER_KEYS)
    date = scan(DATE_HEADER_KEYS)
    return code, sup, date


def fast_inspect_excel(path, max_rows=25):
    """读取前若干行做「样本透视」并猜测列。

    返回 (列标列表, 预览行, 下拉选项, 料号列, 供应商列, 日期列)
    """
    if not path or not os.path.exists(path):
        return [], [], [], '', '', ''
    wb = None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        raw_rows = [list(r) for r in ws.iter_rows(min_row=1, max_row=max_rows, values_only=True)]
        if not raw_rows:
            return [], [], [], '', '', ''
        max_cols = max(len(r) for r in raw_rows)
        col_letters = [get_column_letter(i) for i in range(1, max_cols + 1)]
        padded = [r + [None] * (max_cols - len(r)) for r in raw_rows]

        h_idx, best = 0, -1
        for r_i, r_data in enumerate(padded[:min(5, len(padded))]):
            score = sum(1 for v in r_data if v and any(k in str(v) for k in HEADER_KEYWORDS))
            if score > best:
                best, h_idx = score, r_i
        header = padded[h_idx]
        sample = padded[h_idx + 1] if len(padded) > h_idx + 1 else [None] * max_cols

        dropdown = []
        for idx, let in enumerate(col_letters):
            h_val = str(header[idx] or '').strip()
            s_val = str(sample[idx] or '').strip()
            if len(s_val) > 12:
                s_val = s_val[:12] + '..'
            label = '[%s]' % let
            label += (' ' + h_val) if h_val else ((' (例:%s)' % s_val) if s_val else '')
            dropdown.append(label)

        code = scan_header_col(header, CODE_STRONG_KEYS, CODE_EXCLUDE_KEYS) or \
            scan_header_col(header, CODE_HEADER_KEYS, CODE_EXCLUDE_KEYS)
        sup = scan_header_col(header, SUPPLIER_HEADER_KEYS, CODE_LIKE_KEYS)
        dt = scan_header_col(header, DATE_HEADER_KEYS)
        return col_letters, padded[h_idx:h_idx + 8], dropdown, code, sup, dt
    except Exception:
        return [], [], [], '', '', ''
    finally:
        if wb:
            try:
                wb.close()
            except Exception:
                pass


def scan_header_col(header, keys, exclude=()):
    best, bscore = '', 0
    for idx, h in enumerate(header, start=1):
        h = str(h or '').strip()
        if not h or any(x in h for x in exclude):
            continue
        nh = normalize_text(h)
        for k in keys:
            nk = normalize_text(k)
            if nk and nk in nh:
                score = len(k) + (50 if nh == nk else 0)
                if score > bscore:
                    bscore, best = score, get_column_letter(idx)
    return best


# ================================================================ BOM 结构分析
def to_float(v):
    try:
        return float(v)
    except Exception:
        return None


def compute_hardware_rows(ws, h_row, code_col, level_col):
    """硬件 = PCBA 子树：2PCBA* 行及其后所有展开级别更深的行，直到遇到同级或更高级的行。"""
    hw = set()
    in_sub, base = False, None
    for r in range(h_row + 1, ws.max_row + 1):
        code = str(ws.cell(row=r, column=code_col).value or '').strip()
        lvl = to_float(ws.cell(row=r, column=level_col).value)
        if code.upper().startswith('2PCBA'):
            in_sub, base = True, (lvl if lvl is not None else 2.0)
            hw.add(r)
            continue
        if in_sub:
            if lvl is not None and base is not None and lvl <= base:
                in_sub, base = False, None
            else:
                hw.add(r)
    return hw


def is_pcb_board(code: str) -> bool:
    """PCBA（贴片总成）/ PCB（裸板）-> 这两种料要列出供应商。"""
    return code.upper()[:5] in ('2PCBA', '2PCB0')


def build_rows_info(ws, h_row, cols):
    rows = []
    for r in range(h_row + 1, ws.max_row + 1):
        rows.append({
            'r': r,
            'code': str(ws.cell(row=r, column=cols['code']).value or '').strip(),
            'lvl': to_float(ws.cell(row=r, column=cols['level']).value),
            'spec': str(ws.cell(row=r, column=cols['spec']).value or '').strip() if cols.get('spec') else '',
            'name': ws.cell(row=r, column=cols['name']).value if cols.get('name') else None,
        })
    return rows


def compute_letter_child_rows(rows):
    """返回「下有字母开头子项」的行号集合（电池总成跳过判定用）。"""
    letter = set()
    n = len(rows)
    for i, row in enumerate(rows):
        lvl = row['lvl']
        if lvl is None:
            continue
        j = i + 1
        while j < n:
            rj = rows[j]
            lj = rj['lvl']
            if lj is not None and lj <= lvl:
                break
            if rj['code'] and rj['code'][0].isalpha():
                letter.add(row['r'])
                break
            j += 1
    return letter


def is_skip_row(raw_code, spec, has_letter_child):
    """跳过规则（整行留空、不做识别）。"""
    if not raw_code:
        return False
    if '-' in raw_code and len(raw_code.split('-')[0]) > 7:
        return True           # 成品/半成品顶层码
    if raw_code.upper().startswith('4') and '电池' in (spec or '') and has_letter_child:
        return True           # 电池总成
    return False


def build_alt_groups(ws, h_row, code_col, type_col, sub_col=0, level_col=0):
    """把 BOM 行切成「位置组」，判断每个位置是否存在替代料。

    系统导出的展开报表中，同一位置先是「标准」行，紧随其后是若干「替代」行
    （子项项次 + 展开级别相同且相邻）。

    返回 {行号: {'has_alt':bool, 'alt':替代料串, 'others':其它可选料, 'is_alt':bool}}
    """
    result = {}
    if not type_col:
        return result

    def cell_key(r, c):
        if not c:
            return ''
        v = ws.cell(row=r, column=c).value
        return '' if v is None else str(v).strip()

    groups, cur, cur_key = [], [], None
    for r in range(h_row + 1, ws.max_row + 1):
        t_val = str(ws.cell(row=r, column=type_col).value or '').strip()
        if t_val not in ('标准', '替代'):
            if cur:
                groups.append(cur)
            cur, cur_key = [], None
            continue
        code = norm_part_code(ws.cell(row=r, column=code_col).value)
        raw = str(ws.cell(row=r, column=code_col).value or '').strip()
        key = (cell_key(r, sub_col), cell_key(r, level_col))
        if t_val == '标准' or not cur or key != cur_key:
            if cur:
                groups.append(cur)
            cur, cur_key = [], key
        cur.append((r, code, t_val, raw))
    if cur:
        groups.append(cur)

    for g in groups:
        alts = [raw or c for (_r, c, t, raw) in g if t == '替代' and c]
        has_alt = bool(alts)
        alt_text = '、'.join(dict.fromkeys(alts))
        raws = [raw or c for (_r, c, _t, raw) in g]
        for i, (r, c, t, raw) in enumerate(g):
            others = [x for j, x in enumerate(raws) if j != i and x and x != (raw or c)]
            result[r] = {'has_alt': has_alt, 'alt': alt_text,
                         'others': '、'.join(dict.fromkeys(others)),
                         'is_alt': t == '替代'}
    return result


def collect_alt_codes(ws, h_row, code_col, alt_col, type_col):
    """备用替代料识别：同行「替代料物料编码」非空，或「子项类型=替代」。"""
    alt_codes, alt_map = set(), {}
    if not alt_col and not type_col:
        return alt_codes, alt_map
    prev_standard = ''
    for r in range(h_row + 1, ws.max_row + 1):
        code = norm_part_code(ws.cell(row=r, column=code_col).value)
        if alt_col:
            raw_alt = ws.cell(row=r, column=alt_col).value
            if norm_part_code(raw_alt) and code:
                alt_codes.add(code)
                alt_map.setdefault(code, str(raw_alt).strip())
        if type_col:
            t_val = str(ws.cell(row=r, column=type_col).value or '').strip()
            if t_val == '标准':
                prev_standard = code
            elif t_val == '替代':
                if prev_standard:
                    alt_codes.add(prev_standard)
                    alt_map.setdefault(prev_standard,
                                       str(ws.cell(row=r, column=code_col).value or '').strip())
                if code:
                    alt_codes.add(code)
    return alt_codes, alt_map


def parse_version(fn):
    """版本名：去掉开头的 YYYYMMDD- 日期前缀与扩展名。"""
    base = os.path.splitext(os.path.basename(fn))[0]
    m = re.match(r'^\d{6,8}-(.+)$', base)
    return m.group(1) if m else base


def check_bom_columns(path):
    """返回缺失的必需列名（空列表 = 齐全）。"""
    wb = openpyxl.load_workbook(path)
    try:
        ws = wb[wb.sheetnames[0]]
        h = find_actual_header_row(ws, max_scan_rows=60)
        smap = {str(ws.cell(row=h, column=c).value or '').strip()
                for c in range(1, ws.max_column + 1)}
    finally:
        wb.close()
    required = ['料品编码', '展开级别']
    return [k for k in required if k not in smap]


# ================================================================ 核心处理
def process_bom(bom_path, index, cfg):
    """处理单个 BOM，返回 (新工作簿, 总览统计, 运行统计)。"""
    r_two = cfg.get('remark_two_supplier') or DEFAULT_TWO_SUPPLIER_REMARK
    verified_materials = cfg.get('verified_materials', {})
    library = load_remark_library()
    cat_map, cat_keys, sup_map = build_remark_tables(*load_rule_tables())

    wb = openpyxl.load_workbook(bom_path)
    ws = wb[wb.sheetnames[0]]
    h_row = find_actual_header_row(ws, max_scan_rows=60)
    smap = {str(ws.cell(row=h_row, column=c).value or '').strip(): c
            for c in range(1, ws.max_column + 1)}
    if '料品编码' not in smap or '展开级别' not in smap:
        raise ValueError('未找到必需列（料品编码 / 展开级别），请确认是标准导出的 BOM 报表')

    cols = {
        'code': smap['料品编码'],
        'level': smap['展开级别'],
        'type': smap.get('子项类型', 0),
        'spec': smap.get('规格', 0),
        'name': smap.get('料品名称', 0),
        'sub': smap.get('子项项次', 0),
    }
    keep_src = {name: smap[name] for name in KEEP_COLS if name in smap}

    hw_rows = compute_hardware_rows(ws, h_row, cols['code'], cols['level'])
    rows_info = build_rows_info(ws, h_row, cols)
    info_by_r = {ri['r']: ri for ri in rows_info}
    letter_child = compute_letter_child_rows(rows_info)
    groups = build_alt_groups(ws, h_row, cols['code'], cols['type'], cols['sub'], cols['level'])
    alt_codes, alt_map = collect_alt_codes(ws, h_row, cols['code'],
                                           find_col_by_keys(ws, h_row, ALT_CODE_KEYS), cols['type'])

    hw_data, nonhw_data = [], []
    cache = {}
    stats = {'version': '', 'structure': {'total': 0, 'sole': 0}, 'hardware': {'total': 0, 'sole': 0}}
    run_st = {'硬件行': 0, '硬件PCBA/pcb': 0, '硬件有替代': 0, '非硬件行': 0,
              '有二供(是)': 0, '否': 0, '无采购记录': 0, '知识库命中': 0, '跳过行': 0,
              '已验证': 0, '备注_供应商表': 0, '备注_料号表': 0}

    for ri in rows_info:
        r, raw_code = ri['r'], ri['code']
        code = norm_part_code(raw_code)
        if not code:
            continue
        specv = ri['spec']
        rec = {name: (ws.cell(row=r, column=keep_src[name]).value if keep_src.get(name) else None)
               for name in KEEP_COLS}
        rec['_src_row'] = r          # 记录源行号，便于输出时照搬该行格式

        g = groups.get(r, {})
        has_alt = bool(g.get('has_alt')) or (code in alt_codes)
        alt_text = (g.get('others') if g.get('is_alt') else g.get('alt')) \
            or g.get('alt') or alt_map.get(code, '')
        is_hw = r in hw_rows
        is_board = is_pcb_board(code)

        # ---- 跳过规则
        statistics_policy = cfg.get('row_statistics_policy')
        if ((statistics_policy is not None and r in statistics_policy['excluded'])
                or (statistics_policy is None and is_skip_row(raw_code, specv, r in letter_child))):
            run_st['跳过行'] += 1
            rec.update({COL_HAS: '', COL_REMARK: '', COL_F1: '', COL_F2: ''})
            (hw_data if is_hw else nonhw_data).append(rec)
            continue

        if is_hw:
            run_st['硬件行'] += 1
            if is_board:
                # PCBA / PCB：查询订单库并列出供应商（兼容手工清单兜底）
                run_st['硬件PCBA/pcb'] += 1
                if code not in cache:
                    cache[code] = pick_suppliers(index.get(code, []))
                s1, s2 = cache[code]
                order_verified = bool(s2 and s2 not in (NO_PO_TEXT, NO_SECOND_TEXT))
                manual_verified = not order_verified and code in verified_materials
                if manual_verified:
                    manual_suppliers = verified_materials[code]
                    supplier_names = [name for name in (*manual_suppliers, s1) if name and name != NO_PO_TEXT]
                    if supplier_names:
                        s1, s2 = pick_suppliers([(None, name) for name in supplier_names])
                has_second = order_verified or manual_verified
                yes = '是' if (has_second or has_alt) else '否'
                rec.update({COL_HAS: yes, COL_F1: s1, COL_F2: s2})
            else:
                # 其它硬件电子料：恢复原规则，不查订单库、不填供应商，仅按 BOM 有无替代料判定
                if has_alt:
                    run_st['硬件有替代'] += 1
                yes = '是' if has_alt else '否'
                rec.update({COL_HAS: yes, COL_F1: None, COL_F2: None})
            stats['hardware']['total'] += 1
            if yes == '否':
                stats['hardware']['sole'] += 1
            hw_data.append(rec)
        else:
            if code not in cache:
                cache[code] = pick_suppliers(index.get(code, []))
            s1, s2 = cache[code]
            order_verified = bool(s2 and s2 not in (NO_PO_TEXT, NO_SECOND_TEXT))
            manual_verified = not order_verified and code in verified_materials
            if manual_verified:
                manual_suppliers = verified_materials[code]
                supplier_names = [name for name in (*manual_suppliers, s1) if name and name != NO_PO_TEXT]
                if supplier_names:
                    s1, s2 = pick_suppliers([(None, name) for name in supplier_names])
            has_second = order_verified or manual_verified
            if cfg.get('supplier_only'):
                has_second = bool(s1 and s2 and s1 not in (NO_PO_TEXT, NO_SECOND_TEXT)
                                  and s2 not in (NO_PO_TEXT, NO_SECOND_TEXT)
                                  and supplier_identity(s1) != supplier_identity(s2))
                yes = '是' if has_second else '否'
            else:
                yes = '是' if (has_second or has_alt) else '否'
            run_st['非硬件行'] += 1
            # 订单和手工清单均未确认时，沿用原有备注规则。
            if has_second:
                remark = '已验证（手工清单）' if manual_verified else r_two
                run_st['已验证'] += 1
            else:
                remark, src_kind = resolve_no_second_remark(
                    code, s1, library, ri['name'], specv, r_two,
                    cat=cat_map, keys=cat_keys, smap=sup_map)
                if src_kind == 'supplier':
                    run_st['备注_供应商表'] += 1
                elif src_kind == 'category':
                    run_st['备注_料号表'] += 1
                elif src_kind == 'library':
                    run_st['知识库命中'] += 1
            rec.update({COL_HAS: yes, COL_REMARK: remark, COL_F1: s1, COL_F2: s2})
            stats['structure']['total'] += 1
            if yes == '否':
                stats['structure']['sole'] += 1
            if yes == '是':
                run_st['有二供(是)'] += 1
            else:
                run_st['否'] += 1
            if s1 == NO_PO_TEXT:
                run_st['无采购记录'] += 1
            nonhw_data.append(rec)

    wb.close()

    # ---- 生成新工作簿（只搬数据行，原报表标题/图片/空白行全部不带）
    # 格式沿用源 BOM：列宽取源表；表头与数据格逐格复制源单元格样式
    nwb = Workbook()
    ws_hw = nwb.active
    ws_hw.title = '硬件'
    ws_nh = nwb.create_sheet('非硬件')

    style_tpl_col = keep_src.get('料品名称') or keep_src.get('规格') \
        or (list(keep_src.values())[-1] if keep_src else None)
    src_col_of = dict(keep_src)
    for _n in (COL_HAS, COL_REMARK, COL_F1, COL_F2):
        src_col_of[_n] = style_tpl_col

    def width_of(name):
        w = src_col_width(ws, keep_src[name]) if keep_src.get(name) else None
        if w:
            return w
        return (14 if name == '行号' else
                12 if name == '展开级别' else
                18 if name == '料品编码' else
                10 if name == '子项类型' else
                22 if name == '料品名称' else
                26 if name == '规格' else
                10 if name in ('单位名称', '标准用量') else
                12 if name == '生效日期' else
                20 if name == COL_HAS else
                34 if name == COL_REMARK else 22)

    hw_headers = [(n, width_of(n)) for n in KEEP_COLS + [COL_HAS, COL_F1, COL_F2]]
    nh_headers = [(n, width_of(n)) for n in KEEP_COLS + [COL_HAS, COL_REMARK, COL_F1, COL_F2]]
    style_src = (ws, h_row, src_col_of)
    write_sheet(ws_hw, hw_headers, hw_data, style_src)
    write_sheet(ws_nh, nh_headers, nonhw_data, style_src)

    # ---- 标色：仅「硬件」sheet 把判定为「否」的行标黄；「非硬件」sheet 不着色
    for r_i, rec in enumerate(hw_data, start=2):
        if rec.get(COL_HAS) == '否':
            for c_i in range(1, len(KEEP_COLS) + 4):
                ws_hw.cell(row=r_i, column=c_i).fill = FILL_WARN

    return nwb, stats, run_st


def copy_cell_style(dst, src):
    """把源 BOM 单元格的格式（字体/填充/边框/对齐/数字格式）照搬到目标单元格。"""
    try:
        dst.font = _copy(src.font)
        dst.fill = _copy(src.fill)
        dst.border = _copy(src.border)
        dst.alignment = _copy(src.alignment)
        dst.protection = _copy(src.protection)
        dst.number_format = src.number_format
    except Exception:
        pass


def src_col_width(ws, col_idx):
    """取源表某列的列宽（取不到返回 None）。"""
    try:
        d = ws.column_dimensions[get_column_letter(col_idx)]
        return d.width if d is not None and d.width else None
    except Exception:
        return None


def write_sheet(ws, header_cols, rows_data, style_src=None):
    """写出 sheet。style_src=(源ws, 源表头行, {输出列名: 源列号}) 时，逐格沿用源 BOM 格式。"""
    src_ws, src_h, src_col_of = style_src if style_src else (None, None, {})
    for c_i, (name, width) in enumerate(header_cols, start=1):
        cell = ws.cell(row=1, column=c_i, value=name)
        sc = src_col_of.get(name)
        if src_ws is not None and sc:
            copy_cell_style(cell, src_ws.cell(row=src_h, column=sc))
        else:
            cell.font = HEAD_FONT
            cell.fill = FILL_HEAD
            cell.alignment = CENTER
        if width:
            ws.column_dimensions[get_column_letter(c_i)].width = width
    for r_i, row in enumerate(rows_data, start=2):
        sr = row.get('_src_row')
        for c_i, (name, _w) in enumerate(header_cols, start=1):
            cell = ws.cell(row=r_i, column=c_i, value=row.get(name))
            sc = src_col_of.get(name)
            if src_ws is not None and sc and sr:
                copy_cell_style(cell, src_ws.cell(row=sr, column=sc))
        if src_ws is not None and sr:
            rh = None
            try:
                rd = src_ws.row_dimensions[sr]
                rh = rd.height if rd is not None else None
            except Exception:
                rh = None
            if rh:
                ws.row_dimensions[r_i].height = rh


def add_overview_sheet(nwb, all_stats):
    """总览：按 BOM 分「版本」块（结构=非硬件 / 硬件），末尾加「合计」块。"""
    ws = nwb.create_sheet('总览')
    ws.cell(row=1, column=1, value='二供识别总览').font = TITLE_FONT
    headers = ['版本', '品类总数', '独供品类总数', '独供率', '品类', '总数', '独供总数', '独供率', '独供占比']
    for c_i, h in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=c_i, value=h)
        cell.font = HEAD_FONT
        cell.fill = FILL_OV
        cell.alignment = CENTER
        cell.border = BORDER
    for c_i, w in enumerate([22, 11, 13, 10, 9, 9, 11, 10, 11], start=1):
        ws.column_dimensions[get_column_letter(c_i)].width = w

    row = 3
    for st in all_stats:
        s, h = st['structure'], st['hardware']
        sr, hr = row, row + 1
        ws.cell(row=sr, column=1, value=st.get('version', '')).border = BORDER
        ws.cell(row=sr, column=2, value='=F%d+F%d' % (sr, hr)).border = BORDER
        ws.cell(row=sr, column=3, value='=G%d+G%d' % (sr, hr)).border = BORDER
        ws.cell(row=sr, column=4, value='=C%d/B%d' % (sr, sr)).border = BORDER
        ws.cell(row=sr, column=5, value='结构').border = BORDER
        ws.cell(row=sr, column=6, value=s['total']).border = BORDER
        ws.cell(row=sr, column=7, value=s['sole']).border = BORDER
        ws.cell(row=sr, column=8, value='=G%d/F%d' % (sr, sr)).border = BORDER
        ws.cell(row=sr, column=9, value='=H%d/(H%d+H%d)' % (sr, sr, hr)).border = BORDER
        ws.cell(row=hr, column=5, value='硬件').border = BORDER
        ws.cell(row=hr, column=6, value=h['total']).border = BORDER
        ws.cell(row=hr, column=7, value=h['sole']).border = BORDER
        ws.cell(row=hr, column=8, value='=G%d/F%d' % (hr, hr)).border = BORDER
        ws.cell(row=hr, column=9, value='=H%d/(H%d+H%d)' % (hr, sr, hr)).border = BORDER
        for rr in (sr, hr):
            for c_i in (2, 3, 4, 6, 7, 8, 9):
                ws.cell(row=rr, column=c_i).number_format = '0.0%' if c_i in (4, 8, 9) else '0'
        row += 2

    if len(all_stats) <= 1:
        return

    cs, ch = row, row + 1
    tot_s = sum(s['structure']['total'] for s in all_stats)
    tot_s_s = sum(s['structure']['sole'] for s in all_stats)
    tot_h = sum(s['hardware']['total'] for s in all_stats)
    tot_h_s = sum(s['hardware']['sole'] for s in all_stats)
    tot_all, tot_all_s = tot_s + tot_h, tot_s_s + tot_h_s
    h_s_rate = (tot_s_s / tot_s) if tot_s else 0
    h_h_rate = (tot_h_s / tot_h) if tot_h else 0
    ws.cell(row=cs, column=1, value='合计').font = Font(bold=True)
    ws.cell(row=cs, column=2, value=tot_all)
    ws.cell(row=cs, column=3, value=tot_all_s)
    ws.cell(row=cs, column=4, value=(tot_all_s / tot_all) if tot_all else 0)
    ws.cell(row=cs, column=5, value='结构')
    ws.cell(row=cs, column=6, value=tot_s)
    ws.cell(row=cs, column=7, value=tot_s_s)
    ws.cell(row=cs, column=8, value=h_s_rate)
    ws.cell(row=cs, column=9, value=(h_s_rate / (h_s_rate + h_h_rate)) if (h_s_rate + h_h_rate) else 0)
    ws.cell(row=ch, column=5, value='硬件')
    ws.cell(row=ch, column=6, value=tot_h)
    ws.cell(row=ch, column=7, value=tot_h_s)
    ws.cell(row=ch, column=8, value=h_h_rate)
    ws.cell(row=ch, column=9, value=(h_h_rate / (h_s_rate + h_h_rate)) if (h_s_rate + h_h_rate) else 0)
    for rr in (cs, ch):
        for c_i in range(1, 10):
            ws.cell(row=rr, column=c_i).border = BORDER
            if c_i in (4, 8, 9):
                ws.cell(row=rr, column=c_i).number_format = '0.0%'
            elif c_i in (2, 3, 6, 7):
                ws.cell(row=rr, column=c_i).number_format = '0'


OUT_SUFFIX = '_二供拆分(硬件+非硬件).xlsx'


def run_task(bom_paths, db_list, out_dir, cfg, q):
    """后台线程：建索引 -> 逐 BOM 处理 -> 加总览 -> 保存。"""
    try:
        total = len(bom_paths) + 1
        q.put(('progress', 1, total))
        q.put(('log', '采购订单库 %d 个，BOM %d 个' % (len(db_list), len(bom_paths))))
        q.put(('log', '输出目录：%s' % out_dir))
        for d in db_list:
            q.put(('log', '  [订单库] %s  料号=%s 供应商=%s 日期=%s' % (
                os.path.basename(d.get('path', '')), d.get('code_col') or '?',
                d.get('supplier_col') or '?', d.get('date_col') or '?')))

        q.put(('log', '正在建立供应商索引（首次约十余秒）...'))
        index = build_supplier_index(db_list, log=lambda m: q.put(('log', m)))
        q.put(('log', '  ✓ 索引料号数：%d' % len(index)))
        q.put(('progress', 1, total))

        results = []
        for i, bom in enumerate(bom_paths, start=2):
            q.put(('log', '\n[BOM] %s' % os.path.basename(bom)))
            missing = check_bom_columns(bom)
            if missing:
                q.put(('log', '  ⚠ 缺少必需列 %s，已跳过' % missing))
                q.put(('progress', i, total))
                continue
            nwb, stats, run_st = process_bom(bom, index, cfg)
            stats['version'] = parse_version(bom)
            base = os.path.splitext(os.path.basename(bom))[0]
            dst = os.path.join(out_dir, base + (OUT_SUFFIX if cfg.get('add_suffix', True)
                                                else '_二供识别结果.xlsx'))
            results.append((nwb, dst, stats))
            q.put(('log', '  硬件行=%d（PCBA/pcb=%d，有替代=%d）' % (
                run_st['硬件行'], run_st['硬件PCBA/pcb'], run_st['硬件有替代'])))
            q.put(('log', '  非硬件行=%d（是=%d，否=%d，无记录=%d）' % (
                run_st['非硬件行'], run_st['有二供(是)'], run_st['否'], run_st['无采购记录'])))
            q.put(('log', '  跳过=%d｜已验证=%d｜备注(供应商表)=%d｜备注(料号表)=%d｜知识库命中=%d' % (
                run_st['跳过行'], run_st['已验证'], run_st['备注_供应商表'],
                run_st['备注_料号表'], run_st['知识库命中'])))
            q.put(('progress', i, total))

        if not results:
            q.put(('log', '⚠ 没有可处理的 BOM，已退出。'))
            q.put(('done', []))
            return

        # 总览只汇总「本文件」的识别结果，不合并本次任务中的其他 BOM
        for nwb, dst, st in results:
            add_overview_sheet(nwb, [st])
            try:
                nwb.calculation.fullCalcOnLoad = True
            except Exception:
                pass
            nwb.save(dst)
            q.put(('log', '  ✓ 已保存：%s（硬件 / 非硬件 / 总览）' % os.path.basename(dst)))
        q.put(('progress', total, total))
        q.put(('done', [r[1] for r in results]))
    except Exception as e:
        q.put(('log', '✗ 处理出错：%s' % e))
        q.put(('log', traceback.format_exc()))
        q.put(('done', []))


# ================================================================ 原生文件拖放
# 不依赖 windnd：windnd 1.0.7 在 64 位 Python 下未给 GetWindowLongPtr /
# SetWindowLongPtr 声明 restype / argtypes，WNDPROC 指针被按 32 位 int 截断，
# 拖入文件时 CallWindowProc 会访问非法地址 —— 进程直接闪退。
# 这里自行实现窗口子类化，所有参数类型显式声明。
_DND_KEEPALIVE = []   # 持有回调对象，防止被 GC 回收后窗口过程变野指针


def enable_file_drop(widget, callback, root):
    """给 tkinter 控件挂接 Windows 文件/文件夹拖放。

    callback(paths) 一律通过 root.after 回到 Tk 主线程执行，
    窗口过程（WndProc）内不做任何业务逻辑，避免异常冒泡进原生回调导致进程崩溃。
    返回 True 表示挂接成功。
    """
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.WinDLL('user32', use_last_error=True)
        shell32 = ctypes.WinDLL('shell32', use_last_error=True)

        is64 = ctypes.sizeof(ctypes.c_void_p) == 8
        if is64:
            get_long, set_long = user32.GetWindowLongPtrW, user32.SetWindowLongPtrW
            LONG_PTR = ctypes.c_ssize_t
        else:
            get_long, set_long = user32.GetWindowLongW, user32.SetWindowLongW
            LONG_PTR = ctypes.c_long

        get_long.restype, get_long.argtypes = LONG_PTR, [wintypes.HWND, ctypes.c_int]
        set_long.restype, set_long.argtypes = LONG_PTR, [wintypes.HWND, ctypes.c_int, LONG_PTR]
        user32.CallWindowProcW.restype = LONG_PTR
        user32.CallWindowProcW.argtypes = [LONG_PTR, wintypes.HWND, ctypes.c_uint,
                                           ctypes.c_size_t, ctypes.c_ssize_t]
        shell32.DragQueryFileW.restype = ctypes.c_uint
        shell32.DragQueryFileW.argtypes = [ctypes.c_void_p, ctypes.c_uint,
                                           ctypes.c_wchar_p, ctypes.c_uint]
        shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
        shell32.DragFinish.argtypes = [ctypes.c_void_p]

        WM_DROPFILES, GWL_WNDPROC = 0x0233, -4
        hwnd = int(widget.winfo_id())
        old = {'v': get_long(hwnd, GWL_WNDPROC)}

        def _dispatch(paths):
            """回到 Tk 主线程再处理，且吞掉所有异常（绝不能冒泡回 WndProc）。"""
            def _run(ps):
                try:
                    callback(ps)
                except Exception:
                    traceback.print_exc()
            try:
                root.after(0, _run, list(paths))
            except Exception:
                pass

        def _proc(h, msg, wp, lp):
            if msg == WM_DROPFILES:
                try:
                    n = shell32.DragQueryFileW(ctypes.c_void_p(wp), 0xFFFFFFFF, None, 0)
                    buf = ctypes.create_unicode_buffer(32768)
                    got = []
                    for i in range(n):
                        if shell32.DragQueryFileW(ctypes.c_void_p(wp), i, buf, 32768):
                            got.append(buf.value)
                    shell32.DragFinish(ctypes.c_void_p(wp))
                    if got:
                        _dispatch(got)
                except BaseException:
                    pass
                return 0
            return user32.CallWindowProcW(old['v'], h, msg, wp, lp)

        WNDPROC = ctypes.WINFUNCTYPE(LONG_PTR, wintypes.HWND, ctypes.c_uint,
                                     ctypes.c_size_t, ctypes.c_ssize_t)
        proc = WNDPROC(_proc)
        _DND_KEEPALIVE.append(proc)                       # 防止被回收
        set_long(hwnd, GWL_WNDPROC, ctypes.cast(proc, ctypes.c_void_p).value)
        shell32.DragAcceptFiles(hwnd, True)
        return True
    except Exception:
        return False


# ================================================================ 图形界面
class App:
    def __init__(self, root):
        self.root = root
        root.title(APP_TITLE)
        root.configure(bg=C_BG)
        root.minsize(960, 600)
        self._center(1160, 1060)

        self.cfg = load_config()
        self.po_list = []
        self.bom_files = []
        self.q = queue.Queue()
        self.result_paths = []
        self.cur_db = None
        self._inspect_cache = {}

        self._setup_styles()
        self._build()
        self._prefill()
        self._enable_dnd()

    # ---------- 基础 ----------
    def _center(self, w, h):
        self.root.update_idletasks()
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        w = max(min(w, sw - 60), 960)
        h = max(min(h, sh - 50), 600)
        self.root.geometry('%dx%d+%d+%d' % (w, h, max((sw - w) // 2, 0), max((sh - h) // 2 - 10, 0)))

    def _setup_styles(self):
        st = ttk.Style()
        try:
            st.theme_use('clam')
        except Exception:
            pass
        st.configure('Custom.Horizontal.TProgressbar', troughcolor='#E2E8F0', background=C_PRIMARY,
                     bordercolor='#E2E8F0', lightcolor=C_PRIMARY, darkcolor=C_PRIMARY, thickness=8)
        st.configure('Treeview', background='#FFFFFF', fieldbackground='#FFFFFF',
                     foreground=C_TEXT2, font=F_SMALL, rowheight=23, borderwidth=0)
        st.configure('Treeview.Heading', font=('微软雅黑', 8, 'bold'), background=C_SUB,
                     foreground='#475569', relief='flat', padding=(4, 4))
        st.map('Treeview.Heading', background=[('active', '#E2E8F0')])
        st.map('Treeview', background=[('selected', '#DBEAFE')], foreground=[('selected', C_TEXT)])
        st.configure('TCombobox', padding=2, bordercolor=C_BORDER, arrowcolor=C_MUTED)
        st.configure('Thin.Vertical.TScrollbar', background='#C7D2DE', troughcolor='#EEF2F7',
                     bordercolor='#EEF2F7', arrowcolor='#64748B', arrowsize=12, relief='flat')
        st.map('Thin.Vertical.TScrollbar', background=[('active', '#A9B7C6')])

    @staticmethod
    def _card(parent, accent=None):
        f = tk.Frame(parent, bg=C_CARD, highlightbackground=C_BORDER, highlightthickness=1)
        if accent:
            tk.Frame(f, bg=accent, width=3).pack(side='left', fill='y')
        return f

    @staticmethod
    def _hover(btn, normal, hover):
        def _on(_e):
            try:
                if str(btn['state']) != 'disabled':
                    btn.config(bg=hover)
            except Exception:
                pass

        def _off(_e):
            try:
                if str(btn['state']) != 'disabled':
                    btn.config(bg=normal)
            except Exception:
                pass
        btn.bind('<Enter>', _on)
        btn.bind('<Leave>', _off)
        return btn

    def _sub_btn(self, parent, text, cmd, padx=10, **kw):
        b = tk.Button(parent, text=text, command=cmd, font=F_SMALL, bg='#FFFFFF', fg=C_TEXT2,
                      activebackground=C_SUB, activeforeground=C_TEXT, relief='flat', bd=0,
                      highlightbackground=C_BORDER, highlightthickness=1, cursor='hand2',
                      padx=padx, pady=3, **kw)
        return self._hover(b, '#FFFFFF', C_SUB)

    def _sec(self, parent, num, color, title, hint=''):
        """分区标题：编号徽标 + 标题 + 灰色说明；返回该行以便右侧挂按钮。"""
        h = tk.Frame(parent, bg=C_CARD)
        h.pack(fill='x', padx=14, pady=(8, 5))
        tk.Label(h, text=num, font=('Arial', 9, 'bold'), bg=color, fg='#FFFFFF',
                 width=3, pady=2).pack(side='left', padx=(0, 9))
        tk.Label(h, text=title, font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(side='left')
        if hint:
            tk.Label(h, text=hint, font=F_SMALL, bg=C_CARD, fg=C_HINT).pack(side='left', padx=10)
        return h

    # ---------- 布局 ----------
    def _build(self):
        # ===== 顶部品牌栏 =====
        hwrap = tk.Frame(self.root, bg=C_CARD, height=60,
                         highlightbackground=C_BORDER, highlightthickness=1)
        hwrap.pack(side='top', fill='x')
        hwrap.pack_propagate(False)
        tk.Frame(hwrap, bg=C_PRIMARY, width=4).pack(side='left', fill='y')
        top = tk.Frame(hwrap, bg=C_CARD)
        top.pack(side='left', fill='both', expand=True)
        top.grid_rowconfigure(0, weight=1)
        top.grid_columnconfigure(0, weight=1)

        tbar = tk.Frame(top, bg=C_CARD)
        tbar.grid(row=0, column=0, sticky='w', padx=16)
        tk.Label(tbar, text='PYLONTECH', font=('Arial', 15, 'bold'),
                 bg=C_CARD, fg=C_TEXT).pack(side='left')
        tk.Label(tbar, text='│', font=('微软雅黑', 13), bg=C_CARD,
                 fg=C_LINE).pack(side='left', padx=9)
        tk.Label(tbar, text='BOM 二供识别工具', font=('微软雅黑', 13, 'bold'),
                 bg=C_CARD, fg=C_PRIMARY).pack(side='left')
        tk.Label(tbar, text='硬件 = PCBA 子树 · 非硬件四列 · 总览独供率', font=F_SMALL,
                 bg=C_CARD, fg=C_HINT).pack(side='left', padx=16)

        badge = tk.Frame(top, bg='#EFF6FF', highlightbackground='#BFDBFE', highlightthickness=1)
        badge.grid(row=0, column=1, sticky='e', padx=(0, 18))
        tk.Label(badge, text='●', font=('Arial', 7), bg='#EFF6FF', fg='#22C55E'
                 ).pack(side='left', padx=(9, 4), pady=5)
        tk.Label(badge, text='单文件版 v2.1', font=F_SMALL, bg='#EFF6FF',
                 fg=C_PRIMARY).pack(side='left', padx=(0, 9))

        # ===== 底部操作栏 =====
        dock = tk.Frame(self.root, bg=C_CARD, height=98,
                        highlightbackground=C_BORDER, highlightthickness=1)
        dock.pack(side='bottom', fill='x')
        dock.pack_propagate(False)
        dc = tk.Frame(dock, bg=C_CARD)
        dc.pack(fill='both', expand=True, padx=18, pady=8)

        self.btn_run = tk.Button(dc, text='▶  开始识别二供', command=self.on_start,
                                 bg=C_PRIMARY, fg='#FFFFFF', activebackground=C_PRIM_HI,
                                 activeforeground='#FFFFFF', disabledforeground='#E2E8F0',
                                 font=('微软雅黑', 11, 'bold'), relief='flat', bd=0,
                                 cursor='hand2', padx=30)
        self._hover(self.btn_run, C_PRIMARY, C_PRIM_HI)
        self.btn_run.pack(side='right', fill='y', padx=(16, 0))

        left = tk.Frame(dc, bg=C_CARD)
        left.pack(side='left', fill='both', expand=True)
        # 进度条优先占位（pack 先入先得），避免被上方内容挤掉
        self.progress = ttk.Progressbar(left, orient='horizontal', mode='determinate',
                                        style='Custom.Horizontal.TProgressbar')
        self.progress.pack(side='bottom', fill='x', pady=(7, 0))
        legend = tk.Frame(left, bg='#F8FAFC', highlightbackground=C_BORDER, highlightthickness=1)
        legend.pack(side='top', fill='x', pady=(0, 5))
        tk.Label(legend, text='标记图例', font=('微软雅黑', 8, 'bold'),
                 bg='#F8FAFC', fg='#475569').pack(side='left', padx=(8, 8), pady=2)
        for color, desc in (('#FFF3CD', '硬件 sheet：判定「否」的行标黄'),
                            ('#FFFFFF', '非硬件 sheet：不着色，看「备注 / 供应商2」列')):
            tk.Label(legend, text='  ', bg=color, relief='solid', bd=1,
                     highlightbackground=C_LINE).pack(side='left', padx=(0, 4), pady=2)
            tk.Label(legend, text=desc, font=F_SMALL, bg='#F8FAFC',
                     fg='#475569').pack(side='left', padx=(0, 18), pady=2)
        sl = tk.Frame(left, bg=C_CARD)
        sl.pack(side='top', fill='x')
        self.lb_status = tk.Label(sl, text='准备就绪（可把 Excel / 文件夹直接拖入 1、2 号卡片）',
                                  font=F_TEXT, bg=C_CARD, fg=C_MUTED)
        self.lb_status.pack(side='left', pady=1)
        self.lb_percent = tk.Label(sl, text='0%', font=('微软雅黑', 9, 'bold'),
                                   bg=C_CARD, fg=C_PRIMARY)
        self.lb_percent.pack(side='right', pady=1)

        # ===== 中间可滚动内容区 =====
        wrap = tk.Frame(self.root, bg=C_BG)
        wrap.pack(fill='both', expand=True)
        self.main_canvas = tk.Canvas(wrap, bg=C_BG, highlightthickness=0, bd=0)
        self._vsb = ttk.Scrollbar(wrap, orient='vertical', command=self.main_canvas.yview,
                                  style='Thin.Vertical.TScrollbar')
        self.main_canvas.configure(yscrollcommand=self._vsb.set)
        self._vsb_visible = False
        self.main_canvas.pack(side='left', fill='both', expand=True)

        main = tk.Frame(self.main_canvas, bg=C_BG)
        self.main_frame = main
        self._main_win = self.main_canvas.create_window((0, 0), window=main, anchor='nw')
        self._main_h = self._main_w = None
        main.bind('<Configure>', self._sync_scroll)
        self.main_canvas.bind('<Configure>', self._sync_scroll)
        for _d in (1, 60, 250):
            self.root.after(_d, self._sync_scroll)
        self._bind_wheel()

        # 卡片 1：BOM
        c1 = self._card(main, accent=ACC_BLUE)
        c1.pack(fill='x', padx=16, pady=(10, 8))
        self.card_bom = c1
        h1 = self._sec(c1, '1', ACC_BLUE, '待识别 BOM', '支持文件 / 文件夹直接拖入本卡片')
        tk.Label(h1, text='输出：硬件 · 非硬件 · 总览 三 sheet', font=F_SMALL,
                 bg=C_CARD, fg=C_HINT).pack(side='right')
        r1 = tk.Frame(c1, bg=C_CARD)
        r1.pack(fill='x', padx=14, pady=(0, 6))
        self.var_bom = tk.StringVar(value='尚未选择文件（点击「浏览文件」，或把 Excel / 文件夹拖到此处）')
        tk.Entry(r1, textvariable=self.var_bom, state='readonly', font=F_TEXT, bg=C_SUB,
                 fg=C_MUTED, relief='flat', highlightbackground=C_BORDER, highlightthickness=1,
                 readonlybackground=C_SUB, bd=0).pack(side='left', fill='x', expand=True,
                                                      ipady=5, padx=(0, 8))
        self._sub_btn(r1, '浏览文件...', self.choose_boms, padx=14).pack(side='right')
        lw = tk.Frame(c1, bg=C_CARD)
        lw.pack(fill='x', padx=14, pady=(0, 10))
        lbf = tk.Frame(lw, bg=C_BORDER, highlightbackground=C_BORDER, highlightthickness=1)
        lbf.pack(side='left', fill='x', expand=True)
        sb1 = ttk.Scrollbar(lbf, orient='vertical', style='Thin.Vertical.TScrollbar')
        self.bom_lb = tk.Listbox(lbf, height=3, font=F_SMALL, bg=C_SUB, fg=C_TEXT2,
                                 relief='flat', activestyle='none', bd=0, yscrollcommand=sb1.set,
                                 highlightthickness=0, selectbackground='#DBEAFE',
                                 selectforeground=C_TEXT)
        sb1.config(command=self.bom_lb.yview)
        sb1.pack(side='right', fill='y')
        self.bom_lb.pack(side='left', fill='both', expand=True)
        bb = tk.Frame(lw, bg=C_CARD)
        bb.pack(side='right', fill='y', padx=(8, 0))
        self._sub_btn(bb, '添加目录', self.choose_bom_dir, padx=8).pack(fill='x', pady=(0, 4))
        self._sub_btn(bb, '清空', self.clear_boms, padx=8).pack(fill='x')

        # 卡片 2：采购订单库
        c2 = self._card(main, accent=ACC_GREEN)
        c2.pack(fill='both', expand=True, padx=16, pady=(0, 8))
        self.card_db = c2
        h2 = self._sec(c2, '2', ACC_GREEN, '采购订单数据库', '可拖入；自上而下为优先级')
        cs = tk.Frame(h2, bg=C_CARD)
        cs.pack(side='right')
        self._sub_btn(cs, '+ 添加订单表', self.choose_pos, padx=8).pack(side='left', padx=2)
        self._sub_btn(cs, '添加目录', self.choose_po_dir, padx=8).pack(side='left', padx=2)
        self._sub_btn(cs, '删除', self.del_po, padx=8).pack(side='left', padx=2)
        self._sub_btn(cs, '▲ 优先', lambda: self.move_po(-1), padx=8).pack(side='left', padx=2)
        self._sub_btn(cs, '▼ 下移', lambda: self.move_po(1), padx=8).pack(side='left', padx=2)

        dbf = tk.Frame(c2, bg=C_BORDER, highlightbackground=C_BORDER, highlightthickness=1)
        dbf.pack(fill='x', padx=14)
        sb2 = ttk.Scrollbar(dbf, orient='vertical', style='Thin.Vertical.TScrollbar')
        self.tree_db = ttk.Treeview(dbf, columns=('name', 'code', 'sup', 'date', 'path'),
                                    show='headings', height=4, selectmode='browse',
                                    yscrollcommand=sb2.set)
        sb2.config(command=self.tree_db.yview)
        sb2.pack(side='right', fill='y')
        for k, t, w in (('name', '订单表文件名', 250), ('code', '料号列', 70), ('sup', '供应商列', 80),
                        ('date', '下单日期列', 100), ('path', '所在路径', 400)):
            self.tree_db.heading(k, text=t)
            self.tree_db.column(k, width=w, anchor='center' if k != 'path' else 'w')
        self.tree_db.pack(side='left', fill='x', expand=True)
        self.tree_db.bind('<<TreeviewSelect>>', self.on_db_selected)

        bar2 = tk.Frame(c2, bg=C_SUB, highlightbackground=C_BORDER, highlightthickness=1)
        bar2.pack(fill='x', padx=14, pady=(7, 7))
        tk.Label(bar2, text='选中行 · 列映射微调', font=('微软雅黑', 8, 'bold'),
                 bg=C_SUB, fg='#334155').pack(side='left', padx=(10, 4), pady=5)
        tk.Label(bar2, text='（自动识别不准时手动指定）', font=F_SMALL, bg=C_SUB,
                 fg=C_HINT).pack(side='left')
        self.combo_code = ttk.Combobox(bar2, font=F_SMALL, state='readonly', width=17)
        self.combo_sup = ttk.Combobox(bar2, font=F_SMALL, state='readonly', width=17)
        self.combo_date = ttk.Combobox(bar2, font=F_SMALL, state='readonly', width=17)
        for text, combo in (('料号列:', self.combo_code), ('供应商列:', self.combo_sup),
                            ('日期列:', self.combo_date)):
            tk.Label(bar2, text=text, font=F_SMALL, bg=C_SUB, fg=C_MUTED).pack(side='left', padx=(8, 0))
            combo.pack(side='left', padx=2)
            combo.bind('<<ComboboxSelected>>', self.on_col_changed)

        pv = tk.Frame(c2, bg=C_CARD)
        pv.pack(fill='both', expand=True, padx=14, pady=(0, 10))
        tk.Label(pv, text='▼ 订单表样本数据透视（核对列标与数据）', font=('微软雅黑', 8, 'bold'),
                 bg=C_CARD, fg=C_HINT).pack(anchor='w', pady=(0, 3))
        grid = tk.Frame(pv, bg=C_BORDER, highlightbackground=C_BORDER, highlightthickness=1)
        grid.pack(fill='both', expand=True)
        sy = ttk.Scrollbar(grid, orient='vertical')
        sx = ttk.Scrollbar(grid, orient='horizontal')
        self.tree_pv = ttk.Treeview(grid, show='headings', yscrollcommand=sy.set,
                                    xscrollcommand=sx.set, height=3)
        sy.config(command=self.tree_pv.yview)
        sx.config(command=self.tree_pv.xview)
        sy.pack(side='right', fill='y')
        sx.pack(side='bottom', fill='x')
        self.tree_pv.pack(side='left', fill='both', expand=True)

        # 卡片 3：输出设置（单行紧凑）
        c3 = self._card(main, accent=ACC_AMBER)
        c3.pack(fill='x', padx=16, pady=(0, 8))
        r3 = tk.Frame(c3, bg=C_CARD)
        r3.pack(fill='x', padx=14, pady=9)
        tk.Label(r3, text='3', font=('Arial', 9, 'bold'), bg=ACC_AMBER, fg='#FFFFFF',
                 width=3, pady=2).pack(side='left', padx=(0, 9))
        tk.Label(r3, text='输出设置', font=F_TITLE, bg=C_CARD, fg=C_TEXT).pack(side='left')
        self.var_suffix = tk.BooleanVar(value=bool(self.cfg.get('add_suffix', True)))
        tk.Checkbutton(r3, text='加 _二供拆分 后缀', variable=self.var_suffix,
                       bg=C_CARD, activebackground=C_CARD, font=F_SMALL, fg=C_TEXT2,
                       selectcolor='#FFFFFF', cursor='hand2',
                       highlightthickness=0, bd=0).pack(side='right', padx=(12, 4))
        self._sub_btn(r3, '打开目录', self.open_out, padx=10).pack(side='right', padx=(6, 0))
        self._sub_btn(r3, '更改文件夹...', self.choose_out, padx=10).pack(side='right', padx=(10, 0))
        self.var_out = tk.StringVar(value=self.cfg.get('last_output_dir', ''))
        tk.Entry(r3, textvariable=self.var_out, font=F_TEXT, bg=C_SUB, fg=C_TEXT2, relief='flat',
                 highlightbackground=C_BORDER, highlightthickness=1, bd=0
                 ).pack(side='left', fill='x', expand=True, ipady=5, padx=(14, 0))

        # 卡片 4：日志
        c4 = self._card(main, accent=ACC_SLATE)
        c4.pack(fill='both', expand=True, padx=16, pady=(0, 12))
        h4 = self._sec(c4, '4', ACC_SLATE, '运行日志')
        self._sub_btn(h4, '清空', lambda: self.log.delete('1.0', 'end'), padx=8).pack(side='right')
        lw4 = tk.Frame(c4, bg=C_BORDER, highlightbackground=C_BORDER, highlightthickness=1)
        lw4.pack(fill='both', expand=True, padx=14, pady=(0, 10))
        self.log = scrolledtext.ScrolledText(lw4, height=6, font=('Consolas', 9), bg='#FBFDFF',
                                             fg=C_TEXT2, relief='flat', bd=0, wrap='word',
                                             insertbackground=C_TEXT)
        self.log.pack(fill='both', expand=True, padx=1, pady=1)
        self.log.insert('1.0', '就绪。请选择 BOM、采购订单表与输出目录，然后点「开始识别二供」。\n')

    # ---------- 滚动区自适应 ----------
    def _sync_scroll(self, _e=None):
        """宽度跟随画布；高度取「内容自然高度 / 画布高度」较大者，保证内容永不被压扁。"""
        try:
            cw = max(self.main_canvas.winfo_width(), 1)
            ch = max(self.main_canvas.winfo_height(), 1)
            need = self.main_frame.winfo_reqheight()
            h = max(need, ch)
            if self._main_w != cw:
                self._main_w = cw
                self.main_canvas.itemconfig(self._main_win, width=cw)
            if self._main_h != h:
                self._main_h = h
                self.main_canvas.itemconfig(self._main_win, height=h)
            self.main_canvas.configure(scrollregion=(0, 0, cw, h))
            # 内容放得下时自动隐藏滚动条，界面更干净
            want = h > ch
            if want != self._vsb_visible:
                self._vsb_visible = want
                if want:
                    self._vsb.pack(side='right', fill='y', before=self.main_canvas)
                else:
                    self._vsb.pack_forget()
                    self.main_canvas.yview_moveto(0)
        except Exception:
            pass

    def _bind_wheel(self):
        def _wheel(e):
            try:
                w = self.root.winfo_containing(e.x_root, e.y_root)
            except Exception:
                w = None
            if w is not None and w.winfo_class() in ('Text', 'Listbox', 'Treeview', 'TCombobox'):
                return
            try:
                self.main_canvas.yview_scroll(-1 if e.delta > 0 else 1, 'units')
            except Exception:
                pass
        try:
            self.root.bind_all('<MouseWheel>', _wheel)
        except Exception:
            pass

    # ---------- 数据填充 ----------
    def _prefill(self):
        for d in self.cfg.get('po_db_list', []):
            p = d.get('path', '') if isinstance(d, dict) else str(d)
            if p and os.path.exists(p) and p not in [x['path'] for x in self.po_list]:
                self.po_list.append({'path': p,
                                     'code_col': (d.get('code_col', '') if isinstance(d, dict) else ''),
                                     'supplier_col': (d.get('supplier_col', '') if isinstance(d, dict) else ''),
                                     'date_col': (d.get('date_col', '') if isinstance(d, dict) else '')})
        self.refresh_db_tree()

        d0 = self.cfg.get('last_bom_input_dir', '')
        if d0 and os.path.isdir(d0):
            names = self.cfg.get('bom_files') or []
            paths = [os.path.join(d0, n) for n in names if os.path.exists(os.path.join(d0, n))]
            if paths:
                self._set_boms(paths)
        if self.po_list:
            self.select_db(0)

    def refresh_db_tree(self):
        for i in self.tree_db.get_children():
            self.tree_db.delete(i)
        for d in self.po_list:
            self.tree_db.insert('', 'end', values=(os.path.basename(d['path']),
                                                   d.get('code_col', '') or '（自动）',
                                                   d.get('supplier_col', '') or '（自动）',
                                                   d.get('date_col', '') or '（自动）',
                                                   d['path']))

    def select_db(self, idx):
        """统一选中入口：程序化选中不会触发 <<TreeviewSelect>>，这里显式刷新。"""
        kids = self.tree_db.get_children()
        if not kids or idx < 0 or idx >= len(kids):
            return
        self.tree_db.selection_set(kids[idx])
        self.tree_db.focus(kids[idx])
        self.tree_db.see(kids[idx])
        self.on_db_selected()

    # ---------- 事件：BOM ----------
    def choose_boms(self):
        ps = filedialog.askopenfilenames(title='选择 BOM 文件',
                                         filetypes=[('Excel', '*.xlsx *.xlsm'), ('所有文件', '*.*')])
        if ps:
            self._set_boms(list(ps))

    def choose_bom_dir(self):
        d = filedialog.askdirectory(title='选择目录（该目录下所有 Excel 都会被加入）')
        if d:
            self._set_boms([os.path.join(d, f) for f in sorted(os.listdir(d))
                            if f.lower().endswith(('.xlsx', '.xlsm'))])

    def _set_boms(self, paths):
        added = 0
        for p in paths:
            if p not in self.bom_files:
                self.bom_files.append(p)
                self.bom_lb.insert('end', os.path.basename(p))
                added += 1
        if not added:
            return
        self.var_bom.set('已选择 %d 个 BOM 文件' % len(self.bom_files))
        self.lb_status.config(text='已就绪：待处理 %d 个 BOM' % len(self.bom_files))
        self.cfg['last_bom_input_dir'] = os.path.dirname(self.bom_files[0])
        self.log.insert('end', '[BOM] 已添加 %d 个文件\n' % added)

    def clear_boms(self):
        self.bom_files = []
        self.bom_lb.delete(0, 'end')
        self.var_bom.set('尚未选择文件（点击浏览，或直接把 Excel / 文件夹拖到此处）')

    # ---------- 事件：订单库 ----------
    def choose_pos(self):
        ps = filedialog.askopenfilenames(title='选择采购订单表',
                                         filetypes=[('Excel', '*.xlsx *.xlsm'), ('所有文件', '*.*')])
        if ps:
            self._add_pos(list(ps))

    def choose_po_dir(self):
        d = filedialog.askdirectory(title='选择目录（该目录下所有 Excel 都会被加入）')
        if d:
            self._add_pos([os.path.join(d, f) for f in sorted(os.listdir(d))
                           if f.lower().endswith(('.xlsx', '.xlsm'))])

    def _add_pos(self, paths):
        exist = {x['path'] for x in self.po_list}
        n = 0
        for p in paths:
            if p in exist:
                continue
            code, sup, date = '', '', ''
            try:
                code, sup, date = detect_po_columns(p)
            except Exception as e:
                self.log.insert('end', '  ⚠ 列识别失败 %s：%s\n' % (os.path.basename(p), e))
            self.po_list.append({'path': p, 'code_col': code, 'supplier_col': sup, 'date_col': date})
            n += 1
        if n:
            self.refresh_db_tree()
            self.log.insert('end', '[订单库] 已添加 %d 个采购订单表\n' % n)
            self.select_db(len(self.po_list) - 1)

    def del_po(self):
        sel = self.tree_db.selection()
        if not sel:
            return
        idx = self.tree_db.index(sel[0])
        self.po_list.pop(idx)
        self.refresh_db_tree()
        self._clear_preview()
        self.cur_db = None
        if self.po_list:
            self.select_db(min(idx, len(self.po_list) - 1))
        self.log.insert('end', '[订单库] 已删除 1 个\n')

    def move_po(self, delta):
        sel = self.tree_db.selection()
        if not sel:
            return
        i = self.tree_db.index(sel[0])
        j = i + delta
        if j < 0 or j >= len(self.po_list):
            return
        self.po_list[i], self.po_list[j] = self.po_list[j], self.po_list[i]
        self.refresh_db_tree()
        self.select_db(j)

    def on_db_selected(self, _e=None):
        sel = self.tree_db.selection()
        if not sel:
            return
        idx = self.tree_db.index(sel[0])
        self.cur_db = idx
        d = self.po_list[idx]
        info = self._inspect(d['path'])
        dropdown = info[2] if info else []
        for combo in (self.combo_code, self.combo_sup, self.combo_date):
            combo['values'] = dropdown
        self._set_combo(self.combo_code, dropdown, d.get('code_col', ''))
        self._set_combo(self.combo_sup, dropdown, d.get('supplier_col', ''))
        self._set_combo(self.combo_date, dropdown, d.get('date_col', ''))
        self._render_preview(info)

    @staticmethod
    def _set_combo(combo, dropdown, letter):
        combo.set('')
        if not letter:
            return
        for opt in dropdown:
            if parse_col_letter(opt) == letter.upper():
                combo.set(opt)
                return
        combo.set(letter)

    def on_col_changed(self, _e=None):
        if self.cur_db is None or self.cur_db >= len(self.po_list):
            return
        d = self.po_list[self.cur_db]
        d['code_col'] = parse_col_letter(self.combo_code.get())
        d['supplier_col'] = parse_col_letter(self.combo_sup.get())
        d['date_col'] = parse_col_letter(self.combo_date.get())
        self.refresh_db_tree()
        self.select_db(self.cur_db)

    def _inspect(self, path):
        if path not in self._inspect_cache:
            try:
                info = fast_inspect_excel(path)
                if not info or not info[1]:
                    self.log.insert('end', '  ⚠ 样本透视解析为空：%s\n' % os.path.basename(path))
                self._inspect_cache[path] = info or ([], [], [], '', '', '')
            except Exception as e:
                self.log.insert('end', '  ⚠ 样本透视解析失败 %s：%r\n' % (os.path.basename(path), e))
                self._inspect_cache[path] = ([], [], [], '', '', '')
        return self._inspect_cache[path]

    def _clear_preview(self):
        self.tree_pv.delete(*self.tree_pv.get_children())
        self.tree_pv['columns'] = ()
        for combo in (self.combo_code, self.combo_sup, self.combo_date):
            combo['values'] = []
            combo.set('')

    def _render_preview(self, info):
        self.tree_pv.delete(*self.tree_pv.get_children())
        if not info or not info[1]:
            self.tree_pv['columns'] = ()
            return
        preview = info[1]
        ncol = max(len(r) for r in preview)
        cols = ['c%d' % i for i in range(ncol)]
        self.tree_pv['columns'] = cols
        head = preview[0]
        for i in range(ncol):
            h = str(head[i] or '') if i < len(head) else ''
            self.tree_pv.heading('c%d' % i, text='[%s] %s' % (get_column_letter(i + 1), h))
            self.tree_pv.column('c%d' % i, width=110, anchor='w')
        for row in preview[1:]:
            vals = [('' if v is None else str(v))[:22] for v in list(row) + [''] * (ncol - len(row))]
            self.tree_pv.insert('', 'end', values=vals)

    # ---------- 事件：输出 ----------
    def choose_out(self):
        d = filedialog.askdirectory(title='选择输出目录')
        if d:
            self.var_out.set(d)

    def open_out(self):
        d = self.var_out.get().strip()
        if d and os.path.isdir(d):
            try:
                os.startfile(d)
            except Exception:
                pass

    # ---------- 拖放 ----------
    def _enable_dnd(self):
        """挂接文件/文件夹拖放（原生实现，取代会闪退的 windnd）。"""
        try:
            self.root.update_idletasks()
        except Exception:
            pass

        self._dnd_stamp = [0.0, ()]

        def collect(files):
            out = []
            for f in files:
                p = f if isinstance(f, str) else str(f)
                if os.path.isfile(p) and p.lower().endswith(('.xlsx', '.xlsm')):
                    out.append(p)
                elif os.path.isdir(p):
                    for r, dirs, fs in os.walk(p):
                        dirs[:] = [d for d in dirs if not d.startswith('.')]
                        for name in fs:
                            if name.lower().endswith(('.xlsx', '.xlsm')):
                                out.append(os.path.join(r, name))
            seen, uniq = set(), []
            for p in out:
                if p not in seen:
                    seen.add(p)
                    uniq.append(p)
            return uniq

        def fresh(ps):
            """父/子窗口可能各收到一次消息，同一批文件 0.5s 内只处理一次。"""
            now = time.time()
            key = tuple(ps)
            if key == self._dnd_stamp[1] and now - self._dnd_stamp[0] < 0.5:
                return False
            self._dnd_stamp = [now, key]
            return True

        def on_bom(files):
            ps = collect(files)
            if ps and fresh(ps):
                self._set_boms(ps)
                self.log.insert('end', '[拖放] BOM 卡片收到 %d 个文件\n' % len(ps))
                self.log.see('end')

        def on_po(files):
            ps = collect(files)
            if ps and fresh(ps):
                self._add_pos(ps)
                self.log.insert('end', '[拖放] 订单库卡片收到 %d 个文件\n' % len(ps))
                self.log.see('end')

        targets = [(self.card_bom, on_bom), (self.bom_lb, on_bom),
                   (self.card_db, on_po), (self.tree_db, on_po)]
        ok = False
        for w, cb in targets:
            try:
                if enable_file_drop(w, cb, self.root):
                    ok = True
            except Exception:
                pass
        if not ok:
            self.log.insert('end', '⚠ 拖放功能不可用（不影响使用，请点击「浏览文件...」）\n')

    # ---------- 运行 ----------
    def on_start(self):
        if not self.bom_files:
            messagebox.showwarning('提示', '请先选择至少一个 BOM 文件。')
            return
        if not self.po_list:
            messagebox.showwarning('提示', '请先选择采购订单表（最新订单）。')
            return
        out = self.var_out.get().strip()
        if not out or not os.path.isdir(out):
            messagebox.showwarning('提示', '请先选择有效的输出目录。')
            return

        # 未识别出列的库，兜底再试一次
        for d in self.po_list:
            if not (d.get('code_col') and d.get('supplier_col')):
                try:
                    c, s, dt = detect_po_columns(d['path'])
                    d['code_col'] = d.get('code_col') or c or 'E'
                    d['supplier_col'] = d.get('supplier_col') or s or 'D'
                    d['date_col'] = d.get('date_col') or dt or 'B'
                except Exception:
                    pass

        self.cfg['po_db_list'] = self.po_list
        self.cfg['last_output_dir'] = out
        self.cfg['bom_files'] = [os.path.basename(p) for p in self.bom_files]
        self.cfg['add_suffix'] = bool(self.var_suffix.get())
        save_config(self.cfg)

        self.result_paths = []
        self.btn_run.config(state='disabled', text='识别中...')
        self.progress.config(mode='determinate', maximum=1, value=0)
        self.lb_percent.config(text='0%')
        self.log.insert('end', '\n================ 开始识别 ================\n')

        threading.Thread(target=run_task,
                         args=(list(self.bom_files), list(self.po_list), out, self.cfg, self.q),
                         daemon=True).start()
        self._poll()

    def _poll(self):
        try:
            while True:
                msg = self.q.get_nowait()
                kind = msg[0]
                if kind == 'log':
                    self.log.insert('end', msg[1] + '\n')
                    self.log.see('end')
                elif kind == 'progress':
                    cur, tot = msg[1], max(msg[2], 1)
                    self.progress.config(maximum=tot, value=cur)
                    self.lb_percent.config(text='%d%%' % int(cur / tot * 100))
                elif kind == 'done':
                    self.btn_run.config(state='normal', text='▶  开始识别二供')
                    if msg[1]:
                        self.result_paths = msg[1]
                        self.progress.config(value=self.progress['maximum'])
                        self.lb_percent.config(text='100%')
                        self.lb_status.config(text='✓ 完成：已生成 %d 个结果文件' % len(msg[1]))
                        if messagebox.askyesno('完成', '已生成 %d 个结果文件，保存在：\n%s\n\n现在打开输出目录吗？'
                                               % (len(msg[1]), self.var_out.get())):
                            self.open_out()
                    else:
                        self.lb_status.config(text='⚠ 未生成结果，请查看日志')
                        messagebox.showwarning('未完成', '没有生成结果，请查看下方运行日志。')
        except queue.Empty:
            pass
        self.root.after(120, self._poll)


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == '__main__':
    # 启动兜底：出错写日志并弹窗，避免双击后窗口一闪就没
    try:
        main()
    except Exception:
        _msg = traceback.format_exc()
        try:
            with open(os.path.join(BASE_DIR, 'gui_error.log'), 'w', encoding='utf-8') as _f:
                _f.write(_msg)
        except Exception:
            pass
        try:
            from tkinter import messagebox as _mb
            _mb.showerror('%s 启动失败' % APP_TITLE, _msg[-1500:])
        except Exception:
            pass
