import streamlit as st
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side)
from openpyxl.utils import get_column_letter
import random
import copy
from collections import defaultdict
from io import BytesIO
import re
import uuid
import zipfile

# ===========================
# 常數定義
# ===========================
PERIODS = ['1', '2', '3', '4', 'E', '5', '6', '7', '8', '9']
PERIOD_IDX = {p: i for i, p in enumerate(PERIODS)}
PERIOD_TIMES = {
    '1': '08:10-09:00', '2': '09:10-10:00', '3': '10:10-11:00',
    '4': '11:10-12:00', 'E': '12:10-13:00', '5': '13:10-14:00',
    '6': '14:10-15:00', '7': '15:10-16:00', '8': '16:10-17:00',
    '9': '17:10-18:00'
}
WEEKDAYS = ['一', '二', '三', '四', '五']
WEEKDAY_FULL = {'一': '星期一', '二': '星期二', '三': '星期三', '四': '星期四', '五': '星期五'}

# ── 碩專班專用 ──────────────────────────────────────────────────────────
EVENING_PERIODS = ['A', 'B', 'C', 'D']
EVENING_TIMES = {
    'A': '18:25-19:15',
    'B': '19:20-20:10',
    'C': '20:20-21:10',
    'D': '21:15-22:05',
}
PRO_DAYS = ['五', '六']
PRO_WEEKDAY_FULL = {'五': '星期五', '六': '星期六'}
PRO_DAY_PERIODS = {
    '五': EVENING_PERIODS,
    '六': PERIODS + EVENING_PERIODS,
}
ALL_PERIOD_TIMES = {**PERIOD_TIMES, **EVENING_TIMES}

PRO_VALID_PAIRS = [['1','2'], ['3','4'], ['5','6'], ['7','8'], ['A','B'], ['C','D']]

def _pro_valid_slots(pool, n):
    if n == 2:
        return [p for p in PRO_VALID_PAIRS if all(x in pool for x in p)]
    if 'A' in pool:
        boundary = pool.index('A')
        daytime = pool[:boundary]
        evening = pool[boundary:]
    else:
        daytime = pool
        evening = []
    result = []
    for seg in [daytime, evening]:
        for i in range(len(seg) - n + 1):
            result.append(seg[i:i+n])
    return result

PRO_SLOTS = {}
for _h in range(1, 5):
    for _d, _pool in PRO_DAY_PERIODS.items():
        PRO_SLOTS[(_d, _h)] = _pro_valid_slots(_pool, _h)

VALID_CONSECUTIVE = {
    1: [['1'], ['2'], ['3'], ['4'], ['E'], ['5'], ['6'], ['7'], ['8'], ['9']],
    2: [['1','2'], ['3','4'], ['5','6'], ['7','8']],
    3: [['7','8','9'], ['5','6','7'], ['3','4','E'], ['E','5','6']],
}

REQUIRED_3H_VALID = [['7','8','9']]


# ===========================
# ★ 老師姓名工具函式
# ===========================

def normalize_teacher_name(name: str) -> str:
    """
    移除老師姓名後括號內容。
    例如：'OOO(資科聘)' → 'OOO'
          'XXX（兼任）'  → 'XXX'
    """
    if not name:
        return name
    return re.sub(r'[（(][^）)]*[）)]', '', name).strip()


def parse_multi_teacher(teacher_str: str):
    """
    解析多老師兼課格式，例如 '"OOO2 XXX1"' → [('OOO', 2), ('XXX', 1)]
    格式規則：姓名後緊接數字代表該老師負責的學時數。
    若不符合多老師格式（少於兩位老師），回傳 None。
    """
    if not teacher_str:
        return None
    # 移除可能包裹的引號（全形 "" 或半形 ""）
    cleaned = teacher_str.strip().strip('"').strip('\u201c').strip('\u201d')
    matches = re.findall(r'([^\d\s]+?)(\d+)', cleaned)
    if len(matches) >= 2:
        result = [(m[0].strip(), int(m[1])) for m in matches if m[0].strip()]
        if len(result) >= 2:
            return result
    return None


# ===========================
# 教師可用時間
# ===========================
def _parse_teacher_df(df, teacher_name):
    teacher_slots = {}
    period_col = None
    for col in df.columns:
        if str(col).strip() in ('節次', '節', 'period', 'Period', '節数'):
            period_col = col
            break
    if period_col is None and len(df.columns) > 0:
        period_col = df.columns[0]

    # ★ 修正：加入 '六' 以支援碩專班星期六時段
    for day in ['一', '二', '三', '四', '五', '六']:
        day_col = None
        for col in df.columns:
            if str(col).strip() == day:
                day_col = col
                break
        if day_col is None:
            continue
        teacher_slots[day] = {}
        for _, row in df.iterrows():
            period = row.get(period_col) if period_col else None
            if period is None or (isinstance(period, float) and pd.isna(period)):
                continue
            try:
                p_str = str(period).strip()
                if p_str.upper() == 'E':
                    period_key = 'E'
                elif p_str.upper() in ('A', 'B', 'C', 'D'):
                    period_key = p_str.upper()
                elif '.' in p_str:
                    period_key = str(int(float(p_str)))
                else:
                    period_key = p_str
            except Exception:
                period_key = str(period).strip()

            val = row[day_col]
            if isinstance(val, float) and pd.isna(val):
                is_avail = True
            elif str(val).strip() in ('0', '0.0', '×', 'x', 'X', '✗', 'N', 'n'):
                is_avail = False
            else:
                is_avail = True
            teacher_slots[day][period_key] = is_avail

    blocked = sum(1 for d in teacher_slots for p, ok in teacher_slots[d].items() if not ok)
    return teacher_slots, blocked


def _sem_suffix_parse(name_stem: str):
    """
    解析檔名 stem 中的學期後綴。
    回傳 (teacher_name, semester_key)
      semester_key = 'upper' | 'lower' | None（無後綴）
    """
    for suffix, key in [('_上學期', 'upper'), ('_下學期', 'lower'),
                         ('_上学期', 'upper'), ('_下学期', 'lower')]:
        if name_stem.endswith(suffix):
            return name_stem[:-len(suffix)].strip(), key
    return name_stem.strip(), None


def _merge_sem_slots(availability, teacher_name, slots, sem_key, log_label, logs):
    """
    將 slots 合併進 availability[teacher_name]。
    - sem_key=None  → 整學年（直接存 {day:{period:bool}}，向下相容）
    - sem_key=upper/lower → 學期別（存 {'upper':…, 'lower':…}）
    """
    blocked = sum(1 for d in slots for p, ok in slots[d].items() if not ok)
    sem_label = {'upper': '上學期', 'lower': '下學期', None: ''}[sem_key]

    if sem_key is None:
        existing = availability.get(teacher_name, {})
        if 'upper' in existing or 'lower' in existing:
            for k in ('upper', 'lower'):
                if k not in existing:
                    existing[k] = slots
            availability[teacher_name] = existing
        else:
            availability[teacher_name] = slots
    else:
        existing = availability.get(teacher_name, {})
        if existing and 'upper' not in existing and 'lower' not in existing:
            old_slots = existing
            existing = {}
            for k in ('upper', 'lower'):
                if k not in existing:
                    existing[k] = old_slots
        existing[sem_key] = slots
        availability[teacher_name] = existing

    sem_str = f'（{sem_label}）' if sem_label else ''
    if blocked:
        logs.append(f'✓ {teacher_name}{sem_str}（{log_label}）：{blocked} 個不可用時段')
    else:
        logs.append(f'✓ {teacher_name}{sem_str}（{log_label}）：所有時段可用')


def load_teacher_availability(teacher_files):
    import chardet
    availability = {}
    logs = []

    for tf in teacher_files:
        fname = tf.name
        ext = fname.rsplit('.', 1)[-1].lower() if '.' in fname else ''

        try:
            if ext in ('xlsx', 'xls', 'xlsm'):
                tf.seek(0)
                xl = pd.ExcelFile(tf)
                sheets = xl.sheet_names

                if len(sheets) == 1:
                    stem = fname.rsplit('.', 1)[0]
                    teacher_name, sem_key = _sem_suffix_parse(stem)
                    df = pd.read_excel(tf, sheet_name=sheets[0])
                    slots, _ = _parse_teacher_df(df, teacher_name)
                    _merge_sem_slots(availability, teacher_name, slots, sem_key, 'Excel', logs)
                else:
                    for sheet_name in sheets:
                        stem = str(sheet_name).strip()
                        teacher_name, sem_key = _sem_suffix_parse(stem)
                        df = pd.read_excel(tf, sheet_name=sheet_name)
                        slots, _ = _parse_teacher_df(df, teacher_name)
                        _merge_sem_slots(availability, teacher_name, slots, sem_key,
                                         f'{fname}/{sheet_name}', logs)
            else:
                stem = fname.rsplit('.', 1)[0]
                teacher_name, sem_key = _sem_suffix_parse(stem)
                raw = tf.read(); tf.seek(0)
                detected = chardet.detect(raw).get('encoding', 'utf-8') or 'utf-8'
                encodings = [detected, 'utf-8-sig', 'utf-8', 'big5', 'cp950', 'gbk', 'latin1']
                df = None
                for enc in encodings:
                    try:
                        tf.seek(0)
                        df = pd.read_csv(tf, encoding=enc)
                        break
                    except Exception:
                        continue

                if df is None:
                    logs.append(f'⚠️ 無法讀取 {fname}')
                    continue

                slots, _ = _parse_teacher_df(df, teacher_name)
                _merge_sem_slots(availability, teacher_name, slots, sem_key, 'CSV', logs)

        except Exception as e:
            logs.append(f'⚠️ {fname} 讀取失敗：{e}')

    return availability, logs


def teacher_is_available(teacher_name, day, periods, teacher_availability, semester=None):
    """
    查詢教師在指定日期/節次是否可排課。
    - 先正規化姓名（移除括號）
    - 支援學期別查詢：若 availability 存有 upper/lower 學期資料，
      依傳入的 semester 查對應學期；未傳 semester 時取兩學期交集（皆可用才算可用）
    - 向下相容舊格式（整學年單一 dict）
    - 支援星期六（碩專班）
    """
    if not teacher_name or teacher_name in ('', '無', 'nan'):
        return True
    normalized = normalize_teacher_name(teacher_name)
    avail = teacher_availability.get(normalized) or teacher_availability.get(teacher_name)
    if not avail:
        return True

    # ── 判斷是否為學期別格式 ─────────────────────────────────────────────
    is_semester_aware = ('upper' in avail or 'lower' in avail)

    if is_semester_aware:
        if semester:
            day_slots = avail.get(semester, {}).get(day)
        else:
            for sem_key in ('upper', 'lower'):
                ds = avail.get(sem_key, {}).get(day)
                if ds:
                    for p in periods:
                        if not ds.get(str(p), True):
                            return False
            return True
        if not day_slots:
            return True
    else:
        # 整學年格式（舊格式向下相容）
        day_slots = avail.get(day)
        if not day_slots:
            return True

    for p in periods:
        if not day_slots.get(str(p), True):
            return False
    return True


# ===========================
# 資料讀取
# ===========================
def read_course_excel(uploaded_file):
    xl = pd.ExcelFile(uploaded_file)
    all_entries = []

    sheet_degree_map = {
        '學士班': 'bachelor',
        '碩士班': 'master',
        '碩專班': 'master_pro',
        '第二專長': 'second_specialty',
    }

    for sheet_name in xl.sheet_names:
        if '注意事項' in sheet_name:
            continue

        degree = 'bachelor'
        for key, val in sheet_degree_map.items():
            if key in sheet_name:
                degree = val
                break

        df = pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None)

        header_row = 0
        for i, row in df.iterrows():
            if '班級' in str(row[0]):
                header_row = i
                break

        current_class = None
        current_code = None
        prev_main_entry = None

        for idx, row in df.iterrows():
            if idx <= header_row:
                continue

            def get(col, default=''):
                v = row[col] if col < len(row) else None
                if v is None or (isinstance(v, float) and np.isnan(v)):
                    return default
                return str(v).strip()

            def get_num(col, default=0):
                v = row[col] if col < len(row) else None
                if v is None or (isinstance(v, float) and np.isnan(v)):
                    return default
                try:
                    return int(float(v))
                except:
                    return default

            cls = get(0)
            if cls and cls not in ['nan', '備註：', '永續課程', '自113']:
                if not cls.startswith('永續') and not cls.startswith('自'):
                    current_class = cls

            course_name = get(2)
            if not course_name or course_name in ['nan']:
                prev_main_entry = None
                continue

            if course_name.startswith('永續') or course_name.startswith('自1') or current_class is None:
                continue

            code = get(1)
            if code:
                current_code = code

            teacher_raw = get(8)
            multi_teacher = parse_multi_teacher(teacher_raw) if teacher_raw else None

            entry = {
                'id': str(uuid.uuid4()),
                'class_name': current_class,
                'code': current_code or '',
                'name': course_name,
                'type': get(3),
                'credits_upper': get_num(4),
                'credits_lower': get_num(5),
                'hours_upper': get_num(6),
                'hours_lower': get_num(7),
                'teacher': teacher_raw,
                'multi_teacher': multi_teacher,
                'combined': get(9),
                'notes': get(10),
                'course_type': get(11),
                'time_annotation': get(12),
                'classroom': get(13),
                'degree': degree,
                'sheet_name': sheet_name,
                'companion_of': None,
                'is_tutoring': False,
            }

            raw_class = row[0]
            class_is_blank = (raw_class is None
                               or (isinstance(raw_class, float) and np.isnan(raw_class))
                               or str(raw_class).strip() == '')
            name_has_tutoring = ('輔導' in course_name or course_name.endswith('(輔導)'))
            code_is_blank = (not code or code in ('', 'nan'))
            is_companion = name_has_tutoring and (class_is_blank or code_is_blank)
            if is_companion and prev_main_entry:
                entry['companion_of'] = prev_main_entry['id']
                entry['is_tutoring'] = True
                entry['class_name'] = prev_main_entry['class_name']
                entry['code'] = prev_main_entry['code']
                if not entry['teacher']:
                    entry['teacher'] = prev_main_entry['teacher']

            all_entries.append(entry)

            if not entry['is_tutoring']:
                prev_main_entry = entry

    return all_entries


# ===========================
# 時間標注解析
# ===========================
def parse_time_annotation(time_str):
    if not time_str or time_str in ['nan', 'None', '']:
        return None

    s = time_str.strip()
    if '不須排課' in s:
        return {'skip': True}

    if '不拆分' in s:
        return {'no_split': True}

    parts = [p.strip() for p in s.split(',')]
    if len(parts) < 2:
        return None

    day = parts[0]
    all_valid_days = WEEKDAYS + ['六']
    if day not in all_valid_days:
        return None

    periods_str = parts[1]
    periods = []
    i = 0
    while i < len(periods_str):
        c = periods_str[i]
        if c in ('E', 'A', 'B', 'C', 'D'):
            periods.append(c)
        elif c.isdigit():
            periods.append(c)
        i += 1

    week = 'all'
    if len(parts) >= 3:
        if '單' in parts[2]:
            week = 'odd'
        elif '雙' in parts[2]:
            week = 'even'

    return {'fixed': True, 'day': day, 'periods': periods, 'week': week}


# ===========================
# 可排時段產生
# ===========================
def get_candidate_slots(hours, degree, course_type, is_required, combined_type,
                        week_type='any', exclude_78=False):
    candidates = []

    if degree == 'second_specialty':
        special_days = [
            ('一', ['1','2','3','4']),
            ('三', ['5','6','7','8']),
            ('五', ['5','6','7','8']),
        ]
        for day, all_p in special_days:
            if hours == 2:
                candidates += [(day, all_p[:2], 'all'), (day, all_p[2:], 'all')]
            elif hours == 3:
                candidates += [(day, all_p[:3], 'all')]
            elif hours == 4:
                candidates += [(day, all_p, 'all')]
        return candidates

    if degree == 'master_pro':
        for day in PRO_DAYS:
            for periods in PRO_SLOTS.get((day, hours), []):
                candidates.append((day, periods, 'all'))
        random.shuffle(candidates)
        return candidates

    if degree == 'master':
        slots_by_hours = {
            3: [['2','3','4'],['3','4','E'],['E','5','6'],['7','8','9']],
            2: [['1','2'],['3','4'],['5','6'],['7','8']],
        }
        for day in WEEKDAYS:
            for periods in slots_by_hours.get(hours, []):
                candidates.append((day, periods, 'all'))

    is_remote = '遠距' in combined_type

    for day in WEEKDAYS:
        if hours == 1:
            for p in PERIODS:
                candidates.append((day, [p], 'all'))

        elif hours == 2:
            if is_remote:
                two_h_slots = [['1','2'],['3','4'],['5','6'],['7','8']]
            else:
                two_h_slots = [['3','4'],['5','6']]
                if not exclude_78:
                    two_h_slots.append(['7','8'])
            for pp in two_h_slots:
                candidates.append((day, pp, 'all'))

        elif hours == 3:
            if is_required:
                candidates.append((day, ['7','8','9'], 'all'))
            else:
                for pp in [['3','4','E'],['E','5','6'],['7','8','9']]:
                    candidates.append((day, pp, 'all'))

        elif hours == 4:
            if is_remote:
                for pp in [['1','2','3','4'],['5','6','7','8']]:
                    candidates.append((day, pp, 'all'))
            else:
                candidates.append((day, ['5','6','7','8'], 'all'))

    can_biweekly = degree == 'bachelor' and (is_required or hours == 1)
    if week_type == 'any' and can_biweekly:
        extra = []
        for day, periods, _ in candidates:
            extra.append((day, periods, 'odd'))
            extra.append((day, periods, 'even'))
        candidates += extra

    if is_required:
        candidates = [(d, p, w) for d, p, w in candidates
                      if 'E' not in p or len(p) == 1]

    random.shuffle(candidates)
    return candidates


# ===========================
# 衝突偵測 (隔週感知)
# ===========================
def weeks_overlap(w1, w2):
    if w1 == 'all' or w2 == 'all':
        return True
    return w1 == w2


def slots_conflict(day1, periods1, week1, day2, periods2, week2):
    if day1 != day2:
        return False
    if not weeks_overlap(week1, week2):
        return False
    return bool(set(periods1) & set(periods2))


def get_all_classes_for_combined(class_name, combined_info, all_class_names):
    if not combined_info or 'AB合班' not in combined_info:
        return [class_name]
    prefix = re.sub(r'[AB]$', '', class_name)
    result = [c for c in all_class_names if c.startswith(prefix)]
    if not result:
        result = [class_name]
    return result


# ===========================
# 3學分必修課程預處理
# ===========================
def preprocess_3credit_required_courses(entries):
    processed = []
    skip_ids = set()

    for entry in entries:
        if entry['id'] in skip_ids:
            continue

        companion = None
        for e2 in entries:
            if e2.get('companion_of') == entry['id']:
                companion = e2
                break

        is_3cr_required_bachelor = (
            entry['degree'] == 'bachelor'
            and entry['type'] == '必'
            and not entry['is_tutoring']
        )

        for sem in ['upper', 'lower']:
            hours_key = f'hours_{sem}'
            hours = entry.get(hours_key, 0)
            if hours == 0:
                continue

            if is_3cr_required_bachelor and hours == 3:

                # ── 不拆分模式 ────────────────────────────────────────────
                is_no_split = '不拆分' in str(entry.get('time_annotation') or '')

                if is_no_split:
                    if companion:
                        unit_main_3h = {
                            **entry,
                            'id': str(uuid.uuid4()),
                            'semester': sem,
                            'sched_hours': 3,
                            'week': 'all',
                            'split_role': 'main_3h',
                            'split_group': entry['id'] + '_' + sem + '_m2',
                            'method': 2,
                            'day': None, 'periods': None, 'assigned_week': None,
                        }
                        unit_tutor2 = {
                            **companion,
                            'id': str(uuid.uuid4()),
                            'class_name': entry['class_name'],
                            'semester': sem,
                            'sched_hours': 2,
                            'week': 'flex',
                            'split_role': 'tutor_3h_method2',
                            'split_group': entry['id'] + '_' + sem + '_m2',
                            'method': 2,
                            'day': None, 'periods': None, 'assigned_week': None,
                        }
                        processed += [unit_main_3h, unit_tutor2]
                        skip_ids.add(companion['id'])
                    else:
                        unit = {
                            **entry,
                            'id': str(uuid.uuid4()),
                            'semester': sem,
                            'sched_hours': 3,
                            'week': 'all',
                            'split_role': 'main_3h_no_tutor',
                            'split_group': entry['id'] + '_' + sem,
                            'method': 1,
                            'day': None, 'periods': None, 'assigned_week': None,
                        }
                        processed.append(unit)
                    continue

                # ── 原本雙方法邏輯 ─────────────────────────────────────────
                if companion:
                    comp_hours = companion.get(hours_key, 0)

                    unit_main_fixed = {
                        **entry,
                        'id': str(uuid.uuid4()),
                        'semester': sem,
                        'sched_hours': 2,
                        'week': 'all',
                        'split_role': 'main_fixed',
                        'split_group': entry['id'] + '_' + sem,
                        'method': 1,
                        'day': None, 'periods': None, 'assigned_week': None,
                    }
                    unit_main_biweekly = {
                        **entry,
                        'id': str(uuid.uuid4()),
                        'semester': sem,
                        'sched_hours': 2,
                        'week': 'odd',
                        'split_role': 'main_biweekly',
                        'split_group': entry['id'] + '_' + sem,
                        'method': 1,
                        'biweekly_pair_role': 'primary',
                        'day': None, 'periods': None, 'assigned_week': None,
                    }
                    unit_tutor = {
                        **companion,
                        'id': str(uuid.uuid4()),
                        'class_name': entry['class_name'],
                        'semester': sem,
                        'sched_hours': 2,
                        'week': 'even',
                        'split_role': 'tutor_biweekly',
                        'split_group': entry['id'] + '_' + sem,
                        'method': 1,
                        'biweekly_pair_of': unit_main_biweekly['id'],
                        'day': None, 'periods': None, 'assigned_week': None,
                    }
                    unit_main_biweekly['biweekly_pair_of_tutor'] = unit_tutor['id']

                    processed += [unit_main_fixed, unit_main_biweekly, unit_tutor]

                    unit_main_3h = {
                        **entry,
                        'id': str(uuid.uuid4()),
                        'semester': sem,
                        'sched_hours': 3,
                        'week': 'all',
                        'split_role': 'main_3h',
                        'split_group': entry['id'] + '_' + sem + '_m2',
                        'method': 2,
                        'day': None, 'periods': None, 'assigned_week': None,
                    }
                    unit_tutor2 = {
                        **companion,
                        'id': str(uuid.uuid4()),
                        'class_name': entry['class_name'],
                        'semester': sem,
                        'sched_hours': 2,
                        'week': 'flex',
                        'split_role': 'tutor_3h_method2',
                        'split_group': entry['id'] + '_' + sem + '_m2',
                        'method': 2,
                        'day': None, 'periods': None, 'assigned_week': None,
                    }
                    processed += [unit_main_3h, unit_tutor2]

                else:
                    unit = {
                        **entry,
                        'id': str(uuid.uuid4()),
                        'semester': sem,
                        'sched_hours': 3,
                        'week': 'all',
                        'split_role': 'main_3h_no_tutor',
                        'split_group': entry['id'] + '_' + sem,
                        'method': 1,
                        'day': None, 'periods': None, 'assigned_week': None,
                    }
                    processed.append(unit)

                    unit_all = {
                        **entry,
                        'id': str(uuid.uuid4()),
                        'semester': sem,
                        'sched_hours': 2,
                        'week': 'all',
                        'split_role': 'main_2h_fixed',
                        'split_group': entry['id'] + '_' + sem + '_m2',
                        'method': 2,
                        'day': None, 'periods': None, 'assigned_week': None,
                    }
                    unit_bi = {
                        **entry,
                        'id': str(uuid.uuid4()),
                        'semester': sem,
                        'sched_hours': 2,
                        'week': 'flex',
                        'split_role': 'main_2h_biweekly',
                        'split_group': entry['id'] + '_' + sem + '_m2',
                        'method': 2,
                        'day': None, 'periods': None, 'assigned_week': None,
                    }
                    processed += [unit_all, unit_bi]

                if companion:
                    skip_ids.add(companion['id'])

            else:
                if not entry['is_tutoring'] or entry.get('companion_of') is None:
                    is_1cr_required = (
                        hours == 1
                        and entry['type'] == '必'
                        and entry['degree'] == 'bachelor'
                        and '輔導' not in entry['name']
                    )
                    if is_1cr_required:
                        group_id = entry['id'] + '_' + sem + '_1cr'
                        for wk in ['odd', 'even']:
                            unit = {
                                **entry,
                                'id': str(uuid.uuid4()),
                                'semester': sem,
                                'sched_hours': 1,
                                'week': wk,
                                'split_role': f'1cr_{wk}',
                                'split_group': group_id,
                                'method': 3,
                                'day': None, 'periods': None, 'assigned_week': None,
                            }
                            processed.append(unit)

                    # ★ 多老師兼課 3 學分選修 → method=4 (2 all + 2 flex)
                    elif (entry.get('multi_teacher')
                          and hours == 3
                          and entry['type'] == '選'):
                        mt = entry['multi_teacher']
                        mt_sorted = sorted(mt, key=lambda x: x[1], reverse=True)
                        teacher_a, hours_a = mt_sorted[0]
                        teacher_b, hours_b = mt_sorted[1]

                        group_id = entry['id'] + '_' + sem + '_mt'
                        unit_all = {
                            **entry,
                            'id': str(uuid.uuid4()),
                            'semester': sem,
                            'sched_hours': 2,
                            'week': 'all',
                            'teacher': teacher_a,
                            'multi_teacher': None,
                            'split_role': 'multi_all',
                            'split_group': group_id,
                            'method': 4,
                            'day': None, 'periods': None, 'assigned_week': None,
                        }
                        unit_flex = {
                            **entry,
                            'id': str(uuid.uuid4()),
                            'semester': sem,
                            'sched_hours': 2,
                            'week': 'flex',
                            'teacher': teacher_b,
                            'multi_teacher': None,
                            'split_role': 'multi_flex',
                            'split_group': group_id,
                            'method': 4,
                            'day': None, 'periods': None, 'assigned_week': None,
                        }
                        processed += [unit_all, unit_flex]

                    else:
                        unit = {
                            **entry,
                            'semester': sem,
                            'sched_hours': hours,
                            'week': 'all',
                            'split_role': 'normal',
                            'split_group': entry['id'] + '_' + sem,
                            'method': 0,
                            'day': None, 'periods': None, 'assigned_week': None,
                        }
                        processed.append(unit)

    return processed


# ===========================
# 排課單元最終化
# ===========================
def finalize_units(entries, raw_entries):
    all_class_names = list({e['class_name'] for e in raw_entries if e['class_name']})
    processed = preprocess_3credit_required_courses(raw_entries)

    fixed = []
    to_schedule = []

    fixed_or_skip_ids = set()
    for r in raw_entries:
        p = parse_time_annotation(r['time_annotation'])
        if p is not None and not p.get('no_split'):
            fixed_or_skip_ids.add(r['id'])

    for raw in raw_entries:
        if raw['is_tutoring']:
            continue

        parsed = parse_time_annotation(raw['time_annotation'])
        if parsed is None:
            continue

        if parsed.get('skip'):
            continue

        if parsed.get('no_split'):
            continue

        has_any_hours = (raw.get('hours_upper', 0) > 0 or raw.get('hours_lower', 0) > 0)
        has_zero_both = not has_any_hours

        for sem in ['upper', 'lower']:
            hours = raw.get(f'hours_{sem}', 0)

            if hours == 0 and not has_zero_both:
                continue

            sched_h = hours if hours > 0 else len(parsed['periods'])

            unit = {
                **raw,
                'semester': sem,
                'sched_hours': sched_h,
                'week': parsed['week'],
                'split_role': 'fixed',
                'split_group': raw['id'] + '_' + sem,
                'method': 0,
                'day': parsed['day'],
                'periods': parsed['periods'],
                'assigned_week': parsed['week'],
                'is_fixed': True,
            }
            unit['combined_classes'] = get_all_classes_for_combined(
                raw['class_name'], raw['combined'], all_class_names)
            fixed.append(unit)

    for unit in processed:
        orig = None
        for r in raw_entries:
            if (r['class_name'] == unit.get('class_name') and
                    r['name'] == unit.get('name') and
                    r['id'] in fixed_or_skip_ids):
                orig = r
                break

        if orig is not None:
            continue

        unit['combined_classes'] = get_all_classes_for_combined(
            unit['class_name'], unit.get('combined', ''), all_class_names)
        unit['is_fixed'] = False
        to_schedule.append(unit)

    return fixed, to_schedule, all_class_names


# ===========================
# 貪婪排課器
# ===========================
class GreedyScheduler:
    def __init__(self, fixed_units, to_schedule, all_class_names,
                 max_restarts=5, teacher_availability=None):
        self.fixed = fixed_units
        self.to_schedule = to_schedule
        self.all_class_names = all_class_names
        self.max_restarts = max_restarts
        self.teacher_availability = teacher_availability or {}
        self.schedule = []

    def _has_conflict(self, new_unit, existing_units):
        nd, np_, nw, ns = (new_unit.get('day'), new_unit.get('periods'),
                           new_unit.get('assigned_week', 'all'), new_unit.get('semester'))
        if not nd or not np_:
            return False

        new_classes = new_unit.get('combined_classes', [new_unit['class_name']])
        new_teacher = new_unit.get('teacher', '')

        for ex in existing_units:
            ed, ep, ew, es = (ex.get('day'), ex.get('periods'),
                               ex.get('assigned_week', 'all'), ex.get('semester'))
            if not ed or not ep:
                continue
            if not slots_conflict(nd, np_, nw, ed, ep, ew):
                continue

            if ns != es:
                continue

            ex_classes = ex.get('combined_classes', [ex['class_name']])
            if set(new_classes) & set(ex_classes):
                return True

            ex_teacher = ex.get('teacher', '')
            new_t_norm = normalize_teacher_name(new_teacher) if new_teacher else ''
            ex_t_norm  = normalize_teacher_name(ex_teacher)  if ex_teacher  else ''
            if (new_t_norm and ex_t_norm and
                    new_teacher not in ['無', 'nan', ''] and
                    ex_teacher  not in ['無', 'nan', ''] and
                    new_t_norm == ex_t_norm):
                return True

        return False

    def _teacher_ok(self, unit, day, periods):
        teacher = unit.get('teacher', '')
        semester = unit.get('semester')  # 'upper' | 'lower' | None
        return teacher_is_available(teacher, day, periods, self.teacher_availability, semester)

    def _try_assign_biweekly_pair(self, primary, companion, existing, exclude_78=False):
        candidates = get_candidate_slots(
            primary['sched_hours'],
            primary['degree'],
            primary.get('course_type', ''),
            primary['type'] == '必',
            primary.get('combined', ''),
            week_type='any',
            exclude_78=exclude_78,
        )

        for day, periods, _ in candidates:
            for p_week, c_week in [('odd', 'even'), ('even', 'odd')]:
                p_unit = {**primary,   'day': day, 'periods': periods, 'assigned_week': p_week}
                c_unit = {**companion, 'day': day, 'periods': periods, 'assigned_week': c_week}
                if (not self._has_conflict(p_unit, existing) and
                        not self._has_conflict(c_unit, existing) and
                        self._teacher_ok(primary,   day, periods) and
                        self._teacher_ok(companion, day, periods)):
                    return day, periods, p_week, c_week

        return None, None, None, None

    def _build_upper_map(self, schedule):
        upper_map = {}
        upper_groups = {}
        for u in schedule:
            if u.get('semester') == 'upper' and u.get('day'):
                keys = make_same_course_keys(
                    u['class_name'], u['name'], u.get('teacher', ''))
                slot = (u['day'], u['periods'], u.get('assigned_week', 'all'))
                role_slot = slot + (u.get('split_role', 'normal'),)
                for k in keys:
                    if k not in upper_map:
                        upper_map[k] = slot
                    upper_groups.setdefault(k, [])
                    if role_slot not in upper_groups[k]:
                        upper_groups[k].append(role_slot)
        return upper_map, upper_groups

    def _fill_biweekly_slots(self, schedule, assigned_ids, scheduled_base_keys=None):
        if scheduled_base_keys is None:
            scheduled_base_keys = set()

        occupied = {}
        for u in schedule:
            if u.get('day') and u.get('assigned_week') in ('odd', 'even'):
                key = (u['day'], tuple(u.get('periods', [])),
                       u.get('assigned_week'), u.get('semester'))
                occupied[key] = u

        unassigned = [
            u for u in self.to_schedule
            if u['id'] not in assigned_ids
            and u.get('degree') == 'bachelor'
            and not u.get('biweekly_pair_of')
            and not u.get('biweekly_pair_of_tutor')
        ]

        for u in unassigned:
            sg = u.get('split_group', u['id'])
            bk = sg[:-3] if sg.endswith('_m2') else sg
            if bk in scheduled_base_keys:
                continue

            h = u.get('sched_hours', 0)
            if not (u['type'] == '必' or h == 1):
                continue

            exclude_78 = (h == 2 and u.get('method', 0) in (1, 2))

            filled = False
            for (day, per_tuple, wk, sem), _ in list(occupied.items()):
                if sem != u.get('semester'):
                    continue
                other_wk = 'even' if wk == 'odd' else 'odd'
                opp_key = (day, per_tuple, other_wk, sem)
                if opp_key in occupied:
                    continue
                periods = list(per_tuple)
                if len(periods) != h:
                    continue
                if exclude_78 and periods == ['7', '8']:
                    continue
                if not self._teacher_ok(u, day, periods):
                    continue
                test = {**u, 'day': day, 'periods': periods, 'assigned_week': other_wk}
                if not self._has_conflict(test, schedule):
                    entry_u = dict(test)
                    schedule.append(entry_u)
                    assigned_ids.add(u['id'])
                    occupied[opp_key] = entry_u
                    filled = True
                    break

            if filled:
                continue

            cands = get_candidate_slots(
                h, u['degree'], u.get('course_type', ''),
                u['type'] == '必', u.get('combined', ''),
                week_type='any', exclude_78=exclude_78)
            for day, periods, week in cands:
                if week not in ('odd', 'even'):
                    continue
                if not self._teacher_ok(u, day, periods):
                    continue
                test = {**u, 'day': day, 'periods': periods, 'assigned_week': week}
                if not self._has_conflict(test, schedule):
                    entry_u = dict(test)
                    schedule.append(entry_u)
                    assigned_ids.add(u['id'])
                    occupied[(day, tuple(periods), week, u.get('semester'))] = entry_u
                    break

        return schedule

    def _upper_days_for_course(self, cls, name, teacher, upper_groups):
        preferred_roles = {'main_fixed', 'main_3h_no_tutor', 'main_3h', 'normal',
                           'multi_all', 'multi_flex'}
        days = []
        for k in make_same_course_keys(cls, name, teacher):
            for slot in upper_groups.get(k, []):
                day, periods, week, role = slot
                if role in preferred_roles:
                    days.append(day)
        return list(dict.fromkeys(days))

    def _try_bind_lower(self, unit, upper_map, upper_groups, schedule):
        if unit.get('semester') != 'lower':
            return None

        cls = unit['class_name']; name = unit['name']; teacher = unit.get('teacher', '')

        for k in make_same_course_keys(cls, name, teacher):
            if k in upper_map:
                day, periods, week = upper_map[k]
                test = {**unit, 'day': day, 'periods': periods, 'assigned_week': week}
                if not self._has_conflict(test, schedule) and self._teacher_ok(unit, day, periods):
                    return dict(test) | {'bound_from_upper': True}

        pref_days = self._upper_days_for_course(cls, name, teacher, upper_groups)
        for pref_day in pref_days:
            candidates = get_candidate_slots(
                unit['sched_hours'], unit['degree'],
                unit.get('course_type', ''), unit['type'] == '必',
                unit.get('combined', '')
            )
            for day, periods, week in candidates:
                if day != pref_day:
                    continue
                if not self._teacher_ok(unit, day, periods):
                    continue
                test = {**unit, 'day': day, 'periods': periods, 'assigned_week': week}
                if not self._has_conflict(test, schedule):
                    return dict(test) | {'bound_from_upper': True, 'same_day_bound': True}
        return None

    def _try_bind_group_lower(self, group_units, upper_groups, schedule):
        if not group_units or group_units[0].get('semester') != 'lower':
            return None

        main_fixed  = next((u for u in group_units if u.get('split_role') == 'main_fixed'),        None)
        main_bi     = next((u for u in group_units if u.get('split_role') == 'main_biweekly'),     None)
        tutor_bi    = next((u for u in group_units if u.get('split_role') == 'tutor_biweekly'),    None)
        main_3h_u   = next((u for u in group_units if u.get('split_role') in
                            ('main_3h', 'main_3h_no_tutor')), None)
        m2h_fixed   = next((u for u in group_units if u.get('split_role') == 'main_2h_fixed'),     None)

        main_rep = main_fixed or main_3h_u or m2h_fixed or \
                   next((u for u in group_units if 'tutor' not in u.get('split_role', '')),
                        group_units[0])

        bound_list = []
        ok = True
        for u in group_units:
            found = False
            target_role = u.get('split_role', 'normal')
            for k in make_same_course_keys(u['class_name'], u['name'], u.get('teacher', '')):
                for slot_tuple in upper_groups.get(k, []):
                    day, periods, week, role = slot_tuple
                    if role != target_role:
                        continue
                    if not self._teacher_ok(u, day, periods):
                        continue
                    test = {**u, 'day': day, 'periods': periods, 'assigned_week': week}
                    if not self._has_conflict(test, schedule + bound_list):
                        bound_list.append(dict(test) | {'bound_from_upper': True})
                        found = True
                        break
                if found:
                    break
            if not found:
                ok = False
                break

        if ok and bound_list:
            return bound_list

        pref_days = self._upper_days_for_course(
            main_rep['class_name'], main_rep['name'], main_rep.get('teacher', ''), upper_groups)
        if not pref_days:
            return None

        bound_list = []

        if main_fixed and main_bi and tutor_bi:
            cands_f = get_candidate_slots(
                main_fixed['sched_hours'], main_fixed['degree'],
                main_fixed.get('course_type', ''), True,
                main_fixed.get('combined', ''), exclude_78=True)
            ordered_f = ([(d, p, w) for d, p, w in cands_f if d in pref_days] +
                         [(d, p, w) for d, p, w in cands_f if d not in pref_days])
            mf_entry = None
            for day, periods, week in ordered_f:
                if not self._teacher_ok(main_fixed, day, periods):
                    continue
                test = {**main_fixed, 'day': day, 'periods': periods, 'assigned_week': 'all'}
                if not self._has_conflict(test, schedule):
                    mf_entry = dict(test) | {'bound_from_upper': True, 'same_day_bound': True}
                    break
            if not mf_entry:
                return None
            bound_list.append(mf_entry)

            bi_day, bi_periods, p_wk, c_wk = self._try_assign_biweekly_pair(
                main_bi, tutor_bi, schedule + bound_list, exclude_78=True)
            if not bi_day:
                return None
            bound_list.append(dict({**main_bi,  'day': bi_day, 'periods': bi_periods,
                                    'assigned_week': p_wk,
                                    'bound_from_upper': True, 'same_day_bound': True}))
            bound_list.append(dict({**tutor_bi, 'day': bi_day, 'periods': bi_periods,
                                    'assigned_week': c_wk,
                                    'bound_from_upper': True, 'same_day_bound': True}))
            return bound_list

        for u in group_units:
            excl78 = (u.get('sched_hours') == 2 and u.get('method', 0) in (1, 2))
            cands = get_candidate_slots(
                u['sched_hours'], u['degree'],
                u.get('course_type', ''), u['type'] == '必',
                u.get('combined', ''), exclude_78=excl78)
            ordered = ([(d, p, w) for d, p, w in cands if d in pref_days] +
                       [(d, p, w) for d, p, w in cands if d not in pref_days])
            assigned = False
            for day, periods, week in ordered:
                if not self._teacher_ok(u, day, periods):
                    continue
                test = {**u, 'day': day, 'periods': periods, 'assigned_week': week,
                        'bound_from_upper': True, 'same_day_bound': True}
                if not self._has_conflict(test, schedule + bound_list):
                    bound_list.append(dict(test))
                    assigned = True
                    break
            if not assigned:
                return None
        return bound_list

    def run(self):
        best_schedule = None
        best_scheduled = -1

        for restart in range(self.max_restarts):
            schedule = list(self.fixed)

            units = list(self.to_schedule)
            random.shuffle(units)

            upper_units = [u for u in units if u.get('semester') == 'upper']
            lower_units = [u for u in units if u.get('semester') != 'upper']
            units = upper_units + lower_units

            groups = defaultdict(list)
            for u in units:
                groups[u.get('split_group', u['id'])].append(u)
            group_order = list(dict.fromkeys(
                u.get('split_group', u['id']) for u in units))

            upper_ckey_to_gids = defaultdict(list)
            for gid in group_order:
                if groups[gid][0].get('semester') == 'upper':
                    mu = next((u for u in groups[gid]
                               if 'tutor' not in u.get('split_role', '')), groups[gid][0])
                    for k in make_same_course_keys(
                            mu['class_name'], mu['name'], mu.get('teacher', '')):
                        upper_ckey_to_gids[(k, groups[gid][0].get('method', 0))].append(gid)

            lower_gid_to_upper_gid = {}
            upper_gid_to_lower_gids = defaultdict(list)
            for gid in group_order:
                if groups[gid][0].get('semester') == 'lower':
                    mu = next((u for u in groups[gid]
                               if 'tutor' not in u.get('split_role', '')), groups[gid][0])
                    m = groups[gid][0].get('method', 0)
                    for k in make_same_course_keys(
                            mu['class_name'], mu['name'], mu.get('teacher', '')):
                        key = (k, m)
                        if key in upper_ckey_to_gids:
                            u_gid = upper_ckey_to_gids[key][0]
                            lower_gid_to_upper_gid[gid] = u_gid
                            upper_gid_to_lower_gids[u_gid].append(gid)
                            break

            assigned_ids = set()
            scheduled_base_keys = set()
            upper_method_map = {}
            # (normalized_course_name, semester) -> method
            # 確保同課程名稱不同班級使用相同拆分方式
            # 例：資科一A 微積分 決定用 method=1，則資科一B/C 微積分也強制用 method=1
            cross_class_method_map = {}
            eagerly_done_lower = set()

            upper_map = {}
            for group_id in group_order:
                group_units = groups[group_id]
                method = group_units[0].get('method', 0)

                upper_map, upper_groups = self._build_upper_map(schedule)

                base_key = group_id[:-3] if group_id.endswith('_m2') else group_id
                if base_key in scheduled_base_keys:
                    continue

                if group_id in eagerly_done_lower:
                    continue

                if group_units[0].get('semester') == 'lower' and method in (1, 2):
                    main_u = next(
                        (u for u in group_units if 'tutor' not in u.get('split_role', '')),
                        group_units[0])
                    should_skip = False
                    for k in make_same_course_keys(
                            main_u['class_name'], main_u['name'], main_u.get('teacher', '')):
                        if k in upper_method_map and upper_method_map[k] != method:
                            should_skip = True
                            break
                    if should_skip:
                        continue

                # ── 跨班級同課程名稱方法一致性檢查 ──────────────────────
                # 若同課程名稱已有其他班級決定了排課方式，則本班級必須使用相同方式。
                # key 為 (正規化課程名稱, 學期)，不含班級與老師，
                # 因此不同老師教相同課程名稱也會被正確歸為同一組。
                if method in (1, 2):
                    _cc_main = next(
                        (u for u in group_units
                         if 'tutor' not in u.get('split_role', '')),
                        group_units[0])
                    _cc_key = (normalize_course_name(_cc_main.get('name', '')),
                               group_units[0].get('semester', ''))
                    if (_cc_key in cross_class_method_map
                            and cross_class_method_map[_cc_key] != method):
                        continue

                if method == 0:
                    for u in group_units:
                        if u['id'] in assigned_ids:
                            continue
                        if u.get('semester') == 'lower':
                            bound = self._try_bind_lower(u, upper_map, upper_groups, schedule)
                            if bound:
                                schedule.append(bound)
                                assigned_ids.add(u['id'])
                                continue
                        candidates = get_candidate_slots(
                            u['sched_hours'], u['degree'],
                            u.get('course_type', ''), u['type'] == '必',
                            u.get('combined', '')
                        )
                        for day, periods, week in candidates:
                            if not self._teacher_ok(u, day, periods):
                                continue
                            test = {**u, 'day': day, 'periods': periods, 'assigned_week': week}
                            if not self._has_conflict(test, schedule):
                                schedule.append(dict(test))
                                assigned_ids.add(u['id'])
                                break

                elif method == 1:
                    if group_units[0].get('semester') == 'lower':
                        bound_list = self._try_bind_group_lower(group_units, upper_groups, schedule)
                        if bound_list:
                            schedule.extend(bound_list)
                            assigned_ids.update(u['id'] for u in group_units)
                            continue

                    main_fixed = next((u for u in group_units if u.get('split_role') == 'main_fixed'), None)
                    main_bi    = next((u for u in group_units if u.get('split_role') == 'main_biweekly'), None)
                    tutor_bi   = next((u for u in group_units if u.get('split_role') == 'tutor_biweekly'), None)
                    main_3h    = next((u for u in group_units if u.get('split_role') == 'main_3h_no_tutor'), None)

                    if main_fixed and main_bi and tutor_bi:
                        mf_entry = None
                        candidates = get_candidate_slots(
                            main_fixed['sched_hours'], main_fixed['degree'],
                            '', True, main_fixed.get('combined', ''),
                            exclude_78=True)
                        for day, periods, _ in candidates:
                            if not self._teacher_ok(main_fixed, day, periods):
                                continue
                            test = {**main_fixed, 'day': day, 'periods': periods,
                                    'assigned_week': 'all'}
                            if not self._has_conflict(test, schedule):
                                mf_entry = dict(test)
                                break

                        if mf_entry:
                            temp_schedule = schedule + [mf_entry]
                            bi_day, bi_periods, m_week, t_week = self._try_assign_biweekly_pair(
                                main_bi, tutor_bi, temp_schedule, exclude_78=True)

                            if bi_day:
                                m = {**main_bi,  'day': bi_day, 'periods': bi_periods,
                                     'assigned_week': m_week}
                                t = {**tutor_bi, 'day': bi_day, 'periods': bi_periods,
                                     'assigned_week': t_week}
                                schedule += [mf_entry, m, t]
                                assigned_ids.update([main_fixed['id'], main_bi['id'], tutor_bi['id']])

                    elif main_3h:
                        candidates = [(d, ['7','8','9'], 'all') for d in WEEKDAYS]
                        random.shuffle(candidates)
                        for day, periods, week in candidates:
                            if not self._teacher_ok(main_3h, day, periods):
                                continue
                            test = {**main_3h, 'day': day, 'periods': periods, 'assigned_week': 'all'}
                            if not self._has_conflict(test, schedule):
                                schedule.append(dict(test))
                                assigned_ids.add(main_3h['id'])
                                break

                elif method == 2:
                    if group_units[0].get('semester') == 'lower':
                        bound_list = self._try_bind_group_lower(group_units, upper_groups, schedule)
                        if bound_list:
                            schedule.extend(bound_list)
                            assigned_ids.update(u['id'] for u in group_units)
                            continue

                    main_3h   = next((u for u in group_units if u.get('split_role') == 'main_3h'), None)
                    tutor     = next((u for u in group_units if u.get('split_role') == 'tutor_3h_method2'), None)
                    main_2h_fixed_u = next((u for u in group_units if u.get('split_role') == 'main_2h_fixed'), None)
                    main_2h_bi_u    = next((u for u in group_units if u.get('split_role') == 'main_2h_biweekly'), None)

                    if main_3h and tutor:
                        for day in random.sample(WEEKDAYS, len(WEEKDAYS)):
                            if not self._teacher_ok(main_3h, day, ['7','8','9']):
                                continue
                            test = {**main_3h, 'day': day, 'periods': ['7','8','9'],
                                    'assigned_week': 'all'}
                            if not self._has_conflict(test, schedule):
                                schedule.append(dict(test))
                                assigned_ids.add(main_3h['id'])
                                break
                        cands_t = get_candidate_slots(
                            tutor['sched_hours'], tutor['degree'], '', True, '',
                            week_type='any', exclude_78=True)
                        for day, periods, week in cands_t:
                            if week not in ('odd', 'even'):
                                continue
                            if not self._teacher_ok(tutor, day, periods):
                                continue
                            test = {**tutor, 'day': day, 'periods': periods, 'assigned_week': week}
                            if not self._has_conflict(test, schedule):
                                schedule.append(dict(test))
                                assigned_ids.add(tutor['id'])
                                break

                    elif main_2h_fixed_u and main_2h_bi_u:
                        mf2_entry = None
                        cands_f = get_candidate_slots(
                            main_2h_fixed_u['sched_hours'], main_2h_fixed_u['degree'],
                            '', True, main_2h_fixed_u.get('combined', ''),
                            exclude_78=True)
                        for day, periods, _ in cands_f:
                            if not self._teacher_ok(main_2h_fixed_u, day, periods):
                                continue
                            test = {**main_2h_fixed_u, 'day': day, 'periods': periods,
                                    'assigned_week': 'all'}
                            if not self._has_conflict(test, schedule):
                                mf2_entry = dict(test)
                                break

                        if mf2_entry:
                            bi2_entry = None
                            temp2 = schedule + [mf2_entry]
                            cands_b = get_candidate_slots(
                                main_2h_bi_u['sched_hours'], main_2h_bi_u['degree'],
                                '', True, main_2h_bi_u.get('combined', ''),
                                week_type='any', exclude_78=True)
                            for day, periods, week in cands_b:
                                if week not in ('odd', 'even'):
                                    continue
                                if not self._teacher_ok(main_2h_bi_u, day, periods):
                                    continue
                                test = {**main_2h_bi_u, 'day': day, 'periods': periods,
                                        'assigned_week': week}
                                if not self._has_conflict(test, temp2):
                                    bi2_entry = dict(test)
                                    break

                            if bi2_entry:
                                schedule += [mf2_entry, bi2_entry]
                                assigned_ids.update([main_2h_fixed_u['id'], main_2h_bi_u['id']])

                elif method == 3:
                    odd_u  = next((u for u in group_units if u.get('split_role') == '1cr_odd'),  None)
                    even_u = next((u for u in group_units if u.get('split_role') == '1cr_even'), None)
                    if odd_u and even_u:
                        day, periods, w1, w2 = self._try_assign_biweekly_pair(odd_u, even_u, schedule)
                        if day:
                            schedule.append({**odd_u,  'day': day, 'periods': periods,
                                             'assigned_week': w1})
                            schedule.append({**even_u, 'day': day, 'periods': periods,
                                             'assigned_week': w2})
                            assigned_ids.update([odd_u['id'], even_u['id']])
                        else:
                            for wk, u in [('odd', odd_u), ('even', even_u)]:
                                candidates = get_candidate_slots(
                                    1, u['degree'], u.get('course_type', ''),
                                    True, u.get('combined', ''))
                                for day2, periods2, _ in candidates:
                                    if not self._teacher_ok(u, day2, periods2):
                                        continue
                                    test = {**u, 'day': day2, 'periods': periods2,
                                            'assigned_week': wk}
                                    if not self._has_conflict(test, schedule):
                                        schedule.append(dict(test))
                                        assigned_ids.add(u['id'])
                                        break

                elif method == 4:
                    all_u  = next((u for u in group_units if u.get('split_role') == 'multi_all'),  None)
                    flex_u = next((u for u in group_units if u.get('split_role') == 'multi_flex'), None)

                    if all_u and flex_u:
                        all_entry = None
                        for day, periods, _ in get_candidate_slots(
                                all_u['sched_hours'], all_u['degree'],
                                all_u.get('course_type', ''), False,
                                all_u.get('combined', '')):
                            if not self._teacher_ok(all_u, day, periods):
                                continue
                            test = {**all_u, 'day': day, 'periods': periods,
                                    'assigned_week': 'all'}
                            if not self._has_conflict(test, schedule):
                                all_entry = dict(test)
                                break

                        if all_entry:
                            schedule.append(all_entry)
                            assigned_ids.add(all_u['id'])

                            base_cands = get_candidate_slots(
                                flex_u['sched_hours'], flex_u['degree'],
                                flex_u.get('course_type', ''), False,
                                flex_u.get('combined', ''))
                            flex_cands = []
                            for day2, periods2, _ in base_cands:
                                flex_cands.append((day2, periods2, 'odd'))
                                flex_cands.append((day2, periods2, 'even'))
                            random.shuffle(flex_cands)

                            for day2, periods2, week2 in flex_cands:
                                if not self._teacher_ok(flex_u, day2, periods2):
                                    continue
                                test = {**flex_u, 'day': day2, 'periods': periods2,
                                        'assigned_week': week2}
                                if not self._has_conflict(test, schedule):
                                    schedule.append(dict(test))
                                    assigned_ids.add(flex_u['id'])
                                    break

                if all(u['id'] in assigned_ids for u in group_units):
                    scheduled_base_keys.add(base_key)

                    if group_units[0].get('semester') == 'upper' and method in (1, 2):
                        main_u = next(
                            (u for u in group_units if 'tutor' not in u.get('split_role', '')),
                            group_units[0])
                        for k in make_same_course_keys(
                                main_u['class_name'], main_u['name'], main_u.get('teacher', '')):
                            upper_method_map.setdefault(k, method)

                    # ── 跨班級課程方法記錄（上下學期皆適用）──────────────
                    # 排課成功後，將本課程名稱對應的方法寫入 cross_class_method_map，
                    # 讓後續其他班級的同名課程強制使用相同方法。
                    if method in (1, 2):
                        _cc_main = next(
                            (u for u in group_units
                             if 'tutor' not in u.get('split_role', '')),
                            group_units[0])
                        _cc_key = (normalize_course_name(_cc_main.get('name', '')),
                                   group_units[0].get('semester', ''))
                        cross_class_method_map.setdefault(_cc_key, method)

                    if group_units[0].get('semester') == 'upper':
                        upper_map, upper_groups = self._build_upper_map(schedule)
                        for l_gid in upper_gid_to_lower_gids.get(group_id, []):
                            if l_gid in eagerly_done_lower:
                                continue
                            l_base = l_gid[:-3] if l_gid.endswith('_m2') else l_gid
                            if l_base in scheduled_base_keys:
                                eagerly_done_lower.add(l_gid)
                                continue
                            l_units = groups[l_gid]
                            l_method = l_units[0].get('method', 0)

                            if l_method == 0:
                                all_bound = True
                                for u in l_units:
                                    if u['id'] in assigned_ids:
                                        continue
                                    b = self._try_bind_lower(u, upper_map, upper_groups, schedule)
                                    if b:
                                        schedule.append(b)
                                        assigned_ids.add(u['id'])
                                    else:
                                        all_bound = False
                                if all_bound:
                                    scheduled_base_keys.add(l_base)
                                    eagerly_done_lower.add(l_gid)
                            else:
                                bl = self._try_bind_group_lower(l_units, upper_groups, schedule)
                                if bl:
                                    schedule.extend(bl)
                                    assigned_ids.update(u['id'] for u in l_units)
                                    scheduled_base_keys.add(l_base)
                                    eagerly_done_lower.add(l_gid)

            schedule = self._fill_biweekly_slots(schedule, assigned_ids, scheduled_base_keys)

            scheduled_count = len([s for s in schedule if s.get('day') and not s.get('is_fixed')])
            if scheduled_count > best_scheduled:
                best_scheduled = scheduled_count
                best_schedule = schedule

        return best_schedule


# ===========================
# 上下學期同課程綁定
# ===========================
def normalize_course_name(name):
    return re.sub(r'[（(][一二三四][）)]', '', name).strip()


def make_same_course_keys(cls, name, teacher):
    t_norm = normalize_teacher_name(teacher) if teacher else teacher
    return [
        (cls, normalize_course_name(name), t_norm),
        (cls, name, t_norm),
        (cls, normalize_course_name(name), teacher),
        (cls, name, teacher),
    ]


def bind_same_semester_courses(schedule):
    upper_map = {}
    for unit in schedule:
        if unit.get('semester') == 'upper' and unit.get('day'):
            for k in make_same_course_keys(
                    unit['class_name'], unit['name'], unit.get('teacher', '')):
                if k not in upper_map:
                    upper_map[k] = (unit['day'], unit['periods'],
                                    unit.get('assigned_week', 'all'))

    bound = []
    for unit in schedule:
        if unit.get('semester') == 'lower' and not unit.get('day') and not unit.get('is_fixed'):
            matched = None
            for k in make_same_course_keys(
                    unit['class_name'], unit['name'], unit.get('teacher', '')):
                if k in upper_map:
                    matched = upper_map[k]
                    break
            if matched:
                day, periods, week = matched
                bound.append({**unit, 'day': day, 'periods': periods,
                               'assigned_week': week, 'bound_from_upper': True})
                continue
        bound.append(unit)
    return bound


# ===========================
# Excel 輸出
# ===========================
HEADER_FILL    = PatternFill('solid', fgColor='1F4E79')
DAY_FILL       = PatternFill('solid', fgColor='1F4E79')
PERIOD_FILL    = PatternFill('solid', fgColor='FFFFFF')

UPPER_COL_FILL    = PatternFill('solid', fgColor='D6EBF7')
LOWER_COL_FILL    = PatternFill('solid', fgColor='FFFFFF')
UPPER_SUBHDR_FILL = PatternFill('solid', fgColor='4472C4')
LOWER_SUBHDR_FILL = PatternFill('solid', fgColor='D9D9D9')

UPPER_FILL          = UPPER_SUBHDR_FILL
LOWER_FILL          = LOWER_SUBHDR_FILL
FIXED_FILL          = UPPER_COL_FILL
REQUIRED_FILL       = UPPER_COL_FILL
ELECTIVE_FILL       = UPPER_COL_FILL
UPPER_ELECTIVE_FILL = UPPER_COL_FILL
LOWER_ELECTIVE_FILL = LOWER_COL_FILL
BIWEEKLY_FILL       = UPPER_COL_FILL
BORDER = Border(
    left=Side(style='thin', color='999999'),
    right=Side(style='thin', color='999999'),
    top=Side(style='thin', color='999999'),
    bottom=Side(style='thin', color='999999'),
)
THICK_BORDER = Border(
    left=Side(style='medium', color='1F4E79'),
    right=Side(style='medium', color='1F4E79'),
    top=Side(style='medium', color='1F4E79'),
    bottom=Side(style='medium', color='1F4E79'),
)

def make_cell_text(unit):
    name = unit.get('name', '')
    teacher = unit.get('teacher', '')
    cls_type = unit.get('type', '')
    combined = unit.get('combined', '')
    classroom = unit.get('classroom', '')
    week = unit.get('assigned_week', 'all')
    periods = unit.get('periods', [])

    if combined and 'AB合班' in combined:
        prefix = '全'
    elif combined and '全' in combined:
        prefix = '全'
    else:
        prefix = '單'

    sem = unit.get('semester', '')
    sem_ch = '上' if sem == 'upper' else '下'

    teacher_display = normalize_teacher_name(teacher) if teacher else teacher

    parts = [name]
    teacher_line = f"{prefix}{cls_type}-{teacher_display}" if teacher_display else f"{prefix}{cls_type}"
    parts.append(teacher_line)

    period_str = ''.join(periods)
    if week == 'odd':
        week_note = f'{period_str}單週'
    elif week == 'even':
        week_note = f'{period_str}雙週'
    else:
        week_note = period_str

    if classroom:
        parts.append(classroom)
    parts.append(week_note)

    return '\n'.join(parts)


def generate_excel_output(schedule, all_class_names):
    wb = Workbook()
    wb.remove(wb.active)

    class_units = defaultdict(list)
    for unit in schedule:
        if unit.get('day') and unit.get('periods'):
            for cls in unit.get('combined_classes', [unit['class_name']]):
                class_units[cls].append(unit)

    for class_name in all_class_names:
        ws = wb.create_sheet(title=class_name[:31])
        is_pro = '專' in class_name
        if is_pro:
            _build_pro_sheet(ws, class_name, class_units)
        else:
            _build_regular_sheet(ws, class_name, class_units)

    return wb


def _build_regular_sheet(ws, class_name, class_units):
    ws.column_dimensions['A'].width = 12
    for col_i in range(2, 12):
        ws.column_dimensions[get_column_letter(col_i)].width = 22

    ws.row_dimensions[1].height = 25
    cell = ws.cell(1, 1, '節次\n時間')
    cell.font = Font(bold=True, color='FFFFFF', size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = BORDER

    for i, day in enumerate(WEEKDAYS):
        col = 2 + i * 2
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col+1)
        cell = ws.cell(1, col, WEEKDAY_FULL[day])
        cell.font = Font(bold=True, color='FFFFFF', size=11)
        cell.fill = DAY_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = BORDER
        ws.cell(1, col+1).border = BORDER

    ws.row_dimensions[2].height = 18
    cell = ws.cell(2, 1, '')
    cell.fill = HEADER_FILL
    cell.border = BORDER
    for i in range(5):
        for j, (label, sub_fill, font_color) in enumerate([
            ('上學期', UPPER_SUBHDR_FILL, 'FFFFFF'),
            ('下學期', LOWER_SUBHDR_FILL, '444444'),
        ]):
            col = 2 + i*2 + j
            cell = ws.cell(2, col, label)
            cell.font = Font(bold=True, size=9, color=font_color)
            cell.fill = sub_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = BORDER

    upper_cols = {2 + i*2 for i in range(5)}
    lower_cols  = {3 + i*2 for i in range(5)}

    period_row = {p: 3 + i for i, p in enumerate(PERIODS)}
    for p in PERIODS:
        row = period_row[p]
        ws.row_dimensions[row].height = 60
        label = f'{p}節\n{PERIOD_TIMES[p]}'
        cell = ws.cell(row, 1, label)
        cell.font = Font(bold=True, size=9)
        cell.fill = PERIOD_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER
        for col in range(2, 12):
            cell = ws.cell(row, col)
            cell.fill = UPPER_COL_FILL if col in upper_cols else LOWER_COL_FILL
            cell.border = BORDER
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.font = Font(size=8)

    day_col_map = {}
    for i, day in enumerate(WEEKDAYS):
        day_col_map[day] = {'upper': 2 + i*2, 'lower': 3 + i*2}

    cell_data = {}
    for unit in class_units.get(class_name, []):
        if not unit.get('day') or not unit.get('periods'):
            continue
        day = unit['day']
        sem = unit['semester']
        if day not in day_col_map:
            continue
        periods = unit['periods']
        first_p = periods[0] if periods else None
        if not first_p or first_p not in period_row:
            continue
        col = day_col_map[day][sem]
        start_r = period_row[first_p]
        end_r = period_row[periods[-1]] if periods[-1] in period_row else start_r
        fill = UPPER_COL_FILL if sem == 'upper' else LOWER_COL_FILL
        text = make_cell_text(unit)
        key = (start_r, col)
        if key not in cell_data:
            cell_data[key] = {'texts': [], 'fill': fill, 'end_row': end_r}
        cell_data[key]['texts'].append(text)
        cell_data[key]['end_row'] = max(cell_data[key]['end_row'], end_r)

    for (start_r, col), data in cell_data.items():
        combined_text = '\n\n'.join(data['texts'])
        end_r = data['end_row']
        cell = ws.cell(start_r, col)
        cell.value = combined_text
        cell.fill = data['fill']
        cell.font = Font(size=8)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER
    for (start_r, col), data in cell_data.items():
        end_r = data['end_row']
        if end_r > start_r:
            try:
                ws.merge_cells(start_row=start_r, start_column=col,
                               end_row=end_r, end_column=col)
            except Exception:
                pass


def _build_pro_sheet(ws, class_name, class_units):
    pro_all_periods = PERIODS + EVENING_PERIODS
    pro_period_times = ALL_PERIOD_TIMES

    ws.column_dimensions['A'].width = 14
    for col_i in range(2, 6):
        ws.column_dimensions[get_column_letter(col_i)].width = 28

    ws.row_dimensions[1].height = 25
    cell = ws.cell(1, 1, '節次\n時間')
    cell.font = Font(bold=True, color='FFFFFF', size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = BORDER

    EVENING_DAY_FILL = PatternFill('solid', fgColor='7B5EA7')
    for i, day in enumerate(PRO_DAYS):
        col = 2 + i * 2
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col+1)
        cell = ws.cell(1, col, PRO_WEEKDAY_FULL[day])
        cell.font = Font(bold=True, color='FFFFFF', size=11)
        cell.fill = EVENING_DAY_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = BORDER
        ws.cell(1, col+1).border = BORDER

    ws.row_dimensions[2].height = 18
    cell = ws.cell(2, 1, '')
    cell.fill = HEADER_FILL
    cell.border = BORDER
    for i in range(2):
        for j, (label, sub_fill, font_color) in enumerate([
            ('上學期', UPPER_SUBHDR_FILL, 'FFFFFF'),
            ('下學期', LOWER_SUBHDR_FILL, '444444'),
        ]):
            col = 2 + i*2 + j
            cell = ws.cell(2, col, label)
            cell.font = Font(bold=True, size=9, color=font_color)
            cell.fill = sub_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = BORDER

    pro_upper_cols = {2 + i*2 for i in range(2)}
    pro_lower_cols  = {3 + i*2 for i in range(2)}

    EVENING_PERIOD_FILL = PatternFill('solid', fgColor='C9B8E8')
    period_row = {p: 3 + i for i, p in enumerate(pro_all_periods)}
    for p in pro_all_periods:
        row = period_row[p]
        ws.row_dimensions[row].height = 55
        time_str = pro_period_times.get(p, '')
        label = f'{p}節\n{time_str}'
        row_bg = EVENING_PERIOD_FILL if p in EVENING_PERIODS else PERIOD_FILL
        cell = ws.cell(row, 1, label)
        cell.font = Font(bold=True, size=9)
        cell.fill = row_bg
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER
        for col in range(2, 6):
            cell = ws.cell(row, col)
            cell.fill = UPPER_COL_FILL if col in pro_upper_cols else LOWER_COL_FILL
            cell.border = BORDER
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.font = Font(size=8)

    day_col_map = {}
    for i, day in enumerate(PRO_DAYS):
        day_col_map[day] = {'upper': 2 + i*2, 'lower': 3 + i*2}

    cell_data = {}
    for unit in class_units.get(class_name, []):
        if not unit.get('day') or not unit.get('periods'):
            continue
        day = unit['day']
        sem = unit['semester']
        if day not in day_col_map:
            continue
        periods = unit['periods']
        first_p = periods[0] if periods else None
        if not first_p or first_p not in period_row:
            continue
        col = day_col_map[day][sem]
        start_r = period_row[first_p]
        end_r = period_row[periods[-1]] if periods[-1] in period_row else start_r
        fill = UPPER_COL_FILL if sem == 'upper' else LOWER_COL_FILL
        text = make_cell_text(unit)
        key = (start_r, col)
        if key not in cell_data:
            cell_data[key] = {'texts': [], 'fill': fill, 'end_row': end_r}
        cell_data[key]['texts'].append(text)
        cell_data[key]['end_row'] = max(cell_data[key]['end_row'], end_r)

    for (start_r, col), data in cell_data.items():
        combined_text = '\n\n'.join(data['texts'])
        end_r = data['end_row']
        cell = ws.cell(start_r, col)
        cell.value = combined_text
        cell.fill = data['fill']
        cell.font = Font(size=8)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER
        if end_r > start_r:
            try:
                ws.merge_cells(start_row=start_r, start_column=col,
                               end_row=end_r, end_column=col)
            except Exception:
                pass


# ===========================
# 統計與衝突回報
# ===========================
def compute_stats(schedule, all_class_names):
    fixed = [u for u in schedule if u.get('is_fixed')]
    scheduled = [u for u in schedule if u.get('day') and not u.get('is_fixed')]
    unscheduled = [u for u in schedule if not u.get('day') and not u.get('is_fixed')]

    conflicts = []
    for i, u1 in enumerate(scheduled):
        for u2 in scheduled[i+1:]:
            d1, p1, w1, s1 = u1['day'], u1['periods'], u1.get('assigned_week','all'), u1['semester']
            d2, p2, w2, s2 = u2['day'], u2['periods'], u2.get('assigned_week','all'), u2['semester']
            if slots_conflict(d1, p1, w1, d2, p2, w2):
                if s1 != s2:
                    continue
                c1 = set(u1.get('combined_classes',[u1['class_name']]))
                c2 = set(u2.get('combined_classes',[u2['class_name']]))
                if c1 & c2:
                    conflicts.append({'類型':'班級衝突',
                        '課程1': f"{u1['name']}({u1['class_name']})[{s1}]",
                        '時間1': f"星期{d1} {''.join(p1)} {w1}",
                        '課程2': f"{u2['name']}({u2['class_name']})[{s2}]",
                        '時間2': f"星期{d2} {''.join(p2)} {w2}",
                    })
                t1, t2 = u1.get('teacher',''), u2.get('teacher','')
                t1n = normalize_teacher_name(t1) if t1 else ''
                t2n = normalize_teacher_name(t2) if t2 else ''
                if t1n and t2n and t1n == t2n and t1 not in ['無','nan','']:
                    conflicts.append({'類型':'教師衝突',
                        '課程1': f"{u1['name']}({u1['class_name']})[{s1}]",
                        '時間1': f"星期{d1} {''.join(p1)} {w1}",
                        '課程2': f"{u2['name']}({u2['class_name']})[{s2}]",
                        '時間2': f"星期{d2} {''.join(p2)} {w2}",
                        '教師': t1n,
                    })

    return {
        'fixed': len(fixed),
        'scheduled': len(scheduled),
        'unscheduled': len(unscheduled),
        'conflicts': conflicts,
    }


# ===========================
# 教師個人課表產生
# ===========================

def _make_teacher_cell_text(unit):
    """產生教師課表格內文字：課程名稱 / 班級-必選 / 週次"""
    name     = unit.get('name', '')
    cls      = unit.get('class_name', '')
    cls_type = unit.get('type', '')
    week     = unit.get('assigned_week', 'all')
    periods  = unit.get('periods', [])
    period_str = ''.join(periods)

    if week == 'odd':
        week_note = f'{period_str}單週'
    elif week == 'even':
        week_note = f'{period_str}雙週'
    else:
        week_note = period_str

    return f'{name}\n{cls} {cls_type}\n{week_note}'


def generate_teacher_workbook(teacher_name: str, units: list) -> Workbook:
    """
    為單一教師產生課表 Workbook。
    - 自動偵測是否有碩專班課程（星期六 / 夜間節次），若有則加入對應欄列。
    - 上學期用藍底，下學期用白底，格式與班級課表一致。
    """
    # ── 判斷需要哪些 days / periods ──────────────────────────────────────
    has_sat     = any(u.get('day') == '六' for u in units)
    has_evening = any(
        any(p in EVENING_PERIODS for p in (u.get('periods') or []))
        for u in units
    )
    has_pro = has_sat or has_evening

    if has_pro:
        days        = ['一', '二', '三', '四', '五', '六']
        day_full    = {**WEEKDAY_FULL, '六': '星期六'}
        all_periods = PERIODS + EVENING_PERIODS
        p_times     = ALL_PERIOD_TIMES
    else:
        days        = list(WEEKDAYS)      # ['一'..'五']
        day_full    = dict(WEEKDAY_FULL)
        all_periods = list(PERIODS)
        p_times     = dict(PERIOD_TIMES)

    n_days = len(days)

    wb = Workbook()
    ws = wb.active
    ws.title = teacher_name[:31]

    # ── 欄寬 ─────────────────────────────────────────────────────────────
    ws.column_dimensions['A'].width = 13
    for col_i in range(2, 2 + n_days * 2):
        ws.column_dimensions[get_column_letter(col_i)].width = 20

    # ── Row 1：教師姓名標題 ───────────────────────────────────────────────
    TITLE_FILL = PatternFill('solid', fgColor='1F4E79')
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=1, start_column=1,
                   end_row=1, end_column=1 + n_days * 2)
    title_cell = ws.cell(1, 1, f'{teacher_name} 課程時間表')
    title_cell.font      = Font(bold=True, color='FFFFFF', size=13)
    title_cell.fill      = TITLE_FILL
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    title_cell.border    = BORDER

    # ── Row 2：星期標頭 ───────────────────────────────────────────────────
    ws.row_dimensions[2].height = 22
    corner = ws.cell(2, 1, '節次\n時間')
    corner.font      = Font(bold=True, color='FFFFFF', size=9)
    corner.fill      = HEADER_FILL
    corner.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    corner.border    = BORDER

    DAY_HDR_FILL = PatternFill('solid', fgColor='2E75B6')
    for i, day in enumerate(days):
        col = 2 + i * 2
        ws.merge_cells(start_row=2, start_column=col,
                       end_row=2, end_column=col + 1)
        c = ws.cell(2, col, day_full[day])
        c.font      = Font(bold=True, color='FFFFFF', size=10)
        c.fill      = DAY_HDR_FILL
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border    = BORDER
        ws.cell(2, col + 1).border = BORDER

    # ── Row 3：上學期 / 下學期 子標頭 ────────────────────────────────────
    ws.row_dimensions[3].height = 16
    ws.cell(3, 1).fill   = HEADER_FILL
    ws.cell(3, 1).border = BORDER
    for i in range(n_days):
        for j, (label, sfill, fcolor) in enumerate([
            ('上學期', UPPER_SUBHDR_FILL, 'FFFFFF'),
            ('下學期', LOWER_SUBHDR_FILL, '444444'),
        ]):
            col = 2 + i * 2 + j
            c = ws.cell(3, col, label)
            c.font      = Font(bold=True, size=8, color=fcolor)
            c.fill      = sfill
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border    = BORDER

    upper_cols = {2 + i * 2     for i in range(n_days)}
    lower_cols = {2 + i * 2 + 1 for i in range(n_days)}

    # ── Rows 4+：節次列 ───────────────────────────────────────────────────
    EVENING_PERIOD_FILL = PatternFill('solid', fgColor='C9B8E8')
    period_row = {p: 4 + idx for idx, p in enumerate(all_periods)}

    for p in all_periods:
        row = period_row[p]
        ws.row_dimensions[row].height = 58
        is_eve = p in EVENING_PERIODS
        label  = f'{p}節\n{p_times.get(p, "")}'
        c = ws.cell(row, 1, label)
        c.font      = Font(bold=True, size=8)
        c.fill      = EVENING_PERIOD_FILL if is_eve else PERIOD_FILL
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border    = BORDER
        for col in range(2, 2 + n_days * 2):
            cell = ws.cell(row, col)
            cell.fill      = UPPER_COL_FILL if col in upper_cols else LOWER_COL_FILL
            cell.border    = BORDER
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.font      = Font(size=8)

    # ── day → col mapping ────────────────────────────────────────────────
    day_col_map = {
        day: {'upper': 2 + i * 2, 'lower': 2 + i * 2 + 1}
        for i, day in enumerate(days)
    }

    # ── 填入課程資料 ──────────────────────────────────────────────────────
    cell_data = {}
    for unit in units:
        day = unit.get('day')
        sem = unit.get('semester')
        if not day or not sem or day not in day_col_map:
            continue
        periods = unit.get('periods') or []
        if not periods:
            continue
        first_p = periods[0]
        if first_p not in period_row:
            continue
        col     = day_col_map[day][sem]
        start_r = period_row[first_p]
        last_p  = periods[-1]
        end_r   = period_row.get(last_p, start_r)
        text    = _make_teacher_cell_text(unit)
        key     = (start_r, col)
        if key not in cell_data:
            cell_data[key] = {'texts': [], 'end_row': end_r,
                              'fill': UPPER_COL_FILL if sem == 'upper' else LOWER_COL_FILL}
        cell_data[key]['texts'].append(text)
        cell_data[key]['end_row'] = max(cell_data[key]['end_row'], end_r)

    for (start_r, col), data in cell_data.items():
        combined = '\n\n'.join(data['texts'])
        end_r    = data['end_row']
        c = ws.cell(start_r, col)
        c.value     = combined
        c.fill      = data['fill']
        c.font      = Font(size=8)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border    = BORDER
        if end_r > start_r:
            try:
                ws.merge_cells(start_row=start_r, start_column=col,
                               end_row=end_r, end_column=col)
            except Exception:
                pass

    return wb


def generate_all_teacher_zip(schedule: list) -> BytesIO:
    """
    將所有教師的個人課表打包成 ZIP（每位教師一個 .xlsx）。
    回傳 BytesIO（ZIP 內容）。
    """
    # ── 依正規化教師姓名蒐集排課單元 ─────────────────────────────────────
    teacher_units: dict[str, list] = defaultdict(list)
    for unit in schedule:
        if not unit.get('day') or not unit.get('periods'):
            continue
        teacher_raw = unit.get('teacher', '')
        if not teacher_raw or teacher_raw in ('', '無', 'nan'):
            continue
        t_norm = normalize_teacher_name(teacher_raw)
        if t_norm:
            teacher_units[t_norm].append(unit)

    zip_buf = BytesIO()
    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for teacher_name, units in sorted(teacher_units.items()):
            wb  = generate_teacher_workbook(teacher_name, units)
            buf = BytesIO()
            wb.save(buf)
            buf.seek(0)
            # 使用教師姓名作為檔名（去除 Windows 不允許的字元）
            safe_name = re.sub(r'[\\/:*?"<>|]', '_', teacher_name)
            zf.writestr(f'{safe_name}.xlsx', buf.read())

    zip_buf.seek(0)
    return zip_buf, len(teacher_units)


# ===========================
# Streamlit 主介面
# ===========================
def main():
    st.set_page_config(page_title='系辦排課排課排課', page_icon='📅', layout='wide')
    st.title('📅 系辦排課排課排課 👀')
    st.markdown('---')

    with st.sidebar:
        st.header('⚙️ 排課設定')
        max_restarts = st.slider('隨機重啟次數', 3, 20, 8)
        random_seed = st.number_input('隨機種子 (0=不固定)', 0, 9999, 42)

        st.markdown('---')
        st.header('✅ 教師可用時間格式')
        st.markdown('''
**支援 CSV 或 Excel（.xlsx）**

| 節次 | 一 | 二 | 三 | 四 | 五 | 六 |
|------|----|----|----|----|-----|----|
| 1 | 0 | | | | | 0 |
| 2 | 0 | | | 0 | | |
| E | | | | | | |
| A | | | | | 0 | 0 |
| B | | | | | | |

- **0 或 ×** = 不可排課，**空白** = 可排課
- **星期六欄位**：碩專班教師可填寫，支援日間節次（1-9）與夜間節次（A-D）
- **CSV**：一檔一位老師，**檔名=姓名（不含括號）**
- **Excel 單 sheet**：一檔一位老師，檔名=姓名
- **Excel 多 sheet**：一檔多位老師，每個 sheet 名=姓名
- 課程表老師欄如有括號（如 `OOO(資科聘)`），檔名只需 `OOO` 即可對應
        ''')
        st.markdown('---')
        st.header('⚠️ 排課規則說明')
        st.markdown("""
        **固定時間** (時間欄非空):
        - `一,34` = 星期一 3-4 節 (每週)
        - `一,78,單` = 星期一 7-8 節 (單週)
        - `不須排課` = 略過

        **不拆分標注** (時間欄填寫 `不拆分`):
        - 三學分必修強制只排 789 節，不產生備用拆分方法

        **3學分必修 (學士班，未標注不拆分)**:
        - 法1: 2h固定(≠78節) + 2h隔週(≠78節，主/輔交替)
        - 法2: 3h連堂789節 + 輔導隔週

        **跨班級拆分方式一致性**:
        - 同課程名稱不同班級（如資科一A/B/C 微積分）會統一使用相同拆分方法
        - 由第一個成功排課的班級決定方法，其餘班級自動跟隨

        **多老師兼課選修** (老師欄格式如 `OOO2 XXX1`):
        - 自動解析為 method=4：2+2 隔週
        - 各老師分別對應其可用時間
        - 優先安排在同一時段隔週互換

        **碩專班**:
        - 排課在星期五（夜間 A-D 節）或星期六（日間 1-9 + 夜間 A-D）
        - 教師可用時間支援星期六，夜間節次 A/B/C/D 均可設定

        **合班 (AB合班)**:
        - 計算全年級各班衝突

        **上下學期同名同師**:
        - 自動安排同時段（含(一)(二)等序號變體）
        """)

    st.header('📁 上傳檔案')

    col_up1, col_up2 = st.columns(2)
    with col_up1:
        st.subheader('🌻 課程表 Excel')
        uploaded = st.file_uploader(
            '上傳課程表 (.xlsx)',
            type=['xlsx'],
            help='格式請參考 examples/課程表_範例格式.xlsx'
        )
    with col_up2:
        st.subheader('🧑🏻‍🏫 教師可用時間 CSV（可多選）')
        teacher_files = st.file_uploader(
            '上傳教師可用時間（CSV 或 Excel，可多選）',
            type=['csv', 'xlsx', 'xls'],
            accept_multiple_files=True,
            help=(
                'CSV：檔名=教師姓名（無需括號），欄位：節次|一|二|三|四|五|六，0=不可排課\n'
                'Excel 單 sheet：檔名=教師姓名\n'
                'Excel 多 sheet：每個 sheet 名稱=教師姓名（一檔涵蓋多位老師）\n'
                '碩專班老師可在「六」欄填寫星期六限制，夜間節次 A/B/C/D 亦支援'
            )
        )

    if not uploaded:
        st.info('👆 請上傳課程表 Excel 檔案')
        return

    with st.spinner('讀取課程資料...'):
        raw_entries = read_course_excel(uploaded)

    st.success(f'✅ 讀取完成：共 {len(raw_entries)} 筆課程資料')

    # 顯示偵測到的多老師課程
    multi_teacher_courses = [e for e in raw_entries if e.get('multi_teacher')]
    if multi_teacher_courses:
        with st.expander(f'👥 偵測到 {len(multi_teacher_courses)} 門多老師兼課課程'):
            mt_preview = []
            for e in multi_teacher_courses:
                for sem in ['upper', 'lower']:
                    h = e.get(f'hours_{sem}', 0)
                    if h > 0:
                        mt_preview.append({
                            '班級': e['class_name'],
                            '課程': e['name'],
                            '學期': '上' if sem == 'upper' else '下',
                            '老師原始': e['teacher'],
                            '解析結果': str(e['multi_teacher']),
                            '排課方式': 'method=4 (2+2隔週)' if h == 3 and e['type'] == '選' else '一般',
                        })
            if mt_preview:
                st.dataframe(pd.DataFrame(mt_preview), use_container_width=True)

    with st.expander('📋 預覽課程資料 (前 30 筆)'):
        preview = [{k: v for k, v in e.items()
                    if k in ['class_name','name','type','hours_upper','hours_lower',
                              'teacher','combined','time_annotation','degree','is_tutoring']}
                   for e in raw_entries[:30]]
        st.dataframe(pd.DataFrame(preview), use_container_width=True)

    teacher_availability = {}
    if teacher_files:
        with st.spinner('讀取教師可用時間...'):
            teacher_availability, t_logs = load_teacher_availability(teacher_files)
        with st.expander(f'🧑🏻‍🏫 教師可用時間 ({len(teacher_availability)} 位)'):
            for log in t_logs:
                st.write(log)
    else:
        st.info('ℹ️ 未上傳教師可用時間 CSV，排課時不限制教師時段。')

    if st.checkbox('🔍 顯示排課單元（排課前可先確認拆分結果）'):
        fixed_preview, sched_preview, _ = finalize_units(raw_entries, raw_entries)
        preview_data = []
        for u in fixed_preview + sched_preview:
            preview_data.append({
                '班級':     u.get('class_name', ''),
                '課程名稱': u.get('name', ''),
                '學期':     '上' if u.get('semester') == 'upper' else '下',
                '必/選':    u.get('type', ''),
                '排課時數': u.get('sched_hours', ''),
                '週次':     u.get('assigned_week') or u.get('week', ''),
                '拆分角色': u.get('split_role', ''),
                '方法':     u.get('method', ''),
                '是否固定': '✓' if u.get('is_fixed') else '',
                '固定日/節': (f"星期{u['day']} {''.join(u['periods'])}"
                              if u.get('day') else ''),
                '教師':     u.get('teacher', ''),
            })
        st.dataframe(
            pd.DataFrame(preview_data)
              .sort_values(['班級', '課程名稱', '學期', '拆分角色']),
            use_container_width=True,
            height=400,
        )
        st.caption(f'固定課程 {len(fixed_preview)} 筆 ／ 待排課程 {len(sched_preview)} 筆')

    st.markdown('---')
    if st.button('🚀 開始排課', type='primary', use_container_width=True):
        if random_seed > 0:
            random.seed(random_seed)

        progress = st.progress(0)
        status = st.empty()

        status.text('🔧 產生排課單元...')
        fixed_units, to_schedule, all_class_names = finalize_units(raw_entries, raw_entries)
        progress.progress(15)

        status.text(f'📊 固定課程: {len(fixed_units)} | 待排課程: {len(to_schedule)}')

        status.text('🧮 執行貪婪排課...')
        scheduler = GreedyScheduler(fixed_units, to_schedule, all_class_names,
                                    max_restarts, teacher_availability)
        schedule = scheduler.run()
        progress.progress(60)

        status.text('🔗 綁定上下學期同名課程...')
        schedule = bind_same_semester_courses(schedule)
        progress.progress(75)

        status.text('📊 計算統計...')
        stats = compute_stats(schedule, all_class_names)
        progress.progress(85)

        status.text('📝 生成班級課表 Excel...')
        wb = generate_excel_output(schedule, all_class_names)
        progress.progress(90)

        status.text('🧑🏻‍🏫 生成教師個人課表...')
        teacher_units_map = defaultdict(list)
        for unit in schedule:
            if not unit.get('day') or not unit.get('periods'):
                continue
            t_raw = unit.get('teacher', '')
            if not t_raw or t_raw in ('', '無', 'nan'):
                continue
            t_norm = normalize_teacher_name(t_raw)
            if t_norm:
                teacher_units_map[t_norm].append(unit)
        teacher_count = len(teacher_units_map)
        progress.progress(95)

        status.text('📦 打包所有檔案...')
        all_in_one_zip = BytesIO()
        with zipfile.ZipFile(all_in_one_zip, 'w', zipfile.ZIP_DEFLATED) as zf:
            class_buf = BytesIO()
            wb.save(class_buf)
            class_buf.seek(0)
            zf.writestr('班級課表/排課時間_結果.xlsx', class_buf.read())
            for t_name, t_units in sorted(teacher_units_map.items()):
                t_wb  = generate_teacher_workbook(t_name, t_units)
                t_buf = BytesIO()
                t_wb.save(t_buf)
                t_buf.seek(0)
                safe = re.sub(r'[\\/:*?"<>|]', '_', t_name)
                zf.writestr(f'教師課表/{safe}.xlsx', t_buf.read())
        all_in_one_zip.seek(0)
        progress.progress(100)
        status.success('✅ 排課完成！')

        st.markdown('---')
        st.header('📈 排課結果統計')

        col1, col2, col3, col4 = st.columns(4)
        col1.metric('已固定課程', stats['fixed'])
        col2.metric('已排課程', stats['scheduled'])
        col3.metric('未排課程', stats['unscheduled'])
        col4.metric('衝突數', len(stats['conflicts']))

        if teacher_availability:
            st.info(f'ℹ️ 已套用 {len(teacher_availability)} 位教師的可用時間限制')
        if stats['conflicts']:
            st.warning('⚠️ 偵測到以下衝突，請手動調整：')
            st.dataframe(pd.DataFrame(stats['conflicts']), use_container_width=True)
        else:
            st.success('✅ 無衝突！')

        if stats['unscheduled'] > 0:
            unscheduled_units = [u for u in schedule if not u.get('day') and not u.get('is_fixed')]
            st.warning(f'⚠️ {len(unscheduled_units)} 門課程未能排課：')
            unsch_df = pd.DataFrame([{
                '班級':  u['class_name'],
                '課程':  u['name'],
                '學期':  '上' if u['semester'] == 'upper' else '下',
                '時數':  u['sched_hours'],
                '教師':  u.get('teacher', ''),
            } for u in unscheduled_units])
            st.dataframe(unsch_df, use_container_width=True)

        st.markdown('---')
        st.header('💾 下載結果')
        st.download_button(
            label=f'📦 一鍵下載全部結果 ZIP（班級課表 + {teacher_count} 位教師個人課表）',
            data=all_in_one_zip,
            file_name='排課結果_全部.zip',
            mime='application/zip',
            use_container_width=True,
            type='primary',
        )
        st.caption(
            '📂 ZIP 結構：班級課表/排課時間_結果.xlsx　＋　教師課表/<姓名>.xlsx × 每位老師\n'
            '💡 顏色說明：上學期（淡藍底）· 下學期（白底）· 夜間節次（淡紫底）'
        )


if __name__ == '__main__':
    main()