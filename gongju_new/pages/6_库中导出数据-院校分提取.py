import re
import os
import json
import numpy as np
import pandas as pd
import streamlit as st
from io import BytesIO
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


# ============================================================
# 常量定义
# ============================================================

NOTE_TEXT = (
    "备注：请删除示例后再填写；\n"
    "1.省份：必须填写各省份简称，例如：北京、内蒙古，不能带有市、省、自治区、空格、特殊字符等\n"
    "2.科类：浙江、上海限定“综合、艺术类、体育类”，内蒙古限定“文科、理科、蒙授文科、蒙授理科、艺术类、艺术文、艺术理、体育类、体育文、体育理、蒙授艺术、蒙授体育”，其他省份限定“文科、理科、艺术类、艺术文、艺术理、体育类、体育文、体育理”\n"
    "3.批次：（以下为19年使用批次）\n"
    "    北京、天津、辽宁、上海、山东、广东、海南限定本科提前批、本科批、专科提前批、专科批、国家专项计划本科批、地方专项计划本科批；\n"
    "    河北、内蒙古、吉林、江苏、安徽、福建、江西、河南、湖北、广西、重庆、四川、贵州、云南、西藏、陕西、甘肃、宁夏、新疆限定本科提前批、本科一批、本科二批、专科提前批、专科批、国家专项计划本科批、地方专项计划本科批；\n"
    "    黑龙江、湖南、青海限定本科提前批、本科一批、本科二批、本科三批、专科提前批、专科批、国家专项计划本科批、地方专项计划本科批；\n"
    "    山西限定本科一批A段、本科一批B段、本科二批A段、本科二批B段、本科二批C段、专科批、国家专项计划本科批、地方专项计划本科批；\n"
    "    浙江限定普通类提前批、平行录取一段、平行录取二段、平行录取三段\n"
    "4.最高分、最低分、平均分：仅能填写数字（最多保留2位小数），且三者顺序不能改变，最低分为必填项，其中艺术类和体育类分数为文化课分数\n"
    "5.最低分位次：仅能填写数字\n"
    "6.录取人数：仅能填写数字\n"
    "7.首选科目：新八省必填，只能填写（历史或物理）"
)

# 输出表头（“层次”在最后一列）
OUT_HEADERS = [
    '学校名称', '省份', '招生类别', '招生批次', '招生类型', '选测等级',
    '最高分', '最低分', '平均分', '最高位次', '最低位次', '平均位次',
    '录取人数', '招生人数', '数据来源',
    '省控线科类', '省控线批次', '省控线备注',
    '专业组代码', '首选科目', '院校招生代码',
    '层次',
]

# 表头索引
IDX = {name: i for i, name in enumerate(OUT_HEADERS)}

# 导出前重复性校验字段（仅检查有专业组代码的行）
DUP_CHECK_KEYS = ['学校名称', '省份', '层次', '招生类别', '招生批次', '专业组代码', '院校招生代码']
DUP_FILL = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

# 省控线批次置空关键词
SPECIAL_BATCH_KEYS = ['提前', '高校', '地方', '国家']

# 需要文本格式的列
TEXT_COLS = {'专业组代码', '院校招生代码'}

# 招生类型常量
NURSING_KEYWORD = '护理'
NURSING_TYPE = '护理类'
ART_TYPE = '艺术类'

# 无专业组代码时，护理的精确匹配名单
NURSING_EXACT = {'护理', '护理学'}

# 内置艺术类专业（用户可在界面追加/删除）
BUILTIN_ART_MAJORS = [
    '广播电视编导', '戏剧影视文学', '电影学', '戏剧学',
    '艺术史论', '戏剧与影视学类', '美术学', '艺术管理','戏剧教育',
]

# 艺术类专业持久化文件（与脚本同目录）
ART_MAJORS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'art_majors.json')


# ============================================================
# 工具函数
# ============================================================

def s(v):
    """安全转字符串（空值转空串）"""
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    return str(v).strip()


def clean_code(v):
    """清洗专业组代码/招生代码：去掉开头的^，去空格，空值返回空串"""
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    t = str(v).strip()
    if t.startswith('^'):
        t = t[1:].strip()
    if t == '^':
        t = ''
    return t


def find_col(df, name):
    """先精确匹配，再前缀匹配，再包含匹配"""
    for c in df.columns:
        if c == name:
            return c
    for c in df.columns:
        if str(c).startswith(name):
            return c
    for c in df.columns:
        if name in str(c):
            return c
    return None


def get_series(df, name):
    c = find_col(df, name)
    if c is None:
        return pd.Series([None] * len(df), index=df.index)
    return df[c]


def num_or_str(v):
    """数字型字符串还原成数字，其它保持原样"""
    if v is None or v == '':
        return None
    try:
        f = float(v)
        return int(f) if f == int(f) else f
    except (TypeError, ValueError):
        return v


def get_preferred_subject(kelei):
    """从招生科类推导首选科目：物理类→物理，历史类→历史，其它置空"""
    k = s(kelei)
    if '物理' in k:
        return '物理'
    if '历史' in k:
        return '历史'
    return None


def get_control_batch(pici):
    """省控线批次：含提前/高校/地方/国家→置空；A/B/C段后缀去掉"""
    b = s(pici)
    for kw in SPECIAL_BATCH_KEYS:
        if kw in b:
            return None
    b = re.sub(r'[ABC]段$', '', b)
    return b if b else None


# ============================================================
# 艺术类专业持久化
# ============================================================

def load_art_majors():
    """从 JSON 读取艺术类专业；文件不存在或损坏则返回内置列表副本"""
    try:
        if os.path.exists(ART_MAJORS_FILE):
            with open(ART_MAJORS_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
            if isinstance(data, list):
                seen, result = set(), []
                for m in data:
                    m = str(m).strip()
                    if m and m not in seen:
                        seen.add(m)
                        result.append(m)
                return result
    except Exception:
        pass
    return list(BUILTIN_ART_MAJORS)


def save_art_majors(majors):
    """把艺术类专业写入 JSON"""
    try:
        with open(ART_MAJORS_FILE, 'w', encoding='utf-8') as f:
            json.dump(list(majors), f, ensure_ascii=False, indent=2)
    except Exception as e:
        st.warning(f'保存艺术类专业失败：{e}')


# ============================================================
# 读取与标准化
# ============================================================

def read_input(file_bytes, sheet_name):
    """读取指定工作表，第一行为表头，返回 (DataFrame, 招生年份)"""
    bio = BytesIO(file_bytes)
    df = pd.read_excel(bio, sheet_name=sheet_name, header=0)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how='all').reset_index(drop=True)

    # 招生年份：从“年份”列取第一个非空值
    year = 2026
    year_col = find_col(df, '年份')
    if year_col is not None:
        vals = pd.to_numeric(df[year_col], errors='coerce').dropna()
        if len(vals):
            year = int(vals.iloc[0])
    return df, year


def normalize(df):
    """映射新格式输入数据到标准字段，并清洗代码列"""
    data = pd.DataFrame({
        '学校名称':   get_series(df, '学校'),
        '省份':       get_series(df, '省份'),
        '招生专业':   get_series(df, '专业'),
        '一级层次':   get_series(df, '层次'),
        '招生科类':   get_series(df, '科类'),
        '招生批次':   get_series(df, '批次'),
        '招生类型':   get_series(df, '招生类型'),
        '最高分':     get_series(df, '最高分'),
        '最低分':     get_series(df, '最低分'),
        '最低分位次': get_series(df, '最低分位次'),
        '招生人数':   get_series(df, '招生人数'),
        '录取人数':   get_series(df, '录取人数'),
        '数据来源':   get_series(df, '数据来源'),
        '专业组代码': get_series(df, '专业组代码'),
        '招生代码':   get_series(df, '招生代码'),
    })

    # 数值列
    for c in ['最高分', '最低分', '最低分位次', '招生人数', '录取人数']:
        data[c] = pd.to_numeric(data[c], errors='coerce')

    # 文本列
    for c in ['学校名称', '省份', '招生专业', '一级层次', '招生科类',
              '招生批次', '招生类型', '数据来源']:
        data[c] = data[c].apply(s)

    # 代码列清洗：去掉开头的 ^
    data['专业组代码'] = data['专业组代码'].apply(clean_code)
    data['招生代码'] = data['招生代码'].apply(clean_code)

    return data


# ============================================================
# 招生类型自动赋值（护理类 / 艺术类）
# ============================================================

def _all_match(grp, keywords):
    """组内每一行的招生专业都包含 keywords 中任一关键词"""
    for _, row in grp.iterrows():
        major = s(row['招生专业'])
        if not any(k in major for k in keywords):
            return False
    return True


def apply_type_rules(data, art_majors):
    """
    招生类型自动赋值：

    【有专业组代码的行】
      按 学校名称+省份+招生科类+招生批次+专业组代码 分组：
        - 组内所有行招生专业都含“护理”          → 空类型赋值为“护理类”
        - 组内所有行招生专业都命中任一艺术关键词 → 空类型赋值为“艺术类”
      （护理优先）

    【无专业组代码的行】
      逐行判断，招生专业精确匹配：
        - 招生专业 ∈ {'护理','护理学'}     → 空类型赋值为“护理类”
        - 招生专业 ∈ art_majors（精确相等） → 空类型赋值为“艺术类”

    先清空历史自动赋值，保证幂等。
    """
    data = data.copy()
    auto_types = {NURSING_TYPE, ART_TYPE}
    data.loc[data['招生类型'].isin(auto_types), '招生类型'] = ''

    # ---------- 有专业组代码：组内全部匹配 ----------
    keys = ['学校名称', '省份', '招生科类', '招生批次', '专业组代码']
    sub = data[data['专业组代码'] != '']

    for _, g in sub.groupby(keys, dropna=False):
        if g.empty:
            continue
        if _all_match(g, [NURSING_KEYWORD]):
            mask = g.index[g['招生类型'] == '']
            data.loc[mask, '招生类型'] = NURSING_TYPE
            continue
        if art_majors and _all_match(g, art_majors):
            mask = g.index[g['招生类型'] == '']
            data.loc[mask, '招生类型'] = ART_TYPE

    # ---------- 无专业组代码：逐行精确匹配 ----------
    art_set = set(art_majors or [])
    nogroup = data[data['专业组代码'] == '']

    for idx, row in nogroup.iterrows():
        if s(row['招生类型']) != '':
            continue
        major = s(row['招生专业'])
        if major in NURSING_EXACT:
            data.loc[idx, '招生类型'] = NURSING_TYPE
        elif major in art_set:
            data.loc[idx, '招生类型'] = ART_TYPE

    return data


# ============================================================
# 聚合
# ============================================================

def aggregate(data):
    """按分组聚合输出行"""
    group_keys = ['学校名称', '省份', '招生科类', '招生批次',
                  '一级层次', '招生类型', '专业组代码', '招生代码']

    rows = []
    for keys, g in data.groupby(group_keys, dropna=False, sort=False):
        school, prov, kelei, pici, cengci, ttype, zyz, zcode = keys

        # 最高分
        tops = g['最高分'].dropna()
        top = round(float(tops.max()), 2) if len(tops) else None

        # 最低分 + 最低位次
        lows = g['最低分'].dropna()
        if len(lows):
            min_val = lows.min()
            low = round(float(min_val), 2)
            sub = g[g['最低分'] == min_val]
            pos_vals = sub['最低分位次'].dropna()
            low_rank = int(pos_vals.max()) if len(pos_vals) else None
        else:
            low = None
            low_rank = None

        # 招生人数 / 录取人数 求和
        zs = g['招生人数'].dropna()
        zsrs = int(zs.sum()) if len(zs) else None
        lq = g['录取人数'].dropna()
        lqrs = int(lq.sum()) if len(lq) else None

        # 数据来源
        src = g['数据来源'][g['数据来源'] != '']
        source = src.iloc[0] if len(src) else None

        # 省控线
        ctrl_batch = get_control_batch(pici)
        ctrl_kelei = kelei if ctrl_batch else None

        # 首选科目
        pref = get_preferred_subject(kelei)

        rows.append([
            school,                 # 学校名称
            prov,                   # 省份
            kelei,                  # 招生类别
            pici,                   # 招生批次
            ttype or None,          # 招生类型
            None,                   # 选测等级
            top,                    # 最高分
            low,                    # 最低分
            None,                   # 平均分
            None,                   # 最高位次
            low_rank,               # 最低位次
            None,                   # 平均位次
            lqrs,                   # 录取人数
            zsrs,                   # 招生人数
            source,                 # 数据来源
            ctrl_kelei or None,     # 省控线科类
            ctrl_batch,             # 省控线批次
            None,                   # 省控线备注
            zyz or None,            # 专业组代码
            pref,                   # 首选科目
            zcode or None,          # 院校招生代码
            cengci or None,         # 层次
        ])

    return rows


# ============================================================
# 输出层护理类删除
# ============================================================

def split_nursing_on_output(rows):
    """
    最后一步处理（在输出数据上，仅对没有专业组代码的行生效）：
    按 学校名称 + 省份 + 招生类别 + 招生批次 + 专业组代码 + 院校招生代码 分组，
    组内同时存在 招生类型=护理类 和 招生类型为空 时，
    若护理类的最低分 >= 空值的最低分，则把护理类那行删除。
    有专业组代码的行不做删除。艺术类不参与删除。
    返回 (保留行列表, 被删除行列表)
    """
    k_school = IDX['学校名称']
    k_prov = IDX['省份']
    k_kelei = IDX['招生类别']
    k_pici = IDX['招生批次']
    k_type = IDX['招生类型']
    k_zyz = IDX['专业组代码']
    k_zcode = IDX['院校招生代码']
    k_low = IDX['最低分']

    keep, dropped = [], []

    # 有专业组代码的行：直接保留
    has_group = [r for r in rows if s(r[k_zyz]) != '']
    keep.extend(has_group)

    # 无专业组代码的行：按分组做护理类删除判断
    no_group = [r for r in rows if s(r[k_zyz]) == '']

    groups = defaultdict(list)
    for r in no_group:
        gk = (r[k_school], r[k_prov], r[k_kelei], r[k_pici], r[k_zyz], r[k_zcode])
        groups[gk].append(r)

    for gk, grp in groups.items():
        nursing = [r for r in grp if r[k_type] == NURSING_TYPE]
        empty = [r for r in grp if r[k_type] in (None, '')]

        if nursing and empty:
            n_lows = [r[k_low] for r in nursing if r[k_low] is not None]
            e_lows = [r[k_low] for r in empty if r[k_low] is not None]
            if n_lows and e_lows and min(n_lows) >= min(e_lows):
                dropped.extend(nursing)
                keep.extend([r for r in grp if r not in nursing])
                continue

        keep.extend(grp)

    return keep, dropped


def process(file_bytes, sheet_name, art_majors):
    df, year = read_input(file_bytes, sheet_name)
    data = normalize(df)
    data = apply_type_rules(data, art_majors)
    rows = aggregate(data)
    rows, dropped = split_nursing_on_output(rows)
    return rows, dropped, year


# ============================================================
# 输出 Excel
# ============================================================

def find_duplicate_rows(rows):
    """
    导出前重复性校验：按【学校名称 + 省份 + 层次 + 招生类别 + 招生批次 + 专业组代码 + 院校招生代码】
    检查重复，只看有专业组代码的行。
    返回 (重复行在 rows 中的下标集合, 重复组数)
    """
    k_zyz = IDX['专业组代码']
    groups = defaultdict(list)
    for i, r in enumerate(rows):
        if s(r[k_zyz]) == '':
            continue
        key = tuple(s(r[IDX[c]]) for c in DUP_CHECK_KEYS)
        groups[key].append(i)

    dup_idx = set()
    dup_groups = 0
    for idxs in groups.values():
        if len(idxs) > 1:
            dup_idx.update(idxs)
            dup_groups += 1
    return dup_idx, dup_groups


def _write_header(ws, row_idx=1, bold=True):
    for j, h in enumerate(OUT_HEADERS, start=1):
        c = ws.cell(row=row_idx, column=j, value=h)
        if bold:
            c.font = Font(bold=True)
        c.alignment = Alignment(horizontal='center', vertical='center')


def _write_data_row(ws, row_idx, row_data, fill=None):
    """写入一行数据，处理数字格式和文本格式"""
    for j, v in enumerate(row_data, start=1):
        c = ws.cell(row=row_idx, column=j, value=v)
        header_name = OUT_HEADERS[j - 1]
        # 文本列强制文本格式
        if header_name in TEXT_COLS:
            c.number_format = '@'
        # 只有真正带小数的浮点数才应用 0.##；整数用默认格式
        elif isinstance(v, float) and v != int(v):
            c.number_format = '0.##'
        if fill is not None:
            c.fill = fill


def build_output(rows, dropped, year):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'

    n_cols = len(OUT_HEADERS)

    # 第1行：备注（合并单元格）
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    cell = ws.cell(row=1, column=1, value=NOTE_TEXT)
    cell.alignment = Alignment(wrap_text=True, vertical='top', horizontal='left')
    cell.font = Font(size=9)
    ws.row_dimensions[1].height = 260

    # 第2行：模板信息
    ws['A2'] = '招生年'
    ws['B2'] = year
    ws['C2'] = 1
    ws['D2'] = '模板类型（模板标识不要更改）'

    # 第3行：表头
    _write_header(ws, row_idx=3)

    # 数据行（重复行标黄）
    dup_idx, _ = find_duplicate_rows(rows)
    for i, r in enumerate(rows, start=4):
        _write_data_row(ws, i, r, fill=DUP_FILL if (i - 4) in dup_idx else None)

    # 列宽
    for j in range(1, n_cols + 1):
        ws.column_dimensions[ws.cell(row=3, column=j).column_letter].width = 14

    # Sheet2：需删除护理类分数
    ws2 = wb.create_sheet('需删除护理类分数')
    _write_header(ws2, row_idx=1)

    for i, r in enumerate(dropped, start=2):
        _write_data_row(ws2, i, r)

    for j in range(1, n_cols + 1):
        ws2.column_dimensions[ws2.cell(row=1, column=j).column_letter].width = 14

    return wb


# ============================================================
# Streamlit 界面
# ============================================================

st.set_page_config(page_title='库中导出模板-院校分提取', layout='wide')
st.title('📊 库中导出模板-院校分提取')
st.caption('上传高考数据库导出文件 → 选择工作表 → 生成符合模板的输出数据')
st.caption('类型赋值：有专业组代码时组内专业全为护理→护理类、全为艺术类→艺术类；'
           '无专业组代码时专业名精确等于护理/护理学→护理类、等于艺术类专业名→艺术类')
st.caption('删除规则：仅护理类参与——无专业组代码时护理类最低分高于普通类则删除')

# ---- 艺术类专业管理 ----
st.subheader('🎨 艺术类专业关键词')
st.caption('有专业组代码：组内全部命中→赋「艺术类」；无专业组代码：专业名精确相等→赋「艺术类」。可增删，修改会持久保存。')

if 'art_majors' not in st.session_state:
    st.session_state.art_majors = load_art_majors()

col1, col2 = st.columns([3, 1])
with col1:
    new_major = st.text_input('新增艺术类专业关键词', placeholder='例如：数字媒体艺术')
with col2:
    if st.button('➕ 添加', use_container_width=True):
        nm = new_major.strip()
        if nm and nm not in st.session_state.art_majors:
            st.session_state.art_majors.append(nm)
            save_art_majors(st.session_state.art_majors)
            st.success(f'已添加并保存：{nm}')
            st.rerun()
        elif nm:
            st.warning('该关键词已存在')
        else:
            st.warning('请输入关键词')

st.write('**当前艺术类专业（点击可删除）**')
cols = st.columns(4)
for i, m in enumerate(list(st.session_state.art_majors)):
    with cols[i % 4]:
        if st.button(f'❌ {m}', key=f'del_{m}', use_container_width=True):
            st.session_state.art_majors.remove(m)
            save_art_majors(st.session_state.art_majors)
            st.rerun()

# ---- 文件上传与处理 ----
uploaded = st.file_uploader('请上传输入数据文件', type=['xlsx', 'xls'])

if uploaded is not None:
    file_bytes = uploaded.read()

    # 识别所有工作表
    try:
        xl = pd.ExcelFile(BytesIO(file_bytes))
        sheet_names = xl.sheet_names
    except Exception as e:
        st.error(f'读取文件失败：{e}')
        st.stop()

    # 让用户选择工作表
    selected_sheet = st.selectbox('请选择要处理的工作表', sheet_names)

    # 开始处理
    if st.button('开始处理', type='primary'):
        try:
            with st.spinner(f'正在处理工作表「{selected_sheet}」...'):
                rows, dropped, year = process(
                    file_bytes, selected_sheet, st.session_state.art_majors
                )

            st.success(
                f'处理完成：招生年 {year}，'
                f'输出 {len(rows)} 条记录；'
                f'另有 {len(dropped)} 条护理类数据被删除（见 Sheet2）'
            )

            dup_idx, dup_groups = find_duplicate_rows(rows)
            if dup_groups:
                st.warning(
                    f'⚠️ 检测到 **{dup_groups} 组重复**（共 {len(dup_idx)} 条记录，按'
                    f'学校+省份+层次+科类+批次+专业组代码+招生代码），已在导出 Excel 中**标黄**'
                )
                with st.expander('查看重复明细', expanded=False):
                    st.dataframe(
                        pd.DataFrame([r for i, r in enumerate(rows) if i in dup_idx], columns=OUT_HEADERS),
                        use_container_width=True,
                    )

            # 主表预览
            preview = pd.DataFrame(rows, columns=OUT_HEADERS)
            st.subheader('输出数据预览（Sheet1）')
            st.dataframe(preview, use_container_width=True, height=400)

            # 删除数据预览
            if dropped:
                preview2 = pd.DataFrame(dropped, columns=OUT_HEADERS)
                st.subheader('需删除护理类分数（Sheet2）')
                st.dataframe(preview2, use_container_width=True, height=300)

            # 生成下载文件
            wb = build_output(rows, dropped, year)
            buf = BytesIO()
            wb.save(buf)
            buf.seek(0)

            st.download_button(
                label='⬇️ 下载输出数据.xlsx',
                data=buf.getvalue(),
                file_name='输出数据.xlsx',
                mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                type='primary',
            )

        except Exception as e:
            st.error(f'处理失败：{e}')
            st.exception(e)
else:
    st.info('👆 请先上传输入数据 Excel 文件')
