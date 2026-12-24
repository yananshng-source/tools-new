import re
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

OUT_HEADERS = [
    '学校名称', '省份', '招生类别', '招生批次', '招生类型', '选测等级',
    '最高分', '最低分', '平均分', '最高位次', '最低位次', '平均位次',
    '录取人数', '招生人数', '数据来源',
    '省控线科类', '省控线批次', '省控线备注',
    '专业组代码', '首选科目', '院校招生代码',
    '层次',
]

IDX = {name: i for i, name in enumerate(OUT_HEADERS)}
SPECIAL_BATCH_KEYS = ['提前', '高校', '地方', '国家']

# 导出前重复性校验字段（仅检查有专业组代码的行）
DUP_CHECK_KEYS = ['学校名称', '省份', '层次', '招生类别', '招生批次', '专业组代码', '院校招生代码']
DUP_FILL = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

NURSING_KEYWORD = '护理'
NURSING_TYPE = '护理类'
ART_TYPE = '艺术类'
NURSING_EXACT = {'护理', '护理学'}

BUILTIN_ART_MAJORS = [
    '广播电视编导', '戏剧影视文学', '电影学', '戏剧学',
    '艺术史论', '戏剧与影视学类', '美术学', '艺术管理', '戏剧教育'
]


# ============================================================
# 工具函数
# ============================================================

def s(v):
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    val = str(v).strip()
    return '' if val.lower() == 'nan' else val


def find_col(df, name):
    for c in df.columns:
        if c == name:
            return c
    for c in df.columns:
        if str(c).startswith(name):
            return c
    return None


def get_series(df, name):
    c = find_col(df, name)
    if c is None:
        return pd.Series([None] * len(df), index=df.index)
    return df[c]


def get_preferred_subject(kelei):
    k = s(kelei)
    if '物理' in k:
        return '物理'
    if '历史' in k:
        return '历史'
    return None


def get_control_batch(pici):
    b = s(pici)
    for kw in SPECIAL_BATCH_KEYS:
        if kw in b:
            return None
    b = re.sub(r'[ABC]段$', '', b)
    return b if b else None


# ============================================================
# 核心处理逻辑
# ============================================================

def read_input(file_bytes, sheet_name):
    bio = BytesIO(file_bytes)
    raw = pd.read_excel(bio, sheet_name=sheet_name, header=None)
    year = 2026
    try:
        v = raw.iloc[1, 1]
        if pd.notna(v):
            year = int(float(v))
    except Exception:
        pass

    bio.seek(0)
    df = pd.read_excel(bio, sheet_name=sheet_name, header=2)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how='all').reset_index(drop=True)
    return df, year


def normalize(df):
    data = pd.DataFrame({
        '学校名称': get_series(df, '学校名称'),
        '省份': get_series(df, '省份'),
        '招生专业': get_series(df, '招生专业'),
        '一级层次': get_series(df, '一级层次'),
        '招生科类': get_series(df, '招生科类'),
        '招生批次': get_series(df, '招生批次'),
        '招生类型': get_series(df, '招生类型'),
        '最高分': get_series(df, '最高分'),
        '最低分': get_series(df, '最低分'),
        '最低分位次': get_series(df, '最低分位次'),
        '招生人数': get_series(df, '招生人数'),
        '录取人数': get_series(df, '录取人数'),
        '数据来源': get_series(df, '数据来源'),
        '专业组代码': get_series(df, '专业组代码'),
        '招生代码': get_series(df, '招生代码'),
    })

    for c in ['最高分', '最低分', '最低分位次', '招生人数', '录取人数']:
        data[c] = pd.to_numeric(data[c], errors='coerce')

    for c in ['学校名称', '省份', '招生专业', '一级层次', '招生科类',
              '招生批次', '招生类型', '数据来源', '专业组代码', '招生代码']:
        data[c] = data[c].apply(s)

    return data


def apply_type_rules(data, art_majors):
    """
    招生类型自动赋值（精确纠错）：
    只干预「护理类」和「艺术类」，绝不误伤源文件已有的「地方专项」、「中外合作」等其它类型。
    """
    data = data.copy()
    art_set = set(art_majors or [])

    # ================= 1. 有专业组代码 =================
    keys = ['学校名称', '省份', '招生科类', '招生批次', '专业组代码']
    sub = data[data['专业组代码'] != '']

    for _, g in sub.groupby(keys, dropna=False):
        if g.empty: continue

        # 抓取组内所有专业名
        majors = g['招生专业'].tolist()

        # 检查该组是否具备护理/艺术资格
        is_all_nursing = all(NURSING_KEYWORD in m for m in majors)
        is_all_art = all(any(kw in m for kw in art_set) for m in majors) if art_set else False

        if is_all_nursing:
            # 如果是纯护理组，空值自动补全为护理类（保留其他非空类型）
            mask_empty = g.index[g['招生类型'] == '']
            data.loc[mask_empty, '招生类型'] = NURSING_TYPE
        elif is_all_art:
            # 如果是纯艺术组，空值自动补全为艺术类
            mask_empty = g.index[g['招生类型'] == '']
            data.loc[mask_empty, '招生类型'] = ART_TYPE
        else:
            # 【核心纠错】如果不满足纯护理/纯艺术，但被标记了护理类/艺术类，剔除该标记（置空）
            # 注意：这里绝对不会影响其它类型（如地方专项、中外合作等）
            mask_wrong_nursing = g.index[g['招生类型'] == NURSING_TYPE]
            mask_wrong_art = g.index[g['招生类型'] == ART_TYPE]

            data.loc[mask_wrong_nursing, '招生类型'] = ''
            data.loc[mask_wrong_art, '招生类型'] = ''

    # ================= 2. 无专业组代码 =================
    nogroup = data[data['专业组代码'] == '']
    for idx, row in nogroup.iterrows():
        major = s(row['招生专业'])
        current_type = s(row['招生类型'])

        # 如果专业精确匹配护理
        if major in NURSING_EXACT:
            if current_type == '':
                data.loc[idx, '招生类型'] = NURSING_TYPE
        # 如果专业精确匹配艺术
        elif major in art_set:
            if current_type == '':
                data.loc[idx, '招生类型'] = ART_TYPE
        else:
            # 【核心纠错】专业名不符合，如果却被标了护理/艺术，剔除该标记
            if current_type in (NURSING_TYPE, ART_TYPE):
                data.loc[idx, '招生类型'] = ''

    return data

def aggregate(data):
    group_keys = ['学校名称', '省份', '招生科类', '招生批次',
                  '一级层次', '招生类型', '专业组代码', '招生代码']

    rows = []
    for keys, g in data.groupby(group_keys, dropna=False, sort=False):
        school, prov, kelei, pici, cengci, ttype, zyz, zcode = keys

        tops = g['最高分'].dropna()
        top = round(float(tops.max()), 2) if len(tops) else None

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

        zs = g['招生人数'].dropna()
        zsrs = int(zs.sum()) if len(zs) else None
        lq = g['录取人数'].dropna()
        lqrs = int(lq.sum()) if len(lq) else None

        src = g['数据来源'][g['数据来源'] != '']
        source = src.iloc[0] if len(src) else None

        ctrl_batch = get_control_batch(pici)
        ctrl_kelei = kelei if ctrl_batch else None
        pref = get_preferred_subject(kelei)

        rows.append([
            school, prov, kelei, pici, ttype or None, None,
            top, low, None, None, low_rank, None,
            lqrs, zsrs, source,
                                       ctrl_kelei or None, ctrl_batch, None,
                                       zyz or None, pref, zcode or None, cengci or None,
        ])

    return rows


def split_nursing_on_output(rows):
    k_school = IDX['学校名称'];
    k_prov = IDX['省份']
    k_kelei = IDX['招生类别'];
    k_pici = IDX['招生批次']
    k_type = IDX['招生类型'];
    k_zyz = IDX['专业组代码']
    k_zcode = IDX['院校招生代码'];
    k_low = IDX['最低分']

    keep, dropped = [], []

    has_group = [r for r in rows if s(r[k_zyz]) != '']
    keep.extend(has_group)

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
# 输出 Excel 构建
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


def build_output(rows, dropped, year):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    n_cols = len(OUT_HEADERS)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    cell = ws.cell(row=1, column=1, value=NOTE_TEXT)
    cell.alignment = Alignment(wrap_text=True, vertical='top', horizontal='left')
    cell.font = Font(size=9)
    ws.row_dimensions[1].height = 260

    ws['A2'] = '招生年'
    ws['B2'] = year
    ws['C2'] = 1
    ws['D2'] = '模板类型（模板标识不要更改）'

    _write_header(ws, row_idx=3)
    zcode_col_idx = IDX['院校招生代码'] + 1
    dup_idx, _ = find_duplicate_rows(rows)

    for i, r in enumerate(rows, start=4):
        is_dup = (i - 4) in dup_idx
        for j, v in enumerate(r, start=1):
            c = ws.cell(row=i, column=j, value=v)
            if isinstance(v, float) and v != int(v):
                c.number_format = '0.##'
            if j == zcode_col_idx and v not in (None, ''):
                c.value = str(v)
                c.number_format = '@'
            if is_dup:
                c.fill = DUP_FILL

    for j in range(1, n_cols + 1):
        ws.column_dimensions[ws.cell(row=3, column=j).column_letter].width = 14

    ws2 = wb.create_sheet('需删除护理类分数')
    _write_header(ws2, row_idx=1)

    for i, r in enumerate(dropped, start=2):
        for j, v in enumerate(r, start=1):
            c = ws2.cell(row=i, column=j, value=v)
            if isinstance(v, float) and v != int(v):
                c.number_format = '0.##'
            if j == zcode_col_idx and v not in (None, ''):
                c.value = str(v)
                c.number_format = '@'

    for j in range(1, n_cols + 1):
        ws2.column_dimensions[ws2.cell(row=1, column=j).column_letter].width = 14

    return wb


# ============================================================
# Streamlit 界面
# ============================================================

st.set_page_config(page_title='录取数据转换工具', layout='wide')
st.title('📊 专业分导入模板-院校分提取')
st.caption('上传 专业分导入模板文件 → 选择工作表 → 生成符合模板的输出数据')

st.subheader('🎨 艺术类专业关键词')
st.caption(
    '有专业组代码：组内必须全部为艺术类专业才赋「艺术类」；无专业组代码：专业名必须完全相等才赋「艺术类」。若混入普通专业，将强制置空。')

if 'art_majors' not in st.session_state:
    st.session_state.art_majors = list(BUILTIN_ART_MAJORS)

col1, col2 = st.columns([3, 1])
with col1:
    new_major = st.text_input('新增艺术类专业关键词', placeholder='例如：数字媒体艺术')
with col2:
    if st.button('➕ 添加', use_container_width=True):
        nm = new_major.strip()
        if nm and nm not in st.session_state.art_majors:
            st.session_state.art_majors.append(nm)
            st.success(f'已添加：{nm}')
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
            st.rerun()

uploaded = st.file_uploader('请上传输入数据文件', type=['xlsx', 'xls'])

if uploaded is not None:
    file_bytes = uploaded.read()
    try:
        xl = pd.ExcelFile(BytesIO(file_bytes))
        sheet_names = xl.sheet_names
    except Exception as e:
        st.error(f'读取文件失败：{e}')
        st.stop()

    selected_sheet = st.selectbox('请选择要处理的工作表', sheet_names)

    if st.button('开始处理', type='primary'):
        try:
            with st.spinner(f'正在处理工作表「{selected_sheet}」...'):
                rows, dropped, year = process(file_bytes, selected_sheet, st.session_state.art_majors)

            st.success(f'处理完成：招生年 {year}，输出 {len(rows)} 条记录；另有 {len(dropped)} 条护理类数据被删除')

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

            preview = pd.DataFrame(rows, columns=OUT_HEADERS)
            st.subheader('输出数据预览（Sheet1）')
            st.dataframe(preview, use_container_width=True, height=400)

            if dropped:
                preview2 = pd.DataFrame(dropped, columns=OUT_HEADERS)
                st.subheader('需删除护理类分数（Sheet2）')
                st.dataframe(preview2, use_container_width=True, height=300)

            wb = build_output(rows, dropped, year)
            buf = BytesIO()
            wb.save(buf)
            buf.seek(0)

            st.download_button(
                label='⬇️ 下载专业分模板_院校分提取结果.xlsx',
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
