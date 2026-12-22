import streamlit as st
import pandas as pd
import io
import re
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

# ================== 工具函数 ==================
def normalize_level(val):
    if pd.isna(val):
        return val
    s = str(val).strip()
    if s == '专科' or s == '2':
        return '专科(高职)'
    if s == '本科(普通)' or s == '1':
        return '本科(普通)'
    if s == '本科(职业)' or s == '3':
        return '本科(职业)'
    return s

def clean_code(val):
    """去掉 ^ 并保持文本格式"""
    if pd.isna(val):
        return ''
    return str(val).replace('^', '').strip()

def to_number(val):
    """整数转换：招生人数、最低分位次、录取人数"""
    if pd.isna(val):
        return ''
    s = str(val).strip()
    if s == '' or s == '^':
        return ''
    m = re.search(r'-?\d+', s)
    if m:
        return int(m.group())
    return ''

def to_score(val):
    """分数：数字，最多保留两位小数"""
    if pd.isna(val):
        return ''
    s = str(val).strip()
    if s == '' or s == '^':
        return ''
    try:
        f = float(s)
        if f == int(f):
            return int(f)
        return round(f, 2)
    except Exception:
        return ''

def get_first_subject(category):
    """由科类转换首选科目"""
    if pd.isna(category):
        return ''
    c = str(category).strip()
    if c == '物理类':
        return '物'
    elif c == '历史类':
        return '历'
    return ''  # 综合、文科、理科等无首选科目

def normalize_subject_str(s):
    """把选科要求字符串规范化，便于提取科目"""
    if pd.isna(s):
        return ''
    s = str(s).replace('^', '')
    s = s.replace('思想政治', '政')
    s = s.replace('政治', '政')
    s = s.replace('物理', '物')
    s = s.replace('历史', '历')
    s = s.replace('生物', '生')
    s = s.replace('化学', '化')
    s = s.replace('地理', '地')
    return s

def extract_subjects(s):
    """从规范化字符串中提取科目，按固定顺序去重"""
    if not s:
        return []
    order = ['物', '化', '生', '历', '地', '政']
    return [sub for sub in order if sub in s]

def get_select_requirement(s):
    """判断选科要求类别"""
    if pd.isna(s):
        return ''
    s = str(s).replace('^', '').strip()
    if s == '':
        return ''
    if '不限' in s:
        return '不限科目专业组'
    multi_keywords = ['或', '/', '任选其一', '3选1', '2选1', '3选一', '2选一']
    for kw in multi_keywords:
        if kw in s:
            return '多门选考'
    return '单科、多科均需选考'

# ================== 核心处理 ==================

def process_data(df):
    """处理输入 DataFrame，返回输出 DataFrame"""
    df.columns = [str(c).strip() for c in df.columns]

    # ---------- 列名查找 ----------
    def find_col(keywords, exclude=None):
        for c in df.columns:
            if all(k in c for k in keywords):
                if exclude and any(e in c for e in exclude):
                    continue
                return c
        return None

    col_year = find_col(['年份'])
    col_province = find_col(['省份'])
    col_school = find_col(['学校'])
    col_category = find_col(['科类'])
    col_batch = find_col(['批次'])
    col_enroll_type = find_col(['招生类型'])

    # 专业列：优先精确匹配“专业”
    col_major = None
    for c in df.columns:
        if c == '专业':
            col_major = c
            break
    if col_major is None:
        for c in df.columns:
            if '专业' in c and '代码' not in c and '组' not in c and '选科' not in c \
               and '层次' not in c and '方向' not in c:
                col_major = c
                break

    col_level = find_col(['层次'])
    col_direction = find_col(['方向'])
    col_remark = find_col(['备注'])
    col_max_score = find_col(['最高分'])
    col_min_score = find_col(['最低分'], exclude=['位次', '区间'])
    col_avg_score = find_col(['平均分'])
    col_rank = find_col(['最低分位次'])
    col_plan_num = find_col(['招生人数'])
    col_admitted_num = find_col(['录取人数'])
    col_group_code = find_col(['专业组代码'])
    col_data_source = find_col(['数据来源'])
    col_xueyeqiao = find_col(['学业桥ID'])

    col_enroll_code = find_col(['招生代码'])

    col_major_code = None
    for c in df.columns:
        if '专业代码' in c and '专业组' not in c:
            col_major_code = c
            break

    # ★ 分数区间相关列：有则映射，无则留空
    col_interval_low = None
    col_interval_high = None
    col_interval_rank_low = None
    col_interval_rank_high = None
    for c in df.columns:
        name = c.replace(' ', '')
        if '最低分' in name and '区间' in name and '位次' not in name:
            if '低' in name and col_interval_low is None:
                col_interval_low = c
            elif '高' in name and col_interval_high is None:
                col_interval_high = c
        if '最低分' in name and '区间' in name and '位次' in name:
            if '低' in name and col_interval_rank_low is None:
                col_interval_rank_low = c
            elif '高' in name and col_interval_rank_high is None:
                col_interval_rank_high = c

    col_select_req = None
    for c in df.columns:
        if '专业选科要求' in c:
            col_select_req = c
            break
    if col_select_req is None:
        for c in df.columns:
            if '选科要求' in c and '专业组' not in c:
                col_select_req = c
                break

    # ---------- 逐行转换 ----------
    out_rows = []
    for _, row in df.iterrows():
        school_val = row.get(col_school, '') if col_school else ''
        major_val = row.get(col_major, '') if col_major else ''
        if pd.isna(school_val) and pd.isna(major_val):
            continue

        year = row.get(col_year, '') if col_year else ''
        school = row.get(col_school, '') if col_school else ''
        province = row.get(col_province, '') if col_province else ''
        major = row.get(col_major, '') if col_major else ''
        direction = row.get(col_direction, '') if col_direction else ''
        remark = row.get(col_remark, '') if col_remark else ''
        level = normalize_level(row.get(col_level, '')) if col_level else ''
        category = row.get(col_category, '') if col_category else ''
        batch = row.get(col_batch, '') if col_batch else ''
        enroll_type = row.get(col_enroll_type, '') if col_enroll_type else ''

        max_score = to_score(row.get(col_max_score, '')) if col_max_score else ''
        min_score = to_score(row.get(col_min_score, '')) if col_min_score else ''
        avg_score = to_score(row.get(col_avg_score, '')) if col_avg_score else ''
        rank = to_number(row.get(col_rank, '')) if col_rank else ''
        plan_num = to_number(row.get(col_plan_num, '')) if col_plan_num else ''
        admitted_num = to_number(row.get(col_admitted_num, '')) if col_admitted_num else ''

        group_code = clean_code(row.get(col_group_code, '')) if col_group_code else ''
        enroll_code = clean_code(row.get(col_enroll_code, '')) if col_enroll_code else ''
        major_code = clean_code(row.get(col_major_code, '')) if col_major_code else ''
        data_source = row.get(col_data_source, '') if col_data_source else ''
        xueyeqiao_id = row.get(col_xueyeqiao, '') if col_xueyeqiao else ''
        select_req_raw = row.get(col_select_req, '') if col_select_req else ''

        # ★ 分数区间：源数据有列则取值，无则留空
        interval_low = to_score(row.get(col_interval_low, '')) if col_interval_low else ''
        interval_high = to_score(row.get(col_interval_high, '')) if col_interval_high else ''
        interval_rank_low = to_number(row.get(col_interval_rank_low, '')) if col_interval_rank_low else ''
        interval_rank_high = to_number(row.get(col_interval_rank_high, '')) if col_interval_rank_high else ''

        # 首选科目
        first_subject = get_first_subject(category)

        # 选科要求类别
        select_requirement = get_select_requirement(select_req_raw)

        # 次选科目
        normalized = normalize_subject_str(select_req_raw)
        subjects = extract_subjects(normalized)
        if first_subject == '物':
            subjects = [s for s in subjects if s != '物']
        elif first_subject == '历':
            subjects = [s for s in subjects if s != '历']
        second_subjects = ''.join(subjects)

        # 不限科目专业组 → 次选科目置空
        if select_requirement == '不限科目专业组':
            second_subjects = ''

        out_rows.append({
            '招生年份': year,
            '学校名称': school,
            '省份': province,
            '招生专业': major,
            '专业方向（选填）': direction if not pd.isna(direction) else '',
            '专业备注（选填）': remark if not pd.isna(remark) else '',
            '一级层次': level,
            '招生科类': category,
            '招生批次': batch,
            '招生类型（选填）': enroll_type if not pd.isna(enroll_type) else '',
            '最高分': max_score,
            '最低分': min_score,
            '平均分': avg_score,
            '最低分位次（选填）': rank,
            '招生人数（选填）': plan_num,
            '数据来源': data_source,
            '专业组代码': group_code,
            '首选科目': first_subject,
            '选科要求': select_requirement,
            '次选科目': second_subjects,
            '专业代码': major_code,
            '招生代码': enroll_code,
            '最低分数区间低': interval_low,
            '最低分数区间高': interval_high,
            '最低分数区间位次低': interval_rank_low,
            '最低分数区间位次高': interval_rank_high,
            '录取人数（选填）': admitted_num,
            '学业桥Id': xueyeqiao_id,
        })

    return pd.DataFrame(out_rows)

# ================== 生成 Excel ==================

def create_output_excel(result_df, year):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    remark_text = """备注：请删除示例后再填写；
1.省份：必须填写各省份简称，例如：北京、内蒙古，不能带有市、省、自治区、空格、特殊字符等
2.科类：浙江、上海限定"综合、艺术类、体育类"，内蒙古限定"文科、理科、蒙授文科、蒙授理科、艺术类、艺术文、艺术理、体育类、体育文、体育理、蒙授艺术、蒙授体育"，其他省份限定"文科、理科、艺术类、艺术文、艺术理、体育类、体育文、体育理"
3.批次：（以下为19年使用批次）
河北、内蒙古、吉林、江苏、安徽、福建、江西、河南、湖北、广西、重庆、四川、贵州、云南、西藏、陕西、甘肃、宁夏、新疆限定本科提前批、本科一批、本科二批、专科提前批、专科批、国家专项计划本科批、地方专项计划本科批；
黑龙江、湖南、青海限定本科提前批、本科一批、本科二批、本科三批、专科提前批、专科批、国家专项计划本科批、地方专项计划本科批；
山西限定本科一批A段、本科一批B段、本科二批A段、本科二批B段、本科二批C段、专科批、国家专项计划本科批、地方专项计划本科批；
浙江限定普通类提前批、平行录取一段、平行录取二段、平行录取三段
4.招生人数：仅能填写数字
5.最高分、最低分、平均分：仅能填写数字，保留小数后两位，且三者顺序不能改变，最低分为必填项，其中艺术类和体育类分数为文化课分数
6.一级层次：限定"本科、专科（高职）"，该部分为招生专业对应的专业层次
7.最低分位次：仅能填写数字；
8.数据来源：必须限定——官方考试院、大红本数据、学校官网、销售、抓取、圣达信、优志愿、学业桥
9.选科要求：不限科目专业组；多门选考；单科、多科均需选考
10.选科科目必须是科目的简写（物、化、生、历、地、政、技）
11.2020北京、海南，17-19上海仅限制本科专业组代码必填
12.新八省首选科目必须选择（物理或历史）"""

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=27)
    cell = ws.cell(row=1, column=1, value=remark_text)
    cell.alignment = Alignment(wrap_text=True, vertical='top')
    cell.font = Font(size=9)

    ws.cell(row=2, column=1, value='招生年份')
    ws.cell(row=2, column=2, value=year)

    headers = [
        '学校名称', '省份', '招生专业', '专业方向（选填）', '专业备注（选填）',
        '一级层次', '招生科类', '招生批次', '招生类型（选填）',
        '最高分', '最低分', '平均分', '最低分位次（选填）',
        '招生人数（选填）', '数据来源', '专业组代码', '首选科目',
        '选科要求', '次选科目', '专业代码', '招生代码',
        '最低分数区间低', '最低分数区间高', '最低分数区间位次低', '最低分数区间位次高',
        '录取人数（选填）', '学业桥Id'
    ]
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=3, column=col_idx, value=h)

    for i, (_, row_data) in enumerate(result_df.iterrows()):
        for col_idx, h in enumerate(headers, start=1):
            val = row_data.get(h, '')
            if pd.isna(val):
                val = ''
            if h in ['专业组代码', '专业代码', '招生代码', '学业桥Id']:
                cell = ws.cell(row=i + 4, column=col_idx, value=str(val) if val != '' else '')
                cell.number_format = '@'   # 文本格式
            else:
                ws.cell(row=i + 4, column=col_idx, value=val)

    for col_idx in range(1, 28):
        ws.column_dimensions[get_column_letter(col_idx)].width = 18

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# ================== Streamlit 界面 ==================

def main():
    st.set_page_config(page_title="高考专业分-导入模板转换工具", layout="wide")
    st.title("高考专业分-导入模板转换工具")
    st.markdown("上传高考数据库导出专业分数据Excel 文件，自动转换为专业分导入模板格式。")

    uploaded_file = st.file_uploader("选择专业分输入数据文件", type=["xlsx", "xls"])

    if uploaded_file is not None:
        try:
            df = pd.read_excel(uploaded_file)
            st.success(f"成功读取文件，共 {len(df)} 行数据")

            with st.expander("预览输入数据", expanded=False):
                st.dataframe(df.head(20))

            if st.button("开始转换", type="primary"):
                with st.spinner("正在转换..."):
                    result_df = process_data(df)
                    st.success(f"转换完成，共 {len(result_df)} 行数据")

                    with st.expander("预览输出数据", expanded=False):
                        st.dataframe(result_df.head(20))

                    year = ''
                    if '年份' in df.columns:
                        year = df['年份'].iloc[0] if len(df) > 0 else ''
                    elif len(df) > 0:
                        for c in df.columns:
                            if '年份' in c:
                                year = df[c].iloc[0]
                                break

                    output = create_output_excel(result_df, year)

                    st.download_button(
                        label="📥 下载专业分输出数据 Excel",
                        data=output,
                        file_name="专业分输出数据.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
        except Exception as e:
            st.error(f"处理出错：{str(e)}")
            import traceback
            st.code(traceback.format_exc())

if __name__ == "__main__":
    main()
