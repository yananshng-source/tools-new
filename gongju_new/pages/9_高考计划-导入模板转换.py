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
    s = str(val).replace('^', '')
    return s

def to_number(val):
    """把招生人数转成纯数字"""
    if pd.isna(val):
        return ''
    s = str(val).strip()
    m = re.search(r'\d+', s)
    if m:
        return int(m.group())
    cn_map = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5,
              '六': 6, '七': 7, '八': 8, '九': 9, '十': 10}
    for cn, num in cn_map.items():
        if cn in s:
            return num
    return ''

def parse_duration(val):
    """
    学制转换：四年=4，五年=5，六年=6，七年=7，八年=8，九年=9，
    一年=1，三年=3，以此类推。
    兼容已含阿拉伯数字的情况。
    """
    if pd.isna(val):
        return ''
    s = str(val).strip()
    if s == '':
        return ''
    # 优先提取阿拉伯数字（如 "5年"、"5"）
    m = re.search(r'\d+', s)
    if m:
        return int(m.group())
    # 中文数字映射
    cn_map = {
        '一': 1, '二': 2, '三': 3, '四': 4, '五': 5,
        '六': 6, '七': 7, '八': 8, '九': 9, '十': 10,
        '十一': 11, '十二': 12
    }
    # 按长度降序匹配，避免“十一”被“一”先命中
    for cn in sorted(cn_map.keys(), key=len, reverse=True):
        if cn in s:
            return cn_map[cn]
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
    else:
        return ''   # 综合、文科、理科等无首选科目

def normalize_subject_str(s):
    """把选科要求字符串规范化，便于提取科目"""
    if pd.isna(s):
        return ''
    s = str(s)
    s = s.replace('^', '')
    # 注意顺序：先替换“思想政治”，再替换“政治”，避免子串问题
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
    result = []
    for sub in order:
        if sub in s:
            result.append(sub)
    return result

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
            if '专业' in c and '代码' not in c and '组' not in c and '选科' not in c and '层次' not in c:
                col_major = c
                break

    col_level = find_col(['层次'])
    col_direction = find_col(['方向'])
    col_remark = find_col(['备注'])
    col_duration = find_col(['学制'])
    col_tuition = find_col(['学费'])
    col_enroll_num = find_col(['招生人数'])
    col_enroll_code = find_col(['招生代码'])

    col_major_code = None
    for c in df.columns:
        if '专业代码' in c and '专业组' not in c:
            col_major_code = c
            break

    col_group_code = find_col(['专业组代码'])
    col_data_source = find_col(['数据来源'])
    col_xueyeqiao = find_col(['学业桥ID'])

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
        # 跳过完全空行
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
        enroll_code = clean_code(row.get(col_enroll_code, '')) if col_enroll_code else ''
        enroll_num = to_number(row.get(col_enroll_num, '')) if col_enroll_num else ''
        # ★ 修改点：学制使用 parse_duration 进行中文数字转换
        duration = parse_duration(row.get(col_duration, '')) if col_duration else ''
        tuition = row.get(col_tuition, '') if col_tuition else ''
        data_source = row.get(col_data_source, '') if col_data_source else ''
        group_code = clean_code(row.get(col_group_code, '')) if col_group_code else ''
        major_code = clean_code(row.get(col_major_code, '')) if col_major_code else ''
        xueyeqiao_id = row.get(col_xueyeqiao, '') if col_xueyeqiao else ''
        select_req_raw = row.get(col_select_req, '') if col_select_req else ''

        # 学费处理
        if pd.notna(tuition) and str(tuition).strip() != '':
            try:
                tuition = int(float(tuition))
            except Exception:
                tuition = str(tuition).strip()
        else:
            tuition = ''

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

        # 不限科目专业组，次选科目置空
        if select_requirement == '不限科目专业组':
            second_subjects = ''

        out_rows.append({
            '招生年份': year,
            '学校名称': school,
            '省份': province,
            '招生专业': major,
            '专业方向': direction,
            '专业备注': remark,
            '一级层次': level,
            '招生科类': category,
            '招生批次': batch,
            '招生类型': enroll_type,
            '招生代码': enroll_code,
            '招生人数': enroll_num,
            '专业学制': duration,
            '学费': tuition,
            '数据来源': data_source,
            '专业组代码': group_code,
            '首选科目': first_subject,
            '选科要求': select_requirement,
            '次选科目': second_subjects,
            '专业代码': major_code,
            '学费单位': '',
            '批次备注': '',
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
2.科类：浙江、上海限定“综合、艺术类、体育类”，内蒙古限定“文科、理科、蒙授文科、蒙授理科、艺术类、艺术文、艺术理、体育类、体育文、体育理、蒙授艺术、蒙授体育”，其他省份限定“文科、理科、艺术类、艺术文、艺术理、体育类、体育文、体育理”
3.批次：（以下为19年使用批次）
北京、天津、辽宁、上海、山东、广东、海南限定本科提前批、本科批、专科提前批、专科批、国家专项计划本科批、地方专项计划本科批；
河北、内蒙古、吉林、江苏、安徽、福建、江西、河南、湖北、广西、重庆、四川、贵州、云南、西藏、陕西、甘肃、宁夏、新疆限定本科提前批、本科一批、本科二批、专科提前批、专科批、国家专项计划本科批、地方专项计划本科批；黑龙江、湖南、青海限定本科提前批、本科一批、本科二批、本科三批、专科提前批、专科批、国家专项计划本科批、地方专项计划本科批；
浙江限定普通类提前批、平行录取一段、平行录取二段、平行录取三段4.招生人数：仅能填写数字
5.学制：仅能填写数字
6.一级层次：限定“本科(普通)、专科(高职)”，该部分为招生专业对应的专业层次
7.数据来源：必须限定这五种——官方考试院、大红本数据、学校官网、销售、抓取
8.选科要求：不限科目专业组;多门选考;单科、多科均需选考
9.选科科目必须是科目的简写（物、化、生、历、地、政、技）

10.2020北京、海南，17-19上海仅限制本科专业组代码必填
11.新八省必须选择新八省首选科目（物理或历史）"""

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=22)
    cell = ws.cell(row=1, column=1, value=remark_text)
    cell.alignment = Alignment(wrap_text=True, vertical='top')
    cell.font = Font(size=9)

    ws.cell(row=2, column=1, value='招生年份')
    ws.cell(row=2, column=2, value=year)

    headers = [
        '学校名称', '省份', '招生专业', '专业方向', '专业备注', '一级层次',
        '招生科类', '招生批次', '招生类型', '招生代码', '招生人数', '专业学制',
        '学费', '数据来源', '专业组代码', '首选科目', '选科要求', '次选科目',
        '专业代码', '学费单位', '批次备注', '学业桥Id'
    ]
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=3, column=col_idx, value=h)

    for i, (_, row_data) in enumerate(result_df.iterrows()):
        for col_idx, h in enumerate(headers, start=1):
            val = row_data.get(h, '')
            if pd.isna(val):
                val = ''
            if h in ['招生代码', '专业组代码', '专业代码', '学业桥Id']:
                cell = ws.cell(row=i + 4, column=col_idx, value=str(val) if val != '' else '')
                cell.number_format = '@'
            else:
                ws.cell(row=i + 4, column=col_idx, value=val)

    for col_idx in range(1, 23):
        ws.column_dimensions[get_column_letter(col_idx)].width = 18

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# ================== Streamlit 界面 ==================

def main():
    st.set_page_config(page_title="高考计划-导入模板转换", layout="wide")
    st.title("高考计划-导入模板转换")
    st.markdown("上传高考数据库导出的数据文件，自动转换为招生计划导入模板格式。")

    uploaded_file = st.file_uploader("选择输入数据文件", type=["xlsx", "xls"])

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
                        label="📥 下载招生计划导入模板 Excel",
                        data=output,
                        file_name="招生计划导入模板.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
        except Exception as e:
            st.error(f"处理出错：{str(e)}")
            import traceback
            st.code(traceback.format_exc())

if __name__ == "__main__":
    main()
