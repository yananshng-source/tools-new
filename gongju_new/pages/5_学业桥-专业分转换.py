# pages/5_学业桥-专业分转换.py
from io import BytesIO

import pandas as pd
import streamlit as st

from common import (
    setup_page, show_sidebar_logs, log,
    read_file, to_float, clean_code, score_valid, build_group_code,
    LEVEL_MAP, GROUP_JOIN_PROVINCE, ONLY_CODE_PROVINCE, FINAL_COLUMNS,
)

setup_page()
show_sidebar_logs()

st.header("📊 学业桥-高考专业分数数据转换")
st.markdown("""
### 📋 功能说明
本工具用于将"学业桥"系统的专业分数据转换为标准批量导入模板。

**需要上传以下3个文件：**
1. 专业分（源数据）
2. 学校小范围数据导出
3. 专业信息表
4. 学业桥数据导出时加一列层次放在最后一列
""")


def convert_subject(x):
    if x == "物理":
        return "物理类", "物"
    if x == "历史":
        return "历史类", "历"
    if x in {"文科", "理科", "综合"}:
        return x, ""
    return x, ""


def parse_requirement(req):
    if pd.isna(req):
        return "不限科目专业组", ""
    req = str(req).strip()
    if req == "" or req == "不限":
        return "不限科目专业组", ""
    subjects = req.replace("且", "").replace("/", "")
    if "/" in req:
        return "多门选考", subjects
    return "单科、多科均需选考", subjects


def to_excel(df):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, startrow=2, sheet_name="专业分数据")
        ws = writer.sheets["专业分数据"]
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
        ws["A1"] = """备注：请删除示例后再填写；
1.省份：必须填写各省份简称
2.科类：浙江、上海限定"综合、艺术类、体育类"
3.招生人数：仅能填写数字
4.最高分、最低分、平均分：仅能填写数字，最低分必须填写
5.一级层次：限定"本科、专科（高职）"
6.数据来源：必须限定——官方考试院、大红本数据、学校官网、销售、抓取、圣达信、优志愿、学业桥
7.选科要求：不限科目专业组;多门选考;单科、多科均需选考
8.选科科目必须是科目的简写（物、化、生、历、地、政、技）
"""
        ws["A2"] = "招生年份"
        year_cols = [col for col in df.columns if "年份" in str(col)]
        if year_cols:
            ws["B2"] = df["年份"].iloc[0]
        else:
            ws["B2"] = ""
    return buf.getvalue()


# 文件上传
c1, c2, c3 = st.columns(3)
with c1:
    prof_file = st.file_uploader("📥 上传【专业分（源数据）】", type=["xls", "xlsx", "csv"], key="prof_file_5")
with c2:
    school_file = st.file_uploader("🏫 学校小范围数据导出", type=["xls", "xlsx"], key="school_file_5")
with c3:
    major_file = st.file_uploader("📘 专业信息表", type=["xls", "xlsx"], key="major_file_5")

if prof_file and school_file and major_file:
    df = read_file(prof_file)
    school_df = read_file(school_file)
    major_df = read_file(major_file)

    st.subheader("① 数据校验")
    errors = []

    bad_school = df[~df["院校名称"].isin(set(school_df["学校名称"]))].copy()
    if not bad_school.empty:
        bad_school["错误原因"] = "学校名称不在学校小范围数据中"
        errors.append(bad_school)

    df["一级层次"] = df["层次"].map(LEVEL_MAP)
    chk = df.merge(major_df[["专业名称", "一级层次"]], on=["专业名称", "一级层次"],
                   how="left", indicator=True)
    bad_major = chk[chk["_merge"] == "left_only"].copy()
    if not bad_major.empty:
        bad_major["错误原因"] = "专业名称 + 一级层次 不存在"
        errors.append(bad_major[df.columns.tolist() + ["错误原因"]])

    bad_score = df[~df.apply(score_valid, axis=1)].copy()
    if not bad_score.empty:
        def get_score_error(row):
            min_s = to_float(row["最低分"])
            if min_s is None or min_s == 0:
                return "最低分为空或0"
            return "分数关系错误（最高/平均/最低）"
        bad_score["错误原因"] = bad_score.apply(get_score_error, axis=1)
        errors.append(bad_score)

    if errors:
        err_df = pd.concat(errors, ignore_index=True)
        st.error(f"❌ 校验失败，共 {len(err_df)} 条")
        st.dataframe(err_df)
        st.download_button("📥 下载错误明细", data=to_excel(err_df),
                           file_name="专业分-校验错误明细.xlsx", key="err_dl_5")
        st.stop()

    st.success("✅ 校验通过")

    out = pd.DataFrame()
    out["学校名称"] = df["院校名称"]
    out["省份"] = df["省份"]
    out["招生专业"] = df["专业名称"]
    out["专业方向（选填）"] = ""
    out["专业备注（选填）"] = df["专业备注"]
    out["一级层次"] = df["一级层次"]
    out["招生科类"], out["首选科目"] = zip(*df["科类"].apply(convert_subject))
    out["招生批次"] = df["批次"]
    out["招生类型（选填）"] = df["招生类型"]
    out["最高分"] = df["最高分"]
    out["最低分"] = df["最低分"]
    out["平均分"] = df["平均分"]
    out["最低分位次（选填）"] = df["最低位次"]
    out["招生人数（选填）"] = df["招生计划人数"]
    out["数据来源"] = "学业桥"
    out["专业组代码"] = df.apply(build_group_code, axis=1)
    out["选科要求"], out["次选科目"] = zip(*df["报考要求"].apply(parse_requirement))
    out["专业代码"] = df["专业代码"]
    out["招生代码"] = df["招生代码"]
    out["最低分数区间低"] = ""
    out["最低分数区间高"] = ""
    out["最低分数区间位次低"] = ""
    out["最低分数区间位次高"] = ""
    out["录取人数（选填）"] = df["录取人数"]
    out["学业桥Id"] = df["学业桥Id"] if "学业桥Id" in df.columns else ""
    out = out[FINAL_COLUMNS]

    st.dataframe(out.head(20))
    st.download_button(
        "📤 下载【专业分-批量导入模板】",
        data=to_excel(out),
        file_name="专业分-批量导入模板.xlsx",
        key="download_result_5"
    )