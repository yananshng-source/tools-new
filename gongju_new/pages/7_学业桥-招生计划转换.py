# pages/7_学业桥-招生计划转换.py
from io import BytesIO

import pandas as pd
import streamlit as st

from common import (
    setup_page, show_sidebar_logs,
    read_file, build_group_code,
    LEVEL_MAP, PLAN_COLUMNS,
)

setup_page()
show_sidebar_logs()

st.header("📘 学业桥-招生计划模板转换")
st.markdown("""
### 📋 功能说明
将学业桥导出的数据转换为【招生计划导入模板】

### ✅ 强制校验
- 学校名称校验
- 专业名称 + 一级层次校验
- 招生计划人数不能为空或0

### ℹ️ 非强制校验（仅备注）
- 学制校验
- 学费校验
""")


def convert_subject(x):
    if pd.isna(x):
        return "", ""
    x = str(x).strip()
    if x in ["物理", "物理类"]:
        return "物理类", "物"
    if x in ["历史", "历史类"]:
        return "历史类", "历"
    if x == "综合":
        return "综合", ""
    if x in ["文科", "理科", "文史", "理工"]:
        return x, ""
    return x, ""


def parse_requirement(req, subject_type):
    subject_type = str(subject_type).strip()
    if subject_type in ["文科", "理科", "文史", "理工"]:
        return "", ""
    if pd.isna(req):
        return "不限科目专业组", ""
    req = str(req).strip()
    if req == "":
        return "不限科目专业组", ""
    if "不限" in req:
        return "不限科目专业组", ""
    req = req.replace(" ", "")
    if "且" in req:
        return "单科、多科均需选考", req.replace("且", "")
    seps = ["或", "/", "\\", "+", "＋", "、", ",", "，"]
    if any(s in req for s in seps):
        tmp = req
        for s in seps:
            tmp = tmp.replace(s, "")
        return "多门选考", tmp
    return "单科、多科均需选考", req


def validate_duration(row):
    major = str(row.get("专业名称", ""))
    remark = str(row.get("专业备注", ""))
    level = str(row.get("一级层次", ""))
    try:
        duration = int(float(row.get("学年", 0)))
    except Exception:
        duration = 0

    if "预科" in major or "预科" in remark:
        return duration == 1

    medical_majors = ["临床医学", "预防医学", "中医学", "基础医学",
                      "医学影像学", "口腔医学", "麻醉学", "动物医学"]
    is_medical = any(m in major for m in medical_majors)

    if level in ["本科(普通)", "本科(职业)"]:
        if is_medical:
            return duration == 5
        return duration >= 4
    elif level == "专科(高职)":
        return duration == 3
    return True


def is_foreign_coop(row):
    foreign_keywords = ["中外合作", "中日", "中英", "中澳", "中法",
                        "中德", "中韩", "中加", "中美"]
    major = str(row.get("专业名称", "") or "")
    remark = str(row.get("专业备注", "") or "")
    text = major + remark
    return any(k in text for k in foreign_keywords)


def process_fee_and_remark(row):
    fee = str(row.get("学费", "")).strip()
    remark = str(row.get("专业备注", "")).strip()
    new_fee = fee
    new_remark = remark

    if any(x in fee for x in ["免费", "免学费", "免收学费"]):
        new_fee = ""
        if "（免学费）" not in new_remark:
            new_remark += "（免学费）"
    elif any(x in fee for x in ["待定", "学费待定"]):
        new_fee = ""
        if "（学费待定）" not in new_remark:
            new_remark += "（学费待定）"

    return new_fee, new_remark


def to_excel(df):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, startrow=2, sheet_name="招生计划")
        ws = writer.sheets["招生计划"]
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
        ws["A1"] = """备注：请删除示例后再填写；
1.省份：必须填写各省份简称
2.科类：浙江、上海限定综合、艺术类、体育类，其他省份限定对应科类
3.招生人数：仅能填写数字
4.一级层次：限定本科、专科（高职）
5.数据来源必须限定：官方考试院、大红本数据、学校官网、销售、抓取、圣达信、优志愿、学业桥
6.选科科目必须使用简写（物、化、生、历、地、政、技）
"""
        ws["A2"] = "招生年份"
        if "年份" in df.columns:
            ws["B2"] = df["年份"].iloc[0]
        else:
            ws["B2"] = ""
    return buf.getvalue()


# 文件上传
c1, c2, c3 = st.columns(3)
with c1:
    plan_file = st.file_uploader("📥 上传【学业桥源数据】", type=["xls", "xlsx", "csv"], key="plan_file_tab7")
with c2:
    school_file_7 = st.file_uploader("🏫 学校小范围数据导出", type=["xls", "xlsx"], key="school_file_tab7")
with c3:
    major_file_7 = st.file_uploader("📘 专业信息表", type=["xls", "xlsx"], key="major_file_tab7")

if plan_file and school_file_7 and major_file_7:
    df = read_file(plan_file)
    school_df = read_file(school_file_7)
    major_df = read_file(major_file_7)

    df["一级层次"] = df["层次"].map(LEVEL_MAP)

    st.subheader("① 数据校验")
    errors = []

    bad_school = df[~df["院校名称"].isin(set(school_df["学校名称"]))].copy()
    if not bad_school.empty:
        bad_school["错误原因"] = "学校名称不在学校小范围数据中"
        errors.append(bad_school)

    chk = df.merge(major_df[["专业名称", "一级层次"]], on=["专业名称", "一级层次"],
                   how="left", indicator=True)
    bad_major = chk[chk["_merge"] == "left_only"].copy()
    if not bad_major.empty:
        bad_major["错误原因"] = "专业名称 + 一级层次 不存在"
        errors.append(bad_major[df.columns.tolist() + ["错误原因"]])

    def valid_plan_num(x):
        if pd.isna(x):
            return False
        s = str(x).strip()
        if s == "" or s == "0":
            return False
        try:
            return float(s) > 0
        except Exception:
            return False

    bad_plan = df[~df["招生计划人数"].apply(valid_plan_num)].copy()
    if not bad_plan.empty:
        bad_plan["错误原因"] = "招生计划人数为空或0"
        errors.append(bad_plan)

    if errors:
        err_df = pd.concat(errors, ignore_index=True)
        st.error(f"❌ 校验失败，共 {len(err_df)} 条")
        st.dataframe(err_df)
        st.download_button("📥 下载错误明细", data=to_excel(err_df),
                           file_name="招生计划-校验错误明细.xlsx", key="err_dl_7")
        st.stop()

    st.success("✅ 强制校验通过")

    df["学制校验备注"] = ""
    bad_duration_mask = ~df.apply(validate_duration, axis=1)
    df.loc[bad_duration_mask, "学制校验备注"] = "专业学制异常"

    df["学费数值"] = pd.to_numeric(df["学费"], errors="coerce").fillna(0)
    df["学费单位"] = df["学费单位"].fillna("").astype(str).str.strip()
    df["是否中外合作"] = df.apply(is_foreign_coop, axis=1)
    df["学费校验"] = True
    df["学费异常原因"] = ""

    valid_fee_mask = df["学费数值"] > 0

    condition1 = (~df["是否中外合作"]) & valid_fee_mask & (df["学费数值"] < 2000)
    df.loc[condition1, "学费校验"] = False
    df.loc[condition1, "学费异常原因"] += "非中外合作学费低于2000；"

    group_cols = ["院校名称", "省份", "一级层次", "是否中外合作"]
    df["组合学费均值"] = df.groupby(group_cols)["学费数值"].transform("mean")
    df["与均值差"] = abs(df["学费数值"] - df["组合学费均值"])

    condition2 = valid_fee_mask & (df["与均值差"] > 2000)
    df.loc[condition2, "学费校验"] = False
    df.loc[condition2, "学费异常原因"] += "与组均值差超2000；"

    fee_counts = (
        df[valid_fee_mask].groupby("院校名称")["学费数值"]
        .transform(lambda x: x.map(x.value_counts()))
    )
    df.loc[valid_fee_mask, "学费出现次数"] = fee_counts
    df["学费出现次数"] = df["学费出现次数"].fillna(0)

    condition3 = (df["学费出现次数"] == 1) & valid_fee_mask
    df.loc[condition3, "学费校验"] = False
    df.loc[condition3, "学费异常原因"] += "学校内学费仅出现1次；"

    condition4 = valid_fee_mask & (~df["学费单位"].isin(["元", "人民币元", "CNY"]))
    df.loc[condition4, "学费校验"] = False
    df.loc[condition4, "学费异常原因"] += "学费单位异常；"

    df["学费校验备注"] = ""
    df.loc[~df["学费校验"], "学费校验备注"] = df["学费异常原因"]

    out = pd.DataFrame()
    out["学校名称"] = df["院校名称"]
    out["省份"] = df["省份"]
    out["招生专业"] = df["专业名称"]
    out["专业方向"] = ""

    fee_result = df.apply(process_fee_and_remark, axis=1)
    out["专业备注"] = [x[1] for x in fee_result]
    out["一级层次"] = df["一级层次"]
    out["招生科类"], out["首选科目"] = zip(*df["科类"].apply(convert_subject))
    out["招生批次"] = df["批次"]
    out["招生类型"] = df.get("招生类型", "")
    out["招生代码"] = df.get("招生代码", "")
    out["招生人数"] = df["招生计划人数"]
    out["专业学制"] = df.get("学年", "")
    out["学费"] = [x[0] for x in fee_result]
    out["数据来源"] = "学业桥"
    out["专业组代码"] = df.apply(build_group_code, axis=1)
    out["选科要求"], out["次选科目"] = zip(
        *df.apply(lambda row: parse_requirement(row.get("报考要求", ""), row.get("科类", "")), axis=1)
    )
    out["专业代码"] = df.get("专业代码", "")
    out["学费单位"] = df.get("学费单位", "")
    out["批次备注"] = ""
    out["学业桥Id"] = df["学业桥Id"] if "学业桥Id" in df.columns else ""
    out["学制校验备注"] = df["学制校验备注"]
    out["学费校验备注"] = df["学费校验备注"]
    out = out[PLAN_COLUMNS]

    st.subheader("转换结果预览")
    st.dataframe(out.head(20))

    st.download_button(
        "📤 下载【招生计划导入模板】",
        data=to_excel(out),
        file_name="招生计划导入模板.xlsx",
        key="download_plan_tab7"
    )