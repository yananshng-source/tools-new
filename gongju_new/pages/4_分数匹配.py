# pages/4_分数匹配.py
import traceback
import uuid
from io import BytesIO

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from common import setup_page, show_sidebar_logs, log

setup_page()
show_sidebar_logs()

st.header("🎓 招生计划 & 分数表 智能匹配工具")
st.markdown(""" 
将招生计划和分数表进行智能匹配，匹配成功后自动转换为专业分模板格式。

加入了事先校验上传的计划表和分数表是否有重复数据的逻辑（同一学校科类层次批次招生类型专业），避免有未处理到的重复数据导致分数匹配错误

加入了根据 学校+省份+科类+层次+专业+招生类型 匹配批次的逻辑，分数表可以不填批次，如果批次唯一则自动填充，如果批次不唯一则提示

匹配规则（计划表和分数表需保持一致）:

学校
省份
科类
批次（可以根据计划表匹配，可不填）
层次
专业
招生类型 需要上传以下2个文件：
分数表 - 整理好的需要入库的分数（可按下载的模板整理）
计划表 - 从高考数据库导出的计划数据
3.重复匹配人工确认区-重复数据是指一条计划有两条对应分数或两条计划对应一条分数

⚠️ 重要提示： 处理完的数据需要抽查一下，确保匹配准确！
""")

MATCH_KEYS = ["学校", "省份", "科类", "层次", "批次", "招生类型", "专业"]
DISPLAY_FIELDS = ["学校", "省份", "科类", "批次", "专业", "备注", "招生类型"]
TEXT_COLUMNS = {"专业组代码", "招生代码", "专业代码"}
BATCH_FILL_KEYS = ["学校", "省份", "科类", "层次", "专业", "招生类型"]


def build_fill_batch_key(df: pd.DataFrame) -> pd.Series:
    cols = []
    for c in BATCH_FILL_KEYS:
        norm_col = c + "_norm"
        if norm_col in df.columns:
            cols.append(norm_col)
    if not cols:
        return pd.Series([""] * len(df), index=df.index)
    return df[cols].fillna("").astype(str).agg("||".join, axis=1)


def normalize(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in MATCH_KEYS:
        if col in df.columns:
            df[col + "_norm"] = (
                df[col].fillna("").astype(str).str.strip()
                .str.replace("\u3000", "").str.lower()
            )
    if "层次_norm" in df.columns:
        df["层次_norm"] = df["层次_norm"].replace({"专科": "专科(高职)"})
    return df


def check_duplicates(df: pd.DataFrame, name: str) -> pd.DataFrame:
    check_keys = ["学校", "省份", "科类", "层次", "批次", "招生类型", "专业"]
    exist_keys = [k for k in check_keys if k in df.columns]
    if len(exist_keys) < len(check_keys):
        st.warning(f"⚠ {name} 缺少部分校验字段，已跳过重复校验")
        return pd.DataFrame()

    dup_mask = df.duplicated(subset=exist_keys, keep=False)
    dup_df = df[dup_mask].copy()
    if dup_df.empty:
        st.success(f"✅ {name} 未发现重复数据")
        return dup_df

    dup_df[exist_keys] = dup_df[exist_keys].fillna("")
    dup_df["_重复组"] = dup_df.groupby(exist_keys, dropna=False).ngroup()
    group_count = dup_df["_重复组"].nunique()
    st.error(f"❌ {name} 存在重复数据：共 {len(dup_df)} 条，{group_count} 组")

    for gid, group in dup_df.groupby("_重复组"):
        first = group.iloc[0]
        title = " | ".join([f"{k}:{first.get(k, '')}" for k in exist_keys])
        with st.expander(f"🔁 重复组 {gid + 1}（{len(group)} 条）｜{title}"):
            st.dataframe(group.drop(columns=["_重复组"]), use_container_width=True, height=300)
    return dup_df


def build_key(df: pd.DataFrame) -> pd.Series:
    norm_cols = [c + "_norm" for c in MATCH_KEYS if c + "_norm" in df.columns]
    if not norm_cols:
        return pd.Series([""] * len(df), index=df.index)
    return df[norm_cols].fillna("").astype(str).agg("||".join, axis=1)


def clean_code_text(v):
    if pd.isna(v):
        return ""
    s = str(v).strip()
    return s[1:] if s.startswith("^") else s


def calc_first_subject(kl: str) -> str:
    if not isinstance(kl, str):
        return ""
    if "历史" in kl:
        return "历"
    if "物理" in kl:
        return "物"
    return ""


def parse_subject_requirement(require_text: str, kl: str):
    if require_text is None:
        return "", ""
    s = str(require_text).strip()
    if s == "" or s.lower() in {"nan", "none"}:
        return "", ""
    if "文科" in kl or "理科" in kl:
        return "", ""

    text = (s.replace(" ", "").replace("　", "").replace("，", "")
            .replace(",", "").replace("、", ""))

    def extract_all(t: str) -> str:
        res = []
        full_names = [("思想政治", "政"), ("政治", "政"), ("物理", "物"),
                      ("历史", "历"), ("化学", "化"), ("生物", "生"), ("地理", "地")]
        for k, v in full_names:
            if k in t and v not in res:
                res.append(v)
                t = t.replace(k, "")
        short_names = [("政", "政"), ("物", "物"), ("历", "历"),
                       ("化", "化"), ("生", "生"), ("地", "地")]
        for k, v in short_names:
            if k in t and v not in res:
                res.append(v)
        return "".join(res)

    if "不限" in text:
        return "不限科目专业组", ""

    must_keywords = ["必选", "均需", "全部", "全选", "均须", "3科必选"]
    multi_keywords = ["或", "/", "任选", "选一", "至少", "其中", "之一", "2选1", "3选1"]
    is_must = any(k in text for k in must_keywords)
    is_multi = any(k in text for k in multi_keywords)
    req_type = "多门选考" if is_multi else "单科、多科均需选考"

    second = extract_all(text)
    if "物理" in kl:
        second = second.replace("物", "")
    elif "历史" in kl:
        second = second.replace("历", "")
    return req_type, second


def merge_plan_score(plan_row: pd.Series, score_row: pd.Series) -> dict:
    raw_req = plan_row.get("专业选科要求(新高考专业省份)", "")
    if not isinstance(raw_req, str) or not raw_req.strip():
        select_req, second_req = "", ""
    else:
        select_req, second_req = parse_subject_requirement(raw_req, plan_row.get("科类", ""))

    enroll_count = score_row.get("招生人数", "")
    if pd.isna(enroll_count) or enroll_count == "":
        enroll_count = plan_row.get("招生人数", "")

    level = plan_row.get("层次", "")
    if level == "专科":
        level = "专科(高职)"

    return {
        "学校名称": plan_row.get("学校", ""),
        "省份": plan_row.get("省份", ""),
        "招生专业": plan_row.get("专业", ""),
        "专业方向（选填）": plan_row.get("专业方向", ""),
        "专业备注（选填）": plan_row.get("备注", ""),
        "一级层次": level,
        "招生科类": plan_row.get("科类", ""),
        "招生批次": plan_row.get("批次", ""),
        "招生类型（选填）": plan_row.get("招生类型", ""),
        "最高分": score_row.get("最高分", ""),
        "最低分": score_row.get("最低分", ""),
        "平均分": score_row.get("平均分", ""),
        "最低分位次（选填）": score_row.get("最低分位次", ""),
        "招生人数（选填）": enroll_count,
        "数据来源": "学校官网",
        "专业组代码": clean_code_text(plan_row.get("专业组代码", "")),
        "首选科目": calc_first_subject(plan_row.get("科类", "")),
        "选科要求": select_req,
        "次选科目": second_req,
        "专业代码": clean_code_text(plan_row.get("专业代码", "")),
        "招生代码": clean_code_text(plan_row.get("招生代码", "")),
        "最低分数区间低": "",
        "最低分数区间高": "",
        "最低分数区间位次低": "",
        "最低分数区间位次高": "",
        "录取人数（选填）": score_row.get("录取人数", ""),
        "学业桥Id": "",
    }


def diff_fields(df: pd.DataFrame, fields: list) -> set:
    diffs = set()
    for f in fields:
        if f in df.columns and df[f].nunique(dropna=False) > 1:
            diffs.add(f)
    return diffs


def clear_cache():
    st.session_state.chosen = {}
    st.session_state.expanded = {}


# ============ UI ============
st.subheader("📥 分数表导入模板")
template_cols = [
    "学校", "省份", "科类", "层次", "批次", "专业", "备注", "招生类型",
    "最高分", "最低分", "平均分", "最低分位次", "招生人数", "录取人数"
]
template_df = pd.DataFrame(columns=template_cols)
buf = BytesIO()
template_df.to_excel(buf, index=False)
buf.seek(0)
st.download_button("⬇ 下载【分数表】Excel模板", data=buf, file_name="分数表导入模板.xlsx", key="tpl_dl")

st.info("此功能需要上传计划表和分数表。请使用下方上传控件。")
plan_file = st.file_uploader("📘 上传【计划表】Excel", type=["xls", "xlsx"], key="plan_file_4")
score_file = st.file_uploader("📙 上传【分数表】Excel", type=["xls", "xlsx"], key="score_file_4")

if "chosen" not in st.session_state:
    st.session_state.chosen = {}
if "expanded" not in st.session_state:
    st.session_state.expanded = {}

if plan_file and score_file:
    try:
        raw_plan_df = pd.read_excel(plan_file)
        raw_score_df = pd.read_excel(score_file)
        plan_df = normalize(raw_plan_df)
        score_df = normalize(raw_score_df)

        plan_df["批次"] = plan_df["批次"].fillna("").astype(str).str.strip()
        score_df["批次"] = score_df["批次"].fillna("").astype(str).str.strip()

        plan_df["_fill_batch_key"] = build_fill_batch_key(plan_df)
        score_df["_fill_batch_key"] = build_fill_batch_key(score_df)

        plan_batch_map = (
            plan_df.groupby("_fill_batch_key")["批次"]
            .apply(lambda x: sorted(set(str(i).strip() for i in x if pd.notna(i) and str(i).strip())))
            .to_dict()
        )

        batch_conflict_rows = []
        for idx, row in score_df.iterrows():
            current_batch = str(row.get("批次", "")).strip()
            if current_batch:
                continue
            key = row["_fill_batch_key"]
            plan_batches = plan_batch_map.get(key, [])
            if len(plan_batches) == 0:
                continue
            if len(plan_batches) == 1:
                score_df.at[idx, "批次"] = plan_batches[0]
            else:
                batch_conflict_rows.append({
                    "学校": row.get("学校", ""),
                    "省份": row.get("省份", ""),
                    "科类": row.get("科类", ""),
                    "层次": row.get("层次", ""),
                    "专业": row.get("专业", ""),
                    "招生类型": row.get("招生类型", ""),
                    "计划表存在批次": "、".join(plan_batches)
                })

        score_df = normalize(score_df)
        score_df["批次"] = score_df["批次"].fillna("").astype(str).str.strip()

        if batch_conflict_rows:
            st.warning(f"⚠ 存在 {len(batch_conflict_rows)} 条无法自动补全批次的数据")
            st.dataframe(pd.DataFrame(batch_conflict_rows), use_container_width=True, height=400)
        else:
            st.success("✅ 分数表批次自动补全完成")

        output_score = BytesIO()
        export_score_df = score_df.copy()
        drop_cols = [c for c in export_score_df.columns if c.endswith("_norm") or c.startswith("_")]
        export_score_df = export_score_df.drop(columns=drop_cols, errors="ignore")
        export_score_df.to_excel(output_score, index=False)
        output_score.seek(0)

        st.write(score_df[["学校", "专业", "招生类型", "批次"]].head(30))
        st.download_button(
            "⬇ 下载【批次已自动补全】分数表",
            data=output_score,
            file_name="分数表_批次已补全.xlsx",
            key="score_filled_dl"
        )
        st.info("✅ 已自动使用补全后的批次继续进行正式匹配")

        st.subheader("🔍 源数据重复校验")
        check_duplicates(plan_df, "计划表")
        check_duplicates(score_df, "分数表")

        st.success(f"✅ 成功读取数据！计划表: {len(plan_df)} 行，分数表: {len(score_df)} 行")

        SUBJECT_COL = "专业选科要求(新高考专业省份)"
        if SUBJECT_COL in plan_df.columns:
            plan_df[SUBJECT_COL] = (
                plan_df[SUBJECT_COL].astype(str).str.strip()
                .str.replace(r"^\^", "", regex=True)
                .replace({"nan": "", "None": ""})
            )
        else:
            plan_df[SUBJECT_COL] = ""

        missing_in_plan = [k for k in MATCH_KEYS if k not in plan_df.columns]
        missing_in_score = [k for k in MATCH_KEYS if k not in score_df.columns]
        if missing_in_plan:
            st.error(f"❌ 计划表缺少字段：{missing_in_plan}")
            st.stop()
        if missing_in_score:
            st.error(f"❌ 分数表缺少字段：{missing_in_score}")
            st.stop()

        plan_df["_key"] = build_key(plan_df)
        score_df["_key"] = build_key(score_df)
        score_groups = score_df.groupby("_key")

        unique_rows, duplicate_rows, unmatched_rows = [], [], []
        plan_groups = plan_df.groupby("_key")

        for key, plan_group in plan_groups:
            if key not in score_groups.groups:
                for _, plan_row in plan_group.iterrows():
                    unmatched_rows.append(plan_row)
            else:
                score_group = score_groups.get_group(key)
                if len(plan_group) == 1 and len(score_group) == 1:
                    unique_rows.append(merge_plan_score(plan_group.iloc[0], score_group.iloc[0]))
                else:
                    duplicate_rows.append({"plans": plan_group, "scores": score_group})

        st.success(
            f"✅ 唯一匹配：{len(unique_rows)} 条 ｜ "
            f"⚠ 重复匹配：{len(duplicate_rows)} 条 ｜ "
            f"❌ 未匹配：{len(unmatched_rows)} 条"
        )

        st.header("⚠ 重复匹配人工确认区")
        total_dup = sum(len(item["plans"]) for item in duplicate_rows)
        confirmed = len(st.session_state.chosen)
        progress = 1.0 if total_dup == 0 else confirmed / total_dup
        st.progress(progress)
        st.caption(f"已确认 {confirmed} / {total_dup} 条计划（{int(progress * 100)}%）")

        for group_idx, item in enumerate(duplicate_rows):
            plan_group = item["plans"]
            candidates = item["scores"]
            first = plan_group.iloc[0]

            title_fields = ["学校", "省份", "科类", "批次", "专业", "备注", "招生类型"]
            title_parts = [str(first.get(f, "")) for f in title_fields
                           if pd.notna(first.get(f, "")) and str(first.get(f, "")).strip()]

            if len(plan_group) > 1 and len(candidates) == 1:
                tag = "⚠ 多计划→1分数"
            elif len(plan_group) == 1 and len(candidates) > 1:
                tag = "⚠ 1计划→多分数"
            else:
                tag = "⚠ 多对多"

            title = f"{group_idx + 1}. {tag} | " + " | ".join(title_parts)

            with st.expander(title, expanded=False):
                used_scores = {v for v in st.session_state.chosen.values() if v != "NO_SCORE"}

                for plan_idx, (_, plan_row) in enumerate(plan_group.iterrows()):
                    choice_key = f"{group_idx}_{plan_idx}"
                    st.markdown("---")

                    if choice_key in st.session_state.chosen:
                        chosen_val = st.session_state.chosen[choice_key]
                        if chosen_val == "NO_SCORE":
                            st.success("✅ 已确认：无对应分数")
                        else:
                            chosen_score = score_df.loc[chosen_val]
                            st.success(
                                f"✅ 已选择分数：\n最低分：{chosen_score.get('最低分', '')}\n"
                                f"平均分：{chosen_score.get('平均分', '')}\n"
                                f"备注：{chosen_score.get('备注', '')}\n"
                                f"招生类型：{chosen_score.get('招生类型', '')}"
                            )
                        if st.button("🔁 重新选择", key=f"reset_{choice_key}"):
                            del st.session_state.chosen[choice_key]
                            st.rerun()
                    else:
                        options = [(None, "请选择对应分数"), ("NO_SCORE", "🚫 无对应分数")]
                        diff_cols = diff_fields(candidates, DISPLAY_FIELDS)

                        for idx, r in candidates.iterrows():
                            info = []
                            for col in DISPLAY_FIELDS:
                                if col in r and pd.notna(r[col]):
                                    if col in diff_cols:
                                        info.append(f"🔴【{col}】{r[col]}")
                                    else:
                                        info.append(f"{col}:{r[col]}")
                            label = " | ".join(info)
                            if idx in used_scores:
                                label = "🚫 已被其它计划使用 ｜ " + label
                            options.append((idx, label))

                        selected = st.radio(
                            "请选择对应分数",
                            options=options,
                            format_func=lambda x: x[1],
                            index=0,
                            key=f"radio_{choice_key}"
                        )

                        if selected[0] is not None:
                            if st.button("✅ 确认本计划", key=f"confirm_{choice_key}"):
                                if selected[0] != "NO_SCORE" and selected[0] in used_scores:
                                    st.error("❌ 该分数已被其它计划使用")
                                else:
                                    st.session_state.chosen[choice_key] = selected[0]
                                    st.rerun()

        if st.button("🧹 手动清理缓存（重新开始匹配）", key="clear_4"):
            clear_cache()
            st.success("缓存已清理")
            st.rerun()

        total_need_confirm = sum(len(item["plans"]) for item in duplicate_rows)
        all_chosen = len(st.session_state.chosen) == total_need_confirm

        if st.button("📥 导出最终完整数据", disabled=not all_chosen, key="export_4"):
            final_rows = list(unique_rows)
            used_score_indices = set()

            for key, plan_group in plan_df.groupby("_key"):
                if key in score_groups.groups:
                    sg = score_groups.get_group(key)
                    if len(plan_group) == 1 and len(sg) == 1:
                        used_score_indices.add(sg.index[0])

            for group_idx, item in enumerate(duplicate_rows):
                plan_group = item["plans"]
                for plan_idx, (_, plan_row) in enumerate(plan_group.iterrows()):
                    choice_key = f"{group_idx}_{plan_idx}"
                    score_idx = st.session_state.chosen[choice_key]
                    if score_idx == "NO_SCORE":
                        score_row = pd.Series(dtype=object)
                    else:
                        used_score_indices.add(score_idx)
                        score_row = score_df.loc[score_idx]
                    final_rows.append(merge_plan_score(plan_row, score_row))

            final_df = pd.DataFrame(final_rows)

            unmatched_formatted = []
            for plan_row in unmatched_rows:
                unmatched_formatted.append(merge_plan_score(plan_row, pd.Series(dtype=object)))
            unmatched_df = pd.DataFrame(unmatched_formatted)

            unused_score_rows = []
            for _, score_row in score_df[~score_df.index.isin(used_score_indices)].iterrows():
                fake_plan = pd.Series({
                    "学校": score_row.get("学校", ""),
                    "省份": score_row.get("省份", ""),
                    "专业": score_row.get("专业", ""),
                    "专业方向": score_row.get("专业方向", ""),
                    "备注": score_row.get("备注", ""),
                    "层次": score_row.get("层次", ""),
                    "科类": score_row.get("科类", ""),
                    "批次": score_row.get("批次", ""),
                    "招生类型": score_row.get("招生类型", ""),
                    "招生人数": score_row.get("招生人数", ""),
                })
                unused_score_rows.append(merge_plan_score(fake_plan, score_row))
            unused_score_df = pd.DataFrame(unused_score_rows)

            output = BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                final_df.to_excel(writer, sheet_name="最终完整数据", index=False, startrow=2)
                unmatched_df.to_excel(writer, sheet_name="未匹配数据-计划", index=False)
                unused_score_df.to_excel(writer, sheet_name="未匹配数据-分数", index=False)

                ws = writer.book["最终完整数据"]
                ws.merge_cells("A1:AA1")
                ws["A1"] = "备注：请删除示例后再填写；具体规则请参考内部规范。"
                ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
                ws["A2"] = "招生年份"
                year_value = ""
                for col in ["招生年份", "年份", "年度"]:
                    if col in plan_df.columns:
                        values = plan_df[col].dropna().astype(str).str.strip()
                        if len(values) > 0:
                            year_value = values.iloc[0]
                            break
                ws["B2"] = year_value
                ws.row_dimensions[1].height = 120
                ws.row_dimensions[2].height = 22
                for col_idx, col_name in enumerate(final_df.columns, start=1):
                    if col_name in TEXT_COLUMNS:
                        col_letter = get_column_letter(col_idx)
                        for row in range(2, ws.max_row + 1):
                            ws[f"{col_letter}{row}"].number_format = "@"

            output.seek(0)
            st.download_button(
                "⬇ 下载 Excel",
                data=output,
                file_name=f"匹配结果_{uuid.uuid4().hex[:6]}.xlsx",
                key="final_dl_4"
            )
            clear_cache()

    except Exception as e:
        st.error(f"❌ 数据处理出错：{str(e)}")
        st.code(traceback.format_exc())
else:
    st.info("👆 **请上传计划表和分数表开始匹配**")