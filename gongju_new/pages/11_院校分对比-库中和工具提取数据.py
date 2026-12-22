import streamlit as st
import pandas as pd
import numpy as np
import io
from openpyxl import Workbook
from openpyxl.styles import Alignment


# ======================== 后台处理逻辑类 ========================
class ScoreDataComparator:
    def __init__(self, output_file, export_file):
        output_file.seek(0)
        self.df_output_raw = pd.read_excel(output_file, sheet_name='Sheet1', header=None, dtype=str)
        try:
            self.year_val = str(self.df_output_raw.iloc[1, 1]).strip()
        except:
            self.year_val = "未知年份"

        output_file.seek(0)
        self.df_output = pd.read_excel(output_file, sheet_name='Sheet1', skiprows=2, dtype=str)
        self.df_output.columns = [str(c).strip() for c in self.df_output.columns]

        self.df_export_raw = pd.read_excel(export_file, dtype=str)
        self.df_export_raw.columns = [str(c).strip() for c in self.df_export_raw.columns]

        self._preprocess_data()

    def _clean_str(self, val):
        """彻底清洗：去星号、去换行、去首尾空格。空值统一返回空字符串"" """
        if pd.isna(val) or val is None:
            return ""
        return str(val).replace('^', '').replace('\n', '').replace('\r', '').strip()

    def _preprocess_data(self):
        # 1. 模板数据清洗（严格转为字符串，确保 NaN 和空值一样）
        self.df_output['_match_学校'] = self.df_output['学校名称'].apply(self._clean_str)
        self.df_output['_match_科类'] = self.df_output['招生类别'].apply(self._clean_str)
        self.df_output['_match_批次'] = self.df_output['招生批次'].apply(self._clean_str)
        self.df_output['_match_省份'] = self.df_output['省份'].apply(self._clean_str)
        self.df_output['_match_专业组'] = self.df_output['专业组代码'].apply(self._clean_str)
        self.df_output['_match_类型'] = self.df_output['招生类型'].apply(self._clean_str)
        self.df_output['_match_最低分'] = pd.to_numeric(self.df_output['最低分'], errors='coerce')

        # 2. 导出数据清洗
        self.df_export = self.df_export_raw.copy()
        self.df_export['_match_学校'] = self.df_export['学校'].apply(self._clean_str)
        self.df_export['_match_科类'] = self.df_export['科类'].apply(self._clean_str)
        self.df_export['_match_批次'] = self.df_export['批次'].apply(self._clean_str)
        self.df_export['_match_省份'] = self.df_export['省份'].apply(self._clean_str)
        self.df_export['_match_专业组'] = self.df_export['专业组代码'].apply(self._clean_str)

        if '招生类型' not in self.df_export.columns:
            self.df_export['招生类型'] = ''
        self.df_export['_match_类型'] = self.df_export['招生类型'].apply(self._clean_str)
        self.df_export['_match_最低分'] = pd.to_numeric(self.df_export['最低分'], errors='coerce')

    def _clean_output_format(self, df):
        cols_to_drop = [c for c in df.columns if c.startswith('_match_')]
        return df.drop(columns=cols_to_drop).copy()

    @staticmethod
    def _find_mismatched_rows(df_out, df_exp, keys):
        """
        判定标准（三个桶互斥）：
        - 主键在导出表中【不存在】        → 需补充数据（不进需核对）
        - 主键存在，但 (主键+最低分) 找不到完全一致的 → 需核对数据
        - 其余                            → 一致

        旧逻辑的两个bug：
        1) 只按主键 inner merge 后逐对比分：导出表同主键多行且分数不同时
           会叉乘错配，明明存在完全一致的记录却被误报（已修复）；
        2) 若直接用"键+分找不到"判定而不先排除缺键行，需补充数据会
           混入需核对（本方法第一步已处理）。
        """
        key_with_score = keys + ['_match_最低分']

        # 第一步：只保留主键在导出表中真实存在的模板行（其余属于"需补充"）
        present_keys = df_exp[keys].drop_duplicates()
        out_with_key = df_out.merge(present_keys, on=keys, how='inner')

        # 第二步：在键存在的行里，找 (键+分数) 对不上的
        out_full = out_with_key[key_with_score].drop_duplicates()
        exp_full = df_exp[key_with_score].drop_duplicates()
        merged = out_full.merge(exp_full, on=key_with_score, how='left', indicator=True)
        mismatched = merged[merged['_merge'] == 'left_only'][key_with_score]

        # 只取模板中真正对不上的那些精确行（而不是该主键下的所有行）
        return out_with_key.merge(mismatched.drop_duplicates(), on=key_with_score, how='inner')

    def process_and_export(self):
        # ----------------- 需求2：需补充数据 -----------------
        keys_2 = ['_match_学校', '_match_省份', '_match_科类', '_match_批次', '_match_专业组']
        export_keys = self.df_export[keys_2].drop_duplicates()
        merged_2 = self.df_output.merge(export_keys, on=keys_2, how='left', indicator=True)
        missing_data = merged_2[merged_2['_merge'] == 'left_only'].copy()
        df_sheet1 = self._clean_output_format(missing_data).drop_duplicates()

        # ----------------- 需求3：需核对数据(不含招生类型) -----------------
        keys_3 = ['_match_学校', '_match_省份', '_match_科类', '_match_批次', '_match_专业组']
        mismatched_3 = self._find_mismatched_rows(self.df_output, self.df_export, keys_3)
        df_sheet2 = self._clean_output_format(mismatched_3).drop_duplicates()

        # ----------------- 需求4：需核对数据(含招生类型) -----------------
        keys_4 = ['_match_学校', '_match_省份', '_match_科类', '_match_批次', '_match_类型', '_match_专业组']
        mismatched_4 = self._find_mismatched_rows(self.df_output, self.df_export, keys_4)
        df_sheet3 = self._clean_output_format(mismatched_4).drop_duplicates()

        # ----------------- 合并导出 -----------------
        output = io.BytesIO()
        final_cols = [c for c in self.df_output.columns if not c.startswith('_match_')]
        wb = Workbook()

        ws1 = wb.active
        ws1.title = '需补充数据'
        for r_idx in range(2):
            ws1.append(list(self.df_output_raw.iloc[r_idx]))
        ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(final_cols))
        ws1.cell(row=1, column=1).alignment = Alignment(wrap_text=True, vertical='top')
        ws1.row_dimensions[1].height = 120
        ws1.append(final_cols)
        for row in df_sheet1[final_cols].itertuples(index=False):
            ws1.append(["" if pd.isna(x) else x for x in row])

        ws2 = wb.create_sheet(title='需核对数据-不含招生类型')
        ws2.append(final_cols)
        for row in df_sheet2[final_cols].itertuples(index=False):
            ws2.append(["" if pd.isna(x) else x for x in row])

        ws3 = wb.create_sheet(title='需核对数据-含招生类型')
        ws3.append(final_cols)
        for row in df_sheet3[final_cols].itertuples(index=False):
            ws3.append(["" if pd.isna(x) else x for x in row])

        wb.save(output)
        output.seek(0)
        return output


# ======================== Streamlit 前端界面 ========================
st.set_page_config(page_title="院校分对比", layout="centered")
st.title("📊 院校分对比")

col1, col2 = st.columns(2)
with col1:
    file_output = st.file_uploader("上传【输出数据】 (Sheet1)", type=['xlsx', 'xls'])
with col2:
    file_export = st.file_uploader("上传【院校分数据导出】", type=['xlsx', 'xls'])

if st.button("🚀 开始处理", type="primary", use_container_width=True):
    if file_output and file_export:
        try:
            with st.spinner("正在精准对比分数..."):
                comparator = ScoreDataComparator(file_output, file_export)
                excel_result = comparator.process_and_export()
            st.success("✅ 数据处理完成！")
            st.download_button(
                label="📥 下载对比结果 (Excel)",
                data=excel_result,
                file_name="对比结果_汇总.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        except Exception as e:
            st.error(f"❌ 处理出错: {e}")
    else:
        st.warning("⚠️ 请先上传两份文件！")