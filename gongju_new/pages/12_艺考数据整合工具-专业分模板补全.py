import streamlit as st
import pandas as pd
import numpy as np
import io
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment

# ======================== 读取本地动态批次配置 (作为兜底) ========================
BATCH_CONFIG_FILE = "batches.json"


def load_local_batch_rules():
    """读取本地批次配置文件，如果不存在则创建默认文件"""
    if not os.path.exists(BATCH_CONFIG_FILE):
        default_rules = [
            {"省份": "北京", "专业层次": "本科(普通)", "招生批次": "本科提前批B段"},
            {"省份": "天津", "专业层次": "本科(普通)", "招生批次": "本科批"},
            # ... 你可以自行维护这个文件 ...
        ]
        with open(BATCH_CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(default_rules, f, ensure_ascii=False, indent=4)
        return pd.DataFrame(default_rules)

    try:
        with open(BATCH_CONFIG_FILE, 'r', encoding='utf-8') as f:
            return pd.DataFrame(json.load(f))
    except Exception:
        return pd.DataFrame(columns=["省份", "专业层次", "招生批次"])


# ======================== 新高考省份配置（按招生年份区分） ========================
# 综合改革省份（任何年份都为"综合"，不分物理/历史）
COMPREHENSIVE_PROVINCES = ['上海', '浙江', '山东', '天津', '北京', '海南']

# 2023年及以前 已实行新高考（物理类/历史类）的省份
NEW_GAOKAO_2023 = ['湖南', '湖北', '河北', '辽宁', '重庆', '江苏', '福建', '广东']
# 2024年 新增省份
NEW_GAOKAO_2024_ADDED = ['吉林', '黑龙江', '安徽', '江西', '广西', '贵州', '甘肃']
# 2025年 新增省份
NEW_GAOKAO_2025_ADDED = ['山西', '河南', '陕西', '青海', '宁夏', '四川', '云南', '内蒙古']

DEFAULT_YEAR = 2025  # 模板缺失招生年份时，默认按最新（2025）规则处理


def get_new_gaokao_provinces(year):
    """根据招生年份返回当年已实行新高考（物理类/历史类）的省份集合"""
    try:
        year = int(float(str(year).strip()))
    except (TypeError, ValueError):
        year = DEFAULT_YEAR
    provinces = set(NEW_GAOKAO_2023)
    if year >= 2024:
        provinces |= set(NEW_GAOKAO_2024_ADDED)
    if year >= 2025:
        provinces |= set(NEW_GAOKAO_2025_ADDED)
    return provinces


# ======================== 选科要求转换配置 ========================
# 科目简称映射（顺序很重要：先匹配"思想政治"再匹配"政治"，避免重复命中）
SUBJECT_ABBR = [
    ('思想政治', '政'), ('政治', '政'),
    ('地理', '地'), ('生物', '生'), ('化学', '化'),
    ('历史', '历'), ('物理', '物'),
]
# "或"关系的标志词：出现其中之一 => 再选为多门选考（任选其一）
OR_MARKERS = ['或', '/', '／', '2选1', '3选1', '２选１', '３选１',
              '二选一', '三选一', '任选', '其中1门', '其中一门', '其中1科', '其中一科',
              '其中2门', '其中3门', '其中两门', '选考其中']


def convert_xk_requirement(raw):
    """
    转换【招生计划-专业选科要求(新高考专业省份)】字段。
    返回 (选科要求, 次选科目简称)：
    - 含"不限"            -> 选科要求 = 不限科目专业组, 次选科目 = 空
    - 再选一门/多门均须选考 -> 选科要求 = 单科、多科均需选考, 次选科目 = 化+生 之类
    - 再选出现 或 / 2选1 / 3选1 -> 选科要求 = 多门选考, 次选科目 = 化/生 之类
    （首选科目 物理->物、历史->历 不计入次选科目）
    """
    t = "" if pd.isna(raw) else str(raw).strip()
    if not t:
        return '', ''

    if '不限' in t:
        return '不限科目专业组', ''

    # 按"原文出现顺序"提取科目（简称），思想政治优先于政治、避免嵌套命中
    tmp = t
    hits = []  # (出现位置, 简称)
    for full, ab in SUBJECT_ABBR:
        pos = tmp.find(full)
        if pos >= 0:
            hits.append((pos, ab))
            tmp = tmp.replace(full, '■' * len(full))
    # 按出现位置排序并去重
    hits.sort(key=lambda x: x[0])
    seen = set()
    found = []
    for _, ab in hits:
        if ab not in seen:
            seen.add(ab)
            found.append(ab)

    # 首选科目（物/历）不计入次选科目
    for fc in ('物', '历'):
        if fc in found:
            found.remove(fc)
            break

    # 是否为"或"关系（多门选考）
    is_or = any(m in t for m in OR_MARKERS)

    if not found:
        # 只有首选科目要求（如"仅物理"），再选不限
        return '不限科目专业组', ''
    if is_or:
        return '多门选考', '/'.join(found)
    return '单科、多科均需选考', '+'.join(found)


# ======================== 核心业务逻辑类 ========================
class ArtDataIntegrator:
    def __init__(self, major_file, plan_file, score_file, batch_file=None, sheet_name=0):
        # 1. 读取基础数据（专业分模板）：第3行是真实表头，工作表可由用户选择
        major_file.seek(0)
        self.sheet_name = sheet_name
        self.df_major_raw = pd.read_excel(major_file, sheet_name=sheet_name, header=None, dtype=str)
        self.df_major = pd.read_excel(major_file, sheet_name=sheet_name, skiprows=2, dtype=str)
        self.df_major.columns = [str(c).strip() for c in self.df_major.columns]
        # 从模板第2行（如“招生年份 | 2026”）读取年份，用于新高考省份推导
        self.template_year = self._read_template_year()

        # 2. 读取招生计划
        plan_file.seek(0)
        self.df_plan = pd.read_excel(plan_file, dtype=str)
        self.df_plan.columns = [str(c).strip() for c in self.df_plan.columns]

        # 3. 读取院校分
        score_file.seek(0)
        self.df_score = pd.read_excel(score_file, dtype=str)
        self.df_score.columns = [str(c).strip() for c in self.df_score.columns]

        # 4. 加载批次规则（优先用上传的，其次用本地 JSON）
        if batch_file is not None:
            batch_file.seek(0)
            xls = pd.ExcelFile(batch_file)
            dfs = []
            for sheet in xls.sheet_names:
                df_temp = pd.read_excel(batch_file, sheet_name=sheet, dtype=str)
                dfs.append(df_temp)
            raw_batch_df = pd.concat(dfs, ignore_index=True)

            raw_batch_df.columns = [str(c).strip() for c in raw_batch_df.columns]
            if '招生批次' in raw_batch_df.columns:
                raw_batch_df.rename(columns={'招生批次': '批次'}, inplace=True)

            self.df_batch_rules = raw_batch_df[['省份', '专业层次', '批次']].copy()
            self.df_batch_rules.rename(columns={'批次': '招生批次'}, inplace=True)
        else:
            self.df_batch_rules = load_local_batch_rules()

        # 5. 清洗与处理数据
        self._clean_data()
        # 统计信息（供前端展示）
        self.match_cat_count = 0   # 专业类别被计划表覆盖的行数
        self.match_xk_count = 0    # 选科要求被计划表覆盖的行数

    def _read_template_year(self):
        """从模板前两行读取“招生年份”（如第2行 A列=招生年份、B列=2026）"""
        for r in range(min(2, len(self.df_major_raw))):
            row = self.df_major_raw.iloc[r].tolist()
            for c, v in enumerate(row):
                if pd.notna(v) and '招生年份' in str(v):
                    # 优先取同一行右边最近的单元格
                    for nxt in row[c + 1:]:
                        if pd.notna(nxt) and str(nxt).strip():
                            return str(nxt).strip()
                    # 否则取下一行同一列
                    if r + 1 < len(self.df_major_raw):
                        v2 = self.df_major_raw.iloc[r + 1, c]
                        if pd.notna(v2) and str(v2).strip():
                            return str(v2).strip()
        return ''

    def _clean_str(self, val):
        """通用字符串清洗：去星号、去空格、保留 0"""
        if pd.isna(val):
            return ""
        return str(val).replace('^', '').strip()

    @staticmethod
    def _resolve_col(df, candidates):
        """在表中按候选名称顺序查找列，找到返回真实列名，否则返回 None"""
        cols = {str(c).strip(): c for c in df.columns}
        for cand in candidates:
            if cand in cols:
                return cols[cand]
        return None

    def _determine_category(self, province, orig_category, year):
        """
        规则1：根据【省份 + 招生年份】推导招生类别（即科类）
        - 上海/浙江/山东/天津/北京/海南：任何年份都是"综合"
        - 当年已实行新高考的省份：物理/理 -> 物理类；历史/文 -> 历史类；文理综合 -> 不分科类
        - 其他省份（当年尚未新高考）：文理综合 -> 不分科类；文/理 -> 文科/理科
        """
        p = str(province).strip()
        orig = "" if pd.isna(orig_category) else str(orig_category).strip()

        # 综合改革省份：一直是综合
        if p in COMPREHENSIVE_PROVINCES:
            return '综合'

        if p in get_new_gaokao_provinces(year):
            # 新高考省份 -> 物理类 / 历史类
            if '物理' in orig:
                return '物理类'
            if '历史' in orig:
                return '历史类'
            if '文理' in orig:
                # 文理综合：招生类别本身不分文理
                return '不分科类'
            if '理' in orig and '文' not in orig:
                return '物理类'
            if '文' in orig:
                return '历史类'
            return '不分科类'

        # 传统高考省份（当年尚未实行新高考）-> 不出现"物理类/历史类"
        if '文理' in orig or '综合' in orig:
            return '不分科类'
        if '理' in orig and '文' not in orig:
            return '理科'
        if '文' in orig:
            return '文科'
        return '不分科类'

    def _clean_data(self):
        """全面清洗三张表，建立用于匹配的辅助列"""
        # 清洗批次规则表
        self.df_batch_rules['省份'] = self.df_batch_rules['省份'].fillna('').apply(self._clean_str)
        self.df_batch_rules['专业层次'] = self.df_batch_rules['专业层次'].fillna('').apply(self._clean_str)
        self.df_batch_rules['招生批次'] = self.df_batch_rules['招生批次'].fillna('').apply(self._clean_str)

        # --- 模板中可能不存在/需要补齐的列：首选科目、次选科目、选科要求 ---
        # 注意：不新增“招生年份”列，年份来自模板第2行，避免导出时多出一列
        for col in ['首选科目', '次选科目', '选科要求']:
            if col not in self.df_major.columns:
                self.df_major[col] = ""

        # --- 清理专业分模板 ---
        self.df_major['省份'] = self.df_major['省份'].apply(self._clean_str)
        self.df_major['专业层次'] = self.df_major['专业层次'].apply(self._clean_str)
        self.df_major['学校名称'] = self.df_major['学校名称'].apply(self._clean_str)
        self.df_major['专业类别'] = self.df_major['专业类别'].apply(self._clean_str)
        self.df_major['专业备注（选填）'] = self.df_major['专业备注（选填）'].fillna('').apply(self._clean_str)

        # 规则1+3：结合【招生年份】按省份推导招生类别（物理类/历史类/综合/不分科类/文科/理科）
        self.df_major['招生类别'] = self.df_major.apply(
            lambda row: self._determine_category(row['省份'], row['招生类别'], self.template_year),
            axis=1
        )

        # 首选科目：根据转换后的招生类别填充（物理类->物，历史类->历，其余保持模板原值）
        def _fill_first(row):
            if row['招生类别'] == '物理类':
                return '物'
            if row['招生类别'] == '历史类':
                return '历'
            return row['首选科目'] if not pd.isna(row['首选科目']) else ''
        self.df_major['首选科目'] = self.df_major.apply(_fill_first, axis=1)

        # --- 清理招生计划 ---
        self.df_plan['省份'] = self.df_plan['省份'].apply(self._clean_str)
        self.df_plan['学校'] = self.df_plan['学校'].apply(self._clean_str)
        self.df_plan['科类'] = self.df_plan['科类'].apply(self._clean_str)
        self.df_plan['批次'] = self.df_plan['批次'].apply(self._clean_str)
        self.df_plan['专业类别'] = self.df_plan['专业类别'].apply(self._clean_str)
        self.df_plan['备注'] = self.df_plan['备注'].fillna('').apply(self._clean_str)
        self.df_plan['专业组代码'] = self.df_plan['专业组代码'].apply(self._clean_str)
        self.df_plan['层次'] = self.df_plan['层次'].fillna('').apply(self._clean_str)

        # 计划表"专业名称"列（学校+层次+专业 匹配用）
        self.plan_major_col = self._resolve_col(self.df_plan, ['专业', '专业名称', '招生专业'])
        if self.plan_major_col is not None:
            self.df_plan[self.plan_major_col] = self.df_plan[self.plan_major_col].fillna('').apply(self._clean_str)

        # 计划表"专业选科要求(新高考专业省份)"列（兼容全角/半角括号及其他写法）
        self.plan_xk_col = self._resolve_col(
            self.df_plan,
            ['专业选科要求(新高考专业省份)', '专业选科要求（新高考专业省份）', '专业选科要求']
        )
        if self.plan_xk_col is None:
            self.plan_xk_col = next((c for c in self.df_plan.columns if '选科要求' in str(c)), None)
        if self.plan_xk_col is not None:
            self.df_plan[self.plan_xk_col] = self.df_plan[self.plan_xk_col].fillna('').apply(self._clean_str)

        # 模板"专业名称"列
        self.major_major_col = self._resolve_col(self.df_major, ['专业名称', '专业', '招生专业'])

        # --- 清理院校分 ---
        self.df_score['省份'] = self.df_score['省份'].apply(self._clean_str)
        self.df_score['学校'] = self.df_score['学校'].apply(self._clean_str)
        self.df_score['科类'] = self.df_score['科类'].apply(self._clean_str)
        self.df_score['批次'] = self.df_score['批次'].apply(self._clean_str)
        self.df_score['专业类别'] = self.df_score['专业类别'].apply(self._clean_str)
        self.df_score['专业组代码'] = self.df_score['专业组代码'].apply(self._clean_str)

    def _match_plan_row(self, sch, lvl, major_name, province):
        """
        规则2/3：按【学校 + 层次 + 专业】在招生计划中匹配；
        多条匹配时优先取同省份的记录，否则取第一条。
        匹配不到返回 None（保持模板原样）。
        """
        if self.plan_major_col is None or not major_name:
            return None
        cand = self.df_plan[
            (self.df_plan['学校'] == sch) &
            (self.df_plan['层次'] == lvl) &
            (self.df_plan[self.plan_major_col] == major_name)
        ]
        if cand.empty:
            return None
        same_p = cand[cand['省份'] == province]
        return (same_p if not same_p.empty else cand).iloc[0]

    def _apply_plan_category_and_xk(self):
        """
        前置处理：
        1) 能在招生计划匹配到（学校+层次+专业）-> 用计划表【专业类别】覆盖模板专业类别
           匹配不到 -> 保持模板原样
        2) 用匹配行的【专业选科要求(新高考专业省份)】转换并覆盖模板：
           - 选科要求：不限科目专业组 / 单科、多科均需选考 / 多门选考
           - 次选科目：再选科目简称（化、生、政、地...）
        """
        for idx, row in self.df_major.iterrows():
            sch = row['学校名称']
            lvl = row['专业层次']
            major_name = row[self.major_major_col] if self.major_major_col else ""
            province = row['省份']

            prow = self._match_plan_row(sch, lvl, major_name, province)
            if prow is None:
                continue

            # ---- 覆盖专业类别 ----
            if prow['专业类别']:
                self.df_major.at[idx, '专业类别'] = prow['专业类别']
                self.match_cat_count += 1

            # ---- 转换并覆盖选科要求 / 次选科目 ----
            if self.plan_xk_col is not None:
                raw_xk = prow[self.plan_xk_col]
                if raw_xk:
                    req, sub = convert_xk_requirement(raw_xk)
                    if req:
                        self.df_major.at[idx, '选科要求'] = req
                        self.match_xk_count += 1
                    self.df_major.at[idx, '次选科目'] = sub

    def process(self):
        """核心逻辑执行"""
        # 先做前置处理：覆盖专业类别 + 转换选科要求（这样后面的专业组匹配会用更新后的专业类别）
        self._apply_plan_category_and_xk()

        final_batches = []
        final_group_codes = []

        for idx, row in self.df_major.iterrows():
            p = row['省份']
            lvl = row['专业层次']
            sch = row['学校名称']
            cat = row['招生类别']
            note = row['专业备注（选填）']
            m_type = row['专业类别']
            batch = row['招生批次']

            # ---------------- 逻辑A：匹配批次 ----------------
            matched_batch = ""
            # 1. 优先去【招生计划】找 (按 省份 + 学校 + 层次 匹配)
            plan_match = self.df_plan[
                (self.df_plan['省份'] == p) &
                (self.df_plan['学校'] == sch) &
                (self.df_plan['层次'] == lvl)
                ]
            if not plan_match.empty:
                matched_batch = plan_match.iloc[0]['批次']

            # 2. 去【批次规则表】找 (按 省份 + 专业层次)
            if not matched_batch:
                batch_match = self.df_batch_rules[
                    (self.df_batch_rules['省份'] == p) &
                    (self.df_batch_rules['专业层次'] == lvl)
                    ]
                if not batch_match.empty:
                    matched_batch = batch_match.iloc[0]['招生批次']

            if not matched_batch:
                matched_batch = batch

            final_batches.append(matched_batch)

            # ---------------- 逻辑B：匹配专业组代码 ----------------
            matched_group = ""

            # 1. 去【招生计划】找 (按 学校+省份+科类+批次+专业类别)
            plan_group_match = self.df_plan[
                (self.df_plan['学校'] == sch) &
                (self.df_plan['省份'] == p) &
                (self.df_plan['科类'] == cat) &
                (self.df_plan['批次'] == matched_batch) &
                (self.df_plan['专业类别'] == m_type)
                ]
            if not plan_group_match.empty:
                matched_group = plan_group_match.iloc[0]['专业组代码']

            # 2. 备注 fuzzy 匹配兜底
            if not matched_group:
                plan_note_match = self.df_plan[
                    (self.df_plan['学校'] == sch) &
                    (self.df_plan['省份'] == p) &
                    (self.df_plan['科类'] == cat) &
                    (self.df_plan['批次'] == matched_batch) &
                    (self.df_plan['备注'].apply(lambda x: note in x if note else True))
                    ]
                if not plan_note_match.empty:
                    matched_group = plan_note_match.iloc[0]['专业组代码']

            # 3. 去【院校分】找 (按 学校+省份+科类+批次+专业类别)
            if not matched_group:
                score_group_match = self.df_score[
                    (self.df_score['学校'] == sch) &
                    (self.df_score['省份'] == p) &
                    (self.df_score['科类'] == cat) &
                    (self.df_score['批次'] == matched_batch) &
                    (self.df_score['专业类别'] == m_type)
                    ]
                if not score_group_match.empty:
                    matched_group = score_group_match.iloc[0]['专业组代码']

            matched_group = self._clean_str(matched_group)
            final_group_codes.append(matched_group)

        self.df_major['招生批次'] = final_batches
        self.df_major['专业组代码'] = final_group_codes
        return self.df_major

    def export_to_excel(self):
        """导出完美格式的 Excel"""
        output = io.BytesIO()
        wb = Workbook()
        ws = wb.active
        # 导出 sheet 名跟随用户所选（默认 Sheet2）
        ws.title = self.sheet_name if isinstance(self.sheet_name, str) and self.sheet_name.strip() else "Sheet2"

        for r_idx in range(2):
            row_data = self.df_major_raw.iloc[r_idx]
            ws.append(list(row_data))
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(self.df_major.columns))
        ws.cell(row=1, column=1).alignment = Alignment(wrap_text=True, vertical='top')
        ws.row_dimensions[1].height = 120

        ws.append(list(self.df_major.columns))

        for row in self.df_major.itertuples(index=False):
            clean_row = ["" if pd.isna(x) else x for x in row]
            ws.append(clean_row)

        wb.save(output)
        output.seek(0)
        return output


# ======================== Streamlit 前端界面 ========================
st.title("🎨 艺考数据整合工具 (专业分模板补全)")

st.markdown("""
请上传相关表格：
* 必填：**专业分导入模板**（基础数据）、**招生计划表**、**院校分表**
* 选填：**批次表**（如果上传，会覆盖本地配置）

处理规则说明：
1. **招生类别**：结合模板【招生年份】与省份自动推导——上海/浙江/山东/天津/北京/海南始终为`综合`；
   当年已实行新高考的省份推导为`物理类/历史类`（2023年及以前：湖南、湖北、河北、辽宁、重庆、江苏、福建、广东；
   2024年新增：吉林、黑龙江、安徽、江西、广西、贵州、甘肃；2025年新增：山西、河南、陕西、青海、宁夏、四川、云南、内蒙古）；
   文理综合等不分文理的类别按省份输出`不分科类`或`综合`；其他省份输出`文科/理科/不分科类`。
2. **专业类别**：按【学校+层次+专业】匹配招生计划，匹配到即覆盖，匹配不到保持原样。
3. **选科要求/首选科目/次选科目**：选科要求来源于招生计划【专业选科要求(新高考专业省份)】——
   含"不限"→`不限科目专业组`；再选一门或多门均须选考→`单科、多科均需选考`（次选科目如`化+生`）；
   再选含"或 / 2选1 / 3选1"→`多门选考`（次选科目如`化/生`）；首选科目根据招生类别填充（物理类→`物`，历史类→`历`）。
""")

col1, col2, col3 = st.columns(3)
with col1:
    file_major = st.file_uploader("上传【专业分导入模板】", type=['xlsx', 'xls'], key="major")
with col2:
    file_plan = st.file_uploader("上传【招生计划表】", type=['xlsx', 'xls'], key="plan")
with col3:
    file_score = st.file_uploader("上传【院校分表】", type=['xlsx', 'xls'], key="score")

# 专业分模板的工作表选择（默认优先 Sheet2）
major_sheet = None
if file_major is not None:
    try:
        file_major.seek(0)
        sheet_names = pd.ExcelFile(file_major).sheet_names
        default_idx = sheet_names.index('Sheet2') if 'Sheet2' in sheet_names else 0
        major_sheet = st.selectbox("📄 选择【专业分导入模板】的工作表（Sheet）", sheet_names,
                                   index=default_idx, key="major_sheet")
    except Exception as e:
        st.error(f"读取模板工作表列表失败：{e}")

file_batch = st.file_uploader("上传【批次表】(选填，批量修改批次规则用)", type=['xlsx', 'xls'], key="batch")

if st.button("🚀 开始处理", type="primary", use_container_width=True):
    if file_major and file_plan and file_score:
        try:
            with st.spinner("正在按规则进行多表匹配与推导..."):
                integrator = ArtDataIntegrator(file_major, file_plan, file_score,
                                               batch_file=file_batch,
                                               sheet_name=major_sheet if major_sheet is not None else 0)

                if integrator.major_major_col is None:
                    st.warning("⚠️ 模板中未找到【专业名称/专业】列，专业类别与选科要求将保持模板原样！")
                if integrator.plan_xk_col is None:
                    st.warning("⚠️ 招生计划中未找到【专业选科要求(新高考专业省份)】列，选科要求将保持模板原样！")

                df_result = integrator.process()
                excel_result = integrator.export_to_excel()

            st.success("✅ 数据处理完成！已自动推导招生类别、补全批次和专业组代码。")
            st.info(
                f"📊 本次处理：专业类别被计划表覆盖 **{integrator.match_cat_count}** 行；"
                f"选科要求被计划表覆盖 **{integrator.match_xk_count}** 行。"
            )

            # 预览处理结果
            with st.expander("👀 预览前 20 行处理结果", expanded=False):
                preview_cols = [c for c in ['省份', '学校名称', '专业层次', '专业名称', '专业类别',
                                            '招生类别', '首选科目', '次选科目', '选科要求',
                                            '招生批次', '专业组代码'] if c in df_result.columns]
                st.dataframe(df_result[preview_cols].head(20), use_container_width=True)

            st.download_button(
                label="📥 下载更新后的专业分模板 (Excel)",
                data=excel_result,
                file_name="艺考-专业分批量导入模板_已补全.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        except Exception as e:
            st.error(f"❌ 处理出错: {e}")
            st.exception(e)
    else:
        st.warning("⚠️ 请确保前三个必需文件（模板、计划、院校分）都已上传！")
