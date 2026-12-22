# common.py
import os
import re
import logging
import traceback
import tempfile
import zipfile
from io import BytesIO, StringIO
from datetime import datetime, timedelta
from typing import Iterable, Any
from urllib.parse import urljoin

import requests
import pandas as pd
import numpy as np
from bs4 import BeautifulSoup
from PIL import Image, ImageOps

import streamlit as st

# ------------------------ Config ------------------------
DEFAULT_TIMEOUT = 15
REQUEST_HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
VERIFY_SSL = False
MAX_LOG_LINES = 200

# ------------------------ Logging ------------------------
logger = logging.getLogger("综合处理工具箱")
logger.setLevel(logging.INFO)
if not logger.handlers:
    ch = logging.StreamHandler()
    ch.setFormatter(logging.Formatter("%(asctime)s - %(levelname)s - %(message)s"))
    logger.addHandler(ch)


def setup_page():
    """每个页面开头调用。页面配置已由 Home.py 统一设置，这里不再重复设置。"""
    pass


def show_sidebar_logs():
    """在侧边栏展示运行日志。"""
    if "recent_logs" not in st.session_state:
        st.session_state.recent_logs = []
    with st.sidebar.expander("运行日志（最新）", expanded=True):
        for line in st.session_state.recent_logs[-200:]:
            st.text(line)


def log(msg, level="info"):
    entry = f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} - {level.upper()} - {msg}"
    if "recent_logs" not in st.session_state:
        st.session_state.recent_logs = []
    st.session_state.recent_logs.append(entry)
    if len(st.session_state.recent_logs) > MAX_LOG_LINES:
        st.session_state.recent_logs = st.session_state.recent_logs[-MAX_LOG_LINES:]
    if level == "info":
        logger.info(msg)
    elif level == "warning":
        logger.warning(msg)
    elif level == "error":
        logger.error(msg)
    else:
        logger.debug(msg)


# ------------------------ 通用 helpers ------------------------
def progress_iter(it: Iterable[Any], text="处理中...", progress_key=None):
    items = list(it)
    total = len(items)
    if progress_key is None:
        progress_key = "main_progress"
    progress_bar = st.session_state.get(progress_key)
    if progress_bar is None:
        progress_bar = st.progress(0, text=text)
        st.session_state[progress_key] = progress_bar
    try:
        for idx, item in enumerate(items):
            yield item
            percent = int((idx + 1) / total * 100) if total > 0 else 100
            try:
                progress_bar.progress(percent, text=text)
            except Exception:
                pass
        try:
            progress_bar.progress(100, text=text + " ✅ 完成")
        except Exception:
            pass
    finally:
        if progress_key in st.session_state:
            del st.session_state[progress_key]


def safe_requests_get(session: requests.Session, url: str, **kwargs):
    resp = session.get(
        url,
        timeout=kwargs.get("timeout", DEFAULT_TIMEOUT),
        headers=REQUEST_HEADERS,
        verify=VERIFY_SSL
    )
    resp.raise_for_status()
    return resp


def ensure_dir(path):
    os.makedirs(path, exist_ok=True)
    return path


def create_zip_download(files, zip_name="downloaded_images.zip"):
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        for file_path in files:
            if os.path.exists(file_path):
                zip_file.write(file_path, os.path.basename(file_path))
    zip_buffer.seek(0)
    return zip_buffer


def fix_mojibake(text):
    if not isinstance(text, str):
        return text
    fixes = {
        'ÃƒÂ©': 'é', 'ÃƒÂ¨': 'è', 'ÃƒÂª': 'ê', 'ÃƒÂ§': 'ç',
        'ÃƒÂ¹': 'ù', 'ÃƒÂ»': 'û', 'ÃƒÂ®': 'î', 'ÃƒÂ¯': 'ï',
        'ÃƒÂ´': 'ô', 'ÃƒÂ¶': 'ö', 'ÃƒÂ¼': 'ü', 'ÃƒÂ¤': 'ä',
        'ÃƒÂ¥': 'å', 'ÃƒÂ¦': 'æ', 'ÃƒÂ¸': 'ø', 'ÃƒÂ¿': 'ÿ',
        'Ã©': 'é', 'Ã¨': 'è', 'Ãª': 'ê', 'Ã§': 'ç',
        'Ã¹': 'ù', 'Ã»': 'û', 'Ã®': 'î', 'Ã¯': 'ï',
        'Ã´': 'ô', 'Ã¶': 'ö', 'Ã¼': 'ü', 'Ã¤': 'ä',
        'Ã¥': 'å', 'Ã¦': 'æ', 'Ã¸': 'ø', 'Ã¿': 'ÿ',
        'â€¢': '·', 'â€"': '—', 'â€¦': '…', 'â€˜': "'",
        'â€™': "'", 'â€œ': '"', 'â€': '"', 'â€”': '—',
        'Â': '', 'Â ': ' ', 'Â ': ' ',
        'å': '•', 'æ': '•', 'è': '·', 'é': '·',
        '¡¯': "'", '¡±': '"', '¡°': '"',
        'ï¼ˆ': '（', 'ï¼‰': '）', 'ï¼š': '：',
        'ï¼Œ': '，', 'ï¼': '！', 'ï¼Ÿ': '？',
        'ï¼›': '；', 'ï¼€': '￥'
    }
    for wrong, right in fixes.items():
        text = text.replace(wrong, right)
    return text


def clean_dataframe_encoding(df):
    df_clean = df.copy()
    for col in df_clean.columns:
        if df_clean[col].dtype == 'object':
            df_clean[col] = df_clean[col].apply(
                lambda x: fix_mojibake(x) if isinstance(x, str) else x
            )
    return df_clean


# ------------------------ 图片下载 ------------------------
def download_images_from_urls(url_list, output_dir=None):
    if output_dir is None:
        try:
            desktop_path = os.path.join(os.path.expanduser("~"), "Desktop", "downloaded_images")
            ensure_dir(desktop_path)
            test_file = os.path.join(desktop_path, "test_write.txt")
            with open(test_file, 'w') as f:
                f.write("test")
            os.remove(test_file)
            output_dir = desktop_path
        except (PermissionError, OSError):
            output_dir = os.path.join(tempfile.gettempdir(), "downloaded_images")
            ensure_dir(output_dir)

    log(f"📁 图片下载目录: {output_dir}")

    session = requests.Session()
    session.headers.update(REQUEST_HEADERS)
    downloaded_files = []
    errors = []

    enumerated = list(enumerate(url_list, start=1))
    for idx, url in progress_iter(enumerated, text="下载网页图片中"):
        try:
            _, page_url = (idx, url)
            log(f"正在访问: {page_url}")
            resp = safe_requests_get(session, page_url)
            soup = BeautifulSoup(resp.content, "html.parser")
            title_tag = soup.find("title")
            title = title_tag.string.strip() if title_tag and title_tag.string else f"网页{idx}"
            safe_title = "".join([c if c not in r'\/:*?"<>|' else "_" for c in title])

            imgs = soup.find_all("img")
            log(f"📄 {page_url} - 找到 {len(imgs)} 张图片")

            if not imgs:
                log(f"{page_url} - 未找到 img 标签", level="info")
                continue

            for i, img_tag in enumerate(imgs, start=1):
                src = img_tag.get("src") or img_tag.get("data-src") or img_tag.get("data-original")
                if not src:
                    continue

                full_url = urljoin(page_url, src.strip())
                log(f"正在下载图片: {full_url}")

                try:
                    resp_img = safe_requests_get(session, full_url)
                    ext = os.path.splitext(full_url.split('?')[0])[1]
                    if not ext or len(ext) > 6:
                        content_type = resp_img.headers.get('content-type', '')
                        if 'jpeg' in content_type or 'jpg' in content_type:
                            ext = ".jpg"
                        elif 'png' in content_type:
                            ext = ".png"
                        elif 'gif' in content_type:
                            ext = ".gif"
                        else:
                            ext = ".jpg"

                    fname = f"{safe_title}_{i:02d}{ext}"
                    fpath = os.path.join(output_dir, fname)

                    counter = 1
                    original_fpath = fpath
                    while os.path.exists(fpath):
                        name_only = os.path.splitext(original_fpath)[0]
                        fpath = f"{name_only}_{counter}{ext}"
                        counter += 1

                    with open(fpath, "wb") as f:
                        f.write(resp_img.content)

                    downloaded_files.append(fpath)
                    log(f"✅ 下载成功: {os.path.basename(fpath)} - 大小: {len(resp_img.content)} bytes")

                except Exception as e:
                    error_msg = f"图片下载失败: {full_url} -> {repr(e)}"
                    errors.append(error_msg)
                    log(error_msg, level="warning")
                    continue

        except Exception as e:
            error_msg = f"页面请求失败: {url} -> {repr(e)}"
            log(error_msg, level="warning")
            errors.append(error_msg)
            continue

    log(f"🎉 下载完成! 总共下载 {len(downloaded_files)} 张图片到 {output_dir}")
    return output_dir, downloaded_files, errors


def crop_images_only(folder_path, x_center, y_center, crop_width, crop_height):
    output_folder = os.path.join(os.path.expanduser("~"), "Desktop", "crop_results")
    ensure_dir(output_folder)
    img_exts = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff")
    filenames = [f for f in os.listdir(folder_path) if f.lower().endswith(img_exts)]
    for filename in progress_iter(filenames, text="裁剪图片中"):
        try:
            image_path = os.path.join(folder_path, filename)
            img = Image.open(image_path).convert("RGB")
            width, height = img.size
            left = max(0, int(x_center - crop_width // 2))
            right = min(width, int(x_center + crop_width // 2))
            top = max(0, int(y_center - crop_height // 2))
            bottom = min(height, int(y_center + crop_height // 2))
            crop_img = img.crop((left, top, right, bottom))
            crop_img = crop_img.resize((crop_img.width * 2, crop_img.height * 2), Image.LANCZOS)
            bw = ImageOps.grayscale(crop_img)
            save_path = os.path.join(output_folder, f"crop_{filename}")
            bw.save(save_path)
            log(f"裁剪并保存: {save_path}")
        except Exception as e:
            log(f"裁剪失败: {filename} -> {e}", level="warning")
            continue
    return output_folder


# ------------------------ 选科与日期处理 ------------------------
def convert_selection_requirements(df):
    subject_mapping = {'物理': '物', '化学': '化', '生物': '生', '历史': '历', '地理': '地', '政治': '政',
                       '思想政治': '政'}
    df_new = df.copy()
    df_new['首选科目'] = ''
    df_new['选科要求类型'] = ''
    df_new['次选'] = ''

    for idx, row in progress_iter(list(df.iterrows()), text="选科转换中"):
        try:
            i, r = row
            text = str(r.get('选科要求', '')).strip()
            cat = str(r.get('招生科类', '')).strip()
            subjects = [subject_mapping.get(s, s) for s in
                        re.findall(r'物理|化学|生物|历史|地理|政治|思想政治', text)]
            first = ''
            for s_full, s_short in subject_mapping.items():
                if f'首选{s_full}' in text:
                    first = s_short
            if not first:
                if '物理' in cat:
                    first = '物'
                elif '历史' in cat:
                    first = '历'
            remaining = [s for s in subjects if s != first]
            second = ''.join(remaining)
            if '不限' in text:
                req_type = '不限科目专业组'
            elif len(remaining) >= 1:
                req_type = '多门选考'
            else:
                req_type = '单科、多科均需选考'
            df_new.at[i, '首选科目'] = first
            df_new.at[i, '次选'] = second
            df_new.at[i, '选科要求类型'] = req_type
        except Exception as e:
            log(f"选科行处理失败: idx={i} -> {e}", level="warning")
            continue
    return df_new


def safe_parse_datetime(datetime_str, year):
    if pd.isna(datetime_str):
        return None
    datetime_str = str(datetime_str).strip()
    if not re.search(r'(^|\D)\d{4}(\D|$)', datetime_str):
        datetime_str = f"{year}年{datetime_str}"
    patterns = [(r'(\d{4})年(\d{1,2})月(\d{1,2})日(\d{1,2}):(\d{1,2})', '%Y年%m月%d日%H:%M'),
                (r'(\d{4})年(\d{1,2})月(\d{1,2})日', '%Y年%m月%d日'),
                (r'(\d{4})-(\d{1,2})-(\d{1,2})', '%Y-%m-%d'),
                (r'(\d{4})/(\d{1,2})/(\d{1,2})', '%Y/%m/%d')]
    for pattern, fmt in patterns:
        try:
            return datetime.strptime(datetime_str, fmt)
        except Exception:
            continue
    return None


def process_date_range(date_str, year):
    try:
        if not isinstance(date_str, str) or not date_str.strip():
            return date_str, "", ""

        raw = date_str
        text = date_str.strip()

        text = text.replace("—", "-").replace("–", "-").replace("至", "-")
        text = text.replace("开始", "").replace("止", "")
        text = text.replace("，", "").replace(",", "")
        text = text.replace("：", ":").replace("时", ":00")
        text = re.sub(r"\s+", "", text)

        m_same = re.fullmatch(r"(\d{1,2})月(\d{1,2})-(\d{1,2})日", text)
        if m_same:
            m, d1, d2 = m_same.groups()
            start_dt = datetime(year, int(m), int(d1), 0, 0)
            end_dt = datetime(year, int(m), int(d2), 23, 59)
            return raw, start_dt.strftime("%Y:%m:%d %H:%M:%S"), end_dt.strftime("%Y:%m:%d %H:%M:%S")

        m_single = re.fullmatch(r"(\d{1,2})月(\d{1,2})日", text)
        if m_single:
            m, d = m_single.groups()
            start_dt = datetime(year, int(m), int(d), 0, 0)
            end_dt = datetime(year, int(m), int(d), 23, 59)
            return raw, start_dt.strftime("%Y:%m:%d %H:%M:%S"), end_dt.strftime("%Y:%m:%d %H:%M:%S")

        date_matches = re.findall(r"(\d{1,2})月(\d{1,2})日", text)
        time_matches = re.findall(r"\d{1,2}:\d{2}", text)

        same_day_time = re.fullmatch(r"(\d{1,2})月(\d{1,2})日(\d{1,2}:\d{2})-(\d{1,2}:\d{2})", text)
        if same_day_time:
            m, d, t1, t2 = same_day_time.groups()
            start_dt = datetime.strptime(f"{year}-{m}-{d} {t1}", "%Y-%m-%d %H:%M")
            end_dt = datetime.strptime(f"{year}-{m}-{d} {t2}", "%Y-%m-%d %H:%M")
            if end_dt < start_dt:
                end_dt += timedelta(days=1)
            return raw, start_dt.strftime("%Y:%m:%d %H:%M:%S"), end_dt.strftime("%Y:%m:%d %H:%M:%S")

        if len(date_matches) == 2 and len(time_matches) >= 2:
            (m1, d1), (m2, d2) = date_matches[:2]
            t1, t2 = time_matches[:2]
            start_dt = datetime.strptime(f"{year}-{m1}-{d1} {t1}", "%Y-%m-%d %H:%M")
            end_dt = datetime.strptime(f"{year}-{m2}-{d2} {t2}", "%Y-%m-%d %H:%M")
            return raw, start_dt.strftime("%Y:%m:%d %H:%M:%S"), end_dt.strftime("%Y:%m:%d %H:%M:%S")

        if len(date_matches) == 2 and len(time_matches) == 0:
            (m1, d1), (m2, d2) = date_matches[:2]
            start_dt = datetime(year, int(m1), int(d1), 0, 0)
            end_dt = datetime(year, int(m2), int(d2), 23, 59)
            return raw, start_dt.strftime("%Y:%m:%d %H:%M:%S"), end_dt.strftime("%Y:%m:%d %H:%M:%S")

        return raw, "格式错误", "格式错误"

    except Exception:
        return date_str, "格式错误", "格式错误"


# ------------------------ Tab1: 网页表格抓取工具 ------------------------
def make_columns_unique(df):
    cols = list(df.columns)
    new_cols = []
    counter = {}
    for col in cols:
        col = str(col).strip()
        if col == "" or col.lower().startswith("unnamed"):
            col = "空列"
        if col not in counter:
            counter[col] = 0
            new_cols.append(col)
        else:
            counter[col] += 1
            new_cols.append(f"{col}_{counter[col]}")
    df.columns = new_cols
    return df


def clean_columns(df):
    df = df.copy()
    df = df.dropna(axis=1, how="all")
    drop_cols = []
    for col in df.columns:
        if "Unnamed" in str(col):
            if df[col].isna().mean() > 0.9:
                drop_cols.append(col)
    df = df.drop(columns=drop_cols, errors="ignore")
    return df


def flatten_columns(df):
    if isinstance(df.columns, pd.MultiIndex):
        df.columns = [
            "_".join([str(c) for c in col if str(c) != "nan"]).strip()
            for col in df.columns.values
        ]
    else:
        df.columns = [str(c).strip() for c in df.columns]
    return df


def parse_tables_pandas(html):
    tables = []
    for header in [[0], [0, 1], [0, 1, 2]]:
        try:
            t = pd.read_html(StringIO(html), header=header)
            for df in t:
                df = flatten_columns(df)
                df = clean_columns(df)
                df = make_columns_unique(df)
                tables.append(df)
        except Exception:
            continue
    return tables


def parse_tables_dom(html):
    soup = BeautifulSoup(html, "html.parser")
    tables = []
    for table in soup.find_all("table"):
        rows = []
        for tr in table.find_all("tr"):
            cols = [td.get_text(strip=True) for td in tr.find_all(["td", "th"])]
            if cols:
                rows.append(cols)
        if len(rows) >= 2:
            df = pd.DataFrame(rows)
            df = make_columns_unique(df)
            tables.append(df)
    return tables


def table_hash(df):
    try:
        df2 = df.copy().fillna("")
        df2 = df2.sort_index(axis=1)
        return hash(pd.util.hash_pandas_object(df2, index=True).sum())
    except Exception:
        return hash(str(df.values))


def deduplicate_tables(tables):
    seen = set()
    result = []
    for df in tables:
        h = table_hash(df)
        if h not in seen:
            seen.add(h)
            result.append(df)
    return result


def score_table(df):
    cols = list(df.columns)
    score = 0
    score -= sum(str(c).startswith("Unnamed") for c in cols) * 5
    score -= sum(str(c).isdigit() for c in cols) * 3
    score -= max(0, 3 - len(cols)) * 2
    score += sum(any(k in str(c) for k in ["专业", "分", "位", "批次"]) for c in cols) * 3
    score += df.notna().sum().sum() * 0.001
    return score


def pick_best_table(tables):
    if not tables:
        return []
    scored = [(score_table(df), df) for df in tables]
    scored.sort(reverse=True, key=lambda x: x[0])
    best_score, best_df = scored[0]
    log(f"表评分: {[round(s, 2) for s, _ in scored]}")
    if best_score < 0:
        return []
    return [best_df]


def reorder_columns(df):
    priority = ["学校名称", "专业名称", "省份", "批次", "科类", "最低分", "位次"]
    cols = list(df.columns)
    ordered = [c for c in priority if c in cols]
    rest = [c for c in cols if c not in ordered]
    return df[ordered + rest]


def smart_fill(df, manual_cols=None):
    df = df.copy()
    if not manual_cols:
        return df, []
    valid_cols = [c for c in manual_cols if c in df.columns]
    log(f"填充列: {valid_cols}")
    for col in valid_cols:
        df[col] = df[col].replace("", None)
        df[col] = df[col].ffill()
    return df, valid_cols


def smart_fetch(url):
    log(f"抓取: {url}")
    tables = []
    try:
        r = requests.get(url, timeout=15)
        r.encoding = r.apparent_encoding
        html = r.text
    except Exception as e:
        log(f"请求失败: {e}", "error")
        return []

    tables += parse_tables_pandas(html)
    tables += parse_tables_dom(html)
    log(f"原始表数: {len(tables)}")

    tables = deduplicate_tables(tables)
    log(f"去重后: {len(tables)}")

    tables = pick_best_table(tables)
    log(f"保留表数: {len(tables)}")
    return tables


def clean_sheet_name(url, idx):
    name = re.sub(r"https?://", "", url)
    name = name.split("/")[0]
    name = re.sub(r"[\\/*?:\[\]]", "", name)
    return f"{idx}_{name}"[:31]


def scrape_table(url_list, fill_cols=None, progress_callback=None):
    output = BytesIO()
    total = len(url_list)

    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        for i, url in enumerate(url_list):
            try:
                tables = smart_fetch(url)
                if not tables:
                    log(f"{url} 未抓到有效表", "warning")
                    continue

                df = pd.concat(tables, ignore_index=True, sort=False)
                df = clean_columns(df)
                df = make_columns_unique(df)
                df, used_cols = smart_fill(df, fill_cols)
                df = reorder_columns(df)

                sheet_name = clean_sheet_name(url, i + 1)
                df.to_excel(writer, index=False, sheet_name=sheet_name)
                log(f"写入 {sheet_name} 行数: {len(df)}")

            except Exception as e:
                log(f"{url} 失败: {e}", "error")

            if progress_callback:
                progress_callback(i + 1, total)

    output.seek(0)
    return output


# ------------------------ Tab5 / Tab7 共享 ------------------------
LEVEL_MAP = {
    # 数字层次码
    "1": "本科(普通)",
    "2": "专科(高职)",
    "3": "本科(职业)",
    # 兼容源数据直接写中文层次的情况
    "本科": "本科(普通)",
    "本科(普通)": "本科(普通)",
    "本科（普通）": "本科(普通)",
    "本科(职业)": "本科(职业)",
    "本科（职业）": "本科(职业)",
    "专科": "专科(高职)",
    "专科(高职)": "专科(高职)",
    "专科（高职）": "专科(高职)",
}

GROUP_JOIN_PROVINCE = {
    "湖南", "福建", "广东", "北京", "黑龙江", "安徽", "江西", "广西",
    "甘肃", "山西", "河南", "陕西", "宁夏", "四川", "云南", "内蒙古"
}

ONLY_CODE_PROVINCE = {"湖北", "江苏", "上海", "天津", "海南"}

FINAL_COLUMNS = [
    "学校名称", "省份", "招生专业", "专业方向（选填）", "专业备注（选填）",
    "一级层次", "招生科类", "招生批次", "招生类型（选填）",
    "最高分", "最低分", "平均分",
    "最低分位次（选填）", "招生人数（选填）", "数据来源",
    "专业组代码", "首选科目", "选科要求", "次选科目",
    "专业代码", "招生代码",
    "最低分数区间低", "最低分数区间高",
    "最低分数区间位次低", "最低分数区间位次高",
    "录取人数（选填）", "学业桥Id"
]

PLAN_COLUMNS = [
    "学校名称", "省份", "招生专业", "专业方向", "专业备注",
    "一级层次", "招生科类", "招生批次", "招生类型",
    "招生代码", "招生人数", "专业学制", "学费",
    "数据来源", "专业组代码", "首选科目", "选科要求", "次选科目",
    "专业代码", "学费单位", "批次备注", "学业桥Id",
    "学制校验备注", "学费校验备注"
]


def read_file(file):
    name = file.name.lower()
    try:
        if name.endswith(".csv"):
            return pd.read_csv(file, dtype=str, encoding="utf-8", keep_default_na=False)
        elif name.endswith(".xlsx"):
            return pd.read_excel(file, dtype=str, engine="openpyxl", keep_default_na=False)
        elif name.endswith(".xls"):
            return pd.read_excel(file, dtype=str, engine="xlrd", keep_default_na=False)
    except Exception:
        raise ValueError(f"读取失败: {file.name}")


def to_float(x):
    if pd.isna(x):
        return None
    s = str(x).strip()
    if s == "" or s == "0":
        return None
    try:
        return float(s)
    except Exception:
        return None


def clean_code(x):
    if pd.isna(x):
        return ""
    x = str(x).strip()
    if x.endswith(".0"):
        x = x[:-2]
    return x


def score_valid(row):
    max_s = to_float(row["最高分"])
    min_s = to_float(row["最低分"])
    avg_s = to_float(row["平均分"])
    if min_s is None or min_s == 0:
        return False
    if max_s is not None and max_s < min_s:
        return False
    if avg_s is not None:
        if avg_s < min_s:
            return False
        if max_s is not None and avg_s > max_s:
            return False
    return True


def build_group_code(row):
    prov = str(row["省份"]).strip()
    code = clean_code(row["招生代码"])
    gid = clean_code(row["专业组编号"])
    if not gid or not code:
        return ""
    if prov == "吉林":
        return f"{code}{gid}"
    if prov in GROUP_JOIN_PROVINCE:
        return f"{code}（{gid}）"
    if prov in ONLY_CODE_PROVINCE:
        return code
    return ""


# ------------------------ Tab6: 院校分提取 ------------------------
def process_admission_data(df_source):
    log("开始处理院校分数据...")
    df_source = df_source.replace({'^': '', '~': ''}, regex=True)

    numeric_columns = ['最高分', '最低分', '最低分位次', '录取人数', '招生人数']
    for col in numeric_columns:
        if col in df_source.columns:
            df_source[col] = pd.to_numeric(df_source[col], errors='coerce')

    def determine_preferred_subject(row):
        col_type = str(row.get('科类', ''))
        if '历史类' in col_type:
            return '历史'
        elif '物理类' in col_type:
            return '物理'
        return ''

    df_source['首选科目'] = df_source.apply(determine_preferred_subject, axis=1)

    def determine_admission_category(row):
        col_type = str(row.get('科类', ''))
        if '历史类' in col_type:
            return '历史类'
        elif '物理类' in col_type:
            return '物理类'
        elif '文科' in col_type:
            return '文科'
        elif '理科' in col_type:
            return '理科'
        elif '综合' in col_type:
            return '综合'
        return col_type

    df_source['招生类别'] = df_source.apply(determine_admission_category, axis=1)

    if '层次' in df_source.columns:
        df_source['层次'] = df_source['层次'].fillna('本科(普通)')
    else:
        df_source['层次'] = '本科(普通)'

    if '招生类型' in df_source.columns:
        df_source['招生类型'] = df_source['招生类型'].fillna('')
    else:
        df_source['招生类型'] = ''

    if '专业组代码' in df_source.columns:
        df_source['专业组代码'] = (
            df_source['专业组代码'].astype(str).str.replace(r'^\^', '', regex=True).str.strip()
        )
    else:
        df_source['专业组代码'] = ''

    df_source['省份'] = df_source['省份'].fillna('')
    df_source['批次'] = df_source['批次'].fillna('')
    df_source['学校'] = df_source['学校'].fillna('')

    log("数据预处理完成，开始分组...")

    grouping_columns = ['学校', '省份', '招生类别', '批次', '层次', '招生类型', '专业组代码']
    log(f"使用以下列进行分组: {grouping_columns}")

    results = []
    group_count = 0
    for group_key, group_data in df_source.groupby(grouping_columns):
        group_count += 1
        学校, 省份, 招生类别, 批次, 层次, 招生类型, 专业组代码 = group_key

        最高分 = pd.NA
        if '最高分' in group_data.columns and not group_data['最高分'].isna().all():
            最高分 = group_data['最高分'].max()

        最低分 = pd.NA
        if '最低分' in group_data.columns and not group_data['最低分'].isna().all():
            最低分 = group_data['最低分'].min()

        最低分位次 = pd.NA
        数据来源 = ''
        首选科目 = ''

        if pd.notna(最低分) and '最低分' in group_data.columns:
            min_score_rows = group_data[group_data['最低分'] == 最低分]
            if not min_score_rows.empty:
                min_score_row = min_score_rows.iloc[0]
                最低分位次 = min_score_row.get('最低分位次', pd.NA) if '最低分位次' in min_score_row else pd.NA
                数据来源 = min_score_row.get('数据来源', '') if '数据来源' in min_score_row else ''
                首选科目 = min_score_row.get('首选科目', '') if '首选科目' in min_score_row else ''

        录取人数 = pd.NA
        if '录取人数' in group_data.columns and not group_data['录取人数'].isna().all():
            录取人数 = group_data['录取人数'].sum()

        招生人数 = pd.NA
        if '招生人数' in group_data.columns and not group_data['招生人数'].isna().all():
            招生人数 = group_data['招生人数'].sum()

        result_row = {
            '学校名称': 学校,
            '省份': 省份,
            '招生类别': 招生类别,
            '层次': 层次,
            '招生批次': 批次,
            '招生类型': 招生类型,
            '选测等级': '',
            '最高分': 最高分,
            '最低分': 最低分,
            '平均分': pd.NA,
            '最高位次': pd.NA,
            '最低位次': 最低分位次,
            '平均位次': pd.NA,
            '最低分位次': 最低分位次,
            '录取人数': 录取人数,
            '招生人数': 招生人数,
            '数据来源': 数据来源,
            '省控线科类': '',
            '省控线批次': '',
            '省控线备注': '',
            '专业组代码': 专业组代码,
            '首选科目': 首选科目,
            '院校招生代码': (
                str(min_score_row.get('院校招生代码',
                                      min_score_row.get('招生代码', ''))
                    ).replace('^', '').strip()
            ),
            '层次': 层次
        }
        results.append(result_row)

    log(f"分组处理完成，共 {group_count} 个分组")

    result_df = pd.DataFrame(results)
    log(f"分组后共有 {len(result_df)} 组数据")

    numeric_columns = ['最高分', '最低分', '最低分位次', '录取人数', '招生人数']
    for col in numeric_columns:
        if col in result_df.columns:
            result_df[col] = pd.to_numeric(result_df[col], errors='coerce')

    log(f"处理完成，共生成 {len(result_df)} 行记录")
    return result_df
