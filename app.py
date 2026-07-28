from __future__ import annotations

import hashlib
import html
import io
import json
import mimetypes
import os
import re
import textwrap
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Iterable

import pandas as pd
import streamlit as st

try:
    from openai import OpenAI
except Exception:  # pragma: no cover - optional dependency at runtime
    OpenAI = None

try:
    from supabase import create_client
except Exception:  # pragma: no cover - optional dependency at runtime
    create_client = None

try:
    from docx import Document
except Exception:  # pragma: no cover - optional dependency at runtime
    Document = None

try:
    from pypdf import PdfReader
except Exception:  # pragma: no cover - optional dependency at runtime
    PdfReader = None


ROOT = Path(__file__).parent
DATA_DIR = ROOT / "data"
RESUME_DIR = DATA_DIR / "resumes"
JOBS_FILE = DATA_DIR / "jobs.csv"
CANDIDATES_FILE = DATA_DIR / "candidates.csv"

RECOMMEND_LEVELS = ["强烈推荐", "推荐", "待定", "不推荐"]
PIPELINE_STAGES = ["简历筛选", "初筛通过", "面试中", "Offer", "待入职", "已入职", "淘汰"]
JOB_STATUS = ["招聘中", "暂停", "已完成"]

JOB_COLUMNS = [
    "岗位ID",
    "岗位名称",
    "招聘负责人",
    "业务负责人",
    "部门",
    "工作地点",
    "薪资范围",
    "招聘人数",
    "优先级",
    "状态",
    "JD",
    "任职要求",
    "创建时间",
    "更新时间",
]

CANDIDATE_COLUMNS = [
    "候选人ID",
    "姓名",
    "岗位ID",
    "岗位名称",
    "招聘负责人",
    "阶段",
    "来源",
    "简历文件",
    "匹配度评分",
    "推荐结论",
    "核心优势",
    "主要风险",
    "评估摘要",
    "评估方式",
    "提取文本",
    "上传时间",
    "更新时间",
]

JOB_DB_MAP = {
    "岗位ID": "job_id",
    "岗位名称": "job_name",
    "招聘负责人": "recruiter",
    "业务负责人": "business_owner",
    "部门": "department",
    "工作地点": "location",
    "薪资范围": "salary_range",
    "招聘人数": "headcount",
    "优先级": "priority",
    "状态": "status",
    "JD": "jd",
    "任职要求": "requirements",
    "创建时间": "created_at",
    "更新时间": "updated_at",
}

CANDIDATE_DB_MAP = {
    "候选人ID": "candidate_id",
    "姓名": "name",
    "岗位ID": "job_id",
    "岗位名称": "job_name",
    "招聘负责人": "recruiter",
    "阶段": "stage",
    "来源": "source",
    "简历文件": "resume_file",
    "匹配度评分": "match_score",
    "推荐结论": "recommendation",
    "核心优势": "strengths",
    "主要风险": "risks",
    "评估摘要": "summary",
    "评估方式": "evaluation_method",
    "提取文本": "extracted_text",
    "上传时间": "uploaded_at",
    "更新时间": "updated_at",
}

APP_TIMEZONE = timezone(timedelta(hours=8), "Asia/Shanghai")


st.set_page_config(page_title="AI招聘管理平台", page_icon="📄", layout="wide")

st.markdown(
    """
    <style>
    :root {
        --app-bg: #f4f7fb;
        --surface: #ffffff;
        --surface-soft: #f8fafc;
        --border: #d8e0ea;
        --border-strong: #bdc8d6;
        --text: #172033;
        --muted: #5c6678;
        --muted-soft: #7a8699;
        --accent: #0f766e;
        --accent-soft: #dff5f0;
        --blue: #2563eb;
        --blue-soft: #e8efff;
        --amber: #b45309;
        --amber-soft: #fff1d6;
        --red: #b42318;
        --red-soft: #ffe5e5;
        --green: #067647;
        --green-soft: #dcfce7;
        --shadow: 0 10px 28px rgba(17, 24, 39, 0.06);
    }
    .stApp { background: var(--app-bg); color: var(--text); }
    .block-container {
        padding-top: 1rem;
        padding-bottom: 2.4rem;
        max-width: 1280px;
    }
    section[data-testid="stSidebar"] {
        background: #eef3f8;
        border-right: 1px solid var(--border);
    }
    section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p {
        color: var(--muted);
    }
    div[data-testid="stRadio"] label {
        padding: 6px 0;
    }
    div[data-testid="stAlert"] {
        border-radius: 8px;
        border: 1px solid var(--border);
    }
    div[data-testid="stForm"] {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 8px;
        padding: 18px 18px 8px;
        box-shadow: var(--shadow);
    }
    div[data-testid="stDataFrame"],
    div[data-testid="stDataEditor"] {
        border-radius: 8px;
        overflow: hidden;
        border: 1px solid var(--border);
    }
    .stButton > button,
    .stDownloadButton > button,
    div[data-testid="stFormSubmitButton"] button {
        border-radius: 6px;
        border: 1px solid var(--border-strong);
        font-weight: 700;
    }
    .stButton > button[kind="primary"],
    div[data-testid="stFormSubmitButton"] button[kind="primary"] {
        background: var(--accent);
        border-color: var(--accent);
    }
    h2, h3 {
        color: var(--text);
        letter-spacing: 0;
    }
    .hero {
        background: linear-gradient(135deg, #ffffff 0%, #f7fbff 100%);
        border: 1px solid var(--border);
        border-radius: 8px;
        padding: 18px 20px 16px;
        margin-bottom: 18px;
        box-shadow: var(--shadow);
        position: relative;
        overflow: hidden;
    }
    .hero:before {
        content: "";
        position: absolute;
        left: 0;
        top: 0;
        bottom: 0;
        width: 5px;
        background: linear-gradient(180deg, var(--accent), var(--blue));
    }
    .hero h1 { margin: 0 0 6px; font-size: 28px; color: var(--text); letter-spacing: 0; }
    .hero p { margin: 0; color: var(--muted); line-height: 1.7; max-width: 880px; }
    .hero-meta {
        display: flex;
        flex-wrap: wrap;
        gap: 8px;
        margin-top: 12px;
    }
    .panel {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 8px;
        padding: 16px;
        margin: 12px 0;
        box-shadow: var(--shadow);
    }
    .flat-panel {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 8px;
        padding: 14px 16px;
        margin: 10px 0 14px;
    }
    .section-title {
        margin: 4px 0 10px;
        display: flex;
        align-items: flex-end;
        justify-content: space-between;
        gap: 12px;
    }
    .section-title h2 {
        margin: 0;
        font-size: 21px;
        font-weight: 800;
    }
    .section-title p {
        margin: 4px 0 0;
        color: var(--muted);
        font-size: 13px;
        line-height: 1.5;
    }
    .metric-card {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 8px;
        padding: 14px 15px;
        min-height: 118px;
        box-shadow: var(--shadow);
    }
    .metric-label { color: var(--muted); font-size: 13px; font-weight: 700; }
    .metric-value { color: var(--text); font-size: 30px; line-height: 1.15; font-weight: 850; margin-top: 8px; }
    .metric-note { color: var(--muted-soft); font-size: 12px; margin-top: 8px; line-height: 1.4; }
    .badge-row {
        display: flex;
        flex-wrap: wrap;
        gap: 7px;
        align-items: center;
    }
    .badge {
        display: inline-flex;
        align-items: center;
        min-height: 24px;
        padding: 3px 9px;
        border-radius: 999px;
        font-size: 12px;
        font-weight: 750;
        border: 1px solid var(--border);
        color: var(--muted);
        background: var(--surface-soft);
        white-space: nowrap;
    }
    .badge-green { color: var(--green); background: var(--green-soft); border-color: #bbf7d0; }
    .badge-blue { color: var(--blue); background: var(--blue-soft); border-color: #c7d2fe; }
    .badge-amber { color: var(--amber); background: var(--amber-soft); border-color: #fed7aa; }
    .badge-red { color: var(--red); background: var(--red-soft); border-color: #fecaca; }
    .badge-gray { color: #475467; background: #eef2f6; border-color: #d0d5dd; }
    .item-list {
        display: flex;
        flex-direction: column;
        gap: 10px;
    }
    .list-item {
        border: 1px solid var(--border);
        border-radius: 8px;
        background: var(--surface);
        padding: 12px 14px;
    }
    .list-item-title {
        font-weight: 800;
        color: var(--text);
        margin-bottom: 6px;
    }
    .list-item-meta {
        color: var(--muted);
        font-size: 12px;
        line-height: 1.5;
    }
    .pipeline-row {
        display: grid;
        grid-template-columns: minmax(74px, 112px) 1fr minmax(30px, auto);
        align-items: center;
        gap: 10px;
        margin: 10px 0;
        color: var(--muted);
        font-size: 13px;
    }
    .pipeline-track {
        height: 8px;
        border-radius: 999px;
        background: #e7edf5;
        overflow: hidden;
    }
    .pipeline-fill {
        height: 100%;
        border-radius: 999px;
        background: linear-gradient(90deg, var(--accent), var(--blue));
    }
    .empty-state {
        border: 1px dashed var(--border-strong);
        border-radius: 8px;
        padding: 18px;
        color: var(--muted);
        background: var(--surface-soft);
        line-height: 1.7;
    }
    .candidate-card {
        border: 1px solid var(--border);
        border-radius: 8px;
        background: var(--surface);
        padding: 16px;
        box-shadow: var(--shadow);
    }
    .candidate-head {
        display: flex;
        justify-content: space-between;
        gap: 12px;
        flex-wrap: wrap;
        margin-bottom: 12px;
    }
    .candidate-name {
        font-size: 21px;
        font-weight: 850;
        color: var(--text);
    }
    .score-strong { color: var(--green); font-weight: 850; }
    .score-mid { color: var(--amber); font-weight: 850; }
    .score-low { color: var(--red); font-weight: 850; }
    .muted { color: var(--muted); }
    .compact-text { font-size: 13px; line-height: 1.55; color: var(--muted); }
    </style>
    """,
    unsafe_allow_html=True,
)


def ensure_storage() -> None:
    DATA_DIR.mkdir(exist_ok=True)
    RESUME_DIR.mkdir(parents=True, exist_ok=True)
    if not JOBS_FILE.exists():
        pd.DataFrame(columns=JOB_COLUMNS).to_csv(JOBS_FILE, index=False, encoding="utf-8-sig")
    if not CANDIDATES_FILE.exists():
        pd.DataFrame(columns=CANDIDATE_COLUMNS).to_csv(CANDIDATES_FILE, index=False, encoding="utf-8-sig")


def read_csv(path: Path, columns: list[str]) -> pd.DataFrame:
    ensure_storage()
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=str).fillna("")
    for column in columns:
        if column not in df.columns:
            df[column] = ""
    return df[columns]


def save_csv(path: Path, df: pd.DataFrame, columns: list[str]) -> None:
    DATA_DIR.mkdir(exist_ok=True)
    df = df.copy()
    for column in columns:
        if column not in df.columns:
            df[column] = ""
    df[columns].to_csv(path, index=False, encoding="utf-8-sig")


def load_jobs() -> pd.DataFrame:
    if supabase_configured():
        return load_supabase_table("jobs", JOB_DB_MAP, JOB_COLUMNS)
    return read_csv(JOBS_FILE, JOB_COLUMNS)


def save_jobs(df: pd.DataFrame) -> None:
    if supabase_configured():
        replace_supabase_table("jobs", df, JOB_DB_MAP, "job_id")
        return
    save_csv(JOBS_FILE, df, JOB_COLUMNS)


def load_candidates() -> pd.DataFrame:
    if supabase_configured():
        return load_supabase_table("candidates", CANDIDATE_DB_MAP, CANDIDATE_COLUMNS)
    return read_csv(CANDIDATES_FILE, CANDIDATE_COLUMNS)


def save_candidates(df: pd.DataFrame) -> None:
    if supabase_configured():
        replace_supabase_table("candidates", df, CANDIDATE_DB_MAP, "candidate_id")
        return
    save_csv(CANDIDATES_FILE, df, CANDIDATE_COLUMNS)


def now_local() -> datetime:
    return datetime.now(APP_TIMEZONE)


def now_text() -> str:
    return now_local().strftime("%Y-%m-%d %H:%M:%S")


def make_id(prefix: str, *parts: str) -> str:
    raw = "|".join([prefix, *parts, now_local().isoformat(timespec="microseconds")])
    return f"{prefix}-{hashlib.sha1(raw.encode('utf-8')).hexdigest()[:10]}"


def safe_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", name).strip()
    return cleaned or "resume"


def as_int(value: str) -> int:
    try:
        return int(float(value))
    except Exception:
        return 0


UNSUPPORTED_DB_TEXT_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def clean_db_text(value: object) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    text = str(value)
    return UNSUPPORTED_DB_TEXT_RE.sub("", text)


def tokenize(text: str) -> set[str]:
    words = re.findall(r"[A-Za-z][A-Za-z0-9+#.\-]{1,}|[\u4e00-\u9fff]{2,}", text.lower())
    stop_words = {
        "岗位",
        "负责",
        "能力",
        "要求",
        "工作",
        "项目",
        "经验",
        "熟悉",
        "具备",
        "相关",
        "优先",
        "团队",
        "招聘",
        "候选人",
    }
    return {word for word in words if word not in stop_words and len(word) > 1}


def extract_text_from_pdf(path: Path) -> str:
    if PdfReader is None:
        return ""
    try:
        reader = PdfReader(str(path))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    except Exception:
        return ""


def extract_text_from_docx(path: Path) -> str:
    if Document is None:
        return ""
    try:
        doc = Document(str(path))
        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
        table_text = []
        for table in doc.tables:
            for row in table.rows:
                table_text.extend(cell.text for cell in row.cells if cell.text.strip())
        return "\n".join([*paragraphs, *table_text])
    except Exception:
        return ""


def extract_resume_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        text = extract_text_from_pdf(path)
    elif suffix == ".docx":
        text = extract_text_from_docx(path)
    elif suffix in {".txt", ".md"}:
        text = path.read_text(encoding="utf-8", errors="ignore")
    else:
        text = ""
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def is_likely_chinese_name(value: str) -> bool:
    value = value.strip()
    if not re.fullmatch(r"[\u4e00-\u9fff]{2,4}", value):
        return False
    blocked_words = {
        "上海",
        "北京",
        "深圳",
        "广州",
        "杭州",
        "南京",
        "苏州",
        "成都",
        "武汉",
        "西安",
        "重庆",
        "天津",
        "简历",
        "候选",
        "应聘",
        "岗位",
        "电商",
        "结算",
        "专员",
        "经理",
        "主管",
        "总监",
        "工程师",
        "负责人",
        "顾问",
        "助理",
        "实习",
        "销售",
        "运营",
        "客服",
        "产品",
        "项目",
        "经验",
        "工作",
        "个人",
        "求职",
    }
    return not any(word in value for word in blocked_words)


def extract_chinese_name_from_zone(value: str) -> str:
    value = value.strip()
    if not value:
        return ""

    leading_match = re.match(
        r"^\s*([\u4e00-\u9fff]{2,4})(?=\s*(?:\d+\s*年|[一二三四五六七八九十]+年|岁|[_\-\s,，;；|｜/\\]|$))",
        value,
    )
    if leading_match and is_likely_chinese_name(leading_match.group(1)):
        return leading_match.group(1)

    for token in re.split(r"[\s_\-—–,，;；|｜/\\]+", value):
        token = re.sub(r"(简历|resume|cv|候选人|应聘)", "", token, flags=re.IGNORECASE).strip()
        match = re.match(r"^([\u4e00-\u9fff]{2,4})(?:\d.*|[一二三四五六七八九十]+年.*)?$", token)
        if match and is_likely_chinese_name(match.group(1)):
            return match.group(1)
    return ""


def extract_candidate_name_from_filename(filename: str) -> str:
    stem = Path(filename).stem
    stem = re.sub(r"\s+", " ", stem).strip()
    if not stem:
        return ""

    bracket_parts = re.split(r"[\]】)）}>》」』｝}]+", stem)
    if len(bracket_parts) > 1:
        name = extract_chinese_name_from_zone(bracket_parts[-1])
        if name:
            return name

    without_brackets = re.sub(
        r"【[^】]*】|\[[^\]]*\]|（[^）]*）|\([^)]*\)|《[^》]*》|<[^>]*>",
        " ",
        stem,
    )
    name = extract_chinese_name_from_zone(without_brackets)
    if name:
        return name

    english_match = re.search(r"(?:^|[\s_\-])([A-Z][a-z]+(?:\s+[A-Z][a-z]+){1,2})(?=\s|$|[_\-])", stem)
    if english_match:
        return english_match.group(1).strip()
    return ""


def extract_candidate_name(text: str, filename: str) -> str:
    filename_name = extract_candidate_name_from_filename(filename)
    if filename_name:
        return filename_name

    patterns = [
        r"(?:姓名|候选人|Name)[:：\s]{0,4}([\u4e00-\u9fff]{2,4}|[A-Z][a-z]+(?:\s+[A-Z][a-z]+){0,2})",
        r"^([\u4e00-\u9fff]{2,4})\s*(?:男|女|电话|手机|邮箱|求职)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE | re.MULTILINE)
        if match:
            return match.group(1).strip()
    return "待确认"


def keyword_hits(text: str, keywords: Iterable[str]) -> list[str]:
    lower = text.lower()
    return [kw for kw in keywords if kw.lower() in lower]


def get_openai_setting(name: str, default: str = "") -> str:
    secret_candidates = [name, name.lower()]
    if name == "OPENAI_API_KEY":
        secret_candidates.extend(["api_key", "openai_api_key"])
    if name == "OPENAI_MODEL":
        secret_candidates.extend(["model", "openai_model"])
    if name == "DEEPSEEK_API_KEY":
        secret_candidates.extend(["deepseek_api_key"])
    if name == "DEEPSEEK_MODEL":
        secret_candidates.extend(["deepseek_model"])
    if name == "AI_PROVIDER":
        secret_candidates.extend(["ai_provider", "provider"])
    if name == "SUPABASE_URL":
        secret_candidates.extend(["supabase_url", "url"])
    if name == "SUPABASE_SERVICE_ROLE_KEY":
        secret_candidates.extend(["supabase_service_role_key", "service_role_key"])
    if name == "SUPABASE_ANON_KEY":
        secret_candidates.extend(["supabase_anon_key", "anon_key"])
    if name == "SUPABASE_BUCKET":
        secret_candidates.extend(["supabase_bucket", "bucket"])

    try:
        value = ""
        for candidate in secret_candidates:
            value = st.secrets.get(candidate, "")
            if value:
                break
        if not value and "openai" in st.secrets:
            openai_section = st.secrets["openai"]
            section_key = "api_key" if name == "OPENAI_API_KEY" else "model"
            value = openai_section.get(section_key, "")
        if not value and "deepseek" in st.secrets:
            deepseek_section = st.secrets["deepseek"]
            section_key = "api_key" if name == "DEEPSEEK_API_KEY" else "model"
            value = deepseek_section.get(section_key, "")
        if not value and "supabase" in st.secrets:
            supabase_section = st.secrets["supabase"]
            section_keys = {
                "SUPABASE_URL": "url",
                "SUPABASE_SERVICE_ROLE_KEY": "service_role_key",
                "SUPABASE_ANON_KEY": "anon_key",
                "SUPABASE_BUCKET": "bucket",
            }
            value = supabase_section.get(section_keys.get(name, ""), "")
    except Exception:
        value = ""
    return str(value or os.getenv(name, default) or "").strip()


def supabase_configured() -> bool:
    return bool(get_openai_setting("SUPABASE_URL") and supabase_key())


def supabase_key() -> str:
    return get_openai_setting("SUPABASE_SERVICE_ROLE_KEY") or get_openai_setting("SUPABASE_ANON_KEY")


def supabase_bucket() -> str:
    return get_openai_setting("SUPABASE_BUCKET", "resumes")


@st.cache_resource(show_spinner=False)
def cached_supabase_client(url: str, key: str):
    if create_client is None:
        raise RuntimeError("未安装 supabase 依赖，请检查 requirements.txt 并重新部署。")
    return create_client(url, key)


def supabase_client():
    if not supabase_configured():
        return None
    return cached_supabase_client(get_openai_setting("SUPABASE_URL"), supabase_key())


def supabase_status() -> tuple[bool, str]:
    if create_client is None:
        return False, "未安装 supabase 依赖，当前只能使用本地临时存储。"
    if not get_openai_setting("SUPABASE_URL"):
        return False, "未配置 SUPABASE_URL，当前为本地临时存储。"
    if not supabase_key():
        return False, "未配置 SUPABASE_SERVICE_ROLE_KEY，当前为本地临时存储。"
    return True, f"Supabase 持久化已启用，简历桶：{supabase_bucket()}"


def records_to_dataframe(records: list[dict[str, object]], column_map: dict[str, str], columns: list[str]) -> pd.DataFrame:
    rows = []
    for record in records:
        rows.append({cn_col: str(record.get(db_col, "") or "") for cn_col, db_col in column_map.items()})
    df = pd.DataFrame(rows)
    for column in columns:
        if column not in df.columns:
            df[column] = ""
    return df[columns].fillna("")


def dataframe_to_records(df: pd.DataFrame, column_map: dict[str, str]) -> list[dict[str, object]]:
    prepared = df.copy().fillna("")
    records = []
    for row in prepared.to_dict("records"):
        record = {}
        for cn_col, db_col in column_map.items():
            value = row.get(cn_col, "")
            if cn_col in {"招聘人数", "匹配度评分"}:
                value = as_int(value)
            else:
                value = clean_db_text(value)
            record[db_col] = value
        records.append(record)
    return records


def load_supabase_table(table_name: str, column_map: dict[str, str], columns: list[str]) -> pd.DataFrame:
    client = supabase_client()
    if client is None:
        return pd.DataFrame(columns=columns)
    try:
        response = client.table(table_name).select("*").execute()
        return records_to_dataframe(response.data or [], column_map, columns)
    except Exception as exc:
        st.error(f"Supabase 读取 {table_name} 失败：{exc}")
        return read_csv(JOBS_FILE if table_name == "jobs" else CANDIDATES_FILE, columns)


def replace_supabase_table(table_name: str, df: pd.DataFrame, column_map: dict[str, str], primary_key: str) -> None:
    client = supabase_client()
    if client is None:
        return
    records = [
        record
        for record in dataframe_to_records(df, column_map)
        if str(record.get(primary_key, "")).strip()
    ]
    try:
        if records:
            client.table(table_name).upsert(records, on_conflict=primary_key).execute()
    except Exception as exc:
        st.error(f"Supabase 保存 {table_name} 失败，未写入本地临时文件：{exc}")
        raise


def supabase_storage_path(job: pd.Series, candidate_id: str, original_name: str) -> str:
    suffix = Path(original_name).suffix.lower() or ".bin"
    date_part = now_local().strftime("%Y%m%d")
    job_id = safe_filename(str(job.get("岗位ID", "JOB")))
    return f"{job_id}/{date_part}/{candidate_id}{suffix}"


def persist_resume_file(file_bytes: bytes, original_name: str, job: pd.Series, candidate_id: str, local_path: Path) -> str:
    if not supabase_configured():
        return str(local_path.relative_to(ROOT))

    client = supabase_client()
    if client is None:
        return str(local_path.relative_to(ROOT))
    storage_path = supabase_storage_path(job, candidate_id, original_name)
    content_type = mimetypes.guess_type(original_name)[0] or "application/octet-stream"
    client.storage.from_(supabase_bucket()).upload(
        path=storage_path,
        file=file_bytes,
        file_options={"content-type": content_type, "upsert": "true"},
    )
    return f"supabase://{supabase_bucket()}/{storage_path}"


def read_resume_file_bytes(resume_ref: str) -> tuple[bytes | None, str]:
    resume_ref = str(resume_ref or "").strip()
    if not resume_ref:
        return None, ""

    local_path = ROOT / resume_ref
    if local_path.exists() and local_path.is_file():
        return local_path.read_bytes(), local_path.name

    if resume_ref.startswith("supabase://"):
        _, remainder = resume_ref.split("supabase://", 1)
        bucket, storage_path = remainder.split("/", 1)
    else:
        bucket, storage_path = supabase_bucket(), resume_ref

    if supabase_configured():
        try:
            data = supabase_client().storage.from_(bucket).download(storage_path)
            return data, Path(storage_path).name
        except Exception:
            return None, Path(storage_path).name
    return None, Path(resume_ref).name


def selected_ai_provider() -> str:
    provider = get_openai_setting("AI_PROVIDER").lower()
    if provider in {"deepseek", "openai"}:
        return provider
    if get_openai_setting("DEEPSEEK_API_KEY"):
        return "deepseek"
    if get_openai_setting("OPENAI_API_KEY"):
        return "openai"
    return "deepseek"


def openai_readiness() -> tuple[bool, str]:
    if OpenAI is None:
        return False, "未安装 openai 依赖，请等待 Streamlit Cloud 重新部署或检查 requirements.txt。"
    provider = selected_ai_provider()
    if provider == "deepseek":
        if not get_openai_setting("DEEPSEEK_API_KEY"):
            return False, "当前选择 DeepSeek，但未读取到 DEEPSEEK_API_KEY。"
        return True, f"DeepSeek 已启用，当前模型：{get_openai_setting('DEEPSEEK_MODEL', 'deepseek-chat')}"
    if not get_openai_setting("OPENAI_API_KEY"):
        return False, "当前选择 OpenAI，但未读取到 OPENAI_API_KEY。"
    return True, f"OpenAI 已启用，当前模型：{get_openai_setting('OPENAI_MODEL', 'gpt-4o-mini')}"


def normalize_ai_result(payload: dict[str, object]) -> dict[str, object]:
    score = int(float(payload.get("score", 0)))
    score = max(0, min(100, score))
    recommendation = str(payload.get("recommendation", "")).strip()
    if recommendation not in RECOMMEND_LEVELS:
        if score >= 85:
            recommendation = "强烈推荐"
        elif score >= 70:
            recommendation = "推荐"
        elif score >= 55:
            recommendation = "待定"
        else:
            recommendation = "不推荐"
    return {
        "score": score,
        "recommendation": recommendation,
        "strengths": str(payload.get("strengths", "")).strip() or "AI未返回核心优势",
        "risks": str(payload.get("risks", "")).strip() or "AI未返回主要风险",
        "summary": str(payload.get("summary", "")).strip() or "AI已完成简历与JD匹配评估。",
        "method": str(payload.get("method", "AI")).strip() or "AI",
    }


def build_resume_evaluation_prompt(text: str, job: pd.Series) -> str:
    jd_text = "\n".join(
        [
            f"岗位名称：{job.get('岗位名称', '')}",
            f"招聘负责人：{job.get('招聘负责人', '')}",
            f"薪资范围：{job.get('薪资范围', '')}",
            f"岗位JD：{job.get('JD', '')}",
            f"任职要求：{job.get('任职要求', '')}",
        ]
    )
    resume_text = text[:12000]
    return f"""
你是资深招聘评估专家。请基于岗位JD和候选人简历，输出严格JSON，不要输出Markdown。

评分标准：
- 0-100分，分数要反映候选人与该岗位的真实匹配度。
- 重点看硬性经验、行业/岗位相关性、职责深度、关键技能、稳定性风险、薪资/地点/年限线索。
- 不要因为简历写得长就高分；JD硬性要求缺失要明显扣分。
- 推荐结论只能是：强烈推荐、推荐、待定、不推荐。

JSON字段：
{{
  "score": 0-100的整数,
  "recommendation": "强烈推荐/推荐/待定/不推荐",
  "strengths": "候选人与JD最匹配的3-5个要点",
  "risks": "主要风险或需要面试确认的问题",
  "summary": "100-180字评估摘要，说明为什么给这个分数"
}}

岗位信息：
{jd_text}

简历文本：
{resume_text}
"""


def evaluate_resume_with_provider(text: str, job: pd.Series, provider: str) -> dict[str, object] | None:
    if OpenAI is None:
        st.session_state["openai_last_error"] = "未安装 openai 依赖"
        return None
    if not text:
        st.session_state["openai_last_error"] = "简历未提取出可评估文本，可能是扫描版PDF或不支持的文件格式"
        return None

    if provider == "deepseek":
        api_key = get_openai_setting("DEEPSEEK_API_KEY")
        model = get_openai_setting("DEEPSEEK_MODEL", "deepseek-chat")
        base_url = "https://api.deepseek.com"
        method = "DeepSeek"
        missing_key_message = "未读取到 DEEPSEEK_API_KEY"
    else:
        api_key = get_openai_setting("OPENAI_API_KEY")
        model = get_openai_setting("OPENAI_MODEL", "gpt-4o-mini")
        base_url = None
        method = "OpenAI"
        missing_key_message = "未读取到 OPENAI_API_KEY"

    if not api_key:
        st.session_state["openai_last_error"] = missing_key_message
        return None

    prompt = build_resume_evaluation_prompt(text, job)
    try:
        client_kwargs = {"api_key": api_key}
        if base_url:
            client_kwargs["base_url"] = base_url
        client = OpenAI(**client_kwargs)
        response = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": "你只输出可解析的JSON对象。"},
                {"role": "user", "content": prompt},
            ],
            temperature=0.2,
            response_format={"type": "json_object"},
        )
        content = response.choices[0].message.content or "{}"
        result = normalize_ai_result(json.loads(content))
        result["method"] = method
        return result
    except Exception as exc:
        st.session_state["openai_last_error"] = f"{method}：{exc}"
        st.warning(f"{method}评估失败，正在尝试备用模型或规则评分：{exc}")
        return None


def evaluate_resume_with_ai(text: str, job: pd.Series) -> dict[str, object] | None:
    primary = selected_ai_provider()
    fallback = "openai" if primary == "deepseek" else "deepseek"
    result = evaluate_resume_with_provider(text, job, primary)
    if result:
        return result
    first_error = st.session_state.get("openai_last_error", "")
    result = evaluate_resume_with_provider(text, job, fallback)
    if result:
        result["method"] = f"{result['method']}（备用）"
        return result
    second_error = st.session_state.get("openai_last_error", "")
    st.session_state["openai_last_error"] = "；".join([x for x in [first_error, second_error] if x])
    return None


def evaluate_resume_by_rules(text: str, job: pd.Series, reason: str = "") -> dict[str, object]:
    jd_text = "\n".join([str(job.get("JD", "")), str(job.get("任职要求", "")), str(job.get("岗位名称", ""))])
    resume_tokens = tokenize(text)
    jd_tokens = tokenize(jd_text)
    overlap = resume_tokens & jd_tokens

    base_score = 45
    keyword_score = min(35, int(len(overlap) * 4.5))
    length_score = min(10, max(0, len(text) // 550))
    signal_keywords = ["管理", "搭建", "增长", "数据", "销售", "渠道", "招聘", "交付", "python", "sql", "ai", "产品", "运营"]
    signal_score = min(10, len(keyword_hits(text, signal_keywords)) * 2)
    score = max(0, min(100, base_score + keyword_score + length_score + signal_score))

    if not text:
        score = 0

    if score >= 85:
        recommendation = "强烈推荐"
    elif score >= 70:
        recommendation = "推荐"
    elif score >= 55:
        recommendation = "待定"
    else:
        recommendation = "不推荐"

    strengths = "、".join(sorted(list(overlap))[:8]) or "暂未识别到与JD直接重合的关键词"
    risks = []
    if len(text) < 500:
        risks.append("简历文本较少，建议人工复核或上传可解析的PDF/DOCX")
    if len(overlap) < 4:
        risks.append("与JD关键词交集偏少")
    if "薪" not in text and "salary" not in text.lower():
        risks.append("薪资期望未识别")
    risk_text = "；".join(risks) if risks else "未发现明显硬性风险"

    summary = (
        f"系统根据岗位JD与简历文本进行关键词、经历完整度和岗位信号匹配，"
        f"识别到 {len(overlap)} 个相关关键词。当前建议为：{recommendation}。"
    )
    return {
        "score": score,
        "recommendation": recommendation,
        "strengths": strengths,
        "risks": risk_text,
        "summary": summary,
        "method": f"规则评分（{reason}）" if reason else "规则评分",
    }


def evaluate_resume(text: str, job: pd.Series) -> dict[str, object]:
    st.session_state["openai_last_error"] = ""
    ai_result = evaluate_resume_with_ai(text, job)
    if ai_result:
        return ai_result
    return evaluate_resume_by_rules(text, job, st.session_state.get("openai_last_error", "OpenAI未启用"))


def download_csv_button(label: str, df: pd.DataFrame, file_name: str) -> None:
    st.download_button(
        label,
        data=df.to_csv(index=False, encoding="utf-8-sig"),
        file_name=file_name,
        mime="text/csv",
        use_container_width=True,
    )


def build_resume_zip(df: pd.DataFrame) -> tuple[bytes, int]:
    buffer = io.BytesIO()
    count = 0
    used_names: set[str] = set()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for _, row in df.iterrows():
            resume_file = str(row.get("简历文件", "")).strip()
            if not resume_file:
                continue
            file_bytes, source_name = read_resume_file_bytes(resume_file)
            if not file_bytes:
                continue
            candidate_name = safe_filename(str(row.get("姓名", "候选人")))
            job_name = safe_filename(str(row.get("岗位名称", "岗位")))
            archive_name = safe_filename(f"{job_name}_{candidate_name}_{source_name}")
            if archive_name in used_names:
                archive_name = safe_filename(f"{job_name}_{candidate_name}_{count + 1}_{source_name}")
            used_names.add(archive_name)
            archive.writestr(archive_name, file_bytes)
            count += 1
    return buffer.getvalue(), count


def download_resume_zip_button(label: str, df: pd.DataFrame, file_name: str) -> None:
    zip_data, file_count = build_resume_zip(df)
    if file_count == 0:
        st.button(f"{label}（无可下载简历）", disabled=True, use_container_width=True)
        return
    st.download_button(
        f"{label}（{file_count}份）",
        data=zip_data,
        file_name=file_name,
        mime="application/zip",
        use_container_width=True,
    )


def display_text(value: object, fallback: str = "-") -> str:
    text = clean_db_text(value).strip()
    return text if text else fallback


def h(value: object, fallback: str = "-") -> str:
    return html.escape(display_text(value, fallback), quote=True)


def badge_html(label: object, tone: str = "gray") -> str:
    return f'<span class="badge badge-{tone}">{h(label)}</span>'


def render_html(content: str) -> None:
    normalized = "".join(line.strip() for line in textwrap.dedent(content).strip().splitlines())
    st.markdown(normalized, unsafe_allow_html=True)


def tone_for_status(value: object) -> str:
    status = display_text(value, "")
    if status in {"招聘中", "初筛通过", "面试中", "Offer"}:
        return "blue"
    if status in {"已完成", "已入职", "强烈推荐", "推荐"}:
        return "green"
    if status in {"暂停", "待入职", "待定", "P0", "P1"}:
        return "amber"
    if status in {"淘汰", "不推荐"}:
        return "red"
    return "gray"


def render_header(
    title: str = "AI招聘管理平台",
    subtitle: str = "围绕岗位需求、批量简历上传、候选人解析评估和招聘负责人自主管理搭建的一体化工作台。",
    tags: list[tuple[str, str]] | None = None,
) -> None:
    tag_html = ""
    if tags:
        tag_html = '<div class="hero-meta">' + "".join(badge_html(label, tone) for label, tone in tags) + "</div>"
    render_html(
        f"""
        <div class="hero">
          <h1>{h(title)}</h1>
          <p>{h(subtitle)}</p>
          {tag_html}
        </div>
        """
    )


def render_section_title(title: str, caption: str = "", right: str = "") -> None:
    right_html = f"<div>{right}</div>" if right else ""
    render_html(
        f"""
        <div class="section-title">
          <div>
            <h2>{h(title)}</h2>
            <p>{h(caption, "")}</p>
          </div>
          {right_html}
        </div>
        """
    )


def render_metric_card(label: str, value: object, note: str) -> None:
    render_html(
        f"""
        <div class="metric-card">
          <div class="metric-label">{h(label)}</div>
          <div class="metric-value">{h(value)}</div>
          <div class="metric-note">{h(note)}</div>
        </div>
        """
    )


def render_empty_state(message: str) -> None:
    render_html(f'<div class="empty-state">{h(message)}</div>')


def render_pipeline(stage_counts: pd.Series) -> None:
    total = int(stage_counts.sum()) if not stage_counts.empty else 0
    if total == 0:
        render_empty_state("暂无候选人阶段数据。")
        return
    rows = []
    for stage in PIPELINE_STAGES:
        count = int(stage_counts.get(stage, 0))
        percent = 0 if total == 0 else int(round(count / total * 100))
        rows.append(
            f"""
            <div class="pipeline-row">
              <div>{h(stage)}</div>
              <div class="pipeline-track"><div class="pipeline-fill" style="width:{percent}%"></div></div>
              <div>{count}</div>
            </div>
            """
        )
    render_html("".join(rows))


def render_distribution_badges(series: pd.Series, ordered_values: list[str]) -> None:
    if series.empty:
        render_empty_state("暂无分布数据。")
        return
    tags = []
    for value in ordered_values:
        count = int(series.get(value, 0))
        tags.append(badge_html(f"{value} {count}", tone_for_status(value)))
    render_html(f'<div class="badge-row">{"".join(tags)}</div>')


def latest_updated_at(jobs: pd.DataFrame, candidates: pd.DataFrame) -> str:
    values = []
    for df, column in [(jobs, "更新时间"), (candidates, "更新时间"), (candidates, "上传时间")]:
        if not df.empty and column in df.columns:
            values.extend([str(value) for value in df[column].dropna().tolist() if str(value).strip()])
    return max(values) if values else "暂无记录"


def table_height(df: pd.DataFrame, minimum: int = 260, maximum: int = 520) -> int:
    return max(minimum, min(maximum, 48 + len(df) * 36))


def merge_edited_rows(original: pd.DataFrame, edited: pd.DataFrame, primary_col: str, columns: list[str]) -> pd.DataFrame:
    merged = original.copy()
    for column in columns:
        if column not in merged.columns:
            merged[column] = ""
    for _, row in edited.iterrows():
        primary_value = str(row.get(primary_col, "") or "").strip()
        if not primary_value:
            continue
        row_values = {column: row.get(column, "") for column in columns}
        matches = merged[primary_col].astype(str).eq(primary_value)
        if matches.any():
            for column, value in row_values.items():
                merged.loc[matches, column] = value
        else:
            merged = pd.concat([merged, pd.DataFrame([row_values])], ignore_index=True)
    return merged[columns].fillna("")


def render_overview(jobs: pd.DataFrame, candidates: pd.DataFrame) -> None:
    render_header(
        tags=[
            (f"最近更新（北京时间）：{latest_updated_at(jobs, candidates)}", "blue"),
            (f"岗位 {len(jobs)}", "gray"),
            (f"候选人 {len(candidates)}", "gray"),
        ]
    )
    active_jobs = jobs[jobs["状态"].eq("招聘中")] if not jobs.empty else jobs
    hired_count = int(candidates["阶段"].eq("已入职").sum()) if not candidates.empty else 0
    offer_count = int(candidates["阶段"].isin(["Offer", "待入职"]).sum()) if not candidates.empty else 0
    score_series = pd.to_numeric(candidates["匹配度评分"], errors="coerce").dropna()
    avg_score = score_series.mean()
    high_score_count = int((score_series >= 80).sum()) if not score_series.empty else 0
    active_headcount = (
        pd.to_numeric(active_jobs["招聘人数"], errors="coerce").fillna(0).astype(int).sum()
        if not active_jobs.empty
        else 0
    )

    cols = st.columns(5)
    metrics = [
        ("岗位总数", len(jobs), "当前台账岗位"),
        ("招聘中", len(active_jobs), f"开放 HC {active_headcount}"),
        ("候选人", len(candidates), "已上传简历记录"),
        ("平均匹配度", f"{avg_score:.1f}" if pd.notna(avg_score) else "-", f"80分以上 {high_score_count} 人"),
        ("入职/Offer", f"{hired_count}/{offer_count}", "已入职 / Offer待入职"),
    ]
    for col, (label, value, note) in zip(cols, metrics):
        with col:
            render_metric_card(label, value, note)

    left, right = st.columns([1.15, 0.85])
    with left:
        render_section_title("招聘漏斗", "按候选人当前阶段统计，帮助快速判断流程卡点。")
        if candidates.empty:
            render_empty_state("暂无候选人评估。上传简历后这里会显示阶段漏斗。")
        else:
            render_pipeline(candidates["阶段"].value_counts())
    with right:
        render_section_title("推荐结果", "按评估结论聚合，方便优先处理高匹配候选人。")
        if candidates.empty:
            render_empty_state("暂无推荐结论。")
        else:
            dist = candidates["推荐结论"].value_counts().reindex(RECOMMEND_LEVELS, fill_value=0)
            render_distribution_badges(dist, RECOMMEND_LEVELS)
            st.bar_chart(dist, height=220)

    render_section_title("近期重点岗位", "优先展示招聘中、高优先级和上传简历较多的岗位。")
    if jobs.empty:
        render_empty_state("暂无岗位。请先到“岗位需求管理”创建岗位。")
    else:
        focus = jobs.copy()
        priority_rank = {"P0": 0, "P1": 1, "P2": 2, "P3": 3}
        focus["_priority_rank"] = focus["优先级"].map(priority_rank).fillna(9)
        focus["_status_rank"] = focus["状态"].map({"招聘中": 0, "暂停": 1, "已完成": 2}).fillna(9)
        focus["_headcount"] = pd.to_numeric(focus["招聘人数"], errors="coerce").fillna(0).astype(int)
        focus = focus.sort_values(["_status_rank", "_priority_rank", "_headcount"], ascending=[True, True, False]).head(8)
        candidate_counts = candidates["岗位ID"].value_counts() if not candidates.empty else pd.Series(dtype=int)
        hired_counts = (
            candidates[candidates["阶段"].eq("已入职")]["岗位ID"].value_counts()
            if not candidates.empty
            else pd.Series(dtype=int)
        )
        items = []
        for _, row in focus.iterrows():
            job_id = display_text(row.get("岗位ID"), "")
            candidate_count = int(candidate_counts.get(job_id, 0))
            hired_for_job = int(hired_counts.get(job_id, 0))
            badges = "".join(
                [
                    badge_html(row.get("状态"), tone_for_status(row.get("状态"))),
                    badge_html(row.get("优先级"), tone_for_status(row.get("优先级"))),
                    badge_html(f"HC {display_text(row.get('招聘人数'))}", "gray"),
                ]
            )
            items.append(
                f"""
                <div class="list-item">
                  <div class="list-item-title">{h(row.get("岗位名称"))}</div>
                  <div class="badge-row">{badges}</div>
                  <div class="list-item-meta">
                    招聘负责人：{h(row.get("招聘负责人"))} ｜ 业务负责人：{h(row.get("业务负责人"))} ｜ 地点：{h(row.get("工作地点"))} ｜ 薪资：{h(row.get("薪资范围"))}<br>
                    已上传简历 {candidate_count} 份 ｜ 已入职 {hired_for_job} 人
                  </div>
                </div>
                """
            )
        render_html(f'<div class="item-list">{"".join(items)}</div>')


def render_job_management(jobs: pd.DataFrame) -> None:
    render_header(
        "岗位需求管理",
        "维护岗位需求、招聘优先级、负责人和 JD 信息；这里的改动会进入岗位主台账。",
        [(f"岗位 {len(jobs)}", "gray"), (f"招聘中 {int(jobs['状态'].eq('招聘中').sum()) if not jobs.empty else 0}", "blue")],
    )
    create_tab, ledger_tab = st.tabs(["新增 / 更新岗位", "岗位台账"])

    with create_tab:
        render_section_title("岗位基础信息", "岗位名称、招聘负责人和岗位JD为必填项。")
        with st.form("job_form", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            job_name = c1.text_input("岗位名称", placeholder="例如：高级招聘经理")
            recruiter = c2.text_input("招聘负责人", placeholder="负责人姓名")
            owner = c3.text_input("业务负责人", placeholder="需求方负责人")

            c4, c5, c6 = st.columns(3)
            department = c4.text_input("部门", placeholder="例如：销售中心")
            location = c5.text_input("工作地点", placeholder="例如：上海 / 北京")
            salary = c6.text_input("薪资范围", placeholder="例如：20-30K * 13")

            c7, c8, c9 = st.columns(3)
            headcount = c7.number_input("招聘人数", min_value=1, max_value=200, value=1, step=1)
            priority = c8.selectbox("优先级", ["P0", "P1", "P2", "P3"])
            status = c9.selectbox("状态", JOB_STATUS)

            jd = st.text_area("岗位JD", height=170, placeholder="填写岗位职责、汇报关系、工作内容等")
            requirements = st.text_area("任职要求", height=130, placeholder="填写学历、经验、技能、行业背景等要求")
            submitted = st.form_submit_button("保存岗位", type="primary", use_container_width=True)

        if submitted:
            if not job_name.strip() or not recruiter.strip() or not jd.strip():
                st.warning("岗位名称、招聘负责人和岗位JD为必填项。")
            else:
                timestamp = now_text()
                existing = jobs[jobs["岗位名称"].eq(job_name.strip()) & jobs["招聘负责人"].eq(recruiter.strip())]
                row = {
                    "岗位ID": existing.iloc[0]["岗位ID"] if not existing.empty else make_id("JOB", job_name, recruiter),
                    "岗位名称": job_name.strip(),
                    "招聘负责人": recruiter.strip(),
                    "业务负责人": owner.strip(),
                    "部门": department.strip(),
                    "工作地点": location.strip(),
                    "薪资范围": salary.strip(),
                    "招聘人数": str(headcount),
                    "优先级": priority,
                    "状态": status,
                    "JD": jd.strip(),
                    "任职要求": requirements.strip(),
                    "创建时间": existing.iloc[0]["创建时间"] if not existing.empty else timestamp,
                    "更新时间": timestamp,
                }
                if existing.empty:
                    jobs = pd.concat([jobs, pd.DataFrame([row])], ignore_index=True)
                else:
                    jobs.loc[existing.index[0], JOB_COLUMNS] = [row[col] for col in JOB_COLUMNS]
                save_jobs(jobs)
                st.success("岗位已保存。")
                st.rerun()

    with ledger_tab:
        render_section_title("岗位台账", "筛选只影响当前视图，保存时按岗位ID合并回完整台账。")
        if jobs.empty:
            render_empty_state("暂无岗位数据。")
            return

        status_counts = jobs["状态"].value_counts().reindex(JOB_STATUS, fill_value=0)
        render_distribution_badges(status_counts, JOB_STATUS)
        f1, f2, f3, f4 = st.columns([1, 1, 1, 1.4])
        status_filter = f1.selectbox("状态", ["全部"] + JOB_STATUS, key="job_status_filter")
        recruiter_options = sorted([value for value in jobs["招聘负责人"].dropna().unique().tolist() if str(value).strip()])
        recruiter_filter = f2.selectbox("招聘负责人", ["全部"] + recruiter_options, key="job_recruiter_filter")
        priority_filter = f3.selectbox("优先级", ["全部", "P0", "P1", "P2", "P3"], key="job_priority_filter")
        keyword = f4.text_input("关键词", placeholder="岗位 / 负责人 / 地点 / JD", key="job_keyword_filter")

        filtered_jobs = jobs.copy()
        if status_filter != "全部":
            filtered_jobs = filtered_jobs[filtered_jobs["状态"].eq(status_filter)]
        if recruiter_filter != "全部":
            filtered_jobs = filtered_jobs[filtered_jobs["招聘负责人"].eq(recruiter_filter)]
        if priority_filter != "全部":
            filtered_jobs = filtered_jobs[filtered_jobs["优先级"].eq(priority_filter)]
        if keyword.strip():
            keyword_lower = keyword.strip().lower()
            search_cols = ["岗位名称", "招聘负责人", "业务负责人", "部门", "工作地点", "JD", "任职要求"]
            filtered_jobs = filtered_jobs[
                filtered_jobs[search_cols]
                .astype(str)
                .apply(lambda row: keyword_lower in " ".join(row.tolist()).lower(), axis=1)
            ]

        st.caption(f"当前视图 {len(filtered_jobs)} 条 / 全部 {len(jobs)} 条")
        edited = st.data_editor(
            filtered_jobs[JOB_COLUMNS],
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            height=table_height(filtered_jobs),
            column_config={
                "岗位ID": st.column_config.TextColumn("岗位ID", disabled=True),
                "状态": st.column_config.SelectboxColumn("状态", options=JOB_STATUS),
                "优先级": st.column_config.SelectboxColumn("优先级", options=["P0", "P1", "P2", "P3"]),
                "招聘人数": st.column_config.NumberColumn("招聘人数", min_value=1, step=1),
                "JD": st.column_config.TextColumn("JD", width="large"),
                "任职要求": st.column_config.TextColumn("任职要求", width="large"),
            },
        )
        c1, c2 = st.columns([1, 1])
        if c1.button("保存当前视图修改", type="primary", use_container_width=True):
            edited = edited.copy().fillna("")
            timestamp = now_text()
            for index, row in edited.iterrows():
                if not str(row.get("岗位ID", "")).strip() and str(row.get("岗位名称", "")).strip():
                    edited.loc[index, "岗位ID"] = make_id("JOB", str(row.get("岗位名称", "")), str(row.get("招聘负责人", "")))
                    edited.loc[index, "创建时间"] = timestamp
            edited["更新时间"] = timestamp
            merged = merge_edited_rows(jobs, edited, "岗位ID", JOB_COLUMNS)
            save_jobs(merged)
            st.success("当前视图中的岗位修改已保存。")
            st.rerun()
        with c2:
            download_csv_button("下载岗位台账CSV", jobs, "jobs.csv")


def render_resume_upload(jobs: pd.DataFrame, candidates: pd.DataFrame) -> None:
    ready, status_message = openai_readiness()
    render_header(
        "简历批量上传与评估",
        "按岗位上传简历，系统会保存原文件、提取文本，并生成匹配度评分和推荐结论。",
        [("AI评估已启用" if ready else "规则评分兜底", "green" if ready else "amber"), (f"候选人 {len(candidates)}", "gray")],
    )
    render_section_title("选择岗位", "先确认岗位信息，再批量上传简历。")
    ready, status_message = openai_readiness()
    if ready:
        st.success(f"AI评估已启用：{status_message}")
    else:
        st.warning(f"当前会使用规则评分：{status_message}")

    active_jobs = jobs[jobs["状态"].isin(["招聘中", "暂停"])].copy()
    if active_jobs.empty:
        render_empty_state("请先在“岗位需求管理”中创建岗位。")
        return

    job_labels = active_jobs.apply(lambda r: f"{r['岗位名称']}｜{r['招聘负责人']}｜{r['岗位ID']}", axis=1).tolist()
    selected_label = st.selectbox("选择岗位", job_labels)
    selected_job_id = selected_label.rsplit("｜", 1)[-1]
    job = active_jobs[active_jobs["岗位ID"].eq(selected_job_id)].iloc[0]
    job_candidate_count = int(candidates["岗位ID"].eq(selected_job_id).sum()) if not candidates.empty else 0
    job_badges = "".join(
        [
            badge_html(job.get("状态"), tone_for_status(job.get("状态"))),
            badge_html(job.get("优先级"), tone_for_status(job.get("优先级"))),
            badge_html(f"已上传 {job_candidate_count} 份", "gray"),
        ]
    )
    render_html(
        f"""
        <div class="flat-panel">
          <div class="list-item-title">{h(job.get("岗位名称"))}</div>
          <div class="badge-row">{job_badges}</div>
          <div class="compact-text">
            招聘负责人：{h(job.get("招聘负责人"))} ｜ 业务负责人：{h(job.get("业务负责人"))} ｜ 地点：{h(job.get("工作地点"))} ｜ 薪资：{h(job.get("薪资范围"))} ｜ HC：{h(job.get("招聘人数"))}
          </div>
        </div>
        """
    )
    with st.expander("查看岗位JD与任职要求", expanded=False):
        st.markdown(f"**岗位JD**\n\n{display_text(job.get('JD'), '暂无岗位JD')}")
        st.markdown(f"**任职要求**\n\n{display_text(job.get('任职要求'), '暂无任职要求')}")

    render_section_title("上传简历", "支持 PDF、DOCX、TXT、MD；扫描版 PDF 可能无法提取文本。")
    with st.form("resume_upload_form", clear_on_submit=True):
        source = st.text_input("候选人来源", value="批量上传")
        uploaded_files = st.file_uploader(
            "上传简历文件",
            type=["pdf", "docx", "txt", "md"],
            accept_multiple_files=True,
            help="支持 PDF、DOCX、TXT、MD。扫描版PDF可能无法提取文本。",
        )
        submitted = st.form_submit_button("上传并生成评估", type="primary", use_container_width=True)

    if submitted:
        if not uploaded_files:
            st.warning("请至少上传一份简历。")
            return

        job_dir = RESUME_DIR / safe_filename(str(job["岗位名称"])) / now_local().strftime("%Y%m%d")
        job_dir.mkdir(parents=True, exist_ok=True)
        new_records = []
        failed_files = []
        progress = st.progress(0, text="正在解析简历并生成评估...")
        for index, file in enumerate(uploaded_files, start=1):
            saved_name = f"{now_local().strftime('%H%M%S')}_{safe_filename(file.name)}"
            target = job_dir / saved_name
            file_bytes = file.getvalue()
            target.write_bytes(file_bytes)

            text = extract_resume_text(target)
            candidate_name = extract_candidate_name(text, file.name)
            result = evaluate_resume(text, job)
            timestamp = now_text()
            candidate_id = make_id("CAN", candidate_name, str(job["岗位ID"]))
            try:
                resume_ref = persist_resume_file(file_bytes, file.name, job, candidate_id, target)
            except Exception as exc:
                failed_files.append(f"{file.name}：{exc}")
                continue
            new_records.append(
                {
                    "候选人ID": candidate_id,
                    "姓名": candidate_name,
                    "岗位ID": job["岗位ID"],
                    "岗位名称": job["岗位名称"],
                    "招聘负责人": job["招聘负责人"],
                    "阶段": "简历筛选",
                    "来源": source.strip() or "批量上传",
                    "简历文件": resume_ref,
                    "匹配度评分": str(result["score"]),
                    "推荐结论": result["recommendation"],
                    "核心优势": result["strengths"],
                    "主要风险": result["risks"],
                    "评估摘要": result["summary"],
                    "评估方式": result["method"],
                    "提取文本": text[:6000],
                    "上传时间": timestamp,
                    "更新时间": timestamp,
                }
            )
            progress.progress(index / len(uploaded_files), text=f"已处理 {index}/{len(uploaded_files)}")

        progress.empty()
        if failed_files:
            st.warning("以下文件未成功保存，其他文件不受影响：")
            st.write("\n".join(failed_files))

        if not new_records:
            st.error("本次没有成功保存的候选人记录，请检查 Supabase Storage 配置后重试。")
            return

        updated = pd.concat([candidates, pd.DataFrame(new_records)], ignore_index=True)
        with st.spinner("正在保存候选人记录..."):
            save_candidates(updated)
        st.success(f"已完成 {len(new_records)} 份简历上传与评估。")
        result_items = []
        for record in new_records[:8]:
            score_class = score_style(str(record.get("匹配度评分", "")))
            result_items.append(
                f"""
                <div class="list-item">
                  <div class="candidate-head">
                    <div>
                      <div class="candidate-name">{h(record.get("姓名"))}</div>
                      <div class="list-item-meta">{h(record.get("岗位名称"))} ｜ {h(record.get("评估方式"))}</div>
                    </div>
                    <div class="{score_class}" style="font-size:22px;">{h(record.get("匹配度评分"))} 分</div>
                  </div>
                  <div class="badge-row">{badge_html(record.get("推荐结论"), tone_for_status(record.get("推荐结论")))}</div>
                  <div class="compact-text">核心优势：{h(record.get("核心优势"))}</div>
                  <div class="compact-text">主要风险：{h(record.get("主要风险"))}</div>
                </div>
                """
            )
        render_html(f'<div class="item-list">{"".join(result_items)}</div>')
        if len(new_records) > 8:
            st.caption(f"已展示前 8 条，本次共保存 {len(new_records)} 条。")

    render_section_title("按岗位下载简历", "从 Supabase Storage 或本地临时目录读取可下载文件。")
    selected_download_label = st.selectbox("选择需要下载简历的岗位", job_labels, key="download_job")
    selected_download_id = selected_download_label.rsplit("｜", 1)[-1]
    job_candidates = candidates[candidates["岗位ID"].eq(selected_download_id)].copy()
    if job_candidates.empty:
        render_empty_state("该岗位暂无已上传简历。")
    else:
        download_table = job_candidates[["姓名", "阶段", "匹配度评分", "推荐结论", "简历文件", "上传时间"]].rename(
            columns={"上传时间": "上传时间（北京时间）"}
        )
        st.dataframe(
            download_table,
            use_container_width=True,
            hide_index=True,
            height=table_height(job_candidates, minimum=220, maximum=420),
        )
        download_resume_zip_button("下载该岗位全部简历ZIP", job_candidates, f"resumes_{selected_download_id}.zip")


def score_style(score: str) -> str:
    value = as_int(score)
    if value >= 80:
        return "score-strong"
    if value >= 60:
        return "score-mid"
    return "score-low"


def render_candidates(candidates: pd.DataFrame, jobs: pd.DataFrame) -> None:
    render_header(
        "候选人库",
        "筛选候选人、查看评估详情、维护招聘阶段，并按当前筛选结果打包下载简历。",
        [(f"候选人 {len(candidates)}", "gray"), (f"岗位 {len(jobs)}", "gray")],
    )
    render_section_title("候选人筛选", "按岗位、阶段、推荐结论和匹配分数快速定位候选人。")
    if candidates.empty:
        render_empty_state("暂无候选人。请先上传简历。")
        return

    c1, c2, c3, c4 = st.columns([1, 1, 1, 1.2])
    job_filter = c1.selectbox("岗位", ["全部"] + sorted(candidates["岗位名称"].dropna().unique().tolist()))
    rec_filter = c2.selectbox("推荐结论", ["全部"] + RECOMMEND_LEVELS)
    stage_filter = c3.selectbox("阶段", ["全部"] + PIPELINE_STAGES)
    score_range = c4.slider("匹配分数", 0, 100, (0, 100))

    filtered = candidates.copy()
    filtered_scores = pd.to_numeric(filtered["匹配度评分"], errors="coerce").fillna(0).astype(int)
    filtered = filtered[(filtered_scores >= score_range[0]) & (filtered_scores <= score_range[1])]
    if job_filter != "全部":
        filtered = filtered[filtered["岗位名称"].eq(job_filter)]
    if rec_filter != "全部":
        filtered = filtered[filtered["推荐结论"].eq(rec_filter)]
    if stage_filter != "全部":
        filtered = filtered[filtered["阶段"].eq(stage_filter)]
    filtered = filtered.copy()
    filtered["_score"] = pd.to_numeric(filtered["匹配度评分"], errors="coerce").fillna(0).astype(int)
    filtered = filtered.sort_values("_score", ascending=False)

    m1, m2, m3, m4 = st.columns(4)
    score_mean = filtered["_score"].mean() if not filtered.empty else None
    with m1:
        render_metric_card("当前结果", len(filtered), f"全部候选人 {len(candidates)}")
    with m2:
        render_metric_card("平均分", f"{score_mean:.1f}" if score_mean is not None and pd.notna(score_mean) else "-", "当前筛选结果")
    with m3:
        render_metric_card("推荐及以上", int(filtered["推荐结论"].isin(["强烈推荐", "推荐"]).sum()), "优先推进对象")
    with m4:
        render_metric_card("待推进", int(filtered["阶段"].isin(["简历筛选", "初筛通过", "面试中"]).sum()), "仍在流程中")

    render_section_title("候选人列表", "列表按匹配分数从高到低排序。")
    if filtered.empty:
        render_empty_state("当前筛选条件下暂无候选人。")
    else:
        table = filtered[
            [
                "姓名",
                "岗位名称",
                "招聘负责人",
                "阶段",
                "匹配度评分",
                "推荐结论",
                "评估方式",
                "核心优势",
                "主要风险",
                "上传时间",
            ]
        ].copy()
        table["匹配度评分"] = pd.to_numeric(table["匹配度评分"], errors="coerce").fillna(0).astype(int)
        table = table.rename(columns={"上传时间": "上传时间（北京时间）"})
        st.dataframe(
            table,
            use_container_width=True,
            hide_index=True,
            height=table_height(table),
            column_config={
                "匹配度评分": st.column_config.ProgressColumn("匹配度评分", min_value=0, max_value=100),
                "核心优势": st.column_config.TextColumn("核心优势", width="large"),
                "主要风险": st.column_config.TextColumn("主要风险", width="large"),
            },
        )

    c4, c5 = st.columns([1, 1])
    with c4:
        download_resume_zip_button("下载当前筛选简历ZIP", filtered, "filtered_resumes.zip")
    with c5:
        download_resume_zip_button("下载全部简历ZIP", candidates, "all_resumes.zip")

    if filtered.empty:
        return

    render_section_title("评估详情", "查看单个候选人的摘要、风险和原始提取文本。")
    selected_id = st.selectbox(
        "选择候选人",
        filtered["候选人ID"].tolist(),
        format_func=lambda cid: f"{filtered[filtered['候选人ID'].eq(cid)].iloc[0]['姓名']}｜{filtered[filtered['候选人ID'].eq(cid)].iloc[0]['岗位名称']}",
    )
    row = filtered[filtered["候选人ID"].eq(selected_id)].iloc[0]
    badges = "".join(
        [
            badge_html(row.get("阶段"), tone_for_status(row.get("阶段"))),
            badge_html(row.get("推荐结论"), tone_for_status(row.get("推荐结论"))),
            badge_html(row.get("评估方式"), "gray"),
        ]
    )
    render_html(
        f"""
        <div class="candidate-card">
          <div class="candidate-head">
            <div>
              <div class="candidate-name">{h(row.get("姓名"))}</div>
              <div class="list-item-meta">{h(row.get("岗位名称"))} ｜ 招聘负责人：{h(row.get("招聘负责人"))} ｜ 来源：{h(row.get("来源"))}</div>
            </div>
            <div class="{score_style(row.get("匹配度评分"))}" style="font-size:26px;">{h(row.get("匹配度评分"))} 分</div>
          </div>
          <div class="badge-row">{badges}</div>
          <div class="compact-text" style="margin-top:12px;"><b>核心优势：</b>{h(row.get("核心优势"))}</div>
          <div class="compact-text"><b>主要风险：</b>{h(row.get("主要风险"))}</div>
          <div class="compact-text"><b>评估摘要：</b>{h(row.get("评估摘要"))}</div>
        </div>
        """
    )
    file_bytes, source_name = read_resume_file_bytes(str(row.get("简历文件", "")))
    if file_bytes:
        st.download_button(
            "下载该候选人简历",
            data=file_bytes,
            file_name=source_name or f"{display_text(row.get('姓名'), 'candidate')}_resume",
            mime=mimetypes.guess_type(source_name)[0] or "application/octet-stream",
            use_container_width=True,
        )
    with st.expander("查看提取出的简历文本", expanded=False):
        st.text(row["提取文本"] or "未能提取文本。")

    with st.expander("候选人台账维护", expanded=False):
        job_options = sorted(jobs["岗位名称"].dropna().unique().tolist()) if not jobs.empty else []
        candidate_column_config = {
            "阶段": st.column_config.SelectboxColumn("阶段", options=PIPELINE_STAGES, required=True),
            "推荐结论": st.column_config.SelectboxColumn("推荐结论", options=RECOMMEND_LEVELS, required=True),
            "匹配度评分": st.column_config.NumberColumn("匹配度评分", min_value=0, max_value=100, step=1),
            "提取文本": st.column_config.TextColumn("提取文本", width="large"),
        }
        if job_options:
            candidate_column_config["岗位名称"] = st.column_config.SelectboxColumn("岗位名称", options=job_options)

        edited = st.data_editor(
            candidates,
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            height=table_height(candidates, minimum=300, maximum=620),
            column_config=candidate_column_config,
        )
        if st.button("保存候选人台账修改", type="primary", use_container_width=True):
            edited["更新时间"] = now_text()
            save_candidates(edited)
            st.success("候选人台账已保存。")
            st.rerun()


def main() -> None:
    ensure_storage()
    jobs = load_jobs()
    candidates = load_candidates()
    persisted, storage_message = supabase_status()
    st.sidebar.markdown("### AI招聘管理平台")
    st.sidebar.caption("璞康招聘运营工作台")
    page = st.sidebar.radio(
        "功能导航",
        ["总览", "岗位需求管理", "简历批量上传与评估", "候选人库"],
    )
    st.sidebar.markdown("---")
    if persisted:
        st.sidebar.success(storage_message)
    else:
        st.sidebar.warning(storage_message)
    st.sidebar.caption(f"岗位：{len(jobs)} ｜ 候选人：{len(candidates)}")

    if page == "总览":
        render_overview(jobs, candidates)
    elif page == "岗位需求管理":
        render_job_management(jobs)
    elif page == "简历批量上传与评估":
        render_resume_upload(jobs, candidates)
    else:
        render_candidates(candidates, jobs)


if __name__ == "__main__":
    main()
