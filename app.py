import io
import html
import re
from datetime import datetime, date
from collections import defaultdict

import pandas as pd
import streamlit as st


# ============================================================
# Project设置
# ============================================================

# Cainiao-COE is tracked as a separate project.
# It is included in project/monthly totals but excluded from PANDAN.
PROJECT_ORDER = [
    'LAZADA',
    'COMONE_DIRECT',
    'COMONE_PANDAN',
    'TAOBAO',
    'PDD',
    'PDD_SPX',
    'CAINIAO_COM',
    'CAINIAO_COE'
]


# 可以正常计入 PANDAN 的Project
PANDAN_PROJECTS = {
    'COMONE_PANDAN',
    'TAOBAO',
    'PDD',
    'CAINIAO_COM',
    'TEMU'
}


# 第三方拆柜识别关键词
VENDORS = [
    'EZBUY'
]


DISPLAY = {
    'LAZADA': 'LAZADA',
    'COMONE_DIRECT': 'COMONE 直达',
    'COMONE_PANDAN': 'COMONE PANDAN',
    'TAOBAO': 'TAOBAO',
    'PDD': 'PDD',
    'PDD_SPX': 'PDD-SPX',
    'CAINIAO_COM': 'CAINIAO-COM',
    'CAINIAO_COE': 'CAINIAO-COE',
    'PDD-COE': 'PDD-COE',
    'PDD-YJD': 'PDD-YJD',
    'TEMU': 'TEMU',
    'DDU/AJ': 'DDU/AJ'
}


def project_display(project):
    return DISPLAY.get(project, str(project).replace('_', '-'))


# ============================================================
# 周次
# ============================================================

def week_no(d):

    if d.day <= 7:
        return 1

    if d.day <= 14:
        return 2

    if d.day <= 21:
        return 3

    if d.day <= 28:
        return 4

    return 5


# ============================================================
# 日期处理
# ============================================================

def parse_date(v):
    """Parse dates consistently as DD/MM/YYYY for text values.

    Excel-native datetime/date values are preserved as-is. Text dates using
    day-first separators (e.g. 12.01.2026, 12/01/2026, 12-01-2026)
    are explicitly interpreted as day/month/year. ISO strings such as
    2026-01-12 remain year-month-day. Numeric Excel serial dates are also
    supported. Invalid placeholders return None.
    """
    if v is None:
        return None

    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass

    if isinstance(v, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(v).to_pydatetime()

    # Numeric Excel serial date (avoid treating ordinary date strings as numbers).
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        try:
            if 1 <= float(v) <= 2958465:
                return (pd.Timestamp('1899-12-30') + pd.to_timedelta(float(v), unit='D')).to_pydatetime()
        except (ValueError, TypeError, OverflowError):
            return None
        return None

    text = str(v).strip()
    if not text or text.upper() in {'N.A.', 'NA', 'N/A', 'NONE', 'NAN', '-', '—', 'PAUSE', '/'}:
        return None

    # Preserve unambiguous ISO dates before applying day-first parsing.
    iso = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}:\d{2}(?::\d{2})?))?', text)
    if iso:
        try:
            year, month, day = map(int, iso.group(1, 2, 3))
            base = datetime(year, month, day)
            if iso.group(4):
                parts = [int(x) for x in iso.group(4).split(':')]
                base = base.replace(hour=parts[0], minute=parts[1], second=parts[2] if len(parts) > 2 else 0)
            return base
        except ValueError:
            return None

    # Explicit day-first numeric dates: D/M/YYYY, D.M.YYYY, D-M-YYYY.
    m = re.fullmatch(r'(\d{1,2})[./-](\d{1,2})[./-](\d{4})(?:\s+(.+))?', text)
    if m:
        day, month, year = map(int, m.group(1, 2, 3))
        try:
            base = datetime(year, month, day)
            if m.group(4):
                parsed_time = pd.to_datetime(m.group(4), errors='coerce')
                if not pd.isna(parsed_time):
                    base = base.replace(hour=parsed_time.hour, minute=parsed_time.minute,
                                        second=parsed_time.second, microsecond=parsed_time.microsecond)
            return base
        except ValueError:
            return None

    # ISO / year-first strings and textual month formats.
    try:
        parsed = pd.to_datetime(text, errors='coerce', dayfirst=True)
        if not pd.isna(parsed):
            return parsed.to_pydatetime()
    except (ValueError, TypeError, OverflowError):
        pass

    # Some sheets store Excel serials as numeric text.
    try:
        serial = float(text)
        if 1 <= serial <= 2958465:
            return (pd.Timestamp('1899-12-30') + pd.to_timedelta(serial, unit='D')).to_pydatetime()
    except (ValueError, TypeError, OverflowError):
        pass

    return None


# ============================================================
# Project判断
# ============================================================

def normalize_project_text(value):
    """Normalize platform/reference text so COE is not lost because of
    whitespace, non-breaking spaces, or different dash characters."""
    if value is None or pd.isna(value):
        return ''
    text = str(value).replace('\u00a0', ' ').strip().upper()
    # Normalize common Unicode dash variants to ASCII hyphen.
    for dash in ('–', '—', '‑', '﹘', '﹣', '－'):
        text = text.replace(dash, '-')
    text = re.sub(r'\s+', ' ', text)
    return text


def project_key(platform, ref):

    p = normalize_project_text(platform)
    r = normalize_project_text(ref)


    # --------------------------------------------------------
    # COMONE
    # --------------------------------------------------------

    if p == 'COMONE':

        if re.search(
            r'DIRECT',
            r,
            re.I
        ):
            return 'COMONE_DIRECT'

        return 'COMONE_PANDAN'


    # --------------------------------------------------------
    # PDD-SPX
    #
    # 支持几种常见写法
    # --------------------------------------------------------

    if p in {
        'PDD-SPX',
        'PDD SPX',
        'PDD_SPX',
        'PDDSPX'
    }:

        return 'PDD_SPX'


    # --------------------------------------------------------
    # Cainiao：优先根据 Platform 判断；如果 Platform 是泛化的
    # CAINIAO，再从 Ref 中兜底识别 COM / COE。
    # --------------------------------------------------------

    if p in {'CAINIAO-COM', 'CAINIAO_COM', 'CAINIAO COM'}:
        return 'CAINIAO_COM'

    if p in {'CAINIAO-COE', 'CAINIAO_COE', 'CAINIAO COE'}:
        return 'CAINIAO_COE'

    if p in {'CAINIAO', 'CAINIAO.COM', 'CAINIAO/COE', 'CAINIAO/COM'}:
        if re.search(r'\bCOE\b', r):
            return 'CAINIAO_COE'
        if re.search(r'\bCOM\b', r):
            return 'CAINIAO_COM'

    # --------------------------------------------------------
    # 普通Project
    # --------------------------------------------------------

    mapping = {
        'DDU/ AJ': 'DDU/AJ',
        'LAZADA': 'LAZADA',
        'TAOBAO': 'TAOBAO',
        'PDD': 'PDD',
    }

    known = mapping.get(p)
    if known:
        return known

    # Automatically create a separate project category for any new Platform
    # value (e.g. PDD-COE, TEMU, or a future project) instead of dropping it.
    # Normalize separators so PDD COE / PDD_COE / PDD-COE share one category.
    if p and p not in {'NAN', 'NONE', 'NULL', 'N/A', 'NA', '-'}:
        return re.sub(r'-+', '-', re.sub(r'[\s_]+', '-', p)).strip('-') or None
    return None


# ============================================================
# 判断是否 EZBUY 第三方
# ============================================================

def is_ezbuy(remarks):

    text = str(
        remarks
    )

    return bool(
        re.search(
            r'EZBUY',
            text,
            re.I
        )
    )


def is_pandan_location(remarks):
    """Explicit warehouse marker: 21 Pandan means our PANDAN warehouse."""
    return bool(re.search(r'21\s*pandan', '' if remarks is None else str(remarks), re.I))


def is_direct_delivery(value):
    """DIRECT in the reference field means full-container delivery, not Pandan unstuffing."""
    return bool(re.search(r'\bDIRECT\b', '' if value is None else str(value), re.I))


def is_unstuff_deliver_only(value):
    """Only the Cainiao B/L Ref / Other Ref field defines Pandan-only unstuffing."""
    return bool(re.search(r'UNSTUFF\s*&\s*DELIVER\s*ONLY\s*(?:20FT|40FT)', '' if value is None else str(value), re.I))


# ============================================================
# 判断是否 ICA RED SEAL
# ============================================================

def is_ica_red_seal(remarks):

    text = str(
        remarks
    )

    return bool(
        re.search(
            r'ICA\s*RED\s*SEAL',
            text,
            re.I
        )
    )


# ============================================================
# 读取 Overall
# ============================================================

def read_overall(file_bytes):

    return pd.read_excel(
        io.BytesIO(file_bytes),
        sheet_name='Overall',
        header=0
    )


# ============================================================
# 数据分析
# ============================================================

def analyze(df):

    required = [

        'Platform',

        'Container No.',

        'Cainiao B/L Ref/ Other Ref',

        'Gate Out Date',

        'Unstuffing Date',

        'Remarks For Container'

    ]


    missing = [

        c
        for c in required
        if c not in df.columns

    ]


    if missing:

        raise ValueError(
            'Missing required columns in the Overall sheet: '
            +
            ', '.join(missing)
        )


    # --------------------------------------------------------
    # Project / 周 / 柜号
    # --------------------------------------------------------

    project_week = defaultdict(set)


    # --------------------------------------------------------
    # 第三方 / 月 / 柜号
    # --------------------------------------------------------

    third_month = defaultdict(set)


    # --------------------------------------------------------
    # 第三方 / 周 / 柜号
    # --------------------------------------------------------

    third_week = defaultdict(set)


    # --------------------------------------------------------
    # Explicit PANDAN warehouse marker / 月 / 周 / 柜号
    # --------------------------------------------------------

    pandan_location_week = defaultdict(set)

    # DIRECT full-container deliveries / 月 / 周 / 柜号
    direct_delivery_week = defaultdict(set)

    # PDD handled by EZBUY / 月 / 周 / 柜号
    pdd_ezbuy_week = defaultdict(set)

    # PANDAN ONLY UNSTUFF / 月 / 周 / 柜号
    pandan_only_week = defaultdict(set)


    # --------------------------------------------------------
    # EZBUY Third-Party / 月 / Project / 柜号
    #
    # 用于报告中列出具体 EZBUY 柜号及Project
    # --------------------------------------------------------

    third_project_month = defaultdict(set)


    # --------------------------------------------------------
    # ICA / Project / 月 / 柜号
    # --------------------------------------------------------

    ica_project_month = defaultdict(set)


    # --------------------------------------------------------
    # ICA / 月 / 全部柜号
    # --------------------------------------------------------

    ica_month = defaultdict(set)


    # --------------------------------------------------------
    # 无法归类的 ICA
    # --------------------------------------------------------

    ica_unassigned_month = defaultdict(set)


    months = set()


    # ========================================================
    # 逐行读取 Excel
    # ========================================================

    for _, row in df.iterrows():

        platform = str(
            row.get(
                'Platform',
                ''
            )
        ).strip()


        container = str(
            row.get(
                'Container No.',
                ''
            )
        ).strip()


        # 没有柜号跳过

        if (
            not container
            or
            container.lower() == 'nan'
        ):

            continue


        # ----------------------------------------------------
        # 日期
        #
        # 优先 Unstuffing Date
        # 没有则使用 Gate Out Date
        # ----------------------------------------------------

        d = (

            parse_date(
                row.get(
                    'Unstuffing Date'
                )
            )

            or

            parse_date(
                row.get(
                    'Gate Out Date'
                )
            )

        )


        # 只统计 2026

        if (
            not d
            or
            d.year != 2026
        ):

            continue


        mk = (
            f'{d.year:04d}-{d.month:02d}'
        )

        wk = week_no(d)

        months.add(mk)


        # ----------------------------------------------------
        # Remarks
        # ----------------------------------------------------

        remarks = str(
            row.get(
                'Remarks For Container',
                ''
            )
        )
        ref_value = row.get('Cainiao B/L Ref/ Other Ref', '')

        # Business type comes from Cainiao B/L Ref / Other Ref (G column).
        # DIRECT means full-container delivery; do not infer Pandan unstuffing.
        if is_direct_delivery(ref_value):
            direct_delivery_week[(mk, wk)].add(container)

        # PANDAN ONLY UNSTUFF is identified ONLY from the service/reference field.
        # It is a Pandan self-unstuffing job, not DDU UNSTUFF or customs clearance.
        if is_unstuff_deliver_only(ref_value):
            pandan_only_week[(mk, wk)].add(container)

        # An explicit 21 Pandan address always confirms unstuffing
        # at our PANDAN warehouse, regardless of Platform / ICA tag.
        if is_pandan_location(remarks):
            pandan_location_week[(mk, wk)].add(container)


        # ----------------------------------------------------
        # ICA
        # ----------------------------------------------------

        ica = is_ica_red_seal(
            remarks
        )


        if ica:

            # ICA 总柜号
            ica_month[
                mk
            ].add(
                container
            )


        # ----------------------------------------------------
        # Project
        # ----------------------------------------------------

        project = project_key(

            platform,

            row.get(
                'Cainiao B/L Ref/ Other Ref',
                ''
            )

        )


        # ----------------------------------------------------
        # 如果Project无法识别
        # ----------------------------------------------------

        if not project:

            if ica:

                ica_unassigned_month[
                    mk
                ].add(
                    container
                )

            continue


        # ----------------------------------------------------
        # Project每周统计
        # ----------------------------------------------------

        project_week[
            (
                mk,
                wk,
                project
            )
        ].add(
            container
        )


        # ----------------------------------------------------
        # ICA Project统计
        # ----------------------------------------------------

        if ica:

            ica_project_month[
                (
                    mk,
                    project
                )
            ].add(
                container
            )


        # ----------------------------------------------------
        # EZBUY 第三方
        #
        # 只要 Remarks For Container 包含 EZBUY，
        # 就代表这containers were handled by EZBUY for third-party unstuffing.
        #
        # EZBUY 柜：
        # 1. 计入Overall Total
        # 2. 计入原Project数量
        # 3. 计入第三方拆柜数量
        # 4. 不计入 PANDAN 拆柜数量
        # ----------------------------------------------------

        if is_ezbuy(remarks):

            third_month[
                (
                    mk,
                    'EZBUY'
                )
            ].add(
                container
            )


            third_week[
                (
                    mk,
                    wk,
                    'EZBUY'
                )
            ].add(
                container
            )
            if project == 'PDD':
                pdd_ezbuy_week[(mk, wk)].add(container)


            # 保存 EZBUY 柜号 + Project
            third_project_month[
                (
                    mk,
                    project
                )
            ].add(
                container
            )


    return (

        project_week,

        third_month,

        third_week,

        pandan_location_week,

        direct_delivery_week,

        pdd_ezbuy_week,

        pandan_only_week,

        third_project_month,

        ica_project_month,

        ica_month,

        ica_unassigned_month,

        sorted(
            months,
            reverse=True
        )

    )


# ============================================================
# 月度指标 / 环比
# ============================================================

def monthly_metrics(mk, pw, tw, project_order=None, pandan_location_week=None, direct_delivery_week=None):
    month_pandan = 0
    month_overall = 0
    project_order = project_order or PROJECT_ORDER
    for w in range(1, 6):
        counts = {p: len(pw.get((mk, w, p), set())) for p in project_order}
        third_containers = tw.get((mk, w, 'EZBUY'), set())
        pandan_containers = set()
        for p in PANDAN_PROJECTS:
            pandan_containers.update(pw.get((mk, w, p), set()))
        pandan_containers -= third_containers
        # G-column DIRECT is a full-container delivery, not Pandan unstuffing.
        if direct_delivery_week:
            pandan_containers -= direct_delivery_week.get((mk, w), set())
        # Explicit 21 Pandan address takes precedence over project rules
        # and EZBUY exclusion: it confirms the actual warehouse location.
        if pandan_location_week:
            pandan_containers.update(pandan_location_week.get((mk, w), set()))
        month_pandan += len(pandan_containers)
        month_overall += sum(counts.values())
    return month_pandan, month_overall

def format_pct_change(current, previous):
    if previous in (None, 0):
        return {'text': '—', 'class': 'flat'}

    change = (current - previous) / previous * 100

    if change > 0:
        return {
            'text': f'↑ +{change:.1f}%',
            'class': 'up'
        }

    if change < 0:
        return {
            'text': f'↓ {change:.1f}%',
            'class': 'down'
        }

    return {
        'text': '→ 0.0%',
        'class': 'flat'
    }


# ============================================================
# COE 数据校验
# ============================================================

def coe_validation(df):
    """Return raw vs recognized Cainiao-COE counts for troubleshooting."""
    if 'Platform' not in df.columns:
        return 0, 0

    raw_mask = df['Platform'].apply(
        lambda v: normalize_project_text(v) in {
            'CAINIAO-COE', 'CAINIAO_COE', 'CAINIAO COE'
        }
    )
    raw_count = int(raw_mask.sum())

    recognized = 0
    for _, row in df.loc[raw_mask].iterrows():
        if project_key(row.get('Platform', ''), row.get('Cainiao B/L Ref/ Other Ref', '')) == 'CAINIAO_COE':
            recognized += 1

    return raw_count, recognized


# ============================================================
# HTML 报告
# ============================================================

def build_html(df):

    (

        pw,

        tm,

        tw,

        pandan_location_week,

        direct_delivery_week,

        pdd_ezbuy_week,

        pandan_only_week,

        tpm,

        ipm,

        im,

        iu,

        months

    ) = analyze(df)

    # Keep the established project order, then append every newly detected
    # Platform category alphabetically. This makes new projects visible in
    # weekly, monthly, YTD, ICA and third-party breakdowns automatically.
    discovered_projects = {
        project
        for (_, _, project) in pw.keys()
        if project not in PROJECT_ORDER
    }
    project_order = list(PROJECT_ORDER) + sorted(discovered_projects)

    out = []

    monthly_summary = {
        mk: monthly_metrics(mk, pw, tw, project_order, pandan_location_week, direct_delivery_week)
        for mk in months
    }


    out.append(
        '''
<!doctype html>

<html lang="zh-CN">

<head>

<meta charset="UTF-8">

<meta
    name="viewport"
    content="width=device-width, initial-scale=1.0"
>

<title>Cargo Operations Dashboard</title>


<style>


body{

    margin:0;

    padding:24px;

    font-family:
        'Segoe UI',
        'Microsoft YaHei',
        sans-serif;

    background:#f3f8fd;

    color:#1f2b34;

}


.wrap{

    max-width:1450px;

    margin:0 auto;

}


.hero,
.month{

    background:#fff;

    border:1px solid #d8e6f3;

    border-radius:18px;

    padding:18px;

    box-shadow:
        0 10px 20px
        rgba(54,98,145,.08);

    margin-bottom:16px;

}


.hero h1{

    margin:0 0 8px;

    font-size:30px;

}


.hero p{

    margin:0;

    color:#5e7083;

    font-size:14px;

    line-height:1.7;

}


.summary{

    display:grid;

    grid-template-columns:
        repeat(6,minmax(0,1fr));

    gap:10px;

    margin:14px 0 8px;

}


.pill{

    border-radius:12px;

    padding:10px 12px;

    border:1px solid #dbe8f4;

    background:#f8fbff;

}


.pill .label{

    font-size:12px;

    color:#5f7182;

}


.pill .value{

    font-size:24px;

    font-weight:700;

    color:#153a5b;

    margin-top:4px;

}


.pill.pandan{

    background:#eaf4ff;

    border-color:#cfe3fb;

}


.pill.total{

    background:#dcecff;

    border-color:#bad6f7;

}


.pill.third{

    background:#edf8f1;

    border-color:#cfe9d7;

}


.pill.ica{

    background:#f6faf8;

    border-color:#d6eadf;

}


.grid{

    display:grid;

    grid-template-columns:
        1.5fr .9fr;

    gap:16px;

    margin-top:12px;

}


.stack{

    display:grid;

    gap:12px;

}


.card{

    background:#fff;

    border:1px solid #dbe8f4;

    border-radius:12px;

    padding:12px;

}


table{

    width:100%;

    border-collapse:collapse;

}


th,
td{

    border:1px solid #dbe8f4;

    padding:7px 8px;

    text-align:center;

    font-size:12.5px;

}


th{

    background:#eef6ff;

}


.rowTotal td{

    font-weight:700;

    background:#f1f7fd;

}


.mono{

    white-space:nowrap;

}


.small{

    font-size:12px;

    color:#627485;

}


.h3{

    margin:0 0 6px;

    font-size:16px;

}


.pandanCell{

    background:#dceeff;

    font-weight:700;

    color:#1f4e79;

}


.totalCell{

    background:#c7e3ff;

    font-weight:700;

    color:#18456b;

}


.ica-list{

    margin-top:10px;

    border-top:1px solid #dbe8f4;

    padding-top:8px;

}


.ica-item{

    padding:7px 9px;

    margin:4px 0;

    background:#f7fbf9;

    border:1px solid #dcece3;

    border-radius:7px;

    font-family:
        'Consolas',
        'Courier New',
        monospace;

    font-size:13px;

    font-weight:600;

    color:#24583a;

    text-align:left;

}


.ica-project{

    font-size:11px;

    color:#627485;

    margin-left:8px;

    font-family:
        'Segoe UI',
        'Microsoft YaHei',
        sans-serif;

}


.ica-count{

    display:inline-block;

    margin-left:6px;

    padding:2px 7px;

    border-radius:999px;

    background:#e1f1e8;

    color:#286043;

    font-size:11px;

}


.ica-warning{

    margin-top:10px;

    padding:8px 10px;

    border-radius:8px;

    background:#fff8e8;

    border:1px solid #f0dfaa;

    color:#7a5b13;

    font-size:12px;

    line-height:1.5;

}


.third-badge{

    display:inline-block;

    padding:2px 7px;

    margin-left:5px;

    border-radius:999px;

    background:#e7f4eb;

    color:#2d6b43;

    font-size:11px;

}


.third-list{

    margin-top:10px;

    border-top:1px solid #dbe8f4;

    padding-top:8px;

}


.third-item{

    padding:7px 9px;

    margin:4px 0;

    background:#f8fcf9;

    border:1px solid #dcece3;

    border-radius:7px;

    font-family:
        'Consolas',
        'Courier New',
        monospace;

    font-size:13px;

    font-weight:600;

    color:#285d3e;

    text-align:left;

}


.third-project{

    font-size:11px;

    color:#627485;

    margin-left:8px;

    font-family:
        'Segoe UI',
        'Microsoft YaHei',
        sans-serif;

}


.legend{

    display:flex;

    gap:12px;

    flex-wrap:wrap;

    margin-top:8px;

    font-size:12px;

    color:#627485;

}


.sw{

    width:10px;

    height:10px;

    border-radius:999px;

    display:inline-block;

}


 .mom{margin-top:12px;padding:12px;border:1px solid #dbe8f4;border-radius:12px;background:#f8fbff}
.mom-title{font-size:14px;font-weight:700;color:#294b68}
.mom-subtitle{margin-top:3px;font-size:11px;color:#6a7b8b}
.mom-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;margin-top:9px}
.mom-card{padding:10px 12px;border:1px solid #dbe8f4;border-radius:10px;background:#fff}
.mom-label{font-size:12px;color:#5f7182}
.mom-main{display:flex;align-items:baseline;gap:10px;margin-top:3px}
.mom-main > span:first-child{font-size:23px;font-weight:700;color:#153a5b}
.mom-change{font-size:14px;font-weight:700}
.mom-change.up{color:#16834a}
.mom-change.down{color:#c0392b}
.mom-change.flat{color:#71808f}
.mom-detail{margin-top:3px;font-size:11px;color:#7a8997}

/* YTD / annual overview */
.ytd-section{margin-top:14px;padding:14px 16px;border:1px solid #d8e6f3;border-radius:14px;background:#fff;box-shadow:0 6px 14px rgba(31,70,100,.05)}
.ytd-header{display:flex;justify-content:space-between;align-items:end;gap:10px;flex-wrap:wrap}
.ytd-title{font-size:17px;font-weight:800;color:#153a5b;margin:0}
.ytd-subtitle{font-size:10.5px;color:#71808f;margin-top:3px}
.ytd-kpis{display:grid;grid-template-columns:repeat(2,minmax(0,260px));justify-content:center;gap:10px;margin:10px auto 0}
.ytd-kpi{padding:10px 12px;border:1px solid #dbe8f4;border-radius:10px;background:#f8fbff;text-align:center}
.ytd-kpi-label{font-size:10px;color:#627485;text-transform:uppercase;letter-spacing:.04em}
.ytd-kpi-value{font-size:27px;font-weight:800;color:#153a5b;margin-top:2px;line-height:1.15}
.ytd-kpi-note{font-size:10px;color:#7a8997;margin-top:1px}
.ytd-table-wrap{overflow-x:auto;margin-top:14px}
.ytd-table{width:100%;border-collapse:collapse;min-width:850px}
.ytd-table th,.ytd-table td{padding:8px 9px;border-bottom:1px solid #e6eef5;text-align:right;font-size:11px;white-space:nowrap}
.ytd-table th:first-child,.ytd-table td:first-child{text-align:left}
.ytd-table th{background:#f4f8fb;color:#5f7182;font-weight:700}
.ytd-table td{color:#33495b}
.ytd-table .pandan-col{background:#f7fbf8;font-weight:700}
.ytd-table .total-col{background:#f4f8fc;font-weight:800;color:#153a5b}
.ytd-table .current-row td{background:#eef6fc;font-weight:700}
.ytd-table .ytd-row td{border-top:2px solid #cbddea;background:#f8fbff;font-weight:800;color:#153a5b}
.ytd-table .month-label{font-weight:700;color:#294b68}
.section-title{font-size:15px;font-weight:800;color:#294b68;margin:0}
@media (max-width:1180px){


    .grid{

        grid-template-columns:1fr;

    }


    .summary{

        grid-template-columns:
            repeat(2,minmax(0,1fr));

    }

    .mom-grid{
        grid-template-columns:1fr;
    }


}


@media (max-width:650px){

    body{

        padding:10px;

    }


    .summary{

        grid-template-columns:1fr;

    }


}


</style>

</head>


<body>

<div class="wrap">

'''
    )


    # ========================================================
    # 页面说明
    # ========================================================

    out.append(
        '''
<section class="hero">

<h1>
Cargo Operations Dashboard
</h1>

<p>

2026 data.

For all projects, if
<strong>Unstuffing Date</strong>
is unavailable, the report falls back to
<strong>Gate Out Date</strong>
for monthly and weekly classification.

<br>

<strong>PANDAN unstuffing rule:</strong>

The existing project-based PANDAN classification is retained.
In addition, if Remarks For Container contains <strong>21 Pandan</strong>
(including 21pandan / @21 pandan), the container is counted as unstuffed
at our PANDAN warehouse regardless of its project or ICA RED SEAL status.
PANDAN ONLY UNSTUFF is identified only when the reference field contains
<strong>UNSTUFF &amp; DELIVER ONLY 20FT / 40FT</strong>.
DDU UNSTUFF includes only COMONE PANDAN and LAZADA.

If the Remarks For Container field contains
<strong>EZBUY</strong>
the container is classified as third-party unstuffing.
It is still included in the overall and original project counts.
An explicit 21 Pandan address takes precedence for PANDAN warehouse counting.

<br>

<strong>ICA / RED SEAL:</strong>

If the Remarks For Container field contains
<strong>ICA RED SEAL</strong>
the container is automatically classified as an ICA container.

</p>

</section>

'''
    )

    # --------------------------------------------------------
    # Silent-failure guard: if the source contains COE rows but
    # none are recognized, show a clear warning instead of
    # silently producing a report without the COE column data.
    # --------------------------------------------------------
    raw_coe, recognized_coe = coe_validation(df)
    if raw_coe and recognized_coe == 0:
        out.append(f'''
<section class="month" style="border-color:#f0c36d;background:#fffaf0">
<div style="font-weight:700;color:#7a5b13">⚠ Cainiao-COE data check</div>
<div class="small" style="margin-top:5px">The uploaded Excel contains {raw_coe} CAINIAO-COE row(s), but none were recognized. Please check the Platform / reference values.</div>
</section>
''')


    # ========================================================
    # 2026 YTD Overview + Monthly Project Trend
    # ========================================================

    report_year = 2026
    year_months = [mk for mk in months if mk.startswith(f"{report_year}-")]

    annual_project_totals = {p: 0 for p in project_order}
    annual_month_rows = []
    annual_pandan_total = 0
    annual_overall_total = 0

    for ym in sorted(year_months):
        monthly_project_counts = {}
        for p in project_order:
            c = sum(len(pw.get((ym, w, p), set())) for w in range(1, 6))
            monthly_project_counts[p] = c
            annual_project_totals[p] += c

        pandan_value, overall_value = monthly_summary[ym]
        annual_pandan_total += pandan_value
        annual_overall_total += overall_value
        annual_month_rows.append((ym, monthly_project_counts, pandan_value, overall_value))

    latest_year_month = year_months[-1] if year_months else None
    latest_label = (
        pd.Timestamp(f"{latest_year_month}-01").strftime('%b %Y')
        if latest_year_month else 'No data'
    )

    annual_headers = ''.join(
        '<th class="%s">%s</th>' % (
            'pandan-col' if p == 'COMONE_PANDAN' else '',
            html.escape(project_display(p))
        )
        for p in project_order
    )

    annual_rows_html = []
    for ym, project_counts, pandan_value, overall_value in annual_month_rows:
        month_label = pd.Timestamp(f"{ym}-01").strftime('%b')
        current_cls = ' class="current-row"' if ym == latest_year_month else ''
        project_cells = ''.join(
            '<td class="%s">%s</td>' % (
                'pandan-col' if p == 'COMONE_PANDAN' else '',
                project_counts[p]
            )
            for p in project_order
        )
        annual_rows_html.append(
            f'<tr{current_cls}><td class="month-label">{month_label}</td>'
            f'{project_cells}'
            f'<td class="pandan-col">{pandan_value}</td>'
            f'<td class="total-col">{overall_value}</td></tr>'
        )

    annual_ytd_cells = ''.join(
        '<td class="%s">%s</td>' % (
            'pandan-col' if p == 'COMONE_PANDAN' else '',
            annual_project_totals[p]
        )
        for p in project_order
    )

    out.append(
        f'''
<section class="ytd-section">
    <div class="ytd-header">
        <div>
            <div class="ytd-title">2026 YTD Overview</div>
            <div class="ytd-subtitle">January 2026 to {latest_label} · Based on Unstuffing Date, with Gate Out Date as fallback</div>
        </div>
    </div>

    <div class="ytd-kpis">
        <div class="ytd-kpi">
            <div class="ytd-kpi-label">PANDAN Unstuffing</div>
            <div class="ytd-kpi-value">{annual_pandan_total:,}</div>
            <div class="ytd-kpi-note">containers YTD</div>
        </div>
        <div class="ytd-kpi">
            <div class="ytd-kpi-label">Overall Containers</div>
            <div class="ytd-kpi-value">{annual_overall_total:,}</div>
            <div class="ytd-kpi-note">containers YTD</div>
        </div>
    </div>

    <div style="margin-top:18px">
        <div class="section-title">2026 Monthly Trend</div>
        <div class="ytd-subtitle">Monthly container volume by project, plus PANDAN unstuffing and overall total.</div>
    </div>

    <div class="ytd-table-wrap">
        <table class="ytd-table">
            <thead>
                <tr>
                    <th>Month</th>
                    {annual_headers}
                    <th class="pandan-col">PANDAN</th>
                    <th class="total-col">Overall</th>
                </tr>
            </thead>
            <tbody>
                {''.join(annual_rows_html)}
                <tr class="ytd-row">
                    <td>YTD</td>
                    {annual_ytd_cells}
                    <td class="pandan-col">{annual_pandan_total}</td>
                    <td class="total-col">{annual_overall_total}</td>
                </tr>
            </tbody>
        </table>
    </div>
</section>
'''
    )


    # ========================================================
    # 月份
    # ========================================================

    for mk in months:

        y, m = map(
            int,
            mk.split('-')
        )


        # ----------------------------------------------------
        # 找出有数据的周
        # ----------------------------------------------------

        active = []


        for w in range(1, 6):

            project_count = sum(

                len(
                    pw[
                        (
                            mk,
                            w,
                            p
                        )
                    ]
                )

                for p in project_order

            )


            third_count = len(

                tw[
                    (
                        mk,
                        w,
                        'EZBUY'
                    )
                ]

            )


            if (
                project_count
                or third_count
                or pandan_location_week.get((mk, w), set())
            ):

                active.append(w)


        if not active:

            active = [1]


        # ----------------------------------------------------
        # 月度变量
        # ----------------------------------------------------

        month_pandan, month_overall = monthly_summary[mk]
        month_ddu_containers = set()
        for w in range(1, 6):
            month_ddu_containers.update(pw.get((mk, w, 'LAZADA'), set()))
            month_ddu_containers.update(pw.get((mk, w, 'COMONE_PANDAN'), set()))
        month_ddu = len(month_ddu_containers)
        month_pandan_only_containers = set().union(*(pandan_only_week.get((mk, w), set()) for w in range(1, 6)))
        month_pandan_only = len(month_pandan_only_containers)
        month_pdd_ezbuy = len(set().union(*(pdd_ezbuy_week.get((mk, w), set()) for w in range(1, 6))))

        current_month = pd.Timestamp(year=y, month=m, day=1)
        previous_month_date = current_month - pd.DateOffset(months=1)
        previous_mk = previous_month_date.strftime('%Y-%m')
        previous_metrics = monthly_summary.get(previous_mk)
        previous_pandan = previous_metrics[0] if previous_metrics else None
        previous_overall = previous_metrics[1] if previous_metrics else None
        pandan_change = format_pct_change(month_pandan, previous_pandan)
        overall_change = format_pct_change(month_overall, previous_overall)
        previous_label = (
            f'{previous_month_date.year}年{previous_month_date.month}月'
            if previous_metrics else 'No previous-month data'
        )

        month_third = len(

            tm.get(
                (
                    mk,
                    'EZBUY'
                ),
                set()
            )

        )


        # ICA 全部柜号

        month_ica_containers = sorted(

            im.get(
                mk,
                set()
            )

        )


        month_ica = len(
            month_ica_containers
        )


        rows = []


        totals = {

            p: 0

            for p in project_order

        }


        ps = []

        os = []

        ts = []


        # Only show project columns with at least one container this month.
        # This is a display-only filter; YTD totals and source project data remain intact.
        # Keep the requested project order. PDD-EZBUY is displayed as a
        # separate subset, so its count is removed from the PDD base column.
        preferred_order = [
            'COMONE_DIRECT', 'LAZADA', 'COMONE_PANDAN', 'TAOBAO', 'PDD',
            'PDD_SPX', 'PDD-COE', 'TEMU'
        ]
        remaining_projects = [p for p in project_order if p not in preferred_order and p != 'PDD']
        table_project_order = [p for p in preferred_order if p in project_order] + remaining_projects
        visible_project_order = [
            p for p in table_project_order
            if (sum(len(pw.get((mk, w, p), set())) for w in range(1, 6)) - (month_pdd_ezbuy if p == 'PDD' else 0)) > 0
        ]
        if month_pdd_ezbuy and 'PDD-EZBUY' not in visible_project_order:
            insert_at = visible_project_order.index('PDD') + 1 if 'PDD' in visible_project_order else len(visible_project_order)
            visible_project_order.insert(insert_at, 'PDD-EZBUY')
        visible_project_order += [x for x in ['DDU UNSTUFF', 'PANDAN ONLY UNSTUFF'] if (
            (month_ddu if x == 'DDU UNSTUFF' else month_pandan_only) > 0
        )]

        # ====================================================
        # 每周统计
        # ====================================================

        for w in active:


            counts = {

                p: len(
                    pw[
                        (
                            mk,
                            w,
                            p
                        )
                    ]
                )

                for p in project_order

            }


            # PDD-EZBUY is shown as its own column, not double-counted in PDD.
            counts['PDD'] = max(0, counts.get('PDD', 0) - len(pdd_ezbuy_week.get((mk, w), set())))

            # 月度累计
            for p in project_order:
                totals[p] += counts[p]


            # ------------------------------------------------
            # EZBUY 第三方
            # ------------------------------------------------

            third_containers = tw[
                (
                    mk,
                    w,
                    'EZBUY'
                )
            ]


            third = len(
                third_containers
            )


            # ------------------------------------------------
            # PANDAN
            #
            # 这里按照“逐柜判断”的业务规则计算。
            #
            # 只有以下Project可以属于 PANDAN：
            #
            # COMONE PANDAN
            # TAOBAO
            # PDD
            # CAINIAO-COM
            #
            # 然后排除实际交给 EZBUY 的柜子。
            #
            # 因此：
            #
            # PDD + EZBUY
            #     → 不计 PANDAN
            #
            # PDD-SPX
            #     → 从Project层面就不属于 PANDAN
            #
            # LAZADA
            #     → 从Project层面就不属于 PANDAN
            #
            # COMONE 直达
            #     → 从Project层面就不属于 PANDAN
            # ------------------------------------------------

            pandan_containers = set()


            for p in PANDAN_PROJECTS:

                pandan_containers.update(

                    pw[
                        (
                            mk,
                            w,
                            p
                        )
                    ]

                )


            # EZBUY 柜即使属于 PDD / TAOBAO /
            # CAINIAO-COM / COMONE PANDAN，
            # 也不是 PANDAN 仓库拆柜，所以排除。

            pandan_containers -= third_containers
            # G-column DIRECT means full-container delivery; exclude it from inferred Pandan.
            pandan_containers -= direct_delivery_week.get((mk, w), set())
            # Explicit 21 Pandan address confirms our warehouse location,
            # regardless of project type or ICA / EZBUY remarks.
            pandan_containers.update(
                pandan_location_week.get((mk, w), set())
            )


            pandan = len(
                pandan_containers
            )
            ddu_week_containers = set(pw.get((mk, w, 'LAZADA'), set()))
            ddu_week_containers.update(pw.get((mk, w, 'COMONE_PANDAN'), set()))
            ddu_week = len(ddu_week_containers)
            pandan_only_week_count = len(pandan_only_week.get((mk, w), set()))
            pdd_ezbuy_week_count = len(pdd_ezbuy_week.get((mk, w), set()))


            # ------------------------------------------------
            # Overall Total
            # ------------------------------------------------

            # Overall remains the original project total; PDD-EZBUY is a
            # display-only split of PDD and must not reduce Overall.
            overall = sum(len(pw.get((mk, w, p), set())) for p in project_order)


            # 月度指标已预先计算，用于保持环比与月度Total一致。


            # ------------------------------------------------
            # 日期
            # ------------------------------------------------

            start = (
                1
                +
                (
                    w - 1
                ) * 7
            )


            end = min(

                (
                    pd.Timestamp(
                        year=y,
                        month=m,
                        day=1
                    )
                    +
                    pd.offsets.MonthEnd(0)
                ).day,

                start + 6

            )


            # ------------------------------------------------
            # Project单元格
            # ------------------------------------------------

            cell_values = []
            for p in visible_project_order:
                if p == 'PDD-EZBUY':
                    value = pdd_ezbuy_week_count
                elif p == 'DDU UNSTUFF':
                    value = ddu_week
                elif p == 'PANDAN ONLY UNSTUFF':
                    value = pandan_only_week_count
                else:
                    value = counts.get(p, 0)
                cell_values.append(f'<td>{value}</td>')
            cells = ''.join(cell_values)


            rows.append(

                f'''
<tr>

<td>
Week {w}
</td>

<td class="mono">
{start} to {end}号
</td>

{cells}

<td class="pandanCell">

<strong>
{pandan}
</strong>

</td>

<td class="totalCell">

<strong>
{overall}
</strong>

</td>

</tr>
'''

            )


            ps.append(
                pandan
            )

            os.append(
                overall
            )

            ts.append(
                third
            )


        # ====================================================
        # Project月度Total
        # ====================================================

        total_cells_parts = []
        for p in visible_project_order:
            if p == 'PDD-EZBUY':
                value = month_pdd_ezbuy
            elif p == 'DDU UNSTUFF':
                value = month_ddu
            elif p == 'PANDAN ONLY UNSTUFF':
                value = month_pandan_only
            else:
                value = totals.get(p, 0)
            total_cells_parts.append(f'<td>{value}</td>')
        total_cells = ''.join(total_cells_parts)


        # ====================================================
        # ICA Project分布
        # ====================================================

        ica_project_rows = []


        for p in project_order:

            c = len(

                ipm[
                    (
                        mk,
                        p
                    )
                ]

            )


            if c:

                ica_project_rows.append(

                    f'''
<tr>

<td>
{project_display(p)}
</td>

<td>

<strong>
{c}
</strong>

</td>

</tr>
'''

                )


        # 已归类 ICA 数量

        classified_ica_count = sum(

            len(
                ipm[
                    (
                        mk,
                        p
                    )
                ]
            )

            for p in project_order

        )


        if not ica_project_rows:

            ica_project_rows = [

                '''
<tr>

<td colspan="2">

本月无已归类Project的
ICA / RED SEAL 记录

</td>

</tr>
'''

            ]

        else:

            ica_project_rows.append(

                f'''
<tr class="rowTotal">

<td>
Total
</td>

<td>
{classified_ica_count}
</td>

</tr>
'''

            )


        # ====================================================
        # ICA 柜号列表
        # ====================================================

        ica_items = []


        for container in month_ica_containers:

            project_names = []


            for p in project_order:

                if container in ipm[
                    (
                        mk,
                        p
                    )
                ]:

                    project_names.append(
                        project_display(p)
                    )


            if project_names:

                project_text = (
                    ' / '.join(
                        project_names
                    )
                )

                project_html = (

                    f'''
<span class="ica-project">
Project：{html.escape(project_text)}
</span>
'''

                )

            else:

                project_html = ''


            ica_items.append(

                f'''
<div class="ica-item">

{html.escape(container)}

{project_html}

</div>
'''

            )


        if ica_items:

            ica_list_html = ''.join(
                ica_items
            )

        else:

            ica_list_html = '''

<div class="small">

No ICA / RED SEAL containers this month.

</div>

'''


        # ====================================================
        # EZBUY 第三方拆柜柜号列表
        # ====================================================

        third_items = []


        third_month_containers = sorted(

            tm.get(
                (
                    mk,
                    'EZBUY'
                ),
                set()
            )

        )


        for container in third_month_containers:

            project_names = []


            for p in project_order:

                if container in tpm[
                    (
                        mk,
                        p
                    )
                ]:

                    project_names.append(
                        project_display(p)
                    )


            if project_names:

                project_text = (
                    ' / '.join(
                        project_names
                    )
                )

                project_html = (

                    f'''
<span class="third-project">
Project：{html.escape(project_text)}
</span>
'''

                )

            else:

                project_html = ''


            third_items.append(

                f'''
<div class="third-item">

{html.escape(container)}

{project_html}

</div>
'''

            )


        if third_items:

            third_list_html = ''.join(
                third_items
            )

        else:

            third_list_html = '''

<div class="small">

No containers were handled by EZBUY this month.

</div>

'''


        # ====================================================
        # DDU UNSTUFF container list: COMONE PANDAN + LAZADA
        # Show both project name and container number.
        # ====================================================
        ddu_items = []
        for project_key_name in ('COMONE_PANDAN', 'LAZADA'):
            for container in sorted(set().union(*(pw.get((mk, w, project_key_name), set()) for w in range(1, 6)))):
                ddu_items.append(f'<div class="third-item">{html.escape(project_display(project_key_name))}<span class="third-project">Container：{html.escape(container)}</span></div>')
        ddu_list_html = ''.join(ddu_items) if ddu_items else '<div class="small">No DDU UNSTUFF containers this month.</div>'

        # PANDAN ONLY UNSTUFF container list
        pandan_only_items = [f'<div class="third-item">{html.escape(c)}</div>' for c in sorted(month_pandan_only_containers)]
        pandan_only_list_html = ''.join(pandan_only_items) if pandan_only_items else '<div class="small">No PANDAN ONLY UNSTUFF containers this month.</div>'

        # ====================================================
        # 无法归类 ICA
        # ====================================================

        unassigned = sorted(

            iu.get(
                mk,
                set()
            )

        )


        if unassigned:

            warning_html = f'''

<div class="ica-warning">

<strong>
Note:
</strong>

本月有
<strong>
{len(unassigned)}
</strong>
个 ICA / RED SEAL 柜
没有成功归入现有Project分类，

but they are still included in the total ICA count and container list.

</div>

'''

        else:

            warning_html = ''


        # ====================================================
        # 月度 HTML
        # ========================================================

        out.append(

            f'''
<section class="month">

<h2>
{y}年{m}月
</h2>


<div class="small">

Review customs clearance, unstuffing, third-party handling, and ICA / RED SEAL activity by week.

</div>


<div class="summary">


<div class="pill pandan">

<div class="label">

PANDAN Unstuffing

</div>

<div class="value">

{month_pandan}

</div>

</div>


<div class="pill total">

<div class="label">

Overall Containers
OVERALL TOTAL

</div>

<div class="value">

{month_overall}

</div>

</div>


<div class="pill third">

<div class="label">

Third-Party Unstuffing
THIRD-PARTY UNSTUFFING TOTAL

</div>

<div class="value">

{month_third}

</div>

</div>


<div class="pill">
<div class="label">DDU UNSTUFF (COMONE PANDAN + LAZADA)</div>
<div class="value">{month_ddu}</div>
</div>

<div class="pill ica">

<div class="label">

ICA / RED SEAL Total

</div>

<div class="value">

{month_ica}

<span class="ica-count">

{month_ica} containers

</span>

</div>

</div>


</div>

<div class="mom">
<div class="mom-title">Month-over-Month Comparison</div>
<div class="mom-subtitle">Compared with {previous_label}</div>
<div class="mom-grid">
<div class="mom-card">
<div class="mom-label">PANDAN Unstuffing</div>
<div class="mom-main"><span>{month_pandan}</span><span class="mom-change {pandan_change['class']}">{pandan_change['text']}</span></div>
<div class="mom-detail">Previous month: {previous_pandan if previous_pandan is not None else 'No data'}</div>
</div>
<div class="mom-card">
<div class="mom-label">Overall Containers</div>
<div class="mom-main"><span>{month_overall}</span><span class="mom-change {overall_change['class']}">{overall_change['text']}</span></div>
<div class="mom-detail">Previous month: {previous_overall if previous_overall is not None else 'No data'}</div>
</div>
</div>
</div>

<div class="grid">


<!-- =====================================================
     左边：周统计
     ===================================================== -->

<div class="card">


<table>

<thead>

<tr>

<th>
周次 WEEK
</th>

<th>
日期 DATE
</th>

{
    ''.join(

        f"<th>{project_display(p)}</th>"

        for p in visible_project_order

    )
}

<th class="pandanCell">

PANDAN Unstuffing

</th>

<th class="totalCell">

Overall Containers

</th>

</tr>

</thead>


<tbody>

{''.join(rows)}


<tr class="rowTotal">

<td colspan="2">

Total

</td>

{total_cells}


<td class="pandanCell">

{month_pandan}

</td>


<td class="totalCell">

{month_overall}

</td>

</tr>


</tbody>

</table>


</div>


<!-- =====================================================
     右边
     ===================================================== -->

<div class="stack">


<!-- ===================================================
     ICA Project分布
     =================================================== -->

<div class="card">

<h3 class="h3">

ICA / RED SEAL by Project

</h3>


<table>

<thead>

<tr>

<th>
Project
</th>

<th>
Containers
</th>

</tr>

</thead>


<tbody>

{''.join(
    ica_project_rows
)}

</tbody>

</table>

</div>


<!-- ===================================================
     ICA 柜号
     =================================================== -->

<div class="card">

<h3 class="h3">

ICA / RED SEAL 柜号

</h3>


<div class="small">

This month:
<strong>
{month_ica}
</strong>
个 ICA / RED SEAL 柜。

</div>


<div class="ica-list">

{ica_list_html}

</div>


{warning_html}

</div>


<!-- ===================================================
     EZBUY 第三方拆柜柜号
     =================================================== -->

<div class="card">

<h3 class="h3">

EZBUY Third-Party Unstuffing

</h3>


<div class="small">

This month:
<strong>
{month_third}
</strong>
containers were handled by EZBUY for third-party unstuffing.

这些柜子仍计入清关Overall Total及原Project数量，
but are excluded from PANDAN unstuffing.

</div>


<div class="third-list">

{third_list_html}

</div>

</div>

<div class="card">
<h3 class="h3">DDU UNSTUFF — Project & Container No.</h3>
<div class="small">COMONE PANDAN + LAZADA · {month_ddu} containers</div>
<div class="third-list">{ddu_list_html}</div>
</div>

<div class="card">
<h3 class="h3">PANDAN ONLY UNSTUFF — Container No.</h3>
<div class="small">UNSTUFF &amp; DELIVER ONLY 20FT / 40FT · {month_pandan_only} containers</div>
<div class="third-list">{pandan_only_list_html}</div>
</div>

</div>


</div>


</section>

'''

        )


    out.append(

        '''
</div>

</body>

</html>
'''

    )


    return ''.join(out)


# ============================================================
# Weekly Trend
# ============================================================

def chart_svg(
    pandan,
    overall,
    third,
    labels
):

    left = 38

    right = 748

    top = 16

    bottom = 172


    n = max(
        len(labels),
        1
    )


    step = (

        0

        if n <= 1

        else
        (
            right - left
        )
        /
        (
            n - 1
        )

    )


    mx = max(

        1,

        max(
            pandan
            +
            overall
            +
            third,
            default=0
        )

    )


    parts = [

        "<svg viewBox='0 0 760 220'>"

    ]


    # --------------------------------------------------------
    # 横线
    # --------------------------------------------------------

    for i in range(6):

        r = i / 5

        y = (

            bottom
            -
            (
                bottom - top
            )
            *
            r

        )


        lab = round(
            mx * r
        )


        parts.append(

            f'''
<line

x1="{left}"

y1="{y}"

x2="{right}"

y2="{y}"

stroke="#d9e7f3"

/>


<text

x="30"

y="{y+4}"

font-size="10"

text-anchor="end"

fill="#667784"

>

{lab}

</text>

'''

        )


    # --------------------------------------------------------
    # 三条线
    # --------------------------------------------------------

    for vals, color in [

        (
            pandan,
            '#1f6f96'
        ),

        (
            overall,
            '#4f86c6'
        ),

        (
            third,
            '#2d7a4c'
        )

    ]:


        pts = []


        for i, v in enumerate(vals):

            x = (

                (
                    left + right
                )
                /
                2

                if n <= 1

                else

                left + i * step

            )


            y = (

                bottom
                -
                (
                    v / mx
                )
                *
                (
                    bottom - top
                )

            )


            pts.append(

                f'{x:.3f},{y:.3f}'

            )


            parts.append(

                f'''
<circle

cx="{x:.3f}"

cy="{y:.3f}"

r="3"

fill="{color}"

/>

'''

            )


        if pts:

            parts.append(

                f'''
<polyline

points="{' '.join(pts)}"

fill="none"

stroke="{color}"

stroke-width="3"

stroke-linecap="round"

stroke-linejoin="round"

/>

'''

            )


    # --------------------------------------------------------
    # X轴
    # --------------------------------------------------------

    for i, label in enumerate(labels):

        x = (

            (
                left + right
            )
            /
            2

            if n <= 1

            else

            left + i * step

        )


        parts.append(

            f'''
<text

x="{x:.3f}"

y="188"

font-size="10"

text-anchor="middle"

fill="#667784"

>

{html.escape(label)}

</text>

'''

        )


    parts.append(
        '</svg>'
    )


    return ''.join(parts)



# ============================================================
# Declarant Monthly Report
# ============================================================

DECLARANT_PROJECT_ORDER = [
    'Lazada',
    'Comone',
    'Taobao',
    'Pinduoduo',
    'Cainiao-COM',
    'Cainiao-COE',
    'Road',
    'Export',
]

DECLARANT_PROJECT_ALIASES = {
    'LAZADA': 'Lazada',
    'LAZADA.COM': 'Lazada',
    'COMONE': 'Comone',
    'COMONE_DIRECT': 'Comone',
    'COMONE_PANDAN': 'Comone',
    'TAOBAO': 'Taobao',
    'PDD': 'Pinduoduo',
    'PINDUODUO': 'Pinduoduo',
    'CAINIAO-COM': 'Cainiao-COM',
    'CAINIAO_COM': 'Cainiao-COM',
    'CAINIAO-COE': 'Cainiao-COE',
    'CAINIAO_COE': 'Cainiao-COE',
    'PDD-SPX': 'PDD-SPX',
    'PDD_SPX': 'PDD-SPX',
    'ROAD': 'Road',
    'EXPORT': 'Export',
}

DECLARANT_COLUMN_ALIASES = {
    'platform': [
        'Platform', 'Project', 'Platform Name'
    ],
    'noa_done_by': [
        'NOA Done By', 'NOA Done by', 'NOA Responsible',
        'NOA By', 'NOA负责人', 'NOA 负责人'
    ],
    'loa_done_by': [
        'LOA Done By', 'LOA Done by', 'LOA Responsible',
        'LOA By', 'LOA负责人', 'LOA 负责人'
    ],
    'done_by': [
        'Done By', 'Done by', 'Declarant', 'Declarant Name',
        'Permit Done By', '报关员', '报关员姓名'
    ],
    'noa_date': [
        'NOA Date', 'NOA date', 'NOA Date/Time',
        'NOA Completed Date', 'NOA Completion Date'
    ],
    'loa_date': [
        'LOA Date', 'LOA date', 'LOA Date/Time',
        'LOA Completed Date', 'LOA Completion Date'
    ],
    'permit_date': [
        'Permit Date', 'Permit date', 'Permit Date/Time',
        'Declaration Date', 'Declaration date',
        'Permit Completed Date', 'Done Date'
    ],
    'no_of_permits': [
        'No. of Permits', 'No of Permits', 'No. of Permit',
        'Number of Permits', 'Permit Count', 'Permits'
    ],
    'ig_number': [
        'IG number', 'IG Number', 'IG No.', 'IG No', 'IG'
    ],
    'permit_no': [
        'Permit No.', 'Permit No', 'Permit Number', 'Permit No'
    ],
}


def _find_column(df, key, required=False):
    aliases = DECLARANT_COLUMN_ALIASES[key]
    normalized = {
        re.sub(r'\s+', ' ', str(c).strip()).lower(): c
        for c in df.columns
    }
    for alias in aliases:
        hit = normalized.get(re.sub(r'\s+', ' ', alias).strip().lower())
        if hit is not None:
            return hit
    if required:
        raise ValueError(
            f"Declarant Report is missing a required column for '{key}'. "
            f"Accepted names include: {', '.join(aliases)}"
        )
    return None


def _clean_person(v):
    if pd.isna(v) or v is None:
        return ''
    s = str(v).strip()
    if not s or s.lower() in {'nan', 'none', 'nat'}:
        return ''
    return s


def _numeric(v):
    if pd.isna(v) or v is None:
        return 0
    if isinstance(v, (int, float)) and not pd.isna(v):
        return float(v)
    s = str(v).strip().replace(',', '')
    if not s:
        return 0
    try:
        return float(s)
    except Exception:
        m = re.search(r'-?\d+(?:\.\d+)?', s)
        return float(m.group()) if m else 0


def _has_value(v):
    return _clean_person(v) != ''


def _parse_project(platform):
    p = _clean_person(platform).upper().replace(' ', '')
    return DECLARANT_PROJECT_ALIASES.get(p, _clean_person(platform) or 'Unknown')


def _date_in_month(v, year=2026):
    d = parse_date(v)
    return d if d and d.year == year else None



def _month_key(v):
    d = parse_date(v)
    if not d or d.year < 2026:
        return None
    return f"{d.year:04d}-{d.month:02d}"


DECLARANT_PERSON_MAP = {
    'J': 'Jiaqian',
    'E': 'Eries',
    'M': 'Marlia',
    'JIAQIAN': 'Jiaqian',
    'ERIES': 'Eries',
    'MARLIA': 'Marlia',
}


def _declarant_name(v):
    """Map declarant values to the three standard names.

    Accept both the plain initials (E/J/M) and values such as:
    E + DRAFTED, J + DRAFT, M + DRAFTING, E/DRAFTED, etc.
    The leading E/J/M is the source of truth for assignment.
    """
    s = _clean_person(v).upper()
    if not s:
        return ''

    # Plain names / initials.
    if s in DECLARANT_PERSON_MAP:
        return DECLARANT_PERSON_MAP[s]

    # Any value whose first meaningful character is E/J/M belongs to
    # that declarant. This intentionally covers values such as:
    # E, J, M
    # E + DRAFTED, J DRAFT, M/DRAFTING
    # E DRAFTED, J + DRAFT, M anything
    # The business rule is: the leading E/J/M is the source of truth.
    m = re.match(r'^\s*([EJM])(?:\s|$|[+\-/])', s)
    if m:
        return DECLARANT_PERSON_MAP[m.group(1)]

    return ''


def _effective_overall_date(row):
    """Return the first usable Overall date in the agreed priority order.

    Gate Out Date -> Unstuffing Date -> Berthing Date & Time.
    Blank cells and text such as N.A., NA, PAUSE, or '-' are ignored by
    parse_date and the next date field is tried.
    """
    for column in ('Gate Out Date', 'Unstuffing Date', 'Berthing Date & Time'):
        d = parse_date(row.get(column))
        if d is not None and not pd.isna(d):
            return d
    return None


def _overall_project(row):
    p = _clean_person(row.get('Platform')).upper()
    ref = _clean_person(row.get('Cainiao B/L Ref/ Other Ref'))

    if p == 'COMONE':
        return 'Comone' if re.search(r'DIRECT', ref, re.I) else 'Comone'
    if p == 'LAZADA':
        return 'Lazada'
    if p == 'TAOBAO':
        return 'Taobao'
    if p == 'PDD':
        return 'Pinduoduo'
    if p == 'PDD-SPX':
        return 'PDD-SPX'
    if p == 'CAINIAO-COM':
        return 'Cainiao-COM'
    if p == 'CAINIAO-COE':
        return 'Cainiao-COE'
    return _clean_person(row.get('Platform'))


def analyze_declarant(df, road_df=None, export_df=None):
    """Build the declarant report without using missing dates to drop work.

    Overall NOA, LOA and Permit all use the same date priority:
      Gate Out Date -> Unstuffing Date -> Berthing Date & Time.

    A valid activity with no usable date is shown under Undated Records.
    Dates before 2026 are outside this report's reporting window and are not
    misclassified as undated. Unassigned work is still included in totals.

    Road and Export retain their own Date fields; undated valid records are
    also retained under Undated Records.
    """
    monthly = defaultdict(lambda: {
        'noa': defaultdict(int),
        'loa': defaultdict(int),
        'permit': defaultdict(float),
        'project': defaultdict(lambda: {
            'noa': defaultdict(int),
            'loa': defaultdict(int),
            'permit': defaultdict(float),
        })
    })
    people_by_month = defaultdict(set)

    def report_bucket(date_value):
        """Return YYYY-MM, Undated, or None for dates before 2026."""
        if date_value is None or pd.isna(date_value):
            return 'Undated'
        if date_value.year < 2026:
            return None
        return f"{date_value.year:04d}-{date_value.month:02d}"

    def add_metric(bucket, person, project, metric, value=1):
        if bucket is None or not value:
            return
        person = person or 'Unassigned'
        monthly[bucket][metric][person] += value
        monthly[bucket]['project'][person][metric][project] += value
        people_by_month[bucket].add(person)

    def is_activity_marker(value):
        """A dash/NA is not a completed NOA/LOA/Permit assignment."""
        s = _clean_person(value).strip().upper()
        return bool(s) and s not in {'-', '—', 'N.A.', 'NA', 'N/A', 'NONE', 'NAN'}

    # ---------------- Overall sheet ----------------
    required_overall = [
        'Platform', 'NOA', 'LOA ', 'Permit', 'No. of Permits',
        'Unstuffing Date', 'Gate Out Date'
    ]
    missing = [c for c in required_overall if c not in df.columns]
    if missing:
        raise ValueError(
            "Overall sheet is missing required Declarant Report columns: "
            + ", ".join(missing)
        )

    for _, row in df.iterrows():
        effective_date = _effective_overall_date(row)
        bucket = report_bucket(effective_date)
        if bucket is None:
            continue

        project = _overall_project(row) or 'Unknown'

        # UNSTUFF & DELIVER ONLY is a physical unstuffing service, not
        # customs clearance; exclude it from NOA / LOA / Permit reporting.
        if not is_unstuff_deliver_only(row.get('Cainiao B/L Ref/ Other Ref', '')):
            # NOA and LOA are activity counts. A missing date never removes them.
            noa_value = row.get('NOA')
            if is_activity_marker(noa_value):
                add_metric(bucket, _declarant_name(noa_value), project, 'noa', 1)

            loa_value = row.get('LOA ')
            if is_activity_marker(loa_value):
                add_metric(bucket, _declarant_name(loa_value), project, 'loa', 1)

            # Permit is counted from No. of Permits even if Permit/Done By is blank.
            permit_count = _numeric(row.get('No. of Permits'))
            if permit_count > 0:
                add_metric(
                    bucket, _declarant_name(row.get('Permit')),
                    project, 'permit', permit_count
                )

    # ---------------- Road sheet ----------------
    if road_df is not None and not road_df.empty:
        for _, row in road_df.iterrows():
            if not _has_value(row.get('Permit')):
                continue
            d = parse_date(row.get('Date'))
            bucket = report_bucket(d)
            if bucket is None:
                continue
            add_metric(bucket, _declarant_name(row.get('Done By')), 'Road', 'permit', 1)

    # ---------------- Export sheet ----------------
    if export_df is not None and not export_df.empty:
        for _, row in export_df.iterrows():
            if not _has_value(row.get('Permit No.')):
                continue
            d = parse_date(row.get('Date'))
            bucket = report_bucket(d)
            if bucket is None:
                continue
            add_metric(bucket, _declarant_name(row.get('Done By')), 'Export', 'permit', 1)

    # Clean integer-valued permit totals.
    for mk, data in monthly.items():
        for person, value in list(data['permit'].items()):
            if float(value).is_integer():
                data['permit'][person] = int(value)
        for person in data['project']:
            for project, value in list(data['project'][person]['permit'].items()):
                if float(value).is_integer():
                    data['project'][person]['permit'][project] = int(value)

    months = sorted(
        [m for m in monthly if m != 'Undated' and m >= '2026-01'],
        reverse=True
    )
    if 'Undated' in monthly:
        months.append('Undated')

    return monthly, people_by_month, months, {}



def _project_sort_key(project):
    if project in DECLARANT_PROJECT_ORDER:
        return (0, DECLARANT_PROJECT_ORDER.index(project))
    return (1, project.lower())

def build_declarant_html(df, road_df=None, export_df=None):
    monthly, people_by_month, months, cols = analyze_declarant(df, road_df, export_df)

    if not months:
        raise ValueError("No January 2026 onward declarant activity was found.")

    out = ["""
<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Declarant Monthly Report</title>
<style>
body{margin:0;padding:24px;font-family:'Segoe UI','Microsoft YaHei',sans-serif;
background:#f3f8fd;color:#1f2b34}
.wrap{max-width:1450px;margin:0 auto}
.hero,.month{background:#fff;border:1px solid #d8e6f3;border-radius:18px;
padding:18px;box-shadow:0 10px 20px rgba(54,98,145,.08);margin-bottom:16px}
.hero h1{margin:0 0 8px;font-size:30px}
.hero p{margin:0;color:#5e7083;font-size:14px;line-height:1.7}
.cards{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px;margin:14px 0}
.metric{border:1px solid #dbe8f4;border-radius:12px;padding:12px;background:#f8fbff}
.metric .label{font-size:12px;color:#5f7182}
.metric .value{font-size:24px;font-weight:700;color:#153a5b;margin-top:4px}
.grid{display:grid;grid-template-columns:1.15fr .85fr;gap:16px}
.card{background:#fff;border:1px solid #dbe8f4;border-radius:12px;padding:12px}
.card h3{margin:0 0 8px;font-size:16px}
.personBlocks{display:grid;gap:12px}
.personBlock{border:1px solid #dbe8f4;border-radius:12px;background:#fbfdff;overflow:hidden}
.personTitle{padding:9px 11px;background:#eef6ff;color:#173d5f;font-weight:800;
border-bottom:1px solid #dbe8f4}
table{width:100%;border-collapse:collapse}
th,td{border:1px solid #cfddea;padding:8px 9px;text-align:center;font-size:13px}
th{background:#eaf4ff;color:#173d5f}
.total td{font-weight:800;background:#eef6ff}
.person{text-align:left;font-weight:700}
.num{font-variant-numeric:tabular-nums}
.pct{color:#48657c;min-width:85px}
.bar{height:7px;background:#e7eef6;border-radius:999px;overflow:hidden;margin-top:4px}
.bar i{display:block;height:100%;background:#2d7a4c}
.tag{display:inline-block;border-radius:999px;background:#eef6ff;border:1px solid #d4e5f6;
padding:3px 8px;font-size:12px;color:#315c7c}
.note{font-size:12px;color:#607386;margin-top:8px;line-height:1.6}
@media(max-width:980px){.cards,.grid{grid-template-columns:1fr}body{padding:14px}}
</style></head><body><div class="wrap">
<section class="hero">
<h1>Declarant Monthly Report</h1>
<p>
从 January 2026 开始统计。Overall 的 NOA、LOA、Permit 共用日期优先级：
<strong>Gate Out Date → Unstuffing Date → Berthing Date &amp; Time</strong>；日期只用于月份归类，不作为是否计入工作量的条件。
三种日期均无效的有效业务记录单独列入 Undated Records；未填写报关员的工作量仍计入总数，并归入 Unassigned。
Road 按有效 Permit 记录计数，Export 按 <strong>Permit No.</strong> 计数。
</p>
</section>
"""]

    for mk in months:
        if mk == 'Undated':
            period_title = 'Undated Records'
        else:
            y, m = map(int, mk.split('-'))
            period_title = datetime(y,m,1).strftime('%B %Y')
        data = monthly[mk]
        people = sorted(people_by_month[mk], key=lambda x: x.lower())

        noa_total = sum(data['noa'].values())
        loa_total = sum(data['loa'].values())
        permit_total = sum(data['permit'].values())

        out.append(f"""
<section class="month">
<h2>{period_title}</h2>
<div class="cards">
<div class="metric"><div class="label">NOA Total</div><div class="value">{noa_total}</div></div>
<div class="metric"><div class="label">LOA Total</div><div class="value">{loa_total}</div></div>
<div class="metric"><div class="label">Permit Total</div><div class="value">{permit_total:g}</div></div>
</div>

<div class="grid">
<div class="card">
<h3>每人工作用量与占比</h3>
<table><thead><tr>
<th>报关员</th><th>NOA 数量</th><th>NOA 占比</th>
<th>LOA 数量</th><th>LOA 占比</th>
<th>Permit 数量</th><th>Permit 占比</th>
</tr></thead><tbody>
""")

        for person in people:
            noa = data['noa'].get(person, 0)
            loa = data['loa'].get(person, 0)
            permit = data['permit'].get(person, 0)
            noa_pct = noa / noa_total * 100 if noa_total else 0
            loa_pct = loa / loa_total * 100 if loa_total else 0
            permit_pct = permit / permit_total * 100 if permit_total else 0

            out.append(f"""
<tr>
<td class="person">{html.escape(person)}</td>
<td class="num">{noa}</td>
<td class="pct">{noa_pct:.1f}%<div class="bar"><i style="width:{noa_pct:.1f}%"></i></div></td>
<td class="num">{loa}</td>
<td class="pct">{loa_pct:.1f}%<div class="bar"><i style="width:{loa_pct:.1f}%"></i></div></td>
<td class="num">{permit:g}</td>
<td class="pct">{permit_pct:.1f}%<div class="bar"><i style="width:{permit_pct:.1f}%"></i></div></td>
</tr>
""")

        out.append(f"""
<tr class="total">
<td class="person">本月合计</td>
<td>{noa_total}</td><td>100.0%</td>
<td>{loa_total}</td><td>100.0%</td>
<td>{permit_total:g}</td><td>100.0%</td>
</tr>
</tbody></table>
</div>

<div class="card">
<h3>项目明细</h3>
<div class="personBlocks">
""")

        for person in people:
            pdata = data['project'][person]
            projects = set(pdata['noa']) | set(pdata['loa']) | set(pdata['permit'])
            projects = sorted(projects, key=_project_sort_key)

            out.append(f"""
<div class="personBlock">
<div class="personTitle">{html.escape(person)}</div>
<table><thead><tr><th>项目</th><th>NOA</th><th>LOA</th><th>Permit</th></tr></thead><tbody>
""")
            for project in projects:
                out.append(f"""
<tr>
<td class="person"><span class="tag">{html.escape(project)}</span></td>
<td class="num">{pdata['noa'].get(project,0)}</td>
<td class="num">{pdata['loa'].get(project,0)}</td>
<td class="num">{pdata['permit'].get(project,0):g}</td>
</tr>
""")
            out.append("</tbody></table></div>")

        out.append("""
</div>
<div class="note">
基础项目顺序：Lazada、Comone、Taobao、Pinduoduo、Cainiao-COM、Cainiao-COE、Road、Export；
新 Platform 项目会自动追加并单独显示。
</div>
</div>
</div>
</section>
""")

    out.append("""
</div></body></html>
""")
    return ''.join(out)


# ============================================================
# Streamlit Page
# ============================================================

st.set_page_config(
    page_title='Cargo Operations Dashboard',
    page_icon='📦',
    layout='wide'
)

st.markdown(
    """
    <style>
    .stApp {
        background: linear-gradient(180deg, #f8fafc 0%, #ffffff 55%);
    }
    .block-container {
        max-width: 1100px;
        padding-top: 2rem;
        padding-bottom: 4rem;
    }
    .landing {
        max-width: 760px;
        margin: 3.5rem auto 1.8rem auto;
        text-align: center;
    }
    .landing-badge {
        display: inline-block;
        padding: 0.35rem 0.8rem;
        border: 1px solid #d9e2ec;
        border-radius: 999px;
        background: rgba(255,255,255,0.85);
        color: #526579;
        font-size: 0.78rem;
        font-weight: 600;
        letter-spacing: 0.04em;
        margin-bottom: 1rem;
    }
    .landing h1 {
        font-size: 2.8rem;
        line-height: 1.15;
        letter-spacing: -0.04em;
        margin: 0 0 0.8rem 0;
        color: #17212b;
    }
    .landing p {
        max-width: 650px;
        margin: 0 auto;
        color: #687787;
        font-size: 1.03rem;
        line-height: 1.7;
    }
    [data-testid="stFileUploader"] {
        max-width: 760px;
        margin: 1.2rem auto 0 auto;
    }
    [data-testid="stFileUploaderDropzone"] {
        border: 1.5px dashed #b9c8d8 !important;
        border-radius: 16px !important;
        background: rgba(255,255,255,0.9) !important;
        padding: 1.25rem 1rem !important;
    }
    div.stButton {
        max-width: 760px;
        margin: 0.9rem auto 0 auto;
    }
    div.stButton > button {
        width: 100%;
        min-height: 2.8rem;
        border-radius: 10px;
        font-weight: 600;
        border: 0;
    }
    </style>
    <div class="landing">
        <div class="landing-badge">CARGO OPERATIONS · AUTOMATED REPORTING</div>
        <h1>📦 Cargo Operations Dashboard</h1>
        <p>
            Turn structured cargo data into clear operations and declarant reports
            in a few clicks. Upload one Excel file to get started.
        </p>
    </div>
    """,
    unsafe_allow_html=True
)

file = st.file_uploader(
    'Upload Excel File',
    type=['xlsx'],
    help='Supported format: .xlsx'
)

if file:
    if st.button('Generate Reports', type='primary'):
        try:
            file_bytes = file.getvalue()
            df = read_overall(file_bytes)
            road_df = pd.read_excel(io.BytesIO(file_bytes), sheet_name='Road')
            export_df = pd.read_excel(io.BytesIO(file_bytes), sheet_name='Export')

            # Existing Cargo Operations Report
            cargo_result = analyze(df)
            cargo_months = cargo_result[-1]
            raw_coe, recognized_coe = coe_validation(df)
            cargo_report = build_html(df)

            # New Declarant Monthly Report
            declarant_report = build_declarant_html(df, road_df, export_df)
            declarant_result = analyze_declarant(df, road_df, export_df)
            declarant_months = declarant_result[2]

            if raw_coe and recognized_coe == 0:
                st.error(
                    f"Cainiao-COE check failed: the Excel contains {raw_coe} COE row(s), but 0 were recognized."
                )
            else:
                st.success(
                    f"Reports generated successfully. Cargo: {len(cargo_months)} month(s); "
                    f"Declarant: {len(declarant_months)} month(s) from Jan 2026 onward; "
                    f"Cainiao-COE rows recognized: {recognized_coe}."
                )

            tab1, tab2 = st.tabs([
                '📦 Cargo Operations Report',
                '🛃 Declarant Monthly Report'
            ])

            with tab1:
                st.components.v1.html(
                    cargo_report,
                    height=1200,
                    scrolling=True
                )
                st.download_button(
                    '⬇️ Download Cargo Operations HTML',
                    data=cargo_report.encode('utf-8'),
                    file_name='Cargo_Operations_Dashboard.html',
                    mime='text/html',
                    key='download_cargo'
                )

            with tab2:
                st.components.v1.html(
                    declarant_report,
                    height=1200,
                    scrolling=True
                )
                st.download_button(
                    '⬇️ Download Declarant Monthly HTML',
                    data=declarant_report.encode('utf-8'),
                    file_name='Declarant_Monthly_Report.html',
                    mime='text/html',
                    key='download_declarant'
                )

        except Exception as e:
            st.error(f'Processing failed: {e}')
