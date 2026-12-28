"""
매장 관리 시스템 v1.0
Flask + SQLite | 본사 전용 지사 관리 플랫폼
"""
from flask import Flask, render_template, request, jsonify, session, redirect, url_for, send_file
import sqlite3, json, os, csv, io, re
from datetime import date, datetime
from functools import wraps
import visit_form_v2
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# 엑셀 셀에 쓸 수 없는 제어문자(이카운트 원본에 섞여 들어올 수 있음)는 자동으로 제거 — 내보내기 500 오류 방지
try:
    from openpyxl.cell import cell as _oxl_cell
    _oxl_bind = _oxl_cell.Cell._bind_value
    def _oxl_safe_bind(self, value):
        if isinstance(value, str):
            value = _oxl_cell.ILLEGAL_CHARACTERS_RE.sub('', value)
        return _oxl_bind(self, value)
    _oxl_cell.Cell._bind_value = _oxl_safe_bind
except Exception:
    pass

_BDR_CACHE = {}
def _hair_border(left, right, top, bottom):
    """테두리 객체를 재사용해 메모리·속도를 줄인다."""
    k = (bool(left), bool(right), bool(top), bool(bottom))
    if k not in _BDR_CACHE:
        d = Side(style='hair', color='808080')
        _BDR_CACHE[k] = Border(left=d if k[0] else None, right=d if k[1] else None,
                               top=d if k[2] else None, bottom=d if k[3] else None)
    return _BDR_CACHE[k]

_STY_CACHE = {}
def _cached_fill(h):
    k = ('f', h)
    if k not in _STY_CACHE: _STY_CACHE[k] = PatternFill(start_color=h, end_color=h, fill_type="solid")
    return _STY_CACHE[k]
def _cached_font(h, b=False, s=10):
    k = ('t', h, b, s)
    if k not in _STY_CACHE: _STY_CACHE[k] = Font(color=h, bold=b, size=s)
    return _STY_CACHE[k]

def _best_channels(conn):
    """매장별 최다 채널 — 상관 서브쿼리(매장 수 x 전체 행 스캔) 대신 한 번에 집계."""
    best = {}
    for r in conn.execute("SELECT real_seller, channel, COUNT(*) FROM sales_data WHERE real_seller!='' GROUP BY real_seller, channel").fetchall():
        if r[0] not in best or r[2] > best[r[0]][1]:
            best[r[0]] = (r[1], r[2])
    return {k: (v[0] or '오프라인') for k, v in best.items()}

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "enfix-manager-secret-2025")


@app.errorhandler(Exception)
def _export_error_handler(e):
    """엑셀 내보내기 중 오류가 나면 원인을 화면에 보여준다(원인 파악용). 그 외 경로는 기존 동작 유지."""
    from werkzeug.exceptions import HTTPException
    if isinstance(e, HTTPException) or not request.path.startswith('/api/export/'):
        if isinstance(e, HTTPException):
            return e
        raise e
    import traceback
    tb = traceback.extract_tb(e.__traceback__)
    where = ''
    for fr in reversed(tb):
        if fr.filename.endswith('app.py'):
            where = f"app.py {fr.lineno}행: {(fr.line or '').strip()[:120]}"
            break
    app.logger.error("export error %s", traceback.format_exc())
    return (f"엑셀 생성 중 오류가 발생했습니다.\n{type(e).__name__}: {str(e)[:200]}\n{where}\n(이 화면을 캡처해서 알려주세요)",
            500, {'Content-Type': 'text/plain; charset=utf-8'})
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB 허용

# Render Disk 마운트 경로 우선 사용 → 없으면 스크립트 폴더
_data_dir = "/data" if os.path.isdir("/data") else os.path.dirname(os.path.abspath(__file__))
DB_FILE   = os.path.join(_data_dir, "jisa.db")
GOAL_FILE = os.path.join(_data_dir, "sales_goals.json")

REGIONS = ["서울","경기","인천","강원","충북","충남","대전 세종","경북","경남","대구","부산","울산","전북","전남","광주","제주"]

# ── DB 초기화 ─────────────────────────────────
def get_db():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    conn.execute("""CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        email TEXT UNIQUE NOT NULL,
        password TEXT NOT NULL,
        name TEXT NOT NULL,
        role TEXT DEFAULT 'user',
        created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS branches (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        ceo TEXT,
        ceo_phone TEXT,
        store_manager TEXT,
        store_manager_phone TEXT,
        region TEXT,
        manager TEXT,
        phone TEXT,
        email TEXT,
        address TEXT,
        status TEXT DEFAULT '운영중',
        contract_date TEXT,
        fee_rate REAL DEFAULT 0,
        note TEXT,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS sales (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        branch_id INTEGER NOT NULL,
        year INTEGER NOT NULL,
        month INTEGER NOT NULL,
        target INTEGER DEFAULT 0,
        actual INTEGER DEFAULT 0,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(branch_id, year, month),
        FOREIGN KEY(branch_id) REFERENCES branches(id))""")
    conn.execute("""CREATE TABLE IF NOT EXISTS sales_data (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        sale_date TEXT,
        seller_name TEXT,
        item_code TEXT,
        item_name TEXT,
        item_group TEXT,
        quantity INTEGER DEFAULT 1,
        unit_price INTEGER DEFAULT 0,
        supply_price INTEGER DEFAULT 0,
        vat INTEGER DEFAULT 0,
        total INTEGER DEFAULT 0,
        buyer TEXT,
        buyer_phone TEXT,
        real_seller TEXT,
        upload_batch TEXT,
        note TEXT DEFAULT '',
        trade_code TEXT DEFAULT '',
        category TEXT DEFAULT '',
        created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    try:
        conn.execute("CREATE INDEX IF NOT EXISTS idx_sales_seller_date ON sales_data(real_seller, sale_date)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_sales_date ON sales_data(sale_date)")
    except Exception as _ie:
        print('[index] 건너뜀:', _ie)
    conn.execute("""CREATE TABLE IF NOT EXISTS sellers (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT UNIQUE NOT NULL,
        real_name TEXT,
        first_seen TEXT,
        total_sales INTEGER DEFAULT 0,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP)""")

    # ── 기존 DB 마이그레이션 (컬럼 누락 시 자동 추가) ──
    try:
        existing_cols = [r[1] for r in conn.execute("PRAGMA table_info(sales_data)").fetchall()]
        if 'note' not in existing_cols:
            conn.execute("ALTER TABLE sales_data ADD COLUMN note TEXT DEFAULT ''")
        if 'upload_batch' not in existing_cols:
            conn.execute("ALTER TABLE sales_data ADD COLUMN upload_batch TEXT DEFAULT ''")
        if 'channel' not in existing_cols:
            conn.execute("ALTER TABLE sales_data ADD COLUMN channel TEXT DEFAULT '오프라인'")
        if 'trade_code' not in existing_cols:
            conn.execute("ALTER TABLE sales_data ADD COLUMN trade_code TEXT DEFAULT ''")
        if 'category' not in existing_cols:
            # 이카운트 '구분'란(O열) — 예: 9+1무상제공 / 10+1 무상제공 (누적행사 실적용)
            conn.execute("ALTER TABLE sales_data ADD COLUMN category TEXT DEFAULT ''")
        # branches 테이블 마이그레이션
        branch_cols = [r[1] for r in conn.execute("PRAGMA table_info(branches)").fetchall()]
        for col in ['ceo','ceo_phone','store_manager','store_manager_phone','branch_code']:
            if col not in branch_cols:
                conn.execute(f"ALTER TABLE branches ADD COLUMN {col} TEXT DEFAULT ''")
    except Exception:
        pass

    # 거래처코드 매핑 테이블
    conn.execute("""CREATE TABLE IF NOT EXISTS seller_code (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT UNIQUE,
        group_name TEXT DEFAULT '',
        orig_name TEXT DEFAULT '',
        display_name TEXT DEFAULT '',
        real_seller TEXT DEFAULT ''
    )""")

    # 행사/진열 신청 관리 (기한 기반 점수)
    conn.execute("""CREATE TABLE IF NOT EXISTS display_campaign (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        campaign_name TEXT NOT NULL,
        brand TEXT DEFAULT '',
        event_type TEXT DEFAULT 'display',
        period_start TEXT DEFAULT '',
        period_end TEXT DEFAULT '',
        score_in_period INTEGER DEFAULT 5,
        score_out_period INTEGER DEFAULT 2,
        created_at TEXT DEFAULT ''
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS display_upload (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        campaign_id INTEGER NOT NULL,
        sheet_name TEXT NOT NULL,
        product_name TEXT NOT NULL,
        upload_seq INTEGER DEFAULT 1,
        upload_date TEXT DEFAULT '',
        upload_at TEXT DEFAULT ''
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS display_record (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        campaign_id INTEGER NOT NULL,
        upload_id INTEGER NOT NULL,
        seller_name TEXT NOT NULL,
        seller_code TEXT DEFAULT '',
        product_name TEXT NOT NULL,
        quantity INTEGER DEFAULT 0,
        has_display INTEGER DEFAULT 0,
        score INTEGER DEFAULT 0,
        upload_date TEXT DEFAULT '',
        is_manual INTEGER DEFAULT 0,
        memo TEXT DEFAULT '',
        updated_at TEXT DEFAULT '',
        color_detail TEXT DEFAULT '',
        visit_done INTEGER DEFAULT 0,
        call_done INTEGER DEFAULT 0,
        note TEXT DEFAULT '',
        applied_date TEXT DEFAULT '',
        UNIQUE(campaign_id, seller_name, product_name)
    )""")
    # 마이그레이션: 기존 DB에 신규 컬럼 추가
    try:
        dr_cols = [r[1] for r in conn.execute("PRAGMA table_info(display_record)").fetchall()]
        for col, typ in [('color_detail','TEXT DEFAULT \'\''), ('visit_done','INTEGER DEFAULT 0'),
                          ('call_done','INTEGER DEFAULT 0'), ('note','TEXT DEFAULT \'\''),
                          ('applied_date','TEXT DEFAULT \'\'')]:
            if col not in dr_cols:
                conn.execute(f"ALTER TABLE display_record ADD COLUMN {col} {typ}")
    except Exception:
        pass
    # 마이그레이션: 캠페인당 제품명을 단일 고정값으로 관리 (Sheet1 등 시트명에 따라 제품이 여러 개로 쪼개지는 문제 방지)
    try:
        dc_cols = [r[1] for r in conn.execute("PRAGMA table_info(display_campaign)").fetchall()]
        if 'product_name' not in dc_cols:
            conn.execute("ALTER TABLE display_campaign ADD COLUMN product_name TEXT DEFAULT ''")
    except Exception:
        pass
    # 마이그레이션: 구버전 테이블도 유지 (기존 데이터 보호)
    conn.execute("""CREATE TABLE IF NOT EXISTS display_event (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        event_name TEXT NOT NULL,
        event_type TEXT DEFAULT 'display',
        product_name TEXT DEFAULT '',
        upload_order INTEGER DEFAULT 1,
        upload_date TEXT DEFAULT '',
        created_at TEXT DEFAULT ''
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS display_score (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        seller_name TEXT NOT NULL,
        event_id INTEGER NOT NULL,
        score INTEGER DEFAULT 0,
        quantity INTEGER DEFAULT 0,
        is_manual INTEGER DEFAULT 0,
        memo TEXT DEFAULT '',
        updated_at TEXT DEFAULT '',
        UNIQUE(seller_name, event_id)
    )""")

    # 방문 일정 테이블
    conn.execute("""CREATE TABLE IF NOT EXISTS visit_schedule (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        visit_date TEXT NOT NULL,
        seller_name TEXT NOT NULL,
        visit_type TEXT DEFAULT 'auto',
        reason TEXT DEFAULT '',
        priority INTEGER DEFAULT 2,
        status TEXT DEFAULT 'planned',
        check_points TEXT DEFAULT '',
        result_memo TEXT DEFAULT '',
        is_manual INTEGER DEFAULT 0,
        created_at TEXT DEFAULT '',
        updated_at TEXT DEFAULT ''
    )""")
    # 재고 현황 테이블
    conn.execute("""CREATE TABLE IF NOT EXISTS stock_data (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        item_name TEXT NOT NULL,
        item_group TEXT DEFAULT '',
        quantity INTEGER DEFAULT 0,
        upload_date TEXT DEFAULT '',
        upload_batch TEXT DEFAULT ''
    )""")
    # 보고서 양식 테이블
    conn.execute("""CREATE TABLE IF NOT EXISTS report_template (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        template_name TEXT NOT NULL,
        template_type TEXT DEFAULT 'weekly',
        columns TEXT DEFAULT '',
        uploaded_at TEXT DEFAULT ''
    )""")
    # 타사/자사 제품 단위 리서치 데이터 (리뷰+설명 기반 장단점 축적)
    conn.execute("""CREATE TABLE IF NOT EXISTS product_research (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        side TEXT NOT NULL,              -- 'ours' 또는 'competitor'
        category TEXT NOT NULL,
        brand TEXT NOT NULL,
        product_name TEXT NOT NULL,
        price_text TEXT DEFAULT '',
        pros TEXT DEFAULT '',            -- JSON 배열
        cons TEXT DEFAULT '',            -- JSON 배열
        description TEXT DEFAULT '',
        review_snippets TEXT DEFAULT '', -- JSON 배열 (원문 리뷰 조각)
        source_titles TEXT DEFAULT '',
        source_urls TEXT DEFAULT '',
        fetched_at TEXT DEFAULT '',
        product_type TEXT DEFAULT '',    -- 유모차: 디럭스/절충형/휴대용/쌍둥이, 카시트: 컨버터블/주니어/토들러
        UNIQUE(side, category, brand, product_name)
    )""")
    try:
        pr_cols = [r[1] for r in conn.execute("PRAGMA table_info(product_research)").fetchall()]
        if 'product_type' not in pr_cols:
            conn.execute("ALTER TABLE product_research ADD COLUMN product_type TEXT DEFAULT ''")
    except Exception:
        pass
    conn.execute("""CREATE TABLE IF NOT EXISTS competitor_comparison (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        category TEXT NOT NULL,
        our_product TEXT NOT NULL,
        competitor_brand TEXT NOT NULL,
        competitor_product TEXT DEFAULT '',
        comparison_text TEXT DEFAULT '',
        created_at TEXT DEFAULT ''
    )""")
    try:
        cc_cols = [r[1] for r in conn.execute("PRAGMA table_info(competitor_comparison)").fetchall()]
        if 'competitor_product' not in cc_cols:
            conn.execute("ALTER TABLE competitor_comparison ADD COLUMN competitor_product TEXT DEFAULT ''")
    except Exception:
        pass
    conn.execute("""CREATE TABLE IF NOT EXISTS store_visit_report (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        visit_date TEXT NOT NULL,
        store_name TEXT NOT NULL,
        brand TEXT DEFAULT '',
        region TEXT DEFAULT '',
        manager TEXT DEFAULT '',
        author TEXT DEFAULT '',
        store_rank TEXT DEFAULT '',
        staff_info TEXT DEFAULT '',
        store_size TEXT DEFAULT '',
        content_json TEXT DEFAULT '',
        request_json TEXT DEFAULT '',
        followup_text TEXT DEFAULT '',
        memo_text TEXT DEFAULT '',
        source_filename TEXT DEFAULT '',
        uploaded_at TEXT DEFAULT '',
        raw_grid_json TEXT DEFAULT '',
        merged_cells_json TEXT DEFAULT '',
        sheet_title TEXT DEFAULT '',
        raw_xlsx_b64 TEXT DEFAULT '',
        UNIQUE(visit_date, store_name)
    )""")
    try:
        svr_cols = [r[1] for r in conn.execute("PRAGMA table_info(store_visit_report)").fetchall()]
        for col, typ in [('raw_grid_json',"TEXT DEFAULT ''"), ('merged_cells_json',"TEXT DEFAULT ''"),
                          ('sheet_title',"TEXT DEFAULT ''"), ('raw_xlsx_b64',"TEXT DEFAULT ''")]:
            if col not in svr_cols:
                conn.execute(f"ALTER TABLE store_visit_report ADD COLUMN {col} {typ}")
    except Exception:
        pass
    # ── 매장 방문이력 누적 로그 (수정사항5) ── 매장 방문 보고서 탭의 새 양식.
    # 수동 입력(보고서작성 폼)과 기존 업로드 보고서 이관분이 함께 쌓이는 단일 테이블.
    conn.execute("""CREATE TABLE IF NOT EXISTS store_visit_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        store_name TEXT NOT NULL,
        visit_date TEXT NOT NULL,
        purpose TEXT DEFAULT '',
        contact_person TEXT DEFAULT '',
        our_content TEXT DEFAULT '',
        competitor_trend TEXT DEFAULT '',
        action_item TEXT DEFAULT '',
        due_date TEXT DEFAULT '',
        status TEXT DEFAULT '',
        expense_type TEXT DEFAULT '',
        expense_amount INTEGER DEFAULT 0,
        expense_note TEXT DEFAULT '',
        manager TEXT DEFAULT '',
        author TEXT DEFAULT '',
        source TEXT DEFAULT 'manual',
        source_report_id INTEGER,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP,
        updated_at TEXT DEFAULT '',
        store_trend TEXT DEFAULT ''
    )""")
    try:
        _svl_cols = [r[1] for r in conn.execute("PRAGMA table_info(store_visit_log)").fetchall()]
        if 'store_trend' not in _svl_cols:
            conn.execute("ALTER TABLE store_visit_log ADD COLUMN store_trend TEXT DEFAULT ''")
    except Exception:
        pass
    try:
        conn.execute("CREATE INDEX IF NOT EXISTS idx_svl_store ON store_visit_log(store_name, visit_date)")
    except Exception:
        pass

    # 수정사항5: 과거 업로드 파싱 버그로 visit_date가 "2026. 8. 2"처럼 ISO(YYYY-MM-DD)가 아닌
    # 형식으로 남아있던 행을 정규화 — 문자열 정렬 시 '.'이 '-'보다 뒤에 와서 날짜 순서가 뒤죽박죽으로
    # 보이던 문제의 원인이었다. 매 시작마다 돌아도 이미 정규화된 건 바로 통과하므로 가볍다(idempotent).
    try:
        bad_dates = conn.execute(
            "SELECT DISTINCT visit_date FROM store_visit_log WHERE visit_date NOT GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]'"
        ).fetchall()
        for (old_date,) in bad_dates:
            new_date = _normalize_visit_date_str(old_date)
            if new_date and new_date != old_date:
                conn.execute("UPDATE store_visit_log SET visit_date=? WHERE visit_date=?", (new_date, old_date))
        bad_dates2 = conn.execute(
            "SELECT DISTINCT visit_date FROM store_visit_report WHERE visit_date NOT GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]'"
        ).fetchall()
        for (old_date,) in bad_dates2:
            new_date = _normalize_visit_date_str(old_date)
            if new_date and new_date != old_date:
                # store_visit_report는 (visit_date, store_name) UNIQUE라 충돌 가능 — 행 단위로 안전하게 처리
                try:
                    conn.execute("UPDATE store_visit_report SET visit_date=? WHERE visit_date=?", (new_date, old_date))
                except Exception:
                    pass
    except Exception:
        pass

    # 매장명 통합(_apply_store_merges)이나 중복 업로드로 store_visit_log에 완전히 똑같은
    # (매장명·방문일·출처·내용) 행이 두 번 쌓이는 경우가 있어 — 그룹별로 가장 작은 id만 남기고 지운다.
    try:
        conn.execute("""DELETE FROM store_visit_log WHERE id NOT IN (
            SELECT MIN(id) FROM store_visit_log
            GROUP BY store_name, visit_date, source,
                     COALESCE(purpose,''), COALESCE(contact_person,''), COALESCE(our_content,''),
                     COALESCE(competitor_trend,''), COALESCE(action_item,'')
        )""")
    except Exception:
        pass

    # ── 매장현황 자유 입력 (직원현황/매장현황/지역상품권) — 현우가 직접 관리 (수정사항3) ──
    conn.execute("""CREATE TABLE IF NOT EXISTS visit_store_alias (
        store_name TEXT PRIMARY KEY,
        sales_name TEXT NOT NULL DEFAULT ''
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS store_profile (
        store_name TEXT PRIMARY KEY,
        staff_status TEXT DEFAULT '',
        store_status TEXT DEFAULT '',
        voucher_info TEXT DEFAULT '',
        updated_by TEXT DEFAULT '',
        updated_at TEXT DEFAULT ''
    )""")

    conn.execute("""CREATE TABLE IF NOT EXISTS store_communication (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        seller_name TEXT NOT NULL,
        comm_date TEXT NOT NULL,
        comm_type TEXT DEFAULT '방문',
        memo TEXT DEFAULT '',
        raw_memo TEXT DEFAULT '',
        created_by TEXT DEFAULT '',
        created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )""")
    try:
        sc_cols = [r[1] for r in conn.execute("PRAGMA table_info(store_communication)").fetchall()]
        if 'raw_memo' not in sc_cols:
            conn.execute("ALTER TABLE store_communication ADD COLUMN raw_memo TEXT DEFAULT ''")
    except Exception:
        pass
    conn.execute("""CREATE TABLE IF NOT EXISTS sns_info (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        seller_name TEXT UNIQUE,
        blog_url TEXT DEFAULT '',
        blog_name TEXT DEFAULT '',
        blog_platform TEXT DEFAULT '',
        blog_total_posts INTEGER DEFAULT 0,
        blog_latest_date TEXT DEFAULT '',
        blog_recent_30d INTEGER DEFAULT 0,
        blog_recent_titles TEXT DEFAULT '',
        blog_recent_links TEXT DEFAULT '',
        blog_keywords TEXT DEFAULT '',
        blog_has_product_post INTEGER DEFAULT 0,
        blog_score INTEGER DEFAULT 0,
        blog_grade TEXT DEFAULT '',
        last_searched TEXT DEFAULT '',
        memo TEXT DEFAULT '',
        updated_at TEXT DEFAULT ''
    )""")
    # 마이그레이션: 기존 테이블에 컬럼 추가
    try:
        sns_cols = [r[1] for r in conn.execute("PRAGMA table_info(sns_info)").fetchall()]
        new_cols = {
            'blog_platform': 'TEXT DEFAULT ""',
            'blog_total_posts': 'INTEGER DEFAULT 0',
            'blog_latest_date': 'TEXT DEFAULT ""',
            'blog_recent_30d': 'INTEGER DEFAULT 0',
            'blog_recent_titles': 'TEXT DEFAULT ""',
            'blog_recent_links': 'TEXT DEFAULT ""',
            'blog_keywords': 'TEXT DEFAULT ""',
            'blog_has_product_post': 'INTEGER DEFAULT 0',
            'blog_grade': 'TEXT DEFAULT ""',
            'last_searched': 'TEXT DEFAULT ""',
        }
        for col, typ in new_cols.items():
            if col not in sns_cols:
                conn.execute(f"ALTER TABLE sns_info ADD COLUMN {col} {typ}")
    except: pass

    # 인스타그램 피드/릴스 인증 게시물 (매장이 자사 제품 업로드 시 담당자가 등록 → 가산점 부여)
    conn.execute("""CREATE TABLE IF NOT EXISTS instagram_post (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        seller_name TEXT NOT NULL,
        post_url TEXT NOT NULL,
        post_type TEXT DEFAULT '피드',
        brand TEXT DEFAULT '',
        product_name TEXT DEFAULT '',
        score INTEGER DEFAULT 5,
        note TEXT DEFAULT '',
        registered_by TEXT DEFAULT '',
        posted_date TEXT DEFAULT '',
        created_at TEXT DEFAULT '',
        view_count INTEGER DEFAULT NULL,
        view_count_raw TEXT DEFAULT '',
        campaign_name TEXT DEFAULT '',
        UNIQUE(seller_name, post_url)
    )""")
    try:
        ip_cols = [r[1] for r in conn.execute("PRAGMA table_info(instagram_post)").fetchall()]
        for col, typ in [('view_count','INTEGER DEFAULT NULL'), ('view_count_raw',"TEXT DEFAULT ''"),
                          ('campaign_name',"TEXT DEFAULT ''")]:
            if col not in ip_cols:
                conn.execute(f"ALTER TABLE instagram_post ADD COLUMN {col} {typ}")
    except Exception:
        pass

    # ── 업무 탭 관련 테이블 ──────────────────────────
    conn.execute("""CREATE TABLE IF NOT EXISTS work_visit_coverage (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        year INTEGER NOT NULL,
        month INTEGER NOT NULL,
        manager TEXT NOT NULL,
        region TEXT NOT NULL,
        visited_count INTEGER DEFAULT 0,
        note TEXT DEFAULT '',
        updated_at TEXT DEFAULT '',
        UNIQUE(year, month, manager, region)
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS work_promotion (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        year INTEGER NOT NULL,
        month INTEGER NOT NULL,
        period_start TEXT DEFAULT '',
        period_end TEXT DEFAULT '',
        brand TEXT DEFAULT '',
        event_name TEXT DEFAULT '',
        target_channel TEXT DEFAULT '',
        prep_items TEXT DEFAULT '',
        status TEXT DEFAULT '예정',
        source_filename TEXT DEFAULT '',
        created_at TEXT DEFAULT '',
        detail_json TEXT DEFAULT ''
    )""")
    try:
        wp_cols = [r[1] for r in conn.execute("PRAGMA table_info(work_promotion)").fetchall()]
        if 'detail_json' not in wp_cols:
            conn.execute("ALTER TABLE work_promotion ADD COLUMN detail_json TEXT DEFAULT ''")
    except Exception:
        pass
    conn.execute("""CREATE TABLE IF NOT EXISTS work_kpi_manual (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        year INTEGER NOT NULL,
        month INTEGER NOT NULL,
        manager TEXT NOT NULL,
        item_key TEXT NOT NULL,
        target REAL DEFAULT NULL,
        actual REAL DEFAULT NULL,
        updated_at TEXT DEFAULT '',
        UNIQUE(year, month, manager, item_key)
    )""")

    # 목표 성장률(%) — 연도·담당자 단위로 기본값(month=0)을 두고, 특정 월만 다르게 쓰고 싶으면
    # 그 월(1~12)에 따로 저장한다. 목표 = 전년 동월 실적 × (1 + rate_pct/100)
    conn.execute("""CREATE TABLE IF NOT EXISTS work_growth_rate (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        year INTEGER NOT NULL,
        manager TEXT NOT NULL,
        month INTEGER NOT NULL DEFAULT 0,
        rate_pct REAL NOT NULL DEFAULT 5.0,
        updated_at TEXT DEFAULT '',
        UNIQUE(year, manager, month)
    )""")

    # (구) 브랜드×월 단위 공급율표는 제품별로 할인율이 다르고 행사마다 기간이 다른 실제 운영 방식과
    # 맞지 않아 폐기 — 아래 행사(이벤트) 단위 + 제품별 공급율 구조로 대체한다.
    conn.execute("""CREATE TABLE IF NOT EXISTS promo_rate_card (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        year_month TEXT NOT NULL,
        brand TEXT NOT NULL,
        normal_rate REAL,
        event_rate REAL,
        note TEXT DEFAULT '',
        updated_at TEXT DEFAULT '',
        UNIQUE(year_month, brand)
    )""")

    # 행사(이벤트) 단위로 관리 — 하나의 행사는 이름+기간을 갖고, 그 안에서 브랜드×제품별로
    # '정상 공급율' vs '행사 공급율'이 따로 있다(같은 브랜드 안에서도 할인이 되는 제품과 안 되는
    # 제품이 섞여 있음). 공급가 = 소비자가 × 공급율이므로, 매장이 얻는 추가마진 ≈ 매출액 × (정상율−행사율)/100.
    conn.execute("""CREATE TABLE IF NOT EXISTS promo_event (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        date_start TEXT NOT NULL,
        date_end TEXT NOT NULL,
        note TEXT DEFAULT '',
        created_at TEXT DEFAULT ''
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS promo_event_rate (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        event_id INTEGER NOT NULL,
        brand TEXT NOT NULL,
        product_name TEXT NOT NULL,
        normal_rate REAL,
        event_rate REAL,
        normal_price REAL,
        event_price REAL,
        note TEXT DEFAULT '',
        updated_at TEXT DEFAULT '',
        UNIQUE(event_id, brand, product_name),
        FOREIGN KEY(event_id) REFERENCES promo_event(id)
    )""")
    try:
        per_cols = [r[1] for r in conn.execute("PRAGMA table_info(promo_event_rate)").fetchall()]
        if 'normal_price' not in per_cols:
            conn.execute("ALTER TABLE promo_event_rate ADD COLUMN normal_price REAL")
        if 'event_price' not in per_cols:
            conn.execute("ALTER TABLE promo_event_rate ADD COLUMN event_price REAL")
        # 수정사항(수량별 차등 공급율): 같은 제품 안에서 "5대 이상 60% / 10대 이상 58% / 20대 이상 57%"처럼
        # 주문 수량 구간별로 공급율·공급가가 달라지는 행사 조건을 그대로 등록해둘 수 있도록
        # tiers(JSON 배열: [{qty, rate, price, note}, ...])를 추가한다. 실제 매장별 추가마진 계산은
        # (이미) 실제 판매 단가와 정상 공급가를 직접 비교해서 구하므로 수량 구간이 달라도 자동으로
        # 정확히 반영되고, 이 tiers는 "어떤 구간 조건이 걸려 있었는지"를 화면/엑셀에 보여주는 용도다.
        if 'tiers' not in per_cols:
            conn.execute("ALTER TABLE promo_event_rate ADD COLUMN tiers TEXT DEFAULT ''")
    except Exception:
        pass

    # 행사(비고) 표기 분류 — 실제 기초데이터 비고란에는 행사 '전체 이름'이 아니라 "줄즈행사"처럼
    # 축약된 태그가 찍혀 있어서, 비고 매칭이 이름 전체와 비교하면 실패하고 날짜만으로 행사를 찾는
    # 폴백으로 빠져 같은 날 겹치는 다른 행사(다른 브랜드)까지 섞여버리는 문제가 있었다.
    # note_tags에 실제 비고에 쓰인 정확한 표기를 등록해두면 그 표기와 정확히 일치하는 판매건만 잡는다.
    try:
        pe_cols = [r[1] for r in conn.execute("PRAGMA table_info(promo_event)").fetchall()]
        if 'note_tags' not in pe_cols:
            conn.execute("ALTER TABLE promo_event ADD COLUMN note_tags TEXT DEFAULT ''")
        if 'exclude_keywords' not in pe_cols:
            conn.execute("ALTER TABLE promo_event ADD COLUMN exclude_keywords TEXT DEFAULT ''")
        if 'exclude_items' not in pe_cols:
            conn.execute("ALTER TABLE promo_event ADD COLUMN exclude_items TEXT DEFAULT ''")
        if 'terms_note' not in pe_cols:
            conn.execute("ALTER TABLE promo_event ADD COLUMN terms_note TEXT DEFAULT ''")
    except Exception:
        pass

    # '줄즈레카로통합행사'(줄레행사) 공급가 추가 인하 조건 — 화면에서 직접 등록한 적이 없다면
    # 기본값으로 채워둔다. 이 내용이 비어 있으면 매장 추가마진이 왜 더 붙는지 알아보기 어렵다.
    try:
        conn.execute("""UPDATE promo_event SET terms_note=?
            WHERE (terms_note IS NULL OR terms_note='') AND note_tags LIKE '%줄레행사%'""",
            ("- 공급가 추가 인하\n"
             "1) 신생아유모차 + 신생아카시트 구매 시 5만원 공급가 할인\n"
             "2) 신생아유모차 + 토들러,주니어카시트 구매 시 3만원 공급가 할인\n"
             "3) 휴대용유모차 + 신생아카시트 구매 시 5만원 공급가 할인\n"
             "4) 휴대용유모차 + 토들러,주니어카시트 구매 시 3만원 공급가 할인\n"
             "* 단, 두 브랜드 모두 직송으로 처리되어야 함(매장재고 판매 시 할인 불가)",))
    except Exception:
        pass

    # 수정사항2: 줄즈=유모차, 레카로=카시트인 행사들에서 TAFTOYS·보행기 품목그룹은 행사 대상이
    # 아니므로, 비고가 우연히 일치해도 항상 빠지도록 기본 제외품목을 1회성으로 시딩한다(idempotent).
    try:
        conn.execute("""UPDATE promo_event SET exclude_items='TAFTOYS,보행기'
            WHERE (exclude_items IS NULL OR exclude_items='')
              AND note_tags IN ('줄즈행사', '레카로행사', '줄레행사')""")
    except Exception:
        pass

    # 알려주신 3개 행사의 비고 표기를 1회성으로 시딩 (이미 등록돼 있으면 건드리지 않음, idempotent)
    _NOTE_TAG_SEEDS = [
        ('%줄즈%', '%코엑스페어%', '2026-10-23', '줄즈행사'),
        ('%ADAC%', '%레카로%', '2026-10-23', '레카로행사'),
        # 실제 기초데이터 비고에는 '줄레행사'가 아니라 '줄즈레카로행사'로 찍혀서, 두 표기를
        # 모두 등록해둔다(한쪽만 등록돼 있으면 실제 판매건이 하나도 안 잡히는 문제가 있었음).
        ('%줄즈%', '%레카로%', '2026-10-23', '줄레행사,줄즈레카로행사'),
    ]
    try:
        for name_like1, name_like2, dstart, tag in _NOTE_TAG_SEEDS:
            conn.execute("""UPDATE promo_event SET note_tags=?
                WHERE name LIKE ? AND name LIKE ? AND date_start=? AND (note_tags IS NULL OR note_tags='')""",
                (tag, name_like1, name_like2, dstart))
        # 기존에 이미 '줄레행사'만 등록돼 있던 행사도 '줄즈레카로행사' 표기를 추가로 인식하도록 보정
        conn.execute("""UPDATE promo_event SET note_tags='줄레행사,줄즈레카로행사'
            WHERE note_tags='줄레행사'""")
    except Exception:
        pass

    # '추석위크'(2026-09-18~27) 행사 4개 브랜드 공급조건 PDF를 근거로 한 초기값 —
    # 같은 브랜드라도 할인이 적용된 제품과 안 된 제품이 섞여 있어 제품 단위로 넣었다.
    # 제품명은 실제 판매현황에 찍히는 모델명 그대로 맞췄다(레카로는 '토론1'/'액시언1'/'제논1'처럼
    # 세대 번호가 붙어서 찍힌다 — 처음엔 이 번호를 빼고 넣어서 매칭이 안 됐던 적이 있었다).
    # 정상/행사 공급가격(원)도 함께 넣어서, 매출액에 %를 곱하는 대신 '수량 × (정상공급가−행사공급가)'로
    # 더 정확하게(매장이 실제로 덜 낸 금액 그대로) 추가마진을 계산한다.
    try:
        now_ts = datetime.now().strftime('%Y-%m-%d %H:%M')
        ev = conn.execute("SELECT id FROM promo_event WHERE name=? AND date_start=?", ('추석위크', '2026-09-18')).fetchone()
        if not ev:
            conn.execute("INSERT INTO promo_event (name, date_start, date_end, note, created_at) VALUES (?,?,?,?,?)",
                         ('추석위크', '2026-09-18', '2026-09-27', '엔픽스 추석위크 행사 (줄즈/레카로/원더폴드/ABC디자인)', now_ts))
            ev_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
        else:
            ev_id = ev[0]
        # (브랜드, 제품명, 정상율, 행사율, 정상공급가, 행사공급가, 비고)
        _CHUSEOK_SEED = [
            ('줄즈', '데이5', 62, 60, 979600, 948000, ''),
            ('줄즈', '허브2', 62, 60, 824600, 798000, ''),
            ('줄즈', '에어2', 62, 62, 520800, 520800, '행사 할인 없음(기존과 동일 공급율)'),
            ('줄즈', '에어2 한정판', 62, 62, 595200, 595200, '행사 할인 없음(기존과 동일 공급율)'),
            ('줄즈', '에어2 네스트 투 시트', 62, 62, 744000, 744000, '행사 할인 없음(기존과 동일 공급율)'),
            ('레카로', '토론1', 62, 60, 824600, 798000, ''),
            ('레카로', '제논1', 62, 62, 607600, 607600, '행사 할인 없음(기존과 동일 공급율)'),
            ('레카로', '벨릭스', 62, 60, 483600, 468000, ''),
            ('레카로', '액시언1', 62, 62, 359600, 359600, '행사 할인 없음(기존과 동일 공급율)'),
            # 품명 및 규격에는 '액시언1_페피타_한정판'으로 찍히지만(_promo_product_key가 '페피타'를
            # 감지하면 '페피타한정판'으로 고정 처리) 정규 액시언1(359,600원)과는 소비자가 자체가
            # 달라서(720,000원 기준) 반드시 분리해서 관리해야 함
            ('레카로', '페피타 한정판', 65, 65, 468000, 468000, '액시언1_페피타_한정판 — 소비자가 720,000원·판매가 630,000원 기준 65% 공급조건(행사 할인 여부 별도 확인 안 됨)'),
            ('원더폴드', '엘리트프로 2인승', 65, 65, 643500, 643500, '행사 할인 없음(기존과 동일 공급율)'),
            ('원더폴드', '엘리트프로 4인승', 65, 65, 838500, 838500, '행사 할인 없음(기존과 동일 공급율)'),
            ('원더폴드', '슈퍼맨 2인승', 68, 65, 945200, 903500, ''),
            ('원더폴드', '슈퍼맨 4인승', 68, 65, 1149200, 1098500, ''),
            ('원더폴드', '폭스바겐 2인승', 68, 65, 1421200, 1358500, ''),
            ('원더폴드', '폭스바겐 4인승', 68, 65, 1829200, 1748500, ''),
            ('원더폴드', 'L2', 65, 65, 903500, 903500, '행사 할인 없음(기존과 동일 공급율)'),
            ('원더폴드', 'L4', 65, 65, 1098500, 1098500, '행사 할인 없음(기존과 동일 공급율)'),
            ('ABC디자인', '태그', 62, 50, 545600, 440000, '절충형 유모차'),
            ('ABC디자인', '태그 단델리온골드', 62, 50, 607600, 490000, ''),
            ('ABC디자인', '슈타트듀오', 62, 55, 545600, 484000, ''),
            ('ABC디자인', '루프트', 62, 55, 359600, 319000, ''),
        ]
        for brand, product, normal_rate, event_rate, normal_price, event_price, note in _CHUSEOK_SEED:
            cur = conn.execute("""INSERT OR IGNORE INTO promo_event_rate
                (event_id, brand, product_name, normal_rate, event_rate, normal_price, event_price, note, updated_at)
                VALUES (?,?,?,?,?,?,?,?,?)""",
                (ev_id, brand, product, normal_rate, event_rate, normal_price, event_price, note, now_ts))
            # 이미 있던(예전 버전에서 제품명이 달라 들어간) 행이라도 가격 정보가 비어 있으면 채워준다
            if cur.rowcount == 0:
                conn.execute("""UPDATE promo_event_rate SET normal_price=COALESCE(normal_price,?), event_price=COALESCE(event_price,?)
                    WHERE event_id=? AND brand=? AND product_name=?""", (normal_price, event_price, ev_id, brand, product))
        # 예전 버전에서 '토론'/'액시언'/'제논'(세대번호 없이)으로 잘못 들어갔던 행은 실제 판매현황 표기(토론1 등)에
        # 맞춰 이름을 바로잡는다 — 이미 '토론1' 등으로 등록된 게 있으면 중복을 피해 예전 행을 지운다
        for old, new in [('토론', '토론1'), ('액시언', '액시언1'), ('제논', '제논1')]:
            has_new = conn.execute("SELECT 1 FROM promo_event_rate WHERE event_id=? AND brand='레카로' AND product_name=?", (ev_id, new)).fetchone()
            if has_new:
                conn.execute("DELETE FROM promo_event_rate WHERE event_id=? AND brand='레카로' AND product_name=?", (ev_id, old))
            else:
                conn.execute("UPDATE promo_event_rate SET product_name=? WHERE event_id=? AND brand='레카로' AND product_name=?", (new, ev_id, old))
    except Exception:
        pass

    # 수정1: 판매실적 업로드 시 원본 엑셀 파일을 그대로 보관 (기초데이터 시트 재현용)
    conn.execute("""CREATE TABLE IF NOT EXISTS sales_upload_file (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        upload_batch TEXT,
        year INTEGER,
        months TEXT DEFAULT '',
        filename TEXT DEFAULT '',
        file_b64 TEXT,
        uploaded_at TEXT DEFAULT ''
    )""")

    # ── 사은품 증정 관리 ──────────────────────────────
    conn.execute("""CREATE TABLE IF NOT EXISTS gift_usage_record (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        usage_date TEXT NOT NULL,
        store_name TEXT NOT NULL,
        brand TEXT DEFAULT '',
        item_name TEXT DEFAULT '',
        quantity INTEGER DEFAULT 1,
        unit_price INTEGER DEFAULT 0,
        consumer_amount INTEGER DEFAULT 0,
        cost_amount INTEGER DEFAULT 0,
        reason TEXT DEFAULT '',
        real_seller TEXT DEFAULT '',
        manager TEXT DEFAULT '',
        note TEXT DEFAULT '',
        usage_month TEXT DEFAULT '',
        source TEXT DEFAULT '수동입력',
        kakao_raw_text TEXT DEFAULT '',
        match_status TEXT DEFAULT '미확인',
        created_at TEXT DEFAULT ''
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS gift_ecount_record (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        upload_batch TEXT DEFAULT '',
        ecount_date_raw TEXT DEFAULT '',
        ecount_date TEXT DEFAULT '',
        voucher_no TEXT DEFAULT '',
        real_seller TEXT DEFAULT '',
        brand TEXT DEFAULT '',
        item_name TEXT DEFAULT '',
        quantity INTEGER DEFAULT 0,
        matched_usage_id INTEGER DEFAULT NULL,
        uploaded_at TEXT DEFAULT ''
    )""")
    # 마이그레이션: 예전 스키마는 (일자+매장+품목명)에 UNIQUE 제약이 걸려 있어서, 같은 날 같은 매장에
    # 같은 품목명으로 된 서로 다른(수량이 다른) 정상 전표가 있으면 뒤에 들어온 건의 수량이 통째로
    # 유실되는 심각한 버그가 있었다("이카운트에 분명 수량이 있는데 없다고 나옴"). 제약을 제거한다.
    try:
        idx_rows = conn.execute("PRAGMA index_list(gift_ecount_record)").fetchall()
        has_bad_unique = any(r[2] for r in idx_rows if 'sqlite_autoindex' in r[1])
        if has_bad_unique:
            conn.execute("""CREATE TABLE gift_ecount_record_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                upload_batch TEXT DEFAULT '',
                ecount_date_raw TEXT DEFAULT '',
                ecount_date TEXT DEFAULT '',
                voucher_no TEXT DEFAULT '',
                real_seller TEXT DEFAULT '',
                brand TEXT DEFAULT '',
                item_name TEXT DEFAULT '',
                quantity INTEGER DEFAULT 0,
                matched_usage_id INTEGER DEFAULT NULL,
                uploaded_at TEXT DEFAULT ''
            )""")
            old_cols = [r[1] for r in conn.execute("PRAGMA table_info(gift_ecount_record)").fetchall()]
            common = [c for c in ['id','upload_batch','ecount_date_raw','ecount_date','voucher_no','real_seller',
                                   'brand','item_name','quantity','matched_usage_id','uploaded_at'] if c in old_cols]
            conn.execute(f"INSERT INTO gift_ecount_record_new ({','.join(common)}) SELECT {','.join(common)} FROM gift_ecount_record")
            conn.execute("DROP TABLE gift_ecount_record")
            conn.execute("ALTER TABLE gift_ecount_record_new RENAME TO gift_ecount_record")
    except Exception:
        pass
    conn.execute("""CREATE TABLE IF NOT EXISTS gift_brand_quota (
        brand TEXT PRIMARY KEY,
        approved_qty INTEGER DEFAULT 0,
        updated_at TEXT DEFAULT ''
    )""")
    # 수정3/4: 매장명 3단계 검증(원본거래처명→실적용거래처명→거래처코드) 결과를 영구 저장해서
    # 같은 입력이 업로드 시점마다 다르게 해석되는 것을 방지하고, 한 번 확정된 매장은 항상 동일하게 인식되도록 한다.
    conn.execute("""CREATE TABLE IF NOT EXISTS gift_store_learned (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        key_type TEXT NOT NULL,
        key_value TEXT NOT NULL,
        canonical_name TEXT NOT NULL,
        updated_at TEXT DEFAULT '',
        UNIQUE(key_type, key_value)
    )""")
    # 이카운트 파일 재업로드로 인한 중복 방지는 '행 단위 유사도'가 아니라 '파일 자체가 동일한지'로 판단한다.
    # (일자+매장+품목명+수량 같은 필드는 서로 다른 진짜 거래끼리도 우연히 같을 수 있어서, 행 단위로
    # 중복이라 판단해 걸러내면 실제 데이터가 유실되는 심각한 문제가 생긴다 — 실제로 그런 사고가 있었음)
    conn.execute("""CREATE TABLE IF NOT EXISTS gift_ecount_upload_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        file_hash TEXT NOT NULL UNIQUE,
        filename TEXT DEFAULT '',
        row_count INTEGER DEFAULT 0,
        uploaded_at TEXT DEFAULT ''
    )""")
    try:
        gu_cols = [r[1] for r in conn.execute("PRAGMA table_info(gift_usage_record)").fetchall()]
        if 'store_key' not in gu_cols:
            conn.execute("ALTER TABLE gift_usage_record ADD COLUMN store_key TEXT DEFAULT ''")
        if 'ship_date' not in gu_cols:
            # 발송일자(이카운트 실제 발송일, 대사 매칭 기준) — 요청일자(usage_date, 카톡 등록일)와 별도 관리
            conn.execute("ALTER TABLE gift_usage_record ADD COLUMN ship_date TEXT DEFAULT ''")
        ge_cols = [r[1] for r in conn.execute("PRAGMA table_info(gift_ecount_record)").fetchall()]
        if 'store_key' not in ge_cols:
            conn.execute("ALTER TABLE gift_ecount_record ADD COLUMN store_key TEXT DEFAULT ''")
        if 'raw_seller' not in ge_cols:
            conn.execute("ALTER TABLE gift_ecount_record ADD COLUMN raw_seller TEXT DEFAULT ''")
        if 'trade_code' not in ge_cols:
            conn.execute("ALTER TABLE gift_ecount_record ADD COLUMN trade_code TEXT DEFAULT ''")
        if 'match_status' not in ge_cols:
            conn.execute("ALTER TABLE gift_ecount_record ADD COLUMN match_status TEXT DEFAULT ''")
        if 'match_note' not in ge_cols:
            conn.execute("ALTER TABLE gift_ecount_record ADD COLUMN match_note TEXT DEFAULT ''")
        if 'file_hash' not in ge_cols:
            conn.execute("ALTER TABLE gift_ecount_record ADD COLUMN file_hash TEXT DEFAULT ''")
    except Exception:
        pass
    conn.execute("""CREATE TABLE IF NOT EXISTS work_retro (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        year INTEGER NOT NULL,
        month INTEGER NOT NULL,
        manager TEXT NOT NULL,
        keep_text TEXT DEFAULT '',
        problem_text TEXT DEFAULT '',
        try_text TEXT DEFAULT '',
        updated_at TEXT DEFAULT '',
        UNIQUE(year, month, manager)
    )""")

    # 기본 계정 — 없으면 생성, 있으면 비밀번호 보장
    conn.execute("INSERT OR IGNORE INTO users(email,password,name,role) VALUES(?,?,?,?)",
        ("hwkim@enfix.com","hwkim123!","관리자","admin"))
    conn.execute("INSERT OR IGNORE INTO users(email,password,name,role) VALUES(?,?,?,?)",
        ("user@visang.com","hwkim123!","일반사용자","user"))
    # Railway 재배포 후 비밀번호가 달라졌을 경우를 위해 강제 보장
    conn.execute("UPDATE users SET password=? WHERE email=? AND role='admin'",
        ("hwkim123!", "hwkim@enfix.com"))

    # 수정5: 기존에 업로드돼 있던 방문 보고서(store_visit_report)를 새 누적 방문이력
    # (store_visit_log)으로 1회 이관 — 이미 이관된 적 있으면(=store_visit_log에 source='migrated' 행이
    # 하나라도 있으면) 다시 돌리지 않는다.
    try:
        already = conn.execute("SELECT 1 FROM store_visit_log WHERE source='migrated' LIMIT 1").fetchone()
        if not already:
            old_rows = conn.execute("SELECT * FROM store_visit_report").fetchall()
            for r in old_rows:
                r = dict(r)
                our_content, competitor_trend, action_item = '', '', ''
                # raw_xlsx_b64가 남아있으면 원본을 다시 파싱해서 "타사 동향"/"조치사항"을 분리해낸다
                # (DB에는 이미 합쳐진 followup_text만 남아있어서, 가능하면 원본에서 다시 뽑는 게 더 정확함)
                if r.get('raw_xlsx_b64'):
                    try:
                        import base64 as _b64
                        src_bytes = _b64.b64decode(r['raw_xlsx_b64'])
                        src_wb = openpyxl.load_workbook(io.BytesIO(src_bytes), data_only=True)
                        src_ws = src_wb[src_wb.sheetnames[0]]
                        reparsed = _parse_visit_report_sheet(src_ws, r.get('source_filename', ''))
                        if reparsed:
                            our_content = _format_our_content(reparsed['content'], reparsed['requests'])
                            competitor_trend = reparsed.get('competitor_text', '')
                            action_item = reparsed.get('action_text', '')
                    except Exception:
                        pass
                if not our_content and not competitor_trend and not action_item:
                    # 원본 재파싱이 안 되면 DB에 저장된 값으로 대체 (자사내용/타사동향+조치사항 합본)
                    try:
                        content = json.loads(r.get('content_json') or '{}')
                        requests_list = json.loads(r.get('request_json') or '[]')
                    except Exception:
                        content, requests_list = {}, []
                    our_content = _format_our_content(content, requests_list)
                    action_item = r.get('followup_text', '') or ''
                _upsert_visit_log(conn, store_name=r['store_name'], visit_date=r['visit_date'],
                                   our_content=our_content, competitor_trend=competitor_trend,
                                   action_item=action_item, manager=r.get('manager', ''),
                                   author=r.get('author', ''), source='migrated', source_report_id=r['id'])
    except Exception:
        pass

    # 수정사항4: 과거(중복 방지 로직 적용 전)에 같은 매장·같은 방문일로 중복 저장된
    # store_visit_log 행을 한 번 정리한다. 매번 서버가 켜질 때마다 돌지만, 이미 정리된
    # 상태에서는 지울 게 없어 아무 일도 하지 않는 멱등(idempotent) 작업이다.
    # (단, source='manual'인 행끼리만 같은 날짜에 여러 개 있는 경우는 "같은 날 여러 번 방문"을
    #  의도적으로 허용한 것이므로 건드리지 않는다.)
    try:
        dup_keys = conn.execute("""SELECT store_name, visit_date FROM store_visit_log
            GROUP BY store_name, visit_date HAVING COUNT(*) > 1""").fetchall()
        for store_name, visit_date in dup_keys:
            rows = [dict(r) for r in conn.execute(
                "SELECT * FROM store_visit_log WHERE store_name=? AND visit_date=?",
                (store_name, visit_date)).fetchall()]
            if len(rows) < 2 or all(r['source'] == 'manual' for r in rows):
                continue  # 의도된 "같은 날 여러 번 방문"(전부 수동 입력) — 그대로 둔다
            text_fields = ['purpose', 'contact_person', 'our_content', 'competitor_trend', 'action_item',
                           'due_date', 'status', 'expense_type', 'expense_note']

            def _richness(r):
                score = sum(len(str(r.get(f) or '')) for f in text_fields)
                return (score, 1 if (r.get('expense_amount') or 0) else 0, r['id'])
            best = max(rows, key=_richness)
            for r in rows:
                if r['id'] != best['id']:
                    conn.execute("DELETE FROM store_visit_log WHERE id=?", (r['id'],))
    except Exception:
        pass
    try:
        _dedupe_visit_log(conn)
    except Exception:
        pass

    conn.commit(); conn.close()

# ── 인증 ──────────────────────────────────────
def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user" not in session:
            if request.path.startswith("/api/"):
                return jsonify({"error":"unauthorized"}), 401
            return redirect("/login")
        return f(*args, **kwargs)
    return decorated

def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get("user",{}).get("role") != "admin":
            return jsonify({"error":"forbidden"}), 403
        return f(*args, **kwargs)
    return login_required(decorated)

# ── 페이지 라우트 ──────────────────────────────
@app.route("/")
@login_required
def index():
    return redirect("/dashboard")

@app.route("/login", methods=["GET","POST"])
def login():
    if request.method == "POST":
        d = request.json
        conn = get_db()
        user = conn.execute("SELECT * FROM users WHERE email=? AND password=?",
            (d.get("email",""), d.get("password",""))).fetchone()
        conn.close()
        if user:
            session["user"] = dict(user)
            return jsonify({"ok":True, "role": user["role"]})
        return jsonify({"ok":False, "msg":"이메일 또는 비밀번호가 올바르지 않습니다."}), 401
    return render_template("index.html", regions=REGIONS)

@app.route("/api/reset-admin", methods=["POST"])
def api_reset_admin():
    """비상 관리자 계정 리셋 — 배포 후 로그인 불가 시 사용"""
    secret = request.json.get("secret","") if request.is_json else request.form.get("secret","")
    if secret != "enfix2024reset":
        return jsonify({"ok": False}), 403
    conn = get_db()
    conn.execute("UPDATE users SET password=? WHERE email=?", ("hwkim123!", "hwkim@enfix.com"))
    conn.execute("INSERT OR IGNORE INTO users(email,password,name,role) VALUES(?,?,?,?)",
        ("hwkim@enfix.com","hwkim123!","관리자","admin"))
    conn.commit(); conn.close()
    return jsonify({"ok": True, "msg": "관리자 비밀번호가 hwkim123! 으로 초기화됐습니다"})


@app.route("/logout")
def logout():
    session.clear()
    return redirect("/login")

# ── 대시보드 API ───────────────────────────────
@app.route("/api/dashboard")
@login_required
def api_dashboard():
    y = request.args.get("year", str(datetime.now().year))
    conn = get_db()
    total_branches = conn.execute("SELECT COUNT(*) FROM branches").fetchone()[0]
    active = conn.execute("SELECT COUNT(*) FROM branches WHERE status='운영중'").fetchone()[0]

    # 판매현황(sales_data) 기반 실적
    sd_total = conn.execute("""SELECT SUM(total) t, COUNT(*) c FROM sales_data
        WHERE sale_date LIKE ?""", (f"{y}%",)).fetchone()

    # 월별: sales_data 기반
    monthly_sd = [dict(r) for r in conn.execute("""
        SELECT CAST(strftime('%m', sale_date) AS INTEGER) month, SUM(total) actual, COUNT(*) cnt
        FROM sales_data WHERE sale_date LIKE ? AND sale_date != ''
        GROUP BY month ORDER BY month""", (f"{y}%",)).fetchall()]
    # 목표는 항상 15억으로 고정 (수정4)
    MONTHLY_TARGET_FIXED = 1_500_000_000
    monthly = []
    for m in range(1, 13):
        sd_row = next((r for r in monthly_sd if r["month"]==m), None)
        monthly.append({"month": m, "target": MONTHLY_TARGET_FIXED,
                        "actual": sd_row["actual"] if sd_row else 0})

    # TOP5 판매처 (real_seller 기준)
    top5 = [dict(r) for r in conn.execute("""
        SELECT real_seller name, SUM(total) total FROM sales_data
        WHERE sale_date LIKE ? AND real_seller != ''
        GROUP BY real_seller ORDER BY total DESC LIMIT 5""",
        (f"{y}%",)).fetchall()]

    # 지역별 (branches + sales_data 조인 — real_seller 기준)
    region_stats = [dict(r) for r in conn.execute("""
        SELECT b.region, SUM(sd.total) total
        FROM sales_data sd JOIN branches b ON sd.real_seller=b.name
        WHERE sd.sale_date LIKE ?
        GROUP BY b.region ORDER BY total DESC""", (f"{y}%",)).fetchall()]

    conn.close()
    total_actual = int(sd_total["t"] or 0)
    total_count  = int(sd_total["c"] or 0)
    return jsonify({
        "total_branches": total_branches,
        "active_branches": active,
        "total_target": 0,
        "total_actual": total_actual,
        "total_count": total_count,
        "achievement": 0,
        "monthly": monthly,
        "top5": top5,
        "region_stats": region_stats,
    })

# ── 판매처(지사) API ───────────────────────────
@app.route("/api/branches")
@login_required
def api_branches():
    region = request.args.get("region","")
    status = request.args.get("status","")
    q_str  = request.args.get("q","").strip()
    conn = get_db()
    q = "SELECT * FROM branches WHERE 1=1"
    params = []
    if region: q += " AND region=?"; params.append(region)
    if status: q += " AND status=?"; params.append(status)
    if q_str:  q += " AND (name LIKE ? OR manager LIKE ? OR address LIKE ?)"; params+=[f"%{q_str}%"]*3
    q += " ORDER BY name"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    y = datetime.now().year
    # 판매현황(sales_data)에서 실적 연동 — 표기가 달라도 같은 매장이면 합산
    year_map = _work_sales_by_key(conn, f"{y}%")
    for row in rows:
        row["year_actual"] = int(year_map.get(_store_loose_key(row["name"]), 0))
    conn.close()
    return jsonify(rows)

@app.route("/api/branches", methods=["POST"])
@login_required
def api_branches_add():
    d = request.json
    conn = get_db()
    conn.execute("""INSERT INTO branches(name,ceo,ceo_phone,store_manager,store_manager_phone,
        region,manager,phone,email,address,status,note) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
        (d["name"],d.get("ceo",""),d.get("ceo_phone",""),d.get("store_manager",""),
         d.get("store_manager_phone",""),d.get("region",""),d.get("manager",""),
         d.get("phone",""),d.get("email",""),d.get("address",""),d.get("status","운영중"),d.get("note","")))
    conn.commit(); conn.close()
    return jsonify({"ok":True})

@app.route("/api/branches/<int:bid>", methods=["GET"])
@login_required
def api_branch_get(bid):
    conn = get_db()
    row = conn.execute("SELECT * FROM branches WHERE id=?", (bid,)).fetchone()
    conn.close()
    return jsonify(dict(row) if row else {})

@app.route("/api/branches/<int:bid>", methods=["PUT"])
@login_required
def api_branches_update(bid):
    d = request.json
    conn = get_db()
    conn.execute("""UPDATE branches SET name=?,ceo=?,ceo_phone=?,store_manager=?,
        store_manager_phone=?,region=?,manager=?,phone=?,email=?,address=?,status=?,note=?
        WHERE id=?""",
        (d["name"],d.get("ceo",""),d.get("ceo_phone",""),d.get("store_manager",""),
         d.get("store_manager_phone",""),d.get("region",""),d.get("manager",""),
         d.get("phone",""),d.get("email",""),d.get("address",""),d.get("status","운영중"),
         d.get("note",""),bid))
    conn.commit(); conn.close()
    return jsonify({"ok":True})

# ── 매장 정보 xlsx 업로드 ─────────────────────
def parse_region_from_address(addr):
    """주소에서 지역 추출"""
    addr = addr or ''
    region_map = [
        ('서울', '서울'), ('경기', '경기'), ('인천', '인천'), ('강원', '강원'),
        ('충북', '충북'), ('충남', '충남'), ('대전', '대전 세종'), ('세종', '대전 세종'),
        ('경북', '경북'), ('경남', '경남'), ('대구', '대구'), ('부산', '부산'),
        ('울산', '울산'), ('전북', '전북'), ('전남', '전남'), ('광주', '광주'),
        ('제주', '제주'),
    ]
    for key, region in region_map:
        if key in addr:
            return region
    return ''

def detect_region_from_name(name):
    """매장명에서 지역 자동 추출 (경기는 북부/남부로 세분화)"""
    name = name or ''

    # 경기북부 (10개 시·군): 고양, 남양주, 파주, 의정부, 양주, 구리, 포천, 동두천, 가평, 연천
    GG_NORTH = ['고양', '남양주', '파주', '의정부', '양주', '구리', '포천', '동두천', '가평', '연천', '일산']
    # 경기남부 (21개 시·군): 수원, 용인, 성남, 부천, 화성, 안산, 평택, 안양, 시흥, 광명,
    #   군포, 광주, 이천, 안성, 하남, 오산, 여주, 양평, 김포, 의왕, 과천
    GG_SOUTH = ['수원', '용인', '성남', '부천', '화성', '안산', '평택', '안양', '시흥', '광명',
                '군포', '이천', '안성', '하남', '오산', '여주', '양평', '김포', '의왕', '과천',
                '영통', '동탄', '판교', '분당', '서수원', '다산', '미사', '평촌', '산본']

    # 인천 (검단/청라 등 서구 포함) — 경기와 혼동 주의, 최우선 체크
    if any(k in name for k in ['인천', '부평', '송도', '계양', '검단', '청라', '연수', '남동']):
        return '인천'

    # 경기광주(경기도 광주시)는 광주광역시와 다르므로 최우선 체크
    if '경기광주' in name or '경기 광주' in name:
        return '경기남부'

    # 경기북부/남부 우선 체크 (일반 '경기' 이전에)
    for k in GG_NORTH:
        if k in name: return '경기북부'
    for k in GG_SOUTH:
        if k in name: return '경기남부'

    region_keywords = [
        # 특별시/광역시
        ('서울', '서울'), ('강남', '서울'), ('강북', '서울'), ('강서', '서울'),
        ('강동', '서울'), ('마포', '서울'), ('용산', '서울'), ('성북', '서울'),
        ('송파', '서울'), ('노원', '서울'), ('은평', '서울'), ('도봉', '서울'),
        ('관악', '서울'), ('동작', '서울'), ('영등포', '서울'), ('구로', '서울'),
        ('금천', '서울'), ('양천', '서울'), ('마곡', '서울'), ('목동', '서울'),
        ('부산', '부산'), ('해운대', '부산'), ('동래', '부산'), ('사하', '부산'),
        ('연제', '부산'), ('수영', '부산'), ('금정', '부산'), ('남구', '부산'),
        ('대구', '대구'), ('달성', '대구'), ('수성', '대구'), ('달서', '대구'),
        ('광주', '광주'), ('북구', '광주'), ('서구', '광주'),
        ('대전', '대전 세종'), ('유성', '대전 세종'), ('서대전', '대전 세종'),
        ('울산', '울산'),
        ('세종', '대전 세종'),
        # 경기 (북부/남부 키워드에 없는 나머지 — 광범위 매칭)
        ('경기', '경기남부'),
        # 강원
        ('강원', '강원'), ('춘천', '강원'), ('원주', '강원'), ('강릉', '강원'),
        ('속초', '강원'), ('동해', '강원'), ('삼척', '강원'), ('태백', '강원'),
        # 충청
        ('청주', '충북'), ('충주', '충북'), ('제천', '충북'),
        ('천안', '충남'), ('아산', '충남'), ('서산', '충남'), ('당진', '충남'),
        ('홍성', '충남'), ('공주', '충남'), ('보령', '충남'),
        # 전라
        ('전주', '전북'), ('익산', '전북'), ('군산', '전북'), ('완주', '전북'),
        ('목포', '전남'), ('여수', '전남'), ('순천', '전남'), ('나주', '전남'),
        ('광양', '전남'),
        # 경상
        ('포항', '경북'), ('경주', '경북'), ('구미', '경북'), ('안동', '경북'),
        ('영천', '경북'), ('경산', '경북'),
        ('창원', '경남'), ('진주', '경남'), ('김해', '경남'), ('양산', '경남'),
        ('거제', '경남'), ('통영', '경남'), ('밀양', '경남'),
        # 제주
        ('제주', '제주'), ('서귀포', '제주'),
    ]
    for keyword, region in region_keywords:
        if keyword in name:
            return region
    return ''

@app.route("/api/upload/stores", methods=["POST"])
@login_required
def upload_stores():
    """매장 정보 xlsx 업로드
    B열:업체구분, D열:거래처명, E열:실적용거래처명, F열:매장전화,
    G열:사장님이름, H열:사장연락처, I열:점장이름, J열:점장연락처,
    M열:담당자, N열:주소, O열:이메일
    """
    import zipfile as zf2, xml.etree.ElementTree as ET2
    f = request.files.get("file")
    if not f: return jsonify({"error": "파일이 없습니다"}), 400

    file_bytes = f.read()
    stores = []
    try:
        with zf2.ZipFile(io.BytesIO(file_bytes)) as z:
            strings = []
            if 'xl/sharedStrings.xml' in z.namelist():
                sst = z.read('xl/sharedStrings.xml').decode('utf-8')
                sr = ET2.fromstring(sst)
                ns2 = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
                for si in sr.findall(f'{{{ns2}}}si'):
                    strings.append(''.join(t.text or '' for t in si.findall(f'.//{{{ns2}}}t')))

            sheet_xml = z.read('xl/worksheets/sheet1.xml').decode('utf-8')
            root = ET2.fromstring(sheet_xml)
            ns2 = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

            def cell_val(cell, ns2=ns2, strings=strings):
                t = cell.get('t', '')
                is_el = cell.find(f'{{{ns2}}}is')
                v_el  = cell.find(f'{{{ns2}}}v')
                if is_el is not None:
                    return ''.join(x.text or '' for x in is_el.findall(f'.//{{{ns2}}}t'))
                if t == 's' and v_el is not None:
                    idx = int(v_el.text)
                    return strings[idx] if idx < len(strings) else ''
                return v_el.text or '' if v_el is not None else ''

            current_group = ''
            for row in root.findall(f'.//{{{ns2}}}row'):
                rnum = int(row.get('r', 0))
                if rnum < 5: continue  # 헤더 스킵 (4행이 헤더)

                vals = {}
                for c in row.findall(f'{{{ns2}}}c'):
                    ref = c.get('r', '')
                    col = ''.join(x for x in ref if x.isalpha())
                    v = cell_val(c)
                    if v: vals[col] = v

                # B열에 업체구분이 있으면 그룹 업데이트
                if 'B' in vals and vals['B'] not in ('업체구분', '※ 오프라인 거래처별 리스트'):
                    current_group = vals['B']

                # E열: 실적용거래처명이 기준 (없으면 D열 사용)
                name = vals.get('E', '').strip() or vals.get('D', '').strip()
                if not name: continue

                # 이름 정제: "이정현사장님" → "이정현", "이준석점장님" → "이준석"
                def clean_name(s):
                    return s.replace('사장님','').replace('점장님','').replace('매니저님','').replace('실장','').replace('과장','').strip()

                address = vals.get('N', '').strip()
                region  = parse_region_from_address(address) or detect_region_from_name(name)

                stores.append({
                    'name':                 name.replace('_', ' '),
                    'group':                current_group,
                    'phone':                vals.get('F', '').strip(),       # 매장 전화
                    'ceo':                  clean_name(vals.get('G', '')),   # 사장님 이름
                    'ceo_phone':            vals.get('H', '').strip(),       # 사장 연락처
                    'store_manager':        clean_name(vals.get('I', '') or vals.get('K', '')),  # 점장
                    'store_manager_phone':  vals.get('J', '').strip() or vals.get('L', '').strip(),  # 점장 연락처
                    'manager':              vals.get('M', '').strip(),       # 담당자(본사)
                    'address':              address,
                    'region':               region,
                    'email':                vals.get('O', '').strip(),
                    'note':                 current_group,
                })
    except Exception as e:
        return jsonify({"error": f"파일 파싱 오류: {str(e)}"}), 400

    # preview 모드
    if request.args.get('preview') == '1':
        return jsonify({"stores": stores, "count": len(stores)})

    # 저장
    conn = get_db()
    added, updated = 0, 0
    for s in stores:
        existing = conn.execute("SELECT id FROM branches WHERE name=?", (s['name'],)).fetchone()
        if existing:
            conn.execute("""UPDATE branches SET phone=?,ceo=?,ceo_phone=?,store_manager=?,
                store_manager_phone=?,manager=?,address=?,region=?,email=?,note=?
                WHERE id=?""", (s['phone'],s['ceo'],s['ceo_phone'],s['store_manager'],
                s['store_manager_phone'],s['manager'],s['address'],s['region'],s['email'],
                s['note'],existing['id']))
            updated += 1
        else:
            conn.execute("""INSERT INTO branches(name,region,ceo,ceo_phone,store_manager,
                store_manager_phone,manager,phone,address,email,status,note)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
                (s['name'],s['region'],s['ceo'],s['ceo_phone'],s['store_manager'],
                 s['store_manager_phone'],s['manager'],s['phone'],s['address'],
                 s['email'],'운영중',s['note']))
            added += 1
    conn.commit(); conn.close()
    return jsonify({"ok": True, "added": added, "updated": updated, "total": len(stores)})

# ── 판매부수 페이지용 — 매장별 실적 ──────────────
@app.route("/api/sales-by-store")
@login_required
def api_sales_by_store():
    year   = request.args.get("year",   str(datetime.now().year))
    seller = request.args.get("seller", "").strip()
    month  = request.args.get("month",  "").strip()
    channel = request.args.get("channel", "").strip()  # '오프라인' / '백화점' / '' (전체)
    conn   = get_db()

    if month:
        date_cond = f"{year}-{month.zfill(2)}%"
    else:
        date_cond = f"{year}%"

    channel_sql = " AND channel=?" if channel else ""
    channel_params = [channel] if channel else []

    if seller:
        # aliases 포함 조회 (하남미시점 → 하남미사점 등)
        db_names = get_all_real_sellers_for(seller)
        placeholders = ','.join('?' for _ in db_names)
        rows = [dict(r) for r in conn.execute(f"""
            SELECT ? AS seller_name,
                   CAST(strftime('%m', sale_date) AS INTEGER) AS month,
                   COUNT(*) cnt, SUM(total) total, SUM(quantity) qty
            FROM sales_data
            WHERE real_seller IN ({placeholders}) AND sale_date LIKE ? AND sale_date != ''{channel_sql}
            GROUP BY month ORDER BY month""", [seller] + db_names + [date_cond] + channel_params).fetchall()]
        conn.close()
        return jsonify(rows)
    else:
        rows = [dict(r) for r in conn.execute(f"""
            SELECT real_seller AS seller_name,
                   COUNT(*) cnt, SUM(total) total, SUM(quantity) qty
            FROM sales_data
            WHERE sale_date LIKE ? AND real_seller != '' AND real_seller IS NOT NULL{channel_sql}
            GROUP BY real_seller ORDER BY real_seller""", [date_cond] + channel_params).fetchall()]
        conn.close()

        # 표시명으로 그룹화 (베이비하우스 하남미시점 + 하남미사점 → 하남미사점으로 합산)
        from collections import defaultdict
        merged = defaultdict(lambda: {'cnt':0,'total':0,'qty':0})
        for r in rows:
            display_nm = display_seller(r['seller_name'])
            if is_hidden_seller(r['seller_name']): continue
            merged[display_nm]['cnt']   += r['cnt']
            merged[display_nm]['total'] += r['total']
            merged[display_nm]['qty']   += r['qty']
        rows = [{'seller_name':k, **v} for k,v in merged.items()]

        def brand_sort_key(r):
            nm = (r['seller_name'] or '').replace('_', ' ').lower()
            if '베이비하우스' in nm: return (0, -r['total'])
            if '링크맘' in nm:      return (1, -r['total'])
            if '베이비파크' in nm:  return (2, -r['total'])
            if '베네피아' in nm:    return (3, -r['total'])
            return (9, -r['total'])

        rows.sort(key=brand_sort_key)
        # 화면 표시명 변환 + 숨김 처리
        rows = [r for r in rows if not is_hidden_seller(r['seller_name'])]
        for r in rows:
            r['seller_name'] = display_seller(r['seller_name'])
        return jsonify(rows)


@app.route("/api/sales/trend")
@login_required
def api_sales_trend():
    """매장별 최근 월별 매출 흐름 분석 — 추세 계산"""
    year  = request.args.get("year",  str(datetime.now().year))
    conn  = get_db()

    # 매장별 월별 매출
    monthly = conn.execute("""
        SELECT real_seller, CAST(strftime('%m', sale_date) AS INTEGER) mo,
               SUM(total) total, SUM(quantity) qty
        FROM sales_data
        WHERE real_seller!='' AND sale_date LIKE ? AND sale_date!=''
        GROUP BY real_seller, mo ORDER BY real_seller, mo
    """, (f"{year}%",)).fetchall()

    # 전체 연매출
    totals = {r[0]:r[1] for r in conn.execute("""
        SELECT real_seller, SUM(total) FROM sales_data
        WHERE real_seller!='' AND sale_date LIKE ? AND sale_date!=''
        GROUP BY real_seller
    """, (f"{year}%",)).fetchall()}
    conn.close()

    # 매장별 월 데이터 집계
    from collections import defaultdict
    seller_months = defaultdict(lambda: defaultdict(lambda: {'total':0,'qty':0}))
    for r in monthly:
        seller_months[r[0]][r[1]]['total'] = r[2]
        seller_months[r[0]][r[1]]['qty']   = r[3]

    def calc_trend(monthly_vals):
        """최근 3개월 평균 대비 직전 3개월 평균으로 추세 계산"""
        if len(monthly_vals) < 2: return 0, 'none'
        # 선형 회귀 기울기 (간단 버전)
        n = len(monthly_vals)
        xs = list(range(n))
        ys = [v for v in monthly_vals]
        x_mean = sum(xs)/n; y_mean = sum(ys)/n
        num = sum((x-x_mean)*(y-y_mean) for x,y in zip(xs,ys))
        den = sum((x-x_mean)**2 for x in xs)
        slope = num/den if den else 0
        # 최근 2개월 변화
        pct = (ys[-1]-ys[-2])/ys[-2]*100 if ys[-2] else 0
        # 방향 판정
        if slope > y_mean * 0.05: direction = 'up'
        elif slope < -y_mean * 0.05: direction = 'down'
        else: direction = 'stable'
        return round(slope), direction, round(pct, 1)

    result = []
    for seller, months_data in seller_months.items():
        sorted_months = sorted(months_data.items())
        monthly_totals = [v['total'] for _, v in sorted_months]
        monthly_list   = [{'mo': m, 'total': v['total'], 'qty': v['qty']}
                          for m, v in sorted_months]

        if len(monthly_totals) < 2:
            direction = 'none'; slope = 0; pct = 0
        else:
            slope, direction, pct = calc_trend(monthly_totals)

        # 최고/최저 달
        peak_mo   = max(sorted_months, key=lambda x:x[1]['total'], default=(0,{'total':0}))
        trough_mo = min(sorted_months, key=lambda x:x[1]['total'], default=(0,{'total':0}))

        # 연속 상승/하락 스트릭
        streak = 0; streak_dir = 'none'
        if len(monthly_totals) >= 2:
            streak_dir = 'up' if monthly_totals[-1] > monthly_totals[-2] else 'down'
            for i in range(len(monthly_totals)-1, 0, -1):
                if streak_dir == 'up' and monthly_totals[i] > monthly_totals[i-1]: streak += 1
                elif streak_dir == 'down' and monthly_totals[i] < monthly_totals[i-1]: streak += 1
                else: break

        result.append({
            'seller_name': seller,
            'year_total':  totals.get(seller, 0),
            'monthly':     monthly_list,
            'direction':   direction,
            'slope':       slope,
            'pct_last':    pct,
            'peak_mo':     peak_mo[0],
            'peak_total':  peak_mo[1]['total'],
            'trough_mo':   trough_mo[0],
            'trough_total':trough_mo[1]['total'],
            'streak':      streak,
            'streak_dir':  streak_dir,
            'month_cnt':   len(monthly_list),
        })

    # 연매출 내림차순 정렬
    result.sort(key=lambda x: -x['year_total'])
    # 화면 표시명 변환 + 숨김 처리
    result = [r for r in result if not is_hidden_seller(r['seller_name'])]
    for r in result:
        r['seller_name'] = display_seller(r['seller_name'])
    return jsonify(result)

# ── 판매현황 — 판매처 수 전체 반환 ──────────────
# ── 판매실적 엑셀 내보내기 ────────────────────────
@app.route("/api/export/sales-monthly")
@login_required
def export_sales_monthly():
    year   = request.args.get("year",   str(datetime.now().year))
    month  = request.args.get("month",  "")
    seller = request.args.get("seller", "").strip()
    date_cond = f"{year}-{month.zfill(2)}%" if month else f"{year}%"
    conn = get_db()
    if seller:
        rows = [dict(r) for r in conn.execute("""
            SELECT ? AS seller_name, CAST(strftime('%m', sale_date) AS INTEGER) AS month,
                   COUNT(*) cnt, SUM(total) total, SUM(quantity) qty
            FROM sales_data WHERE real_seller=? AND sale_date LIKE ? AND sale_date != ''
            GROUP BY month ORDER BY month""", (seller, seller, date_cond)).fetchall()]
    else:
        rows = [dict(r) for r in conn.execute("""
            SELECT real_seller AS seller_name, COUNT(*) cnt, SUM(total) total, SUM(quantity) qty
            FROM sales_data WHERE sale_date LIKE ? AND real_seller != ''
            GROUP BY real_seller ORDER BY total DESC""", (date_cond,)).fetchall()]
    conn.close()
    buf = io.StringIO()
    w = csv.writer(buf)
    if seller:
        w.writerow(['매장명', '월', '판매건수', '판매수량', '판매금액'])
        for r in rows:
            w.writerow([r['seller_name'], f"{r['month']}월", r['cnt'], r['qty'], r['total']])
    else:
        w.writerow(['매장명', '판매건수', '판매수량', '판매금액'])
        for r in rows:
            w.writerow([r['seller_name'], r['cnt'], r['qty'], r['total']])
    buf.seek(0)
    fname = f"월별실적_{year}{'_'+month+'월' if month else ''}.csv"
    return send_file(io.BytesIO(buf.getvalue().encode('utf-8-sig')), mimetype='text/csv',
                     as_attachment=True, download_name=fname)

@app.route("/api/export/sales-weekly")
@login_required
def export_sales_weekly():
    year   = request.args.get("year",   str(datetime.now().year))
    month  = request.args.get("month",  "")
    seller = request.args.get("seller", "").strip()
    from datetime import datetime as dt2, timedelta
    qp = ["sale_date != ''"]
    pp = []
    if month: qp.append("sale_date LIKE ?"); pp.append(f"{year}-{month.zfill(2)}%")
    else:     qp.append("sale_date LIKE ?"); pp.append(f"{year}%")
    if seller: qp.append("real_seller = ?"); pp.append(seller)
    conn = get_db()
    rows = [dict(r) for r in conn.execute(f"""
        SELECT strftime('%Y-%W', sale_date) AS week_key,
               COUNT(*) cnt, SUM(quantity) qty, SUM(total) total, MIN(sale_date) AS min_date
        FROM sales_data WHERE {' AND '.join(qp)} AND sale_date != ''
        GROUP BY week_key ORDER BY week_key""", pp).fetchall()]
    conn.close()
    def wr(ds):
        d = dt2.strptime(ds, "%Y-%m-%d"); wd=d.weekday()
        sun=d-timedelta(days=(wd+1)%7)
        return sun.strftime("%Y-%m-%d"), (sun+timedelta(days=6)).strftime("%Y-%m-%d")
    for r in rows:
        try: r['ws'],r['we']=wr(r['min_date'])
        except: r['ws']=r['we']=''
    buf = io.StringIO(); w = csv.writer(buf)
    w.writerow(['주차','기간 시작','기간 종료','판매건수','판매수량','판매금액'])
    for i,r in enumerate(rows):
        w.writerow([f"{i+1}주차",r['ws'],r['we'],r['cnt'],r['qty'],r['total']])
    buf.seek(0)
    fname = f"주별실적_{year}{'_'+month+'월' if month else ''}.csv"
    return send_file(io.BytesIO(buf.getvalue().encode('utf-8-sig')), mimetype='text/csv',
                     as_attachment=True, download_name=fname)

@app.route("/api/export/sales-ranking")
@login_required
def export_sales_ranking():
    year  = request.args.get("year",  str(datetime.now().year))
    month = request.args.get("month", "")
    date_cond = f"{year}-{month.zfill(2)}%" if month else f"{year}%"
    conn = get_db()
    rows = [dict(r) for r in conn.execute("""
        SELECT real_seller AS seller_name, COUNT(*) cnt, SUM(total) total, SUM(quantity) qty
        FROM sales_data WHERE sale_date LIKE ? AND real_seller != ''
        GROUP BY real_seller ORDER BY total DESC""", (date_cond,)).fetchall()]
    conn.close()
    buf = io.StringIO(); w = csv.writer(buf)
    w.writerow(['순위','매장명','판매금액','판매건수','판매수량'])
    for i,r in enumerate(rows):
        w.writerow([i+1,r['seller_name'],r['total'],r['cnt'],r['qty']])
    buf.seek(0)
    fname = f"매출순위_{year}{'_'+month+'월' if month else ''}.csv"
    return send_file(io.BytesIO(buf.getvalue().encode('utf-8-sig')), mimetype='text/csv',
                     as_attachment=True, download_name=fname)

# ── xlsx 엑셀 내보내기 헬퍼 ──────────────────────

# 브랜드 순서 (엑셀 열 순서)
# ── 매장명 별칭 매핑 ─────────────────────────────
SELLER_ALIAS = {
    # 관악점
    '주식회사 위드에이컴퍼니': '베이비하우스 관악점',
    '위드에이컴퍼니':          '베이비하우스 관악점',
    # 청라점
    '주식회사 티에스엘컴퍼니': '베이비하우스 청라점',
    '티에스엘컴퍼니':          '베이비하우스 청라점',
    # 대구점 통합
    '베이비하우스 대구':        '베이비하우스 대구점',
    # 동대전점 통합 (발육/용품 점포 → 동대전점)
    '주식회사 에스엘컴퍼니':               '베이비하우스 동대전점',
    '베이비하우스_동대전점_발육':           '베이비하우스 동대전점',
    '베이비하우스_동대전점_용품':           '베이비하우스 동대전점',
    '베이비하우스 동대전점 발육':           '베이비하우스 동대전점',
    '베이비하우스 동대전점 용품':           '베이비하우스 동대전점',
    # 대전점(대전세종점) — 동대전점과 별개 매장
    '베이비하우스 대전점':      '베이비하우스 대전세종점',
    '베이비하우스_대전점':      '베이비하우스 대전세종점',
    '베이비하우스 대전세종':    '베이비하우스 대전세종점',
    # 하남미사점
    '베이비하우스 하남미시점':  '베이비하우스 하남미사점',
    '베이비하우스 하남미사':    '베이비하우스 하남미사점',
    # 수정9: 부산동래점 → 동래점
    '베이비하우스 부산동래점':  '베이비하우스 동래점',
    '베이비하우스 동래':        '베이비하우스 동래점',
    '베이비하우스동래':         '베이비하우스 동래점',
    # 수정9: 동탄오산점 → 동탄점
    '베이비하우스 동탄오산점':  '베이비하우스 동탄점',
    # 군포점 (안양점 → 군포점)
    '베이비하우스 안양점':      '베이비하우스 군포점',
    # 부천점
    '베이비하우스 부천':        '베이비하우스 부천점',
    '부천 베이비하우스':        '베이비하우스 부천점',
    '베네피아 부천점':          '링크맘 부천점',
    # 일산점
    '베이비하우스 일산화정점':  '베이비하우스 일산점',
    # 광주점
    '광주베이비하우스':         '베이비하우스 광주점',
    '베이비하우스광주':         '베이비하우스 광주점',
    # 다산 (수정5: 베네피아 다산 = 베이비스토어 다산 → "베이비스토어 다산"으로 통일)
    '베네피아 다산':            '베이비스토어 다산',
    '베네피아다산':             '베이비스토어 다산',
    # 에이블베이비 → 링크맘 부산점
    '주식회사 에이블베이비':    '링크맘 부산점',
    '에이블베이비':             '링크맘 부산점',
    '에이블 부산':              '링크맘 부산점',
    # 수정9: 베투키 (DB에서 이미 '베이비 투 키즈'로 통합 완료)
    '주식회사 베이비투키즈':    '베이비 투 키즈',
    '베이비투키즈':             '베이비 투 키즈',
    '주식회사 베이비 투 키즈': '베이비 투 키즈',
    '베투키':                   '베이비 투 키즈',
    # 수정9: 베네피아 창원2호점 → 링크맘 창원2호점
    '베네피아 창원2호점(링크맘)': '링크맘 창원2호점',
    '베네피아 창원2호점':       '링크맘 창원2호점',
    # 수정3-13: 베네피아 창원점 → 링크맘 창원점
    '베네피아 창원점':          '링크맘 창원점',
    # 수정3-14: 링크맘 하남초일점 → 링크맘 하남점
    '링크맘 하남초일점':        '링크맘 하남점',
    # 신규: 링크맘 부산점 송정 → 링크맘 부산점
    '링크맘 부산점 송정':       '링크맘 부산점',
    '링크맘 부산점송정':        '링크맘 부산점',
    # 신규: 링크맘 판교 → 베이비스토리 판교 → 베이비스토리(판교점)
    '링크맘 판교':              '베이비스토리 판교점',
    '베이비스토리 판교':        '베이비스토리 판교점',
    # 신규: 링크맘 대전점 → 베이비페어365 대전점
    '링크맘 대전점':            '베이비페어365 대전점',
    # 신규: 부천디에스컴퍼니 → 베이비하우스 부천점
    '부천디에스컴퍼니':          '베이비하우스 부천점',
    '주식회사 부천디에스컴퍼니': '베이비하우스 부천점',
    # 은평점 (베이비파크 은평 = 베이비하우스 은평점, 같은 매장)
    '베이비파크 은평':          '베이비하우스 은평점',
    '베이비파크 은평점':        '베이비하우스 은평점',
    # 수정3-9: 베이비하우스 도봉 → 베이비하우스 도봉점
    '베이비하우스 도봉':        '베이비하우스 도봉점',
    # 베이비스토리
    '베이비스토리':             '베이비스토리 판교점',
    # 수정2(신규): 베이비스토리 딜리버리 = 베이비스토리 판교점과 동일 매장 → 합산
    '베이비스토리 딜리버리':    '베이비스토리 판교점',
    '베이비스토리딜리버리':     '베이비스토리 판교점',
    # 수정3(신규): 주식회사 베이비세븐 → 베이비세븐 아산점
    '주식회사 베이비세븐':      '베이비세븐 아산점',
    # 수정4(신규): 주식회사 에이치원컴퍼니 → 링크맘 의정부민락점
    '주식회사 에이치원컴퍼니':   '링크맘 의정부민락점',
    # 수정7(신규): 매장명 통합 정리
    '베네피아 평촌점':          '링크맘 평촌',
    '울산 베이비하우스_용품':   '베이비하우스 울산점',
    '울산 베이비하우스 용품':   '베이비하우스 울산점',
    '베이비스토어 주식회사':    '베이비스토어 다산',
    '베이비플러스 화곡점':      '링크맘 마곡점',
    '베네피아구로 (발육기)':    '링크맘 구로점',
    '베네피아구로(발육기)':     '링크맘 구로점',
    '청라베이비하우스':         '베이비하우스 청라점',
    # 링크맘 대전점 = 베이비페어365 대전점 (같은 매장, 베이비페어365로 통합)
    '링크맘 대전점':            '베이비페어365 대전점',
    # 수정(신규): 주식회사 티에스엘컴퍼니 → 베이비하우스 청라점 (실적용거래처명으로 확인됨)
    '주식회사 티에스엘컴퍼니':  '베이비하우스 청라점',
    # 수정(신규): 주식회사 더케이앤피 = 베이비하우스 동래점
    '주식회사 더케이앤피':      '베이비하우스 동래점',
    # 수정(신규 안전장치): 베이비하우스 광주가 다른 매장으로 잘못 해석되는 문제 방지 — 명시적으로 고정
    '베이비하우스 광주':        '베이비하우스 광주점',
    # 파주점 고객 데이터 → 삭제
    '베이비하우스 파주점/신성준고객': '',
}

# 화면 표시 전용 변환 (DB 값은 그대로, 보이는 이름만 변경)
DISPLAY_NAME = {
    # 하남미시점 오타 (DB에 남아있을 경우)
    '베이비하우스 하남미시점':           '베이비하우스 하남미사점',
    # 동대전점 (발육/용품 모두 동대전점으로 — DB에 남아있을 경우)
    '베이비하우스_동대전점_발육':        '베이비하우스 동대전점',
    '베이비하우스_동대전점_용품':        '베이비하우스 동대전점',
    '베이비하우스 동대전점 발육':        '베이비하우스 동대전점',
    '베이비하우스 동대전점 용품':        '베이비하우스 동대전점',
    '주식회사 에스엘컴퍼니':            '베이비하우스 동대전점',
    # 대전점 → 대전세종점 (동대전점과 별개)
    '베이비하우스 대전점':              '베이비하우스 대전세종점',
    '베이비하우스_대전점':              '베이비하우스 대전세종점',
    # 군포점 → 안양점 표시
    '베이비하우스 군포점':              '베이비하우스 안양점',
    # 부천, 일산
    '베네피아 부천점':                  '링크맘 부천점',
    '베이비하우스 일산화정점':          '베이비하우스 일산점',
    # 울산점
    '베이비하우스 울산점  엔픽스. 타프토이즈,카오스': '베이비하우스 울산점',
    '베이비하우스 울산점 엔픽스. 타프토이즈,카오스':  '베이비하우스 울산점',
    # 베이비스토리
    '베이비스토리':                     '베이비스토리 판교점',
    # 창원, 하남
    '베네피아 창원점':                  '링크맘 창원점',
    '링크맘 하남초일점':                '링크맘 하남점',
    # 도봉
    '베이비하우스 도봉':                '베이비하우스 도봉점',
    # 다산 (DB에서 이미 베이비스토어 다산으로 통합됐으나, 혹시 남아있을 경우)
    '베네피아 다산':                    '베이비스토어 다산',
    # 숨김 처리 (None = 표시 안 함)
    '베이비하우스 파주점/신성준고객':   None,
    # DB에 남아있을 경우 대비
    '베이비하우스 부산동래점':          '베이비하우스 동래점',
    '베이비하우스 동탄오산점':          '베이비하우스 동탄점',
    '베네피아 창원2호점(링크맘)':       '링크맘 창원2호점',
    '베네피아 창원2호점':              '링크맘 창원2호점',
    # 신규 매장 통합 표시
    '베이비스토리 딜리버리':            '베이비스토리 판교점',
    '주식회사 베이비세븐':              '베이비세븐 아산점',
    '주식회사 에이치원컴퍼니':          '링크맘 의정부민락점',
    '베네피아 평촌점':                  '링크맘 평촌',
    '울산 베이비하우스_용품':          '베이비하우스 울산점',
    '베이비스토어 주식회사':            '베이비스토어 다산',
    '베이비플러스 화곡점':              '링크맘 마곡점',
    '베네피아구로 (발육기)':            '링크맘 구로점',
    '청라베이비하우스':                 '베이비하우스 청라점',
    '주식회사 티에스엘컴퍼니':          '베이비하우스 청라점',
    '주식회사 더케이앤피':              '베이비하우스 동래점',
}

def display_seller(name):
    """화면 표시용 매장명 변환 (DB 저장값 → 표시명)"""
    if not name: return name
    return DISPLAY_NAME.get(name, name)

def is_hidden_seller(name):
    """숨겨야 할 매장인지 확인"""
    return DISPLAY_NAME.get(name) is None and name in DISPLAY_NAME

# 수정사항: 현우가 직접 관리하지 않는 매장(타 담당자/다른 유통망 거래처) — "판매처 현황 엑셀"에서
# 본인이 관리하는 매장 위주로 보이도록 제외한다. 전체 매출 집계·대시보드 등 다른 화면에는
# 영향을 주지 않도록, 이 명단은 판매처 현황 엑셀에서만 사용한다.
UNMANAGED_SELLERS = {
    '융건토이', '이케이원', '장난감마트 목포점', '장난감마트하당점 여수', '장난감마트하당점',
    '토이나라 청주점', '토이박사 서산점', '토이박사 청주점', '토이빌리지 의왕점',
    '토이스타 수원점', '토이스타 아산점', '토이스타 평택점', '토이스타 화성점', '토이스토리 아산점',
}

def is_unmanaged_seller(name):
    """현우가 관리하지 않는 매장인지 확인 (판매처 현황 엑셀 전용 필터)"""
    if not name:
        return False
    norm = re.sub(r'\s+', '', name)
    return any(norm == re.sub(r'\s+', '', u) for u in UNMANAGED_SELLERS)

def get_all_real_sellers_for(seller_name):
    """표시명에 해당하는 모든 DB real_seller 값 반환 (하남미시→미사 등 aliases 포함)"""
    # 표시명 → DB 저장명 역매핑
    reverse_map = {}
    for raw, display in DISPLAY_NAME.items():
        if display and display != raw:
            if display not in reverse_map:
                reverse_map[display] = []
            reverse_map[display].append(raw)
    # 해당 표시명에 매핑된 모든 DB 이름
    aliases = reverse_map.get(seller_name, [])
    # DB 저장명이 display_seller로 변환된 결과와 일치하는 것들
    db_names = [seller_name] + aliases
    return db_names
def resolve_seller(name):
    """매장명 정규화 — 별칭 매핑 + 불필요한 텍스트 제거"""
    import re as _re
    if not name: return name
    # 1. 별칭 매핑
    if name in SELLER_ALIAS: return SELLER_ALIAS[name]
    # 2. 매장명 뒤에 브랜드명/품목이 붙은 경우 제거
    #    예: "베이비하우스 울산점  엔픽스. 타프토이즈,카오스" → "베이비하우스 울산점"
    cleaned = _re.split(r'\s{2,}|\s*[,./]+\s*(?:엔픽스|줄즈|레카로|타프토이즈|카오스|원더폴드|ABC)', name)[0].strip()
    # 3. 앞뒤 공백 제거
    cleaned = cleaned.strip()
    return cleaned if cleaned else name

# ══════════════════════════════════════════════════════
# ── 매장 통합 규칙 (같은 매장인데 표기가 여러 개인 경우 대표명 하나로) ──
# ══════════════════════════════════════════════════════
STORE_MERGE_RULES = {
    '베이비하우스 안양점': ['베이비하우스 군포점', '베이비하우스_군포점', '베이비하우스군포점', '베이비하우스 군포'],
    '링크맘 창원2호점':    ['베네피아 창원2호점', '베네피아 창원 2호점', '베네피아 창원2호점(링크맘)',
                           '링크맘 창원 2호점', '링크맘_창원2호점', '베네피아_창원2호점'],
    '베이비하우스 대구점': ['베이비하우스 대구', '베이비하우스_대구', '베이비하우스_대구점', '베이비하우스대구점'],
    '링크맘 평촌점':       ['베네피아 평촌점', '베네피아 평촌', '링크맘 평촌', '링크맘_평촌점', '링크맘평촌점', '베네피아_평촌점'],
    '베이비하우스 일산점': ['베이비하우스일산점', '베이비하우스 일산', '베이비하우스_일산점'],
    '베이비 투 키즈':      ['베투키', '베이비투키즈', '주식회사 베이비투키즈', '베이비 투키즈', '베이비투 키즈'],
    '베이비하우스 울산점': ['울산 베이비하우스', '울산베이비하우스', '베이비하우스 울산', '베이비하우스_울산점',
                            '베이비하우스울산점', '울산 베이비하우스_용품', '울산 베이비하우스 용품'],
    '베이비하우스 안동점': ['에뜨와 안동점', '에뜨와 안동', '에뜨와안동점', '에뜨와_안동점', '베이비하우스 안동', '베이비하우스_안동점'],
    '베이비세븐 아산점':   ['주식회사 베이비세븐', '베이비세븐 아산', '베이비세븐_아산점'],
    '베이비하우스 용인점': ['주식회사 디에스와이아이씨', '디에스와이아이씨', '주식회사디에스와이아이씨',
                            '베이비하우스 용인', '베이비하우스_용인점', '베이비하우스용인점'],
}

# 새로 저장해줄 판매처 정보 (한 번만 반영 — 이후 화면에서 수정한 값은 덮어쓰지 않는다)
STORE_INFO_SEEDS = [
    {'seed_key': 'seed_베이비세븐아산점_v1', 'name': '베이비세븐 아산점', 'ceo': '채민영',
     'ceo_phone': '010-5431-1106', 'address': '충남 아산시 배방읍 월천1길 45', 'region': '충남', 'note': '베이비세븐'},
]

def _store_simple_key(name):
    return (name or '').replace(' ', '').replace('_', '').replace('(', '').replace(')', '').lower()

_STORE_SIMPLE_MAP = {}
for _canon, _variants in STORE_MERGE_RULES.items():
    # 대표명 자체가 다른 이름으로 바뀌는 예전 규칙(예: 안양점→군포점)이 남아있으면 통합이 꼬이므로 제거
    if SELLER_ALIAS.get(_canon) not in (None, _canon):
        SELLER_ALIAS.pop(_canon, None)
    if DISPLAY_NAME.get(_canon) not in (None, _canon):
        DISPLAY_NAME.pop(_canon, None)
    _STORE_SIMPLE_MAP[_store_simple_key(_canon)] = _canon
    for _v in _variants:
        SELLER_ALIAS[_v] = _canon          # 신규 업로드 때부터 대표명으로 저장
        DISPLAY_NAME[_v] = _canon          # 화면 표시도 대표명으로
        _STORE_SIMPLE_MAP[_store_simple_key(_v)] = _canon

def _canon_once(cur):
    for cand in (cur, cur.replace('_', ' ').strip()):
        if cand in SELLER_ALIAS:
            return SELLER_ALIAS[cand], True
    sk = _store_simple_key(cur)
    if sk in _STORE_SIMPLE_MAP:
        return _STORE_SIMPLE_MAP[sk], True
    return cur, False

def canon_store(name):
    """저장돼 있는 어떤 표기든 '대표 매장명' 하나로 통일 (띄어쓰기·언더바·별칭 모두 처리)"""
    if not name: return name
    cur = str(name).strip()
    for _ in range(4):
        nxt, hit = _canon_once(cur)
        if not hit: break
        if not nxt: return ''
        if nxt == cur: return cur
        cur = nxt
    cur2 = resolve_seller(cur.replace('_', ' ').strip())
    if cur2 != cur:
        nxt, hit = _canon_once(cur2)
        if hit and nxt: cur2 = nxt
    return cur2

def _store_loose_key(name):
    """매장 매칭용 느슨한 키 — 대표명으로 통일한 뒤 공백/언더바/끝의 '점'을 무시"""
    k = _store_simple_key(canon_store(name))
    return k[:-1] if k.endswith('점') else k

def _apply_store_merges(conn):
    """저장된 데이터 전체를 대표 매장명으로 통합 — 판매현황(real_seller), 판매처 관리(branches),
    진열/방문/SNS 등 매장명이 들어간 표를 한꺼번에 맞춘다. 여러 번 실행해도 결과가 같다(idempotent)."""
    stats = {'sales_renamed': 0, 'branches_merged': 0, 'other_renamed': 0, 'region_updated': 0, 'seeded': 0}
    conn.execute("CREATE TABLE IF NOT EXISTS app_migration_log (name TEXT PRIMARY KEY, applied_at TEXT)")

    # 1) 판매현황 매장명
    for (old,) in conn.execute("SELECT DISTINCT real_seller FROM sales_data WHERE real_seller!=''").fetchall():
        new = canon_store(old)
        if new and new != old:
            conn.execute("UPDATE sales_data SET real_seller=? WHERE real_seller=?", (new, old))
            stats['sales_renamed'] += 1

    # 2) 매장명이 들어간 다른 표들 (진열·방문·SNS 등) — 제약 충돌 시 그 행은 그대로 둔다
    skip_tables = {'sales_data', 'branches', 'sales_upload_file', 'app_migration_log', 'sqlite_sequence'}
    for (t,) in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall():
        if t in skip_tables or t.startswith('gift_'):
            continue
        try:
            cols = [r[1] for r in conn.execute(f"PRAGMA table_info({t})").fetchall()]
        except Exception:
            continue
        for col in ('seller_name', 'store_name', 'real_seller'):
            if col not in cols: continue
            try:
                for (old,) in conn.execute(f"SELECT DISTINCT {col} FROM {t} WHERE {col}!=''").fetchall():
                    new = canon_store(old)
                    if not new or new == old: continue
                    if t == 'display_record' and col == 'seller_name':
                        # 진열 기록은 (캠페인+매장+제품)이 유일 — 겹치면 더 큰 값을 남기고 합친다
                        for (rid, camp, prod, sc, qty, hd) in conn.execute(
                                "SELECT id, campaign_id, product_name, score, quantity, has_display FROM display_record WHERE seller_name=?", (old,)).fetchall():
                            ex = conn.execute("SELECT id, score, quantity, has_display FROM display_record WHERE seller_name=? AND campaign_id=? AND product_name=?",
                                              (new, camp, prod)).fetchone()
                            if ex:
                                conn.execute("UPDATE display_record SET score=?, quantity=?, has_display=? WHERE id=?",
                                             (max(ex[1] or 0, sc or 0), max(ex[2] or 0, qty or 0), max(ex[3] or 0, hd or 0), ex[0]))
                                conn.execute("DELETE FROM display_record WHERE id=?", (rid,))
                            else:
                                conn.execute("UPDATE display_record SET seller_name=? WHERE id=?", (new, rid))
                    else:
                        conn.execute(f"UPDATE OR IGNORE {t} SET {col}=? WHERE {col}=?", (new, old))
                    stats['other_renamed'] += 1
            except Exception:
                continue

    # 3) 판매처 관리(branches) — 같은 매장은 한 줄로 합치고 연락처·주소 등 정보도 합친다
    FIELDS = ['ceo', 'ceo_phone', 'store_manager', 'store_manager_phone', 'region', 'manager',
              'phone', 'email', 'address', 'contract_date', 'note']
    branches = [dict(r) for r in conn.execute("SELECT * FROM branches").fetchall()]
    groups = {}
    for b in branches:
        c = canon_store(b['name'])
        if not c:
            continue
        groups.setdefault(_store_simple_key(c), []).append((b, c))
    for key, members in groups.items():
        names = {c for _, c in members}
        target_name = sorted(names, key=lambda n: (0 if ' ' in n else 1, -len(n)))[0]
        if len(members) == 1 and members[0][0]['name'] == target_name:
            continue
        def _filled(b): return sum(1 for f in FIELDS if b.get(f))
        exact = [b for b, _ in members if b['name'] == target_name]
        target = max(exact or [b for b, _ in members], key=_filled)
        upd = {}
        for b, _ in members:
            if b['id'] == target['id']: continue
            for f in FIELDS:
                if not (target.get(f) or upd.get(f)) and b.get(f):
                    upd[f] = b[f]
        if any((b.get('status') == '운영중') for b, _ in members) and target.get('status') != '운영중':
            upd['status'] = '운영중'
        if target['name'] != target_name:
            upd['name'] = target_name
        if upd:
            conn.execute(f"UPDATE branches SET {', '.join(k + '=?' for k in upd)} WHERE id=?", list(upd.values()) + [target['id']])
        for b, _ in members:
            if b['id'] == target['id']: continue
            try:
                conn.execute("UPDATE OR IGNORE sales SET branch_id=? WHERE branch_id=?", (target['id'], b['id']))
                conn.execute("DELETE FROM sales WHERE branch_id=?", (b['id'],))
            except Exception:
                pass
            conn.execute("DELETE FROM branches WHERE id=?", (b['id'],))
            stats['branches_merged'] += 1

    # 4) 새로 저장해줄 판매처 정보 (한 번만)
    for seed in STORE_INFO_SEEDS:
        if conn.execute("SELECT 1 FROM app_migration_log WHERE name=?", (seed['seed_key'],)).fetchone():
            continue
        row = conn.execute("SELECT id, region, note FROM branches WHERE name=?", (seed['name'],)).fetchone()
        if row:
            conn.execute("UPDATE branches SET ceo=?, ceo_phone=?, address=?, region=CASE WHEN COALESCE(region,'')='' THEN ? ELSE region END, "
                         "note=CASE WHEN COALESCE(note,'')='' THEN ? ELSE note END WHERE id=?",
                         (seed['ceo'], seed['ceo_phone'], seed['address'], seed['region'], seed['note'], row[0]))
        else:
            conn.execute("INSERT INTO branches (name, ceo, ceo_phone, address, region, note, status) VALUES (?,?,?,?,?,?, '운영중')",
                         (seed['name'], seed['ceo'], seed['ceo_phone'], seed['address'], seed['region'], seed['note']))
        conn.execute("INSERT OR REPLACE INTO app_migration_log (name, applied_at) VALUES (?,?)",
                     (seed['seed_key'], datetime.now().strftime('%Y-%m-%d %H:%M')))
        stats['seeded'] += 1

    # 5) 지역 정리 — 대전·세종은 '대전 세종'으로 합쳐서 관리, 비어있는 지역은 이름/주소로 채움
    cur = conn.execute("UPDATE branches SET region='대전 세종' WHERE region IN ('대전','세종','대전세종','대전/세종','대전 / 세종')")
    stats['region_updated'] += cur.rowcount or 0
    for (bid, name, addr) in conn.execute(
            "SELECT id, name, address FROM branches WHERE region IS NULL OR region='' OR region='기타'").fetchall():
        rg = detect_region_from_name(name) or parse_region_from_address(addr)
        if rg:
            conn.execute("UPDATE branches SET region=? WHERE id=?", (rg, bid))
            stats['region_updated'] += 1
    return stats

# 백화점 운영사(거래처명 기준) — 오프라인 매장과 별도 채널로 구분
DEPARTMENT_STORE_COMPANIES = [
    '서양네트웍스', '서양네트웤스',
    '가이아코퍼레이션', '가이아 코퍼레이션', '가이아코포레이션',
]

def detect_channel(seller_name_raw, real_seller=''):
    """거래처명(원본 계약법인명) 또는 매장명 기준으로 채널(오프라인/백화점) 판별"""
    combined = f"{seller_name_raw or ''} {real_seller or ''}"
    for company in DEPARTMENT_STORE_COMPANIES:
        if company in combined:
            return '백화점'
    return '오프라인'

BRAND_ORDER = ['줄즈', '레카로', 'ABC디자인', '원더폴드', '카오스', '엔픽스', '타프토이즈']

def remap_group(group, item_name=''):
    """품목그룹을 브랜드명으로 정규화 — 브랜드 태그 우선 적용"""
    import re
    g    = str(group or '').strip()
    item = str(item_name or '')

    # 제품명에서 [브랜드] 태그 추출
    brand_match = re.match(r'\[([^\]]+)\]', item)
    brand_tag   = brand_match.group(1) if brand_match else ''
    bt_lower    = brand_tag.lower()

    # ── 브랜드 태그 우선 판단 ──────────────────────
    if '줄즈' in brand_tag:                          return '줄즈'
    if '레카로' in brand_tag:                        return '레카로'
    if 'abc' in bt_lower:                            return 'ABC디자인'
    if '원더폴드' in brand_tag:                      return '원더폴드'
    if '카오스' in brand_tag:                        return '카오스'
    if '엔픽스' in brand_tag:                        return '엔픽스'
    if '타프토이즈' in brand_tag or 'taft' in bt_lower: return '타프토이즈'

    # ── 그룹명 기반 매핑 (태그 없는 경우) ──────────
    GROUP_MAP = {
        '유모차':          '줄즈',      # 태그 없으면 줄즈 기본
        '웨건':            '원더폴드',
        '컨버터블카시트':  '레카로',
        '주니어카시트':    '레카로',
        '토들러카시트':    '레카로',
        '카시트':          '레카로',
        '식탁의자':        '카오스',
        '하이체어':        '엔픽스',
        '보행기':          '엔픽스',
        '쏘서':            '엔픽스',
        '점퍼루':          '엔픽스',
        '휴대용부스터':    '엔픽스',
        '흡착식기':        '엔픽스',
        'TAFTOYS':         '타프토이즈',
        '유아섬유류':      'ABC디자인',
    }
    return GROUP_MAP.get(g, g or '기타')

def normalize_item_name(name):
    """제품명에서 색상/옵션 완전 제거
    [줄즈]에어2_샌디타프 → [줄즈]에어2
    [레카로]토론1_엘레강트베이지_캐노피형 → [레카로]토론1
    [카오스]클랩하이체어_비치_내츄럴 → [카오스]클랩하이체어
    [원더폴드]W시리즈 엘리트프로_2인승_제트블랙 → [원더폴드]W시리즈 엘리트프로
    """
    if not name: return ''
    name = str(name)
    import re
    # 언더바 이후 모든 내용 제거 (색상, 옵션, 한정판 등)
    cleaned = re.sub(r'_.*$', '', name).strip()
    # 괄호 내용도 제거 (예: "다크", "한정판")
    cleaned = re.sub(r'\s*\([^)]*\)\s*$', '', cleaned).strip()
    # 원더폴드 W시리즈: 인승 정보도 제거
    cleaned = re.sub(r'\s+\d+인승.*$', '', cleaned).strip()
    # 카오스: 클랩 베이비시트 → 클랩하이체어로 통합
    if '[카오스]클랩' in cleaned and '베이비시트' in cleaned:
        cleaned = '[카오스]클랩하이체어'
    # 표기가 다른 동일 제품명 통일 (예: '안전벨트 커버' = '벨트커버')
    for alias, canon in ITEM_NAME_SYNONYMS.items():
        if alias in cleaned:
            cleaned = cleaned.replace(alias, canon)
    return cleaned if cleaned else name

# 서로 다르게 표기되지만 실제로는 같은 제품인 경우 통일 (제품별 상세 집계 등에서 하나로 묶이도록)
ITEM_NAME_SYNONYMS = {
    '안전벨트 커버': '벨트커버',
    '안전벨트커버': '벨트커버',
}


# ── 엑셀 리포트용 브랜드별 제품 라벨/정렬 커스텀 규칙 (수정2,4,5,6) ──
PRODUCT_LABEL_ORDER = {
    '줄즈':      ['지오3', '데이5', '허브2', '에어2'],
    '레카로':    ['토론1', '제논1', '액시언1', '벨릭스'],
    'ABC디자인': ['버디', '폴디', '태그', '루프트', '슈타트듀오'],
}

# 브랜드별 리포트 제외 제품 (수정2: 엔픽스 코어모빌홀더/허니쿨필로우 미표시)
PRODUCT_LABEL_EXCLUDE = {
    '엔픽스': ['코어모빌홀더', '허니쿨필로우'],
}

def is_product_excluded(brand, item_name):
    """해당 브랜드의 제외 목록에 포함된 제품인지 확인 (item_name 원문 기준 부분일치)"""
    item_name = item_name or ''
    for excl in PRODUCT_LABEL_EXCLUDE.get(brand, []):
        if excl in item_name:
            return True
    return False

def get_custom_product_label(brand, item_name):
    """브랜드별 특수 제품 라벨 규칙. 매칭되면 라벨 문자열, 아니면 None(기본 규칙 사용)"""
    item_name = item_name or ''
    if brand == '원더폴드':
        # 수정5: L2/L4/W2/W4/W2슈퍼맨/W4슈퍼맨/W2폭스/W4폭스
        base = 'L' if 'L시리즈' in item_name else ('W' if 'W시리즈' in item_name else None)
        if not base:
            return None
        seater = '2' if '2인승' in item_name else ('4' if '4인승' in item_name else '')
        suffix = ''
        if '슈퍼맨' in item_name: suffix = '슈퍼맨'
        elif '폭스바겐' in item_name: suffix = '폭스'
        return f"{base}{seater}{suffix}" if seater else None
    if brand == '카오스':
        # 수정6: 오크/비치/리사이클 소재 기준으로 구분
        for material in ['오크', '비치', '리사이클']:
            if material in item_name:
                return material
        # 수정3: 베이비시트는 하이체어(오크/비치/리사이클)와 다른 별도 제품 — 중복 아님, 라벨만 명확화
        if '베이비시트' in item_name:
            return '베이비시트'
        return None
    return None


def get_product_display_label(brand, norm_name):
    """제품 표시 라벨 — ABC디자인 등은 대괄호 브랜드 태그 완전 제거 (수정4)"""
    import re as _re_lbl
    return _re_lbl.sub(r'^\[[^\]]+\]', '', norm_name).strip()


def sort_product_labels(brand, labels):
    """브랜드별 지정 순서로 정렬 (수정2,4). 지정 안 된 브랜드/라벨은 알파벳 순 뒤에 배치"""
    order = PRODUCT_LABEL_ORDER.get(brand)
    if not order:
        # 원더폴드: L2,L4,W2,W4,W2슈퍼맨,W4슈퍼맨,W2폭스,W4폭스 순
        if brand == '원더폴드':
            wf_order = ['L2','L4','W2','W4','W2슈퍼맨','W4슈퍼맨','W2폭스','W4폭스']
            return sorted(labels, key=lambda x: (wf_order.index(x) if x in wf_order else 99, x))
        # 카오스: 오크,비치,리사이클 순
        if brand == '카오스':
            ks_order = ['오크','비치','리사이클']
            return sorted(labels, key=lambda x: (ks_order.index(x) if x in ks_order else 99, x))
        return sorted(labels)
    return sorted(labels, key=lambda x: (order.index(x) if x in order else 99, x))



def get_group_sort_key(group):
    """브랜드 정렬 순서"""
    try:
        return BRAND_ORDER.index(group)
    except ValueError:
        return 99
# ── 타프토이즈 제품 카탈로그 ─────────────────────
TAFTOYS_CATALOG = {
    '[타프토이즈]드라이브&디스커버트래블토이': {'price':26900,'category':'트래블토이','desc':'이동 중 아이 집중도 UP, 유모차 부착 가능'},
    '[타프토이즈]사바나 어드벤쳐 아치':       {'price':28600,'category':'아치/모빌','desc':'바닥 놀이 필수템, 감각 발달 + 인테리어 효과'},
    '[타프토이즈]라이드타임비지북':            {'price':23600,'category':'비지북','desc':'유모차·카시트 부착, 0-3세 인지발달'},
    '[타프토이즈]트로피컬 오케스트라 아치 모빌':{'price':27800,'category':'아치/모빌','desc':'뮤지컬 아치, 터미타임 필수'},
    '[타프토이즈]코알라 카 휠 토이':          {'price':30900,'category':'카시트 장난감','desc':'카시트 부착, 지루한 이동 시간 해결사'},
    '[타프토이즈]어반가든 팝업 티슈 박스':    {'price':22500,'category':'감각 장난감','desc':'무한 반복 놀이, 소근육 발달 최고'},
    '[타프토이즈]어반가든 유모차 모빌':       {'price':15600,'category':'아치/모빌','desc':'유모차 클립형, 시각 자극 + 휴대성'},
    '[타프토이즈]피크 앤 플레이 큐브':        {'price':18400,'category':'큐브','desc':'6면 다기능, 0-2세 전방위 발달'},
    '[타프토이즈]마이홈비지북':               {'price':18400,'category':'비지북','desc':'집 모양 비지북, 역할놀이 시작'},
    '[타프토이즈]어반가든 액티비티 큐브':     {'price':15300,'category':'큐브','desc':'4면 액티비티, 혼자 놀기 최적'},
    '[타프토이즈]사바나 360 액티비티짐':      {'price':89000,'category':'액티비티짐','desc':'360도 회전 아치, 신생아부터 12개월'},
    '[타프토이즈]사바나 터미타임 북':         {'price':19800,'category':'터미타임','desc':'엎드려 놀기 훈련, 목 근육 강화'},
    '[타프토이즈]어반가든 뮤지컬 버니':       {'price':28900,'category':'인형/뮤지컬','desc':'뮤지컬 봉제 인형, 수면 루틴 도움'},
    '[타프토이즈]어반가든 터미타임 스피닝북': {'price':22000,'category':'터미타임','desc':'스피닝 기능, 아이 주의 집중'},
    '[타프토이즈]사바나 디스커버리 큐브':     {'price':32900,'category':'큐브','desc':'프리미엄 큐브, 1-3세 탐색놀이'},
    '[타프토이즈]북극 액티비티 북':           {'price':21000,'category':'비지북','desc':'천 소재 액티비티 북, 감촉 자극'},
    '[타프토이즈]아이스크림 베어 워터매트':   {'price':35000,'category':'워터매트','desc':'여름 필수템, 터미타임 + 시각자극'},
    '[타프토이즈]팬더 블룸 워터매트':         {'price':35000,'category':'워터매트','desc':'실내 물놀이, 감각 자극 극대화'},
    '[타프토이즈]팝앤플레이스테이션':         {'price':45000,'category':'액티비티짐','desc':'팝업 텐트형, 실내 놀이공간 완성'},
    '[타프토이즈]파멜라 레인스틱':            {'price':16000,'category':'감각 장난감','desc':'청각 자극, 비 소리 감각놀이'},
    '[타프토이즈]코알라 액티비티 스파이럴':   {'price':14500,'category':'트래블토이','desc':'유모차/카시트 나선형, 다양한 질감'},
    '[타프토이즈]미니문 유모차 모빌':         {'price':13500,'category':'아치/모빌','desc':'초소형 모빌, 어디든 클립 부착'},
    '[타프토이즈]베어 허그 스파이럴':         {'price':14500,'category':'트래블토이','desc':'곰돌이 스파이럴, 촉감+색상 자극'},
}

@app.route("/api/script/analysis")
@login_required
def api_script_analysis():
    seller_raw = request.args.get("seller","").strip()
    year       = request.args.get("year", str(datetime.now().year))
    seller     = resolve_seller(seller_raw)
    conn       = get_db()

    sold_items=[dict(r) for r in conn.execute("""
        SELECT item_group,item_name,SUM(quantity) qty,SUM(total) total,COUNT(*) cnt,
               MIN(sale_date) first_sale,MAX(sale_date) last_sale
        FROM sales_data WHERE (real_seller=? OR real_seller=?) AND sale_date LIKE ? AND sale_date!=''
        GROUP BY item_name ORDER BY total DESC""",(seller,seller_raw,f"{year}%")).fetchall()]

    # 색상 통합 — 같은 제품 합산
    norm_items = {}
    for r in sold_items:
        brand = remap_group(r['item_group'], r['item_name'])
        norm  = normalize_item_name(r['item_name'])
        key   = (brand, norm)
        if key not in norm_items:
            norm_items[key] = dict(r); norm_items[key]['item_name'] = norm; norm_items[key]['item_group'] = brand
        else:
            norm_items[key]['qty']   += r['qty']
            norm_items[key]['total'] += r['total']
            norm_items[key]['cnt']   += r['cnt']
    sold_items = sorted(norm_items.values(), key=lambda x: -x['total'])

    brand_summary={}
    for r in sold_items:
        b=remap_group(r['item_group'],r['item_name'])
        if b not in brand_summary: brand_summary[b]={'qty':0,'total':0}
        brand_summary[b]['qty']+=r['qty']; brand_summary[b]['total']+=r['total']

    sold_taft=set(normalize_item_name(r['item_name']) for r in sold_items
                  if remap_group(r['item_group'],r['item_name'])=='타프토이즈')

    # 재고 데이터 로드 (10개 이상인 타프토이즈만 추천)
    stock_rows = conn.execute(
        "SELECT item_name, SUM(quantity) qty FROM stock_data WHERE quantity>0 GROUP BY item_name"
    ).fetchall()
    stock_map = {}
    for sr in stock_rows:
        norm_s = normalize_item_name(sr[0])
        stock_map[norm_s] = stock_map.get(norm_s, 0) + sr[1]

    # 전체 타프토이즈 인기 순위 (전체 판매 데이터 기반)
    taft_popularity = {
        normalize_item_name(r[0]): r[1]
        for r in conn.execute("""
            SELECT item_name, SUM(quantity) qty FROM sales_data
            WHERE item_name LIKE '%타프토이즈%' OR item_group='TAFTOYS'
            GROUP BY item_name ORDER BY qty DESC
        """).fetchall()
    }

    unsold_taft = []
    for k, v in TAFTOYS_CATALOG.items():
        norm_k = normalize_item_name(k)
        if norm_k in sold_taft: continue  # 이미 취급 중
        # 재고 확인 — 10개 이상인 것만
        stock_qty = stock_map.get(norm_k, 0)
        if stock_map and stock_qty < 10: continue  # 재고 있을 때만 필터링
        popularity = taft_popularity.get(norm_k, 0)
        unsold_taft.append({
            'name': norm_k, 'category': v['category'],
            'price': v['price'], 'desc': v['desc'],
            'stock': stock_qty, 'popularity': popularity,
        })

    # 인기순 정렬 (전체 판매량 기준)
    unsold_taft.sort(key=lambda x: -x['popularity'])

    daily=[dict(r) for r in conn.execute("""
        SELECT sale_date,SUM(total) total,SUM(quantity) qty,COUNT(*) cnt
        FROM sales_data WHERE (real_seller=? OR real_seller=?) AND sale_date LIKE ? AND sale_date!=''
        GROUP BY sale_date ORDER BY sale_date""",(seller,seller_raw,f"{year}%")).fetchall()]

    weekly_raw=conn.execute("""
        SELECT strftime('%Y-%W',sale_date) wk,MIN(sale_date) md,SUM(total) total,SUM(quantity) qty
        FROM sales_data WHERE (real_seller=? OR real_seller=?) AND sale_date LIKE ? AND sale_date!=''
        GROUP BY wk ORDER BY wk""",(seller,seller_raw,f"{year}%")).fetchall()

    from datetime import datetime as dt2,timedelta
    weekly=[]
    for r in weekly_raw:
        try:
            d=dt2.strptime(r[1],"%Y-%m-%d"); sun=d-timedelta(days=(d.weekday()+1)%7)
            weekly.append({'week':r[0],'week_start':sun.strftime("%Y-%m-%d"),
                           'week_end':(sun+timedelta(days=6)).strftime("%Y-%m-%d"),'total':r[2],'qty':r[3]})
        except: pass

    total_all=conn.execute(f"SELECT SUM(total) FROM sales_data WHERE sale_date LIKE '{year}%'").fetchone()[0] or 1
    seller_total=sum(r['total'] for r in sold_items)
    conn.close()

    return jsonify({
        'seller':seller,'year':year,'total':seller_total,
        'total_pct':round(seller_total/total_all*100,1),
        'brand_summary':[{'brand':k,'qty':v['qty'],'total':v['total'],
                          'pct':round(v['total']/seller_total*100,1) if seller_total else 0}
                         for k,v in sorted(brand_summary.items(),key=lambda x:-x[1]['total'])],
        'sold_items':sold_items,'top5':sold_items[:5],
        'unsold_taft':unsold_taft,'daily':daily,'weekly':weekly,
    })

@app.route("/api/script/generate", methods=["POST"])
@login_required
def api_script_generate():
    """데이터 기반 영업 스크립트 — 매장 패턴별 분기 + 매번 다른 각도"""
    import random, hashlib
    from datetime import datetime as dt2

    data        = request.json or {}
    seller      = data.get('seller', '')
    analysis    = data.get('analysis', {})
    gen_count   = data.get('gen_count', 0)

    year        = analysis.get('year', str(dt2.now().year))
    total       = analysis.get('total', 0)
    total_pct   = analysis.get('total_pct', 0.0)
    brands      = analysis.get('brand_summary', [])
    top5        = analysis.get('top5', [])
    sold_items  = analysis.get('sold_items', [])
    unsold_taft = analysis.get('unsold_taft', [])
    weekly      = analysis.get('weekly', [])

    # 시드: 매번 다른 결과
    seed_str = f"{seller}{gen_count}{dt2.now().strftime('%H%M%S')}"
    rng = random.Random(int(hashlib.md5(seed_str.encode()).hexdigest()[:8], 16))
    def w(n): return f"{n:,}"
    def pick(lst): return rng.choice(lst)

    # ── 데이터 분석 ────────────────────────────────
    top_brand   = brands[0]['brand'] if brands else ''
    top_pct     = brands[0]['pct']   if brands else 0
    top2_brand  = brands[1]['brand'] if len(brands) > 1 else ''
    top2_pct    = brands[1]['pct']   if len(brands) > 1 else 0
    top_item    = normalize_item_name(top5[0].get('item_name','')) if top5 else ''
    top_item_qty= top5[0].get('qty',0) if top5 else 0
    top_item_tot= top5[0].get('total',0) if top5 else 0

    all_brands  = set(b['brand'] for b in brands)
    missing_brs = [b for b in BRAND_ORDER if b not in all_brands and b != '타프토이즈']
    weak_brs    = [b for b in brands if b['pct'] < 5 and b['brand'] != '타프토이즈']

    taft_sold   = [r for r in sold_items if remap_group(r.get('item_group',''), r.get('item_name',''))=='타프토이즈']
    taft_total  = sum(r.get('total',0) for r in taft_sold)
    taft_cnt    = len(set(normalize_item_name(r.get('item_name','')) for r in taft_sold))
    taft_pct    = round(taft_total/total*100,1) if total else 0

    week_avg   = int(sum(wk.get('total',0) for wk in weekly)/len(weekly)) if weekly else 0
    week_trend = ''
    if len(weekly) >= 3:
        recent = [wk.get('total',0) for wk in weekly[-3:]]
        if recent[-1] > recent[0]*1.15:   week_trend = '강한상승'
        elif recent[-1] > recent[0]*1.05: week_trend = '상승'
        elif recent[-1] < recent[0]*0.85: week_trend = '하락'
        elif recent[-1] < recent[0]*0.95: week_trend = '약한하락'
        else: week_trend = '안정'

    CAT_PRI = {'아치/모빌':1,'액티비티짐':2,'트래블토이':3,'비지북':4,'큐브':5,'워터매트':6,'터미타임':7}
    rec_taft = sorted(unsold_taft, key=lambda x: CAT_PRI.get(x.get('category',''),9))

    month_now = dt2.now().month
    season_map = [(range_k, v) for range_k, v in [((3,4,5),'봄'),((6,7,8),'여름'),((9,10,11),'가을'),((12,1,2),'겨울')]]
    season = next((v for k,v in season_map if month_now in k), '봄')

    # 매장 등급 / 패턴
    if total_pct >= 10:    store_tier = 'VIP'
    elif total_pct >= 5:   store_tier = 'A'
    elif total_pct >= 2:   store_tier = 'B'
    else:                  store_tier = 'C'

    if top_pct >= 70:          store_pattern = 'mono'
    elif top_pct >= 45:        store_pattern = 'dominant'
    elif len(brands) >= 4 and top_pct < 40: store_pattern = 'balanced'
    elif len(brands) <= 2:     store_pattern = 'narrow'
    else:                      store_pattern = 'duo'

    taft_pattern = 'none' if taft_pct==0 else ('low' if taft_pct<5 else ('mid' if taft_pct<15 else 'high'))

    def rank_expr(tier, pct):
        if tier=='VIP': return f"상위 {pct}% 핵심 거래처"
        if tier=='A':   return f"상위권 거래처 (전체 대비 {pct}%)"
        if tier=='B':   return f"중요 거래처 (전체의 {pct}%)"
        return f"성장 가능성 높은 거래처 ({pct}%)"

    # ── 섹션 1: 오프닝 ────────────────────────────
    opening_pool = [
        f'''영업사원: "사장님, 안녕하세요! 오늘 오기 전에 {seller} 데이터 뽑아봤는데 숫자가 좋아서 오는 길에 기분이 좋았어요.\n잠깐 같이 보실 수 있으세요?"\n\n(태블릿/자료 꺼내며)\n\n영업사원: "저희 전체 거래처 중에서 {rank_expr(store_tier, total_pct)}이에요. {top_brand} 비중이 {top_pct}%로 탄탄하게 잡혀 있어요."''',
        f'''영업사원: "사장님, 들어오면서 {top_item} 진열이 눈에 잘 띄더라고요. 역시 매장 동선을 잘 잡고 계신 것 같아요."\n\n사장님: (반응)\n\n영업사원: "실제로 {top_item}이 {w(top_item_qty)}개 나갔거든요. 저희 거래처 중에서도 상위권이에요. {year}년 데이터 정리해서 가져왔는데, 같이 보실까요?"''',
        f'''영업사원: "사장님! 요즘 {top_brand} 어떠세요? 저희 다른 매장들이 {top_brand} 문의가 {pick(['많이 늘었다','꾸준하다','올해 특히 좋다'])}고 하더라고요."\n\n사장님: (반응)\n\n영업사원: "{seller}도 비슷한 흐름이에요. {year}년 데이터 분석해서 가져왔어요. 꼭 공유드리고 싶었습니다."''',
        f'''영업사원: "사장님, {{"봄":"신학기 시즌이라","여름":"여름이라","가을":"가을 나들이 시즌이라","겨울":"연말이라"}}[season] 매장 분위기 어떠세요?"\n\n사장님: (반응)\n\n영업사원: "맞아요. 저도 이 시즌에 딱 맞는 제안 드리려고 왔어요. {year}년 데이터 기반으로 준비했거든요."''',
    ]
    s1 = pick(opening_pool)

    # ── 섹션 2: 실적 공유 ────────────────────────
    brand_lines = '\n'.join(f"  · {b['brand']}: {w(b['total'])}원 ({b['pct']}%)" for b in brands[:5])
    trend_map = {'강한상승':'최근 3주 추이가 강하게 올라가고 있어요! 이 흐름 놓치면 안 됩니다.',
                 '상승':'최근 추이도 상승 중이라 지금이 발주 타이밍이에요.',
                 '안정':'판매가 꾸준히 안정적으로 유지되고 있어요. 탄탄한 베이스가 있는 거예요.',
                 '약한하락':'최근 3주가 살짝 내려갔는데, 진열 변화로 충분히 잡을 수 있어요.',
                 '하락':'최근 흐름이 빠졌는데, 오늘 원인 같이 찾아봐요. 해결책이 있어요.','':''}
    trend_comment = trend_map.get(week_trend,'')

    pattern_comments = {
        'mono': f"{top_brand} 하나에 {top_pct}% 집중하고 계신데, 이걸로 {w(total)}원을 만드신 게 대단해요. 근데 한 브랜드 의존도가 높으면 리스크가 있어요. 오늘 그 다음 전략 얘기해봐요.",
        'dominant': f"{top_brand}({top_pct}%)가 압도적이고, {top2_brand}({top2_pct}%)가 받쳐주는 구조예요. {top2_brand} 비중을 더 키우면 전체 매출이 쑥 올라가요.",
        'balanced': "브랜드 구성이 다양하게 잡혀 있어요. 각 브랜드가 역할 분담하는 구조인데, 조금만 최적화하면 같은 방문객 수로 매출을 더 올릴 수 있어요.",
        'narrow': f"지금 {len(brands)}개 브랜드 취급하고 계신데, 1-2개 추가하면 고객 이탈을 줄일 수 있어요.",
        'duo': f"{top_brand}와 {top2_brand}의 2강 구도예요. 이 구조 자체는 좋은데, 세 번째 기둥이 생기면 더 안정적이에요.",
    }
    real_talk = pattern_comments.get(store_pattern, '')

    motivation = pick([
        "분명히 고객들이 사장님 매장을 신뢰한다는 거예요. 추천을 잘 해주시니까요.",
        "제품을 그냥 파는 게 아니라 제대로 설명해서 파신다는 게 느껴져요.",
        "이 매출은 그냥 나오는 게 아니에요. 사장님이 만들어 낸 거예요.",
    ])
    pushback = pick([
        "다른 매장들이랑 비교하면 여기가 훨씬 잘하고 있어요. 체감이 안 될 뿐이에요.",
        "힘들다고 느끼실 때가 도약 직전인 경우가 많아요. 오늘 같이 방법 찾아봐요.",
        "그래도 이 숫자는 시장 평균보다 위에 있어요. 기반이 탄탄하다는 뜻이에요.",
    ])

    s2 = f'''영업사원: "사장님, {year}년 {seller} 전체 데이터예요.\n\n총 {w(total)}원 — {rank_expr(store_tier, total_pct)}입니다.\n{"주간 평균 " + w(week_avg) + "원으로 " if week_avg else ""}꾸준히 판매되고 있고요.\n\n브랜드별로 보면:\n{brand_lines}\n\n{real_talk}\n{"  ※ " + trend_comment if trend_comment else ""}\n\n{motivation}\n\n💡 힘들다 하시면:\n→ "{pushback}"'''

    # ── 섹션 3: 베스트 제품 ───────────────────────
    brand_insights = {
        '레카로': {'reason':'카시트는 안전 민감 제품 → 전문점 신뢰도 핵심. 설명 잘 해주시니까 팔림', 'upsell':'카시트 구매자에게 타프토이즈 카시트 장난감 추가 제안', 'risk':'재고 소진 시 이탈 위험 높음 — 안전재고 3개 권장'},
        '줄즈': {'reason':'SNS 바이럴 강함 + 색상 다양성 → 엄마 커뮤니티 추천 1위', 'upsell':'에어2 구매자에게 데이5 신색상 미리 예약 유도', 'risk':'시즌별 신색상 → 구색 부족 시 기회 손실'},
        '원더폴드': {'reason':'웨건 카테고리 독점적 포지션 → 비교 구매 없이 결정', 'upsell':'웨건 구매자에게 타프토이즈 트래블토이 번들 제안', 'risk':'전시 필수 — 실물 못 보면 구매 주저'},
        '엔픽스': {'reason':'국내 브랜드 신뢰 + 합리적 가격 → 재구매율 높음', 'upsell':'보행기 구매자에게 비바체(하이체어) 또는 쏘서 연계', 'risk':'시즌 수요 집중 — 봄여름 전 선발주 중요'},
        '카오스': {'reason':'하이체어 프리미엄 포지션 + 디자인 감성 → 인테리어 중시 부모층 강함', 'upsell':'하이체어 구매 후 이유식 용품 연계', 'risk':'높은 단가 → 충분한 설명과 체험 필수'},
        'ABC디자인': {'reason':'유럽 감성 디자인 → 20-30대 부모층 강함', 'upsell':'유모차+카시트 패밀리 세트 구성 제안', 'risk':'인지도 낮음 → 설명력이 판매 좌우'},
        '타프토이즈': {'reason':'완구 시장 최고 성장 브랜드 + 선물 수요 높음', 'upsell':'아치→모빌→비지북→큐브 시리즈 업셀', 'risk':'전시 위치가 판매 좌우 — 눈에 잘 띄는 곳 배치'},
    }

    best_blocks = []
    for i, r in enumerate(top5[:3]):
        nm    = normalize_item_name(r.get('item_name',''))
        qty   = r.get('qty', 0)
        tot   = r.get('total', 0)
        brand = remap_group(r.get('item_group',''), r.get('item_name',''))
        ins   = brand_insights.get(brand, {'reason':'검증된 베스트셀러','upsell':'','risk':''})
        if qty >= 20:   qty_comment = f"{w(qty)}개는 전국 상위권 판매량이에요."
        elif qty >= 10: qty_comment = f"{w(qty)}개, 이 브랜드 기준 잘 나가는 편이에요."
        else:           qty_comment = f"{w(qty)}개인데, 여기서 더 올릴 여지가 충분해요."
        block = f"  {i+1}위. {nm} — {w(qty)}개 / {w(tot)}원\n  {qty_comment}\n  잘 팔리는 이유: {ins['reason']}\n  연계 제안: {ins['upsell']}\n  주의: {ins['risk']}\n"
        best_blocks.append(block)

    stock_q = pick([
        f'"{top_item} 재고 지금 몇 개 남아계세요? 이 제품은 품절 나면 고객이 바로 온라인으로 가거든요."',
        f'"{top_item} 다음 발주 언제 생각하고 계세요? 제가 미리 물량 잡아드릴게요."',
        f'"{top_item} 재고 체크해보실 수 있어요? 이번 달 소진 속도 보고 발주량 같이 정해드릴게요."',
    ])
    pushback2 = pick([
        "혹시 최근에 진열 위치가 바뀌셨어요? 위치가 판매량에 정말 크게 영향 주거든요.",
        "고객 문의는 있는데 구매로 안 이어지나요? 어떤 제품과 비교하시는지 여쭤봐도 될까요?",
        "그럴 때일수록 재고 줄이고 다른 제품 비중 늘리는 게 맞을 수 있어요. 같이 봐요.",
    ])
    s3 = f'''영업사원: "이 매장 베스트 TOP3 분석해봤어요.\n\n{chr(10).join(best_blocks)}\n{stock_q}\n\n💡 \"요즘 그 제품 잘 안 나가요\" 하시면:\n→ "{pushback2}"'''

    # ── 섹션 4: 타프토이즈 ───────────────────────
    if taft_pattern == 'none':
        taft_approaches = [
            f'''영업사원: "사장님, 타프토이즈 아세요? 유아 완구 브랜드인데 베이비페어에서 카시트보다 줄 서는 브랜드가 됐어요.\n\n이 매장에 없는 이유가 있을 것 같아서요. 혹시 완구는 취급 안 하시는 정책인가요?\n\n사실 완구가 매장 객단가 올리는 데 효과적이에요. 카시트 하나 사러 온 고객이 {w(rec_taft[0].get("price",25000) if rec_taft else 25000)}원짜리 완구 하나 더 집어가거든요.\n\n💡 \"마진이 낮지 않나요?\" 하시면:\n→ \"오히려 반대예요. 카시트보다 완구 마진이 높아요. 재방문 효과도 있어요.\""''',
            f'''영업사원: "사장님, 솔직하게 여쭤볼게요. 지금 고객 한 분당 평균 구매 금액이 얼마인 것 같으세요?"\n\n사장님: (반응)\n\n영업사원: "저희 데이터로 {seller} 평균 객단가가 {w(int(total/len(sold_items)) if sold_items else 0)}원 정도예요. 근데 타프토이즈 취급 매장들은 평균 25,000원씩 더 나와요.\n카시트 사면서 완구 하나 더 집어가는 거거든요. 그 역할 할 제품이 지금 이 매장엔 없어요."''',
        ]
        s4 = pick(taft_approaches)
        if rec_taft:
            r0 = rec_taft[0]; nm0 = r0.get("name","").replace("[타프토이즈]","").strip()
            s4 += f'\n\n제가 이 매장에 맞는 제품 골라봤어요:\n  ◆ {nm0} ({r0.get("category","")}) — {w(r0.get("price",0))}원\n    "{r0.get("desc","")}"\n    처음엔 3종 소량으로 시작해보세요. 한 달 후에 반응 보고 확대해드릴게요.'

    elif taft_pattern == 'low':
        taft_names = [normalize_item_name(r.get('item_name','')) for r in taft_sold[:2]]
        untracked = [u for u in rec_taft if normalize_item_name(u.get('name','')) not in taft_names][:2]
        ut_txt = ""
        if untracked:
            u = untracked[0]
            ut_txt = f'\n  ◆ {u.get("name","").replace("[타프토이즈]","").strip()} ({u.get("category","")}) — {w(u.get("price",0))}원\n    "{u.get("desc","")}"'
        s4 = f'''영업사원: "타프토이즈 {taft_cnt}종에서 {w(taft_total)}원 나왔어요. 비중이 {taft_pct}%인데, 이걸 10%로만 올려도 전체 매출이 달라져요.\n\n지금 취급 중인 제품 고객들에게 시리즈 연결이 잘 안 되고 있을 가능성이 높아요.\n아치 산 고객한테 3주 후 \"아이가 자라면 이 제품이 딱이에요\" 연락하면 재방문이 돼요.\n\n이번에 추가 추천 제품:{ut_txt}\n\n💡 \"관리하기 어려워요\" 하시면:\n→ \"이 브랜드는 팔고 나면 고객이 알아서 찾아와요. 설명이 필요 없는 브랜드예요.\""''' 

    elif taft_pattern == 'mid':
        s4 = f'''영업사원: "타프토이즈가 {taft_pct}%까지 올라왔는데, 여기가 중간 고비예요. 이 브랜드가 20% 이상 되면 매장 이미지 자체가 바뀌거든요.\n\n{pick(["트래블토이는 카시트/유모차 옆에 두면 번들 구매가 자연스럽게 일어나요.","액티비티짐 하나만 놔도 인스타 감성 사진이 나와서 매장이 SNS에 올라가요.","비지북 시리즈는 선물용 수요가 강해서 돌잔치 코너 옆에 두면 효과적이에요."])}\n\n이번에 2종 추가해보시고, 한 달 후에 반응 체크해드릴게요."'''

    else:
        top_taft_item = normalize_item_name(taft_sold[0].get('item_name','')) if taft_sold else ''
        s4 = f'''영업사원: "타프토이즈 {taft_pct}%면 저희 거래처 중 최상위권이에요. {top_taft_item}을 중심으로 정말 잘 운영하고 계세요.\n\n이제 다음 레벨 얘기를 해도 될 것 같아요. 신상 독점 전시를 해보시는 건 어때요?\n전시한 매장들은 한 달 만에 타프 매출이 평균 {pick(["40%","35%","28%"])} 올랐어요."'''

    # ── 섹션 5: 구조 개선 ────────────────────────
    if missing_brs:
        miss1 = missing_brs[0]
        miss_advice = {'원더폴드':'웨건은 유모차와 겹치지 않아요. 오히려 유모차 사고 웨건도 사는 가정이 많아요.','ABC디자인':'ABC는 유럽 감성이라 줄즈와 다른 고객층이에요. 경쟁이 아니라 보완이에요.','카오스':'하이체어는 이유식 시작 6개월 필수품이에요. 카시트 구매 후 타이밍 맞게 제안하면 돼요.','엔픽스':'보행기/쏘서는 6-12개월 집중 수요예요. 카시트 구매 3-4개월 후 제안하면 재방문이 돼요.'}.get(miss1, f'{miss1}은 이 매장 고객층에 맞는 브랜드예요.')
        s5 = f'''영업사원: "솔직히 아쉬운 게 있어요. {", ".join(missing_brs[:2])} 쪽이 빠져있거든요.\n\n{miss_advice}\n\n지금 오는 고객들이 {miss1} 때문에 다른 매장 가는 경우가 있을 수 있어요.\n처음에 전시용 1개만 두고 반응 보세요.\n\n💡 \"그 브랜드 잘 모르는데요\" 하시면:\n→ \"제가 직접 설명 드리고, 첫 고객 상담도 같이 해드릴 수 있어요.\""''' 

    elif weak_brs:
        wb1 = weak_brs[0]; wb_name = wb1['brand']; wb_pct = wb1['pct']
        advice = pick([f'{wb_name}이 {wb_pct}%인데, 진열 위치만 바꿔도 달라져요.',f'{wb_name}은 {top_brand} 구매 고객에게 추가 제안하는 방식이 더 효과적이에요.',f'{wb_name} 단독보다 세트 구성으로 팔면 부담이 줄어요.'])
        s5 = f'''영업사원: "브랜드 구성은 좋은데, {wb_name} 비중이 {wb_pct}%로 낮아요.\n\n{advice}\n\n{pick(["제가 다음 방문 때 진열 레이아웃 같이 봐드릴게요.","이 브랜드 잘 파는 다른 매장 사례 공유해드릴게요.","한 달에 2배 올린 매장도 있어요. 비결 알려드릴게요."])}"''' 

    else:
        deep = pick([f'{top_brand}에서 {top_item} 잘 파시는데, 같은 브랜드 2-3종 더 깊이 파는 라인업 확장 전략이 있어요. 7종 이상 취급하면 전문 매장 이미지가 생겨요.','브랜드 구성은 완성 단계예요. 이제 각 브랜드에서 프리미엄 라인 하나씩 추가하면 객단가가 올라가요.','이 정도면 다음 스텝은 고객 관계 관리 시스템화예요. 매출이 한 단계 더 올라갈 수 있어요.'])
        s5 = f'''영업사원: "브랜드 구성은 정말 잘 잡혀 있어요. 진심으로 칭찬이에요.\n\n{deep}"''' 

    # ── 섹션 6: 시즌 전략 ────────────────────────
    season_data = {
        '봄':  {'items':['줄즈 에어2 봄 신색상 (3-4월 출시)','타프토이즈 어반가든 아치 (야외 테마)','엔픽스 보행기 (신학기 선물)'],'insight':'3-5월은 출생아 수 피크 + 어린이날 선물 수요 집중. 이 시기 발주가 1년 매출을 좌우해요.','action':'어린이날 전 선물 포장 세트 구성하면 객단가가 올라가요.'},
        '여름':{'items':['타프토이즈 워터매트 (6-8월 한정)','타프토이즈 팝앤플레이스테이션 (실내 놀이)','레카로 카시트 (여름 휴가 이동 수요)'],'insight':'워터매트는 7월까지가 발주 골든타임. 8월엔 재고 소진 빠르고 보충 어려워요.','action':'에어컨 켠 여름에 실내 액티비티짐이 의외로 잘 나가요.'},
        '가을':{'items':['레카로 카시트 (추석 선물 수요)','원더폴드 웨건 (가을 나들이)','타프토이즈 비지북 (독서의 계절)'],'insight':'추석 전후 2주가 선물 수요 피크. 재고 부족은 기회 손실이 커요.','action':'선물 포장 서비스 앞에 내세우면 입소문이 나요.'},
        '겨울':{'items':['타프토이즈 실내놀이 세트 (겨울 실내)','줄즈 크리스마스 에디션','엔픽스 점퍼루 (실내 활동)'],'insight':'12월 크리스마스 + 1월 설 선물로 더블 피크. 11월 말까지 발주 완료가 핵심이에요.','action':'크리스마스 패키지 구성이 있으면 인스타 바이럴이 잘 돼요.'},
    }
    sd = season_data.get(season, season_data['봄'])
    wait_pushback = pick(['사장님, 지켜보다가 타이밍 놓치면 다음 시즌까지 기다려야 해요.','주변 매장들이 지금 발주 넣고 있어요. 같이 움직이시는 게 유리해요.','소량으로라도 먼저 들여놓고 반응 보세요. 안 팔리면 제가 어떻게든 해결해드릴게요.'])
    s6 = f'''영업사원: "지금 {season}이잖아요. {sd["insight"]}\n\n이 시기 집중 제품:\n{chr(10).join(f"  · {p}" for p in sd["items"])}\n\n{sd["action"]}\n\n지금 발주 넣으시면 이번 주 안으로 납품 가능해요.\n시즌 물량은 한정이라 이번에 같이 넣어두시죠."\n\n💡 \"일단 지켜볼게요\" 하시면:\n→ "{wait_pushback}"'''

    # ── 섹션 7: 클로징 ───────────────────────────
    checklist = []
    if top5: checklist.append(f"{normalize_item_name(top5[0].get('item_name',''))} 재고 확보")
    if taft_pattern in ('none','low'): checklist.append("타프토이즈 3종 소량 시작")
    elif taft_pattern == 'mid': checklist.append("타프토이즈 2종 추가")
    if missing_brs: checklist.append(f"{missing_brs[0]} 전시용 1종 시작")
    checklist.append(f"{season} 시즌 집중 제품 발주")

    closing_variants = [
        f'''영업사원: "오늘 이야기 나눈 거 정리할게요:\n\n{chr(10).join(f"  ✓ {item}" for item in checklist)}\n\n다 한꺼번에 하시기 부담스러우시면, 오늘은 {checklist[0]}만 먼저 해도 돼요.\n어느 쪽부터 시작하실래요?"''',
        f'''영업사원: "오늘 제안드린 것들 다 하시면 {w(int(total*0.15))}~{w(int(total*0.25))}원 추가 매출이 가능해요.\n\n한 번에 다 하실 필요 없고요, 오늘 {checklist[0]}부터 시작해볼까요?\n발주서 바로 뽑아드릴게요."''',
        f'''영업사원: "사장님, 6개월 후 이 매장 그림을 그려봤어요. {top_brand}는 지금보다 {pick(["20%","15%","25%"])} 더 올리고, 타프토이즈가 10%를 차지하면 연간 {w(int(total*1.3))}원이 충분히 가능해요.\n\n그 첫 걸음을 오늘 같이 내딛어볼까요? 발주 구성 최적화해서 바로 올려드릴게요."''',
    ]

    next_visit = pick([
        f'3주 후에 오늘 발주한 제품들 반응 들으러 올게요. 사장님 목소리 기다려요.',
        f'다음 달 초에 다시 방문드릴게요. 그때 신규 제품 판매 현황 같이 봐요.',
        f'2주 후에 들를게요. 그때까지 신규 제품 첫 반응 꼭 알려주세요.',
    ])
    s7 = pick(closing_variants) + f'''\n\n────────────────────────\n다음 방문 약속:\n"{next_visit}"'''

    # ── 최종 조합 ─────────────────────────────────
    def section(title, content):
        return f"{'━'*52}\n【{title}】\n{'━'*52}\n{content}\n"

    now_str = dt2.now().strftime('%Y.%m.%d %H:%M')
    script = f"""{'='*57}
  매장 영업 방문 스크립트 — {seller}
  분석: {year}년 / 생성: {now_str} / 유형: [{store_tier}/{store_pattern}/타프{taft_pattern}]
{'='*57}

{section('1. 오프닝 — 첫 60초가 전체를 결정한다', s1)}
{section('2. 실적 공유 — 숫자로 신뢰를 만든다', s2)}
{section('3. 베스트 제품 심층 분석 — 왜 팔리는가', s3)}
{section('4. 타프토이즈 전략 — 성장 레버 잡기', s4)}
{section('5. 구조 개선 — 빈틈을 기회로', s5)}
{section('6. 시즌 전략 — 지금이 골든타임', s6)}
{section('7. 클로징 — 오늘 결정을 이끌어낸다', s7)}

{'─'*57}
  ※ {seller} / {year}년 실판매 데이터 기반 자동 생성
  ※ 재생성 시마다 다른 각도의 스크립트가 나옵니다
{'─'*57}"""

    return jsonify({'text': script, 'ok': True, 'seller': seller})

@app.route("/api/script/report", methods=["POST"])
@login_required
def api_script_report():
    """매장 분석 리포트 생성"""
    import random, hashlib
    from datetime import datetime as dt2

    data     = request.json or {}
    seller   = data.get('seller', '')
    analysis = data.get('analysis', {})

    year        = analysis.get('year', str(dt2.now().year))
    total       = analysis.get('total', 0)
    total_pct   = analysis.get('total_pct', 0.0)
    brands      = analysis.get('brand_summary', [])
    top5        = analysis.get('top5', [])
    sold_items  = analysis.get('sold_items', [])
    unsold_taft = analysis.get('unsold_taft', [])
    weekly      = analysis.get('weekly', [])

    now    = dt2.now()
    rng    = random.Random(int(hashlib.md5(f"{seller}{now.strftime('%H%M')}".encode()).hexdigest()[:8],16))
    def pick(lst): return rng.choice(lst)
    def w(n): return f"{int(n):,}" if n else '0'

    # ── 기본 지표 ─────────────────────────────────────
    total_qty   = sum(r.get('qty',0) for r in sold_items)
    total_cnt   = sum(r.get('cnt',0) for r in sold_items)
    item_cnt    = len(sold_items)
    brand_cnt   = len(brands)
    avg_per_tx  = int(total/total_cnt) if total_cnt else 0

    # 타프토이즈
    taft_items  = [r for r in sold_items if remap_group(r.get('item_group',''),r.get('item_name',''))=='타프토이즈']
    taft_total  = sum(r.get('total',0) for r in taft_items)
    taft_cnt_k  = len(set(normalize_item_name(r.get('item_name','')) for r in taft_items))
    taft_pct    = round(taft_total/total*100,1) if total else 0

    # 주별 분석
    week_avg    = int(sum(wk.get('total',0) for wk in weekly)/len(weekly)) if weekly else 0
    week_max    = max(weekly, key=lambda x:x.get('total',0)) if weekly else {}
    week_min    = min(weekly, key=lambda x:x.get('total',0)) if weekly else {}
    week_range  = week_max.get('total',0)-week_min.get('total',0)

    trend_label = ''; trend_detail = ''; growth_rate = 0
    if len(weekly) >= 3:
        recent = [wk.get('total',0) for wk in weekly[-4:]]
        growth_rate = (recent[-1]-recent[0])/recent[0]*100 if recent[0] else 0
        if   growth_rate > 20:  trend_label='강한 상승세'; trend_detail=f"최근 {len(recent)}주 {growth_rate:.1f}% 증가"
        elif growth_rate > 8:   trend_label='상승세';       trend_detail=f"최근 {len(recent)}주 {growth_rate:.1f}% 증가"
        elif growth_rate > 2:   trend_label='완만한 상승';  trend_detail=f"최근 {len(recent)}주 {growth_rate:.1f}% 증가"
        elif growth_rate < -20: trend_label='급격한 하락';  trend_detail=f"최근 {len(recent)}주 {abs(growth_rate):.1f}% 감소"
        elif growth_rate < -8:  trend_label='하락세';       trend_detail=f"최근 {len(recent)}주 {abs(growth_rate):.1f}% 감소"
        elif growth_rate < -2:  trend_label='완만한 하락';  trend_detail=f"최근 {len(recent)}주 {abs(growth_rate):.1f}% 감소"
        else:                   trend_label='안정';         trend_detail=f"최근 {len(recent)}주 ±2% 내외 유지"

    # ── 등급 산정 (매출 기준 — DB에서 전체 매장 분포 조회) ──
    try:
        conn_g = get_db()
        all_totals = sorted([r[0] for r in conn_g.execute(
            "SELECT SUM(total) FROM sales_data WHERE real_seller!='' GROUP BY real_seller").fetchall()
        ], reverse=True)
        conn_g.close()
        n = len(all_totals)
        thresh_a = all_totals[max(0,int(n*0.10)-1)] if n >= 10 else 0
        thresh_b = all_totals[max(0,int(n*0.30)-1)] if n >= 4  else 0
        thresh_c = all_totals[max(0,int(n*0.70)-1)] if n >= 2  else 0
        if total >= thresh_a:   grade='A'; grade_basis='전체 거래처 상위 10% 이내'
        elif total >= thresh_b: grade='B'; grade_basis='전체 거래처 상위 30% 이내'
        elif total >= thresh_c: grade='C'; grade_basis='전체 거래처 상위 70% 이내'
        else:                   grade='D'; grade_basis='전체 거래처 하위 30%'
    except:
        if   total_pct >= 10: grade='A'; grade_basis='전체 비중 10% 이상'
        elif total_pct >= 5:  grade='B'; grade_basis='전체 비중 5~10%'
        elif total_pct >= 2:  grade='C'; grade_basis='전체 비중 2~5%'
        else:                  grade='D'; grade_basis='전체 비중 2% 미만'

    # 브랜드 패턴
    top_brand = brands[0]['brand'] if brands else '-'
    top_pct_v = brands[0]['pct']   if brands else 0
    top2_brand= brands[1]['brand'] if len(brands)>1 else ''
    top2_pct_v= brands[1]['pct']   if len(brands)>1 else 0
    all_brand_set = set(b['brand'] for b in brands)
    missing_brs   = [b for b in BRAND_ORDER if b not in all_brand_set and b!='타프토이즈']
    weak_brs      = [b for b in brands if b['pct']<5 and b['brand']!='타프토이즈']

    if top_pct_v >= 70:          concentration='단일 브랜드 집중형'
    elif top_pct_v >= 45:        concentration='1강 중심형'
    elif brand_cnt >= 4 and top_pct_v < 40: concentration='다브랜드 균형형'
    elif brand_cnt <= 2:         concentration='소수 브랜드형'
    else:                         concentration='2강 구도형'

    # ── 총괄 현황 — 수백 가지 경우의 수 ──────────────
    # A등급별 코멘트 풀
    grade_comments = {
        'A': [
            f"저희 전체 거래처 {len([1])}개 중 상위 10%에 해당하는 핵심 거래처입니다. {top_brand}를 중심으로 안정적인 매출 구조를 갖추고 있으며, 지속적인 관리가 중요합니다.",
            f"매출 규모와 브랜드 구성 면에서 우수한 성과를 내고 있는 거래처입니다. {top_brand} 판매 역량이 특히 두드러지며, 추가 브랜드 확대 시 더 큰 성과가 기대됩니다.",
            f"연간 {w(total)}원의 매출을 기록한 상위권 거래처로, 사장님의 적극적인 영업 활동이 실적에 반영된 결과로 판단됩니다.",
        ],
        'B': [
            f"전체 거래처 중 상위 30% 이내에 위치한 성장형 거래처입니다. 현재의 판매 흐름이 지속된다면 A등급 진입도 충분히 가능합니다.",
            f"{w(total)}원 매출로 중상위권을 유지하고 있습니다. {top_brand} 비중({top_pct_v}%)이 높아 해당 브랜드 재고 관리가 실적에 직접 영향을 미칩니다.",
            f"안정적인 판매 기반을 갖추고 있으나, 취급 브랜드 다양화를 통해 매출 성장의 여지가 있습니다.",
        ],
        'C': [
            f"중간 수준의 매출을 유지하고 있으며, 집중 관리를 통한 성장이 기대되는 거래처입니다. 방문 빈도를 높이고 제품 구성 개선이 우선 과제입니다.",
            f"현재 매출 수준에서 브랜드 구성을 보완하고 핵심 제품의 재고 관리를 강화한다면 단기간 내 성과 개선이 가능합니다.",
            f"{top_brand} 중심의 판매 구조를 갖추고 있으나, 추가 브랜드 도입과 타프토이즈 확대를 통해 객단가 향상이 필요합니다.",
        ],
        'D': [
            f"매출 성장이 필요한 거래처로, 기본적인 제품 구성 점검과 함께 사장님과의 밀착 소통이 요구됩니다. 방문 주기를 단축하고 원인 분석이 선행되어야 합니다.",
            f"현재 매출이 목표 대비 낮은 수준입니다. 취급 제품 라인업 검토, 진열 방식 개선, 사장님 교육을 통한 판매 역량 강화가 필요합니다.",
            f"거래처 유지를 위한 집중 지원이 필요한 시점입니다. 방문 시 애로사항을 파악하고 단기 실행 가능한 개선 방안을 함께 마련해야 합니다.",
        ],
    }

    # 추이별 코멘트
    trend_comments = {
        '강한 상승세': [
            f"최근 판매 추이가 가파르게 상승하고 있어 매우 고무적입니다. 이 흐름을 유지하기 위한 재고 선제 확보가 중요합니다.",
            f"주간 매출이 {growth_rate:.0f}% 이상 증가하는 강한 성장세를 보이고 있습니다. 현 상황을 적극 활용해야 합니다.",
        ],
        '상승세': [
            f"꾸준한 상승 흐름이 확인됩니다. 성장 모멘텀을 유지하면서 취약 브랜드 보완을 병행하는 것이 효과적입니다.",
            f"안정적인 성장세를 보이고 있으며, 방문 시 성장 요인을 파악하여 타 거래처에도 적용할 수 있는 사례 발굴이 필요합니다.",
        ],
        '완만한 상승': [
            f"소폭의 성장이 지속되고 있습니다. 계절 수요와 신제품 도입을 통해 성장 속도를 높일 수 있을 것으로 판단됩니다.",
        ],
        '안정': [
            f"판매가 안정적으로 유지되고 있습니다. 현 수준의 유지와 함께 새로운 성장 동력 발굴이 필요합니다.",
            f"고른 판매 흐름이 지속되고 있으나, 안정세가 장기화되면 성장 둔화로 이어질 수 있어 신제품 도입을 검토할 시점입니다.",
        ],
        '완만한 하락': [
            f"소폭의 매출 감소가 감지됩니다. 진열 위치 점검, 재고 상황 확인, 경쟁 매장 동향 파악이 필요합니다.",
            f"완만한 하락 추세로, 현 시점에서 원인을 파악하고 조기 대응하는 것이 중요합니다.",
        ],
        '하락세': [
            f"판매 하락이 지속되고 있어 즉각적인 원인 분석과 대응이 필요합니다. 방문 빈도를 높이고 사장님과 심층 면담을 권고합니다.",
        ],
        '급격한 하락': [
            f"단기간 급격한 매출 감소가 확인되어 긴급 점검이 필요합니다. 경쟁사 진입, 매장 운영 변화, 재고 문제 등 원인을 즉시 파악해야 합니다.",
        ],
        '': ["판매 추이 분석을 위한 추가 데이터 축적이 필요합니다."],
    }

    # 브랜드 집중도 코멘트
    concentration_comments = {
        '단일 브랜드 집중형': [
            f"{top_brand} 의존도({top_pct_v}%)가 매우 높아 단일 브랜드 리스크가 존재합니다. 보완 브랜드 도입을 통한 포트폴리오 다변화가 권고됩니다.",
            f"{top_brand} 한 브랜드로 전체 매출의 {top_pct_v}%를 차지하고 있습니다. 해당 브랜드의 재고 관리가 전체 실적에 직결됩니다.",
        ],
        '1강 중심형': [
            f"{top_brand}({top_pct_v}%)가 주력이며 {top2_brand}({top2_pct_v}%)가 보조 역할을 하는 구조입니다. 2위 브랜드 성장이 전체 매출 확대의 핵심입니다.",
        ],
        '다브랜드 균형형': [
            f"다양한 브랜드를 고르게 취급하고 있어 안정적인 매출 구조를 갖추고 있습니다. 각 브랜드의 시너지 효과를 극대화하는 전략이 필요합니다.",
        ],
        '소수 브랜드형': [
            f"취급 브랜드가 {brand_cnt}개로 적어 고객 선택의 폭이 제한됩니다. 1-2개 브랜드 추가를 통한 구색 확장이 시급합니다.",
        ],
        '2강 구도형': [
            f"{top_brand}({top_pct_v}%)와 {top2_brand}({top2_pct_v}%)의 2강 구도가 형성되어 있습니다. 세 번째 핵심 브랜드를 육성하면 더 탄탄한 매출 기반을 만들 수 있습니다.",
        ],
    }

    # 한줄 평 — 매장 상황별 다양한 표현
    one_liners = {
        ('A','강한 상승세'): f"핵심 거래처로서 성장 가속도가 붙어 있는 이상적인 상태로, 적극적인 지원과 재고 확보로 상승세를 극대화해야 할 시점이다.",
        ('A','상승세'):      f"상위권 거래처로서 성장이 이어지고 있으며, 현재의 판매 방식과 구성을 유지하면서 추가 브랜드 도입을 검토할 적기다.",
        ('A','안정'):        f"핵심 거래처의 안정적인 매출을 유지하고 있으나, 성장 정체를 극복하기 위한 새로운 모멘텀 발굴이 필요하다.",
        ('A','하락세'):      f"핵심 거래처임에도 하락세가 감지되어 원인 파악과 즉각적인 대응이 요구되는 상황이다.",
        ('B','강한 상승세'): f"중상위권에서 강한 성장세를 보이고 있어 A등급 진입 가능성이 매우 높다. 지금이 집중 지원의 적기다.",
        ('B','상승세'):      f"안정적인 성장을 거듭하고 있는 거래처로, 지속적인 지원과 브랜드 다양화를 통해 상위 등급으로 도약이 기대된다.",
        ('B','안정'):        f"중상위권의 안정적인 매출을 유지하고 있으며, 집중 관리를 통해 A등급 진입을 목표로 해야 한다.",
        ('B','완만한 하락'): f"중상위권이지만 소폭 하락세가 감지되어 원인 파악과 함께 회복 전략이 필요하다.",
        ('B','하락세'):      f"잠재력 있는 거래처에서 하락이 이어지고 있어 즉각적인 현장 점검과 사장님 밀착 소통이 필요하다.",
        ('C','강한 상승세'): f"중간 수준이지만 강한 성장세가 확인되어 집중 지원 시 단기간 내 B등급 이상으로 성장이 가능하다.",
        ('C','안정'):        f"중간 수준의 매출을 유지하고 있으며, 브랜드 구성 개선과 방문 빈도 강화를 통한 성장 전략이 필요하다.",
        ('C','하락세'):      f"매출 수준과 하락세가 동시에 나타나 집중 관리가 시급한 거래처다.",
        ('D','강한 상승세'): f"저매출이지만 성장 신호가 감지되고 있어, 집중 지원을 통해 빠른 회복이 기대된다.",
        ('D','안정'):        f"매출 성장이 정체된 거래처로, 근본적인 판매 환경 개선과 사장님과의 긴밀한 협력이 필요하다.",
        ('D','하락세'):      f"즉각적인 원인 파악과 집중 지원이 필요한 거래처다. 이탈 방지를 위한 적극적인 관계 관리가 요구된다.",
    }
    one_liner_key = (grade, trend_label)
    one_liner = one_liners.get(one_liner_key,
        one_liners.get((grade,'안정'),
        f"{seller}은(는) {year}년 기준 [{grade}등급] 거래처로, {concentration}이며 매출 추이는 {trend_label if trend_label else '분석 중'}이다."))

    # 코멘트 선택
    grade_comment     = pick(grade_comments.get(grade, grade_comments['C']))
    trend_comment     = pick(trend_comments.get(trend_label, trend_comments['']))
    conc_comment      = pick(concentration_comments.get(concentration, ['포트폴리오 검토가 필요합니다.']))

    # ── 브랜드별 실적 표 (정렬 고정) ─────────────────
    # 숫자 오른쪽 정렬, 고정폭 폰트 기준
    brand_table = f"  {'브랜드':<10}  {'비율':>6}  {'판매금액':>15}  {'수량':>6}  {'평가'}\n"
    brand_table += f"  {'─'*10}  {'─'*6}  {'─'*15}  {'─'*6}  {'─'*8}\n"
    for b in brands:
        bar    = '■'*int(b['pct']/5) + '□'*(20-int(b['pct']/5))
        eval_k = '◎ 핵심' if b['pct']>=35 else ('○ 주력' if b['pct']>=15 else ('△ 보조' if b['pct']>=5 else '▽ 소량'))
        brand_table += f"  {b['brand']:<10}  {b['pct']:>5.1f}%  {w(b['total']):>15}원  {b['qty']:>5}개  {eval_k}\n"
        brand_table += f"  {'':10}  {bar}\n"
    brand_table += f"  {'─'*10}  {'─'*6}  {'─'*15}  {'─'*6}\n"
    brand_table += f"  {'합 계':<10}  {'100.0':>5}%  {w(total):>15}원  {w(total_qty):>5}개\n"

    # ── TOP5 제품 ──────────────────────────────────
    top_table = ''
    top_trend_block = ''
    for i, r in enumerate(top5[:5], 1):
        nm    = normalize_item_name(r.get('item_name',''))
        br    = remap_group(r.get('item_group',''), r.get('item_name',''))
        qty   = r.get('qty',0)
        tot   = r.get('total',0)
        share = round(tot/total*100,1) if total else 0
        top_table += f"  {i}위. [{br}] {nm}\n"
        top_table += f"       판매 {w(qty)}개 / {w(tot)}원 / 비중 {share}%\n\n"

    # ── 수정3: 주요 판매 제품 최근 흐름 분석 ────────────
    try:
        conn_trend = get_db()
        top_trend_block = "\n  [ 주요 제품 최근 흐름 분석 ]\n"
        MONTHS_KR = {1:'1월',2:'2월',3:'3월',4:'4월',5:'5월',6:'6월',
                     7:'7월',8:'8월',9:'9월',10:'10월',11:'11월',12:'12월'}
        for i, r in enumerate(top5[:5], 1):
            nm = normalize_item_name(r.get('item_name',''))
            br = remap_group(r.get('item_group',''), r.get('item_name',''))
            # nm에서 브랜드 제거 후 모델명만 추출
            base_name = nm.replace(f'[{br}]','').strip().split('_')[0].strip()

            # 해당 매장 + 해당 제품 월별 흐름
            m_rows = conn_trend.execute("""
                SELECT CAST(strftime('%m',sale_date) AS INTEGER) mo,
                       SUM(total) total, SUM(quantity) qty
                FROM sales_data
                WHERE real_seller=? AND item_name LIKE ? AND sale_date LIKE ? AND sale_date!=''
                GROUP BY mo ORDER BY mo
            """, (seller, f'%{base_name}%', f'{year}%')).fetchall()

            if not m_rows:
                continue

            monthly_vals = [row[1] for row in m_rows]
            monthly_mos  = [row[0] for row in m_rows]

            # 흐름 판단 (최근 2개월 비교)
            if len(monthly_vals) >= 2:
                last   = monthly_vals[-1]
                prev   = monthly_vals[-2]
                diff   = last - prev
                pct_ch = round(diff / prev * 100, 1) if prev else 0
                if pct_ch >= 10:
                    direction = f"▲ 상승 (+{pct_ch}%)"
                    comment   = "증가 추세 — 재고 확보 및 적극 추천 필요"
                elif pct_ch <= -10:
                    direction = f"▼ 하락 ({pct_ch}%)"
                    comment   = "감소 추세 — 원인 파악 및 대체 제품 제안 검토"
                else:
                    direction = f"→ 안정 ({pct_ch:+}%)"
                    comment   = "안정적 흐름 — 유지 전략 지속"
            elif len(monthly_vals) == 1:
                direction = "— 단일 월 데이터"
                comment   = "추세 판단을 위해 추가 데이터 필요"
            else:
                continue

            # 월별 바 시각화
            max_v = max(monthly_vals) or 1
            bar_str = ''
            for mo, mv in zip(monthly_mos, monthly_vals):
                bar_h = int(mv / max_v * 5)
                bar_str += f"    {MONTHS_KR[mo]:>3}: {'█'*bar_h}{'░'*(5-bar_h)}  {w(mv)}원\n"

            top_trend_block += f"\n  {i}위 [{br}] {base_name} — {direction}\n"
            top_trend_block += f"  └ {comment}\n"
            top_trend_block += bar_str

        conn_trend.close()
    except Exception:
        top_trend_block = ''

    # ── 주별 추이 + 품목 상세 ────────────────────────
    weekly_table = ''
    conn_w = get_db()
    for i, wk in enumerate(weekly, 1):
        wk_key = wk.get('week','')
        ws_    = wk.get('week_start','')[:10]
        we_    = wk.get('week_end','')[:10]
        tot_w  = wk.get('total',0)
        max_t  = week_max.get('total',1) or 1
        bar_len= int(tot_w/max_t*15)
        bar    = '▮'*bar_len + '▯'*(15-bar_len)
        weekly_table += f"\n  {i:2}주차 ({ws_}~{we_})\n"
        weekly_table += f"  매출: {bar}  {w(tot_w)}원  ({wk.get('qty',0)}개)\n"
        # 해당 주·해당 매장의 브랜드별 판매 상세
        if wk_key:
            try:
                # 해당 매장 + 해당 주 데이터만
                wk_items = conn_w.execute("""
                    SELECT item_group, item_name, SUM(quantity) qty, SUM(total) total
                    FROM sales_data
                    WHERE strftime('%Y-%W',sale_date)=? AND sale_date!=''
                      AND (real_seller=? OR real_seller=?)
                    GROUP BY item_name ORDER BY total DESC LIMIT 20""",
                    (wk_key, seller, seller)).fetchall()

                # 브랜드별 집계
                brand_wi = {}
                for wi in wk_items:
                    br_n = remap_group(wi[0], wi[1])
                    nm_n = normalize_item_name(wi[1])
                    if br_n not in brand_wi:
                        brand_wi[br_n] = {'qty': 0, 'total': 0, 'items': []}
                    brand_wi[br_n]['qty']   += wi[2]
                    brand_wi[br_n]['total'] += wi[3]
                    brand_wi[br_n]['items'].append(nm_n)

                if brand_wi:
                    weekly_table += f"  ┌ 브랜드별 현황:\n"
                    for br_n, bv in sorted(brand_wi.items(), key=lambda x:-x[1]['total']):
                        pct_w = round(bv['total']/tot_w*100,1) if tot_w else 0
                        top_item = bv['items'][0].replace(f'[{br_n}]','').strip() if bv['items'] else ''
                        weekly_table += f"  │ {br_n:<10} {w(bv['qty']):>5}개  {w(bv['total']):>12}원  ({pct_w}%)  주력:{top_item}\n"
                    weekly_table += f"  └\n"
            except: pass
    conn_w.close()

    # ── 개선 포인트 ────────────────────────────────
    improvements = []
    imp_details  = []

    if missing_brs:
        brs_str = ', '.join(missing_brs[:3])
        improvements.append(f"미취급 브랜드 도입 검토 ({brs_str})")
        imp_details.append(pick([
            f"{missing_brs[0]}는 현재 매장 고객층과 부합하는 브랜드입니다. 전시용 1개부터 시작하여 반응을 확인하는 방식을 권고합니다.",
            f"{brs_str} 도입 시 현재 취급 브랜드와의 시너지 효과가 기대되며, 객단가 향상에도 기여할 수 있습니다.",
        ]))

    if weak_brs:
        wb_str = ', '.join(b['brand'] for b in weak_brs[:2])
        wb1_name = weak_brs[0]['brand']; wb1_pct = weak_brs[0]['pct']
        improvements.append(f"저비중 브랜드 활성화 ({wb_str})")
        imp_details.append(pick([
            f"{wb_str} 진열 위치를 주력 제품 옆으로 변경하고, 함께 구매 시 효과적인 조합을 사장님과 논의하는 것을 권고합니다.",
            f"{wb_str}은 단독 판매보다 기존 인기 제품과의 세트 구성으로 접근하면 판매 활성화에 도움이 됩니다.",
        ]))

    if taft_pct < 3:
        improvements.append(f"타프토이즈 신규 도입 필요 (현재 {taft_pct}%)")
        improvements.append(f"완구 카테고리 공백으로 인한 기회 손실 발생 가능")
        imp_details.append(pick([
            "카시트·유모차 구매 고객에게 타프토이즈를 번들 제안하면 추가 구매를 유도할 수 있습니다. 초기 3~5종으로 시작을 권고합니다.",
            "타프토이즈 미취급으로 인해 고객이 완구 구매 시 타 채널로 이탈하는 상황입니다. 진입 장벽이 낮은 20,000원대 제품부터 시작을 권고합니다.",
        ]))
    elif taft_pct < 8:
        improvements.append(f"타프토이즈 비중 확대 필요 (현재 {taft_pct}% → 목표 10%)")
        imp_details.append(pick([
            f"현재 {taft_cnt_k}종을 취급하고 있습니다. 미취급 카테고리(아치, 비지북, 큐브 등)를 보완하면 타프 매출이 2배 이상 성장 가능합니다.",
            "타프토이즈 판매 고객의 재방문율이 높습니다. 시리즈 구성으로 연속 구매를 유도하는 전략이 효과적입니다.",
        ]))

    if trend_label in ('하락세','급격한 하락'):
        improvements.append("판매 감소 원인 분석 및 즉각적 대응 필요")
        imp_details.append(pick([
            "방문 시 경쟁 매장 동향, 재고 상황, 진열 변화 여부를 파악하고 단기 실행 가능한 개선책을 제시해야 합니다.",
            "판매 하락의 주요 원인(재고 부족, 진열 문제, 경쟁사 진입 등)을 현장에서 직접 확인하고 즉시 대응이 필요합니다.",
        ]))

    if avg_per_tx < 100000:
        improvements.append(f"건당 매출 향상 필요 (현재 {w(avg_per_tx)}원)")
        imp_details.append("고가 제품(레카로 카시트, 원더폴드 웨건 등)과 타프토이즈 번들 구성을 통해 건당 구매액을 높이는 전략이 필요합니다.")

    if not improvements:
        improvements.append("현재 지표 전반 양호 — 현 수준 유지 및 점진적 확대 권고")
        imp_details.append("모든 핵심 지표가 양호한 수준입니다. 현재의 운영 방식을 유지하면서 신규 시즌 제품 선주문을 통한 기회 선점을 권고합니다.")

    imp_block = ''
    for i, (item, detail) in enumerate(zip(improvements, imp_details), 1):
        imp_block += f"\n  {i}. {item}\n     → {detail}\n"

    # ── 향후 관리 방향 — 등급·추이·거리·패턴별 ─────
    # 방문 주기 (100개 매장 관리 현실 반영)
    if grade == 'A' and trend_label in ('하락세','급격한 하락'):  visit_cycle = '1~2주'
    elif grade == 'A':                                              visit_cycle = '3~4주'
    elif grade == 'B' and trend_label in ('강한 상승세','상승세'): visit_cycle = '2~3주'
    elif grade == 'B':                                              visit_cycle = '3~4주'
    elif grade == 'C' and trend_label in ('하락세','급격한 하락'): visit_cycle = '1~2주'
    elif grade == 'C':                                              visit_cycle = '4~6주'
    elif grade == 'D' and trend_label in ('강한 상승세','상승세'): visit_cycle = '2~3주'
    elif grade == 'D':                                              visit_cycle = '2~4주'
    else:                                                           visit_cycle = '4주'

    # 목표 매출 — 항상 현재 대비 +, 잠재력 기반 계산
    # 기준: 등급 + 추세 + 브랜드 다양성 + 현재 매출 수준
    base_growth = 1.10  # 기본 10%
    if grade == 'A':
        if trend_label in ('강한 상승세',): base_growth = 1.15
        else: base_growth = 1.10
    elif grade == 'B':
        if trend_label in ('강한 상승세','상승세'): base_growth = 1.20
        else: base_growth = 1.15
    elif grade == 'C':
        if trend_label in ('강한 상승세','상승세'): base_growth = 1.25
        else: base_growth = 1.20
    else:  # D
        base_growth = 1.30  # 저매출 매장은 더 큰 성장 여지

    # 잠재력: 미취급 브랜드가 많으면 추가 성장 가능
    potential_boost = min(len(missing_brs) * 0.03, 0.10)
    growth_target = base_growth + potential_boost
    # 항상 최소 +5% 보장
    growth_target = max(growth_target, 1.05)
    target_total = int(total * growth_target) if total > 0 else 0

    # 핵심 액션 아이템 (상황별 자동 생성)
    action_items = []
    if grade == 'A':
        action_items.append(pick([
            f"{top_brand} 안전 재고 유지 (2~3주치 상시 확보) — 품절은 고객 이탈로 직결",
            f"시즌별 선주문 체계 구축 — {top_brand} 수요 예측 기반 선제적 재고 관리",
        ]))
        if taft_pct < 5:
            action_items.append("타프토이즈 카테고리 도입으로 객단가 추가 향상")
    elif grade == 'B':
        action_items.append(pick([
            f"{top_brand} 판매량 20% 확대 목표 수립 — 구체적 실행 방안 현장에서 협의",
            "A등급 진입을 위한 분기별 성과 점검 체계 수립",
        ]))
    elif grade == 'C':
        action_items.append(pick([
            "방문 빈도 강화 및 진열 개선 지원 — 현장 점검을 통한 즉각적 개선",
            "핵심 제품 집중 전략 수립 — 잘 팔리는 제품 라인 강화부터 시작",
        ]))
    else:
        action_items.append(pick([
            "긴급 현장 점검 및 사장님 면담 — 운영 현황과 애로사항 파악 선행",
            "단기 성과 목표 설정 — 1개월 내 가시적 개선 지표 공동 설정",
        ]))

    if missing_brs:
        action_items.append(f"{missing_brs[0]} 도입 제안 및 초기 교육 지원")
    if taft_pct > 0 and taft_pct < 10:
        action_items.append("타프토이즈 시리즈 판매 가이드 제공 및 전시 레이아웃 개선")
    if trend_label in ('강한 상승세','상승세'):
        action_items.append("성공 사례 문서화 — 타 거래처 적용 방안 검토")

    # 관리 방향 코멘트
    mgmt_comments = {
        ('A','강한 상승세'): "현재의 상승세를 최대한 활용할 수 있도록 재고 충분 공급과 신제품 우선 배정을 지원합니다.",
        ('A','안정'):        "핵심 거래처로서의 안정적 관계 유지를 최우선으로 하며, 정기 방문을 통한 신뢰 강화에 집중합니다.",
        ('A','하락세'):      "즉각적인 현장 방문을 통해 하락 원인을 파악하고, 핵심 거래처 이탈을 방지하기 위한 적극적 지원이 필요합니다.",
        ('B','상승세'):      "성장 모멘텀을 유지하면서 A등급 진입을 위한 중점 관리 대상으로 선정하여 집중 지원합니다.",
        ('B','안정'):        "안정적 성과를 인정하고 다음 단계 성장을 위한 구체적 방안을 함께 수립합니다.",
        ('C','강한 상승세'): "성장 신호를 놓치지 않도록 방문 빈도를 높이고, 성장 가속화를 위한 집중 지원을 시작합니다.",
        ('C','안정'):        "현상 유지에서 벗어나 성장 단계로 전환하기 위한 체계적인 지원 계획을 수립합니다.",
        ('D','상승세'):      "하위 등급에서의 성장 신호는 중요한 기회입니다. 즉각적인 지원으로 성장세를 가속화합니다.",
        ('D','하락세'):      "최하위 등급의 하락세는 거래처 이탈 위험을 의미합니다. 관계 유지를 최우선으로 집중 지원합니다.",
    }
    mgmt_key = (grade, trend_label)
    mgmt_comment = mgmt_comments.get(mgmt_key,
        mgmt_comments.get((grade,'안정'),
        f"[{grade}등급] 거래처로서 {visit_cycle} 주기의 정기 방문과 지속적인 관계 관리를 권고합니다."))

    # ── 수정4: 행사/진열 등급 조회 ──────────────────
    display_grade_info = ''
    try:
        conn_d = get_db()
        disp_scores = conn_d.execute("""
            SELECT SUM(dr.score) total, COUNT(CASE WHEN dr.has_display=1 THEN 1 END) cnt
            FROM display_record dr WHERE dr.seller_name=?
        """, (seller,)).fetchone()
        if disp_scores and disp_scores[0]:
            disp_total = disp_scores[0] or 0
            disp_cnt   = disp_scores[1] or 0
            all_scores = [r[0] or 0 for r in conn_d.execute(
                "SELECT SUM(score) FROM display_record GROUP BY seller_name ORDER BY 1 DESC"
            ).fetchall()]
            disp_rank = next((i+1 for i,s in enumerate(all_scores) if s<=disp_total), len(all_scores))
            disp_display_grade = 'A' if disp_rank<=25 else 'B' if disp_rank<=50 else 'C' if disp_rank<=75 else 'D' if disp_rank<=100 else 'E'
            # 수정8: 참여한 캠페인 목록
            camp_list = conn_d.execute("""
                SELECT DISTINCT dc.campaign_name, dr.product_name, dr.score
                FROM display_record dr JOIN display_campaign dc ON dr.campaign_id=dc.id
                WHERE dr.seller_name=? AND dr.has_display=1
                ORDER BY dc.id DESC
            """, (seller,)).fetchall()
            camp_str = ''
            if camp_list:
                camp_str = '\n' + '\n'.join(f"    · {r[0]} / {r[1]} (+{r[2]}pt)" for r in camp_list[:6])
            display_grade_info = f"  진열/행사 등급 : {disp_display_grade}등급  (누적점수 {disp_total}점 / 참여 {disp_cnt}건 / 전체 {disp_rank}위){camp_str}"
        conn_d.close()
    except: pass

    # ── 수정2: 연도별 동기 비교 ──────────────────────
    yearly_comparison = ''
    try:
        conn_y = get_db()
        now_m = dt2.now()
        cur_month = now_m.month  # 현재 달까지만 비교
        cur_year  = int(year)
        prev_year = cur_year - 1

        # 현재 연도 — 1월~현재월
        cur_total = conn_y.execute("""
            SELECT SUM(total), SUM(quantity) FROM sales_data
            WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
              AND CAST(strftime('%m',sale_date) AS INTEGER) <= ?
        """, (seller, f"{cur_year}%", cur_month)).fetchone()
        cur_t = cur_total[0] or 0; cur_q = cur_total[1] or 0

        # 전년도 — 동기 (1월~현재월)
        prev_total = conn_y.execute("""
            SELECT SUM(total), SUM(quantity) FROM sales_data
            WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
              AND CAST(strftime('%m',sale_date) AS INTEGER) <= ?
        """, (seller, f"{prev_year}%", cur_month)).fetchone()
        prev_t = prev_total[0] or 0; prev_q = prev_total[1] or 0

        # 전년도 전체
        prev_full = conn_y.execute("""
            SELECT SUM(total), SUM(quantity) FROM sales_data
            WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
        """, (seller, f"{prev_year}%")).fetchone()
        prev_full_t = prev_full[0] or 0

        conn_y.close()

        period_label = f"1~{cur_month}월"
        if cur_t or prev_t:
            yearly_comparison = f"\n  [ 연도별 동기 비교 — {period_label} 기준 ]\n"
            if prev_t:
                diff = cur_t - prev_t
                pct  = diff / prev_t * 100
                arrow = '▲' if diff >= 0 else '▼'
                chg_str = f"{arrow} {abs(pct):.1f}% ({'증가' if diff>=0 else '감소'})"
            else:
                chg_str = '  (전년 데이터 없음)'

            yearly_comparison += f"  {prev_year}년 {period_label}: {w(prev_t)}원  ({prev_q}개)\n"
            yearly_comparison += f"  {cur_year}년 {period_label}: {w(cur_t)}원  ({cur_q}개)  {chg_str}\n"
            if prev_full_t:
                yearly_comparison += f"\n  {prev_year}년 연간 전체: {w(prev_full_t)}원\n"
    except: pass

    # ── 수정5: 브랜드/제품별 최근 흐름 ─────────────────
    brand_trend_block = ''
    try:
        conn_bt = get_db()
        bt_rows = conn_bt.execute("""
            SELECT item_group, item_name, SUM(total) total, SUM(quantity) qty
            FROM sales_data
            WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
            GROUP BY item_name ORDER BY total DESC
        """, (seller, f"{year}%")).fetchall()
        conn_bt.close()

        bt_brands = {}
        for r in bt_rows:
            b = remap_group(r[0], r[1])
            if not b or b == '기타': continue
            norm = normalize_item_name(r[1])
            pname = norm.replace(f'[{b}]','').strip()
            if b not in bt_brands:
                bt_brands[b] = {'total':0, 'qty':0, 'items':{}}
            bt_brands[b]['total'] += r[2] or 0
            bt_brands[b]['qty']   += r[3] or 0
            # 같은 제품명으로 합산
            if pname not in bt_brands[b]['items']:
                bt_brands[b]['items'][pname] = {'total':0, 'qty':0}
            bt_brands[b]['items'][pname]['total'] += r[2] or 0
            bt_brands[b]['items'][pname]['qty']   += r[3] or 0

        yr_total = sum(v['total'] for v in bt_brands.values()) or 1
        if bt_brands:
            brand_trend_block = "\n  [ 브랜드·제품별 판매 상세 ]\n"
            for b_name in BRAND_ORDER:
                bv = bt_brands.get(b_name)
                if not bv or not bv['total']: continue
                b_pct = round(bv['total']/yr_total*100, 1)
                brand_trend_block += f"  ┌ {b_name}: {w(bv['total'])}원 ({b_pct}%) · {bv['qty']}개\n"
                for pname, pv in sorted(bt_brands[b_name]['items'].items(), key=lambda x:-x[1]['total'])[:5]:
                    brand_trend_block += f"  │  · {pname}: {w(pv['total'])}원 / {pv['qty']}개\n"
    except Exception as e:
        brand_trend_block = f''  # 오류 시 조용히 스킵

    action_block = '\n'.join(f"  {i+1}. {a}" for i, a in enumerate(action_items)) if action_items else "  · 지속적인 관계 관리 및 정기 방문 유지"

    # ── 최종 보고서 ────────────────────────────────
    sep1 = '─'*60; sep2 = '━'*60; sep3 = '·'*60

    report = f"""{sep2}
  매장 분석 리포트
{sep2}
  거래처명   : {seller}
  분석 기간  : {year}년 / 작성 일자 : {now.strftime('%Y년 %m월 %d일')}
{sep2}

{sep1}
  1. 총괄 현황
{sep1}

  [ 실적 요약 ]
  연간 매출      : {w(total)}원
  거래처 등급    : {grade}등급  ({grade_basis})
  매출 추이      : {trend_label if trend_label else '-'}  ({trend_detail if trend_detail else '-'})
{display_grade_info}

  판매 건수      : {w(total_cnt)}건
  판매 수량      : {w(total_qty)}개
  건당 평균 매출 : {w(avg_per_tx)}원
  취급 브랜드 수 : {brand_cnt}개 / 취급 제품 종류 : {item_cnt}종
{yearly_comparison}
{brand_trend_block}
{sep3}
  [ 종합 평가 ]
  {grade_comment}

  [ 매출 추이 분석 ]
  {trend_comment}

  [ 브랜드 구성 분석 ]
  {conc_comment}

  [ 한 줄 평 ]
  {one_liner}
{sep3}

{sep1}
  2. 브랜드별 판매 실적
{sep1}

{brand_table}
{sep1}
  3. 주요 판매 제품 (TOP 5)
{sep1}

{top_table}
{top_trend_block}
{sep1}
  4. 주별 판매 추이
{sep1}

  주간 평균 : {w(week_avg)}원  /  최고 주 : {w(week_max.get('total',0))}원  /  최저 주 : {w(week_min.get('total',0))}원  /  편차 : {w(week_range)}원
{sep3}
{weekly_table if weekly_table else chr(10)+'  (데이터 없음)'+chr(10)}
{sep3}

{sep1}
  5. 개선 필요 사항
{sep1}
{imp_block}
{sep1}
  6. 향후 관리 방향
{sep1}

  {mgmt_comment}

  방문 권고 주기  : {visit_cycle}
  연간 목표 매출  : {w(target_total)}원  (현재 대비 +{int((growth_target-1)*100)}%  |  {grade}등급 잠재력 반영)

  핵심 실행 항목:
{action_block}
"""

    return jsonify({'report': report, 'ok': True})

@app.route("/api/script/report/excel", methods=["POST"])
@login_required
def api_script_report_excel():
    """매장 분석 리포트 엑셀 다운로드"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    data    = request.json or {}
    report  = data.get('report', '')
    seller  = data.get('seller', '매장')

    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '매장분석리포트'

    def mf(hex_): return PatternFill("solid", fgColor=hex_)
    thin = Side(style='thin', color='DDDDDD')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    left = Alignment(horizontal='left', vertical='top', wrap_text=True)

    ws.column_dimensions['A'].width = 2
    ws.column_dimensions['B'].width = 90

    ri = 1
    in_header = False
    for line in report.split('\n'):
        # 구분선 스킵
        if set(line.strip()) <= {'━','─','·','',} and len(line.strip()) > 3:
            continue
        cell = ws.cell(row=ri, column=2, value=line)
        cell.font = Font(size=10, name='맑은 고딕')
        cell.alignment = left

        stripped = line.strip()
        # 제목 줄 (숫자. 포함하거나 [ ] 포함)
        if stripped.startswith('  매장 분석 리포트'):
            cell.font = Font(bold=True, size=14, name='맑은 고딕', color='FFFFFF')
            cell.fill = mf('1E3A5F')
            ws.row_dimensions[ri].height = 30
        elif stripped.startswith(('1.','2.','3.','4.','5.','6.')):
            cell.font = Font(bold=True, size=11, name='맑은 고딕')
            cell.fill = mf('EFF6FF')
            ws.row_dimensions[ri].height = 22
        elif stripped.startswith('[') and stripped.endswith(']'):
            cell.font = Font(bold=True, size=10, name='맑은 고딕')
            cell.fill = mf('F2F4F7')
            ws.row_dimensions[ri].height = 18
        else:
            ws.row_dimensions[ri].height = 15

        ri += 1

    ws.freeze_panes = 'A1'
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    safe = seller.replace('/','_').replace(':','')
    return send_file(buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=f'매장분석리포트_{safe}.xlsx')


@app.route("/api/export/xlsx/script")
@login_required
def export_xlsx_script():
    seller_raw=request.args.get("seller","").strip()
    year=request.args.get("year",str(datetime.now().year))
    seller=resolve_seller(seller_raw)
    conn=get_db()
    sold_items=[dict(r) for r in conn.execute("""
        SELECT item_group,item_name,SUM(quantity) qty,SUM(total) total
        FROM sales_data WHERE (real_seller=? OR real_seller=?) AND sale_date LIKE ? AND sale_date!=''
        GROUP BY item_name ORDER BY total DESC""",(seller,seller_raw,f"{year}%")).fetchall()]
    brand_summary={}
    for r in sold_items:
        b=remap_group(r['item_group'],r['item_name'])
        if b not in brand_summary: brand_summary[b]={'qty':0,'total':0}
        brand_summary[b]['qty']+=r['qty']; brand_summary[b]['total']+=r['total']
    sold_taft=set(normalize_item_name(r['item_name']) for r in sold_items
                  if remap_group(r['item_group'],r['item_name'])=='타프토이즈')
    unsold=[{'name':normalize_item_name(k),'category':v['category'],'price':v['price'],'desc':v['desc']}
            for k,v in TAFTOYS_CATALOG.items() if normalize_item_name(k) not in sold_taft]
    weekly_raw=conn.execute("""SELECT strftime('%Y-%W',sale_date) wk,MIN(sale_date) md,SUM(total) total,SUM(quantity) qty
        FROM sales_data WHERE (real_seller=? OR real_seller=?) AND sale_date LIKE ? AND sale_date!=''
        GROUP BY wk ORDER BY wk""",(seller,seller_raw,f"{year}%")).fetchall()
    conn.close()

    from datetime import datetime as dt2,timedelta
    seller_total=sum(v['total'] for v in brand_summary.values())
    wb=openpyxl.Workbook()
    mf=lambda h: PatternFill(start_color=h,end_color=h,fill_type="solid")
    mft=lambda h,b=False,s=10: Font(color=h,bold=b,size=s)
    thin=Side(style='thin',color='E0E0E0')
    bdr=Border(left=thin,right=thin,top=thin,bottom=thin)
    ctr=Alignment(horizontal="center",vertical="center"); rgt=Alignment(horizontal="right")

    # 시트1: 브랜드별 실적
    ws1=wb.active; ws1.title="브랜드별 실적"
    ws1.merge_cells("A1:E1")
    c=ws1.cell(row=1,column=1,value=f"{seller} — {year}년 브랜드별 판매 실적")
    c.fill=mf("1E3A5F"); c.font=mft("FFFFFF",True,13); c.alignment=ctr; ws1.row_dimensions[1].height=28
    for ci,h in enumerate(['브랜드','판매수량','판매금액(원)','비율(%)','등급'],1):
        c=ws1.cell(row=2,column=ci,value=h); c.fill=mf("F2F2F2"); c.font=mft("595959",True,10); c.alignment=ctr; c.border=bdr
    for ri,(brand,v) in enumerate(sorted(brand_summary.items(),key=lambda x:-x[1]['total']),3):
        pct=round(v['total']/seller_total*100,1) if seller_total else 0
        grade="★★★ 핵심" if pct>25 else "★★ 주력" if pct>10 else "★ 보조" if pct>3 else "△ 소량"
        for ci,val in enumerate([brand,v['qty'],v['total'],pct,grade],1):
            c=ws1.cell(row=ri,column=ci,value=val); c.border=bdr
            if ri%2==0: c.fill=mf("FAFAFA")
            if ci==3: c.number_format='#,##0'; c.alignment=rgt
            if ci in (4,5): c.alignment=ctr
    for ci,w in zip('ABCDE',[14,10,16,10,14]): ws1.column_dimensions[ci].width=w

    # 시트2: 제품별 상세
    ws2=wb.create_sheet("제품별 상세")
    ws2.merge_cells("A1:F1")
    c=ws2.cell(row=1,column=1,value=f"{seller} — 제품별 판매 상세")
    c.fill=mf("1E3A5F"); c.font=mft("FFFFFF",True,12); c.alignment=ctr; ws2.row_dimensions[1].height=26
    for ci,h in enumerate(['브랜드','제품명','판매수량','판매금액(원)','비율(%)','등급'],1):
        c=ws2.cell(row=2,column=ci,value=h); c.fill=mf("F2F2F2"); c.font=mft("595959",True,10); c.alignment=ctr; c.border=bdr
    for ri,r in enumerate(sold_items,3):
        brand=remap_group(r['item_group'],r['item_name']); norm=normalize_item_name(r['item_name'])
        pct=round(r['total']/seller_total*100,1) if seller_total else 0
        grade="◎ 인기" if pct>10 else "○ 판매중" if pct>3 else "△ 소량"
        for ci,val in enumerate([brand,norm,r['qty'],r['total'],pct,grade],1):
            c=ws2.cell(row=ri,column=ci,value=val); c.border=bdr
            if ri%2==0: c.fill=mf("FAFAFA")
            if ci==4: c.number_format='#,##0'; c.alignment=rgt
            if ci in (5,6): c.alignment=ctr
    ws2.column_dimensions['A'].width=14; ws2.column_dimensions['B'].width=32
    ws2.column_dimensions['C'].width=10; ws2.column_dimensions['D'].width=16
    ws2.column_dimensions['E'].width=10; ws2.column_dimensions['F'].width=12

    # 시트3: 타프토이즈 추천
    ws3=wb.create_sheet("타프토이즈 추천")
    ws3.merge_cells("A1:E1")
    c=ws3.cell(row=1,column=1,value=f"타프토이즈 미취급 제품 추천 — {seller}")
    c.fill=mf("7C3AED"); c.font=mft("FFFFFF",True,12); c.alignment=ctr; ws3.row_dimensions[1].height=26
    SP={'아치/모빌':'인스타 감성↑, 구매 결정 빠름','트래블토이':'유모차/카시트 필수, 재구매율 높음',
        '비지북':'교육적 가치, 선물용 인기','큐브':'다기능 가성비, 1+1 구성 가능',
        '워터매트':'계절성 높음, 여름 전 선주문','액티비티짐':'고마진, 출산선물 1순위',
        '터미타임':'소아과 추천, 안전 강조','감각 장난감':'6개월부터 사용, 반복구매',
        '인형/뮤지컬':'수면 루틴, 감성 구매','카시트 장난감':'카시트 구매 시 ADD-ON'}
    for ci,h in enumerate(['제품명','카테고리','소비자가(원)','제품 특징','영업 포인트'],1):
        c=ws3.cell(row=2,column=ci,value=h); c.fill=mf("F2F2F2"); c.font=mft("595959",True,10); c.alignment=ctr; c.border=bdr
    for ri,u in enumerate(unsold,3):
        for ci,val in enumerate([u['name'],u.get('category',''),u.get('price',0),u.get('desc',''),SP.get(u.get('category',''),'')],1):
            c=ws3.cell(row=ri,column=ci,value=val); c.border=bdr
            if ri%2==0: c.fill=mf("FAF5FF")
            if ci==3: c.number_format='#,##0'; c.alignment=rgt
    ws3.column_dimensions['A'].width=30; ws3.column_dimensions['B'].width=16
    ws3.column_dimensions['C'].width=14; ws3.column_dimensions['D'].width=42
    ws3.column_dimensions['E'].width=32

    # 시트4: 주별 추이
    ws4=wb.create_sheet("주별 추이")
    ws4.merge_cells("A1:D1")
    c=ws4.cell(row=1,column=1,value=f"{seller} — 주별 판매 추이")
    c.fill=mf("1E3A5F"); c.font=mft("FFFFFF",True,12); c.alignment=ctr; ws4.row_dimensions[1].height=26
    for ci,h in enumerate(['주차','기간','판매금액(원)','판매수량'],1):
        c=ws4.cell(row=2,column=ci,value=h); c.fill=mf("F2F2F2"); c.font=mft("595959",True,10); c.alignment=ctr; c.border=bdr
    for ri,r in enumerate(weekly_raw,3):
        try:
            d=dt2.strptime(r[1],"%Y-%m-%d"); sun=d-timedelta(days=(d.weekday()+1)%7)
            sat=sun+timedelta(days=6); period=f"{sun.strftime('%m/%d')}~{sat.strftime('%m/%d')}"
        except: period=r[0]
        for ci,val in enumerate([f"{ri-2}주차",period,r[2],r[3]],1):
            c=ws4.cell(row=ri,column=ci,value=val); c.border=bdr
            if ri%2==0: c.fill=mf("FAFAFA")
            if ci==3: c.number_format='#,##0'; c.alignment=rgt
            if ci in(1,2): c.alignment=ctr
    for ci,w in zip('ABCD',[10,16,16,10]): ws4.column_dimensions[ci].width=w

    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True,download_name=f"영업스크립트_{seller}_{year}.xlsx")

def make_xlsx(headers, rows_data, sheet_name="데이터"):
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = sheet_name
    hdr_fill = PatternFill(start_color="4F46E5", end_color="4F46E5", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(style='thin', color='E5E7EB')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col, hdr in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=hdr)
        c.fill=hdr_fill; c.font=hdr_font
        c.alignment=Alignment(horizontal="center",vertical="center"); c.border=bdr
    ws.row_dimensions[1].height = 24
    even_fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    for ri, row in enumerate(rows_data, 2):
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = bdr
            if ri % 2 == 0: c.fill = even_fill
            if isinstance(val,(int,float)) and ci > 1:
                c.alignment = Alignment(horizontal="right")
                if '금액' in headers[ci-1]: c.number_format = '#,##0'
    for col in ws.columns:
        ml = max((len(str(c.value or '')) for c in col), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(ml+4, 40)
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf

@app.route("/api/sales/raw-file-status")
@login_required
def api_sales_raw_file_status():
    """월별/주별 실적 엑셀 다운로드 시 '기초데이터'가 원본 그대로 나오는지 확인 —
    실제 거래가 있는 월인데 원본 파일(sales_upload_file)이 없으면 요약본으로 대체되므로,
    어느 달을 판매현황 탭에서 다시 업로드해야 하는지 안내한다."""
    year = request.args.get('year', str(datetime.now().year))
    conn = get_db()
    data_months = sorted(set(r[0][:7] for r in conn.execute(
        "SELECT sale_date FROM sales_data WHERE sale_date LIKE ?", (f"{year}%",)).fetchall() if r[0]))
    file_rows = conn.execute("SELECT months FROM sales_upload_file WHERE year=?", (int(year),)).fetchall()
    conn.close()

    covered = set()
    for (months_str,) in file_rows:
        for m in (months_str or '').split(','):
            m = m.strip()
            if m: covered.add(m)

    result = []
    for mo in data_months:
        result.append({'month': mo, 'has_raw_file': mo in covered})
    missing = [r['month'] for r in result if not r['has_raw_file']]
    return jsonify({'ok': True, 'year': year, 'months': result, 'missing_months': missing,
                     'all_covered': len(missing) == 0})


@app.route("/api/export/xlsx/monthly")
@login_required
def export_xlsx_monthly():
    """브랜드별 정리 엑셀 형식 — 매장×월별×브랜드별 금액/수량"""
    year   = request.args.get("year",   str(datetime.now().year))
    month  = request.args.get("month",  "")
    seller = request.args.get("seller", "").strip()
    conn   = get_db()

    # 브랜드 고정 순서 사용
    brands = BRAND_ORDER  # ['줄즈','레카로','ABC디자인','원더폴드','카오스','엔픽스','타프토이즈']

    # 월 목록
    if month:
        months = [int(month)]
    else:
        months_raw = conn.execute(
            f"SELECT DISTINCT CAST(strftime('%m',sale_date) AS INTEGER) m "
            f"FROM sales_data WHERE sale_date LIKE '{year}%' AND sale_date!='' "
            f"ORDER BY m").fetchall()
        months = [r[0] for r in months_raw if r[0]] or list(range(1,13))

    # 매장 목록
    seller_cond   = "AND real_seller=?" if seller else ""
    seller_params = [seller] if seller else []
    sellers_raw = conn.execute(
        f"SELECT DISTINCT real_seller FROM sales_data "
        f"WHERE real_seller!='' AND sale_date LIKE '{year}%' {seller_cond} "
        f"ORDER BY real_seller", seller_params).fetchall()
    sellers_list = [r[0] for r in sellers_raw]

    def brand_key(nm):
        nm_lower=(nm or '').replace('_',' ').lower()
        if '베이비하우스' in nm_lower: return (0,nm_lower)
        if '링크맘' in nm_lower:       return (1,nm_lower)
        if '베네피아' in nm_lower:     return (1,nm_lower)   # 링크맘과 같은 그룹
        if '베이비플러스' in nm_lower:  return (1,nm_lower)
        if '베이비파크' in nm_lower:   return (2,nm_lower)
        if '베이비스토리' in nm_lower:  return (3,nm_lower)
        if '베이비스토어' in nm_lower:  return (3,nm_lower)
        if '베이비세븐' in nm_lower:   return (4,nm_lower)
        return (9,nm_lower)

    # 매장별 채널(오프라인/백화점) — 백화점(서양네트웍스/가이아코퍼레이션)은 기타 다음 맨 아래 배치
    seller_channel_m = {}
    seller_channel_m.update(_best_channels(conn))

    def sort_key_m(s):
        if seller_channel_m.get(s, '') == '백화점':
            return (99, (s or '').lower())
        return brand_key(s)

    sellers_list.sort(key=sort_key_m)

    # 데이터 조회 — 매장×월×품목그룹 (item_group, item_name 모두 가져와 remap)
    data_rows = conn.execute(
        f"""SELECT real_seller, CAST(strftime('%m',sale_date) AS INTEGER) mo,
            item_group, item_name, SUM(total) total, SUM(quantity) qty
            FROM sales_data
            WHERE real_seller!='' AND sale_date LIKE '{year}%' AND sale_date!=''
            {seller_cond}
            GROUP BY real_seller, mo, item_group, item_name""",
        seller_params).fetchall()

    # 인덱스: {(seller, month, brand): {total, qty}} — remap_group 적용
    idx = {}
    for r in data_rows:
        brand = remap_group(r[2], r[3])  # item_group, item_name
        if not brand or brand == '기타': continue
        key = (r[0], r[1], brand)
        if key not in idx:
            idx[key] = {'total': 0, 'qty': 0}
        idx[key]['total'] += r[4] or 0
        idx[key]['qty']   += r[5] or 0

    # ── openpyxl 빌드 ──
    wb = openpyxl.Workbook()

    # ── 스타일 팔레트 ──
    WHITE       = "FFFFFF"
    GRAY_LIGHT  = "F2F2F2"   # 행 2~3 (업체구분, 헤더)
    GRAY_HDR    = "E8E8E8"   # 데이터 헤더 행
    BORDER_CLR  = "BFBFBF"   # 매장정보 열 테두리
    FONT_BLACK  = "000000"
    FONT_GRAY   = "595959"

    mf = _cached_fill
    def mft(h,bold=False,sz=10): return _cached_font(h,bold,sz)
    thin_bdr = Side(style='thin', color=BORDER_CLR)
    no_bdr   = Side(style=None)
    bdr_left  = Border(left=thin_bdr,right=thin_bdr,top=thin_bdr,bottom=thin_bdr)  # 매장정보 열
    bdr_none  = Border(left=no_bdr,right=no_bdr,top=no_bdr,bottom=no_bdr)          # 브랜드 데이터 열
    center   = Alignment(horizontal="center",vertical="center")
    right    = Alignment(horizontal="right",  vertical="center")
    left     = Alignment(horizontal="left",   vertical="center")
    num_fmt  = '#,##0'

    col_start = 5  # A=여백, B=업체구분, C=거래처명, D=실적용, E부터 데이터

    def month_title_label():
        """단일 월이면 'N월', 여러 달이면 'N월~M월' 형식 라벨"""
        if len(months) == 1:
            return f"{months[0]}월"
        return f"{months[0]}월~{months[-1]}월"

    # 수정2+4: 브랜드별 제품 목록 수집 (제품별관리 양식 참고 — 브랜드 아래 제품별 서브컬럼)
    # 수정1: 제품별관리와 동일한 커스텀 순서/라벨 적용, 수정2: 타프토이즈는 세부 제품 나열 없이 단일 컬럼
    import re as _re_bp
    brand_products = {}  # {brand: [product_label, ...]}
    prod_rows_all = conn.execute(f"""
        SELECT item_group, item_name FROM sales_data
        WHERE sale_date LIKE '{year}%' AND real_seller!='' GROUP BY item_group, item_name""").fetchall()
    for grp, name in prod_rows_all:
        b = remap_group(grp, name)
        if not b or b == '기타': continue
        if is_product_excluded(b, name): continue  # 수정2
        if b == '타프토이즈':
            # 수정2: 타프토이즈는 단일 카테고리로 취급 (세부 제품 나열 없음)
            brand_products.setdefault(b, ['전체'])
            continue
        custom_label = get_custom_product_label(b, name)
        if custom_label:
            label = custom_label
        else:
            norm = normalize_item_name(name)
            label = _re_bp.sub(r'^\[[^\]]+\]', '', norm).strip()
        if b not in brand_products: brand_products[b] = []
        if label not in brand_products[b]: brand_products[b].append(label)
    for b in brand_products:
        if b == '타프토이즈': continue
        brand_products[b] = sort_product_labels(b, brand_products[b])

    _match_memo = {}
    def match_brand_product(brand, item_name):
        _k = (brand, item_name)
        if _k not in _match_memo:
            _match_memo[_k] = _match_brand_product_raw(brand, item_name)
        return _match_memo[_k]

    def _match_brand_product_raw(brand, item_name):
        item_name = item_name or ''
        if is_product_excluded(brand, item_name): return None  # 수정2
        if brand == '타프토이즈':
            return '전체'
        custom_label = get_custom_product_label(brand, item_name)
        if custom_label:
            return custom_label if custom_label in brand_products.get(brand, []) else None
        for label in brand_products.get(brand, []):
            if label in item_name:
                return label
        return None

    # 매장×월×브랜드×제품 값 — 금액/수량을 한 번에 계산하고, 값이 하나도 없는 제품 열은 빼서 파일 크기를 줄인다
    prod_idx_all = {'total': {}, 'qty': {}}
    for r in data_rows:
        b = remap_group(r[2], r[3])
        if not b or b == '기타': continue
        pl = match_brand_product(b, r[3])
        if not pl: continue
        key = (r[0], r[1], b, pl)
        prod_idx_all['total'][key] = prod_idx_all['total'].get(key, 0) + (r[4] or 0)
        prod_idx_all['qty'][key]   = prod_idx_all['qty'].get(key, 0) + (r[5] or 0)
    _used = {(k[2], k[3]) for d in prod_idx_all.values() for k, v in d.items() if v}
    for _b in list(brand_products):
        brand_products[_b] = [l for l in brand_products[_b] if (_b, l) in _used]
    _cols_m = 4 + len(months) * (sum(len(v)+1 for v in brand_products.values() if v) + 1)
    if _cols_m > 16000:
        return ("엑셀 열 개수 한도(16,384)를 넘습니다. 월 또는 매장을 선택한 뒤 다시 내려받아 주세요.",
                400, {'Content-Type': 'text/plain; charset=utf-8'})

    def build_sheet(wb_ref, title, field):
        """금액 또는 수량 시트 생성 — 브랜드 아래 제품별 서브컬럼 + 업체구분 소계 + 하단 총합계"""
        ws = wb_ref.create_sheet(title) if title != "브랜드별 금액" else wb_ref.active
        if title == "브랜드별 금액": ws.title = title

        HDR_BG2 = mf("F2F2F2")
        dotted = Side(style='hair', color='808080')

        # 브랜드별 블록 너비 (제품수 + 소계1)
        brand_widths = {b: len(brand_products.get(b, [])) + 1 for b in brands if brand_products.get(b)}
        active_brands = [b for b in brands if b in brand_widths]
        month_width = sum(brand_widths.values()) + 1  # +1 = 월 총합계
        total_cols = col_start - 1 + len(months) * month_width
        _compact = (len(sellers_list) + 15) * total_cols > 120000  # 칸이 아주 많으면 0값 칸·점선 테두리를 생략해 파일 크기 축소

        ws.column_dimensions['A'].width = 2.5

        field_label = '판매금액' if field=='total' else '판매수량'
        ws.merge_cells(f"B2:{get_column_letter(min(9,total_cols))}2")
        c = ws.cell(row=2,column=2,value=f"※ 거래처별 브랜드·제품별 {field_label}_{month_title_label()}")
        c.fill=mf(WHITE); c.font=mft(FONT_BLACK,True,12); c.alignment=Alignment(horizontal='left',vertical='center')
        ws.row_dimensions[2].height=22

        # 행3: 업체구분/거래처명/실적용거래처명 (세로 3행 병합: 3~5행)
        for ci, h in zip(range(2,5), ["업체구분","거래처명","실적용거래처명"]):
            c=ws.cell(row=3,column=ci,value=h)
            c.fill=HDR_BG2; c.font=mft(FONT_BLACK,True,10); c.alignment=center
            ws.merge_cells(start_row=3, start_column=ci, end_row=5, end_column=ci)

        # 행3: 월 헤더
        col=col_start
        for mo in months:
            end_col = col + month_width - 1
            ws.merge_cells(f"{get_column_letter(col)}3:{get_column_letter(end_col)}3")
            c=ws.cell(row=3,column=col,value=f"{year}_{mo:02d}")
            c.fill=HDR_BG2; c.font=mft(FONT_BLACK,True,11); c.alignment=center
            col += month_width
        ws.row_dimensions[3].height=18

        # 행4: 브랜드 헤더, 행5: 제품명+소계
        col=col_start
        for mo in months:
            for b in active_brands:
                bw = brand_widths[b]
                end_col = col + bw - 1
                ws.merge_cells(f"{get_column_letter(col)}4:{get_column_letter(end_col)}4")
                c=ws.cell(row=4,column=col,value=b)
                c.fill=HDR_BG2; c.font=mft(FONT_BLACK,True,9); c.alignment=center
                for pi, plabel in enumerate(brand_products[b]):
                    c2=ws.cell(row=5,column=col+pi,value=plabel)
                    c2.fill=HDR_BG2; c2.font=mft(FONT_BLACK,False,8); c2.alignment=center
                c3=ws.cell(row=5,column=col+bw-1,value="소계")
                c3.fill=HDR_BG2; c3.font=mft(FONT_BLACK,True,8); c3.alignment=center
                col += bw
            c=ws.cell(row=4,column=col,value="월합계")
            ws.merge_cells(f"{get_column_letter(col)}4:{get_column_letter(col)}5")
            c.fill=HDR_BG2; c.font=mft(FONT_BLACK,True,9); c.alignment=center
            col += 1
        ws.row_dimensions[4].height=16; ws.row_dimensions[5].height=16

        # 컬럼 너비
        ws.column_dimensions['B'].width=12
        ws.column_dimensions['C'].width=22
        ws.column_dimensions['D'].width=24
        num_w = 10 if field=='total' else 7
        for ci in range(col_start, total_cols+1):
            ws.column_dimensions[get_column_letter(ci)].width = num_w

        # 업체구분 판별
        def detect_group(seller_name):
            if seller_channel_m.get(seller_name, '') == '백화점':
                return '백화점'
            nm = (seller_name or '').lower().replace(' ','').replace('_','')
            if '베이비하우스' in nm: return '베이비하우스'
            if '링크맘' in nm or '베네피아' in nm or '베이비플러스' in nm: return '링크맘'
            if '베이비파크' in nm: return '베이비파크'
            # 수정1: 베이비스토어(다산)는 베이비스토리와 별도 매장/그룹
            if '베이비스토어' in nm: return '베이비스토어'
            if '베이비스토리' in nm: return '베이비스토리'
            if '베이비세븐' in nm: return '베이비세븐'
            return '기타'

        # 매장별 (월,브랜드,제품)별 값 인덱스 (item_name 기준 매칭)
        prod_idx = prod_idx_all[field]  # {(seller, month, brand, product_label): val}

        # 데이터 행 — 업체구분별로 묶어서 순회, 그룹 바뀔 때 소계 삽입 (수정3)
        ri = 6
        prev_grp = None
        group_start_row = None
        group_totals = {}  # 그룹별 (mo,col_offset)->합

        def write_group_subtotal(end_row_before, grp_name, grp_seller_list):
            nonlocal ri
            ws.cell(row=ri, column=2, value=f"{grp_name} 소계")
            ws.merge_cells(start_row=ri, start_column=2, end_row=ri, end_column=4)
            c = ws.cell(row=ri, column=2)
            c.fill = HDR_BG2; c.font = mft(FONT_BLACK, True, 9); c.alignment = left_local
            col2 = col_start
            for mo in months:
                mo_grp_total = 0
                for b in active_brands:
                    bw = brand_widths[b]
                    b_grp_total = 0
                    for pi, plabel in enumerate(brand_products[b]):
                        pv = sum(prod_idx.get((s, mo, b, plabel), 0) for s in grp_seller_list)
                        if _compact and not pv: continue
                        c2 = ws.cell(row=ri, column=col2+pi, value=pv if pv else 0)
                        c2.fill = HDR_BG2; c2.font = mft(FONT_BLACK, False, 8); c2.alignment = right
                        if field=='total': c2.number_format = num_fmt
                        b_grp_total += pv
                    cs = ws.cell(row=ri, column=col2+bw-1, value=b_grp_total if b_grp_total else 0)
                    cs.fill = HDR_BG2; cs.font = mft(FONT_BLACK, True, 8); cs.alignment = right
                    if field=='total': cs.number_format = num_fmt
                    mo_grp_total += b_grp_total
                    col2 += bw
                cm = ws.cell(row=ri, column=col2, value=mo_grp_total if mo_grp_total else 0)
                cm.fill = HDR_BG2; cm.font = mft(FONT_BLACK, True, 9); cm.alignment = right
                if field=='total': cm.number_format = num_fmt
                col2 += 1
            ws.row_dimensions[ri].height = 15
            ri += 1

        left_local = Alignment(horizontal='left', vertical='center')
        current_group_sellers = []
        for s in sellers_list:
            grp = detect_group(s)
            if prev_grp is not None and grp != prev_grp and current_group_sellers:
                write_group_subtotal(ri, prev_grp, current_group_sellers)
                current_group_sellers = []
            gv = grp if grp != prev_grp else ''
            prev_grp = grp
            current_group_sellers.append(s)

            for ci, val in enumerate([gv, s, s], 2):
                c = ws.cell(row=ri, column=ci, value=val)
                c.font = mft(FONT_BLACK if ci>2 else FONT_GRAY, False, 9); c.alignment = left_local

            col2 = col_start
            for mo in months:
                mo_total = 0
                for b in active_brands:
                    bw = brand_widths[b]
                    b_total = 0
                    for pi, plabel in enumerate(brand_products[b]):
                        val = prod_idx.get((s, mo, b, plabel), 0)
                        if _compact and not val: continue
                        c = ws.cell(row=ri, column=col2+pi, value=val if val else 0)
                        c.font = mft(FONT_BLACK, False, 8); c.alignment = right
                        if field=='total': c.number_format = num_fmt
                        b_total += val
                    cs = ws.cell(row=ri, column=col2+bw-1, value=b_total if b_total else 0)
                    cs.font = mft(FONT_BLACK, True, 8); cs.alignment = right
                    if field=='total': cs.number_format = num_fmt
                    mo_total += b_total
                    col2 += bw
                cm = ws.cell(row=ri, column=col2, value=mo_total if mo_total else 0)
                cm.font = mft(FONT_BLACK, True, 9); cm.alignment = right
                if field=='total': cm.number_format = num_fmt
                col2 += 1
            ws.row_dimensions[ri].height = 14
            ri += 1

        if current_group_sellers:
            write_group_subtotal(ri, prev_grp, current_group_sellers)

        # 수정5(동일 적용): 하단 총합계 행
        tot_row = ri
        ws.cell(row=tot_row, column=2, value="총합계")
        ws.merge_cells(start_row=tot_row, start_column=2, end_row=tot_row, end_column=4)
        tc = ws.cell(row=tot_row, column=2)
        tc.fill = HDR_BG2; tc.font = mft(FONT_BLACK, True, 10); tc.alignment = center
        col2 = col_start
        for mo in months:
            mo_grand = 0
            for b in active_brands:
                bw = brand_widths[b]
                b_grand = 0
                for pi, plabel in enumerate(brand_products[b]):
                    pv = sum(prod_idx.get((s, mo, b, plabel), 0) for s in sellers_list)
                    if _compact and not pv: continue
                    c2 = ws.cell(row=tot_row, column=col2+pi, value=pv if pv else 0)
                    c2.fill = HDR_BG2; c2.font = mft(FONT_BLACK, True, 8); c2.alignment = right
                    if field=='total': c2.number_format = num_fmt
                    b_grand += pv
                cs = ws.cell(row=tot_row, column=col2+bw-1, value=b_grand if b_grand else 0)
                cs.fill = HDR_BG2; cs.font = mft(FONT_BLACK, True, 8); cs.alignment = right
                if field=='total': cs.number_format = num_fmt
                mo_grand += b_grand
                col2 += bw
            cm = ws.cell(row=tot_row, column=col2, value=mo_grand if mo_grand else 0)
            cm.fill = HDR_BG2; cm.font = mft(FONT_BLACK, True, 9); cm.alignment = right
            if field=='total': cm.number_format = num_fmt
            col2 += 1
        ws.row_dimensions[tot_row].height = 18

        # 수정6: 안쪽 점선(hair) 테두리 전체 데이터 영역에 적용
        last_col = col_start + len(months)*month_width - 1
        for r_ in range(3, (tot_row+1) if not _compact else 3):
            for c_ in range(2, last_col+1):
                cell = ws.cell(row=r_, column=c_)
                left_s  = dotted if c_ > 2 else None
                right_s = dotted if c_ < last_col else None
                top_s   = dotted if r_ > 3 else None
                bottom_s= dotted if r_ < tot_row else None
                cell.border = _hair_border(left_s, right_s, top_s, bottom_s)

        ws.freeze_panes = get_column_letter(col_start) + '6'
        return ws

    build_sheet(wb, "브랜드별 금액", "total")
    build_sheet(wb, "브랜드별 수량", "qty")

    # ── 시트3: 제품별 상세 ──
    ws3=wb.create_sheet("제품별 상세")
    params2=[f"{year}%"]; conds2=["sale_date LIKE ?","sale_date!=''"]
    if seller: conds2.append("real_seller=?"); params2.append(seller)
    if month:  conds2.append(f"strftime('%m',sale_date)='{month.zfill(2)}'")
    raw_items=[dict(r) for r in conn.execute(f"""
        SELECT item_group,item_name,SUM(quantity) qty,SUM(total) total,COUNT(*) cnt
        FROM sales_data WHERE {' AND '.join(conds2)}
        GROUP BY item_name ORDER BY item_group,total DESC""",params2).fetchall()]

    # 제품별 상세(월별) 데이터 미리 추출 (conn 닫기 전)
    prod_monthly_cache = {}
    for mo in months:
        # 같은 월 조회 결과는 브랜드와 무관하므로 월마다 한 번만 조회해서 재사용한다
        if seller:
            prows = conn.execute("""
                SELECT item_name, SUM(quantity) qty, SUM(total) total
                FROM sales_data
                WHERE sale_date LIKE ? AND item_group NOT IN ('','NULL')
                  AND real_seller=?
                GROUP BY item_name
            """, (f"{year}-{str(mo).zfill(2)}%", seller)).fetchall()
        else:
            prows = conn.execute("""
                SELECT item_name, SUM(quantity) qty, SUM(total) total
                FROM sales_data
                WHERE sale_date LIKE ? AND item_group NOT IN ('','NULL') AND real_seller!=''
                GROUP BY item_name
            """, (f"{year}-{str(mo).zfill(2)}%",)).fetchall()
        for b in BRAND_ORDER:
            if b == '타프토이즈': continue
            prod_monthly_cache[(mo, b)] = prows

    merged={}
    for r in raw_items:
        nn=normalize_item_name(r['item_name']); ng=remap_group(r['item_group'],r['item_name'])
        if not ng or ng=='기타': continue
        key=(ng,nn)
        if key not in merged: merged[key]={'item_group':ng,'item_name':nn,'qty':0,'total':0,'cnt':0}
        merged[key]['qty']+=r['qty'] or 0; merged[key]['total']+=r['total'] or 0; merged[key]['cnt']+=r['cnt'] or 0
    sorted_items=sorted(merged.values(),key=lambda x:(get_group_sort_key(x['item_group']),-x['total']))

    thin3=Side(style='thin',color='E0E0E0')
    bdr3=Border(left=thin3,right=thin3,top=thin3,bottom=thin3)
    ws3.column_dimensions['A'].width = 2.5
    for ci,h in enumerate(['품목그룹','제품명','판매건수','판매수량','합계금액(원)'],2):
        c=ws3.cell(row=2,column=ci,value=h)
        c.fill=mf(GRAY_LIGHT); c.font=mft(FONT_GRAY,True,10); c.alignment=center; c.border=bdr3
    ws3.row_dimensions[2].height=20
    for ri,r in enumerate(sorted_items,3):
        for ci,val in enumerate([r['item_group'],r['item_name'],r['cnt'],r['qty'],r['total']],2):
            c=ws3.cell(row=ri,column=ci,value=val); c.border=bdr3
            if ri%2==1: c.fill=mf("FAFAFA")
            if ci>3: c.alignment=right
            if ci==6 and isinstance(val,int): c.number_format=num_fmt
    for ci in range(2,7):
        col_letter = get_column_letter(ci)
        ml=max((len(str(ws3.cell(r,ci).value or '')) for r in range(2,ws3.max_row+1)),default=8)
        ws3.column_dimensions[col_letter].width=min(ml+3,35)

    # ── 시트4: 월별 브랜드 요약 (세로형 — 출력 최적화) ──
    ws4 = wb.create_sheet("월별 브랜드 요약")
    ws4.column_dimensions['A'].width = 2.5
    ws4.merge_cells("B2:I2")
    c=ws4.cell(row=2,column=2,value=f"※ 거래처별 브랜드 판매수량 및 금액_{month_title_label()}")
    c.fill=mf(WHITE); c.font=mft(FONT_BLACK,True,12); c.alignment=Alignment(horizontal='left',vertical='center')
    ws4.row_dimensions[2].height=22
    m_hdrs=['월','브랜드','판매금액(원)','판매수량','비율(%)','월합계(원)','누계(원)','전달 대비']
    for ci,h in enumerate(m_hdrs,2):
        c=ws4.cell(row=3,column=ci,value=h)
        c.fill=mf(GRAY_LIGHT); c.font=mft(FONT_GRAY,True,10); c.alignment=center; c.border=bdr_left
    ws4.row_dimensions[3].height=20
    ri4=4; cum_m=0
    # 수정5: 제품별 전달 대비 증감률 계산을 위해 이전 달 제품별 매출을 미리 캐시
    prev_month_prod_totals = {}  # {(brand, product_norm): total}
    for mo in months:
        mo_total = sum(idx.get((s,mo,b),{}).get('total',0) for s in sellers_list for b in brands)
        mo_qty   = sum(idx.get((s,mo,b),{}).get('qty',0)   for s in sellers_list for b in brands)
        cum_m += mo_total
        ws4.cell(row=ri4,column=2,value=f"{mo}월").fill=mf(GRAY_LIGHT)
        ws4.cell(row=ri4,column=3,value="전체 합계").fill=mf(GRAY_LIGHT)
        for ci,val in [(4,mo_total),(5,mo_qty),(6,100.0),(7,mo_total),(8,cum_m)]:
            c4=ws4.cell(row=ri4,column=ci,value=val)
            c4.fill=mf(GRAY_LIGHT); c4.font=mft(FONT_GRAY,True,10)
            c4.border=bdr_none; c4.alignment=right
            if ci in (4,7,8): c4.number_format=num_fmt
            if ci==6: c4.number_format='0.0'
        ws4.cell(row=ri4,column=9,value='').fill=mf(GRAY_LIGHT)
        for ci in range(2,4):
            ws4.cell(row=ri4,column=ci).font=mft(FONT_GRAY,True,10)
            ws4.cell(row=ri4,column=ci).border=bdr_left
        ws4.row_dimensions[ri4].height=18; ri4+=1

        # 이번 달 제품별 매출 (다음 달 비교용으로 갱신 예정)
        this_month_prod_totals = {}

        for b in brands:
            bv=sum(idx.get((s,mo,b),{}).get('total',0) for s in sellers_list)
            bq=sum(idx.get((s,mo,b),{}).get('qty',0)   for s in sellers_list)
            if bv==0: continue
            pct_b=round(bv/mo_total*100,1) if mo_total else 0
            ws4.cell(row=ri4,column=2,value=""); ws4.cell(row=ri4,column=3,value=f"  └ {b}")
            ws4.cell(row=ri4,column=3).font=mft(FONT_BLACK,True,9)
            for ci,val in [(4,bv),(5,bq),(6,pct_b),(7,""),(8,"")]:
                c4=ws4.cell(row=ri4,column=ci,value=val); c4.border=bdr_none; c4.alignment=right
                if ci==4 and isinstance(val,int): c4.number_format=num_fmt
                if ci==6: c4.number_format='0.0'
            ws4.row_dimensions[ri4].height=16; ri4+=1

            # 타프토이즈 제외 브랜드: 제품별 상세 추가
            if b != '타프토이즈':
                # 캐시에서 해당 브랜드·월 데이터 사용
                prows = prod_monthly_cache.get((mo, b), [])
                prod_brand = {}
                for pr in prows:
                    if not pr[0]: continue
                    pb = remap_group('', pr[0]) if not pr[0].startswith('[') else remap_group('X', pr[0])
                    if pb != b: continue
                    norm = normalize_item_name(pr[0])
                    if norm not in prod_brand:
                        prod_brand[norm] = {'qty':0,'total':0}
                    prod_brand[norm]['qty']   += pr[1] or 0
                    prod_brand[norm]['total'] += pr[2] or 0
                for pnorm, pvals in sorted(prod_brand.items(), key=lambda x:-x[1]['total']):
                    if pvals['total']==0: continue
                    pname = pnorm.replace('['+b+']','').strip() if '['+b+']' in pnorm else pnorm
                    prod_key = (b, pnorm)
                    this_month_prod_totals[prod_key] = pvals['total']

                    ws4.cell(row=ri4,column=3,value=f"      · {pname}")
                    ws4.cell(row=ri4,column=3).font=mft(FONT_GRAY,False,8)
                    c4=ws4.cell(row=ri4,column=4,value=pvals['total'])
                    c4.font=mft(FONT_GRAY,False,8); c4.border=bdr_none; c4.alignment=right; c4.number_format=num_fmt
                    c4q=ws4.cell(row=ri4,column=5,value=pvals['qty'])
                    c4q.font=mft(FONT_GRAY,False,8); c4q.border=bdr_none; c4q.alignment=right

                    # 수정5: 전달 대비 증감률
                    prev_total = prev_month_prod_totals.get(prod_key)
                    mom_cell = ws4.cell(row=ri4, column=9)
                    if prev_total is None:
                        mom_cell.value = '—'
                        mom_cell.font = mft('999999', False, 8)
                    elif prev_total == 0:
                        mom_cell.value = '신규'
                        mom_cell.font = mft('2563EB', True, 8)
                    else:
                        mom_pct = round((pvals['total'] - prev_total) / prev_total * 100, 1)
                        mom_cell.value = f"{'▲' if mom_pct>=0 else '▼'} {abs(mom_pct)}%"
                        mom_cell.font = mft('16A34A' if mom_pct>=0 else 'DC2626', True, 8)
                    mom_cell.border = bdr_none
                    mom_cell.alignment = right

                    ws4.row_dimensions[ri4].height=13; ri4+=1

        prev_month_prod_totals = this_month_prod_totals
        ws4.row_dimensions[ri4].height=6; ri4+=1
    for ci,ww in enumerate([8,18,16,10,10,16,16,12],2):
        ws4.column_dimensions[get_column_letter(ci)].width=ww

    # 기초 데이터 — 업로드하신 원본 엑셀을 그대로 시트로 재현 (못 나오는 달은 원인과 함께 안내)
    try:
        raw_sheet_names, _raw_info = _restore_raw_data_sheets(
            wb, conn, year, [f"{year}-{month.zfill(2)}"] if month else None, seller)
    except Exception as _re:
        app.logger.error("기초데이터 복원 실패: %r", _re)
        raw_sheet_names = []

    conn.close()

    # 수정1: 시트 순서를 참조 양식과 동일하게 재배열 (있는 시트만 안전하게 재배열 — 없는 시트로 인한 서버 오류 방지)
    _order = ["월별 브랜드 요약", "브랜드별 금액", "브랜드별 수량", "제품별 상세"]
    wb._sheets = [wb[n] for n in _order if n in wb.sheetnames] + [wb[n] for n in raw_sheet_names if n in wb.sheetnames]

    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    fname=f"오프라인_브랜드별정리_{year}{'_'+month+'월' if month else ''}.xlsx"
    return send_file(buf,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True,download_name=fname)


def _display_product_name(item_name):
    """화면/엑셀에 보여줄 제품명 — [브랜드] 태그와 '검수必' 같은 내부 표시는 어디에 있든 걷어내고
    순수 제품명만 남긴다. 예: '검수必[레카로]토론1' → '토론1', '[줄즈]에어2' → '에어2'.
    '페피타'처럼 섀시 모델명(액시언1 등)이 앞에 붙어도 실제 상품명은 그 특별판 자체이므로
    '페피타 한정판'으로 고정해서 보여준다."""
    raw_clean = re.sub(r'검수必\s*', '', (item_name or ''))
    raw_clean = re.sub(r'\[[^\]]+\]', '', raw_clean).strip()
    if '페피타' in raw_clean:
        return '페피타 한정판'
    base = normalize_item_name(item_name or '') or (item_name or '') or '(품목미상)'
    base = re.sub(r'검수必\s*', '', base)
    base = re.sub(r'\[[^\]]+\]', '', base).strip()
    return base or '(품목미상)'


def _promo_product_key(item_name):
    """제품명을 공급율표와 비교할 수 있는 키로 정규화 — 브랜드태그·내부표시·색상 제거하고 공백도 없앤다.
    예: '[줄즈]에어2_모기장&썬커버' → '에어2', '검수必[레카로]토론1' → '토론1'.
    단, '한정판'처럼 소비자가 자체가 다른 특별 변형은 색상 변형과 똑같이 취급하면 안 된다 —
    (예: 에어2_카밍베이지_한정판은 소비자가 960,000원으로 일반 에어2(840,000원)와 다르다)
    그래서 원본 이름에 '한정판' 표시가 있으면 정규화된 키에 그대로 남겨서 별도 제품으로 구분한다.
    '페피타'처럼 특정 섀시(예: 액시언1) 기반이지만 실제로는 별도 상품명으로 판매·공급되는 경우는
    앞에 어떤 모델명이 붙어 있든(예: '액시언1_페피타_한정판') 그 특별판 자체로 고정해서 매칭한다."""
    raw_clean = re.sub(r'검수必\s*', '', (item_name or ''))
    raw_clean = re.sub(r'\[[^\]]+\]', '', raw_clean).strip()
    if '페피타' in raw_clean:
        return '페피타한정판'
    key = _display_product_name(item_name).replace(' ', '')
    if '한정판' in raw_clean and '한정판' not in key:
        key += '한정판'
    return key


def _find_promo_events(date_from='', date_to=''):
    """검색 기간과 겹치는 행사(이벤트) 목록 — 기간을 안 주면 전체 행사를 반환"""
    conn = get_db()
    q = "SELECT id, name, date_start, date_end, note, note_tags, exclude_keywords, exclude_items, terms_note FROM promo_event"
    params = []
    if date_from or date_to:
        q += " WHERE date_start<=? AND date_end>=?"
        params = [date_to or '9999-12-31', date_from or '0000-01-01']
    q += " ORDER BY date_start"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()
    return rows


def _promo_event_tags(ev):
    """행사의 '비고 매칭용 표기' 목록 — note_tags에 등록된 정확한 표기(줄바꿈/쉼표 구분)가 있으면
    그걸 쓰고, 없으면 예전 방식대로 행사 이름 전체를 그대로 쓴다(과거 행사와의 호환용).
    note_tags가 등록된 행사는 '정확히 그 표기가 비고에 포함돼야만' 매칭되므로, 같은 날 겹치는
    다른 행사(다른 브랜드)의 판매건이 날짜만 보고 잘못 섞여 들어가는 일이 없어진다."""
    import re as _re_tags
    raw = (ev.get('note_tags') or '').strip()
    if raw:
        tags = [t.strip() for t in _re_tags.split(r'[\n,]+', raw) if t.strip()]
        if tags:
            return tags
    return [ev['name']] if ev.get('name') else []


def _find_promo_event_for_keyword(keyword):
    """수정사항(제외 브랜드가 자유 키워드 검색에서는 안 먹히던 문제): '행사별 실적' 화면은 보통
    event_id를 넘기지 않고 사람이 직접 타이핑한 키워드로만 검색한다(선택 UI 없이 검색창에 바로
    입력) — 이 경우 행사 관리에서 등록해둔 제외 키워드/제외 브랜드가 전혀 적용되지 않는 버그가
    있었다. 타이핑한 키워드가 등록된 행사의 비고 표기(note_tags) 또는 행사명과 정확히 같으면
    그 행사를 찾아서, event_id로 검색했을 때와 동일하게 제외 조건까지 적용되도록 한다."""
    keyword = (keyword or '').strip()
    if not keyword:
        return None
    kw_norm = re.sub(r'\s+', '', keyword)
    conn = get_db()
    evs = conn.execute("""SELECT id, name, date_start, date_end, note_tags, exclude_keywords,
                                 exclude_items, terms_note FROM promo_event""").fetchall()
    conn.close()
    for ev_row in evs:
        ev = dict(ev_row)
        tags = _promo_event_tags(ev)
        name_norm = re.sub(r'\s+', '', (ev.get('name') or ''))
        tag_norms = [re.sub(r'\s+', '', t) for t in tags]
        if kw_norm == name_norm or kw_norm in tag_norms:
            return ev
    return None


def _promo_event_exclude_keywords(ev):
    """이 행사에 등록된 '제외 키워드' 목록 — 비고에 이 키워드가 들어있으면 태그가 일치해도
    제외한다(예: 다른 행사와 합쳐 표기된 특수 케이스를 수동으로 더 걸러낼 때 사용)."""
    import re as _re_tags
    raw = (ev.get('exclude_keywords') or '').strip()
    if not raw:
        return []
    return [t.strip() for t in _re_tags.split(r'[\n,]+', raw) if t.strip()]


def _promo_event_exclude_items(ev):
    """이 행사에 등록된 '제외 품목(품목그룹)' 목록 — 품목그룹이 여기 해당하면 비고가 일치해도
    제외한다(예: 줄즈/레카로 행사에서 TAFTOYS·보행기처럼 행사 대상이 아닌 품목이 같은 전표의
    비고를 타고 함께 잡히는 문제를 막기 위함)."""
    import re as _re_tags
    raw = (ev.get('exclude_items') or '').strip()
    if not raw:
        return []
    return [t.strip() for t in _re_tags.split(r'[\n,]+', raw) if t.strip()]


def _tag_boundary_ok(ch):
    """경계 문자 ch가 한글/영숫자가 아니면(또는 문자열의 시작/끝이면) True.
    행사 비고 표기가 다른 글자와 붙어있지 않고 독립된 단어로 등장했는지 확인하는 용도."""
    if ch is None:
        return True
    return not (ch.isalnum() or '가' <= ch <= '힣')


def _note_contains_tag(note_text, tag):
    """note_text 안에 tag가 '독립된 표기'로 포함돼 있는지 확인한다 — 단순 부분 문자열 포함(in)과
    달리, tag 앞뒤가 한글/영숫자로 이어붙어 있으면(= 다른 긴 행사명의 일부일 뿐이면) 매칭하지 않는다.
    예: '레카로행사' 태그는 '※레카로행사_베하평택/안전배송'(앞이 구분자 ※)에는 매칭되지만,
    '※줄즈레카로행사_베하청주/안전배송'(앞이 한글 '즈')에는 매칭되지 않는다 — 줄즈레카로행사는
    레카로행사와 다른 행사이기 때문이다."""
    note_text = note_text or ''
    if not tag:
        return False
    start = 0
    while True:
        idx = note_text.find(tag, start)
        if idx == -1:
            return False
        before = note_text[idx - 1] if idx > 0 else None
        after_idx = idx + len(tag)
        after = note_text[after_idx] if after_idx < len(note_text) else None
        if _tag_boundary_ok(before) and _tag_boundary_ok(after):
            return True
        start = idx + 1


def _row_excluded_by_items(item_group, item_name, exclude_items):
    """제외 품목 설정과 비교 — 원본 품목그룹(raw item_group, 예: 'TAFTOYS'·'보행기') 뿐 아니라
    정규화된 브랜드명(remap_group 결과, 예: '줄즈'·'원더폴드'·'타프토이즈')으로도 매칭한다.
    예: '토론 감사제'로 출고됐어도 브랜드가 줄즈/원더폴드/타프토이즈인 건은 빼고 싶다는 식의
    '브랜드 단위' 제외 요청은 item_group이 아니라 브랜드명 기준이라, 둘 다 비교해야 한다."""
    if not exclude_items:
        return False
    if (item_group or '') in exclude_items:
        return True
    brand = remap_group(item_group or '', item_name or '')
    return brand in exclude_items


def _promo_filter_candidate_rows(cand_rows, ev):
    """LIKE로 넓게 가져온 후보 판매건들을, (1) 태그 경계 정확 매칭과 (2) 등록된 제외 키워드/제외
    품목(품목그룹 또는 브랜드명)으로 다시 걸러서 이 행사에 정말 해당하는 건들만 남긴다."""
    tags = _promo_event_tags(ev)
    exclude_kw = _promo_event_exclude_keywords(ev)
    exclude_items = set(_promo_event_exclude_items(ev))
    out = []
    for r in cand_rows:
        note_text = r['note'] or ''
        matched = [t for t in tags if _note_contains_tag(note_text, t)]
        if not matched:
            continue
        # '특별행사'처럼 짧은 표기는, 같은 비고에 '12월특별행사'·'11월 특별행사' 같은 더 구체적인
        # 행사 표기가 있으면 그쪽 행사로만 잡히게 해서 숫자가 이중으로 합쳐지지 않게 한다
        longer = [t for t in _note_event_tokens(note_text)]
        def _swallowed(tag):
            tn = re.sub(r'\s+', '', tag)
            return any(tn != lt and tn in lt for lt in longer)
        if all(_swallowed(t) for t in matched):
            continue
        if exclude_kw and any(kw in note_text for kw in exclude_kw):
            continue
        if _row_excluded_by_items(r['item_group'], r['item_name'], exclude_items):
            continue
        out.append(r)
    return out


_PROMO_BRAND_DETECT_TERMS = {
    '레카로': ['레카로', 'recaro'], '줄즈': ['줄즈', 'joolz'], '원더폴드': ['원더폴드', 'wonderfold'],
    'ABC디자인': ['abc디자인', 'abc design'], '카오스': ['카오스'], '엔픽스': ['엔픽스'],
    '타프토이즈': ['타프토이즈', 'taftoys'],
}


def _detect_brand_from_sheet_text(ws):
    """시트 전체 텍스트에서 알려진 브랜드명(한글 또는 영문 표기)을 찾아본다 — 행사 안내문 엑셀은
    표에 '브랜드' 열이 따로 없고 상단 제목 문구에만(예: '* RECARO 토론 ADAC위너 감사제...') 브랜드가
    적혀 있는 경우가 많아서, 업로드 화면에서 브랜드를 직접 입력하지 않았을 때의 보조 수단으로 쓴다."""
    full_text = ''
    for row in ws.iter_rows():
        for c in row:
            if c.value:
                full_text += str(c.value) + ' '
    low = full_text.lower()
    for brand, terms in _PROMO_BRAND_DETECT_TERMS.items():
        if any(t.lower() in low for t in terms):
            return brand
    return ''


def _parse_qty_threshold(text):
    """'5대 이상'/'10개 이상' 같은 수량 구간 텍스트에서 기준 수량(정수)을 뽑아낸다."""
    m = re.search(r'(\d+)\s*(?:대|개|세트|박스|조)?\s*이상', str(text or ''))
    if m:
        return int(m.group(1))
    m2 = re.search(r'(\d+)', str(text or ''))
    return int(m2.group(1)) if m2 else None


def _tier_summary_note(tiers):
    """저장된 tiers를 '수량별 차등: 5대 이상 60%(798,000원) / 10대 이상 58%(771,400원) / ...'처럼
    사람이 바로 읽을 수 있는 한 줄 비고로 요약한다."""
    if not tiers:
        return ''
    parts = []
    for t in tiers:
        q = t.get('qty')
        label = f"{q}대 이상" if q else '해당구간'
        bits = []
        if t.get('rate') is not None:
            bits.append(f"{t['rate']:.0f}%")
        if t.get('price') is not None:
            bits.append(f"{t['price']:,.0f}원")
        parts.append(f"{label} {'/'.join(bits)}".strip())
    return '수량별 차등: ' + ' · '.join(parts)


def _try_parse_tiered_promo_xlsx(ws, default_brand, save_fn, num_fn, norm_h_fn):
    """'구분'(정상/행사) + '발주수량'(수량 구간) 열이 있고, 공급율·공급가격은 각각 한 열씩만 있는
    (정상/행사가 별도 열이 아니라 '구분' 값으로 행이 나뉘는) 행사 안내문 표를 인식한다.
    같은 제품 안에서 '정상' 행 1개 + 수량구간별 '행사' 행 여러 개로 구성되며, 제품명/구분 칸은
    그 제품의 첫 행에만 채워져 있고 그 아래 이어지는 행들은 비어 있어 "바로 위 값이 이어지는
    행"으로 읽어야 한다. 이 형식이 아니면 0을 반환하고(= 기존 단순 표 인식 로직으로 넘어감),
    인식에 성공하면 저장한 제품(브랜드+제품명) 수를 반환한다."""
    header_row = None
    product_col = category_col = qty_col = rate_col = price_col = note_col = None
    for ri in range(1, min(40, ws.max_row + 1)):
        row_vals = {ci: norm_h_fn(ws.cell(ri, ci).value) for ci in range(1, ws.max_column + 1) if ws.cell(ri, ci).value}
        vals = set(row_vals.values())
        if not any(v in ('제품명', '상품명') for v in vals):
            continue
        if '구분' not in vals or '발주수량' not in vals:
            continue
        pc = next((ci for ci, v in row_vals.items() if v in ('제품명', '상품명')), None)
        cc = next((ci for ci, v in row_vals.items() if v == '구분'), None)
        qc = next((ci for ci, v in row_vals.items() if v == '발주수량'), None)
        for sr in (ri, ri + 1):
            if sr > ws.max_row:
                continue
            sub_vals = {ci: norm_h_fn(ws.cell(sr, ci).value) for ci in range(1, ws.max_column + 1) if ws.cell(sr, ci).value}
            if '공급율' in sub_vals.values() and any(v in ('공급가격', '공급가') for v in sub_vals.values()):
                rc = next(ci for ci, v in sub_vals.items() if v == '공급율')
                prc = next(ci for ci, v in sub_vals.items() if v in ('공급가격', '공급가'))
                nc = next((ci for ci, v in sub_vals.items() if v == '비고'), None) or \
                     next((ci for ci, v in row_vals.items() if v == '비고'), None)
                header_row = sr
                product_col, category_col, qty_col, rate_col, price_col, note_col = pc, cc, qc, rc, prc, nc
                break
        if header_row:
            break
    if not header_row or rate_col is None or price_col is None or product_col is None:
        return 0

    brand = default_brand or _detect_brand_from_sheet_text(ws)
    if not brand:
        return 0

    saved = set()
    pending = None  # {'product','normal_rate','normal_price','tiers':[...],'note'}

    def _flush():
        if pending and pending.get('product') and (pending.get('normal_rate') is not None
                                                     or pending.get('normal_price') is not None
                                                     or pending['tiers']):
            tiers = pending['tiers']
            first_tier = tiers[0] if tiers else {}
            note = pending.get('note') or _tier_summary_note(tiers)
            save_fn(brand, pending['product'], pending.get('normal_rate'), first_tier.get('rate'),
                    pending.get('normal_price'), first_tier.get('price'), note, tiers=tiers or None)
            saved.add(pending['product'])

    last_category = ''
    for ri in range(header_row + 1, ws.max_row + 1):
        product_v = ws.cell(ri, product_col).value
        category_v = ws.cell(ri, category_col).value if category_col else None
        qty_v = ws.cell(ri, qty_col).value if qty_col else None
        rate_v = num_fn(ws.cell(ri, rate_col).value)
        price_v = num_fn(ws.cell(ri, price_col).value)
        note_v = str(ws.cell(ri, note_col).value or '').strip() if note_col else ''

        has_row_data = bool(str(category_v or '').strip()) or bool(str(qty_v or '').strip()) \
            or rate_v is not None or price_v is not None

        if product_v is not None and str(product_v).strip():
            _flush()
            if not has_row_data:
                # 표가 끝나고 각주/안내 문구로 넘어간 것으로 보고 더 이상 읽지 않는다
                # (예: '* 행사기간 내 발주 수량 합산 기준...'처럼 B열에만 텍스트가 있는 각주 줄,
                #  또는 뒤에 이어지는 다른 표의 헤더 '상품명'이 다시 나타나는 경우)
                pending = None
                break
            pending = {'product': str(product_v).strip(), 'tiers': [], 'note': ''}
            last_category = ''

        if pending is None:
            continue
        if category_v is not None and str(category_v).strip():
            last_category = str(category_v).strip()
        if rate_v is None and price_v is None:
            if note_v and not pending['note']:
                pending['note'] = note_v
            continue
        # 공급율 셀이 퍼센트 서식의 소수(예: 0.62)로 저장돼 있으면 62(%)로 환산한다
        if rate_v is not None and rate_v <= 1:
            rate_v = round(rate_v * 100, 2)
        if last_category == '정상':
            pending['normal_rate'] = rate_v
            pending['normal_price'] = price_v
        elif last_category == '행사':
            pending['tiers'].append({'qty': _parse_qty_threshold(qty_v), 'rate': rate_v, 'price': price_v, 'note': note_v})
        if note_v and not pending['note']:
            pending['note'] = note_v
    _flush()
    return len(saved)


def _load_event_rate_map(event_ids):
    """이벤트ID 목록에 속한 공급율 행 전체를 {(event_id, brand, product_key): {...}} 로 로드.
    브랜드별로 등록된 product_key 목록도 같이 반환해서, 정확히 일치하는 게 없을 때
    (예: 세대번호가 붙어 '토론1' vs '토론'처럼 표기가 살짝 다른 경우) 앞부분이 같은 제품으로
    느슨하게 찾아볼 수 있게 한다."""
    if not event_ids: return {}, {}
    conn = get_db()
    placeholders = ','.join('?' * len(event_ids))
    rows = conn.execute(
        f"""SELECT event_id, brand, product_name, normal_rate, event_rate, normal_price, event_price, note
            FROM promo_event_rate WHERE event_id IN ({placeholders})""", event_ids).fetchall()
    conn.close()
    out = {}
    by_brand_keys = {}   # (event_id, brand) -> [product_key, ...]
    for event_id, brand, product_name, normal_rate, event_rate, normal_price, event_price, note in rows:
        pkey = _promo_product_key(product_name)
        out[(event_id, brand, pkey)] = {
            'product_name': product_name, 'normal': normal_rate, 'event': event_rate,
            'normal_price': normal_price, 'event_price': event_price, 'note': note or ''}
        by_brand_keys.setdefault((event_id, brand), []).append(pkey)
    return out, by_brand_keys


def _lookup_promo_rate(rate_map, by_brand_keys, event_id, brand, pkey):
    """제품 키로 공급율표를 찾는다 — 정확히 일치하는 게 없으면, 같은 브랜드 안에서 한쪽이 다른 쪽의
    앞부분과 같은 제품키를 찾아본다(세대번호·표기 차이로 인한 '토론1' vs '토론' 같은 불일치 방지).
    단, '한정판'은 소비자가 자체가 다른 별개 제품이라서 — 한쪽에만 '한정판'이 붙어있으면
    앞부분이 같아도 절대 서로 매칭하지 않는다(예: '액시언1한정판'이 '액시언1'로 잘못 매칭되면 안 됨)."""
    rc = rate_map.get((event_id, brand, pkey))
    if rc: return rc
    if not pkey: return None
    for cand in by_brand_keys.get((event_id, brand), []):
        if not cand: continue
        if cand == pkey: continue
        if ('한정판' in pkey) != ('한정판' in cand):
            continue
        if pkey.startswith(cand) or cand.startswith(pkey):
            return rate_map.get((event_id, brand, cand))
    return None


def _lookup_promo_rate_cross_event(rate_map, by_brand_keys, events, sale_date, brand, pkey):
    """줄레행사(줄즈레카로통합행사)처럼 '통합' 행사 자체에는 제품별 공급가가 따로 등록돼 있지
    않고, 같은 기간의 브랜드 전용 행사(예: ADAC 레카로 특별프로모션, 줄즈 코엑스페어 대응행사)에
    등록돼 있는 경우를 위한 대체 조회. 등록된 모든 행사를 다 뒤져보되, 그 판매일자가 실제로 속하는
    행사(없으면 날짜가 가장 가까운 행사)의 공급가를 우선한다 — 그냥 가장 먼저 찾아지는 걸 쓰면
    훨씬 오래된(예: 추석위크) 행사의 옛날 공급가가, 실제로 그 날짜에 적용 중이던 공급가보다
    먼저 걸려서 틀린 숫자가 나올 수 있다."""
    candidates = []
    for ev in events:
        rc = _lookup_promo_rate(rate_map, by_brand_keys, ev['id'], brand, pkey)
        if rc:
            candidates.append((ev, rc))
    if not candidates:
        return None

    def _dist(ev):
        if ev['date_start'] <= sale_date <= ev['date_end']:
            return (0, 0)
        try:
            sd = datetime.strptime(sale_date, '%Y-%m-%d')
            d0 = abs((sd - datetime.strptime(ev['date_start'], '%Y-%m-%d')).days)
            d1 = abs((sd - datetime.strptime(ev['date_end'], '%Y-%m-%d')).days)
            return (1, min(d0, d1))
        except Exception:
            return (2, 0)

    candidates.sort(key=lambda pair: _dist(pair[0]))
    return candidates[0][1]


def _import_rates_from_work_promotion(event_id, date_start, date_end):
    """매장관리 플랫폼(업무 탭 > 프로모션 캘린더)에 이미 업로드해둔 공급조건 PDF/엑셀의 가격표를
    그대로 가져와서 이 행사의 제품별 공급율표에 채워 넣는다 — 브랜드별로 따로 "행사 관리"에
    재업로드할 필요 없이, 플랫폼에 올려둔 자료를 그대로 활용한다.
    work_promotion.detail_json의 price_table 각 항목은 {product, consumer_price, event_price,
    supply_price, gift} 구조이고, 여기서 supply_price=정상 공급가, event_price=행사 공급가로 본다."""
    conn = get_db()
    rows = conn.execute("""SELECT brand, detail_json FROM work_promotion
        WHERE period_start!='' AND period_end!='' AND period_start<=? AND period_end>=?""",
        (date_end, date_start)).fetchall()
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    imported = 0
    for brand, detail_json in rows:
        try:
            price_table = json.loads(detail_json or '[]')
        except Exception:
            continue
        for entry in price_table:
            product = (entry.get('product') or '').strip()
            normal_price = entry.get('supply_price')
            if not product or normal_price is None:
                continue
            event_price = entry.get('event_price')
            if event_price is None:
                event_price = normal_price
            conn.execute("""INSERT INTO promo_event_rate (event_id, brand, product_name, normal_price, event_price, note, updated_at)
                VALUES (?,?,?,?,?,?,?)
                ON CONFLICT(event_id, brand, product_name) DO UPDATE SET
                normal_price=COALESCE(normal_price, excluded.normal_price),
                event_price=COALESCE(event_price, excluded.event_price),
                updated_at=excluded.updated_at""",
                (event_id, brand or '(미분류)', product, normal_price, event_price,
                 '매장관리 플랫폼에 업로드된 프로모션 자료에서 자동 반영', now))
            imported += 1
    conn.commit(); conn.close()
    return imported


@app.route("/api/promo-events/<int:event_id>/import-from-platform", methods=["POST"])
@login_required
def api_promo_event_import_platform(event_id):
    """이 행사 기간과 겹치는, 플랫폼에 이미 업로드돼 있는 프로모션 가격표를 전부 가져와서 반영한다."""
    conn = get_db()
    ev = conn.execute("SELECT date_start, date_end FROM promo_event WHERE id=?", (event_id,)).fetchone()
    conn.close()
    if not ev:
        return jsonify({'ok': False, 'msg': '행사를 찾을 수 없습니다'}), 404
    imported = _import_rates_from_work_promotion(event_id, ev[0], ev[1])
    if imported == 0:
        return jsonify({'ok': False, 'msg': '겹치는 기간에 플랫폼(업무 탭 > 프로모션 캘린더)에 업로드된 가격표를 찾지 못했어요. 날짜가 이 행사 기간과 겹치는지, 가격표가 포함된 파일인지 확인해주세요.'}), 400
    return jsonify({'ok': True, 'imported': imported})


# ── 줄즈·레카로 동시구매 묶음 할인(공급가 추가 인하) ──
# 기획: 같은 매장이 같은 날짜에 줄즈 유모차와 레카로 카시트를 함께 구매하면, 등록된 공급율표와는
# 별개로 공급가를 추가로 깎아준다. 할인액은 카시트 종류에 따라서만 달라지고(유모차가 신생아용인지
# 휴대용인지는 할인액에 영향 없음) — 신생아카시트(컨버터블카시트)와 묶이면 5만원, 토들러·주니어
# 카시트와 묶이면 3만원. "같은 날짜(또는 같은 거래)에 함께 산 경우만 인정"이라는 조건이 있어서(매장
# ×행사기간 전체를 합산하는 느슨한 매칭은 명확히 거부됨), 매출 테이블엔 영수증/거래 단위 식별자가
# 없으므로 (매장, 판매일자)로 묶어서 "그날 그 매장에서 함께 나간 것"을 거래의 대리 지표로 쓴다.
_COMBO_STROLLER_NEWBORN_PREFIXES = ('데이5', '허브2')   # 신생아유모차
_COMBO_STROLLER_PORTABLE_PREFIXES = ('에어2',)           # 휴대용유모차(에어2/에어2_한정판/에어2 네투시 세트 등)
_COMBO_CARSEAT_NEWBORN_PREFIXES = ('토론1', '제논1')     # 신생아카시트(컨버터블카시트) 모델명
_COMBO_CARSEAT_OTHER_PREFIXES = ('벨릭스', '액시언1')    # 토들러·주니어카시트 모델명
# item_group 값은 보조 판정용 — 실제 기초데이터에 '토들러카시트'가 '토틀러카시트'로 찍히는 등
# 표기가 흔들리는 경우가 있어서(실측 확인됨), 제품명 모델명 매칭을 우선으로 쓴다.
_COMBO_CARSEAT_NEWBORN_GROUPS = ('컨버터블카시트',)
_COMBO_CARSEAT_OTHER_GROUPS = ('토들러카시트', '토틀러카시트', '주니어카시트')
_COMBO_EVENT_TAGS = ('줄레행사', '줄즈레카로행사')         # 줄즈레카로통합행사를 가리키는 두 표기
_COMBO_BONUS_NEWBORN = 50000   # 유모차 + 신생아카시트
_COMBO_BONUS_OTHER = 30000     # 유모차 + 토들러·주니어카시트


def _combo_classify_row(r):
    """줄즈레카로통합행사 묶음할인 판정을 위해 이 매출행이 '유모차'인지 '카시트(종류별)'인지
    분류한다. 둘 다 아니면 None. 제품명 모델명 매칭을 먼저 시도하고(표기 흔들림에 안전),
    그래도 안 잡히면 item_group으로 보조 판정한다."""
    pkey = _promo_product_key(r.get('item_name'))
    if pkey.startswith(_COMBO_STROLLER_NEWBORN_PREFIXES) or pkey.startswith(_COMBO_STROLLER_PORTABLE_PREFIXES):
        return 'stroller'
    if pkey.startswith(_COMBO_CARSEAT_NEWBORN_PREFIXES):
        return 'carseat_newborn'
    if pkey.startswith(_COMBO_CARSEAT_OTHER_PREFIXES):
        return 'carseat_other'
    grp = r.get('item_group') or ''
    if grp in _COMBO_CARSEAT_NEWBORN_GROUPS:
        return 'carseat_newborn'
    if grp in _COMBO_CARSEAT_OTHER_GROUPS:
        return 'carseat_other'
    return None


def _combo_is_direct_ship(buyer):
    """수취인이 실제 고객인지(직송) 판정 — 기초데이터 관례상 수취인란에 'OOO고객님'으로 찍히면
    고객에게 직접 배송된 것이고, 수취인이 매장명 자체(또는 법인명)면 그 매장 재고로 입고된
    것이라 직송이 아니다. 매장재고 판매는 공급가 추가 인하 대상이 아니므로 여기서 걸러낸다."""
    return '고객님' in (buyer or '')


def _compute_promo_combo_bonus(rows, events):
    """'줄즈레카로통합행사' 태그가 붙은 매출행들 중, 같은 매장에서 같은 고객에게 직송으로
    처리된 것들만 모아서(날짜가 달라도 됨 — 수정사항1) 유모차·카시트 수량을 세고 묶음할인을
    계산한다. 매장재고로 입고된 건(수취인이 매장명 자체)은 묶음할인 대상이 아니며, 서로 다른
    고객의 주문은 한 매장이라도 절대 묶이지 않는다 — 수취인(고객명)까지 일치해야 '같은 고객이
    묶음으로 구매'한 것으로 본다.
    행사 '기간'은 등록된 promo_event.date_start~date_end로 별도 제한하지 않는다 — 비고에 찍힌
    태그(예: ※줄레행사_..., ※줄즈레카로행사_...) 자체가 '이 건은 이 행사에 속한다'는 가장 정확한
    표시이고(이 앱의 다른 모든 행사 매칭도 날짜보다 비고 표기를 우선한다), 실제로 등록된 행사
    기간보다 한참 늦게까지 같은 태그로 판매가 찍히는 경우가 흔해서 날짜로 자르면 진짜 묶음구매도
    누락된다. 반환: (매장별 보너스 합계 dict, 상세 리스트)"""
    combo_events = [e for e in events if any(t in _COMBO_EVENT_TAGS for t in _promo_event_tags(e))]
    if not combo_events:
        return {}, []

    buckets = {}  # (store, buyer) -> {'stroller': n, 'carseat_newborn': n, 'carseat_other': n, 'dates': set()}
    for r in rows:
        note_text = r.get('note') or ''
        if not any(_note_contains_tag(note_text, t) for t in _COMBO_EVENT_TAGS):
            continue
        buyer = r.get('buyer') or ''
        if not _combo_is_direct_ship(buyer):
            continue  # 매장재고 입고분 — 할인 대상 아님
        kind = _combo_classify_row(r)
        if kind is None:
            continue
        store = r.get('real_seller') or '(미상)'
        qty = r.get('quantity') or 0
        if not qty:
            continue
        sale_date = r.get('sale_date') or ''
        b = buckets.setdefault((store, buyer), {'stroller': 0, 'carseat_newborn': 0, 'carseat_other': 0, 'dates': set()})
        b[kind] += qty
        if sale_date:
            b['dates'].add(sale_date)

    combo_totals = {}
    combo_detail = []
    for (store, buyer), b in buckets.items():
        stroller = b['stroller']
        if stroller <= 0:
            continue
        pairs_newborn = min(stroller, b['carseat_newborn'])
        pairs_other = min(stroller - pairs_newborn, b['carseat_other'])
        bonus = pairs_newborn * _COMBO_BONUS_NEWBORN + pairs_other * _COMBO_BONUS_OTHER
        if bonus <= 0:
            continue
        combo_totals[store] = combo_totals.get(store, 0) + bonus
        note_parts = []
        if pairs_newborn:
            note_parts.append(f"신생아카시트 묶음 {pairs_newborn}세트×{_COMBO_BONUS_NEWBORN:,}원")
        if pairs_other:
            note_parts.append(f"토들러·주니어카시트 묶음 {pairs_other}세트×{_COMBO_BONUS_OTHER:,}원")
        sorted_dates = sorted(b['dates'])
        if len(sorted_dates) > 1:
            date_label = f"{sorted_dates[0]}~{sorted_dates[-1]}"
        else:
            date_label = sorted_dates[0] if sorted_dates else ''
        combo_detail.append({
            'store': store, 'event_id': None, 'event_name': '줄즈레카로통합행사(동시구매 묶음할인)',
            'brand': '줄즈+레카로', 'product': f"{buyer} 직송 동시구매({date_label})" if date_label else f"{buyer} 직송 동시구매",
            'qty': pairs_newborn + pairs_other, 'paid_total': 0,
            'normal_price': None, 'event_price': None, 'actual_unit_price': None,
            'extra_margin': bonus, 'note': ' + '.join(note_parts) + ' (행사기간 내 같은 고객 직송 묶음구매 기준, 매장재고 제외)',
        })
    return combo_totals, combo_detail


def _compute_promo_margins(rows, date_from='', date_to='', keyword=''):
    """매출 행별로 '실제로 얼마에 공급됐는지'를 정상 공급가격과 직접 비교해서 추가마진을 계산한다.
    행사에 등록된 공급율(%)이나 행사 기준가는 참고용일 뿐, 계산 자체는 오직
    '수량 × (정상 공급가 − 실제 공급단가)' 하나로만 한다 — 이렇게 해야 행사 조건 그대로든,
    매장이 별도로 더(혹은 다르게) 협의받은 단가든 실제로 얼마나 이득을 봤는지 그대로 잡힌다.
    실제 공급단가는 반드시 부가세 포함 금액(판매현황의 '합계'÷수량)으로 계산한다 — iCOUNT의
    '단가' 컬럼은 부가세가 빠진 값이라 그대로 쓰면 정상/행사 공급가(부가세 포함 기준)보다
    통째로 10% 낮게 나와서, 할인이 전혀 없는 제품까지 할인된 것처럼 보이는 문제가 있었다.
    행사 매칭은 우선 그 매출 건의 비고에 행사명이 들어있는지로 판단하고(검색 자체가 이미 비고
    키워드로 걸러진 건들이라 이게 가장 정확함), 비고에 이름이 없으면 행사 기간으로 보조 판단한다.
    반환: (매장별 합계 dict, 매장×브랜드×제품 상세 리스트, 사용된 이벤트 목록)"""
    events = _find_promo_events(date_from, date_to)
    # 수정: '블프'처럼 직접 입력한 키워드가 등록된 어떤 행사(이름·비고 표기)와도 맞지 않는데,
    # 같은 기간에 다른 행사(예: 토론감사제)가 겹쳐 있다는 이유만으로 그 행사의 공급가로 마진을 계산하던 문제.
    # → 키워드와 관련된 등록 행사가 없으면 '(행사 미등록)'으로 따로 잡고 다른 행사를 끌어오지 않는다.
    kw_norm = re.sub(r'\s+', '', (keyword or ''))
    if kw_norm:
        related = []
        for e in _find_promo_events():
            names = [e.get('name') or ''] + _promo_event_tags(e)
            if any(kw_norm in re.sub(r'\s+', '', n) or (len(re.sub(r'\s+', '', n)) >= 3 and re.sub(r'\s+', '', n) in kw_norm) for n in names if n):
                related.append(e)
        if related:
            rel_ids = {e['id'] for e in related}
            events = [e for e in events if e['id'] in rel_ids] or related
        else:
            events = [{'id': -1, 'name': f"{keyword} (행사 미등록)", 'date_start': '0000-01-01', 'date_end': '9999-12-31',
                       'note': '', 'note_tags': '', 'exclude_keywords': '', 'exclude_items': '', 'terms_note': ''}]
    event_ids = [e['id'] for e in events if e['id'] > 0]
    rate_map, by_brand_keys = _load_event_rate_map(event_ids)

    detail = {}   # (store, event_id, brand, product_key) -> {..}
    for r in rows:
        sale_date = r.get('sale_date') or ''
        note_text = r.get('note') or ''
        store = r.get('real_seller') or '(미상)'
        brand = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        pkey = _promo_product_key(r.get('item_name'))
        qty = r.get('quantity') or 0
        total_incl_vat = r.get('total') or 0   # 부가세 포함 합계 — 정상/행사 공급가(부가세 포함)와 같은 기준

        by_tag = [e for e in events if any(_note_contains_tag(note_text, tag) for tag in _promo_event_tags(e))]
        matching_events = by_tag if by_tag else [e for e in events if e['date_start'] <= sale_date <= e['date_end']]
        if not matching_events:
            continue
        for ev in matching_events:
            # 등록된 제외 키워드/제외 품목에 해당하면(예: TAFTOYS·보행기는 줄즈/레카로 행사 대상이
            # 아님) 태그가 일치해도 이 행사의 마진 계산에서 뺀다 — 수정사항2와 동일한 기준.
            exclude_kw = _promo_event_exclude_keywords(ev)
            if exclude_kw and any(kw in note_text for kw in exclude_kw):
                continue
            exclude_items = set(_promo_event_exclude_items(ev))
            if _row_excluded_by_items(r.get('item_group'), r.get('item_name'), exclude_items):
                continue
            is_combo_ev = any(t in _COMBO_EVENT_TAGS for t in _promo_event_tags(ev))
            rc = _lookup_promo_rate(rate_map, by_brand_keys, ev['id'], brand, pkey)
            if rc is None and is_combo_ev:
                # 수정사항1: 줄레행사(통합행사) 자체엔 제품별 공급가가 등록 안 돼 있어도, 같은
                # 기간의 브랜드 전용 행사(ADAC 레카로, 줄즈 코엑스페어 등)에 등록된 공급가를 그대로
                # 가져와서 기본 공급율 할인 마진까지 놓치지 않고 잡는다.
                rc = _lookup_promo_rate_cross_event(rate_map, by_brand_keys, events, sale_date, brand, pkey)
            buyer = r.get('buyer') or ''
            pname = (rc['product_name'] if rc else pkey)
            # 수정사항2: 줄레행사 건은 매장 한 곳에서 여러 고객의 판매가 섞일 수 있어서, 어떤
            # 고객님 구매 때문에 이 마진이 잡혔는지 한눈에 보이도록 제품별이 아니라 고객별로도
            # 쪼개서(같은 제품이라도 고객이 다르면 별도 행) 제품명에 고객명을 함께 적어준다.
            if is_combo_ev and _combo_is_direct_ship(buyer):
                pname = f"{pname} ({buyer} 동시구매)"
            key = (store, ev['id'], brand, pkey, buyer if is_combo_ev else None)
            g = detail.setdefault(key, {'store': store, 'event_id': ev['id'], 'event_name': ev['name'],
                                          'brand': brand, 'product': pname,
                                          'qty': 0, 'paid_total': 0, 'price_qty': {},
                                          'normal_price': rc.get('normal_price') if rc else None,
                                          'event_price': rc.get('event_price') if rc else None,
                                          'note': (rc['note'] if rc else '이 행사의 정상 공급가가 등록돼 있지 않음(등록 필요)')})
            g['qty'] += qty
            g['paid_total'] += total_incl_vat   # 부가세 포함 실제 공급 금액 합 — 매장별 실제 단가 산출용
            if qty:
                per_unit_this_row = round(total_incl_vat / qty)
                g['price_qty'][per_unit_this_row] = g['price_qty'].get(per_unit_this_row, 0) + qty

    detail_list = []
    store_totals = {}
    for g in detail.values():
        margin = None
        actual_unit_price = (g['paid_total'] / g['qty']) if g['qty'] else None
        note = g['note']
        # 매장이 같은 제품을 서로 다른 단가로 여러 건 받은 경우(예: 특가 20개 + 표준가 1개), 평균 하나만
        # 보여주면 "왜 이 숫자냐"고 헷갈릴 수 있어서 실제 단가별 수량을 그대로 풀어서 비고에 적어준다
        price_breakdown = sorted(g['price_qty'].items(), key=lambda x: -x[1])
        mixed_price_note = ''
        if len(price_breakdown) > 1:
            mixed_price_note = ' / '.join(f"{p:,.0f}원×{q}개" for p, q in price_breakdown)
        if g['normal_price'] is not None and actual_unit_price is not None:
            per_unit = g['normal_price'] - actual_unit_price
            margin = round(per_unit * g['qty'])
            pct = round(per_unit / g['normal_price'] * 100, 1) if g['normal_price'] else 0
            if margin > 0:
                note = f"정상가 대비 개당 평균 {per_unit:,.0f}원({pct}%) 할인된 단가로 공급됨"
            elif margin < 0:
                note = f"정상가보다 개당 평균 {abs(per_unit):,.0f}원 더 비싸게 공급됨(확인 필요)"
            else:
                note = "정상가와 동일 — 할인 없음"
            if mixed_price_note:
                note += f" (실제로는 단가가 섞여 있음: {mixed_price_note})"
        g2 = dict(g); g2['extra_margin'] = margin
        g2['actual_unit_price'] = round(actual_unit_price) if actual_unit_price is not None else None
        g2['note'] = note
        detail_list.append(g2)
        if margin:
            store_totals[g['store']] = store_totals.get(g['store'], 0) + margin
    combo_totals, combo_detail = _compute_promo_combo_bonus(rows, events)
    for store, bonus in combo_totals.items():
        store_totals[store] = store_totals.get(store, 0) + bonus
    detail_list.extend(combo_detail)
    # 수정사항2: 매장별로 행이 흩어지지 않고 붙어서 한눈에 보이도록, 매장(그 매장의 총 추가마진이
    # 큰 순) 단위로 먼저 묶고, 같은 매장 안에서는 마진이 큰 행부터 보여준다.
    detail_list.sort(key=lambda x: (-store_totals.get(x['store'], 0), x['store'], -(x['extra_margin'] or 0), x['brand']))
    return store_totals, detail_list, events


@app.route("/api/promo-events")
@login_required
def api_promo_events_list():
    """행사 목록 — 각 행사에 등록된 제품 수도 함께 내려준다"""
    conn = get_db()
    rows = conn.execute("""SELECT e.id, e.name, e.date_start, e.date_end, e.note, e.note_tags,
                                  e.exclude_keywords, e.exclude_items, e.terms_note,
                                  (SELECT COUNT(*) FROM promo_event_rate WHERE event_id=e.id) product_count
                           FROM promo_event e ORDER BY e.date_start DESC""").fetchall()
    conn.close()
    return jsonify({'ok': True, 'events': [dict(r) for r in rows]})


@app.route("/api/promo-events/<int:event_id>/note-tags", methods=["POST"])
@login_required
def api_promo_event_note_tags_save(event_id):
    """행사의 '비고 표기 분류' 저장 — 실제 기초데이터 비고란에 찍히는 정확한 표기를 등록해두면
    (예: 줄즈행사 / 레카로행사 / 줄레행사) 이후 모든 매칭(검색·추가마진 계산·보고서)이 이 표기와
    정확히 일치하는 판매건만 잡는다. 같은 날 겹치는 다른 행사와 절대 섞이지 않도록 하기 위함.
    제외 키워드/제외 품목도 함께 저장한다 — 태그가 일치해도 이 조건에 해당하면 매칭에서 뺀다
    (예: TAFTOYS·보행기처럼 줄즈/레카로 행사 대상이 아닌 품목을 걸러낼 때 사용).
    terms_note(공급가 추가 인하 조건 등 부연 설명)도 함께 저장한다 — 공급율표처럼 딱 떨어지는
    숫자로 등록하기 애매한 조건(예: 두 브랜드 동시구매 시 추가 할인)을 적어두면, 매장별 추가마진이
    왜 이렇게 나왔는지 행사별 판매실적 화면과 다운로드 엑셀에서 그대로 확인할 수 있다."""
    d = request.json or {}
    note_tags = (d.get('note_tags') or '').strip()
    exclude_keywords = (d.get('exclude_keywords') or '').strip()
    exclude_items = (d.get('exclude_items') or '').strip()
    terms_note = (d.get('terms_note') or '').strip()
    conn = get_db()
    ev = conn.execute("SELECT id FROM promo_event WHERE id=?", (event_id,)).fetchone()
    if not ev:
        conn.close()
        return jsonify({'ok': False, 'msg': '행사를 찾을 수 없습니다'}), 404
    conn.execute("UPDATE promo_event SET note_tags=?, exclude_keywords=?, exclude_items=?, terms_note=? WHERE id=?",
                 (note_tags, exclude_keywords, exclude_items, terms_note, event_id))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/promo-events", methods=["POST"])
@login_required
def api_promo_events_create():
    """행사 생성 — body: {name, date_start, date_end, note}"""
    d = request.json or {}
    name = (d.get('name') or '').strip()
    date_start = (d.get('date_start') or '').strip()
    date_end = (d.get('date_end') or '').strip()
    if not name or not date_start or not date_end:
        return jsonify({'ok': False, 'msg': '행사명과 기간(시작~종료)이 필요합니다'}), 400
    conn = get_db()
    conn.execute("INSERT INTO promo_event (name, date_start, date_end, note, created_at) VALUES (?,?,?,?,?)",
                 (name, date_start, date_end, (d.get('note') or '').strip(), datetime.now().strftime('%Y-%m-%d %H:%M')))
    eid = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
    conn.commit(); conn.close()
    return jsonify({'ok': True, 'id': eid})


@app.route("/api/promo-events/<int:event_id>", methods=["DELETE"])
@login_required
def api_promo_events_delete(event_id):
    conn = get_db()
    conn.execute("DELETE FROM promo_event_rate WHERE event_id=?", (event_id,))
    conn.execute("DELETE FROM promo_event WHERE id=?", (event_id,))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/promo-events/<int:event_id>/rates")
@login_required
def api_promo_event_rates_list(event_id):
    conn = get_db()
    rows = conn.execute("""SELECT id, brand, product_name, normal_rate, event_rate, normal_price, event_price, note, tiers
                            FROM promo_event_rate WHERE event_id=? ORDER BY brand, product_name""", (event_id,)).fetchall()
    conn.close()
    out = []
    for r in rows:
        d = dict(r)
        raw_tiers = d.pop('tiers', '') or ''
        try:
            d['tiers'] = json.loads(raw_tiers) if raw_tiers else []
        except Exception:
            d['tiers'] = []
        out.append(d)
    return jsonify({'ok': True, 'rates': out})


@app.route("/api/promo-events/<int:event_id>/missing-products")
@login_required
def api_promo_event_missing_products(event_id):
    """이 행사(비고에 행사명이 찍힌 판매건들) 중, 아직 정상/행사 공급가가 등록되지 않은
    브랜드·제품을 실제 판매수량·매출과 함께 찾아준다 — '분명 파일을 올렸는데 왜 반영이 안 됐지'
    싶을 때, 어떤 제품이 정말 빠져 있는지 바로 확인할 수 있게 하기 위한 기능이다."""
    conn = get_db()
    ev = conn.execute("""SELECT id, name, date_start, date_end, note_tags, exclude_keywords, exclude_items
                          FROM promo_event WHERE id=?""", (event_id,)).fetchone()
    if not ev:
        conn.close()
        return jsonify({'ok': False, 'msg': '행사를 찾을 수 없습니다'}), 404
    ev = dict(ev)
    tags = _promo_event_tags(ev)
    where_clause = " OR ".join(["note LIKE ?"] * len(tags)) or "0"
    cand_rows = conn.execute(f"SELECT real_seller, item_name, item_group, quantity, total, note, sale_date FROM sales_data WHERE {where_clause}",
                              [f"%{t}%" for t in tags]).fetchall()
    rows = _promo_filter_candidate_rows(cand_rows, ev)
    registered = {(r[0], r[1]) for r in conn.execute(
        "SELECT brand, product_name FROM promo_event_rate WHERE event_id=?", (event_id,)).fetchall()}
    registered_keys = {(b, _promo_product_key(p)) for b, p in registered}
    conn.close()

    agg = {}
    for r in rows:
        brand = remap_group(r['item_group'] or '', r['item_name'] or '') or '(미분류)'
        pkey = _promo_product_key(r['item_name'])
        if (brand, pkey) in registered_keys:
            continue
        key = (brand, pkey)
        g = agg.setdefault(key, {'brand': brand, 'product': _display_product_name(r['item_name']), 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0
        g['amount'] += r['total'] or 0
    missing = sorted(agg.values(), key=lambda x: -x['amount'])
    return jsonify({'ok': True, 'event': dict(ev), 'missing': missing})


@app.route("/api/promo-events/<int:event_id>/rates", methods=["POST"])
@login_required
def api_promo_event_rates_save(event_id):
    """제품별 공급율 한 줄 추가/수정 — body: {brand, product_name, normal_rate, event_rate, normal_price,
    event_price, note, tiers}. 공급가격(원)까지 넣어두면 매출액×%가 아니라 수량×(정상가−행사가)로
    더 정확하게 추가마진을 계산한다. tiers(수정사항: 수량별 차등 공급율)는 [{qty, rate, price, note}, ...]
    형태의 리스트 — "5대 이상 60% / 10대 이상 58% / 20대 이상 57%"처럼 주문 수량 구간별로 조건이
    다른 행사를 등록해둘 때 쓴다(생략하면 기존 값을 그대로 둔다)."""
    d = request.json or {}
    brand = (d.get('brand') or '').strip()
    product_name = (d.get('product_name') or '').strip()
    if not brand or not product_name:
        return jsonify({'ok': False, 'msg': '브랜드와 제품명이 필요합니다'}), 400
    def _f(v):
        try: return float(str(v).replace(',', '')) if v not in (None, '') else None
        except Exception: return None
    tiers_in = d.get('tiers')
    tiers_json = None
    if isinstance(tiers_in, list):
        cleaned = []
        for t in tiers_in:
            if not isinstance(t, dict):
                continue
            qty = t.get('qty')
            try: qty = int(qty) if qty not in (None, '') else None
            except Exception: qty = None
            cleaned.append({'qty': qty, 'rate': _f(t.get('rate')), 'price': _f(t.get('price')),
                             'note': str(t.get('note') or '').strip()})
        tiers_json = json.dumps(cleaned, ensure_ascii=False)
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn = get_db()
    conn.execute("""INSERT INTO promo_event_rate
        (event_id, brand, product_name, normal_rate, event_rate, normal_price, event_price, note, tiers, updated_at)
        VALUES (?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(event_id, brand, product_name) DO UPDATE SET
        normal_rate=excluded.normal_rate, event_rate=excluded.event_rate,
        normal_price=excluded.normal_price, event_price=excluded.event_price,
        note=excluded.note, tiers=COALESCE(?, promo_event_rate.tiers), updated_at=excluded.updated_at""",
        (event_id, brand, product_name, _f(d.get('normal_rate')), _f(d.get('event_rate')),
         _f(d.get('normal_price')), _f(d.get('event_price')), (d.get('note') or '').strip(), tiers_json, now,
         tiers_json))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/promo-events/<int:event_id>/rates/<int:rate_id>", methods=["DELETE"])
@login_required
def api_promo_event_rate_delete(event_id, rate_id):
    conn = get_db()
    conn.execute("DELETE FROM promo_event_rate WHERE id=? AND event_id=?", (rate_id, event_id))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/promo-events/<int:event_id>/upload-rates", methods=["POST"])
@login_required
def api_promo_event_rates_upload(event_id):
    """제품별 공급율표를 엑셀 또는 PDF로 일괄 업로드.
    엑셀: 브랜드/제품명/정상공급율/행사공급율/비고 헤더가 있는 표라면 그대로 인식한다.
    PDF: 이 화면들처럼 '상품명 ... 공급율% 공급가 공급율% 공급가' 형태로 정상/행사 조건이 나란히
    적힌 표라면 수치를 추출해본다 — 서버에 PDF 파싱 라이브러리가 없으면 안내 메시지를 보여준다."""
    if 'file' not in request.files:
        return jsonify({'ok': False, 'msg': '파일이 없습니다'}), 400
    f = request.files['file']
    filename = (f.filename or '').lower()
    data = f.read()
    default_brand = (request.form.get('brand') or '').strip()
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    inserted = 0

    def _save(brand, product_name, normal_rate, event_rate, normal_price=None, event_price=None, note='', tiers=None):
        nonlocal inserted
        if not brand or not product_name: return
        tiers_json = json.dumps(tiers, ensure_ascii=False) if tiers else None
        conn2 = get_db()
        conn2.execute("""INSERT INTO promo_event_rate
            (event_id, brand, product_name, normal_rate, event_rate, normal_price, event_price, note, tiers, updated_at)
            VALUES (?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(event_id, brand, product_name) DO UPDATE SET
            normal_rate=excluded.normal_rate, event_rate=excluded.event_rate,
            normal_price=excluded.normal_price, event_price=excluded.event_price,
            note=excluded.note, tiers=COALESCE(?, promo_event_rate.tiers), updated_at=excluded.updated_at""",
            (event_id, brand, product_name, normal_rate, event_rate, normal_price, event_price, note, tiers_json, now,
             tiers_json))
        conn2.commit(); conn2.close()
        inserted += 1

    def _norm_h(s):
        """헤더 셀 텍스트 정규화 — 공백/개행을 모두 없애서 '정상 공급율'/'정상공급율' 같은 표기 차이를 흡수"""
        return re.sub(r'\s+', '', str(s or ''))

    def _num(v):
        if v in (None, ''): return None
        s = re.sub(r'\s+', '', str(v)).replace(',', '').replace('%', '')
        if not s: return None
        try: return float(s)
        except Exception: return None

    if filename.endswith(('.xlsx', '.xls')):
        wb = _load_workbook_resilient(data)
        if wb is None:
            return jsonify({'ok': False, 'msg': '엑셀 파일을 읽을 수 없습니다'}), 400
        ws = wb[wb.sheetnames[0]]

        # 수정사항(수량별 차등 공급율 인식): "구분"(정상/행사) + "발주수량"(수량 구간, 예: '5대 이상')
        # 열이 있고, 공급율·공급가격이 각각 한 열씩만 있는(정상/행사가 별도 열이 아니라 "구분"
        # 행으로 나뉘는) 행사 안내문 표를 먼저 인식해본다. 이런 표는 제품명 칸이 그 제품의
        # 첫 번째 행(보통 '정상' 행)에만 채워져 있고, 같은 제품의 나머지 수량구간(행사) 행들은
        # 제품명 칸이 비어 있어 "바로 위 제품이 이어지는 행"으로 읽어야 한다 — 기존 "제품명/구분
        # 열이 모든 행에 다 채워진" 단순 표만 인식하던 로직으로는 이 형식에서 '정상' 행 하나만
        # 겨우 잡히고 수량구간별 행사 조건은 전부 누락됐었다.
        # 공급가격 등은 수식(예: '=E26*F26')으로 들어있는 경우가 많아, 수식 문자열이 아니라
        # 엑셀이 마지막으로 계산해 캐시해둔 값을 읽도록 data_only=True로 별도 로드해서 사용한다.
        ws_values = None
        try:
            wb_values = _load_workbook_resilient(data, data_only=True)
            if wb_values is not None:
                ws_values = wb_values[ws.title]
        except Exception:
            ws_values = None
        tiered_saved = _try_parse_tiered_promo_xlsx(ws_values or ws, default_brand, _save, _num, _norm_h)
        if tiered_saved:
            return jsonify({'ok': True, 'inserted': inserted,
                             'msg': f'{tiered_saved}개 제품을 수량별 차등 조건과 함께 반영했어요'})

        header_row = None; col_map = {}
        for ri in range(1, min(8, ws.max_row + 1)):
            row_vals = {ci: _norm_h(ws.cell(ri, ci).value) for ci in range(1, ws.max_column + 1) if ws.cell(ri, ci).value}
            if not any(v in ('제품명', '상품명') for v in row_vals.values()):
                continue
            def _find_col(*keys):
                for ci, v in row_vals.items():
                    if v in keys: return ci
                return None
            product_col = _find_col('제품명', '상품명')
            normal_rate_col = _find_col('정상공급율')
            event_rate_col  = _find_col('행사공급율')
            normal_price_col = _find_col('정상공급가', '정상공급가격')
            event_price_col  = _find_col('행사공급가', '행사공급가격')
            # 수정5: "정상공급조건/행사공급조건" 상위 묶음헤더 + 바로 아래 줄의 "공급율/공급가격" 하위헤더로
            # 이뤄진 2단 헤더 표(실제 행사 안내 PDF/엑셀에서 흔히 쓰는 양식)도 인식
            data_start = ri
            if (normal_rate_col is None or event_rate_col is None) and ri + 1 <= ws.max_row:
                sub_vals = {ci: _norm_h(ws.cell(ri + 1, ci).value) for ci in range(1, ws.max_column + 1) if ws.cell(ri + 1, ci).value}
                rate_cols  = sorted(ci for ci, v in sub_vals.items() if v == '공급율')
                price_cols = sorted(ci for ci, v in sub_vals.items() if v in ('공급가', '공급가격'))
                if len(rate_cols) >= 2:
                    normal_rate_col, event_rate_col = rate_cols[0], rate_cols[1]
                    data_start = ri + 1
                if len(price_cols) >= 2:
                    normal_price_col, event_price_col = price_cols[0], price_cols[1]
                    data_start = ri + 1
            header_row = data_start
            col_map = {'brand': _find_col('브랜드'), 'product': product_col,
                       'normal': normal_rate_col, 'event': event_rate_col,
                       'normal_price': normal_price_col, 'event_price': event_price_col,
                       'note': _find_col('비고')}
            break
        if not header_row or not col_map.get('product'):
            return jsonify({'ok': False, 'msg': '엑셀에서 "제품명"(또는 "상품명") 헤더를 찾을 수 없어요. 브랜드/제품명/정상공급율/행사공급율/정상공급가격/행사공급가격/비고 형식으로 올려주세요.'}), 400
        for ri in range(header_row + 1, ws.max_row + 1):
            product = ws.cell(ri, col_map['product']).value
            if not product: continue
            brand = str(ws.cell(ri, col_map['brand']).value or '').strip() if col_map.get('brand') else default_brand
            def _cell_f(ci):
                return _num(ws.cell(ri, ci).value) if ci else None
            _save(brand or default_brand, str(product).strip(), _cell_f(col_map.get('normal')), _cell_f(col_map.get('event')),
                  _cell_f(col_map.get('normal_price')), _cell_f(col_map.get('event_price')),
                  str(ws.cell(ri, col_map['note']).value or '').strip() if col_map.get('note') else '')
        return jsonify({'ok': True, 'inserted': inserted})

    if filename.endswith('.pdf'):
        try:
            import pdfplumber
        except ImportError:
            return jsonify({'ok': False, 'msg': 'PDF 자동 인식 기능을 쓰려면 서버에 pdfplumber 라이브러리 설치가 필요해요(requirements.txt에 pdfplumber 추가). 엑셀(브랜드/제품명/정상공급율/행사공급율/정상공급가격/행사공급가격)로 올려주시거나, 화면에서 직접 입력해주세요.'}), 400

        _PDF_KNOWN_BRANDS = ['줄즈', '레카로', 'ABC디자인', '원더폴드', '카오스', '엔픽스', '타프토이즈']

        def _extract_pdf_rate_rows(pdf_bytes):
            """행사 안내 PDF의 표에서 구분/제품명/정상공급조건(공급율·공급가격)/행사공급조건(공급율·공급가격)/비고를 추출.
            표 헤더가 '정상공급조건/행사공급조건' 묶음헤더 + '공급율/공급가격' 하위헤더의 2단 구조인 경우와,
            한 줄에 바로 '정상공급율/행사공급율'이 있는 1단 구조인 경우를 모두 지원한다.
            (수정5) pdfplumber가 일부 글꼴에서 숫자 중간에 공백을 끼워 추출하는 경우(예: '8 80,000')가 있어
            숫자 파싱 시 공백을 전부 제거한다."""
            rows_out = []
            brand_detected = ''
            with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                full_text = ''.join((p.extract_text() or '') + '\n' for p in pdf.pages)
                for b in _PDF_KNOWN_BRANDS:
                    if b in full_text:
                        brand_detected = b
                        break
                for page in pdf.pages:
                    for table in page.extract_tables():
                        if len(table) < 2:
                            continue
                        header0 = [_norm_h(c) for c in table[0]]
                        if not any('제품명' in h or '상품명' in h for h in header0):
                            continue
                        product_col  = next((i for i, h in enumerate(header0) if '제품명' in h or '상품명' in h), None)
                        category_col = next((i for i, h in enumerate(header0) if h == '구분'), None)
                        note_col     = next((i for i, h in enumerate(header0) if '비고' in h), None)
                        rate_cols  = [i for i, h in enumerate(header0) if '공급율' in h]
                        price_cols = [i for i, h in enumerate(header0) if ('공급가격' in h or h == '공급가')]
                        data_start = 1
                        if len(rate_cols) < 2 and len(table) > 1:
                            header1 = [_norm_h(c) for c in table[1]]
                            rate_cols2  = [i for i, h in enumerate(header1) if '공급율' in h]
                            price_cols2 = [i for i, h in enumerate(header1) if ('공급가격' in h or h == '공급가')]
                            if rate_cols2 or price_cols2:
                                rate_cols, price_cols, data_start = rate_cols2, price_cols2, 2
                        if product_col is None or len(rate_cols) < 2 or len(price_cols) < 2:
                            continue
                        normal_rate_col, event_rate_col   = rate_cols[0], rate_cols[1]
                        normal_price_col, event_price_col = price_cols[0], price_cols[1]
                        last_category = ''
                        for row in table[data_start:]:
                            if product_col >= len(row):
                                continue
                            product = (row[product_col] or '').strip()
                            if not product or product in ('제품명', '상품명'):
                                continue
                            if category_col is not None and category_col < len(row) and (row[category_col] or '').strip():
                                last_category = (row[category_col] or '').strip()
                            def _cell(ci):
                                return row[ci] if ci is not None and ci < len(row) else None
                            rows_out.append({
                                'category': last_category, 'product': product,
                                'normal_rate': _num(_cell(normal_rate_col)), 'event_rate': _num(_cell(event_rate_col)),
                                'normal_price': _num(_cell(normal_price_col)), 'event_price': _num(_cell(event_price_col)),
                                'note': (_cell(note_col) or '').strip() if note_col is not None else '',
                            })
            return rows_out, brand_detected

        try:
            pdf_rows, brand_detected = _extract_pdf_rate_rows(data)
        except Exception as e:
            return jsonify({'ok': False, 'msg': f'PDF를 읽는 중 오류가 났어요: {e}'}), 400

        brand_to_use = default_brand or brand_detected
        for r in pdf_rows:
            _save(brand_to_use, r['product'], r['normal_rate'], r['event_rate'],
                  r['normal_price'], r['event_price'], r['note'])

        if inserted == 0:
            # 표 추출이 실패한 PDF(표 괘선이 없는 등)를 위한 최후 수단 — 텍스트 한 줄에
            # "상품명 소비자가 판매가 행사판매가 정상율% 정상공급가 행사율% 행사공급가"가 그대로 나열된 경우만 인식
            try:
                text = ''
                with pdfplumber.open(io.BytesIO(data)) as pdf:
                    for page in pdf.pages:
                        text += (page.extract_text() or '') + '\n'
                pattern = re.compile(
                    r'^([가-힣A-Za-z0-9_\s]+?)\s+[\d,]+\s+[\d,]+\s+[\d,]+\s+(\d{2,3})%\s+([\d,]+)\s+(\d{2,3})%\s+([\d,]+)', re.M)
                for m in pattern.finditer(text):
                    product = m.group(1).strip()
                    if len(product) < 2 or product in ('상품명', '제품명'): continue
                    normal_price = float(m.group(3).replace(',', ''))
                    event_price = float(m.group(5).replace(',', ''))
                    _save(default_brand or brand_detected, product, float(m.group(2)), float(m.group(4)), normal_price, event_price)
            except Exception:
                pass

        if inserted == 0:
            return jsonify({'ok': False, 'msg': 'PDF에서 표를 자동으로 읽지 못했어요. 화면에서 직접 입력하거나 엑셀로 정리해서 올려주세요.'}), 400
        return jsonify({'ok': True, 'inserted': inserted, 'brand': brand_to_use,
                         'msg': f'{inserted}개 제품을 인식했어요' + (f' (브랜드: {brand_to_use})' if brand_to_use else '') + ' — 수치가 맞는지 꼭 확인해주세요.'})

    return jsonify({'ok': False, 'msg': '엑셀(.xlsx) 또는 PDF 파일만 지원해요'}), 400


# ══════════════════════════════════════════════════════════════════
# 연간 행사 개요 ('행사 및 진열 신청' 탭에 새로 구축) ─ 행사별 실적(promo_event)
# 데이터를 그대로 활용해서, 1~12월 전체 행사를 한눈에 보고 참여율·참여매장을 확인하는 기능.
# ══════════════════════════════════════════════════════════════════

def _promo_event_rows(ev, year=None):
    """행사 기간(date_start~date_end) 안에서, 이 행사의 비고 표기·제외 조건에 맞는 판매건만 가져온다.
    연간 개요/참여매장 현황/연간 엑셀에서 반복해서 쓰는 조회 로직을 한 곳에 모아둔 것."""
    tags = _promo_event_tags(ev)
    if not tags:
        return []
    conn = get_db()
    where_clause = " OR ".join(["note LIKE ?"] * len(tags))
    q = f"""SELECT sale_date, real_seller, item_name, item_group, quantity, total, note
            FROM sales_data WHERE ({where_clause})"""
    params = [f"%{t}%" for t in tags]
    if ev.get('date_start'):
        q += " AND sale_date >= ?"; params.append(ev['date_start'])
    if ev.get('date_end'):
        q += " AND sale_date <= ?"; params.append(ev['date_end'])
    if year:
        q += " AND substr(sale_date,1,4) = ?"; params.append(str(year))
    cand_rows = conn.execute(q, params).fetchall()
    conn.close()
    return _promo_filter_candidate_rows(cand_rows, ev)


def _all_active_store_names():
    """전체 매장 수의 기준 — 거래 종료된 곳을 빼고 '운영중'인 매장만 참여율 분모로 쓴다."""
    conn = get_db()
    names = [r[0] for r in conn.execute("SELECT name FROM branches WHERE status='운영중' ORDER BY name").fetchall()]
    conn.close()
    return names


_PROMO_NAME_SUFFIXES = ['감사제', '프로모션', '이벤트', '런칭전', '런칭', '위크', '특가전', '할인전',
                         '페스티벌', '챌린지', '기획전', '행사']
_PROMO_SPACE_SUFFIXES = ['감사제', '프로모션', '위크']          # "줄즈 감사제"처럼 띄어 쓴 표기도 허용
_PROMO_NAME_RE = re.compile(
    r'(?:\d{1,2}월\s?)?[가-힣A-Za-z0-9]{1,10}(?:\s?(?:' + '|'.join(_PROMO_SPACE_SUFFIXES) + r')|(?:'
    + '|'.join(s_ for s_ in _PROMO_NAME_SUFFIXES if s_ not in _PROMO_SPACE_SUFFIXES) + '))')


def _note_event_tokens(note):
    """비고 한 줄에서 '행사로 보이는 표기'를 모두 뽑는다(공백 제거한 표기, 독립 단어인 것만).
    '11월 특별행사'처럼 월과 띄어 쓴 것도 하나의 표기('11월특별행사')로 본다."""
    out = []
    note = note or ''
    for m in _PROMO_NAME_RE.finditer(note):
        before = note[m.start() - 1] if m.start() > 0 else None
        if not _tag_boundary_ok(before):
            continue
        tok = re.sub(r'\s+', '', m.group(0))
        if tok not in out:
            out.append(tok)
    return out


def _promo_autodetect_candidates(min_count=2, year=None):
    """비고란에서 아직 등록되지 않은 '행사로 보이는' 표기를 전부 찾아, 표기별로 참여 매장(+매장별
    수량·매출)·감지된 기간(첫 등장일~마지막 등장일)까지 집계해서 돌려준다. 수정사항: 이제 사람이
    행사명을 등록하지 않아도 — 기간을 스스로 감지하고, 그 기간에 어떤 매장이 얼마나 참여했는지
    바로 계산해서 돌려주므로, 연간 개요 화면에 등록 없이 바로 올릴 수 있다."""
    conn = get_db()
    existing_evs = [dict(r) for r in conn.execute("SELECT name, note_tags FROM promo_event").fetchall()]
    existing_tags_norm = set()
    for ev in existing_evs:
        for t in _promo_event_tags(ev):
            existing_tags_norm.add(re.sub(r'\s+', '', t))

    rows = conn.execute("""SELECT note, sale_date, real_seller, quantity, total FROM sales_data
                            WHERE note IS NOT NULL AND note!=''""").fetchall()
    conn.close()

    cand = {}
    for r in rows:
        if year and (r['sale_date'] or '')[:4] != str(year):
            continue   # 선택한 연도의 판매건만 집계 (전년도 판매는 제외)
        note = r['note'] or ''
        for tok_norm in _note_event_tokens(note):
            if tok_norm in existing_tags_norm:
                continue
            g = cand.setdefault(tok_norm, {'tag': tok_norm, 'count': 0, 'dates': [], 'store_agg': {}})
            g['count'] += 1
            if r['sale_date']:
                g['dates'].append(r['sale_date'])
            seller = (r['real_seller'] or '').strip()
            if seller:
                sg = g['store_agg'].setdefault(seller, {'qty': 0, 'amount': 0})
                sg['qty'] += r['quantity'] or 0
                sg['amount'] += r['total'] or 0

    total_store_count = len(_all_active_store_names())
    out = []
    for g in cand.values():
        if g['count'] < min_count:
            continue
        dates = sorted(d for d in g['dates'] if d)
        store_cnt = len(g['store_agg'])
        qty = sum(v['qty'] for v in g['store_agg'].values())
        amount = sum(v['amount'] for v in g['store_agg'].values())
        rate = (store_cnt / total_store_count * 100) if total_store_count else 0
        out.append({'tag': g['tag'], 'count': g['count'], 'store_count': store_cnt,
                     'total_store_count': total_store_count, 'participation_rate': round(rate, 1),
                     'qty': qty, 'amount': amount,
                     'date_from': dates[0] if dates else '', 'date_to': dates[-1] if dates else '',
                     'store_agg': g['store_agg']})
    out.sort(key=lambda x: -x['count'])
    return out


@app.route("/api/promo-events/overview")
@login_required
def api_promo_events_overview():
    """연간 행사 개요 — 선택한 연도에 걸쳐있는 모든 등록 행사를, 행사별 참여 매장수·참여율·
    수량·매출과 함께 한 번에 보여준다. '1~12월 진행했던 행사를 일괄적으로 볼 수 있는 전체
    개요'를 위한 화면용 데이터."""
    year = request.args.get('year', '').strip()
    conn = get_db()
    years = [r[0] for r in conn.execute(
        "SELECT DISTINCT substr(date_start,1,4) y FROM promo_event WHERE date_start!='' ORDER BY y DESC").fetchall() if r[0]]
    if not year:
        year = years[0] if years else str(datetime.now().year)
    if year not in years:
        years = sorted(set(years + [year]), reverse=True)
    evs = conn.execute("""SELECT id, name, date_start, date_end, note, note_tags, exclude_keywords,
                                 exclude_items, terms_note FROM promo_event
                           WHERE substr(date_start,1,4)<=? AND substr(date_end,1,4)>=?
                           ORDER BY date_start""", (year, year)).fetchall()
    conn.close()

    total_store_count = len(_all_active_store_names())
    out = []
    for ev_row in evs:
        ev = dict(ev_row)
        rows = _promo_event_rows(ev, year)
        if not rows and (ev['date_start'] or '')[:4] != year:
            continue   # 전년도에 시작했고 올해 판매가 없으면 올해 개요에서는 뺀다
        _dts = sorted(r['sale_date'] for r in rows if r['sale_date'])
        if _dts:   # 기간도 선택 연도 안의 실제 판매 기간으로 표시
            ev['date_start'], ev['date_end'] = _dts[0], _dts[-1]
        store_set = set((r['real_seller'] or '').strip() for r in rows if (r['real_seller'] or '').strip())
        qty = sum(r['quantity'] or 0 for r in rows)
        amount = sum(r['total'] or 0 for r in rows)
        store_cnt = len(store_set)
        rate = (store_cnt / total_store_count * 100) if total_store_count else 0
        out.append({
            'id': ev['id'], 'tag': None, 'registered': True,
            'name': ev['name'], 'date_start': ev['date_start'], 'date_end': ev['date_end'],
            'note': ev.get('note') or '', 'configured': bool((ev.get('note_tags') or '').strip()),
            'store_count': store_cnt, 'total_store_count': total_store_count,
            'participation_rate': round(rate, 1), 'qty': qty, 'amount': amount,
        })

    # 수정사항: 행사명을 일일이 등록하지 않아도, 비고란에서 자동 감지된 표기는 스스로 감지한
    # 기간·참여 매장·참여율과 함께 바로 목록에 올라온다 (등록은 선택사항일 뿐 필수가 아니다)
    for c in _promo_autodetect_candidates(year=year):
        out.append({
            'id': None, 'tag': c['tag'], 'registered': False,
            'name': c['tag'], 'date_start': c['date_from'], 'date_end': c['date_to'],
            'note': '', 'configured': False,
            'store_count': c['store_count'], 'total_store_count': c['total_store_count'],
            'participation_rate': c['participation_rate'], 'qty': c['qty'], 'amount': c['amount'],
        })
    out.sort(key=lambda e: e['date_start'] or '')

    return jsonify({'ok': True, 'year': year, 'years': years or [str(datetime.now().year)],
                     'total_store_count': total_store_count, 'events': out})


@app.route("/api/promo-events/<int:event_id>/participation")
@login_required
def api_promo_event_participation(event_id):
    """행사 하나를 클릭했을 때 — 참여율과 함께, 전체 매장 중 어떤 매장이 참여했고(수량·매출 포함)
    어떤 매장이 아직 참여하지 않았는지 전부 보여준다."""
    conn = get_db()
    ev_row = conn.execute("""SELECT id, name, date_start, date_end, note, note_tags, exclude_keywords,
                                     exclude_items, terms_note FROM promo_event WHERE id=?""", (event_id,)).fetchone()
    if not ev_row:
        conn.close()
        return jsonify({'ok': False, 'msg': '행사를 찾을 수 없습니다'}), 404
    ev = dict(ev_row)
    all_stores = [r[0] for r in conn.execute("SELECT name FROM branches WHERE status='운영중' ORDER BY name").fetchall()]
    conn.close()

    rows = _promo_event_rows(ev, request.args.get('year', '').strip() or None)
    store_agg = {}
    for r in rows:
        s = (r['real_seller'] or '').strip()
        if not s:
            continue
        g = store_agg.setdefault(s, {'store': s, 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0
        g['amount'] += r['total'] or 0

    seen = set(all_stores)
    participants = []
    for s in all_stores:
        if s in store_agg:
            g = store_agg[s]
            participants.append({'store': s, 'participated': True, 'qty': g['qty'], 'amount': g['amount']})
        else:
            participants.append({'store': s, 'participated': False, 'qty': 0, 'amount': 0})
    # 매장 마스터에 등록된 이름과 다르게(가맹점명 표기차 등) 찍힌 판매건도 놓치지 않고 보여준다
    for s, g in store_agg.items():
        if s not in seen:
            participants.append({'store': s, 'participated': True, 'qty': g['qty'], 'amount': g['amount']})

    participants.sort(key=lambda x: (not x['participated'], -x['amount'], x['store']))
    total_cnt = len(all_stores) if all_stores else len(participants)
    participated_cnt = sum(1 for p in participants if p['participated'])

    return jsonify({'ok': True, 'event': ev, 'total_store_count': total_cnt,
                     'participated_count': participated_cnt,
                     'participation_rate': round(participated_cnt / total_cnt * 100, 1) if total_cnt else 0,
                     'participants': participants})


@app.route("/api/promo-events/<int:event_id>", methods=["PUT"])
@login_required
def api_promo_events_update(event_id):
    """행사 수정 — 지금까지 등록/삭제만 가능했던 것을 보완, 이름·기간·비고를 바꿀 수 있게 한다."""
    d = request.json or {}
    name = (d.get('name') or '').strip()
    date_start = (d.get('date_start') or '').strip()
    date_end = (d.get('date_end') or '').strip()
    if not name or not date_start or not date_end:
        return jsonify({'ok': False, 'msg': '행사명과 기간(시작~종료)이 필요합니다'}), 400
    conn = get_db()
    ev = conn.execute("SELECT id FROM promo_event WHERE id=?", (event_id,)).fetchone()
    if not ev:
        conn.close()
        return jsonify({'ok': False, 'msg': '행사를 찾을 수 없습니다'}), 404
    conn.execute("UPDATE promo_event SET name=?, date_start=?, date_end=?, note=? WHERE id=?",
                 (name, date_start, date_end, (d.get('note') or '').strip(), event_id))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/promo-events/auto-detect")
@login_required
def api_promo_events_autodetect():
    """기초데이터 비고란에서 아직 등록되지 않은 '행사로 보이는' 표기를 찾아 제안한다 — 토론감사제/
    ADAC감사제/줄즈감사제/특별프로모션/줄레행사처럼 비고에 행사명이 함께 적혀있는 패턴(…감사제,
    …프로모션, …행사 등)을 모아 등장 빈도·자동 감지된 기간·참여 매장수·참여율까지 바로 계산해서
    보여준다. 수정사항: 행사를 등록하지 않아도 이 목록(과 연간 개요 화면)에서 바로 참여 현황을
    확인할 수 있으므로, 등록은 더 세밀한 제외 조건을 걸고 싶을 때만 선택적으로 하면 된다."""
    cands = _promo_autodetect_candidates()
    suggestions = [{k: v for k, v in c.items() if k != 'store_agg'} for c in cands[:40]]
    return jsonify({'ok': True, 'suggestions': suggestions})


@app.route("/api/promo-events/tag-participation")
@login_required
def api_promo_tag_participation():
    """등록하지 않은(자동 감지된) 행사 표기 하나를 클릭했을 때 — 행사 등록 없이도 참여율과
    매장별 참여 현황을 바로 보여준다. '행사별 실적'에 등록된 비고 표기와 똑같이, tag가 비고에
    독립된 표기로 들어간 판매건만 정확히 매칭한다(다른 긴 표기의 일부로 붙어있는 경우는 제외)."""
    tag = request.args.get('tag', '').strip()
    if not tag:
        return jsonify({'ok': False, 'msg': '행사 표기가 필요합니다'}), 400
    conn = get_db()
    _yr = request.args.get('year', '').strip()
    _kw = re.sub(r'\s+', '', tag)
    cand_rows = conn.execute(
        "SELECT sale_date, real_seller, quantity, total, note FROM sales_data WHERE note IS NOT NULL AND note!=''"
        + (" AND substr(sale_date,1,4)=?" if _yr else ""), ((_yr,) if _yr else ())).fetchall()
    all_stores = [r[0] for r in conn.execute("SELECT name FROM branches WHERE status='운영중' ORDER BY name").fetchall()]
    conn.close()

    rows = [r for r in cand_rows if _kw in _note_event_tokens(r['note'] or '')]
    store_agg = {}
    dates = []
    for r in rows:
        if r['sale_date']:
            dates.append(r['sale_date'])
        s = (r['real_seller'] or '').strip()
        if not s:
            continue
        g = store_agg.setdefault(s, {'store': s, 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0
        g['amount'] += r['total'] or 0

    seen = set(all_stores)
    participants = []
    for s in all_stores:
        if s in store_agg:
            g = store_agg[s]
            participants.append({'store': s, 'participated': True, 'qty': g['qty'], 'amount': g['amount']})
        else:
            participants.append({'store': s, 'participated': False, 'qty': 0, 'amount': 0})
    for s, g in store_agg.items():
        if s not in seen:
            participants.append({'store': s, 'participated': True, 'qty': g['qty'], 'amount': g['amount']})

    participants.sort(key=lambda x: (not x['participated'], -x['amount'], x['store']))
    total_cnt = len(all_stores) if all_stores else len(participants)
    participated_cnt = sum(1 for p in participants if p['participated'])
    dates = sorted(d for d in dates if d)

    return jsonify({'ok': True,
                     'event': {'name': tag, 'date_start': dates[0] if dates else '', 'date_end': dates[-1] if dates else ''},
                     'total_store_count': total_cnt, 'participated_count': participated_cnt,
                     'participation_rate': round(participated_cnt / total_cnt * 100, 1) if total_cnt else 0,
                     'participants': participants})


def _promo_store_participation(year, min_stores=3, include_auto=True, gold=None, silver=None):
    """연도별 매장 × 행사 참여 집계 — 등록 행사 + (선택) 비고란 자동 감지 행사를 같은 기준으로 모은다.
    min_stores 미만의 매장만 참여한 표기(오타·1회성 메모)는 행사로 세지 않는다.
    반환: dict(events=[...], stores=[...], gold=N, silver=N, total_store_count=N)"""
    conn = get_db()
    evs = [dict(r) for r in conn.execute(
        """SELECT id, name, date_start, date_end, note_tags, exclude_keywords, exclude_items, terms_note
           FROM promo_event WHERE substr(date_start,1,4)<=? AND substr(date_end,1,4)>=?
           ORDER BY date_start""", (year, year)).fetchall()]
    all_stores = [r[0] for r in conn.execute(
        "SELECT name FROM branches WHERE status='운영중' ORDER BY name").fetchall()]
    conn.close()

    events = []   # {name, date_start, date_end, registered, store_agg}
    for ev in evs:
        agg = {}
        for r in _promo_event_rows(ev, year):
            st = (r['real_seller'] or '').strip()
            if not st:
                continue
            g = agg.setdefault(st, {'qty': 0, 'amount': 0, 'last': ''})
            g['qty'] += r['quantity'] or 0
            g['amount'] += r['total'] or 0
            g['last'] = max(g['last'], r['sale_date'] or '')
        events.append({'name': ev['name'], 'date_start': ev['date_start'], 'date_end': ev['date_end'],
                       'registered': True, 'store_agg': agg})
    if include_auto:
        for c in _promo_autodetect_candidates(year=year):
            events.append({'name': c['tag'], 'date_start': c['date_from'], 'date_end': c['date_to'],
                           'registered': False,
                           'store_agg': {k: {'qty': v['qty'], 'amount': v['amount'], 'last': c['date_to']}
                                         for k, v in c['store_agg'].items()}})
    events = [e for e in events if len(e['store_agg']) >= max(1, min_stores)]
    events.sort(key=lambda e: (e['date_start'] or '', e['name']))

    n_ev = len(events)
    if gold is None:
        gold = max(1, -(-n_ev * 6 // 10))      # 행사의 60% 이상 참여
    if silver is None:
        silver = max(1, -(-n_ev * 3 // 10))    # 30% 이상 참여
    names = list(all_stores)
    seen = set(names)
    for e in events:
        for st in e['store_agg']:
            if st not in seen:
                seen.add(st); names.append(st)
    stores = []
    for st in names:
        joined = [(e['name'], e['store_agg'][st]) for e in events if st in e['store_agg']]
        cnt = len(joined)
        stores.append({
            'store': st, 'count': cnt,
            'rate': round(cnt / n_ev * 100, 1) if n_ev else 0,
            'qty': sum(j[1]['qty'] for j in joined), 'amount': sum(j[1]['amount'] for j in joined),
            'last_date': max([j[1]['last'] for j in joined] or ['']),
            'events': [j[0] for j in joined],
            'tier': '골드' if cnt >= gold else ('실버' if cnt >= silver else ('일반' if cnt else '미참여')),
        })
    stores.sort(key=lambda x: (-x['count'], -x['amount'], x['store']))
    for i, x in enumerate(stores, 1):
        x['rank'] = i
    return {'events': events, 'stores': stores, 'gold': gold, 'silver': silver,
            'total_store_count': len(all_stores), 'event_count': n_ev}


def _promo_ranking_args():
    year = request.args.get('year', '').strip() or str(datetime.now().year)
    ms = request.args.get('min_stores', type=int)
    return dict(year=year,
                min_stores=3 if ms is None else ms,
                include_auto=request.args.get('include_auto', '1') != '0',
                gold=request.args.get('gold', type=int),
                silver=request.args.get('silver', type=int))


@app.route("/api/promo-events/store-ranking")
@login_required
def api_promo_store_ranking():
    """매장별 행사 참여 랭킹 — 연도 안에서 매장이 몇 개 행사에 참여했는지, 어떤 행사였는지."""
    d = _promo_store_participation(**_promo_ranking_args())
    return jsonify({'ok': True, 'year': _promo_ranking_args()['year'], 'gold': d['gold'], 'silver': d['silver'],
                    'event_count': d['event_count'], 'total_store_count': d['total_store_count'],
                    'events': [dict(name=e['name'], date_start=e['date_start'], date_end=e['date_end'],
                                    registered=e['registered'], store_count=len(e['store_agg']))
                               for e in d['events']],
                    'stores': d['stores']})


@app.route("/api/export/xlsx/promo-store-ranking")
@login_required
def export_xlsx_promo_store_ranking():
    """매장별 행사 참여 엑셀 — 1시트 매장 랭킹(등급·참여 행사 목록), 2시트 매장×행사 참여 매트릭스."""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter as GL
    args = _promo_ranking_args()
    d = _promo_store_participation(**args)
    FN = '맑은 고딕'
    thin = Side(style='thin', color='BFBFBF'); bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill('solid', fgColor='F2F2F2')
    wb = openpyxl.Workbook()

    def head(ws, row, vals, start=2):
        for i, v in enumerate(vals):
            c = ws.cell(row=row, column=start + i, value=v)
            c.font = Font(name=FN, size=9, bold=True); c.fill = hdr_fill; c.border = bd
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws = wb.active; ws.title = '매장별 행사 참여'
    ws.sheet_view.showGridLines = False
    ws.cell(row=2, column=2, value=f"{args['year']}년 매장별 행사 참여 현황").font = Font(name=FN, size=16, bold=True)
    ws.cell(row=3, column=2, value=(f"집계 행사 {d['event_count']}개  ·  골드 {d['gold']}회 이상  ·  실버 {d['silver']}회 이상"
                                     f"  ·  행사당 최소 {args['min_stores']}개 매장 참여 기준")).font = Font(name=FN, size=10)
    head(ws, 5, ['순위', '매장명', '등급', '참여 행사수', '참여율', '판매수량', '판매금액', '마지막 참여일', '참여 행사'])
    tier_fill = {'골드': 'FFF2CC', '실버': 'EDEDED'}
    r = 6
    for x in d['stores']:
        vals = [x['rank'], x['store'], x['tier'], x['count'], x['rate'] / 100, x['qty'], x['amount'],
                x['last_date'], ', '.join(x['events'])]
        for i, v in enumerate(vals):
            c = ws.cell(row=r, column=2 + i, value=v)
            c.font = Font(name=FN, size=9, bold=(i == 2 and x['tier'] == '골드')); c.border = bd
            c.alignment = Alignment(horizontal='left' if i in (1, 8) else 'center' if i in (0, 2, 3, 4, 7) else 'right',
                                    vertical='center', wrap_text=(i == 8))
            if i == 4: c.number_format = '0.0%'
            if i in (5, 6): c.number_format = '#,##0'
            if i == 2 and x['tier'] in tier_fill:
                c.fill = PatternFill('solid', fgColor=tier_fill[x['tier']])
        if x['events']:
            ws.row_dimensions[r].height = max(18, 12.5 * (1 + len(', '.join(x['events'])) // 70))
        r += 1
    for col, w in zip('BCDEFGHIJ', (7, 24, 8, 11, 9, 11, 14, 13, 70)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'D6'

    ws2 = wb.create_sheet('매장×행사 매트릭스')
    ws2.sheet_view.showGridLines = False
    head(ws2, 2, ['매장명', '참여 행사수'] + [e['name'] for e in d['events']])
    ws2.row_dimensions[2].height = 42
    for ri, x in enumerate(d['stores'], 3):
        for ci, v in enumerate([x['store'], x['count']], 2):
            c = ws2.cell(row=ri, column=ci, value=v); c.font = Font(name=FN, size=9); c.border = bd
            c.alignment = Alignment(horizontal='left' if ci == 2 else 'center', vertical='center')
        for j, e in enumerate(d['events']):
            c = ws2.cell(row=ri, column=4 + j, value=('O' if x['store'] in e['store_agg'] else None))
            c.font = Font(name=FN, size=9); c.border = bd; c.alignment = Alignment(horizontal='center')
    ws2.column_dimensions['B'].width = 24; ws2.column_dimensions['C'].width = 11
    for j in range(len(d['events'])):
        ws2.column_dimensions[GL(4 + j)].width = 11
    ws2.freeze_panes = 'D3'

    bio = io.BytesIO(); wb.save(bio); bio.seek(0)
    return send_file(bio, as_attachment=True, download_name=f"{args['year']}_매장별_행사참여.xlsx",
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ══════════════════════════════════════════════════════════════
# AI 대화 — 유아용품 지식 베이스(검증된 사실만) + 음성 대화
# ══════════════════════════════════════════════════════════════
AI_KB_CATEGORIES = ['유모차', '카시트', '식탁의자', '웨건', '아기띠', '보행기', '밸런스바이크', '기타 육아용품', '발달·안전 일반']
AI_MODEL = os.environ.get('AI_CHAT_MODEL', 'claude-sonnet-4-6')


def _kb_db():
    conn = get_db()
    conn.execute("""CREATE TABLE IF NOT EXISTS kb_facts(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        category TEXT DEFAULT '', brand TEXT DEFAULT '', product TEXT DEFAULT '', topic TEXT DEFAULT '',
        fact TEXT NOT NULL, source_name TEXT DEFAULT '', source_url TEXT DEFAULT '',
        status TEXT DEFAULT 'pending',      -- verified(확인됨) / pending(검토 대기) / rejected
        origin TEXT DEFAULT 'manual',       -- manual / upload / web
        created_at TEXT DEFAULT CURRENT_TIMESTAMP, created_by TEXT DEFAULT '')""")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_kb_status ON kb_facts(status, category)")
    return conn


def _kb_tokens(text):
    toks = {}
    for w in re.findall(r'[가-힣A-Za-z0-9]+', (text or '').lower()):
        if len(w) >= 2 or w in ('t', 'z', 'g', 'e'):   # 모델명 한 글자(예: 시로나 T)
            toks[w] = max(toks.get(w, 0), len(w))
            if re.search(r'[가-힣]', w):
                for i in range(len(w) - 1):
                    toks.setdefault(w[i:i + 2], 2)
    return toks


_KB_INTENTS = [   # (질문에 나오는 말, 사실의 주제/내용에서 찾을 말)
    (('몇 살', '몇살', '연령', '나이', '개월', '언제부터', '언제까지'), ('연령', '개월', '나이', '신장·체중')),
    (('무게', '몇 키로', '몇kg', '가벼', '무거'), ('무게', '중량', 'kg')),
    (('체중', '몸무게', '키 ', '신장'), ('체중', '몸무게', '신장', 'kg', 'cm')),
    (('인증', '규격', '안전', 'kc', 'r129', 'r44', '아이사이즈', 'i-size', '법', '의무', '과태료'), ('인증', '규격', '안전', 'kc', 'r129', 'r44', 'i-size', '법', '의무', '과태료')),
    (('가격', '얼마', '소비자가', '공급'), ('가격', '원')),
    (('크기', '사이즈', '접', '폴딩', '부피', '치수'), ('크기', '사이즈', '접', '폴딩', '치수', 'cm')),
    (('세탁', '세척', '관리', '청소'), ('세탁', '세척', '관리', '청소')),
    (('방향', '회전', '역방향', '정방향', '리어', '포워드', '앞보기', '뒤보기', '앞을 보', '뒤를 보'), ('방향', '회전', '역방향', '정방향', '앞보기', '뒤보기')),
    (('설치', '고정', '아이소픽스', 'isofix'), ('설치', '고정', 'isofix', '아이소픽스')),
    (('장점', '특장점', '좋은 점', '좋은점', '강점', '특징'), ('특장점', '장점', '특징')),
    (('단점', '아쉬운', '약점', '불편', '문제점', '별로'), ('단점', '아쉬운')),
    (('수납', '바구니', '짐'), ('수납', '바구니')),
]


def _kb_intents(q):
    ql = (q or '').lower()
    return [marks for trig, marks in _KB_INTENTS if any(t in ql for t in trig)]


def _kb_search(question, limit=10, status='verified', intent_q=None):
    toks = _kb_tokens(question)
    if not toks:
        return []
    intents = _kb_intents(intent_q if intent_q is not None else question)
    conn = _kb_db()
    rows = [dict(r) for r in conn.execute("SELECT * FROM kb_facts WHERE status=?", (status,)).fetchall()]
    conn.close()
    scored = []
    for r in rows:
        head = f"{r['category']} {r['brand']} {r['product']} {r['topic']}".lower()
        body = (r['fact'] or '').lower()
        sc = 0
        for t, wgt in toks.items():
            if t in head:
                sc += wgt * 3
            if t in body:
                sc += wgt
        if sc:
            tp = (r['topic'] or '').lower()
            for marks in intents:
                if any(m in tp for m in marks):
                    sc += 25
                elif any(m in body for m in marks):
                    sc += 6
            scored.append((sc, r))
    scored.sort(key=lambda x: -x[0])
    # 일반어(카시트·유모차·추천 등)만 겹치는 건 관련 없는 정보다 — 브랜드/제품/규격 같은 구체어가 하나라도 맞아야 한다
    specific = _kb_specific_words(question)
    if specific:
        scored = [(sc, r) for sc, r in scored
                  if any(w in f"{r['category']} {r['brand']} {r['product']} {r['topic']} {r['fact']}".lower() for w in specific)]
    return [r for _, r in scored[:limit]]


_KB_GENERIC = set(AI_KB_CATEGORIES) | {'추천', '제품', '가격', '비교', '차이', '장점', '단점', '뭐야', '알려줘', '어때',
                                       '어떤', '무엇', '사용', '아기', '아이', '유아', '신생아', '브랜드', '모델', '종류',
                                       '질문', '설명', '대해', '관련', '정도', '얼마', '몇살', '언제', '어디', '기준',
                                       '몇 살', '연령', '나이', '개월', '무게', '체중', '몸무게', '인증', '규격', '안전', '크기',
                                       '사이즈', '세탁', '세척', '관리', '청소', '설치', '고정', '방향', '회전', '가벼',
                                       '무거', '알려', '말해', '해줘', '어때요', '있어', '되나', '가능', '써요', '쓰나'}


def _kb_specific_words(q):
    out = []
    for w in re.findall(r'[가-힣A-Za-z0-9]+', (q or '').lower()):
        stems = [w]                      # 조사를 뗀 형태를 우선한다 (항상 같은 순서로)
        if len(w) > 3 and w[-2:] in ('에서', '으로', '이랑', '하고', '이야', '인데', '까지', '부터'):
            stems.insert(0, w[:-2])
        if len(w) > 2 and w[-1] in '은는이가을를의에도로와과요야죠':
            stems.insert(0, w[:-1])
        for st in stems:
            if (len(st) >= 2 and not re.fullmatch(r'\d+', st)
                    and not any(g in st and len(st) - len(g) <= 3 for g in _KB_GENERIC)):
                out.append(st); break
    return out


def _claude_call(system, messages, web_search=0, max_tokens=700, timeout=60):
    """Claude API 호출. 반환: (텍스트, [출처 url...]) — 키가 없으면 (None, [])"""
    api_key = os.environ.get('ANTHROPIC_API_KEY', '')
    if not api_key:
        return None, []
    import requests
    body = {"model": AI_MODEL, "max_tokens": max_tokens, "system": system, "messages": messages}
    if web_search:
        body["tools"] = [{"type": "web_search_20250305", "name": "web_search", "max_uses": web_search}]
    resp = requests.post("https://api.anthropic.com/v1/messages",
                         headers={"x-api-key": api_key, "anthropic-version": "2023-06-01",
                                  "content-type": "application/json"}, json=body, timeout=timeout)
    if resp.status_code != 200:
        raise RuntimeError(f"AI 응답 오류({resp.status_code}): {resp.text[:200]}")
    data = resp.json()
    text, urls = [], []
    for b in data.get('content', []):
        if b.get('type') == 'text':
            text.append(b.get('text', ''))
        elif b.get('type') == 'web_search_tool_result' and isinstance(b.get('content'), list):
            for it in b['content']:
                if it.get('url') and it['url'] not in urls:
                    urls.append(it['url'])
    return ''.join(text).strip(), urls


_AI_CHAT_SYSTEM = """당신은 유모차·카시트·식탁의자·웨건·아기띠·보행기·밸런스바이크 등 유아용품 전문 상담 AI입니다.
사용자는 엔픽스(레카로·줄즈·원더폴드·카오스·ABC디자인·타프토이즈 유통) 영업 담당자이며 운전 중에 음성으로 질문합니다.

[절대 규칙 — 사실만]
1. 아래 <확인된 지식>에 있는 내용은 '확인된 자료'입니다. 그 범위 안에서 우선 답하세요.
2. 지식에 없는 내용은 추측하거나 기억에 의존해 수치·규격·가격·출시연도를 지어내지 마세요. 웹 검색이 켜져 있으면 검색해서 근거가 확인된 것만 말하고, 검색이 꺼져 있거나 확인되지 않으면 "확인된 정보가 없습니다"라고 말하세요.
3. 확인된 자료 기준인지, 웹 검색 결과인지, 일반적으로 알려진 내용인지 한마디로 구분해 알려주세요. 서로 다른 자료가 충돌하면 충돌한다고 말하세요.
4. 안전 규격·법규·사용 연령/체중 기준은 특히 보수적으로, 제조사 공식 자료 확인을 권하세요.

[말하기 방식 — 음성으로 읽힙니다]
- 한국어 구어체로 2~4문장, 핵심부터. 마크다운·목록·특수기호·이모지 금지.
- 숫자와 단위는 읽기 쉽게 풀어서 쓰세요.
- 더 자세히 말해 달라고 하면 그때 길게 설명하세요."""


def _kb_heads():
    conn = _kb_db()
    rows = conn.execute("SELECT DISTINCT brand, product FROM kb_facts WHERE status='verified'").fetchall()
    conn.close()
    return [f"{r[0]} {r[1]}".lower() for r in rows]


def _kb_free_answer(q, d):
    """저장된 '확인됨' 지식만으로 답한다 — AI 호출 없음(0원). 이어서 묻는 질문은 직전 질문의 대상을 이어받는다."""
    skip = int(d.get('skip') or 0)
    hist = [h for h in (d.get('history') or []) if h.get('role') == 'user' and h.get('content')]
    heads = _kb_heads()
    def _ents(text):
        return [w for w in _kb_specific_words(text) if any(w in h for h in heads)]
    ents = _ents(q)
    ctx = q
    if not ents and hist:       # "접은 크기는?"처럼 대상이 생략된 질문 → 직전 질문의 대상을 이어받는다
        ents = _ents(hist[-1]['content'])
        if ents:
            ctx = hist[-1]['content'] + ' ' + q
    # 에어2·W5처럼 숫자가 붙은 모델명을 물었는데 저장된 제품에 없으면, 비슷한 다른 제품으로 답하지 않는다
    unknown_model = [w for w in _kb_specific_words(q) if re.search(r'\d', w) and not re.match(r'^(r|ece|un|en)\d', w)
                     and not any(w in h for h in heads)]
    # 브랜드 바로 뒤에 저장되지 않은 이름(예: '레카로 제논')이 오면 같은 브랜드의 다른 제품으로 답하지 않는다
    words = re.findall(r'[가-힣A-Za-z0-9.]+', q.lower())
    conn = _kb_db()
    corpus = ' '.join(f"{r[0]} {r[1]} {r[2]}" for r in conn.execute(
        "SELECT topic, fact, product FROM kb_facts WHERE status='verified'").fetchall()).lower()
    brands = {r[0].lower() for r in conn.execute("SELECT DISTINCT brand FROM kb_facts WHERE status='verified' AND brand!=''").fetchall()}
    conn.close()
    for i, w in enumerate(words[:-1]):
        w0 = w.rstrip('은는이가을를의에도')
        if w0 in brands:
            nw = words[i + 1]
            nstems = {nw, nw.rstrip('은는이가을를의에도')}
            if (len(nw) >= 2 and not any(n in _KB_GENERIC or any(g in n and len(n) - len(g) <= 3 for g in _KB_GENERIC) for n in nstems)
                    and not any(n in corpus for n in nstems) and not _kb_intents(nw)):
                unknown_model = unknown_model or [nw]
    if not unknown_model and not ents:
        # 브랜드·제품이 저장돼 있지 않은 이름(예: 에르고베이비)을 물으면 비슷한 다른 제품으로 답하지 않는다
        unknown_model = [w for w in _kb_specific_words(q)
                         if (len(w) >= 4 or re.search(r'[a-z]', w)) and w not in corpus and not _kb_intents(w)][:1]
    if unknown_model:
        facts = []
    else:
        facts = _kb_search(ctx, limit=60, intent_q=q)
        if ents:   # 제품명이 가장 많이 맞는 지식만 남긴다
            def _hit(f):
                h = f"{f['brand']} {f['product']}".lower()
                return sum(1 for w in ents if w in h)
            best = max((_hit(f) for f in facts), default=0)
            if best:
                facts = [f for f in facts if _hit(f) == best]
    # 무게·연령처럼 묻는 항목이 정해져 있으면 그 항목만, 같은 제품에 한해 답한다
    intents = _kb_intents(q)
    if intents and facts:
        top = facts[0]
        def _hit(f):
            tp = (f['topic'] or '').lower()
            return any(m_ in tp for marks in intents for m_ in marks)
        if _hit(top):
            prod_named = any(w in (f['product'] or '').lower() for f in facts for w in ents)
            if prod_named:    # 제품을 지정해서 물었으면 그 제품의 해당 항목만
                facts = [f for f in facts if (f['brand'], f['product']) == (top['brand'], top['product']) and _hit(f)]
            else:       # "웨건 무게"처럼 분류만 물었으면 여러 제품의 해당 항목을 함께
                facts = [f for f in facts if _hit(f)]
    page = facts[skip:skip + 3]
    if not page:
        conn = _kb_db()
        conn.execute("""CREATE TABLE IF NOT EXISTS kb_unanswered(
            id INTEGER PRIMARY KEY AUTOINCREMENT, question TEXT, asked_at TEXT DEFAULT CURRENT_TIMESTAMP, who TEXT DEFAULT '')""")
        if not skip:
            conn.execute("INSERT INTO kb_unanswered(question, who) VALUES(?,?)", (q[:200], session.get('user', {}).get('name', '')))
            conn.commit()
        conn.close()
        msg = ('더 이상 저장된 정보가 없습니다.' if skip else
               '저장된 확인 정보가 없습니다. 이 질문은 수집 목록에 기록해 둘게요.')
        return jsonify({'ok': True, 'answer': msg, 'sources': [], 'kb_ids': [], 'mode': 'free', 'more': False})
    parts = []
    for f in page:
        who = ' '.join(x for x in (f['brand'], f['product']) if x)
        head = (who + ' ' if who else '') + (f['topic'] + '. ' if f['topic'] else '')
        parts.append(head + f['fact'].rstrip('.') + '.')
    src = [f['source_url'] for f in page if f['source_url']]
    srcn = [f['source_name'] for f in page if f['source_name']]
    answer = ' '.join(parts) + (f" 출처는 {srcn[0]}입니다." if srcn else '')
    return jsonify({'ok': True, 'answer': answer, 'sources': src, 'kb_ids': [f['id'] for f in page],
                    'mode': 'free', 'more': len(facts) > skip + 3})


@app.route("/api/ai-chat/unanswered")
@login_required
def api_ai_unanswered():
    conn = _kb_db()
    conn.execute("""CREATE TABLE IF NOT EXISTS kb_unanswered(
        id INTEGER PRIMARY KEY AUTOINCREMENT, question TEXT, asked_at TEXT DEFAULT CURRENT_TIMESTAMP, who TEXT DEFAULT '')""")
    rows = [dict(r) for r in conn.execute(
        "SELECT question, COUNT(*) n, MAX(asked_at) last FROM kb_unanswered GROUP BY question ORDER BY n DESC, last DESC LIMIT 100").fetchall()]
    conn.close()
    return jsonify({'ok': True, 'rows': rows})


@app.route("/api/ai-chat/ask", methods=["POST"])
@login_required
def api_ai_chat_ask():
    d = request.json or {}
    q = (d.get('question') or '').strip()
    if not q:
        return jsonify({'ok': False, 'msg': '질문이 비어 있습니다'}), 400
    use_web = bool(d.get('use_web'))
    if not d.get('use_ai'):      # 기본: AI 호출 없이 저장된 확인 지식만으로 답한다 (비용 0원)
        return _kb_free_answer(q, d)
    hist = [h for h in (d.get('history') or [])[-8:] if h.get('role') in ('user', 'assistant') and h.get('content')]
    ctx_q = q + ' ' + ' '.join(h['content'] for h in hist[-2:] if h['role'] == 'user')
    facts = _kb_search(ctx_q, limit=10)
    kb_text = '\n'.join(
        f"- [{f['category']}{' · ' + f['brand'] if f['brand'] else ''}{' ' + f['product'] if f['product'] else ''}] "
        f"{f['fact']} (출처: {f['source_name'] or f['source_url'] or '직접 입력'})" for f in facts) or '(관련된 확인된 지식 없음)'
    system = _AI_CHAT_SYSTEM + f"\n\n<확인된 지식>\n{kb_text}\n</확인된 지식>\n웹 검색: {'켜짐' if use_web else '꺼짐'}"
    msgs = [{'role': h['role'], 'content': h['content']} for h in hist] + [{'role': 'user', 'content': q}]
    try:
        text, urls = _claude_call(system, msgs, web_search=(3 if use_web else 0), max_tokens=600)
    except Exception as e:
        return jsonify({'ok': False, 'msg': f'AI 호출에 실패했습니다: {e}'}), 502
    if text is None:   # API 키가 없으면 저장된 확인 지식만 그대로 읽어준다
        if facts:
            text = '확인된 자료에서 찾은 내용입니다. ' + ' '.join(f['fact'] for f in facts[:3])
        else:
            text = '확인된 정보가 없습니다. 지식 관리에서 자료를 추가해 주세요.'
        return jsonify({'ok': True, 'answer': text, 'sources': [], 'kb_ids': [f['id'] for f in facts[:3]],
                        'mode': 'kb_only'})
    return jsonify({'ok': True, 'answer': text, 'sources': urls, 'kb_ids': [f['id'] for f in facts], 'mode': 'ai'})


@app.route("/api/ai-chat/kb")
@login_required
def api_ai_kb_list():
    status = request.args.get('status', '').strip()
    cat = request.args.get('category', '').strip()
    kw = request.args.get('q', '').strip()
    conn = _kb_db()
    q, params = "SELECT * FROM kb_facts WHERE 1=1", []
    if status: q += " AND status=?"; params.append(status)
    if cat: q += " AND category=?"; params.append(cat)
    if kw: q += " AND (fact LIKE ? OR brand LIKE ? OR product LIKE ? OR topic LIKE ?)"; params += [f'%{kw}%'] * 4
    q += " ORDER BY id DESC LIMIT 300"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    stat = {r[0]: r[1] for r in conn.execute("SELECT status, COUNT(*) FROM kb_facts GROUP BY status").fetchall()}
    cover = {r[0] or '(미분류)': r[1] for r in conn.execute("SELECT category, COUNT(*) FROM kb_facts WHERE status='verified' GROUP BY category").fetchall()}
    conn.close()
    return jsonify({'ok': True, 'rows': rows, 'stat': stat, 'cover': cover, 'categories': AI_KB_CATEGORIES,
                    'has_key': bool(os.environ.get('ANTHROPIC_API_KEY'))})


@app.route("/api/ai-chat/kb", methods=["POST"])
@login_required
def api_ai_kb_add():
    d = request.json or {}
    fact = (d.get('fact') or '').strip()
    if len(fact) < 5:
        return jsonify({'ok': False, 'msg': '내용을 입력해주세요'}), 400
    conn = _kb_db()
    conn.execute("""INSERT INTO kb_facts(category,brand,product,topic,fact,source_name,source_url,status,origin,created_by)
                    VALUES(?,?,?,?,?,?,?,?,?,?)""",
                 ((d.get('category') or '').strip(), (d.get('brand') or '').strip(), (d.get('product') or '').strip(),
                  (d.get('topic') or '').strip(), fact, (d.get('source_name') or '').strip(),
                  (d.get('source_url') or '').strip(), 'verified', 'manual', session.get('user', {}).get('name', '')))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/ai-chat/kb/<int:fid>", methods=["PUT", "DELETE"])
@login_required
def api_ai_kb_edit(fid):
    conn = _kb_db()
    if request.method == 'DELETE':
        conn.execute("DELETE FROM kb_facts WHERE id=?", (fid,))
    else:
        st = (request.json or {}).get('status')
        if st not in ('verified', 'pending', 'rejected'):
            conn.close(); return jsonify({'ok': False, 'msg': '상태값 오류'}), 400
        conn.execute("UPDATE kb_facts SET status=? WHERE id=?", (st, fid))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/ai-chat/kb/bulk-status", methods=["POST"])
@login_required
def api_ai_kb_bulk_status():
    d = request.json or {}
    ids = [int(i) for i in (d.get('ids') or []) if str(i).isdigit()]
    st = d.get('status')
    if not ids or st not in ('verified', 'rejected'):
        return jsonify({'ok': False, 'msg': '대상이 없습니다'}), 400
    conn = _kb_db()
    conn.execute(f"UPDATE kb_facts SET status=? WHERE id IN ({','.join('?' * len(ids))})", [st] + ids)
    conn.commit(); conn.close()
    return jsonify({'ok': True, 'count': len(ids)})


@app.route("/api/ai-chat/kb/upload", methods=["POST"])
@login_required
def api_ai_kb_upload():
    """내가 가진 자료(엑셀/CSV: 구분·브랜드·제품·주제·내용·출처·출처URL 열)를 확인된 지식으로 한 번에 등록."""
    f = request.files.get('file')
    if not f:
        return jsonify({'ok': False, 'msg': '파일이 없습니다'}), 400
    rows = []
    name = (f.filename or '').lower()
    if name.endswith('.csv') or name.endswith('.txt'):
        import csv
        txt = f.read().decode('utf-8-sig', errors='ignore')
        rows = [r for r in csv.reader(io.StringIO(txt))]
    else:
        wb = openpyxl.load_workbook(f, data_only=True)
        for ws in wb:
            rows += [list(r) for r in ws.iter_rows(values_only=True)]
    if not rows:
        return jsonify({'ok': False, 'msg': '내용이 없습니다'}), 400
    head = [str(c or '').strip() for c in rows[0]]
    def col(*names):
        for n in names:
            if n in head: return head.index(n)
        return None
    ci = dict(category=col('구분', '카테고리'), brand=col('브랜드'), product=col('제품', '제품명'),
              topic=col('주제'), fact=col('내용', '사실', '정보'), source_name=col('출처'), source_url=col('출처URL', 'URL', '링크'),
              status=col('상태'))
    if ci['fact'] is None:   # 머리글이 없으면 한 줄 = 한 가지 사실
        ci = dict(category=None, brand=None, product=None, topic=None, fact=0, source_name=None, source_url=None, status=None)
        data_rows = rows
    else:
        data_rows = rows[1:]
    conn = _kb_db(); n = 0
    for r in data_rows:
        g = lambda k: (str(r[ci[k]]).strip() if ci[k] is not None and ci[k] < len(r) and r[ci[k]] is not None else '')
        fact = g('fact')
        if len(fact) < 5:
            continue
        if conn.execute("SELECT 1 FROM kb_facts WHERE fact=?", (fact,)).fetchone():
            continue    # 같은 파일을 다시 올려도 중복 등록되지 않는다
        st = 'pending' if g('status') in ('검토대기', '검토 대기', 'pending') else 'verified'
        conn.execute("""INSERT INTO kb_facts(category,brand,product,topic,fact,source_name,source_url,status,origin,created_by)
                        VALUES(?,?,?,?,?,?,?,?,'upload',?)""",
                     (g('category'), g('brand'), g('product'), g('topic'), fact, g('source_name'), g('source_url'), st,
                      session.get('user', {}).get('name', '')))
        n += 1
    conn.commit(); conn.close()
    return jsonify({'ok': True, 'count': n})


_KB_COLLECT_SYSTEM = """당신은 유아용품 팩트 수집가입니다. 웹 검색으로 주제에 대한 '검증 가능한 사실'만 수집합니다.
규칙:
- 제조사 공식 사이트·공식 매뉴얼, 정부/공공기관(국토교통부, 한국교통안전공단, 한국소비자원, 국가기술표준원 KC), 국제 규격(UN R129, FMVSS 등) 자료를 우선합니다. 블로그·커뮤니티 후기·쇼핑몰 광고 문구는 사실의 근거로 쓰지 마세요.
- 각 사실은 수치·규격·연령/체중 기준·구조·법규처럼 객관적으로 확인되는 것만. 의견, 홍보 문구, 추측은 제외.
- 서로 다른 출처가 충돌하면 해당 사실은 제외합니다.
- 반드시 출처 URL이 있는 사실만 포함합니다.
- 출력은 JSON 배열만. 각 원소: {"category":"","brand":"","product":"","topic":"","fact":"한두 문장","source_name":"출처 기관/사이트명","source_url":"https://..."}
- 확실한 것이 없으면 빈 배열 []."""


def _kb_collect_topic(topic, who=''):
    import json as _json
    text, _ = _claude_call(_KB_COLLECT_SYSTEM, [{'role': 'user', 'content': f'주제: {topic}\n최대 8개의 사실을 수집하세요.'}],
                           web_search=5, max_tokens=2500, timeout=120)
    if text is None:
        return None
    i, j = text.find('['), text.rfind(']')
    if i < 0 or j < i:
        return 0
    try:
        items = _json.loads(text[i:j + 1])
    except Exception:
        return 0
    conn = _kb_db(); n = 0
    for it in items:
        fact, url = (it.get('fact') or '').strip(), (it.get('source_url') or '').strip()
        if len(fact) < 8 or not url.startswith('http'):
            continue
        if conn.execute("SELECT 1 FROM kb_facts WHERE fact=?", (fact,)).fetchone():
            continue
        conn.execute("""INSERT INTO kb_facts(category,brand,product,topic,fact,source_name,source_url,status,origin,created_by)
                        VALUES(?,?,?,?,?,?,?,'pending','web',?)""",
                     ((it.get('category') or '').strip(), (it.get('brand') or '').strip(), (it.get('product') or '').strip(),
                      (it.get('topic') or topic).strip(), fact, (it.get('source_name') or '').strip(), url, who))
        n += 1
    conn.commit(); conn.close()
    return n


@app.route("/api/ai-chat/kb/collect", methods=["POST"])
@login_required
def api_ai_kb_collect():
    """웹에서 주제별 사실을 수집 → '검토 대기'로 저장(출처 URL 필수). 사람이 승인해야 대화에 사용된다."""
    topic = ((request.json or {}).get('topic') or '').strip()
    if not topic:
        return jsonify({'ok': False, 'msg': '수집할 주제를 입력해주세요'}), 400
    try:
        n = _kb_collect_topic(topic, session.get('user', {}).get('name', ''))
    except Exception as e:
        return jsonify({'ok': False, 'msg': f'수집에 실패했습니다: {e}'}), 502
    if n is None:
        return jsonify({'ok': False, 'msg': 'ANTHROPIC_API_KEY가 설정되어 있지 않아 웹 수집을 할 수 없습니다'}), 400
    return jsonify({'ok': True, 'count': n})


@app.route("/api/export/xlsx/promo-events-overview")
@login_required
def export_xlsx_promo_events_overview():
    """연간 행사 전체 개요 엑셀 — 1시트: 행사별 개요(기간·참여매장수·참여율·수량·매출),
    2시트: 매장×행사 참여 매트릭스(O 표시로 참여 여부만), 3시트: 매장×행사별 참여 수량·판매금액."""
    from openpyxl.styles.colors import Color
    year = request.args.get('year', '').strip() or str(datetime.now().year)

    conn = get_db()
    evs = conn.execute("""SELECT id, name, date_start, date_end, note, note_tags, exclude_keywords,
                                 exclude_items, terms_note FROM promo_event
                           WHERE substr(date_start,1,4)<=? AND substr(date_end,1,4)>=?
                           ORDER BY date_start""", (year, year)).fetchall()
    all_stores = [r[0] for r in conn.execute("SELECT name FROM branches WHERE status='운영중' ORDER BY name").fetchall()]
    conn.close()

    events = [dict(r) for r in evs]
    for ev in events:
        ev['_ukey'] = ev['id']
    total_store_count = len(all_stores)
    ev_store_agg = {}
    _kept = []
    for ev in events:
        rows = _promo_event_rows(ev, year)
        if not rows and (ev['date_start'] or '')[:4] != year:
            continue   # 전년도 행사이고 올해 판매가 없으면 제외
        _dts = sorted(r['sale_date'] for r in rows if r['sale_date'])
        if _dts:
            ev['date_start'], ev['date_end'] = _dts[0], _dts[-1]   # 선택 연도 안의 실제 기간
        _kept.append(ev)
        agg = {}
        for r in rows:
            s = (r['real_seller'] or '').strip()
            if not s:
                continue
            g = agg.setdefault(s, {'qty': 0, 'amount': 0})
            g['qty'] += r['quantity'] or 0
            g['amount'] += r['total'] or 0
        ev_store_agg[ev['_ukey']] = agg
    events = _kept

    # 수정사항: 등록하지 않은(자동 감지된) 행사 표기도 연간 전체 엑셀에 함께 담는다 —
    # 등록을 안 해도 1~12월 전체 개요에서 빠지지 않도록 하기 위함
    for c in _promo_autodetect_candidates(year=year):
        ukey = f"tag:{c['tag']}"
        # 수정사항: "(자동감지)" 표기 제거 — 등록 여부와 상관없이 행사명만 그대로 보여준다
        events.append({'id': None, '_ukey': ukey, 'name': c['tag'],
                        'date_start': c['date_from'], 'date_end': c['date_to']})
        ev_store_agg[ukey] = {s: v for s, v in c['store_agg'].items()}
    events.sort(key=lambda e: e['date_start'] or '')

    # 수정사항: 진한 남색(네이비) 타이틀바는 너무 어두워 보인다는 피드백 — 매장 방문 보고서 등
    # 다른 엑셀에서 이미 확정된, 흰 배경에 아주 옅은 회색 섹션 밴드를 쓰는 절제된 스타일로 통일한다.
    def mf(hex_): return PatternFill('solid', fgColor=hex_)
    SECTION_BG = Color(theme=0, tint=-0.049989318521683403)  # 흰색, 배경1, 5% 더 어둡게
    def mf_section(): return PatternFill('solid', fgColor=SECTION_BG)
    HGRAY = 'F2F2F2'; BORDERC = 'D1D5DB'
    thin = Side(style='thin', color=BORDERC); bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr = Alignment(horizontal='center', vertical='center'); left = Alignment(horizontal='left', vertical='center')
    FNAME = '맑은 고딕'

    wb = openpyxl.Workbook()
    ws1 = wb.active; ws1.title = '연간 개요'
    headers = ['행사명', '기간', '참여 매장수', '전체 매장수', '참여율', '총 수량', '총 매출']
    ws1.merge_cells(f'A1:{get_column_letter(len(headers))}1')
    c = ws1.cell(row=1, column=1, value=f'{year}년 행사 연간 개요')
    c.font = Font(bold=True, size=13, name=FNAME); c.fill = mf_section(); c.alignment = ctr
    ws1.row_dimensions[1].height = 26
    hr = 3
    for ci, h in enumerate(headers, start=1):
        c = ws1.cell(row=hr, column=ci, value=h)
        c.font = Font(bold=True, size=10, name=FNAME); c.fill = mf(HGRAY); c.alignment = ctr; c.border = bdr
    r = hr + 1
    tot_store_sum = tot_qty_sum = tot_amt_sum = 0
    for ev in events:
        agg = ev_store_agg[ev['_ukey']]
        store_cnt = len(agg)
        qty = sum(g['qty'] for g in agg.values())
        amount = sum(g['amount'] for g in agg.values())
        rate = (store_cnt / total_store_count * 100) if total_store_count else 0
        tot_store_sum += store_cnt; tot_qty_sum += qty; tot_amt_sum += amount
        vals = [ev['name'], f"{ev['date_start']} ~ {ev['date_end']}", store_cnt, total_store_count,
                f'{rate:.1f}%', qty, amount]
        for ci, v in enumerate(vals, start=1):
            c = ws1.cell(row=r, column=ci, value=v)
            c.font = Font(size=10, name=FNAME); c.border = bdr
            c.alignment = left if ci in (1, 2) else ctr
            if ci in (6, 7):
                c.number_format = '#,##0'
        r += 1
    if not events:
        c = ws1.cell(row=r, column=1, value=f'{year}년에 등록된 행사가 없습니다')
        c.font = Font(size=10, name=FNAME, color='9CA3AF')
        r += 1
    widths1 = [26, 24, 12, 12, 10, 10, 16]
    for ci, w in enumerate(widths1, start=1):
        ws1.column_dimensions[get_column_letter(ci)].width = w

    all_names = list(all_stores)
    seen_names = set(all_names)
    for ev in events:
        for s in ev_store_agg[ev['_ukey']].keys():
            if s not in seen_names:
                seen_names.add(s); all_names.append(s)
    ev_names = [ev['name'] for ev in events]

    # 수정사항: 참여현황 탭은 금액이 아니라 O 표시로 참여 여부만 — 수량·판매금액은 별도 탭으로 분리
    ws2 = wb.create_sheet('매장별 참여현황')
    headers2 = ['매장명'] + ev_names + ['참여 행사수']
    if headers2:
        ws2.merge_cells(f'A1:{get_column_letter(len(headers2))}1')
    c = ws2.cell(row=1, column=1, value=f'{year}년 매장×행사 참여 현황')
    c.font = Font(bold=True, size=13, name=FNAME); c.fill = mf_section(); c.alignment = ctr
    ws2.row_dimensions[1].height = 26
    hr2 = 2
    for ci, h in enumerate(headers2, start=1):
        c = ws2.cell(row=hr2, column=ci, value=h)
        c.font = Font(bold=True, size=10, name=FNAME); c.fill = mf(HGRAY); c.alignment = ctr; c.border = bdr

    r = hr2 + 1
    for s in all_names:
        join_cnt = 0
        vals = [s]
        for ev in events:
            agg = ev_store_agg[ev['_ukey']]
            if s in agg:
                vals.append('O'); join_cnt += 1
            else:
                vals.append('')
        vals.append(join_cnt)
        for ci, v in enumerate(vals, start=1):
            c = ws2.cell(row=r, column=ci, value=v)
            c.font = Font(size=10, name=FNAME, bold=(ci not in (1, len(headers2)))); c.border = bdr
            c.alignment = left if ci == 1 else ctr
        r += 1
    ws2.column_dimensions['A'].width = 22
    for ci in range(2, len(headers2) + 1):
        ws2.column_dimensions[get_column_letter(ci)].width = 14

    # 수정사항: 매장별 참여 수량·판매금액을 별도 탭으로 — 행사마다 수량/판매금액 서브컬럼 2개씩
    ws3 = wb.create_sheet('매장별 참여 수량·판매금액')
    col_count3 = 1 + len(ev_names) * 2
    if ev_names:
        ws3.merge_cells(f'A1:{get_column_letter(col_count3)}1')
    c = ws3.cell(row=1, column=1, value=f'{year}년 매장별 행사 참여 수량·판매금액')
    c.font = Font(bold=True, size=13, name=FNAME); c.fill = mf_section(); c.alignment = ctr
    ws3.row_dimensions[1].height = 26
    hr3 = 2
    # 매장명 헤더는 2행 세로 병합, 행사명은 수량/판매금액 두 칸을 가로 병합
    ws3.merge_cells(f'A{hr3}:A{hr3+1}')
    c = ws3.cell(row=hr3, column=1, value='매장명')
    c.font = Font(bold=True, size=10, name=FNAME); c.fill = mf(HGRAY); c.alignment = ctr; c.border = bdr
    ws3.cell(row=hr3+1, column=1).border = bdr
    for ei, name in enumerate(ev_names):
        col0 = 2 + ei * 2
        ws3.merge_cells(start_row=hr3, start_column=col0, end_row=hr3, end_column=col0+1)
        c = ws3.cell(row=hr3, column=col0, value=name)
        c.font = Font(bold=True, size=10, name=FNAME); c.fill = mf(HGRAY); c.alignment = ctr; c.border = bdr
        for sub_ci, sub_h in [(col0, '참여수량'), (col0+1, '참여판매금액')]:
            cc = ws3.cell(row=hr3+1, column=sub_ci, value=sub_h)
            cc.font = Font(bold=True, size=9.5, name=FNAME); cc.fill = mf(HGRAY); cc.alignment = ctr; cc.border = bdr

    r = hr3 + 2
    for s in all_names:
        c = ws3.cell(row=r, column=1, value=s)
        c.font = Font(size=10, name=FNAME); c.border = bdr; c.alignment = left
        for ei, ev in enumerate(events):
            agg = ev_store_agg[ev['_ukey']]
            col0 = 2 + ei * 2
            g = agg.get(s)
            qty_v = g['qty'] if g else ''
            amt_v = g['amount'] if g else ''
            for ci, v in [(col0, qty_v), (col0+1, amt_v)]:
                cc = ws3.cell(row=r, column=ci, value=v)
                cc.font = Font(size=10, name=FNAME); cc.border = bdr; cc.alignment = ctr
                if isinstance(v, (int, float)):
                    cc.number_format = '#,##0'
        r += 1
    ws3.column_dimensions['A'].width = 22
    for ci in range(2, col_count3 + 1):
        ws3.column_dimensions[get_column_letter(ci)].width = 13

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = f'{year}년_행사_연간개요.xlsx'
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                      as_attachment=True, download_name=fname)


@app.route("/api/sales/event-search")
@login_required
def api_sales_event_search():
    """행사별 판매실적 — 기초데이터의 특이사항(비고)란에 특정 키워드가 포함된 건만 모아서 집계.
    예: '브랜드위크'로 검색하면 비고에 '브랜드위크'가 들어간 판매건만 모아 브랜드별/매장별로 정리.

    event_id가 주어지면(화면에서 "등록된 행사에서 선택"으로 고른 경우) 자유 키워드 대신 그 행사에
    등록된 정확한 비고 표기(note_tags)로만 매칭한다 — 같은 날 겹치는 다른 행사(다른 브랜드)가
    섞여 들어오지 않도록 하기 위함. 등록된 표기가 없으면 예전처럼 행사 이름으로 매칭한다."""
    event_id = request.args.get('event_id', type=int)
    keyword = request.args.get('keyword', '').strip()
    date_from = request.args.get('date_from', '').strip()
    date_to = request.args.get('date_to', '').strip()

    tags_for_search = None
    ev_for_filter = None
    if event_id:
        conn0 = get_db()
        ev_row = conn0.execute("""SELECT id, name, note_tags, exclude_keywords, exclude_items
                                   FROM promo_event WHERE id=?""", (event_id,)).fetchone()
        conn0.close()
        if not ev_row:
            return jsonify({'ok': False, 'msg': '행사를 찾을 수 없습니다'}), 404
        ev_for_filter = dict(ev_row)
        tags_for_search = _promo_event_tags(ev_for_filter)
        keyword = ev_row['name']  # 화면 표시/보고서 파일명용
    elif keyword:
        # 수정사항: event_id 없이 직접 타이핑한 키워드라도, 그 키워드가 등록된 행사의 비고 표기나
        # 행사명과 정확히 같으면 그 행사를 찾아 제외 키워드/제외 브랜드 조건까지 자동 적용한다.
        ev_for_filter = _find_promo_event_for_keyword(keyword)
        if ev_for_filter:
            tags_for_search = _promo_event_tags(ev_for_filter)
    if not keyword:
        return jsonify({'ok': False, 'msg': '검색할 키워드(비고 내용)를 입력해주세요'}), 400

    conn = get_db()
    if tags_for_search:
        where_clause = " OR ".join(["note LIKE ?"] * len(tags_for_search))
        q = f"SELECT sale_date, real_seller, item_name, item_group, quantity, unit_price, total, note, channel, buyer FROM sales_data WHERE ({where_clause})"
        params = [f"%{t}%" for t in tags_for_search]
    else:
        q = "SELECT sale_date, real_seller, item_name, item_group, quantity, unit_price, total, note, channel, buyer FROM sales_data WHERE note LIKE ?"
        params = [f"%{keyword}%"]
    if date_from: q += " AND sale_date >= ?"; params.append(date_from)
    if date_to: q += " AND sale_date <= ?"; params.append(date_to)
    q += " ORDER BY sale_date"
    cand_rows = conn.execute(q, params).fetchall()
    if ev_for_filter:
        cand_rows = _promo_filter_candidate_rows(cand_rows, ev_for_filter)
    rows = [dict(r) for r in cand_rows]
    conn.close()

    total_qty = sum(r['quantity'] or 0 for r in rows)
    total_amt = sum(r['total'] or 0 for r in rows)
    stores = set(r['real_seller'] for r in rows)

    brand_map = {}
    for r in rows:
        b = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        g = brand_map.setdefault(b, {'brand': b, 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0
        g['amount'] += r['total'] or 0
    brand_breakdown = sorted(brand_map.values(), key=lambda x: -x['amount'])

    store_map = {}
    for r in rows:
        s = r['real_seller'] or '(미상)'
        g = store_map.setdefault(s, {'store': s, 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0
        g['amount'] += r['total'] or 0
    store_breakdown = sorted(store_map.values(), key=lambda x: -x['amount'])

    # 브랜드별 제품 상세 — 월별/주별 실적의 '제품별 상세'와 동일한 방식으로 브랜드 아래 제품별 집계
    product_map = {}
    for r in rows:
        b = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        pname = _display_product_name(r.get('item_name'))
        key = (b, pname)
        g = product_map.setdefault(key, {'brand': b, 'item_name': pname, 'qty': 0, 'amount': 0, 'cnt': 0})
        g['qty'] += r['quantity'] or 0
        g['amount'] += r['total'] or 0
        g['cnt'] += 1
    product_breakdown = sorted(product_map.values(), key=lambda x: (x['brand'], -x['amount']))

    # 매장별 추가마진 — 매출 건별로 그 날짜를 포함하는 행사·브랜드·제품의 공급율을 찾아서 역산.
    # 매장별 실적표에 바로 붙일 수 있도록 store_breakdown 각 행에 extra_margin을 함께 넣어준다.
    store_totals, margin_breakdown, matched_events = _compute_promo_margins(rows, date_from, date_to, keyword)
    for s in store_breakdown:
        s['extra_margin'] = store_totals.get(s['store'], 0)
    total_extra_margin = sum(store_totals.values())

    return jsonify({
        'ok': True, 'keyword': keyword, 'date_from': date_from, 'date_to': date_to,
        'summary': {'total_qty': total_qty, 'total_amount': total_amt, 'store_count': len(stores), 'row_count': len(rows)},
        'brand_breakdown': brand_breakdown, 'store_breakdown': store_breakdown,
        'product_breakdown': product_breakdown, 'rows': rows,
        'margin_breakdown': margin_breakdown, 'total_extra_margin': total_extra_margin,
        'matched_events': [{'name': e['name'], 'date_start': e['date_start'], 'date_end': e['date_end'],
                             'terms_note': e.get('terms_note') or ''} for e in matched_events],
    })


@app.route("/api/export/xlsx/event-report")
@login_required
def export_xlsx_event_report():
    """행사별 판매실적 보고서 — 대표님 보고용으로 바로 쓸 수 있는 요약 리포트 엑셀.
    참고 양식과 동일한 절제된 스타일(옅은 회색 헤더 + 전체 테두리, 강한 색상 없음)로 구성하고,
    매장별 실적 옆에는 브랜드별로 실제 팔린 제품들을 서브컬럼으로 나눠 매장별 판매수량까지 보여준다."""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    event_id = request.args.get('event_id', type=int)
    keyword = request.args.get('keyword', '').strip()
    date_from = request.args.get('date_from', '').strip()
    date_to = request.args.get('date_to', '').strip()

    tags_for_search = None
    ev_for_filter = None
    if event_id:
        conn0 = get_db()
        ev_row = conn0.execute("""SELECT id, name, note_tags, exclude_keywords, exclude_items
                                   FROM promo_event WHERE id=?""", (event_id,)).fetchone()
        conn0.close()
        if not ev_row:
            return jsonify({'ok': False, 'msg': '행사를 찾을 수 없습니다'}), 404
        ev_for_filter = dict(ev_row)
        tags_for_search = _promo_event_tags(ev_for_filter)
        keyword = ev_row['name']
    elif keyword:
        ev_for_filter = _find_promo_event_for_keyword(keyword)
        if ev_for_filter:
            tags_for_search = _promo_event_tags(ev_for_filter)
    if not keyword:
        return jsonify({'ok': False, 'msg': '검색할 키워드를 입력해주세요'}), 400

    conn = get_db()
    if tags_for_search:
        where_clause = " OR ".join(["note LIKE ?"] * len(tags_for_search))
        q = f"SELECT sale_date, real_seller, item_name, item_group, quantity, unit_price, total, note, channel, buyer FROM sales_data WHERE ({where_clause})"
        params = [f"%{t}%" for t in tags_for_search]
    else:
        q = "SELECT sale_date, real_seller, item_name, item_group, quantity, unit_price, total, note, channel, buyer FROM sales_data WHERE note LIKE ?"
        params = [f"%{keyword}%"]
    if date_from: q += " AND sale_date >= ?"; params.append(date_from)
    if date_to: q += " AND sale_date <= ?"; params.append(date_to)
    q += " ORDER BY sale_date, real_seller"
    cand_rows = conn.execute(q, params).fetchall()
    if ev_for_filter:
        cand_rows = _promo_filter_candidate_rows(cand_rows, ev_for_filter)
    rows = [dict(r) for r in cand_rows]
    for r in rows:   # 매장명/수량/금액이 비어있는 전표가 있어도 정렬·합계에서 오류가 나지 않게 보정
        r['real_seller'] = (r.get('real_seller') or '').strip() or '(미상)'
        r['quantity'] = r.get('quantity') or 0
        r['total'] = r.get('total') or 0

    total_qty = sum(r['quantity'] or 0 for r in rows)
    total_amt = sum(r['total'] or 0 for r in rows)
    stores = sorted(set(r['real_seller'] for r in rows))

    def _brand_of(r):
        return remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
    def _prod_of(r):
        return _display_product_name(r.get('item_name'))

    brand_map = {}
    for r in rows:
        b = _brand_of(r)
        g = brand_map.setdefault(b, {'brand': b, 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0; g['amount'] += r['total'] or 0
    brand_rows = sorted(brand_map.values(), key=lambda x: -x['amount'])

    store_map = {}
    for r in rows:
        s = r['real_seller'] or '(미상)'
        g = store_map.setdefault(s, {'store': s, 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0; g['amount'] += r['total'] or 0
    store_rows = sorted(store_map.values(), key=lambda x: -x['amount'])

    product_map = {}
    for r in rows:
        key = (_brand_of(r), _prod_of(r))
        g = product_map.setdefault(key, {'brand': key[0], 'item_name': key[1], 'qty': 0, 'amount': 0, 'cnt': 0})
        g['qty'] += r['quantity'] or 0; g['amount'] += r['total'] or 0; g['cnt'] += 1
    # 브랜드는 BRAND_ORDER 순, 브랜드 내 제품은 매출 많은 순
    def _brand_sort_key(b):
        return BRAND_ORDER.index(b) if b in BRAND_ORDER else 99
    product_rows = sorted(product_map.values(), key=lambda x: (_brand_sort_key(x['brand']), -x['amount']))

    # 매장 × 브랜드 × 제품 수량 매트릭스 (매장별 실적 옆에 붙일 표)
    store_product_qty = {}
    for r in rows:
        key = (r['real_seller'] or '(미상)', _brand_of(r), _prod_of(r))
        store_product_qty[key] = store_product_qty.get(key, 0) + (r['quantity'] or 0)
    # 브랜드별로 실제 팔린 제품 목록(매출 많은 순) — 헤더 구성용
    brand_products = {}
    for p in product_rows:
        brand_products.setdefault(p['brand'], []).append(p['item_name'])
    ordered_brands = sorted(brand_products.keys(), key=_brand_sort_key)

    FNAME='맑은 고딕'
    def mf(hexv): return PatternFill('solid', fgColor=hexv)
    LGRAY='F2F2F2'; BORDERC='BFBFBF'
    thin=Side(style='thin',color=BORDERC); bdr=Border(left=thin,right=thin,top=thin,bottom=thin)
    ctr=Alignment(horizontal='center',vertical='center'); left_a=Alignment(horizontal='left',vertical='center')
    right_a=Alignment(horizontal='right',vertical='center')

    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '보고서'
    ws.column_dimensions['A'].width = 2

    last_col_main = 5  # B~E
    # 매장별 매출을 넣은 뒤에 계산 — 매장 추가 마진(행사 공급율 할인분)을 매장별 실적표에 바로 붙인다
    _store_margin_totals, _margin_detail, _matched_events = _compute_promo_margins(rows, date_from, date_to, keyword)
    for s in store_rows:
        s['extra_margin'] = _store_margin_totals.get(s['store'], 0)

    last_col_matrix = 6 + sum(len(v) for v in brand_products.values())

    period_label = f"{date_from or '전체'} ~ {date_to or '전체'}"
    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=last_col_main)
    c = ws.cell(row=2, column=2, value=f" {keyword} 행사 판매실적 보고")
    c.font = Font(bold=True, size=16, name=FNAME, color='111827'); c.alignment = ctr
    for ci in range(2, last_col_main+1): ws.cell(row=2, column=ci).border = bdr
    ws.row_dimensions[2].height = 26.25

    ws.merge_cells(start_row=3, start_column=2, end_row=3, end_column=last_col_main)
    c = ws.cell(row=3, column=2, value=f"기간: {period_label}")
    c.font = Font(size=10, name=FNAME, color='111827'); c.alignment = left_a
    for ci in range(2, last_col_main+1): ws.cell(row=3, column=ci).border = bdr

    # KPI (라벨행 4, 값행 5 — 참고 양식과 동일하게 단일 컬럼씩 배치)
    kpis = [('총 매출액', f"{total_amt:,}원"), ('참여 매장', f"{len(stores)}개"),
            ('총 판매수량', f"{total_qty:,}개"), ('판매 건수', f"{len(rows)}건")]
    for i, (label, val) in enumerate(kpis):
        ci = 2 + i
        c = ws.cell(row=4, column=ci, value=label); c.font=Font(size=9,name=FNAME, color='111827'); c.fill=mf(LGRAY); c.border=bdr; c.alignment=left_a
        c = ws.cell(row=5, column=ci, value=val); c.font=Font(size=11,name=FNAME, color='111827'); c.border=bdr; c.alignment=left_a
    ws.row_dimensions[4].height=18

    ri = 7
    ws.merge_cells(start_row=ri, start_column=2, end_row=ri, end_column=last_col_main)
    c = ws.cell(row=ri, column=2, value="브랜드별 실적"); c.font = Font(bold=True, size=12, name=FNAME, color='1F2937'); c.alignment=left_a
    for ci in range(2, last_col_main+1): ws.cell(row=ri, column=ci).border = bdr
    ws.row_dimensions[ri].height = 17.25
    ri += 1
    for ci, h in enumerate(['브랜드','제품명','판매수량','판매금액'], 2):
        c = ws.cell(row=ri, column=ci, value=h); c.font=Font(bold=True,size=9,name=FNAME, color='111827'); c.fill=mf(LGRAY); c.border=bdr; c.alignment=ctr
    ri += 1
    prev_b = None
    for p in product_rows:
        first = p['brand'] != prev_b; prev_b = p['brand']
        vals = [p['brand'] if first else '', p['item_name'], p['qty'], p['amount']]
        for ci, v in enumerate(vals, 2):
            c = ws.cell(row=ri, column=ci, value=v); c.font=Font(bold=(ci==2 and first),size=9,name=FNAME,color='111827'); c.border=bdr
            c.alignment = left_a if ci<=3 else right_a
            if ci in (4,5): c.number_format='#,##0'
        ri += 1
    vals = ['합계', '', total_qty, total_amt]
    for ci, v in enumerate(vals, 2):
        c = ws.cell(row=ri, column=ci, value=v); c.font=Font(bold=True,size=9,name=FNAME, color='111827'); c.border=bdr
        c.alignment = left_a if ci<=3 else right_a
        if ci in (4,5): c.number_format='#,##0'
    ri += 2

    # 매장별 실적 (+ 옆으로 브랜드별 제품 판매수량 매트릭스)
    store_start_row = ri
    ws.merge_cells(start_row=ri, start_column=2, end_row=ri, end_column=6)
    c = ws.cell(row=ri, column=2, value="매장별 실적"); c.font = Font(bold=True, size=12, name=FNAME, color='1F2937'); c.alignment=left_a
    for ci in range(2, 7): ws.cell(row=ri, column=ci).border = bdr
    # 브랜드 그룹 헤더 (제품 서브컬럼들을 병합해서 브랜드명 표시)
    mci = 7
    brand_col_start = {}
    for b in ordered_brands:
        prods = brand_products[b]
        brand_col_start[b] = mci
        end_ci = mci + len(prods) - 1
        if end_ci > mci:
            ws.merge_cells(start_row=ri, start_column=mci, end_row=ri, end_column=end_ci)
        c = ws.cell(row=ri, column=mci, value=b); c.font=Font(bold=True,size=9,name=FNAME,color='111827'); c.alignment=ctr
        for ci in range(mci, end_ci+1): ws.cell(row=ri, column=ci).border = bdr
        mci = end_ci + 1
    ws.row_dimensions[ri].height = 24
    ri += 1

    for ci, h in enumerate(['매장명','판매수량','판매금액','매장 추가 마진','비중'], 2):
        c = ws.cell(row=ri, column=ci, value=h); c.font=Font(bold=True,size=9,name=FNAME, color='111827'); c.fill=mf(LGRAY); c.border=bdr; c.alignment=ctr
    for b in ordered_brands:
        for j, prod in enumerate(brand_products[b]):
            c = ws.cell(row=ri, column=brand_col_start[b]+j, value=prod)
            c.font=Font(size=9,name=FNAME, color='111827'); c.border=bdr; c.alignment=left_a
    ri += 1

    for s in store_rows:
        pct = round(s['amount']/total_amt*100, 1) if total_amt else 0
        margin = s.get('extra_margin') or 0
        vals = [s['store'], s['qty'], s['amount'], (f"+{margin:,}" if margin else ''), f"{pct}%"]
        for ci, v in enumerate(vals, 2):
            c = ws.cell(row=ri, column=ci, value=v); c.font=Font(size=9,name=FNAME, color='111827'); c.border=bdr
            c.alignment = left_a if ci==2 else right_a if ci<=5 else ctr
            if ci in (3,4): c.number_format='#,##0'
            if ci == 5 and margin:
                c.font = Font(size=9, name=FNAME, bold=True, color='DC2626')
        for b in ordered_brands:
            for j, prod in enumerate(brand_products[b]):
                qty = store_product_qty.get((s['store'], b, prod), 0)
                c = ws.cell(row=ri, column=brand_col_start[b]+j, value=(qty if qty else None))
                c.font=Font(size=9,name=FNAME, color='111827'); c.border=bdr; c.alignment=ctr
        ri += 1

    # 총합계 행
    total_margin_all = sum(s.get('extra_margin') or 0 for s in store_rows)
    c = ws.cell(row=ri, column=2, value='총합계'); c.font=Font(bold=True,size=9,name=FNAME, color='111827'); c.fill=mf(LGRAY); c.border=bdr; c.alignment=left_a
    tot_vals = [total_qty, total_amt, (f"+{total_margin_all:,}" if total_margin_all else ''), '100.0%']
    for ci, v in enumerate(tot_vals, 3):
        c = ws.cell(row=ri, column=ci, value=v); c.font=Font(bold=True,size=9,name=FNAME, color='111827'); c.fill=mf(LGRAY); c.border=bdr
        c.alignment = right_a if ci<=5 else ctr
        if ci in (3,4): c.number_format='#,##0'
        if ci==5 and total_margin_all: c.font = Font(bold=True,size=9,name=FNAME,color='DC2626')
    for b in ordered_brands:
        for j, prod in enumerate(brand_products[b]):
            tot_qty_bp = sum(store_product_qty.get((s['store'], b, prod), 0) for s in store_rows)
            c = ws.cell(row=ri, column=brand_col_start[b]+j, value=(tot_qty_bp if tot_qty_bp else None))
            c.font=Font(bold=True,size=9,name=FNAME, color='111827'); c.fill=mf(LGRAY); c.border=bdr; c.alignment=ctr
    ri += 1

    ws.column_dimensions['B'].width = 24
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 15
    ws.column_dimensions['F'].width = 10
    for ci in range(7, last_col_matrix+1):
        ws.column_dimensions[get_column_letter(ci)].width = 11

    # 브랜드별 제품상세 시트 — 브랜드 아래 어떤 제품이 얼마나 나갔는지 (월별/주별 실적의 '제품별 상세'와 동일 방식)
    ws_prod = wb.create_sheet('브랜드별 제품상세')
    ws_prod.column_dimensions['A'].width = 2
    ws_prod.merge_cells('B2:F2')
    c = ws_prod.cell(row=2, column=2, value=f"※ 『 {keyword} 』 브랜드별 제품 판매 상세")
    c.font = Font(bold=True, size=13, name=FNAME, color='111827'); c.alignment = left_a
    hdrs_p = ['브랜드','제품명','판매건수','판매수량','판매금액']
    for ci, h in enumerate(hdrs_p, 2):
        c = ws_prod.cell(row=4, column=ci, value=h); c.font=Font(bold=True,size=9,name=FNAME, color='111827'); c.fill=mf(LGRAY); c.border=bdr; c.alignment=ctr
    ri_p = 5
    prev_brand = None
    for p in product_rows:
        first_in_brand = (p['brand'] != prev_brand)
        prev_brand = p['brand']
        vals = [p['brand'] if first_in_brand else '', p['item_name'], p['cnt'], p['qty'], p['amount']]
        for ci, v in enumerate(vals, 2):
            c = ws_prod.cell(row=ri_p, column=ci, value=v); c.font=Font(bold=(ci==2 and first_in_brand),size=9,name=FNAME,color='111827'); c.border=bdr
            c.alignment = left_a if ci in (2,3) else right_a
            if ci in (4,5,6): c.number_format='#,##0'
        ri_p += 1
    for ci, w in zip(range(2,7), [14,26,11,11,14]):
        ws_prod.column_dimensions[get_column_letter(ci)].width = w

    # 검색결과(필터링) 시트 — "키워드"가 포함된 건만 추린 목록
    ws2 = wb.create_sheet('검색결과(필터링)')
    ws2.column_dimensions['A'].width = 2
    hdrs2 = ['일자','매장명','품명','품목그룹','수량','단가','합계','특이사항(비고)','채널']
    for ci, h in enumerate(hdrs2, 2):
        c = ws2.cell(row=2, column=ci, value=h); c.font=Font(bold=True,size=9,name=FNAME, color='111827'); c.fill=mf(LGRAY); c.border=bdr; c.alignment=ctr
    ri2 = 3
    for r in rows:
        vals = [r['sale_date'], r['real_seller'], r['item_name'], r['item_group'], r['quantity'], r['unit_price'], r['total'], r['note'], r['channel']]
        for ci, v in enumerate(vals, 2):
            c = ws2.cell(row=ri2, column=ci, value=v); c.font=Font(size=9,name=FNAME, color='111827'); c.border=bdr
            c.alignment = right_a if ci in (6,7,8) else left_a if ci in (3,4,9,10) else ctr
            if ci in (7,8): c.number_format='#,##0'
        ri2 += 1
    for ci, w in zip(range(2,11), [11,20,22,14,8,10,12,18,9]):
        ws2.column_dimensions[get_column_letter(ci)].width = w

    # 수정1: 판매실적처럼 실제 업로드했던 원본 엑셀 파일을 그대로 복원해서 "기초데이터" 시트로 추가
    # (검색된 건들이 걸치는 연-월의 원본 파일을 찾아 복원 — 최대 3개까지)
    covered_ym = sorted(set(r['sale_date'][:7] for r in rows if r.get('sale_date')))
    raw_sheet_names = []
    if covered_ym:
        placeholders = ' OR '.join(['months LIKE ?'] * len(covered_ym))
        raw_files = conn.execute(
            f"SELECT filename, file_b64, months FROM sales_upload_file WHERE {placeholders}",
            [f"%{ym}%" for ym in covered_ym]).fetchall()
        if len(raw_files) <= 3:
            import base64 as _b64_ev
            for fname_orig, fb64, months_str in raw_files:
                try:
                    src_bytes = _b64_ev.b64decode(fb64)
                    src_wb = _load_workbook_resilient(src_bytes)
                    if src_wb is None: continue
                    for src_sheet_name in src_wb.sheetnames:
                        src_ws = src_wb[src_sheet_name]
                        tab_name = f"기초_{months_str.split(',')[0][5:]}월_{src_sheet_name}"[:31]
                        base_tab = tab_name; suf = 1
                        while tab_name in raw_sheet_names:
                            tab_name = f"{base_tab[:28]}_{suf}"; suf += 1
                        ws_raw = wb.create_sheet(tab_name)
                        _copy_sheet_with_style(src_ws, ws_raw)
                        raw_sheet_names.append(tab_name)
                except Exception:
                    continue
    conn.close()

    # 매장별 추가마진 상세 — 매장×행사×브랜드×제품 단위로, 실제 공급단가를 정상가와 비교해서
    # 얻은 추가마진을 그대로 보여준다. 이미 위에서 계산해둔 _margin_detail/_matched_events를 쓴다.
    ws3 = wb.create_sheet('매장별 추가마진')
    ws3.column_dimensions['A'].width = 2
    ws3.merge_cells('B2:K2')
    ev_label = ', '.join(f"{e['name']}({e['date_start']}~{e['date_end']})" for e in _matched_events) or '해당 기간에 등록된 행사 없음'
    c = ws3.cell(row=2, column=2, value=f"※ 매장별 추가마진 및 공급율 할인 — 적용 행사: {ev_label}")
    c.font = Font(bold=True, size=13, name=FNAME, color='111827'); c.alignment = left_a
    ws3.merge_cells('B3:K3')
    c = ws3.cell(row=3, column=2, value="※ 추가마진 = 수량 × (정상 공급가 − 실제 공급단가, 부가세 포함 금액 기준). 행사 표준가와 다르게 공급된 경우도 실제 단가 그대로 잡혀요.")
    c.font = Font(size=9, name=FNAME, color='9CA3AF'); c.alignment = left_a
    # 행사에 등록된 '공급가 추가 인하 조건'(terms_note) — 공급율표처럼 딱 떨어지지 않는 조건(예: 두
    # 브랜드 동시구매 시 추가 할인)을 적어둔 게 있으면, 매장별 추가마진이 왜 이렇게 나왔는지 바로
    # 아래에서 확인할 수 있도록 보여준다.
    terms_texts = [f"[{e['name']}] {e['terms_note']}" for e in _matched_events if (e.get('terms_note') or '').strip()]
    header_row = 5
    if terms_texts:
        terms_row = 4
        ws3.merge_cells(f'B{terms_row}:K{terms_row}')
        c = ws3.cell(row=terms_row, column=2, value='\n'.join(terms_texts))
        c.font = Font(size=9, name=FNAME, color='374151'); c.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        ws3.row_dimensions[terms_row].height = max(15, 13 * sum(t.count('\n') + 1 for t in terms_texts))
        header_row = terms_row + 1
    hdrs3 = ['매장명', '행사명', '브랜드', '제품명', '판매수량', '정상 공급가', '행사 기준가', '실제 공급단가', '추가마진(원)', '비고']
    for ci, h in enumerate(hdrs3, 2):
        c = ws3.cell(row=header_row, column=ci, value=h); c.font = Font(bold=True, size=9, name=FNAME, color='111827'); c.fill = mf(LGRAY); c.border = bdr; c.alignment = ctr
    ri3 = header_row + 1
    total_margin = 0
    for m in _margin_detail:
        vals = [m['store'], m['event_name'], m['brand'], m['product'], m['qty'],
                (m['normal_price'] if m.get('normal_price') is not None else '—'),
                (m['event_price'] if m.get('event_price') is not None else '—'),
                (m['actual_unit_price'] if m.get('actual_unit_price') is not None else '—'),
                (m['extra_margin'] if m['extra_margin'] is not None else 0), m['note']]
        for ci, v in enumerate(vals, 2):
            c = ws3.cell(row=ri3, column=ci, value=v); c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr
            c.alignment = left_a if ci in (2, 3, 4, 11) else right_a if ci in (7, 8, 9, 10) else ctr
            if ci in (7, 8, 9, 10): c.number_format = '#,##0'
            if ci == 10 and m['extra_margin']:
                c.font = Font(size=9, name=FNAME, bold=True, color='DC2626')
        if m['extra_margin']: total_margin += m['extra_margin']
        ri3 += 1
    c = ws3.cell(row=ri3, column=2, value='합계'); c.font = Font(bold=True, size=9, name=FNAME, color='111827'); c.fill = mf(LGRAY); c.border = bdr
    ws3.merge_cells(start_row=ri3, start_column=2, end_row=ri3, end_column=9)
    c = ws3.cell(row=ri3, column=10, value=total_margin); c.font = Font(bold=True, size=9, name=FNAME, color='DC2626'); c.number_format = '#,##0'; c.border = bdr; c.alignment = right_a
    for ci, w in zip(range(2, 12), [22, 16, 12, 20, 10, 13, 13, 13, 13, 44]):
        ws3.column_dimensions[get_column_letter(ci)].width = w

    wb._sheets = [wb['보고서'], wb['매장별 추가마진'], wb['브랜드별 제품상세'], wb['검색결과(필터링)']] + [wb[n] for n in raw_sheet_names if n in wb.sheetnames]
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = f"{keyword}_행사실적보고서_{datetime.now().strftime('%Y%m%d')}.xlsx"
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=fname)


# ══════════════════════════════════════════════════════════════
# 누적행사 실적 — 이카운트 '구분'란이 "9+1무상제공" / "10+1 무상제공"인 판매건만 모아서 보는 기능.
# 레카로 제논·액시언의 "10대 구매 시 1대 무상증정(영통점은 9+1)" 누적행사 실효성 분석용.
# ══════════════════════════════════════════════════════════════
_CUM_PROMO_RE = re.compile(r'(\d+)\s*\+\s*(\d+)\s*무상\s*제공')
_CUM_STORE_EXPECTED_TIER = {'영통': '9+1'}   # 영통점만 9+1 혜택, 그 외 매장은 10+1
_CUM_BACKFILL_DONE = False


def _cum_tier_of(category):
    """구분란 문자열에서 '9+1' / '10+1' 같은 혜택 단계를 뽑는다(해당 안 되면 None)."""
    m = _CUM_PROMO_RE.search((category or '').replace('＋', '+'))
    return f"{int(m.group(1))}+{int(m.group(2))}" if m else None


def _cum_expected_tier(store):
    for k, t in _CUM_STORE_EXPECTED_TIER.items():
        if k in (store or ''):
            return t
    return '10+1'


def _ensure_category_backfill(force=False):
    """구분(category) 컬럼은 나중에 추가된 컬럼이라 이전에 올린 판매 데이터에는 비어 있다.
    판매실적 업로드 시 보관해둔 원본 엑셀(sales_upload_file)을 다시 읽어, 비어 있는 행에만
    구분 값을 채운다(기존 데이터는 지우지 않고 category만 UPDATE)."""
    global _CUM_BACKFILL_DONE
    if _CUM_BACKFILL_DONE and not force:
        return 0
    import base64 as _b64
    conn = get_db()
    updated = 0
    try:
        files = conn.execute("SELECT file_b64 FROM sales_upload_file").fetchall()
    except Exception:
        files = []
    for (b64,) in files:
        try:
            rows = parse_xlsx_sales(_b64.b64decode(b64))
        except Exception:
            continue
        groups = {}
        for r in rows:
            key = (r['sale_date'], r['seller_name'], r['item_code'], r['quantity'], r['unit_price'],
                   r['total'], r['buyer'], r.get('note', ''))
            groups.setdefault(key, []).append(r.get('category', ''))
        for key, cats in groups.items():
            if not any(cats):
                continue
            ids = [x[0] for x in conn.execute(
                """SELECT id FROM sales_data WHERE sale_date=? AND seller_name=? AND item_code=? AND quantity=?
                   AND unit_price=? AND total=? AND COALESCE(buyer,'')=? AND COALESCE(note,'')=?
                   AND COALESCE(category,'')='' ORDER BY id""",
                (key[0], key[1], key[2], key[3], key[4], key[5], key[6] or '', key[7] or '')).fetchall()]
            for rid, cat in zip(ids, cats):
                if cat:
                    conn.execute("UPDATE sales_data SET category=? WHERE id=?", (cat, rid))
                    updated += 1
    conn.commit(); conn.close()
    _CUM_BACKFILL_DONE = True
    return updated


def _cum_collect(date_from='', date_to='', brand=''):
    """누적행사(N+1 무상제공) 집계.
    - 참여 매장 = 구분란이 'N+M 무상제공'으로 찍힌 판매건이 있는 매장
    - 무상 수량 = 그 구분 건 중 금액 0원인 증정분
    - 유상 수량 = 같은 기간에 그 매장이 같은 제품을 돈 내고 산 수량(구분이 정상 판매든 무엇이든 금액>0인 건)
      → 구분란엔 무상 건에만 라벨이 붙기 때문에, 유상 수량은 같은 제품의 일반 판매건에서 가져온다
    - 추가마진 = 무상 수량 × 기준단가(그 매장이 같은 제품을 산 평균 단가(부가세 포함), 없으면 전체 매장 평균 단가)
    brand를 주면 그 브랜드 제품만 본다."""
    _ensure_category_backfill()
    conn = get_db()

    def _decorate(r):
        r = dict(r)
        r['store'] = r.get('real_seller') or '(미상)'
        r['brand'] = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        r['product'] = _display_product_name(r.get('item_name'))
        return r

    q = """SELECT sale_date, real_seller, item_name, item_group, quantity, unit_price, total, note,
                  category, buyer FROM sales_data WHERE category LIKE '%무상%'"""
    params = []
    if date_from: q += " AND sale_date >= ?"; params.append(date_from)
    if date_to: q += " AND sale_date <= ?"; params.append(date_to)
    q += " ORDER BY sale_date, real_seller"
    labeled = []
    for r in conn.execute(q, params).fetchall():
        r = _decorate(r)
        tier = _cum_tier_of(r['category'])
        if not tier or is_unmanaged_seller(r['store']):
            continue
        r['tier'] = tier
        labeled.append(r)
    brands = sorted({r['brand'] for r in labeled},
                    key=lambda b: (BRAND_ORDER.index(b) if b in BRAND_ORDER else 99, b))
    if brand:
        labeled = [r for r in labeled if r['brand'] == brand]
    has_any_category = conn.execute("SELECT COUNT(*) FROM sales_data WHERE COALESCE(category,'')!=''").fetchone()[0]

    # 대상 제품(구분 건에 나온 브랜드·제품)의 유상(금액>0) 판매건 — 모든 매장 것을 읽어 기준단가 계산에도 씀
    promo_products = {(r['brand'], r['product']) for r in labeled}
    participants = {r['store'] for r in labeled}
    paid_rows = []
    if promo_products:
        q2 = """SELECT sale_date, real_seller, item_name, item_group, quantity, unit_price, total, note,
                       category, buyer FROM sales_data WHERE total > 0 AND quantity > 0"""
        p2 = []
        if date_from: q2 += " AND sale_date >= ?"; p2.append(date_from)
        if date_to: q2 += " AND sale_date <= ?"; p2.append(date_to)
        for r in conn.execute(q2, p2).fetchall():
            r = _decorate(r)
            if (r['brand'], r['product']) in promo_products and not is_unmanaged_seller(r['store']):
                paid_rows.append(r)
    conn.close()

    free_rows = [r for r in labeled if (r['total'] or 0) == 0]
    for r in free_rows:
        r['is_free'] = True
    for r in paid_rows:
        r['is_free'] = False
        r['tier'] = _cum_tier_of(r.get('category'))

    # 매장의 대표 단계(구분 라벨 중 수량이 가장 많은 것)
    tier_qty = {}
    for r in labeled:
        tier_qty.setdefault(r['store'], {}).setdefault(r['tier'], 0)
        tier_qty[r['store']][r['tier']] += r['quantity'] or 0
    store_main_tier = {st: max(tq.items(), key=lambda kv: kv[1])[0] for st, tq in tier_qty.items()}

    rows = free_rows + [r for r in paid_rows if r['store'] in participants]
    for r in rows:
        r['tier_main'] = store_main_tier.get(r['store'])
    rows.sort(key=lambda r: (r['sale_date'], r['store'], 0 if not r['is_free'] else 1))

    # 기준단가 = 부가세 포함 평균 유상 단가
    def _avg(sel):
        q_ = sum(r['quantity'] for r in sel); t_ = sum(r['total'] for r in sel)
        return (t_ / q_) if q_ else None
    price_store, price_all = {}, {}
    for r in paid_rows:
        price_store.setdefault((r['store'], r['brand'], r['product']), []).append(r)
        price_all.setdefault((r['brand'], r['product']), []).append(r)

    def _agg(keyfn, src):
        out = {}
        for r in src:
            g = out.setdefault(keyfn(r), {'paid_qty': 0, 'free_qty': 0, 'amount': 0, 'cnt': 0,
                                           'first': r['sale_date'], 'last': r['sale_date']})
            q_ = r['quantity'] or 0
            if r['is_free']:
                g['free_qty'] += q_
            else:
                g['paid_qty'] += q_
            g['amount'] += r['total'] or 0
            g['cnt'] += 1
            g['first'] = min(g['first'], r['sale_date']); g['last'] = max(g['last'], r['sale_date'])
        return out

    def _ratio(g):
        return round(g['free_qty'] / g['paid_qty'] * 100, 1) if g['paid_qty'] else 0.0

    # 추가마진 (매장 × 제품)
    margin_detail = []
    store_margin, brand_prod_margin = {}, {}
    for (st, b, pn), g in _agg(lambda r: (r['store'], r['brand'], r['product']), rows).items():
        if not g['free_qty']:
            continue
        sel = price_store.get((st, b, pn))
        ref = _avg(sel) if sel else None
        src = '매장 평균 구매단가'
        if ref is None:
            ref = _avg(price_all.get((b, pn), [])); src = '전체 매장 평균 구매단가'
        if ref is None:
            ref = 0; src = '기준단가 없음(유상 판매 내역 없음)'
        mg = round(g['free_qty'] * ref)
        margin_detail.append({'store': st, 'brand': b, 'product': pn, 'tier': store_main_tier.get(st, ''),
                              'paid_qty': g['paid_qty'], 'free_qty': g['free_qty'],
                              'ref_price': round(ref), 'ref_src': src, 'extra_margin': mg})
        store_margin[st] = store_margin.get(st, 0) + mg
        brand_prod_margin[(b, pn)] = brand_prod_margin.get((b, pn), 0) + mg
    margin_detail.sort(key=lambda x: (-store_margin.get(x['store'], 0), x['store'], -x['extra_margin']))

    stores = []
    for st, g in _agg(lambda r: r['store'], rows).items():
        exp = _cum_expected_tier(st)
        tiers = sorted(tier_qty.get(st, {}).keys(), key=lambda t: int(t.split('+')[0]))
        stores.append({'store': st, 'tier': ' / '.join(tiers), 'expected_tier': exp,
                       'check': '' if tiers == [exp] else f'확인 필요 (예상 {exp})',
                       'paid_qty': g['paid_qty'], 'free_qty': g['free_qty'], 'amount': g['amount'],
                       'cnt': g['cnt'], 'free_ratio': _ratio(g), 'extra_margin': store_margin.get(st, 0),
                       'first': g['first'], 'last': g['last']})
    stores.sort(key=lambda x: (-x['free_qty'], -x['paid_qty'], x['store']))

    products = []
    for (b, pn), g in _agg(lambda r: (r['brand'], r['product']), rows).items():
        products.append({'brand': b, 'product': pn, 'paid_qty': g['paid_qty'], 'free_qty': g['free_qty'],
                         'amount': g['amount'], 'cnt': g['cnt'], 'free_ratio': _ratio(g),
                         'extra_margin': brand_prod_margin.get((b, pn), 0)})
    products.sort(key=lambda x: (BRAND_ORDER.index(x['brand']) if x['brand'] in BRAND_ORDER else 99, -x['paid_qty']))

    tiers = []
    for t, g in _agg(lambda r: r['tier_main'], rows).items():
        sts = {r['store'] for r in rows if r['tier_main'] == t}
        tiers.append({'tier': t, 'store_count': len(sts), 'paid_qty': g['paid_qty'], 'free_qty': g['free_qty'],
                      'amount': g['amount'], 'cnt': g['cnt'], 'free_ratio': _ratio(g),
                      'extra_margin': sum(store_margin.get(x, 0) for x in sts)})
    tiers.sort(key=lambda x: int(x['tier'].split('+')[0]))

    paid_total = sum(r['quantity'] or 0 for r in rows if not r['is_free'])
    free_total = sum(r['quantity'] or 0 for r in rows if r['is_free'])
    summary = {'row_count': len(rows), 'store_count': len(participants),
               'paid_qty': paid_total, 'free_qty': free_total, 'total_qty': paid_total + free_total,
               'amount': sum(r['total'] or 0 for r in rows),
               'free_ratio': round(free_total / paid_total * 100, 1) if paid_total else 0.0,
               'extra_margin': sum(store_margin.values()),
               'has_category_data': bool(has_any_category)}
    return {'summary': summary, 'stores': stores, 'products': products, 'tiers': tiers,
            'margin_detail': margin_detail, 'rows': rows, 'brands': brands, 'brand': brand}


@app.route("/api/sales/cumulative-event")
@login_required
def api_sales_cumulative_event():
    """누적행사 실적 — 이카운트 구분란이 '9+1무상제공'/'10+1 무상제공'인 판매건 집계(기간 선택 가능)."""
    date_from = request.args.get('date_from', '').strip()
    date_to = request.args.get('date_to', '').strip()
    data = _cum_collect(date_from, date_to, request.args.get('brand', '').strip())
    data['ok'] = True
    data['date_from'] = date_from; data['date_to'] = date_to
    return jsonify(data)


@app.route("/api/sales/cumulative-event/refresh-category", methods=["POST"])
@login_required
def api_sales_cumulative_refresh_category():
    """이전에 업로드한 판매 데이터의 '구분'값을 보관된 원본 엑셀에서 다시 읽어 채운다."""
    n = _ensure_category_backfill(force=True)
    return jsonify({'ok': True, 'updated': n})


@app.route("/api/export/xlsx/cumulative-event-report")
@login_required
def export_xlsx_cumulative_event_report():
    """누적행사 실적 보고서(엑셀) — 요약 / 매장별 참여현황 / 제품별 / 상세내역."""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    date_from = request.args.get('date_from', '').strip()
    date_to = request.args.get('date_to', '').strip()
    brand_sel = request.args.get('brand', '').strip()
    data = _cum_collect(date_from, date_to, brand_sel)
    sm, stores, products, tiers, rows = data['summary'], data['stores'], data['products'], data['tiers'], data['rows']

    FNAME = '맑은 고딕'
    LGRAY = 'F2F2F2'
    thin = Side(style='thin', color='BFBFBF'); bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr = Alignment(horizontal='center', vertical='center'); lft = Alignment(horizontal='left', vertical='center')
    rgt = Alignment(horizontal='right', vertical='center')
    def mf(h): return PatternFill('solid', fgColor=h)

    def hdr(ws, row, labels, start_col=2):
        for i, h in enumerate(labels):
            c = ws.cell(row=row, column=start_col + i, value=h)
            c.font = Font(bold=True, size=9, name=FNAME); c.fill = mf(LGRAY); c.border = bdr; c.alignment = ctr

    def body(ws, row, vals, aligns, numcols=(), start_col=2):
        for i, v in enumerate(vals):
            c = ws.cell(row=row, column=start_col + i, value=v)
            c.font = Font(size=9, name=FNAME); c.border = bdr; c.alignment = aligns[i]
            if i in numcols: c.number_format = '#,##0'

    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '요약'
    ws.column_dimensions['A'].width = 2
    ws.merge_cells('B2:I2')
    c = ws['B2']; c.value = '누적행사 실적 보고 (9+1 / 10+1 무상제공)'
    c.font = Font(bold=True, size=16, name=FNAME); c.alignment = ctr
    ws.row_dimensions[2].height = 26
    ws.merge_cells('B3:I3')
    c = ws['B3']; c.value = f"기간: {date_from or '전체'} ~ {date_to or '전체'}   ·   브랜드: {brand_sel or '전체'}   ·   이카운트 '구분'란이 N+M 무상제공인 판매건 기준"
    c.font = Font(size=10, name=FNAME)
    kpis = [('참여 매장', f"{sm['store_count']}개"), ('유상 수량', f"{sm['paid_qty']:,}대"),
            ('무상 증정 수량', f"{sm['free_qty']:,}대"), ('무상 비율', f"{sm['free_ratio']}%"),
            ('판매 건수', f"{sm['row_count']}건"), ('유상 합계금액', f"{sm['amount']:,}원"),
            ('매장 추가마진 합계', f"{sm['extra_margin']:,}원")]
    for i, (k, v) in enumerate(kpis):
        a = ws.cell(row=5, column=2 + i, value=k); a.font = Font(size=9, name=FNAME); a.fill = mf(LGRAY); a.border = bdr; a.alignment = lft
        b = ws.cell(row=6, column=2 + i, value=v); b.font = Font(size=11, name=FNAME); b.border = bdr; b.alignment = lft
    ri = 8
    ws.cell(row=ri, column=2, value='혜택 단계별 현황').font = Font(bold=True, size=12, name=FNAME)
    ri += 1
    hdr(ws, ri, ['혜택 단계', '참여 매장', '유상 수량', '무상 수량', '무상 비율(%)', '판매 건수', '유상 금액', '추가마진'])
    ri += 1
    for t in tiers:
        body(ws, ri, [t['tier'], t['store_count'], t['paid_qty'], t['free_qty'], t['free_ratio'], t['cnt'], t['amount'], t['extra_margin']],
             [ctr, rgt, rgt, rgt, rgt, rgt, rgt, rgt], numcols=(1, 2, 3, 5, 6, 7))
        ri += 1
    ri += 1
    ws.cell(row=ri, column=2, value='※ 베이비하우스 영통점은 9+1, 그 외 매장은 10+1 혜택입니다. 무상 수량 = 금액이 0원인 증정분, 유상 수량 = 같은 기간 같은 제품의 유상 구매분. 추가마진 = 무상 수량 × 매장의 평균 구매단가(부가세 포함).').font = Font(size=9, name=FNAME, color='C00000')
    if not sm['has_category_data']:
        ri += 1
        ws.cell(row=ri, column=2, value="※ 저장된 판매 데이터에 '구분' 값이 없습니다. 판매실적 탭에서 '구분 다시 읽기'를 실행하거나 판매 파일을 다시 업로드해주세요.").font = Font(size=9, name=FNAME, color='C00000')
    for ci, w in zip(range(2, 10), [16, 16, 14, 14, 14, 14, 16, 16]):
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws2 = wb.create_sheet('매장별 참여현황')
    ws2.column_dimensions['A'].width = 2
    labels = ['매장명', '적용 단계', '유상 수량', '무상 수량', '무상 비율(%)', '판매 건수', '유상 금액', '추가마진', '첫 일자', '마지막 일자', '확인']
    ws2.merge_cells('B2:L2')
    c = ws2['B2']; c.value = '매장별 참여현황'; c.font = Font(bold=True, size=14, name=FNAME)
    hdr(ws2, 4, labels)
    ri = 5
    for st in stores:
        body(ws2, ri, [st['store'], st['tier'], st['paid_qty'], st['free_qty'], st['free_ratio'], st['cnt'],
                        st['amount'], st['extra_margin'], st['first'], st['last'], st['check']],
             [lft, ctr, rgt, rgt, rgt, rgt, rgt, rgt, ctr, ctr, lft], numcols=(2, 3, 5, 6, 7))
        ri += 1
    body(ws2, ri, ['합계', '', sm['paid_qty'], sm['free_qty'], sm['free_ratio'], sm['row_count'], sm['amount'], sm['extra_margin'], '', '', ''],
         [lft, ctr, rgt, rgt, rgt, rgt, rgt, rgt, ctr, ctr, lft], numcols=(2, 3, 5, 6, 7))
    for cc in range(2, 13): ws2.cell(row=ri, column=cc).font = Font(bold=True, size=9, name=FNAME)
    for ci, w in zip(range(2, 13), [26, 11, 11, 11, 12, 10, 14, 14, 12, 12, 18]):
        ws2.column_dimensions[get_column_letter(ci)].width = w
    ws2.freeze_panes = 'B5'

    ws3 = wb.create_sheet('제품별')
    ws3.column_dimensions['A'].width = 2
    ws3.merge_cells('B2:I2')
    c = ws3['B2']; c.value = '제품별 현황'; c.font = Font(bold=True, size=14, name=FNAME)
    hdr(ws3, 4, ['브랜드', '제품명', '유상 수량', '무상 수량', '무상 비율(%)', '판매 건수', '유상 금액', '추가마진'])
    ri = 5
    for pr in products:
        body(ws3, ri, [pr['brand'], pr['product'], pr['paid_qty'], pr['free_qty'], pr['free_ratio'], pr['cnt'], pr['amount'], pr['extra_margin']],
             [lft, lft, rgt, rgt, rgt, rgt, rgt, rgt], numcols=(2, 3, 5, 6, 7))
        ri += 1
    for ci, w in zip(range(2, 10), [14, 26, 11, 11, 12, 10, 14, 14]):
        ws3.column_dimensions[get_column_letter(ci)].width = w

    ws4 = wb.create_sheet('상세내역')
    ws4.column_dimensions['A'].width = 2
    hdr(ws4, 2, ['일자', '매장명', '구분', '브랜드', '제품명', '수량', '금액', '유무상', '특이사항(비고)'])
    ri = 3
    for r in rows:
        body(ws4, ri, [r['sale_date'], r['store'], r['category'], r['brand'], r['product'], r['quantity'], r['total'],
                        '무상' if r['is_free'] else '유상', r.get('note') or ''],
             [ctr, lft, ctr, lft, lft, rgt, rgt, ctr, lft], numcols=(5, 6))
        ri += 1
    for ci, w in zip(range(2, 11), [12, 26, 16, 12, 28, 8, 12, 8, 30]):
        ws4.column_dimensions[get_column_letter(ci)].width = w
    ws4.freeze_panes = 'B3'

    # 매장×제품 추가마진 상세
    ws5 = wb.create_sheet('매장별 추가마진')
    ws5.column_dimensions['A'].width = 2
    ws5.merge_cells('B2:K2')
    c = ws5['B2']; c.value = '매장별 추가마진 (무상 수량 × 기준단가)'; c.font = Font(bold=True, size=14, name=FNAME)
    hdr(ws5, 4, ['매장명', '적용 단계', '브랜드', '제품명', '유상 수량', '무상 수량', '기준단가', '추가마진', '기준단가 출처'])
    ri = 5
    for m_ in data['margin_detail']:
        body(ws5, ri, [m_['store'], m_['tier'], m_['brand'], m_['product'], m_['paid_qty'], m_['free_qty'],
                       m_['ref_price'], m_['extra_margin'], m_['ref_src']],
             [lft, ctr, lft, lft, rgt, rgt, rgt, rgt, lft], numcols=(4, 5, 6, 7))
        ri += 1
    body(ws5, ri, ['합계', '', '', '', '', sm['free_qty'], '', sm['extra_margin'], ''],
         [lft, ctr, lft, lft, rgt, rgt, rgt, rgt, lft], numcols=(4, 5, 6, 7))
    for cc in range(2, 11): ws5.cell(row=ri, column=cc).font = Font(bold=True, size=9, name=FNAME)
    for ci, w in zip(range(2, 11), [26, 10, 12, 26, 10, 10, 12, 14, 28]):
        ws5.column_dimensions[get_column_letter(ci)].width = w
    ws5.freeze_panes = 'B5'

    # 기초데이터: 업로드했던 이카운트 원본 시트 복원 (행사별 실적 보고서와 동일 방식)
    try:
        covered_ym = sorted(set(r['sale_date'][:7] for r in rows if r.get('sale_date')))
        if covered_ym:
            import base64 as _b64_cum
            conn_raw = get_db()
            ph = ' OR '.join(['months LIKE ?'] * len(covered_ym))
            raw_files = conn_raw.execute(
                f"SELECT filename, file_b64, months FROM sales_upload_file WHERE {ph}",
                [f"%{ym}%" for ym in covered_ym]).fetchall()
            conn_raw.close()
            used = set(wb.sheetnames)
            if len(raw_files) <= 3:
                for fname_orig, fb64, months_str in raw_files:
                    try:
                        src_wb = _load_workbook_resilient(_b64_cum.b64decode(fb64))
                        if src_wb is None: continue
                        for sn in src_wb.sheetnames:
                            tab = f"기초_{months_str.split(',')[0][5:]}월_{sn}"[:31]
                            base_tab = tab; suf = 1
                            while tab in used:
                                tab = f"{base_tab[:28]}_{suf}"; suf += 1
                            ws_raw = wb.create_sheet(tab)
                            _copy_sheet_with_style(src_wb[sn], ws_raw)
                            used.add(tab)
                    except Exception:
                        continue
    except Exception:
        pass

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = f"누적행사_실적보고서_{datetime.now().strftime('%Y%m%d')}.xlsx"
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=fname)


@app.route("/api/export/xlsx/weekly")
@login_required
def export_xlsx_weekly():
    from datetime import datetime as dt2, timedelta
    year   = request.args.get("year",   str(datetime.now().year))
    month  = request.args.get("month",  "")
    seller = request.args.get("seller", "").strip()
    date_from = request.args.get("date_from", "").strip()  # 수정1: 날짜 범위 지정 다운로드
    date_to   = request.args.get("date_to", "").strip()
    conn   = get_db()

    qp = ["sale_date != ''"]
    pp = []
    if date_from and date_to:
        qp.append("sale_date >= ? AND sale_date <= ?"); pp.append(date_from); pp.append(date_to)
    elif month:
        qp.append("sale_date LIKE ?"); pp.append(f"{year}-{month.zfill(2)}%")
    else:
        qp.append("sale_date LIKE ?"); pp.append(f"{year}%")
    if seller: qp.append("real_seller = ?"); pp.append(seller)

    # 주차 목록
    week_rows = [dict(r) for r in conn.execute(f"""
        SELECT strftime('%Y-%W',sale_date) wk, MIN(sale_date) md,
               COUNT(*) cnt, SUM(quantity) qty, SUM(total) total
        FROM sales_data WHERE {' AND '.join(qp)} AND sale_date!=''
        GROUP BY wk ORDER BY wk""", pp).fetchall()]

    def wr(ds):
        d = dt2.strptime(ds, "%Y-%m-%d")
        sun = d - timedelta(days=(d.weekday()+1) % 7)
        return sun.strftime("%Y-%m-%d"), (sun+timedelta(days=6)).strftime("%Y-%m-%d")

    for r in week_rows:
        try: r['ws'], r['we'] = wr(r['md'])
        except: r['ws'] = r['we'] = ''

    def month_week_label(ws_str):
        """해당 주(일요일 시작)의 '월 몇째주'와 'M/D~M/D' 형식 라벨 계산
        (예: 2026-08-09 시작 주 → '8월 2주차', 날짜는 '8/9 ~ 8/15')"""
        try:
            sun = dt2.strptime(ws_str, "%Y-%m-%d")
        except Exception:
            return '', ''
        mo = sun.month
        # 해당 월 1일이 속한 주의 일요일부터 세어, 몇 번째 일요일인지 계산
        first_of_month = sun.replace(day=1)
        first_sunday = first_of_month - timedelta(days=(first_of_month.weekday()+1) % 7)
        week_no = (sun - first_sunday).days // 7 + 1
        end = sun + timedelta(days=6)
        date_range = f"{sun.month}/{sun.day} ~ {end.month}/{end.day}"
        return f"{mo}월 {week_no}주차", date_range

    # 단일 주(또는 지정 범위가 1주 이내)인 경우, 참조 양식과 동일한 타이틀 라벨 사용
    single_week_label = ''
    if len(week_rows) >= 1:
        mw, dr = month_week_label(week_rows[0]['ws'])
        if mw:
            single_week_label = f"{mw} ({dr})"

    weeks = week_rows
    brands = BRAND_ORDER

    # 주차 × 브랜드 × 매장 인덱스 조회
    raw = conn.execute(f"""
        SELECT strftime('%Y-%W',sale_date) wk, item_group, item_name,
               SUM(total) total, SUM(quantity) qty, real_seller
        FROM sales_data WHERE {' AND '.join(qp)} AND sale_date!=''
        GROUP BY wk, item_name, real_seller""", pp).fetchall()

    # 매장 목록 (업체구분 순) — 수정2: 전체 조건(qp/pp)을 재사용해야 date_from/date_to 모드에서도 정상 조회됨
    sellers_raw = conn.execute(
        f"SELECT DISTINCT real_seller FROM sales_data WHERE {' AND '.join(qp)} AND real_seller!=''",
        pp).fetchall()
    sellers_list = [r[0] for r in sellers_raw]

    # 매장별 채널(오프라인/백화점) 조회 — 서양네트웍스/가이아코퍼레이션은 맨 아래 배치
    seller_channel = _best_channels(conn)

    def bk(nm):
        nm=(nm or '').lower()
        if '베이비하우스' in nm: return (0,nm)
        if '링크맘' in nm or '베네피아' in nm or '베이비플러스' in nm: return (1,nm)
        if '베이비파크' in nm: return (2,nm)
        if '베이비스토리' in nm or '베이비스토어' in nm: return (3,nm)
        if '베이비세븐' in nm: return (4,nm)
        return (9,nm)

    def sort_key(s):
        # 백화점 채널은 항상 맨 아래(기타 다음)로 배치
        if seller_channel.get(s, '') == '백화점':
            return (99, (s or '').lower())
        return bk(s)

    sellers_list.sort(key=sort_key)

    # 업체구분 파악 — 매장명 기반 정확한 브랜드/채널 감지 (branches.note는 자유 메모라 사용하지 않음)
    def detect_group_for_export(seller_name):
        if seller_channel.get(seller_name, '') == '백화점':
            return '백화점'
        nm = (seller_name or '').lower().replace(' ','').replace('_','')
        if '베이비하우스' in nm: return '베이비하우스'
        if '링크맘' in nm or '베네피아' in nm or '베이비플러스' in nm: return '링크맘'
        if '베이비파크' in nm: return '베이비파크'
        # 수정1: 베이비스토어(다산)는 베이비스토리와 별도 매장/그룹
        if '베이비스토어' in nm: return '베이비스토어'
        if '베이비스토리' in nm: return '베이비스토리'
        if '베이비세븐' in nm: return '베이비세븐'
        return '기타'

    branch_group = {s: detect_group_for_export(s) for s in sellers_list}

    # 수정2+4: 브랜드별 제품 목록 수집 (제품별관리 양식 참고 — 브랜드 아래 제품별 서브컬럼)
    # 수정1: 제품별관리와 동일한 커스텀 순서/라벨 적용, 수정2: 타프토이즈는 세부 제품 나열 없이 단일 컬럼
    import re as _re_wp
    brand_products = {}  # {brand: [product_label, ...]}
    seen_products = set()
    for r in raw:
        b = remap_group(r[1], r[2])
        if not b or b == '기타': continue
        if is_product_excluded(b, r[2]): continue  # 수정2
        if b == '타프토이즈':
            brand_products.setdefault(b, ['전체'])
            continue
        custom_label = get_custom_product_label(b, r[2])
        if custom_label:
            label = custom_label
        else:
            norm = normalize_item_name(r[2])
            label = _re_wp.sub(r'^\[[^\]]+\]', '', norm).strip()
        key = (b, label)
        if key in seen_products: continue
        seen_products.add(key)
        brand_products.setdefault(b, []).append(label)
    for b in brand_products:
        if b == '타프토이즈': continue
        brand_products[b] = sort_product_labels(b, brand_products[b])

    def match_brand_product_wk(brand, item_name):
        item_name = item_name or ''
        if is_product_excluded(brand, item_name): return None  # 수정2
        if brand == '타프토이즈':
            return '전체'
        custom_label = get_custom_product_label(brand, item_name)
        if custom_label:
            return custom_label if custom_label in brand_products.get(brand, []) else None
        for label in brand_products.get(brand, []):
            if label in item_name:
                return label
        return None

    # {(wk, brand, seller, product_label): val}
    prod_idx_wk = {}
    for r in raw:
        b = remap_group(r[1], r[2])
        if not b or b == '기타': continue
        pl = match_brand_product_wk(b, r[2])
        if not pl: continue
        s_nm = r[5] if len(r) > 5 else ''
        key = (r[0], b, s_nm, pl)
        if key not in prod_idx_wk: prod_idx_wk[key] = {'total':0,'qty':0}
        prod_idx_wk[key]['total'] += r[3] or 0
        prod_idx_wk[key]['qty']   += r[4] or 0

    # 값이 하나도 없는 제품 열은 빼서 파일 크기를 줄인다
    _used_wk = {(k[1], k[3]) for k, v in prod_idx_wk.items() if v['total'] or v['qty']}
    for _b in list(brand_products):
        brand_products[_b] = [l for l in brand_products[_b] if (_b, l) in _used_wk]
    _cols_w = 4 + len(weeks) * (sum(len(v)+1 for v in brand_products.values() if v) + 1)
    if _cols_w > 16000:
        return ("엑셀 열 개수 한도(16,384)를 넘습니다. 월 또는 기간(주)을 좁혀서 다시 내려받아 주세요.",
                400, {'Content-Type': 'text/plain; charset=utf-8'})

    # ── idx: {(wk, brand, seller): {total, qty}} — 매장별 브랜드별 주차별 집계 ──
    idx_seller = {}  # (wk, brand, seller) → {total, qty}
    for r in raw:
        brand = remap_group(r[1], r[2])
        if not brand or brand == '기타': continue
        # r = (wk, item_group, item_name, total, qty, real_seller)
        s_nm = r[5] if len(r) > 5 else ''
        key3 = (r[0], brand, s_nm)
        if key3 not in idx_seller: idx_seller[key3] = {'total':0,'qty':0}
        idx_seller[key3]['total'] += r[3] or 0
        idx_seller[key3]['qty']   += r[4] or 0

    # {(wk, brand): {total, qty}}
    idx = {}
    for r in raw:
        brand = remap_group(r[1], r[2])
        if not brand or brand == '기타': continue
        key = (r[0], brand)
        if key not in idx: idx[key] = {'total':0,'qty':0}
        idx[key]['total'] += r[3] or 0
        idx[key]['qty']   += r[4] or 0

    # 주차별 제품 상세 (색상 통합)
    items_by_week = {}
    for r in raw:
        wk = r[0]
        brand = remap_group(r[1], r[2])
        norm  = normalize_item_name(r[2])
        k = (brand, norm)
        if wk not in items_by_week: items_by_week[wk] = {}
        if k not in items_by_week[wk]: items_by_week[wk][k] = {'item_group':brand,'item_name':norm,'qty':0,'total':0}
        items_by_week[wk][k]['qty']   += r[4] or 0
        items_by_week[wk][k]['total'] += r[3] or 0

    # ── 스타일 팔레트 (월별과 동일) ──
    WHITE      = "FFFFFF"
    GRAY_LIGHT = "F2F2F2"
    FONT_BLACK = "000000"
    FONT_GRAY  = "595959"
    thin_bdr   = Side(style='thin', color='BFBFBF')
    no_bdr     = Side(style=None)
    bdr_left   = Border(left=thin_bdr,right=thin_bdr,top=thin_bdr,bottom=thin_bdr)
    bdr_none   = Border(left=no_bdr,right=no_bdr,top=no_bdr,bottom=no_bdr)
    center     = Alignment(horizontal="center",vertical="center")
    right      = Alignment(horizontal="right",vertical="center")
    left       = Alignment(horizontal="left",vertical="center")
    num_fmt    = '#,##0'
    mf  = _cached_fill
    mft = _cached_font

    wb  = openpyxl.Workbook()
    col_start = 5  # A=여백, B=업체구분, C=거래처명, D=실적용, E부터 데이터

    def build_brand_sheet(wb_ref, title, field, is_first=False):
        ws = wb_ref.active if is_first else wb_ref.create_sheet(title)
        if is_first: ws.title = title

        HDR_BG2 = mf("F2F2F2")
        dotted = Side(style='hair', color='808080')

        brand_widths = {b: len(brand_products.get(b, [])) + 1 for b in brands if brand_products.get(b)}
        active_brands = [b for b in brands if b in brand_widths]
        week_width = sum(brand_widths.values()) + 1  # +1 = 주 총합계
        total_cols = col_start - 1 + len(weeks) * week_width
        _compact = (len(sellers_list) + 15) * total_cols > 120000  # 칸이 아주 많으면 0값 칸·점선 테두리를 생략해 파일 크기 축소

        ws.column_dimensions['A'].width = 2.5

        field_label = '판매금액' if field=='total' else '판매수량'
        ws.merge_cells(f"B2:{get_column_letter(min(9,total_cols))}2")
        title_text = f"※ 거래처별 브랜드·제품별 {field_label}_{single_week_label}" if single_week_label \
            else f"오프라인 주별 브랜드·제품별 {field_label} 정리_{year}"
        c = ws.cell(row=2,column=2,value=title_text)
        c.fill=mf(WHITE); c.font=mft(FONT_BLACK,True,12); c.alignment=left
        ws.row_dimensions[2].height=22

        # 행3: 업체구분/거래처명/실적용거래처명 (3~5행 세로 병합)
        for ci,h in zip(range(2,5), ["업체구분","거래처명","실적용거래처명"]):
            c = ws.cell(row=3,column=ci,value=h)
            c.fill=HDR_BG2; c.font=mft(FONT_BLACK,True,10); c.alignment=center
            ws.merge_cells(start_row=3, start_column=ci, end_row=5, end_column=ci)

        # 행3: 주차 헤더
        col = col_start
        for i,r in enumerate(weeks):
            end_col = col + week_width - 1
            mw, dr = month_week_label(r['ws'])
            ws.merge_cells(f"{get_column_letter(col)}3:{get_column_letter(end_col)}3")
            label = f"{mw} ({dr})" if mw else f"{i+1}주차 ({r['ws']}~{r['we']})"
            c = ws.cell(row=3,column=col,value=label)
            c.fill=HDR_BG2; c.font=mft(FONT_BLACK,True,10); c.alignment=center
            col += week_width
        ws.row_dimensions[3].height=18

        # 행4: 브랜드, 행5: 제품명+소계
        col = col_start
        for i,r in enumerate(weeks):
            for b in active_brands:
                bw = brand_widths[b]
                end_col = col + bw - 1
                ws.merge_cells(f"{get_column_letter(col)}4:{get_column_letter(end_col)}4")
                c = ws.cell(row=4,column=col,value=b)
                c.fill=HDR_BG2; c.font=mft(FONT_BLACK,True,9); c.alignment=center
                for pi, plabel in enumerate(brand_products[b]):
                    c2 = ws.cell(row=5,column=col+pi,value=plabel)
                    c2.fill=HDR_BG2; c2.font=mft(FONT_BLACK,False,8); c2.alignment=center
                c3 = ws.cell(row=5,column=col+bw-1,value="소계")
                c3.fill=HDR_BG2; c3.font=mft(FONT_BLACK,True,8); c3.alignment=center
                col += bw
            c = ws.cell(row=4,column=col,value="주합계")
            ws.merge_cells(f"{get_column_letter(col)}4:{get_column_letter(col)}5")
            c.fill=HDR_BG2; c.font=mft(FONT_BLACK,True,9); c.alignment=center
            col += 1
        ws.row_dimensions[4].height=16; ws.row_dimensions[5].height=16

        # 컬럼 너비
        ws.column_dimensions['B'].width=12; ws.column_dimensions['C'].width=22; ws.column_dimensions['D'].width=24
        num_w = 10 if field=='total' else 7
        for ci in range(col_start, total_cols+1):
            ws.column_dimensions[get_column_letter(ci)].width = num_w

        def write_group_subtotal_wk(grp_name, grp_seller_list):
            nonlocal ri
            ws.cell(row=ri, column=2, value=f"{grp_name} 소계")
            ws.merge_cells(start_row=ri, start_column=2, end_row=ri, end_column=4)
            c = ws.cell(row=ri, column=2)
            c.fill = HDR_BG2; c.font = mft(FONT_BLACK, True, 9); c.alignment = left
            col2 = col_start
            for r in weeks:
                wk = r['wk']
                wk_grp_total = 0
                for b in active_brands:
                    bw = brand_widths[b]
                    b_grp_total = 0
                    for pi, plabel in enumerate(brand_products[b]):
                        pv = sum(prod_idx_wk.get((wk, b, s, plabel), {}).get(field, 0) for s in grp_seller_list)
                        if _compact and not pv: continue
                        c2 = ws.cell(row=ri, column=col2+pi, value=pv if pv else 0)
                        c2.fill = HDR_BG2; c2.font = mft(FONT_BLACK, False, 8); c2.alignment = right
                        if field=='total': c2.number_format = num_fmt
                        b_grp_total += pv
                    cs = ws.cell(row=ri, column=col2+bw-1, value=b_grp_total if b_grp_total else 0)
                    cs.fill = HDR_BG2; cs.font = mft(FONT_BLACK, True, 8); cs.alignment = right
                    if field=='total': cs.number_format = num_fmt
                    wk_grp_total += b_grp_total
                    col2 += bw
                cm = ws.cell(row=ri, column=col2, value=wk_grp_total if wk_grp_total else 0)
                cm.fill = HDR_BG2; cm.font = mft(FONT_BLACK, True, 9); cm.alignment = right
                if field=='total': cm.number_format = num_fmt
                col2 += 1
            ws.row_dimensions[ri].height = 15
            ri += 1

        # 데이터 행 (6행~) — 업체구분별 묶어서 소계 삽입 (수정3)
        ri = 6
        prev_grp = None
        current_group_sellers = []
        for s in sellers_list:
            grp = branch_group.get(s, '')
            if prev_grp is not None and grp != prev_grp and current_group_sellers:
                write_group_subtotal_wk(prev_grp, current_group_sellers)
                current_group_sellers = []
            gv = grp if grp != prev_grp else ''
            prev_grp = grp
            current_group_sellers.append(s)

            for ci,val in enumerate([gv,s,s],2):
                c=ws.cell(row=ri,column=ci,value=val)
                c.font=mft(FONT_BLACK if ci>2 else FONT_GRAY,False,9); c.alignment=left

            col2 = col_start
            for r in weeks:
                wk = r['wk']
                wk_total = 0
                for b in active_brands:
                    bw = brand_widths[b]
                    b_total = 0
                    for pi, plabel in enumerate(brand_products[b]):
                        val = prod_idx_wk.get((wk, b, s, plabel), {}).get(field, 0)
                        if _compact and not val: continue
                        c = ws.cell(row=ri, column=col2+pi, value=val if val else 0)
                        c.font = mft(FONT_BLACK, False, 8); c.alignment = right
                        if field=='total': c.number_format = num_fmt
                        b_total += val
                    cs = ws.cell(row=ri, column=col2+bw-1, value=b_total if b_total else 0)
                    cs.font = mft(FONT_BLACK, True, 8); cs.alignment = right
                    if field=='total': cs.number_format = num_fmt
                    wk_total += b_total
                    col2 += bw
                cm = ws.cell(row=ri, column=col2, value=wk_total if wk_total else 0)
                cm.font = mft(FONT_BLACK, True, 9); cm.alignment = right
                if field=='total': cm.number_format = num_fmt
                col2 += 1
            ws.row_dimensions[ri].height = 14
            ri += 1

        if current_group_sellers:
            write_group_subtotal_wk(prev_grp, current_group_sellers)

        # 수정5: 하단 총합계 행
        tot_row = ri
        ws.cell(row=tot_row, column=2, value="총합계")
        ws.merge_cells(start_row=tot_row, start_column=2, end_row=tot_row, end_column=4)
        tc = ws.cell(row=tot_row, column=2)
        tc.fill = HDR_BG2; tc.font = mft(FONT_BLACK, True, 10); tc.alignment = center
        col2 = col_start
        for r in weeks:
            wk = r['wk']
            wk_grand = 0
            for b in active_brands:
                bw = brand_widths[b]
                b_grand = 0
                for pi, plabel in enumerate(brand_products[b]):
                    pv = sum(prod_idx_wk.get((wk, b, s, plabel), {}).get(field, 0) for s in sellers_list)
                    if _compact and not pv: continue
                    c2 = ws.cell(row=tot_row, column=col2+pi, value=pv if pv else 0)
                    c2.fill = HDR_BG2; c2.font = mft(FONT_BLACK, True, 8); c2.alignment = right
                    if field=='total': c2.number_format = num_fmt
                    b_grand += pv
                cs = ws.cell(row=tot_row, column=col2+bw-1, value=b_grand if b_grand else 0)
                cs.fill = HDR_BG2; cs.font = mft(FONT_BLACK, True, 8); cs.alignment = right
                if field=='total': cs.number_format = num_fmt
                wk_grand += b_grand
                col2 += bw
            cm = ws.cell(row=tot_row, column=col2, value=wk_grand if wk_grand else 0)
            cm.fill = HDR_BG2; cm.font = mft(FONT_BLACK, True, 9); cm.alignment = right
            if field=='total': cm.number_format = num_fmt
            col2 += 1
        ws.row_dimensions[tot_row].height = 18

        # 수정6: 안쪽 점선(hair) 테두리
        last_col = col_start + len(weeks)*week_width - 1
        for r_ in range(3, (tot_row+1) if not _compact else 3):
            for c_ in range(2, last_col+1):
                cell = ws.cell(row=r_, column=c_)
                left_s  = dotted if c_ > 2 else None
                right_s = dotted if c_ < last_col else None
                top_s   = dotted if r_ > 3 else None
                bottom_s= dotted if r_ < tot_row else None
                cell.border = _hair_border(left_s, right_s, top_s, bottom_s)

        ws.freeze_panes = get_column_letter(col_start) + '6'

    # ── 시트1: 주별 요약 (세로형 — 출력 최적화) ──
    ws_sum = wb.active; ws_sum.title="주별 요약"
    ws_sum.column_dimensions['A'].width = 2.5

    # 타이틀
    ws_sum.merge_cells("B2:H2")
    title_text_sum = f"※ 거래처별 브랜드 판매실적_{single_week_label}" if single_week_label \
        else f"주별 판매 실적 요약_{year}"
    c=ws_sum.cell(row=2,column=2,value=title_text_sum)
    c.fill=mf(WHITE); c.font=mft(FONT_BLACK,True,12); c.alignment=left
    ws_sum.row_dimensions[2].height=22

    # 헤더행
    sum_hdrs=['주차','기간','브랜드','판매금액(원)','판매수량','비율(%)','누계금액(원)']
    for ci,h in enumerate(sum_hdrs,2):
        c=ws_sum.cell(row=3,column=ci,value=h)
        c.fill=mf(GRAY_LIGHT); c.font=mft(FONT_GRAY,True,10); c.alignment=center; c.border=bdr_left
    ws_sum.row_dimensions[3].height=20

    ri=4
    cumulative=0
    for i,r in enumerate(weeks):
        wk=r['wk']
        wk_total=r.get('total',0) or 0; wk_qty=r.get('qty',0) or 0; wk_cnt=r.get('cnt',0) or 0
        cumulative+=wk_total
        mw, dr = month_week_label(r['ws'])
        wk_label = mw or f"{i+1}주차"
        period_label = dr and f"{r['ws']}~{r['we']}" or f"{r['ws']}~{r['we']}"

        # 주차 소계 행
        ws_sum.cell(row=ri,column=2,value=wk_label).fill=mf(GRAY_LIGHT)
        ws_sum.cell(row=ri,column=3,value=f"{r['ws']}~{r['we']}").fill=mf(GRAY_LIGHT)
        ws_sum.cell(row=ri,column=4,value="전체 합계").fill=mf(GRAY_LIGHT)
        for ci,val in [(5,wk_total),(6,wk_qty),(7,100.0),(8,cumulative)]:
            c=ws_sum.cell(row=ri,column=ci,value=val)
            c.fill=mf(GRAY_LIGHT); c.font=mft(FONT_GRAY,True,10)
            c.border=bdr_none; c.alignment=right
            if ci in (5,8): c.number_format=num_fmt
            if ci==7: c.number_format='0.0'
        for ci in range(2,4):
            ws_sum.cell(row=ri,column=ci).font=mft(FONT_GRAY,True,10)
            ws_sum.cell(row=ri,column=ci).border=bdr_left
        ws_sum.row_dimensions[ri].height=18
        ri+=1

        # 브랜드별 세부 행 (해당 주차)
        for b in brands:
            bv = sum(idx_seller.get((wk,b,s),{}).get('total',0) for s in sellers_list)
            bq = sum(idx_seller.get((wk,b,s),{}).get('qty',0) for s in sellers_list)
            if bv == 0: continue
            pct = round(bv/wk_total*100,1) if wk_total else 0
            ws_sum.cell(row=ri,column=2,value="")
            ws_sum.cell(row=ri,column=3,value="")
            ws_sum.cell(row=ri,column=4,value=f"  └ {b}")
            for ci,val in [(5,bv),(6,bq),(7,pct),(8,"")]:
                c=ws_sum.cell(row=ri,column=ci,value=val)
                c.border=bdr_none; c.alignment=right
                if ci==5 and isinstance(val,int): c.number_format=num_fmt
                if ci==7: c.number_format='0.0'
            ws_sum.row_dimensions[ri].height=16
            ri+=1

        # 구분 공백행
        ws_sum.row_dimensions[ri].height=6; ri+=1

    # 열 너비
    for ci,w in enumerate([10,28,18,16,10,10,16],2):
        ws_sum.column_dimensions[get_column_letter(ci)].width=w

    # ── 시트2: 주별 브랜드 요약 (브랜드 아래 제품 표시) — 순서 조정: 요약 다음 바로 배치 ──
    ws5 = wb.create_sheet("주별 브랜드 요약")
    ws5.column_dimensions['A'].width = 2.5

    # ── 시트2: 브랜드별 금액 ──
    build_brand_sheet(wb, "브랜드별 금액", "total", False)
    # ── 시트3: 브랜드별 수량 ──
    build_brand_sheet(wb, "브랜드별 수량", "qty", False)

    # ── 시트2(먼저 생성해둔 ws5)에 주별 브랜드 요약 내용 채우기 ──
    ws5.merge_cells("B2:G2")
    title_text_5 = f"※ 거래처별 브랜드 판매실적_{single_week_label}" if single_week_label \
        else f"주별 브랜드 요약_{year}"
    c=ws5.cell(row=2,column=2,value=title_text_5)
    c.fill=mf(WHITE); c.font=mft(FONT_BLACK,True,12); c.alignment=left
    ws5.row_dimensions[2].height=22

    # 전체 주별×브랜드×제품 집계
    brand_week_prod = {}   # {wk: {brand: {prod_norm: {qty, total}}}}
    brand_week_total = {}  # {wk: {brand: {qty, total}}}
    for wk_info in weeks:
        wk = wk_info['wk']
        brand_week_prod[wk]  = {}
        brand_week_total[wk] = {}
        for k, item in items_by_week.get(wk, {}).items():
            b = item['item_group']
            norm = normalize_item_name(item['item_name'])
            if b not in brand_week_prod[wk]:
                brand_week_prod[wk][b]  = {}
                brand_week_total[wk][b] = {'qty':0,'total':0}
            if norm not in brand_week_prod[wk][b]:
                brand_week_prod[wk][b][norm] = {'qty':0,'total':0}
            brand_week_prod[wk][b][norm]['qty']   += item['qty']
            brand_week_prod[wk][b][norm]['total'] += item['total']
            brand_week_total[wk][b]['qty']   += item['qty']
            brand_week_total[wk][b]['total'] += item['total']

    # 헤더
    ws5h = ['주차','기간','브랜드/제품','판매금액(원)','판매수량','비율(%)']
    for ci,h in enumerate(ws5h,2):
        c=ws5.cell(row=3,column=ci,value=h)
        c.fill=mf(GRAY_LIGHT); c.font=mft(FONT_GRAY,True,10)
        c.alignment=center; c.border=bdr_none
    ws5.row_dimensions[3].height=20

    ri5=4
    for i, wk_info in enumerate(weeks):
        wk = wk_info['wk']
        wk_total_val = sum(v['total'] for v in brand_week_total.get(wk,{}).values()) or 1
        mw, dr = month_week_label(wk_info['ws'])
        wk_label = mw or f"{i+1}주차"
        period_label = f"{wk_info['ws']}~{wk_info['we']}"

        # 전체 합계행
        wk_sum = sum(v['total'] for v in brand_week_total.get(wk,{}).values())
        wk_qty = sum(v['qty'] for v in brand_week_total.get(wk,{}).values())
        for ci,v in enumerate([wk_label, period_label, '전체 합계', wk_sum, wk_qty, 100.0],2):
            c=ws5.cell(row=ri5,column=ci,value=v)
            c.font=mft(FONT_BLACK,True,10); c.alignment=right if ci>=5 else (center if ci<=3 else left)
            c.fill=mf(GRAY_LIGHT)
            if ci==5: c.number_format=num_fmt
            if ci==7: c.number_format='0.0'
        ws5.row_dimensions[ri5].height=18; ri5+=1

        for b in brands:
            bt = brand_week_total.get(wk,{}).get(b)
            if not bt or bt['total']==0: continue
            pct_b = round(bt['total']/wk_total_val*100,1)

            # 브랜드행
            for ci,v in enumerate(['','', f'  └ {b}', bt['total'], bt['qty'], pct_b],2):
                c=ws5.cell(row=ri5,column=ci,value=v)
                c.font=mft(FONT_BLACK,True,9); c.alignment=right if ci>=5 else left
                if ci==5: c.number_format=num_fmt
                if ci==7: c.number_format='0.0'
            ws5.row_dimensions[ri5].height=16; ri5+=1

            # 타프토이즈 제외 브랜드만 제품 상세
            if b != '타프토이즈':
                prods = brand_week_prod.get(wk,{}).get(b,{})
                for pnorm, pv in sorted(prods.items(), key=lambda x:-x[1]['total']):
                    pname = pnorm.replace(f'[{b}]','').strip()
                    for ci,v in enumerate(['','', f'      · {pname}', pv['total'], pv['qty'],''],2):
                        c=ws5.cell(row=ri5,column=ci,value=v)
                        c.font=mft(FONT_GRAY,False,8); c.alignment=right if ci in (5,6) else left
                        if ci==5: c.number_format=num_fmt
                    ws5.row_dimensions[ri5].height=13; ri5+=1

        ws5.row_dimensions[ri5].height=6; ri5+=1  # 주간 구분

    for ci,w in enumerate([10,26,24,18,12,10],2):
        ws5.column_dimensions[get_column_letter(ci)].width=w

    # ── 시트5: 제품별 상세 (마지막 배치) ──
    ws4=wb.create_sheet("제품별 상세")
    ws4.column_dimensions['A'].width = 2.5
    item_hdrs=['주차','기간','브랜드','제품명','판매수량','판매금액(원)']
    for ci,h in enumerate(item_hdrs,2):
        c=ws4.cell(row=1,column=ci,value=h)
        c.fill=mf(GRAY_LIGHT); c.font=mft(FONT_GRAY,True,10); c.alignment=center; c.border=bdr_left if ci<=3 else bdr_none
    ws4.row_dimensions[1].height=20
    ri=2
    for i,r in enumerate(weeks):
        mw, dr = month_week_label(r['ws'])
        wk_label = mw or f"{i+1}주차"
        for k,item in sorted(items_by_week.get(r['wk'],{}).items(), key=lambda x:-x[1]['total']):
            for ci,v in enumerate([wk_label,f"{r['ws']}~{r['we']}",item['item_group'],item['item_name'],item['qty'],item['total']],2):
                c=ws4.cell(row=ri,column=ci,value=v); c.border=bdr_left if ci<=3 else bdr_none
                if ci>=6: c.alignment=right
                if ci==7 and isinstance(v,int): c.number_format=num_fmt
            ri+=1
    for ci,w in enumerate([10,26,14,36,12,16],2): ws4.column_dimensions[get_column_letter(ci)].width=w

    # 기초 데이터 — 이 리포트에 포함된 주차들이 걸치는 월의 원본 엑셀을 그대로 복원 (못 나오는 달은 원인과 함께 안내)
    covered_ym = sorted(set(f"{r['ws'][:7]}" for r in weeks if r.get('ws')) | set(f"{r['we'][:7]}" for r in weeks if r.get('we')))
    covered_ym = [m for m in covered_ym if m.startswith(str(year))]
    try:
        _raw_sheets, _raw_info = _restore_raw_data_sheets(wb, conn, year, covered_ym or None)
    except Exception as _re:
        app.logger.error("기초데이터 복원 실패: %r", _re)

    conn.close()

    wb._sheets = [s for s in wb._sheets if s.title != "추이 대시보드"]

    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    fname=f"주별실적_{year}{'_'+month+'월' if month else ''}.xlsx"
    return send_file(buf,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True,download_name=fname)

@app.route("/api/export/xlsx/ranking")
@login_required
def export_xlsx_ranking():
    year=request.args.get("year",str(datetime.now().year)); month=request.args.get("month","")
    date_cond=f"{year}-{month.zfill(2)}%" if month else f"{year}%"
    conn=get_db()
    rows=[dict(r) for r in conn.execute("""SELECT real_seller AS seller_name,
        COUNT(*) cnt,SUM(total) total,SUM(quantity) qty
        FROM sales_data WHERE sale_date LIKE ? AND real_seller!=''
        GROUP BY real_seller ORDER BY total DESC""",(date_cond,)).fetchall()]
    conn.close()
    hdrs=['순위','매장명','판매금액(원)','판매건수','판매수량']
    data=[[i+1,r['seller_name'],r['total'],r['cnt'],r['qty']] for i,r in enumerate(rows)]
    buf=make_xlsx(hdrs,data,"매출순위")
    fname=f"매출순위_{year}{'_'+month+'월' if month else ''}.xlsx"
    return send_file(buf,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True,download_name=fname)

# ── 제품별 관리 API ────────────────────────────────
@app.route("/api/products/groups")
@login_required
def api_product_groups():
    conn = get_db()
    raw = conn.execute("""
        SELECT item_group, item_name,
               SUM(quantity) qty, SUM(total) total
        FROM sales_data WHERE item_group != '' AND item_group IS NOT NULL
        GROUP BY item_group, item_name""").fetchall()
    conn.close()

    # remap 후 재집계 (색상 통합하여 실제 종류 수 계산)
    brand_items = {}  # brand → set of normalized names
    brand_totals = {}
    for r in raw:
        brand = remap_group(r[0], r[1])
        if not brand or brand == '기타': continue
        # 흡착식기 제외
        if '흡착' in (r[0] or '') or '흡착' in (r[1] or ''): continue
        norm  = normalize_item_name(r[1])
        if brand not in brand_items:
            brand_items[brand]  = set()
            brand_totals[brand] = {'qty': 0, 'total': 0}
        brand_items[brand].add(norm)
        brand_totals[brand]['qty']   += r[2] or 0
        brand_totals[brand]['total'] += r[3] or 0

    result = [
        {'item_group': b, 'item_cnt': len(brand_items[b]),
         'qty': brand_totals[b]['qty'], 'total': brand_totals[b]['total']}
        for b in brand_items
    ]
    result.sort(key=lambda x: get_group_sort_key(x['item_group']))
    resp = jsonify(result)
    resp.headers['Cache-Control'] = 'no-store'
    return resp

@app.route("/api/products/items")
@login_required
def api_product_items():
    group  = request.args.get("group",  "")
    seller = request.args.get("seller", "").strip()
    year   = request.args.get("year",   str(datetime.now().year))
    month  = request.args.get("month",  "")
    conn   = get_db()
    date_cond = f"{year}-{month.zfill(2)}%" if month else f"{year}%"
    params = [date_cond]; conds = ["sale_date LIKE ?", "sale_date != ''"]
    if seller: conds.append("real_seller=?"); params.append(seller)
    raw = [dict(r) for r in conn.execute(f"""
        SELECT item_name, item_group, SUM(quantity) qty,
               AVG(unit_price) avg_price, SUM(total) total, COUNT(*) cnt
        FROM sales_data WHERE {' AND '.join(conds)}
        GROUP BY item_name ORDER BY total DESC""", params).fetchall()]
    conn.close()
    # 브랜드 필터 + 정규화 + 재집계 (색상 통합)
    merged = {}
    for r in raw:
        brand = remap_group(r['item_group'], r['item_name'])
        if not brand or brand == '기타': continue
        if group and brand != group: continue
        norm = normalize_item_name(r['item_name'])
        key  = (brand, norm)
        if key not in merged:
            merged[key] = {'item_name': norm, 'item_group': brand,
                           'qty': 0, 'avg_price': r['avg_price'], 'total': 0, 'cnt': 0}
        merged[key]['qty']   += r['qty']
        merged[key]['total'] += r['total']
        merged[key]['cnt']   += r['cnt']
    return jsonify(sorted(merged.values(), key=lambda x: -x['total']))

@app.route("/api/products/by-seller")
@login_required
def api_product_by_seller():
    """특정 브랜드/품목의 매장별 판매 현황"""
    group  = request.args.get("group",  "")
    item   = request.args.get("item",   "")
    year   = request.args.get("year",   str(datetime.now().year))
    month  = request.args.get("month",  "")
    conn   = get_db()
    date_cond = f"{year}-{month.zfill(2)}%" if month else f"{year}%"
    params = [date_cond]; conds = ["sale_date LIKE ?", "sale_date != ''", "real_seller != ''"]
    raw = [dict(r) for r in conn.execute(f"""
        SELECT real_seller seller_name, item_group, item_name,
               SUM(quantity) qty, SUM(total) total, COUNT(*) cnt
        FROM sales_data WHERE {' AND '.join(conds)}
        GROUP BY real_seller, item_name ORDER BY total DESC""", params).fetchall()]
    conn.close()
    # 브랜드/아이템 필터 + 매장별 재집계
    merged = {}
    for r in raw:
        brand = remap_group(r['item_group'], r['item_name'])
        if group and brand != group: continue
        if item and normalize_item_name(r['item_name']) != item: continue
        nm = r['seller_name']
        if nm not in merged:
            merged[nm] = {'seller_name': nm, 'qty': 0, 'total': 0, 'cnt': 0}
        merged[nm]['qty']   += r['qty']
        merged[nm]['total'] += r['total']
        merged[nm]['cnt']   += r['cnt']
    return jsonify(sorted(merged.values(), key=lambda x: -x['total']))

def strip_honorific(name):
    """대표자명 뒤의 호칭(님, 사장님, 대표님, 이사님, 점장님 등) 제거"""
    import re as _re4
    if not name: return name
    n = name.strip()
    n = _re4.sub(r'(사장|대표|이사|점장|원장|실장|부장|팀장)?님\s*$', '', n).strip()
    n = _re4.sub(r'(사장|대표|이사|점장|원장)\s*$', '', n).strip()
    return n or name


@app.route("/api/export/xlsx/sellers")
@login_required
def api_export_sellers_xlsx():
    """판매처 관리 엑셀 — 지역별 분류 + 대표자/주소/연락처 + 전년동기대비 + 취급브랜드"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    year = request.args.get('year', str(datetime.now().year))
    prev_year = str(int(year) - 1)
    cur_month = datetime.now().month  # 현재 월까지만 비교 (전년 동기)

    conn = get_db()
    # 올해 매출: 연간 전체 표시용 (채널도 함께 조회 — 매장별 대표 채널로 판정)
    rows = conn.execute("""
        SELECT real_seller, COUNT(*) cnt, SUM(total) total, SUM(quantity) qty, MAX(sale_date) last_date,
               (SELECT channel FROM sales_data sd2 WHERE sd2.real_seller=sd1.real_seller
                GROUP BY channel ORDER BY COUNT(*) DESC LIMIT 1) AS channel
        FROM sales_data sd1 WHERE real_seller != '' AND sale_date LIKE ?
        GROUP BY real_seller ORDER BY real_seller
    """, (f"{year}%",)).fetchall()

    # 올해 동기(1월~현재월) 매출
    cur_period_totals = {r[0]: r[1] or 0 for r in conn.execute("""
        SELECT real_seller, SUM(total) FROM sales_data
        WHERE real_seller != '' AND sale_date LIKE ?
          AND CAST(strftime('%m',sale_date) AS INTEGER) <= ?
        GROUP BY real_seller
    """, (f"{year}%", cur_month)).fetchall()}

    # 전년 동기(1월~현재월) 매출 — 전년 동기 대비 비교용
    prev_totals = {r[0]: r[1] or 0 for r in conn.execute("""
        SELECT real_seller, SUM(total) FROM sales_data
        WHERE real_seller != '' AND sale_date LIKE ?
          AND CAST(strftime('%m',sale_date) AS INTEGER) <= ?
        GROUP BY real_seller
    """, (f"{prev_year}%", cur_month)).fetchall()}

    # 판매처 상세정보 (대표자/주소/연락처/담당자)
    branch_info = {}
    try:
        for r in conn.execute("SELECT name, ceo, ceo_phone, address, manager, phone FROM branches").fetchall():
            info_new = {'ceo': r[1] or '', 'ceo_phone': r[2] or '',
                        'address': r[3] or '', 'manager': r[4] or '', 'phone': r[5] or ''}
            kk = _store_loose_key(r[0])
            cur_info = branch_info.setdefault(kk, {'ceo': '', 'ceo_phone': '', 'address': '', 'manager': '', 'phone': ''})
            for f, v in info_new.items():
                if v and not cur_info.get(f): cur_info[f] = v
    except Exception:
        pass

    # 매장별 브랜드+제품명 취급 현황 (item_group, item_name 조합)
    brand_items = {}  # seller -> {brand: set(item_names)}
    for r in conn.execute("""
        SELECT real_seller, item_group, item_name FROM sales_data
        WHERE real_seller != '' AND sale_date LIKE ? AND item_group != ''
        GROUP BY real_seller, item_group, item_name
    """, (f"{year}%",)).fetchall():
        seller, grp, iname = r[0], r[1], r[2]
        brand = remap_group(grp, iname)
        if seller not in brand_items: brand_items[seller] = {}
        if brand not in brand_items[seller]: brand_items[seller][brand] = set()
        brand_items[seller][brand].add(normalize_item_name(iname))

    conn.close()

    # 표기만 다른 같은 매장(띄어쓰기·군포/안양·베투키 등)은 한 줄로 합산
    _K = _store_loose_key
    merged_rows = {}
    for r in rows:
        k = _K(r[0])
        if k not in merged_rows:
            merged_rows[k] = [canon_store(r[0]) or r[0], r[1] or 0, r[2] or 0, r[3] or 0, r[4] or '', r[5]]
        else:
            m = merged_rows[k]
            m[1] += r[1] or 0; m[2] += r[2] or 0; m[3] += r[3] or 0
            if (r[4] or '') > m[4]: m[4] = r[4] or ''
    rows = [tuple(v) for v in merged_rows.values()]
    rows.sort(key=lambda x: x[0])
    def _rekey_sum(d):
        out = {}
        for kk, vv in d.items(): out[_K(kk)] = out.get(_K(kk), 0) + (vv or 0)
        return out
    cur_period_totals = _rekey_sum(cur_period_totals)
    prev_totals = _rekey_sum(prev_totals)
    _bi2 = {}
    for kk, vv in brand_items.items():
        tgt = _bi2.setdefault(_K(kk), {})
        for brand_k, items_k in vv.items(): tgt.setdefault(brand_k, set()).update(items_k)
    brand_items = _bi2

    MANUAL_REGION = {
        '링크맘 중랑점': '서울', '링크맘 평촌점': '경기남부', '베이비 투 키즈': '서울',
        '베이비하우스 검단점': '인천', '베이비하우스 뚝섬점': '서울',
        '베이비하우스 위례점': '경기남부', '베이비하우스 청라점': '인천', '베이비하우스 향남점': '경기남부',
    }
    BRANDS_ORDER = ['줄즈','원더폴드','레카로','엔픽스','타프토이즈','ABC디자인','카오스']

    def wonderfold_grade(items):
        """원더폴드 취급 제품에서 등급(프리미엄/일반/슈퍼프리미엄) 추출"""
        grades = set()
        for it in items:
            if '슈퍼프리미엄' in it or '슈퍼 프리미엄' in it: grades.add('슈퍼프리미엄')
            elif '프리미엄' in it: grades.add('프리미엄')
            elif '일반' in it: grades.add('일반')
        return ', '.join(sorted(grades)) if grades else 'O'

    seller_data = []
    for r in rows:
        raw_name = r[0]
        if is_hidden_seller(raw_name): continue
        disp_name = display_seller(raw_name) or raw_name
        if is_unmanaged_seller(raw_name) or is_unmanaged_seller(disp_name): continue
        region = MANUAL_REGION.get(disp_name) or MANUAL_REGION.get(raw_name) or detect_region_from_name(disp_name) or '기타'
        info = branch_info.get(_K(raw_name), {})

        cur_total = r[2] or 0
        cur_period_total  = cur_period_totals.get(_K(raw_name), 0)
        prev_period_total = prev_totals.get(_K(raw_name), 0)
        if prev_period_total > 0:
            yoy_pct = round((cur_period_total - prev_period_total) / prev_period_total * 100, 1)
        else:
            yoy_pct = None

        items_by_brand = brand_items.get(_K(raw_name), {})
        brand_marks = {}
        for b in BRANDS_ORDER:
            items = items_by_brand.get(b)
            if not items:
                brand_marks[b] = ''
            elif b == '원더폴드':
                brand_marks[b] = wonderfold_grade(items)
            elif b == '카오스':
                # 카오스는 엑셀(제품명)에 적힌 그대로 표시
                brand_marks[b] = ', '.join(sorted(items))[:40]
            else:
                brand_marks[b] = 'O'

        seller_data.append({
            'name': disp_name, 'region': region, 'channel': r[5] or '오프라인',
            'ceo': strip_honorific(info.get('ceo','')), 'ceo_phone': info.get('ceo_phone',''),
            'address': info.get('address',''), 'manager': info.get('manager',''),
            'cnt': r[1], 'total': cur_total, 'qty': r[3] or 0,
            'last': (r[4] or '')[:10], 'yoy': yoy_pct,
            'cur_period_total': cur_period_total, 'prev_period_total': prev_period_total,
            'brands': brand_marks,
        })

    REGION_ORDER = ['서울','경기북부','경기남부','인천','부산','대구','광주','대전 세종','울산',
                    '강원','충북','충남','전북','전남','경북','경남','제주','기타']
    seller_data.sort(key=lambda x: (
        REGION_ORDER.index(x['region']) if x['region'] in REGION_ORDER else 99, x['name']))

    wb = openpyxl.Workbook()
    FNAME = '맑은 고딕'
    def mf(h): return PatternFill("solid", fgColor=h)
    thin = Side(style='thin', color='E5E7EB')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr  = Alignment(horizontal='center', vertical='center')
    left = Alignment(horizontal='left', vertical='center')
    rgt  = Alignment(horizontal='right', vertical='center')

    period_label = f'1~{cur_month}월'
    hdrs = ['지역','매장명','대표자','대표자 연락처','주소','담당자',
            f'{year}년 매출(원)', f'{year}년 {period_label}', f'{prev_year}년 {period_label}', '전년동기대비',
            '판매건수','판매수량','최근 거래일'] + BRANDS_ORDER
    widths = [8, 24, 10, 14, 32, 12, 16, 15, 15, 11, 9, 9, 12] + [12]*len(BRANDS_ORDER)
    NCOL = len(hdrs)
    BRAND_COL_START = 14  # N열부터 브랜드 컬럼

    def write_channel_sheet(ws, channel_label, data_list):
        ws.merge_cells(f'A1:{get_column_letter(NCOL)}1')
        c = ws.cell(row=1, column=1,
            value=f'판매처 현황 — {channel_label}  ({year}년)   총 {len(data_list)}개 매장   ·   전년동기대비 기준: {period_label}')
        c.font=Font(bold=True, size=13, name=FNAME, color='1F2937'); c.fill=mf('FFFFFF'); c.alignment=ctr
        ws.row_dimensions[1].height = 26

        for ci, (h, w) in enumerate(zip(hdrs, widths), 1):
            c = ws.cell(row=2, column=ci, value=h)
            c.font=Font(bold=True, size=9, name=FNAME, color='374151')
            c.fill=mf('F3F4F6'); c.border=bdr; c.alignment=ctr
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.row_dimensions[2].height = 20

        region_totals = {}
        ri = 3; prev_region = ''

        def write_subtotal(ri, region_name, rt):
            ws.merge_cells(f'A{ri}:{get_column_letter(NCOL)}{ri}')
            c = ws.cell(row=ri, column=1,
                value=f'{region_name} 소계  ({rt["stores"]}개 매장  /  {rt["total"]:,}원)')
            c.font=Font(bold=True, size=9, name=FNAME, color='6B7280')
            c.fill=mf('F9FAFB'); c.alignment=left; c.border=bdr
            ws.row_dimensions[ri].height = 14

        for s in data_list:
            region = s['region']
            if region != prev_region:
                if prev_region and prev_region in region_totals:
                    write_subtotal(ri, prev_region, region_totals[prev_region]); ri += 1
                ws.merge_cells(f'A{ri}:{get_column_letter(NCOL)}{ri}')
                c = ws.cell(row=ri, column=1, value=f'▌ {region}')
                c.font=Font(bold=True, size=10, name=FNAME, color='1F2937')
                c.fill=mf('E5E7EB'); c.alignment=left
                ws.row_dimensions[ri].height = 18; ri += 1
                prev_region = region
                if region not in region_totals:
                    region_totals[region] = {'total': 0, 'stores': 0}

            yoy_str = f"{'+' if s['yoy']>=0 else ''}{s['yoy']}%" if s['yoy'] is not None else '—'
            row_vals = [region, s['name'], s['ceo'], s['ceo_phone'], s['address'], s['manager'],
                        s['total'], s['cur_period_total'], s['prev_period_total'], yoy_str,
                        s['cnt'], s['qty'], s['last']]
            row_vals += [s['brands'][b] for b in BRANDS_ORDER]

            for ci, v in enumerate(row_vals, 1):
                c = ws.cell(row=ri, column=ci, value=v); c.border=bdr
                c.font=Font(size=9, name=FNAME, color='1F2937')
                if   ci == 1: c.alignment=ctr; c.font=Font(size=9, name=FNAME, color='9CA3AF')
                elif ci == 2: c.alignment=left
                elif ci in (3,6): c.alignment=ctr
                elif ci == 4: c.alignment=ctr; c.font=Font(size=8, name=FNAME, color='6B7280')
                elif ci == 5: c.alignment=left; c.font=Font(size=8, name=FNAME, color='6B7280')
                elif ci in (7,8,9): c.alignment=rgt; c.number_format='#,##0'
                elif ci == 10:
                    c.alignment=ctr
                    if s['yoy'] is not None:
                        c.font=Font(size=9, name=FNAME, bold=True,
                                    color='16A34A' if s['yoy']>=0 else 'DC2626')
                elif ci in (11,12): c.alignment=ctr
                elif ci == 13: c.alignment=ctr; c.font=Font(size=8, name=FNAME, color='9CA3AF')
                elif ci >= BRAND_COL_START: c.alignment=ctr
            ws.row_dimensions[ri].height = 15; ri += 1

            region_totals[region]['total']  += s['total']
            region_totals[region]['stores'] += 1

        if prev_region and prev_region in region_totals:
            write_subtotal(ri, prev_region, region_totals[prev_region]); ri += 1

        grand_total = sum(s['total'] for s in data_list)
        ws.merge_cells(f'A{ri}:{get_column_letter(NCOL)}{ri}')
        c = ws.cell(row=ri, column=1,
            value=f'전체 합계  ({len(data_list)}개 매장)     {grand_total:,}원')
        c.font=Font(bold=True, size=10, name=FNAME, color='1F2937')
        c.fill=mf('F3F4F6'); c.alignment=left; c.border=bdr
        ws.row_dimensions[ri].height = 22
        ws.freeze_panes = 'C3'

    # 수정: 오프라인 매장과 백화점(서양네트웍스/가이아코퍼레이션)을 별도 시트로 분리
    offline_data = [s for s in seller_data if s.get('channel','오프라인') != '백화점']
    dept_data    = [s for s in seller_data if s.get('channel','오프라인') == '백화점']

    ws1 = wb.active; ws1.title = '오프라인매장'
    write_channel_sheet(ws1, '오프라인 매장', offline_data)

    if dept_data:
        ws2 = wb.create_sheet('백화점')
        write_channel_sheet(ws2, '백화점', dept_data)

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=f'판매처현황_{year}.xlsx')


@app.route("/api/export/xlsx/branches")
@login_required
def export_xlsx_branches():
    """거래처별 브랜드 입점 리스트 형식으로 판매처 내보내기"""
    year = request.args.get("year", str(datetime.now().year))
    conn = get_db()
    BRANDS_ORDER = ['줄즈','원더폴드','레카로','엔픽스','타프토이즈','ABC디자인','카오스']
    actual_groups = set(r[0] for r in conn.execute(
        "SELECT DISTINCT item_group FROM sales_data WHERE item_group!=''").fetchall())
    brands = [b for b in BRANDS_ORDER if b in actual_groups]
    for g in sorted(actual_groups):
        if g not in brands and g: brands.append(g)

    branches = [dict(r) for r in conn.execute("""
        SELECT id,name,ceo,ceo_phone,store_manager,store_manager_phone,
               manager,phone,address,email,status,note,region
        FROM branches ORDER BY note,name""").fetchall()]

    # 매장별 취급 브랜드 (표기가 달라도 같은 매장이면 합산)
    brand_sold = {}
    for r in conn.execute(f"""SELECT real_seller,item_group FROM sales_data
        WHERE sale_date LIKE '{year}%' AND real_seller!='' AND item_group!=''
        GROUP BY real_seller,item_group""").fetchall():
        brand_sold.setdefault(_store_loose_key(r[0]), set()).add(r[1])

    # 연간 실적
    year_sales_map = _work_sales_by_key(conn, f"{year}%")
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "오프라인 거래처별 리스트"
    def mf(h): return PatternFill(start_color=h,end_color=h,fill_type="solid")
    def mft(h,b=True,s=10): return Font(color=h,bold=b,size=s)
    thin=Side(style='thin',color='D1D5DB')
    bdr=Border(left=thin,right=thin,top=thin,bottom=thin)
    ctr=Alignment(horizontal="center",vertical="center")
    rgt=Alignment(horizontal="right",vertical="center")

    total_cols=15+len(brands)
    ws.merge_cells(f"A1:{get_column_letter(total_cols)}1")
    c=ws.cell(row=1,column=1,value=f"오프라인 거래처별 브랜드 입점 리스트_{year}")
    c.fill=mf("1E3A5F"); c.font=mft("FFFFFF",True,12); c.alignment=ctr; ws.row_dimensions[1].height=28
    ws.row_dimensions[2].height=6

    hdrs=['업체구분','거래처명','실적용거래처명','전화번호','사장님','사장연락처',
          '점장','점장연락처','담당자','주소','Email','지역','상태','연간실적(원)',''] + brands
    for ci,h in enumerate(hdrs,1):
        c=ws.cell(row=3,column=ci,value=h)
        c.fill=mf("7C3AED") if ci>15 else mf("2563EB")
        c.font=mft("FFFFFF",True,10); c.alignment=ctr; c.border=bdr
    ws.row_dimensions[3].height=22

    cws=[12,24,26,14,12,14,12,14,12,45,26,8,8,14,4]+[7]*len(brands)
    for ci,w in enumerate(cws,1): ws.column_dimensions[get_column_letter(ci)].width=w

    prev_grp=None
    for ri,b in enumerate(branches,4):
        nm=b['name'] or ''; nml=nm.replace('_',' ').lower()
        if '베이비하우스' in nml: rf=mf("FFF7ED")
        elif '링크맘' in nml: rf=mf("F0FDF4")
        elif ri%2==0: rf=mf("F8FAFC")
        else: rf=mf("FFFFFF")
        grp=b.get('note','') or ''
        gv=grp if grp!=prev_grp else ''; prev_grp=grp
        sold=brand_sold.get(_store_loose_key(nm),set())
        yr_sales=year_sales_map.get(_store_loose_key(nm),0)
        row_vals=[gv,nm,nm,b.get('phone',''),b.get('ceo',''),b.get('ceo_phone',''),
                  b.get('store_manager',''),b.get('store_manager_phone',''),
                  b.get('manager',''),b.get('address',''),b.get('email',''),
                  b.get('region',''),b.get('status',''),yr_sales,''] + \
                 ['○' if br in sold else '' for br in brands]
        for ci,val in enumerate(row_vals,1):
            c=ws.cell(row=ri,column=ci,value=val); c.fill=rf; c.border=bdr; c.font=Font(size=10)
            if ci==14: c.number_format='#,##0'; c.alignment=rgt
            if ci>15: c.alignment=ctr
    ws.freeze_panes="A4"

    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    fname=f"오프라인_거래처별_브랜드_입점_리스트_{year}.xlsx"
    return send_file(buf,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True,download_name=fname)

@app.route("/api/products/trend")
@login_required
def api_product_trend():
    """제품별 일별·주별 판매 추이"""
    item   = request.args.get("item",   "")
    group  = request.args.get("group",  "")  # 브랜드명 (줄즈, 레카로 등)
    year   = request.args.get("year",   str(datetime.now().year))
    month  = request.args.get("month",  "")
    conn   = get_db()
    date_cond = f"{year}-{month.zfill(2)}%" if month else f"{year}%"

    # item은 정규화명이므로 모델명만 추출하여 LIKE 검색
    import re as _re
    model = _re.sub(r'^\[[^\]]+\]', '', item).strip() if item else ''

    # 일별 추이 — item_name으로 필터
    conds  = ["sale_date LIKE ?", "sale_date != ''"]
    params = [date_cond]
    if model:
        conds.append("item_name LIKE ?"); params.append(f"%{model}%")

    daily = [dict(r) for r in conn.execute(f"""
        SELECT sale_date, SUM(quantity) qty, SUM(total) total, COUNT(*) cnt
        FROM sales_data WHERE {' AND '.join(conds)}
        GROUP BY sale_date ORDER BY sale_date""", params).fetchall()]

    # 주별 추이
    weekly_raw = conn.execute(f"""
        SELECT strftime('%Y-%W', sale_date) wk, MIN(sale_date) md,
               SUM(quantity) qty, SUM(total) total
        FROM sales_data WHERE {' AND '.join(conds)} AND sale_date!=''
        GROUP BY wk ORDER BY wk""", params).fetchall()

    from datetime import datetime as dt2, timedelta
    weekly = []
    for r in weekly_raw:
        try:
            d = dt2.strptime(r[1], "%Y-%m-%d")
            sun = d - timedelta(days=(d.weekday()+1)%7)
            label = sun.strftime("%m/%d")
        except: label = r[0]
        weekly.append({'wk': r[0], 'label': label, 'qty': r[2], 'total': r[3]})

    # 매장별 판매 현황
    by_seller = [dict(r) for r in conn.execute(f"""
        SELECT real_seller seller_name, SUM(quantity) qty, SUM(total) total, COUNT(*) cnt
        FROM sales_data WHERE {' AND '.join(conds)} AND real_seller!=''
        GROUP BY real_seller ORDER BY total DESC LIMIT 20""", params).fetchall()]

    conn.close()
    return jsonify({'daily': daily, 'weekly': weekly, 'by_seller': by_seller, 'item': item})

@app.route("/api/sales-data/summary")
@login_required
def sales_data_summary():
    year  = request.args.get("year", "")
    conn  = get_db()
    where = f"AND sale_date LIKE '{year}%'" if year else ""
    total = conn.execute(f"SELECT COUNT(*) c, SUM(total) t, SUM(quantity) q FROM sales_data WHERE 1=1 {where}").fetchone()
    by_seller = [dict(r) for r in conn.execute(f"""
        SELECT real_seller seller_name, COUNT(*) cnt, SUM(quantity) qty, SUM(total) total
        FROM sales_data WHERE real_seller != '' {where}
        GROUP BY real_seller ORDER BY total DESC""").fetchall()]
    by_group = [dict(r) for r in conn.execute(f"""
        SELECT item_group, COUNT(*) cnt, SUM(quantity) qty, SUM(total) total
        FROM sales_data WHERE item_group != '' {where} GROUP BY item_group ORDER BY total DESC""").fetchall()]
    by_date = [dict(r) for r in conn.execute(f"""
        SELECT sale_date, COUNT(*) cnt, SUM(total) total
        FROM sales_data WHERE sale_date != '' {where} GROUP BY sale_date ORDER BY sale_date""").fetchall()]
    by_item = [dict(r) for r in conn.execute(f"""
        SELECT item_name, SUM(quantity) qty, SUM(total) total
        FROM sales_data WHERE 1=1 {where} GROUP BY item_name ORDER BY total DESC LIMIT 20""").fetchall()]
    conn.close()
    return jsonify({
        "total_count": total["c"] or 0,
        "total_amount": total["t"] or 0,
        "total_quantity": total["q"] or 0,
        "seller_count": len(by_seller),
        "by_seller": by_seller,
        "by_group": by_group,
        "by_date": by_date,
        "by_item": by_item,
    })

# ── xlsx 판매현황 — real_seller 기준으로 저장 ──
@app.route("/api/branches/from-xlsx", methods=["POST"])
@login_required
def branches_from_xlsx():
    """판매현황 xlsx에서 실적용거래처명(real_seller) 기준으로 판매처 등록"""
    conn = get_db()
    sellers = [dict(r) for r in conn.execute("""
        SELECT real_seller, COUNT(*) cnt, SUM(total) total
        FROM sales_data WHERE real_seller != ''
        GROUP BY real_seller ORDER BY real_seller""").fetchall()]

    added, updated = 0, 0
    for s in sellers:
        name = s["real_seller"]
        region = detect_region_from_name(name)
        existing = conn.execute("SELECT id FROM branches WHERE name=?", (name,)).fetchone()
        if not existing:
            conn.execute("""INSERT INTO branches(name,region,manager,phone,address,status,note)
                VALUES(?,?,?,?,?,?,?)""", (name, region,"","","","운영중",""))
            added += 1
        else:
            # 지역이 비어있으면 자동 채우기
            if region:
                conn.execute("UPDATE branches SET region=? WHERE id=? AND (region='' OR region IS NULL)",
                             (region, existing["id"]))
            updated += 1
    conn.commit(); conn.close()
    return jsonify({"ok": True, "added": added, "updated": updated, "total": len(sellers)})
    return jsonify({"ok": True, "added": added, "updated": updated, "total": len(sellers)})

@app.route("/api/branches/<int:bid>", methods=["DELETE"])
@login_required
def api_branches_delete(bid):
    conn = get_db()
    conn.execute("DELETE FROM sales WHERE branch_id=?", (bid,))
    conn.execute("DELETE FROM branches WHERE id=?", (bid,))
    conn.commit(); conn.close()
    return jsonify({"ok":True})

# ── 판매부수 API ───────────────────────────────
@app.route("/api/sales")
@login_required
def api_sales():
    bid  = request.args.get("branch_id")
    year = request.args.get("year", str(datetime.now().year))
    conn = get_db()
    if bid:
        rows = [dict(r) for r in conn.execute("""
            SELECT s.*, b.name branch_name FROM sales s
            JOIN branches b ON s.branch_id=b.id
            WHERE s.branch_id=? AND s.year=? ORDER BY s.month""", (bid, year)).fetchall()]
    else:
        rows = [dict(r) for r in conn.execute("""
            SELECT s.*, b.name branch_name, b.region FROM sales s
            JOIN branches b ON s.branch_id=b.id
            WHERE s.year=? ORDER BY b.name, s.month""", (year,)).fetchall()]
    conn.close()
    return jsonify(rows)

@app.route("/api/sales", methods=["POST"])
@login_required
def api_sales_save():
    d = request.json  # [{branch_id, year, month, target, actual}, ...]
    conn = get_db()
    for row in d:
        conn.execute("""INSERT INTO sales(branch_id,year,month,target,actual)
            VALUES(?,?,?,?,?)
            ON CONFLICT(branch_id,year,month) DO UPDATE SET target=excluded.target, actual=excluded.actual""",
            (row["branch_id"], row["year"], row["month"], row.get("target",0), row.get("actual",0)))
    conn.commit(); conn.close()
    return jsonify({"ok":True})

# ── 권한 관리 API ──────────────────────────────
@app.route("/api/users")
@login_required
def api_users():
    conn = get_db()
    rows = [dict(r) for r in conn.execute("SELECT id,email,name,role,created_at FROM users ORDER BY name").fetchall()]
    conn.close()
    return jsonify(rows)

@app.route("/api/users", methods=["POST"])
@login_required
def api_users_add():
    d = request.json
    conn = get_db()
    try:
        conn.execute("INSERT INTO users(email,password,name,role) VALUES(?,?,?,?)",
            (d["email"],d["password"],d["name"],d.get("role","user")))
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        return jsonify({"ok":False,"msg":"이미 존재하는 이메일입니다."}), 400
    conn.close()
    return jsonify({"ok":True})

@app.route("/api/users/<int:uid>", methods=["PUT"])
@login_required
def api_users_update(uid):
    d = request.json
    conn = get_db()
    if d.get("password"):
        conn.execute("UPDATE users SET name=?,role=?,password=? WHERE id=?",
            (d["name"],d["role"],d["password"],uid))
    else:
        conn.execute("UPDATE users SET name=?,role=? WHERE id=?", (d["name"],d["role"],uid))
    conn.commit(); conn.close()
    return jsonify({"ok":True})

@app.route("/api/users/<int:uid>", methods=["DELETE"])
@login_required
def api_users_delete(uid):
    if uid == session["user"]["id"]:
        return jsonify({"ok":False,"msg":"본인 계정은 삭제할 수 없습니다."}), 400
    conn = get_db()
    conn.execute("DELETE FROM users WHERE id=?", (uid,))
    conn.commit(); conn.close()
    return jsonify({"ok":True})

# ── 엑셀 내보내기 ──────────────────────────────
@app.route("/api/export/branches")
@login_required
def export_branches():
    conn = get_db()
    rows = conn.execute("SELECT * FROM branches ORDER BY name").fetchall()
    conn.close()
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["ID","지사명","지역","담당자","전화","이메일","주소","상태","계약일","수수료율","메모"])
    for r in rows:
        w.writerow([r["id"],r["name"],r["region"],r["manager"],r["phone"],
                    r["email"],r["address"],r["status"],r["contract_date"],r["fee_rate"],r["note"]])
    buf.seek(0)
    return send_file(io.BytesIO(buf.getvalue().encode("utf-8-sig")), mimetype="text/csv",
                     as_attachment=True, download_name=f"지사목록_{date.today()}.csv")

@app.route("/api/export/sales")
@login_required
def export_sales():
    year = request.args.get("year", str(datetime.now().year))
    conn = get_db()
    rows = conn.execute("""
        SELECT b.name,b.region,s.month,s.target,s.actual,
               ROUND(CAST(s.actual AS REAL)/NULLIF(s.target,0)*100,1) pct
        FROM sales s JOIN branches b ON s.branch_id=b.id
        WHERE s.year=? ORDER BY b.name,s.month""", (year,)).fetchall()
    conn.close()
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["지사명","지역","월","목표부수","실적부수","달성률(%)"])
    for r in rows:
        w.writerow([r["name"],r["region"],f"{r['month']}월",r["target"],r["actual"],r["pct"]])
    buf.seek(0)
    return send_file(io.BytesIO(buf.getvalue().encode("utf-8-sig")), mimetype="text/csv",
                     as_attachment=True, download_name=f"판매부수_{year}.csv")

@app.route("/api/me")
@login_required
def api_me():
    return jsonify(session.get("user",{}))

# ── 엑셀(.xlsx) 판매현황 업로드 ───────────────
def parse_xlsx_sales(file_bytes):
    """xlsx 파싱 — 수량 -1 제외, 특이사항 '교환'/'샘플' 제외, 베이비하우스 본사 → 수취인으로 매장 파악"""
    import zipfile, xml.etree.ElementTree as ET, re
    from datetime import datetime as dt

    results = []
    with zipfile.ZipFile(io.BytesIO(file_bytes)) as z:
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            sst = z.read('xl/sharedStrings.xml').decode('utf-8')
            sst_root = ET.fromstring(sst)
            ns2 = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
            for si in sst_root.findall(f'{{{ns2}}}si'):
                strings.append(''.join(t.text or '' for t in si.findall(f'.//{{{ns2}}}t')))

        sheet_xml = z.read('xl/worksheets/sheet1.xml').decode('utf-8')
        root = ET.fromstring(sheet_xml)
        ns2 = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

        for row in root.findall(f'.//{{{ns2}}}row'):
            rnum = int(row.get('r', 0))
            if rnum <= 2: continue

            row_vals = {}
            for cell in row.findall(f'{{{ns2}}}c'):
                ref = cell.get('r', '')
                col = ''.join(c for c in ref if c.isalpha())
                t = cell.get('t', '')
                is_el = cell.find(f'{{{ns2}}}is')
                v_el  = cell.find(f'{{{ns2}}}v')
                val = ''
                if is_el is not None:
                    val = ''.join(x.text or '' for x in is_el.findall(f'.//{{{ns2}}}t'))
                elif t == 's' and v_el is not None:
                    idx = int(v_el.text)
                    val = strings[idx] if idx < len(strings) else ''
                elif v_el is not None:
                    val = v_el.text or ''
                if val:
                    row_vals[col] = val

            if not row_vals.get('C'):
                continue

            # 수량 파싱 및 -1 제외
            try:
                qty = int(float(row_vals.get('I', 0) or 0))
            except:
                qty = 0
            if qty <= 0:
                continue  # 수량 -1 또는 0 제외

            # 특이사항(P열)에 '교환' 또는 '샘플' 포함 시 제외
            note = row_vals.get('P', '').strip()
            if '교환' in note or '샘플' in note:
                continue

            # 일자 파싱
            raw_date = row_vals.get('B', '')
            sale_date = re.sub(r'\s*-\d+$', '', raw_date).strip()
            try:
                dt.strptime(sale_date, '%Y/%m/%d')
                sale_date = sale_date.replace('/', '-')
            except:
                sale_date = ''

            # 실적용거래처명(AE열) 처리
            real_seller = row_vals.get('AE', '').strip()
            buyer       = row_vals.get('D', '').strip()

            # 베이비하우스_본사 → 수취인명으로 대체
            # 단, 수취인에 "고객님"이 포함된 경우는 제외 (개인 고객 주문)
            if '본사' in real_seller:
                if buyer and '고객님' in buyer:
                    continue  # 베이비하우스_본사이고 수취인이 "고객님"인 경우만 제외
                elif buyer:
                    real_seller = buyer

            # 언더바 정규화: "베이비하우스_영통점" → "베이비하우스 영통점"
            real_seller = real_seller.replace('_', ' ')
            # 별칭 처리: 위드에이컴퍼니 → 베이비하우스 관악점
            real_seller = resolve_seller(real_seller)

            # 채널 판별 (오프라인/백화점) — 원본 거래처명(C열) 기준
            seller_name_raw = row_vals.get('C', '').strip()
            channel = detect_channel(seller_name_raw, real_seller)

            results.append({
                'sale_date':    sale_date,
                'seller_name':  seller_name_raw,
                'item_code':    row_vals.get('G', '').strip(),
                'item_name':    row_vals.get('H', '').strip(),
                'item_group':   row_vals.get('AA', '').strip(),
                'quantity':     qty,
                'unit_price':   int(float(row_vals.get('K', 0) or 0)),
                'supply_price': int(float(row_vals.get('L', 0) or 0)),
                'vat':          int(float(row_vals.get('M', 0) or 0)),
                'total':        int(float(row_vals.get('N', 0) or 0)),
                'buyer':        buyer,
                'buyer_phone':  row_vals.get('E', '').strip(),
                'real_seller':  real_seller,
                'note':         note,
                'channel':      channel,
                'trade_code':   row_vals.get('AC', '').strip(),  # 거래처코드 (수정4)
                'category':     row_vals.get('O', '').strip(),   # 구분 (예: 10+1 무상제공)
            })
    return results

@app.errorhandler(413)
def too_large(e):
    return jsonify({"error": "파일이 너무 큽니다 (최대 50MB)"}), 413

@app.route("/api/upload/xlsx/preview", methods=["POST"])
@login_required
def upload_xlsx_preview():
    f = request.files.get("file")
    if not f: return jsonify({"error": "파일이 없습니다"}), 400
    if not f.filename.lower().endswith(('.xlsx', '.xls')):
        return jsonify({"error": "xlsx 파일만 업로드 가능합니다"}), 400
    try:
        data = f.read()
        rows = parse_xlsx_sales(data)
    except Exception as e:
        return jsonify({"error": f"파일 파싱 오류: {str(e)}"}), 400

    # 날짜 범위
    dates = [r['sale_date'] for r in rows if r['sale_date']]
    d_from = min(dates, default='')
    d_to   = max(dates, default='')

    # 기간 파악 (월 단위)
    months = sorted(set(d[:7] for d in dates if d))

    # real_seller 기준 집계
    sellers = {}
    for r in rows:
        name = r['real_seller'] or r['seller_name']
        if name not in sellers:
            sellers[name] = {'count': 0, 'total': 0, 'qty': 0}
        sellers[name]['count'] += 1
        sellers[name]['total'] += r['total']
        sellers[name]['qty']   += r['quantity']

    # 이미 저장된 해당 월 데이터 여부 확인
    conn = get_db()
    existing_months = []
    for m in months:
        cnt = conn.execute("SELECT COUNT(*) FROM sales_data WHERE sale_date LIKE ?",
                           (f"{m}%",)).fetchone()[0]
        if cnt > 0:
            existing_months.append(m)
    conn.close()

    return jsonify({
        "count": len(rows),
        "seller_count": len(sellers),
        "months": months,
        "existing_months": existing_months,
        "sellers": [{"name": k, "count": v['count'], "total": v['total'], "qty": v['qty']}
                    for k, v in sorted(sellers.items(), key=lambda x: -x[1]['total'])],
        "date_range": {"from": d_from, "to": d_to},
    })

@app.route("/api/upload/xlsx/commit", methods=["POST"])
@login_required
def upload_xlsx_commit():
    f = request.files.get("file")
    if not f: return jsonify({"error": "파일이 없습니다"}), 400
    try:
        data = f.read()
        rows = parse_xlsx_sales(data)
    except Exception as e:
        return jsonify({"error": f"파싱 오류: {str(e)}"}), 400

    if not rows:
        return jsonify({"error": "유효한 데이터가 없습니다. 수량이 0 이하이거나 교환 처리된 행만 있을 수 있습니다."}), 400

    overwrite = request.form.get("overwrite", "0") == "1"
    batch = datetime.now().strftime("%Y%m%d%H%M%S")
    conn = get_db()

    # 해당 월 데이터만 교체 (누적 방식)
    dates = [r['sale_date'] for r in rows if r['sale_date']]
    months = sorted(set(d[:7] for d in dates if d))
    for m in months:
        conn.execute("DELETE FROM sales_data WHERE sale_date LIKE ?", (f"{m}%",))

    # 수정1: 원본 업로드 파일 그대로 보관 (기초데이터 시트 재현용) — 겹치는 월의 기존 원본 파일은 교체
    # 저장 실패해도 판매 데이터 업로드 자체는 절대 막히지 않도록 별도로 보호
    try:
        conn.execute("""CREATE TABLE IF NOT EXISTS sales_upload_file (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            upload_batch TEXT, year INTEGER, months TEXT DEFAULT '',
            filename TEXT DEFAULT '', file_b64 TEXT, uploaded_at TEXT DEFAULT '')""")
        import base64 as _b64
        file_b64 = _b64.b64encode(data).decode('ascii')
        years_covered = sorted(set(d[:4] for d in dates if d))
        for m in months:
            conn.execute("DELETE FROM sales_upload_file WHERE months LIKE ?", (f"%{m}%",))
        conn.execute("""INSERT INTO sales_upload_file (upload_batch, year, months, filename, file_b64, uploaded_at)
            VALUES(?,?,?,?,?,?)""",
            (batch, int(years_covered[0]) if years_covered else datetime.now().year,
             ','.join(months), f.filename or '', file_b64, datetime.now().strftime('%Y-%m-%d %H:%M')))
    except Exception as _raw_save_err:
        print(f"[경고] 원본 파일 저장 실패 (판매 데이터는 정상 저장됨): {_raw_save_err}")

    # 판매 데이터 저장
    for r in rows:
        conn.execute("""INSERT INTO sales_data
            (sale_date,seller_name,item_code,item_name,item_group,quantity,
             unit_price,supply_price,vat,total,buyer,buyer_phone,real_seller,upload_batch,note,channel,trade_code,category)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (r['sale_date'], r['seller_name'], r['item_code'], r['item_name'],
             r['item_group'], r['quantity'], r['unit_price'], r['supply_price'],
             r['vat'], r['total'], r['buyer'], r['buyer_phone'],
             r['real_seller'], batch, r.get('note', ''), r.get('channel', '오프라인'), r.get('trade_code', ''),
             r.get('category', '')))

    conn.commit(); conn.close()
    return jsonify({"ok": True, "rows": len(rows), "months": months, "batch": batch})

@app.route("/api/sellers")
@login_required
def api_sellers():
    conn = get_db()
    rows = [dict(r) for r in conn.execute(
        "SELECT * FROM sellers ORDER BY total_sales DESC").fetchall()]
    conn.close()
    return jsonify(rows)

@app.route("/api/admin/merge-seller", methods=["POST"])
@login_required
def api_merge_seller():
    """두 real_seller를 하나로 통합 (from → to)"""
    d = request.json or {}
    from_seller = d.get('from_seller','').strip()
    to_seller   = d.get('to_seller','').strip()
    if not from_seller or not to_seller or from_seller == to_seller:
        return jsonify({'ok': False, 'msg': '매장명을 확인해주세요'}), 400
    conn = get_db()
    cnt = conn.execute("SELECT COUNT(*) FROM sales_data WHERE real_seller=?", (from_seller,)).fetchone()[0]
    conn.execute("UPDATE sales_data SET real_seller=? WHERE real_seller=?", (to_seller, from_seller))
    conn.execute("UPDATE display_record SET seller_name=? WHERE seller_name=?", (to_seller, from_seller))
    conn.commit(); conn.close()
    return jsonify({'ok': True, 'merged': cnt, 'from': from_seller, 'to': to_seller})

@app.route("/api/admin/delete-seller", methods=["POST"])
@login_required
def api_delete_seller():
    """real_seller 항목 삭제 (판매 데이터 포함)"""
    d = request.json or {}
    seller = d.get('seller_name','').strip()
    if not seller:
        return jsonify({'ok': False, 'msg': '매장명을 입력해주세요'}), 400
    conn = get_db()
    cnt = conn.execute("SELECT COUNT(*) FROM sales_data WHERE real_seller=?", (seller,)).fetchone()[0]
    conn.execute("DELETE FROM sales_data WHERE real_seller=?", (seller,))
    conn.execute("DELETE FROM display_record WHERE seller_name=?", (seller,))
    conn.commit(); conn.close()
    return jsonify({'ok': True, 'deleted': cnt, 'seller': seller})

@app.route("/api/admin/normalize-sellers", methods=["POST"])
@login_required
def normalize_sellers():
    """sales_data의 real_seller 정규화 + display_record 링크맘 공백 통합"""
    LINKMOM_SPACE_MAP = {
        '링크맘 경기 광주점':   '링크맘 경기광주점',
        '링크맘 대구 달성점':   '링크맘 대구달성점',
        '링크맘 대구 성서점':   '링크맘 대구성서점',
        '링크맘 대구 수성점':   '링크맘 대구수성점',
        '링크맘 파주 직영점':   '링크맘 파주직영점',
        '링크맘 의정부 민락점': '링크맘 의정부민락점',
        '링크맘 의정부 직영점': '링크맘 의정부직영점',
    }
    conn = get_db()
    rows = conn.execute("SELECT DISTINCT real_seller FROM sales_data WHERE real_seller != ''").fetchall()
    updated = 0
    deleted = 0

    for r in rows:
        old = r[0]
        if '고객' in old:
            conn.execute("DELETE FROM sales_data WHERE real_seller=?", (old,))
            deleted += 1; continue
        new = old.replace('_', ' ').strip()
        new = LINKMOM_SPACE_MAP.get(new, new)
        new = SELLER_ALIAS.get(new, new)
        new = resolve_seller(new)
        if old != new:
            conn.execute("UPDATE sales_data SET real_seller=? WHERE real_seller=?", (new, old))
            updated += 1

    # display_record — 링크맘 공백 버전을 공백없는 버전으로 통합
    disp_rows = conn.execute("SELECT DISTINCT seller_name FROM display_record WHERE seller_name!=''").fetchall()
    disp_updated = 0
    for r in disp_rows:
        old = r[0]
        if '고객' in old:
            conn.execute("DELETE FROM display_record WHERE seller_name=?", (old,))
            continue
        new = old.replace('_',' ').strip()
        # 링크맘 공백 정규화 (우선 적용)
        new = LINKMOM_SPACE_MAP.get(new, new)
        new = SELLER_ALIAS.get(new, new)
        new = resolve_seller(new)
        if old != new:
            # UNIQUE 제약 처리: 같은 캠페인+제품이면 점수 합산 후 삭제
            conflicts = conn.execute("""
                SELECT dr_old.id, dr_old.campaign_id, dr_old.product_name, dr_old.score
                FROM display_record dr_old
                WHERE dr_old.seller_name=?
            """, (old,)).fetchall()
            for cf in conflicts:
                cf_id, cf_camp, cf_prod, cf_score = cf
                existing = conn.execute("""
                    SELECT id, score FROM display_record
                    WHERE seller_name=? AND campaign_id=? AND product_name=?
                """, (new, cf_camp, cf_prod)).fetchone()
                if existing:
                    # 더 높은 점수 유지
                    keep_score = max(existing[1] or 0, cf_score or 0)
                    conn.execute("UPDATE display_record SET score=? WHERE id=?", (keep_score, existing[0]))
                    conn.execute("DELETE FROM display_record WHERE id=?", (cf_id,))
                else:
                    conn.execute("UPDATE display_record SET seller_name=? WHERE id=?", (new, cf_id))
            disp_updated += 1

    # branches 지역 자동 배정
    branches = conn.execute("SELECT id, name FROM branches WHERE region='' OR region IS NULL").fetchall()
    region_updated = 0
    for b in branches:
        region = detect_region_from_name(b["name"])
        if region:
            conn.execute("UPDATE branches SET region=? WHERE id=?", (region, b["id"]))
            region_updated += 1

    merge_stats = _apply_store_merges(conn)
    conn.commit(); conn.close()
    return jsonify({
        "ok": True, "normalized": updated + merge_stats['sales_renamed'], "deleted": deleted,
        "disp_updated": disp_updated, "region_updated": region_updated + merge_stats['region_updated'],
        "branches_merged": merge_stats['branches_merged']
    })

@app.route("/api/admin/merge-branches", methods=["POST"])
@login_required
def merge_branches():
    """띄어쓰기/언더바 차이로 중복된 판매처 통합 — 연간 실적 기준, 모든 연락처 정보 병합"""
    conn = get_db()
    year = str(datetime.now().year)
    branches = [dict(r) for r in conn.execute(
        "SELECT id,name,ceo,ceo_phone,store_manager,store_manager_phone,manager,phone,address,email,region,note,status FROM branches ORDER BY name").fetchall()]

    def normalize_nm(name):
        return name.replace('_','').replace(' ','').replace('(','').replace(')','').lower()

    # 정규화된 이름으로 그룹화
    groups = {}
    for b in branches:
        key = normalize_nm(b['name'])
        groups.setdefault(key, []).append(b)

    merged = 0
    for key, group in groups.items():
        if len(group) < 2: continue
        # 연간 실적 기준으로 대표 선정
        best = None; best_sales = -1
        for b in group:
            sales = conn.execute(
                "SELECT COALESCE(SUM(total),0) FROM sales_data WHERE real_seller=? AND sale_date LIKE ?",
                (b['name'], f"{year}%")).fetchone()[0]
            if sales > best_sales: best_sales = sales; best = b

        # 나머지 브랜치에서 정보 수집하여 best에 병합
        def pick(vals): return next((v for v in vals if v and v.strip()), '')
        for b in group:
            if b['id'] == best['id']: continue
            # 연락처 정보 없는 쪽에서 있는 쪽으로 채우기
            updates = {}
            for field in ['ceo','ceo_phone','store_manager','store_manager_phone','manager','phone','address','email','region']:
                if not best.get(field) and b.get(field):
                    updates[field] = b[field]
            if updates:
                set_clause = ', '.join(f"{k}=?" for k in updates)
                conn.execute(f"UPDATE branches SET {set_clause} WHERE id=?",
                             list(updates.values()) + [best['id']])
                best.update(updates)
            # sales_data real_seller 업데이트
            conn.execute("UPDATE sales_data SET real_seller=? WHERE real_seller=?",
                         (best['name'], b['name']))
            conn.execute("DELETE FROM branches WHERE id=?", (b['id'],))
            merged += 1

    # 지역 자동 배정
    branches_no_region = conn.execute("SELECT id,name FROM branches WHERE region='' OR region IS NULL").fetchall()
    region_updated = 0
    for b in branches_no_region:
        region = detect_region_from_name(b["name"])
        if region:
            conn.execute("UPDATE branches SET region=? WHERE id=?", (region, b["id"]))
            region_updated += 1
    conn.commit(); conn.close()
    return jsonify({"ok": True, "merged": merged, "region_updated": region_updated})

# ── 주별 세부 품목 API ─────────────────────────
@app.route("/api/sales-data/weekly-detail")
@login_required
def sales_weekly_detail():
    week_key = request.args.get("week_key", "")
    seller   = request.args.get("seller",   "").strip()
    conn     = get_db()

    params = [week_key]
    conds  = ["strftime('%Y-%W', sale_date) = ?", "sale_date != ''"]
    if seller:
        conds.append("real_seller = ?")
        params.append(seller)

    where = " AND ".join(conds)

    items = [dict(r) for r in conn.execute(f"""
        SELECT item_name, item_code, item_group,
               SUM(quantity) qty, AVG(unit_price) avg_price, SUM(total) total, COUNT(*) cnt
        FROM sales_data
        WHERE {where}
        GROUP BY item_name ORDER BY total DESC""", params).fetchall()]

    summary = conn.execute(f"""
        SELECT COUNT(*) cnt, SUM(quantity) qty, SUM(total) total,
               MIN(sale_date) date_from, MAX(sale_date) date_to
        FROM sales_data WHERE {where}""", params).fetchone()

    conn.close()
    return jsonify({"items": items, "summary": dict(summary), "week_key": week_key, "seller": seller})

# ── 주별 실적 API ──────────────────────────────
@app.route("/api/sales-data/weekly")
@login_required
def sales_data_weekly():
    year   = request.args.get("year",   str(datetime.now().year))
    month  = request.args.get("month",  "").strip()
    seller = request.args.get("seller", "").strip()
    channel = request.args.get("channel", "").strip()
    conn   = get_db()

    params = []
    conds  = ["sale_date != ''"]

    if month:
        conds.append("sale_date LIKE ?")
        params.append(f"{year}-{month.zfill(2)}%")
    else:
        conds.append("sale_date LIKE ?")
        params.append(f"{year}%")

    if seller:
        conds.append("real_seller = ?")
        params.append(seller)

    if channel:
        conds.append("channel = ?")
        params.append(channel)

    where = " AND ".join(conds)

    rows = [dict(r) for r in conn.execute(f"""
        SELECT
            strftime('%Y-%W', sale_date) AS week_key,
            COUNT(*) cnt,
            SUM(quantity) qty,
            SUM(total) total,
            MIN(sale_date) AS min_date
        FROM sales_data
        WHERE {where} AND sale_date != ''
        GROUP BY week_key
        ORDER BY week_key""", params).fetchall()]
    conn.close()

    # 주차별 일요일~토요일 범위 계산
    from datetime import datetime as dt, timedelta

    def get_week_range(date_str):
        d = dt.strptime(date_str, "%Y-%m-%d")
        wd = d.weekday()  # 0=월
        days_to_sun = (wd + 1) % 7
        sun = d - timedelta(days=days_to_sun)
        sat = sun + timedelta(days=6)
        return sun.strftime("%Y-%m-%d"), sat.strftime("%Y-%m-%d")

    for r in rows:
        try:
            r['week_start'], r['week_end'] = get_week_range(r['min_date'])
        except Exception:
            r['week_start'] = r.get('min_date', '')
            r['week_end']   = ''

    # 선택 월이 있으면 해당 월의 모든 주차를 채움 (데이터 없는 주도 표시)
    if month and rows:
        import calendar
        yr_int = int(year)
        mo_int = int(month)
        # 해당 월의 첫날~마지막날
        first_day = dt(yr_int, mo_int, 1)
        last_day  = dt(yr_int, mo_int, calendar.monthrange(yr_int, mo_int)[1])

        # 해당 월에 포함된 모든 주(일~토) 목록 생성
        all_weeks = {}
        cur = first_day
        while cur <= last_day:
            wk_start, wk_end = get_week_range(cur.strftime("%Y-%m-%d"))
            wk_key = cur.strftime("%Y-%W")
            if wk_key not in all_weeks:
                all_weeks[wk_key] = {'week_key': wk_key, 'week_start': wk_start, 'week_end': wk_end,
                                     'cnt': 0, 'qty': 0, 'total': 0, 'min_date': cur.strftime("%Y-%m-%d")}
            cur += timedelta(days=1)

        # 실제 데이터로 채우기
        data_map = {r['week_key']: r for r in rows}
        for wk_key in all_weeks:
            if wk_key in data_map:
                all_weeks[wk_key] = data_map[wk_key]

        rows = sorted(all_weeks.values(), key=lambda x: x['week_key'])

    return jsonify(rows)

# ── 월별 세부 품목 API ─────────────────────────
@app.route("/api/sales-data/monthly-detail")
@login_required
def sales_monthly_detail():
    year   = request.args.get("year",   str(datetime.now().year))
    month  = request.args.get("month",  "")
    seller = request.args.get("seller", "").strip()
    conn   = get_db()

    params = [f"{year}-{month.zfill(2)}%"] if month else [f"{year}%"]
    where  = "sale_date LIKE ?"
    if seller:
        where  += " AND real_seller=?"
        params.append(seller)

    # 품목별 집계
    items = [dict(r) for r in conn.execute(f"""
        SELECT item_name, item_code, item_group,
               SUM(quantity) qty, AVG(unit_price) avg_price, SUM(total) total, COUNT(*) cnt
        FROM sales_data
        WHERE {where} AND sale_date != ''
        GROUP BY item_name ORDER BY total DESC""", params).fetchall()]

    # 요약
    summary = conn.execute(f"""
        SELECT COUNT(*) cnt, SUM(quantity) qty, SUM(total) total
        FROM sales_data WHERE {where} AND sale_date != ''""", params).fetchone()

    conn.close()
    return jsonify({
        "items": items,
        "summary": dict(summary),
        "year": year, "month": month, "seller": seller
    })

# ── 엑셀 템플릿 다운로드 ───────────────────────
@app.route("/api/template/branches")
@login_required
def template_branches():
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["지사명","지역","담당자","전화","이메일","주소","상태","계약일","수수료율","메모"])
    w.writerow(["서울 강남지사","서울","홍길동","010-1234-5678","example@visang.com","서울시 강남구","운영중","2024-01-01",5.0,"예시 데이터"])
    buf.seek(0)
    return send_file(io.BytesIO(buf.getvalue().encode("utf-8-sig")), mimetype="text/csv",
                     as_attachment=True, download_name="지사_업로드_양식.csv")

@app.route("/api/template/sales")
@login_required
def template_sales():
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["지사명","연도","1월목표","1월실적","2월목표","2월실적","3월목표","3월실적",
                "4월목표","4월실적","5월목표","5월실적","6월목표","6월실적",
                "7월목표","7월실적","8월목표","8월실적","9월목표","9월실적",
                "10월목표","10월실적","11월목표","11월실적","12월목표","12월실적"])
    w.writerow(["서울 강남지사", 2026,
                1000,850, 1200,1100, 1100,980, 1300,1250, 1400,1300, 1200,1150,
                1100,1000, 1300,1200, 1400,1350, 1500,1420, 1600,1500, 1800,1700])
    buf.seek(0)
    return send_file(io.BytesIO(buf.getvalue().encode("utf-8-sig")), mimetype="text/csv",
                     as_attachment=True, download_name="판매부수_업로드_양식.csv")

# ── 엑셀 업로드 (미리보기) ────────────────────
@app.route("/api/upload/branches/preview", methods=["POST"])
@login_required
def upload_branches_preview():
    f = request.files.get("file")
    if not f: return jsonify({"error":"파일이 없습니다"}), 400
    content = f.read().decode("utf-8-sig")
    reader = csv.DictReader(io.StringIO(content))
    rows, errors = [], []
    REGIONS = ["서울","경기","인천","강원","충북","충남","대전 세종","경북","경남","대구","부산","울산","전북","전남","광주","제주"]
    for i, row in enumerate(reader, 1):
        name = row.get("지사명","").strip()
        region = row.get("지역","").strip()
        if not name:
            errors.append(f"{i}행: 지사명 누락")
            continue
        if region and region not in REGIONS:
            errors.append(f"{i}행 [{name}]: 알 수 없는 지역 '{region}'")
        rows.append({
            "name": name, "region": region,
            "manager": row.get("담당자","").strip(),
            "phone": row.get("전화","").strip(),
            "email": row.get("이메일","").strip(),
            "address": row.get("주소","").strip(),
            "status": row.get("상태","운영중").strip() or "운영중",
            "contract_date": row.get("계약일","").strip(),
            "fee_rate": float(row.get("수수료율",0) or 0),
            "note": row.get("메모","").strip(),
        })
    return jsonify({"rows": rows, "errors": errors, "count": len(rows)})

@app.route("/api/upload/branches/commit", methods=["POST"])
@login_required
def upload_branches_commit():
    data = request.json
    rows = data.get("rows", [])
    mode = data.get("mode", "append")  # append | overwrite
    conn = get_db()
    if mode == "overwrite":
        conn.execute("DELETE FROM branches")
        conn.execute("DELETE FROM sales")
    added = 0
    for r in rows:
        existing = conn.execute("SELECT id FROM branches WHERE name=?", (r["name"],)).fetchone()
        if existing:
            conn.execute("""UPDATE branches SET region=?,manager=?,phone=?,email=?,
                            address=?,status=?,contract_date=?,fee_rate=?,note=? WHERE id=?""",
                (r["region"],r["manager"],r["phone"],r["email"],r["address"],
                 r["status"],r["contract_date"],r["fee_rate"],r["note"],existing["id"]))
        else:
            conn.execute("""INSERT INTO branches(name,region,manager,phone,email,address,status,contract_date,fee_rate,note)
                            VALUES(?,?,?,?,?,?,?,?,?,?)""",
                (r["name"],r["region"],r["manager"],r["phone"],r["email"],
                 r["address"],r["status"],r["contract_date"],r["fee_rate"],r["note"]))
            added += 1
    conn.commit(); conn.close()
    return jsonify({"ok": True, "added": added, "total": len(rows)})

@app.route("/api/upload/sales/preview", methods=["POST"])
@login_required
def upload_sales_preview():
    f = request.files.get("file")
    if not f: return jsonify({"error":"파일이 없습니다"}), 400
    content = f.read().decode("utf-8-sig")
    reader = csv.DictReader(io.StringIO(content))
    rows, errors = [], []
    conn = get_db()
    for i, row in enumerate(reader, 1):
        name = row.get("지사명","").strip()
        year = row.get("연도","").strip()
        if not name or not year:
            errors.append(f"{i}행: 지사명 또는 연도 누락"); continue
        branch = conn.execute("SELECT id FROM branches WHERE name=?", (name,)).fetchone()
        if not branch:
            errors.append(f"{i}행: '{name}' 지사가 시스템에 없음 (지사 먼저 등록 필요)")
            continue
        months = []
        for m in range(1, 13):
            t = int(row.get(f"{m}월목표", 0) or 0)
            a = int(row.get(f"{m}월실적", 0) or 0)
            months.append({"month": m, "target": t, "actual": a})
        rows.append({"branch_id": branch["id"], "branch_name": name,
                     "year": int(year), "months": months})
    conn.close()
    return jsonify({"rows": rows, "errors": errors, "count": len(rows)})

@app.route("/api/upload/sales/commit", methods=["POST"])
@login_required
def upload_sales_commit():
    data = request.json
    rows = data.get("rows", [])
    conn = get_db()
    for r in rows:
        for m in r["months"]:
            conn.execute("""INSERT INTO sales(branch_id,year,month,target,actual) VALUES(?,?,?,?,?)
                ON CONFLICT(branch_id,year,month) DO UPDATE SET target=excluded.target,actual=excluded.actual""",
                (r["branch_id"], r["year"], m["month"], m["target"], m["actual"]))
    conn.commit(); conn.close()
    return jsonify({"ok": True, "total": len(rows)})

# ── 매장과의 소통 API ────────────────────────────────
@app.route("/api/communication")
@login_required
def api_communication_list():
    """전체 소통 기록 또는 특정 매장의 소통 기록 조회"""
    seller = request.args.get('seller', '').strip()
    conn = get_db()
    if seller:
        rows = [dict(r) for r in conn.execute("""
            SELECT * FROM store_communication WHERE seller_name=? ORDER BY comm_date DESC, id DESC
        """, (seller,)).fetchall()]
    else:
        rows = [dict(r) for r in conn.execute("""
            SELECT * FROM store_communication ORDER BY comm_date DESC, id DESC LIMIT 200
        """).fetchall()]
    conn.close()
    return jsonify(rows)


def polish_memo(raw_text, seller_name='', comm_type='방문'):
    """대충 적은 메모를 영업 전문가 문체의 보고서 형식으로 다듬기 (Claude API 사용, 실패 시 원문 유지)"""
    raw_text = (raw_text or '').strip()
    if not raw_text:
        return raw_text
    api_key = os.environ.get('ANTHROPIC_API_KEY', '')
    if not api_key:
        return raw_text
    try:
        import requests
        prompt = f"""다음은 영업 담당자가 매장 방문/통화 후 대충 적은 메모입니다.
이 내용을 절대 과장하거나 없는 사실을 추가하지 말고, 있는 내용 그대로 영업 보고서에 어울리는
정중하고 간결한 문어체로 다듬어주세요. 불필요한 수식어나 인사말은 넣지 말고, 2~4문장 이내로 작성하세요.
결과는 다듬어진 메모 텍스트만 출력하세요 (설명, 따옴표, 접두사 없이).

매장명: {seller_name}
소통 유형: {comm_type}
원본 메모: {raw_text}"""
        resp = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={
                "x-api-key": api_key,
                "anthropic-version": "2023-06-01",
                "content-type": "application/json",
            },
            json={
                "model": "claude-sonnet-4-6",
                "max_tokens": 300,
                "messages": [{"role": "user", "content": prompt}],
            },
            timeout=10,
        )
        if resp.status_code == 200:
            data = resp.json()
            text_blocks = [b.get('text','') for b in data.get('content',[]) if b.get('type')=='text']
            polished = ''.join(text_blocks).strip()
            if polished:
                return polished
    except Exception:
        pass
    return raw_text


@app.route("/api/communication/polish", methods=["POST"])
@login_required
def api_communication_polish_preview():
    """메모 다듬기 미리보기 (저장 전 확인용)"""
    d = request.json or {}
    raw_memo = d.get('memo', '').strip()
    seller = d.get('seller_name', '')
    comm_type = d.get('comm_type', '방문')
    if not raw_memo:
        return jsonify({'ok': False, 'msg': '메모를 입력해주세요'}), 400
    polished = polish_memo(raw_memo, seller, comm_type)
    return jsonify({'ok': True, 'polished': polished, 'changed': polished != raw_memo})


@app.route("/api/communication", methods=["POST"])
@login_required
def api_communication_add():
    """소통 기록 추가 — 메모는 자동으로 영업 보고서 문체로 다듬어 저장"""
    d = request.json or {}
    seller = d.get('seller_name', '').strip()
    comm_date = d.get('comm_date', '').strip()
    raw_memo = d.get('memo', '').strip()
    if not seller or not comm_date:
        return jsonify({'ok': False, 'msg': '매장명과 날짜는 필수입니다'}), 400
    comm_type = d.get('comm_type','방문')
    polished = polish_memo(raw_memo, seller, comm_type)
    conn = get_db()
    user_name = session.get('user', {}).get('name', '')
    conn.execute("""INSERT INTO store_communication
        (seller_name, comm_date, comm_type, memo, raw_memo, created_by, created_at)
        VALUES(?,?,?,?,?,?,?)""",
        (seller, comm_date, comm_type, polished, raw_memo,
         user_name, datetime.now().strftime('%Y-%m-%d %H:%M')))
    conn.commit()
    new_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
    conn.close()
    return jsonify({'ok': True, 'id': new_id, 'polished_memo': polished})


@app.route("/api/communication/<int:cid>", methods=["DELETE"])
@login_required
def api_communication_delete(cid):
    conn = get_db()
    conn.execute("DELETE FROM store_communication WHERE id=?", (cid,))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/communication/<int:cid>", methods=["PUT"])
@login_required
def api_communication_update(cid):
    d = request.json or {}
    conn = get_db()
    conn.execute("""UPDATE store_communication SET comm_date=?, comm_type=?, memo=? WHERE id=?""",
        (d.get('comm_date',''), d.get('comm_type','방문'), d.get('memo',''), cid))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/communication/report")
@login_required
def api_communication_report():
    """특정 매장의 소통 보고서 — 매출/최근흐름/소통이력 종합"""
    seller = request.args.get('seller', '').strip()
    year = request.args.get('year', str(datetime.now().year))
    if not seller:
        return jsonify({'ok': False, 'msg': '매장명 필요'}), 400

    conn = get_db()

    # 소통 이력
    comm_history = [dict(r) for r in conn.execute("""
        SELECT * FROM store_communication WHERE seller_name=? ORDER BY comm_date DESC
    """, (seller,)).fetchall()]

    # 연간 매출
    total_row = conn.execute("""
        SELECT SUM(total), SUM(quantity), COUNT(*) FROM sales_data
        WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
    """, (seller, f"{year}%")).fetchone()
    year_total = total_row[0] or 0
    year_qty   = total_row[1] or 0
    year_cnt   = total_row[2] or 0

    # 월별 흐름
    monthly = [dict(mo=r[0], total=r[1] or 0, qty=r[2] or 0) for r in conn.execute("""
        SELECT CAST(strftime('%m',sale_date) AS INTEGER) mo, SUM(total), SUM(quantity)
        FROM sales_data WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
        GROUP BY mo ORDER BY mo
    """, (seller, f"{year}%")).fetchall()]

    # 최근 판매 제품 TOP5 (최근 판매일 기준)
    top_items = [dict(name=normalize_item_name(r[0]), group=r[1], total=r[2] or 0, qty=r[3] or 0, last=r[4])
                 for r in conn.execute("""
        SELECT item_name, item_group, SUM(total), SUM(quantity), MAX(sale_date)
        FROM sales_data WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
        GROUP BY item_name ORDER BY SUM(total) DESC LIMIT 8
    """, (seller, f"{year}%")).fetchall()]
    # 브랜드 정규화 + 같은 제품 합산
    merged_items = {}
    for it in top_items:
        b = remap_group(it['group'], '')
        key = it['name']
        if key not in merged_items:
            merged_items[key] = {'name': key, 'brand': b, 'total': 0, 'qty': 0, 'last': it['last']}
        merged_items[key]['total'] += it['total']
        merged_items[key]['qty']   += it['qty']
    top5 = sorted(merged_items.values(), key=lambda x: -x['total'])[:5]

    # 추세 계산
    vals = [m['total'] for m in monthly]
    if len(vals) >= 2:
        pct = round((vals[-1]-vals[-2])/vals[-2]*100, 1) if vals[-2] else 0
        direction = '상승' if pct >= 10 else '하락' if pct <= -10 else '안정'
    else:
        pct = 0; direction = '데이터 부족'

    conn.close()
    return jsonify({
        'ok': True,
        'seller': seller,
        'year': year,
        'comm_history': comm_history,
        'year_total': year_total, 'year_qty': year_qty, 'year_cnt': year_cnt,
        'monthly': monthly, 'top5': top5,
        'trend_pct': pct, 'trend_direction': direction,
    })


@app.route("/api/export/xlsx/communication")
@login_required
def api_export_communication_xlsx():
    """매장과의 소통 엑셀 — 소통이력 + 매출/최근흐름 포함, 심플 보고용"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    seller = request.args.get('seller', '').strip()
    year = request.args.get('year', str(datetime.now().year))

    conn = get_db()
    if seller:
        sellers_to_export = [seller]
    else:
        sellers_to_export = [r[0] for r in conn.execute(
            "SELECT DISTINCT seller_name FROM store_communication ORDER BY seller_name").fetchall()]

    wb = openpyxl.Workbook()
    ws = wb.active
    FNAME = '맑은 고딕'
    def mf(h): return PatternFill("solid", fgColor=h)
    thin = Side(style='thin', color='E5E7EB')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr  = Alignment(horizontal='center', vertical='center')
    left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    rgt  = Alignment(horizontal='right', vertical='center')

    first_sheet = True
    for s_name in sellers_to_export:
        if not s_name: continue
        if first_sheet:
            ws.title = s_name[:28]
            first_sheet = False
        else:
            ws = wb.create_sheet(title=s_name[:28])

        # 매장 매출 정보
        total_row = conn.execute("""
            SELECT SUM(total), SUM(quantity), COUNT(*) FROM sales_data
            WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
        """, (s_name, f"{year}%")).fetchone()
        year_total = total_row[0] or 0; year_qty = total_row[1] or 0

        monthly = conn.execute("""
            SELECT CAST(strftime('%m',sale_date) AS INTEGER) mo, SUM(total), SUM(quantity)
            FROM sales_data WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
            GROUP BY mo ORDER BY mo
        """, (s_name, f"{year}%")).fetchall()

        top_rows = conn.execute("""
            SELECT item_name, item_group, SUM(total) t, SUM(quantity) q
            FROM sales_data WHERE real_seller=? AND sale_date LIKE ? AND sale_date!=''
            GROUP BY item_name ORDER BY t DESC LIMIT 10
        """, (s_name, f"{year}%")).fetchall()
        merged = {}
        for r in top_rows:
            nm = normalize_item_name(r[0]); b = remap_group(r[1], '')
            if nm not in merged: merged[nm] = {'brand': b, 'total': 0, 'qty': 0}
            merged[nm]['total'] += r[2] or 0; merged[nm]['qty'] += r[3] or 0
        top5 = sorted(merged.items(), key=lambda x: -x[1]['total'])[:5]

        comm_rows = conn.execute("""
            SELECT comm_date, comm_type, memo, created_by FROM store_communication
            WHERE seller_name=? ORDER BY comm_date DESC
        """, (s_name,)).fetchall()

        # ── 타이틀 ──
        ws.merge_cells('A1:E1')
        c = ws.cell(row=1, column=1, value=f'{s_name}  —  매장 소통 보고서 ({year}년)')
        c.font=Font(bold=True, size=13, name=FNAME, color='1F2937'); c.alignment=ctr
        ws.row_dimensions[1].height = 26
        ri = 3

        # ── 매출 요약 ──
        c = ws.cell(row=ri, column=1, value='■ 매출 요약'); c.font=Font(bold=True, size=11, name=FNAME); ri += 1
        summary = [('연간 매출', f'{year_total:,}원'), ('연간 판매수량', f'{year_qty:,}개')]
        for label, val in summary:
            ws.cell(row=ri, column=1, value=label).font=Font(size=9, name=FNAME, color='6B7280')
            ws.cell(row=ri, column=2, value=val).font=Font(bold=True, size=10, name=FNAME)
            ri += 1
        ri += 1

        # ── 월별 흐름 ──
        c = ws.cell(row=ri, column=1, value='■ 월별 매출 흐름'); c.font=Font(bold=True, size=11, name=FNAME); ri += 1
        for ci, h in enumerate(['월','매출(원)','수량'], 1):
            c = ws.cell(row=ri, column=ci, value=h); c.font=Font(bold=True, size=9, name=FNAME, color='374151')
            c.fill=mf('F3F4F6'); c.border=bdr; c.alignment=ctr
        ri += 1
        for m in monthly:
            ws.cell(row=ri, column=1, value=f"{m[0]}월").alignment=ctr
            c2 = ws.cell(row=ri, column=2, value=m[1] or 0); c2.number_format='#,##0'; c2.alignment=rgt
            ws.cell(row=ri, column=3, value=m[2] or 0).alignment=ctr
            for ci in range(1,4): ws.cell(row=ri, column=ci).border=bdr
            ri += 1
        ri += 1

        # ── TOP5 제품 ──
        c = ws.cell(row=ri, column=1, value='■ 최근 판매 제품 TOP5'); c.font=Font(bold=True, size=11, name=FNAME); ri += 1
        for ci, h in enumerate(['제품명','브랜드','매출(원)','수량'], 1):
            c = ws.cell(row=ri, column=ci, value=h); c.font=Font(bold=True, size=9, name=FNAME, color='374151')
            c.fill=mf('F3F4F6'); c.border=bdr; c.alignment=ctr
        ri += 1
        for nm, v in top5:
            ws.cell(row=ri, column=1, value=nm).alignment=left
            ws.cell(row=ri, column=2, value=v['brand']).alignment=ctr
            c3 = ws.cell(row=ri, column=3, value=v['total']); c3.number_format='#,##0'; c3.alignment=rgt
            ws.cell(row=ri, column=4, value=v['qty']).alignment=ctr
            for ci in range(1,5): ws.cell(row=ri, column=ci).border=bdr
            ri += 1
        ri += 1

        # ── 소통 이력 ──
        c = ws.cell(row=ri, column=1, value=f'■ 소통 이력 ({len(comm_rows)}건)'); c.font=Font(bold=True, size=11, name=FNAME); ri += 1
        for ci, h in enumerate(['날짜','유형','메모','작성자'], 1):
            c = ws.cell(row=ri, column=ci, value=h); c.font=Font(bold=True, size=9, name=FNAME, color='374151')
            c.fill=mf('F3F4F6'); c.border=bdr; c.alignment=ctr
        ri += 1
        for cr in comm_rows:
            ws.cell(row=ri, column=1, value=cr[0]).alignment=ctr
            ws.cell(row=ri, column=2, value=cr[1]).alignment=ctr
            c3 = ws.cell(row=ri, column=3, value=cr[2]); c3.alignment=left
            ws.cell(row=ri, column=4, value=cr[3]).alignment=ctr
            for ci in range(1,5): ws.cell(row=ri, column=ci).border=bdr
            ws.row_dimensions[ri].height = 26
            ri += 1

        for col, w in zip('ABCDE', [16, 14, 42, 12, 10]):
            ws.column_dimensions[col].width = w

    conn.close()
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = f'매장소통_{seller}_{year}.xlsx' if seller else f'매장소통_전체_{year}.xlsx'
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=fname)


# ── 매장 방문 보고서 API ────────────────────────────────
import re as _re_visit


def _load_workbook_resilient(file_bytes, data_only=False):
    """일부 엑셀(이카운트 등 외부 시스템 내보내기)에 손상된 스타일시트(잘못된 RGB 색상값 등)가
    포함되어 openpyxl 기본 로더가 실패하는 경우를 자동 복구해서 로드.
    잘못된 aRGB 색상값(6자리·공백·오타 등)을 안전한 8자리 값으로 정규화 후 재시도."""
    try:
        return openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=data_only)
    except Exception:
        pass
    # 스타일시트 색상값 정규화 후 재시도
    try:
        import zipfile, re as _re_fix, shutil
        zin = zipfile.ZipFile(io.BytesIO(file_bytes))
        out_buf = io.BytesIO()
        zout = zipfile.ZipFile(out_buf, 'w', zipfile.ZIP_DEFLATED)

        def _fix_rgb(m):
            val = m.group(1).strip().upper()
            val = _re_fix.sub(r'[^0-9A-F]', '', val)  # 공백/특수문자 제거
            if len(val) == 6:
                val = 'FF' + val  # alpha 채널 보강
            if len(val) != 8:
                val = 'FF000000'  # 복구 불가 시 검정으로 대체
            return f'rgb="{val}"'

        for item in zin.namelist():
            content = zin.read(item)
            if item == 'xl/styles.xml':
                text = content.decode('utf-8', errors='replace')
                text = _re_fix.sub(r'rgb="([^"]*)"', _fix_rgb, text)
                content = text.encode('utf-8')
            zout.writestr(item, content)
        zout.close()
        out_buf.seek(0)
        return openpyxl.load_workbook(out_buf, data_only=data_only)
    except Exception:
        return None


def _copy_sheet_with_style(src_ws, dst_ws, value_ws=None):
    """시트를 값+서식(폰트/배경색/테두리/정렬/병합/열너비/행높이)까지 통째로 복사.
    value_ws가 주어지면 수식 셀의 값은 그쪽(data_only=True로 계산된 결과값)에서 가져온다 —
    수식이 그대로 복사되면 원본이 참조하던 다른 시트가 사라져 #VALUE!/#REF! 오류가 나기 때문이다.
    속도: 셀마다 스타일 객체를 복사하면 수천 행짜리 원본 12개월치를 복원할 때 서버 제한시간을 넘기므로,
    같은 서식(style id)은 한 번만 복사해서 캐시해두고 이후 셀에는 그 결과를 재사용한다."""
    from copy import copy as _copy_style
    style_cache = {}   # 원본 셀 style 배열 → 대상 워크북 쪽 style 배열
    for row in src_ws.iter_rows():
        for cell in row:
            v = cell.value
            if value_ws is not None and isinstance(v, str) and v.startswith('='):
                try:
                    v = value_ws.cell(row=cell.row, column=cell.column).value
                except Exception:
                    pass
            new_cell = dst_ws.cell(row=cell.row, column=cell.column, value=v)
            if cell.has_style:
                key = tuple(cell._style)
                cached = style_cache.get(key)
                if cached is None:
                    new_cell.font = _copy_style(cell.font)
                    new_cell.border = _copy_style(cell.border)
                    new_cell.fill = _copy_style(cell.fill)
                    new_cell.number_format = cell.number_format
                    new_cell.protection = _copy_style(cell.protection)
                    new_cell.alignment = _copy_style(cell.alignment)
                    style_cache[key] = _copy_style(new_cell._style)
                else:
                    new_cell._style = _copy_style(cached)
    for col_letter, dim in src_ws.column_dimensions.items():
        if dim.width:
            dst_ws.column_dimensions[col_letter].width = dim.width
        if dim.hidden:
            dst_ws.column_dimensions[col_letter].hidden = dim.hidden
    for row_idx, dim in src_ws.row_dimensions.items():
        if dim.height:
            dst_ws.row_dimensions[row_idx].height = dim.height
    for merged_range in src_ws.merged_cells.ranges:
        try: dst_ws.merge_cells(str(merged_range))
        except Exception: pass
    try:
        dst_ws.freeze_panes = src_ws.freeze_panes
    except Exception:
        pass
    try:
        dst_ws.sheet_view.showGridLines = src_ws.sheet_view.showGridLines
    except Exception:
        pass
    # 삽입된 그림(이미지) 복사 — "브랜드별 매출 비율"/"월별 판매 추이" 등 원본에 붙여넣은
    # 매출 이미지가 여기 해당. 이미지는 셀 범위를 참조하지 않고 위치(anchor)만 가지므로
    # 시트 이름이 달라져도 그대로 복사하면 된다.
    try:
        from copy import copy as _copy_img
        for _img in getattr(src_ws, '_images', []):
            try:
                dst_ws.add_image(_copy_img(_img))
            except Exception:
                pass
    except Exception:
        pass
    # 네이티브 엑셀 차트 복사 — 차트가 데이터를 "같은 시트"에서 참조하던 경우만
    # 수식 문자열의 시트명을 새 시트 이름으로 바꿔줘야 한다(그대로 두면 원본 시트명이 없어서
    # #REF!/#VALUE! 처럼 깨져 보인다). 다른 시트를 참조하던 차트는 그 시트를 복사하지 않으므로
    # 그대로 두면 깨지지만, 적어도 자기 시트 참조 차트는 정상 표시된다.
    try:
        from copy import deepcopy as _deepcopy_chart
        src_title, dst_title = src_ws.title, dst_ws.title
        if src_title != dst_title:
            old_q, new_q = f"'{src_title}'!", f"'{dst_title}'!"
            def _retitle(obj, _seen=None):
                if _seen is None: _seen = set()
                oid = id(obj)
                if oid in _seen: return
                _seen.add(oid)
                if isinstance(obj, str):
                    return
                if hasattr(obj, 'f') and isinstance(getattr(obj, 'f'), str) and old_q in obj.f:
                    obj.f = obj.f.replace(old_q, new_q)
                for attr in ('__dict__',):
                    d = getattr(obj, attr, None)
                    if isinstance(d, dict):
                        for val in d.values():
                            if isinstance(val, (list, tuple)):
                                for it in val: _retitle(it, _seen)
                            elif hasattr(val, '__dict__') or hasattr(val, 'f'):
                                _retitle(val, _seen)
        else:
            def _retitle(obj, _seen=None):
                pass
        for _ch in getattr(src_ws, '_charts', []):
            try:
                new_ch = _deepcopy_chart(_ch)
                _retitle(new_ch)
                dst_ws.add_chart(new_ch)
            except Exception:
                pass
    except Exception:
        pass


def _copy_sheet_values_fast(src_ws, dst_ws):
    """간이 복원 — 값과 열 너비, 첫 행 굵게만 옮긴다(서식 전체 복사가 시간상 어려울 때만 사용)."""
    from openpyxl.styles import Font as _F
    for ri, row in enumerate(src_ws.iter_rows(values_only=True), 1):
        for ci, v in enumerate(row, 1):
            if v is not None:
                dst_ws.cell(row=ri, column=ci, value=v)
    for col_letter, dim in src_ws.column_dimensions.items():
        if dim.width:
            dst_ws.column_dimensions[col_letter].width = dim.width
    try:
        dst_ws.freeze_panes = src_ws.freeze_panes
    except Exception:
        pass


def _restore_raw_data_sheets(wb, conn, year, months_needed=None, seller_filter=''):
    """'기초데이터' — 업로드했던 원본 엑셀을 월별 시트로 그대로 복원한다.
    · months_needed: 필요한 'YYYY-MM' 목록(없으면 그 해 거래가 있는 모든 달)
    · 원본이 없거나 시간 제한으로 복원하지 못한 달이 있으면 '기초데이터_안내' 시트에
      '몇 월이 왜 원본으로 못 나왔는지'를 적고, 그 달 데이터만 요약 목록으로 함께 넣어준다.
    반환: (추가된 시트 이름 리스트, 정보 dict)"""
    import time, base64
    t0 = time.time()
    FULL_STYLE_BUDGET = 5.0    # 원본 서식까지 그대로 복사하는 데 쓰는 시간(초)
    TOTAL_BUDGET = 14.0        # 이 시간이 넘으면 나머지 달은 복원을 포기하고 안내한다

    data_months = sorted(set(r[0] for r in conn.execute(
        "SELECT DISTINCT substr(sale_date,1,7) FROM sales_data WHERE sale_date LIKE ? AND real_seller!=''",
        (f"{year}%",)).fetchall() if r[0]))
    target_months = sorted(set(months_needed)) if months_needed else data_months

    def _months_of(ms): return [m.strip() for m in (ms or '').split(',') if m.strip()]

    files = []
    try:
        for fid, fname, fb64, ms in conn.execute(
                "SELECT id, filename, file_b64, months FROM sales_upload_file WHERE year=? ORDER BY id", (int(year),)).fetchall():
            fm = _months_of(ms)
            if set(fm) & set(target_months):
                files.append((fid, fname, fb64, fm))
    except Exception:
        files = []
    # 같은 달 원본이 여러 번 저장돼 있으면 가장 최근에 올린 파일 하나만 사용한다
    claimed = set()
    picked = []
    for f in sorted(files, key=lambda x: -x[0]):
        if any(m in target_months and m not in claimed for m in f[3]):
            picked.append(f)
            claimed.update(m for m in f[3] if m in target_months)
    files = sorted(picked, key=lambda x: (x[3][0] if x[3] else '9999'))

    covered, simple_mode, skipped_time, failed = set(), set(), set(), set()
    # 여러 달(연간 전체 등)을 한 번에 내려받을 때 원본이 너무 크면 서버가 메모리·시간 한도로 실패하므로 제외한다
    skipped_big = set()
    _total_src = sum(len(f[2] or '') for f in files) * 3 // 4
    if len(target_months) > 2 and _total_src > 3 * 1024 * 1024:
        for f in files:
            skipped_big.update(m for m in f[3] if m in target_months)
        files = []
    sheet_names = []
    for fid, fname, fb64, fm in files:
        need_here = [m for m in fm if m in target_months]
        if time.time() - t0 > TOTAL_BUDGET:
            skipped_time.update(need_here); continue
        try:
            src_bytes = base64.b64decode(fb64)
            src_wb = _load_workbook_resilient(src_bytes)
            if src_wb is None:
                failed.update(need_here); continue
            label = f"{fm[0][5:7]}월" if len(fm) == 1 else f"{fm[0][5:7]}-{fm[-1][5:7]}월"
            use_full = (time.time() - t0) <= FULL_STYLE_BUDGET and len(fb64 or '') * 3 // 4 <= 6 * 1024 * 1024
            for sn in src_wb.sheetnames:
                src_ws = src_wb[sn]
                tab = (f"기초_{label}" if len(src_wb.sheetnames) == 1 else f"기초_{label}_{sn}")[:31]
                base_tab, suf = tab, 1
                while tab in wb.sheetnames:
                    tab = f"{base_tab[:28]}_{suf}"; suf += 1
                ws_raw = wb.create_sheet(tab)
                if use_full:
                    _copy_sheet_with_style(src_ws, ws_raw)
                else:
                    _copy_sheet_values_fast(src_ws, ws_raw)
                sheet_names.append(tab)
            covered.update(need_here)
            if not use_full:
                simple_mode.update(need_here)
            del src_wb, src_bytes
        except Exception:
            failed.update(need_here)

    no_file = [m for m in target_months if m not in covered and m not in skipped_time and m not in failed and m not in skipped_big]
    problem = {}
    for m in no_file: problem[m] = '원본 파일이 저장돼 있지 않음 → 판매현황 탭에서 이 달 iCOUNT 파일을 다시 업로드해주세요'
    for m in sorted(skipped_big): problem[m] = '여러 달을 한 번에 받으면 원본 용량이 너무 커서 제외됨 → 월을 하나씩 선택해서 다운로드해주세요'
    for m in sorted(skipped_time): problem[m] = '원본이 너무 커서 시간 제한으로 복원하지 못함 → 월을 하나씩 선택해서 다운로드해주세요'
    for m in sorted(failed): problem[m] = '원본 파일을 열 수 없음 → 판매현황 탭에서 이 달 파일을 다시 업로드해주세요'

    if problem or simple_mode:
        from openpyxl.styles import Font as _Fn, PatternFill as _Pf, Alignment as _Al
        name = "기초데이터_안내" if sheet_names else "기초데이터"
        ws_n = wb.create_sheet(name); sheet_names.append(name)
        ws_n.column_dimensions['A'].width = 2.5
        r0 = 2
        if problem:
            ws_n.cell(row=r0, column=2, value="⚠ 아래 달은 기초데이터를 원본 그대로 넣지 못했어요 (원인 안내)").font = _Fn(name='맑은 고딕', bold=True, size=11)
            r0 += 2
            for ci, h in enumerate(['월', '원인 / 조치'], 2):
                c = ws_n.cell(row=r0, column=ci, value=h); c.font = _Fn(name='맑은 고딕', bold=True, size=9); c.fill = _Pf('solid', fgColor='F2F2F2')
            r0 += 1
            for m in sorted(problem):
                ws_n.cell(row=r0, column=2, value=f"{m[:4]}년 {int(m[5:7])}월").font = _Fn(name='맑은 고딕', size=9)
                ws_n.cell(row=r0, column=3, value=problem[m]).font = _Fn(name='맑은 고딕', size=9)
                r0 += 1
            r0 += 1
        if simple_mode:
            ws_n.cell(row=r0, column=2, value="ℹ 처리 시간 때문에 아래 달은 서식 없이 값 위주로 간이 복원했어요: " +
                      ', '.join(f"{int(m[5:7])}월" for m in sorted(simple_mode))).font = _Fn(name='맑은 고딕', size=9)
            r0 += 2
        prob_months = sorted(m for m in problem if m not in skipped_big)
        if prob_months:
            ws_n.cell(row=r0, column=2, value="▼ 원본이 없는 달의 데이터를 DB에서 요약해서 보여드려요").font = _Fn(name='맑은 고딕', bold=True, size=9)
            r0 += 1
            hdrs = ['일자','거래처명','실적용거래처명','거래처코드','품목명','수량','단가','공급가액','부가세','합계','채널']
            for ci, h in enumerate(hdrs, 2):
                c = ws_n.cell(row=r0, column=ci, value=h); c.font = _Fn(name='맑은 고딕', bold=True, size=9); c.fill = _Pf('solid', fgColor='F2F2F2')
            r0 += 1
            ph = ' OR '.join(['sale_date LIKE ?'] * len(prob_months))
            q = f"""SELECT sale_date,seller_name,real_seller,trade_code,item_name,quantity,unit_price,supply_price,vat,total,channel
                    FROM sales_data WHERE ({ph}) AND real_seller!=''"""
            params = [f"{m}%" for m in prob_months]
            if seller_filter:
                q += " AND real_seller=?"; params.append(seller_filter)
            q += " ORDER BY sale_date, real_seller LIMIT 30000"
            for r in conn.execute(q, params).fetchall():
                for ci, v in enumerate(r, 2):
                    c = ws_n.cell(row=r0, column=ci, value=v); c.font = _Fn(name='맑은 고딕', size=8)
                    if ci in (8, 9, 10, 11, 12):
                        c.number_format = '#,##0'
                r0 += 1
        for ci, w in zip(range(2, 13), [16, 60, 20, 14, 26, 8, 10, 11, 10, 11, 9]):
            ws_n.column_dimensions[get_column_letter(ci)].width = w
    info = {'covered': sorted(covered), 'problem': problem, 'simple': sorted(simple_mode)}
    return sheet_names, info


def _extract_rich_value_cell_images(xlsx_bytes):
    """엑셀 최신 기능인 '셀에 그림 삽입'(그림을 셀 안에 직접 넣는 방식 — 일반적인 '그림 삽입'과 달리
    openpyxl이 전혀 읽지 못함)으로 들어간 이미지를 시트별로 추출한다.
    이런 셀은 캐시된 값이 문자 그대로 "#VALUE!"라서, 일반적인 서식 복사로는 그림이 사라지고
    #VALUE! 텍스트만 남는다 — "브랜드별 매출 비율"/"월별 판매 추이" 등이 안 보이는 원인.
    xlsx 내부 구조: 셀의 vm 속성(1부터 시작, 워크북 전체에서 공유되는 번호) →
    xl/metadata.xml의 valueMetadata 목록(순서) → xl/richData/rdrichvalue.xml의 rv 목록(richValueRel 내 위치) →
    xl/richData/richValueRel.xml의 관계 id 목록(순서) → xl/richData/_rels/richValueRel.xml.rels → 실제 이미지 경로
    반환: {시트이름: [(셀주소, 이미지bytes, 병합범위 or None), ...]}"""
    import zipfile, re as _re_rv, os as _os_rv
    result = {}
    debug = result.setdefault('__debug__', [])
    try:
        z = zipfile.ZipFile(io.BytesIO(xlsx_bytes))
        names = set(z.namelist())
        if 'xl/metadata.xml' not in names or 'xl/richData/rdrichvalue.xml' not in names:
            debug.append('richData 파트 없음(이 파일은 셀삽입그림을 안 씀) — xl/metadata.xml 있음:'
                          f'{"xl/metadata.xml" in names}, xl/richData/rdrichvalue.xml 있음:{"xl/richData/rdrichvalue.xml" in names}')
            return result

        wb_xml = z.read('xl/workbook.xml').decode('utf-8', 'replace')
        sheet_rids = dict(_re_rv.findall(r'<sheet[^>]*name="([^"]*)"[^>]*r:id="([^"]*)"', wb_xml))

        rels_xml = z.read('xl/_rels/workbook.xml.rels').decode('utf-8', 'replace')
        rid_targets = dict(_re_rv.findall(r'<Relationship Id="([^"]*)"[^>]*Target="([^"]*)"', rels_xml))

        meta_xml = z.read('xl/metadata.xml').decode('utf-8', 'replace')
        bk_list = _re_rv.findall(r'<bk><rc t="1" v="(\d+)"/></bk>', meta_xml)

        rv_xml = z.read('xl/richData/rdrichvalue.xml').decode('utf-8', 'replace')
        rv_list = _re_rv.findall(r'<rv[^>]*><v>(\d+)</v>', rv_xml)

        rvrel_xml = z.read('xl/richData/richValueRel.xml').decode('utf-8', 'replace')
        rel_ids = _re_rv.findall(r'<rel r:id="([^"]*)"/>', rvrel_xml)

        rvrel_rels_xml = z.read('xl/richData/_rels/richValueRel.xml.rels').decode('utf-8', 'replace')
        img_targets = dict(_re_rv.findall(r'<Relationship Id="([^"]*)"[^>]*Target="([^"]*)"', rvrel_rels_xml))

        def _vm_to_image_bytes(vm):
            idx = vm - 1
            if idx < 0 or idx >= len(bk_list): return None
            rv_idx = int(bk_list[idx])
            if rv_idx < 0 or rv_idx >= len(rv_list): return None
            rel_pos = int(rv_list[rv_idx])
            if rel_pos < 0 or rel_pos >= len(rel_ids): return None
            rid = rel_ids[rel_pos]
            target = img_targets.get(rid)
            if not target: return None
            img_path = _os_rv.path.normpath(_os_rv.path.join('xl/richData', target)).replace('\\', '/')
            if img_path not in names: return None
            return z.read(img_path)

        for sheet_name, rid in sheet_rids.items():
            target = rid_targets.get(rid)
            if not target:
                debug.append(f'[{sheet_name}] workbook.xml.rels에 관계 없음(rid={rid})'); continue
            target = target.lstrip('/')
            if target.startswith('xl/'):
                sheet_path = target
            else:
                sheet_path = _os_rv.path.normpath(_os_rv.path.join('xl', target)).replace('\\', '/')
            if sheet_path not in names:
                debug.append(f'[{sheet_name}] 시트 파일 경로를 못 찾음: {sheet_path}'); continue
            sheet_xml = z.read(sheet_path).decode('utf-8', 'replace')
            merges = {}
            for ref in _re_rv.findall(r'<mergeCell ref="([^"]*)"/>', sheet_xml):
                merges[ref.split(':')[0]] = ref
            vm_cells_found = _re_rv.findall(r'<c r="([A-Z]+\d+)"[^>]*\bvm="(\d+)"', sheet_xml)
            cells = []
            for cell_ref, vm_s in vm_cells_found:
                vm = int(vm_s)
                img_bytes = _vm_to_image_bytes(vm)
                if img_bytes:
                    cells.append((cell_ref, img_bytes, merges.get(cell_ref)))
                else:
                    debug.append(f'[{sheet_name}] {cell_ref} vm={vm} → 이미지 경로 해석 실패 '
                                  f'(bk={len(bk_list)}개, rv={len(rv_list)}개, rel={len(rel_ids)}개, img_targets={len(img_targets)}개)')
            if vm_cells_found and not cells:
                debug.append(f'[{sheet_name}] vm 셀 {len(vm_cells_found)}개 찾았지만 이미지 0개 복원됨')
            if cells:
                result[sheet_name] = cells
    except Exception as _e:
        import traceback
        debug.append(f'예외: {type(_e).__name__}: {_e} | {traceback.format_exc()[-500:]}')
    return result


def _inject_rich_value_images(dst_ws, rv_cells, debug=None):
    """_extract_rich_value_cell_images가 찾아낸 '셀에 삽입된 그림'을 일반 플로팅 이미지로
    해당 셀(병합범위가 있으면 그 범위 전체를 채우도록) 자리에 넣고, 밑에 깔려있던
    "#VALUE!" 캐시 텍스트는 지운다."""
    if not rv_cells:
        return
    from openpyxl.drawing.image import Image as _XLImage
    from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
    from openpyxl.utils.cell import range_boundaries, coordinate_from_string, column_index_from_string
    for cell_ref, img_bytes, merge_range in rv_cells:
        placed = False
        # 1차: 병합범위 전체를 채우는 TwoCellAnchor (openpyxl 버전에 따라 생성자/속성이 다를 수 있어
        # 여러 방식을 순서대로 시도한다 — 하나가 실패해도 그림 자체는 포기하지 않는다)
        try:
            img = _XLImage(io.BytesIO(img_bytes))
            if merge_range:
                min_col, min_row, max_col, max_row = range_boundaries(merge_range)
            else:
                col_letter, row_idx = coordinate_from_string(cell_ref)
                min_col = column_index_from_string(col_letter); min_row = row_idx
                max_col, max_row = min_col + 1, min_row + 1
            try:
                anchor = TwoCellAnchor(editAs='oneCell')
            except Exception:
                anchor = TwoCellAnchor()
            anchor._from = AnchorMarker(col=min_col - 1, row=min_row - 1, colOff=0, rowOff=0)
            anchor.to = AnchorMarker(col=max_col, row=max_row, colOff=0, rowOff=0)
            img.anchor = anchor
            dst_ws.add_image(img)
            placed = True
        except Exception as _e:
            if debug is not None:
                debug.append(f'{cell_ref} 그림 삽입(1차:TwoCellAnchor) 실패: {type(_e).__name__}: {_e}')
        # 2차 폴백: 셀 주소 하나로 단순 앵커 (병합범위에 꽉 차지는 않지만 최소한 그림은 보이게)
        if not placed:
            try:
                img2 = _XLImage(io.BytesIO(img_bytes))
                img2.anchor = cell_ref
                dst_ws.add_image(img2)
                placed = True
            except Exception as _e2:
                if debug is not None:
                    debug.append(f'{cell_ref} 그림 삽입(2차:단순앵커) 실패: {type(_e2).__name__}: {_e2}')
        if placed:
            # 그림 밑에 깔려 있던 #VALUE! 캐시 텍스트 제거
            # (ws.cell(..., value=None)은 openpyxl에서 "값 변경 안 함"으로 처리되는 무동작이므로
            #  반드시 셀 객체를 얻은 뒤 .value를 직접 대입해야 실제로 지워진다)
            try:
                col_letter, row_idx = coordinate_from_string(cell_ref)
                target_cell = dst_ws.cell(row=row_idx, column=column_index_from_string(col_letter))
                target_cell.value = None
            except Exception:
                pass
        else:
            if debug is not None:
                debug.append(f'{cell_ref} 그림 삽입 완전 실패 — #VALUE! 그대로 남음')


def _extract_single_sheet_xlsx_b64(src_ws, raw_bytes=None, debug_errors=None):
    """특정 시트 하나를 서식 그대로 유지한 채 독립된 xlsx 파일(base64)로 추출.
    raw_bytes(원본 업로드 파일 전체)가 주어지면, '셀에 삽입된 그림'(openpyxl이 못 읽는 최신 기능)도
    함께 찾아서 일반 그림으로 바꿔 넣는다. debug_errors 리스트가 주어지면 실패 원인을 적어넣는다."""
    import base64
    new_wb = openpyxl.Workbook()
    new_ws = new_wb.active
    new_ws.title = (src_ws.title or 'Sheet1')[:31]
    _copy_sheet_with_style(src_ws, new_ws)
    if raw_bytes:
        try:
            rv_map = _extract_rich_value_cell_images(raw_bytes)
            dbg = rv_map.pop('__debug__', [])
            if debug_errors is not None and dbg:
                debug_errors.extend(f'[{src_ws.title}] {d}' for d in dbg)
            _inject_rich_value_images(new_ws, rv_map.get(src_ws.title, []), debug=debug_errors)
        except Exception as _e:
            if debug_errors is not None:
                import traceback
                debug_errors.append(f'[{src_ws.title}] 셀그림 복원 예외: {type(_e).__name__}: {_e} | {traceback.format_exc()[-300:]}')
    buf = io.BytesIO()
    new_wb.save(buf)
    return base64.b64encode(buf.getvalue()).decode('ascii')


def _normalize_visit_date_str(raw_str):
    """"2026. 8. 2", "2026.8.2", "2026/08/02", "2026-8-2" 등 제각각인 날짜 표기를
    "YYYY-MM-DD"(0 채움)로 정규화한다. 이게 안 맞으면 store_visit_log.visit_date의 문자열
    정렬이 실제 날짜 순서와 어긋나서(예: "2026. 8. 2"가 '.'>'-'라 11월 기록보다 뒤로 밀림)
    방문이력이 뒤죽박죽으로 보이는 버그가 생긴다. 못 알아보는 형식이면 원문을 10자로 잘라 반환한다
    (완전히 못 알아보는 값이라도 최소한 예전 동작과 같게 유지)."""
    raw_str = (raw_str or '').strip()
    if not raw_str:
        return raw_str
    m = _re_visit.match(r'^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?', raw_str)
    if m:
        yr, mo, dy = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return f"{yr:04d}-{mo:02d}-{dy:02d}"
        except Exception:
            pass
    return raw_str[:10]


def _parse_visit_report_sheet(ws, source_filename=''):
    """오프라인 매장 방문 보고서 시트를 파싱 — 두 가지 포맷(개별 파일형 / 집계파일 내 시트형) 모두 지원"""
    def cell(r, c):
        try: return ws.cell(r, c).value
        except: return None

    def find_label_row(label_keywords, max_row=20):
        """1열 또는 2열에서 라벨을 찾아 그 행 번호 반환"""
        for ri in range(1, min(max_row, ws.max_row+1)):
            for ci in [2, 1]:
                v = cell(ri, ci)
                if v and any(kw in str(v) for kw in label_keywords):
                    return ri
        return None

    def find_value_near(label_row, label_keywords):
        """해당 라벨이 있는 행에서, 라벨 뒤쪽 열들 중 첫 non-null 값을 찾음"""
        if not label_row: return ''
        for ci in range(1, min(ws.max_column+1, 20)):
            v = cell(label_row, ci)
            if v and any(kw in str(v) for kw in label_keywords):
                for cj in range(ci+1, min(ws.max_column+1, 20)):
                    v2 = cell(label_row, cj)
                    if v2 is not None and str(v2).strip():
                        return v2
        return ''

    # 작성일 / 방문일 (datetime 객체 또는 "5월 7일" 형태 텍스트 모두 지원)
    date_row = find_label_row(['작성일', '방문일'])
    visit_date_raw = find_value_near(date_row, ['방문일']) or find_value_near(date_row, ['작성일'])
    if hasattr(visit_date_raw, 'strftime'):
        visit_date = visit_date_raw.strftime('%Y-%m-%d')
    else:
        raw_str = str(visit_date_raw or '').strip()
        m = _re_visit.search(r'(\d{1,2})\s*월\s*(\d{1,2})\s*일', raw_str)
        if m:
            mo, dy = int(m.group(1)), int(m.group(2))
            # 연도 추정: 파일명에 연도가 있으면 사용, 없으면 현재 연도
            yr_m = _re_visit.search(r'(20\d{2})', source_filename)
            yr = int(yr_m.group(1)) if yr_m else datetime.now().year
            visit_date = f"{yr}-{mo:02d}-{dy:02d}"
        else:
            visit_date = _normalize_visit_date_str(raw_str)

    # 매장명
    store_row = find_label_row(['매장명'])
    store_raw = str(find_value_near(store_row, ['매장명']) or '').strip()
    # "베이비하우스 청라점 (35위/100위) (※ 레카로 인센티브 매장)" 형태에서 순위/부가정보 분리
    store_rank_match = _re_visit.search(r'\((\d+위\s*/\s*\d+위)\)', store_raw)
    store_rank = store_rank_match.group(1) if store_rank_match else ''
    store_name = _re_visit.sub(r'\s*\([^)]*\)', '', store_raw).strip()

    # 담당자 / 작성자
    manager_row = find_label_row(['담당자'])
    manager = str(find_value_near(manager_row, ['담당자']) or '').strip()
    author_row = find_label_row(['작성자'])
    author = str(find_value_near(author_row, ['작성자']) or '').strip()

    # 지역 — 원본 텍스트("경기도" 등)보다 매장명 기반 표준 지역 분류를 우선 사용 (경기북부/남부 등 일관성)
    region = detect_region_from_name(store_name) or ''
    if not region:
        region_row = find_label_row(['지역'])
        region = str(find_value_near(region_row, ['지역']) or '').strip()

    # 브랜드 추정 (매장명 기반)
    brand = ''
    for b in ['베이비하우스', '링크맘', '베이비파크', '베네피아', '베이비세븐', '베이비스토리', '베이비스토어']:
        if b in store_name:
            brand = b; break

    # 직원현황 / 매장규모
    staff_row = find_label_row(['직원수', '직원현황'])
    staff_info = str(find_value_near(staff_row, ['직원수', '직원현황']) or '').strip()
    size_row = find_label_row(['매장규모', '매장현황'])
    store_size = str(find_value_near(size_row, ['매장규모', '매장현황']) or '').strip()

    # 주요 내용 (유모차/카시트/식탁의자/용품/웨건/기타 카테고리별 텍스트)
    content = {}
    content_start = None
    for ri in range(1, min(ws.max_row+1, 100)):
        v = cell(ri, 2)
        if v and ('주요 내용' in str(v) or '주요내용' in str(v)):
            content_start = ri; break
    if content_start:
        cur_cat = None
        stop_labels = ['진열 현황', '마케팅 요청', '영업지원 요청', '요청사항', '타사 프로모션', '후속조치']
        for ri in range(content_start+1, min(content_start+60, ws.max_row+1)):
            label = cell(ri, 2)
            if label and any(sl in str(label) for sl in stop_labels):
                break
            v_cat = cell(ri, 3)
            if v_cat and str(v_cat).strip() in ['유모차','카시트','식탁의자','용품','웨건','기타']:
                cur_cat = str(v_cat).strip()
                txt = cell(ri, 4)
                if txt and str(txt).strip():
                    content.setdefault(cur_cat, []).append(str(txt).strip())
            elif cur_cat:
                # 다음 카테고리 열(3번)이 비어있고, 텍스트가 4번 열에 이어지는 경우
                txt = cell(ri, 4) or cell(ri, 3)
                if txt and str(txt).strip():
                    content.setdefault(cur_cat, []).append(str(txt).strip())

    # 요청사항 (마케팅/영업지원) — 헤더 라벨 행은 제외하고 실제 요청 내용만 수집
    requests_list = []
    HEADER_JUNK = {'요청 내용', '요청자', '목적/배경', '우선순위', '담당부서', '희망 완료일',
                   '진행상태', '요청 여부', '없음', ''}
    for ri in range(1, ws.max_row+1):
        v = cell(ri, 2)
        if v and ('마케팅 요청' in str(v) or '영업지원 요청' in str(v) or
                  (str(v).strip().startswith(('3.','4.')) and '요청사항' in str(v))):
            for rj in range(ri+1, min(ri+15, ws.max_row+1)):
                nxt_label = cell(rj, 2)
                if nxt_label and any(sl in str(nxt_label) for sl in ['타사 프로모션', '후속조치', '영업지원 요청']):
                    break
                content_v = cell(rj, 4) or cell(rj, 3)
                if content_v and str(content_v).strip() and str(content_v).strip() not in HEADER_JUNK:
                    requests_list.append(str(content_v).strip())

    # 타사 프로모션
    promo_start = None
    for ri in range(1, ws.max_row+1):
        v = cell(ri, 2)
        if v and '타사 프로모션' in str(v):
            promo_start = ri; break
    promo_text = ''
    if promo_start:
        parts = []
        for ri in range(promo_start+1, min(promo_start+8, ws.max_row+1)):
            label = cell(ri, 2)
            if label and '후속조치' in str(label):
                break
            for ci in range(2, 6):
                v = cell(ri, ci)
                if v and str(v).strip() not in ('내용',):
                    parts.append(str(v).strip())
        promo_text = '\n'.join(parts)

    # 후속조치 및 메모 — 라벨 행 자체는 제외하고 그 다음 내용만
    followup_start = None
    for ri in range(1, ws.max_row+1):
        v = cell(ri, 2)
        if v and '후속조치' in str(v):
            followup_start = ri; break
    followup_text = ''
    if followup_start:
        parts = []
        for ri in range(followup_start+1, min(followup_start+30, ws.max_row+1)):
            for ci in range(2, 12):
                v = cell(ri, ci)
                if v and str(v).strip() and '후속조치 계획' not in str(v) and '기타 메모' not in str(v):
                    parts.append(str(v).strip())
        followup_text = '\n'.join(parts)

    if not visit_date or not store_name:
        return None

    # 원본 그대로 재현하기 위한 전체 그리드 + 병합셀 캡처 (엑셀 다운로드 시 원본 형태 복원용)
    raw_grid = []
    max_r = min(ws.max_row, 200)
    max_c = min(ws.max_column, 20)
    for ri in range(1, max_r+1):
        row_vals = []
        for ci in range(1, max_c+1):
            v = cell(ri, ci)
            if hasattr(v, 'strftime'):
                v = v.strftime('%Y-%m-%d')
            row_vals.append(v)
        raw_grid.append(row_vals)
    merged_ranges = [str(mr) for mr in ws.merged_cells.ranges]

    return {
        'visit_date': visit_date, 'store_name': store_name, 'brand': brand,
        'region': region or '', 'manager': manager, 'author': author,
        'store_rank': store_rank, 'staff_info': staff_info, 'store_size': store_size,
        'content': content, 'requests': requests_list,
        'followup_text': (promo_text + '\n' + followup_text).strip(),
        # 수정5: 새 방문이력 양식은 "타사 동향"과 "조치사항/후속"을 별도 칼럼으로 나누므로,
        # 합쳐진 followup_text 대신 두 원본을 따로도 반환해서 store_visit_log 이관 시 분리해 넣을 수 있게 한다.
        'competitor_text': promo_text.strip(),
        'action_text': followup_text.strip(),
        'source_filename': source_filename,
        'raw_grid': raw_grid, 'merged_cells': merged_ranges,
        'sheet_title': ws.title,
    }


# ── 수정사항4: 새 3탭 양식('매장명_정보'/'매장명_기본정보' + '매장명_매출정보' + '매장명_이력')
#    업로드 → 매장현황(store_profile) + 방문이력(store_visit_log) 자동 누적 ──
_NEW_FMT_INFO_SUFFIXES = ('_정보', '_기본정보')
_NEW_FMT_HIST_SUFFIX = '_이력'


def _detect_new_format_groups(wb):
    """워크북 안에서 '매장명_정보'(또는 '_기본정보') + '매장명_이력' 시트 쌍을 매장별로 찾는다.
    반환: {매장 베이스명: {'info': ws, 'hist': ws}}
    수정: 시트 이름 끝 공백, 두 시트의 매장명 표기 차이('링크맘 원주' / '링크맘 원주점' / 공백·괄호 차이)가 있어도
    같은 매장으로 짝지어, 이름이 조금 달라 통째로 반영이 안 되던 문제를 막는다."""
    hist_sheets = {}
    info_sheets = {}
    for name in wb.sheetnames:
        nm = name.strip()
        if nm.endswith(_NEW_FMT_HIST_SUFFIX):
            hist_sheets[nm[:-len(_NEW_FMT_HIST_SUFFIX)].strip()] = wb[name]
        else:
            for suf in _NEW_FMT_INFO_SUFFIXES:
                if nm.endswith(suf):
                    info_sheets[nm[:-len(suf)].strip()] = wb[name]
                    break
    groups = {}
    used_hist = set()
    for base, info_ws in info_sheets.items():
        if base in hist_sheets:
            groups[base] = {'info': info_ws, 'hist': hist_sheets[base]}
            used_hist.add(base)
    # 표기가 다른 짝: 정규화한 키가 같으면 같은 매장으로 본다
    rest_hist = {_store_match_key(h): h for h in hist_sheets if h not in used_hist}
    for base, info_ws in info_sheets.items():
        if base in groups:
            continue
        h = rest_hist.get(_store_match_key(base))
        if h is not None:
            groups[base] = {'info': info_ws, 'hist': hist_sheets[h]}
            used_hist.add(h); rest_hist.pop(_store_match_key(base), None)
    return groups


def _parse_v2_info_sheet(ws):
    """개정 양식('직원 현황' 라벨, B~O열) '_정보' 탭 파싱 — 매장명/지역/담당자/작성자 + 직원 현황 +
    매장 현황 + 지역상품권. 최근 방문 요약 등 수식 칸은 이력 탭에서 계산되는 값이라 읽지 않는다."""
    def cell(r, c):
        try: return ws.cell(r, c).value
        except Exception: return None

    def norm(v): return str(v or '').replace(' ', '').strip()

    def right_of(row, label, cols):
        for c in cols:
            if norm(cell(row, c)) == label:
                for c2 in range(c + 1, 9 if c < 9 else 16):
                    v = cell(row, c2)
                    if v is not None and str(v).strip() != '':
                        return str(v).strip()
        return ''

    top = min(ws.max_row, 60)
    rows_by_label = {}
    for r in range(1, top + 1):
        for c in (2, 9):
            lab = norm(cell(r, c))
            if lab:
                rows_by_label.setdefault((lab, c), r)
    store_row = rows_by_label.get(('매장명', 2))
    store_name = right_of(store_row, '매장명', (2,)) if store_row else ''
    store_name = _re_visit.sub(r'\s*\([^)]*\)', '', store_name).strip()
    region = right_of(store_row, '지역', (9,)) if store_row else ''
    region = detect_region_from_name(store_name) or ('' if region in ('—', '-') else region)
    mrow = rows_by_label.get(('담당자', 2))
    manager = right_of(mrow, '담당자', (2,)) if mrow else ''
    author = right_of(mrow, '작성자', (9,)) if mrow else ''

    hdr_row = rows_by_label.get(('직원현황', 2))
    staff_rows = []
    status_row = voucher_row = brand_row = None
    for r in range(1, ws.max_row + 1):
        lab = norm(cell(r, 2))
        if hdr_row and r > hdr_row and lab == '매장현황' and not status_row:
            status_row = r
        elif lab == '지역상품권' and not voucher_row:
            voucher_row = r
        elif lab.startswith('3.') and voucher_row:
            brand_row = r
            break
    if hdr_row:
        end = status_row or (hdr_row + 1)
        group = None
        for r in range(hdr_row + 1, end):
            title = cell(r, 4); count = cell(r, 6); name = cell(r, 7); note = cell(r, 9)
            title_s = str(title).strip() if title is not None and str(title).strip() else ''
            if title_s:
                group = {'title': title_s, 'count': str(count or '').strip(), 'entries': []}
                staff_rows.append(group)
            if group is None:
                continue
            if (name is not None and str(name).strip()) or (note is not None and str(note).strip()):
                group['entries'].append({'name': str(name or '').strip(), 'note': str(note or '').strip()})
    store_status_lines = []
    if status_row:
        stop = voucher_row or ws.max_row + 1
        for r in range(status_row, stop):
            v = cell(r, 4)
            if v is not None and str(v).strip():
                store_status_lines.append(str(v).strip())
    voucher_rows = []
    if voucher_row:
        stop = brand_row or ws.max_row + 1
        for r in range(voucher_row, stop):
            d, f = cell(r, 4), cell(r, 6)
            if (d is not None and str(d).strip()) or (f is not None and str(f).strip()):
                voucher_rows.append({'label': str(d or '').strip(), 'detail': str(f or '').strip()})
    return {'store_name': store_name, 'store_rank': '', 'manager': manager, 'author': author,
            'region': region, 'staff_rows': staff_rows, 'store_status_lines': store_status_lines,
            'voucher_rows': voucher_rows}


def _parse_new_format_info_sheet(ws):
    """새 양식 '_정보'/'_기본정보' 탭 — 기본정보 + 매장현황(직원현황/매장현황/지역상품권) 파싱."""
    def cell(r, c):
        try: return ws.cell(r, c).value
        except Exception: return None

    # 개정 양식(라벨이 '직원 현황')이면 전용 파서로
    for _r in range(1, min(60, ws.max_row + 1)):
        if str(cell(_r, 2) or '').replace(' ', '') == '직원현황' and str(cell(_r, 2)).strip() == '직원 현황':
            return _parse_v2_info_sheet(ws)

    def find_row(label, max_row=50):
        for r in range(1, min(max_row, ws.max_row + 1)):
            for c in (2, 9):
                v = cell(r, c)
                if v and label in str(v):
                    return r
        return None

    def val_after(row, label):
        if not row: return ''
        for c in range(1, 18):
            v = cell(row, c)
            if v and label in str(v):
                for c2 in range(c + 1, 18):
                    v2 = cell(row, c2)
                    if v2 is not None and str(v2).strip() != '':
                        return v2
        return ''

    store_row = find_row('매장명')
    store_raw = str(val_after(store_row, '매장명') or '').strip()
    rank_m = _re_visit.search(r'\((\d+위\s*/\s*\d+위)\)', store_raw)
    store_rank = rank_m.group(1) if rank_m else ''
    store_name = _re_visit.sub(r'\s*\([^)]*\)', '', store_raw).strip()

    manager_row = find_row('담당자')
    manager = str(val_after(manager_row, '담당자') or '').strip()
    author = str(val_after(manager_row, '작성자') or '').strip()

    region = detect_region_from_name(store_name) or str(val_after(store_row, '지역') or '').strip()

    # 직원현황 표 — '직원현황' 라벨 다음 행부터, D=직함/E=인원/F=이름/G=특이사항(이후 2칸씩 반복)
    staff_hdr_row = find_row('직원현황')
    staff_rows = []
    # 수정사항: 엑셀로 내려받은 파일은 이름/특이사항 칸이 병합되어 있어(예: 이름 F:K, 특이사항 L:Q)
    # 특이사항이 바로 옆 칸이 아닐 수 있다 — 헤더 행의 '이름'/'특이사항' 위치를 읽어 그대로 짝지어서,
    # 내려받은 엑셀에 적어 올린 특이사항이 유실되지 않고 저장되게 한다. 못 찾으면 예전처럼 F/G부터 2칸씩.
    staff_pairs = []
    if staff_hdr_row:
        pending_name = None
        for hc in range(6, 18):
            hv = str(cell(staff_hdr_row, hc) or '').strip()
            if hv == '이름':
                pending_name = hc
            elif hv == '특이사항' and pending_name is not None:
                staff_pairs.append((pending_name, hc)); pending_name = None
    if not staff_pairs:
        staff_pairs = [(c_, c_ + 1) for c_ in range(6, 18, 2)]
    if staff_hdr_row:
        r = staff_hdr_row + 1
        while r <= ws.max_row:
            # B열(섹션 라벨)에 '매장현황'/'지역상품권'/'자사입점브랜드'가 나오면 직원현황 표 종료
            label_b = cell(r, 2)
            if label_b and any(kw in str(label_b) for kw in ('매장현황', '지역상품권', '자사입점브랜드')):
                break
            title = cell(r, 4)
            if title is None or str(title).strip() == '':
                break
            title_s = str(title).strip()
            count = cell(r, 5)
            entries = []
            for name_c, note_c in staff_pairs:
                name_v = cell(r, name_c); note_v = cell(r, note_c)
                if (name_v is None or str(name_v).strip() == '') and (note_v is None or str(note_v).strip() == ''):
                    continue
                entries.append({'name': str(name_v or '').strip(), 'note': str(note_v or '').strip()})
            staff_rows.append({'title': title_s, 'count': str(count or '').strip(), 'entries': entries})
            r += 1

    # 매장현황 — 'B열=매장현황' 라벨 행부터, D열 텍스트를 '지역상품권'/'자사입점브랜드' 전까지 한 줄씩
    store_status_lines = []
    section_row = None
    for r in range(1, ws.max_row + 1):
        v = cell(r, 2)
        if v and '매장현황' in str(v):
            section_row = r; break
    voucher_rows = []
    if section_row:
        r = section_row
        while r <= ws.max_row:
            label = cell(r, 2)
            if label and ('지역상품권' in str(label) or '자사입점브랜드' in str(label)):
                break
            txt = cell(r, 4)
            if txt is not None and str(txt).strip() != '':
                store_status_lines.append(str(txt).strip())
            r += 1
        if r <= ws.max_row and cell(r, 2) and '지역상품권' in str(cell(r, 2)):
            while r <= ws.max_row:
                label = cell(r, 2)
                if label and '자사입점브랜드' in str(label):
                    break
                d, e = cell(r, 4), cell(r, 5)
                if (d is not None and str(d).strip() != '') or (e is not None and str(e).strip() != ''):
                    voucher_rows.append({'label': str(d or '').strip(), 'detail': str(e or '').strip()})
                r += 1

    return {
        'store_name': store_name, 'store_rank': store_rank, 'manager': manager, 'author': author,
        'region': region, 'staff_rows': staff_rows, 'store_status_lines': store_status_lines,
        'voucher_rows': voucher_rows,
    }


def _parse_v2_hist_sheet(ws, hdr_row):
    """개정 양식 '_이력' 탭 — 방문 1건이 카테고리 수만큼의 행으로 나뉘어 있다.
    B 방문일 C 방문목적 D 면담자 E 매장 동향 F 카테고리 G 자사 H 타사 I 조치사항 J 완료(예정)일
    K 진행상태 L 구분 M 금액 N 내용. 방문일이 있는 행에서 새 방문이 시작되고, 방문일이 빈 아래 행들은
    같은 방문의 다른 카테고리다(병합된 칸은 첫 행에만 값이 있다)."""
    def cell(r, c):
        try: return ws.cell(r, c).value
        except Exception: return None

    def date_str(v):
        if v is None or str(v).strip() == '': return ''
        if hasattr(v, 'strftime'): return v.strftime('%Y-%m-%d')
        return _normalize_visit_date_str(str(v).strip())

    def txt(v):
        return str(v).strip() if v is not None else ''

    visits, cur = [], None
    for r in range(hdr_row + 1, ws.max_row + 1):
        vals = [cell(r, c) for c in range(2, 15)]
        if all(v is None or str(v).strip() == '' for v in vals):
            if cur is not None and r > hdr_row + 1:
                # 완전히 빈 행은 표의 끝(서식만 남은 입력칸)
                break
            continue
        vdate = date_str(cell(r, 2))
        if vdate:
            try:
                amt = int(float(cell(r, 13))) if cell(r, 13) not in (None, '') else 0
            except Exception:
                amt = 0
            cur = {'visit_date': vdate, 'purpose': txt(cell(r, 3)), 'contact_person': txt(cell(r, 4)),
                   'store_trend': txt(cell(r, 5)), 'action_item': txt(cell(r, 9)),
                   'due_date': date_str(cell(r, 10)), 'status': txt(cell(r, 11)),
                   'expense_type': txt(cell(r, 12)), 'expense_amount': amt, 'expense_note': txt(cell(r, 14)),
                   '_our': [], '_comp': []}
            visits.append(cur)
        if cur is None:
            continue
        cat, our, comp = txt(cell(r, 6)), txt(cell(r, 7)), txt(cell(r, 8))
        # 병합 칸에 이어 적은 경우(방문일이 비어도 매장 동향/조치사항이 있으면 이어 붙임)
        if not vdate:
            for key, col in (('store_trend', 5), ('action_item', 9), ('expense_note', 14)):
                extra = txt(cell(r, col))
                if extra:
                    cur[key] = (cur[key] + '\n' + extra) if cur[key] else extra
        if our:
            cur['_our'].append(f"[{cat}]\n{our}" if cat else our)
        if comp:
            cur['_comp'].append(f"[{cat}]\n{comp}" if cat else comp)
    out = []
    for v in visits:
        v['our_content'] = '\n\n'.join(v.pop('_our'))
        v['competitor_trend'] = '\n\n'.join(v.pop('_comp'))
        out.append(v)
    return out


def _parse_new_format_hist_sheet(ws):
    """새 양식 '_이력' 탭 — 방문일/방문목적/면담자/자사주요내용/타사동향/조치사항/완료예정일/
    진행상태/활동비구분/활동비금액/활동비내용(B~L열)을 헤더행('방문일' 포함) 다음부터 읽는다."""
    def cell(r, c):
        try: return ws.cell(r, c).value
        except Exception: return None

    # 개정 양식(매장 동향 · 카테고리 열)이면 전용 파서로
    for _r in range(1, min(20, ws.max_row + 1)):
        if str(cell(_r, 2) or '').strip() == '방문일' and str(cell(_r, 6) or '').strip() == '카테고리':
            return _parse_v2_hist_sheet(ws, _r)

    def date_str(v):
        if v is None: return ''
        if hasattr(v, 'strftime'): return v.strftime('%Y-%m-%d')
        s = str(v).strip()
        return _normalize_visit_date_str(s) if s else ''

    hdr_row = None
    for r in range(1, min(20, ws.max_row + 1)):
        v = cell(r, 2)
        if v and '방문일' in str(v):
            hdr_row = r; break

    rows = []
    if hdr_row:
        r = hdr_row + 1
        last = None
        while r <= ws.max_row:
            vdate = date_str(cell(r, 2))
            content_cols = (3, 4, 5, 6, 7, 8, 9, 10, 11, 12)
            has_any_content = any(str(cell(r, ci) or '').strip() for ci in content_cols)
            if not vdate:
                # 수정(이력 업로드 데이터 유실 버그): 내용이 길어서 같은 방문을 두 물리적 행으로
                # 나눠 적은 경우(예: 윗줄엔 '자사 주요내용'만, 바로 아랫줄엔 방문일 없이 '타사 동향'만
                # 채워진 경우) 예전에는 방문일이 빈 줄을 보자마자 표가 끝난 걸로 보고 그 자리에서
                # 읽기를 완전히 멈춰버렸다 — 그 아래 있는 더 최근 방문 기록까지 통째로 날아가는
                # 심각한 유실이었다. 이제는 방문일만 비어있고 다른 칸에 내용이 있으면 "바로 위
                # 방문이 이어지는 줄"로 보고 그 내용을 이어 붙이고, 모든 칸이 완전히 빈 줄을
                # 만났을 때만("표가 진짜로 끝남") 읽기를 멈춘다.
                if not has_any_content:
                    break
                if last is None:
                    r += 1
                    continue

                def _append(key, ci):
                    extra = str(cell(r, ci) or '').strip()
                    if extra:
                        last[key] = (last[key] + '\n' + extra) if last[key] else extra
                _append('purpose', 3)
                _append('contact_person', 4)
                _append('our_content', 5)
                _append('competitor_trend', 6)
                _append('action_item', 7)
                dd = date_str(cell(r, 8))
                if dd:
                    last['due_date'] = dd
                st = str(cell(r, 9) or '').strip()
                if st:
                    last['status'] = st
                et = str(cell(r, 10) or '').strip()
                if et:
                    last['expense_type'] = (last['expense_type'] + '/' + et) if last['expense_type'] else et
                amt_raw = cell(r, 11)
                try:
                    amt = int(float(amt_raw)) if amt_raw not in (None, '') else 0
                except Exception:
                    amt = 0
                if amt:
                    last['expense_amount'] = (last.get('expense_amount') or 0) + amt
                _append('expense_note', 12)
                r += 1
                continue

            amt_raw = cell(r, 11)
            try:
                expense_amount = int(float(amt_raw)) if amt_raw not in (None, '') else 0
            except Exception:
                expense_amount = 0
            last = {
                'visit_date': vdate,
                'purpose': str(cell(r, 3) or '').strip(),
                'contact_person': str(cell(r, 4) or '').strip(),
                'our_content': str(cell(r, 5) or '').strip(),
                'competitor_trend': str(cell(r, 6) or '').strip(),
                'action_item': str(cell(r, 7) or '').strip(),
                'due_date': date_str(cell(r, 8)),
                'status': str(cell(r, 9) or '').strip(),
                'expense_type': str(cell(r, 10) or '').strip(),
                'expense_amount': expense_amount,
                'expense_note': str(cell(r, 12) or '').strip(),
            }
            rows.append(last)
            r += 1
    return rows


def _format_our_content(content, requests_list):
    """store_visit_report의 content(카테고리별 텍스트)+requests를 새 방문이력 양식의
    "자사 주요내용 (매장 의견·요청)" 한 칸짜리 텍스트로 합친다."""
    parts = []
    for cat, items in (content or {}).items():
        if not items: continue
        parts.append(f"[{cat}]\n" + "\n".join(str(i) for i in items))
    if requests_list:
        parts.append("[요청사항]\n" + "\n".join(str(i) for i in requests_list))
    return "\n\n".join(parts).strip()


def _parse_our_content_categories(text):
    """"[카테고리]\\n내용..." 형태로 저장된 자사/타사 주요내용 텍스트를
    {카테고리: [블록텍스트, ...]} 형태로 되돌려 화면(날짜별 보기·매장카드)에서 쓸 수 있게 한다.
    카테고리 헤더가 전혀 없는 옛날/단순 메모는 '방문내용' 한 칸으로 감싼다."""
    text = (text or '').strip()
    if not text:
        return {}
    parts = _re_visit.split(r'(?m)^\[([^\[\]]+)\]\s*$', text)
    if len(parts) == 1:
        return {'방문내용': [text]}
    result = {}
    preamble = parts[0].strip()
    if preamble:
        result['방문내용'] = [preamble]
    for i in range(1, len(parts), 2):
        header = parts[i].strip()
        body = parts[i + 1].strip() if i + 1 < len(parts) else ''
        if body:
            result.setdefault(header, []).append(body)
    return result


def _split_content_blocks(text):
    """"[카테고리]\\n내용..." 형태 텍스트를 등장 순서 그대로 블록(문자열) 리스트로 쪼갠다 —
    방문이력 엑셀에서 같은 방문일 안에 [유모차]/[카시트]처럼 카테고리가 여러 개 섞여 있을 때,
    한 칸에 몰아넣지 않고 카테고리별로 행을 나눠 보여주기 위해 쓴다(_parse_our_content_categories와
    달리 같은 헤더가 여러 번 나와도 등장 순서를 그대로 보존하고, 각 블록에 '[헤더]' 줄을 그대로
    남겨서 어떤 카테고리인지 각 칸만 보고도 알 수 있게 한다). 대괄호 헤더가 전혀 없으면 전체
    텍스트를 통짜 블록 하나로 돌려준다."""
    text = (text or '').strip()
    if not text:
        return []
    parts = _re_visit.split(r'(?m)^\[([^\[\]]+)\]\s*$', text)
    if len(parts) == 1:
        return [text]
    blocks = []
    preamble = parts[0].strip()
    if preamble:
        blocks.append(preamble)
    for i in range(1, len(parts), 2):
        header = parts[i].strip()
        body = parts[i + 1].strip() if i + 1 < len(parts) else ''
        blocks.append(f"[{header}]\n{body}" if body else f"[{header}]")
    return blocks


# 수정사항: 브랜드/제품명으로 카테고리를 자동 판별 — 명시적으로 [아기침대]/[식탁의자] 같은
# 카테고리 제목을 적지 않아도, 실제로 언급된 브랜드·제품을 보고 카테고리를 자동으로 붙인다.
# (스누즈2=아기침대, 비바체플립=식탁의자처럼 제품명이 곧 카테고리를 특정하는 경우까지 포함)
_CATEGORY_BRAND_MAP = {
    # ※ 먼저 나온 키워드가 우선 — 구체적인 것(태그 버디)을 일반적인 것(태그)보다 앞에 둔다.
    # 자사
    '버디': '카시트',                       # ABC디자인 태그 버디 = 카시트
    '태그': '유모차', '루프트': '유모차', '슈타트듀오': '유모차', '슈타트': '유모차',  # ABC디자인
    '줄즈': '유모차', 'joolz': '유모차',
    '원더폴드': '웨건', 'wonderfold': '웨건',
    '레카로': '카시트', 'recaro': '카시트',
    '타프토이즈': '용품', 'taftoys': '용품',
    '비바체플립': '식탁의자', '비바체': '식탁의자', '카오스': '식탁의자', 'chaos': '식탁의자',
    '스누즈2': '아기침대', '스누즈': '아기침대',
    # 타사
    '싸이백스': '카시트', '싸이벡스': '카시트', '사이백스': '카시트', '사이벡스': '카시트', 'cybex': '카시트',
    '브라이택스': '카시트', '브라이텍스': '카시트', 'britax': '카시트',
    '조이': '카시트', 'joie': '카시트',
    '실버크로스': '유모차', 'silvercross': '유모차', 'silver cross': '유모차',
    '오이스터': '유모차', 'oyster': '유모차',
    '부가부': '유모차', 'bugaboo': '유모차',
    '요요': '유모차', 'yoyo': '유모차',
    '스토케': '유모차', 'stokke': '유모차',
    '트라이크': '유모차',
}

def _detect_category_from_text(text):
    """브랜드/제품명 키워드로 카테고리를 추정 — 매칭되는 게 없으면 None."""
    low = (text or '').lower()
    for kw, cat in _CATEGORY_BRAND_MAP.items():
        if kw.lower() in low:
            return cat
    return None


_CATEGORY_TEXT_HINTS = (
    ('카시트', ('카시트', '주니어', '아이소픽스', 'isofix', '신생아용 시트', '카싯')),
    ('식탁의자', ('식탁의자', '하이체어', '아기의자')),
    ('웨건', ('웨건',)),
    ('아기침대', ('아기침대', '범퍼침대', '베시넷', '스누즈')),
    ('유모차', ('유모차', '디럭스', '휴대용', '절충형')),
)


def _infer_category_fallback(text):
    """브랜드 키워드로 못 찾은 항목의 설명에서 카테고리 단서를 찾는다 — 가장 많이 언급된 카테고리."""
    low = (text or '').lower()
    best, best_n = None, 0
    for cat, words in _CATEGORY_TEXT_HINTS:
        n = sum(low.count(w.lower()) for w in words)
        if n > best_n:
            best, best_n = cat, n
    return best


# 수정사항(Round B): "[브랜드명]\nL 요약..." 처럼 * 서브헤더 없이 괄호 제목 자체가 브랜드/제품명인
# 옛 데이터 형식을 처리할 때, 이 목록에 있는 제목은 브랜드가 아니라 원래부터 카테고리/주제
# 제목이므로 브랜드로 오인해 볼드 처리하지 않는다(그대로 카테고리 제목으로 유지).
_NON_BRAND_HEADERS = {
    '유모차', '카시트', '웨건', '하이체어', '아기침대', '식탁의자', '용품',
    '기타', '시장상황', '요청사항',
}


def _parse_bullet_lines(lines):
    """"L 한줄요약" + 바로 아래 들여쓴 설명 줄을 " - 요약: 설명" 한 줄 불릿으로 합친다.
    이미 "- 설명" 형식으로 정리된 줄이 다시 들어와도(멱등성) 중복 대시 없이 그대로 유지한다."""
    detail_lines = [ln for ln in lines if ln.strip()]
    bullets = []
    i = 0
    while i < len(detail_lines):
        ln = detail_lines[i].strip()
        if ln.startswith('L '):
            summary = ln[2:].strip()
            detail = ''
            if (i + 1 < len(detail_lines) and not detail_lines[i + 1].strip().startswith('L ')
                    and not detail_lines[i + 1].strip().startswith('*')):
                detail = detail_lines[i + 1].strip()
                i += 1
            bullets.append(f"{summary}: {detail}" if detail else summary)
        else:
            if ln.startswith('- '):
                ln = ln[2:].strip()
            bullets.append(ln)
        i += 1
    return bullets


def _split_freeform_by_brand(lines):
    """웹에서 막 적은 글(카테고리/* 표시 없이)도 정리되도록: "줄즈", "줄즈: 내용", "줄즈 - 내용"처럼
    줄 맨 앞이 알려진 브랜드/제품 키워드인 줄을 브랜드 구분으로 보고 묶는다.
    반환: (브랜드 앞의 남는 줄들, [(브랜드, [세부줄...]), ...])"""
    pre, groups = [], []
    for ln in lines:
        raw = ln.strip()
        if not raw:
            continue
        t = raw.lstrip('-*•· ').strip()
        if t.startswith('L '):
            t = t[2:].strip()
        m = _re_visit.match(r'^([^\s:：\-–—]+)\s*(?:[:：\-–—]\s*(.*))?$', t)
        brand_tok = None
        rest = ''
        if m:
            tok = m.group(1)
            if _detect_category_from_text(tok) and tok.lower() in _CATEGORY_BRAND_MAP:
                brand_tok, rest = tok, (m.group(2) or '').strip()
        if not brand_tok:
            # "레카로 A1포스터 부착"처럼 브랜드 뒤에 바로 공백으로 내용이 이어지는 줄도 브랜드 구분으로 본다
            m2 = _re_visit.match(r'^(\S+)\s+(\S.*)$', t)
            if m2:
                tok = m2.group(1).rstrip(':：')
                if tok.lower() in _CATEGORY_BRAND_MAP and _detect_category_from_text(tok):
                    brand_tok, rest = tok, m2.group(2).strip()
        if brand_tok:
            if groups and groups[-1][0] == brand_tok:
                # 같은 브랜드가 연달아 나오면 한 브랜드 아래로 합친다
                if rest: groups[-1][1].append(rest)
            else:
                groups.append((brand_tok, [rest] if rest else []))
        elif groups:
            groups[-1][1].append(raw)
        else:
            pre.append(ln)
    return pre, groups


# 수정사항: 자사 주요내용 칸에 타사 브랜드(싸이백스·브라이택스·조이·폼포라·다이치·오이스터 등) 설명이
# 적혀 있으면 자동으로 타사 칸으로 옮기고, 같은 브랜드·같은 내용이 양쪽/여러 번 나오면 하나로 합친다.
_COMPETITOR_KW = ['싸이백스', '싸이벡스', '사이백스', '사이벡스', 'cybex', '브라이택스', '브라이텍스', 'britax',
                  '조이', 'joie', '실버크로스', 'silvercross', 'silver cross', '오이스터', 'oyster',
                  '부가부', 'bugaboo', '요요', 'yoyo', '스토케', 'stokke', '트라이크', '다이치', '폼포라',
                  '맥시코시', 'maxi-cosi', '콤비', '잉글레시나', '맥클라렌', '베이비젠', '퀴니', '에그']
_OWN_KW = ['버디', '태그', '루프트', '슈타트', 'abc', '줄즈', 'joolz', '원더폴드', 'wonderfold', '레카로', 'recaro',
           '타프토이즈', 'taftoys', '비바체', '카오스', 'chaos', '스누즈', '엔픽스', 'enfix', '토론', '제논', '액시언']


def _is_competitor_brand(brand):
    """브랜드 줄에서 가장 먼저 나오는 키워드가 타사 키워드면 타사 브랜드로 본다."""
    low = (brand or '').lower()
    best_c = min([low.find(k) for k in _COMPETITOR_KW if k in low] or [10**6])
    best_o = min([low.find(k) for k in _OWN_KW if k in low] or [10**6])
    return best_c < best_o


def _parse_visit_entries(text):
    """정리된 텍스트 -> ([(카테고리, 브랜드|None, [불릿...])], [카테고리 없는 자유 블록])"""
    entries, free = [], []
    for block in _split_content_blocks(text):
        lines = block.split('\n')
        if not (lines and lines[0].startswith('[') and lines[0].endswith(']')):
            free.append(block); continue
        cat = lines[0][1:-1].strip()
        cur = None
        for ln in lines[1:]:
            t = ln.strip()
            if not t: continue
            if t.startswith('*') and t.strip('*').strip():
                cur = [cat, t.lstrip('*').strip(), []]; entries.append(cur)
            else:
                if cur is None:
                    cur = [cat, None, []]; entries.append(cur)
                cur[2].append(t[2:].strip() if t.startswith('- ') else t)
    return entries, free


def _merge_visit_entries(entries, free):
    """같은 브랜드는 첫 등장 카테고리 아래로 합치고, 같은 불릿은 한 번만 남긴다."""
    merged, key_idx = [], {}
    for cat, brand, bullets in entries:
        key = (brand or '').replace(' ', '').lower() if brand else ('__nobrand__', cat)
        if key in key_idx:
            tgt = merged[key_idx[key]]
        else:
            tgt = [cat, brand, []]; key_idx[key] = len(merged); merged.append(tgt)
        for b in bullets:
            if b not in tgt[2]:
                tgt[2].append(b)
    cat_order, out = [], []
    for cat, _, _ in merged:
        if cat not in cat_order: cat_order.append(cat)
    for cat in cat_order:
        lines = [f'[{cat}]']
        for c, brand, bullets in merged:
            if c != cat: continue
            if brand: lines.append(f'*{brand}')
            lines += [f' - {b}' for b in bullets]
        out.append('\n'.join(lines))
    out.extend(free)
    return '\n\n'.join(out)


def _rebalance_visit_pair(our, comp):
    """(자사, 타사) 텍스트를 정리 형식으로 바꾸고, 자사 칸의 타사 브랜드를 타사 칸으로 옮기며 중복을 없앤다."""
    our_e, our_f = _parse_visit_entries(_reformat_visit_content_clean(our or ''))
    comp_e, comp_f = _parse_visit_entries(_reformat_visit_content_clean(comp or ''))
    keep, moved = [], []
    for e in our_e:
        (moved if e[1] and _is_competitor_brand(e[1]) else keep).append(e)
    return _merge_visit_entries(keep, our_f), _merge_visit_entries(comp_e + moved, comp_f)



_ACTION_WORDS = ('요청', '부탁', '요구', '전달', '회신', '발송', '교체', '배송', '식사', '회식', '반품', '납품',
                 '입고', '출고', '설치', '견적', '샘플', '증정', '정산', '해주세요', '해 주세요', '확인필요',
                 '확인 필요', '확인 요', '검토 요', '협의 요', '보고 요')


def _split_action_trend(action_item, store_trend=''):
    """조치사항 칸에 적힌 줄 중 '해야 할 일/요청'이 아닌 관찰·현황(매출 흐름, 분위기, 방문객 수 등)은
    매장 동향으로 옮긴다. 반환: (조치사항, 매장 동향)."""
    keep, moved = [], []
    for ln in str(action_item or '').split('\n'):
        t = ln.strip()
        if not t:
            continue
        body = t.lstrip('-·•* ').strip()
        if any(w in body for w in _ACTION_WORDS):
            keep.append(ln.rstrip())
        else:
            moved.append(' - ' + body)
    if not moved:
        return str(action_item or ''), str(store_trend or '')
    have = [x.strip().lstrip('-·•* ').strip() for x in str(store_trend or '').split('\n') if x.strip()]
    add = [m for m in moved if m.strip().lstrip('-').strip() not in have]
    trend = '\n'.join([x for x in str(store_trend or '').split('\n') if x.strip()] + add)
    return '\n'.join(keep), trend


def _reformat_visit_content_clean(text):
    """방문이력 '자사 주요내용'/'타사 주요내용'을 깔끔한 고정 형식으로 자동 정리한다 (수정사항).

    기존 "[카테고리]\\n* 브랜드\\nL 한줄요약\\n  설명" 구조(AI 다듬기 결과물)를 다음 형식으로 바꾼다:
      [카테고리]
      *브랜드*
       - 설명
    - 카테고리 제목은 원래 적힌 대괄호 제목을 그대로 믿지 않고, 그 안에 언급된 브랜드/제품명으로
      다시 판별한다(스누즈2→아기침대, 비바체플립→식탁의자, 줄즈→유모차, 레카로→카시트 등). 그래서
      실제로 그 브랜드 얘기가 없으면 [아기침대]/[식탁의자] 같은 빈 제목이 나오지 않는다.
    - 브랜드명은 앞뒤로 *를 붙여 볼드 처리하고, "L 요약"과 바로 아래 들여쓴 설명 줄은 한 줄
      " - 설명"으로 합친다(요약과 설명이 둘 다 있으면 "요약: 설명"으로 합쳐 정보 손실 없이 한 줄로).
    - 브랜드(* 로 시작하는 줄) 구조가 전혀 없는 자유 텍스트 블록은 그대로 둔다(억지로 쪼개지 않음).
    - 이미 이 함수로 한 번 정리된 텍스트를 다시 넣어도 같은 결과가 나온다(멱등성) — "기존 엑셀
      자동 변환" 기능에서 몇 번을 다시 돌려도 안전하다."""
    blocks = _split_content_blocks(text)
    if not blocks:
        return text or ''

    # 카테고리별로 (브랜드, 불릿리스트) 를 등장 순서대로 모은다 — 같은 카테고리가 여러 블록에
    # 흩어져 있어도 하나로 합친다.
    cat_order = []
    cat_entries = {}   # cat -> [(brand, [bullets]), ...]
    freeform_blocks = []  # 브랜드 구조가 전혀 없는 블록은 원문 그대로 보존

    for block in blocks:
        lines = block.split('\n')
        header = ''
        body_lines = lines
        if lines and lines[0].startswith('[') and lines[0].endswith(']'):
            header = lines[0][1:-1].strip()
            body_lines = lines[1:]

        body_has_content = any(ln.strip() for ln in body_lines)
        if header and not body_has_content:
            # 수정사항: 카테고리 제목만 있고 실제 내용(브랜드/설명)이 전혀 없으면(예: 빈
            # [식탁의자]) 그 카테고리 자체를 아예 보여주지 않는다.
            continue

        brand_idxs = [i for i, ln in enumerate(body_lines) if ln.strip().startswith('*') and ln.strip().strip('*').strip()]
        if not brand_idxs:
            # 수정사항(Round B): "[브랜드명]\nL 요약\n  설명" 형식(* 서브헤더가 없는 옛 데이터) —
            # 대괄호 제목 자체가 알려진 카테고리/주제어(_NON_BRAND_HEADERS)가 아니라면 그 제목을
            # 브랜드명으로 보고 똑같이 정리한다(카테고리는 브랜드로 다시 판별, 못 찾으면 [기타]).
            if header and header not in _NON_BRAND_HEADERS:
                bullets = _parse_bullet_lines(body_lines)
                if bullets:
                    cat = _detect_category_from_text(header) or '기타'
                    cat_entries.setdefault(cat, [])
                    if cat not in cat_order:
                        cat_order.append(cat)
                    cat_entries[cat].append((header, bullets))
                    continue
            # 웹에서 막 적은 글: 줄 맨 앞 브랜드 키워드("줄즈: ...")로 브랜드/카테고리를 자동 판별
            pre, groups = _split_freeform_by_brand(body_lines)
            if groups:
                if pre:
                    pcat = header or '기타'
                    cat_entries.setdefault(pcat, [])
                    if pcat not in cat_order:
                        cat_order.append(pcat)
                    cat_entries[pcat].append((None, _parse_bullet_lines(pre)))
                for brand_tok, det in groups:
                    cat = _detect_category_from_text(brand_tok) or header or '기타'
                    cat_entries.setdefault(cat, [])
                    if cat not in cat_order:
                        cat_order.append(cat)
                    cat_entries[cat].append((brand_tok, _parse_bullet_lines(det)))
                continue
            if header:
                bullets = _parse_bullet_lines(body_lines)
                if bullets:
                    cat_entries.setdefault(header, [])
                    if header not in cat_order:
                        cat_order.append(header)
                    cat_entries[header].append((None, bullets))
                    continue
            freeform_blocks.append(block)
            continue

        # 첫 브랜드 줄 앞에 있던 글(머리말)도 잃지 않도록 카테고리 본문으로 보존
        if brand_idxs[0] > 0:
            pre_bullets = _parse_bullet_lines(body_lines[:brand_idxs[0]])
            if pre_bullets:
                pcat = header or '기타'
                cat_entries.setdefault(pcat, [])
                if pcat not in cat_order:
                    cat_order.append(pcat)
                cat_entries[pcat].append((None, pre_bullets))
        for bi, idx in enumerate(brand_idxs):
            brand_raw = body_lines[idx].strip().lstrip('*').strip().rstrip('*').strip()
            end = brand_idxs[bi + 1] if bi + 1 < len(brand_idxs) else len(body_lines)
            detail_lines = body_lines[idx + 1:end]
            bullets = _parse_bullet_lines(detail_lines)

            cat = _detect_category_from_text(brand_raw) or header or '기타'
            if cat not in cat_entries:
                cat_entries[cat] = []
                cat_order.append(cat)
            cat_entries[cat].append((brand_raw, bullets))

    # [기타]로 떨어진 항목도 브랜드/설명에 카테고리 단서(카시트·유모차 등)가 있으면 그 카테고리로 옮긴다
    if '기타' in cat_entries:
        stay = []
        for brand_raw, bullets in cat_entries['기타']:
            inferred = _infer_category_fallback((brand_raw or '') + ' ' + ' '.join(bullets))
            if inferred and inferred != '기타':
                if inferred not in cat_entries:
                    cat_entries[inferred] = []
                    cat_order.append(inferred)
                cat_entries[inferred].append((brand_raw, bullets))
            else:
                stay.append((brand_raw, bullets))
        if stay:
            cat_entries['기타'] = stay
        else:
            del cat_entries['기타']
            cat_order.remove('기타')

    out_parts = []
    for cat in cat_order:
        lines_out = [f'[{cat}]']
        for brand_raw, bullets in cat_entries[cat]:
            if brand_raw:
                lines_out.append(f'*{brand_raw}')
            for b in bullets:
                lines_out.append(f' - {b}')
        out_parts.append('\n'.join(lines_out))
    out_parts.extend(freeform_blocks)
    return '\n\n'.join(p for p in out_parts if p.strip())


def _split_blocks_with_header_rows(text):
    """방문이력 엑셀 셀 렌더링용(수정사항): "[카테고리]" 제목 줄과 그 아래 내용(*브랜드*/ - 설명)을
    같은 셀에 섞어 넣는 대신, 제목 줄은 별도의 "행"으로 떼어낸다 — 제목 행에만 배경색(SECTION_BG)을
    넣어 "유모차/카시트/식탁의자/아기침대/용품" 구분이 한눈에 보이도록 하기 위함(엑셀 셀 하나의
    텍스트 일부에만 배경색을 줄 수 없어서 행 자체를 나눔). 반환값: [(텍스트, 제목행여부), ...]."""
    blocks = _split_content_blocks(_reformat_visit_content_clean(text))
    rows = []
    for block in blocks:
        lines = block.split('\n')
        if lines and lines[0].startswith('[') and lines[0].endswith(']'):
            rows.append((lines[0], True))
            body = '\n'.join(lines[1:]).strip()
            if body:
                rows.append((body, False))
        elif block.strip():
            rows.append((block, False))
    return rows


def _value_with_bold_brand_lines(text, FNAME, size=10):
    """"*브랜드" 형태로 시작하는 줄(브랜드 줄)만 실제 BOLD 폰트로, 나머지는 평문으로 렌더링.
    리치텍스트에서는 폰트 없는 평문 조각이 엑셀 기본 크기(11)로 보이므로, 평문 조각도
    같은 글꼴/크기(size)를 명시한 TextBlock으로 넣는다."""
    if not text:
        return text
    lines = text.split('\n')
    is_brand = [ln.strip().startswith('*') and len(ln.strip()) > 1 for ln in lines]
    if not any(is_brand):
        return text
    import itertools
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    bold_f = InlineFont(rFont=FNAME, sz=size, b=True)
    norm_f = InlineFont(rFont=FNAME, sz=size)
    parts = []
    first = True
    for key, group in itertools.groupby(range(len(lines)), key=lambda i: is_brand[i]):
        chunk = '\n'.join(lines[i] for i in group)
        prefix = '' if first else '\n'
        parts.append(TextBlock(bold_f if key else norm_f, prefix + chunk))
        first = False
    return CellRichText(*parts)


def _group_blocks_by_category(text):
    """_split_blocks_with_header_rows 결과를 [(카테고리, 본문)] 순서 목록으로 묶는다.
    카테고리 없는 자유 텍스트는 카테고리 ''로 묶는다."""
    groups = []
    for t, is_hdr in _split_blocks_with_header_rows(text):
        if is_hdr:
            groups.append([t[1:-1], ''])
        elif groups and groups[-1][1] == '' and groups[-1][0] != '':
            groups[-1][1] = t
        else:
            groups.append(['', t])
    return [(c, b) for c, b in groups]


def _split_out_requests(content):
    """content 딕셔너리에 "요청사항" 카테고리(업로드분 보고서에만 존재)가 있으면
    별도의 requests 리스트로 분리해서 반환 — (주요내용 카테고리에서 제외된 content, requests 리스트)."""
    content = dict(content or {})
    requests_list = []
    for key in list(content.keys()):
        if key.strip() == '요청사항':
            for block in content.pop(key):
                requests_list.extend([ln.strip() for ln in str(block).split('\n') if ln.strip()])
    return content, requests_list


def _upsert_visit_log(conn, *, store_name, visit_date, our_content='', competitor_trend='', action_item='',
                       manager='', author='', purpose='', contact_person='', due_date='', status='',
                       expense_type='', expense_amount=0, expense_note='', source='manual', source_report_id=None,
                       store_trend=''):
    """store_visit_log에 한 건 반영.

    수정(중복 방지): 업로드(출처 upload/upload_v3) 건은 "출처"가 아니라 (매장,방문일)만으로
    기존 기록을 찾는다 — 예전에는 같은 (매장,방문일)이라도 출처(source)가 다르면(예: 수동으로
    적어둔 방문기록이 있는 날짜에 새 양식을 업로드) 별개 행으로 또 쌓여서 같은 날짜가 목록에
    두 번 보이는 "중복"으로 느껴졌다. 이제는 같은 날짜의 기존 기록이 있으면(출처 무관) 그 한
    행에 합쳐 넣되, 새로 들어오는 값이 비어 있으면(업로드 양식에 없는 항목) 기존 값을 그대로
    보존해서 수동으로 적어둔 진행상태·활동비 등을 업로드가 덮어써 날리지 않게 한다.
    manual(보고서작성 폼) 입력만 같은 날 여러 번 방문해도 각각 별개 행으로 쌓이게 둔다."""
    action_item, store_trend = _split_action_trend(action_item, store_trend)
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M')
    # 웹에서 어떻게 적었든 저장 시점에 [카테고리]/*브랜드/ - 설명 형식으로 자동 정리
    our_content, competitor_trend = _rebalance_visit_pair(our_content, competitor_trend)
    existing = None
    if source != 'manual':
        existing = conn.execute(
            "SELECT * FROM store_visit_log WHERE store_name=? AND visit_date=?",
            (store_name, visit_date)).fetchone()
    if existing:
        ex = dict(existing)

        def pick(new_val, old_val):
            if new_val in (None, '', 0) and old_val not in (None, '', 0):
                return old_val
            return new_val

        purpose = pick(purpose, ex.get('purpose'))
        contact_person = pick(contact_person, ex.get('contact_person'))
        our_content = pick(our_content, ex.get('our_content'))
        competitor_trend = pick(competitor_trend, ex.get('competitor_trend'))
        action_item = pick(action_item, ex.get('action_item'))
        due_date = pick(due_date, ex.get('due_date'))
        status = pick(status, ex.get('status'))
        expense_type = pick(expense_type, ex.get('expense_type'))
        expense_amount = pick(expense_amount, ex.get('expense_amount'))
        expense_note = pick(expense_note, ex.get('expense_note'))
        store_trend = pick(store_trend, ex.get('store_trend'))
        manager = pick(manager, ex.get('manager'))
        author = pick(author, ex.get('author'))
        conn.execute("""UPDATE store_visit_log SET
            purpose=?, contact_person=?, our_content=?, competitor_trend=?, action_item=?, due_date=?, status=?,
            expense_type=?, expense_amount=?, expense_note=?, manager=?, author=?, source=?, source_report_id=?,
            updated_at=?, store_trend=?
            WHERE id=?""",
            (purpose, contact_person, our_content, competitor_trend, action_item, due_date, status,
             expense_type, expense_amount, expense_note, manager, author, source, source_report_id, now_str,
             store_trend, ex['id']))
        return ex['id']
    else:
        cur = conn.execute("""INSERT INTO store_visit_log
            (store_name, visit_date, purpose, contact_person, our_content, competitor_trend, action_item,
             due_date, status, expense_type, expense_amount, expense_note, manager, author, source,
             source_report_id, created_at, updated_at, store_trend)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (store_name, visit_date, purpose, contact_person, our_content, competitor_trend, action_item,
             due_date, status, expense_type, expense_amount, expense_note, manager, author, source,
             source_report_id, now_str, now_str, store_trend))
        return cur.lastrowid


def _dedupe_visit_log(conn, store_name=None):
    """같은 매장·같은 방문일에 내용(자사/타사/조치사항, 활동비)이 완전히 똑같은 행이 여러 개면 하나만
    남기고 지운다(가장 내용이 풍부한 행 우선). 내용이 다른 같은 날 방문은 건드리지 않는다.
    반환: 지운 행 수."""
    if store_name:
        rows = conn.execute("SELECT * FROM store_visit_log WHERE store_name=?", (store_name,)).fetchall()
    else:
        rows = conn.execute("SELECT * FROM store_visit_log").fetchall()
    groups = {}
    for r in rows:
        r = dict(r)
        _ko, _kc = _rebalance_visit_pair(r.get('our_content') or '', r.get('competitor_trend') or '')
        key = (r['store_name'], r['visit_date'], _ko.strip(), _kc.strip(),
               (r.get('action_item') or '').strip(),
               r.get('expense_amount') or 0, (r.get('expense_note') or '').strip())
        groups.setdefault(key, []).append(r)
    text_fields = ['purpose', 'contact_person', 'due_date', 'status', 'expense_type', 'expense_note']
    removed = 0
    for grp in groups.values():
        if len(grp) < 2:
            continue
        best = max(grp, key=lambda x: (sum(len(str(x.get(f) or '')) for f in text_fields), -x['id']))
        for r in grp:
            if r['id'] != best['id']:
                conn.execute("DELETE FROM store_visit_log WHERE id=?", (r['id'],))
                removed += 1
    return removed


def _staff_status_display_text(raw):
    """store_profile.staff_status 표시용 변환 (수정사항2 — JSON이 화면에 그대로 노출되던 버그 수정).

    수정사항1(새 3탭 업로드)에서 staff_status를 직함/인원/이름/특이사항 구조의 JSON으로 바꿨는데,
    '매장 방문 보고서' 목록·상세의 '직원현황' 칸은 여전히 이 값을 사람이 읽는 텍스트로 그대로
    보여주는 곳이라 JSON 원문이 그대로 노출됐다 — 여기서 보기 좋은 여러 줄 텍스트로 바꿔서 반환한다.
    예전 평문(JSON이 아님) 데이터는 그대로 돌려줘서 하위 호환."""
    raw = (raw or '').strip()
    if not raw:
        return ''
    if raw.startswith('['):
        try:
            rows = json.loads(raw)
            lines = []
            for row in rows:
                if not isinstance(row, dict):
                    continue
                title = str(row.get('title', '') or '').strip()
                count = str(row.get('count', '') or '').strip()
                if not title:
                    continue
                names = []
                for e in (row.get('entries') or []):
                    if not isinstance(e, dict):
                        continue
                    name = str(e.get('name', '') or '').strip()
                    note = str(e.get('note', '') or '').strip()
                    if not name and not note:
                        continue
                    names.append(f"{name}({note})" if name and note else (name or note))
                line = f"{title} {count}".strip()
                if names:
                    line += ' — ' + ', '.join(names)
                lines.append(line)
            return '\n'.join(lines)
        except Exception:
            return raw
    return raw


def _polish_visit_text(our_content, competitor_trend, action_item):
    """보고서작성 폼에 대충 적은 방문 메모를 전문가적인 영업 보고서 문체로 다듬는다 (수정사항3·7).

    수정사항7: "자사 주요내용"은 항상 [유모차]/[카시트]/[웨건]/[하이체어] 중 실제로 언급된 카테고리로만
    묶고, 그 안에서 브랜드별로 "* 브랜드 / L 한줄요약 / 설명" 구조로 정리한다. 자사 브랜드(OUR_BRAND_LIST)가
    아닌 경쟁사 얘기가 "자사 주요내용"에 섞여 들어와 있으면 그 부분만 걸러내 "타사 동향"으로 옮기고
    (같은 [카테고리]/* 브랜드/L 구조로), 자사 주요내용에는 자사 브랜드 얘기만 남긴다.
    사실관계는 절대 추가·왜곡하지 않고 표현·구조·배치만 다듬는다. API 키가 없거나 호출이 실패하면
    원문을 그대로 반환한다 — 이 함수는 저장을 절대 막지 않는다."""
    api_key = os.environ.get('ANTHROPIC_API_KEY', '')
    raw = {
        '자사 주요내용': (our_content or '').strip(),
        '타사 동향': (competitor_trend or '').strip(),
        '조치사항·후속': (action_item or '').strip(),
    }
    if not api_key or not any(raw.values()):
        return our_content, competitor_trend, action_item
    try:
        import requests
        our_brands = '、'.join(OUR_BRAND_LIST)
        prompt = f"""당신은 유아용품 B2B 영업사원이 매장을 방문하고 남긴 메모를 사내 보고서용 문장으로 정리하는 전문 에디터입니다.
우리 회사(엔픽스)가 유통하는 자사 브랜드는 다음과 같습니다: {our_brands}
이 목록에 없는 브랜드(싸이벡스, 브라이텍스, 뉴나, 시그마다이치, 비세이프 등)는 전부 "경쟁사(타사)"입니다.

아래는 영업사원이 현장에서 대충 적은 방문 메모 3개 항목입니다. 각 항목을 아래 규칙에 따라 다듬어주세요.

[규칙]
1. 사실을 절대 추가하거나 과장하지 마세요. 적힌 내용만 다듬습니다. 메모에 없는 내용은 절대 만들어내지 마세요.

2. "자사 주요내용"은 반드시 아래 4개 제품 카테고리 중 실제로 언급된 것만 골라 "[카테고리]" 대괄호 제목으로 묶으세요
   (언급 안 된 카테고리는 아예 쓰지 않습니다. 이 4개 외 다른 제목은 만들지 마세요): [유모차] [카시트] [웨건] [하이체어]
   각 카테고리 안에서 자사 브랜드별로 "* 브랜드명"으로 나누고, 그 아래 세부 포인트마다
   "L 한 줄 요약"을 적고 바로 다음 줄에 두 칸 들여써서 자세한 설명 문장을 붙이세요. 실제 예시:
   [카시트]
   * 레카로
   L 유격이 없음
     흔들었을 때 유격이 거의 없어 다른 카시트와 비교하며 설명하기 좋다.
   네 카테고리 중 어디에도 해당하지 않는 자사 제품/일반 매장 얘기(예: 매장 운영, 진열, 행사 등)는
   "[기타]" 카테고리로 묶으세요.

3. "자사 주요내용" 메모 안에 경쟁사(위 자사 브랜드 목록에 없는 브랜드) 얘기가 섞여 있으면,
   그 부분은 "자사 주요내용"에서 완전히 빼내서 "타사 동향" 쪽으로 옮기세요. 옮길 때도 같은
   "[카테고리]\\n* 브랜드명\\nL 한줄요약\\n  설명" 구조를 그대로 적용합니다. 원래 "타사 동향"에
   이미 내용이 있었다면 그 내용 뒤에 이어서 정리하세요(겹치는 내용은 중복으로 쓰지 말고 한 번만).

4. 메모가 한 가지 주제뿐이거나 매우 짧아서 억지로 카테고리를 나누기 애매하면, 카테고리 구조를
   생략하고 자연스러운 완결 문장(구어체→문어체, 오탈자·비문 정리)으로만 다듬으세요. "조치사항·후속"
   항목은 카테고리 구조를 적용하지 말고, 자연스러운 문장으로만 다듬으세요(체크리스트면 줄바꿈으로
   항목만 나열).
5. 항목이 비어 있으면(이동시킬 내용도 없다면) 빈 문자열 그대로 두세요.
6. 과장하거나 영업성 멘트를 추가하지 말고, 담백하고 전문적인 보고서 톤을 유지하세요.
7. 가격, 수치, 고유명사는 메모에 적힌 그대로 유지하세요.

[자사 주요내용]
{raw['자사 주요내용'] or '(없음)'}

[타사 동향]
{raw['타사 동향'] or '(없음)'}

[조치사항·후속]
{raw['조치사항·후속'] or '(없음)'}

다음 JSON 형식으로만 답하세요 (설명 없이 JSON만, 각 값은 다듬어진 텍스트 문자열이며 내용이 없으면 빈 문자열로 둡니다):
{{"our_content": "...", "competitor_trend": "...", "action_item": "..."}}"""
        resp = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"x-api-key": api_key, "anthropic-version": "2023-06-01", "content-type": "application/json"},
            json={"model": "claude-sonnet-4-6", "max_tokens": 1800,
                  "messages": [{"role": "user", "content": prompt}]},
            timeout=25,
        )
        if resp.status_code == 200:
            data = resp.json()
            text_blocks = [b.get('text', '') for b in data.get('content', []) if b.get('type') == 'text']
            raw_json = ''.join(text_blocks).strip().replace('```json', '').replace('```', '').strip()
            parsed = json.loads(raw_json)
            # 수정사항7: 경쟁사 내용이 자사→타사로 옮겨질 수 있으므로, 원래 해당 항목이 비어있었는지와
            # 무관하게 AI가 돌려준 값을 그대로 신뢰한다(세 항목 모두 프롬프트에 넣었으므로 빈 값은 모델이
            # ''로 정확히 반환하도록 규칙 5에 명시돼 있다).
            return (
                parsed.get('our_content', our_content),
                parsed.get('competitor_trend', competitor_trend),
                parsed.get('action_item', action_item),
            )
    except Exception:
        pass
    return our_content, competitor_trend, action_item


def _strip_job_title(name):
    """'김현우과장' → '김현우'처럼 이름 뒤에 붙은 직급 호칭을 떼어낸다 (수정사항:
    매장방문보고서의 담당자/작성자 표시를 직급 없이 이름만 나오게)."""
    s = (name or '').strip()
    for suf in ('과장', '대리', '부장', '차장', '사원', '팀장', '이사', '주임', '실장'):
        if s.endswith(suf) and len(s) > len(suf):
            return s[:-len(suf)].strip()
    return s


# ── 매장 방문 보고서(매출정보) 전용 — 제품 제외/이름다듬기/표시순서 규칙 (수정사항).
# 다른 리포트(판매실적·행사별 실적 등)에는 영향을 주지 않도록 _build_store_card_data 안에서만 쓴다.
_VISIT_REPORT_PRODUCT_EXCLUDE = {
    '줄즈': ['에어+'],
    '원더폴드': ['W시리즈 엘리트프로'],
    '엔픽스': ['비바체+'],
}
_VISIT_REPORT_PRODUCT_ORDER = {
    '줄즈': ['지오', '데이', '허브', '에어'],
}

def _visit_report_filter_product(brand, pname):
    """매장 방문 보고서의 매출정보 표에서 특정 브랜드의 특정 제품을 숨기거나 이름을 다듬는다.
    제외 대상이면 None, 아니면 (다듬어진) 이름을 반환한다.
    - 줄즈: "에어+"는 숨김 / 원더폴드: "W시리즈 엘리트프로"는 숨김 / 엔픽스: "비바체+"는 숨김
    - 엔픽스: 구버전 "스누즈"는 "스누즈2"로 리뉴얼됐으므로 구버전만 숨긴다("스누즈2"는 유지).
    - 레카로: 제품명 뒤에 붙는 "1"은 모델 버전 표시일 뿐이라 화면에서는 빼고 보여준다(토론1→토론)."""
    if not pname:
        return pname
    for excl in _VISIT_REPORT_PRODUCT_EXCLUDE.get(brand, []):
        if excl in pname:
            return None
    if brand == '엔픽스' and '스누즈' in pname and '스누즈2' not in pname:
        return None
    if brand == '레카로':
        pname = re.sub(r'1$', '', pname)
    return pname


def _visit_report_sort_products(brand, prods):
    """브랜드별 제품 목록 정렬 — 줄즈는 "지오 데이 허브 에어" 고정 순서, 그 외는 매출액 내림차순.
    prods는 {'product':..., 'amount':..., ...} 형태 dict들의 리스트/뷰."""
    order = _VISIT_REPORT_PRODUCT_ORDER.get(brand)
    if order:
        def keyfn(p):
            for i, prefix in enumerate(order):
                if p['product'].startswith(prefix):
                    return (i, p['product'])
            return (len(order), p['product'])
        return sorted(prods, key=keyfn)
    return sorted(prods, key=lambda x: -x['amount'])


def _visit_report_sort_product_names(brand, names):
    """_visit_report_sort_products와 동일한 순서 규칙을, 금액 정보 없이 이름 문자열만 있을 때 적용."""
    order = _VISIT_REPORT_PRODUCT_ORDER.get(brand)
    if not order:
        return sorted(names)
    def keyfn(n):
        for i, prefix in enumerate(order):
            if n.startswith(prefix):
                return (i, n)
        return (len(order), n)
    return sorted(names, key=keyfn)


def _store_match_key(name):
    """방문 보고서 매장명 ↔ 판매처/판매실적 매장명 비교용 키 — 공백·괄호·'점'·법인표기 차이를 무시한다."""
    return _gift_normalize_store_key(name)


def _resolve_sales_store_name(conn, store_name):
    """방문 보고서의 매장명(예: '링크맘 원주')을 판매실적(sales_data.real_seller)에 실제로 쓰이는 이름으로 바꾼다.
    표기가 조금만 달라도(예: '링크맘 원주점', '링크맘원주', '원주 링크맘') 매출이 0원으로 나오던 문제 방지.
    순서: ① 완전 일치 ② 수동 연결(visit_store_alias) ③ 화면표시명/통합명 대응 ④ 정규화 키 일치(여러 개면 매출 큰 쪽).
    못 찾으면 원래 이름을 그대로 돌려준다."""
    if not store_name:
        return store_name
    try:
        names = [(r[0], r[1] or 0) for r in conn.execute(
            "SELECT real_seller, SUM(total) FROM sales_data WHERE real_seller!='' GROUP BY real_seller").fetchall()]
    except Exception:
        return store_name
    by_name = dict(names)
    if store_name in by_name:
        return store_name
    try:
        row = conn.execute("SELECT sales_name FROM visit_store_alias WHERE store_name=?", (store_name,)).fetchone()
        if row and row[0] in by_name:
            return row[0]
    except Exception:
        pass
    cands = [n for n, _ in names if display_seller(n) == store_name or display_seller(store_name) == n
             or SELLER_ALIAS.get(store_name) == n or SELLER_ALIAS.get(n) == store_name]
    if not cands:
        key = _store_match_key(store_name)
        if key:
            cands = [n for n, _ in names if _store_match_key(n) == key]
    if not cands:
        # 마지막 수단: 같은 체인(브랜드 프리픽스가 같음)이면서 지역명이 거의 같은 매장 (오타·한 글자 차이)
        import difflib
        key = _store_match_key(store_name)
        if key:
            brand_k, _, region_k = key.partition('::') if '::' in key else ('', '', key)
            scored = []
            for n, _t in names:
                k2 = _store_match_key(n)
                b2, _, r2 = k2.partition('::') if '::' in k2 else ('', '', k2)
                if b2 != brand_k or not region_k or not r2:
                    continue
                ratio = difflib.SequenceMatcher(None, region_k, r2).ratio()
                if ratio >= 0.8:
                    scored.append((ratio, n))
            scored.sort(reverse=True)
            if scored and (len(scored) == 1 or scored[0][0] - scored[1][0] >= 0.1):
                return scored[0][1]
        return store_name
    return max(cands, key=lambda n: by_name.get(n) or 0)


def _find_branch_row(conn, store_name):
    """판매처관리(branches)에서 매장을 찾는다 — 완전 일치 우선, 없으면 표기 차이를 무시하고 찾는다."""
    row = conn.execute("SELECT * FROM branches WHERE name=?", (store_name,)).fetchone()
    if row:
        return row
    sales_name = _resolve_sales_store_name(conn, store_name)
    if sales_name != store_name:
        row = conn.execute("SELECT * FROM branches WHERE name=?", (sales_name,)).fetchone()
        if row:
            return row
    key = _store_match_key(store_name)
    if key:
        for r in conn.execute("SELECT * FROM branches").fetchall():
            if _store_match_key(r['name']) == key:
                return r
    return None


def _build_store_card_data(store_name, year=None, author_name=''):
    """매장정보 카드에 필요한 모든 값을 판매처관리(branches)+판매실적(sales_data)+store_visit_log+
    store_profile에서 실시간으로 계산해 한 번에 반환한다. 엑셀 다운로드와 화면 상세보기 양쪽에서 공용으로 쓴다."""
    year = year or datetime.now().year
    cur_month = datetime.now().month if year == datetime.now().year else 12
    conn = get_db()

    branch = _find_branch_row(conn, store_name)
    branch = dict(branch) if branch else {}
    # 판매실적은 방문 보고서 매장명과 표기가 다를 수 있어(예: '링크맘 원주' ↔ '링크맘 원주점'),
    # 실제 판매실적에 쓰인 이름으로 바꿔서 조회한다.
    sales_name = _resolve_sales_store_name(conn, store_name)

    # ── 매장 순위 (해당 연도 누적매출 기준, 전체 거래처 대비) ──
    rank_rows = conn.execute("""SELECT real_seller, SUM(total) t FROM sales_data
        WHERE sale_date LIKE ? AND real_seller!='' GROUP BY real_seller ORDER BY t DESC""",
        (f'{year}%',)).fetchall()
    total_store_count = len(rank_rows)
    rank = next((i+1 for i, r in enumerate(rank_rows) if r[0] == sales_name), 0)
    year_total = next((r[1] for r in rank_rows if r[0] == sales_name), 0) or 0

    # ── 활성 개월 수 (해당 연도에 매출이 찍힌 달의 수) → 월평균 매출 ──
    active_months = conn.execute("""SELECT COUNT(DISTINCT substr(sale_date,1,7)) FROM sales_data
        WHERE real_seller=? AND sale_date LIKE ?""", (sales_name, f'{year}%')).fetchone()[0] or 0
    monthly_avg = (year_total / active_months) if active_months else 0

    # ── 해당 매장의 올해 판매 전체 행 (브랜드 비율/베스트제품/월별추이에 공용으로 사용) ──
    sale_rows = [dict(r) for r in conn.execute("""SELECT sale_date, item_name, item_group, quantity, total
        FROM sales_data WHERE real_seller=? AND sale_date LIKE ?""", (sales_name, f'{year}%')).fetchall()]

    # 브랜드별 매출 비율
    brand_map = {}
    for r in sale_rows:
        b = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        g = brand_map.setdefault(b, {'brand': b, 'amount': 0})
        g['amount'] += r['total'] or 0
    brand_breakdown = sorted(brand_map.values(), key=lambda x: -x['amount'])
    for g in brand_breakdown:
        g['pct'] = round(g['amount'] / year_total * 100, 1) if year_total else 0

    # 브랜드별 제품 상세 (수정사항3: 브랜드별 매출액 상세에서 제품별 판매량도 보여주기 위함).
    # 타프토이즈는 제품 종류가 너무 많아 제품별로 쪼개지 않고 브랜드 합계만 보여준다.
    brand_product_map = {}
    for r in sale_rows:
        b = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        if b == '타프토이즈':
            continue
        pname = _display_product_name(r.get('item_name'))
        pname = _visit_report_filter_product(b, pname)
        if pname is None:
            continue
        g = brand_product_map.setdefault(b, {}).setdefault(pname, {'product': pname, 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0
        g['amount'] += r['total'] or 0
    brand_product_breakdown = {
        b: _visit_report_sort_products(b, prods.values())
        for b, prods in brand_product_map.items()
    }

    # 베스트 제품 TOP5 (수량·금액·비중)
    product_map = {}
    for r in sale_rows:
        b = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        pname = _display_product_name(r.get('item_name'))
        pname = _visit_report_filter_product(b, pname)
        if pname is None:
            continue
        g = product_map.setdefault(pname, {'product': pname, 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0
        g['amount'] += r['total'] or 0
    top5 = sorted(product_map.values(), key=lambda x: -x['amount'])[:5]
    for g in top5:
        g['pct'] = round(g['amount'] / year_total * 100, 1) if year_total else 0

    # 주요 제품 최근 흐름 분석 (수정사항: "매장분석 > 매장분석리포트"의 "주요 제품 최근 흐름
    # 분석"과 동일한 판단 기준 — 최근 2개월 증감률로 추세를 나누고, 월별 막대로 시각화한다.
    # 엑셀의 "월별 매출액 상세"에서 베스트 제품을 단순 텍스트로 나열하는 대신 이 분석을 보여준다.)
    _TREND_MONTHS_KR = {m: f'{m}월' for m in range(1, 13)}
    product_monthly_map = {}
    for r in sale_rows:
        try:
            mo = int(r['sale_date'][5:7])
        except Exception:
            continue
        b = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        pname = _visit_report_filter_product(b, _display_product_name(r.get('item_name')))
        if pname is None:
            continue
        ent = product_monthly_map.setdefault(pname, {'brand': b, 'months': {}})
        mo_ent = ent['months'].setdefault(mo, {'amount': 0, 'qty': 0})
        mo_ent['amount'] += r['total'] or 0
        mo_ent['qty'] += r['quantity'] or 0

    product_monthly_qty = {pn: [(ent['months'].get(m) or {}).get('qty', 0) for m in range(1, 13)]
                           for pn, ent in product_monthly_map.items()}
    product_brand = {pn: ent['brand'] for pn, ent in product_monthly_map.items()}

    product_trends = []
    for i, p in enumerate(top5[:5], 1):
        ent = product_monthly_map.get(p['product'])
        if not ent:
            continue
        if not ent['months']:
            continue
        # 수정사항: 금액 대신 "몇 대(개)" 판매됐는지가 더 직관적이라는 피드백 — 막대 비율은
        # 금액 기준(값 차이가 더 뚜렷해 보기 좋음)으로 유지하되, 표시 숫자는 수량으로 바꾼다.
        # 수정사항(엑셀 표): 1~12월 전체를 표로 보여줘야 하므로, 판매가 없던 달도 0으로 채워
        # 항상 12칸이 나오도록 한다.
        bars = []
        for mo in range(1, 13):
            mo_ent = ent['months'].get(mo, {'qty': 0, 'amount': 0})
            bars.append({'month': _TREND_MONTHS_KR[mo], 'qty': mo_ent['qty'], 'amount': mo_ent['amount']})
        product_trends.append({'rank': i, 'brand': ent['brand'], 'product': p['product'], 'bars': bars})

    # 월별 판매 추이 (1~12월)
    monthly_trend = [{'month': m, 'amount': 0} for m in range(1, 13)]
    for r in sale_rows:
        try:
            m = int(r['sale_date'][5:7])
            monthly_trend[m-1]['amount'] += r['total'] or 0
        except Exception:
            pass

    # 월별 베스트 제품 (수정사항: "월별 매출액 상세"에서 해당 월에 어떤 브랜드의 어떤 제품이
    # 많이 나갔는지 바로 볼 수 있도록 — 월마다 매출 상위 2개 제품을 함께 집계)
    monthly_product_map = [dict() for _ in range(12)]
    for r in sale_rows:
        try:
            m = int(r['sale_date'][5:7])
        except Exception:
            continue
        b = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        pname = _visit_report_filter_product(b, _display_product_name(r.get('item_name')))
        if pname is None:
            continue
        g = monthly_product_map[m-1].setdefault(pname, {'product': pname, 'brand': b, 'qty': 0, 'amount': 0})
        g['qty'] += r['quantity'] or 0
        g['amount'] += r['total'] or 0
    for i, mp in enumerate(monthly_product_map):
        monthly_trend[i]['top_products'] = sorted(mp.values(), key=lambda x: -x['amount'])[:2]

    # 브랜드/제품별 월별 판매추이 (수정사항2 — 화면에서 브랜드·제품 선택해 보는 용도)
    brand_monthly = {}
    product_monthly = {}
    for r in sale_rows:
        try:
            m = int(r['sale_date'][5:7])
        except Exception:
            continue
        b = remap_group(r.get('item_group') or '', r.get('item_name') or '') or '(미분류)'
        p = _visit_report_filter_product(b, _display_product_name(r.get('item_name')))
        if p is None:
            continue
        bm = brand_monthly.setdefault(b, [0]*12); bm[m-1] += r['total'] or 0
        pm = product_monthly.setdefault(p, [0]*12); pm[m-1] += r['total'] or 0

    # 연도별 매출 비교 (올해 1~현재월 vs 작년 1~현재월, 작년 연간 전체)
    def _period_total(y, m_from, m_to):
        row = conn.execute("""SELECT SUM(total), COUNT(*) FROM sales_data
            WHERE real_seller=? AND sale_date>=? AND sale_date<?""",
            (sales_name, f'{y}-{m_from:02d}-01', f'{y}-{m_to+1:02d}-01' if m_to < 12 else f'{y+1}-01-01')).fetchone()
        return row[0] or 0, row[1] or 0
    this_year_ytd, this_year_cnt = _period_total(year, 1, cur_month)
    last_year_ytd, last_year_cnt = _period_total(year-1, 1, cur_month)
    last_year_full, last_year_full_cnt = _period_total(year-1, 1, 12)
    yoy_pct = round((this_year_ytd - last_year_ytd) / last_year_ytd * 100, 1) if last_year_ytd else None

    # 자사입점브랜드 — 이 매장이 실제로 판매한 적 있는 브랜드별 제품 목록 (전체 기간 기준)
    all_sale_rows = conn.execute("""SELECT DISTINCT item_name, item_group FROM sales_data
        WHERE real_seller=?""", (sales_name,)).fetchall()
    carried_brands = {}
    for item_name, item_group in all_sale_rows:
        b = remap_group(item_group or '', item_name or '') or '(미분류)'
        p = _visit_report_filter_product(b, _display_product_name(item_name))
        if p is None:
            continue
        carried_brands.setdefault(b, set()).add(p)
    carried_brands = {b: _visit_report_sort_product_names(b, ps) for b, ps in carried_brands.items()}

    # 방문·영업활동비 현황 (store_visit_log 자동 집계)
    # 수정사항6: 누적 히스토리를 차례차례 볼 수 있도록 날짜 오름차순(과거→최신, 최신이 맨 아래)으로 정렬
    try:
        _dedupe_visit_log(conn, store_name); conn.commit()
    except Exception:
        pass
    visit_rows = [dict(r) for r in conn.execute(
        "SELECT * FROM store_visit_log WHERE store_name=? ORDER BY visit_date ASC, id ASC",
        (store_name,)).fetchall()]
    try:
        for _v in visit_rows:
            _na, _nt = _split_action_trend(_v.get('action_item'), _v.get('store_trend'))
            if _na != (_v.get('action_item') or ''):
                conn.execute("UPDATE store_visit_log SET action_item=?, store_trend=? WHERE id=?", (_na, _nt, _v['id']))
                _v['action_item'], _v['store_trend'] = _na, _nt
        conn.commit()
    except Exception:
        pass
    total_visits = len(visit_rows)
    latest_visit = visit_rows[-1]['visit_date'] if visit_rows else ''
    ongoing_actions = sum(1 for v in visit_rows if (v.get('status') or '') == '진행중')
    total_expense = sum(v.get('expense_amount') or 0 for v in visit_rows)
    cur_ym = datetime.now().strftime('%Y-%m')
    this_month_expense = sum(v.get('expense_amount') or 0 for v in visit_rows if (v.get('visit_date') or '').startswith(cur_ym))

    profile = conn.execute("SELECT * FROM store_profile WHERE store_name=?", (store_name,)).fetchone()
    profile = dict(profile) if profile else {'staff_status': '', 'store_status': '', 'voucher_info': ''}

    # ── 매장현황 구조화 (수정사항1): 직원현황/지역상품권은 JSON 목록, 매장현황은 줄단위 텍스트.
    #    수정(500 오류 수정): staff_status/voucher_info가 '['로 시작해도 dict 리스트가 아닌
    #    값(예전에 /api/store-profile/save로 자유 텍스트를 저장했을 때 우연히 대괄호로 시작한
    #    경우 등)이면 json.loads 자체는 성공해버려서 이후 .get() 호출에서 그대로 터졌었다 —
    #    "리스트 안에 dict만 있는지"까지 검증해서, 아니면 안전하게 기본값으로 되돌아가게 한다. ──
    def _valid_row_list(val):
        return isinstance(val, list) and all(isinstance(x, dict) for x in val)

    raw_staff = (profile.get('staff_status') or '').strip()
    try:
        staff_rows = json.loads(raw_staff) if raw_staff.startswith('[') else []
    except Exception:
        staff_rows = []
    if not _valid_row_list(staff_rows):
        staff_rows = []
    if not staff_rows:
        staff_rows = [{'title': '사장', 'count': '', 'entries': []},
                      {'title': '점장', 'count': '', 'entries': []},
                      {'title': '직원', 'count': '', 'entries': []}]

    raw_voucher = (profile.get('voucher_info') or '').strip()
    try:
        voucher_rows = json.loads(raw_voucher) if raw_voucher.startswith('[') else []
    except Exception:
        voucher_rows = []
    if not _valid_row_list(voucher_rows):
        voucher_rows = []
    if not voucher_rows:
        voucher_rows = [{'label': ' - 온누리 ', 'detail': ''}, {'label': ' - 지역화폐 ', 'detail': ''}]

    store_status_text = (profile.get('store_status') or '').strip()
    store_status_lines = store_status_text.split('\n') if store_status_text else ['']

    conn.close()

    return {
        'store_name': store_name,
        'store_rank': f'{rank}위/{total_store_count}위' if rank else '',
        'region': branch.get('region', ''),
        'manager': _strip_job_title(branch.get('manager', '')),
        # 작성자는 로그인 계정의 표시 이름('관리자' 같은 일반 라벨일 수 있음)보다
        # 해당 매장의 실제 담당자(manager)를 우선한다 — 1인 영업담당 체제라 두 값이 보통 같은 사람이다.
        'author': _strip_job_title(branch.get('manager', '') or author_name) or '',
        'year': year,
        'year_total': year_total,
        'monthly_avg': monthly_avg,
        'active_months': active_months,
        'brand_breakdown': brand_breakdown,
        'brand_product_breakdown': brand_product_breakdown,
        'top5_products': top5,
        'product_trends': product_trends,
        'product_monthly_qty': product_monthly_qty, 'product_brand': product_brand,
        'monthly_trend': monthly_trend,
        'brand_monthly': brand_monthly,
        'product_monthly': product_monthly,
        'this_year_ytd': this_year_ytd, 'this_year_cnt': this_year_cnt,
        'last_year_ytd': last_year_ytd, 'last_year_cnt': last_year_cnt,
        'last_year_full': last_year_full, 'last_year_full_cnt': last_year_full_cnt,
        'yoy_pct': yoy_pct, 'cur_month': cur_month,
        'carried_brands': carried_brands,
        'visit_log': visit_rows,
        'total_visits': total_visits, 'latest_visit': latest_visit,
        'ongoing_actions': ongoing_actions, 'total_expense': total_expense, 'this_month_expense': this_month_expense,
        'staff_status': profile.get('staff_status', ''), 'store_status': profile.get('store_status', ''),
        'voucher_info': profile.get('voucher_info', ''),
        'staff_rows': staff_rows, 'store_status_lines': store_status_lines, 'voucher_rows': voucher_rows,
    }


@app.route("/api/visit-report/upload", methods=["POST"])
@login_required
def api_visit_report_upload():
    """매장 방문 보고서 업로드 — 단일 xlsx, 여러 xlsx, 또는 zip(여러 xlsx 포함) 모두 지원"""
    if 'file' not in request.files:
        return jsonify({'ok': False, 'msg': '파일이 없습니다'}), 400

    files = request.files.getlist('file')
    conn = get_db()
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M')
    inserted, updated, skipped = 0, 0, 0
    errors = []

    def _process_workbook(wb, fname, raw_file_bytes=None):
        nonlocal inserted, updated, skipped

        # ── 수정사항4: 새 3탭 양식(정보/매출정보/이력) 매장 그룹을 먼저 처리하고,
        #    그 시트들은 아래 옛 포맷 루프에서 건너뛴다 ──
        new_groups = _detect_new_format_groups(wb)
        consumed_sheets = set()
        for base, grp in new_groups.items():
            consumed_sheets.add(grp['info'].title)
            consumed_sheets.add(grp['hist'].title)
            # '_매출정보' 시트도 같은 매장 그룹에 속하므로 건너뛴다
            for sh_name2 in wb.sheetnames:
                if sh_name2.startswith(base) and sh_name2.endswith('_매출정보'):
                    consumed_sheets.add(sh_name2)
            try:
                info = _parse_new_format_info_sheet(grp['info'])
                hist_rows = _parse_new_format_hist_sheet(grp['hist'])
            except Exception as e:
                errors.append(f"{fname}/{base}: {e}")
                continue
            store_name = info.get('store_name') or base
            if not store_name:
                skipped += 1
                continue
            try:
                # 수정사항(매장현황 고정값 유지): 사장/점장 같은 직원현황·매장현황·지역상품권 정보는
                # 매장마다 거의 바뀌지 않으므로, 재업로드한 시트에 해당 칸이 비어있으면(사용자가
                # 매번 다시 적지 않아도 되도록) 기존에 저장돼 있던 값을 그대로 유지하고, 새 시트에
                # 실제로 내용이 채워져 있을 때만 그 값으로 덮어쓴다. (항목별로 독립적으로 판단)
                existing = conn.execute(
                    "SELECT staff_status, store_status, voucher_info FROM store_profile WHERE store_name=?",
                    (store_name,)).fetchone()

                new_staff_json = json.dumps(info['staff_rows'], ensure_ascii=False)
                staff_json = new_staff_json if info['staff_rows'] else (
                    existing['staff_status'] if existing else new_staff_json)

                new_voucher_json = json.dumps(info['voucher_rows'], ensure_ascii=False)
                voucher_json = new_voucher_json if info['voucher_rows'] else (
                    existing['voucher_info'] if existing else new_voucher_json)

                new_store_status_text = '\n'.join(info['store_status_lines'])
                store_status_text = new_store_status_text if info['store_status_lines'] else (
                    existing['store_status'] if existing else new_store_status_text)

                conn.execute("""INSERT INTO store_profile
                        (store_name, staff_status, store_status, voucher_info, updated_by, updated_at)
                    VALUES (?,?,?,?,?,?)
                    ON CONFLICT(store_name) DO UPDATE SET
                        staff_status=excluded.staff_status, store_status=excluded.store_status,
                        voucher_info=excluded.voucher_info, updated_by=excluded.updated_by,
                        updated_at=excluded.updated_at""",
                    (store_name, staff_json, store_status_text, voucher_json, fname, now_str))
            except Exception as e:
                errors.append(f"{fname}/{base} 매장현황 저장 실패: {e}")

            # 방문이력 — 같은 (매장, 방문일, source='upload_v3')이면 덮어쓰고(수정분 반영),
            # 새 날짜면 새로 쌓인다 → 재업로드해도 중복 없이 "누적" 저장된다.
            for row in hist_rows:
                if not row.get('visit_date'):
                    continue
                try:
                    _upsert_visit_log(conn, store_name=store_name, visit_date=row['visit_date'],
                        purpose=row['purpose'], contact_person=row['contact_person'],
                        our_content=row['our_content'], competitor_trend=row['competitor_trend'],
                        action_item=row['action_item'], due_date=row['due_date'], status=row['status'],
                        expense_type=row['expense_type'], expense_amount=row['expense_amount'],
                        expense_note=row['expense_note'], manager=info.get('manager', ''),
                        author=info.get('author', ''), source='upload_v3',
                        store_trend=row.get('store_trend', ''))
                    inserted += 1
                except Exception as e:
                    errors.append(f"{fname}/{base}/{row.get('visit_date')}: {e}")

        for sh_name in wb.sheetnames:
            if sh_name.strip() in ('매장별 방문현황',):
                continue  # 집계 시트는 건너뜀 (개별 보고서 시트만 파싱)
            if sh_name in consumed_sheets:
                continue  # 새 양식(정보/매출정보/이력)으로 이미 처리됨
            ws = wb[sh_name]
            try:
                parsed = _parse_visit_report_sheet(ws, fname)
            except Exception as e:
                errors.append(f"{fname}/{sh_name}: {e}")
                continue
            if not parsed:
                skipped += 1
                errors.append(f"{fname}/{sh_name}: 양식을 인식하지 못해 건너뛰었습니다 (시트 이름이 '매장명_정보' / '매장명_이력' 형식인지 확인해주세요)")
                continue
            try:
                raw_xlsx_b64 = _extract_single_sheet_xlsx_b64(ws, raw_bytes=raw_file_bytes, debug_errors=errors)
            except Exception as e:
                raw_xlsx_b64 = ''
                errors.append(f"{fname}/{sh_name} 서식 저장 실패: {e}")
            existing = conn.execute(
                "SELECT id FROM store_visit_report WHERE visit_date=? AND store_name=?",
                (parsed['visit_date'], parsed['store_name'])).fetchone()
            content_json = json.dumps(parsed['content'], ensure_ascii=False)
            request_json = json.dumps(parsed['requests'], ensure_ascii=False)
            raw_grid_json = json.dumps(parsed.get('raw_grid', []), ensure_ascii=False, default=str)
            merged_cells_json = json.dumps(parsed.get('merged_cells', []), ensure_ascii=False)
            sheet_title = parsed.get('sheet_title', '')
            if existing:
                conn.execute("""UPDATE store_visit_report SET
                    brand=?, region=?, manager=?, author=?, store_rank=?, staff_info=?, store_size=?,
                    content_json=?, request_json=?, followup_text=?, source_filename=?, uploaded_at=?,
                    raw_grid_json=?, merged_cells_json=?, sheet_title=?, raw_xlsx_b64=?
                    WHERE id=?""",
                    (parsed['brand'], parsed['region'], parsed['manager'], parsed['author'],
                     parsed['store_rank'], parsed['staff_info'], parsed['store_size'],
                     content_json, request_json, parsed['followup_text'], parsed['source_filename'],
                     now_str, raw_grid_json, merged_cells_json, sheet_title, raw_xlsx_b64, existing[0]))
                updated += 1
            else:
                conn.execute("""INSERT INTO store_visit_report
                    (visit_date, store_name, brand, region, manager, author, store_rank,
                     staff_info, store_size, content_json, request_json, followup_text,
                     source_filename, uploaded_at, raw_grid_json, merged_cells_json, sheet_title, raw_xlsx_b64)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (parsed['visit_date'], parsed['store_name'], parsed['brand'], parsed['region'],
                     parsed['manager'], parsed['author'], parsed['store_rank'], parsed['staff_info'],
                     parsed['store_size'], content_json, request_json, parsed['followup_text'],
                     parsed['source_filename'], now_str, raw_grid_json, merged_cells_json, sheet_title,
                     raw_xlsx_b64))
                inserted += 1

            # 수정5: 업로드된 보고서도 새 누적 방문이력(store_visit_log)에 함께 반영 —
            # 방문목적/면담자/완료예정일/진행상태/활동비는 업로드 양식엔 없던 정보라 비워두고
            # 추후 화면에서 직접 보완할 수 있게 한다.
            report_id = existing[0] if existing else conn.execute(
                "SELECT id FROM store_visit_report WHERE visit_date=? AND store_name=?",
                (parsed['visit_date'], parsed['store_name'])).fetchone()[0]
            _upsert_visit_log(conn, store_name=parsed['store_name'], visit_date=parsed['visit_date'],
                               our_content=_format_our_content(parsed['content'], parsed['requests']),
                               competitor_trend=parsed.get('competitor_text', ''),
                               action_item=parsed.get('action_text', ''),
                               manager=parsed['manager'], author=parsed['author'],
                               source='upload', source_report_id=report_id)

    for f in files:
        fname = f.filename or ''
        data = f.read()
        try:
            if fname.lower().endswith('.zip'):
                import zipfile
                with zipfile.ZipFile(io.BytesIO(data)) as z:
                    for inner_name in z.namelist():
                        if not inner_name.lower().endswith(('.xlsx', '.xls')):
                            continue
                        inner_data = z.read(inner_name)
                        try:
                            wb = openpyxl.load_workbook(io.BytesIO(inner_data), data_only=True)
                            _process_workbook(wb, inner_name, raw_file_bytes=inner_data)
                        except Exception as e:
                            errors.append(f"{inner_name}: {e}")
            else:
                wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
                _process_workbook(wb, fname, raw_file_bytes=data)
        except Exception as e:
            errors.append(f"{fname}: {e}")

    conn.commit(); conn.close()
    return jsonify({'ok': True, 'inserted': inserted, 'updated': updated, 'skipped': skipped,
                     'errors': errors[:30]})


@app.route("/api/visit-report/list")
@login_required
def api_visit_report_list():
    """방문 보고서 목록 조회 — 날짜별/매장별 필터, 정렬, 키워드 검색 지원.

    수정(2026-11): store_visit_log(업로드분 + 보고서작성 수동 입력분 + 과거 마이그레이션분을 모두
    포함하는 단일 누적 테이블)을 기준으로 조회하도록 변경했다. 예전에는 store_visit_report만 조회해서
    "보고서작성" 화면에서 저장한 기록이 날짜별 보기·매장별 누적 현황 어디에도 나타나지 않는 문제가
    있었다 (저장은 되는데 목록에 안 보여서 "저장이 안 된 것 같다"는 증상으로 이어짐). brand/region/
    직원현황/매장규모처럼 store_visit_log에 없는 필드는 업로드 출처면 원본 store_visit_report에서,
    그 외에는 판매처관리(branches)·매장현황(store_profile)에서 보조로 가져온다."""
    store = request.args.get('store', '').strip()
    brand = request.args.get('brand', '').strip()
    date_from = request.args.get('date_from', '').strip()
    date_to = request.args.get('date_to', '').strip()
    keyword = request.args.get('keyword', '').strip()   # 수정: 보고서 전체 내용 키워드 검색
    group_by = request.args.get('group_by', 'date')  # 'date' or 'store'

    conn = get_db()
    q = """SELECT
             l.id, l.store_name, l.visit_date, l.manager, l.author, l.purpose, l.contact_person,
             l.our_content, l.competitor_trend, l.action_item, l.due_date, l.status,
             l.expense_type, l.expense_amount, l.expense_note, l.source, l.source_report_id,
             COALESCE(NULLIF(sr.brand, ''),
               (SELECT r2.brand FROM store_visit_report r2
                  WHERE r2.store_name = l.store_name AND r2.brand != ''
                  ORDER BY r2.visit_date DESC LIMIT 1), '') AS brand,
             COALESCE(NULLIF(sr.region, ''), b.region, '') AS region,
             COALESCE(sr.store_rank, '') AS store_rank,
             COALESCE(NULLIF(sr.staff_info, ''), sp.staff_status, '') AS staff_info,
             COALESCE(NULLIF(sr.store_size, ''), sp.store_status, '') AS store_size
           FROM store_visit_log l
           LEFT JOIN store_visit_report sr ON sr.id = l.source_report_id
           LEFT JOIN branches b ON b.name = l.store_name
           LEFT JOIN store_profile sp ON sp.store_name = l.store_name
           WHERE 1=1"""
    params = []
    if store: q += " AND l.store_name LIKE ?"; params.append(f"%{store}%")
    if date_from: q += " AND l.visit_date>=?"; params.append(date_from)
    if date_to: q += " AND l.visit_date<=?"; params.append(date_to)
    if keyword:
        # 매장명/담당자/작성자/자사 주요내용/타사 동향/조치사항 전체에서 검색
        q += """ AND (
            l.store_name LIKE ? OR l.manager LIKE ? OR l.author LIKE ?
            OR l.our_content LIKE ? OR l.competitor_trend LIKE ? OR l.action_item LIKE ?
        )"""
        kw = f"%{keyword}%"
        params += [kw, kw, kw, kw, kw, kw]
    q += " ORDER BY l.visit_date DESC, l.id DESC" if group_by == 'date' else " ORDER BY l.store_name, l.visit_date DESC"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()

    for r in rows:
        r['staff_info'] = _staff_status_display_text(r.get('staff_info'))
        content = _parse_our_content_categories(r.get('our_content'))
        r['content'], r['requests'] = _split_out_requests(content)
        r['followup_text'] = r.get('competitor_trend') or ''
        # 수정: 검색어가 어떤 항목에 매치됐는지 프론트에서 하이라이트/미리보기용으로 표시
        if keyword:
            r['keyword_match'] = _find_keyword_context(r, keyword)

    # 수정사항2: "관악"을 검색했는데 다른 매장의 방문 내용 중에 "관악점"이 언급됐다는 이유만으로
    # (예: 송도점 보고서에 "관악점은 ~" 이라는 메모) 엉뚱한 매장까지 결과에 섞여 나오던 문제 —
    # 매장명 자체가 검색어를 포함하는 매장이 하나라도 있으면, 그 매장들만 결과로 좁혀서
    # "매장명 검색"을 우선한다. 매장명에 안 걸리는 경우에만(순수 내용 검색) 기존처럼 전체에서 보여준다.
    if keyword and any(keyword.lower() in (r.get('store_name') or '').lower() for r in rows):
        rows = [r for r in rows if keyword.lower() in (r.get('store_name') or '').lower()]

    if brand:
        rows = [r for r in rows if r.get('brand') == brand]

    return jsonify(rows)


def _find_keyword_context(report, keyword):
    """검색어가 매치된 위치와 주변 문맥(스니펫)을 찾아 반환 — 검색 결과 미리보기용"""
    kw_lower = keyword.lower()
    fields_to_check = [
        ('매장명', report.get('store_name', '')),
        ('담당자', report.get('manager', '')),
        ('작성자', report.get('author', '')),
        ('직원현황', report.get('staff_info', '')),
        ('매장규모', report.get('store_size', '')),
        ('타사 주요내용', report.get('competitor_trend', '')),
        ('조치사항·후속', report.get('action_item', '')),
    ]
    for cat, texts in (report.get('content') or {}).items():
        fields_to_check.append((f'주요내용({cat})', ' '.join(texts) if isinstance(texts, list) else str(texts)))
    for req in (report.get('requests') or []):
        fields_to_check.append(('요청사항', req))

    for label, text in fields_to_check:
        if text and kw_lower in str(text).lower():
            text = str(text)
            idx = text.lower().find(kw_lower)
            start = max(0, idx - 20)
            end = min(len(text), idx + len(keyword) + 30)
            snippet = ('...' if start > 0 else '') + text[start:end] + ('...' if end < len(text) else '')
            return {'field': label, 'snippet': snippet}
    return {'field': '', 'snippet': ''}


@app.route("/api/visit-report/stores")
@login_required
def api_visit_report_stores():
    """매장별 방문 누적 현황 (요청하신 '매장별 방문현황' 첫 탭 형태 재현)

    주의: store_visit_log가 업로드분+수동 작성분(보고서작성)+과거 마이그레이션분을 모두 포함하는
    단일 소스이므로 이 테이블을 기준으로 집계한다. 예전에는 store_visit_report만 집계해서
    '보고서작성'으로 입력한 수동 방문 기록이 이 목록·방문횟수에 전혀 반영되지 않는 문제가 있었다
    (저장은 되지만 목록에 안 보여서 "저장이 안 된 것 같다"는 증상으로 나타남) — 이번에 수정.
    브랜드(플랫폼) 정보는 store_visit_log에 없으므로 해당 매장의 가장 최근 store_visit_report에서
    보조로 가져온다(없으면 빈 값)."""
    brand = request.args.get('brand', '').strip()
    conn = get_db()
    q = """SELECT
             l.store_name AS store_name,
             COALESCE(b.region, '') AS region,
             (SELECT r.brand FROM store_visit_report r
                WHERE r.store_name = l.store_name AND r.brand != ''
                ORDER BY r.visit_date DESC LIMIT 1) AS brand,
             COUNT(*) AS cnt,
             GROUP_CONCAT(l.visit_date) AS dates,
             MAX(l.visit_date) AS last_date
           FROM store_visit_log l
           LEFT JOIN branches b ON b.name = l.store_name
           GROUP BY l.store_name"""
    try:
        _dedupe_visit_log(conn); conn.commit()
    except Exception:
        pass
    rows = [dict(r) for r in conn.execute(q).fetchall()]
    conn.close()
    for r in rows:
        r['brand'] = r.get('brand') or ''
        dates = sorted((r['dates'] or '').split(','))
        r['dates_list'] = dates
        r['dates'] = ', '.join(d[5:].replace('-', '/') for d in dates if d)
    if brand:
        rows = [r for r in rows if r['brand'] == brand]
    rows.sort(key=lambda r: (-r['cnt'], r['store_name']))
    return jsonify(rows)


@app.route("/api/visit-report/merge-stores", methods=["POST"])
@login_required
def api_visit_report_merge_stores():
    """매장 방문 보고서 '매장별 누적 현황'에서, 표기만 다른 같은 매장(예: '베이비하우스 파주점'과
    '베이비하우스 파주')을 체크박스로 골라 하나로 합친다. body: {store_names: [...], to_name}.
    to_name(유지할 표기)으로 방문 기록(store_visit_log·store_visit_report)을 모두 옮기고,
    매장현황(store_profile)은 유지할 쪽에 빈 값만 다른 표기에서 보완해 채운 뒤, 병합되어 사라지는
    표기들의 행은 지운다 — 병합 후에는 고른 이름 하나만 목록에 남는다."""
    d = request.json or {}
    names = [n.strip() for n in (d.get('store_names') or []) if (n or '').strip()]
    names = list(dict.fromkeys(names))  # 중복 제거, 순서 유지
    to_name = (d.get('to_name') or '').strip()
    if len(names) < 2:
        return jsonify({'ok': False, 'msg': '합칠 매장을 2개 이상 선택해주세요'}), 400
    if not to_name:
        to_name = max(names, key=len)
    if to_name not in names:
        return jsonify({'ok': False, 'msg': '유지할 이름은 선택한 매장 중 하나여야 합니다'}), 400
    from_names = [n for n in names if n != to_name]
    if not from_names:
        return jsonify({'ok': False, 'msg': '합칠 다른 매장이 없습니다'}), 400

    conn = get_db()
    placeholders = ','.join('?' * len(from_names))
    moved_log = conn.execute(
        f"SELECT COUNT(*) FROM store_visit_log WHERE store_name IN ({placeholders})", from_names).fetchone()[0]
    conn.execute(f"UPDATE store_visit_log SET store_name=? WHERE store_name IN ({placeholders})",
                 [to_name] + from_names)
    moved_report = conn.execute(
        f"SELECT COUNT(*) FROM store_visit_report WHERE store_name IN ({placeholders})", from_names).fetchone()[0]
    # store_visit_report는 (visit_date, store_name) UNIQUE라서, 합칠 매장이 같은 날짜에 둘 다
    # 보고서를 올려둔 극히 드문 경우엔 매장명 변경 시 충돌이 날 수 있다 — 그런 날짜만 건너뛴다
    merged_report = 0
    for n in from_names:
        rows = conn.execute("SELECT id, visit_date FROM store_visit_report WHERE store_name=?", (n,)).fetchall()
        for row in rows:
            clash = conn.execute("SELECT 1 FROM store_visit_report WHERE store_name=? AND visit_date=?",
                                  (to_name, row['visit_date'])).fetchone()
            if clash:
                continue
            conn.execute("UPDATE store_visit_report SET store_name=? WHERE id=?", (to_name, row['id']))
            merged_report += 1

    # store_profile — 유지할 쪽에 없는 값만 다른 표기에서 보완해서 채운다 (있는 값은 덮어쓰지 않음)
    to_row = conn.execute("SELECT * FROM store_profile WHERE store_name=?", (to_name,)).fetchone()
    to_row = dict(to_row) if to_row else {}
    for n in from_names:
        row = conn.execute("SELECT * FROM store_profile WHERE store_name=?", (n,)).fetchone()
        if not row:
            continue
        row = dict(row)
        for field in ('staff_status', 'store_status', 'voucher_info'):
            if not (to_row.get(field) or '').strip() and (row.get(field) or '').strip():
                to_row[field] = row[field]
    if to_row or conn.execute(f"SELECT 1 FROM store_profile WHERE store_name IN ({placeholders})", from_names).fetchone():
        now = datetime.now().strftime('%Y-%m-%d %H:%M')
        conn.execute("""INSERT INTO store_profile (store_name, staff_status, store_status, voucher_info, updated_at)
                        VALUES (?,?,?,?,?)
                        ON CONFLICT(store_name) DO UPDATE SET
                        staff_status=excluded.staff_status, store_status=excluded.store_status,
                        voucher_info=excluded.voucher_info, updated_at=excluded.updated_at""",
                     (to_name, to_row.get('staff_status', ''), to_row.get('store_status', ''),
                      to_row.get('voucher_info', ''), now))
    conn.execute(f"DELETE FROM store_profile WHERE store_name IN ({placeholders})", from_names)

    # 수정사항(버그): "매장정보를 합쳤을 때 기존 매장 정보는 살아있도록" — 판매처관리(branches)에
    # 등록된 대표자/연락처/주소 등 기본정보도, 유지할 표기 쪽에 빈 값만 다른 표기에서 보완해서
    # 채운다(있는 값은 절대 덮어쓰지 않음). 합쳐지는 쪽 branches 행 자체는 지우지 않고 그대로
    # 둔다 — 다른 곳에서 그 행을 참조하고 있을 가능성에 대비해 안전하게, 정보만 복사한다.
    BRANCH_INFO_FIELDS = ('ceo', 'ceo_phone', 'store_manager', 'store_manager_phone',
                           'manager', 'phone', 'email', 'address', 'note')
    to_branch = conn.execute("SELECT * FROM branches WHERE name=?", (to_name,)).fetchone()
    if to_branch:
        to_branch = dict(to_branch)
        updates = {}
        for n in from_names:
            fb = conn.execute("SELECT * FROM branches WHERE name=?", (n,)).fetchone()
            if not fb:
                continue
            fb = dict(fb)
            for field in BRANCH_INFO_FIELDS:
                if not (to_branch.get(field) or '').strip() and (fb.get(field) or '').strip():
                    to_branch[field] = fb[field]
                    updates[field] = fb[field]
        if updates:
            set_clause = ', '.join(f"{f}=?" for f in updates)
            conn.execute(f"UPDATE branches SET {set_clause} WHERE name=?",
                         list(updates.values()) + [to_name])

    conn.commit(); conn.close()
    return jsonify({'ok': True, 'to': to_name, 'from': from_names,
                     'moved_log': moved_log, 'moved_report': merged_report})


@app.route("/api/visit-report/cleanup-format", methods=["POST"])
@login_required
def api_visit_report_cleanup_format():
    """수정사항: 기존에 저장된 방문이력(자사 주요내용/타사 주요내용)을 전부 새 고정 형식으로
    한 번에 자동 변환한다 — [카테고리]/*브랜드*/ - 설명 구조로 정리하고, 실제로 언급 없는
    카테고리(예: 빈 [아기침대])는 만들지 않는다. _reformat_visit_content_clean은 멱등적이라
    여러 번 눌러도 안전하다. body: {store_name}(선택 — 특정 매장만, 없으면 전체)."""
    d = request.json or {}
    store_name = (d.get('store_name') or '').strip()
    conn = get_db()
    if store_name:
        rows = conn.execute(
            "SELECT id, our_content, competitor_trend FROM store_visit_log WHERE store_name=?",
            (store_name,)).fetchall()
    else:
        rows = conn.execute(
            "SELECT id, our_content, competitor_trend FROM store_visit_log").fetchall()
    updated = 0
    for r in rows:
        new_our, new_comp = _rebalance_visit_pair(r['our_content'] or '', r['competitor_trend'] or '')
        if new_our != (r['our_content'] or '') or new_comp != (r['competitor_trend'] or ''):
            conn.execute("UPDATE store_visit_log SET our_content=?, competitor_trend=? WHERE id=?",
                         (new_our, new_comp, r['id']))
            updated += 1
    removed = _dedupe_visit_log(conn, store_name or None)
    conn.commit(); conn.close()
    return jsonify({'ok': True, 'checked': len(rows), 'updated': updated, 'removed': removed})


@app.route("/api/visit-report/unmatched-stores")
@login_required
def api_visit_report_unmatched_stores():
    """방문 기록은 있는데 판매실적과 연결되지 않는 매장 목록 + 비슷한 판매처 후보 — 데이터가 반영 안 되는 매장 점검용."""
    import difflib
    conn = get_db()
    sellers = [r[0] for r in conn.execute("SELECT DISTINCT real_seller FROM sales_data WHERE real_seller!=''").fetchall()]
    out = []
    for r in conn.execute("SELECT DISTINCT store_name FROM store_visit_log WHERE store_name!=''").fetchall():
        nm = r[0]
        resolved = _resolve_sales_store_name(conn, nm)
        if resolved in sellers:
            continue
        sugg = sorted(sellers, key=lambda x: -difflib.SequenceMatcher(None, _store_match_key(nm), _store_match_key(x)).ratio())[:5]
        out.append({'store_name': nm, 'suggestions': sugg})
    conn.close()
    return jsonify({'ok': True, 'stores': out})


@app.route("/api/visit-report/store-alias", methods=["POST"])
@login_required
def api_visit_report_store_alias():
    """방문 보고서 매장명 ↔ 판매실적 매장명을 수동으로 연결한다. body: {store_name, sales_name}."""
    d = request.json or {}
    nm = (d.get('store_name') or '').strip(); sn = (d.get('sales_name') or '').strip()
    if not nm or not sn:
        return jsonify({'ok': False, 'msg': '매장명과 판매처명이 필요합니다'}), 400
    conn = get_db()
    conn.execute("""INSERT INTO visit_store_alias (store_name, sales_name) VALUES (?,?)
                    ON CONFLICT(store_name) DO UPDATE SET sales_name=excluded.sales_name""", (nm, sn))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/visit-report/store-card")
@login_required
def api_visit_report_store_card():
    """매장정보 카드(수정사항1~3) — 판매처관리·판매실적·방문이력에서 실시간으로 계산한 값 전체 반환.
    화면 상세보기와 엑셀 다운로드 양쪽에서 이 데이터를 그대로 쓴다."""
    store = request.args.get('store', '').strip()
    year = request.args.get('year', type=int) or datetime.now().year
    if not store:
        return jsonify({'ok': False, 'msg': '매장명이 필요합니다'}), 400
    author_name = (session.get('user') or {}).get('name', '')
    data = _build_store_card_data(store, year=year, author_name=author_name)
    data['ok'] = True
    return jsonify(data)


@app.route("/api/store-profile/save", methods=["POST"])
@login_required
def api_store_profile_save():
    """매장현황(직원현황/매장현황/지역상품권) 자유 텍스트 저장 — 현우가 직접 관리 (수정사항3)"""
    d = request.json or {}
    store_name = (d.get('store_name') or '').strip()
    if not store_name:
        return jsonify({'ok': False, 'msg': '매장명이 필요합니다'}), 400
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M')
    updated_by = (session.get('user') or {}).get('name', '')
    conn = get_db()
    conn.execute("""INSERT INTO store_profile (store_name, staff_status, store_status, voucher_info, updated_by, updated_at)
        VALUES (?,?,?,?,?,?)
        ON CONFLICT(store_name) DO UPDATE SET
            staff_status=excluded.staff_status, store_status=excluded.store_status,
            voucher_info=excluded.voucher_info, updated_by=excluded.updated_by, updated_at=excluded.updated_at""",
        (store_name, d.get('staff_status', ''), d.get('store_status', ''), d.get('voucher_info', ''),
         updated_by, now_str))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/visit-log/polish-preview", methods=["POST"])
@login_required
def api_visit_log_polish_preview():
    """'변환' 버튼 (수정사항6) — 자사 주요내용/타사 동향/조치사항·후속을 영업전문가 문체로
    미리 다듬어서 돌려준다. DB에는 아무것도 쓰지 않는 순수 미리보기 endpoint이며,
    사용자가 결과를 확인/수정한 뒤 '저장'을 눌러야 실제로 저장된다."""
    d = request.json or {}
    our_content, competitor_trend, action_item = _polish_visit_text(
        d.get('our_content', ''), d.get('competitor_trend', ''), d.get('action_item', ''))
    return jsonify({'ok': True, 'our_content': our_content,
                     'competitor_trend': competitor_trend, 'action_item': action_item})


@app.route("/api/visit-log/save", methods=["POST"])
@login_required
def api_visit_log_save():
    """보고서작성 폼 저장 (수정사항5) — 매장 방문이력 수동 입력. id가 있으면 수정, 없으면 신규 등록."""
    d = request.json or {}
    store_name = (d.get('store_name') or '').strip()
    visit_date = (d.get('visit_date') or '').strip()
    if not store_name or not visit_date:
        return jsonify({'ok': False, 'msg': '매장명과 방문일은 필수입니다'}), 400

    log_id = d.get('id')
    manager_name = (session.get('user') or {}).get('name', '')
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M')
    try:
        expense_amount = int(d.get('expense_amount') or 0)
    except Exception:
        expense_amount = 0

    conn = get_db()
    if log_id:
        existing = conn.execute("SELECT id FROM store_visit_log WHERE id=?", (log_id,)).fetchone()
        if not existing:
            conn.close()
            return jsonify({'ok': False, 'msg': '해당 방문이력을 찾을 수 없습니다'}), 404
        conn.execute("""UPDATE store_visit_log SET
            store_name=?, visit_date=?, purpose=?, contact_person=?, our_content=?, competitor_trend=?,
            action_item=?, due_date=?, status=?, expense_type=?, expense_amount=?, expense_note=?, updated_at=?,
            store_trend=?
            WHERE id=?""",
            (store_name, visit_date, d.get('purpose',''), d.get('contact_person',''),
             *_rebalance_visit_pair(d.get('our_content',''), d.get('competitor_trend','')), d.get('action_item',''), d.get('due_date',''), d.get('status',''),
             d.get('expense_type',''), expense_amount, d.get('expense_note',''), now_str,
             d.get('store_trend',''), log_id))
        _dedupe_visit_log(conn, store_name)
        conn.commit(); conn.close()
        return jsonify({'ok': True, 'id': log_id})
    else:
        branch = conn.execute("SELECT manager FROM branches WHERE name=?", (store_name,)).fetchone()
        manager_field = branch[0] if branch else manager_name
        # 수정사항6: 다듬기는 이제 '변환' 버튼(/api/visit-log/polish-preview)에서 사용자가
        # 직접 확인 후 저장하는 방식으로 바뀌었으므로, 저장 시점에는 기본적으로 다시 다듬지 않는다.
        # polish=true를 명시적으로 보낸 경우에만(예: 변환 단계를 건너뛴 구버전 호출 호환) 다듬는다.
        our_content, competitor_trend, action_item = d.get('our_content',''), d.get('competitor_trend',''), d.get('action_item','')
        if d.get('polish', False):
            our_content, competitor_trend, action_item = _polish_visit_text(our_content, competitor_trend, action_item)
        new_id = _upsert_visit_log(conn, store_name=store_name, visit_date=visit_date,
                                    purpose=d.get('purpose',''), contact_person=d.get('contact_person',''),
                                    our_content=our_content, competitor_trend=competitor_trend,
                                    action_item=action_item, due_date=d.get('due_date',''),
                                    status=d.get('status',''), expense_type=d.get('expense_type',''),
                                    expense_amount=expense_amount, expense_note=d.get('expense_note',''),
                                    manager=manager_field, author=manager_name, source='manual',
                                    store_trend=d.get('store_trend',''))
        _dedupe_visit_log(conn, store_name)
        conn.commit(); conn.close()
        return jsonify({'ok': True, 'id': new_id})


@app.route("/api/visit-log/<int:log_id>", methods=["DELETE"])
@login_required
def api_visit_log_delete(log_id):
    conn = get_db()
    conn.execute("DELETE FROM store_visit_log WHERE id=?", (log_id,))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/visit-log/<int:log_id>")
@login_required
def api_visit_log_get(log_id):
    conn = get_db()
    row = conn.execute("SELECT * FROM store_visit_log WHERE id=?", (log_id,)).fetchone()
    conn.close()
    if not row:
        return jsonify({'ok': False, 'msg': '찾을 수 없습니다'}), 404
    return jsonify({'ok': True, **dict(row)})


@app.route("/api/visit-log/purpose-options")
@login_required
def api_visit_log_purpose_options():
    """보고서작성 폼의 드롭다운 목록(방문목적/진행상태/활동비구분)"""
    return jsonify({'ok': True, 'purpose': _VISIT_PURPOSE_LIST, 'status': _VISIT_STATUS_LIST,
                     'expense_type': _VISIT_EXPENSE_TYPE_LIST})


@app.route("/api/visit-report/<int:rid>")
@login_required
def api_visit_report_detail(rid):
    """방문 보고서 상세 조회 — 날짜별 보기 카드를 클릭했을 때. 목록(api_visit_report_list)과
    동일하게 store_visit_log 기준으로 조회한다 (id가 store_visit_log.id)."""
    conn = get_db()
    row = conn.execute("""
        SELECT
          l.id, l.store_name, l.visit_date, l.manager, l.author, l.purpose, l.contact_person,
          l.our_content, l.competitor_trend, l.action_item, l.due_date, l.status,
          l.expense_type, l.expense_amount, l.expense_note, l.source, l.source_report_id,
          COALESCE(NULLIF(sr.brand, ''),
            (SELECT r2.brand FROM store_visit_report r2
               WHERE r2.store_name = l.store_name AND r2.brand != ''
               ORDER BY r2.visit_date DESC LIMIT 1), '') AS brand,
          COALESCE(NULLIF(sr.region, ''), b.region, '') AS region,
          COALESCE(sr.store_rank, '') AS store_rank,
          COALESCE(NULLIF(sr.staff_info, ''), sp.staff_status, '') AS staff_info,
          COALESCE(NULLIF(sr.store_size, ''), sp.store_status, '') AS store_size
        FROM store_visit_log l
        LEFT JOIN store_visit_report sr ON sr.id = l.source_report_id
        LEFT JOIN branches b ON b.name = l.store_name
        LEFT JOIN store_profile sp ON sp.store_name = l.store_name
        WHERE l.id=?""", (rid,)).fetchone()
    conn.close()
    if not row:
        return jsonify({'ok': False, 'msg': '찾을 수 없습니다'}), 404
    r = dict(row)
    r['staff_info'] = _staff_status_display_text(r.get('staff_info'))
    content = _parse_our_content_categories(r.get('our_content'))
    r['content'], r['requests'] = _split_out_requests(content)
    r['followup_text'] = r.get('competitor_trend') or ''
    return jsonify(r)


@app.route("/api/visit-report/<int:rid>", methods=["DELETE"])
@login_required
def api_visit_report_delete(rid):
    """날짜별 보기 카드 삭제 — store_visit_log.id 기준 (id가 upload 출처면 원본
    store_visit_report도 함께 지워 '매장별 누적 현황'에 고아 레코드가 남지 않게 한다)."""
    conn = get_db()
    row = conn.execute("SELECT source_report_id FROM store_visit_log WHERE id=?", (rid,)).fetchone()
    conn.execute("DELETE FROM store_visit_log WHERE id=?", (rid,))
    if row and row[0]:
        conn.execute("DELETE FROM store_visit_report WHERE id=?", (row[0],))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/visit-report/brands")
@login_required
def api_visit_report_brands():
    conn = get_db()
    rows = conn.execute("SELECT DISTINCT brand FROM store_visit_report WHERE brand!='' ORDER BY brand").fetchall()
    conn.close()
    return jsonify([r[0] for r in rows])


def _write_dashboard_sheet(ws, rows, FNAME, mf, bdr, ctr, left):
    """매장 방문 현황 대시보드 시트 — 옅은 회색 헤더, A열 여백의 심플한 디자인"""
    from openpyxl.styles import Font, Alignment
    from openpyxl.utils import get_column_letter

    # 브랜드별로 매장 그룹핑 + 매장별 방문 집계
    by_brand_store = {}
    for r in rows:
        brand = r['brand'] or '기타'
        key = (brand, r['store_name'])
        if key not in by_brand_store:
            by_brand_store[key] = {'dates': [], 'sheet_tabs': []}
        by_brand_store[key]['dates'].append(r['visit_date'])
        by_brand_store[key]['sheet_tabs'].append(r.get('sheet_title') or f"{r['store_name']}_{r['visit_date'][5:].replace('-','')}")

    brands = sorted(set(b for b, s in by_brand_store.keys()))
    HEADER_GRAY = 'F3F4F6'  # 옅은 회색 헤더 (진한 파란색 대신 절제된 톤)

    # A열은 여백(spacer)로 비워두고 B열부터 시작
    ws.column_dimensions['A'].width = 2

    ri = 1
    for brand in brands:
        stores_in_brand = [(s, v) for (b, s), v in by_brand_store.items() if b == brand]
        stores_in_brand.sort(key=lambda x: -len(x[1]['dates']))

        ws.merge_cells(f'B{ri}:F{ri}')
        c = ws.cell(row=ri, column=2, value=f"{brand} 매장별 방문 현황")
        c.font = Font(bold=True, size=13, name=FNAME, color='1F2937'); c.alignment = left
        ws.row_dimensions[ri].height = 26
        ri += 1

        headers = ['No.', '매장명', '방문 횟수', '방문일', '시트 탭']
        for ci, h in enumerate(headers, 2):
            c = ws.cell(row=ri, column=ci, value=h)
            c.font = Font(bold=True, size=9, name=FNAME, color='374151'); c.fill = mf(HEADER_GRAY); c.border = bdr; c.alignment = ctr
        ws.row_dimensions[ri].height = 20
        ri += 1

        for i, (store_name, v) in enumerate(stores_in_brand, 1):
            dates_sorted = sorted(v['dates'])
            dates_str = ', '.join(d[5:].replace('-', '/') for d in dates_sorted)
            tabs_str = ', '.join(v['sheet_tabs'])
            row_vals = [i, store_name, f"{len(v['dates'])}회", dates_str, tabs_str]
            for ci, val in enumerate(row_vals, 2):
                c = ws.cell(row=ri, column=ci, value=val)
                c.font = Font(size=9, name=FNAME, color='1F2937')
                c.border = bdr
                c.alignment = ctr if ci in (2,4) else left
            ws.row_dimensions[ri].height = 16
            ri += 1
        ri += 2  # 브랜드 간 여백

    for ci, w in zip(range(2,7), [6, 22, 10, 26, 46]):
        ws.column_dimensions[get_column_letter(ci)].width = w


def _write_raw_grid_sheet(ws, raw_grid, merged_cells, FNAME):
    """원본 업로드 파일의 셀 값·병합구조를 최대한 그대로 재현 (원본 그대로 보기용)"""
    from openpyxl.styles import Font, Alignment, PatternFill
    if not raw_grid:
        ws.cell(row=1, column=1, value='원본 데이터가 없습니다')
        return
    for ri, row in enumerate(raw_grid, 1):
        for ci, val in enumerate(row, 1):
            if val is None: continue
            c = ws.cell(row=ri, column=ci, value=val)
            c.font = Font(size=9, name=FNAME)
            c.alignment = Alignment(vertical='top', wrap_text=True)
    for mc in (merged_cells or []):
        try: ws.merge_cells(mc)
        except Exception: pass
    # 첫 행(타이틀), 섹션 헤더(예: "1. 기본 정보")는 굵게 강조
    for ri, row in enumerate(raw_grid[:3], 1):
        for ci in range(1, len(row)+1):
            c = ws.cell(row=ri, column=ci)
            if c.value:
                c.font = Font(bold=True, size=12 if ri==1 else 10, name=FNAME, color='1F2937')
    for ri, row in enumerate(raw_grid, 1):
        v = row[1] if len(row) > 1 else None
        if v and isinstance(v, str) and _re_visit.match(r'^\d\.\s', v):
            for ci in range(1, len(row)+1):
                c = ws.cell(row=ri, column=ci)
                c.font = Font(bold=True, size=10, name=FNAME, color='2563EB')
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 16
    for col_letter in ['C','D','E','F']:
        ws.column_dimensions[col_letter].width = 22


@app.route("/api/export/xlsx/visit-report")
@login_required
def api_export_visit_report_xlsx():
    """방문 보고서 엑셀 다운로드 — 브랜드별 대시보드 요약 + 원본 그대로의 상세 시트 구성"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

    store = request.args.get('store', '').strip()
    date_from = request.args.get('date_from', '').strip()
    date_to = request.args.get('date_to', '').strip()

    conn = get_db()
    q = "SELECT * FROM store_visit_report WHERE 1=1"
    params = []
    if store: q += " AND store_name LIKE ?"; params.append(f"%{store}%")
    if date_from: q += " AND visit_date>=?"; params.append(date_from)
    if date_to: q += " AND visit_date<=?"; params.append(date_to)
    q += " ORDER BY brand, visit_date"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()

    if not rows:
        return jsonify({'ok': False, 'msg': '조건에 맞는 방문 보고서가 없습니다'}), 404

    FNAME = '맑은 고딕'
    def mf(h): return PatternFill("solid", fgColor=h)
    thin = Side(style='thin', color='E5E7EB')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='top', wrap_text=True)

    wb = openpyxl.Workbook()

    # 1번 시트: 브랜드별 방문현황 대시보드 (스크린샷 스타일)
    ws_dash = wb.active; ws_dash.title = '매장별_방문현황'
    _write_dashboard_sheet(ws_dash, rows, FNAME, mf, bdr, ctr, left)

    # 이후 시트: 각 방문건을 원본 그대로(서식까지) 재현
    used_names = set()
    for r in rows:
        base_name = f"{r['visit_date'][5:].replace('-','')}_{r['store_name']}"[:28]
        sheet_name = base_name
        suffix = 1
        while sheet_name in used_names:
            sheet_name = f"{base_name}_{suffix}"[:31]
            suffix += 1
        used_names.add(sheet_name)
        ws = wb.create_sheet(title=sheet_name)

        raw_xlsx_b64 = r.get('raw_xlsx_b64')
        if raw_xlsx_b64:
            try:
                import base64
                src_bytes = base64.b64decode(raw_xlsx_b64)
                src_wb = _load_workbook_resilient(src_bytes)
                if src_wb is None: raise ValueError("원본 로드 실패")
                src_ws = src_wb[src_wb.sheetnames[0]]
                # 수식이 다른 시트를 참조하는 경우 그대로 복사하면 #VALUE!/#REF!가 나므로
                # 계산된 결과값(data_only)을 함께 읽어서 값은 그쪽 것을 사용한다
                value_ws = None
                try:
                    value_wb = _load_workbook_resilient(src_bytes, data_only=True)
                    if value_wb is not None:
                        value_ws = value_wb[value_wb.sheetnames[0]]
                except Exception:
                    pass
                _copy_sheet_with_style(src_ws, ws, value_ws=value_ws)
                continue
            except Exception:
                pass
        # 서식 원본이 없는 구버전 데이터 — 값만이라도 표시
        try:
            raw_grid = json.loads(r.get('raw_grid_json') or '[]')
            merged_cells = json.loads(r.get('merged_cells_json') or '[]')
        except Exception:
            raw_grid, merged_cells = [], []
        if raw_grid:
            _write_raw_grid_sheet(ws, raw_grid, merged_cells, FNAME)
        else:
            ws.cell(row=1, column=1, value=f"{r['store_name']} — {r['visit_date']}").font = Font(bold=True, size=12, name=FNAME)
            ws.cell(row=3, column=1, value='원본 데이터가 저장되지 않은 보고서입니다. 다시 업로드해주세요.').font = Font(size=9, name=FNAME, color='9CA3AF')

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = f"방문보고서_{store or '전체'}_{date_from or ''}~{date_to or ''}.xlsx"
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=fname)


_VISIT_PURPOSE_LIST = ['정기방문', '행사·프로모션', '신제품 안내', '재고·발주', '클레임 대응', '교육', '기타']
_VISIT_STATUS_LIST = ['진행중', '완료', '보류', '해당없음']
_VISIT_EXPENSE_TYPE_LIST = ['식사', '회식', '간식·음료', '기타(매장 접대)']


def _write_store_info_sheet(wb, ws, data, FNAME):
    """매장정보 카드 시트(1번 탭) — 기본 정보 / 매장 현황 / 자사입점브랜드 / 방문·영업활동비
    요약만 다룬다. 매출 상세(브랜드별 매출 비율·월별/브랜드별 매출액 상세·연도별 비교)는
    '_매출정보' 시트로 분리했다(수정사항: 탭 구분을 기본정보/매출정보/이력 3개로)."""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.styles.colors import Color
    from openpyxl.utils import get_column_letter

    BORDER_C = 'FFE2E8F0'  # 수정(점선 버그): 6자리 RGB 문자열은 openpyxl이 알파값 00(완전 투명)으로
    # 채워 실제 엑셀에서는 테두리가 안 보이는 버그가 있었다 — 8자리 ARGB(FF=불투명)로 명시.
    SECTION_BG = Color(theme=0, tint=-0.049989318521683403)  # 흰색, 배경1, 5% 더 어둡게

    def mf(h): return PatternFill("solid", fgColor=h)
    def mf_section(): return PatternFill("solid", fgColor=SECTION_BG)
    thin = Side(style='thin', color=BORDER_C)
    # 수정사항(점선): 사용자가 직접 다듬은 최종본에서 확인된 스타일 = 'hair'(가장 촘촘한 점선).
    dot = Side(style='hair', color=Color(auto=True))
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    bdr_dot = Border(left=dot, right=dot, top=dot, bottom=dot)
    ctr  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    left_top = Alignment(horizontal='left', vertical='top', wrap_text=True)
    f_title = Font(name=FNAME, size=18, bold=True)
    f_section = Font(name=FNAME, size=12, bold=True)
    f_subhdr = Font(name=FNAME, size=10, bold=True)
    f_label = Font(name=FNAME, size=10, bold=True)
    f_value = Font(name=FNAME, size=10)
    f_value_b = Font(name=FNAME, size=10.5, bold=True)
    f_note = Font(name=FNAME, size=9, italic=True)

    for col, w in [('A', 2), ('B', 10), ('C', 9), ('D', 11), ('E', 10), ('F', 10), ('G', 11),
                   ('H', 11), ('I', 11), ('J', 10), ('K', 8), ('L', 14), ('M', 8), ('N', 15),
                   ('O', 8), ('P', 8), ('Q', 2)]:
        ws.column_dimensions[col].width = w

    def band(rng, text, font, fill=None, align=ctr, height=None, border=None):
        ws.merge_cells(rng)
        c0 = rng.split(':')[0]
        ws[c0] = text
        use_fill = fill if fill is not None else mf('FFFFFF')
        use_border = border if border is not None else bdr
        for row in ws[rng]:
            for cell in row:
                cell.font = font; cell.fill = use_fill; cell.border = use_border; cell.alignment = align
        if height:
            r0 = int(''.join(ch for ch in c0 if ch.isdigit()))
            ws.row_dimensions[r0].height = height

    def spacer(row, height=8):
        ws.row_dimensions[row].height = height

    def fit_row(row, items, min_h=19):
        """수정사항: 특이사항 등 긴 글이 잘리지 않도록 행 높이를 글자 수에 딱 맞게 늘린다.
        items = [(텍스트, 시작열번호, 끝열번호), ...] — 병합 칸 너비 합 기준으로 줄 수를 추정."""
        need = 1
        for text, c_from, c_to in items:
            w = sum((ws.column_dimensions[get_column_letter(ci)].width or 8.43) for ci in range(c_from, c_to + 1))
            usable = max(w - 1.5, 3)
            n = 0
            for line in str(text or '').split('\n'):
                lw = sum(2 if ord(ch) > 0x2E7F else 1 for ch in line)
                n += max(1, -(-lw // usable))
            need = max(need, n)
        h = max(min_h, min(13 * need + 6, 409))
        cur_h = ws.row_dimensions[row].height or 0
        if h > cur_h:
            ws.row_dimensions[row].height = h

    def label_value(label_rng, label_text, value_rng, value, bold_value=False, number_format=None):
        band(label_rng, label_text, f_label, align=left, border=bdr_dot)
        ws.merge_cells(value_rng)
        c0 = value_rng.split(':')[0]
        ws[c0] = value
        if number_format:
            ws[c0].number_format = number_format
        for row in ws[value_rng]:
            for cell in row:
                cell.font = f_value_b if bold_value else f_value
                cell.fill = mf('FFFFFF'); cell.border = bdr_dot; cell.alignment = left

    # ── 제목 ──
    band('B1:Q2', '오프라인 매장 정보', f_title, mf_section())
    ws.row_dimensions[1].height = 22; ws.row_dimensions[2].height = 22
    spacer(3, 8)

    # ── 1. 기본 정보 ──
    band('B4:Q4', '1. 기본 정보', f_section, mf_section(), align=left, height=22)
    today = datetime.now().strftime('%Y-%m-%d')
    store_label = f"{data['store_name']}  ({data['store_rank']})" if data['store_rank'] else data['store_name']
    label_value('B5:C5', '최종 수정일', 'D5:H5', today)
    label_value('I5:J5', '최근 방문일', 'K5:Q5', data['latest_visit'] or '방문 기록 없음')
    label_value('B6:C6', '매장명', 'D6:H6', store_label, bold_value=True)
    label_value('I6:J6', '지역', 'K6:Q6', data['region'] or '—')
    label_value('B7:C7', '담당자', 'D7:H7', data['manager'] or '—')
    label_value('I7:J7', '작성자', 'K7:Q7', data['author'] or '—')
    label_value('B8:C8', f"엔픽스 {str(data['year'])[2:]}' 누적 매출", 'D8:H8', data['year_total'],
                bold_value=True, number_format='#,##0"원"')
    label_value('I8:J8', '엔픽스 월 평균 매출', 'K8:Q8', round(data['monthly_avg']),
                bold_value=True, number_format='#,##0"원"')
    for r in (5, 6, 7, 8):
        ws.row_dimensions[r].height = 19
    spacer(9, 8)

    # ── 2. 매장 현황 (수정사항1: 직원현황은 직함/인원/이름/특이사항 표로, 매장현황은
    #    줄 단위로, 지역상품권 관련은 구분/상세 두 칸으로 나눠 — 현우가 직접 다듬은
    #    엑셀 양식과 동일한 구조로 맞춘다. 행 수는 데이터에 맞춰 늘어난다) ──
    section2_row = 10
    band(f'B{section2_row}:Q{section2_row}', '2. 매장 현황', f_section, mf_section(), align=left, height=22)
    cur = section2_row + 1

    # 직원현황 — 직함/인원/이름/특이사항 (한 직함에 여러 명이면 이름·특이사항 칸을 더 늘림)
    # 수정(500 오류 방어): dict가 아닌 항목이 섞여 들어오면(손상된 데이터) 조용히 걸러내고,
    # 그래도 아무것도 안 남으면 빈 기본 3행으로 — 여기서 절대 예외를 던지지 않는다.
    staff_rows_data = [s for s in (data.get('staff_rows') or []) if isinstance(s, dict)]
    if not staff_rows_data:
        staff_rows_data = [{'title': t, 'count': '', 'entries': []} for t in ('사장', '점장', '직원')]
    max_entries = max([len([e for e in (s.get('entries') or []) if isinstance(e, dict)]) for s in staff_rows_data] + [1])

    staff_hdr = ['직함', '인원'] + ['이름', '특이사항'] * max_entries
    bounds = [(4, 4), (5, 5)]  # D=직함, E=인원
    c0 = 6
    for i in range(max_entries):
        last = (i == max_entries - 1)
        w = (17 - c0 + 1) if last else max(2, (17 - 5) // max_entries)
        half = max(1, w // 2)
        bounds.append((c0, c0 + half - 1))      # 이름
        bounds.append((c0 + half, c0 + w - 1))  # 특이사항
        c0 += w

    n_data_rows = len(staff_rows_data)
    label_top = cur
    ws.merge_cells(f'B{label_top}:C{label_top + n_data_rows}')  # 헤더행+데이터행 전체를 아우름
    lc = ws[f'B{label_top}']; lc.value = '직원현황'
    lc.font = f_label; lc.fill = mf('FFFFFF'); lc.border = bdr_dot; lc.alignment = ctr
    for rr in range(label_top, label_top + n_data_rows + 1):
        for col_letter in ('B', 'C'):
            ws[f'{col_letter}{rr}'].border = bdr_dot; ws[f'{col_letter}{rr}'].fill = mf('FFFFFF')

    hdr_row = cur
    for (bc0, bc1), txt in zip(bounds, staff_hdr):
        l0, l1 = get_column_letter(bc0), get_column_letter(bc1)
        if bc0 != bc1:
            ws.merge_cells(f'{l0}{hdr_row}:{l1}{hdr_row}')
        hc = ws[f'{l0}{hdr_row}']; hc.value = txt
        hc.font = f_label; hc.fill = mf('FFFFFF'); hc.border = bdr_dot; hc.alignment = ctr
        for cc in range(bc0, bc1 + 1):
            ws[f'{get_column_letter(cc)}{hdr_row}'].border = bdr_dot
            ws[f'{get_column_letter(cc)}{hdr_row}'].fill = mf('FFFFFF')
    cur += 1

    for srow in staff_rows_data:
        entries = [e for e in (srow.get('entries') or []) if isinstance(e, dict)][:max_entries]
        while len(entries) < max_entries:
            entries.append({'name': '', 'note': ''})
        vals = [srow.get('title', ''), srow.get('count', '')]
        for e in entries:
            vals.append(e.get('name', '')); vals.append(e.get('note', ''))
        fit_row(cur, [(v_, b0_, b1_) for (b0_, b1_), v_ in zip(bounds, vals)])
        for (bc0, bc1), v in zip(bounds, vals):
            l0, l1 = get_column_letter(bc0), get_column_letter(bc1)
            if bc0 != bc1:
                ws.merge_cells(f'{l0}{cur}:{l1}{cur}')
            vc = ws[f'{l0}{cur}']; vc.value = v
            vc.font = f_value; vc.fill = mf('FFFFFF'); vc.border = bdr_dot; vc.alignment = ctr
            for cc in range(bc0, bc1 + 1):
                ws[f'{get_column_letter(cc)}{cur}'].border = bdr_dot
                ws[f'{get_column_letter(cc)}{cur}'].fill = mf('FFFFFF')
        cur += 1

    # 매장현황 — 줄 단위로 한 줄씩 (라벨은 전체 줄에 걸쳐 세로로 한 번만)
    store_status_lines = data.get('store_status_lines') or ['']
    label_top = cur
    n_lines = len(store_status_lines)
    for i, line in enumerate(store_status_lines):
        rr = cur
        if i == 0:
            ws.merge_cells(f'B{label_top}:C{label_top + n_lines - 1}')
            lc = ws[f'B{label_top}']; lc.value = '매장현황'
            lc.font = f_label; lc.fill = mf('FFFFFF'); lc.border = bdr_dot; lc.alignment = ctr
        fit_row(rr, [(line, 4, 17)])
        ws.merge_cells(f'D{rr}:Q{rr}')
        vc = ws[f'D{rr}']; vc.value = line
        vc.font = f_value; vc.fill = mf('FFFFFF'); vc.alignment = left_top
        for col_letter in [get_column_letter(ci) for ci in range(2, 18)]:
            ws[f'{col_letter}{rr}'].border = bdr_dot
            ws[f'{col_letter}{rr}'].fill = mf('FFFFFF')
        cur += 1

    # 지역상품권 관련 — 줄 단위, D=구분/E~Q=상세
    voucher_rows_data = [v for v in (data.get('voucher_rows') or []) if isinstance(v, dict)] or [{'label': '', 'detail': ''}]
    label_top = cur
    n_v = len(voucher_rows_data)
    for i, vrow in enumerate(voucher_rows_data):
        rr = cur
        if i == 0:
            ws.merge_cells(f'B{label_top}:C{label_top + n_v - 1}')
            lc = ws[f'B{label_top}']; lc.value = '지역상품권 관련'
            lc.font = f_label; lc.fill = mf('FFFFFF'); lc.border = bdr_dot; lc.alignment = ctr
        fit_row(rr, [(vrow.get('label', ''), 4, 4), (vrow.get('detail', ''), 5, 17)])
        dc = ws[f'D{rr}']; dc.value = vrow.get('label', '')
        dc.font = f_value; dc.fill = mf('FFFFFF'); dc.alignment = left
        ws.merge_cells(f'E{rr}:Q{rr}')
        ec = ws[f'E{rr}']; ec.value = vrow.get('detail', '')
        ec.font = f_value; ec.fill = mf('FFFFFF'); ec.alignment = left
        for col_letter in [get_column_letter(ci) for ci in range(2, 18)]:
            ws[f'{col_letter}{rr}'].border = bdr_dot
            ws[f'{col_letter}{rr}'].fill = mf('FFFFFF')
        cur += 1

    spacer(cur, 8)
    cur += 1

    # ── 자사입점브랜드 (사용자가 직접 다듬은 최종본 기준: 각 칸에 hair 점선 박스를 적용해도
    #    "짤려 보이는" 문제는 실제로는 점선 스타일이 'dotted'였기 때문이었다 — 'hair'로
    #    바꾸면 제품 수가 브랜드마다 달라도 깔끔하게 이어져 보인다) ──
    brand_hdr_row = cur
    band(f'B{brand_hdr_row}:Q{brand_hdr_row}', '자사입점브랜드', f_subhdr, mf_section(), align=left, height=20)
    brand_cols = ['줄즈', '카오스', '원더폴드', '레카로', 'ABC디자인', '엔픽스', '타프토이즈']
    first_col = 2  # B
    span = 16 // len(brand_cols)
    for ci, b in enumerate(brand_cols):
        c0 = first_col + ci * span
        c1 = c0 + span - 1 if ci < len(brand_cols) - 1 else 17  # 마지막 브랜드가 Q열까지 채움
        l0, l1 = get_column_letter(c0), get_column_letter(c1)
        # 수정(점선 짤림 버그): 병합된 범위는 맨 왼쪽(l0) 셀 하나만 테두리를 칠하면 엑셀에서
        # 병합 범위의 나머지 칸(c0+1~c1)에는 점선이 그려지지 않아 박스 중간이 끊겨 보인다.
        # 병합 범위에 포함된 모든 물리 칸에 동일하게 테두리·배경을 칠해야 끊김 없이 이어진다.
        def _border_merged_range(row, c_from, c_to, border, fill):
            for cc in range(c_from, c_to + 1):
                mc = ws[f'{get_column_letter(cc)}{row}']
                mc.border = border; mc.fill = fill
        ws.merge_cells(f'{l0}{brand_hdr_row+1}:{l1}{brand_hdr_row+1}')
        hc = ws[f'{l0}{brand_hdr_row+1}']
        hc.value = b
        hc.font = Font(name=FNAME, size=9.5, bold=True)
        hc.alignment = ctr
        _border_merged_range(brand_hdr_row + 1, c0, c1, bdr_dot, mf('FFFFFF'))
        products = data['carried_brands'].get(b, [])
        for pi in range(5):
            rr = brand_hdr_row + 2 + pi
            ws.merge_cells(f'{l0}{rr}:{l1}{rr}')
            cell = ws[f'{l0}{rr}']
            cell.value = products[pi] if pi < len(products) else ''
            cell.font = Font(name=FNAME, size=9)
            cell.alignment = ctr
            _border_merged_range(rr, c0, c1, bdr_dot, mf('FFFFFF'))
        if not products:
            ws.merge_cells(f'{l0}{brand_hdr_row+2}:{l1}{brand_hdr_row+2}')
            ec = ws[f'{l0}{brand_hdr_row+2}']
            ec.value = '—'; ec.font = f_note; ec.alignment = ctr
            _border_merged_range(brand_hdr_row + 2, c0, c1, bdr_dot, mf('FFFFFF'))
    cur = brand_hdr_row + 7
    spacer(cur, 8)
    cur += 1

    # ── 3. 방문 · 영업활동비 현황 (요약 — 상세 이력은 '_이력' 탭에) ──
    band(f'B{cur}:Q{cur}', '3. 방문 · 영업활동비 현황', f_section, mf_section(),
         align=left, height=22)
    cur += 1
    label_value(f'B{cur}:C{cur}', '총 방문 횟수', f'D{cur}:H{cur}', f"{data['total_visits']}회", bold_value=True)
    label_value(f'I{cur}:J{cur}', '진행중 조치', f'K{cur}:Q{cur}', f"{data['ongoing_actions']}건", bold_value=True)
    ws.row_dimensions[cur].height = 19
    cur += 1
    label_value(f'B{cur}:C{cur}', '누적 영업활동비', f'D{cur}:H{cur}', data['total_expense'],
                bold_value=True, number_format='#,##0"원"')
    label_value(f'I{cur}:J{cur}', '이번 달 활동비', f'K{cur}:Q{cur}', data['this_month_expense'],
                bold_value=True, number_format='#,##0"원"')
    ws.row_dimensions[cur].height = 19

    ws.sheet_view.showGridLines = False
    ws.print_area = f'A1:Q{cur}'


def _write_store_sales_sheet(wb, ws, data, FNAME):
    """매출정보 시트(2번 탭) — 브랜드별 매출 비율(차트) + 베스트 제품 TOP5 + 월별 매출액 상세
    (+ 주요 제품 최근 흐름 분석) + 브랜드별 매출액 상세 + 연도별 매출 비교. 기존 '_정보' 시트에
    있던 매출 관련 섹션을 모두 이 탭으로 분리했다(수정사항: 탭 구분)."""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.styles.colors import Color
    from openpyxl.chart import PieChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.marker import DataPoint
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import (CharacterProperties, Font as DrawFont, Paragraph,
                                        ParagraphProperties, RichTextProperties)
    from openpyxl.utils import get_column_letter

    BORDER_C = 'FFE2E8F0'  # 수정(점선 버그): 6자리 RGB는 openpyxl이 알파 00(투명)으로 채워
    # 실제 엑셀에서 테두리가 안 보이는 버그가 있었다 — 8자리 ARGB(FF=불투명)로 명시.
    SECTION_BG = Color(theme=0, tint=-0.049989318521683403)
    # 수정사항(매장방문보고서 엑셀): 브랜드별 매출 비율 색상을 엑셀 테마색 "위에서 세번째 줄"
    # (= Lighter 60%, lumMod 40%/lumOff 60%) 톤으로 — 기존보다 훨씬 화사한 파스텔 톤.
    BRAND_COLORS = {'레카로': 'B7DDE8', '줄즈': 'CCC1D9', 'ABC디자인': 'D7E3BC', '엔픽스': 'E5B9B7',
                     '원더폴드': 'FCD5B4', '타프토이즈': 'EEECE1', '카오스': 'C00000', '(미분류)': 'D9D9D9'}
    PIE_PALETTE = ['B7DDE8', 'CCC1D9', 'D7E3BC', 'E5B9B7', 'FCD5B4', 'EEECE1', 'C00000', 'D9D9D9']
    # 수정사항: 매출정보 그래프(파이차트) 글꼴을 굴림체로 통일
    PIE_FONT_EA = '굴림체'
    PIE_FONT_LATIN = '굴림체'

    def mf(h): return PatternFill("solid", fgColor=h)
    def mf_section(): return PatternFill("solid", fgColor=SECTION_BG)
    thin = Side(style='thin', color=BORDER_C)
    # 수정사항(점선): 사용자가 직접 다듬은 최종본에서 확인된 스타일 = 'hair'(가장 촘촘한 점선).
    dot = Side(style='hair', color=Color(auto=True))
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    bdr_dot = Border(left=dot, right=dot, top=dot, bottom=dot)
    ctr  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    left_top = Alignment(horizontal='left', vertical='top', wrap_text=True)
    f_title = Font(name=FNAME, size=18, bold=True)
    f_subhdr = Font(name=FNAME, size=10, bold=True)
    f_label = Font(name=FNAME, size=10, bold=True)
    f_value = Font(name=FNAME, size=10)
    f_value_b = Font(name=FNAME, size=10.5, bold=True)
    f_note = Font(name=FNAME, size=9, italic=True)
    f_prod = Font(name=FNAME, size=9)

    # 수정사항: 매출정보 시트 D~O열 간격을 모두 10.5로 통일.
    for col, w in [('A', 2), ('B', 10), ('C', 9)] + [(c_, 10.5) for c_ in 'DEFGHIJKLMNO'] + [('P', 8), ('Q', 2)]:
        ws.column_dimensions[col].width = w
    for col in ('S', 'T'):
        ws.column_dimensions[col].hidden = True

    def band(rng, text, font, fill=None, align=ctr, height=None, border=None):
        ws.merge_cells(rng)
        c0 = rng.split(':')[0]
        ws[c0] = text
        use_fill = fill if fill is not None else mf('FFFFFF')
        use_border = border if border is not None else bdr
        for row in ws[rng]:
            for cell in row:
                cell.font = font; cell.fill = use_fill; cell.border = use_border; cell.alignment = align
        if height:
            r0 = int(''.join(ch for ch in c0 if ch.isdigit()))
            ws.row_dimensions[r0].height = height

    def spacer(row, height=8):
        ws.row_dimensions[row].height = height

    def label_value(label_rng, label_text, value_rng, value, bold_value=False, number_format=None):
        band(label_rng, label_text, f_label, align=left, border=bdr_dot)
        ws.merge_cells(value_rng)
        c0 = value_rng.split(':')[0]
        ws[c0] = value
        if number_format:
            ws[c0].number_format = number_format
        for row in ws[value_rng]:
            for cell in row:
                cell.font = f_value_b if bold_value else f_value
                cell.fill = mf('FFFFFF'); cell.border = bdr_dot; cell.alignment = left

    def est_lines(text, width_chars):
        """wrap_text 칸의 줄 수 추정 — 한글 등 비ASCII 문자는 폭 2칸으로 계산."""
        if not text:
            return 1
        usable = max(width_chars - 2, 4)
        total = 0
        for line in str(text).split('\n'):
            w = sum(2 if ord(ch) > 0x2E7F else 1 for ch in line)
            total += max(1, -(-w // usable))
        return max(1, total)

    # ── 제목 ──
    store_label = f"{data['store_name']}  ({data['store_rank']})" if data['store_rank'] else data['store_name']
    band('B1:Q2', f"매출 정보 — {store_label}", f_title, mf_section())
    ws.row_dimensions[1].height = 22; ws.row_dimensions[2].height = 22
    spacer(3, 8)

    # ── 브랜드별 매출 비율 + 베스트 제품 TOP5 (같은 높이로 나란히) ──
    CHART1_TOP, CHART1_BOT = 6, 12
    band(f'B4:J4', '브랜드별 매출 비율', f_subhdr, mf_section(), align=left)
    band(f'K4:Q4', '베스트 제품 TOP5', f_subhdr, mf_section(), align=left)
    ws.merge_cells(f'B{CHART1_TOP}:J{CHART1_BOT}')
    for r in range(CHART1_TOP, CHART1_BOT + 1):
        ws.row_dimensions[r].height = 34

    ws['S1'] = '브랜드'; ws['T1'] = '매출액'
    n_brand = min(len(data['brand_breakdown']), 8)
    for i, g in enumerate(data['brand_breakdown'][:8]):
        ws.cell(row=2 + i, column=19, value=g['brand'])
        ws.cell(row=2 + i, column=20, value=g['amount'])

    if n_brand:
        pie = PieChart()
        pie.title = None
        vals = Reference(ws, min_col=20, min_row=1, max_row=1 + n_brand)
        cats = Reference(ws, min_col=19, min_row=2, max_row=1 + n_brand)
        pie.add_data(vals, titles_from_data=True)
        pie.set_categories(cats)
        series = pie.series[0]
        series.data_points = [
            DataPoint(idx=i, spPr=GraphicalProperties(
                solidFill=BRAND_COLORS.get(data['brand_breakdown'][i]['brand'], PIE_PALETTE[i % len(PIE_PALETTE)])))
            for i in range(n_brand)
        ]
        series.dLbls = DataLabelList()
        series.dLbls.showPercent = True
        series.dLbls.showVal = False
        series.dLbls.showCatName = True
        series.dLbls.showLegendKey = False
        series.dLbls.showSerName = False
        series.dLbls.txPr = RichText(
            bodyPr=RichTextProperties(),
            p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(
                b=True,
                latin=DrawFont(typeface=PIE_FONT_LATIN),
                ea=DrawFont(typeface=PIE_FONT_EA))))])
        pie.legend = None
        pie.visible_cells_only = False
        pie.height = 8.1; pie.width = 19.2
        ws.add_chart(pie, f'B{CHART1_TOP}')
    else:
        ws[f'B{CHART1_TOP}'] = '올해 판매 데이터가 없습니다'
        ws[f'B{CHART1_TOP}'].font = f_note; ws[f'B{CHART1_TOP}'].alignment = ctr

    top5_hdr_row = CHART1_TOP
    for col_letter, h in [('K', '순위'), ('L', '제품명'), ('M', '수량'), ('N', '매출액'), ('O', '비중')]:
        c = ws[f'{col_letter}{top5_hdr_row}']
        c.value = h; c.font = Font(name=FNAME, size=9, bold=True)
        c.fill = mf('FFFFFF'); c.border = bdr_dot; c.alignment = ctr
    ws.merge_cells(f'P{top5_hdr_row}:Q{top5_hdr_row}')
    ws[f'P{top5_hdr_row}'].fill = mf('FFFFFF'); ws[f'P{top5_hdr_row}'].border = bdr_dot
    circled = ['①', '②', '③', '④', '⑤']
    for i in range(5):
        r = CHART1_TOP + 1 + i
        if i < len(data['top5_products']):
            p = data['top5_products'][i]
            ws[f'K{r}'] = circled[i]
            ws[f'L{r}'] = p['product']
            ws[f'M{r}'] = p['qty']; ws[f'M{r}'].number_format = '#,##0"개"'
            ws[f'N{r}'] = p['amount']; ws[f'N{r}'].number_format = '#,##0"원"'
            ws[f'O{r}'] = p['pct']; ws[f'O{r}'].number_format = '0.0"%"'
        for col_letter in ('K', 'L', 'M', 'N', 'O'):
            cell = ws[f'{col_letter}{r}']
            cell.font = f_value_b if col_letter == 'K' else f_value
            cell.border = bdr_dot; cell.fill = mf('FFFFFF')
            cell.alignment = ctr if col_letter in ('K', 'M', 'O') else (left if col_letter == 'L' else Alignment(horizontal='right', vertical='center'))
        ws.merge_cells(f'P{r}:Q{r}')
        ws[f'P{r}'].fill = mf('FFFFFF'); ws[f'P{r}'].border = bdr_dot
    if not data['top5_products']:
        ws.merge_cells(f'K{CHART1_TOP+1}:Q{CHART1_TOP+1}')
        ws[f'K{CHART1_TOP+1}'] = '판매 데이터가 없습니다'
        ws[f'K{CHART1_TOP+1}'].font = f_note; ws[f'K{CHART1_TOP+1}'].alignment = ctr
    spacer(CHART1_BOT + 1, 8)

    # ── 월별 매출액 상세 (수정사항: "베스트 제품" 칸 제거 — 제품 단위 상세는 바로 아래
    #    "주요 제품 최근 흐름 분석"에서 다루므로, 여기서는 월별 매출액만 간결하게) ──
    detail_row = CHART1_BOT + 2
    band(f'B{detail_row}:Q{detail_row}', '월별 매출액 상세', f_subhdr, mf_section(), align=left, height=20)
    dr = detail_row + 1
    months = data['monthly_trend']
    # 수정사항(배치 순서): 기존엔 "1월,2월 / 3월,4월 / 5월,6월..." 처럼 가로로 나란한 두 달을
    # 한 줄에 배치했는데, "1월,7월 / 2월,8월 / 3월,9월..." 처럼 왼쪽 칸엔 상반기(1~6월)를
    # 위에서 아래로, 오른쪽 칸엔 하반기(7~12월)를 위에서 아래로 나란히 배치하도록 변경.
    for i in range(6):
        m1 = months[i]
        label_value(f'B{dr}:C{dr}', f"{m1['month']}월", f'D{dr}:F{dr}', m1['amount'], number_format='#,##0"원"')
        m2 = months[i + 6]
        label_value(f'G{dr}:H{dr}', f"{m2['month']}월", f'I{dr}:Q{dr}', m2['amount'], number_format='#,##0"원"')
        ws.row_dimensions[dr].height = 18
        dr += 1
    spacer(dr, 8)
    dr += 1

    # ── 주요 제품 최근 흐름 분석 (1~12월이 열로 펼쳐진 표) ──
    # 수정사항(겹침 버그): 공용 `left`는 wrap_text=True라서 좁은 칸에서 줄바꿈되어 다음 줄과
    # 겹쳐 보였다 — 이 목록은 줄바꿈 없이 옆 칸으로 자연스럽게 흘러나가야 하므로 별도 정의.
    left_nowrap = Alignment(horizontal='left', vertical='center', wrap_text=False)
    band(f'B{dr}:Q{dr}', '주요 제품 최근 흐름 분석', f_subhdr, mf_section(), align=left, height=20)
    dr += 1
    trends = data.get('product_trends') or []
    month_cols = ['D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O']
    # 수정사항: 순위별로 남색/자주색을 번갈아 칠했던 것을 사용자 피드백에 따라 되돌림 —
    # "제품 글꼴색상은 검정색으로 통일".
    if trends:
        ws.merge_cells(f'B{dr}:C{dr}')
        hc = ws[f'B{dr}']; hc.value = '제품'; hc.font = Font(name=FNAME, size=9, bold=True)
        hc.fill = mf('FFFFFF'); hc.border = bdr_dot; hc.alignment = ctr
        ws[f'C{dr}'].border = bdr_dot
        for ci, col in enumerate(month_cols):
            c = ws[f'{col}{dr}']; c.value = f'{ci+1}월'; c.font = Font(name=FNAME, size=9, bold=True)
            c.fill = mf('FFFFFF'); c.border = bdr_dot; c.alignment = ctr
        ws.row_dimensions[dr].height = 18
        dr += 1
        for idx, t in enumerate(trends):
            label = f"{t['rank']}위  [{t['brand']}] {t['product']}"
            ws.merge_cells(f'B{dr}:C{dr}')
            lc = ws[f'B{dr}']
            lc.value = label; lc.font = Font(name=FNAME, size=9, bold=True)
            lc.fill = mf('FFFFFF'); lc.border = bdr_dot; lc.alignment = left_nowrap
            ws[f'C{dr}'].border = bdr_dot
            bars_by_month = {b['month']: b['qty'] for b in t['bars']}
            for ci, col in enumerate(month_cols):
                v = bars_by_month.get(f'{ci+1}월', 0)
                c = ws[f'{col}{dr}']
                c.value = v; c.font = Font(name=FNAME, size=9, bold=True)
                c.fill = mf('FFFFFF'); c.border = bdr_dot; c.alignment = ctr
            ws.row_dimensions[dr].height = 18
            dr += 1
    else:
        ws.merge_cells(f'B{dr}:C{dr}')
        lc = ws[f'B{dr}']
        lc.value = '—'; lc.font = f_label; lc.fill = mf('FFFFFF'); lc.border = bdr; lc.alignment = left_nowrap
        vc = ws[f'D{dr}']
        vc.value = '집계할 데이터가 부족합니다'; vc.font = f_value; vc.fill = mf('FFFFFF')
        vc.border = bdr; vc.alignment = left_nowrap
        ws.row_dimensions[dr].height = 19
        dr += 1
    spacer(dr, 8)
    dr += 1

    # ── 브랜드별 매출액 상세 (수정사항2: 점선을 모두 제거 — 셀 병합 없이 B(라벨)/C(값)
    #    /D(여백) 세 칸짜리 좁은 박스로 모아서 "모여있게"만 유지한다) ──
    bdr_total = Border()  # 수정사항2: 테두리 없음
    bdr_total_div = Border()
    bdr_prod = Border()
    bdr_prod_div = Border()
    band(f'B{dr}:Q{dr}', '브랜드별 매출액 상세', f_subhdr, mf_section(), align=left, height=20)
    dr += 1
    if data['brand_breakdown']:
        for g in data['brand_breakdown'][:8]:
            bl = ws[f'B{dr}']; bl.value = g['brand']; bl.font = f_label
            bl.fill = mf('FFFFFF'); bl.border = bdr_total_div
            bl.alignment = left_nowrap
            bv = ws[f'C{dr}']; bv.value = f"{g['amount']:,}원   ({g['pct']}%)"; bv.font = f_value_b
            bv.fill = mf('FFFFFF'); bv.border = bdr_total; bv.alignment = left_nowrap
            bd = ws[f'D{dr}']; bd.fill = mf('FFFFFF'); bd.border = bdr_total
            ws.row_dimensions[dr].height = 16  # 수정사항3: 더 모여 보이도록 줄 높이 축소(20→16)
            dr += 1
            for p in data['brand_product_breakdown'].get(g['brand'], []):
                pl = ws[f'B{dr}']; pl.value = f"· {p['product']}"; pl.font = f_prod
                pl.fill = mf('FFFFFF'); pl.border = bdr_prod_div; pl.alignment = left_nowrap
                pv = ws[f'C{dr}']; pv.value = f"{p['qty']:,}개   {p['amount']:,}원"; pv.font = f_prod
                pv.fill = mf('FFFFFF'); pv.border = bdr_prod; pv.alignment = left_nowrap
                pd = ws[f'D{dr}']; pd.fill = mf('FFFFFF'); pd.border = bdr_prod
                ws.row_dimensions[dr].height = 14  # 수정사항3: 제품 줄 높이 축소(17→14)
                dr += 1
    else:
        label_value(f'B{dr}:D{dr}', '—', f'E{dr}:Q{dr}', '판매 데이터가 없습니다')
        ws.row_dimensions[dr].height = 18
        dr += 1
    spacer(dr, 8)
    dr += 1

    # ── 연도별 매출 비교 ──
    yoy_row = dr
    yoy_span = 3
    band(f'B{yoy_row}:C{yoy_row+yoy_span-1}', '연도별 매출 비교', f_label, align=left, border=bdr_dot)
    ws.merge_cells(f'D{yoy_row}:Q{yoy_row+yoy_span-1}')
    yoy_cell = ws[f'D{yoy_row}']
    lines = [
        f"{data['year']}년 1~{data['cur_month']}월   {data['this_year_ytd']:,}원  ({data['this_year_cnt']}건)"
        + (f"   {'▲' if data['yoy_pct'] >= 0 else '▼'} {abs(data['yoy_pct'])}% ({'증가' if data['yoy_pct'] >= 0 else '감소'})"
           if data['yoy_pct'] is not None else ''),
        f"{data['year']-1}년 1~{data['cur_month']}월   {data['last_year_ytd']:,}원  ({data['last_year_cnt']}건)",
        f"{data['year']-1}년 연간 전체   {data['last_year_full']:,}원",
    ]
    yoy_cell.value = '\n'.join(lines)
    yoy_cell.font = f_value; yoy_cell.fill = mf('FFFFFF'); yoy_cell.alignment = left_top
    for rr in range(yoy_row, yoy_row + yoy_span):
        for col_letter in [get_column_letter(ci) for ci in range(2, 18)]:
            ws[f'{col_letter}{rr}'].border = bdr_dot
            if col_letter in ('B', 'C'):
                ws[f'{col_letter}{rr}'].fill = mf('FFFFFF')
        ws.row_dimensions[rr].height = 18
    dr += yoy_span

    ws.sheet_view.showGridLines = False
    ws.print_area = f'A1:Q{dr}'

def _write_visit_log_sheet(ws, data, FNAME):
    """방문이력 시트 — 수정사항5: store_visit_log 누적 로그를 한 행씩 그대로 출력."""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.styles.colors import Color
    def mf(h): return PatternFill("solid", fgColor=h)
    # 수정사항: "[유모차]" 같은 카테고리 제목 행 배경색 — 다른 시트(매장정보/매출정보)의
    # 섹션 제목 배경과 동일한 "흰색, 배경1, 5% 더 어둡게".
    SECTION_BG = Color(theme=0, tint=-0.049989318521683403)
    def mf_section(): return PatternFill("solid", fgColor=SECTION_BG)
    # 수정사항(날짜별 구분선): 점선(hair)이 너무 흐려서 방문일별로 잘 구분이 안 된다는 피드백 —
    # 기본(실선) 얇은 테두리로 변경.
    thin = Side(style='thin', color='D1D5DB')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='top', wrap_text=True)
    f_title = Font(name=FNAME, size=16, bold=True)
    f_sub = Font(name=FNAME, size=10, bold=True)
    f_hdr = Font(name=FNAME, size=10, bold=True)
    f_val = Font(name=FNAME, size=10)

    # 수정사항: 자사내용(E)/타사내용(F) 칸 너비를 45.38로 동일하게 맞춤.
    # 수정사항: "활동비 구분" 칸을 삭제하면서 전체 칸이 한 칸 줄어, J=활동비 금액/K=활동비 내용이 됨.
    widths = {'A':2,'B':11,'C':12,'D':13,'E':45.38,'F':45.38,'G':36,'H':11,'I':9,'J':11,'K':24}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    def _estimate_wrapped_lines(text, col_width_chars):
        """줄바꿈(wrap_text) 칸의 실제 줄 수를 글자 길이 기준으로 추정 — 한글 등 비(非)ASCII
        문자는 폭을 2칸으로 계산한다(엑셀 열 너비 단위가 영문 반각 기준이라서)."""
        if not text:
            return 1
        usable = max(col_width_chars - 2, 4)
        total_lines = 0
        for line in str(text).split('\n'):
            w = sum(2 if ord(ch) > 0x2E7F else 1 for ch in line)
            total_lines += max(1, -(-w // usable))  # ceil division
        return max(1, total_lines)

    ws.merge_cells('B2:K2'); ws['B2'] = '매장 방문이력'; ws['B2'].font = f_title
    store_label = f"{data['store_name']} ({data['store_rank']})" if data['store_rank'] else data['store_name']
    ws.merge_cells('B3:K3'); ws['B3'] = f"{store_label}  ·  담당 {data['manager'] or ''}"
    ws['B3'].font = f_sub

    ws.merge_cells('B5:C5'); ws['B5'] = f"총 방문  {data['total_visits']}회"
    ws.merge_cells('D5:E5'); ws['D5'] = f"최근 방문일  {data['latest_visit'] or '-'}"
    ws.merge_cells('F5:G5'); ws['F5'] = f"진행중 조치  {data['ongoing_actions']}건"
    ws.merge_cells('H5:I5'); ws['H5'] = f"누적 활동비  {data['total_expense']:,}원"
    ws.merge_cells('J5:K5'); ws['J5'] = f"이번 달 활동비  {data['this_month_expense']:,}원"
    # 수정사항3: 5행(실제 내용이 시작되는 요약 통계 줄)도 6행·7행과 동일한 테두리 박스로
    # 감싸서 깔끔하게 — 이전에는 5행만 테두리 없이 텍스트만 떠 있었다.
    for col_letter in [get_column_letter(ci) for ci in range(2, 12)]:
        ws[f'{col_letter}5'].border = bdr
        ws[f'{col_letter}5'].fill = mf('FFFFFF')
    ws.row_dimensions[5].height = 20
    for addr in ('B5','D5','F5','H5','J5'):
        ws[addr].font = f_sub

    ws.merge_cells('B6:I6'); ws['B6'] = '방문 내용'
    ws.merge_cells('J6:K6'); ws['J6'] = '영업활동비 (식사 · 회식 · 간식 등)'
    for addr in ('B6','J6'):
        ws[addr].font = f_sub; ws[addr].fill = mf('FFFFFF'); ws[addr].border = bdr; ws[addr].alignment = ctr

    # 수정사항: "타사 동향" → "타사 주요내용"으로 명칭 변경, "활동비 구분" 칸은 삭제
    headers = ['방문일', '방문목적', '면담자', '자사 주요내용 (매장 의견 · 요청)', '타사 주요내용',
               '조치사항 / 후속', '완료(예정)일', '진행상태', '활동비 금액', '활동비 내용 (사용처·참석자)']
    for i, h in enumerate(headers):
        c = ws.cell(row=7, column=2+i, value=h)
        c.font = f_hdr; c.fill = mf('FFFFFF'); c.border = bdr; c.alignment = ctr
    ws.row_dimensions[7].height = 24

    def _border_merged_range(r_from, r_to, col, border, fill=None):
        # 병합 범위는 맨 위 칸만 테두리를 칠하면 엑셀에서 나머지 칸의 점선이 끊겨 보이므로,
        # 범위에 포함된 모든 물리 행에 동일하게 테두리를 칠한다(fill은 지정했을 때만 적용).
        for rr in range(r_from, r_to + 1):
            cc = ws.cell(row=rr, column=col)
            cc.border = border
            if fill is not None:
                cc.fill = fill

    r = 8
    for v in data['visit_log']:
        # 수정사항(이력 엑셀 가독성): 한 방문일 안에 [유모차]/[카시트]처럼 카테고리가 여러 개
        # 섞여 있으면 예전에는 자사 주요내용 한 칸에 전부 몰아넣어서 읽기 어려웠다. 이제는
        # 자사 주요내용·타사 동향을 각각 카테고리 블록 단위로 쪼개서 같은 방문일 안에서
        # 여러 줄(행)로 나눠 보여주고, 방문일/방문목적/면담자/완료예정일/진행상태/활동비처럼
        # 방문 전체에 공통인 값들은 그 줄들을 세로로 병합해서 한 번만 보이게 한다.
        # 수정사항: 엑셀로 내려받을 때 항상 깔끔한 고정 형식([카테고리]/*브랜드*/ - 설명)으로
        # 자동 정리해서 보여준다 — 저장된 원문이 예전 형식이어도 다운로드 시점에 자동 변환된다.
        # 수정사항(카테고리 제목 배경색): "[유모차]" 같은 카테고리 제목 줄은 내용과 같은 셀에
        # 섞어 넣지 않고 별도의 행으로 떼어내서, 그 행에만 SECTION_BG(흰색,배경1,5%더 어둡게)
        # 배경색을 줘서 한눈에 구분되도록 한다. 브랜드명("*브랜드*")은 실제 BOLD 폰트로 렌더링.
        _o, _c = _rebalance_visit_pair(v.get('our_content', ''), v.get('competitor_trend', ''))
        our_groups = _group_blocks_by_category(_o)
        comp_groups = _group_blocks_by_category(_c)
        # 같은 카테고리는 자사/타사가 한 제목 아래 나란히 오도록 카테고리 순서를 합친다.
        cat_order = []
        for c, _ in our_groups + comp_groups:
            if c not in cat_order:
                cat_order.append(c)
        our_map = {}
        for c, bd in our_groups:
            our_map[c] = (our_map[c] + '\n\n' + bd) if c in our_map and bd else our_map.get(c, bd)
        comp_map = {}
        for c, bd in comp_groups:
            comp_map[c] = (comp_map[c] + '\n\n' + bd) if c in comp_map and bd else comp_map.get(c, bd)

        # 수정사항: 카테고리 제목행([유모차] 등)은 자사/타사 칸(E:F)을 가로로 병합해 음영+볼드로
        # 표시하고, 그 아래 행에 자사(E)/타사(F) 본문을 나란히 둔다. 행 높이는 글자에 딱 맞게.
        layout_rows = []  # (kind, cat, our_text, comp_text)
        for c in cat_order:
            if c:
                layout_rows.append(('hdr', c, '', ''))
            ot, ct = our_map.get(c, ''), comp_map.get(c, '')
            if ot or ct:
                layout_rows.append(('body', c, ot, ct))
        if not layout_rows:
            layout_rows.append(('body', '', '', ''))
        sub_n = len(layout_rows)
        start_r, end_r = r, r + sub_n - 1

        for si, (kind, cat, our_t, comp_t) in enumerate(layout_rows):
            rr = start_r + si
            if kind == 'hdr':
                ws.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=6)
                for col in (5, 6):
                    cc = ws.cell(row=rr, column=col)
                    cc.border = bdr; cc.fill = mf_section()
                c = ws.cell(row=rr, column=5, value=f'[{cat}]')
                c.font = Font(name=FNAME, size=10, bold=True); c.alignment = left
                ws.row_dimensions[rr].height = 18
            else:
                for col, val in ((5, our_t), (6, comp_t)):
                    c = ws.cell(row=rr, column=col, value=_value_with_bold_brand_lines(val, FNAME))
                    c.font = f_val; c.border = bdr; c.alignment = left; c.fill = mf('FFFFFF')
                max_lines = max(_estimate_wrapped_lines(our_t, widths['E']),
                                _estimate_wrapped_lines(comp_t, widths['F']))
                ws.row_dimensions[rr].height = max(18, min(13 * max_lines + 5, 409))

        # 방문 전체에 공통인 칸들(방문일/방문목적/면담자/조치사항/완료예정일/진행상태/
        # 활동비금액/활동비내용)은 카테고리 줄 수만큼 세로로 병합한다. "활동비 구분" 칸은
        # 삭제했으므로(수정사항) 더 이상 쓰지 않는다 — 열 번호: B=방문일(2) C=방문목적(3)
        # D=면담자(4) E=자사내용(5,위에서 별도 처리) F=타사주요내용(6,위에서 별도 처리)
        # G=조치사항(7) H=완료예정일(8) I=진행상태(9) J=활동비금액(10) K=활동비내용(11)
        common_vals = {2: v['visit_date'], 3: v.get('purpose',''), 4: v.get('contact_person',''),
                       7: v.get('action_item',''), 8: v.get('due_date',''), 9: v.get('status',''),
                       10: v.get('expense_amount') or '', 11: v.get('expense_note','')}
        for col, val in common_vals.items():
            if sub_n > 1:
                ws.merge_cells(start_row=start_r, start_column=col, end_row=end_r, end_column=col)
            c = ws.cell(row=start_r, column=col, value=val)
            c.font = f_val
            c.alignment = left if col in (7, 11) else ctr
            if col == 10 and val != '':
                c.number_format = '#,##0"원"'
            _border_merged_range(start_r, end_r, col, bdr)
        # 조치사항(G)/활동비 내용(K)도 내용 길이에 맞춰 병합된 전체 높이를 고려해 최소 높이 보정
        extra_wrap = [(v.get('action_item', ''), widths['G']), (v.get('expense_note', ''), widths['K'])]
        extra_lines = max(_estimate_wrapped_lines(t, w) for t, w in extra_wrap)
        total_h = sum(ws.row_dimensions[rr].height or 20 for rr in range(start_r, end_r + 1))
        needed_h = max(20, min(14.5 * extra_lines + 6, 409 * max(sub_n, 1)))
        if needed_h > total_h and sub_n > 0:
            ws.row_dimensions[end_r].height = (ws.row_dimensions[end_r].height or 20) + (needed_h - total_h)

        r = end_r + 1

    if not data['visit_log']:
        ws.merge_cells('B8:K8'); ws['B8'] = '등록된 방문 이력이 없습니다. "보고서작성"으로 첫 방문 기록을 남겨보세요.'
        ws['B8'].font = f_val; ws['B8'].alignment = ctr
    ws.sheet_view.showGridLines = False


def _write_visit_dropdown_sheet(ws, FNAME):
    from openpyxl.styles import Font
    ws['A1'] = '방문목적'; ws['B1'] = '진행상태'; ws['C1'] = '활동비구분'
    for addr in ('A1','B1','C1'):
        ws[addr].font = Font(name=FNAME, bold=True)
    for i, v in enumerate(_VISIT_PURPOSE_LIST):
        ws.cell(row=2+i, column=1, value=v)
    for i, v in enumerate(_VISIT_STATUS_LIST):
        ws.cell(row=2+i, column=2, value=v)
    for i, v in enumerate(_VISIT_EXPENSE_TYPE_LIST):
        ws.cell(row=2+i, column=3, value=v)
    for col, w in [('A', 14), ('B', 12), ('C', 16)]:
        ws.column_dimensions[col].width = w


@app.route("/api/export/xlsx/visit-report/by-store", methods=["POST"])
@login_required
def api_export_visit_report_by_store():
    """선택한 매장들의 매장정보 카드 + 매출정보 + 누적 방문이력을 새 양식으로 다운로드.
    매장마다 '정보'(기본정보만) / '매출정보'(월별·브랜드별 매출 + 연도별 비교) / '이력' 시트
    3개씩 생성한다. (수정사항: 탭을 기본정보·매출정보·이력으로 분리)"""
    d = request.json or {}
    store_names = d.get('store_names', [])
    year = d.get('year') or datetime.now().year
    if not store_names:
        return jsonify({'ok': False, 'msg': '매장을 선택해주세요'}), 400

    FNAME = '맑은 고딕'
    author_name = (session.get('user') or {}).get('name', '')
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 엑셀 시트 이름에는 \ / ? * [ ] : 를 쓸 수 없다 — 매장명에 이런 문자가 하나라도 들어있으면
    # (예: "OO/OO점") 시트 생성 자체가 예외를 던져 다운로드 전체가 500 에러로 실패했던 버그를 수정.
    _INVALID_SHEET_CHARS = re.compile(r'[\\/*?:\[\]]')
    def _safe_sheet_base(name):
        s = _INVALID_SHEET_CHARS.sub('-', (name or '').strip())
        return (s or '매장')[:19]

    used_names = set()
    failed_stores = []
    for store_name in store_names[:30]:
        try:
            data = _build_store_card_data(store_name, year=year, author_name=author_name)
            base = _safe_sheet_base(store_name)
            info_name = f"{base}_정보"[:31]
            sales_name = f"{base}_매출정보"[:31]
            hist_name = f"{base}_이력"[:31]
            suffix = 1
            while info_name in used_names or sales_name in used_names or hist_name in used_names:
                base2 = f"{base[:14]}_{suffix}"
                info_name = f"{base2}_정보"[:31]; sales_name = f"{base2}_매출정보"[:31]
                hist_name = f"{base2}_이력"[:31]; suffix += 1
            used_names.add(info_name); used_names.add(sales_name); used_names.add(hist_name)

            _names = {'info': info_name, 'sales': sales_name, 'hist': hist_name}
            _helpers = {'group_blocks_by_category': _group_blocks_by_category,
                        'rebalance_pair': _rebalance_visit_pair,
                        'value_with_bold_brand_lines': _value_with_bold_brand_lines}
            ws_info = wb.create_sheet(title=info_name)
            ws_sales = wb.create_sheet(title=sales_name)
            ws_hist = wb.create_sheet(title=hist_name)
            visit_form_v2.write_hist_sheet(ws_hist, data, _names, _helpers)
            visit_form_v2.write_sales_sheet(ws_sales, data, _names, _helpers)
            visit_form_v2.write_info_sheet(ws_info, data, _names)
        except Exception:
            # 매장 하나에서 예상치 못한 오류가 나도 전체 다운로드가 실패하지 않도록 —
            # 해당 매장만 건너뛰고 나머지는 정상적으로 다운로드되게 한다.
            app.logger.exception(f"방문보고서 엑셀 생성 실패 — 매장: {store_name}")
            failed_stores.append(store_name)
            continue

    if not used_names:
        msg = '선택한 매장의 보고서를 만들 수 없습니다.'
        if failed_stores:
            msg += ' (' + ', '.join(failed_stores[:5]) + ')'
        return jsonify({'ok': False, 'msg': msg}), 500

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = f"매장방문보고서_{'_'.join(store_names[:3])}.xlsx"
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=fname)


@app.route("/api/visit-report/requests")
@login_required
def api_visit_report_requests():
    """전체 요청사항 상세 목록 (매장/날짜 컨텍스트 포함)"""
    brand = request.args.get('brand', '').strip()
    conn = get_db()
    q = "SELECT id, visit_date, store_name, brand, manager, request_json FROM store_visit_report WHERE request_json!='[]' AND request_json!=''"
    params = []
    if brand: q += " AND brand=?"; params.append(brand)
    q += " ORDER BY visit_date DESC"
    rows = conn.execute(q, params).fetchall()
    conn.close()

    result = []
    for r in rows:
        try: reqs = json.loads(r[5] or '[]')
        except: reqs = []
        for req in reqs:
            result.append({
                'report_id': r[0], 'visit_date': r[1], 'store_name': r[2],
                'brand': r[3], 'manager': r[4], 'request_text': req,
            })
    return jsonify(result)


@app.route("/api/export/xlsx/visit-report/requests")
@login_required
def api_export_visit_report_requests_xlsx():
    """누적 요청사항 전체를 엑셀로 다운로드"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    conn = get_db()
    rows = conn.execute("""
        SELECT visit_date, store_name, brand, manager, request_json FROM store_visit_report
        WHERE request_json!='[]' AND request_json!='' ORDER BY visit_date DESC""").fetchall()
    conn.close()

    FNAME = '맑은 고딕'
    def mf(h): return PatternFill("solid", fgColor=h)
    thin = Side(style='thin', color='E5E7EB')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='center', wrap_text=True)

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '누적_요청사항'
    ws.merge_cells('A1:E1')
    c = ws.cell(row=1, column=1, value='누적 요청사항 전체 현황')
    c.font = Font(bold=True, size=13, name=FNAME, color='1F2937'); c.alignment = ctr
    ws.row_dimensions[1].height = 26

    headers = ['방문일', '매장명', '브랜드', '담당자', '요청 내용']
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=2, column=ci, value=h)
        c.font = Font(bold=True, size=9, name=FNAME, color='374151'); c.fill = mf('F3F4F6'); c.border = bdr; c.alignment = ctr
        ws.column_dimensions[get_column_letter(ci)].width = [12, 20, 12, 10, 60][ci-1]
    ws.row_dimensions[2].height = 20

    ri = 3
    for r in rows:
        try: reqs = json.loads(r[4] or '[]')
        except: reqs = []
        for req in reqs:
            vals = [r[0], r[1], r[2], r[3], req]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(row=ri, column=ci, value=v)
                c.font = Font(size=9, name=FNAME); c.border = bdr
                c.alignment = ctr if ci != 5 else left
            ri += 1

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name='누적_요청사항.xlsx')


# ── 타사 비교 API ────────────────────────────────
COMPETITOR_CATEGORIES = {
    '유모차': ['실버크로스','잉글레시나','뉴나','조이','부가부','시크','미마','스토케','타보','리안','에그','오르빗','오이스터','와이업'],
    '카시트': ['브라이택스','싸이벡스','맥시코시','뉴나','조이','다이치','순성'],
    '식탁의자': ['스토케','야마토야','싸이벡스','이케아','본베베','시디즈','아가드','빼그빼레고','호크베타'],
    '웨건': ['폼포라','킨즈'],
}

# 카테고리 → 자사 item_group 매핑 (sales_data 기준)
CATEGORY_TO_ITEM_GROUP = {
    '유모차':   ['유모차'],
    '카시트':   ['컨버터블카시트','주니어카시트','휴대용부스터'],
    '식탁의자': ['식탁의자','하이체어'],
    '웨건':     [],  # item_name으로 원더폴드 필터링
}

# 자사 제품 유형 분류 (사용자 제공 정확한 매핑)
OUR_PRODUCT_TYPE = {
    '유모차': {
        '데이5': '디럭스', '지오3': '디럭스',
        '허브2': '절충형',
        '에어2': '휴대용',
        '루프트': '휴대용',
        '슈타트듀오': '쌍둥이',
    },
    '카시트': {
        '제논1': '컨버터블', '토론1': '컨버터블', '버디': '컨버터블',
        '벨릭스': '토들러',
        '액시언1': '주니어', '폴디': '주니어',
    },
}
PRODUCT_TYPE_ORDER = {
    '유모차': ['디럭스', '절충형', '휴대용', '쌍둥이'],
    '카시트': ['컨버터블', '주니어', '토들러'],
}


def _naver_search(endpoint, query, display=10, sort='sim'):
    import urllib.request, urllib.parse
    client_id     = os.environ.get('NAVER_CLIENT_ID',     'InqUUQfvWZN1rAZM4whk')
    client_secret = os.environ.get('NAVER_CLIENT_SECRET', 'fXYMLK1N1X')
    url = (f'https://openapi.naver.com/v1/search/{endpoint}.json?query='
           + urllib.parse.quote(query) + f'&display={display}&sort={sort}')
    req = urllib.request.Request(url)
    req.add_header('X-Naver-Client-Id', client_id)
    req.add_header('X-Naver-Client-Secret', client_secret)
    with urllib.request.urlopen(req, timeout=10) as r:
        return json.loads(r.read().decode('utf-8'))


def _strip_tags(s):
    import re as _re6
    return _re6.sub('<[^>]+>', '', s or '')


@app.route("/api/competitor/categories")
@login_required
def api_competitor_categories():
    """품목 카테고리 + 타사 브랜드 목록"""
    return jsonify({cat: brands for cat, brands in COMPETITOR_CATEGORIES.items()})


@app.route("/api/competitor/our-products")
@login_required
def api_competitor_our_products():
    """카테고리별 자사 제품 목록 (판매 데이터 기반) — 브랜드/유형 태그 포함"""
    import re as _re
    category = request.args.get('category', '')
    conn = get_db()
    groups = CATEGORY_TO_ITEM_GROUP.get(category, [])

    if category == '웨건':
        rows = conn.execute("""
            SELECT item_name, item_group, SUM(total) total, SUM(quantity) qty
            FROM sales_data WHERE item_name LIKE '%원더폴드%'
            GROUP BY item_name ORDER BY total DESC
        """).fetchall()
    elif groups:
        placeholders = ','.join('?' for _ in groups)
        rows = conn.execute(f"""
            SELECT item_name, item_group, SUM(total) total, SUM(quantity) qty
            FROM sales_data WHERE item_group IN ({placeholders})
            GROUP BY item_name ORDER BY total DESC
        """, groups).fetchall()
    else:
        rows = []
    conn.close()

    # 카테고리별 제외 키워드 (구형/단종/오분류/타 카테고리 제품)
    EXCLUDE_KEYWORDS = {
        '카시트': ['하이브리드'],
        '유모차': ['원더폴드', '에어cot', '에어Cot', 'AIRCOT', '이지라이프',
                  '에어+', '에어플러스', '허브+', '허브플러스'],  # 단종 제품
    }
    exclude_kw = EXCLUDE_KEYWORDS.get(category, [])
    type_map = OUR_PRODUCT_TYPE.get(category, {})

    products = []
    for r in rows:
        item_name = r[0] or ''
        if any(kw.lower() in item_name.lower() for kw in exclude_kw):
            continue
        brand = remap_group(r[1], item_name)
        norm = normalize_item_name(item_name)
        pname = _re.sub(r'^\[[^\]]+\]', '', norm).split('_')[0].strip()
        products.append({'name': pname, 'brand': brand, 'full_name': norm,
                          'total': r[2] or 0, 'qty': r[3] or 0,
                          'product_type': type_map.get(pname, '')})
    merged = {}
    for p in products:
        key = (p['brand'], p['name'])
        if key not in merged:
            merged[key] = p
        else:
            merged[key]['total'] += p['total']
            merged[key]['qty']   += p['qty']
    result = sorted(merged.values(), key=lambda x: -x['total'])
    return jsonify(result)


@app.route("/api/competitor/product-candidates", methods=["POST"])
@login_required
def api_competitor_product_candidates():
    """타사 브랜드의 구체적 제품명 후보 검색 (쇼핑 검색 기반 제품 라인업 추출)"""
    import re as _re7
    d = request.json or {}
    category = d.get('category', '').strip()
    brand = d.get('brand', '').strip()
    if not category or not brand:
        return jsonify({'ok': False, 'msg': '품목과 브랜드를 선택해주세요'}), 400

    # 이미 캐시된 제품이 있으면 우선 반환
    conn = get_db()
    cached = [dict(r) for r in conn.execute("""
        SELECT product_name, price_text, fetched_at FROM product_research
        WHERE side='competitor' AND category=? AND brand=?
        ORDER BY fetched_at DESC
    """, (category, brand)).fetchall()]
    conn.close()

    candidates = set()
    # 완전 제외 대상 키워드 (판매채널/부가서비스/이벤트성/부속품/후기 관련 — 제품명이 아님)
    NOISE_WORDS = ['네이버', '단독', '대여', '렌탈', '렌트', '제주', '무료', '후방거울', '후방미러',
                   '발판', '스텝', '본사', '판매', '직영', '배송', '무이자', '할부', '사은품',
                   '이벤트', '특가', '쿠폰', '적립', '스토어', '공식몰', '카카오', '톡딜',
                   '로켓배송', '당일발송', '무료배송', '전국', '설치', 'AS', '보증',
                   # 수정5: 추가 요청
                   '유아용', '범용', '전용', '보관', '햇빛가리개', '차양막', '캐노피',
                   '포토후기', '프리미엄', '호환', '악세서리', '액세서리', '거치대', '컵홀더',
                   '매트', '카시트커버', '방수커버', '우비', '비닐커버', '수납백', '수납가방',
                   '중고', '리퍼', '전시', '체험단', '서포터즈', '리뷰단', '기자단',
                   '점', '점포', '매장', '센터', '지점',  # 매장명 자체 노출 방지
                   '정가', '최저가', '가격비교', '할인', '세일']
    # 매장/지점명 패턴 (예: "현대판교점", "이마트양산점" 등 N글자+점/지점/매장 형태)
    STORE_PATTERN = _re7.compile(r'[가-힣A-Za-z]+(점|지점|매장|센터|백화점|아울렛)$')

    try:
        shop = _naver_search('shop', f"{brand} {category}", display=20, sort='sim')
        for item in shop.get('items', []):
            title = _strip_tags(item.get('title',''))
            # 노이즈 단어가 포함된 제목은 통째로 건너뜀 (판매채널 홍보 문구일 가능성 높음)
            if any(nw in title for nw in NOISE_WORDS):
                continue
            # 브랜드명 뒤에 오는 모델명 추출 (예: "실버크로스 니아 유모차" -> "니아")
            t = title.replace(brand, '').strip()
            # 흔한 잡단어 제거
            for junk in [category, '유모차', '카시트', '식탁의자', '웨건', '정품', '공식', '풀박스', '풀세트', '신상', '신제품']:
                t = t.replace(junk, '')
            # 특수문자 정리 후 앞 2단어 정도만 모델명 후보로
            t = _re7.sub(r'[\[\]()【】/|,·\-–]', ' ', t).strip()
            words = [w for w in t.split() if len(w) >= 2][:2]
            if not words:
                continue
            model = ' '.join(words)
            # 최종 검증: 노이즈 단어 포함 여부, 매장명 패턴, 길이
            if not (1 < len(model) <= 20):
                continue
            if any(nw in model for nw in NOISE_WORDS):
                continue
            if any(STORE_PATTERN.match(w) for w in words):
                continue
            candidates.add(model)
    except Exception:
        pass

    return jsonify({
        'ok': True,
        'cached_products': cached,
        'candidates': sorted(candidates)[:12],
    })


def _clean_naver_snippet(s):
    """네이버 검색 스니펫의 중간 생략(...) 흔적을 제거하고, 문장부호 기준 완결된 조각만 남김"""
    import re as _re9
    if not s: return []
    # 네이버는 검색어 주변만 잘라 이어붙이며 "..."로 구간을 표시함 → "..." 기준으로 쪼개고
    # 각 조각에서 완결된 문장(마침표로 끝나는)만 취함
    parts = _re9.split(r'\.{2,}|…', s)
    clean_sentences = []
    for part in parts:
        part = part.strip()
        if not part:
            continue
        # 조각 내에서 마침표/느낌표/물음표로 끝나는 완결 문장만 추출
        sentences = _re9.split(r'(?<=[.!?])\s+', part)
        for sent in sentences:
            sent = sent.strip()
            # 문장 끝에 마침표가 있고, 너무 짧은 조각(단어 파편)이 아닌 것만 채택
            if sent and sent[-1] in '.!?' and 10 <= len(sent) <= 140:
                clean_sentences.append(sent)
    return clean_sentences


def _research_product(side, category, brand, product_name):
    """특정 제품(자사/타사 공용)의 리뷰+설명을 다각도로 방대하게 검색해 장단점/유형 심층 축적"""
    query_base = f"{brand} {product_name}".strip()
    titles, urls = [], []
    review_snippets, con_snippets, pro_snippets, official_snippets, type_snippets = [], [], [], [], []

    try:
        shop = _naver_search('shop', f"{query_base} {category}", display=10, sort='sim')
        for item in shop.get('items', [])[:10]:
            t = _strip_tags(item.get('title',''))
            titles.append(t); urls.append(item.get('link',''))
    except Exception:
        pass

    # 검색 쿼리를 다각도로 확장 (방대한 수집)
    search_plan = [
        ('blog', f"{query_base} 후기", 10, review_snippets),
        ('blog', f"{query_base} 실사용 후기", 8, review_snippets),
        ('blog', f"{query_base} 장점 추천이유", 8, pro_snippets),
        ('blog', f"{query_base} 왜 좋은지", 6, pro_snippets),
        ('blog', f"{query_base} 단점 아쉬운점 불편", 8, con_snippets),
        ('blog', f"{query_base} 후회 고민", 6, con_snippets),
        ('blog', f"{query_base} 특징 스펙 소재", 6, official_snippets),
        ('blog', f"{query_base} 무게 사이즈 접이식", 6, official_snippets),
    ]
    for endpoint, q, disp, bucket in search_plan:
        try:
            res = _naver_search(endpoint, q, display=disp, sort='sim')
            for item in res.get('items', [])[:disp]:
                desc = _strip_tags(item.get('description',''))
                if desc:
                    bucket.extend(_clean_naver_snippet(desc))
        except Exception:
            pass

    total_snippets = review_snippets + pro_snippets + con_snippets + official_snippets
    if not titles and not total_snippets:
        return None

    pros, cons, description = _extract_pros_cons(
        brand, product_name, category, titles,
        review_snippets, pro_snippets, con_snippets, official_snippets)

    # 제품 유형 분류 (자사는 고정 매핑 우선, 없으면 AI/휴리스틱)
    product_type = ''
    if side == 'ours':
        product_type = OUR_PRODUCT_TYPE.get(category, {}).get(product_name, '')
    if not product_type:
        product_type = _classify_product_type(
            category, brand, product_name, titles, total_snippets)

    return {
        'product_name': product_name, 'price_text': '',
        'pros': pros, 'cons': cons, 'description': description,
        'review_snippets': total_snippets[:20],
        'source_titles': titles[:6], 'source_urls': urls[:6],
        'product_type': product_type,
    }


def _classify_product_type(category, brand, product_name, titles, snippets):
    """리뷰/설명 텍스트를 근거로 제품 유형 분류 (유모차: 디럭스/절충형/휴대용/쌍둥이, 카시트: 컨버터블/주니어/토들러)"""
    type_options = PRODUCT_TYPE_ORDER.get(category)
    if not type_options:
        return ''

    combined = ' '.join(titles[:6] + snippets[:10])
    if not combined.strip():
        return ''

    api_key = os.environ.get('ANTHROPIC_API_KEY', '')
    if api_key:
        try:
            import requests
            prompt = f"""'{brand} {product_name}' ({category})의 검색 결과를 보고, 이 제품이 다음 유형 중 어디에 해당하는지 하나만 고르세요: {', '.join(type_options)}

판단 기준:
- 유모차: 디럭스(신생아부터 사용 가능한 대형 고급형), 절충형(중형, 아기~유아 모두 사용), 휴대용(경량 접이식, 여행용), 쌍둥이(2인용)
- 카시트: 컨버터블(신생아~유아 겸용, 회전형 포함), 주니어(체구가 큰 유아~어린이용, 부스터 겸용), 토들러(영유아 전용 카시트)

검색 결과: {combined[:1200]}

가장 적합한 유형 하나만 정확히 그 단어로만 답하세요 (예: "디럭스"). 판단이 어려우면 "미분류"라고 답하세요."""
            resp = requests.post(
                "https://api.anthropic.com/v1/messages",
                headers={"x-api-key": api_key, "anthropic-version": "2023-06-01", "content-type": "application/json"},
                json={"model": "claude-sonnet-4-6", "max_tokens": 20,
                      "messages": [{"role": "user", "content": prompt}]},
                timeout=12,
            )
            if resp.status_code == 200:
                data = resp.json()
                text_blocks = [b.get('text','') for b in data.get('content',[]) if b.get('type')=='text']
                answer = ''.join(text_blocks).strip()
                for opt in type_options:
                    if opt in answer:
                        return opt
        except Exception:
            pass

    # Fallback: 키워드 기반 휴리스틱
    KEYWORD_MAP = {
        '유모차': {
            '디럭스': ['디럭스', '신생아', '하이엔드', '프리미엄', '고급형'],
            '절충형': ['절충형', '세미디럭스', '중형'],
            '휴대용': ['휴대용', '경량', '초경량', '여행용', '기내용', '접이식', '가벼운'],
            '쌍둥이': ['쌍둥이', '트윈', '2인용', '듀오'],
        },
        '카시트': {
            '컨버터블': ['컨버터블', '회전형', '360도', '신생아겸용'],
            '주니어': ['주니어', '어린이', '체구가 큰', '부스터겸용'],
            '토들러': ['토들러', '영유아', '유아전용'],
        },
    }
    kw_map = KEYWORD_MAP.get(category, {})
    scores = {opt: 0 for opt in type_options}
    for opt, kws in kw_map.items():
        for kw in kws:
            scores[opt] += combined.count(kw)
    best = max(scores.items(), key=lambda x: x[1])
    return best[0] if best[1] > 0 else ''


def _extract_pros_cons(brand, product_name, category, titles,
                         review_snippets=None, pro_snippets=None, con_snippets=None, official_snippets=None):
    """수집된 검색결과(후기/장점/단점/공식정보 각각 분리, 이미 완결 문장으로 정제됨)에서 TOP3 장단점을
    '짧고 명확한 핵심 문구'로 요약 (Claude API 우선, 실패 시 테마 기반 키워드 분석)
    반환 형식: pros/cons는 [{"tag":str, "point":str, "reason":str}, ...] 구조
    point는 "작고 가볍다" 같이 5~15자 내외의 핵심 요약 문구, reason은 그 근거 설명"""
    review_snippets = review_snippets or []
    pro_snippets = pro_snippets or []
    con_snippets = con_snippets or []
    official_snippets = official_snippets or []

    all_snippets = titles + review_snippets + pro_snippets + con_snippets + official_snippets
    if not any(all_snippets):
        return [], [], ''

    api_key = os.environ.get('ANTHROPIC_API_KEY', '')
    if api_key:
        try:
            import requests
            prompt = f"""당신은 유아용품 업계 15년차 리서치/데이터 분석 전문가입니다. 이 분석은 매장 영업 현장에서 즉시 활용할 요약 자료이므로, 장황한 문장이 아니라 "딱 봐도 이해되는 짧고 명확한 핵심 문구"로 정리해야 합니다.
'{brand} {product_name}' ({category})에 대해 인터넷에서 방대하게 수집한 원문 자료를 드립니다.

[제품/판매 정보]
{' / '.join(titles[:8])}

[일반 사용후기 — 총 {len(review_snippets)}개]
{' / '.join(review_snippets[:15]) or '(수집된 후기 없음)'}

[장점/추천이유 관련 — 총 {len(pro_snippets)}개]
{' / '.join(pro_snippets[:12]) or '(수집된 정보 없음)'}

[단점/아쉬운점 관련 — 총 {len(con_snippets)}개]
{' / '.join(con_snippets[:12]) or '(수집된 정보 없음)'}

[제품 특징/스펙 관련 — 총 {len(official_snippets)}개]
{' / '.join(official_snippets[:12]) or '(수집된 정보 없음)'}

작성 원칙 (매우 중요 — 반드시 지킬 것):
1. 방대한 원문을 전부 읽고, 반복적으로 나타나는 "핵심 테마"를 파악하세요 (예: 무게, 접이식, 시트감, 소재, 디자인, 안전성, 수납, 조립, 회전기능, 바퀴 등).
2. point는 절대 원문 문장을 그대로 쓰지 말고, 테마를 압축한 짧은 핵심 문구로 작성하세요. 길이는 5~15자 내외.
   - 나쁜 예 (금지): "결국 큰맘 먹고 줄즈 에어2를 구매하게 되었습니다" ← 원문 그대로, 의미 없음
   - 좋은 예: "작고 가볍다" / "폴딩이 쉽다" / "해먹시트가 편하다" / "통기성이 좋다" / "색상이 예쁘다"
3. reason에는 point를 뒷받침하는 근거를 한 문장으로 (원문에서 확인된 구체적 사실 인용).
4. 장점 TOP3, 단점 TOP3는 원문 전체에서 "가장 많이 반복되는 테마" 순서로 선정하세요.
5. 블로그 인사말, 구매 결정 서사("~ 하다가 결국 구매했습니다" 류), 광고 해시태그는 테마로 취급하지 마세요.
6. 단점 정보가 부족하면, 이 카테고리 제품이 일반적으로 갖는 한계를 전문가 관점에서 짧게 짚어주세요.
7. 태그는 [소재/디자인] [기능성] [무게/휴대성] [안전성] [내구성] [편의성] [브랜드신뢰도] 중 선택하세요.
8. 가격은 언급하지 마세요.

다음 JSON 형식으로만 답하세요 (설명 없이 JSON만):
{{
  "pros": [{{"tag":"태그", "point":"5~15자 핵심 문구", "reason":"근거 한 문장"}}],
  "cons": [{{"tag":"태그", "point":"5~15자 핵심 문구", "reason":"근거 한 문장"}}],
  "description": "제품 특징을 압축한 1~2문장"
}}
pros/cons는 각각 최대 3개, 테마 언급 빈도 높은 순."""
            resp = requests.post(
                "https://api.anthropic.com/v1/messages",
                headers={"x-api-key": api_key, "anthropic-version": "2023-06-01", "content-type": "application/json"},
                json={"model": "claude-sonnet-4-6", "max_tokens": 1200,
                      "messages": [{"role": "user", "content": prompt}]},
                timeout=25,
            )
            if resp.status_code == 200:
                data = resp.json()
                text_blocks = [b.get('text','') for b in data.get('content',[]) if b.get('type')=='text']
                raw = ''.join(text_blocks).strip().replace('```json','').replace('```','').strip()
                parsed = json.loads(raw)
                pros = parsed.get('pros', [])[:3]
                cons = parsed.get('cons', [])[:3]
                pros = [p if isinstance(p, dict) else {'tag':'', 'point':str(p), 'reason':''} for p in pros]
                cons = [c if isinstance(c, dict) else {'tag':'', 'point':str(c), 'reason':''} for c in cons]
                return pros, cons, parsed.get('description', '')
        except Exception:
            pass

    # Fallback: API 키가 없을 때 — 테마(속성) 사전 기반 키워드 매칭 + 감성 분류로 짧은 핵심 문구 생성
    return _theme_based_fallback(all_snippets, review_snippets, pro_snippets, con_snippets, official_snippets)


# 유아용품 공통 속성 테마 사전 — 리서치 전문가 관점에서 자주 언급되는 속성 16종
PRODUCT_THEMES = [
    {'id':'weight',    'kw':['가볍','가벼운','가벼워','경량','무게가 적','무게 적'], 'neg_kw':['무겁','무거워','무게가 있','묵직'],
     'pro':'작고 가볍다', 'con':'무게가 있는 편이다', 'tag':'무게/휴대성'},
    {'id':'fold',      'kw':['폴딩','접이','원터치','한손으로 접','접기 쉽','접는게 쉽'], 'neg_kw':['접기 어렵','접는게 불편','폴딩이 불편','접이가 힘'],
     'pro':'폴딩이 쉽다', 'con':'접이식 조작이 불편하다', 'tag':'기능성'},
    {'id':'seat',      'kw':['해먹시트','시트감','착석감','앉는 느낌이 편','시트가 편'], 'neg_kw':['시트가 좁','시트가 딱딱','착석감이 별로'],
     'pro':'해먹시트가 편하다', 'con':'시트 착석감이 아쉽다', 'tag':'편의성'},
    {'id':'breath',    'kw':['통풍','통기성','매쉬','시원하','바람이 잘 통'], 'neg_kw':['덥다','통풍이 안','땀이 차'],
     'pro':'통기성이 좋다', 'con':'통풍이 다소 아쉽다', 'tag':'소재/디자인'},
    {'id':'design',    'kw':['디자인이 예쁘','색상이 예쁘','예뻐서','디자인 만족','색감이 좋'], 'neg_kw':['디자인이 아쉽','색상 선택지가 적','칙칙'],
     'pro':'디자인·색감이 예쁘다', 'con':'색상 선택지가 제한적이다', 'tag':'소재/디자인'},
    {'id':'durability','kw':['튼튼','내구성이 좋','견고','단단하'], 'neg_kw':['내구성이 아쉽','약하다','금방 헐거워'],
     'pro':'프레임이 튼튼하다', 'con':'내구성이 다소 아쉽다', 'tag':'내구성'},
    {'id':'safety',    'kw':['안전벨트','안전하','충돌 보호','안전성이 좋'], 'neg_kw':['안전벨트가 불편','안전성이 아쉽'],
     'pro':'안전 기능이 우수하다', 'con':'안전 기능이 다소 미흡하다', 'tag':'안전성'},
    {'id':'storage',   'kw':['수납공간이 넉넉','바구니가 크','수납이 좋','짐 많이'], 'neg_kw':['수납공간이 작','수납이 부족','바구니가 작'],
     'pro':'수납공간이 넉넉하다', 'con':'수납공간이 부족하다', 'tag':'편의성'},
    {'id':'rotation',  'kw':['360도 회전','회전이 부드럽','방향전환이 쉽'], 'neg_kw':['회전이 뻑뻑','방향전환이 불편'],
     'pro':'360도 회전이 편리하다', 'con':'회전 조작이 뻑뻑하다', 'tag':'기능성'},
    {'id':'assembly',  'kw':['조립이 간단','조립이 쉽','설치가 쉬'], 'neg_kw':['조립이 복잡','조립이 어렵','설치가 오래'],
     'pro':'조립이 간단하다', 'con':'조립이 복잡한 편이다', 'tag':'편의성'},
    {'id':'wheel',     'kw':['바퀴가 부드럽','주행감이 좋','승차감이 좋'], 'neg_kw':['바퀴가 작','승차감이 아쉽','덜컹거려'],
     'pro':'바퀴 주행감이 좋다', 'con':'바퀴 승차감이 아쉽다', 'tag':'기능성'},
    {'id':'handle',    'kw':['손잡이 높이조절','손잡이가 편'], 'neg_kw':['손잡이가 불편','높이조절이 안'],
     'pro':'손잡이 높이조절이 편리하다', 'con':'손잡이 조작이 불편하다', 'tag':'편의성'},
    {'id':'size',      'kw':['부피가 작','콤팩트','크기가 작아 보관'], 'neg_kw':['부피가 커','크기가 커서 보관','자리를 많이'],
     'pro':'부피가 작아 보관이 쉽다', 'con':'부피가 커서 보관이 불편하다', 'tag':'무게/휴대성'},
    {'id':'service',   'kw':['as가 빠르','as 응대가 좋','서비스가 친절'], 'neg_kw':['as가 느리','문의 응대가 아쉽'],
     'pro':'A/S 대응이 빠르다', 'con':'A/S 대응이 느린 편이다', 'tag':'브랜드신뢰도'},
    {'id':'material',  'kw':['소재가 좋','원단이 고급','촉감이 좋'], 'neg_kw':['소재가 아쉽','원단이 얇','촉감이 별로'],
     'pro':'소재/원단 품질이 좋다', 'con':'소재가 다소 아쉽다', 'tag':'소재/디자인'},
    {'id':'space',     'kw':['공간을 적게','실내에서도 편','좁은 곳에서도'], 'neg_kw':['공간을 많이 차지','좁은 곳에서 불편'],
     'pro':'공간을 적게 차지한다', 'con':'실내 공간을 많이 차지한다', 'tag':'무게/휴대성'},
]


def _theme_based_fallback(all_snippets, review_snippets, pro_snippets, con_snippets, official_snippets):
    """리서치 전문가 방식의 테마 사전 매칭 — 원문을 그대로 노출하지 않고, 감지된 속성을 짧은 핵심 문구로 변환.
    긍정/부정 키워드 등장 빈도를 세어 TOP3 테마를 선정한다."""
    combined_pro_pool = ' '.join(pro_snippets + review_snippets + official_snippets)
    combined_con_pool = ' '.join(con_snippets + review_snippets)

    pro_scores, con_scores = [], []
    for theme in PRODUCT_THEMES:
        pro_hits = sum(combined_pro_pool.count(kw) for kw in theme['kw'])
        con_hits = sum(combined_con_pool.count(kw) for kw in theme['neg_kw'])
        con_hits += sum(combined_pro_pool.count(kw) for kw in theme['neg_kw'])
        if pro_hits > 0:
            pro_scores.append((pro_hits, theme))
        if con_hits > 0:
            con_scores.append((con_hits, theme))

    pro_scores.sort(key=lambda x: -x[0])
    con_scores.sort(key=lambda x: -x[0])

    def _to_items(scores, key):
        items = []
        for hits, theme in scores[:3]:
            items.append({
                'tag': theme['tag'],
                'point': theme[key],
                'reason': f"수집된 자료 {hits}건에서 관련 언급이 확인됨",
            })
        return items

    pros = _to_items(pro_scores, 'pro')
    cons = _to_items(con_scores, 'con')

    import re as _re_module
    BOILERPLATE_PATTERNS = [
        r'안녕하세요', r'^오늘은', r'소개해드릴게요', r'소개해드리겠습니다', r'포스팅',
        r'추천드립니다$', r'추천드려요$', r'가져왔습니다', r'^구매했어요', r'^구매했습니다',
        r'해시태그', r'^<<.*>>$', r'^#', r'결국.*이다!?$', r'최종 선택',
        r'큰맘 먹고', r'구매하게 되었습니다', r'구매하게 됐습니다', r'구입하게 되었습니다',
        r'결정하게 되었습니다', r'선택하게 되었습니다', r'고민 끝에', r'고민하다가',
    ]
    def _is_boilerplate(s):
        return any(_re_module.search(pat, s) for pat in BOILERPLATE_PATTERNS)
    clean_desc_pool = [s for s in (official_snippets + review_snippets) if not _is_boilerplate(s) and len(s) >= 12]
    description = clean_desc_pool[0] if clean_desc_pool else ''

    return pros, cons, description


@app.route("/api/competitor/fetch-product", methods=["POST"])
@login_required
def api_competitor_fetch_product():
    """특정 타사 제품(브랜드+모델명)의 상세 리서치 수집 및 저장"""
    d = request.json or {}
    category = d.get('category', '').strip()
    brand = d.get('brand', '').strip()
    product_name = d.get('product_name', '').strip()
    if not (category and brand and product_name):
        return jsonify({'ok': False, 'msg': '품목/브랜드/제품명이 필요합니다'}), 400

    result = _research_product('competitor', category, brand, product_name)
    if not result:
        return jsonify({'ok': False, 'msg': '검색 결과가 없습니다. 제품명을 다르게 시도해보세요'}), 404

    conn = get_db()
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn.execute("""INSERT INTO product_research
        (side, category, brand, product_name, price_text, pros, cons, description,
         review_snippets, source_titles, source_urls, fetched_at, product_type)
        VALUES('competitor',?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(side, category, brand, product_name) DO UPDATE SET
        price_text=excluded.price_text, pros=excluded.pros, cons=excluded.cons,
        description=excluded.description, review_snippets=excluded.review_snippets,
        source_titles=excluded.source_titles, source_urls=excluded.source_urls,
        fetched_at=excluded.fetched_at, product_type=excluded.product_type""",
        (category, brand, product_name, result['price_text'],
         json.dumps(result['pros'], ensure_ascii=False), json.dumps(result['cons'], ensure_ascii=False),
         result['description'], json.dumps(result['review_snippets'], ensure_ascii=False),
         ' | '.join(result['source_titles']), ' | '.join(result['source_urls']), now_str,
         result.get('product_type','')))
    conn.commit(); conn.close()

    return jsonify({'ok': True, **result, 'fetched_at': now_str})


@app.route("/api/competitor/fetch-our-product", methods=["POST"])
@login_required
def api_competitor_fetch_our_product():
    """자사 제품의 외부 리뷰 기반 장단점 리서치 수집 및 저장"""
    d = request.json or {}
    category = d.get('category', '').strip()
    brand = d.get('brand', '').strip()
    product_name = d.get('product_name', '').strip()
    if not (category and brand and product_name):
        return jsonify({'ok': False, 'msg': '품목/브랜드/제품명이 필요합니다'}), 400

    result = _research_product('ours', category, brand, product_name)
    if not result:
        # 검색 결과가 없어도 내부 브랜드 강점으로 최소한의 데이터 구성
        base_strength = OUR_BRAND_STRENGTHS.get(brand, '')
        result = {'product_name': product_name, 'price_text': '',
                   'pros': [base_strength] if base_strength else [],
                   'cons': [], 'description': '', 'review_snippets': [],
                   'source_titles': [], 'source_urls': [],
                   'product_type': OUR_PRODUCT_TYPE.get(category, {}).get(product_name, '')}

    conn = get_db()
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn.execute("""INSERT INTO product_research
        (side, category, brand, product_name, price_text, pros, cons, description,
         review_snippets, source_titles, source_urls, fetched_at, product_type)
        VALUES('ours',?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(side, category, brand, product_name) DO UPDATE SET
        price_text=excluded.price_text, pros=excluded.pros, cons=excluded.cons,
        description=excluded.description, review_snippets=excluded.review_snippets,
        source_titles=excluded.source_titles, source_urls=excluded.source_urls,
        fetched_at=excluded.fetched_at, product_type=excluded.product_type""",
        (category, brand, product_name, result['price_text'],
         json.dumps(result['pros'], ensure_ascii=False), json.dumps(result['cons'], ensure_ascii=False),
         result['description'], json.dumps(result['review_snippets'], ensure_ascii=False),
         ' | '.join(result['source_titles']), ' | '.join(result['source_urls']), now_str,
         result.get('product_type','')))
    conn.commit(); conn.close()

    return jsonify({'ok': True, **result, 'fetched_at': now_str})


@app.route("/api/competitor/research/delete", methods=["POST"])
@login_required
def api_competitor_research_delete():
    """수집된 제품 리서치 삭제"""
    d = request.json or {}
    side = d.get('side', '').strip()
    category = d.get('category', '').strip()
    brand = d.get('brand', '').strip()
    product_name = d.get('product_name', '').strip()
    if not all([side, category, brand, product_name]):
        return jsonify({'ok': False, 'msg': '필요한 정보가 부족합니다'}), 400
    conn = get_db()
    conn.execute("""DELETE FROM product_research
        WHERE side=? AND category=? AND brand=? AND product_name=?""",
        (side, category, brand, product_name))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


OUR_BRAND_STRENGTHS = {
    '줄즈':      'SNS 바이럴 확산력과 트렌디한 색상 구성, 재구매율이 높은 실용적 유모차',
    '레카로':    '독일 안전 인증 기반 신뢰도, 카시트 전문 브랜드로서의 전문성',
    '엔픽스':    '국내 브랜드 특유의 가성비와 A/S 접근성, 국내 육아 환경에 최적화',
    '카오스':    '프리미엄 하이체어 라인, 원목 소재와 오래 쓸 수 있는 확장성',
    '원더폴드':  '웨건 시장 국내 독점적 포지션, 다인승 특화 설계',
    'ABC디자인': '유럽 감성 디자인과 패밀리 브랜드 이미지, 소재 고급감',
    '타프토이즈': '유아 발달단계별 완구 전문성, 선물/사은품 수요 대응',
}


@app.route("/api/competitor/research")
@login_required
def api_competitor_research_get():
    """저장된 제품 리서치 데이터 조회 (자사/타사)"""
    side = request.args.get('side', '')
    category = request.args.get('category', '')
    brand = request.args.get('brand', '')
    conn = get_db()
    q = "SELECT * FROM product_research WHERE 1=1"
    params = []
    if side: q += " AND side=?"; params.append(side)
    if category: q += " AND category=?"; params.append(category)
    if brand: q += " AND brand=?"; params.append(brand)
    q += " ORDER BY fetched_at DESC"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()
    for r in rows:
        try: r['pros'] = json.loads(r.get('pros') or '[]')
        except: r['pros'] = []
        try: r['cons'] = json.loads(r.get('cons') or '[]')
        except: r['cons'] = []
    return jsonify(rows)


@app.route("/api/competitor/compare", methods=["POST"])
@login_required
def api_competitor_compare():
    """자사 제품 vs 타사 제품(구체적 모델) 비교 분석 생성 — 축적된 리서치 데이터 기반"""
    d = request.json or {}
    category = d.get('category', '').strip()
    our_brand = d.get('our_brand', '').strip()
    our_product = d.get('our_product', '').strip()
    competitor_brand = d.get('competitor_brand', '').strip()
    competitor_product = d.get('competitor_product', '').strip()

    if not all([category, our_brand, our_product, competitor_brand, competitor_product]):
        return jsonify({'ok': False, 'msg': '자사 제품과 타사 제품을 모두 선택해주세요'}), 400

    conn = get_db()
    our_row = conn.execute("""SELECT * FROM product_research
        WHERE side='ours' AND category=? AND brand=? AND product_name=?""",
        (category, our_brand, our_product)).fetchone()
    comp_row = conn.execute("""SELECT * FROM product_research
        WHERE side='competitor' AND category=? AND brand=? AND product_name=?""",
        (category, competitor_brand, competitor_product)).fetchone()
    conn.close()

    if not comp_row:
        return jsonify({'ok': False, 'msg': '먼저 타사 제품 정보를 불러와주세요'}), 400

    our_data = dict(our_row) if our_row else {
        'pros': '[]', 'cons': '[]', 'description': '', 'price_text': ''
    }
    comp_data = dict(comp_row)

    comparison = generate_comparison(
        category, our_brand, our_product, our_data,
        competitor_brand, competitor_product, comp_data)

    conn = get_db()
    conn.execute("""INSERT INTO competitor_comparison
        (category, our_product, competitor_brand, competitor_product, comparison_text, created_at)
        VALUES(?,?,?,?,?,?)""",
        (category, our_product, competitor_brand, competitor_product,
         json.dumps(comparison, ensure_ascii=False), datetime.now().strftime('%Y-%m-%d %H:%M')))
    conn.commit(); conn.close()

    return jsonify({'ok': True, 'comparison': comparison})


@app.route("/api/competitor/type-options")
@login_required
def api_competitor_type_options():
    """카테고리 내에서 리서치가 축적된 제품 유형 목록 반환 (휴대용/절충형/디럭스 등)"""
    category = request.args.get('category', '')
    type_order = PRODUCT_TYPE_ORDER.get(category, [])
    conn = get_db()
    rows = conn.execute("""
        SELECT DISTINCT product_type FROM product_research
        WHERE category=? AND product_type!=''
    """, (category,)).fetchall()
    conn.close()
    found_types = set(r[0] for r in rows)
    # 정해진 순서대로, 실제 데이터가 있는 유형만 반환
    ordered = [t for t in type_order if t in found_types]
    # 순서에 없는 유형도 혹시 있으면 추가
    ordered += [t for t in found_types if t not in ordered]
    return jsonify(ordered)


@app.route("/api/competitor/type-compare")
@login_required
def api_competitor_type_compare():
    """제품 유형(휴대용/절충형/디럭스 등) 단위로 자사 vs 모든 타사 제품 일괄 비교"""
    category = request.args.get('category', '')
    product_type = request.args.get('product_type', '')
    if not category or not product_type:
        return jsonify({'ok': False, 'msg': '품목과 유형을 선택해주세요'}), 400

    conn = get_db()
    our_rows = [dict(r) for r in conn.execute("""
        SELECT * FROM product_research WHERE side='ours' AND category=? AND product_type=?
        ORDER BY brand, product_name
    """, (category, product_type)).fetchall()]
    comp_rows = [dict(r) for r in conn.execute("""
        SELECT * FROM product_research WHERE side='competitor' AND category=? AND product_type=?
        ORDER BY brand, product_name
    """, (category, product_type)).fetchall()]
    conn.close()

    def _parse_row(r):
        try: r['pros'] = json.loads(r.get('pros') or '[]')
        except: r['pros'] = []
        try: r['cons'] = json.loads(r.get('cons') or '[]')
        except: r['cons'] = []
        r['pros'] = [p if isinstance(p, dict) else {'tag':'','point':str(p),'reason':''} for p in r['pros']]
        r['cons'] = [c if isinstance(c, dict) else {'tag':'','point':str(c),'reason':''} for c in r['cons']]
        return r

    our_rows = [_parse_row(r) for r in our_rows]
    comp_rows = [_parse_row(r) for r in comp_rows]

    if not our_rows and not comp_rows:
        return jsonify({'ok': False, 'msg': '이 유형에 리서치된 제품이 없습니다. 먼저 개별 제품 리서치를 수집해주세요'}), 404

    return jsonify({'ok': True, 'category': category, 'product_type': product_type,
                     'our_products': our_rows, 'competitor_products': comp_rows})


@app.route("/api/competitor/export-xlsx")
@login_required
def api_competitor_export_xlsx():
    """비교 리포트 엑셀 다운로드 — 단일 제품 비교(mode=single) 또는 유형별 일괄 비교(mode=type)"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    mode = request.args.get('mode', 'single')
    category = request.args.get('category', '')
    FNAME = '맑은 고딕'
    def mf(h): return PatternFill("solid", fgColor=h)
    thin = Side(style='thin', color='E5E7EB')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='center', wrap_text=True)

    wb = openpyxl.Workbook()
    ws = wb.active

    def _parse_items(raw):
        try: items = json.loads(raw or '[]')
        except: items = []
        return [it if isinstance(it, dict) else {'tag':'','point':str(it),'reason':''} for it in items]

    def _write_items_cell(ws, ri, ci, items, label_color):
        lines = []
        for it in items:
            tag = f"[{it.get('tag')}] " if it.get('tag') else ''
            lines.append(f"• {tag}{it.get('point','')}")
            if it.get('reason'):
                lines.append(f"   → {it.get('reason')}")
        c = ws.cell(row=ri, column=ci, value='\n'.join(lines) if lines else '수집된 정보 없음')
        c.font = Font(size=9, name=FNAME, color='1F2937')
        c.alignment = left
        c.border = bdr
        return c

    if mode == 'single':
        our_brand = request.args.get('our_brand','')
        our_product = request.args.get('our_product','')
        competitor_brand = request.args.get('competitor_brand','')
        competitor_product = request.args.get('competitor_product','')

        conn = get_db()
        our_row = conn.execute("""SELECT * FROM product_research
            WHERE side='ours' AND category=? AND brand=? AND product_name=?""",
            (category, our_brand, our_product)).fetchone()
        comp_row = conn.execute("""SELECT * FROM product_research
            WHERE side='competitor' AND category=? AND brand=? AND product_name=?""",
            (category, competitor_brand, competitor_product)).fetchone()
        conn.close()
        our_data = dict(our_row) if our_row else {'pros':'[]','cons':'[]','description':''}
        comp_data = dict(comp_row) if comp_row else {'pros':'[]','cons':'[]','description':''}

        comparison = generate_comparison(category, our_brand, our_product, our_data,
                                          competitor_brand, competitor_product, comp_data)

        ws.title = f'{our_product[:10]}_vs_{competitor_product[:10]}'[:31]
        ws.merge_cells('A1:B1')
        c = ws.cell(row=1, column=1, value=f'{our_brand} {our_product}  vs  {competitor_brand} {competitor_product}   ({category} 비교 리포트)')
        c.font = Font(bold=True, size=13, name=FNAME, color='1F2937'); c.alignment = ctr
        ws.row_dimensions[1].height = 26

        ri = 2
        if comparison.get('summary'):
            ws.merge_cells(f'A{ri}:B{ri}')
            c = ws.cell(row=ri, column=1, value=f"핵심 요약: {comparison['summary']}")
            c.font = Font(bold=True, size=10, name=FNAME, color='2563EB'); c.fill = mf('EFF6FF'); c.alignment = left
            ws.row_dimensions[ri].height = 30
            ri += 2

        headers = [f'{our_brand} {our_product}', f'{competitor_brand} {competitor_product}']
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row=ri, column=ci, value=h)
            c.font = Font(bold=True, size=10, name=FNAME, color='374151'); c.fill = mf('F3F4F6'); c.border = bdr; c.alignment = ctr
        ws.row_dimensions[ri].height = 20
        ri += 1

        ws.cell(row=ri, column=1, value='장점').font = Font(bold=True, size=9, name=FNAME, color='16A34A')
        r0 = ri
        ws.merge_cells(f'A{ri}:A{ri}')
        _write_items_cell(ws, ri, 1, comparison.get('our_pros',[]), 'green')
        _write_items_cell(ws, ri, 2, comparison.get('competitor_pros',[]), 'green')
        ws.row_dimensions[ri].height = 120
        ri += 1

        _write_items_cell(ws, ri, 1, comparison.get('our_cons',[]), 'red')
        _write_items_cell(ws, ri, 2, comparison.get('competitor_cons',[]), 'red')
        ws.row_dimensions[ri].height = 90
        ri += 2

        ws.merge_cells(f'A{ri}:B{ri}')
        c = ws.cell(row=ri, column=1, value='영업 실전 포인트')
        c.font = Font(bold=True, size=11, name=FNAME, color='1F2937'); ri += 1
        for i, p in enumerate(comparison.get('selling_points', []), 1):
            ws.merge_cells(f'A{ri}:B{ri}')
            c = ws.cell(row=ri, column=1, value=f"{i}. {p}")
            c.font = Font(size=9, name=FNAME, color='374151'); c.alignment = left
            ws.row_dimensions[ri].height = 34
            ri += 1

        ws.column_dimensions['A'].width = 55
        ws.column_dimensions['B'].width = 55
        fname = f'타사비교_{our_product}_vs_{competitor_product}.xlsx'

    else:  # mode == 'type' — 유형별 일괄 비교
        product_type = request.args.get('product_type', '')
        conn = get_db()
        our_rows = [dict(r) for r in conn.execute("""
            SELECT * FROM product_research WHERE side='ours' AND category=? AND product_type=?
            ORDER BY brand, product_name""", (category, product_type)).fetchall()]
        comp_rows = [dict(r) for r in conn.execute("""
            SELECT * FROM product_research WHERE side='competitor' AND category=? AND product_type=?
            ORDER BY brand, product_name""", (category, product_type)).fetchall()]
        conn.close()

        all_rows = our_rows + comp_rows
        ws.title = f'{category}_{product_type}'[:31]
        ncol = len(all_rows)
        if ncol == 0:
            ws.cell(row=1, column=1, value='데이터 없음')
        else:
            ws.merge_cells(f'A1:{get_column_letter(ncol+1)}1')
            c = ws.cell(row=1, column=1, value=f'{category} · {product_type} 유형 일괄 비교 리포트')
            c.font = Font(bold=True, size=13, name=FNAME, color='1F2937'); c.alignment = ctr
            ws.row_dimensions[1].height = 26

            ri = 3
            ws.cell(row=ri, column=1, value='').fill = mf('F3F4F6')
            for ci, r in enumerate(all_rows, 2):
                side_label = '자사' if r['side'] == 'ours' else '경쟁사'
                c = ws.cell(row=ri, column=ci, value=f"[{side_label}] {r['brand']} {r['product_name']}")
                c.font = Font(bold=True, size=10, name=FNAME, color='FFFFFF' if r['side']=='ours' else '374151')
                c.fill = mf('2563EB' if r['side']=='ours' else 'F3F4F6')
                c.border = bdr; c.alignment = ctr
                ws.column_dimensions[get_column_letter(ci)].width = 40
            ws.row_dimensions[ri].height = 22
            ri += 1

            c = ws.cell(row=ri, column=1, value='장점')
            c.font = Font(bold=True, size=9, name=FNAME, color='16A34A'); c.border = bdr
            for ci, r in enumerate(all_rows, 2):
                _write_items_cell(ws, ri, ci, _parse_items(r.get('pros')), 'green')
            ws.row_dimensions[ri].height = 140
            ri += 1

            c = ws.cell(row=ri, column=1, value='단점')
            c.font = Font(bold=True, size=9, name=FNAME, color='DC2626'); c.border = bdr
            for ci, r in enumerate(all_rows, 2):
                _write_items_cell(ws, ri, ci, _parse_items(r.get('cons')), 'red')
            ws.row_dimensions[ri].height = 110
            ri += 1

            c = ws.cell(row=ri, column=1, value='제품 설명')
            c.font = Font(bold=True, size=9, name=FNAME, color='6B7280'); c.border = bdr
            for ci, r in enumerate(all_rows, 2):
                c2 = ws.cell(row=ri, column=ci, value=r.get('description','') or '—')
                c2.font = Font(size=9, name=FNAME, color='6B7280'); c2.alignment = left; c2.border = bdr
            ws.row_dimensions[ri].height = 50

            ws.column_dimensions['A'].width = 12
        fname = f'타사비교_{category}_{product_type}_일괄비교.xlsx'

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=fname)


def generate_comparison(category, our_brand, our_product, our_data,
                          competitor_brand, competitor_product, comp_data):
    """축적된 상세 리서치 데이터를 기반으로 제품 단위 심층 비교 분석 생성 (이유 포함 구조)"""
    api_key = os.environ.get('ANTHROPIC_API_KEY', '')

    def _load_items(raw_json):
        try: items = json.loads(raw_json or '[]')
        except: items = []
        return [it if isinstance(it, dict) else {'tag':'', 'point':str(it), 'reason':''} for it in items]

    our_pros_raw  = _load_items(our_data.get('pros'))
    our_cons_raw  = _load_items(our_data.get('cons'))
    comp_pros_raw = _load_items(comp_data.get('pros'))
    comp_cons_raw = _load_items(comp_data.get('cons'))
    try: our_reviews = json.loads(our_data.get('review_snippets') or '[]')
    except: our_reviews = []
    try: comp_reviews = json.loads(comp_data.get('review_snippets') or '[]')
    except: comp_reviews = []

    fallback_strength = OUR_BRAND_STRENGTHS.get(our_brand, '국내 유통망과 사후관리 대응력')

    def _fmt_items(items):
        return '; '.join(f"[{it.get('tag','')}] {it.get('point','')} (이유: {it.get('reason','')})" for it in items) or '(없음)'

    if api_key:
        try:
            import requests
            prompt = f"""당신은 유아용품 업계 15년차 상품기획/영업 전문가이자 마케터입니다. 이 자료는 실제 매장 영업 현장에서 고객 응대용으로 쓰입니다.
아래 실제 수집된 리뷰·설명 데이터를 근거로 두 제품을 심층 비교 분석해주세요.
정형화된 뻔한 비교("A/S가 좋다", "국내 유통이 강점이다" 같은 상투적 표현 금지)가 아니라, 실제 데이터에 기반한 구체적이고 날카로운 비교를 원합니다.

[품목] {category}

[자사 제품] {our_brand} {our_product}
- 제품 설명: {our_data.get('description','')}
- 기존 분석 장점: {_fmt_items(our_pros_raw)}
- 기존 분석 단점: {_fmt_items(our_cons_raw)}
- 원본 리뷰/설명 조각들: {' / '.join(our_reviews[:8])}

[경쟁 제품] {competitor_brand} {competitor_product}
- 제품 설명: {comp_data.get('description','')}
- 기존 분석 장점: {_fmt_items(comp_pros_raw)}
- 기존 분석 단점: {_fmt_items(comp_cons_raw)}
- 원본 리뷰/설명 조각들: {' / '.join(comp_reviews[:8])}

작성 원칙 (매우 중요 — 반드시 "왜 그런지" 이유를 포함):
1. 각 제품마다 TOP3 장점, TOP3 단점만 선별하세요. 산발적 언급보다 여러 자료에서 공통되는 포인트를 우선하세요.
2. 각 항목은 point(무엇이 좋은지/아쉬운지)와 reason(왜 그런지, 어떤 상황·어떤 고객에게 실질적 이점/불편이 되는지)을 반드시 함께 작성하세요. "추천합니다"처럼 이유 없는 결론만 쓰지 마세요.
3. 태그는 [소재/디자인] [기능성] [무게/휴대성] [안전성] [내구성] [편의성] [브랜드신뢰도] 중 선택하세요.
4. 실제 데이터에 없는 내용은 지어내지 마세요. 완결된 문장으로 다듬는 것은 필수입니다.
5. 가격은 절대 언급하지 마세요.
6. 영업 포인트는 반드시 위에서 도출한 TOP3 장단점(특히 reason)을 근거로, "고객이 경쟁사 제품을 언급하며 망설일 때 이렇게 응대하라"는 구체적 실전 화법으로 작성하세요. 일반론 금지, 왜 그렇게 응대해야 하는지 이유가 드러나야 합니다.
7. 원본 리뷰 조각 중 블로그 인사말("안녕하세요"), 홍보 해시태그, "~추천드립니다", "구매했어요" 같은 광고성/서두 문구는 절대 장점·단점 내용으로 쓰지 마세요.
8. 같은 제품의 장점과 단점이 서로 겹치는 내용이 되지 않게 하고, 자사와 경쟁사의 장점끼리도 동일한 문구가 반복되지 않게 각각 고유한 포인트로 작성하세요.

다음 JSON 형식으로만 답하세요 (설명 없이 JSON만):
{{
  "summary": "누가 봐도 한눈에 이해되는 비교 결론 한 문장",
  "competitor_pros": [{{"tag":"태그","point":"무엇이 좋은지","reason":"왜 좋은지 구체적으로"}}],
  "competitor_cons": [{{"tag":"태그","point":"무엇이 아쉬운지","reason":"왜 아쉬운지 구체적으로"}}],
  "our_pros": [{{"tag":"태그","point":"무엇이 좋은지","reason":"왜 좋은지 구체적으로"}}],
  "our_cons": [{{"tag":"태그","point":"무엇이 아쉬운지(최대2개)","reason":"왜 아쉬운지, 정직하게"}}],
  "selling_points": ["이번 비교의 구체적 장단점과 이유를 인용한 실전 응대 화법 3~5개"]
}}"""
            resp = requests.post(
                "https://api.anthropic.com/v1/messages",
                headers={"x-api-key": api_key, "anthropic-version": "2023-06-01", "content-type": "application/json"},
                json={"model": "claude-sonnet-4-6", "max_tokens": 1600,
                      "messages": [{"role": "user", "content": prompt}]},
                timeout=25,
            )
            if resp.status_code == 200:
                data = resp.json()
                text_blocks = [b.get('text','') for b in data.get('content',[]) if b.get('type')=='text']
                raw = ''.join(text_blocks).strip().replace('```json','').replace('```','').strip()
                parsed = json.loads(raw)
                required = ['competitor_pros','competitor_cons','our_pros','selling_points']
                if all(k in parsed for k in required):
                    parsed.setdefault('our_cons', [])
                    parsed.setdefault('summary', '')
                    return parsed
        except Exception:
            pass

    # Fallback: 원본 데이터(이미 point+reason 구조) 그대로 노출
    return {
        'summary': f"{our_brand} {our_product}와 {competitor_brand} {competitor_product}의 수집된 리뷰 데이터를 비교했습니다.",
        'competitor_pros': comp_pros_raw[:3] or [{'tag':'','point':f"{competitor_brand} {competitor_product}에 대한 장점 정보가 충분히 수집되지 않았습니다",'reason':''}],
        'competitor_cons': comp_cons_raw[:3] or [{'tag':'','point':"단점 정보가 충분히 수집되지 않았습니다",'reason':''}],
        'our_pros': our_pros_raw[:3] or [{'tag':'','point':fallback_strength,'reason':''}],
        'our_cons': our_cons_raw[:2],
        'selling_points': [
            "실물 체험 및 매장 상담을 통해 고객이 직접 비교해보고 확신을 갖도록 안내해주세요.",
            "국내 정식 유통 채널을 통한 신속한 A/S 대응 가능 여부를 강조해주세요.",
        ],
    }




# ── SNS 활용 매장 API ────────────────────────────────
@app.route("/api/sns/search", methods=["POST"])
@login_required
def api_sns_search():
    """네이버 블로그 검색으로 매장별 블로그 현황 자동 분석"""
    import urllib.request, urllib.parse, os, re
    from datetime import datetime as dt2

    sellers = request.json.get('sellers', [])
    if not sellers:
        return jsonify({'ok': False, 'msg': '매장명 없음'}), 400

    client_id     = os.environ.get('NAVER_CLIENT_ID',     'InqUUQfvWZN1rAZM4whk')
    client_secret = os.environ.get('NAVER_CLIENT_SECRET', 'fXYMLK1N1X')

    def strip_tags(s): return re.sub('<[^>]+>', '', s or '')

    def naver_endpoint(endpoint, query, display=20, sort='date'):
        url = (f'https://openapi.naver.com/v1/search/{endpoint}.json?query='
               + urllib.parse.quote(query) + f'&display={display}&sort={sort}')
        req = urllib.request.Request(url)
        req.add_header('X-Naver-Client-Id',     client_id)
        req.add_header('X-Naver-Client-Secret', client_secret)
        # 수정4: 매장 1건당 최대 5회 네이버 API를 순차 호출하다보니(블로그/카페/웹문서×2+인스타+지역보조),
        # 호출 하나가 느려지면 배치 전체 응답이 지연되어 플랫폼/프록시 타임아웃으로 HTML 오류 페이지가
        # 내려오고, 프론트에서 "Unexpected token '<'" 로 보이는 원인이 됐다. 호출당 제한 시간을 줄여
        # 느린 호출이 전체를 지연시키지 않도록 한다.
        with urllib.request.urlopen(req, timeout=6) as r:
            return json.loads(r.read().decode('utf-8'))

    def naver_blog(query, display=20, sort='date'):
        """수정1: 네이버 블로그 + 카페(커뮤니티 후기) + 웹문서(인스타/유튜브 등 외부 링크 포함) 통합 검색
        — 네이버는 인스타그램 공식 검색 API를 제공하지 않으므로, 카페·웹문서 검색으로 커버리지를 넓힘"""
        total = 0
        all_items = []
        for endpoint, per_display in [('blog', display), ('cafearticle', max(display//2, 5)), ('webkr', max(display//2, 5))]:
            try:
                res = naver_endpoint(endpoint, query, display=per_display, sort=sort if endpoint=='blog' else 'sim')
                total += res.get('total', 0)
                for item in res.get('items', []):
                    item['_source'] = endpoint
                    all_items.append(item)
            except Exception:
                continue
        # 블로그 우선, 날짜 최신순 정렬 시도 (postdate 없는 카페/웹 항목은 뒤로)
        all_items.sort(key=lambda x: x.get('postdate', ''), reverse=True)
        return {'total': total, 'items': all_items}

    def parse_date(s):
        try: return f"{s[:4]}-{s[4:6]}-{s[6:8]}"
        except: return ''

    def calc_score(total, latest, recent_30d, has_product):
        score = 0
        # 총 게시글 수 (최대 30점)
        if total >= 200: score += 30
        elif total >= 100: score += 25
        elif total >= 50:  score += 20
        elif total >= 20:  score += 15
        elif total >= 5:   score += 10
        elif total >= 1:   score += 5
        # 최근 글 날짜 (최대 40점)
        if latest:
            try:
                days = (dt2.now() - dt2.strptime(latest, '%Y-%m-%d')).days
                if   days <= 7:   score += 40
                elif days <= 14:  score += 35
                elif days <= 30:  score += 28
                elif days <= 60:  score += 20
                elif days <= 90:  score += 12
                elif days <= 180: score += 6
                elif days <= 365: score += 2
            except: pass
        # 30일 이내 게시글 수 (최대 20점)
        if   recent_30d >= 20: score += 20
        elif recent_30d >= 10: score += 16
        elif recent_30d >= 5:  score += 12
        elif recent_30d >= 3:  score += 8
        elif recent_30d >= 1:  score += 4
        # 제품 관련 포스팅 (10점)
        if has_product: score += 10
        return min(score, 100)

    def grade(score):
        if score >= 80: return 'A'
        if score >= 60: return 'B'
        if score >= 40: return 'C'
        if score >= 20: return 'D'
        return 'E'

    PRODUCT_KEYWORDS = ['엔픽스','줄즈','레카로','원더폴드','카오스','타프토이즈',
                        '유모차','카시트','보행기','웨건','하이체어','유아용품']
    # 자사 브랜드 키워드 (수정3: 전체 자사 브랜드)
    OUR_BRANDS = [
        '엔픽스', 'ENFIX', 'enfix',
        '줄즈', 'Joie', 'joie', 'JOIE',
        '레카로', 'Recaro', 'RECARO',
        '원더폴드', 'Wonderfold', 'WONDERFOLD',
        '카오스', 'Kaos',
        'ABC디자인', 'ABC Design', 'abc디자인',
        '타프토이즈', 'Taf Toys', 'TAFTOYS',
    ]

    results = []
    conn_insta = get_db()  # 수정1: 기등록된 인스타 인증 게시물 점수를 조회해 네이버 점수와 합산
    insta_bonus_map = {}
    for r in conn_insta.execute("SELECT seller_name, SUM(score) FROM instagram_post GROUP BY seller_name").fetchall():
        insta_bonus_map[r[0]] = r[1] or 0
    # 수정3: 매장에 등록된 공식 블로그 URL — 해당 도메인 글만 "자사 발행"으로 신뢰도 높게 인정
    own_blog_url_map = {}
    for r in conn_insta.execute("SELECT seller_name, blog_url FROM sns_info WHERE blog_url!=''").fetchall():
        own_blog_url_map[r[0]] = r[1]
    # 수정5: 판매처 관리(branches)에 등록된 주소 — 매장명만으로 특정이 어려운 글도
    # "그 지역에서 발행된 자사 제품 글"로 보강 매칭할 수 있도록 지역(구/동/로 등) 힌트를 뽑아둔다.
    addr_by_norm_name = {}
    for r in conn_insta.execute("SELECT name, address FROM branches WHERE address IS NOT NULL AND address!=''").fetchall():
        nm = (r[0] or '').replace(' ', '')
        if nm:
            addr_by_norm_name[nm] = r[1]
    conn_insta.close()

    def _find_branch_address(seller_name):
        """매장명으로 branches.address 를 찾는다 — 별칭/통합 규칙까지 고려."""
        cand = resolve_seller(seller_name).replace(' ', '')
        if cand in addr_by_norm_name:
            return addr_by_norm_name[cand]
        seller_norm = (seller_name or '').replace(' ', '')
        for canon, aliases in STORE_MERGE_RULES.items():
            canon_norm = canon.replace(' ', '')
            alias_norms = [a.replace(' ', '') for a in aliases]
            if seller_norm in ([canon_norm] + alias_norms) or cand in ([canon_norm] + alias_norms):
                return addr_by_norm_name.get(canon_norm, '')
        return ''

    def _address_area_tokens(addr):
        """주소에서 '구/동/읍/면/로/길' 등 지역을 특정할 수 있는 토큰만 추출 (시/도 단위는 너무 광범위해 제외)."""
        if not addr:
            return []
        toks = re.findall(r'[가-힣]{2,}(?:구|동|읍|면|로|길)\b', addr)
        return toks[-2:]  # 가장 세부적인 단위(보통 동/로 + 그 앞 구) 위주로 최대 2개

    for seller in sellers[:50]:
        res = {'seller_name': seller, 'ok': False, 'error': '',
               'blog_total': 0, 'blog_latest': '', 'blog_recent_30d': 0,
               'blog_score': 0, 'blog_grade': 'E', 'blog_platform': '',
               'blog_has_product_post': 0, 'blog_recent_titles': '', 'blog_recent_links': '', 'blog_keywords': '',
               'blog_product_promo': '', 'blog_promo_count': 0, 'blog_promo_latest': '', 'instagram_handle': ''}
        try:
            clean = seller.replace('_', ' ').strip()
            d = naver_blog(clean, 20, 'date')
            raw_items = d.get('items', [])

            # 수정: 인스타그램 게시물을 더 적극적으로 포착하기 위한 전용 검색 (webkr에 instagram.com 도메인 힌트 추가)
            try:
                insta_d = naver_endpoint('webkr', f'{clean} instagram.com', display=10, sort='sim')
                for item in insta_d.get('items', []):
                    if 'instagram.com' in item.get('link',''):
                        item['_source'] = 'webkr'
                        raw_items.append(item)
            except Exception:
                pass

            # 수정5: 매장 주소(지역) 기반 보조 검색 — 매장명만으로는 잡히지 않는 글도
            # "주소 지역명 + 매장명" 쿼리로 추가 탐색해 커버리지를 넓힌다.
            branch_address = _find_branch_address(seller)
            area_tokens = _address_area_tokens(branch_address)
            if area_tokens:
                try:
                    addr_d = naver_blog(f'{clean} {area_tokens[-1]}', 10, 'date')
                    existing_links = {i.get('link','') for i in raw_items}
                    for item in addr_d.get('items', []):
                        if item.get('link','') not in existing_links:
                            raw_items.append(item)
                            existing_links.add(item.get('link',''))
                except Exception:
                    pass

            # 수정4: 매장명과 실제 관련 있는 게시물만 남기기
            # — 네이버 검색은 매장명으로 검색해도 전혀 무관한 글(같은 단어가 들어간 다른 가게·뉴스·일반 게시물 등)을
            #   섞어 반환하는 경우가 많아, "최근 포스팅 제목"에 전혀 다른 내용이 끼는 원인이 됐다.
            #   제목+본문(공백 제거)에 매장명을 이루는 핵심 토큰이 전부 포함된 글만 "이 매장 관련 글"로 신뢰한다.
            #   (수정5) 매장명이 정확히 등장하지 않아도, 등록된 주소의 지역 토큰(구/동/로 등)과
            #   자사 브랜드/제품 키워드가 함께 나오면 "그 지역 매장에서 발행된 자사 제품 글"로 보고 인정한다.
            seller_tokens = [t for t in re.split(r'\s+', clean) if len(t) >= 2]
            def _is_relevant(it):
                title = strip_tags(it.get('title', ''))
                desc = strip_tags(it.get('description', ''))
                text = title + ' ' + desc
                title_ns = title.replace(' ', '')
                full_ns = text.replace(' ', '')
                if seller_tokens:
                    toks = [t.replace(' ', '') for t in seller_tokens]
                    # 제목에 매장명이 직접 등장하면 확실히 이 매장 글로 인정한다
                    if all(tok in title_ns for tok in toks):
                        return True
                    # 수정4: 매장명이 '본문 설명'에만 등장하는 경우는, 여러 업체를 한데 묶어 소개하는
                    # 맛집/지역정보 모음 글 같은 데 매장명만 스쳐 지나가듯 언급됐을 뿐인 경우가 많다
                    # (예: 영통 지역 정보 모음 글에 '베이비하우스 영통점'이 한 줄 언급되고, 정작 글
                    # 제목·내용은 전혀 무관한 '아웃백 런치메뉴' 얘기인 경우). 그래서 본문에서만 매장명이
                    # 발견됐을 땐, 자사 브랜드/제품 키워드가 함께 나와야만 "이 매장 관련 글"로 인정한다.
                    if all(tok in full_ns for tok in toks):
                        if any(b in text for b in OUR_BRANDS) or any(k in text for k in PRODUCT_KEYWORDS):
                            return True
                        return False
                if area_tokens and any(a in text for a in area_tokens):
                    if any(b in text for b in OUR_BRANDS) or any(k in text for k in PRODUCT_KEYWORDS):
                        return True
                return not seller_tokens
            items = [i for i in raw_items if _is_relevant(i)]
            # 총 게시글 수도 네이버가 돌려주는(전혀 무관한 글까지 포함된) 추정치 대신,
            # 실제로 이 매장과 관련 있다고 확인된 글의 개수를 사용 — 화면에 "총 N건"으로 그대로 노출되는 값이라
            # 정확도가 특히 중요함.
            total = len(items)

            # 수정1: 인스타그램 프로필(계정) 링크 탐지 — /p/, /reel/, /stories/ 등 게시물 링크가 아닌
            # 프로필 URL(instagram.com/계정명/) 패턴을 찾아 매장 인스타 계정으로 저장
            instagram_handle = ''
            NON_PROFILE_PATHS = ('p', 'reel', 'reels', 'stories', 'explore', 'accounts', 'tv')
            for item in items:
                link = item.get('link', '')
                m = re.search(r'instagram\.com/([a-zA-Z0-9_.]+)/?', link)
                if m and m.group(1) not in NON_PROFILE_PATHS:
                    instagram_handle = m.group(1)
                    break

            # 최신 날짜
            dates = [parse_date(i.get('postdate','')) for i in items if i.get('postdate')]
            latest = dates[0] if dates else ''

            # 30일 이내 글 수
            now = dt2.now()
            recent_30d = 0
            for i in items:
                pd = parse_date(i.get('postdate',''))
                if pd:
                    try:
                        if (now - dt2.strptime(pd, '%Y-%m-%d')).days <= 30:
                            recent_30d += 1
                    except: pass

            # 제품 관련 포스팅 여부
            all_text = ' '.join(strip_tags(i.get('title','')) + strip_tags(i.get('description',''))
                                for i in items)
            has_product = any(kw in all_text for kw in PRODUCT_KEYWORDS)

            # 자사 제품 홍보 포스팅 감지 (수정3: 손님 후기 게시물 제외, 매장이 직접 발행한 글만)
            import json as _json
            REVIEW_PATTERNS = ['후기', '내돈내산', '다녀왔', '방문기', '솔직후기', '직접 사용', '내가 사용',
                                '내돈산', '리뷰', '써보니', '써봤', '사용기', '구매 후기', '구입 후기']
            own_domain = own_blog_url_map.get(seller, '')  # 등록된 공식 블로그가 있으면 그 도메인만 신뢰
            promo_posts = []
            for item in items:
                title = strip_tags(item.get('title',''))
                desc  = strip_tags(item.get('description',''))
                link  = item.get('link','')
                pdate = parse_date(item.get('postdate',''))
                combined = title + ' ' + desc
                found_brands = [b for b in OUR_BRANDS if b in combined]
                if not found_brands: continue
                if own_domain:
                    # 공식 블로그가 등록돼 있으면 그 도메인 글만 인정 (가장 신뢰도 높은 필터)
                    if own_domain not in link: continue
                else:
                    # 미등록 시 손님 후기 패턴 제외로 필터링
                    if any(p in combined for p in REVIEW_PATTERNS): continue
                promo_posts.append({
                    'date':   pdate,
                    'title':  title[:50],
                    'brands': found_brands,
                    'link':   link,
                    'is_instagram': 'instagram.com' in link,
                })
            promo_count  = len(promo_posts)
            promo_latest = promo_posts[0]['date'] if promo_posts else ''
            promo_json   = _json.dumps(promo_posts[:10], ensure_ascii=False)

            # 플랫폼 파악 (수정1: 블로그/카페/웹문서 통합 소스 기반, 인스타·유튜브 링크는 어느 소스에서든 감지)
            platforms = []
            for i in items:
                link = i.get('link', '')
                src = i.get('_source', 'blog')
                if 'instagram' in link:      platforms.append('인스타그램')
                elif 'youtube' in link:      platforms.append('유튜브')
                elif 'blog.naver' in link:   platforms.append('네이버블로그')
                elif 'tistory' in link:      platforms.append('티스토리')
                elif 'brunch' in link:       platforms.append('브런치')
                elif src == 'cafearticle':   platforms.append('네이버카페')
                elif src == 'webkr':         platforms.append('웹문서')
                else:                        platforms.append('기타블로그')
            from collections import Counter
            platform_str = ', '.join(f"{k}({v})" for k,v in Counter(platforms).most_common(5))

            # 최근 제목 5개 + 링크 (수정6: 클릭 시 원문으로 이동)
            titles = [strip_tags(i.get('title',''))[:40] for i in items[:5]]
            links  = [i.get('link','') for i in items[:5]]

            # 키워드 추출 (제목에서)
            all_titles = ' '.join(strip_tags(i.get('title','')) for i in items[:10])
            found_kws = [kw for kw in PRODUCT_KEYWORDS if kw in all_titles]

            # 자사 홍보 포스팅이 있으면 +15점 가산
            score = calc_score(total, latest, recent_30d, has_product)
            if promo_count >= 5:   score = min(score + 15, 100)
            elif promo_count >= 2: score = min(score + 10, 100)
            elif promo_count >= 1: score = min(score + 5,  100)

            # 수정1: 인스타그램 인증 게시물 점수를 별도 항목이 아닌 하나의 통합 점수로 합산
            score = min(score + insta_bonus_map.get(seller, 0), 100)

            res.update({
                'ok': True,
                'blog_total': total,
                'blog_latest': latest,
                'blog_recent_30d': recent_30d,
                'blog_has_product_post': 1 if has_product else 0,
                'blog_platform': platform_str,
                'blog_recent_titles': ' | '.join(titles),
                'blog_recent_links': ' | '.join(links),
                'instagram_handle': instagram_handle,
                'blog_keywords': ', '.join(found_kws),
                'blog_score': score,
                'blog_grade': grade(score),
                'blog_product_promo': promo_json,
                'blog_promo_count': promo_count,
                'blog_promo_latest': promo_latest,
            })
        except urllib.error.HTTPError as e:
            res['error'] = f'HTTP {e.code}'
        except Exception as e:
            res['error'] = str(e)[:60]
        results.append(res)

    return jsonify({'results': results, 'ok': True})


@app.route("/api/sns/save-search", methods=["POST"])
@login_required
def api_sns_save_search():
    """검색 결과 DB 저장 — UPSERT 방식, 단일 커밋으로 속도 개선"""
    results = request.json.get('results', [])
    conn = get_db()
    updated = 0
    now = datetime.now().strftime('%Y-%m-%d %H:%M')

    # 마이그레이션: 필요한 컬럼 없으면 추가
    try:
        existing_cols = [r[1] for r in conn.execute("PRAGMA table_info(sns_info)").fetchall()]
        new_cols = {
            'blog_platform': 'TEXT DEFAULT ""', 'blog_total_posts': 'INTEGER DEFAULT 0',
            'blog_latest_date': 'TEXT DEFAULT ""', 'blog_recent_30d': 'INTEGER DEFAULT 0',
            'blog_recent_titles': 'TEXT DEFAULT ""', 'blog_recent_links': 'TEXT DEFAULT ""',
            'blog_keywords': 'TEXT DEFAULT ""',
            'blog_has_product_post': 'INTEGER DEFAULT 0', 'blog_grade': 'TEXT DEFAULT ""',
            'blog_score': 'INTEGER DEFAULT 0', 'last_searched': 'TEXT DEFAULT ""',
            'blog_product_promo': 'TEXT DEFAULT ""', 'blog_promo_count': 'INTEGER DEFAULT 0',
            'blog_promo_latest': 'TEXT DEFAULT ""', 'instagram_handle': 'TEXT DEFAULT ""',
        }
        for col, typ in new_cols.items():
            if col not in existing_cols:
                conn.execute(f"ALTER TABLE sns_info ADD COLUMN {col} {typ}")
        conn.commit()
    except Exception as e:
        app.logger.error(f"sns migration error: {e}")

    # 기존 데이터 미리 로드 (SELECT 루프 방지 → 속도 개선)
    existing = {r[0] for r in conn.execute("SELECT seller_name FROM sns_info").fetchall()}

    conn.execute("BEGIN")  # 트랜잭션 시작
    for r in results:
        if not r.get('ok'): continue
        seller = r.get('seller_name','')
        if not seller: continue
        try:
            vals = (
                r.get('blog_total', r.get('blog_total_posts', 0)),
                r.get('blog_latest', r.get('blog_latest_date', '')),
                r.get('blog_recent_30d', 0),
                r.get('blog_has_product_post', 0),
                r.get('blog_platform', ''),
                r.get('blog_recent_titles', ''),
                r.get('blog_recent_links', ''),
                r.get('blog_keywords', ''),
                r.get('blog_score', 0),
                r.get('blog_grade', ''),
                r.get('blog_product_promo', ''),
                r.get('blog_promo_count', 0),
                r.get('blog_promo_latest', ''),
                r.get('instagram_handle', ''),
                now, now,
            )
            if seller in existing:
                conn.execute("""UPDATE sns_info SET
                    blog_total_posts=?, blog_latest_date=?, blog_recent_30d=?,
                    blog_has_product_post=?, blog_platform=?, blog_recent_titles=?,
                    blog_recent_links=?, blog_keywords=?, blog_score=?, blog_grade=?,
                    blog_product_promo=?, blog_promo_count=?, blog_promo_latest=?,
                    instagram_handle=?, last_searched=?, updated_at=?
                    WHERE seller_name=?""", (*vals, seller))
            else:
                conn.execute("""INSERT INTO sns_info
                    (blog_total_posts, blog_latest_date, blog_recent_30d, blog_has_product_post,
                     blog_platform, blog_recent_titles, blog_recent_links, blog_keywords, blog_score, blog_grade,
                     blog_product_promo, blog_promo_count, blog_promo_latest, instagram_handle, last_searched, updated_at,
                     seller_name)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", (*vals, seller))
                existing.add(seller)
            updated += 1
        except Exception as e:
            app.logger.error(f"sns save error {seller}: {e}")
    conn.execute("COMMIT")
    conn.close()
    return jsonify({'ok': True, 'updated': updated})


@app.route("/api/sns/list")
@login_required
def api_sns_list():
    year = request.args.get("year", str(datetime.now().year))
    conn = get_db()
    sellers = [r[0] for r in conn.execute(
        f"SELECT DISTINCT real_seller FROM sales_data "
        f"WHERE real_seller!='' AND sale_date LIKE '{year}%' ORDER BY real_seller").fetchall()]
    sns_map = {r['seller_name']: dict(r) for r in conn.execute("SELECT * FROM sns_info").fetchall()}
    sales_map = {r[0]: r[1] for r in conn.execute(
        f"SELECT real_seller, SUM(total) FROM sales_data "
        f"WHERE sale_date LIKE '{year}%' AND real_seller!='' GROUP BY real_seller").fetchall()}
    # 수정1+2: 인스타그램 인증 게시물 — 건수 + 누적 조회수 (점수는 이미 blog_score에 통합되어 있으므로 별도 가산 없음)
    insta_map = {}
    for r in conn.execute("""SELECT seller_name, COUNT(*) cnt, SUM(score) bonus, SUM(COALESCE(view_count,0)) views
                              FROM instagram_post GROUP BY seller_name""").fetchall():
        insta_map[r[0]] = {'cnt': r[1], 'bonus': r[2] or 0, 'views': r[3] or 0}
    # 수정: 인스타 누적 조회수 숫자를 보고 바로 어떤 게시물인지 확인할 수 있도록, 가장 최근 등록된
    # 게시물 링크를 함께 내려준다 (화면에서 바로 클릭해서 열어볼 수 있게)
    insta_latest_url = {}
    for r in conn.execute("""SELECT seller_name, post_url FROM instagram_post ip1
                              WHERE id = (SELECT id FROM instagram_post ip2 WHERE ip2.seller_name = ip1.seller_name
                                          ORDER BY posted_date DESC, id DESC LIMIT 1)""").fetchall():
        insta_latest_url[r[0]] = r[1]
    conn.close()
    result = []
    for s in sellers:
        info = sns_map.get(s, {})
        insta = insta_map.get(s, {'cnt': 0, 'bonus': 0, 'views': 0})
        # 수정1: blog_score는 이미 "전체 분석" 시점에 인스타 인증 점수까지 합산된 통합 점수
        total_score = info.get('blog_score', info.get('sns_score', 0))
        result.append({
            'seller_name':           s,
            'blog_url':              info.get('blog_url',''),
            'blog_name':             info.get('blog_name',''),
            'blog_platform':         info.get('blog_platform',''),
            'blog_total_posts':      info.get('blog_total_posts', 0),
            'blog_latest_date':      info.get('blog_latest_date',''),
            'blog_recent_30d':       info.get('blog_recent_30d', 0),
            'blog_recent_titles':    info.get('blog_recent_titles',''),
            'blog_recent_links':     info.get('blog_recent_links',''),
            'blog_keywords':         info.get('blog_keywords',''),
            'blog_score':   total_score,
            'blog_grade':   info.get('blog_grade',''),
            'last_searched':info.get('last_searched', info.get('last_checked','')),
            'memo':         info.get('memo',''),
            'year_sales':   sales_map.get(s, 0),
            'blog_product_promo':  info.get('blog_product_promo',''),
            'blog_promo_count':    info.get('blog_promo_count', 0),
            'blog_promo_latest':   info.get('blog_promo_latest',''),
            'instagram_handle':     info.get('instagram_handle',''),
            'instagram_post_count': insta['cnt'],
            'instagram_views':      insta['views'],
            'instagram_latest_url': insta_latest_url.get(s, ''),
            'total_score':          total_score,
        })
    result.sort(key=lambda x: -x['year_sales'])
    return jsonify(result)


@app.route("/api/sns/insta-top")
@login_required
def api_sns_insta_top():
    """수정4: 인스타그램 조회수 TOP 게시물 — 자사 제품이 어떤 게시물에서 많이 노출됐는지 파악용"""
    limit = request.args.get('limit', 15, type=int)
    brand = request.args.get('brand', '').strip()
    conn = get_db()
    q = """SELECT seller_name, post_url, brand, product_name, post_type, view_count, posted_date, campaign_name
           FROM instagram_post WHERE view_count IS NOT NULL"""
    params = []
    if brand:
        q += " AND brand=?"
        params.append(brand)
    q += " ORDER BY view_count DESC LIMIT ?"
    params.append(limit)
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]

    # 브랜드별 인스타 집계 (건수/누적 조회수) — 어떤 브랜드가 얼마나 노출되는지 한눈에
    brand_stats = [dict(r) for r in conn.execute(
        """SELECT brand, COUNT(*) as post_count, SUM(COALESCE(view_count,0)) as total_views
           FROM instagram_post WHERE brand!='' GROUP BY brand ORDER BY total_views DESC""").fetchall()]
    conn.close()
    return jsonify({'ok': True, 'top_posts': rows, 'brand_stats': brand_stats})


# ── 인스타그램 피드/릴스 인증 & 가산점 API ────────────────────────
OUR_BRAND_LIST = ['엔픽스','줄즈','레카로','원더폴드','카오스','ABC디자인','타프토이즈']

@app.route("/api/sns/instagram/list")
@login_required
def api_instagram_list():
    """등록된 인스타그램 인증 게시물 목록 (전체 또는 특정 매장)"""
    seller = request.args.get('seller', '').strip()
    conn = get_db()
    if seller:
        rows = [dict(r) for r in conn.execute(
            "SELECT * FROM instagram_post WHERE seller_name=? ORDER BY posted_date DESC, id DESC",
            (seller,)).fetchall()]
    else:
        rows = [dict(r) for r in conn.execute(
            "SELECT * FROM instagram_post ORDER BY created_at DESC LIMIT 200").fetchall()]
    conn.close()
    return jsonify(rows)


@app.route("/api/sns/instagram/add", methods=["POST"])
@login_required
def api_instagram_add():
    """매장의 자사 제품 인스타 피드/릴스 인증 등록 → 자동 가산점 부여
    점수 기준: 릴스(영상) 8점, 피드(사진) 5점 — 브랜드 태그가 명확히 확인된 경우 기본값, 필요시 수동 조정 가능"""
    d = request.json or {}
    seller = d.get('seller_name', '').strip()
    post_url = d.get('post_url', '').strip()
    post_type = d.get('post_type', '피드').strip()
    brand = d.get('brand', '').strip()
    product_name = d.get('product_name', '').strip()
    posted_date = d.get('posted_date', '').strip()
    note = d.get('note', '').strip()

    if not seller or not post_url:
        return jsonify({'ok': False, 'msg': '매장명과 게시물 링크는 필수입니다'}), 400
    if 'instagram.com' not in post_url:
        return jsonify({'ok': False, 'msg': '인스타그램 게시물 링크(instagram.com)만 등록 가능합니다'}), 400

    score = d.get('score')
    if score is None:
        score = 8 if post_type == '릴스' else 5
    score = int(score)

    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    registered_by = session.get('user', {}).get('name', '')

    conn = get_db()
    try:
        conn.execute("""INSERT INTO instagram_post
            (seller_name, post_url, post_type, brand, product_name, score, note, registered_by, posted_date, created_at)
            VALUES(?,?,?,?,?,?,?,?,?,?)""",
            (seller, post_url, post_type, brand, product_name, score, note, registered_by,
             posted_date or now[:10], now))
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        return jsonify({'ok': False, 'msg': '이미 등록된 게시물 링크입니다'}), 400
    conn.close()
    return jsonify({'ok': True, 'score': score})


def _parse_view_count(raw):
    """조회수 텍스트를 정수로 변환 — '144', '2.2만', '1.2천' 등 지원. 파싱 불가 시 (None, 원본텍스트) 반환"""
    if raw is None:
        return None, ''
    if isinstance(raw, (int, float)):
        return int(raw), str(raw)
    s = str(raw).strip()
    if not s:
        return None, ''
    import re as _re_vc
    m = _re_vc.match(r'^([\d.]+)\s*(만|천)?$', s)
    if m:
        num = float(m.group(1))
        unit = m.group(2)
        if unit == '만': num *= 10000
        elif unit == '천': num *= 1000
        return int(num), s
    # 순수 숫자(콤마 포함)
    m2 = _re_vc.match(r'^[\d,]+$', s)
    if m2:
        try: return int(s.replace(',', '')), s
        except: pass
    # 파싱 불가한 텍스트(예: "릴스가 아닌 피드 업로드") — 노트로만 보존
    return None, s


@app.route("/api/sns/instagram/upload", methods=["POST"])
@login_required
def api_instagram_upload():
    """SNS 협업 캠페인 엑셀 업로드 — 참여(O) 표시된 매장을 자동으로 인스타그램 인증 등록 + 가산점 부여
    지원 형식: 업체구분/거래처코드/거래처명/실적용거래처명 + (참여/URL/조회수) 반복 컬럼 블록 (1차, 2차, ... 다회차 협업 지원)"""
    import re as _re_up

    if 'file' not in request.files:
        return jsonify({'ok': False, 'msg': '파일이 없습니다'}), 400
    f = request.files['file']
    fname = f.filename or ''
    data = f.read()

    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    except Exception as e:
        return jsonify({'ok': False, 'msg': f'파일을 읽을 수 없습니다: {e}'}), 400

    ws = wb[wb.sheetnames[0]]
    raw_rows = list(ws.iter_rows(values_only=True))

    # 캠페인명(타이틀) 탐색 — "※"로 시작하는 행
    campaign_name = ''
    for row in raw_rows[:6]:
        for c in row:
            if c and isinstance(c, str) and '※' in c:
                campaign_name = c.replace('※', '').strip()
                break
        if campaign_name: break
    if not campaign_name:
        campaign_name = fname.rsplit('.', 1)[0]

    # 브랜드 추정: 시트명 우선 (예: "2026_레카로" → "레카로"), 실패 시 파일명에서 추정
    sheet_name = ws.title
    brand_guess = ''
    for b in ['줄즈','레카로','ABC디자인','원더폴드','카오스','엔픽스','타프토이즈']:
        if b in sheet_name or b in campaign_name or b in fname:
            brand_guess = b; break

    # 제품명 추정: 파일명 첫 토큰 (예: "토론_레드닷_..." → "토론")
    product_guess = ''
    fname_tokens = _re_up.split(r'[_\-]', fname.rsplit('.', 1)[0])
    if fname_tokens and fname_tokens[0] and fname_tokens[0] not in ('xlsx',):
        product_guess = fname_tokens[0]

    # 헤더 행(실적용거래처명 포함) 탐색
    header_row_idx = None
    for i, row in enumerate(raw_rows[:15]):
        vals = [str(c).strip() for c in row if c is not None]
        if any('실적용거래처명' in v for v in vals):
            header_row_idx = i; break
    if header_row_idx is None:
        return jsonify({'ok': False, 'msg': '"실적용거래처명" 헤더를 찾을 수 없습니다. 파일 형식을 확인해주세요'}), 400

    header = list(raw_rows[header_row_idx])
    subheader = list(raw_rows[header_row_idx+1]) if header_row_idx+1 < len(raw_rows) else []
    max_col = len(header)

    def hv(row, ci): return str(row[ci]).strip() if ci < len(row) and row[ci] is not None else ''

    # 매장명 컬럼(실적용거래처명) 위치
    seller_col = next((ci for ci in range(max_col) if '실적용거래처명' in hv(header, ci)), None)
    if seller_col is None:
        return jsonify({'ok': False, 'msg': '매장명 컬럼을 찾을 수 없습니다'}), 400

    # 브랜드명 정규화용 — 헤더에 "ABC 디자인"처럼 띄어쓰기가 있어도 목록과 맞춰본다
    _KNOWN_BRANDS = ['줄즈','레카로','ABC디자인','원더폴드','카오스','엔픽스','타프토이즈']
    def _norm_brand(s):
        s2 = (s or '').replace(' ', '')
        for b in _KNOWN_BRANDS:
            if b == s2 or b in s2:
                return b
        return s or ''

    # 헤더 행의 병합셀(브랜드명이 블록 첫 칸에만 있고 나머지는 None)을 앞 값으로 채워서
    # "URL 다음 칸 조회수" 형태의 블록이 몇 번째 칸에 있든 브랜드명을 찾을 수 있게 한다
    header_filled = list(header)
    last_val = ''
    for ci in range(seller_col+1, max_col):
        if hv(header_filled, ci):
            last_val = hv(header_filled, ci)
        else:
            header_filled[ci] = last_val

    # 참여/URL/조회수 컬럼 그룹(회차) 자동 탐지 — 형식이 여러 가지라 순서대로 시도한다
    rounds = []
    consumed = set()
    for ci in range(seller_col+1, max_col):
        if ci in consumed: continue
        # 1) "참여(O)" 표시 컬럼이 있는 구버전 형식
        if hv(subheader, ci) == '참여':
            participate_col = ci
            url_col = ci+1
            view_col = None
            for vc in range(ci+1, min(ci+4, max_col)):
                if hv(header, vc) == '조회수':
                    view_col = vc; break
            rounds.append({'label': hv(header, ci) or f'{len(rounds)+1}차',
                            'brand': '', 'participate_col': participate_col, 'url_col': url_col, 'view_col': view_col})
            consumed.update([participate_col, url_col])
            if view_col: consumed.add(view_col)
        # 2) 브랜드명이 헤더 행에, "URL"/"조회수"가 그 아래 서브헤더 행에 바로 붙어있는 형식
        #    (예: "거래처별 리스트" — 레카로/ABC디자인 등 브랜드별 URL+조회수 블록이 반복됨)
        elif hv(subheader, ci) == 'URL' and ci+1 < max_col and hv(subheader, ci+1) == '조회수':
            brand = _norm_brand(hv(header_filled, ci))
            rounds.append({'label': brand or f'{len(rounds)+1}차', 'brand': brand,
                            'participate_col': None, 'url_col': ci, 'view_col': ci+1})
            consumed.update([ci, ci+1])
        # 3) 헤더 행에 바로 "조회수"가 있고 바로 앞 칸이 URL인 구버전 형식
        elif hv(header, ci) == '조회수' and ci not in consumed:
            url_col = ci-1
            if url_col not in consumed and url_col > seller_col:
                rounds.append({'label': hv(header, url_col) or f'{len(rounds)+1}차', 'brand': '',
                                'participate_col': None, 'url_col': url_col, 'view_col': ci})
                consumed.update([url_col, ci])

    if not rounds:
        return jsonify({'ok': False, 'msg': '참여/URL 컬럼 구조를 인식하지 못했습니다'}), 400

    conn = get_db()
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    registered_by = session.get('user', {}).get('name', '') + ' (엑셀 업로드)'

    total_rows = 0
    matched = 0
    registered = 0
    skipped_dup = 0
    unmatched_stores = []

    data_start = header_row_idx + 2
    for row in raw_rows[data_start:]:
        if seller_col >= len(row): continue
        seller_raw = row[seller_col]
        if not seller_raw: continue
        total_rows += 1

        # 실적용거래처명 정규화 (언더바 → 공백, 별칭 매핑 재적용)
        seller_norm = str(seller_raw).replace('_', ' ').strip()
        seller_norm = SELLER_ALIAS.get(seller_norm, seller_norm)
        seller_norm = resolve_seller(seller_norm)
        matched += 1

        for rnd in rounds:
            pcol, ucol, vcol = rnd['participate_col'], rnd['url_col'], rnd['view_col']
            url_val = row[ucol] if ucol < len(row) else None
            if not url_val: continue
            # 참여 컬럼이 있으면 O 표시 확인, 없으면 URL 존재 자체를 참여로 간주
            if pcol is not None:
                p_val = str(row[pcol]).strip() if pcol < len(row) and row[pcol] is not None else ''
                if p_val.upper() != 'O': continue

            url_str = str(url_val).strip()
            if 'instagram.com' not in url_str: continue

            view_raw = row[vcol] if vcol is not None and vcol < len(row) else None
            view_count, view_raw_text = _parse_view_count(view_raw)

            post_type = '릴스' if '/reel/' in url_str else '피드'
            note = ''
            if view_raw_text and view_count is None:
                note = view_raw_text
                if '피드' in view_raw_text: post_type = '피드'
                elif '릴스' in view_raw_text: post_type = '릴스'

            score = 8 if post_type == '릴스' else 5
            row_brand = rnd.get('brand') or brand_guess

            try:
                conn.execute("""INSERT INTO instagram_post
                    (seller_name, post_url, post_type, brand, product_name, score, note,
                     registered_by, posted_date, created_at, view_count, view_count_raw, campaign_name)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (seller_norm, url_str, post_type, row_brand, product_guess, score,
                     f"{rnd['label']} 협업" + (f' — {note}' if note else ''),
                     registered_by, now[:10], now, view_count, view_raw_text, campaign_name))
                conn.commit()
                registered += 1
            except sqlite3.IntegrityError:
                # 이미 등록된 링크 — 조회수만 최신화
                conn.execute("""UPDATE instagram_post SET view_count=?, view_count_raw=?
                    WHERE seller_name=? AND post_url=?""",
                    (view_count, view_raw_text, seller_norm, url_str))
                conn.commit()
                skipped_dup += 1

    conn.close()
    return jsonify({
        'ok': True, 'campaign_name': campaign_name, 'brand': brand_guess, 'product_name': product_guess,
        'rounds_detected': [r['label'] for r in rounds],
        'total_rows': total_rows, 'registered': registered, 'updated_existing': skipped_dup,
    })


@app.route("/api/sns/instagram/<int:pid>", methods=["DELETE"])
@login_required
def api_instagram_delete(pid):
    conn = get_db()
    conn.execute("DELETE FROM instagram_post WHERE id=?", (pid,))
    conn.commit(); conn.close()
    return jsonify({'ok': True})

# ══════════════════════════════════════════════════════
# ── 업무 탭 API ──────────────────────────────────────
# ══════════════════════════════════════════════════════

MAJOR_REGION_MAP = {
    # 대권역 매핑: 세부 지역 → 수도권/충청권/영남권/호남권/강원기타
    '서울': '수도권', '경기북부': '수도권', '경기남부': '수도권', '인천': '수도권',
    '대전': '충청권', '충북': '충청권', '충남': '충청권', '세종': '충청권', '대전 세종': '충청권',
    '경기': '수도권',
    '부산': '영남권', '대구': '영남권', '울산': '영남권', '경북': '영남권', '경남': '영남권',
    '광주': '호남권', '전북': '호남권', '전남': '호남권',
    '강원': '강원/기타', '제주': '강원/기타', '기타': '강원/기타',
}
MAJOR_REGION_ORDER = ['수도권', '충청권', '영남권', '호남권', '강원/기타']


def _major_region(seller_name, branch_region=''):
    """매장명(없으면 판매처 관리의 지역값)으로 대권역 판별"""
    name = seller_name or ''
    if '베이비하우스' in name and '광주' in name and '경기' not in name:
        small = '경기남부'          # 베이비하우스 광주점은 경기도 광주(영통점 하위 매장)
    else:
        small = detect_region_from_name(name)
    if not small and branch_region:
        small = branch_region
    mr = MAJOR_REGION_MAP.get(small)
    if not mr and branch_region:
        mr = MAJOR_REGION_MAP.get(branch_region)
    return mr or '강원/기타'


def _work_managed_stores(conn, manager, year=None):
    """업무 탭 담당 매장 목록 — 판매처 관리(branches) 기준.
    · 이름은 대표 매장명으로 통일하고, 표기가 달라도 같은 매장이면 한 줄로 합친다
    · 담당자를 고르지 않은 '전체'일 때는 올해 실제 판매가 있는데 판매처 관리에 없는 오프라인 매장도 포함
      (그래야 매출이 어느 매장에도 안 잡히고 사라지는 일이 없다)"""
    q = "SELECT name, region, manager FROM branches WHERE status='운영중'"
    params = []
    if manager:
        q += " AND manager=?"; params.append(manager)
    stores = {}
    for name, region, mgr in conn.execute(q, params).fetchall():
        cn = canon_store(name)
        if not cn: continue
        k = _store_loose_key(cn)
        if k not in stores:
            stores[k] = {'name': cn, 'region': region or '', 'key': k, 'manager': mgr or ''}
    if not manager and year:
        for (rs,) in conn.execute(
                "SELECT DISTINCT real_seller FROM sales_data WHERE real_seller!='' AND sale_date LIKE ? AND channel='오프라인'",
                (f"{year}%",)).fetchall():
            if is_hidden_seller(rs): continue
            cn = canon_store(rs)
            if not cn: continue
            k = _store_loose_key(cn)
            if k not in stores:
                stores[k] = {'name': cn, 'region': '', 'key': k, 'manager': ''}
    return list(stores.values())


def _work_sales_by_key(conn, like):
    """기간(LIKE 패턴)별 매장 매출 — 표기가 달라도 같은 매장이면 합산해서 {느슨한키: 매출}"""
    out = {}
    for seller, total in conn.execute(
            "SELECT real_seller, SUM(total) FROM sales_data WHERE sale_date LIKE ? AND real_seller!='' GROUP BY real_seller",
            (like,)).fetchall():
        k = _store_loose_key(seller)
        out[k] = out.get(k, 0) + (total or 0)
    return out


@app.route("/api/work/managers")
@login_required
def api_work_managers():
    """담당자 목록 (branches.manager 기준, 매장 수 포함)"""
    conn = get_db()
    rows = conn.execute("""
        SELECT manager, COUNT(*) cnt FROM branches
        WHERE manager IS NOT NULL AND manager != '' AND status='운영중'
        GROUP BY manager ORDER BY cnt DESC
    """).fetchall()
    conn.close()
    return jsonify([{'manager': r[0], 'store_count': r[1]} for r in rows])


@app.route("/api/work/stores-by-manager")
@login_required
def api_work_stores_by_manager():
    """담당자별 매장 리스트 (지역/연간매출 포함)"""
    manager = request.args.get('manager', '').strip()
    year = request.args.get('year', str(datetime.now().year))
    conn = get_db()
    stores = _work_managed_stores(conn, manager, year)
    sales_map = _work_sales_by_key(conn, f"{year}%")
    conn.close()
    result = []
    for s in stores:
        result.append({
            'name': s['name'], 'region': s['region'] or detect_region_from_name(s['name']) or '',
            'major_region': _major_region(s['name'], s['region']), 'phone': '',
            'year_sales': sales_map.get(s['key'], 0),
        })
    result.sort(key=lambda x: -x['year_sales'])
    return jsonify(result)


def _work_kpi_data(year, month, manager):
    """월간 목표 vs 실적 KPI 계산 (API/엑셀 export 공용 헬퍼)"""
    conn = get_db()

    stores = _work_managed_stores(conn, manager, year)
    managed_keys = {s['key'] for s in stores}
    total_managed = len(stores) or 1

    def _count(names, require_total=None):
        keys = {_store_loose_key(n) for n in names if n}
        if manager:
            keys &= managed_keys
        return len(keys)

    ym = f"{year}-{month:02d}"

    # 1) 방문 매장 수: store_visit_report 기준 실제 방문 매장 (담당자 필드 매칭)
    visit_q = "SELECT DISTINCT store_name FROM store_visit_report WHERE visit_date LIKE ?"
    visit_params = [f"{ym}%"]
    if manager: visit_q += " AND manager=?"; visit_params.append(manager)
    visit_actual = _count([r[0] for r in conn.execute(visit_q, visit_params).fetchall()])
    visit_target = max(round(total_managed * 0.8), 1)  # 담당 매장의 80% 방문을 목표로 산정

    # 2) 신규 진열 확보: display_record 중 이달 applied_date가 있고 has_display=1인 매장 수
    disp_rows = [r[0] for r in conn.execute(
        """SELECT DISTINCT dr.seller_name FROM display_record dr
           WHERE dr.has_display=1 AND dr.applied_date LIKE ?""", (f"{ym}%",)).fetchall()]
    disp_actual = _count(disp_rows)
    disp_target = max(round(total_managed * 0.15), 3)

    # 3) 프로모션 참여 매장: 이달 기간이 걸치는 캠페인에 has_display=1인 매장 수
    month_end = f"{year}-{month:02d}-31"
    promo_rows = [r[0] for r in conn.execute(
        """SELECT DISTINCT dr.seller_name FROM display_record dr
           JOIN display_campaign dc ON dr.campaign_id=dc.id
           WHERE dr.has_display=1 AND dc.period_start<=? AND dc.period_end>=?""", (month_end, f"{ym}-01")).fetchall()]
    promo_actual = _count(promo_rows)
    promo_target = max(round(total_managed * 0.2), 3)

    # 4) 발주 전환율: 이달 매출 발생 매장 비율 (표기가 달라도 같은 매장은 1곳으로 계산)
    sales_rows = [r[0] for r in conn.execute(
        "SELECT DISTINCT real_seller FROM sales_data WHERE sale_date LIKE ? AND total>0", (f"{ym}%",)).fetchall()]
    ordered_actual = _count(sales_rows)
    conversion_actual = round(ordered_actual / total_managed * 100, 1)
    conversion_target = 70.0

    prev_month = month - 1 if month > 1 else 12
    prev_year = year if month > 1 else year - 1
    prev_ym = f"{prev_year}-{prev_month:02d}"
    prev_visit = _count([r[0] for r in conn.execute(
        "SELECT DISTINCT store_name FROM store_visit_report WHERE visit_date LIKE ?"
        + (" AND manager=?" if manager else ""),
        [f"{prev_ym}%"] + ([manager] if manager else [])).fetchall()])

    conn.close()

    def _item(key, label, target, actual, prev, unit=''):
        rate = round(actual / target * 100, 1) if target else 0
        delta = actual - prev
        return {'key': key, 'label': label, 'target': target, 'actual': actual, 'rate': rate,
                'prev': prev, 'delta': delta, 'unit': unit, 'is_manual': False}

    items = [
        _item('visit_count', '방문 매장 수', visit_target, visit_actual, prev_visit, '개'),
        _item('new_display', '신규 진열 확보', disp_target, disp_actual, 0, '건'),
        _item('promo_join', '프로모션 참여 매장', promo_target, promo_actual, 0, '개'),
        _item('conversion_rate', '발주 전환율', conversion_target, conversion_actual, 0, '%'),
    ]

    conn2 = get_db()
    manual_rows = conn2.execute(
        "SELECT item_key, target, actual FROM work_kpi_manual WHERE year=? AND month=? AND manager=?",
        (year, month, manager or '전체')).fetchall()
    conn2.close()
    manual_map = {r[0]: {'target': r[1], 'actual': r[2]} for r in manual_rows}
    for it in items:
        m = manual_map.get(it['key'])
        if m:
            if m['target'] is not None:
                it['target'] = m['target']; it['is_manual'] = True
            if m['actual'] is not None:
                it['actual'] = m['actual']; it['is_manual'] = True
            it['rate'] = round(it['actual'] / it['target'] * 100, 1) if it['target'] else 0

    return {'ok': True, 'items': items, 'total_managed': total_managed}


@app.route("/api/work/kpi")
@login_required
def api_work_kpi():
    year = int(request.args.get('year', datetime.now().year))
    month = int(request.args.get('month', datetime.now().month))
    manager = request.args.get('manager', '').strip()
    return jsonify(_work_kpi_data(year, month, manager))


@app.route("/api/work/kpi", methods=["POST"])
@login_required
def api_work_kpi_save():
    """월간 목표/실적 수기 입력 저장 (수정2-1)"""
    d = request.json or {}
    year = int(d.get('year')); month = int(d.get('month'))
    manager = d.get('manager', '전체').strip() or '전체'
    item_key = d.get('item_key', '').strip()
    target = d.get('target', None)
    actual = d.get('actual', None)
    if not item_key:
        return jsonify({'ok': False, 'msg': '항목 정보가 필요합니다'}), 400
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn = get_db()
    conn.execute("""INSERT INTO work_kpi_manual (year, month, manager, item_key, target, actual, updated_at)
        VALUES(?,?,?,?,?,?,?)
        ON CONFLICT(year, month, manager, item_key) DO UPDATE SET
        target=excluded.target, actual=excluded.actual, updated_at=excluded.updated_at""",
        (year, month, manager, item_key,
         float(target) if target not in (None, '') else None,
         float(actual) if actual not in (None, '') else None, now))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


def _work_sales_matrix(conn, year, keyset):
    """(브랜드, 제품) → [0, 1월..12월] 매출. keyset이 있으면 그 매장들만 집계"""
    rows = conn.execute(
        """SELECT substr(sale_date,1,7) ym, real_seller, item_group, item_name, SUM(total)
           FROM sales_data WHERE sale_date LIKE ? AND sale_date!='' AND real_seller!=''
           GROUP BY ym, real_seller, item_group, item_name""", (f"{year}%",)).fetchall()
    out = {}
    for ym, seller, grp, name, total in rows:
        if keyset is not None and _store_loose_key(seller) not in keyset:
            continue
        try: m = int(ym[5:7])
        except Exception: continue
        brand = remap_group(grp, name) or '(미분류)'
        prod = normalize_item_name(name) or name or '(품목미상)'
        arr = out.setdefault((brand, prod), [0] * 13)
        arr[m] += total or 0
    return out


def _get_growth_rates(year, manager):
    """성장률(%) 설정 조회 — {월(1~12): 배율(예:1.05)} 딕셔너리로 반환.
    특정 월에 저장된 값이 있으면 그 값을, 없으면 해당 연도·담당자의 기본값(month=0)을,
    그것도 없으면 5%를 쓴다. 전월대비 성장률 비교와는 무관하고, 목표 산정에만 쓰인다."""
    mgr = manager or '전체'
    conn = get_db()
    rows = conn.execute("SELECT month, rate_pct FROM work_growth_rate WHERE year=? AND manager=?", (year, mgr)).fetchall()
    conn.close()
    default = 5.0
    month_pct = {}
    for m, pct in rows:
        if m == 0: default = pct
        else: month_pct[m] = pct
    multipliers = {m: 1.0 + month_pct.get(m, default) / 100.0 for m in range(1, 13)}
    return {'multipliers': multipliers, 'default_pct': default, 'month_pct': month_pct}


@app.route("/api/work/growth-rate")
@login_required
def api_work_growth_rate_get():
    year = int(request.args.get('year', datetime.now().year))
    manager = request.args.get('manager', '').strip()
    g = _get_growth_rates(year, manager)
    return jsonify({'ok': True, 'year': year, 'manager': manager or '전체',
                     'default_pct': g['default_pct'], 'month_pct': g['month_pct']})


@app.route("/api/work/growth-rate", methods=["POST"])
@login_required
def api_work_growth_rate_save():
    """성장률(%) 저장 — month=0(또는 생략)이면 해당 연도·담당자의 기본값, 1~12면 그 달만 별도 지정.
    body: {year, manager, month(선택, 없으면 기본값), rate_pct} 또는 {year, manager, apply_all: true, rate_pct}
    (일괄 적용을 원하면 apply_all=true로 보내면 1~12월 개별 지정을 모두 지우고 기본값 하나로 통일한다)"""
    d = request.json or {}
    year = int(d.get('year', datetime.now().year))
    manager = (d.get('manager') or '전체').strip() or '전체'
    rate_pct = float(d.get('rate_pct', 5.0))
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn = get_db()
    if d.get('apply_all'):
        conn.execute("DELETE FROM work_growth_rate WHERE year=? AND manager=? AND month!=0", (year, manager))
        conn.execute("""INSERT INTO work_growth_rate (year, manager, month, rate_pct, updated_at) VALUES(?,?,0,?,?)
            ON CONFLICT(year, manager, month) DO UPDATE SET rate_pct=excluded.rate_pct, updated_at=excluded.updated_at""",
            (year, manager, rate_pct, now))
    else:
        month = int(d.get('month', 0) or 0)
        conn.execute("""INSERT INTO work_growth_rate (year, manager, month, rate_pct, updated_at) VALUES(?,?,?,?,?)
            ON CONFLICT(year, manager, month) DO UPDATE SET rate_pct=excluded.rate_pct, updated_at=excluded.updated_at""",
            (year, manager, month, rate_pct, now))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


def _work_target_data(year, manager):
    """브랜드 → 제품별 월별 목표/실적. 목표 = 전년 동월 실적 × (1+성장률%) — 성장률은 월별로 설정 가능 (제품 단위로 산정해 브랜드로 합산)"""
    conn = get_db()
    keyset = None
    if manager:
        keyset = {s['key'] for s in _work_managed_stores(conn, manager, year)}
    cur = _work_sales_matrix(conn, year, keyset)
    prev = _work_sales_matrix(conn, year - 1, keyset)
    conn.close()
    mult = _get_growth_rates(year, manager)['multipliers']
    brands = {}
    for key in set(cur) | set(prev):
        brand, prod = key
        p = prev.get(key, [0] * 13); c = cur.get(key, [0] * 13)
        if not any(p) and not any(c):
            continue
        disp = re.sub(r'^\[[^\]]+\]\s*', '', prod).strip() or prod
        tm = [0] + [round(p[m] * mult[m]) for m in range(1, 13)]
        brands.setdefault(brand, []).append({'name': disp, 'prev': p, 'cur': c, 'target': tm})
    ordered = [b for b in BRAND_ORDER if b in brands] + sorted(b for b in brands if b not in BRAND_ORDER)
    result = []
    for b in ordered:
        prods = sorted(brands[b], key=lambda x: -(sum(x['prev']) + sum(x['cur'])))
        agg = {k: [sum(pr[k][i] for pr in prods) for i in range(13)] for k in ('prev', 'cur', 'target')}
        result.append({'brand': b, 'products': prods, **agg})
    return result


def _rate(actual, target):
    return round(actual / target * 100, 1) if target else (100.0 if actual > 0 else 0)


def _work_brand_perf_data(year, month, manager, mode='month'):
    """브랜드별 실적 — 브랜드 아래 제품별 목표/실적/달성률까지 (API/엑셀 export 공용).
    mode='month': 선택한 달 (목표 = 전년 동월 × 성장률)
    mode='year' : 연간 (연간 목표 = 전년 각 월 × 성장률의 합, 실적 = 1월~선택월 누적)"""
    data = _work_target_data(year, manager)
    g = _get_growth_rates(year, manager)

    def _pack(name, arrs):
        if mode == 'year':
            target = sum(arrs['target'][1:13]); actual = sum(arrs['cur'][1:month + 1])
            cum_target = sum(arrs['target'][1:month + 1])
            return {'name': name, 'target': target, 'actual': actual, 'rate': _rate(actual, target),
                    'cum_target': cum_target, 'cum_rate': _rate(actual, cum_target),
                    'prev_total': sum(arrs['prev'][1:13])}
        target = arrs['target'][month]; actual = arrs['cur'][month]
        return {'name': name, 'target': target, 'actual': actual, 'rate': _rate(actual, target),
                'prev_total': arrs['prev'][month]}

    items = []
    for b in data:
        it = _pack(b['brand'], b); it['brand'] = it.pop('name')
        it['products'] = [_pack(p['name'], p) for p in b['products']]
        items.append(it)
    if mode == 'year':
        basis = _growth_basis_text(year, g) + f' — 연간 목표 대비 {month}월까지 누적 실적'
    else:
        m_pct = g['month_pct'].get(month, g['default_pct'])
        basis = f"{year-1}년 {month}월 실적 × {m_pct}% 성장 목표"
    return {'ok': True, 'items': items, 'basis': basis, 'mode': mode, 'growth': g}


def _work_monthly_grid(year, manager):
    """월별 목표 실적 — 브랜드/제품별 1~12월 목표(전년 동월×성장률)·실적·달성률"""
    now = datetime.now()
    data = _work_target_data(year, manager)
    g = _get_growth_rates(year, manager)
    def _is_future(m): return (year > now.year) or (year == now.year and m > now.month)
    brands = []
    for b in data:
        def _row(name, arrs):
            months = []
            for m in range(1, 13):
                t = arrs['target'][m]; a = arrs['cur'][m]
                fut = _is_future(m)
                months.append({'month': m, 'target': t, 'actual': None if fut else a,
                               'rate': None if fut else _rate(a, t)})
            ann_t = sum(arrs['target'][1:13]); ann_a = sum(arrs['cur'][m] for m in range(1, 13) if not _is_future(m))
            return {'name': name, 'months': months, 'annual_target': ann_t, 'ytd_actual': ann_a, 'annual_rate': _rate(ann_a, ann_t)}
        row = _row(b['brand'], b)
        row['products'] = [_row(p['name'], p) for p in b['products']]
        brands.append(row)
    return {'ok': True, 'year': year, 'brands': brands, 'growth': g,
            'basis': _growth_basis_text(year, g)}


def _growth_basis_text(year, g):
    if g['month_pct']:
        detail = ', '.join(f"{m}월 {g['month_pct'][m]}%" for m in sorted(g['month_pct']))
        return f"{year-1}년 동월 실적 대비 성장률로 목표 산정 (기본 {g['default_pct']}%, 월별 지정: {detail})"
    return f"{year-1}년 동월 실적 × {g['default_pct']}% 성장 목표"


def _work_store_month_totals(conn, year):
    """매장(느슨한 키)별 1~12월 매출 합계 — 표기가 달라도 같은 매장이면 합산"""
    out = {}
    for ym, seller, total in conn.execute(
            "SELECT substr(sale_date,1,7) ym, real_seller, SUM(total) FROM sales_data "
            "WHERE sale_date LIKE ? AND sale_date!='' AND real_seller!='' GROUP BY ym, real_seller",
            (f"{year}%",)).fetchall():
        try: m = int(ym[5:7])
        except Exception: continue
        k = _store_loose_key(seller)
        arr = out.setdefault(k, [0] * 13)
        arr[m] += total or 0
    return out


def _work_store_group(name):
    """매장별 목표 실적 정렬용 그룹 — 베이비하우스 → 링크맘 → 기타"""
    if '베이비하우스' in name: return (0, '베이비하우스')
    if '링크맘' in name: return (1, '링크맘')
    return (2, '기타매장')


def _work_raw_summary(year, manager):
    """업무 탭 엑셀의 '기초데이터(요약)' — 연월×매장×브랜드 단위로 뭉쳐서, 전년~올해 전체를 담아도
    파일이 무겁지 않게 만든다 (거래 건별 원본 전체가 아니라 요약치)."""
    conn = get_db()
    keyset = None
    if manager:
        keyset = {s['key'] for s in _work_managed_stores(conn, manager, year)}
    rows = conn.execute("""SELECT substr(sale_date,1,7) ym, real_seller, item_group, item_name,
                                   SUM(quantity) qty, SUM(total) total, COUNT(*) cnt
                            FROM sales_data WHERE (sale_date LIKE ? OR sale_date LIKE ?) AND real_seller!=''
                            GROUP BY ym, real_seller, item_group, item_name""",
                         (f"{year-1}%", f"{year}%")).fetchall()
    conn.close()
    agg = {}
    for ym, seller, grp, iname, qty, total, cnt in rows:
        if not ym or is_hidden_seller(seller): continue
        k = _store_loose_key(seller)
        if keyset is not None and k not in keyset: continue
        brand = remap_group(grp, iname) or '(미분류)'
        key = (ym, k, brand)
        e = agg.setdefault(key, {'ym': ym, 'store': canon_store(seller) or seller, 'brand': brand, 'qty': 0, 'total': 0, 'cnt': 0})
        e['qty'] += qty or 0; e['total'] += total or 0; e['cnt'] += cnt or 0
    return sorted(agg.values(), key=lambda x: (x['ym'], x['store'], x['brand']))


def _work_store_grid(year, manager):
    """매장별 월별 목표 실적 — 목표 = 전년 동월 실적 × 성장률(월별 설정 가능), 베이비하우스/링크맘/기타 순 정렬"""
    conn = get_db()
    stores = _work_managed_stores(conn, manager, year)
    cur = _work_store_month_totals(conn, year)
    prev = _work_store_month_totals(conn, year - 1)
    conn.close()
    mult = _get_growth_rates(year, manager)['multipliers']

    now = datetime.now()
    def _fut(m): return (year > now.year) or (year == now.year and m > now.month)

    rows = []
    for s in stores:
        k = s['key']; p = prev.get(k, [0] * 13); c = cur.get(k, [0] * 13)
        if not any(p) and not any(c):
            continue
        months = []
        for m in range(1, 13):
            t = round(p[m] * mult[m]); a = c[m]; fut = _fut(m)
            months.append({'month': m, 'target': t, 'actual': None if fut else a,
                           'rate': None if fut else _rate(a, t)})
        ann_t = sum(round(p[m] * mult[m]) for m in range(1, 13))
        ann_a = sum(c[m] for m in range(1, 13) if not _fut(m))
        grp_order, grp_label = _work_store_group(s['name'])
        rows.append({'name': s['name'], 'manager': s.get('manager', ''), 'group': grp_label, 'group_order': grp_order,
                     'months': months, 'annual_target': ann_t, 'ytd_actual': ann_a,
                     'annual_rate': _rate(ann_a, ann_t)})
    rows.sort(key=lambda r: (r['group_order'], r['name']))

    groups = []
    for order, label in [(0, '베이비하우스'), (1, '링크맘'), (2, '기타매장')]:
        members = [r for r in rows if r['group_order'] == order]
        if not members: continue
        groups.append({'label': label, 'stores': members})
    g = _get_growth_rates(year, manager)
    return {'ok': True, 'year': year, 'groups': groups, 'growth': g,
            'basis': _growth_basis_text(year, g) + ' · 베이비하우스 → 링크맘 → 기타매장 순'}


@app.route("/api/work/store-monthly-targets")
@login_required
def api_work_store_monthly_targets():
    year = int(request.args.get('year', datetime.now().year))
    manager = request.args.get('manager', '').strip()
    return jsonify(_work_store_grid(year, manager))


@app.route("/api/work/monthly-targets")
@login_required
def api_work_monthly_targets():
    year = int(request.args.get('year', datetime.now().year))
    manager = request.args.get('manager', '').strip()
    return jsonify(_work_monthly_grid(year, manager))


@app.route("/api/work/brand-performance")
@login_required
def api_work_brand_performance():
    year = int(request.args.get('year', datetime.now().year))
    month = int(request.args.get('month', datetime.now().month))
    manager = request.args.get('manager', '').strip()
    mode = request.args.get('mode', 'month')
    return jsonify(_work_brand_perf_data(year, month, manager, mode))


def _work_coverage_data(year, month, manager):
    """매장 방문 커버리지 계산 (API/엑셀 export 공용) — 담당 매장수는 자동 계산, 방문 매장수는 수기 입력값 반영, 담당 매장 세부 리스트 포함"""
    conn = get_db()
    stores = _work_managed_stores(conn, manager, year)
    sales_map = _work_sales_by_key(conn, f"{year}-{month:02d}%")

    region_stores = {}  # mr -> [{'name','key'}, ...]
    for s in stores:
        mr = _major_region(s['name'], s['region'])
        region_stores.setdefault(mr, []).append(s)

    visited_q = "SELECT region, visited_count, note FROM work_visit_coverage WHERE year=? AND month=? AND manager=?"
    visited_map = {r[0]: {'visited': r[1], 'note': r[2]} for r in
                   conn.execute(visited_q, (year, month, manager or '전체')).fetchall()}
    conn.close()

    result = []
    for mr in MAJOR_REGION_ORDER:
        store_list = sorted(region_stores.get(mr, []), key=lambda s: s['name'])
        managed = len(store_list)
        if managed == 0 and mr not in visited_map: continue
        v = visited_map.get(mr, {'visited': 0, 'note': ''})
        rate = round(v['visited'] / managed * 100, 1) if managed else 0
        store_detail = [{'name': s['name'], 'sales': sales_map.get(s['key'], 0)} for s in store_list]
        result.append({'region': mr, 'managed': managed, 'visited': v['visited'],
                        'rate': rate, 'note': v['note'] or '', 'stores': store_detail})
    return {'ok': True, 'items': result}


@app.route("/api/work/visit-coverage")
@login_required
def api_work_visit_coverage():
    year = int(request.args.get('year', datetime.now().year))
    month = int(request.args.get('month', datetime.now().month))
    manager = request.args.get('manager', '').strip()
    return jsonify(_work_coverage_data(year, month, manager))


@app.route("/api/work/visit-coverage", methods=["POST"])
@login_required
def api_work_visit_coverage_save():
    """방문 매장수 수기 입력 저장"""
    d = request.json or {}
    year = int(d.get('year')); month = int(d.get('month'))
    manager = d.get('manager', '전체').strip() or '전체'
    region = d.get('region', '').strip()
    visited = int(d.get('visited', 0))
    note = d.get('note', '').strip()
    if not region:
        return jsonify({'ok': False, 'msg': '권역 정보가 필요합니다'}), 400
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn = get_db()
    conn.execute("""INSERT INTO work_visit_coverage (year, month, manager, region, visited_count, note, updated_at)
        VALUES(?,?,?,?,?,?,?)
        ON CONFLICT(year, month, manager, region) DO UPDATE SET
        visited_count=excluded.visited_count, note=excluded.note, updated_at=excluded.updated_at""",
        (year, month, manager, region, visited, note, now))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/work/promotion/upload", methods=["POST"])
@login_required
def api_work_promotion_upload():
    """행사·프로모션 공지 엑셀 업로드 → 자유 텍스트 파싱해서 캘린더 항목으로 자동 요약 등록"""
    import re as _re_promo

    if 'file' not in request.files:
        return jsonify({'ok': False, 'msg': '파일이 없습니다'}), 400
    f = request.files['file']
    fname = f.filename or ''
    data = f.read()

    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    except Exception as e:
        return jsonify({'ok': False, 'msg': f'파일을 읽을 수 없습니다: {e}'}), 400

    now = datetime.now()
    events = []

    date_pattern = _re_promo.compile(
        r'(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일부터\s*(\d{1,2})일까지\s*(?:/\s*(.+))?')

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        # 채널/대상 추정 (시트명 기준: "백화점_서양" → 서양네트웍스 백화점 채널, "백화점_링크맘" → 링크맘)
        target_channel = sheet_name.replace('_', ' ')

        # 브랜드/행사명 타이틀 (2행 부근 "* ~~ 행사" 텍스트)
        title_text = ''
        for row in ws.iter_rows(min_row=1, max_row=4, values_only=True):
            for c in row:
                if c and isinstance(c, str) and c.strip().startswith('*'):
                    title_text = c.strip().lstrip('*').strip()
                    break
            if title_text: break

        # 브랜드 감지: 타이틀에서 우선, 없으면 시트 전체 텍스트(예: "* 줄즈 공급 관련") 스캔
        brand_guess = ''
        for b in ['줄즈','레카로','ABC디자인','원더폴드','카오스','엔픽스','타프토이즈']:
            if b in title_text: brand_guess = b; break
        if not brand_guess:
            for row in ws.iter_rows(values_only=True):
                for c in row:
                    if not c or not isinstance(c, str): continue
                    for b in ['줄즈','레카로','ABC디자인','원더폴드','카오스','엔픽스','타프토이즈']:
                        if b in c: brand_guess = b; break
                    if brand_guess: break
                if brand_guess: break

        # 준비물/POP 추정: 사은품 컬럼 텍스트들 수집
        prep_items = set()
        for row in ws.iter_rows(values_only=True):
            for c in row:
                if c and isinstance(c, str) and ('커버' in c or '모기장' in c or '범퍼' in c or '인서트' in c) and len(c) < 40:
                    prep_items.add(c.strip())

        # 수정2-4: 상품별 가격/공급조건/사은품 상세표 추출 (클릭 시 세부 확인용)
        price_table = []
        header_row_idx = None
        all_rows = list(ws.iter_rows(values_only=True))
        for i, row in enumerate(all_rows):
            texts = [str(c).strip() for c in row if c]
            if any('상품명' in t for t in texts):
                header_row_idx = i
                break
        if header_row_idx is not None:
            # 상품명 다음 행부터 데이터 (헤더가 1~2줄일 수 있어 상품명 있는 행+1, +2 모두 시도)
            for row in all_rows[header_row_idx+1: header_row_idx+30]:
                vals = [c for c in row if c is not None]
                if not vals: continue
                first_text = str(row[1]).strip() if len(row) > 1 and row[1] else ''
                if not first_text or first_text.startswith(('-', '*', '※')) or '상품명' in first_text:
                    continue
                # 숫자형 값들(가격) + 문자열(사은품) 분리
                nums = [c for c in row if isinstance(c, (int, float))]
                texts_in_row = [str(c).strip() for c in row if isinstance(c, str) and c.strip() and c.strip() != first_text]
                gift = next((t for t in texts_in_row if len(t) < 60 and ('커버' in t or '모기장' in t or '범퍼' in t or '인서트' in t or '없음' in t)), '')
                if nums:
                    entry = {
                        'product': first_text,
                        'consumer_price': nums[0] if len(nums) > 0 else None,
                        'event_price': nums[2] if len(nums) > 2 else (nums[-1] if nums else None),
                        'supply_price': nums[-2] if len(nums) >= 2 else None,
                        'gift': gift,
                    }
                    # 공급가격 정보가 없는 행은 별도 안내문/각주가 잘못 잡힌 것일 가능성이 높아 제외
                    if entry['supply_price'] is not None and len(nums) >= 3:
                        price_table.append(entry)

        # 기간/행사명 패턴 탐색 (전체 시트 텍스트에서)
        found_any = False
        for row in ws.iter_rows(values_only=True):
            for c in row:
                if not c or not isinstance(c, str): continue
                m = date_pattern.search(c)
                if m:
                    yy, mm, d1, d2, ev_name = m.groups()
                    period_start = f"{yy}-{int(mm):02d}-{int(d1):02d}"
                    period_end = f"{yy}-{int(mm):02d}-{int(d2):02d}"
                    events.append({
                        'year': int(yy), 'month': int(mm),
                        'period_start': period_start, 'period_end': period_end,
                        'brand': brand_guess, 'event_name': (ev_name or title_text or sheet_name).strip(),
                        'target_channel': target_channel,
                        'prep_items': ', '.join(sorted(prep_items))[:200],
                        'status': '예정',
                        'price_table': price_table,
                    })
                    found_any = True
        if not found_any and title_text:
            # 날짜 패턴을 못 찾았어도 타이틀 정보는 등록 (기간 미상으로)
            events.append({
                'year': now.year, 'month': now.month,
                'period_start': '', 'period_end': '',
                'brand': brand_guess, 'event_name': title_text,
                'target_channel': target_channel,
                'prep_items': ', '.join(sorted(prep_items))[:200],
                'status': '예정',
                'price_table': price_table,
            })

    if not events:
        return jsonify({'ok': False, 'msg': '행사 정보를 인식하지 못했습니다. 파일 형식을 확인해주세요'}), 400

    conn = get_db()
    now_str = now.strftime('%Y-%m-%d %H:%M')
    inserted = 0
    for ev in events:
        conn.execute("""INSERT INTO work_promotion
            (year, month, period_start, period_end, brand, event_name, target_channel, prep_items, status, source_filename, created_at, detail_json)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
            (ev['year'], ev['month'], ev['period_start'], ev['period_end'], ev['brand'],
             ev['event_name'], ev['target_channel'], ev['prep_items'], ev['status'], fname, now_str,
             json.dumps(ev.get('price_table', []), ensure_ascii=False)))
        inserted += 1
    conn.commit(); conn.close()

    return jsonify({'ok': True, 'inserted': inserted, 'events': events})


@app.route("/api/work/promotion/list")
@login_required
def api_work_promotion_list():
    year = int(request.args.get('year', datetime.now().year))
    month = int(request.args.get('month', datetime.now().month))
    conn = get_db()
    rows = [dict(r) for r in conn.execute(
        "SELECT * FROM work_promotion WHERE year=? AND month=? ORDER BY period_start",
        (year, month)).fetchall()]
    conn.close()
    for r in rows:
        try: r['price_table'] = json.loads(r.get('detail_json') or '[]')
        except Exception: r['price_table'] = []
    return jsonify(rows)


@app.route("/api/work/promotion/<int:pid>", methods=["DELETE"])
@login_required
def api_work_promotion_delete(pid):
    conn = get_db()
    conn.execute("DELETE FROM work_promotion WHERE id=?", (pid,))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/work/promotion/<int:pid>/status", methods=["POST"])
@login_required
def api_work_promotion_status(pid):
    status = (request.json or {}).get('status', '예정')
    conn = get_db()
    conn.execute("UPDATE work_promotion SET status=? WHERE id=?", (status, pid))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/work/retro")
@login_required
def api_work_retro():
    year = int(request.args.get('year', datetime.now().year))
    month = int(request.args.get('month', datetime.now().month))
    manager = request.args.get('manager', '전체').strip() or '전체'
    conn = get_db()
    row = conn.execute("SELECT * FROM work_retro WHERE year=? AND month=? AND manager=?",
                        (year, month, manager)).fetchone()
    conn.close()
    if row:
        return jsonify({'ok': True, 'keep_text': row['keep_text'], 'problem_text': row['problem_text'],
                         'try_text': row['try_text'], 'updated_at': row['updated_at']})
    return jsonify({'ok': True, 'keep_text': '', 'problem_text': '', 'try_text': '', 'updated_at': ''})


@app.route("/api/work/retro", methods=["POST"])
@login_required
def api_work_retro_save():
    d = request.json or {}
    year = int(d.get('year')); month = int(d.get('month'))
    manager = d.get('manager', '전체').strip() or '전체'
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn = get_db()
    conn.execute("""INSERT INTO work_retro (year, month, manager, keep_text, problem_text, try_text, updated_at)
        VALUES(?,?,?,?,?,?,?)
        ON CONFLICT(year, month, manager) DO UPDATE SET
        keep_text=excluded.keep_text, problem_text=excluded.problem_text,
        try_text=excluded.try_text, updated_at=excluded.updated_at""",
        (year, month, manager, d.get('keep_text',''), d.get('problem_text',''), d.get('try_text',''), now))
    conn.commit(); conn.close()
    return jsonify({'ok': True})



# ══════════════════════════════════════════════════════
# ── 사은품 증정 관리 API ─────────────────────────────
# ══════════════════════════════════════════════════════

GIFT_BRAND_ALIAS = {
    'RECARO': '레카로', 'JOOLZ': '줄즈', 'KAOS': '카오스', 'CHAOS': '카오스',
    'WONDERFOLD': '원더폴드', 'ENFIX': '엔픽스', 'ABC': 'ABC디자인',
    'TAFTOYS': '타프토이즈', 'TAFT': '타프토이즈',
}

# 매장명 표기가 서로 크게 다른 경우(어순 도치, "점" 유무, 부서/법인명 등)까지 매칭하기 위한 정규화 키
GIFT_STORE_PREFIX_WORDS = ['베이비하우스','링크맘','베이비파크','베이비스토리','베이비스토어',
                           '베네피아','베이비플러스','베이비세븐','베이비 투 키즈','베투키','베이비페어365']
# 매장명에 흔히 붙는 부서/카테고리/법인 표기 — 정규화 키 계산 시 노이즈로 간주해 제거
GIFT_STORE_NOISE_WORDS = ['용품','발육','유아용품','완구','서적','도서','매장','지점',
                           '주식회사','(주)','㈜','컴퍼니','법인']

def _gift_normalize_store_key(name):
    """매장명 비교용 정규화 키 — 공백/점 제거 후 부서·법인 표기는 걷어내되,
    브랜드 프리픽스(링크맘/베이비하우스 등)는 지역명과 묶어서 '브랜드::지역' 형태로 남긴다.
    '베이비하우스 향남' / '베이비하우스 향남점' / '향남베이비하우스' 는 모두 '베이비하우스::향남'으로 동일하게 수렴하지만,
    '링크맘 마곡점'과 '베이비하우스 마곡점'처럼 같은 지역명이라도 서로 다른 브랜드 체인이면
    서로 다른 매장으로 구분된다 (브랜드 프리픽스까지 지워버리면 실제로 다른 두 매장이
    같은 지역명 하나로 뭉개져서 이카운트 수량이 엉뚱하게 합산되는 심각한 오류가 생긴다)."""
    import re as _re_sk
    if not name: return ''
    cleaned = str(name).strip().replace('_', ' ')
    cleaned = _re_sk.sub(r'점\s*$', '', cleaned.strip())
    cleaned = _re_sk.sub(r'[^\w가-힣]', '', cleaned)
    for p in GIFT_STORE_NOISE_WORDS:
        # 주의: 노이즈 단어를 특수문자까지 제거해버리면 '(주)' 같은 표기가 '주' 한 글자로 줄어들어
        # '광주'처럼 실제 지명에 포함된 '주'까지 잘못 삭제되는 사고가 난다. 공백만 제거하고
        # 괄호 등 특수문자는 그대로 둬서(cleaned 쪽은 이미 특수문자가 제거된 상태이므로) 이런
        # 위험한 짧은 문자열이 다른 단어 내부까지 오염시키지 않도록 한다.
        p_clean = p.replace(' ', '')
        if len(p_clean) < 2:
            continue  # 한 글자짜리 노이즈 단어는 다른 지명을 오염시킬 위험이 커서 건너뜀
        cleaned = cleaned.replace(p_clean, '')
    if not cleaned:
        return _re_sk.sub(r'[^\w가-힣]', '', str(name).strip())

    # 브랜드 프리픽스를 지역명과 분리해서 'BRAND::REGION' 키로 — 브랜드 정보를 보존해야
    # 서로 다른 체인의 동명(同名) 지역 매장이 하나로 섞이지 않는다
    for p in GIFT_STORE_PREFIX_WORDS:
        p_clean = p.replace(' ', '')
        if p_clean and p_clean in cleaned:
            region = cleaned.replace(p_clean, '')
            return f"{p_clean}::{region}" if region else p_clean
    return cleaned


def _gift_build_canonical_store_index(conn):
    """'매장 관리 시스템'에서 이미 쓰이고 있는 정식 매장명(sales_data.real_seller / branches.name)을
    정규화 키 기준으로 인덱싱 — 새로 나타난 매장명을 처음 해석할 때 참고하는 소스.
    거래처코드→real_seller 매핑도 함께 반환(가장 강력한 매칭 근거)."""
    canonical = {}  # normalize_key -> real_seller(정식명)
    for r in conn.execute("SELECT DISTINCT real_seller FROM sales_data WHERE real_seller!=''").fetchall():
        key = _gift_normalize_store_key(r[0])
        if key and key not in canonical:
            canonical[key] = r[0]
    try:
        for r in conn.execute("SELECT DISTINCT name FROM branches WHERE name!=''").fetchall():
            key = _gift_normalize_store_key(r[0])
            if key and key not in canonical:
                canonical[key] = r[0]
    except Exception:
        pass

    trade_code_map = {}  # trade_code -> real_seller (가장 많이 등장한 매핑 우선)
    for r in conn.execute("""
        SELECT trade_code, real_seller, COUNT(*) cnt FROM sales_data
        WHERE trade_code!='' AND real_seller!='' GROUP BY trade_code, real_seller ORDER BY cnt DESC""").fetchall():
        if r[0] not in trade_code_map:
            trade_code_map[r[0]] = r[1]
    return canonical, trade_code_map


def _gift_load_learned_cache(conn):
    """학습된 매장명 매핑 전체를 메모리로 한 번에 로드 — 레코드마다 DB를 조회하지 않도록 해서
    대량 데이터에서도 매장명 재해석/정리가 느려지거나 타임아웃 나지 않게 한다."""
    cache = {}
    for kt, kv, cn in conn.execute("SELECT key_type, key_value, canonical_name FROM gift_store_learned").fetchall():
        cache[(kt, kv)] = cn
    return cache


def _gift_learn_store(conn, key_type, key_value, canonical_name, learned_cache=None):
    """매장명 해석 결과를 영구 저장 — 같은 거래처코드/매장명은 이후 항상 동일한 정식 매장명으로 인식되도록 한다."""
    if not key_value or not canonical_name:
        return
    if learned_cache is not None and learned_cache.get((key_type, key_value)) == canonical_name:
        return  # 이미 동일하게 학습돼 있으면 DB에 다시 쓸 필요 없음
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn.execute("""INSERT INTO gift_store_learned (key_type, key_value, canonical_name, updated_at)
        VALUES(?,?,?,?)
        ON CONFLICT(key_type, key_value) DO UPDATE SET canonical_name=excluded.canonical_name, updated_at=excluded.updated_at""",
        (key_type, key_value, canonical_name, now))
    if learned_cache is not None:
        learned_cache[(key_type, key_value)] = canonical_name


def _gift_resolve_store_name(conn, raw_seller='', real_seller_hint='', trade_code='',
                              canonical_index=None, trade_code_map=None, persist=True, learned_cache=None):
    """매장명 3단계 검증 — ① 원본 거래처명 → ② 실적용거래처명 → ③ 거래처코드(가장 확실) 순으로
    이미 학습된(gift_store_learned) 정식 매장명이 있는지 확인하고, 없으면 새로 해석해서 영구 저장한다.
    한 번 확정된 매핑은 이후 몇 번을 다시 업로드해도 항상 동일한 결과를 내므로 '매번 새로 추가되는' 문제와
    '매장명이 중복 표시되는' 문제를 근본적으로 방지한다.
    단, SELLER_ALIAS에 명시적으로 등록된 규칙(관리자가 직접 확정한 매장 통합 규칙)은 과거에 다르게
    학습된 캐시보다 항상 우선한다 — 그래야 새로 추가한 통합 규칙이 기존 데이터에도 즉시 반영된다.
    learned_cache를 전달하면 DB 조회 없이 메모리에서 조회해서 대량 처리 시에도 빠르게 동작한다."""
    trade_code = (trade_code or '').strip()
    raw_seller = (raw_seller or '').strip().replace('_', ' ')
    real_seller_hint = (real_seller_hint or '').strip().replace('_', ' ')

    raw_key = _gift_normalize_store_key(raw_seller) if raw_seller else ''
    real_key = _gift_normalize_store_key(real_seller_hint) if real_seller_hint else ''

    def _lookup(key_type, key_value):
        if not key_value:
            return None
        if learned_cache is not None:
            return learned_cache.get((key_type, key_value))
        r = conn.execute("SELECT canonical_name FROM gift_store_learned WHERE key_type=? AND key_value=?", (key_type, key_value)).fetchone()
        return r[0] if r else None

    # ⓪ SELLER_ALIAS에 명시적으로 등록된 매장명이면 그 규칙이 최우선(캐시된 과거 학습값보다 우선)
    explicit_alias = None
    for base in (raw_seller, real_seller_hint):
        if base and base in SELLER_ALIAS:
            explicit_alias = resolve_seller(SELLER_ALIAS[base])
            break

    canonical_guess = explicit_alias
    if not canonical_guess:
        # ① 원본 거래처명으로 1차 검증 (이미 학습된 매핑)
        canonical_guess = _lookup('raw', raw_key)
        # ② 실적용거래처명으로 2차 검증
        if not canonical_guess:
            canonical_guess = _lookup('real', real_key)
    # ③ 거래처코드로 3차 검증 (가장 확실 — 학습됐다면 최우선으로 덮어씀, 단 위 ⓪ 명시적 규칙보다는 아래)
    if not explicit_alias:
        code_learned = _lookup('code', trade_code)
        if code_learned:
            canonical_guess = code_learned

    if not canonical_guess:
        # 아직 한 번도 학습되지 않은 신규 매장명 — 새로 해석
        if trade_code and trade_code_map and trade_code in trade_code_map:
            canonical_guess = trade_code_map[trade_code]
        else:
            # 실적용거래처명이 있으면 그것을 우선 근거로, 없으면 원본 거래처명으로 해석
            base = real_seller_hint or raw_seller
            resolved = resolve_seller(SELLER_ALIAS.get(base, base))
            key = _gift_normalize_store_key(resolved)
            if canonical_index and key in canonical_index:
                canonical_guess = canonical_index[key]
            else:
                canonical_guess = resolved

    if persist and canonical_guess:
        if trade_code:
            _gift_learn_store(conn, 'code', trade_code, canonical_guess, learned_cache)
        if raw_key:
            _gift_learn_store(conn, 'raw', raw_key, canonical_guess, learned_cache)
        if real_key:
            _gift_learn_store(conn, 'real', real_key, canonical_guess, learned_cache)

    return canonical_guess or raw_seller or real_seller_hint

def _gift_normalize_brand(raw):
    """브랜드 표기(영문 등)를 표준 브랜드명으로 정규화"""
    if not raw: return ''
    raw_u = raw.strip().upper()
    for k, v in GIFT_BRAND_ALIAS.items():
        if k in raw_u:
            return v
    # 이미 한글 표준명이면 그대로
    for b in BRAND_ORDER:
        if b in raw:
            return b
    return raw.strip()


def _gift_parse_kakao_text(text):
    """카카오톡 증정 안내 텍스트를 자유형식으로 파싱해서 구조화된 항목 리스트로 변환
    지원 패턴 예시:
      '7/20 베이비하우스 송도 RECARO 백시트프로텍터 2개 증정'
      '2026-07-20 베이비 투 키즈 / JOOLZ / 범퍼바 1개 - 재고판매'
      줄바꿈으로 여러 건이 이어지는 경우 각 줄을 독립 항목으로 처리
    파싱에 자신이 없는 필드는 빈 값으로 두고, 프론트에서 사용자가 검토 후 저장하도록 함"""
    import re as _re_kk
    results = []
    lines = [l.strip() for l in text.split('\n') if l.strip()]
    cur_date = ''
    for line in lines:
        # 날짜 패턴: 7/20, 07/20, 2026-07-20, 2026.07.20, 2026년 7월 20일 등
        date_m = _re_kk.search(r'(\d{4}[-./]\d{1,2}[-./]\d{1,2})|(\d{1,2}[/.]\d{1,2})(?!\d)', line)
        if date_m:
            raw_d = date_m.group(0)
            if _re_kk.match(r'\d{4}', raw_d):
                parts = _re_kk.split(r'[-./]', raw_d)
                cur_date = f"{parts[0]}-{int(parts[1]):02d}-{int(parts[2]):02d}"
            else:
                parts = _re_kk.split(r'[/.]', raw_d)
                cur_date = f"{datetime.now().year}-{int(parts[0]):02d}-{int(parts[1]):02d}"
            line = line[:date_m.start()] + line[date_m.end():]

        # 브랜드 탐지
        brand = ''
        for k in GIFT_BRAND_ALIAS:
            if k in line.upper():
                brand = GIFT_BRAND_ALIAS[k]
                line = _re_kk.sub(k, '', line, flags=_re_kk.IGNORECASE)
                break
        if not brand:
            for b in BRAND_ORDER:
                if b in line:
                    brand = b
                    line = line.replace(b, '')
                    break

        # 수량 탐지: "2개", "3EA", "x2" 등
        qty = 1
        qty_m = _re_kk.search(r'(\d+)\s*(개|EA|ea)', line)
        if qty_m:
            qty = int(qty_m.group(1))
            line = line[:qty_m.start()] + line[qty_m.end():]

        # 구분자(/,-,·) 기준으로 분리해서 매장명/품목/사유 추정
        tokens = [t.strip() for t in _re_kk.split(r'[/·]|(?<!\d)-(?!\d)', line) if t.strip()]
        # 남은 첫 토큰 = 매장명, 두번째 = 품목, 나머지 = 사유
        store_name = tokens[0] if tokens else ''
        item_name = tokens[1] if len(tokens) > 1 else ''
        reason = ' '.join(tokens[2:]) if len(tokens) > 2 else ''

        if not store_name and not item_name:
            continue  # 파싱 불가한 줄(공지/인사말 등)은 건너뜀

        results.append({
            'usage_date': cur_date,
            'store_name': store_name,
            'brand': brand,
            'item_name': item_name,
            'quantity': qty,
            'reason': reason,
            'kakao_raw_text': line,
        })
    return results


@app.route("/api/gift/usage/parse-kakao", methods=["POST"])
@login_required
def api_gift_parse_kakao():
    """카카오톡 텍스트 붙여넣기 → 구조화된 미리보기 항목 반환 (저장은 별도 확정 단계에서)"""
    text = (request.json or {}).get('text', '')
    if not text.strip():
        return jsonify({'ok': False, 'msg': '텍스트를 입력해주세요'}), 400
    items = _gift_parse_kakao_text(text)
    return jsonify({'ok': True, 'items': items, 'count': len(items)})


@app.route("/api/gift/usage/upload-excel", methods=["POST"])
@login_required
def api_gift_usage_upload_excel():
    """사은품 사용내역(건별) 관리대장 엑셀 업로드 — 구조화된 컬럼을 직접 읽어 미리보기로 반환
    (수정1+4: 카톡 텍스트 파서로 엑셀을 억지로 분석하면서 매장명 등이 깨지던 근본 문제 해결.
    구조화된 엑셀 컬럼을 헤더명 기반으로 정확히 인식해서 읽는다)"""
    if 'file' not in request.files:
        return jsonify({'ok': False, 'msg': '파일이 없습니다'}), 400
    f = request.files['file']
    data = f.read()
    wb = _load_workbook_resilient(data)
    if wb is None:
        return jsonify({'ok': False, 'msg': '엑셀 파일을 읽을 수 없습니다'}), 400

    # '사용내역' 관련 시트 우선 탐색, 없으면 첫 시트
    ws = None
    for sn in wb.sheetnames:
        if '사용내역' in sn:
            ws = wb[sn]; break
    if ws is None:
        ws = wb[wb.sheetnames[0]]

    # 헤더 행 탐색 (사용일자/매장명 컬럼 위치 파악)
    header_row_idx = None
    col_map = {}
    HDR_ALIASES = {
        'usage_date': ['요청일자', '사용일자', '일자'],
        'ship_date': ['발송일자'],
        'store_name': ['매장명'],
        'brand': ['브랜드'],
        'item_name': ['사은품 품목', '품목', '사은품품목'],
        'quantity': ['수량(EA)', '수량'],
        'unit_price': ['소비자가(단가)', '단가', '소비자가'],
        'reason': ['사용 사유/행사내용', '사용 사유 / 행사내용', '사용사유', '사유', '행사내용'],
        'real_seller': ['실적용거래처명', '실적용 거래처명'],
        'manager': ['영업담당', '담당'],
        'note': ['비고'],
    }
    for ri in range(1, min(10, ws.max_row+1)):
        vals = {}
        for ci in range(1, ws.max_column+1):
            v = ws.cell(ri, ci).value
            if v: vals[str(v).strip()] = ci
        if any(h in vals for h in HDR_ALIASES['usage_date']) and any(h in vals for h in HDR_ALIASES['store_name']):
            header_row_idx = ri
            for field, aliases in HDR_ALIASES.items():
                for a in aliases:
                    if a in vals:
                        col_map[field] = vals[a]; break
            break

    if not header_row_idx:
        return jsonify({'ok': False, 'msg': '"사용일자"·"매장명" 컬럼을 찾을 수 없습니다. 관리대장 형식을 확인해주세요'}), 400

    items = []
    for ri in range(header_row_idx+1, ws.max_row+1):
        store_name = ws.cell(ri, col_map['store_name']).value if 'store_name' in col_map else None
        usage_date_raw = ws.cell(ri, col_map['usage_date']).value if 'usage_date' in col_map else None
        if not store_name or not usage_date_raw:
            continue
        # 날짜 정규화 (datetime 객체 또는 문자열 모두 대응)
        if hasattr(usage_date_raw, 'strftime'):
            usage_date = usage_date_raw.strftime('%Y-%m-%d')
        else:
            usage_date = str(usage_date_raw).strip().replace('.', '-').replace('/', '-')[:10]

        def _cell(field):
            ci = col_map.get(field)
            return ws.cell(ri, ci).value if ci else None

        qty_raw = _cell('quantity')
        try: qty = int(qty_raw) if qty_raw is not None else 1
        except Exception: qty = 1
        price_raw = _cell('unit_price')
        try: unit_price = int(price_raw) if price_raw is not None else 0
        except Exception: unit_price = 0

        ship_date_raw = _cell('ship_date')
        if ship_date_raw and hasattr(ship_date_raw, 'strftime'):
            ship_date = ship_date_raw.strftime('%Y-%m-%d')
        elif ship_date_raw:
            ship_date = str(ship_date_raw).strip().replace('.', '-').replace('/', '-')[:10]
        else:
            ship_date = ''

        items.append({
            'usage_date': usage_date,
            'ship_date': ship_date,
            'store_name': str(store_name).strip(),
            'brand': _gift_normalize_brand(str(_cell('brand') or '')),
            'item_name': str(_cell('item_name') or '').strip(),
            'quantity': qty,
            'unit_price': unit_price,
            'reason': str(_cell('reason') or '').strip(),
            'manager': str(_cell('manager') or '').strip(),
            'note': str(_cell('note') or '').strip(),
            'source': '엑셀업로드',
        })

    if not items:
        return jsonify({'ok': False, 'msg': '읽을 수 있는 데이터 행이 없습니다'}), 400

    # 수정1: 엑셀 파일 내 동일 행(일자+매장명+브랜드+품목+수량+단가) 중복은 1건만 남김
    dedup_items = []
    seen = set()
    dup_count = 0
    for it in items:
        key = (it['usage_date'], resolve_seller(SELLER_ALIAS.get(it['store_name'], it['store_name'])),
               it['brand'], it['item_name'].replace(' ', ''), it['quantity'], it['unit_price'])
        if key in seen:
            dup_count += 1
            continue
        seen.add(key)
        dedup_items.append(it)

    # 이미 DB(사용내역)에 등록된 건과도 대조해서 알려줌(저장 시점에 최종적으로 한 번 더 걸러짐)
    conn = get_db()
    existing_keys = set()
    for r in conn.execute("SELECT usage_date, real_seller, brand, item_name, quantity, unit_price FROM gift_usage_record").fetchall():
        existing_keys.add((r[0], r[1], r[2], (r[3] or '').replace(' ', ''), r[4], r[5]))
    conn.close()
    already_saved = 0
    for it in dedup_items:
        key = (it['usage_date'], resolve_seller(SELLER_ALIAS.get(it['store_name'], it['store_name'])),
               it['brand'], it['item_name'].replace(' ', ''), it['quantity'], it['unit_price'])
        if key in existing_keys:
            already_saved += 1

    return jsonify({'ok': True, 'items': dedup_items, 'count': len(dedup_items),
                     'dup_in_file': dup_count, 'already_saved': already_saved})


@app.route("/api/gift/usage/list")
@login_required
def api_gift_usage_list():
    month = request.args.get('month', '').strip()
    conn = get_db()
    q = "SELECT * FROM gift_usage_record WHERE 1=1"
    params = []
    if month: q += " AND usage_month=?"; params.append(month)
    q += " ORDER BY usage_date DESC, id DESC"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]
    conn.close()
    return jsonify(rows)


@app.route("/api/gift/usage/add", methods=["POST"])
@login_required
def api_gift_usage_add():
    """사용내역(건별) 단건 또는 다건(일괄) 추가 — 동일 건(일자+매장+브랜드+품목+수량+단가) 중복은 1건만 반영"""
    d = request.json or {}
    items = d.get('items') if 'items' in d else [d]
    conn = get_db()
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    canonical_index, trade_code_map = _gift_build_canonical_store_index(conn)
    learned_cache = _gift_load_learned_cache(conn)

    # 기존 DB에 이미 있는 건들의 중복판정 키 집합 (재업로드/재입력 시 누적 방지)
    existing_keys = set()
    for r in conn.execute("SELECT usage_date, real_seller, brand, item_name, quantity, unit_price FROM gift_usage_record").fetchall():
        existing_keys.add((r[0], r[1], r[2], (r[3] or '').replace(' ', ''), r[4], r[5]))

    inserted = 0
    skipped_dup = 0
    seen_in_batch = set()
    touched_months = set()
    for it in items:
        usage_date = it.get('usage_date', '').strip()
        store_name = it.get('store_name', '').strip()
        if not usage_date or not store_name:
            continue
        brand = _gift_normalize_brand(it.get('brand', ''))
        real_seller = _gift_resolve_store_name(conn, raw_seller=store_name, canonical_index=canonical_index,
                                                trade_code_map=trade_code_map, learned_cache=learned_cache)
        qty = int(it.get('quantity', 1) or 1)
        unit_price = int(it.get('unit_price', 0) or 0)
        item_name = it.get('item_name', '')
        ship_date = (it.get('ship_date') or '').strip()
        dup_key = (usage_date, real_seller, brand, item_name.replace(' ', ''), qty, unit_price)
        if dup_key in existing_keys or dup_key in seen_in_batch:
            skipped_dup += 1
            continue
        seen_in_batch.add(dup_key)
        consumer_amount = unit_price * qty
        cost_amount = round(consumer_amount * 0.5)
        conn.execute("""INSERT INTO gift_usage_record
            (usage_date, store_name, brand, item_name, quantity, unit_price, consumer_amount, cost_amount,
             reason, real_seller, manager, note, usage_month, source, kakao_raw_text, created_at, ship_date)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (usage_date, store_name, brand, item_name, qty, unit_price, consumer_amount, cost_amount,
             it.get('reason',''), real_seller, it.get('manager',''), it.get('note',''),
             usage_date[:7], it.get('source','수동입력'), it.get('kakao_raw_text',''), now, ship_date))
        inserted += 1
        touched_months.add(usage_date[:7])
    conn.commit()
    # 방금 저장한 건들이 속한 월에 한해서만 중복 정리 (전체 이력을 매번 훑지 않아 대량 데이터에서도 빠름)
    removed_u = removed_e = 0
    if touched_months:
        removed_u, removed_e = _gift_dedupe_existing_records(conn, months=touched_months)
        conn.commit()
    _gift_auto_match(conn)
    conn.commit(); conn.close()
    return jsonify({'ok': True, 'inserted': inserted, 'skipped_dup': skipped_dup, 'cleaned_dup': removed_u})


@app.route("/api/gift/usage/<int:rid>", methods=["DELETE"])
@login_required
def api_gift_usage_delete(rid):
    conn = get_db()
    conn.execute("DELETE FROM gift_usage_record WHERE id=?", (rid,))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/gift/usage/bulk-delete", methods=["POST"])
@login_required
def api_gift_usage_bulk_delete():
    """사용내역(건별) 여러 건 한 번에 삭제"""
    ids = (request.json or {}).get('ids') or []
    ids = [int(i) for i in ids if str(i).isdigit() or isinstance(i, int)]
    if not ids:
        return jsonify({'ok': False, 'msg': '삭제할 항목이 없습니다'}), 400
    conn = get_db()
    placeholders = ','.join('?' * len(ids))
    conn.execute(f"DELETE FROM gift_usage_record WHERE id IN ({placeholders})", ids)
    conn.commit(); conn.close()
    return jsonify({'ok': True, 'deleted': len(ids)})


@app.route("/api/gift/usage/<int:rid>", methods=["PUT"])
@login_required
def api_gift_usage_update(rid):
    d = request.json or {}
    conn = get_db()
    qty = int(d.get('quantity', 1) or 1)
    unit_price = int(d.get('unit_price', 0) or 0)
    consumer_amount = unit_price * qty
    cost_amount = round(consumer_amount * 0.5)
    canonical_index, trade_code_map = _gift_build_canonical_store_index(conn)
    real_seller = _gift_resolve_store_name(conn, raw_seller=d.get('store_name',''), canonical_index=canonical_index, trade_code_map=trade_code_map)
    conn.execute("""UPDATE gift_usage_record SET
        usage_date=?, store_name=?, brand=?, item_name=?, quantity=?, unit_price=?,
        consumer_amount=?, cost_amount=?, reason=?, real_seller=?, manager=?, note=?, usage_month=?, ship_date=?
        WHERE id=?""",
        (d.get('usage_date',''), d.get('store_name',''), _gift_normalize_brand(d.get('brand','')),
         d.get('item_name',''), qty, unit_price, consumer_amount, cost_amount, d.get('reason',''),
         real_seller, d.get('manager',''), d.get('note',''), d.get('usage_date','')[:7],
         (d.get('ship_date') or '').strip(), rid))
    conn.commit()
    # 매장/브랜드/수량이 바뀌었을 수 있으므로 대사 상태 재계산
    _gift_auto_match(conn)
    conn.commit(); conn.close()
    return jsonify({'ok': True})


def _gift_parse_ecount_date(raw):
    """이카운트 '일자'열에서 날짜와 전표번호를 최대한 유연하게 분리.
    'YYYY/MM/DD -123' 텍스트뿐 아니라 'YYYY-MM-DD', 'YYYY.MM.DD', 엑셀 날짜(datetime) 셀도 지원한다.
    (기존엔 '/' 구분자 텍스트만 인식해서, 엑셀이 날짜를 datetime으로 읽거나 '-'로 구분된 경우
    날짜가 통째로 빈 값이 되어 사용내역과 절대 매칭되지 않는 문제가 있었다)"""
    import re as _re_ed
    from datetime import datetime as _dt_ed, date as _date_ed
    if raw is None:
        return '', ''
    if isinstance(raw, (_dt_ed, _date_ed)):
        return raw.strftime('%Y-%m-%d'), ''
    s = str(raw).strip()
    m = _re_ed.match(r'(\d{4})[/\-\.](\d{1,2})[/\-\.](\d{1,2})\s*-?\s*(\d+)?', s)
    if not m:
        return '', ''
    y, mo, d, voucher = m.groups()
    try:
        date_str = f"{int(y):04d}-{int(mo):02d}-{int(d):02d}"
    except Exception:
        return '', ''
    return date_str, (voucher or '')


@app.route("/api/gift/ecount/upload", methods=["POST"])
@login_required
def api_gift_ecount_upload():
    """이카운트 판매현황 엑셀 업로드 → '구분=증정' 건만 추출 저장 + 사용내역과 자동 매칭
    수정2: 매장명은 원본 거래처명이 아닌 '실적용거래처명'(이미 정리된 정식 매장명) 컬럼을 우선 사용,
    거래처코드가 있으면 sales_data에 축적된 거래처코드→정식매장명 매핑을 최우선으로 적용해서
    '주식회사 에이치원컴퍼니' 같은 법인명도 실제 매장으로 정확히 인식한다.
    수정3: 브랜드는 품목그룹 컬럼 + 품목명의 [브랜드] 태그를 함께 봐서 remap_group으로 정규화한다."""
    if 'file' not in request.files:
        return jsonify({'ok': False, 'msg': '파일이 없습니다'}), 400
    f = request.files['file']
    data = f.read()
    filename = f.filename or ''

    # 파일 자체가 이미 업로드된 적이 있는지 확인 (행 단위 유사도가 아닌 파일 해시로 판단 —
    # 서로 다른 진짜 거래가 같은 날짜/매장/품목/수량이어서 우연히 겹치는 경우까지 중복으로
    # 오판해서 데이터를 유실시키는 사고를 원천 차단한다)
    import hashlib
    file_hash = hashlib.sha256(data).hexdigest()
    force = str(request.form.get('force', '')).lower() in ('1', 'true', 'yes')
    conn_check = get_db()
    prev = conn_check.execute("SELECT filename, uploaded_at, row_count FROM gift_ecount_upload_log WHERE file_hash=?", (file_hash,)).fetchone()
    conn_check.close()
    if prev and not force:
        return jsonify({'ok': False, 'already_uploaded': True,
                         'msg': f'이 파일은 이미 업로드된 파일이에요 ("{prev[0]}", {prev[1]}에 {prev[2]}건 처리됨). '
                                f'그래도 다시 처리하시겠어요? (예: 이전 업로드 때 일부 항목이 누락됐던 경우 다시 반영하려면 진행하세요)'}), 409

    wb = _load_workbook_resilient(data)
    if wb is None:
        return jsonify({'ok': False, 'msg': '엑셀 파일을 읽을 수 없습니다'}), 400
    ws = wb[wb.sheetnames[0]]

    # 헤더 행 탐색 (일자/거래처명/실적용거래처명/거래처코드/품목그룹/품명/수량/구분 컬럼 위치 파악)
    header_row_idx = None
    col_map = {}
    for ri in range(1, min(6, ws.max_row+1)):
        vals = {}
        for ci in range(1, ws.max_column+1):
            v = ws.cell(ri, ci).value
            if v: vals[str(v).strip()] = ci
        if '일자' in vals and ('판매처명' in vals or '거래처명' in vals or '실적용거래처명' in vals):
            header_row_idx = ri
            col_map = {
                'date': vals.get('일자'),
                'seller_real': vals.get('실적용거래처명') or vals.get('실적용 거래처명'),
                'seller_raw': vals.get('판매처명') or vals.get('거래처명'),
                'trade_code': vals.get('거래처코드'),
                'item_group': vals.get('품목그룹') or vals.get('품목 그룹'),
                'item': vals.get('품명 및 규격') or vals.get('품명'),
                'qty': vals.get('수량'),
                'gubun': vals.get('구분'),
            }
            break
    if not header_row_idx or not col_map.get('gubun'):
        return jsonify({'ok': False, 'msg': '"구분" 컬럼을 찾을 수 없습니다. 이카운트 판매현황 형식을 확인해주세요'}), 400

    try:
        conn = get_db()

        # 강제 재업로드(force)인 경우 — 이 파일로 예전에 들어갔던 행들을 모두 지우고 다시 반영한다.
        # ① 이 파일 해시로 이미 태깅된 행(직전에 이 파일을 정상적으로 올렸던 경우)은 통째로 지운다.
        # ② 예전(수정 전) 코드가 해시 태깅 없이 잘못 걸러내서 일부만 반영했던 legacy 행들도,
        #    이번 파일에 실제로 존재하는 (일자+품목명) 조합에 한해서만 정확히 찾아 지운다.
        # 이렇게 해야 재반영 시 기존 행과 새 행이 겹쳐서 수량이 두 배로 불어나지 않는다.
        if prev and force:
            removed_same_hash = conn.execute("DELETE FROM gift_ecount_record WHERE file_hash=?", (file_hash,)).rowcount
            file_keys = set()
            for ri in range(header_row_idx+1, ws.max_row+1):
                gubun_chk = ws.cell(ri, col_map['gubun']).value
                if not gubun_chk or '증정' not in str(gubun_chk):
                    continue
                d_chk = ws.cell(ri, col_map['date']).value
                item_chk = ws.cell(ri, col_map['item']).value
                if d_chk and item_chk:
                    file_keys.add((str(d_chk), str(item_chk)))
            for date_raw_k, item_k in file_keys:
                conn.execute(
                    "DELETE FROM gift_ecount_record WHERE (file_hash='' OR file_hash IS NULL) AND ecount_date_raw=? AND item_name=?",
                    (date_raw_k, item_k))
            conn.commit()

        canonical_index, trade_code_map = _gift_build_canonical_store_index(conn)
        learned_cache = _gift_load_learned_cache(conn)
        # 수정4: 판매실적 업로드 이력에 쌓인 거래처코드 매핑을 아직 학습되지 않은 것들 위주로 선반영 (메모리 캐시로 처리, DB 왕복 없음)
        for tc, name in trade_code_map.items():
            if learned_cache.get(('code', tc)) != name:
                _gift_learn_store(conn, 'code', tc, name, learned_cache)
        now = datetime.now().strftime('%Y-%m-%d %H:%M')
        batch = now.replace(' ','').replace(':','').replace('-','')
        inserted = 0
        touched_dates = set()
        # 행 단위 내용 비교로 중복을 판단하지 않는다 — 같은 전표번호 아래 완전히 동일해 보이는 행이
        # 여러 개 있어도(예: -103번 전표가 1개씩 5줄로 나뉘어 있는 경우) 그건 실제로 5개의 개별 단위를
        # 나타내는 정상 데이터이므로 전부 그대로 반영해야 한다. 재업로드로 인한 중복은 행 내용이 아니라
        # '파일 자체가 이미 업로드됐는지'(파일 해시)로만 판단한다 — 이미 위에서 확인했다.
        for ri in range(header_row_idx+1, ws.max_row+1):
            gubun = ws.cell(ri, col_map['gubun']).value
            if not gubun or '증정' not in str(gubun):
                continue
            date_raw = ws.cell(ri, col_map['date']).value
            seller_raw = str(ws.cell(ri, col_map['seller_raw']).value or '').strip() if col_map.get('seller_raw') else ''
            seller_real = str(ws.cell(ri, col_map['seller_real']).value or '').strip() if col_map.get('seller_real') else ''
            if not seller_raw and not seller_real:
                continue
            item = ws.cell(ri, col_map['item']).value
            item_group = ws.cell(ri, col_map['item_group']).value if col_map.get('item_group') else ''
            trade_code_raw = ws.cell(ri, col_map['trade_code']).value if col_map.get('trade_code') else ''
            # 거래처코드가 숫자(정수/실수)로 읽힌 경우도 안전하게 문자열화 (예: 1234567890.0 → 1234567890)
            if isinstance(trade_code_raw, float) and trade_code_raw == int(trade_code_raw):
                trade_code = str(int(trade_code_raw))
            else:
                trade_code = str(trade_code_raw or '').strip()
            qty_raw = ws.cell(ri, col_map['qty']).value
            try:
                qty = int(float(str(qty_raw).replace(',', '').strip())) if qty_raw not in (None, '') else 0
            except Exception:
                qty = 0
            if not date_raw or not item:
                continue
            ecount_date, voucher = _gift_parse_ecount_date(date_raw)
            # 수정3: ①원본 거래처명 → ②실적용거래처명 → ③거래처코드(가장 확실) 3단계 검증으로 정식 매장명 확정
            real_seller = _gift_resolve_store_name(conn, raw_seller=seller_raw, real_seller_hint=seller_real,
                                                    trade_code=trade_code, canonical_index=canonical_index,
                                                    trade_code_map=trade_code_map, learned_cache=learned_cache)
            brand = remap_group(str(item_group or ''), str(item))
            conn.execute("""INSERT INTO gift_ecount_record
                (upload_batch, ecount_date_raw, ecount_date, voucher_no, real_seller, brand, item_name, quantity, uploaded_at, raw_seller, trade_code, file_hash)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
                (batch, str(date_raw), ecount_date, voucher, real_seller, brand, str(item), qty, now, seller_raw, trade_code, file_hash))
            inserted += 1
            if ecount_date: touched_dates.add(ecount_date[:7])

        conn.commit()

        # 이번 업로드로 새로 들어온 월(月)에 한해서만 중복 정리 (전체 이력을 매번 훑지 않아 대량 데이터에서도 빠름)
        if touched_dates:
            _gift_dedupe_existing_records(conn, months=touched_dates)
            conn.commit()

        # 자동 매칭: gift_usage_record와 real_seller + 날짜 + 브랜드 기준으로 대사
        _gift_auto_match(conn)
        conn.commit()

        # 파일 해시 기록 — 이 파일이 재업로드되면 (행이 아니라 파일 단위로) 걸러지도록
        try:
            conn.execute("""INSERT INTO gift_ecount_upload_log (file_hash, filename, row_count, uploaded_at) VALUES(?,?,?,?)
                ON CONFLICT(file_hash) DO UPDATE SET filename=excluded.filename, row_count=excluded.row_count, uploaded_at=excluded.uploaded_at""",
                         (file_hash, filename, inserted, now))
            conn.commit()
        except Exception:
            pass
        conn.close()

        return jsonify({'ok': True, 'inserted': inserted})
    except Exception as e:
        import traceback; traceback.print_exc()
        try: conn.close()
        except Exception: pass
        return jsonify({'ok': False, 'msg': f'업로드 처리 중 오류: {e}'}), 500


def _gift_reconcile_store_names(conn, canonical_index, trade_code_map, learned_cache=None):
    """기존에 이미 저장된 사용내역/이카운트 레코드의 매장명을 3단계 검증 로직으로 다시 확정해서
    같은 매장이 서로 다른 표기로 흩어져 보이던 기존 데이터를 즉시 하나로 통합한다.
    learned_cache를 전달하면 레코드마다 DB를 조회하지 않아 대량 데이터에서도 빠르게 끝난다."""
    if learned_cache is None:
        learned_cache = _gift_load_learned_cache(conn)
    changed = 0
    for r in conn.execute("SELECT id, store_name, real_seller FROM gift_usage_record").fetchall():
        rid, store_name, old_real = r
        new_real = _gift_resolve_store_name(conn, raw_seller=store_name,
                                             canonical_index=canonical_index, trade_code_map=trade_code_map,
                                             learned_cache=learned_cache)
        if new_real and new_real != old_real:
            conn.execute("UPDATE gift_usage_record SET real_seller=? WHERE id=?", (new_real, rid))
            changed += 1
    for r in conn.execute("SELECT id, raw_seller, real_seller, trade_code FROM gift_ecount_record").fetchall():
        rid, raw_seller, old_real, trade_code = r
        new_real = _gift_resolve_store_name(conn, raw_seller=raw_seller, real_seller_hint=old_real,
                                             trade_code=trade_code, canonical_index=canonical_index,
                                             trade_code_map=trade_code_map, learned_cache=learned_cache)
        if new_real and new_real != old_real:
            try:
                conn.execute("UPDATE gift_ecount_record SET real_seller=? WHERE id=?", (new_real, rid))
                changed += 1
            except sqlite3.IntegrityError:
                # 병합 결과 (일자+매장명+품목)이 이미 존재하는 다른 행과 같아짐 — 사실상 동일 건이므로
                # 이 행은 중복으로 보고 제거한다 (전체 정리가 이 한 건 때문에 실패하지 않도록)
                conn.execute("DELETE FROM gift_ecount_record WHERE id=?", (rid,))
                changed += 1
    return changed


def _gift_dedupe_existing_records(conn, months=None):
    """사용내역(건별) 쪽의 중복 레코드만 정리한다 — (일자+정식매장명+브랜드+품목+수량+단가) 기준으로
    묶어 가장 먼저 등록된 1건만 남긴다. 이카운트 쪽은 행 내용 유사도로는 절대 정리하지 않는다
    (아래 참고). months가 주어지면 해당 월(YYYY-MM 집합)만 대상으로 해서 대량 데이터에서도 빠르게 끝난다."""
    removed_usage = 0
    groups = {}
    uq = "SELECT id, usage_date, real_seller, brand, item_name, quantity, unit_price FROM gift_usage_record"
    if months:
        placeholders = ','.join('?' * len(months))
        uq += f" WHERE substr(usage_date,1,7) IN ({placeholders})"
    uq += " ORDER BY id"
    for r in conn.execute(uq, list(months) if months else []).fetchall():
        rid, usage_date, real_seller, brand, item_name, quantity, unit_price = r
        key = (usage_date, real_seller, brand, (item_name or '').replace(' ', ''), quantity, unit_price)
        groups.setdefault(key, []).append(rid)
    for key, ids in groups.items():
        if len(ids) > 1:
            for dup_id in ids[1:]:
                conn.execute("DELETE FROM gift_usage_record WHERE id=?", (dup_id,))
                removed_usage += 1

    # 이카운트 쪽은 행 내용이 같다고 해서 중복으로 판단하지 않는다 — 같은 전표번호 아래 완전히
    # 동일해 보이는 행(예: 1개씩 5줄로 나뉜 -103번 전표)이 실제로는 서로 다른 개별 단위를 나타내는
    # 정상 데이터인 경우가 있어서, 이런 걸 지워버리면 수량이 실제보다 적게 잡히는 사고가 난다.
    # 재업로드로 인한 중복은 파일 해시 기반 업로드 이력관리로 막고 있으므로 여기서는 건드리지 않는다.
    removed_ecount = 0
    return removed_usage, removed_ecount


# 사은품 대사(매칭) 전용 매장 동일시 규칙 — 실제로는 같은 매장이지만 표기(언더스코어, 지점명,
# 별칭 등)가 달라 정규화 키가 서로 다르게 나오는 경우를 그룹으로 묶어준다.
# (표시용 real_seller는 그대로 두고, 대사 매칭 시에만 같은 매장으로 간주)
GIFT_STORE_EQUIV_GROUPS = [
    {'베이비하우스::광주', '베이비하우스::영통', '베이비하우스::수원'},  # 광주점·수원점 매출이 이카운트엔 영통점으로 찍힘
    {'베이비하우스::군포', '베이비하우스::안양'},                        # 베이비하우스 군포점 = 안양점
    {'베이비하우스::대전세종', '베이비하우스::대전'},                    # 베이비하우스 대전세종점 = 대전점
    {'베이비투키즈', '베투키'},                                          # 베이비 투 키즈 = 베투키 (별칭)
    {'베네피아::다산', '베이비스토어::다산'},                            # 베네피아 다산 = 베이비스토어 다산 (별칭)
]
GIFT_MATCH_STORE_EQUIV = {}
for _grp in GIFT_STORE_EQUIV_GROUPS:
    _canon = sorted(_grp)[0]
    for _k in _grp:
        GIFT_MATCH_STORE_EQUIV[_k] = _canon

def _gift_canon_match_key(key):
    """대사 매칭 시에만 쓰는 매장 그룹 대표키 변환 — 위 GIFT_STORE_EQUIV_GROUPS에 속하면 대표키로 통일"""
    return GIFT_MATCH_STORE_EQUIV.get(key, key)

def _gift_auto_match(conn):
    """이카운트 증정 건과 사용내역(건별)을 자동 대사.
    ① 1차 조건: 매장(실적용거래처명) + 발송일자 가 이카운트의 날짜와 같아야 같은 건으로 본다
       — 사용내역의 '발송일자'만을 기준으로 삼는다(요청일자로 대체 추정하지 않음). 발송일자가
       비어있으면 어떤 이카운트 날짜와도 자동으로 맞춰볼 수 없으므로 '누락'으로 표시하고
       발송일자 입력이 필요하다고 안내한다. 이렇게 해야 매장의 다른 날짜 건들이 서로 섞여
       '수량상이'가 잘못 발생하는 문제가 생기지 않는다.
    ② 2차 조건: 그 안에서 브랜드별 수량 합계를 비교 — 같은 매장·같은 날짜 안에서
       색상 등으로 여러 줄에 나뉜 품목은 자동으로 하나로 묶여서 비교되지만,
       날짜가 다르면 절대 합쳐지지 않는다 (매장은 같아도 날짜가 다르면 별개 건).
    ① 일치: 매장+날짜+브랜드 단위로 이카운트 수량 합계 = 대장 수량 합계
    ② 수량상이: 매장+날짜+브랜드는 맞는데 합계 수량이 다름
    ③ 누락: 해당 매장+날짜+브랜드 조합이 상대편에 아예 없음 (또는 발송일자 미입력)"""
    # store_key 갱신 (신규/수정된 레코드 대비)
    for uid, useller, ustore in conn.execute("SELECT id, real_seller, store_name FROM gift_usage_record").fetchall():
        key = _gift_normalize_store_key(useller or ustore)
        conn.execute("UPDATE gift_usage_record SET store_key=? WHERE id=?", (key, uid))
    for eid, eseller in conn.execute("SELECT id, real_seller FROM gift_ecount_record").fetchall():
        key = _gift_normalize_store_key(eseller)
        conn.execute("UPDATE gift_ecount_record SET store_key=? WHERE id=?", (key, eid))

    usage_rows = conn.execute("SELECT id, store_key, brand, quantity, usage_date, ship_date, item_name FROM gift_usage_record").fetchall()
    ecount_rows = conn.execute("SELECT id, store_key, brand, quantity, ecount_date, item_name FROM gift_ecount_record").fetchall()

    # (store_key, 발송일자, brand) 단위로 그룹핑 — 같은 매장·같은 발송일자 안에서 색상별로 나뉜 여러 줄만 합산됨
    u_groups = {}  # key -> {'ids':[...], 'qty':int, 'latest':(date,item), 'no_ship_date':bool}
    for uid, ukey, ubrand, uqty, udate, uship, uitem in usage_rows:
        match_key = _gift_canon_match_key(ukey)  # 대사용 매장 동일시 규칙 적용
        match_date = uship or None  # 발송일자만 사용 — 요청일자로 대체 추정하지 않음
        g = u_groups.setdefault((match_key, match_date, ubrand), {'ids': [], 'qty': 0, 'latest': (udate, uitem), 'no_ship_date': not uship})
        g['ids'].append(uid); g['qty'] += (uqty or 0)
        if not uship: g['no_ship_date'] = True
        if (udate or '') >= (g['latest'][0] or ''): g['latest'] = (udate, uitem)

    e_groups = {}
    for eid, ekey, ebrand, eqty, edate, eitem in ecount_rows:
        ekey_canon = _gift_canon_match_key(ekey)  # 이카운트 쪽에도 동일하게 그룹 대표키 적용
        g = e_groups.setdefault((ekey_canon, edate, ebrand), {'ids': [], 'qty': 0})
        g['ids'].append(eid); g['qty'] += (eqty or 0)

    all_keys = set(u_groups.keys()) | set(e_groups.keys())
    for key in all_keys:
        ug = u_groups.get(key)
        eg = e_groups.get(key)
        match_date = key[1]
        if ug and eg and match_date:
            if ug['qty'] == eg['qty']:
                status, note = '일치', ''
            else:
                status = '수량상이'
                note = f"수량 상이 — 이카운트 {eg['qty']}개 vs 대장 {ug['qty']}개"
            for uid in ug['ids']:
                conn.execute("UPDATE gift_usage_record SET match_status=? WHERE id=?", (status, uid))
            rep_uid = ug['ids'][0]
            for eid in eg['ids']:
                conn.execute("UPDATE gift_ecount_record SET match_status=?, match_note=?, matched_usage_id=? WHERE id=?",
                             (status, note, rep_uid, eid))
        elif ug and (not eg or not match_date):
            note = '발송일자가 입력되지 않아 자동대사를 할 수 없습니다 — 발송일자를 입력해주세요' if ug.get('no_ship_date') else ''
            for uid in ug['ids']:
                conn.execute("UPDATE gift_usage_record SET match_status='누락' WHERE id=?", (uid,))
        elif eg and not ug:
            for eid in eg['ids']:
                conn.execute("UPDATE gift_ecount_record SET match_status='누락', match_note='', matched_usage_id=NULL WHERE id=?", (eid,))


@app.route("/api/gift/reconcile", methods=["POST"])
@login_required
def api_gift_reconcile():
    """수동 정리 버튼 — 지금까지 쌓인 사용내역/이카운트 레코드의 매장명을 3단계 검증으로 다시 통합하고
    그 결과로 드러난 중복 레코드를 정리한다. 엑셀을 새로 올리지 않아도 바로 실행할 수 있다.
    (메모리 캐시를 사용해서 레코드 수가 많아도 타임아웃 없이 빠르게 끝난다)"""
    try:
        conn = get_db()
        canonical_index, trade_code_map = _gift_build_canonical_store_index(conn)
        learned_cache = _gift_load_learned_cache(conn)
        for tc, name in trade_code_map.items():
            if learned_cache.get(('code', tc)) != name:
                _gift_learn_store(conn, 'code', tc, name, learned_cache)
        conn.commit()
        changed = _gift_reconcile_store_names(conn, canonical_index, trade_code_map, learned_cache=learned_cache)
        conn.commit()
        removed_u, removed_e = _gift_dedupe_existing_records(conn)
        conn.commit()
        _gift_auto_match(conn)
        conn.commit(); conn.close()
        return jsonify({'ok': True, 'reconciled': changed, 'removed_usage_dup': removed_u, 'removed_ecount_dup': removed_e})
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'ok': False, 'msg': f'정리 중 오류: {e}'}), 500


@app.route("/api/gift/check/list")
@login_required
def api_gift_check_list():
    """누락점검 — 이카운트 증정 건 기준으로 대장(사용내역) 등록 여부 표시.
    매장(실적용거래처명)×브랜드 단위로 수량 합계를 대조한 결과(_gift_auto_match)를 그대로 보여준다.
    색상 등으로 여러 줄에 나뉜 품목도 같은 매장·브랜드면 자동으로 합쳐져서 비교되므로
    실제로 대사가 안 맞는 건만 정확히 걸러진다."""
    from datetime import date as _date_cl, timedelta as _td_cl
    def _days_between(d1, d2):
        try:
            y1,m1,dd1 = map(int, d1.split('-')); y2,m2,dd2 = map(int, d2.split('-'))
            return abs((_date_cl(y1,m1,dd1) - _date_cl(y2,m2,dd2)).days)
        except Exception:
            return 999

    month = request.args.get('month', '').strip()
    conn = get_db()
    q = "SELECT * FROM gift_ecount_record WHERE 1=1"
    params = []
    if month: q += " AND ecount_date LIKE ?"; params.append(f"{month}%")
    q += " ORDER BY ecount_date, real_seller"
    rows = [dict(r) for r in conn.execute(q, params).fetchall()]

    # 확인/수량상이 건: 같이 묶인 사용내역 대표 항목 요약(화면에 "→ 사용내역 ..." 표시용)
    matched_ids = [r['matched_usage_id'] for r in rows if r.get('matched_usage_id')]
    usage_map = {}
    if matched_ids:
        placeholders = ','.join('?' * len(matched_ids))
        for u in conn.execute(f"SELECT id, usage_date, item_name, manager, quantity FROM gift_usage_record WHERE id IN ({placeholders})", matched_ids).fetchall():
            usage_map[u[0]] = {'usage_date': u[1], 'item_name': u[2], 'manager': u[3], 'quantity': u[4]}

    # 누락 건: 같은 매장(store_key)에 등록된 사용내역이 있는지(브랜드가 다르게 적혔을 가능성 등) 참고 정보 제공
    usage_by_store = {}
    usage_by_canon_brand = {}  # (canon_store_key, brand) -> [{'date':ship_or_usage,'qty':,'item_name':}]
    for u in conn.execute("SELECT store_key, usage_date, ship_date, item_name, brand, quantity FROM gift_usage_record").fetchall():
        skey, udate, uship, uitem, ubrand, uqty = u
        usage_by_store.setdefault(skey, []).append({'usage_date': udate, 'item_name': uitem, 'brand': ubrand})
        d = uship or udate
        if d:
            usage_by_canon_brand.setdefault((_gift_canon_match_key(skey), ubrand), []).append(
                {'date': d, 'qty': uqty, 'item_name': uitem})

    ecount_by_canon_brand = {}  # (canon_store_key, brand) -> [{'date':,'qty':,'voucher':,'raw':}]
    for r in rows:
        d = r.get('ecount_date')
        if d:
            ecount_by_canon_brand.setdefault((_gift_canon_match_key(r.get('store_key')), r.get('brand')), []).append(
                {'date': d, 'qty': r.get('quantity'), 'raw': r.get('ecount_date_raw')})
    conn.close()

    NEAR_DAYS = 5
    for r in rows:
        status = r.get('match_status') or '누락'
        r['status'] = status
        r['note'] = r.get('match_note') or ''
        r['source'] = 'ecount'
        if status in ('일치', '수량상이') and r.get('matched_usage_id') in usage_map:
            r['matched_usage'] = usage_map[r['matched_usage_id']]
        if status == '누락':
            candidates = usage_by_store.get(r.get('store_key'), [])
            near = [c for c in candidates if c['brand'] != r.get('brand')]
            r['diagnosis'] = ('같은 매장에 다른 브랜드로 등록된 사용내역 있음 (브랜드 확인 필요)' if near
                               else '해당 매장·브랜드 사용내역 자체가 없음 (사용내역 미등록 의심)')
            r['nearby_usage'] = near[:3]
        if status in ('누락', '수량상이'):
            # 근처 날짜(±5일) 후보 — 발송이 며칠 늦어져서 발송일자가 실제와 다르게 입력된 경우를 잡아줌.
            # 여러 건이 흩어져 있을 수 있으므로 최대 3건까지 보여주고, 합계가 부족분과 맞는지도 참고로 표시한다.
            near_date_candidates = usage_by_canon_brand.get((_gift_canon_match_key(r.get('store_key')), r.get('brand')), [])
            close = sorted(
                [c for c in near_date_candidates if r.get('ecount_date') and _days_between(c['date'], r['ecount_date']) <= NEAR_DAYS
                 and c['date'] != r.get('ecount_date')],
                key=lambda c: _days_between(c['date'], r['ecount_date']))
            if close:
                shown = close[:3]
                cand_txt = ', '.join(f"{c['date']}({c['qty']}개)" for c in shown)
                cand_sum = sum(c['qty'] for c in shown)
                r['note'] = (r['note'] + ' ' if r['note'] else '') + f"※ 발송일자 확인 필요 — 근처 날짜 사용내역: {cand_txt} (합 {cand_sum}개). 발송일자가 실제 이카운트 날짜와 다르게 입력됐을 수 있어요."
            if status == '누락' and not r['note']: r['note'] = r['diagnosis']

    # 수정: 사용내역(건별)에는 적어뒀지만 이카운트 쪽에는 대응하는 건이 없는 경우도 누락점검에 표시
    conn2 = get_db()
    uq = "SELECT id, usage_date, ship_date, store_name, real_seller, brand, item_name, quantity, store_key FROM gift_usage_record WHERE match_status='누락'"
    uparams = []
    if month:
        uq += " AND (ship_date LIKE ? OR (ship_date='' AND usage_date LIKE ?))"
        uparams += [f"{month}%", f"{month}%"]
    for u in conn2.execute(uq, uparams).fetchall():
        uid, udate, uship, ustore, ureal, ubrand, uitem, uqty, ukey = u
        if not uship:
            note = '발송일자가 입력되지 않아 자동대사를 할 수 없음 — 발송일자를 입력해주세요'
            diag = '이 건은 발송일자가 비어있어 이카운트와 날짜를 맞춰볼 수 없습니다. 사용내역에서 발송일자를 입력해주세요.'
        else:
            note = '이카운트에 대응하는 건이 없음 (사용내역에만 등록됨)'
            diag = '이카운트 업로드에 이 건이 없습니다 — 발송이 아직 안 됐거나 이카운트 업로드 파일에 누락된 건일 수 있어요.'
            # 근처 날짜(±5일) 이카운트 후보 검색 — "8/24 요청한 게 사실 8/27 건이었다" 케이스 도와줌
            candidates = ecount_by_canon_brand.get((_gift_canon_match_key(ukey), ubrand), [])
            close = sorted(
                [c for c in candidates if _days_between(c['date'], uship) <= 5],
                key=lambda c: _days_between(c['date'], uship))
            if close:
                shown = close[:3]
                uniq_dates = []
                for c in shown:
                    if c['date'] not in [d for d,_ in uniq_dates]:
                        uniq_dates.append((c['date'], c['raw']))
                cand_txt = ', '.join(f"{d}({raw})" for d, raw in uniq_dates)
                note += f" ※ 근처 날짜에 이카운트 건 있음: {cand_txt} — 발송일자를 확인해보세요."
        rows.append({
            'id': f"u{uid}", 'real_seller': ureal or ustore, 'ecount_date_raw': f"(사용내역) {uship or udate or '발송일자 미입력'}",
            'ecount_date': uship or udate, 'brand': ubrand, 'item_name': uitem, 'quantity': uqty,
            'store_key': ukey, 'matched_usage_id': None, 'status': '누락',
            'note': note, 'diagnosis': diag,
            'nearby_usage': [], 'source': 'usage_only',
        })
    conn2.close()

    rows.sort(key=lambda r: (r.get('ecount_date') or '', r.get('real_seller') or ''))
    return jsonify(rows)


@app.route("/api/gift/check/summary")
@login_required
def api_gift_check_summary():
    """브랜드별 수량 대사 — 이카운트 수량(이카운트 업로드분) vs 대장 수량(사용내역 건별 등록분)"""
    month = request.args.get('month', '').strip()
    conn = get_db()
    eq = "SELECT brand, SUM(quantity) FROM gift_ecount_record WHERE 1=1"
    uq = "SELECT brand, SUM(quantity) FROM gift_usage_record WHERE 1=1"
    e_params = []
    if month:
        eq += " AND ecount_date LIKE ?"; e_params.append(f"{month}%")
    eq += " GROUP BY brand"
    u_params = []
    if month:
        uq += " AND usage_month=?"; u_params.append(month)
    uq += " GROUP BY brand"
    e_totals = {r[0] or '(미분류)': r[1] or 0 for r in conn.execute(eq, e_params).fetchall()}
    u_totals = {r[0] or '(미분류)': r[1] or 0 for r in conn.execute(uq, u_params).fetchall()}
    conn.close()

    all_brands = sorted(set(e_totals.keys()) | set(u_totals.keys()))
    result = []
    grand_e = grand_u = 0
    for b in all_brands:
        ev = e_totals.get(b, 0); uv = u_totals.get(b, 0)
        grand_e += ev; grand_u += uv
        diff = uv - ev
        result.append({'brand': b, 'ecount_qty': ev, 'ledger_qty': uv, 'diff': diff,
                        'verdict': '일치' if diff == 0 else '불일치'})
    result.append({'brand': '총 합계', 'ecount_qty': grand_e, 'ledger_qty': grand_u,
                    'diff': grand_u - grand_e, 'verdict': '일치' if grand_u==grand_e else '불일치'})
    return jsonify(result)


def _gift_build_monthly_pivot(conn):
    """브랜드별 월별 집계 — 원본 관리대장 '월별집계' 시트와 동일한 매트릭스 구조.
    행=브랜드, 열=승인수량(품의) + 월별 사용량(월마다 1열) + 사용누계 + 잔여수량 + 소비자가금액누계 + 원가금액누계"""
    quotas = {r[0]: r[1] for r in conn.execute("SELECT brand, approved_qty FROM gift_brand_quota").fetchall()}
    rows = conn.execute("""SELECT usage_month, brand, SUM(quantity) qty, SUM(consumer_amount) camt, SUM(cost_amount) coamt
        FROM gift_usage_record GROUP BY usage_month, brand ORDER BY usage_month ASC""").fetchall()

    months = sorted(set(r[0] for r in rows if r[0]))
    by_brand_month = {}  # (brand, month) -> {'qty':..,'camt':..,'coamt':..}
    for mo, brand, qty, camt, coamt in rows:
        b = brand or '(미분류)'
        by_brand_month[(b, mo)] = {'qty': qty or 0, 'camt': camt or 0, 'coamt': coamt or 0}

    all_brands = sorted(set(b for b, mo in by_brand_month.keys()) | set(quotas.keys()))
    brand_rows = []
    grand = {'approved_qty': 0, 'monthly': [0]*len(months), 'cum_qty': 0, 'cum_consumer': 0, 'cum_cost': 0}
    for b in all_brands:
        approved = quotas.get(b, 0)
        monthly = []
        cum_qty = cum_camt = cum_coamt = 0
        for i, mo in enumerate(months):
            cell = by_brand_month.get((b, mo), {'qty': 0, 'camt': 0, 'coamt': 0})
            monthly.append(cell['qty'])
            cum_qty += cell['qty']; cum_camt += cell['camt']; cum_coamt += cell['coamt']
            grand['monthly'][i] += cell['qty']
        brand_rows.append({
            'brand': b, 'approved_qty': approved, 'monthly': monthly,
            'cum_qty': cum_qty, 'remaining_qty': approved - cum_qty,
            'cum_consumer_amount': cum_camt, 'cum_cost_amount': cum_coamt,
        })
        grand['approved_qty'] += approved
        grand['cum_qty'] += cum_qty; grand['cum_consumer'] += cum_camt; grand['cum_cost'] += cum_coamt
    grand['remaining_qty'] = grand['approved_qty'] - grand['cum_qty']
    return {'months': months, 'brands': brand_rows, 'total': grand}


@app.route("/api/gift/monthly-summary")
@login_required
def api_gift_monthly_summary():
    """월별집계 — 브랜드×월 매트릭스(승인수량/월별사용/사용누계/잔여수량/소비자가금액누계/원가금액누계)"""
    conn = get_db()
    result = _gift_build_monthly_pivot(conn)
    conn.close()
    return jsonify(result)


@app.route("/api/gift/quota/list")
@login_required
def api_gift_quota_list():
    """브랜드별 승인수량(품의) 목록"""
    conn = get_db()
    rows = [dict(r) for r in conn.execute(
        "SELECT brand, approved_qty, updated_at FROM gift_brand_quota ORDER BY brand").fetchall()]
    conn.close()
    return jsonify(rows)


@app.route("/api/gift/quota/set", methods=["POST"])
@login_required
def api_gift_quota_set():
    """브랜드별 승인수량(품의) 등록/수정"""
    d = request.json or {}
    brand = (d.get('brand') or '').strip()
    if not brand:
        return jsonify({'ok': False, 'msg': '브랜드를 입력해주세요'}), 400
    try:
        approved_qty = int(d.get('approved_qty', 0) or 0)
    except Exception:
        approved_qty = 0
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn = get_db()
    conn.execute("""INSERT INTO gift_brand_quota (brand, approved_qty, updated_at) VALUES(?,?,?)
        ON CONFLICT(brand) DO UPDATE SET approved_qty=excluded.approved_qty, updated_at=excluded.updated_at""",
        (brand, approved_qty, now))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/export/xlsx/gift")
@login_required
def api_export_gift_xlsx():
    """사은품 증정 관리대장 엑셀 다운로드 — 누적 또는 월별"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    month = request.args.get('month', '').strip()  # 비어있으면 누적 전체

    FNAME = '맑은 고딕'
    def mf(h): return PatternFill("solid", fgColor=h)
    thin = Side(style='thin', color='D9D9D9')
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_a = Alignment(horizontal='left', vertical='center', wrap_text=True)
    right_a = Alignment(horizontal='right', vertical='center')

    conn = get_db()
    wb = openpyxl.Workbook(); wb.remove(wb.active)

    # ── 시트1: 사용내역(건별) ──
    ws1 = wb.create_sheet("사용내역(건별)")
    ws1.column_dimensions['A'].width = 2
    title1 = f"※ 사은품 사용내역 관리대장 (건별)" + (f" — {month}" if month else " — 누적 전체")
    ws1.merge_cells('B2:N2')
    c = ws1.cell(row=2, column=2, value=title1); c.font=Font(bold=True,size=13,name=FNAME); c.alignment=left_a
    hdrs1 = ['No.','사용일자','매장명','브랜드','사은품 품목','수량(EA)','소비자가(단가)','소비자가 금액',
             '원가 금액(50%)','사용 사유/행사내용','실적용거래처명','영업담당','비고']
    for ci, h in enumerate(hdrs1, 2):
        c = ws1.cell(row=4, column=ci, value=h)
        c.font=Font(bold=True,size=9,name=FNAME); c.fill=mf("F2F2F2"); c.border=bdr; c.alignment=ctr
    ws1.row_dimensions[4].height=22

    q1 = "SELECT * FROM gift_usage_record WHERE 1=1"
    p1 = []
    if month: q1 += " AND usage_month=?"; p1.append(month)
    q1 += " ORDER BY usage_date, id"
    rows1 = conn.execute(q1, p1).fetchall()
    ri = 5
    for i, r in enumerate(rows1, 1):
        vals = [i, r['usage_date'], r['store_name'], r['brand'], r['item_name'], r['quantity'],
                r['unit_price'], r['consumer_amount'], r['cost_amount'], r['reason'],
                r['real_seller'], r['manager'], r['note']]
        for ci, v in enumerate(vals, 2):
            c = ws1.cell(row=ri, column=ci, value=v); c.font=Font(size=9,name=FNAME); c.border=bdr
            c.alignment = right_a if ci in (7,8,9) else (ctr if ci in (2,3,6) else left_a)
            if ci in (8,9): c.number_format = '#,##0'
        ri += 1
    for ci, w in zip(range(2,15), [6,12,18,10,22,9,12,13,13,26,18,10,14]):
        ws1.column_dimensions[get_column_letter(ci)].width = w

    # ── 시트2: 누락점검 ── (화면의 누락점검 탭과 동일한 로직 — 이카운트 쪽 + 사용내역에만 있는 건까지 모두 포함)
    ws2 = wb.create_sheet("누락점검")
    ws2.column_dimensions['A'].width = 2
    ws2.merge_cells('B2:G2')
    c = ws2.cell(row=2, column=2, value="※ 누락 점검 (이카운트 ↔ 관리대장 대사)")
    c.font=Font(bold=True,size=13,name=FNAME); c.alignment=left_a

    hdrs2 = ['매장명','일자','브랜드','품목','수량(EA)','대장 등록여부']
    for ci, h in enumerate(hdrs2, 2):
        c = ws2.cell(row=4, column=ci, value=h)
        c.font=Font(bold=True,size=9,name=FNAME); c.fill=mf("F2F2F2"); c.border=bdr; c.alignment=ctr
    q2 = "SELECT * FROM gift_ecount_record WHERE 1=1"
    p2 = []
    if month: q2 += " AND ecount_date LIKE ?"; p2.append(f"{month}%")
    q2 += " ORDER BY ecount_date, real_seller"
    rows2 = conn.execute(q2, p2).fetchall()
    ri2 = 5
    STATUS_COLOR_XL = {'일치': '16A34A', '수량상이': 'D97706', '누락': 'DC2626'}
    for r in rows2:
        status = r['match_status'] or '누락'
        vals = [r['real_seller'], r['ecount_date_raw'], r['brand'], r['item_name'], r['quantity'], status]
        for ci, v in enumerate(vals, 2):
            c = ws2.cell(row=ri2, column=ci, value=v); c.font=Font(size=9,name=FNAME); c.border=bdr
            c.alignment = right_a if ci==6 else (left_a if ci in (2,5) else ctr)
            if ci==7:
                c.font = Font(bold=True, size=9, name=FNAME, color=STATUS_COLOR_XL.get(status,'DC2626'))
        ri2 += 1

    # 사용내역(건별)에는 적어뒀지만 이카운트 쪽에는 대응 건이 없는 경우도 함께 표시 (화면과 동일)
    uq_only = "SELECT usage_date, ship_date, store_name, real_seller, brand, item_name, quantity FROM gift_usage_record WHERE match_status='누락'"
    up_only = []
    if month:
        uq_only += " AND (ship_date LIKE ? OR (ship_date='' AND usage_date LIKE ?))"
        up_only += [f"{month}%", f"{month}%"]
    for r in conn.execute(uq_only, up_only).fetchall():
        udate, uship, ustore, ureal, ubrand, uitem, uqty = r
        vals = [ureal or ustore, f"(사용내역) {uship or udate or '발송일자 미입력'}", ubrand, uitem, uqty, '누락']
        for ci, v in enumerate(vals, 2):
            c = ws2.cell(row=ri2, column=ci, value=v); c.font=Font(size=9,name=FNAME,italic=True); c.border=bdr
            c.alignment = right_a if ci==6 else (left_a if ci in (2,5) else ctr)
            if ci==7:
                c.font = Font(bold=True, italic=True, size=9, name=FNAME, color='DC2626')
        ri2 += 1

    # 브랜드별 수량 대사 (우측)
    ws2.cell(row=4, column=9, value='브랜드').font=Font(bold=True,size=9,name=FNAME); ws2.cell(row=4,column=9).fill=mf("F2F2F2"); ws2.cell(row=4,column=9).border=bdr; ws2.cell(row=4,column=9).alignment=ctr
    for ci, h in zip(range(10,14), ['이카운트 수량','대장 수량','차이','판정']):
        c = ws2.cell(row=4, column=ci, value=h); c.font=Font(bold=True,size=9,name=FNAME); c.fill=mf("F2F2F2"); c.border=bdr; c.alignment=ctr

    eq = "SELECT brand, SUM(quantity) FROM gift_ecount_record WHERE 1=1"
    uq = "SELECT brand, SUM(quantity) FROM gift_usage_record WHERE 1=1"
    ep, up = [], []
    if month: eq += " AND ecount_date LIKE ?"; ep=[f"{month}%"]; uq += " AND usage_month=?"; up=[month]
    eq += " GROUP BY brand"; uq += " GROUP BY brand"
    e_totals = {r[0] or '(미분류)': r[1] or 0 for r in conn.execute(eq, ep).fetchall()}
    u_totals = {r[0] or '(미분류)': r[1] or 0 for r in conn.execute(uq, up).fetchall()}
    all_brands = sorted(set(e_totals) | set(u_totals))
    ri3 = 5
    grand_e = grand_u = 0
    for b in all_brands:
        ev, uv = e_totals.get(b,0), u_totals.get(b,0)
        grand_e += ev; grand_u += uv
        diff = uv - ev
        verdict = '일치' if diff==0 else '불일치'
        vals = [b, ev, uv, diff, verdict]
        for ci, v in enumerate(vals, 9):
            c = ws2.cell(row=ri3, column=ci, value=v); c.font=Font(size=9,name=FNAME); c.border=bdr
            c.alignment = right_a if ci in (10,11,12) else ctr
            if ci in (10,11,12): c.number_format = '#,##0'
            if ci==13: c.font=Font(bold=True,size=9,name=FNAME,color='16A34A' if verdict=='일치' else 'DC2626')
        ri3 += 1
    vals = ['총 합계', grand_e, grand_u, grand_u-grand_e, '일치' if grand_e==grand_u else '불일치']
    for ci, v in enumerate(vals, 9):
        c = ws2.cell(row=ri3, column=ci, value=v); c.font=Font(bold=True,size=9,name=FNAME); c.fill=mf("F9FAFB"); c.border=bdr; c.alignment=ctr
        if ci in (10,11,12): c.number_format = '#,##0'; c.alignment = right_a

    for ci, w in zip(range(2,14), [22,16,10,20,10,12,4,12,14,12,10,10]):
        ws2.column_dimensions[get_column_letter(ci)].width = w

    # ── 시트3: 월별집계 (원본 관리대장과 동일한 매트릭스: 브랜드 행 × 월 열) ──
    ws3 = wb.create_sheet("월별집계")
    ws3.column_dimensions['A'].width = 2
    pivot = _gift_build_monthly_pivot(conn)
    months = pivot['months']
    last_col = 3 + len(months) + 4  # B=브랜드,C=승인수량, 월들, 사용누계/잔여수량/소비자가금액누계/원가금액누계
    ws3.merge_cells(start_row=2, start_column=2, end_row=2, end_column=last_col)
    c = ws3.cell(row=2, column=2, value="※ 브랜드별 · 월별 사은품 사용 집계")
    c.font=Font(bold=True,size=13,name=FNAME); c.alignment=left_a

    hdrs3 = ['브랜드', '승인수량(품의)'] + [f"{mo} 사용" for mo in months] + ['사용 누계', '잔여수량', '소비자가금액 누계', '원가금액 누계']
    for ci, h in enumerate(hdrs3, 2):
        c = ws3.cell(row=4, column=ci, value=h)
        c.font=Font(bold=True,size=9,name=FNAME); c.fill=mf("F2F2F2"); c.border=bdr; c.alignment=ctr
    ws3.row_dimensions[4].height = 22

    ri3 = 5
    remaining_col = 4 + len(months) + 1
    for b in pivot['brands']:
        vals = [b['brand'], b['approved_qty']] + b['monthly'] + [b['cum_qty'], b['remaining_qty'], b['cum_consumer_amount'], b['cum_cost_amount']]
        remaining_color = 'DC2626' if b['remaining_qty'] < 0 else '111827'
        for ci, v in enumerate(vals, 2):
            c = ws3.cell(row=ri3, column=ci, value=v); c.font=Font(size=9,name=FNAME); c.border=bdr
            c.alignment = left_a if ci==2 else right_a
            if ci >= 3: c.number_format = '#,##0'
            if ci == remaining_col:
                c.font = Font(size=9, name=FNAME, color=remaining_color, bold=(b['remaining_qty']<0))
        ri3 += 1

    # 총 합계 행
    t = pivot['total']
    vals = ['총 합계', t['approved_qty']] + t['monthly'] + [t['cum_qty'], t['remaining_qty'], t['cum_consumer'], t['cum_cost']]
    for ci, v in enumerate(vals, 2):
        c = ws3.cell(row=ri3, column=ci, value=v); c.font=Font(bold=True,size=9,name=FNAME); c.fill=mf("F9FAFB"); c.border=bdr
        c.alignment = left_a if ci==2 else right_a
        if ci >= 3: c.number_format = '#,##0'
    ri3 += 2

    ws3.cell(row=ri3, column=2, value="※ 잔여수량 = 승인수량 − 사용 누계  /  원가금액 = 소비자가 금액 × 50%").font = Font(size=8.5,name=FNAME,color='9CA3AF')
    ri3 += 1
    ws3.cell(row=ri3, column=2, value="※ 소비자가 7만원 초과 사은품 및 승인수량 초과 사용 시 별도 품의 필요").font = Font(size=8.5,name=FNAME,color='9CA3AF')

    ws3.column_dimensions['B'].width = 14
    ws3.column_dimensions['C'].width = 14
    for i in range(len(months)):
        ws3.column_dimensions[get_column_letter(4+i)].width = 11
    tail_start = 4 + len(months)
    for ci, w in zip(range(tail_start, tail_start+4), [11,11,16,16]):
        ws3.column_dimensions[get_column_letter(ci)].width = w
    ws3.freeze_panes = 'C5'

    conn.close()
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = f"사은품_증정관리대장_{month or '누적'}.xlsx"
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=fname)


@app.route("/api/export/xlsx/work")
@login_required
def api_export_work_xlsx():
    """업무 탭 엑셀 — 월간 목표vs실적 / 연간 목표 실적 / 월별 목표 실적 / 매장별 목표 실적.
    달성률 칸은 전부 수식(=실적/목표)으로 넣어서, 목표나 실적 숫자를 엑셀에서 직접 고치면
    달성률이 자동으로 다시 계산된다."""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    year = int(request.args.get('year', datetime.now().year))
    month = int(request.args.get('month', datetime.now().month))
    manager = request.args.get('manager', '').strip()

    FNAME = '맑은 고딕'
    def mf(h): return PatternFill("solid", fgColor=h)
    thin = Side(style='thin', color='D1D5DB')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    rgt  = Alignment(horizontal='right', vertical='center')
    HDR = mf('F3F4F6'); BRAND_FILL = mf('F3F4F6'); TOTAL_FILL = mf('F9FAFB')

    wb = openpyxl.Workbook()
    mgr_label = manager or '전체'
    title_suffix = f"{year}년 {month}월 · {mgr_label}"

    def _title(ws, text, last_col):
        ws.column_dimensions['A'].width = 2
        ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=last_col)
        c = ws.cell(row=1, column=2, value=text)
        c.font = Font(bold=True, size=13, name=FNAME, color='1F2937'); c.alignment = ctr
        ws.row_dimensions[1].height = 26

    def _hdr(ws, row, col, text):
        c = ws.cell(row=row, column=col, value=text)
        c.font = Font(bold=True, size=9, name=FNAME, color='374151'); c.fill = HDR; c.border = bdr; c.alignment = ctr
        return c

    def _rate_font(rate, bold=True):
        color = '16A34A' if rate >= 100 else 'DC2626' if rate < 70 else 'D97706'
        return Font(size=9, name=FNAME, bold=bold, color=color)

    def _num(ws, row, col, val, bold=False, fill=None):
        c = ws.cell(row=row, column=col, value=val)
        c.number_format = '#,##0'; c.font = Font(size=9, name=FNAME, bold=bold, color='111827'); c.border = bdr; c.alignment = rgt
        if fill: c.fill = fill
        return c

    def _pct_formula(ws, row, col, target_col, actual_col, rate_for_color, bold=False, fill=None):
        """달성률 셀에 '=실적/목표' 수식을 넣는다 — 목표·실적 셀을 고치면 자동으로 다시 계산된다."""
        t_ref = f"{get_column_letter(target_col)}{row}"; a_ref = f"{get_column_letter(actual_col)}{row}"
        c = ws.cell(row=row, column=col, value=f"=IFERROR({a_ref}/{t_ref},0)")
        c.number_format = '0.0%'; c.border = bdr; c.alignment = ctr
        c.font = _rate_font(rate_for_color or 0, bold) if rate_for_color is not None else Font(size=9, name=FNAME, color='111827')
        if fill: c.fill = fill
        return c

    def _sum_formula(ws, row, col, row_refs, bold=False, fill=None):
        """합계 셀에 개별 행들을 더하는 수식을 넣는다(=SUM(D4,D9,...)) — 개별 목표·실적을 고치면 합계도 같이 바뀐다."""
        letter = get_column_letter(col)
        refs = ','.join(f"{letter}{r}" for r in row_refs)
        c = ws.cell(row=row, column=col, value=(f"=SUM({refs})" if row_refs else 0))
        c.number_format = '#,##0'; c.font = Font(size=9, name=FNAME, bold=bold, color='111827'); c.border = bdr; c.alignment = rgt
        if fill: c.fill = fill
        return c

    # ── 시트1: 월간 목표 vs 실적 (KPI) ──
    ws1 = wb.active; ws1.title = '월간목표vs실적'
    _title(ws1, f'월간 목표 vs 실적  ({title_suffix})', 6)
    for ci, h in enumerate(['항목', '목표', '실적', '달성률', '전월대비'], 2):
        _hdr(ws1, 3, ci, h)
    ws1.row_dimensions[3].height = 20
    kpi_data = _work_kpi_data(year, month, manager)
    ri = 4
    for it in kpi_data['items']:
        c = ws1.cell(row=ri, column=2, value=it['label']); c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr; c.alignment = left
        c = ws1.cell(row=ri, column=3, value=it['target']); c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr; c.alignment = ctr; c.number_format = f'#,##0"{it["unit"]}"'
        c = ws1.cell(row=ri, column=4, value=it['actual']); c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr; c.alignment = ctr; c.number_format = f'#,##0"{it["unit"]}"'
        _pct_formula(ws1, ri, 5, 3, 4, it['rate'])
        c = ws1.cell(row=ri, column=6, value=(f"{'+' if it['delta']>=0 else ''}{it['delta']}" if it['delta'] else '-'))
        c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr; c.alignment = ctr
        ri += 1
    for ci, w in zip(range(2, 7), [20, 14, 14, 12, 12]):
        ws1.column_dimensions[get_column_letter(ci)].width = w

    # ── 시트2: 연간 목표 실적 (브랜드 아래 제품별) — 달성률·누적달성률 수식 ──
    ws2 = wb.create_sheet('연간 목표 실적')
    _title(ws2, f'연간 목표 실적  ({year}년 · {mgr_label})  · 목표 = 전년 동월 실적 × 1.05 · 누적실적 = 1~{month}월', 8)
    heads = ['구분 (브랜드 / 제품)', f'{year-1}년 연간 실적', f'{year}년 연간 목표', f'{year}년 누적 실적(1~{month}월)',
             '연간 달성률', f'누적 목표(1~{month}월)', '누적 달성률']
    for ci, h in enumerate(heads, 2):
        _hdr(ws2, 3, ci, h)
    ws2.row_dimensions[3].height = 32
    data = _work_target_data(year, manager)
    ri = 4
    brand_rows2 = []
    def _annual_vals(arrs):
        prev_total = sum(arrs['prev'][1:13]); target = sum(arrs['target'][1:13])
        actual = sum(arrs['cur'][1:month + 1]); cum_t = sum(arrs['target'][1:month + 1])
        return prev_total, target, actual, cum_t
    for b in data:
        pt, tg, ac, ct = _annual_vals(b)
        c = ws2.cell(row=ri, column=2, value=b['brand']); c.font = Font(size=10, name=FNAME, bold=True, color='111827'); c.fill = BRAND_FILL; c.border = bdr; c.alignment = left
        _num(ws2, ri, 3, pt, True, BRAND_FILL); _num(ws2, ri, 4, tg, True, BRAND_FILL); _num(ws2, ri, 5, ac, True, BRAND_FILL)
        _pct_formula(ws2, ri, 6, 4, 5, _rate(ac, tg), True, BRAND_FILL)
        _num(ws2, ri, 7, ct, True, BRAND_FILL); _pct_formula(ws2, ri, 8, 7, 5, _rate(ac, ct), True, BRAND_FILL)
        brand_rows2.append(ri); ri += 1
        for p in b['products']:
            pt, tg, ac, ct = _annual_vals(p)
            c = ws2.cell(row=ri, column=2, value=f"   └ {p['name']}"); c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr; c.alignment = left
            _num(ws2, ri, 3, pt); _num(ws2, ri, 4, tg); _num(ws2, ri, 5, ac)
            _pct_formula(ws2, ri, 6, 4, 5, _rate(ac, tg)); _num(ws2, ri, 7, ct); _pct_formula(ws2, ri, 8, 7, 5, _rate(ac, ct))
            ri += 1
    c = ws2.cell(row=ri, column=2, value='합계'); c.font = Font(size=10, name=FNAME, bold=True, color='111827'); c.fill = TOTAL_FILL; c.border = bdr
    _sum_formula(ws2, ri, 3, brand_rows2, True, TOTAL_FILL); _sum_formula(ws2, ri, 4, brand_rows2, True, TOTAL_FILL)
    _sum_formula(ws2, ri, 5, brand_rows2, True, TOTAL_FILL)
    grand_ac = sum(_annual_vals(b)[2] for b in data); grand_tg = sum(_annual_vals(b)[1] for b in data); grand_ct = sum(_annual_vals(b)[3] for b in data)
    _pct_formula(ws2, ri, 6, 4, 5, _rate(grand_ac, grand_tg), True, TOTAL_FILL)
    _sum_formula(ws2, ri, 7, brand_rows2, True, TOTAL_FILL); _pct_formula(ws2, ri, 8, 7, 5, _rate(grand_ac, grand_ct), True, TOTAL_FILL)
    ws2.column_dimensions['B'].width = 34
    for ci in range(3, 9): ws2.column_dimensions[get_column_letter(ci)].width = 17
    ws2.freeze_panes = 'C4'

    # ── 시트3: 월별 목표 실적 (브랜드 아래 제품별, 1~12월) — 달성률 전부 수식 ──
    ws3 = wb.create_sheet('월별 목표 실적')
    grid = _work_monthly_grid(year, manager)
    last_col = 2 + 12 * 3 + 3
    _title(ws3, f"월별 목표 실적  ({year}년 · {mgr_label})  · {grid['basis']}", last_col)
    ws3.merge_cells(start_row=3, start_column=2, end_row=4, end_column=2)
    _hdr(ws3, 3, 2, '구분 (브랜드 / 제품)'); ws3.cell(row=4, column=2).border = bdr; ws3.cell(row=4, column=2).fill = HDR
    for m in range(1, 13):
        c0 = 3 + (m - 1) * 3
        ws3.merge_cells(start_row=3, start_column=c0, end_row=3, end_column=c0 + 2)
        _hdr(ws3, 3, c0, f'{m}월')
        for k in (1, 2): ws3.cell(row=3, column=c0 + k).border = bdr; ws3.cell(row=3, column=c0 + k).fill = HDR
        for k, h in enumerate(['목표', '실적', '달성률']):
            _hdr(ws3, 4, c0 + k, h)
    tc = 3 + 12 * 3
    ws3.merge_cells(start_row=3, start_column=tc, end_row=3, end_column=tc + 2)
    _hdr(ws3, 3, tc, '연간 합계')
    for k in (1, 2): ws3.cell(row=3, column=tc + k).border = bdr; ws3.cell(row=3, column=tc + k).fill = HDR
    for k, h in enumerate(['연간 목표', '누적 실적', '달성률']):
        _hdr(ws3, 4, tc + k, h)
    ws3.row_dimensions[3].height = 20; ws3.row_dimensions[4].height = 20

    now = datetime.now()
    def _fut(m): return (year > now.year) or (year == now.year and m > now.month)

    def _write_row3(ri, row, is_brand):
        fill = BRAND_FILL if is_brand else None
        c = ws3.cell(row=ri, column=2, value=row['name'] if is_brand else f"   └ {row['name']}")
        c.font = Font(size=10 if is_brand else 9, name=FNAME, bold=is_brand, color='111827'); c.border = bdr; c.alignment = left
        if fill: c.fill = fill
        for md in row['months']:
            c0 = 3 + (md['month'] - 1) * 3
            _num(ws3, ri, c0, md['target'], is_brand, fill)
            _num(ws3, ri, c0 + 1, md['actual'], is_brand, fill)
            if md['actual'] is None:
                c = ws3.cell(row=ri, column=c0 + 2, value=None); c.border = bdr; c.fill = fill or PatternFill(fill_type=None)
            else:
                _pct_formula(ws3, ri, c0 + 2, c0, c0 + 1, md['rate'], is_brand, fill)
        _num(ws3, ri, tc, row['annual_target'], is_brand, fill); _num(ws3, ri, tc + 1, row['ytd_actual'], is_brand, fill)
        _pct_formula(ws3, ri, tc + 2, tc, tc + 1, row['annual_rate'], is_brand, fill)

    ri = 5
    brand_rows3 = []
    for br in grid['brands']:
        _write_row3(ri, br, True); brand_rows3.append(ri); ri += 1
        for pr in br['products']:
            _write_row3(ri, pr, False); ri += 1
    c = ws3.cell(row=ri, column=2, value='합계'); c.font = Font(size=10, name=FNAME, bold=True, color='111827'); c.fill = TOTAL_FILL; c.border = bdr
    for m in range(1, 13):
        c0 = 3 + (m - 1) * 3
        _sum_formula(ws3, ri, c0, brand_rows3, True, TOTAL_FILL)
        if _fut(m):
            c = ws3.cell(row=ri, column=c0 + 1, value=None); c.border = bdr; c.fill = TOTAL_FILL
            c = ws3.cell(row=ri, column=c0 + 2, value=None); c.border = bdr; c.fill = TOTAL_FILL
        else:
            _sum_formula(ws3, ri, c0 + 1, brand_rows3, True, TOTAL_FILL)
            tot_t_m = sum(md['target'] for br in grid['brands'] for md in br['months'] if md['month'] == m)
            tot_a_m = sum((md['actual'] or 0) for br in grid['brands'] for md in br['months'] if md['month'] == m)
            _pct_formula(ws3, ri, c0 + 2, c0, c0 + 1, _rate(tot_a_m, tot_t_m), True, TOTAL_FILL)
    _sum_formula(ws3, ri, tc, brand_rows3, True, TOTAL_FILL); _sum_formula(ws3, ri, tc + 1, brand_rows3, True, TOTAL_FILL)
    ann_t = sum(br['annual_target'] for br in grid['brands']); ann_a = sum(br['ytd_actual'] for br in grid['brands'])
    _pct_formula(ws3, ri, tc + 2, tc, tc + 1, _rate(ann_a, ann_t), True, TOTAL_FILL)
    ws3.column_dimensions['B'].width = 34
    for ci in range(3, last_col + 1): ws3.column_dimensions[get_column_letter(ci)].width = 12
    ws3.freeze_panes = 'C5'

    # ── 시트4: 매장별 목표 실적 (베이비하우스 → 링크맘 → 기타매장 순, 담당자 포함, 1~12월) — 달성률 전부 수식 ──
    ws4 = wb.create_sheet('매장별 목표 실적')
    store_grid = _work_store_grid(year, manager)
    tc4 = tc + 1       # 담당자 컬럼 1개가 끼어들어서 연간 합계 블록 시작 위치가 한 칸 밀림
    last_col4 = last_col + 1
    _title(ws4, f"매장별 목표 실적  ({year}년 · {mgr_label})  · {store_grid['basis']}", last_col4)
    ws4.merge_cells(start_row=3, start_column=2, end_row=4, end_column=2)
    _hdr(ws4, 3, 2, '구분 (그룹 / 매장)'); ws4.cell(row=4, column=2).border = bdr; ws4.cell(row=4, column=2).fill = HDR
    ws4.merge_cells(start_row=3, start_column=3, end_row=4, end_column=3)
    _hdr(ws4, 3, 3, '영업담당자'); ws4.cell(row=4, column=3).border = bdr; ws4.cell(row=4, column=3).fill = HDR
    for m in range(1, 13):
        c0 = 4 + (m - 1) * 3
        ws4.merge_cells(start_row=3, start_column=c0, end_row=3, end_column=c0 + 2)
        _hdr(ws4, 3, c0, f'{m}월')
        for k in (1, 2): ws4.cell(row=3, column=c0 + k).border = bdr; ws4.cell(row=3, column=c0 + k).fill = HDR
        for k, h in enumerate(['목표', '실적', '달성률']):
            _hdr(ws4, 4, c0 + k, h)
    ws4.merge_cells(start_row=3, start_column=tc4, end_row=3, end_column=tc4 + 2)
    _hdr(ws4, 3, tc4, '연간 합계')
    for k in (1, 2): ws4.cell(row=3, column=tc4 + k).border = bdr; ws4.cell(row=3, column=tc4 + k).fill = HDR
    for k, h in enumerate(['연간 목표', '누적 실적', '달성률']):
        _hdr(ws4, 4, tc4 + k, h)
    ws4.row_dimensions[3].height = 20; ws4.row_dimensions[4].height = 20

    def _write_row4(ri, name, mgr_name, months, ann_t, ann_a, is_group):
        fill = BRAND_FILL if is_group else None
        c = ws4.cell(row=ri, column=2, value=name if is_group else f"   └ {name}")
        c.font = Font(size=10 if is_group else 9, name=FNAME, bold=is_group, color='111827'); c.border = bdr; c.alignment = left
        if fill: c.fill = fill
        c = ws4.cell(row=ri, column=3, value=mgr_name or ''); c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr; c.alignment = ctr
        if fill: c.fill = fill
        for md in months:
            c0 = 4 + (md['month'] - 1) * 3
            _num(ws4, ri, c0, md['target'], is_group, fill)
            if md['actual'] is None:
                _num(ws4, ri, c0 + 1, None, is_group, fill)
                c = ws4.cell(row=ri, column=c0 + 2, value=None); c.border = bdr; c.fill = fill or PatternFill(fill_type=None)
            else:
                _num(ws4, ri, c0 + 1, md['actual'], is_group, fill)
                _pct_formula(ws4, ri, c0 + 2, c0, c0 + 1, md['rate'], is_group, fill)
        _num(ws4, ri, tc4, ann_t, is_group, fill); _num(ws4, ri, tc4 + 1, ann_a, is_group, fill)
        _pct_formula(ws4, ri, tc4 + 2, tc4, tc4 + 1, _rate(ann_a, ann_t), is_group, fill)

    ri = 5
    group_rows4 = []
    for grp in store_grid['groups']:
        grp_months = [{'month': m, 'target': sum(s['months'][m-1]['target'] for s in grp['stores']),
                       'actual': None if _fut(m) else sum((s['months'][m-1]['actual'] or 0) for s in grp['stores']),
                       'rate': None} for m in range(1, 13)]
        for md in grp_months:
            if md['actual'] is not None:
                md['rate'] = _rate(md['actual'], md['target'])
        grp_ann_t = sum(s['annual_target'] for s in grp['stores']); grp_ann_a = sum(s['ytd_actual'] for s in grp['stores'])
        _write_row4(ri, grp['label'], '', grp_months, grp_ann_t, grp_ann_a, True)
        group_rows4.append(ri); ri += 1
        for s in grp['stores']:
            _write_row4(ri, s['name'], s.get('manager', ''), s['months'], s['annual_target'], s['ytd_actual'], False)
            ri += 1
    c = ws4.cell(row=ri, column=2, value='총 합계'); c.font = Font(size=10, name=FNAME, bold=True, color='111827'); c.fill = TOTAL_FILL; c.border = bdr
    c = ws4.cell(row=ri, column=3, value=''); c.border = bdr; c.fill = TOTAL_FILL
    for m in range(1, 13):
        c0 = 4 + (m - 1) * 3
        _sum_formula(ws4, ri, c0, group_rows4, True, TOTAL_FILL)
        if _fut(m):
            cc = ws4.cell(row=ri, column=c0 + 1, value=None); cc.border = bdr; cc.fill = TOTAL_FILL
            cc = ws4.cell(row=ri, column=c0 + 2, value=None); cc.border = bdr; cc.fill = TOTAL_FILL
        else:
            _sum_formula(ws4, ri, c0 + 1, group_rows4, True, TOTAL_FILL)
            _pct_formula(ws4, ri, c0 + 2, c0, c0 + 1, 0, True, TOTAL_FILL)
    _sum_formula(ws4, ri, tc4, group_rows4, True, TOTAL_FILL); _sum_formula(ws4, ri, tc4 + 1, group_rows4, True, TOTAL_FILL)
    _pct_formula(ws4, ri, tc4 + 2, tc4, tc4 + 1, 0, True, TOTAL_FILL)
    ws4.column_dimensions['B'].width = 34
    ws4.column_dimensions['C'].width = 12
    for ci in range(4, last_col4 + 1): ws4.column_dimensions[get_column_letter(ci)].width = 12
    ws4.freeze_panes = 'D5'

    # ── 시트5: 기초데이터(요약) — 전년~올해 전체를 연월×매장×브랜드 단위로 뭉쳐서 담는다 (원본 전체는 너무 커서 생략) ──
    ws5 = wb.create_sheet('기초데이터(요약)')
    _title(ws5, f'기초데이터 요약  ({year-1}~{year}년 · {mgr_label})  · 연월×매장×브랜드 단위로 합산한 값이에요', 7)
    c = ws5.cell(row=2, column=2, value='※ 거래 건별 원본 전체는 용량이 너무 커서, 검증에 필요한 수준으로 연월·매장·브랜드별 합계만 담았어요.')
    c.font = Font(size=9, name=FNAME, color='9CA3AF'); ws5.merge_cells('B2:G2')
    for ci, h in enumerate(['연월', '매장명', '브랜드', '거래건수', '판매수량', '매출액(원)'], 2):
        _hdr(ws5, 4, ci, h)
    ws5.row_dimensions[4].height = 20
    raw_rows = _work_raw_summary(year, manager)
    ri = 5
    for r in raw_rows:
        c = ws5.cell(row=ri, column=2, value=r['ym']); c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr; c.alignment = ctr
        c = ws5.cell(row=ri, column=3, value=r['store']); c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr; c.alignment = left
        c = ws5.cell(row=ri, column=4, value=r['brand']); c.font = Font(size=9, name=FNAME, color='111827'); c.border = bdr; c.alignment = ctr
        _num(ws5, ri, 5, r['cnt']); _num(ws5, ri, 6, r['qty']); _num(ws5, ri, 7, r['total'])
        ri += 1
    ws5.column_dimensions['B'].width = 10
    ws5.column_dimensions['C'].width = 26
    for ci, w in zip(range(4, 8), [12, 10, 10, 14]):
        ws5.column_dimensions[get_column_letter(ci)].width = w
    ws5.freeze_panes = 'B5'

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    fname = f'업무_{year}년{month}월_{mgr_label}.xlsx'
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=fname)




@app.route("/api/sns/save-memo", methods=["POST"])
@login_required
def api_sns_save_memo():
    """메모 + 블로그 URL/이름 수동 저장"""
    d    = request.json or {}
    name = d.get('seller_name','').strip()
    if not name: return jsonify({'ok':False}), 400
    now  = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn = get_db()
    conn.execute("""INSERT INTO sns_info(seller_name,blog_url,blog_name,memo,updated_at)
        VALUES(?,?,?,?,?)
        ON CONFLICT(seller_name) DO UPDATE SET
        blog_url=CASE WHEN ?!='' THEN ? ELSE blog_url END,
        blog_name=CASE WHEN ?!='' THEN ? ELSE blog_name END,
        memo=excluded.memo, updated_at=excluded.updated_at""",
        (name, d.get('blog_url',''), d.get('blog_name',''), d.get('memo',''), now,
         d.get('blog_url',''), d.get('blog_url',''),
         d.get('blog_name',''), d.get('blog_name','')))
    conn.commit(); conn.close()
    return jsonify({'ok': True})


# ── 매장 방문 일정 API ───────────────────────────────
@app.route("/api/visit/schedule")
@login_required
def api_visit_schedule():
    year  = request.args.get("year",  str(datetime.now().year))
    month = request.args.get("month", "")
    conn  = get_db()
    cond  = f"visit_date LIKE '{year}-{month.zfill(2)}%'" if month else f"visit_date LIKE '{year}%'"
    rows  = [dict(r) for r in conn.execute(
        f"SELECT * FROM visit_schedule WHERE {cond} ORDER BY visit_date, priority").fetchall()]
    conn.close()
    return jsonify(rows)

@app.route("/api/visit/generate", methods=["POST"])
@login_required
def api_visit_generate():
    """데이터 기반 방문 일정 자동 생성"""
    from datetime import datetime as dt2, timedelta
    import calendar as cal_mod

    d     = request.json or {}
    year  = int(d.get('year',  dt2.now().year))
    month = int(d.get('month', dt2.now().month))

    conn = get_db()

    # 수동 입력 일정 보호 (is_manual=1 유지)
    conn.execute("""DELETE FROM visit_schedule
        WHERE visit_date LIKE ? AND is_manual=0""",
        (f"{year}-{month:02d}%",))

    # 매장별 데이터 분석
    sellers_data = [dict(r) for r in conn.execute(f"""
        SELECT real_seller,
               SUM(total) total,
               COUNT(*) cnt,
               MAX(sale_date) last_sale,
               COUNT(DISTINCT item_group) brand_cnt
        FROM sales_data
        WHERE real_seller!='' AND sale_date LIKE '{year}%'
        GROUP BY real_seller ORDER BY total DESC""").fetchall()]

    # 전체 합계
    total_all = sum(s['total'] or 0 for s in sellers_data) or 1

    # 재고 데이터 (있으면)
    stock_items = {r[0]:r[1] for r in conn.execute(
        "SELECT item_name, quantity FROM stock_data WHERE quantity>0").fetchall()}

    # 기존 수동 일정 날짜 파악 (충돌 방지)
    manual_dates = set(r[0] for r in conn.execute(
        f"SELECT DISTINCT visit_date FROM visit_schedule "
        f"WHERE visit_date LIKE '{year}-{month:02d}%' AND is_manual=1").fetchall())

    schedules = []

    for s in sellers_data:
        seller  = s['real_seller']
        total   = s['total'] or 0
        pct     = total / total_all * 100
        last    = s['last_sale'] or ''
        brands  = s['brand_cnt'] or 0

        # 등급 산정
        if pct >= 10:    grade='A'; base_freq=14   # 2주 1회
        elif pct >= 5:   grade='B'; base_freq=21   # 3주 1회
        elif pct >= 2:   grade='C'; base_freq=28   # 4주 1회
        elif pct >= 0.5: grade='D'; base_freq=42   # 6주 1회
        else:            grade='E'; base_freq=60   # 2달 1회

        # 최근 방문 여부 고려
        days_since_last = 999
        if last:
            try:
                days_since_last = (dt2.now() - dt2.strptime(last, '%Y-%m-%d')).days
            except: pass

        # 우선순위 결정
        priority = 1 if grade=='A' else 2 if grade=='B' else 3 if grade=='C' else 4

        # 타프토이즈 미취급 → 우선순위 상향
        taft_sold = conn.execute("""
            SELECT COUNT(DISTINCT item_name) FROM sales_data
            WHERE real_seller=? AND item_group='TAFTOYS'""", (seller,)).fetchone()[0]
        if taft_sold == 0: priority = max(1, priority-1)

        # 방문 이유 생성
        reasons = []
        if grade in ('A','B'): reasons.append(f"{grade}등급 핵심 거래처 정기 방문")
        if taft_sold == 0: reasons.append("타프토이즈 신규 도입 제안")
        if brands <= 2: reasons.append("취급 브랜드 확대 논의")
        if days_since_last > 45: reasons.append(f"장기 미방문 ({days_since_last}일)")
        reason = ' / '.join(reasons[:2]) if reasons else "정기 방문"

        # 체크포인트
        check_points = []
        check_points.append(f"재고 현황 확인 ({s.get('cnt',0)}건 판매 이력)")
        if taft_sold == 0:
            check_points.append("타프토이즈 라인업 제안 (재고 있는 인기 제품 중심)")
        if brands <= 3:
            check_points.append(f"취급 브랜드 {brands}개 → 확대 가능성 논의")
        check_points.append("진열 상태 점검 및 POP 교체")
        check_points.append("사장님 VOC 청취")

        schedules.append({
            'seller_name':  seller,
            'visit_type':   'auto',
            'reason':       reason,
            'priority':     priority,
            'status':       'planned',
            'check_points': '\n'.join(f"□ {cp}" for cp in check_points),
            'is_manual':    0,
            'region':       detect_region_from_name(seller),  # 지역 태그
            'created_at':   dt2.now().strftime('%Y-%m-%d %H:%M'),
            'updated_at':   dt2.now().strftime('%Y-%m-%d %H:%M'),
        })

    # ── 동선 최적화: 지역별 묶어서 날짜 배정 ──────────────
    # 지역 우선순위 (서울/경기 → 인천 → 충청 → 부산/경상 → 전라 → 강원 → 제주)
    REGION_ORDER = ['서울','경기','인천','경기북부','경기남부','수도권',
                    '충청','대전','충남','충북',
                    '부산','경상','대구','울산','경남','경북',
                    '전라','광주','전남','전북',
                    '강원',
                    '제주',
                    '']  # 지역 미상 → 마지막

    def region_order_key(region):
        r = (region or '').strip()
        for i, rk in enumerate(REGION_ORDER):
            if rk and rk in r: return i
        return len(REGION_ORDER)

    # 우선순위 → 지역 순서로 정렬
    schedules.sort(key=lambda x: (x['priority'], region_order_key(x.get('region',''))))

    # 영업일 목록 생성 (주말 제외, 하루 4개 매장)
    from collections import defaultdict
    import calendar as cal_mod
    _, last_day = cal_mod.monthrange(year, month)
    workdays = []
    for d_num in range(1, last_day+1):
        wd = dt2(year, month, d_num).weekday()
        if wd < 5:  # 월~금
            workdays.append(f"{year}-{month:02d}-{d_num:02d}")

    # 수동 일정 날짜별 카운트
    date_count = defaultdict(int)
    for md in manual_dates: date_count[md] += 1

    # 같은 지역 묶기 → 같은 날 배정
    SLOTS_PER_DAY = 4
    workday_idx = 0

    # 지역별 그룹 생성
    region_groups = defaultdict(list)
    for sc in schedules:
        rg = detect_region_from_name(sc['seller_name']) or '기타'
        # 지역 대분류
        if any(k in rg for k in ['서울','경기','인천']): rg_key='수도권'
        elif any(k in rg for k in ['충청','대전','충남','충북']): rg_key='충청권'
        elif any(k in rg for k in ['부산','경상','대구','울산','경남','경북']): rg_key='경상권'
        elif any(k in rg for k in ['전라','광주','전남','전북']): rg_key='전라권'
        elif '강원' in rg: rg_key='강원권'
        elif '제주' in rg: rg_key='제주권'
        else: rg_key='기타'
        region_groups[rg_key].append(sc)

    # 지역 방문 순서 (이동 동선)
    ROUTE_ORDER = ['수도권','충청권','경상권','전라권','강원권','제주권','기타']

    for region_key in ROUTE_ORDER:
        group = region_groups.get(region_key, [])
        if not group: continue
        # 같은 지역은 연속된 날에 배정
        for sc in group:
            # 빈 슬롯 있는 영업일 찾기
            while workday_idx < len(workdays) and date_count[workdays[workday_idx]] >= SLOTS_PER_DAY:
                workday_idx += 1
            if workday_idx >= len(workdays):
                workday_idx = len(workdays) - 1  # 마지막 날에 몰아서
            chosen_date = workdays[workday_idx]
            sc['visit_date'] = chosen_date
            date_count[chosen_date] += 1
            # 이 슬롯이 꽉 차면 다음 날로
            if date_count[chosen_date] >= SLOTS_PER_DAY:
                workday_idx += 1

    # DB 저장
    inserted = 0
    for s in schedules:
        conn.execute("""INSERT INTO visit_schedule
            (visit_date,seller_name,visit_type,reason,priority,status,check_points,is_manual,created_at,updated_at)
            VALUES(?,?,?,?,?,?,?,?,?,?)""",
            (s['visit_date'],s['seller_name'],s['visit_type'],s['reason'],
             s['priority'],s['status'],s['check_points'],0,s['created_at'],s['updated_at']))
        inserted += 1

    conn.commit(); conn.close()
    return jsonify({'ok': True, 'inserted': inserted, 'year': year, 'month': month})

@app.route("/api/visit/save", methods=["POST"])
@login_required
def api_visit_save():
    """방문 일정 수동 저장/수정"""
    from datetime import datetime as dt2
    d    = request.json or {}
    conn = get_db()
    now  = dt2.now().strftime('%Y-%m-%d %H:%M')
    vid  = d.get('id')
    if vid:  # 수정
        conn.execute("""UPDATE visit_schedule SET
            visit_date=?, seller_name=?, reason=?, priority=?, status=?,
            check_points=?, result_memo=?, is_manual=1, updated_at=?
            WHERE id=?""",
            (d['visit_date'], d['seller_name'], d.get('reason',''), d.get('priority',2),
             d.get('status','planned'), d.get('check_points',''),
             d.get('result_memo',''), now, vid))
    else:  # 신규
        conn.execute("""INSERT INTO visit_schedule
            (visit_date,seller_name,visit_type,reason,priority,status,check_points,result_memo,is_manual,created_at,updated_at)
            VALUES(?,?,?,?,?,?,?,?,1,?,?)""",
            (d['visit_date'], d['seller_name'], 'manual', d.get('reason',''),
             d.get('priority',2), d.get('status','planned'),
             d.get('check_points',''), d.get('result_memo',''), now, now))
    conn.commit(); conn.close()
    return jsonify({'ok': True})

@app.route("/api/visit/delete", methods=["POST"])
@login_required
def api_visit_delete():
    vid = (request.json or {}).get('id')
    if not vid: return jsonify({'ok':False}), 400
    conn = get_db(); conn.execute("DELETE FROM visit_schedule WHERE id=?", (vid,))
    conn.commit(); conn.close()
    return jsonify({'ok': True})

# ── 재고 현황 API ────────────────────────────────────
@app.route("/api/report/template/upload", methods=["POST"])
@login_required
def api_report_template_upload():
    """보고서 양식 xlsx 업로드 — 구조 분석 후 저장"""
    from datetime import datetime as dt2
    if 'file' not in request.files:
        return jsonify({'ok':False,'msg':'파일 없음'}), 400
    file  = request.files['file']
    ttype = request.form.get('type', 'weekly')  # weekly / visit
    data  = file.read()
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        ws = wb.active
        # 양식 구조 추출 (모든 셀 내용)
        structure = []
        for row in ws.iter_rows(values_only=True):
            row_vals = [str(c or '') for c in row]
            if any(v.strip() for v in row_vals):
                structure.append(row_vals)

        conn = get_db()
        import json as json_mod
        conn.execute("""INSERT INTO report_template (template_name, template_type, columns, uploaded_at)
            VALUES(?,?,?,?)
            ON CONFLICT DO NOTHING""", ('', ttype, '', dt2.now().strftime('%Y-%m-%d %H:%M')))
        # UPDATE 방식
        conn.execute("""DELETE FROM report_template WHERE template_type=?""", (ttype,))
        conn.execute("""INSERT INTO report_template (template_name, template_type, columns, uploaded_at)
            VALUES(?,?,?,?)""",
            (file.filename, ttype, json_mod.dumps(structure, ensure_ascii=False),
             dt2.now().strftime('%Y-%m-%d %H:%M')))
        conn.commit(); conn.close()

        return jsonify({'ok': True, 'type': ttype, 'rows': len(structure),
                        'preview': structure[:5]})  # 앞 5행 미리보기
    except Exception as e:
        return jsonify({'ok': False, 'msg': str(e)}), 500


@app.route("/api/report/generate", methods=["POST"])
@login_required
def api_report_generate():
    """보고서 양식에 맞게 내용 자동 생성"""
    import json as json_mod, re
    d      = request.json or {}
    rtype  = d.get('type', 'weekly')
    input_text = d.get('input_text', '')
    seller = d.get('seller', '')
    date   = d.get('date', '')
    week_start = d.get('week_start', '')
    next_plan  = d.get('next_plan', '')
    brand_note = d.get('brand_note', '')

    # 양식 불러오기
    conn = get_db()
    tmpl_row = conn.execute("SELECT columns FROM report_template WHERE template_type=?", (rtype,)).fetchone()

    # 매장 데이터
    seller_data = None
    if seller:
        year = datetime.now().year
        rows = conn.execute("""SELECT SUM(total) total, COUNT(*) cnt,
            COUNT(DISTINCT strftime('%m',sale_date)) months
            FROM sales_data WHERE real_seller=? AND sale_date LIKE ?""",
            (seller, f"{year}%")).fetchone()
        if rows: seller_data = dict(rows)

    conn.close()

    # 자동 분류
    SELF_BRANDS  = ['줄즈','레카로','엔픽스','타프토이즈','원더폴드','카오스','ABC','abc디자인','ENFIX']
    RIVAL_BRANDS = ['그라코','에르고베이비','컴비','조이','페도','마클라렌','퀴니','부가부','스토케','요요']
    SPECIAL_BRNDS= ['부가부','스토케','요요']

    lines = [l.strip() for l in re.split(r'[.!?\n]+', input_text) if l.strip()]
    self_items  = [l for l in lines if any(b.lower() in l.lower() for b in SELF_BRANDS)]
    rival_items = [l for l in lines if any(b.lower() in l.lower() for b in RIVAL_BRANDS)]
    order_items = [l for l in lines if re.search(r'발주|주문|개.*받|건.*받', l)]
    visit_items = [l for l in lines if re.search(r'방문|들렀|들러|방문함', l)]
    other_items = [l for l in lines if l not in self_items+rival_items+order_items+visit_items]

    # 특이사항 (부가부/스토케/요요)
    special_items = [l for l in lines if any(b in l for b in SPECIAL_BRNDS)]
    if brand_note: special_items.append(brand_note)
    special_str = '\n'.join(f"  • {l}" for l in special_items) if special_items else '  -'

    total_sales = seller_data['total'] if seller_data else 0
    months_cnt  = seller_data['months'] if seller_data else 1
    avg_monthly = int(total_sales / max(months_cnt, 1)) if total_sales else 0

    now = datetime.now()

    if tmpl_row and tmpl_row[0]:
        # 양식 있으면 구조 기반으로 채우기
        structure = json_mod.loads(tmpl_row[0])
        filled = []
        for row in structure:
            new_row = []
            for cell in row:
                c = cell
                # 치환 패턴
                c = c.replace('{{매장명}}', seller or '').replace('{{방문일}}', date or '')
                c = c.replace('{{보고주간}}', week_start or '').replace('{{작성일}}', now.strftime('%Y-%m-%d'))
                c = c.replace('{{누적매출}}', f"{total_sales:,}원" if total_sales else '-')
                c = c.replace('{{월평균매출}}', f"{avg_monthly:,}원" if avg_monthly else '-')
                c = c.replace('{{자사주요내용}}', '\n'.join(f"• {l}" for l in self_items) or '-')
                c = c.replace('{{타사주요내용}}', '\n'.join(f"• {l}" for l in rival_items) or '-')
                c = c.replace('{{발주내역}}', '\n'.join(f"• {l}" for l in order_items) or '-')
                c = c.replace('{{방문내용}}', '\n'.join(f"• {l}" for l in visit_items) or '-')
                c = c.replace('{{특이사항}}', special_str)
                c = c.replace('{{다음주계획}}', next_plan or '-')
                c = c.replace('{{기타}}', '\n'.join(f"• {l}" for l in other_items) or '-')
                # 빈 칸(___) 채우기
                if set(c.strip()) <= {'_'} and c.strip():
                    c = '(작성 필요)'
                new_row.append(c)
            filled.append(new_row)
        return jsonify({'ok': True, 'type': rtype, 'structure': filled, 'has_template': True})

    else:
        # 양식 없으면 텍스트 형식으로 생성
        if rtype == 'weekly':
            wd = datetime.strptime(week_start, '%Y-%m-%d') if week_start else now
            we = wd + __import__('datetime').timedelta(days=6) if week_start else now
            text = f"""주간 업무 보고서
{'─'*50}
보고 기간: {wd.strftime('%Y.%m.%d')} ~ {we.strftime('%Y.%m.%d')}
작성일: {now.strftime('%Y.%m.%d')}
{'─'*50}

【1. 매장 방문 현황】
{chr(10).join(f"  • {l}" for l in visit_items) or "  -"}

【2. 발주/수주 현황】
{chr(10).join(f"  • {l}" for l in order_items) or "  -"}

【3. 자사 브랜드 주요 내용】
{chr(10).join(f"  • {l}" for l in self_items) or "  -"}

【4. 타사/경쟁사 동향】
{chr(10).join(f"  • {l}" for l in rival_items) or "  -"}

【5. 다음 주 계획】
{chr(10).join(f"  • {l.strip()}" for l in (next_plan or '').split('\n') if l.strip()) or "  -"}
{'─'*50}"""
        else:
            text = f"""매장 방문 보고서
{'='*50}
【기본 정보】
매장명     : {seller}
방문일     : {date}
누적매출   : {total_sales:,}원 ({now.year}년)
월평균매출 : {avg_monthly:,}원
{'─'*50}

【자사 주요 내용】
{chr(10).join(f"  • {l}" for l in self_items) or "  -"}

【발주/수주 내역】
{chr(10).join(f"  • {l}" for l in order_items) or "  -"}

【타사/경쟁사 주요 내용】
{chr(10).join(f"  • {l}" for l in rival_items) or "  -"}

【브랜드별 특이사항 (부가부/스토케/요요)】
{special_str}

【기타 특이사항】
{chr(10).join(f"  • {l}" for l in other_items) or "  -"}
{'='*50}
작성일: {now.strftime('%Y.%m.%d')}"""

        return jsonify({'ok': True, 'type': rtype, 'text': text, 'has_template': False})


@app.route("/api/report/export", methods=["POST"])
@login_required
def api_report_export():
    """보고서 엑셀 다운로드"""
    import json as json_mod
    d = request.json or {}
    rtype = d.get('type', 'weekly')
    structure = d.get('structure')  # 양식 기반
    text = d.get('text')            # 텍스트 기반

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '주간업무보고' if rtype=='weekly' else '매장방문보고서'

    thin = Side(style='thin', color='CCCCCC')
    bdr  = Border(left=thin,right=thin,top=thin,bottom=thin)

    if structure:
        for ri, row in enumerate(structure, 1):
            for ci, val in enumerate(row, 1):
                c = ws.cell(row=ri, column=ci, value=val)
                c.alignment = Alignment(wrap_text=True, vertical='top')
                if val and val != '(작성 필요)':
                    c.border = bdr
        for col in ws.columns:
            ws.column_dimensions[get_column_letter(col[0].column)].width = 25
    elif text:
        for ri, line in enumerate(text.split('\n'), 1):
            c = ws.cell(row=ri, column=1, value=line)
            c.alignment = Alignment(wrap_text=True)
        ws.column_dimensions['A'].width = 80

    fname = f"{'주간업무보고' if rtype=='weekly' else '매장방문보고서'}_{datetime.now().strftime('%Y%m%d')}.xlsx"
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True, download_name=fname)


@app.route("/api/stock/upload", methods=["POST"])
@login_required
def api_stock_upload():
    """재고 xlsx 업로드 — 컬럼 자동 감지"""
    from datetime import datetime as dt2
    if 'file' not in request.files:
        return jsonify({'ok':False,'msg':'파일 없음'}), 400
    file = request.files['file']
    data = file.read()
    try:
        wb  = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        ws  = wb.active
        rows_parsed = []
        headers = []
        raw_rows = list(ws.iter_rows(values_only=True))

        # 헤더 행 찾기 (첫 5행 중에서 가장 많은 비어있지 않은 값이 있는 행)
        header_row_idx = 0
        for i, row in enumerate(raw_rows[:5]):
            non_empty = sum(1 for c in row if c is not None and str(c).strip())
            if non_empty >= 2:
                header_row_idx = i
                break

        headers = [str(c or '').strip() for c in raw_rows[header_row_idx]]
        app.logger.info(f"재고 헤더: {headers}")

        # 컬럼 인덱스 찾기 (다양한 이름 허용)
        NAME_KEYS  = ['제품명','품목명','상품명','item_name','name','품명','제품','상품','아이템']
        QTY_KEYS   = ['수량','재고수량','재고','quantity','qty','잔여수량','현재고','재고량']
        GROUP_KEYS = ['품목그룹','그룹','브랜드','카테고리','item_group','group','분류']

        def find_col(keys, hdrs):
            for k in keys:
                for i, h in enumerate(hdrs):
                    if k.lower() in h.lower(): return i
            return -1

        name_idx  = find_col(NAME_KEYS,  headers)
        qty_idx   = find_col(QTY_KEYS,   headers)
        group_idx = find_col(GROUP_KEYS, headers)

        # 못 찾으면 위치로 추정 (0=이름, 1=그룹, 마지막=수량)
        if name_idx == -1:  name_idx = 0
        if qty_idx == -1:   qty_idx  = len(headers)-1
        if group_idx == -1: group_idx = 1 if len(headers) > 2 else -1

        for row in raw_rows[header_row_idx+1:]:
            if not any(row): continue
            vals = list(row)
            item_name  = str(vals[name_idx] or '').strip()  if name_idx < len(vals)  else ''
            quantity   = vals[qty_idx]    if qty_idx < len(vals)  else 0
            item_group = str(vals[group_idx] or '').strip() if group_idx >= 0 and group_idx < len(vals) else ''

            if not item_name: continue
            try: quantity = int(float(str(quantity or 0).replace(',','')))
            except: quantity = 0

            rows_parsed.append({'item_name': item_name, 'item_group': item_group, 'quantity': quantity})

        batch = dt2.now().strftime('%Y%m%d%H%M%S')
        conn  = get_db()
        conn.execute("DELETE FROM stock_data")
        for r in rows_parsed:
            conn.execute("INSERT INTO stock_data (item_name,item_group,quantity,upload_date,upload_batch) VALUES(?,?,?,?,?)",
                (r['item_name'], r['item_group'], r['quantity'], dt2.now().strftime('%Y-%m-%d'), batch))
        conn.commit(); conn.close()

        # 미리보기 (처음 3개)
        preview = rows_parsed[:3]
        return jsonify({'ok': True, 'rows': len(rows_parsed), 'batch': batch,
                        'headers_detected': {'name': headers[name_idx] if name_idx < len(headers) else '',
                                             'qty': headers[qty_idx] if qty_idx < len(headers) else '',
                                             'group': headers[group_idx] if group_idx >= 0 and group_idx < len(headers) else ''},
                        'preview': preview})
    except Exception as e:
        import traceback; app.logger.error(traceback.format_exc())
        return jsonify({'ok': False, 'msg': str(e)}), 500

@app.route("/api/stock/list")
@login_required
def api_stock_list():
    conn = get_db()
    rows = [dict(r) for r in conn.execute(
        "SELECT * FROM stock_data WHERE quantity>0 ORDER BY item_group, item_name").fetchall()]
    conn.close()

    # 중복 제거 + 브랜드/모델/컬러 분리
    merged = {}
    for r in rows:
        brand = remap_group(r['item_group'], r['item_name'])
        norm  = normalize_item_name(r['item_name'])

        # 컬러/옵션 추출 (언더바 이후)
        import re
        color_match = re.search(r'_(.+)$', r['item_name'])
        color = color_match.group(1).strip() if color_match else ''
        # 한정판 표시
        is_limited = '한정판' in r['item_name'] or '한정' in r['item_name']

        key = (brand, norm, color)
        if key not in merged:
            merged[key] = {
                'brand': brand,
                'item_name_norm': norm,
                'color': color,
                'is_limited': is_limited,
                'quantity': 0,
                'item_group': r['item_group'],
                'upload_date': r.get('upload_date',''),
            }
        merged[key]['quantity'] += r['quantity']

    result = sorted(merged.values(), key=lambda x: (x['brand'], x['item_name_norm'], x['color']))
    return jsonify(result)

@app.route("/api/export/xlsx/display")
@login_required
def api_export_display():
    """현재 선택한 품목그룹에 맞는 진열/판매 현황 엑셀 — 거래처코드 포함, 컬러별 교차표"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    import re, json as _json

    year       = request.args.get("year",  str(datetime.now().year))
    mode       = request.args.get("mode",  "display")   # display / sales
    brand_sel  = request.args.get("brand", "")          # 선택된 브랜드명 (한글)

    conn = get_db()

    # ── 거래처코드 매핑 (없어도 동작) ──────────────────
    try:
        code_rows = [dict(r) for r in conn.execute("SELECT * FROM seller_code").fetchall()]
    except Exception:
        code_rows = []
    seller_to_code = {r['real_seller']: r for r in code_rows if r.get('real_seller')}

    # 수정4: sales_data에 실제로 캡처된 거래처코드(엑셀 원본 AC열)를 우선 사용
    real_code_map = {}
    for r in conn.execute("""
        SELECT real_seller, trade_code, COUNT(*) cnt FROM sales_data
        WHERE real_seller!='' AND trade_code!=''
        GROUP BY real_seller, trade_code ORDER BY cnt DESC""").fetchall():
        if r[0] not in real_code_map:
            real_code_map[r[0]] = r[1]
    has_real_codes = len(real_code_map) > 0

    GROUP_ORDER_LIST = ['베이비파크','베이비하우스','링크맘','기타']
    def seller_group(seller):
        info = seller_to_code.get(seller, {})
        g = info.get('group_name','')
        if not g:
            nm = (seller or '').lower()
            if '베이비파크' in nm: g='베이비파크'
            elif '베이비하우스' in nm: g='베이비하우스'
            elif '링크맘' in nm or '베네피아' in nm: g='링크맘'
            else: g='기타'
        return g

    all_sellers_raw = [r[0] for r in conn.execute(
        "SELECT DISTINCT real_seller FROM sales_data WHERE real_seller!='' ORDER BY real_seller").fetchall()]
    all_sellers = sorted(all_sellers_raw, key=lambda s: (
        GROUP_ORDER_LIST.index(seller_group(s)) if seller_group(s) in GROUP_ORDER_LIST else 99, s))

    # 수정2: 제품별관리 엑셀에서 생략해야 할 매장 목록 (더 이상 거래 없는 폐업/오류 매장 등)
    EXPORT_EXCLUDE_STORES = {
        '드림오피스 청주점', '베이비플러스 남양주점', '베이비플러스 부천점', '베이비플러스 부평점',
        '베하위례점', '베하하남미사점', '육아대장 평촌점', '주식회사 더케이앤피', '주식회사 동화',
        '한토이 경기광주점', '베네피아 구로점', '베네피아 안양점',
        # 수정2(신규): 중복/오류 매장 추가 제외
        '남양주베이비하우스', '베이비하우스 부산동래', '베이비하우스 안양',
        '베이비하우스 전라광주', '베이비하우스 천안',
    }
    all_sellers = [s for s in all_sellers if s not in EXPORT_EXCLUDE_STORES]

    # 수정3: "OO" / "OO점" 중복 매장 자동 통합 — "점"이 붙은 쪽(실거래 매장 표기)으로 병합
    def _merge_duplicate_stores(sellers):
        """매장명이 'X'와 'X점'처럼 접미사만 다른 경우, '점'이 붙은 쪽을 대표로 채택하고
        나머지는 그 매장으로 흡수되도록 매핑 테이블 반환: {원본매장명: 대표매장명}"""
        by_base = {}
        for s in sellers:
            base = s[:-1].strip() if s.endswith('점') else s.strip()
            by_base.setdefault(base, []).append(s)
        merge_map = {}
        for base, variants in by_base.items():
            if len(variants) < 2:
                continue
            with_jeom = [v for v in variants if v.endswith('점')]
            canonical = with_jeom[0] if with_jeom else variants[0]
            for v in variants:
                if v != canonical:
                    merge_map[v] = canonical
        return merge_map

    seller_merge_map = _merge_duplicate_stores(all_sellers)
    if seller_merge_map:
        all_sellers = [s for s in all_sellers if s not in seller_merge_map]

    # ── 브랜드에 맞는 탭(모델) 목록 동적 생성 ────────
    if not brand_sel:
        return jsonify({'ok': False, 'msg': '브랜드를 선택하세요'}), 400

    # 해당 브랜드의 모든 제품 조회
    rows_all = conn.execute("""
        SELECT item_group, item_name, SUM(quantity) qty
        FROM sales_data
        WHERE sale_date LIKE ? AND real_seller!=''
        GROUP BY item_group, item_name
        ORDER BY item_name
    """, (f"{year}%",)).fetchall()

    # 브랜드 필터 + 모델별 색상 수집
    brand_items = {}   # normalize_name → {colors: [...], pattern: ..., group: ...}
    for r in rows_all:
        brand = remap_group(r[0], r[1])
        if brand != brand_sel: continue
        if is_product_excluded(brand, r[1]): continue  # 수정2
        norm  = normalize_item_name(r[1])
        color = re.sub(r'.*?_', '', r[1], count=1) if '_' in r[1] else '기본'
        color = re.sub(r'\s*\([^)]*\)', '', color).strip()
        # 수정5: 캐노피형을 별도 라인으로 분리하지 않고 기본 모델(예: 토론1)로 통합
        # 수정4,5,6: 브랜드별 커스텀 라벨 규칙(원더폴드/카오스) 우선 적용, 없으면 기본(대괄호 제거) 라벨 사용
        custom_label = get_custom_product_label(brand_sel, r[1])
        norm_key = custom_label if custom_label else norm
        if norm_key not in brand_items:
            brand_items[norm_key] = {
                'label': custom_label if custom_label else get_product_display_label(brand_sel, norm),
                'norm': norm,
                'is_canopy': False,
                'colors': [],
                'color_set': set(),
                'group': r[0],
            }
        if color and color not in brand_items[norm_key]['color_set']:
            brand_items[norm_key]['colors'].append(color)
            brand_items[norm_key]['color_set'].add(color)

    if not brand_items:
        conn.close()
        return jsonify({'ok': False, 'msg': f'{brand_sel} 데이터 없음'}), 404

    now_str  = datetime.now().strftime('%Y.%m.%d')

    # ══════════════════════════════════════════════════════
    # 수정1: mode='sales' — 단일 시트, 월별×제품라인 매트릭스 (색상 구분 없이 총 수량)
    # ══════════════════════════════════════════════════════
    if mode == 'sales':
        FNAME = '맑은 고딕'
        def mf(h): return PatternFill("solid", fgColor=h)
        thin   = Side(style='thin', color='D9D9D9')
        dashed = Side(style='dashed', color='9CA3AF')  # 수정6: 월 구분용 점선
        bdr       = Border(left=thin, right=thin, top=thin, bottom=thin)
        bdr_month_end = Border(left=thin, right=dashed, top=thin, bottom=thin)  # 월 마지막(합계) 컬럼
        ctr    = Alignment(horizontal='center', vertical='center', wrap_text=True)
        left_a = Alignment(horizontal='left', vertical='center', wrap_text=True)

        # 제품라인 목록 (brand_items의 모델명 기준, 색상/캐노피 무관 통합 — 수정5)
        def _product_order_key(k):
            label = brand_items[k]['label']
            order = PRODUCT_LABEL_ORDER.get(brand_sel)
            if brand_sel == '원더폴드':
                wf_order = ['L2','L4','W2','W4','W2슈퍼맨','W4슈퍼맨','W2폭스','W4폭스']
                return (wf_order.index(label) if label in wf_order else 99, label)
            if brand_sel == '카오스':
                ks_order = ['오크','비치','리사이클']
                return (ks_order.index(label) if label in ks_order else 99, label)
            if order:
                return (order.index(label) if label in order else 99, label)
            return (99, label)
        product_lines = sorted(brand_items.keys(), key=_product_order_key)
        product_labels = [brand_items[k]['label'] for k in product_lines]

        import re as _re3
        def extract_base2(nm):
            m = _re3.match(r'^\[([^\]]+)\](.+)$', nm.strip())
            return m.group(2).strip() if m else nm.strip()

        def match_product_line(item_name):
            """item_name(색상·캐노피 포함)을 제품라인 중 하나로 매칭 — 캐노피형도 기본 모델에 통합
            원더폴드/카오스는 커스텀 라벨 규칙(수정5,6)으로 우선 매칭"""
            if is_product_excluded(brand_sel, item_name): return None  # 수정2
            custom_label = get_custom_product_label(brand_sel, item_name)
            if custom_label:
                return custom_label if custom_label in product_lines else None
            for pk in product_lines:
                base = extract_base2(brand_items[pk]['norm'])
                if base in item_name:
                    return pk
            return None

        # 월별×매장별×제품라인 데이터 조회 (수량 + 금액 함께)
        rows_monthly = conn.execute("""
            SELECT real_seller, item_name, CAST(strftime('%m',sale_date) AS INTEGER) mo,
                   SUM(quantity) qty, SUM(total) amt
            FROM sales_data
            WHERE sale_date LIKE ? AND real_seller!=''
            GROUP BY real_seller, item_name, mo
        """, (f"{year}%",)).fetchall()

        # 매장별 채널(오프라인/백화점) 조회 — 수정4
        seller_channel = {}
        for r in conn.execute("""
            SELECT real_seller, (SELECT channel FROM sales_data sd2 WHERE sd2.real_seller=sd1.real_seller
                   GROUP BY channel ORDER BY COUNT(*) DESC LIMIT 1) ch
            FROM sales_data sd1 WHERE real_seller!='' GROUP BY real_seller""").fetchall():
            seller_channel[r[0]] = r[1] or '오프라인'

        # qty_map[(seller, month, product_line)] = qty,  amt_map: 금액
        qty_map, amt_map = {}, {}
        months_with_data = set()
        for seller, item_name, mo, qty, amt in rows_monthly:
            brand_of_item = remap_group('', item_name) if not item_name.startswith('[') else remap_group('X', item_name)
            if brand_of_item != brand_sel: continue
            pk = match_product_line(item_name)
            if not pk: continue
            # 수정3: 중복 매장(점 유무) 통합 — 병합 대상이면 대표 매장명으로 흡수
            seller_canon = seller_merge_map.get(seller, seller)
            if seller_canon in EXPORT_EXCLUDE_STORES: continue
            key = (seller_canon, mo, pk)
            qty_map[key] = qty_map.get(key, 0) + (qty or 0)
            amt_map[key] = amt_map.get(key, 0) + (amt or 0)
            months_with_data.add(mo)

        months = sorted(months_with_data) if months_with_data else list(range(1, 13))
        n_prod = len(product_lines)
        col_start = 2
        # 수정4: 실제 거래처코드가 있으면 컬럼 유지, 전혀 없으면 컬럼 자체를 제거
        fixed_hdrs = ['업체구분', '거래처코드', '거래처명', '실적용거래처명'] if has_real_codes else ['업체구분', '거래처명', '실적용거래처명']
        n_fixed = len(fixed_hdrs)
        month_block_width = n_prod + 1

        offline_sellers = [s for s in all_sellers if seller_channel.get(s, '오프라인') != '백화점']
        dept_sellers    = [s for s in all_sellers if seller_channel.get(s, '오프라인') == '백화점']

        HDR_BG = mf('F2F2F2')  # 수정1: 흰색, 배경1, 5% 더 어둡게
        BLACK  = '000000'      # 수정1: 검정, 텍스트1
        dotted = Side(style='hair', color='808080')  # 수정6: 더 촘촘한 점선(hair 스타일)

        def _build_matrix_sheet(ws, sheet_title_text, sellers, value_map, number_format):
            ws.column_dimensions['A'].width = 2
            total_cols = n_fixed + len(months) * month_block_width
            ws.merge_cells(f"B2:{get_column_letter(min(2+n_fixed+month_block_width-1, total_cols+1))}2")
            c = ws.cell(row=2, column=2, value=sheet_title_text)
            c.font = Font(bold=True, size=12, name=FNAME, color=BLACK); c.alignment = left_a
            ws.row_dimensions[2].height = 22

            for ci, h in enumerate(fixed_hdrs, col_start):
                c = ws.cell(row=3, column=ci, value=h)
                c.font = Font(bold=True, size=9, name=FNAME, color=BLACK); c.fill = HDR_BG; c.alignment = ctr
                ws.merge_cells(start_row=3, start_column=ci, end_row=4, end_column=ci)

            col = col_start + n_fixed
            for mo in months:
                end_col = col + n_prod
                ws.merge_cells(f"{get_column_letter(col)}3:{get_column_letter(end_col)}3")
                c = ws.cell(row=3, column=col, value=f"{mo}월")
                c.font = Font(bold=True, size=10, name=FNAME, color=BLACK); c.fill = HDR_BG; c.alignment = ctr
                for pi, plabel in enumerate(product_labels):
                    c2 = ws.cell(row=4, column=col+pi, value=plabel)
                    c2.font = Font(size=9, name=FNAME, color=BLACK); c2.fill = HDR_BG; c2.alignment = ctr
                c3 = ws.cell(row=4, column=end_col, value='합계')
                c3.font = Font(bold=True, size=9, name=FNAME, color=BLACK); c3.fill = HDR_BG; c3.alignment = ctr
                col += month_block_width
            ws.row_dimensions[3].height = 20; ws.row_dimensions[4].height = 18

            def _write_product_group_subtotal(grp_name, grp_seller_list):
                nonlocal ri
                ws.cell(row=ri, column=col_start, value=f"{grp_name} 소계")
                ws.merge_cells(start_row=ri, start_column=col_start, end_row=ri, end_column=col_start+n_fixed-1)
                tcell = ws.cell(row=ri, column=col_start)
                tcell.font = Font(bold=True, size=9, name=FNAME, color=BLACK); tcell.fill = HDR_BG; tcell.alignment = ctr
                col2 = col_start + n_fixed
                for mo in months:
                    grp_total = 0
                    for pi, pk in enumerate(product_lines):
                        pv = sum(value_map.get((s, mo, pk), 0) for s in grp_seller_list)
                        c2 = ws.cell(row=ri, column=col2+pi, value=pv if pv else 0)
                        c2.font = Font(size=9, name=FNAME, color=BLACK); c2.fill = HDR_BG; c2.alignment = ctr
                        if number_format: c2.number_format = number_format
                        grp_total += pv
                    cs2 = ws.cell(row=ri, column=col2+n_prod, value=grp_total if grp_total else 0)
                    cs2.font = Font(bold=True, size=9, name=FNAME, color=BLACK); cs2.fill = HDR_BG; cs2.alignment = ctr
                    if number_format: cs2.number_format = number_format
                    col2 += month_block_width
                ws.row_dimensions[ri].height = 15
                ri += 1

            ri = 5; prev_grp = None
            first_data_row = 5
            current_grp_sellers = []
            for seller in sellers:
                grp = seller_group(seller)
                if prev_grp is not None and grp != prev_grp and current_grp_sellers:
                    _write_product_group_subtotal(prev_grp, current_grp_sellers)
                    current_grp_sellers = []
                current_grp_sellers.append(seller)
                info = seller_to_code.get(seller, {})
                # 수정4: 실제 캡처된 거래처코드 우선, 없으면 매핑 테이블 값
                code = real_code_map.get(seller, '') or info.get('code', '')
                orig = info.get('orig_name', seller)
                gv = grp if grp != prev_grp else ''
                prev_grp = grp
                fixed_vals = [gv, code, orig, seller] if has_real_codes else [gv, orig, seller]
                for ci, v in zip(range(col_start, col_start+n_fixed), fixed_vals):
                    c = ws.cell(row=ri, column=ci, value=v or None)
                    c.font = Font(size=9, name=FNAME, color=BLACK, bold=(ci==col_start))
                    c.alignment = ctr if ci in (col_start, col_start+1) else left_a

                col = col_start + n_fixed
                for mo in months:
                    mo_total = 0
                    for pi, pk in enumerate(product_lines):
                        val = value_map.get((seller, mo, pk), 0)
                        c = ws.cell(row=ri, column=col+pi, value=val if val else 0)
                        c.font = Font(size=9, name=FNAME, color=BLACK); c.alignment = ctr
                        if number_format: c.number_format = number_format
                        mo_total += val
                    cs = ws.cell(row=ri, column=col+n_prod, value=mo_total if mo_total else 0)
                    cs.font = Font(bold=True, size=9, name=FNAME, color=BLACK); cs.alignment = ctr
                    if number_format: cs.number_format = number_format
                    col += month_block_width
                ws.row_dimensions[ri].height = 15
                ri += 1
            if current_grp_sellers:
                _write_product_group_subtotal(prev_grp, current_grp_sellers)
            last_data_row = ri - 1

            # 수정5: 하단 총합계 행
            total_row = ri
            ws.cell(row=total_row, column=col_start, value='총합계')
            ws.merge_cells(start_row=total_row, start_column=col_start, end_row=total_row, end_column=col_start+n_fixed-1)
            tc = ws.cell(row=total_row, column=col_start)
            tc.font = Font(bold=True, size=10, name=FNAME, color=BLACK); tc.fill = HDR_BG; tc.alignment = ctr

            col = col_start + n_fixed
            for mo in months:
                grand_total = 0
                for pi, pk in enumerate(product_lines):
                    col_sum = sum(value_map.get((s, mo, pk), 0) for s in sellers)
                    c = ws.cell(row=total_row, column=col+pi, value=col_sum if col_sum else 0)
                    c.font = Font(bold=True, size=9, name=FNAME, color=BLACK); c.fill = HDR_BG; c.alignment = ctr
                    if number_format: c.number_format = number_format
                    grand_total += col_sum
                cs = ws.cell(row=total_row, column=col+n_prod, value=grand_total if grand_total else 0)
                cs.font = Font(bold=True, size=9, name=FNAME, color=BLACK); cs.fill = HDR_BG; cs.alignment = ctr
                if number_format: cs.number_format = number_format
                col += month_block_width
            ws.row_dimensions[total_row].height = 18
            last_border_row = total_row

            # 수정1: 데이터 테두리 — 안쪽만 점선 (외곽선 없음)
            last_col = col_start + n_fixed + len(months)*month_block_width - 1
            for r_ in range(3, last_border_row+1):
                for c_ in range(col_start, last_col+1):
                    cell = ws.cell(row=r_, column=c_)
                    left_side  = dotted if c_ > col_start else None
                    right_side = dotted if c_ < last_col else None
                    top_side   = dotted if r_ > 3 else None
                    bottom_side= dotted if r_ < last_border_row else None
                    cell.border = Border(left=left_side, right=right_side, top=top_side, bottom=bottom_side)

            # 수정3: 숫자 컬럼(제품라인+합계) 너비 통일 — 콤마 포함 숫자가 '###'로 안 보이도록 충분히 확보
            num_col_width = 11 if number_format else 8
            ws.column_dimensions['B'].width = 12
            if has_real_codes:
                ws.column_dimensions['C'].width = 14
                ws.column_dimensions['D'].width = 22
                ws.column_dimensions['E'].width = 24
            else:
                ws.column_dimensions['C'].width = 22
                ws.column_dimensions['D'].width = 24
            col = col_start + n_fixed
            for mo in months:
                for pi in range(n_prod):
                    ws.column_dimensions[get_column_letter(col+pi)].width = num_col_width
                ws.column_dimensions[get_column_letter(col+n_prod)].width = num_col_width
                col += month_block_width
            ws.freeze_panes = get_column_letter(col_start+n_fixed) + '5'

        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        # 시트1: 판매수량 (오프라인)
        ws_qty = wb.create_sheet(f'판매수량_{brand_sel}'[:31])
        _build_matrix_sheet(ws_qty, f"※ 오프라인 판매수량_{brand_sel}_{year}", offline_sellers, qty_map, None)

        # 시트2: 판매금액 (오프라인) — 수정1
        ws_amt = wb.create_sheet(f'판매금액_{brand_sel}'[:31])
        _build_matrix_sheet(ws_amt, f"※ 오프라인 판매금액_{brand_sel}_{year}", offline_sellers, amt_map, '#,##0')

        # 시트3: 백화점 (수정4) — 가이아/서양네트웍스 등 백화점 채널 매장만 별도 시트로 분리
        if dept_sellers:
            ws_dept = wb.create_sheet('백화점'[:31])
            _build_matrix_sheet(ws_dept, f"※ 백화점 판매수량_{brand_sel}_{year}", dept_sellers, qty_map, None)

        # 시트4: 기초 데이터 — 업로드했던 원본 엑셀 그대로 (못 나오는 달은 원인 안내 시트로)
        _restore_raw_data_sheets(wb, conn, year, None)

        conn.close()
        buf = io.BytesIO(); wb.save(buf); buf.seek(0)
        fname = f"판매현황_{brand_sel}_{year}.xlsx"
        return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True, download_name=fname)

    # ══════════════════════════════════════════════════════
    # mode='display' — 기존 로직 유지 (모델별 탭, 색상별 교차표) — 버튼 라벨만 "판매 현황(색상별)"로 변경 (수정2)
    # ══════════════════════════════════════════════════════
    HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
    GRP_FILL = PatternFill("solid", fgColor="F2F2F2")
    HIT_FILL = PatternFill("solid", fgColor="E2EFDA")
    SUM_FILL = PatternFill("solid", fgColor="BDD7EE")
    WHT_FILL = PatternFill("solid", fgColor="FFFFFF")
    thin     = Side(style='thin', color='CCCCCC')
    bdr      = Border(left=thin, right=thin, top=thin, bottom=thin)
    center   = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_a   = Alignment(horizontal='left',   vertical='center', wrap_text=True)
    bold10   = lambda: Font(bold=True, size=10, name='맑은 고딕')
    norm9    = lambda: Font(size=9, name='맑은 고딕')

    now_str  = datetime.now().strftime('%Y.%m.%d')
    mode_lbl = '진열 현황' if mode == 'display' else '판매 현황'

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    for norm_key, tab_info in sorted(brand_items.items()):
        tab_label  = tab_info['label'].replace('[','').replace(']','').strip()[:31]
        norm_name  = tab_info['norm']
        is_canopy  = tab_info['is_canopy']
        colors     = tab_info['colors']
        ws = wb.create_sheet(title=tab_label)

        # 데이터 조회 — 해당 모델 (캐노피형 포함, 기본 모델로 통합)
        # norm_name 예: '[줄즈]에어2' → base: '에어2'
        import re as _re2
        def extract_base(nm):
            """[브랜드]모델명 → 모델명만 추출"""
            m = _re2.match(r'^\[([^\]]+)\](.+)$', nm.strip())
            return m.group(2).strip() if m else nm.strip()

        base = extract_base(norm_name)
        rows_data = conn.execute("""
            SELECT real_seller, item_name, SUM(quantity) qty
            FROM sales_data
            WHERE item_name LIKE ? AND sale_date LIKE ? AND real_seller!=''
            GROUP BY real_seller, item_name
        """, (f"%{base}%", f"{year}%")).fetchall()

        def extract_color(iname):
            m = re.search(r'_([^_\(]+)', iname)
            c = m.group(1).strip() if m else '기본'
            return re.sub(r'\s*\([^)]*\)', '', c).strip()

        # 실제 데이터에서 색상 재추출 (순서 유지)
        real_colors = []
        seen_c = set()
        for r in rows_data:
            c = extract_color(r[1])
            if c not in seen_c:
                real_colors.append(c)
                seen_c.add(c)
        if not real_colors: real_colors = ['(데이터없음)']

        data_map = {}
        for r in rows_data:
            c2 = extract_color(r[1])
            k2 = (r[0], c2)
            data_map[k2] = data_map.get(k2, 0) + (r[2] or 0)

        n_color = len(real_colors)
        sum_col = 6 + n_color   # col6~(5+n_color) = 색상, col(6+n_color) = 합계

        # 행1: 타이틀
        last_col = get_column_letter(sum_col)
        ws.merge_cells(f"B1:{last_col}1")
        tc = ws.cell(row=1, column=2, value=f"거래처별 {tab_label} {mode_lbl}  ▶  {year}년  |  {now_str}")
        tc.font = Font(bold=True, size=12, name='맑은 고딕')
        tc.fill = WHT_FILL; tc.alignment = center
        ws.row_dimensions[1].height = 26; ws.row_dimensions[2].height = 6

        # 행3: 고정 헤더
        for ci, h in enumerate(['업체구분','거래처코드','거래처명','실적용거래처명'], 2):
            c3 = ws.cell(row=3, column=ci, value=h)
            c3.font = bold10(); c3.fill = HDR_FILL; c3.alignment = center; c3.border = bdr

        # 행3: 제품명 병합
        # 색상: 6열~(5+n_color)열, 합계: (6+n_color)열
        # 브랜드명 헤더 merge: F3 ~ (5+n_color)열
        if n_color > 1:
            ws.merge_cells(f"F3:{get_column_letter(5+n_color)}3")
        c3p = ws.cell(row=3, column=6, value=tab_label)
        c3p.font = bold10(); c3p.fill = SUM_FILL; c3p.alignment = center; c3p.border = bdr

        # 합계 헤더
        c3s = ws.cell(row=3, column=sum_col, value='합계')
        c3s.font = bold10(); c3s.fill = HDR_FILL; c3s.alignment = center; c3s.border = bdr

        # 행4: 색상 헤더
        for ci2, color in enumerate(real_colors, 6):
            c4 = ws.cell(row=4, column=ci2, value=color)
            c4.font = Font(bold=True, size=9, name='맑은 고딕')
            c4.fill = GRP_FILL; c4.alignment = center; c4.border = bdr
        ws.row_dimensions[3].height = 22; ws.row_dimensions[4].height = 18

        # 데이터 행
        ri = 5
        prev_grp = None
        color_totals = {c: 0 for c in real_colors}
        grand_total = 0

        for seller in all_sellers:
            grp  = seller_group(seller)
            info = seller_to_code.get(seller, {})
            code = info.get('code','')
            orig = info.get('orig_name', seller)

            c_grp = ws.cell(row=ri, column=2)
            if grp != prev_grp:
                c_grp.value = grp; c_grp.font = bold10(); prev_grp = grp
            c_grp.fill = GRP_FILL; c_grp.alignment = center; c_grp.border = bdr

            ws.cell(row=ri, column=3, value=code or '').font = norm9()
            ws.cell(row=ri, column=3).alignment = center; ws.cell(row=ri, column=3).border = bdr
            ws.cell(row=ri, column=4, value=orig).font = norm9()
            ws.cell(row=ri, column=4).alignment = left_a; ws.cell(row=ri, column=4).border = bdr
            ws.cell(row=ri, column=5, value=seller).font = norm9()
            ws.cell(row=ri, column=5).alignment = left_a; ws.cell(row=ri, column=5).border = bdr

            row_total = 0
            for ci3, color in enumerate(real_colors, 6):
                qty = data_map.get((seller, color), 0)
                cv = ws.cell(row=ri, column=ci3, value=qty if qty else None)
                cv.font = norm9(); cv.alignment = center; cv.border = bdr
                if qty:
                    cv.fill = HIT_FILL
                    color_totals[color] = color_totals.get(color, 0) + qty
                    row_total += qty

            cs = ws.cell(row=ri, column=sum_col, value=row_total if row_total else None)
            cs.font = Font(bold=True, size=9, name='맑은 고딕')
            cs.alignment = center; cs.border = bdr
            if row_total:
                cs.fill = SUM_FILL; grand_total += row_total
            ws.row_dimensions[ri].height = 15
            ri += 1

        # 합계 행
        for ci4 in range(2, sum_col+1):
            ct = ws.cell(row=ri, column=ci4)
            ct.fill = HDR_FILL; ct.border = bdr; ct.font = bold10(); ct.alignment = center
        ws.cell(row=ri, column=2).value = '총 합계'
        for ci5, color in enumerate(real_colors, 6):
            ws.cell(row=ri, column=ci5).value = color_totals.get(color, 0) or None
        ws.cell(row=ri, column=sum_col).value = grand_total or None
        ws.row_dimensions[ri].height = 20

        # 열 너비
        ws.column_dimensions['A'].width = 2
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 14
        ws.column_dimensions['D'].width = 24
        ws.column_dimensions['E'].width = 26
        for ci6 in range(6, 6+n_color):
            ws.column_dimensions[get_column_letter(ci6)].width = max(12, len(real_colors[ci6-6])+2)
        ws.column_dimensions[get_column_letter(sum_col)].width = 8
        ws.freeze_panes = 'B5'

    # 기초데이터(원본 엑셀) 시트 — 못 나오는 달은 원인과 함께 안내
    _restore_raw_data_sheets(wb, conn, year, None)

    conn.close()
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    mode_str  = '진열현황' if mode == 'display' else '판매현황'
    brand_str = brand_sel.replace(' ','_')
    fname = f"거래처별_{brand_str}_{mode_str}_{year}.xlsx"
    return send_file(buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=fname)


# ── 행사 및 진열 신청 API ──────────────────────────
# ── 행사/진열 신청 API (v2 — 기한 기반 점수) ────────────────────
@app.route("/api/display/campaigns")
@login_required
def api_display_campaigns():
    """캠페인 목록 + 업로드 이력"""
    conn = get_db()
    campaigns = [dict(r) for r in conn.execute(
        "SELECT * FROM display_campaign ORDER BY id DESC").fetchall()]
    for c in campaigns:
        c['uploads'] = [dict(r) for r in conn.execute(
            "SELECT * FROM display_upload WHERE campaign_id=? ORDER BY upload_seq",
            (c['id'],)).fetchall()]
        c['total_records'] = conn.execute(
            "SELECT COUNT(*) FROM display_record WHERE campaign_id=? AND has_display=1",
            (c['id'],)).fetchone()[0]
    conn.close()
    return jsonify(campaigns)

@app.route("/api/display/campaign/create", methods=["POST"])
@login_required
def api_display_campaign_create():
    """새 캠페인 생성 — product_name(제품명)을 캠페인당 고정값으로 저장해서
    업로드하는 엑셀의 시트명이 무엇이든(Sheet1 등) 항상 같은 제품으로 취급되도록 한다."""
    d = request.json or {}
    from datetime import datetime as dt2
    import re as _re_cc
    campaign_name = d.get('campaign_name','')
    product_name = (d.get('product_name') or '').strip()
    if not product_name:
        product_name = _re_cc.sub(r'\s*(진열|행사)?\s*신청.*$', '', campaign_name or '').strip() or campaign_name
    conn = get_db()
    conn.execute("""INSERT INTO display_campaign
        (campaign_name, brand, event_type, period_start, period_end,
         score_in_period, score_out_period, product_name, created_at)
        VALUES(?,?,?,?,?,?,?,?,?)""",
        (campaign_name, d.get('brand',''),
         d.get('event_type','display'),
         d.get('period_start',''), d.get('period_end',''),
         int(d.get('score_in_period', 5)), int(d.get('score_out_period', 2)),
         product_name,
         dt2.now().strftime('%Y-%m-%d %H:%M')))
    cid = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
    conn.commit(); conn.close()
    return jsonify({'ok': True, 'id': cid})

@app.route("/api/display/campaign/update", methods=["POST"])
@login_required
def api_display_campaign_update():
    """캠페인 기간/점수/제품명 수정"""
    d = request.json or {}
    conn = get_db()
    conn.execute("""UPDATE display_campaign SET
        campaign_name=?, period_start=?, period_end=?,
        score_in_period=?, score_out_period=?, product_name=?
        WHERE id=?""",
        (d.get('campaign_name',''), d.get('period_start',''), d.get('period_end',''),
         int(d.get('score_in_period',5)), int(d.get('score_out_period',2)),
         (d.get('product_name') or '').strip(), d.get('id')))
    conn.commit(); conn.close()
    return jsonify({'ok': True})

@app.route("/api/display/campaign/delete", methods=["POST"])
@login_required
def api_display_campaign_delete():
    cid = (request.json or {}).get('id')
    if not cid: return jsonify({'ok':False}), 400
    conn = get_db()
    conn.execute("DELETE FROM display_record WHERE campaign_id=?", (cid,))
    conn.execute("DELETE FROM display_upload WHERE campaign_id=?", (cid,))
    conn.execute("DELETE FROM display_campaign WHERE id=?", (cid,))
    conn.commit(); conn.close()
    return jsonify({'ok': True})

@app.route("/api/display/upload", methods=["POST"])
@login_required
def api_display_upload():
    """진열/행사 엑셀 업로드
    - 시트명 자동 파싱 → 연도/제품명 추출
    - 합계 컬럼 자동 감지 → 진열 여부 판단
    - 캠페인의 기한 내/외 기준으로 점수 자동 부여
    - 같은 캠페인+매장+제품 조합은 최초 진열 점수 유지 (누적)
    """
    from datetime import datetime as dt2
    import re as _re

    if 'file' not in request.files:
        return jsonify({'ok': False, 'msg': '파일 없음'}), 400

    campaign_id = request.form.get('campaign_id')
    if not campaign_id:
        return jsonify({'ok': False, 'msg': '캠페인을 선택해주세요'}), 400

    file = request.files['file']
    data = file.read()
    now_str = dt2.now().strftime('%Y-%m-%d %H:%M')
    today = dt2.now().strftime('%Y-%m-%d')

    conn = get_db()

    # 캠페인 정보 로드
    campaign = conn.execute(
        "SELECT * FROM display_campaign WHERE id=?", (campaign_id,)).fetchone()
    if not campaign:
        conn.close()
        return jsonify({'ok': False, 'msg': '캠페인 없음'}), 404
    campaign = dict(campaign)

    # 점수 결정 (기한 내 여부)
    p_start = campaign.get('period_start','')
    p_end   = campaign.get('period_end','')
    if p_start and p_end and p_start <= today <= p_end:
        base_score = campaign.get('score_in_period', 5)
        period_label = f"기한 내 ({p_start}~{p_end})"
    elif p_end and today > p_end:
        base_score = campaign.get('score_out_period', 2)
        period_label = f"기한 후 (+{base_score}점)"
    else:
        base_score = campaign.get('score_in_period', 5)
        period_label = "기한 내"

    # 이번 업로드 seq 계산
    upload_seq = (conn.execute(
        "SELECT MAX(upload_seq) FROM display_upload WHERE campaign_id=?",
        (campaign_id,)).fetchone()[0] or 0) + 1

    # 엑셀 파싱
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    except Exception as e:
        conn.close()
        return jsonify({'ok': False, 'msg': f'엑셀 파싱 실패: {e}'}), 500

    # real_seller 매핑
    # 실적용거래처명 컬럼을 그대로 사용 — 언더바만 공백으로 변환
    # 링크맘 공백 정규화 매핑 (공백 있는 버전 → 공백 없는 버전)
    LINKMOM_NORM = {
        '링크맘 경기 광주점':   '링크맘 경기광주점',
        '링크맘 대구 달성점':   '링크맘 대구달성점',
        '링크맘 대구 성서점':   '링크맘 대구성서점',
        '링크맘 대구 수성점':   '링크맘 대구수성점',
        '링크맘 파주 직영점':   '링크맘 파주직영점',
        '링크맘 의정부 민락점': '링크맘 의정부민락점',
        '링크맘 의정부 직영점': '링크맘 의정부직영점',
    }

    def clean_seller_name(raw):
        if not raw: return ''
        s = str(raw).strip()
        s = s.replace('_', ' ').strip()
        if s in ('합계', '총 합계', '총합계', '소계', ''): return ''
        # 링크맘 공백 정규화
        s = LINKMOM_NORM.get(s, s)
        return s

    total_inserted = 0
    total_updated  = 0
    sheet_results  = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        raw_rows = list(ws.iter_rows(values_only=True))

        # 시트명에서 제품명 추출: "2026_벨릭스" → "벨릭스"
        sheet_clean = _re.sub(r'^20\d{2}_', '', sheet_name).strip()
        # 행사 시트 판별
        is_event_sheet = '행사' in sheet_clean
        actual_type = 'event' if is_event_sheet else 'display'

        # 헤더 행 찾기 (업체구분/거래처코드 등 포함된 행)
        header_row_idx = None
        for i, row in enumerate(raw_rows[:8]):
            vals = [str(c).strip() for c in row if c is not None]
            if any(k in vals for k in ['업체구분','거래처코드','거래처명']):
                header_row_idx = i
                break

        if header_row_idx is None:
            sheet_results.append({'sheet': sheet_name, 'product': sheet_clean, 'inserted': 0, 'skipped': 0, 'msg': '헤더 없음'})
            continue

        headers = [str(c or '').strip() for c in raw_rows[header_row_idx]]

        # 색상 헤더 행 (헤더 바로 다음 줄에 색상명이 있는 구조) — Sheet1 대체 탐색에도 사용하므로 먼저 확보
        color_row_idx = header_row_idx + 1
        color_headers = []
        if color_row_idx < len(raw_rows):
            color_headers = [str(c or '').strip() for c in raw_rows[color_row_idx]]

        # "Sheet1" 같은 일반 시트명이면, 헤더 행 → 색상 헤더 행 → 캠페인명 순으로 실제 제품명을 탐색
        JUNK_HEADER_VALS = ('업체구분','거래처코드','거래처명','실적용거래처명','합계','No','번호','')
        if _re.match(r'^(sheet|시트)\s*\d*$', sheet_clean, _re.IGNORECASE):
            found = ''
            for h in headers:
                if h and h.strip() not in JUNK_HEADER_VALS:
                    found = h.strip(); break
            if not found:
                for h in color_headers:
                    if h and h.strip() not in JUNK_HEADER_VALS and h.strip() not in ('합계','총합계'):
                        found = h.strip(); break
            if not found:
                # 최종 fallback: 캠페인명(브랜드 제외한 순수 이름)을 제품명으로 사용
                camp_name_clean = _re.sub(r'\s*(진열|행사)?\s*신청.*$', '', campaign.get('campaign_name','') or '').strip()
                found = camp_name_clean or campaign.get('brand','') or f"제품_{sheet_name}"
            sheet_clean = found

        # 수정5: 캠페인은 하나의 제품(product_name)으로 고정 관리 — 시트명이 무엇이었든(Sheet1 등)
        # 이 캠페인에 올리는 모든 업로드는 항상 같은 제품 하나로 귀속시켜서 중복 제품 생성을 원천 차단한다.
        campaign_product = (campaign.get('product_name') or '').strip()
        if campaign_product:
            sheet_clean = campaign_product

        # 컬럼 인덱스 파악
        def find_col(keys, hdrs):
            for k in keys:
                for i, h in enumerate(hdrs):
                    if k == h.strip(): return i
            return -1

        NAME_IDX  = find_col(['실적용거래처명','거래처명'], headers)
        CODE_IDX  = find_col(['거래처코드'], headers)
        SUM_IDX   = find_col(['합계'], headers)

        if NAME_IDX == -1: NAME_IDX = 3   # 기본값
        if SUM_IDX  == -1: SUM_IDX  = len(headers)-2

        # 색상 컬럼 범위: NAME_IDX+1 ~ SUM_IDX-1 (색상명이 있는 컬럼만)
        color_cols = []
        for ci in range(NAME_IDX + 1, SUM_IDX):
            cname = color_headers[ci] if ci < len(color_headers) else ''
            if cname and cname not in ('합계','총합계'):
                color_cols.append((ci, cname))

        # 업로드 이력 저장 — sheet_name이 달라도 같은 product_name(제품)이면 갱신 (Sheet1, 진열현황 등 중복 방지)
        existing_upload = conn.execute(
            "SELECT id FROM display_upload WHERE campaign_id=? AND product_name=?",
            (campaign_id, sheet_clean)).fetchone()
        if existing_upload:
            upload_id = existing_upload[0]
            conn.execute("UPDATE display_upload SET sheet_name=?,upload_seq=?,upload_date=?,upload_at=? WHERE id=?",
                (sheet_name, upload_seq, today, now_str, upload_id))
        else:
            conn.execute("""INSERT INTO display_upload
                (campaign_id, sheet_name, product_name, upload_seq, upload_date, upload_at)
                VALUES(?,?,?,?,?,?)""",
                (campaign_id, sheet_name, sheet_clean, upload_seq, today, now_str))
            upload_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]

        # 데이터 행 처리 (헤더 아래 1줄은 색상 행일 수 있으므로 스킵)
        data_start = header_row_idx + 2
        inserted = skipped = 0

        for row in raw_rows[data_start:]:
            if not any(row): continue

            # 매장명
            raw_name = row[NAME_IDX] if NAME_IDX < len(row) else None
            if not raw_name or str(raw_name).strip() in ('', '합계', '총 합계', '소계'): continue

            # 합계
            raw_sum = row[SUM_IDX] if SUM_IDX < len(row) else 0
            try:
                qty = int(float(str(raw_sum or 0).replace(',','')))
            except:
                qty = 0

            # 색상별 수량 추출 (스누즈2 등 색상별 진열현황 표시용)
            color_qty = {}
            for ci, cname in color_cols:
                if ci < len(row) and row[ci]:
                    try:
                        cv = int(float(str(row[ci]).replace(',','')))
                        if cv > 0: color_qty[cname] = cv
                    except: pass
            color_json = json.dumps(color_qty, ensure_ascii=False) if color_qty else ''

            has_display = 1 if qty > 0 else 0
            seller = clean_seller_name(raw_name)
            if not seller: continue

            # 누적 처리: 이미 has_display=1 기록이 있으면 점수 유지 (덮어쓰지 않음)
            existing = conn.execute("""SELECT id, has_display, score, is_manual FROM display_record
                WHERE campaign_id=? AND seller_name=? AND product_name=?""",
                (campaign_id, seller, sheet_clean)).fetchone()

            if existing:
                ex_id, ex_has, ex_score, ex_manual = existing
                if ex_manual:
                    skipped += 1  # 수동 수정된 건 건드리지 않음
                    continue
                if ex_has == 1 and has_display == 0:
                    skipped += 1  # 이미 진열 완료인데 이번에 0이면 유지
                    continue
                if ex_has == 0 and has_display == 1:
                    # 이번에 처음 진열 확인 → 점수 부여 + 신청일 기록 (기존 신청일 없을 때만)
                    conn.execute("""UPDATE display_record SET
                        has_display=1, quantity=?, score=?, upload_id=?, upload_date=?, updated_at=?, color_detail=?,
                        applied_date=CASE WHEN applied_date='' OR applied_date IS NULL THEN ? ELSE applied_date END
                        WHERE id=?""",
                        (qty, base_score, upload_id, today, now_str, color_json, today, ex_id))
                    total_updated += 1
                else:
                    # 수량만 업데이트 (신청일 등 다른 정보는 건드리지 않음)
                    conn.execute("UPDATE display_record SET quantity=?,updated_at=?,color_detail=? WHERE id=?",
                        (qty, now_str, color_json, ex_id))
                    skipped += 1
            else:
                # 신규 등록 — 진열 확인된 경우에만 신청일 기록
                code = str(row[CODE_IDX]).strip() if CODE_IDX >= 0 and CODE_IDX < len(row) and row[CODE_IDX] else ''
                conn.execute("""INSERT INTO display_record
                    (campaign_id, upload_id, seller_name, seller_code, product_name,
                     quantity, has_display, score, upload_date, updated_at, color_detail, applied_date)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (campaign_id, upload_id, seller, code, sheet_clean,
                     qty, has_display,
                     base_score if has_display else 0,
                     today, now_str, color_json,
                     today if has_display else ''))
                inserted += 1

        total_inserted += inserted
        sheet_results.append({
            'sheet': sheet_name, 'product': sheet_clean,
            'inserted': inserted, 'updated': total_updated,
            'skipped': skipped, 'type': actual_type
        })

    conn.commit(); conn.close()
    return jsonify({
        'ok': True, 'campaign_id': campaign_id,
        'upload_seq': upload_seq,
        'base_score': base_score, 'period_label': period_label,
        'total_inserted': total_inserted,
        'sheets': sheet_results
    })


@app.route("/api/display/scores")
@login_required
def api_display_scores():
    """캠페인별 매장 점수 집계"""
    campaign_id = request.args.get('campaign_id')
    year = request.args.get('year', str(datetime.now().year))
    conn = get_db()

    # 업체구분 정렬 헬퍼
    GROUP_ORDER = ['베이비하우스', '링크맘', '베이비파크', '베이비세븐', '베이비스토리', '베이비스토어']
    def seller_group_key(name):
        for i, g in enumerate(GROUP_ORDER):
            if g in name: return (i, name)
        return (len(GROUP_ORDER), name)

    # 판매처 관리(branches)에서 담당자 매핑 — name 정확 일치 + 공백 제거 매칭
    branch_managers = {}
    try:
        for r in conn.execute("SELECT name, manager FROM branches WHERE manager IS NOT NULL AND manager!=''").fetchall():
            branch_managers[r[0]] = r[1]
    except Exception:
        pass
    branch_managers_nospace = {k.replace(' ',''): v for k, v in branch_managers.items()}

    def get_manager(seller_name):
        if seller_name in branch_managers:
            return branch_managers[seller_name]
        ns = seller_name.replace(' ', '')
        if ns in branch_managers_nospace:
            return branch_managers_nospace[ns]
        return ''

    if campaign_id:
        # 특정 캠페인 점수 — id 포함, color_detail/visit_done/call_done/note/applied_date 추가
        records = [dict(r) for r in conn.execute("""
            SELECT id, seller_name, product_name, has_display, quantity, score, is_manual, upload_date,
                   color_detail, visit_done, call_done, note, applied_date
            FROM display_record WHERE campaign_id=? ORDER BY seller_name, product_name
        """, (campaign_id,)).fetchall()]
    else:
        # 전체 캠페인 합산
        # 수정3: 같은 매장이 같은 제품(product_name)으로 여러 캠페인에 중복 기록되어 있으면
        # 점수를 더하지 않고 "더 높은 점수" 하나만 채택 (이미 참여한 매장이 재업로드로 중복 집계되는 것 방지)
        records = [dict(r) for r in conn.execute("""
            WITH best_per_product AS (
                SELECT dr.seller_name, dr.product_name,
                       MAX(dr.score) AS best_score,
                       (SELECT dc2.campaign_name FROM display_record dr2
                        JOIN display_campaign dc2 ON dr2.campaign_id=dc2.id
                        WHERE dr2.seller_name=dr.seller_name AND dr2.product_name=dr.product_name
                              AND dr2.has_display=1
                        ORDER BY dr2.score DESC LIMIT 1) AS best_campaign_name,
                       MAX(dr.has_display) AS has_display
                FROM display_record dr
                WHERE dr.has_display=1
                GROUP BY dr.seller_name, dr.product_name
            )
            SELECT seller_name,
                   SUM(best_score) total_score,
                   COUNT(*) display_cnt,
                   GROUP_CONCAT(best_campaign_name || '§' || product_name || '§' || best_score, '|') detail_raw
            FROM best_per_product
            GROUP BY seller_name ORDER BY total_score DESC
        """).fetchall()]

    # 판매 데이터 — 연매출 조회용 (실적용거래처명 → real_seller 매핑 포함)
    sales_map = {}
    # 직접 매칭
    for r in conn.execute(f"SELECT real_seller, SUM(total) FROM sales_data WHERE sale_date LIKE '{year}%' AND real_seller!='' GROUP BY real_seller").fetchall():
        sales_map[r[0]] = r[1]
    # 공백 제거 매칭 (링크맘 대구 성서점 vs 링크맘 대구성서점)
    sales_map_nospace = {k.replace(' ',''): v for k, v in sales_map.items()}

    def get_sales(seller_name):
        v = sales_map.get(seller_name, 0)
        if not v:
            v = sales_map_nospace.get(seller_name.replace(' ',''), 0)
        return v or 0

    all_sellers = [r[0] for r in conn.execute(
        f"SELECT DISTINCT real_seller FROM sales_data WHERE real_seller!='' AND sale_date LIKE '{year}%' ORDER BY real_seller"
    ).fetchall()]
    conn.close()

    if campaign_id:
        # 캠페인별 상세: 매장 × 제품 형태, 업체구분 순서로 정렬
        seller_map = {}
        for r in records:
            s = r['seller_name']
            if s not in seller_map: seller_map[s] = {'products': [], 'total_score': 0, 'total_qty': 0}
            # color_detail JSON 파싱
            try:
                r['color_detail_parsed'] = json.loads(r.get('color_detail') or '{}')
            except Exception:
                r['color_detail_parsed'] = {}
            seller_map[s]['products'].append(r)
            seller_map[s]['total_score'] += r['score'] or 0
            seller_map[s]['total_qty']   += r['quantity'] or 0

        # 진열 레코드에 있는 매장만 사용 (판매 데이터와 무관)
        # 업체구분 순서로 정렬

        result = [{'seller_name':s, **v, 'year_sales': get_sales(s), 'manager': get_manager(s)}
                  for s,v in seller_map.items()]
        # 업체구분 정렬
        result.sort(key=lambda x: (seller_group_key(x['seller_name'])[0],
                                   x['seller_name']))
        return jsonify(result)
    else:
        # 전체 합산: 진열 기록 있는 매장 + 판매 데이터 매장 포함
        all_display_sellers = {r['seller_name'] for r in records}
        merged_sellers = sorted(
            set(all_sellers) | all_display_sellers,
            key=lambda s: (seller_group_key(s)[0], s)
        )
        score_map = {r['seller_name']: r for r in records}
        result = []
        for s in merged_sellers:
            info = score_map.get(s, {})
            detail_raw = info.get('detail_raw','')
            detail_items = []
            if detail_raw:
                for part in detail_raw.split('|'):
                    parts = part.split('§')
                    if len(parts) >= 3:
                        try:
                            camp, prod, sc = parts[0], parts[1], parts[2]
                            detail_items.append({'campaign':camp, 'product':prod, 'score':int(sc)})
                        except: pass
                    elif len(parts) == 2:
                        try:
                            detail_items.append({'campaign': parts[0], 'product': '', 'score': int(parts[1])})
                        except: pass
            result.append({
                'seller_name':  s,
                'total_score':  info.get('total_score', 0) or 0,
                'display_cnt':  info.get('display_cnt', 0) or 0,
                'detail_items': detail_items,
                'year_sales':   get_sales(s),
                'manager':      get_manager(s),
            })

        # 동점 순위 계산 (dense rank — 동점 같은 순위, 다음 점수는 다음 순위)
        result.sort(key=lambda x: -x['total_score'])
        rank = 0; prev_score = None
        for r in result:
            sc = r['total_score']
            if sc != prev_score:
                rank += 1
                prev_score = sc
            r['rank'] = rank

        # A/B/C/D 등급 — 순위 기준
        for r in result:
            rk = r['rank']
            r['grade'] = 'A' if rk <= 25 else 'B' if rk <= 50 else 'C' if rk <= 75 else 'D' if rk <= 100 else 'E'

        return jsonify(result)


@app.route("/api/display/record/update", methods=["POST"])
@login_required
def api_display_record_update():
    """수동 점수/메모 수정 — id 직접 또는 updates 배열"""
    d = request.json or {}
    conn = get_db()
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    updated = 0

    # 단일 id 방식
    rid = d.get('id')
    if rid:
        conn.execute("""UPDATE display_record SET score=?,has_display=?,memo=?,is_manual=1,updated_at=?
            WHERE id=?""",
            (int(d.get('score',0)), int(d.get('has_display',0)), d.get('memo',''), now, rid))
        updated = conn.execute("SELECT changes()").fetchone()[0]

    # 배열 방식 (여러 레코드 한번에)
    for item in d.get('updates', []):
        item_rid = item.get('id')
        if item_rid:
            conn.execute("""UPDATE display_record SET score=?,has_display=?,memo=?,is_manual=1,updated_at=?
                WHERE id=?""",
                (int(item.get('score',0)), int(item.get('has_display',0)), item.get('memo',''), now, item_rid))
            updated += 1

    conn.commit(); conn.close()
    return jsonify({'ok': True, 'updated': updated})


@app.route("/api/display/record/followup", methods=["POST"])
@login_required
def api_display_record_followup():
    """방문/전화 체크 및 비고 업데이트 (점수와 무관, 가벼운 토글)"""
    d = request.json or {}
    rid = d.get('id')
    if not rid:
        return jsonify({'ok': False, 'msg': 'id 필요'}), 400
    conn = get_db()
    now = datetime.now().strftime('%Y-%m-%d %H:%M')
    fields, params = [], []
    if 'visit_done' in d:
        fields.append('visit_done=?'); params.append(int(d['visit_done']))
    if 'call_done' in d:
        fields.append('call_done=?'); params.append(int(d['call_done']))
    if 'note' in d:
        fields.append('note=?'); params.append(d['note'])
    if not fields:
        conn.close()
        return jsonify({'ok': False, 'msg': '변경할 필드 없음'}), 400
    fields.append('updated_at=?'); params.append(now)
    params.append(rid)
    conn.execute(f"UPDATE display_record SET {','.join(fields)} WHERE id=?", params)
    conn.commit(); conn.close()
    return jsonify({'ok': True})


@app.route("/api/display/export/ranking")
@login_required
def api_display_export_ranking():
    """전체 합산 랭킹 엑셀 — 순위 없는 매장 포함, 흰 배경, 쉼표 숫자"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    year = request.args.get('year', str(datetime.now().year))

    conn = get_db()
    # 수정3: 점수 있는 매장 — 같은 제품에 중복 참여 기록이 있으면 더 높은 점수만 채택 (합산 아님)
    records = [dict(r) for r in conn.execute("""
        WITH best_per_product AS (
            SELECT dr.seller_name, dr.product_name,
                   MAX(dr.score) AS best_score,
                   (SELECT dc2.campaign_name FROM display_record dr2
                    JOIN display_campaign dc2 ON dr2.campaign_id=dc2.id
                    WHERE dr2.seller_name=dr.seller_name AND dr2.product_name=dr.product_name
                          AND dr2.has_display=1
                    ORDER BY dr2.score DESC LIMIT 1) AS best_campaign_name
            FROM display_record dr
            WHERE dr.has_display=1
            GROUP BY dr.seller_name, dr.product_name
        )
        SELECT seller_name, SUM(best_score) total_score,
               COUNT(*) display_cnt,
               GROUP_CONCAT(best_campaign_name || '|' || product_name || '|' || best_score, '§') detail_raw
        FROM best_per_product
        GROUP BY seller_name ORDER BY total_score DESC
    """).fetchall()]
    # 점수 없는 매장 (진열 기록 있는 모든 매장)
    all_record_sellers = {r['seller_name'] for r in records}
    no_score = [dict(r) for r in conn.execute("""
        SELECT DISTINCT seller_name FROM display_record WHERE has_display=0
    """).fetchall() if r['seller_name'] not in all_record_sellers]

    sales_map = {r[0]:r[1] for r in conn.execute(
        f"SELECT real_seller, SUM(total) FROM sales_data WHERE sale_date LIKE '{year}%' AND real_seller!='' GROUP BY real_seller"
    ).fetchall()}
    # 공백 제거 매칭
    sales_nospace = {k.replace(' ',''):v for k,v in sales_map.items()}
    def get_sales(s):
        return sales_map.get(s, sales_nospace.get(s.replace(' ',''), 0)) or 0

    conn.close()

    # 동점 순위 (dense rank)
    rank_val = 0; prev_sc = None
    for r in records:
        sc = r.get('total_score',0) or 0
        if sc != prev_sc: rank_val += 1; prev_sc = sc
        r['rank'] = rank_val
        r['grade'] = 'A' if rank_val<=25 else 'B' if rank_val<=50 else 'C' if rank_val<=75 else 'D' if rank_val<=100 else 'E'

    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '전체합산랭킹'

    def mf(hex_): return PatternFill("solid", fgColor=hex_)
    thin = Side(style='thin', color='E5E7EB')
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr  = Alignment(horizontal='center', vertical='center')
    left = Alignment(horizontal='left', vertical='center')
    right_a = Alignment(horizontal='right', vertical='center')
    GRADE_COLOR = {'A':'EFF6FF','B':'F0FDF4','C':'FFFBEB','D':'F9FAFB'}

    # A열은 여백(spacer)로 비워두고 B열부터 시작 — 심플하고 깔끔한 레이아웃
    ws.column_dimensions['A'].width = 2

    ws.merge_cells('B1:H1')
    c = ws.cell(row=1,column=2,value=f'행사 및 진열 신청 전체 합산 랭킹 ({year}년)')
    c.font=Font(bold=True,size=13,name='맑은 고딕',color='1F2937'); c.fill=mf('FFFFFF'); c.alignment=ctr
    ws.row_dimensions[1].height=28

    hdrs = ['순위','등급','매장명','누적 점수','참여 수','참여 행사/진열 내역','연매출']
    widths = [8, 8, 26, 12, 10, 55, 18]
    for ci,(h,w) in enumerate(zip(hdrs,widths),2):
        c = ws.cell(row=2,column=ci,value=h)
        c.font=Font(bold=True,size=10,name='맑은 고딕',color='374151'); c.fill=mf('F3F4F6'); c.border=bdr; c.alignment=ctr
        ws.column_dimensions[get_column_letter(ci)].width=w
    ws.row_dimensions[2].height=20

    ri = 3
    for r in records:
        grade = r.get('grade','E'); score = r.get('total_score',0) or 0
        # 수정1: 점수 표시 없이 참여한 행사/진열명만 리스트로 (누적점수·참여수는 별도 컬럼으로 이미 구분)
        camp_names = []
        for item in (r.get('detail_raw','') or '').split('§'):
            if item.count('|') >= 2:
                try:
                    camp, prod, sc = item.split('|', 2)
                    camp_names.append(camp.strip())
                except: pass
            elif '|' in item:
                try:
                    prod, sc = item.split('|', 1)
                    camp_names.append(prod.strip())
                except: pass
        # 중복 제거 (순서 유지)
        seen = set(); unique_names = []
        for n in camp_names:
            if n not in seen:
                seen.add(n); unique_names.append(n)
        row_fill = mf(GRADE_COLOR.get(grade,'FFFFFF'))
        sales_val = get_sales(r['seller_name'])
        vals = [r.get('rank',''), grade, r['seller_name'], score,
                r.get('display_cnt',0), ' / '.join(unique_names[:6]), sales_val]
        for ci,v in enumerate(vals,2):
            c=ws.cell(row=ri,column=ci,value=v)
            c.font=Font(size=9,name='맑은 고딕',color='1F2937'); c.border=bdr
            c.alignment=ctr if ci not in (4,7) else left
            if grade in GRADE_COLOR and score>0: c.fill=row_fill
            if ci==8:
                c.number_format='#,##0'; c.alignment=right_a
        ws.row_dimensions[ri].height=15; ri+=1

    # 점수 없는 매장도 포함 (구분선 추가)
    if no_score:
        c = ws.cell(row=ri,column=2,value='— 미참여 매장 —')
        ws.merge_cells(f'B{ri}:H{ri}')
        c.font=Font(size=9,name='맑은 고딕',color='9CA3AF',italic=True)
        c.fill=mf('F9FAFB'); c.alignment=ctr
        ws.row_dimensions[ri].height=13; ri+=1
        for r in no_score:
            seller = r['seller_name']
            for ci,v in enumerate(['—', '—', seller, 0, 0, '미참여', get_sales(seller)],2):
                c=ws.cell(row=ri,column=ci,value=v)
                c.font=Font(size=9,name='맑은 고딕',color='9CA3AF'); c.border=bdr
                c.alignment=ctr if ci!=4 else left
                if ci==8: c.number_format='#,##0'; c.alignment=right_a
            ws.row_dimensions[ri].height=14; ri+=1

    ws.freeze_panes='B3'
    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=f'행사진열_전체랭킹_{year}.xlsx')


@app.route("/api/display/campaign/<int:campaign_id>/fix-product-names", methods=["POST"])
@login_required
def api_display_fix_product_names(campaign_id):
    """캠페인 내에서 'Sheet1' 같은 일반 시트명으로 잘못 저장된 제품명을
    올바른 제품명(캠페인 고정 제품명) 하나로 병합 정리. 수량은 합산하지 않고
    가장 최근에 업로드된 값으로 덮어써서 항상 최신 엑셀 수량과 일치시킨다."""
    import re as _re_fix

    conn = get_db()
    campaign = conn.execute("SELECT * FROM display_campaign WHERE id=?", (campaign_id,)).fetchone()
    if not campaign:
        conn.close()
        return jsonify({'ok': False, 'msg': '캠페인을 찾을 수 없습니다'}), 404
    campaign = dict(campaign)

    all_products = [r[0] for r in conn.execute(
        "SELECT DISTINCT product_name FROM display_upload WHERE campaign_id=?", (campaign_id,)).fetchall()]

    if len(all_products) <= 1:
        # 이미 단일 제품 — 캠페인 고정 제품명만 없으면 채워둔다
        if not (campaign.get('product_name') or '').strip() and all_products:
            conn.execute("UPDATE display_campaign SET product_name=? WHERE id=?", (all_products[0], campaign_id))
            conn.commit()
        conn.close()
        return jsonify({'ok': True, 'merged': 0, 'msg': '정리할 항목이 없습니다'})

    JUNK_PATTERN = _re_fix.compile(r'^(sheet|시트)\s*\d*$', _re_fix.IGNORECASE)
    junk_products = [p for p in all_products if JUNK_PATTERN.match(p or '')]
    normal_products = [p for p in all_products if not JUNK_PATTERN.match(p or '')]

    # 병합 대상 결정: 캠페인 고정 제품명 > 정상 제품명 1개 > 캠페인명에서 파생
    target_name = (campaign.get('product_name') or '').strip()
    if not target_name:
        if len(normal_products) == 1:
            target_name = normal_products[0]
        elif normal_products:
            # 정상 제품명이 여러 개면 가장 최근에 업로드된 것을 기준으로 삼는다
            latest = conn.execute("""SELECT product_name FROM display_upload
                WHERE campaign_id=? AND product_name IN ({}) ORDER BY upload_at DESC LIMIT 1""".format(
                ','.join('?'*len(normal_products))), [campaign_id]+normal_products).fetchone()
            target_name = latest[0] if latest else normal_products[0]
        else:
            camp_name_clean = _re_fix.sub(r'\s*(진열|행사)?\s*신청.*$', '', campaign.get('campaign_name','') or '').strip()
            target_name = camp_name_clean or campaign.get('brand','') or '통합제품'

    # 캠페인 제품명 고정 — 이후 업로드는 자동으로 이 이름 하나로 귀속됨
    conn.execute("UPDATE display_campaign SET product_name=? WHERE id=?", (target_name, campaign_id))

    junk_to_merge = [p for p in all_products if p != target_name]

    # 각 제품명 그룹의 가장 최근 업로드 시각 — 최신 값이 최종 수량으로 채택되도록
    upload_time = {}
    for p in all_products:
        r = conn.execute("SELECT MAX(upload_at) FROM display_upload WHERE campaign_id=? AND product_name=?",
                          (campaign_id, p)).fetchone()
        upload_time[p] = r[0] or ''

    merged_count = 0
    for junk in junk_to_merge:
        junk_records = conn.execute(
            "SELECT id, seller_name, has_display, quantity, score, color_detail, applied_date FROM display_record "
            "WHERE campaign_id=? AND product_name=?", (campaign_id, junk)).fetchall()
        junk_is_newer = upload_time.get(junk, '') >= upload_time.get(target_name, '')
        for jr in junk_records:
            jr_id, seller, has_d, qty, score, color_detail, applied = jr
            existing = conn.execute(
                "SELECT id, has_display, quantity, score, applied_date FROM display_record "
                "WHERE campaign_id=? AND seller_name=? AND product_name=?",
                (campaign_id, seller, target_name)).fetchone()
            if existing:
                ex_id, ex_has, ex_qty, ex_score, ex_applied = existing
                # 수정5: 합산하지 않고, 더 최근에 업로드된 값으로 교체(최신 엑셀 수량과 일치시킴)
                if junk_is_newer:
                    new_qty, new_has, new_score = qty or 0, has_d or 0, score or 0
                else:
                    new_qty, new_has, new_score = ex_qty or 0, ex_has or 0, ex_score or 0
                new_applied = ex_applied or applied
                conn.execute("UPDATE display_record SET has_display=?, quantity=?, score=?, applied_date=? WHERE id=?",
                             (new_has, new_qty, new_score, new_applied, ex_id))
                conn.execute("DELETE FROM display_record WHERE id=?", (jr_id,))
            else:
                conn.execute("UPDATE display_record SET product_name=? WHERE id=?", (target_name, jr_id))
            merged_count += 1

        # display_upload 정리 — junk 업로드 이력을 target으로 통합(중복이면 삭제)
        junk_uploads = conn.execute(
            "SELECT id FROM display_upload WHERE campaign_id=? AND product_name=?", (campaign_id, junk)).fetchall()
        target_upload = conn.execute(
            "SELECT id FROM display_upload WHERE campaign_id=? AND product_name=?", (campaign_id, target_name)).fetchone()
        for ju in junk_uploads:
            if target_upload:
                conn.execute("DELETE FROM display_upload WHERE id=?", (ju[0],))
            else:
                conn.execute("UPDATE display_upload SET product_name=? WHERE id=?", (target_name, ju[0]))

    conn.commit(); conn.close()
    return jsonify({'ok': True, 'merged': merged_count, 'target_name': target_name,
                     'cleaned_products': junk_to_merge})


@app.route("/api/display/export/campaign")
@login_required
def api_display_export_campaign():
    """특정 캠페인 매장별 발주 현황 엑셀 다운로드 — 참고 양식처럼 제품명 아래에 색상별 컬럼을 나눠서 표시
    (예: '루프트' 헤더 아래 단델리온골드/스톤블랙/카모그린 서브컬럼으로 숫자만 깔끔하게 분류)"""
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    campaign_id = request.args.get('campaign_id')
    year = request.args.get('year', str(datetime.now().year))
    if not campaign_id:
        return jsonify({'ok':False,'msg':'campaign_id 필요'}), 400

    conn = get_db()
    camp_row = conn.execute("SELECT * FROM display_campaign WHERE id=?", (campaign_id,)).fetchone()
    campaign = dict(camp_row) if camp_row else {}
    records = [dict(r) for r in conn.execute("""
        SELECT seller_name, product_name, has_display, quantity, score, upload_date,
               color_detail, visit_done, call_done, note
        FROM display_record WHERE campaign_id=? ORDER BY seller_name, product_name
    """, (campaign_id,)).fetchall()]
    products = [r[0] for r in conn.execute(
        "SELECT DISTINCT product_name FROM display_upload WHERE campaign_id=? ORDER BY upload_seq", (campaign_id,)).fetchall()]

    # 판매처 관리(branches)에서 담당자 매핑
    branch_managers = {}
    try:
        for r in conn.execute("SELECT name, manager FROM branches WHERE manager IS NOT NULL AND manager!=''").fetchall():
            branch_managers[r[0]] = r[1]
    except Exception:
        pass
    branch_managers_nospace = {k.replace(' ',''): v for k, v in branch_managers.items()}
    def get_manager(s):
        return branch_managers.get(s, branch_managers_nospace.get(s.replace(' ',''), ''))

    conn.close()

    camp_name = campaign.get('campaign_name','캠페인')
    score_in  = campaign.get('score_in_period',5)
    wb = openpyxl.Workbook(); ws = wb.active
    ws.title = (camp_name[:28] + f'+{score_in}pt')[:31]

    # ── 절제된 컬러 팔레트 (보고용) ──────────────
    def mf(hex_): return PatternFill("solid", fgColor=hex_)
    NAVY    = '1F2937'   # 헤더 타이틀 (진한 회색-네이비, 과하지 않게)
    LGRAY   = 'F3F4F6'   # 그룹 구분 행
    HGRAY   = 'E5E7EB'   # 헤더 배경
    BORDERC = 'D1D5DB'
    thin=Side(style='thin',color=BORDERC); bdr=Border(left=thin,right=thin,top=thin,bottom=thin)
    ctr=Alignment(horizontal='center',vertical='center')
    left=Alignment(horizontal='left',vertical='center')
    FNAME='맑은 고딕'

    # 매장별 집계 (+ 각 제품별로 실제 등장한 색상 목록 수집 — 참고 양식처럼 색상별 서브컬럼 구성)
    seller_map={}
    product_colors = {p: [] for p in products}  # product -> [color1, color2, ...] (첫 등장 순서 유지)
    for r in records:
        s=r['seller_name']
        if s not in seller_map: seller_map[s]={'prods':{},'total_qty':0}
        try:
            r['color_detail_parsed'] = json.loads(r.get('color_detail') or '{}')
        except Exception:
            r['color_detail_parsed'] = {}
        seller_map[s]['prods'][r['product_name']]=r
        seller_map[s]['total_qty']+=r['quantity'] or 0
        for cname in r['color_detail_parsed'].keys():
            if cname not in product_colors.setdefault(r['product_name'], []):
                product_colors[r['product_name']].append(cname)

    # 수정: 전체 매장 = 업로드된(엑셀에 있는) 매장 수만 기준
    total_seller_cnt  = len(seller_map)
    participating_cnt = sum(1 for v in seller_map.values() if v['total_qty']>0)
    total_qty_sum     = sum(v['total_qty'] for v in seller_map.values())

    # ── 컬럼 레이아웃 계산: 색상이 있는 제품은 색상 수만큼 서브컬럼, 없으면 단일 컬럼 ──
    EXTRA_COLS = ['발주 수량','방문 및 설명\n(1차)','미신청 후 전화\n(2차)','비고']
    ws.column_dimensions['A'].width = 2
    COL0 = 2  # 실제 컨텐츠 시작 컬럼(B)

    product_col_span = {}  # product -> 컬럼 수 (색상 있으면 색상 개수, 없으면 1)
    for p in products:
        product_col_span[p] = len(product_colors.get(p) or []) or 1
    products_total_cols = sum(product_col_span.values())
    col_count = COL0 - 1 + 3 + products_total_cols + len(EXTRA_COLS)

    # ── 상단 타이틀 + KPI (절제된 색상) ─────────
    ws.merge_cells(f'B1:{get_column_letter(col_count)}1')
    kpi_text = f"{camp_name} ({year}년)   ·   전체 {total_seller_cnt}개 매장 중 {participating_cnt}개 매장 진열 신청   ·   총 발주수량 {total_qty_sum:,}개"
    c=ws.cell(row=1,column=COL0,value=kpi_text)
    c.font=Font(bold=True,size=12,name=FNAME,color='FFFFFF'); c.fill=mf(NAVY); c.alignment=ctr
    ws.row_dimensions[1].height=28

    period=f"기한: {campaign.get('period_start','')} ~ {campaign.get('period_end','')}"
    ws.merge_cells(f'B2:{get_column_letter(col_count)}2')
    c=ws.cell(row=2,column=COL0,value=period); c.font=Font(size=9,name=FNAME,color='6B7280'); c.alignment=left
    ws.row_dimensions[2].height=16

    # ── 헤더 (2행 구조: 3행=구분/매장명/담당자/제품명(색상 있으면 병합)/기타, 4행=색상 서브헤더) ──
    HDR1, HDR2 = 3, 4
    has_any_color = any(product_colors.get(p) for p in products)

    # 구분/매장명/담당자 — 색상 서브헤더 행까지 세로 병합
    for offset, h in enumerate(['구분','매장명','담당자']):
        ci = COL0 + offset
        if has_any_color:
            ws.merge_cells(start_row=HDR1, start_column=ci, end_row=HDR2, end_column=ci)
        c=ws.cell(row=HDR1,column=ci,value=h)
        c.font=Font(bold=True,size=9,name=FNAME,color='374151'); c.fill=mf(HGRAY); c.border=bdr
        c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        if has_any_color:
            c2=ws.cell(row=HDR2,column=ci); c2.fill=mf(HGRAY); c2.border=bdr

    ci = COL0 + 3
    product_start_col = {}
    for p in products:
        colors = product_colors.get(p) or []
        product_start_col[p] = ci
        if colors:
            end_ci = ci + len(colors) - 1
            ws.merge_cells(start_row=HDR1, start_column=ci, end_row=HDR1, end_column=end_ci)
            c=ws.cell(row=HDR1,column=ci,value=p)
            c.font=Font(bold=True,size=9,name=FNAME,color='374151'); c.fill=mf(HGRAY); c.border=bdr
            c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
            for extra_ci in range(ci, end_ci+1):
                ws.cell(row=HDR1,column=extra_ci).border=bdr
            for cj, cname in enumerate(colors):
                cc = ws.cell(row=HDR2, column=ci+cj, value=cname)
                cc.font=Font(bold=True,size=8.5,name=FNAME,color='6B7280'); cc.fill=mf('F9FAFB'); cc.border=bdr
                cc.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
            ci = end_ci + 1
        else:
            if has_any_color:
                ws.merge_cells(start_row=HDR1, start_column=ci, end_row=HDR2, end_column=ci)
            c=ws.cell(row=HDR1,column=ci,value=p)
            c.font=Font(bold=True,size=9,name=FNAME,color='374151'); c.fill=mf(HGRAY); c.border=bdr
            c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
            if has_any_color:
                c2=ws.cell(row=HDR2,column=ci); c2.fill=mf(HGRAY); c2.border=bdr
            ci += 1

    extra_start = ci
    for offset, h in enumerate(EXTRA_COLS):
        eci = extra_start + offset
        if has_any_color:
            ws.merge_cells(start_row=HDR1, start_column=eci, end_row=HDR2, end_column=eci)
        c=ws.cell(row=HDR1,column=eci,value=h)
        c.font=Font(bold=True,size=9,name=FNAME,color='374151'); c.fill=mf(HGRAY); c.border=bdr
        c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        if has_any_color:
            c2=ws.cell(row=HDR2,column=eci); c2.fill=mf(HGRAY); c2.border=bdr

    ws.row_dimensions[HDR1].height=26
    if has_any_color:
        ws.row_dimensions[HDR2].height=22

    ws.column_dimensions[get_column_letter(COL0)].width=12
    ws.column_dimensions[get_column_letter(COL0+1)].width=22
    ws.column_dimensions[get_column_letter(COL0+2)].width=12
    for p in products:
        colors = product_colors.get(p) or []
        start = product_start_col[p]
        if colors:
            for cj, cname in enumerate(colors):
                ws.column_dimensions[get_column_letter(start+cj)].width=max(11,len(cname)+3)
        else:
            ws.column_dimensions[get_column_letter(start)].width=max(16,len(p)+4)
    ws.column_dimensions[get_column_letter(extra_start)].width=10
    ws.column_dimensions[get_column_letter(extra_start+1)].width=14
    ws.column_dimensions[get_column_letter(extra_start+2)].width=14
    ws.column_dimensions[get_column_letter(extra_start+3)].width=20

    GRPS=['베이비하우스','링크맘','베이비파크']
    def grp(n): return next((g for g in GRPS if g in n),'기타')
    sellers=sorted(seller_map.keys(),key=lambda s:(GRPS.index(grp(s)) if grp(s) in GRPS else 99,s))

    ri=HDR2+1 if has_any_color else HDR1+1
    prev_g=''
    grp_total_qty = {}
    for seller in sellers:
        g=grp(seller)
        first_in_group = (g != prev_g)
        if first_in_group:
            prev_g=g
        info=seller_map[seller]
        manager = get_manager(seller)

        c=ws.cell(row=ri,column=COL0,value=(g if first_in_group else ''))
        c.font=Font(bold=True,size=9,name=FNAME,color='374151') if (g if first_in_group else '') else Font(size=9,name=FNAME)
        c.border=bdr; c.alignment=ctr
        c=ws.cell(row=ri,column=COL0+1,value=seller); c.font=Font(size=9,name=FNAME,color='1F2937'); c.border=bdr; c.alignment=left
        c=ws.cell(row=ri,column=COL0+2,value=manager); c.font=Font(size=9,name=FNAME,color='1F2937'); c.border=bdr; c.alignment=ctr

        visit_done = call_done = 0; note_val = ''
        for p in products:
            pd=info['prods'].get(p)
            colors = product_colors.get(p) or []
            start = product_start_col[p]
            if colors:
                cdet = (pd.get('color_detail_parsed') if pd else {}) or {}
                for cj, cname in enumerate(colors):
                    v = cdet.get(cname, '')
                    c=ws.cell(row=ri,column=start+cj,value=(v if v else ''))
                    c.font=Font(size=9,name=FNAME,color='1F2937'); c.border=bdr; c.alignment=ctr
            else:
                if pd and pd.get('has_display'):
                    qty=pd.get('quantity',0) or 0
                    cell_val=f"{qty}개" if qty>0 else "진열"
                elif pd:
                    cell_val='—'
                else:
                    cell_val=''
                c=ws.cell(row=ri,column=start,value=cell_val)
                c.font=Font(size=9,name=FNAME,color='1F2937'); c.border=bdr; c.alignment=ctr
            if pd:
                visit_done = visit_done or pd.get('visit_done',0)
                call_done  = call_done  or pd.get('call_done',0)
                if pd.get('note'): note_val = pd.get('note')

        row_extra = [info['total_qty'], '완료' if visit_done else '', '완료' if call_done else '', note_val]
        for offset, v in enumerate(row_extra):
            eci = extra_start + offset
            c=ws.cell(row=ri,column=eci,value=v); c.border=bdr; c.alignment=ctr
            c.font=Font(bold=True,size=9,name=FNAME,color='1F2937') if offset==0 else Font(size=9,name=FNAME,color='1F2937')

        ws.row_dimensions[ri].height=15; ri+=1
        grp_total_qty[g] = grp_total_qty.get(g,0) + info['total_qty']

    # ── 하단 합계 (절제된 디자인) ────────────────
    grand_qty = sum(grp_total_qty.values()) or 1
    ws.merge_cells(f'{get_column_letter(COL0)}{ri}:{get_column_letter(COL0+2)}{ri}')
    c=ws.cell(row=ri,column=COL0,value='합계'); c.font=Font(bold=True,size=10,name=FNAME,color='374151')
    c.fill=mf(LGRAY); c.alignment=ctr; c.border=bdr
    for pci in range(COL0+3, extra_start):
        c=ws.cell(row=ri,column=pci,value=''); c.fill=mf(LGRAY); c.border=bdr
    c=ws.cell(row=ri,column=extra_start,value=grand_qty)
    c.font=Font(bold=True,size=10,name=FNAME,color='374151'); c.fill=mf(LGRAY); c.alignment=ctr; c.border=bdr
    ws.merge_cells(f'{get_column_letter(extra_start+1)}{ri}:{get_column_letter(col_count)}{ri}')
    c=ws.cell(row=ri,column=extra_start+1,value=f'발주수량 100%  ({grand_qty:,}개)')
    c.font=Font(bold=True,size=9,name=FNAME,color='6B7280'); c.fill=mf(LGRAY); c.alignment=left; c.border=bdr
    ws.row_dimensions[ri].height=20
    ri += 1

    # 업체구분별 비율 표
    if len(grp_total_qty) > 1:
        ws.merge_cells(f'{get_column_letter(COL0)}{ri}:{get_column_letter(COL0+2)}{ri}')
        c=ws.cell(row=ri,column=COL0,value='구분별 비중'); c.font=Font(bold=True,size=9,name=FNAME,color='9CA3AF')
        c.alignment=left
        ri += 1
        for g_name, g_qty in sorted(grp_total_qty.items(), key=lambda x:-x[1]):
            pct = round(g_qty/grand_qty*100,1)
            ws.merge_cells(f'{get_column_letter(COL0)}{ri}:{get_column_letter(COL0+2)}{ri}')
            c=ws.cell(row=ri,column=COL0,value=f'  {g_name}   {g_qty:,}개 ({pct}%)')
            c.font=Font(size=9,name=FNAME,color='9CA3AF'); c.alignment=left
            ri += 1

    ws.freeze_panes=f'{get_column_letter(COL0)}{HDR2+1 if has_any_color else HDR1+1}'
    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    safe=campaign.get('campaign_name','캠페인').replace('/','_')
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=f'진열신청_{safe}_{year}.xlsx')


@app.route("/api/display/events")
@login_required
def api_display_events():
    conn = get_db()
    rows = [dict(r) for r in conn.execute(
        "SELECT * FROM display_event ORDER BY event_type, upload_order, id").fetchall()]
    conn.close()
    return jsonify(rows)

# Render/gunicorn 실행 시 자동 초기화
init_db()
try:
    _mc = get_db(); _apply_store_merges(_mc); _mc.commit(); _mc.close()
except Exception as _merge_err:
    print('[store-merge] 건너뜀:', _merge_err)

if __name__ == "__main__":
    import webbrowser, threading
    threading.Timer(1.2, lambda: webbrowser.open("http://localhost:5001")).start()
    app.run(debug=False, port=5001)
