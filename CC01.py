#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
OPEN DART 분기 재무제표 자동 수집/가공
- Phase 2 업데이트 (요청사항 반영)
  1) 재무상태표 회계등식 검증 로직 보정 (Contra/차감 계정 반영)
     - 대분류 합산 시 [비차감] 금액 합계 - [차감] 금액 합계로 계산
     - 순액(Contra 상계) 생성된 항목은 그대로 더함
  2) 연도 기준 탭 자동 생성 (BS/IS/CF)
     - 각 연도별 시트: {YYYY}_BS(통합), {YYYY}_IS(분기), {YYYY}_IS(누적), {YYYY}_CF(분기), {YYYY}_CF(누적)
     - 시트 상단에 "핵심 지표 PIN" 고정 영역(영업이익, 당기순이익, 영업활동CF, 현금및현금성자산)
  3) 가독성·분석 편의 기능
     - 숨김: 원본/리포트/예외/메타 등 보조 시트는 기본 숨김 처리
     - 조건부 서식 대체: 모든 숫자 셀 회계형 쉼표 포맷(#,##0) 적용, 핵심 지표/대분류 굵게
     - 행 그룹핑: BS 시트는 자산/부채/자본 블록 단위로 접기/펼치기
     - 열 고정: 첫 열 + 첫 두 행 고정(B3)
     - 너비 자동: 내용 길이에 맞춰 열 너비 조정

실행:
  python CC01.py
"""
import os
import io
import re
import sys
import json
import time
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from typing import Dict, Tuple, List, Optional

import pandas as pd
import requests
from tqdm import tqdm

try:
    import yaml  # 선택
except Exception:
    yaml = None

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ────────────────────────────────────────────────────────────────
FIN_API_URL  = "https://opendart.fss.or.kr/api/fnlttSinglAcntAll.json"

REPRT_TO_Q = {"11013": "Q1", "11012": "Q2", "11014": "Q3", "11011": "Q4"}
REPRT_ORDER = {"11013": 1, "11012": 2, "11014": 3, "11011": 4}
USER_FS_TO_API = {"CFS": "CFS", "BFS": "OFS"}

# ── 기본 정책값(환경변수 → 설정 파일 → 기본값 순) ────────────────
DEFAULTS = {
    "API_KEY": os.getenv("DART_API_KEY"),
    "BS_POLICY": os.getenv("BS_POLICY", "components_prefer"),  # or: total_prefer
    "BS_TOL_ABS": float(os.getenv("BS_TOL_ABS", 1_000_000)),
    "BS_TOL_RATE": float(os.getenv("BS_TOL_RATE", 0.001)),
    "BS_CONTRA_POLICY": os.getenv("BS_CONTRA_POLICY", "separate"),  # or: net
    "BS_INCLUDE_REPORTS": os.getenv("BS_INCLUDE_REPORTS", "true").lower() not in {"0","false","no"},
    "TOTAL_REDUCE": os.getenv("TOTAL_REDUCE", "maxabs"),  # or: last
    "MERGE_MODE_IS": os.getenv("MERGE_MODE_IS", "name"),  # name|rule|name_id
    "MERGE_MODE_CF": os.getenv("MERGE_MODE_CF", "name"),
    "NAME_MAP_FILE": os.getenv("NAME_MAP_FILE", "name_map.xlsx|name_map.csv"),
    "BS_OVERRIDE_FILE": os.getenv("BS_OVERRIDE_FILE", "bs_override.csv"),
}

# ── 설정 로더 ───────────────────────────────────────────────────
def load_config() -> dict:
    cfg = DEFAULTS.copy()
    if os.path.exists("config.yaml") and yaml is not None:
        try:
            with open("config.yaml", "r", encoding="utf-8") as f:
                y = yaml.safe_load(f) or {}
            cfg.update(y or {})
        except Exception as e:
            print(f"⚠️ config.yaml 로드 실패: {e}")
    elif os.path.exists("config.json"):
        try:
            with open("config.json", "r", encoding="utf-8") as f:
                j = json.load(f)
            cfg.update(j)
        except Exception as e:
            print(f"⚠️ config.json 로드 실패: {e}")
    cfg["BS_INCLUDE_REPORTS"] = bool(cfg.get("BS_INCLUDE_REPORTS", True))
    cfg["BS_TOL_ABS"] = float(cfg.get("BS_TOL_ABS", 1_000_000))
    cfg["BS_TOL_RATE"] = float(cfg.get("BS_TOL_RATE", 0.001))

    if not cfg.get("API_KEY"):
        print("❌ API 키가 없습니다. DART_API_KEY 환경변수를 설정하거나 config.yaml/json 파일에 API_KEY를 추가하세요.")
        sys.exit(1)
    return cfg

CFG = load_config()

# ── 유틸: 정규화/분류/숫자 ───────────────────────────────────────
_def_ws = re.compile(r"[\s\u00A0]+")

def normalize(s: str) -> str:
    if s is None:
        return ""
    return _def_ws.sub(" ", str(s)).strip()

def canonicalize_basic(name: str) -> str:
    if not name:
        return name
    n = normalize(name)
    n = re.sub(r"\((간접법|직접법|연결|개별|별도|ifrs[^)]*|k[- ]?gaap[^)]*|단위[^)]*|천원|백만원|억원|원)\)", "", n, flags=re.I)
    n = re.sub(r"(으로\s*인한|로\s*인한)", " ", n)
    repl = {
        "영업활동에서 창출된 현금": "영업활동현금흐름",
        "영업활동으로 인한 현금흐름": "영업활동현금흐름",
        "투자활동으로 인한 현금흐름": "투자활동현금흐름",
        "재무활동으로 인한 현금흐름": "재무활동현금흐름",
    }
    return repl.get(n, n)

# 이름 규칙 로더(name_map)
def load_name_rules() -> List[dict]:
    rules: List[dict] = []
    try:
        if os.path.exists("name_map.xlsx"):
            df = pd.read_excel("name_map.xlsx")
        elif os.path.exists("name_map.csv"):
            df = pd.read_csv("name_map.csv")
        else:
            return []
        if df.empty:
            return []
        need = ["pattern", "canonical"]
        for c in need:
            if c not in df.columns:
                raise ValueError("name_map 파일에 'pattern', 'canonical' 컬럼이 필요합니다.")
        df["stmt"] = df.get("stmt", pd.Series([None]*len(df)))
        for _, r in df.iterrows():
            pat = str(r["pattern"]).strip()
            can = str(r["canonical"]).strip()
            st  = str(r["stmt"]).strip().upper() if pd.notna(r["stmt"]) else None
            if not pat or not can:
                continue
            rules.append({"stmt": st, "regex": re.compile(pat, re.I), "canonical": can})
    except Exception as e:
        print(f"⚠️ name_map 로드 오류: {e}")
    return rules

NAME_RULES = load_name_rules()

# BS override 로더
OVERRIDE_ACTIONS = {"keep_total_only", "keep_components_only", "force_net", "keep_separate"}

def load_bs_overrides(path: str) -> pd.DataFrame:
    if not os.path.exists(path):
        return pd.DataFrame(columns=["corp_code","pattern","action","note"])
    try:
        df = pd.read_csv(path)
        for c in ["corp_code","pattern","action"]:
            if c not in df.columns:
                raise ValueError("bs_override.csv에 corp_code, pattern, action 열이 필요합니다.")
        df = df[df["action"].isin(list(OVERRIDE_ACTIONS))].copy()
        df["pattern"] = df["pattern"].astype(str)
        return df
    except Exception as e:
        print(f"⚠️ bs_override 로드 오류: {e}")
        return pd.DataFrame(columns=["corp_code","pattern","action","note"])

BS_OVERRIDE = load_bs_overrides(CFG.get("BS_OVERRIDE_FILE", "bs_override.csv"))

# 숫자 파싱

def _to_int_or_none(x: object) -> Optional[int]:
    if x is None:
        return None
    s = str(x).strip().replace(",", "")
    if s == "" or s.lower() in {"none", "nan", "-", "n/a"}:
        return None
    s = s.replace("△", "-").replace("−", "-").replace("▲", "-")
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return int(float(s))
    except Exception:
        return None

# 토큰/패턴
TOTAL_PAT = re.compile(r"(총계|합계|소계|^.*계$)")
CONTRA_PAT = re.compile(r"(차감|충당|누계|\(-\)|\-\))")
CUR_PAT = re.compile(r"(유동|단기)")
NONCUR_PAT = re.compile(r"(비유동|장기|고정)")

ASSET_KEYS = ["자산","현금","예금","매출채권","재고","유형자산","무형자산","리스자산","지분법","금융자산","투자부동산","미수","선급","유가증권","기타자산"]
LIAB_KEYS  = ["부채","차입금","사채","매입채무","충당부채","리스부채","퇴직급여부채","미지급","예수금","채무","유동성장기"]
EQTY_KEYS  = ["자본","지분","자본금","자본잉여금","이익잉여금","기타포괄","자기주식","비지배지분","기타자본"]

# 그룹/유동성/플래그 판정

def detect_top_group(name: str) -> str:
    n = normalize(name)
    for k in EQTY_KEYS:
        if k in n: return "EQUITY"
    for k in LIAB_KEYS:
        if k in n: return "LIAB"
    for k in ASSET_KEYS:
        if k in n: return "ASSETS"
    return "UNKNOWN"

def detect_liquidity(name: str) -> Optional[str]:
    n = normalize(name)
    if CUR_PAT.search(n): return "CURRENT"
    if NONCUR_PAT.search(n): return "NONCURRENT"
    return None

def is_total_line(name: str) -> bool:
    return bool(TOTAL_PAT.search(normalize(name)))

def is_contra_line(name: str) -> bool:
    return bool(CONTRA_PAT.search(normalize(name)))

# 분류(표 종류)
TOK_CF = [x.lower() for x in ["현금흐름", "현금흐름표", "연결현금흐름표", "현금흐름표간접법", "현금흐름표직접법", "cash flow", "cash flows", "cashflow", "cashflows"]]
TOK_BS = [x.lower() for x in ["재무상태표", "balance sheet", "financial position"]]
TOK_IS = [x.lower() for x in ["손익계산서", "포괄손익계산서", "income statement"]]
DROP_PATTERNS = [x.lower() for x in ["자본변동표", "changes in equity", "주석", "notes"]]
DROP_SJ = {"SCE", "CE"}

def match_tokens(nm: str, toks: List[str]) -> bool:
    n = (nm or "").lower()
    return bool(n) and any(t in n for t in toks)

def should_drop(nm: str) -> bool:
    n = (nm or "").lower()
    return any(p in n for p in DROP_PATTERNS)

def classify_stmt(sj_div: str, sj_nm: str, account_nm: str = "") -> Optional[str]:
    nm = (sj_nm or "").strip(); acc = (account_nm or "").strip(); sd = (sj_div or "").strip().upper()
    if should_drop(nm) or should_drop(acc): return None
    if match_tokens(acc, TOK_CF) or match_tokens(nm, TOK_CF) or sd == "CF": return "CF"
    if match_tokens(nm, TOK_BS) or sd == "BS": return "BS"
    if match_tokens(nm, TOK_IS) or sd in {"IS","CIS"}: return "IS"
    if sd in DROP_SJ: return None
    return None

# ── 기업코드 검색/선택 ───────────────────────────────────────────

def ensure_corp_xml(api_key: str, cache: str = "CORPCODE.xml") -> str:
    if os.path.exists(cache): return cache
    print("▶ DART 고유번호 파일 다운로드 중…(처음 한 번만)")
    corp_zip_url = f"https://opendart.fss.or.kr/api/corpCode.xml?crtfc_key={api_key}"
    r = requests.get(corp_zip_url, timeout=30); r.raise_for_status()
    with zipfile.ZipFile(io.BytesIO(r.content)) as zf:
        name = zf.namelist()[0]; zf.extract(name, ".")
    os.rename(name, cache); return cache

def search_corp(xml_path: str, keyword: str):
    tree = ET.parse(xml_path); root = tree.getroot(); items = []
    is_code = keyword.isdigit() and len(keyword) == 6
    for n in root.iter("list"):
        corp_code = n.findtext("corp_code"); corp_name = (n.findtext("corp_name") or "").strip(); stock_code = (n.findtext("stock_code") or "").strip()
        if is_code:
            if stock_code == keyword: items.append((corp_code, corp_name, stock_code))
        else:
            if keyword in corp_name: items.append((corp_code, corp_name, stock_code))
    return items

def pick_corp(xml_path: str, query: str):
    m = search_corp(xml_path, query)
    if not m: raise ValueError(f"기업을 찾지 못했습니다: {query}")
    if len(m) == 1: return m[0]
    print("\n여러 기업이 검색되었습니다. 번호를 선택하세요:")
    for i,(code,name,stock) in enumerate(m,1):
        print(f"  {i:>2}. {name} (corp_code={code}, stock_code={stock or '-'})")
    while True:
        sel = input("번호? ").strip()
        if sel.isdigit() and 1 <= int(sel) <= len(m): return m[int(sel)-1]
        print("잘못된 입력입니다. 다시 선택해주세요.")

# ── API 호출 ────────────────────────────────────────────────────

def call_fin_api(api_key: str, corp_code: str, year: int, reprt_code: str, fs_div_api: str,
                 max_retry: int = 3, backoff: float = 2.0) -> pd.DataFrame:
    params = {"crtfc_key": api_key, "corp_code": corp_code, "bsns_year": str(year), "reprt_code": reprt_code, "fs_div": fs_div_api}
    for attempt in range(1, max_retry+1):
        try:
            r = requests.get(FIN_API_URL, params=params, timeout=30); r.raise_for_status(); j = r.json()
        except Exception as e:
            if attempt >= max_retry:
                print(f"  ↪ 네트워크 오류로 포기: {e}"); return pd.DataFrame()
            time.sleep(backoff*attempt); continue
        st = j.get("status")
        if st == "000":
            df = pd.DataFrame(j.get("list", []))
            if df.empty: return pd.DataFrame()
            need = ["rcept_no","reprt_code","bsns_year","corp_code","sj_div","sj_nm","account_id","account_nm","account_detail","ord","thstrm_amount","thstrm_add_amount"]
            for c in need:
                if c not in df.columns: df[c] = None
            df["sj_div"] = df["sj_div"].astype(str).str.strip(); df["sj_nm"] = df["sj_nm"].astype(str).str.strip()
            df["account_nm"] = df["account_nm"].astype(str).str.strip(); df["account_detail"] = df["account_detail"].astype(str).fillna("").str.strip()
            df["account_id"] = df["account_id"].astype(str).fillna("").str.strip(); df["ord"] = pd.to_numeric(df["ord"], errors="coerce").fillna(999999).astype(int)
            for c in ["thstrm_amount","thstrm_add_amount"]:
                df[c] = df[c].map(_to_int_or_none)
            # 표 분류
            df["stmt"] = df.apply(lambda r: classify_stmt(r["sj_div"], r["sj_nm"], r["account_nm"]), axis=1)
            df = df[df["stmt"].notna()]
            if df.empty: return pd.DataFrame()
            # key
            use_id = df["account_id"].str.len() > 0
            df["key"] = df["account_id"].where(use_id, df["stmt"] + " | " + df["account_nm"])
            # 세부계정 제거(중복)
            df = df.sort_values(by=["account_detail","ord"], ascending=[True, True]).drop_duplicates(["stmt","key"], keep="first")
            q = REPRT_TO_Q[reprt_code]; df["q_label"] = f"{year}_{q}"
            return df
        if st in {"013","014"}: print(f"  ↪ {year}년 {reprt_code}: 데이터 없음"); return pd.DataFrame()
        if attempt < max_retry: time.sleep(backoff*attempt); continue
        print(f"  ↪ API 오류({st}): {j.get('message','')}"); return pd.DataFrame()

# ── helpers ─────────────────────────────────────────────────────
def qcol(y: int, q: str) -> str:
    return f"{y}_{q}"

# ── Data Fetching ───────────────────────────────────────────────
def get_user_inputs() -> Tuple[str, int, int, str]:
    company = input("▶ 기업명 또는 6자리 종목코드? ").strip()
    start = int(input("▶ 시작연도(YYYY)? ").strip())
    end = int(input("▶ 종료연도(YYYY)? ").strip())
    fs_in = (input("▶ CFS(연결) / BFS(개별)? [Enter=기본 CFS] ").strip().upper() or "CFS")
    if fs_in not in {"CFS", "BFS"}:
        print("❌ 잘못된 입력! CFS 또는 BFS만 허용됩니다.")
        sys.exit(1)
    return company, start, end, USER_FS_TO_API[fs_in]

def fetch_financial_data(api_key: str, corp_code: str, years: List[int], fs_api: str) -> Tuple[List[dict], Dict[Tuple[str, str], Dict[str, dict]]]:
    flows: Dict[Tuple[str, str], Dict[str, dict]] = {}
    bs_raw: List[dict] = []
    stats = {"BS": 0, "IS": 0, "CF": 0}

    for y in tqdm(years, desc="연도별"):
        for rc in ["11013", "11012", "11014", "11011"]:
            df = call_fin_api(api_key, corp_code, y, rc, fs_api)
            if df.empty:
                continue
            for _, r in df.iterrows():
                stmt = r["stmt"]
                ql = r["q_label"]
                amt = r["thstrm_amount"]
                ytd = r["thstrm_add_amount"]
                if stmt == "BS":
                    bs_raw.append({
                        "corp_code": r.get("corp_code"),
                        "rcept_no": r.get("rcept_no"),
                        "bsns_year": int(r.get("bsns_year") or y),
                        "reprt_code": str(r.get("reprt_code") or rc),
                        "sj_div": r.get("sj_div"),
                        "sj_nm": r.get("sj_nm"),
                        "account_id": r.get("account_id"),
                        "account_nm": r.get("account_nm"),
                        "account_detail": r.get("account_detail"),
                        "ord": int(r.get("ord") or 999999),
                        "q_label": ql,
                        "amount": amt,
                    })
                    if amt is not None:
                        stats["BS"] += 1
                elif stmt in {"IS", "CF"}:
                    key = r["key"]
                    nm = r["account_nm"]
                    aid = r["account_id"]
                    D = flows.setdefault((stmt, key), {"name": nm, "aid": aid, "AMT": {}, "YTD": {}})
                    if amt is not None:
                        D["AMT"][ql] = amt
                        stats[stmt] += 1
                    if ytd is not None:
                        D["YTD"][ql] = ytd
    print(f"\n▶ 수집 통계: BS={stats['BS']}개, IS={stats['IS']}개, CF={stats['CF']}개")
    return bs_raw, flows

# ── IS/CF Processing ──────────────────────────────────────────
def process_is_cf_statements(flows: Dict[Tuple[str, str], Dict[str, dict]], years: List[int], cfg: dict) -> Dict[str, pd.DataFrame]:
    def load_name_for_merge(stmt: str, name: str, aid: str, mode: str) -> str:
        base = canonicalize_basic(name)
        if mode == "rule" and NAME_RULES:
            for rule in NAME_RULES:
                if rule.get("stmt") and rule["stmt"] != stmt:
                    continue
                if rule["regex"].search(base):
                    return rule["canonical"]
        if mode == "name_id" and aid:
            base = f"{base} [{aid[-4:].upper()}]"
        return base

    def build_raw_frame(stmt_target: str, merge_mode: str) -> pd.DataFrame:
        rows_dict: Dict[str, dict] = {}
        order: List[str] = []
        for (stmt, key), D in flows.items():
            if stmt != stmt_target:
                continue
            item = load_name_for_merge(stmt, D["name"], D["aid"], merge_mode)
            if item not in rows_dict:
                rows_dict[item] = {"item": item}
                for yy in years:
                    for qq in ["Q1", "Q2", "Q3", "Q4"]:
                        rows_dict[item][qcol(yy, qq)] = None
                order.append(item)
            for yy in years:
                for qq in ["Q1", "Q2", "Q3", "Q4"]:
                    col = qcol(yy, qq)
                    v = D["AMT"].get(col)
                    if v is not None:
                        prev = rows_dict[item][col]
                        rows_dict[item][col] = v if prev is None else prev + v
        rows = [rows_dict[nm] for nm in order]
        df = pd.DataFrame(rows).set_index("item")
        return df.astype("Int64") if not df.empty else df

    df_is_raw = build_raw_frame("IS", cfg["MERGE_MODE_IS"])
    df_cf_raw = build_raw_frame("CF", cfg["MERGE_MODE_CF"])

    def compute_is_quarter(df_raw: pd.DataFrame) -> pd.DataFrame:
        if df_raw.empty: return pd.DataFrame()
        out = pd.DataFrame(index=df_raw.index)
        for y in years:
            c1, c2, c3, c4 = (qcol(y, "Q1"), qcol(y, "Q2"), qcol(y, "Q3"), qcol(y, "Q4"))
            s1, s2, s3, s4 = df_raw.get(c1), df_raw.get(c2), df_raw.get(c3), df_raw.get(c4)
            out[c1], out[c2], out[c3] = s1, s2, s3
            if s4 is not None:
                sum123 = s1.astype("Float64").fillna(0) + s2.astype("Float64").fillna(0) + s3.astype("Float64").fillna(0)
                mask = s1.isna() | s2.isna() | s3.isna() | s4.isna()
                q4 = s4.astype("Float64").fillna(0) - sum123
                q4[mask] = pd.NA
                out[c4] = q4.astype("Int64")
            else:
                out[c4] = pd.NA
        return out.astype("Int64")

    def compute_cf_quarter(df_raw: pd.DataFrame) -> pd.DataFrame:
        if df_raw.empty: return pd.DataFrame()
        out = pd.DataFrame(index=df_raw.index)
        for y in years:
            c1, c2, c3, c4 = (qcol(y, "Q1"), qcol(y, "Q2"), qcol(y, "Q3"), qcol(y, "Q4"))
            s1, s2, s3, s4 = df_raw.get(c1), df_raw.get(c2), df_raw.get(c3), df_raw.get(c4)
            out[c1] = s1
            out[c2] = (s2.astype("Float64") - s1.astype("Float64")).where(~(s2.isna() | s1.isna()), other=pd.NA).astype("Int64")
            out[c3] = (s3.astype("Float64") - s2.astype("Float64")).where(~(s3.isna() | s2.isna()), other=pd.NA).astype("Int64")
            out[c4] = (s4.astype("Float64") - s3.astype("Float64")).where(~(s4.isna() | s3.isna()), other=pd.NA).astype("Int64")
        return out.astype("Int64")

    df_is_q = compute_is_quarter(df_is_raw)
    df_cf_q = compute_cf_quarter(df_cf_raw)

    def compute_ttm(df_quarter: pd.DataFrame, df_raw: pd.DataFrame) -> pd.DataFrame:
        if df_quarter.empty and df_raw.empty: return pd.DataFrame()
        idx = df_raw.index if not df_raw.empty else df_quarter.index
        out = pd.DataFrame(index=idx)
        def ssum(a, b, c, d):
            A = a.astype("Float64").fillna(0); B = b.astype("Float64").fillna(0); C = c.astype("Float64").fillna(0); D = d.astype("Float64").fillna(0)
            s = A + B + C + D
            m = a.isna() | b.isna() | c.isna() | d.isna()
            s[m] = pd.NA
            return s.astype("Int64")
        for y in years:
            c1, c2, c3, c4 = (qcol(y, "Q1"), qcol(y, "Q2"), qcol(y, "Q3"), qcol(y, "Q4"))
            p2, p3, p4 = (qcol(y - 1, "Q2"), qcol(y - 1, "Q3"), qcol(y - 1, "Q4"))
            prev = df_quarter
            out[c1] = ssum(prev.get(p2, pd.Series(pd.NA, index=idx)), prev.get(p3, pd.Series(pd.NA, index=idx)), prev.get(p4, pd.Series(pd.NA, index=idx)), df_quarter.get(c1, pd.Series(pd.NA, index=idx)))
            out[c2] = ssum(prev.get(p3, pd.Series(pd.NA, index=idx)), prev.get(p4, pd.Series(pd.NA, index=idx)), df_quarter.get(c1, pd.Series(pd.NA, index=idx)), df_quarter.get(c2, pd.Series(pd.NA, index=idx)))
            out[c3] = ssum(prev.get(p4, pd.Series(pd.NA, index=idx)), df_quarter.get(c1, pd.Series(pd.NA, index=idx)), df_quarter.get(c2, pd.Series(pd.NA, index=idx)), df_quarter.get(c3, pd.Series(pd.NA, index=idx)))
            raw_q4 = df_raw.get(c4, pd.Series(pd.NA, index=idx))
            out[c4] = raw_q4.astype("Int64") if not raw_q4.isna().all() else ssum(df_quarter.get(c1, pd.Series(pd.NA, index=idx)), df_quarter.get(c2, pd.Series(pd.NA, index=idx)), df_quarter.get(c3, pd.Series(pd.NA, index=idx)), df_quarter.get(c4, pd.Series(pd.NA, index=idx)))
        return out.astype("Int64")

    df_is_y = compute_ttm(df_is_q, df_is_raw)
    df_cf_y = compute_ttm(df_cf_q, df_cf_raw)
    return {"is_q": df_is_q, "is_y": df_is_y, "cf_q": df_cf_q, "cf_y": df_cf_y, "is_raw": df_is_raw, "cf_raw": df_cf_raw}

# ── BS Processing ───────────────────────────────────────────────
def process_bs_statement(bs_raw: List[dict], years: List[int], cfg: dict) -> Dict[str, pd.DataFrame]:
    if not bs_raw:
        return {"bs_unified": pd.DataFrame(), "bs_raw_table": pd.DataFrame(), "bs_eq_check": pd.DataFrame(), "bs_conflicts": pd.DataFrame(), "bs_report": pd.DataFrame(), "bs_mapping": pd.DataFrame()}

    df_bs_raw = pd.DataFrame(bs_raw)
    df_bs_raw["canonical_name"] = df_bs_raw["account_nm"].map(canonicalize_basic)
    if NAME_RULES:
        def apply_rules(row):
            base = row["canonical_name"]
            for rule in NAME_RULES:
                if rule.get("stmt") and rule["stmt"] != "BS": continue
                if rule["regex"].search(base): return rule["canonical"]
            return base
        df_bs_raw["canonical_name"] = df_bs_raw.apply(apply_rules, axis=1)

    df_bs_raw["top_group"] = df_bs_raw["account_nm"].map(detect_top_group)
    df_bs_raw["liquidity"] = df_bs_raw["account_nm"].map(detect_liquidity)
    df_bs_raw["is_total"] = df_bs_raw["account_nm"].map(is_total_line)
    df_bs_raw["is_contra"] = df_bs_raw["account_nm"].map(is_contra_line)
    df_bs_raw["merge_key_base"] = (df_bs_raw["canonical_name"].astype(str) + " | " + df_bs_raw["top_group"].astype(str) + " | " + df_bs_raw["liquidity"].astype(str) + " | " + df_bs_raw["is_contra"].astype(str))

    def match_override(row) -> Optional[str]:
        if BS_OVERRIDE.empty: return None
        cc = str(row.get("corp_code") or ""); nm = str(row.get("canonical_name") or "")
        for _, r in BS_OVERRIDE.iterrows():
            if str(r["corp_code"]) != cc: continue
            pat = re.compile(str(r["pattern"]), re.I)
            if pat.search(nm): return str(r["action"])
        return None
    df_bs_raw["override_action"] = df_bs_raw.apply(match_override, axis=1)

    def ord_tuple(row) -> Tuple[int, int, int]:
        y = int(row.get("bsns_year") or 9999)
        rq = REPRT_ORDER.get(str(row.get("reprt_code") or ""), 9)
        o = int(row.get("ord") or 999999)
        return (y, rq, o)

    groups: Dict[str, dict] = {}
    order_seq: Dict[str, Tuple[int, int, int]] = {}
    for _, row in df_bs_raw.iterrows():
        key = row["merge_key_base"]; ql = row["q_label"]; amt = row["amount"]
        g = groups.setdefault(key, {"name": row["canonical_name"], "top_group": row["top_group"], "liquidity": row["liquidity"], "is_contra": bool(row["is_contra"]), "components": {}, "totals": {}, "members": []})
        g["members"].append(row.to_dict())
        order_seq[key] = min(order_seq.get(key, (9999, 9, 999999)), ord_tuple(row))
        if pd.notna(amt):
            if row["is_total"]:
                prev_t = g["totals"].get(ql)
                g["totals"][ql] = amt if prev_t is None or cfg["TOTAL_REDUCE"] == "last" else (prev_t if abs(prev_t) >= abs(amt) else amt)
            else:
                g["components"][ql] = (g["components"].get(ql, 0) or 0) + amt

    def tol_pass(delta: float, scale: float) -> bool:
        return abs(delta) <= max(cfg["BS_TOL_ABS"], cfg["BS_TOL_RATE"] * max(scale, 1))

    unified_rows, report_rows, mapping_rows, conflicts = [], [], [], []
    for key, g in groups.items():
        policy = cfg["BS_POLICY"]
        ov = next((m.get("override_action") for m in g["members"] if m.get("override_action")), None)
        if ov == "keep_total_only": policy = "total_prefer"
        if ov == "keep_components_only": policy = "components_prefer"
        selected, diffs = {}, {}
        for y in years:
            for q_str in ["Q1", "Q2", "Q3", "Q4"]:
                col = qcol(y, q_str)
                c, t = g["components"].get(col), g["totals"].get(col)
                selected[col] = c if (policy == "components_prefer" and c is not None) else (t if t is not None else c)
                if c is not None and t is not None:
                    diffs[col] = t - c
                    if not tol_pass(diffs[col], max(abs(t), abs(c))):
                        conflicts.append({"merge_key": key, "canonical_name": g["name"], "top_group": g["top_group"], "liquidity": g["liquidity"], "is_contra": g["is_contra"], "col": col, "total": t, "components": c, "delta": diffs[col], "policy": policy, "override": ov})
        mapping_rows.extend([{"merge_key": key, "canonical_name": g["name"], **m} for m in g["members"]])
        report_rows.append({"merge_key": key, "canonical_name": g["name"], "top_group": g["top_group"], "liquidity": g["liquidity"], "is_contra": g["is_contra"], "policy": policy, "override": ov, "members": len(g["members"]), "max_abs_delta": int(max((abs(v) for v in diffs.values()), default=0))})
        unified_rows.append((order_seq.get(key, (9999, 9, 999999)), key, g, selected))

    final_rows, used, idx_map = [], set(), {}
    for ordkey, key, g, sel in unified_rows:
        idx_map.setdefault((g["name"], g["top_group"], g["liquidity"]), {})[g["is_contra"]] = (ordkey, key, g, sel)

    if cfg.get("BS_CONTRA_POLICY", "separate").lower() == "net":
        for kbase, sides in idx_map.items():
            non, con = sides.get(False), sides.get(True)
            if non and con and non[1] not in used and con[1] not in used:
                net = {col: ((non[3].get(col) or 0) - (con[3].get(col) or 0)) for col in non[3]}
                final_rows.append((min(non[0], con[0]), f"{kbase[0]} [순액]", kbase[1], kbase[2], None, net))
                used.update([non[1], con[1]])

    for ordkey, key, g, sel in unified_rows:
        if key not in used:
            final_rows.append((ordkey, g["name"], g["top_group"], g["liquidity"], g["is_contra"], sel))

    def rows_to_df(rows: List[tuple]) -> pd.DataFrame:
        if not rows: return pd.DataFrame()
        out_rows = [{"item": name, "top_group": grp, "liquidity": liq, "is_contra": contra, **sel} for _, name, grp, liq, contra, sel in sorted(rows, key=lambda x: x[0])]
        df = pd.DataFrame(out_rows).set_index("item")
        num_cols = [c for c in df.columns if "Q" in str(c)]
        df[num_cols] = df[num_cols].apply(pd.to_numeric, errors="coerce").astype("Int64")
        return df

    df_bs_unified = rows_to_df(final_rows)

    order = df_bs_raw["account_nm"].unique()
    df_bs_raw_table = df_bs_raw.pivot_table(index="account_nm", columns="q_label", values="amount", aggfunc="first").reindex(order)
    cols_ordered = [qcol(y, q) for y in years for q in ["Q1", "Q2", "Q3", "Q4"] if qcol(y, q) in df_bs_raw_table.columns]
    df_bs_raw_table = df_bs_raw_table[cols_ordered].astype("Int64")

    def accounting_equation_check(df: pd.DataFrame) -> pd.DataFrame:
        rows = []
        for y in years:
            for q_str in ["Q1", "Q2", "Q3", "Q4"]:
                col = qcol(y, q_str)
                if col not in df.columns: continue
                def group_sum(group: str) -> Optional[int]:
                    part = df[df["top_group"] == group]
                    if part.empty: return pd.NA
                    pos = part.loc[part["is_contra"] != True, col].sum(min_count=1)
                    neg = part.loc[part["is_contra"] == True, col].sum(min_count=1)
                    if pd.isna(pos) and pd.isna(neg):
                        return pd.NA
                    pos_val = pos if pd.notna(pos) else 0
                    neg_val = neg if pd.notna(neg) else 0
                    return pos_val - neg_val
                a, l, e = group_sum("ASSETS"), group_sum("LIAB"), group_sum("EQUITY")
                if pd.isna(a) and pd.isna(l) and pd.isna(e):
                    diff = pd.NA
                    flag = "SKIP"
                else:
                    diff = (a or 0) - ((l or 0) + (e or 0))
                    flag = "OK" if pd.isna(diff) or abs(diff) <= max(cfg["BS_TOL_ABS"], cfg["BS_TOL_RATE"] * max(abs(a or 0), 1)) else "NG"
                rows.append({"col": col, "자산": a, "부채": l, "자본": e, "차이(자산-(부채+자본))": diff, "판정": flag})
        return pd.DataFrame(rows)

    df_eq = accounting_equation_check(df_bs_unified)

    return {
        "bs_unified": df_bs_unified, "bs_raw_table": df_bs_raw_table,
        "bs_eq_check": df_eq, "bs_conflicts": pd.DataFrame(conflicts),
        "bs_report": pd.DataFrame(report_rows), "bs_mapping": pd.DataFrame(mapping_rows)
    }

# ── Excel Export ───────────────────────────────────────────────
def write_excel_report(out_fn: str, dfs: Dict[str, pd.DataFrame], cfg: dict, years: List[int]):
    with pd.ExcelWriter(out_fn, engine="openpyxl") as xw:
        # Main sheets
        df_bs, df_is_q, df_cf_q, df_is_y, df_cf_y = dfs["bs_unified"], dfs["is_q"], dfs["cf_q"], dfs["is_y"], dfs["cf_y"]
        write_formatted_sheet(xw, "연결재무상태표(통합)", df_bs, group_by_top_group=True)
        write_formatted_sheet(xw, "연결손익계산서(분기)", df_is_q)
        write_formatted_sheet(xw, "연결현금흐름표(분기)", df_cf_q)
        write_formatted_sheet(xw, "연결손익계산서(누적)", df_is_y)
        write_formatted_sheet(xw, "연결현금흐름표(누적)", df_cf_y)

        # Helper sheets
        if cfg.get("BS_INCLUDE_REPORTS", True):
            dfs["bs_raw_table"].to_excel(xw, sheet_name="연결재무상태표(원본)")
            dfs["is_raw"].to_excel(xw, sheet_name="연결손익계산서(컬럼그대로)")
            dfs["cf_raw"].to_excel(xw, sheet_name="연결현금흐름표(컬럼그대로)")
            dfs["bs_report"].to_excel(xw, sheet_name="BS_중복리포트")
            dfs["bs_mapping"].to_excel(xw, sheet_name="BS_매핑상세")
            dfs["bs_conflicts"].to_excel(xw, sheet_name="BS_예외(합계vs구성)")
            dfs["bs_eq_check"].to_excel(xw, sheet_name="BS_등식검증")
            dfs["bs_eq_check"][dfs["bs_eq_check"]["판정"] == "NG"].to_excel(xw, sheet_name="BS_예외(등식위반)")

        def find_row_like(df: pd.DataFrame, key: str) -> Optional[pd.Series]:
            if df is None or df.empty: return None
            key_n = normalize(key)
            matches = [idx for idx in df.index if key_n in normalize(str(idx))]
            return df.loc[matches[0]] if matches else None

        # Per-year sheets
        for y in years:
            pin_rows = [
                ("영업이익", find_row_like(df_is_q, "영업이익")),
                ("당기순이익", find_row_like(df_is_q, "당기순이익")),
                ("영업활동현금흐름", find_row_like(df_cf_q, "영업활동현금흐름")),
                ("현금및현금성자산", find_row_like(df_bs, "현금및현금성자산"))
            ]
            pin_data = {"지표": [r[0] for r in pin_rows]}
            for i, q_str in enumerate(["Q1", "Q2", "Q3", "Q4"]):
                col_name = qcol(y, q_str)
                pin_data[q_str] = [s.get(col_name) if s is not None else pd.NA for _, s in pin_rows]
            pin_df = pd.DataFrame(pin_data)

            # Slicing data for the year
            def slice_year(df: pd.DataFrame, keep_cols: List[str] = None) -> pd.DataFrame:
                cols = [qcol(y, q) for q in ["Q1", "Q2", "Q3", "Q4"]]
                exist = [c for c in cols if c in df.columns]
                if not exist: return pd.DataFrame()
                return df[exist if keep_cols is None else keep_cols + exist].copy()

            bs_year = slice_year(df_bs, keep_cols=["top_group", "liquidity", "is_contra"]) if not df_bs.empty else pd.DataFrame()

            write_formatted_sheet(xw, f"{y}_BS(통합)", bs_year, pin_df=None, group_by_top_group=True)
            write_formatted_sheet(xw, f"{y}_IS(분기)", slice_year(df_is_q), pin_df=pin_df)
            write_formatted_sheet(xw, f"{y}_IS(누적)", slice_year(df_is_y), pin_df=None)
            write_formatted_sheet(xw, f"{y}_CF(분기)", slice_year(df_cf_q), pin_df=pin_df)
            write_formatted_sheet(xw, f"{y}_CF(누적)", slice_year(df_cf_y), pin_df=None)

        # Meta sheet
        meta_info = {
            "BS_POLICY": f"{cfg['BS_POLICY']} (세부우선=components_prefer / 합계우선=total_prefer)",
            "BS_TOL_ABS": f"{cfg['BS_TOL_ABS']:,}",
            "BS_TOL_RATE": f"{cfg['BS_TOL_RATE']}",
            "BS_CONTRA_POLICY": f"{cfg['BS_CONTRA_POLICY']} (등식검증은 Contra 뺄셈 규칙 반영)",
            "TOTAL_REDUCE": f"{cfg['TOTAL_REDUCE']}",
            "NAME_RULES": f"{len(NAME_RULES)}개 적용",
            "BS_OVERRIDE 파일": f"{cfg.get('BS_OVERRIDE_FILE')}, 규칙 수={len(BS_OVERRIDE)}",
        }
        pd.DataFrame({"설명": list(meta_info.values())}, index=list(meta_info.keys())).to_excel(xw, sheet_name="Meta")

        # Hide helper sheets
        for name in xw.book.sheetnames:
            if any(k in name for k in ["원본", "리포트", "매핑상세", "예외", "Meta", "등식검증", "컬럼그대로"]):
                xw.book[name].sheet_state = "hidden"

def write_formatted_sheet(xw: pd.ExcelWriter, sheet_name: str, df: pd.DataFrame, pin_df: Optional[pd.DataFrame] = None, group_by_top_group: bool = False):
    if df is None or df.empty:
        pd.DataFrame([{"안내": "해당 연도 데이터 없음"}]).to_excel(xw, sheet_name=sheet_name, index=False)
        return

    start_row = 0
    if pin_df is not None and not pin_df.empty:
        pin_df.to_excel(xw, sheet_name=sheet_name, index=False)
        start_row = len(pin_df) + 2

    df.to_excel(xw, sheet_name=sheet_name, startrow=start_row)
    ws = xw.book[sheet_name]

    # Styling
    bold_font = Font(bold=True)
    num_format = '#,##0'

    for r_idx, row in enumerate(ws.iter_rows(min_row=start_row + 2, max_row=ws.max_row, min_col=1, max_col=ws.max_column), start=start_row + 2):
        for c_idx, cell in enumerate(row):
            if isinstance(cell.value, (int, float)):
                cell.number_format = num_format
            if c_idx == 0:  # First column
                cell.font = bold_font

    if pin_df is not None and not pin_df.empty:
        for row in ws.iter_rows(min_row=1, max_row=len(pin_df) + 1, min_col=1, max_col=1):
            row[0].font = bold_font

    if group_by_top_group and "top_group" in df.columns:
        tg_col_idx = list(df.reset_index().columns).index("top_group") + 1
        current_group, block_start = None, None
        for r_idx in range(start_row + 2, ws.max_row + 2):
            group_val = ws.cell(row=r_idx, column=tg_col_idx).value
            if group_val != current_group:
                if current_group is not None:
                    ws.row_dimensions.group(block_start, r_idx - 1, outline_level=1)
                current_group, block_start = group_val, r_idx
        if current_group is not None:
             ws.row_dimensions.group(block_start, ws.max_row + 1, outline_level=1)

    ws.freeze_panes = 'B3' if pin_df is None else f'B{len(pin_df) + 3}'

    for col in ws.columns:
        max_length = max(len(str(cell.value)) for cell in col if cell.value)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(10, max_length + 2), 50)

# ── 메인 실행 ───────────────────────────────────────────────────
def main():
    print("＝ OPEN DART 재무제표 Phase 2 (등식검증 보정 + 연도별 탭 + 서식) → 엑셀 ＝\n")
    cfg = load_config()
    api_key = cfg["API_KEY"]

    company, start, end, fs_api = get_user_inputs()
    years = list(range(start, end + 1))

    xml_path = ensure_corp_xml(api_key)
    corp_code, corp_name, stock = pick_corp(xml_path, company)
    print(f"\n▶ 선택: {corp_name} (corp_code={corp_code}, stock={stock or '-'}) / {fs_api}\n")

    bs_raw, flows = fetch_financial_data(api_key, corp_code, years, fs_api)

    is_cf_dfs = process_is_cf_statements(flows, years, cfg)
    bs_dfs = process_bs_statement(bs_raw, years, cfg)

    all_dfs = {**is_cf_dfs, **bs_dfs}
    out_fn = f"{corp_name}_{USER_FS_TO_API.get(fs_api, 'OFS')}_{start}-{end}_{datetime.now():%Y%m%d%H%M}.xlsx"

    write_excel_report(out_fn, all_dfs, cfg, years)
    print(f"\n✅ 완료! '{out_fn}' 파일을 확인하세요.")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n사용자 취소.")
    except Exception as e:
        print(f"\n❌ 오류 발생: {e}")
        import traceback; traceback.print_exc()
