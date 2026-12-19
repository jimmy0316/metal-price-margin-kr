# -*- coding: utf-8 -*-
"""
금속가격·영업이익률 연구용 원자료 수집 스크립트 (OpenDART + FRED)

- 파이썬 표준 라이브러리만 사용합니다 (추가 설치 불필요, Python 3.8 이상).
- OpenDART 인증키는 환경변수 DART_API_KEY에서만 읽습니다.
  키 값은 화면, 로그, 저장 파일 어디에도 남기지 않습니다.
- 중간에 멈춰도 같은 명령을 다시 실행하면 이미 받은 파일은 건너뛰고 이어서 받습니다.

사용법 (Anaconda Prompt에서 이 파일이 있는 폴더로 이동한 뒤):
  python collect_data.py check-key    키 설정 확인 (호출 1회, 키 값은 출력하지 않음)
  python collect_data.py all          전체 수집
  python collect_data.py <단계>        단계별 실행
      corpcodes  companies  sample  multi  filings  docs  fsall  fred
"""
import csv
import hashlib
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path

# ----------------------------------------------------------------------------
# 설정 (표본 정의)
# ----------------------------------------------------------------------------
BASE = Path(__file__).resolve().parent
RAW = BASE / "data_raw"
DART_API = "https://opendart.fss.or.kr/api/"
FRED_CSV = "https://fred.stlouisfed.org/graph/fredgraph.csv?id="

MARKETS = ("Y", "K")          # Y=유가증권, K=코스닥 (N=코넥스, E=기타 제외)
ACC_MONTH = "12"              # 12월 결산
# 업종코드(KSIC) 접두 일치. 순서대로 검사.
KSIC_GROUPS = [("C303", "303"), ("C25", "25"), ("C28", "28"), ("C29", "29")]
YEARS = list(range(2015, 2027))
REPORTS = ["11013", "11012", "11014", "11011"]   # 1분기, 반기, 3분기, 사업보고서
REPORT_ORDER = {"11013": 1, "11012": 2, "11014": 3, "11011": 4}
LAST_AVAILABLE = (2026, 3)    # 2026년 사업보고서는 2027년 3월에 제출되므로 제외
FILING_START = "20150101"
BASE_FY_MIN = 2015            # 노출도 기준연도: 산업연관표와 같은 2015 사업보고서(2016년 3월 제출)부터
FRED_SERIES = ["PCOPPUSDM", "PALUMUSDM", "PNICKUSDM", "PIORECRUSDM",
               "PZINCUSDM", "EXKOUS"]

SLEEP_SEC = 0.4               # 호출 간격 (분당 약 100~150회)
DAILY_BUDGET = 18000          # OpenDART 일일 한도(키당 2만 건)보다 낮게 잡은 안전선
STOP_CODES = {
    "010": "등록되지 않은 키",
    "011": "사용할 수 없는 키",
    "012": "접근할 수 없는 IP",
    "020": "요청 제한 초과 (일일 한도)",
    "901": "개인정보 보유기간이 만료된 계정의 키",
}
RETRY_CODES = {"800", "900"}  # 시스템 점검, 정의되지 않은 오류
UA = "Mozilla/5.0 (academic data collection; undergraduate research)"

KEY = ""
CALLS = 0
LOG_PATH = None


class StopCollection(Exception):
    pass


# ----------------------------------------------------------------------------
# 공통 도구
# ----------------------------------------------------------------------------
def redact(text):
    text = str(text)
    if KEY:
        text = text.replace(KEY, "***")
    return text


def log(msg):
    global LOG_PATH
    if LOG_PATH is None:
        (RAW / "logs").mkdir(parents=True, exist_ok=True)
        LOG_PATH = RAW / "logs" / ("collect_%s.log" % datetime.now().strftime("%Y%m%d"))
    line = "[%s] %s" % (datetime.now().strftime("%H:%M:%S"), redact(msg))
    print(line, flush=True)
    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def load_key():
    global KEY
    k = os.environ.get("DART_API_KEY", "").strip()
    if not k:
        print("DART_API_KEY 환경변수가 없습니다.\n"
              "  1) Windows 검색창에 '계정의 환경 변수 편집'을 입력해 엽니다.\n"
              "  2) 사용자 변수 > 새로 만들기: 이름 DART_API_KEY, 값은 발급받은 키.\n"
              "  3) Anaconda Prompt를 완전히 닫고 새로 연 뒤 다시 실행하세요.")
        sys.exit(1)
    if len(k) != 40:
        print("주의: 키 길이가 40자가 아닙니다 (%d자). 앞뒤 공백이나 따옴표가 들어갔는지 확인하세요." % len(k))
    KEY = k


def safe_params(params):
    return {k: v for k, v in params.items() if k != "crtfc_key"}


def sha256(data):
    return hashlib.sha256(data).hexdigest()


def save(rel, data, source, params):
    """원자료를 저장하고 manifest.csv에 기록 (키는 기록하지 않음)."""
    p = RAW / rel
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_name(p.name + ".part")
    tmp.write_bytes(data)
    os.replace(str(tmp), str(p))
    man = RAW / "manifest.csv"
    new = not man.exists()
    with open(man, "a", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["path", "bytes", "sha256", "source", "params", "downloaded_at_utc"])
        w.writerow([rel, len(data), sha256(data), source,
                    json.dumps(safe_params(params), ensure_ascii=False),
                    datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")])


def http_get(url, timeout=90):
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def parse_status(data):
    """OpenDART 응답에서 status 추출. ZIP이면 정상(000)."""
    if data[:2] == b"PK":
        return "000", None
    try:
        j = json.loads(data.decode("utf-8"))
        return str(j.get("status")), j
    except Exception:
        pass
    try:
        root = ET.fromstring(data)
        st = root.findtext("status")
        return str(st), {"status": st, "message": root.findtext("message")}
    except Exception:
        return "PARSE_ERROR", None


def dart_call(endpoint, params):
    """OpenDART 호출. 반환: (status, raw_bytes, parsed_json_or_None)"""
    global CALLS
    if CALLS >= DAILY_BUDGET:
        raise StopCollection("이번 실행의 호출 예산(%d회)에 도달했습니다. 내일 같은 명령으로 이어서 받으세요." % DAILY_BUDGET)
    q = dict(params)
    q["crtfc_key"] = KEY
    url = DART_API + endpoint + "?" + urllib.parse.urlencode(q)
    last = "unknown"
    for attempt in range(1, 5):
        try:
            CALLS += 1
            data = http_get(url)
        except urllib.error.HTTPError as e:
            last = "HTTP %s" % e.code
            log("  %s 응답 오류(%s) %s, %d/4회차 재시도" % (endpoint, last, safe_params(params), attempt))
            time.sleep(5 * attempt)
            continue
        except Exception as e:  # 네트워크 오류: 메시지에 URL이 섞이지 않도록 형식명만 기록
            last = type(e).__name__
            log("  %s 네트워크 오류(%s) %s, %d/4회차 재시도" % (endpoint, last, safe_params(params), attempt))
            time.sleep(5 * attempt)
            continue
        finally:
            time.sleep(SLEEP_SEC)
        st, j = parse_status(data)
        if st in STOP_CODES:
            raise StopCollection("OpenDART 상태 %s: %s. 수집을 멈춥니다." % (st, STOP_CODES[st]))
        if st in RETRY_CODES:
            last = "status %s" % st
            log("  %s 일시 오류(status %s), %d/4회차 재시도" % (endpoint, st, attempt))
            time.sleep(10 * attempt)
            continue
        return st, data, j
    log("  %s 실패(%s) %s: 다음 실행 때 다시 시도합니다." % (endpoint, last, safe_params(params)))
    return "FAILED", b"", None


def file_status(p):
    """저장된 OpenDART JSON 파일의 status. 없거나 깨졌으면 None."""
    if not p.exists():
        return None
    try:
        return str(json.loads(p.read_text(encoding="utf-8")).get("status"))
    except Exception:
        return None


def read_csv(p):
    with open(p, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def write_csv(p, rows, fields):
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            w.writerow(r)


def ksic_group(code):
    code = (code or "").strip()
    for name, prefix in KSIC_GROUPS:
        if code.startswith(prefix):
            return name
    return ""


def sample_codes():
    p = RAW / "dart" / "sample_firms.csv"
    if not p.exists():
        raise StopCollection("sample_firms.csv가 없습니다. 먼저 'sample' 단계를 실행하세요.")
    return sorted(r["corp_code"] for r in read_csv(p))


# ----------------------------------------------------------------------------
# 단계 1. 고유번호 목록
# ----------------------------------------------------------------------------
def step_corpcodes():
    log("[1/8] 고유번호 목록(corpCode.xml)")
    zp = RAW / "dart" / "corpCode.zip"
    if not (zp.exists() and zipfile.is_zipfile(str(zp))):
        st, data, j = dart_call("corpCode.xml", {})
        if st != "000" or data[:2] != b"PK":
            log("  실패: status %s %s" % (st, (j or {}).get("message", "")))
            return
        save("dart/corpCode.zip", data, "corpCode.xml", {})
    with zipfile.ZipFile(str(zp)) as z:
        name = [n for n in z.namelist() if n.lower().endswith(".xml")][0]
        root = ET.fromstring(z.read(name))
    rows = []
    for el in root.iter("list"):
        sc = (el.findtext("stock_code") or "").strip()
        if sc:
            rows.append({"corp_code": (el.findtext("corp_code") or "").strip(),
                         "corp_name": (el.findtext("corp_name") or "").strip(),
                         "stock_code": sc,
                         "modify_date": (el.findtext("modify_date") or "").strip()})
    write_csv(RAW / "dart" / "listed_corp_codes.csv", rows,
              ["corp_code", "corp_name", "stock_code", "modify_date"])
    log("  종목코드가 있는 회사 %d개" % len(rows))


# ----------------------------------------------------------------------------
# 단계 2. 기업개황 (업종코드·결산월·시장구분)
# ----------------------------------------------------------------------------
def step_companies():
    log("[2/8] 기업개황(company.json)")
    rows = read_csv(RAW / "dart" / "listed_corp_codes.csv")
    todo = [r["corp_code"] for r in rows
            if file_status(RAW / "dart" / "company" / ("%s.json" % r["corp_code"])) not in ("000", "013")]
    log("  전체 %d개 중 남은 %d개 (예상 %.0f분)" % (len(rows), len(todo), len(todo) * 0.7 / 60))
    for i, code in enumerate(todo, 1):
        params = {"corp_code": code}
        st, data, j = dart_call("company.json", params)
        if st in ("000", "013"):
            save("dart/company/%s.json" % code, data, "company.json", params)
        else:
            log("  %s status %s" % (code, st))
        if i % 200 == 0:
            log("  진행 %d/%d" % (i, len(todo)))


# ----------------------------------------------------------------------------
# 단계 3. 표본 확정 (오프라인 처리, 호출 없음)
# ----------------------------------------------------------------------------
def step_sample():
    log("[3/8] 표본 확정")
    rows = read_csv(RAW / "dart" / "listed_corp_codes.csv")
    allc, sample, missing = [], [], 0
    for r in rows:
        p = RAW / "dart" / "company" / ("%s.json" % r["corp_code"])
        if file_status(p) != "000":
            missing += 1
            continue
        j = json.loads(p.read_text(encoding="utf-8"))
        rec = {"corp_code": r["corp_code"], "corp_name": j.get("corp_name", ""),
               "stock_code": (j.get("stock_code") or "").strip(),
               "corp_cls": j.get("corp_cls", ""), "induty_code": (j.get("induty_code") or "").strip(),
               "acc_mt": (j.get("acc_mt") or "").strip()}
        rec["ksic_group"] = ksic_group(rec["induty_code"])
        allc.append(rec)
        if rec["corp_cls"] in MARKETS and rec["acc_mt"] == ACC_MONTH and rec["ksic_group"]:
            sample.append(rec)
    fields = ["corp_code", "corp_name", "stock_code", "corp_cls", "induty_code", "acc_mt", "ksic_group"]
    write_csv(RAW / "dart" / "listed_companies.csv", allc, fields)
    sample.sort(key=lambda x: x["corp_code"])
    write_csv(RAW / "dart" / "sample_firms.csv", sample, fields)
    if missing:
        log("  주의: 기업개황이 없는 회사 %d개. 'companies' 단계를 다시 실행하세요." % missing)
    counts = {}
    for s in sample:
        k = (s["ksic_group"], s["corp_cls"])
        counts[k] = counts.get(k, 0) + 1
    log("  표본 %d개 (업종·시장별: %s)" % (len(sample), ", ".join(
        "%s/%s %d" % (g, m, n) for (g, m), n in sorted(counts.items()))))


# ----------------------------------------------------------------------------
# 단계 4. 다중회사 주요계정 (분기 패널 원자료)
# ----------------------------------------------------------------------------
def load_batches(codes):
    bp = RAW / "dart" / "multi" / "batches.json"
    batches = json.loads(bp.read_text(encoding="utf-8")) if bp.exists() else []
    have = {c for b in batches for c in b}
    new = [c for c in codes if c not in have]
    for i in range(0, len(new), 100):
        batches.append(new[i:i + 100])
    bp.parent.mkdir(parents=True, exist_ok=True)
    bp.write_text(json.dumps(batches, ensure_ascii=False, indent=0), encoding="utf-8")
    return batches


def step_multi():
    log("[4/8] 다중회사 주요계정(fnlttMultiAcnt.json), 2015~2026")
    batches = load_batches(sample_codes())
    periods = [(y, rc) for y in YEARS for rc in REPORTS
               if (y, REPORT_ORDER[rc]) <= LAST_AVAILABLE]
    todo = [(y, rc, b) for (y, rc) in periods for b in range(len(batches))
            if file_status(RAW / "dart" / "multi" / ("%d_%s_b%02d.json" % (y, rc, b + 1))) not in ("000", "013")]
    log("  기간 %d개 x 묶음 %d개, 남은 호출 %d회" % (len(periods), len(batches), len(todo)))
    for (y, rc, b) in todo:
        params = {"corp_code": ",".join(batches[b]), "bsns_year": str(y), "reprt_code": rc}
        st, data, j = dart_call("fnlttMultiAcnt.json", params)
        if st in ("000", "013"):
            save("dart/multi/%d_%s_b%02d.json" % (y, rc, b + 1), data, "fnlttMultiAcnt.json", params)
            if st == "000":
                log("  %d %s 묶음%02d: %d행" % (y, rc, b + 1, len(j.get("list", []))))
            else:
                log("  %d %s 묶음%02d: 자료 없음(013)" % (y, rc, b + 1))
        else:
            log("  %d %s 묶음%02d: status %s" % (y, rc, b + 1, st))


# ----------------------------------------------------------------------------
# 단계 5. 정기공시 목록 (원판·정정 접수번호와 날짜)
# ----------------------------------------------------------------------------
def fetch_filings(code, bgn_de, end_de):
    """한 기간의 정기공시 목록을 모든 페이지에 걸쳐 받음. 반환: (status, rows, last_params)"""
    rows, page, params = [], 1, {}
    while True:
        params = {"corp_code": code, "bgn_de": bgn_de, "end_de": end_de,
                  "pblntf_ty": "A", "last_reprt_at": "N",
                  "page_no": str(page), "page_count": "100"}
        st, data, j = dart_call("list.json", params)
        if st == "013":
            return ("000" if rows else "013"), rows, params
        if st != "000":
            return st, rows, params
        rows.extend(j.get("list", []))
        if page >= int(j.get("total_page", 1) or 1):
            return "000", rows, params
        page += 1


def step_filings():
    log("[5/8] 정기공시 목록(list.json), 원판·정정 포함")
    end_de = datetime.now().strftime("%Y%m%d")
    codes = sample_codes()
    todo = [c for c in codes if file_status(RAW / "dart" / "filings" / ("%s.json" % c)) not in ("000", "013")]
    log("  %d개 기업 중 남은 %d개" % (len(codes), len(todo)))
    for i, code in enumerate(todo, 1):
        ok = True
        st, rows, last_params = fetch_filings(code, FILING_START, end_de)
        if st not in ("000", "013"):
            # 전체 기간 조회가 거부되면 연도별로 나눠서 다시 받음
            log("  %s 전체 기간 조회 status %s, 연도별로 나눠 받습니다." % (code, st))
            rows = []
            for y in range(int(FILING_START[:4]), int(end_de[:4]) + 1):
                st_y, rows_y, last_params = fetch_filings(
                    code, "%d0101" % y, min("%d1231" % y, end_de))
                if st_y not in ("000", "013"):
                    ok = False
                    log("  %s %d년 status %s" % (code, y, st_y))
                    break
                rows.extend(rows_y)
        if ok:
            out = {"status": "000" if rows else "013", "corp_code": code,
                   "bgn_de": FILING_START, "end_de": end_de, "list": rows}
            save("dart/filings/%s.json" % code,
                 json.dumps(out, ensure_ascii=False).encode("utf-8"), "list.json", last_params)
        if i % 100 == 0:
            log("  진행 %d/%d" % (i, len(todo)))


# ----------------------------------------------------------------------------
# 단계 6. 기준연도 사업보고서 원문 (노출도 추출용, 봄 학기 확장 대비)
# ----------------------------------------------------------------------------
PERIOD_RE = re.compile(r"\((\d{4})\.(\d{2})\)")


def base_year_reports(code):
    p = RAW / "dart" / "filings" / ("%s.json" % code)
    if file_status(p) != "000":
        return None, []
    rows = json.loads(p.read_text(encoding="utf-8"))["list"]
    annual = []
    for r in rows:
        nm = r.get("report_nm", "")
        m = PERIOD_RE.search(nm)
        if "사업보고서" not in nm or not m or "철" in (r.get("rm") or ""):
            continue
        fy = int(m.group(1))
        if fy >= BASE_FY_MIN:
            annual.append((fy, r))
    if not annual:
        return None, []
    base = min(fy for fy, _ in annual)
    cands = sorted((r for fy, r in annual if fy == base), key=lambda r: r["rcept_no"])
    picks = [("original", cands[0])]
    if len(cands) > 1:
        picks.append(("latest", cands[-1]))
    return base, picks


def step_docs():
    log("[6/8] 기준연도 사업보고서 원문(document.xml)")
    codes = sample_codes()
    table = []
    for i, code in enumerate(codes, 1):
        base, picks = base_year_reports(code)
        if base is None:
            log("  %s: 기준연도 사업보고서를 공시목록에서 못 찾음" % code)
            continue
        for kind, r in picks:
            rel = "dart/docs/%s_%d_%s.zip" % (code, base, r["rcept_no"])
            table.append({"corp_code": code, "base_fy": base, "kind": kind,
                          "rcept_no": r["rcept_no"], "rcept_dt": r.get("rcept_dt", ""),
                          "report_nm": r.get("report_nm", ""), "file": rel})
            p = RAW / rel
            if p.exists() and zipfile.is_zipfile(str(p)):
                continue
            params = {"rcept_no": r["rcept_no"]}
            st, data, j = dart_call("document.xml", params)
            if st == "000" and data[:2] == b"PK":
                save(rel, data, "document.xml", params)
            else:
                log("  %s %s: status %s %s" % (code, r["rcept_no"], st, (j or {}).get("message", "")))
        if i % 100 == 0:
            log("  진행 %d/%d" % (i, len(codes)))
    write_csv(RAW / "dart" / "docs" / "base_year_reports.csv", table,
              ["corp_code", "base_fy", "kind", "rcept_no", "rcept_dt", "report_nm", "file"])
    log("  원문 목록 %d건 기록" % len(table))


# ----------------------------------------------------------------------------
# 단계 7. 기준연도 전체 재무제표(별도) - 매출원가 등
# ----------------------------------------------------------------------------
COST_RATIO_YEAR = 2016        # 비교 모형의 사전 원가율(매출원가/매출) 기준연도


def _fetch_fsall(code, y):
    """연간 별도 전체 재무제표 1건. 이미 받은 파일(정상·자료없음)은 다시 부르지 않는다. 상태 코드를 돌려준다."""
    rel = "dart/fsall/%s_%d_11011_OFS.json" % (code, y)
    st0 = file_status(RAW / rel)
    if st0 in ("000", "013"):
        return st0
    params = {"corp_code": code, "bsns_year": str(y), "reprt_code": "11011", "fs_div": "OFS"}
    st, data, j = dart_call("fnlttSinglAcntAll.json", params)
    if st in ("000", "013"):
        save(rel, data, "fnlttSinglAcntAll.json", params)
    else:
        log("  %s %d: status %s" % (code, y, st))
    return st


def step_fsall():
    """두 목적을 따로 채운다.
    (1) 노출도 검증용: 기준연도(2015)부터 처음으로 조회되는 해의 전체 재무제표(최대 3개 연도 시도)
    (2) 사전 원가율용: 2016년 전체 재무제표 — (1)에서 앞선 해가 조회돼도 별도로 받는다
    """
    log("[7/8] 전체 재무제표(fnlttSinglAcntAll.json, 별도): 기준연도 + %d년(사전 원가율)" % COST_RATIO_YEAR)
    codes = sample_codes()
    for i, code in enumerate(codes, 1):
        base, _ = base_year_reports(code)
        y0 = max(base or 2015, 2015)   # 이 API는 2015년 자료부터 제공
        for y in (y0, y0 + 1, y0 + 2):
            st = _fetch_fsall(code, y)
            if st == "000" or st not in ("013",):
                break
        _fetch_fsall(code, COST_RATIO_YEAR)
        if i % 100 == 0:
            log("  진행 %d/%d" % (i, len(codes)))


# ----------------------------------------------------------------------------
# 단계 8. FRED 금속가격·환율 (키 불필요)
# ----------------------------------------------------------------------------
def step_fred():
    log("[8/8] FRED 금속가격 5종 + 원/달러(EXKOUS)")
    for s in FRED_SERIES:
        rel = "fred/%s.csv" % s
        if (RAW / rel).exists() and (RAW / rel).stat().st_size > 0:
            continue
        try:
            data = http_get(FRED_CSV + s)
        except Exception as e:
            log("  %s 실패(%s). 웹에서 직접 받아도 됩니다: https://fred.stlouisfed.org/series/%s"
                % (s, type(e).__name__, s))
            continue
        head = data[:200].decode("utf-8", "replace")
        if s not in head:
            log("  %s: 예상한 CSV가 아닙니다. 웹에서 직접 받아 주세요." % s)
            continue
        save(rel, data, "fredgraph.csv", {"id": s})
        n = data.decode("utf-8", "replace").strip().count("\n")
        log("  %s %d행" % (s, n))


# ----------------------------------------------------------------------------
def check_key():
    st, data, j = dart_call("company.json", {"corp_code": "00126380"})
    if st == "000":
        print("키 확인 완료: 정상 응답(000). 키 값은 출력하지 않았습니다.")
    else:
        print("키 확인 실패: status %s %s" % (st, (j or {}).get("message", "")))


STEPS = [("corpcodes", step_corpcodes), ("companies", step_companies), ("sample", step_sample),
         ("multi", step_multi), ("filings", step_filings), ("docs", step_docs),
         ("fsall", step_fsall), ("fred", step_fred)]


def main():
    args = sys.argv[1:]
    if not args or args[0] in ("-h", "--help", "help"):
        print(__doc__)
        return
    cmd = args[0]
    names = [n for n, _ in STEPS]
    if cmd not in names + ["all", "check-key"]:
        print("알 수 없는 명령: %s\n가능한 명령: check-key, all, %s" % (cmd, ", ".join(names)))
        return
    RAW.mkdir(parents=True, exist_ok=True)
    if cmd != "fred":
        load_key()
    t0 = time.time()
    try:
        if cmd == "check-key":
            check_key()
            return
        for name, fn in STEPS:
            if cmd in ("all", name):
                fn()
        log("완료. OpenDART 호출 %d회, %.1f분. 다음: python check_data.py" % (CALLS, (time.time() - t0) / 60))
    except StopCollection as e:
        log("중단: %s" % e)
        log("OpenDART 호출 %d회. 같은 명령을 다시 실행하면 이어서 받습니다." % CALLS)
    except KeyboardInterrupt:
        log("사용자가 중단했습니다. 같은 명령을 다시 실행하면 이어서 받습니다.")


if __name__ == "__main__":
    main()
