# -*- coding: utf-8 -*-
"""
네트워크와 실제 인증키 없이 수집 파이프라인 전체를 점검하는 오프라인 테스트.

가상 응답(fake_http_get)으로 collect_data.py의 all 단계를 두 번 실행해
  1) 모든 단계가 끝까지 도는지,
  2) 두 번째 실행은 이미 받은 파일을 건너뛰어 API를 다시 부르지 않는지,
  3) 저장된 어떤 파일(로그 포함)에도 인증키가 남지 않는지,
  4) check_data.py 보고서가 표본, 4분기 재구성, 정정공시, 결측을 제대로 잡는지
확인합니다. 응답에 나오는 회사와 숫자는 모두 가상입니다.

실행:  python tests/test_offline.py
"""
import importlib.util
import io
import json
import os
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import parse_qs, urlparse

ROOT = Path(__file__).resolve().parents[1]
FAKE_KEY = "f0e1d2c3b4" * 4

# 가상 회사: 표본은 90000001(C303/유가), 90000002(C28/코스닥) 두 곳
FIRMS = {
    "90000001": dict(corp_name="가상부품", stock_code="900001", corp_cls="Y", induty_code="30392", acc_mt="12"),
    "90000002": dict(corp_name="가상전기", stock_code="900002", corp_cls="K", induty_code="28111", acc_mt="12"),
    "90000003": dict(corp_name="가상반도체", stock_code="900003", corp_cls="Y", induty_code="264", acc_mt="12"),   # 업종 밖
    "90000005": dict(corp_name="가상기계", stock_code="900005", corp_cls="K", induty_code="29199", acc_mt="06"),    # 6월 결산
}
UNLISTED = "90000004"
DATA_YEARS = {"2023", "2024"}
AMENDED_ANNUAL = "20250601000002"   # 90000002의 2024 사업보고서 정정본


def corpcode_zip():
    rows = ["<list><corp_code>%s</corp_code><corp_name>%s</corp_name><stock_code>%s</stock_code>"
            "<modify_date>20260101</modify_date></list>" % (c, f["corp_name"], f["stock_code"])
            for c, f in FIRMS.items()]
    rows.append("<list><corp_code>%s</corp_code><corp_name>비상장</corp_name><stock_code> </stock_code>"
                "<modify_date>20260101</modify_date></list>" % UNLISTED)
    xml = '<?xml version="1.0" encoding="UTF-8"?><result>%s</result>' % "".join(rows)
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w") as z:
        z.writestr("CORPCODE.xml", xml.encode("utf-8"))
    return b.getvalue()


def multi_rows(code, year, rc):
    """분기 매출 100억(회사2는 50억), 영업이익률 8%. 3분기는 누적값, 사업보고서는 연간값."""
    q_sales = 10_000_000_000 if code == "90000001" else 5_000_000_000
    n = {"11013": 1, "11012": 2, "11014": 3, "11011": 4}[rc]
    rows = []
    for fs in ("OFS", "CFS"):
        scale = 1.0 if fs == "OFS" else 1.2
        for acc, per_q in (("매출액", q_sales), ("영업이익", q_sales * 0.08), ("당기순이익", q_sales * 0.05)):
            this = per_q * scale * (4 if rc == "11011" else 1)
            row = {"corp_code": code, "bsns_year": year, "reprt_code": rc, "fs_div": fs,
                   "account_nm": acc, "thstrm_amount": "{:,.0f}".format(this),
                   "rcept_no": AMENDED_ANNUAL if (code == "90000002" and year == "2024" and rc == "11011")
                   else "%s0320%06d" % (int(year) + 1, int(code[-2:]))}
            if rc != "11011":
                row["thstrm_add_amount"] = "{:,.0f}".format(per_q * scale * n)
            rows.append(row)
        rows.append({"corp_code": code, "bsns_year": year, "reprt_code": rc, "fs_div": fs,
                     "account_nm": "자산총계", "thstrm_amount": "{:,.0f}".format(q_sales * 6 * scale),
                     "rcept_no": "x"})
    return rows


def filing_pages(code, page):
    n = int(code[-2:])
    p1 = [{"corp_code": code, "report_nm": "사업보고서 (2014.12)", "rcept_no": "201503310001%02d" % n,
           "rcept_dt": "20150331", "rm": "연"},   # 기준연도(2015) 이전이라 원문을 받지 않아야 함
          {"corp_code": code, "report_nm": "사업보고서 (2015.12)", "rcept_no": "201603310001%02d" % n,
           "rcept_dt": "20160331", "rm": "연"}]
    p2 = [{"corp_code": code, "report_nm": "[기재정정]사업보고서 (2015.12)", "rcept_no": "201606010002%02d" % n,
           "rcept_dt": "20160601", "rm": "연"},
          {"corp_code": code, "report_nm": "사업보고서 (2024.12)", "rcept_no": "202503200000%02d" % n,
           "rcept_dt": "20250320", "rm": "연"}]
    if code == "90000002":
        p2.append({"corp_code": code, "report_nm": "[기재정정]사업보고서 (2024.12)", "rcept_no": AMENDED_ANNUAL,
                   "rcept_dt": "20250601", "rm": "연"})
    rows = p1 if page == 1 else p2
    return {"status": "000", "message": "정상", "page_no": page, "page_count": 100,
            "total_count": len(p1) + len(p2), "total_page": 2, "list": rows}


CALLS = []


def fake_http_get(url, timeout=90):
    CALLS.append(url)
    u = urlparse(url)
    q = {k: v[0] for k, v in parse_qs(u.query).items()}
    if "fred.stlouisfed.org" in u.netloc:
        s = q["id"]
        return ("observation_date,%s\n2024-01-01,100.0\n2024-02-01,101.5\n2024-03-01,.\n" % s).encode()
    assert q.get("crtfc_key") == FAKE_KEY, "DART 호출에 키가 빠짐"
    ep = u.path.rsplit("/", 1)[-1]
    if ep == "corpCode.xml":
        return corpcode_zip()
    if ep == "company.json":
        f = FIRMS.get(q["corp_code"])
        d = dict(status="000", message="정상", **f) if f else {"status": "013", "message": "없음"}
        return json.dumps(d, ensure_ascii=False).encode()
    if ep == "fnlttMultiAcnt.json":
        if q["bsns_year"] not in DATA_YEARS:
            return json.dumps({"status": "013", "message": "조회된 데이타가 없습니다."}, ensure_ascii=False).encode()
        rows = [r for c in q["corp_code"].split(",") if c in ("90000001", "90000002")
                for r in multi_rows(c, q["bsns_year"], q["reprt_code"])]
        return json.dumps({"status": "000", "message": "정상", "list": rows}, ensure_ascii=False).encode()
    if ep == "list.json":
        return json.dumps(filing_pages(q["corp_code"], int(q.get("page_no", "1"))), ensure_ascii=False).encode()
    if ep == "document.xml":
        b = io.BytesIO()
        with zipfile.ZipFile(b, "w") as z:
            z.writestr("%s.xml" % q["rcept_no"], "<DOCUMENT>원재료 및 생산설비</DOCUMENT>".encode("utf-8"))
        return b.getvalue()
    if ep == "fnlttSinglAcntAll.json":
        # 90000001은 2015년이 조회되는 경우(이때도 2016년을 따로 받아야 함), 90000002는 2015년이 없는 경우
        if q["bsns_year"] == "2015" and q["corp_code"] == "90000002":
            return json.dumps({"status": "013", "message": "없음"}, ensure_ascii=False).encode()
        rows = [{"account_id": "ifrs-full_Revenue", "account_nm": "매출액", "thstrm_amount": "1"},
                {"account_id": "ifrs-full_CostOfSales", "account_nm": "매출원가", "thstrm_amount": "1"}]
        return json.dumps({"status": "000", "message": "정상", "list": rows}, ensure_ascii=False).encode()
    raise AssertionError("예상하지 못한 호출: " + ep)


def load(path, name):
    spec = importlib.util.spec_from_file_location(name, str(path))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def main():
    tmp = Path(tempfile.mkdtemp(prefix="collect_test_"))
    try:
        for f in ("collect_data.py", "check_data.py"):
            shutil.copy(ROOT / f, tmp / f)
        os.environ["DART_API_KEY"] = FAKE_KEY
        cd = load(tmp / "collect_data.py", "collect_data_under_test")
        cd.SLEEP_SEC = 0
        cd.http_get = fake_http_get

        sys.argv = ["collect_data.py", "all"]
        cd.main()
        first = len(CALLS)
        CALLS.clear()
        cd.CALLS = 0
        cd.main()
        resume = len(CALLS)

        raw = tmp / "data_raw"
        leaks = [str(p.relative_to(tmp)) for p in raw.rglob("*")
                 if p.is_file() and FAKE_KEY.encode() in p.read_bytes()]

        ck = load(tmp / "check_data.py", "check_data_under_test")
        ck.main()
        report = (raw / "collection_report.txt").read_text(encoding="utf-8")
        import csv
        with open(raw / "dart" / "docs" / "base_year_reports.csv", encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        base_ok = (len(rows) == 4 and {r["base_fy"] for r in rows} == {"2015"}
                   and not any(r["rcept_no"].startswith("2015033") for r in rows))

        checks = [
            ("첫 실행에서 API 호출", first > 0),
            ("두 번째 실행은 호출 0회", resume == 0),
            ("저장 파일에 키 없음", not leaks),
            ("표본 2개(업종·결산월 필터)", "표본 2개" in report),
            ("4분기 재구성 2023·2024", "{'2023': 2, '2024': 2}" in report),
            ("정정본 기준 연간 값 1건 탐지", "정정 보고서 기준인 기업-연도: 1" in report),
            ("매출원가 계정 2개", "매출원가 계정 있음 2개" in report),
            ("FRED 결측 표시", "결측 1" in report),
            ("기준연도 2015 사업보고서만 원문 수집", base_ok),
            ("2016년 매출원가를 두 기업 모두 확보", "2016년 매출원가 확보(사전 원가율용) 2개" in report),
        ]
        print("\n" + "=" * 50)
        print("첫 실행 호출 %d회, 재실행 호출 %d회, 키 노출 파일 %s" % (first, resume, leaks or "없음"))
        failed = [name for name, ok in checks if not ok]
        for name, ok in checks:
            print("[%s] %s" % ("통과" if ok else "실패", name))
        if failed:
            print("\n--- 보고서 ---\n" + report)
            sys.exit(1)
        print("모든 점검 통과")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
