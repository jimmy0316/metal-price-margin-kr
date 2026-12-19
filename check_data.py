# -*- coding: utf-8 -*-
"""
수집 결과 점검 스크립트 (호출 없음, 키 불필요)

사용법:  python check_data.py
결과:    화면 출력 + data_raw/collection_report.txt
         이 보고서에는 키나 개인정보가 없으므로 그대로 공유해도 됩니다.
"""
import csv
import json
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
RAW = BASE / "data_raw"
CORE = ["매출액", "영업이익", "자산총계"]
REPORT_NM = {"11013": "1Q", "11012": "2Q(반기)", "11014": "3Q", "11011": "연간"}
OUT = []


def say(s=""):
    print(s)
    OUT.append(s)


def read_csv(p):
    with open(p, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def load_json(p):
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return None


def to_num(s):
    if s is None:
        return None
    s = str(s).replace(",", "").strip()
    if s in ("", "-"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def main():
    say("수집 점검 보고서 (%s)" % datetime.now().strftime("%Y-%m-%d %H:%M"))
    say("=" * 60)

    # 1. 표본
    sp = RAW / "dart" / "sample_firms.csv"
    if not sp.exists():
        say("sample_firms.csv 없음: collect_data.py를 먼저 실행하세요.")
        return finish()
    sample = read_csv(sp)
    codes = {r["corp_code"] for r in sample}
    listed = read_csv(RAW / "dart" / "listed_corp_codes.csv") if (RAW / "dart" / "listed_corp_codes.csv").exists() else []
    comp_files = list((RAW / "dart" / "company").glob("*.json"))
    say("[표본]")
    say("  종목코드 보유 회사 %d개, 기업개황 파일 %d개" % (len(listed), len(comp_files)))
    by = Counter((r["ksic_group"], r["corp_cls"]) for r in sample)
    say("  표본 %d개: %s" % (len(sample), ", ".join("%s/%s %d" % (g, m, n) for (g, m), n in sorted(by.items()))))

    # 2. 주요계정 패널
    say("")
    say("[다중회사 주요계정]")
    rec = defaultdict(dict)       # (code, y, rc, fs) -> {account: row}
    dup = 0
    status_by_period = defaultdict(Counter)
    for p in sorted((RAW / "dart" / "multi").glob("*_b*.json")):
        y, rc, _ = p.stem.split("_")
        j = load_json(p)
        st = (j or {}).get("status", "깨짐")
        status_by_period[(y, rc)][st] += 1
        if st != "000":
            continue
        for x in j.get("list", []):
            k = (x.get("corp_code"), y, rc, x.get("fs_div"))
            nm = x.get("account_nm")
            if nm in rec[k] and rec[k][nm].get("thstrm_amount") != x.get("thstrm_amount"):
                dup += 1
            rec[k][nm] = x
    periods = sorted(status_by_period, key=lambda t: (t[0], {"11013": 1, "11012": 2, "11014": 3, "11011": 4}[t[1]]))
    say("  기간   보고서     OFS핵심3개  CFS핵심3개  파일상태")
    tot_ofs = 0
    for (y, rc) in periods:
        n_ofs = sum(1 for c in codes if all(to_num(rec.get((c, y, rc, "OFS"), {}).get(a, {}).get("thstrm_amount")) is not None for a in CORE))
        n_cfs = sum(1 for c in codes if all(to_num(rec.get((c, y, rc, "CFS"), {}).get(a, {}).get("thstrm_amount")) is not None for a in CORE))
        tot_ofs += n_ofs
        say("  %s  %-9s  %4d/%-4d   %4d/%-4d   %s" % (y, REPORT_NM[rc], n_ofs, len(codes), n_cfs, len(codes),
                                                  dict(status_by_period[(y, rc)])))
    say("  별도 기준 핵심 계정이 모두 있는 기업-보고서: %d / %d" % (tot_ofs, len(codes) * len(periods)))
    say("  같은 키에 값이 다른 중복 행: %d" % dup)

    # Q4 재구성 가능 여부 (연간 - 3분기 누적)
    q4_ok = Counter()
    for (c, y, rc, fs), accts in rec.items():
        if rc != "11011" or fs != "OFS" or c not in codes:
            continue
        q3 = rec.get((c, y, "11014", "OFS"), {})
        if all(to_num(accts.get(a, {}).get("thstrm_amount")) is not None and
               to_num(q3.get(a, {}).get("thstrm_add_amount")) is not None for a in ("매출액", "영업이익")):
            q4_ok[y] += 1
    say("  Q4 재구성 가능(별도, 연간·3Q누적 모두 있음): %s" % dict(sorted(q4_ok.items())))

    # 3. 공시 목록 (정정)
    say("")
    say("[정기공시 목록]")
    fpaths = list((RAW / "dart" / "filings").glob("*.json"))
    amend, total = 0, 0
    amended_rcept = {}
    for p in fpaths:
        j = load_json(p) or {}
        for r in j.get("list", []):
            total += 1
            if r.get("report_nm", "").startswith("["):
                amend += 1
                amended_rcept[r["rcept_no"]] = r["report_nm"]
    say("  목록 파일 %d개 / 표본 %d개, 정기공시 %d건 중 정정 %d건" % (len(fpaths), len(codes), total, amend))
    ann_amended = sum(1 for (c, y, rc, fs), a in rec.items()
                      if rc == "11011" and fs == "OFS" and c in codes
                      and any(v.get("rcept_no") in amended_rcept for v in a.values()))
    say("  API 연간 값이 정정 보고서 기준인 기업-연도: %d (원판과 비교 필요)" % ann_amended)

    # 4. 기준연도 원문
    say("")
    say("[기준연도 사업보고서 원문]")
    bp = RAW / "dart" / "docs" / "base_year_reports.csv"
    if bp.exists():
        rows = read_csv(bp)
        valid = sum(1 for r in rows if (RAW / r["file"]).exists() and zipfile.is_zipfile(str(RAW / r["file"])))
        fy = Counter(r["base_fy"] for r in rows if r["kind"] == "original")
        firms = len({r["corp_code"] for r in rows})
        say("  기업 %d개 / 표본 %d개, 파일 %d건 중 정상 ZIP %d건" % (firms, len(codes), len(rows), valid))
        say("  기준연도 분포: %s" % dict(sorted(fy.items())))
    else:
        say("  base_year_reports.csv 없음 (docs 단계 미실행)")

    # 5. 기준연도 전체 재무제표
    say("")
    say("[전체 재무제표(별도): 기준연도·2016년]")
    ok_firms, cogs, cogs16 = set(), set(), set()
    for p in (RAW / "dart" / "fsall").glob("*.json"):
        j = load_json(p) or {}
        if j.get("status") != "000":
            continue
        parts = p.stem.split("_")
        c, y = parts[0], parts[1] if len(parts) > 1 else ""
        ok_firms.add(c)
        has_cogs = any(x.get("account_id") == "ifrs-full_CostOfSales" or "매출원가" in (x.get("account_nm") or "")
                       for x in j.get("list", []))
        if has_cogs:
            cogs.add(c)
            if y == "2016":
                cogs16.add(c)
    say("  확보 %d개 / 표본 %d개, 매출원가 계정 있음 %d개" % (len(ok_firms), len(codes), len(cogs)))
    say("  2016년 매출원가 확보(사전 원가율용) %d개 / 표본 %d개" % (len(cogs16), len(codes)))

    # 6. FRED
    say("")
    say("[FRED]")
    for p in sorted((RAW / "fred").glob("*.csv")):
        rows = list(csv.reader(open(p, encoding="utf-8")))
        body = rows[1:]
        miss = sum(1 for r in body if len(r) < 2 or r[1].strip() in ("", "."))
        say("  %-12s %3d개월 %s ~ %s, 결측 %d" % (p.stem, len(body), body[0][0] if body else "-",
                                               body[-1][0] if body else "-", miss))

    # 7. 웹에서 직접 받는 자료
    say("")
    say("[직접 내려받는 자료: data_raw/manual/]")
    for sub, what in [("ecos", "원/달러 월평균 환율, 수입물가지수(원화) 1차금속, 생산자물가지수 철강 1차제품"),
                      ("kosis", "광공업생산지수 C25·C28·C29·C30 (원지수·계절조정)"),
                      ("io", "산업연관표 2015·2020 투입계수표(국산+수입 총거래표 기준), 부문분류표")]:
        d = RAW / "manual" / sub
        files = [f.name for f in d.glob("*") if f.is_file()] if d.exists() else []
        say("  %-6s %s: %s" % (sub, what, ", ".join(files) if files else "아직 없음"))

    # 8. manifest
    mp = RAW / "manifest.csv"
    if mp.exists():
        m = read_csv(mp)
        say("")
        say("[manifest] 기록 %d건, 총 %.1f MB" % (len(m), sum(int(r["bytes"]) for r in m) / 1e6))
    finish()


def finish():
    RAW.mkdir(parents=True, exist_ok=True)
    (RAW / "collection_report.txt").write_text("\n".join(OUT) + "\n", encoding="utf-8")
    print("\n보고서 저장: data_raw/collection_report.txt")


if __name__ == "__main__":
    main()
