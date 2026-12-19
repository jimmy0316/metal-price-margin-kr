# -*- coding: utf-8 -*-
"""
산업연관표에서 금속 직접 투입계수(업종 노출도)를 뽑고 표본 업종(KSIC)과 연결합니다.
표준 라이브러리만 씁니다.

입력 (한국은행에서 직접 받은 원본, 저장소에는 올리지 않음):
  --table    투입산출표 엑셀. 예) (표)(2020실측)투입산출표_생산자가격_기본부문.xlsx
             '총투입계수' 시트(국산+수입)를 읽고, '총거래표' 시트의 총투입계(=총산출)를 가중치로 씁니다.
             계수 시트가 없으면 총거래표 금액을 총투입계로 나눠 계수를 만듭니다.
  --concord  IO상품–KSIC 비교표 엑셀. 예) IO코드와 KSIC 및 HS코드 대조표.xlsx
  --year     표의 기준년(출력 파일 이름에 붙음)

출력 (data_raw/io/):
  metal_rows_<연도>.csv     노출도에 쓴 금속 행. 연도마다 코드가 다를 수 있으니 반드시 눈으로 확인합니다.
  exposure_io_<연도>.csv    부문별 구리·알루미늄·철강 직접 투입계수, 합계, 총산출
  exposure_ksic_<연도>.csv  표본 업종 KSIC 세세분류별 대응 부문과 노출도
  io_report_<연도>.txt      점검 보고서(금속 행, 음의 계수, 대응 결과, 분포, 상관, 대표 부문)

실행:
  python io_exposure.py --table "<투입산출표.xlsx>" --concord "<비교표.xlsx>" --year 2020
  금속 행을 직접 정하려면 --metal-rows rows.csv (열: code,metal / metal은 cu, al, fe)
  음(−)의 계수(2020년 표에서는 선철·제련 행에만 있음. 스크랩 같은 부산물 처리로 보임)는 기본으로 공표값 그대로 두고,
  --zero-negative를 주면 0으로 바꾼 비교 사양을 만듭니다.
"""
import argparse
import csv
import hashlib
import math
import re
import statistics
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT_DEFAULT = ROOT / "data_raw" / "io"

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

CODE_RE = re.compile(r"^\d{3,4}$")   # 산업연관표 부문 코드(기본부문은 4자리). 9로 시작하면 합계·최종수요 항목
KSIC_RE = re.compile(r"^(\d{5})(\d{3})?$")   # KSIC 세세분류(5자리) 또는 그 아래 품목코드(8자리 = KSIC 5자리 + 3자리)

# 금속 행을 이름으로 찾는 기본 규칙. 결과는 보고서와 metal_rows_<연도>.csv로 꼭 확인합니다.
METAL_RULES = [
    ("cu", re.compile(r"^동(\s|,|$)")),   # 동 제련, 정련 및 합금제품 / 동 1차제품
    ("al", re.compile(r"^알루미늄")),      # 알루미늄 제련, 정련 및 합금제품 / 알루미늄 1차제품
    ("fe", re.compile(r"선철|합금철|^조강|봉강|형강|선재|후판|강판|강선|강관|압연강재|표면처리강재|철강\s*1차제품")),
]
METALS = ("cu", "al", "fe")
METAL_KO = {"cu": "구리", "al": "알루미늄", "fe": "철강"}

# 계획서의 대표 부문(이름에 이 말이 들어간 부문을 보고서에 따로 보입니다)
SHOWCASE = ("전선 및 케이블", "변압기", "자동차 부분품", "반도체 제조용 기계")


def sample_group(ksic):
    """표본 업종(README의 업종 정의)에 속하면 그룹 이름, 아니면 None."""
    if ksic.startswith("303"):
        return "C303 자동차 부품"
    if ksic.startswith("283"):
        return "C283 전선"
    if ksic.startswith("281"):
        return "C281 전력기기"
    if ksic.startswith("28"):
        return "C28 그 밖의 전기장비"
    if ksic.startswith("25"):
        return "C25 금속가공제품"
    if ksic.startswith("29"):
        return "C29 기타 기계·장비"
    return None


# ---------------------------------------------------------------- 엑셀(xlsx) 읽기

def _col_index(ref):
    n = 0
    for ch in ref:
        if not ch.isalpha():
            break
        n = n * 26 + (ord(ch.upper()) - 64)
    return n - 1


def _text(el):
    return "".join(t.text or "" for t in el.iter("{%s}t" % MAIN_NS))


class Xlsx:
    """xlsx를 표준 라이브러리로 읽습니다(값만, 수식·서식 무시)."""

    def __init__(self, path):
        self.path = Path(path)
        self.z = zipfile.ZipFile(self.path)
        wb = ET.fromstring(self.z.read("xl/workbook.xml"))
        rels = ET.fromstring(self.z.read("xl/_rels/workbook.xml.rels"))
        target = {r.get("Id"): r.get("Target") for r in rels.iter("{%s}Relationship" % REL_NS)}
        self.sheets = []
        for s in wb.iter("{%s}sheet" % MAIN_NS):
            t = target[s.get("{%s}id" % DOC_REL_NS)].lstrip("/")
            if not t.startswith("xl/"):
                t = "xl/" + t
            self.sheets.append((s.get("name"), t))
        self.shared = []
        if "xl/sharedStrings.xml" in self.z.namelist():
            sst = ET.fromstring(self.z.read("xl/sharedStrings.xml"))
            self.shared = [_text(si) for si in sst.iter("{%s}si" % MAIN_NS)]

    def find(self, keyword):
        for name, _ in self.sheets:
            if keyword in name:
                return name
        return None

    def rows(self, name):
        """시트를 행 목록으로 돌려줍니다. 각 행은 열 위치를 맞춘 값 목록(빈 칸 None)."""
        part = dict(self.sheets)[name]
        out = []
        with self.z.open(part) as f:
            for _, el in ET.iterparse(f):
                if el.tag != "{%s}row" % MAIN_NS:
                    continue
                cells, nxt = {}, 0
                for c in el.iter("{%s}c" % MAIN_NS):
                    ref = c.get("r")
                    j = _col_index(ref) if ref else nxt
                    nxt = j + 1
                    t = c.get("t")
                    if t == "inlineStr":
                        node = c.find("{%s}is" % MAIN_NS)
                        val = _text(node) if node is not None else None
                    else:
                        v = c.find("{%s}v" % MAIN_NS)
                        val = v.text if v is not None else None
                        if t == "s" and val is not None:
                            val = self.shared[int(val)]
                    cells[j] = val
                row = [None] * (max(cells) + 1 if cells else 0)
                for j, v in cells.items():
                    row[j] = v
                r = el.get("r")
                idx = int(r) - 1 if r else len(out)
                while len(out) < idx:
                    out.append([])
                out.append(row)
                el.clear()
        return out


def _clean(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def _num(v):
    try:
        x = float(v)
    except (TypeError, ValueError):
        return None
    return x if math.isfinite(x) else None


# ---------------------------------------------------------------- 산업연관표

def parse_matrix(rows):
    """행 = 투입 상품, 열 = 부문. 부문 코드가 가장 많은 행을 머리행으로 봅니다.

    돌려주는 값: (값 {행코드: {열코드: 값}}, 행 이름 {코드: 이름}, 열 이름 {코드: 이름})
    """
    best, header = 0, None
    for i, r in enumerate(rows[:40]):
        n = sum(1 for v in r[2:] if CODE_RE.match(_clean(v)))
        if n > best:
            best, header = n, i
    if header is None or best < 2:
        raise SystemExit("부문 코드가 있는 머리행을 찾지 못했습니다. 시트 이름과 구조를 확인하세요.")
    hdr = rows[header]
    names = rows[header + 1] if header + 1 < len(rows) else []
    cols = [(j, _clean(hdr[j])) for j in range(2, len(hdr)) if CODE_RE.match(_clean(hdr[j]))]
    col_names = {cc: (_clean(names[j]) if j < len(names) else "") for j, cc in cols}
    data, row_names = {}, {}
    for r in rows[header + 1:]:
        code = _clean(r[0]) if r else ""
        if not CODE_RE.match(code):
            continue
        row_names[code] = _clean(r[1]) if len(r) > 1 else ""
        vals = {}
        for j, cc in cols:
            x = _num(r[j]) if j < len(r) else None
            if x is not None:
                vals[cc] = x
        data[code] = vals
    return data, row_names, col_names


def total_input(data, row_names):
    """'총투입계' 행 = 부문별 총투입(총산출). 없으면 빈 사전."""
    for code, name in row_names.items():
        if "총투입" in name:
            return dict(data.get(code, {}))
    return {}


def coef_from_flows(data, row_names, x):
    """총거래표 금액을 총투입으로 나눠 투입계수를 만듭니다(계수 시트가 없을 때)."""
    out = {}
    for i, vals in data.items():
        if i.startswith("9"):
            continue
        out[i] = {j: v / x[j] for j, v in vals.items() if not j.startswith("9") and x.get(j)}
    return out


def detect_metal_rows(row_names):
    found = {}
    for code, name in row_names.items():
        if code.startswith("9"):
            continue
        for metal, rx in METAL_RULES:
            if rx.search(name):
                found[code] = metal
                break
    # 철강은 '선철'이 있는 묶음(코드 앞 두 자리) 안의 행만 씁니다(다른 산업의 비슷한 이름 배제).
    pig = sorted(c for c, n in row_names.items() if "선철" in n and not c.startswith("9"))
    if pig:
        found = {c: m for c, m in found.items() if m != "fe" or c[:2] == pig[0][:2]}
    return found


def load_metal_rows(path, row_names):
    found = {}
    with open(path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            code, metal = _clean(r.get("code")), _clean(r.get("metal")).lower()
            if metal not in METALS:
                raise SystemExit("metal 열은 cu, al, fe 중 하나여야 합니다: %r" % metal)
            if code not in row_names:
                raise SystemExit("표에 없는 행 코드입니다: %s" % code)
            found[code] = metal
    return found


def exposures(coef, metal_rows, zero_negative=False):
    sectors = sorted({j for vals in coef.values() for j in vals if not j.startswith("9")})
    expo, negs = {}, []
    for j in sectors:
        e = dict.fromkeys(METALS, 0.0)
        for i, m in metal_rows.items():
            a = coef.get(i, {}).get(j, 0.0)
            if a < 0:
                negs.append((i, j, a))
                if zero_negative:
                    a = 0.0
            e[m] += a
        e["metal"] = sum(e[m] for m in METALS)
        expo[j] = e
    return expo, negs


# ---------------------------------------------------------------- KSIC 비교표

def parse_concord(x):
    name = x.find("KSIC") or x.sheets[0][0]
    rows = x.rows(name)
    head = None
    for i, r in enumerate(rows[:20]):
        cells = [_clean(v) for v in r]
        if any("KSIC" in c for c in cells) and any(c.upper().startswith("IO") for c in cells):
            head = i
            break
    if head is None:
        raise SystemExit("비교표에서 'IO…코드'와 'KSIC' 머리행을 찾지 못했습니다.")
    cells = [_clean(v) for v in rows[head]]
    io_col = next(j for j, c in enumerate(cells) if c.upper().startswith("IO"))
    ks_col = next(j for j, c in enumerate(cells) if "KSIC" in c)
    pairs, skipped, cur = [], [], None
    for r in rows[head + 1:]:
        io = _clean(r[io_col]) if io_col < len(r) else ""
        if CODE_RE.match(io):
            cur = io            # 빈 칸은 위 행의 부문 코드를 이어받음
        ks = _clean(r[ks_col]) if ks_col < len(r) else ""
        if not ks:
            continue
        hit = KSIC_RE.match(ks)
        if cur and hit:
            pairs.append((hit.group(1), cur))   # 8자리 품목코드는 앞 5자리(KSIC 세세분류)로 묶음
        else:
            skipped.append((ks, cur))
    return name, pairs, skipped


# ---------------------------------------------------------------- 통계·출력

def pearson(a, b):
    n = len(a)
    if n < 3:
        return float("nan")
    ma, mb = sum(a) / n, sum(b) / n
    sa = math.sqrt(sum((x - ma) ** 2 for x in a))
    sb = math.sqrt(sum((y - mb) ** 2 for y in b))
    if sa == 0 or sb == 0:
        return float("nan")
    return sum((x - ma) * (y - mb) for x, y in zip(a, b)) / (sa * sb)


def pct(v):
    return "%.2f" % (100 * v)


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def write_csv(path, header, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


def main(argv=None):
    ap = argparse.ArgumentParser(description="산업연관표 금속 직접 투입계수(노출도) 추출")
    ap.add_argument("--table", required=True, help="투입산출표 xlsx")
    ap.add_argument("--concord", required=True, help="IO상품–KSIC 비교표 xlsx")
    ap.add_argument("--year", required=True, help="기준년(예: 2015, 2020)")
    ap.add_argument("--coef-sheet", default=None, help="계수 시트 이름(기본: 이름에 '총투입계수'가 든 시트)")
    ap.add_argument("--flow-sheet", default=None, help="거래표 시트 이름(기본: 이름에 '총거래표'가 든 시트)")
    ap.add_argument("--metal-rows", default=None, help="금속 행 직접 지정 CSV(code,metal)")
    ap.add_argument("--zero-negative", action="store_true",
                    help="음(−)의 계수를 0으로 바꿈(비교 사양). 기본은 공표값 그대로")
    ap.add_argument("--out", default=str(OUT_DEFAULT))
    a = ap.parse_args(argv)

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    tab = Xlsx(a.table)
    coef_sheet = a.coef_sheet or tab.find("총투입계수")
    flow_sheet = a.flow_sheet or tab.find("총거래표")
    if not coef_sheet and not flow_sheet:
        raise SystemExit("'총투입계수' 또는 '총거래표' 시트가 없습니다. 시트 목록: %s"
                         % ", ".join(n for n, _ in tab.sheets))

    x = {}
    if flow_sheet:
        fdata, fnames, fcols = parse_matrix(tab.rows(flow_sheet))
        x = total_input(fdata, fnames)
    if coef_sheet:
        coef, row_names, col_names = parse_matrix(tab.rows(coef_sheet))
        source = "계수 시트 '%s'" % coef_sheet
    else:
        if not x:
            raise SystemExit("총거래표에서 '총투입계' 행을 찾지 못해 계수를 만들 수 없습니다.")
        coef = coef_from_flows(fdata, fnames, x)
        row_names, col_names = fnames, fcols
        source = "총거래표 '%s' 금액 ÷ 총투입계" % flow_sheet

    metal_rows = load_metal_rows(a.metal_rows, row_names) if a.metal_rows else detect_metal_rows(row_names)
    missing = [m for m in METALS if m not in metal_rows.values()]
    expo, negs = exposures(coef, metal_rows, a.zero_negative)

    cname, pairs, skipped = parse_concord(Xlsx(a.concord))
    ks_to_io = {}
    for ks, io in pairs:
        ks_to_io.setdefault(ks, [])
        if io not in ks_to_io[ks]:
            ks_to_io[ks].append(io)
    sample = {ks: ios for ks, ios in ks_to_io.items() if sample_group(ks)}

    # 금속 행 목록
    y = a.year
    write_csv(out / ("metal_rows_%s.csv" % y), ["code", "name", "metal"],
              [(c, row_names.get(c, ""), m) for c, m in sorted(metal_rows.items())])

    in_sample = {io for ios in sample.values() for io in ios}
    write_csv(out / ("exposure_io_%s.csv" % y),
              ["io_code", "io_name", "cu", "al", "fe", "metal_total", "total_output", "in_sample"],
              [(j, col_names.get(j, ""), *("%.6f" % expo[j][k] for k in (*METALS, "metal")),
                ("%.0f" % x[j]) if j in x else "", int(j in in_sample)) for j in sorted(expo)])

    ks_rows, multi = [], 0
    for ks in sorted(sample):
        ios = [io for io in sample[ks] if io in expo]
        if not ios:
            ks_rows.append((ks, sample_group(ks), 0, "", "", "", "", "", "대응 부문 없음"))
            continue
        if len(ios) > 1:
            multi += 1
        w = [x.get(io, 0.0) for io in ios]
        if sum(w) <= 0:
            w = [1.0] * len(ios)
        vals = {k: sum(wi * expo[io][k] for wi, io in zip(w, ios)) / sum(w) for k in (*METALS, "metal")}
        note = "" if len(ios) == 1 else ("총산출 가중평균" if any(x.get(io) for io in ios) else "단순평균")
        ks_rows.append((ks, sample_group(ks), len(ios), ";".join(ios),
                        *("%.6f" % vals[k] for k in (*METALS, "metal")), note))
    write_csv(out / ("exposure_ksic_%s.csv" % y),
              ["ksic", "group", "n_io", "io_codes", "cu", "al", "fe", "metal_total", "note"], ks_rows)

    # ---------------- 점검 보고서
    L = []
    L.append("산업연관표 금속 직접 투입계수 점검 보고서 (기준년 %s)" % y)
    L.append("=" * 60)
    L.append("투입산출표: %s (SHA-256 %s…)" % (Path(a.table).name, sha256(a.table)[:16]))
    L.append("비교표:     %s (SHA-256 %s…)" % (Path(a.concord).name, sha256(a.concord)[:16]))
    L.append("계수 출처:  %s / 총산출: %s" % (source, ("'%s'의 총투입계" % flow_sheet) if x else "없음"))
    L.append("")
    L.append("[금속 행] 이름 규칙으로 찾음%s — 코드와 이름을 원표와 대조하세요." % (" (사용자 지정)" if a.metal_rows else ""))
    for c, m in sorted(metal_rows.items()):
        L.append("  %s  %-28s → %s" % (c, row_names.get(c, ""), METAL_KO[m]))
    if missing:
        L.append("  ※ 찾지 못한 금속: %s" % ", ".join(METAL_KO[m] for m in missing))
    others = [n for c, n in sorted(row_names.items())
              if not c.startswith("9") and c not in metal_rows and re.search(r"아연|니켈|기타 비철", n)]
    if others:
        L.append("  ※ 독립 행이 아니어서 쓰지 않은 금속 관련 행: %s" % ", ".join(others))
    L.append("")
    neg_rows = {}
    for i, _, _ in negs:
        neg_rows[i] = neg_rows.get(i, 0) + 1
    L.append("[음(−)의 계수] 금속 행에서 %d칸 (%s). 행별: %s"
             % (len(negs), "0으로 바꿈" if a.zero_negative else "공표값 그대로",
                ", ".join("%s %s %d칸" % (i, row_names.get(i, ""), n) for i, n in sorted(neg_rows.items()))))
    neg_s = [(i, j, v) for i, j, v in negs if j in in_sample]
    L.append("  표본 부문 안: %d칸" % len(neg_s))
    for i, j, v in sorted(negs, key=lambda t: t[2])[:10]:
        L.append("  %s %s → %s %s : %s%%" % (i, row_names.get(i, ""), j, col_names.get(j, ""), pct(v)))
    L.append("")
    L.append("[KSIC 대응] 비교표 시트 '%s': KSIC(8자리 품목코드는 앞 5자리)–부문 쌍 %d개, 형식이 다른 항목 %d개 제외"
             % (cname, len(set(pairs)), len(skipped)))
    groups = {}
    for ks, ios in sample.items():
        groups.setdefault(sample_group(ks), set()).update(ios)
    for g in sorted(groups):
        n_ks = sum(1 for ks in sample if sample_group(ks) == g)
        L.append("  %-18s KSIC %3d개 → 부문 %2d개" % (g, n_ks, len(groups[g])))
    L.append("  표본 KSIC %d개 중 여러 부문에 대응 %d개 / 표본 부문(중복 제외) %d개"
             % (len(sample), multi, len(in_sample)))
    L.append("")
    sect = sorted(j for j in in_sample if j in expo)
    if len(sect) >= 4:
        L.append("[표본 부문 %d개의 직접 투입계수 분포, %%]" % len(sect))
        L.append("  %-8s %8s %8s %8s %8s %8s" % ("", "최소", "1사분위", "중앙값", "3사분위", "최대"))
        for k in (*METALS, "metal"):
            v = sorted(100 * expo[j][k] for j in sect)
            q = statistics.quantiles(v, n=4, method="inclusive")
            L.append("  %-8s %8.2f %8.2f %8.2f %8.2f %8.2f"
                     % ({"metal": "금속 합계"}.get(k, METAL_KO.get(k)), v[0], q[0], statistics.median(v), q[2], v[-1]))
        L.append("  금속 간 상관(부문 기준): 구리–알루미늄 %.2f, 구리–철강 %.2f, 알루미늄–철강 %.2f"
                 % (pearson([expo[j]["cu"] for j in sect], [expo[j]["al"] for j in sect]),
                    pearson([expo[j]["cu"] for j in sect], [expo[j]["fe"] for j in sect]),
                    pearson([expo[j]["al"] for j in sect], [expo[j]["fe"] for j in sect])))
        L.append("  0.5%% 넘는 부문 수: 구리 %d, 알루미늄 %d, 철강 %d"
                 % tuple(sum(1 for j in sect if expo[j][m] > 0.005) for m in METALS))
        L.append("")
    L.append("[대표 부문] 구리 / 알루미늄 / 철강 / 합계 (%)")
    for key in SHOWCASE:
        for j in sorted(expo):
            if key in col_names.get(j, ""):
                e = expo[j]
                L.append("  %s %-16s %6s / %6s / %6s / %6s"
                         % (j, col_names[j], pct(e["cu"]), pct(e["al"]), pct(e["fe"]), pct(e["metal"])))
    L.append("")
    for m in METALS:
        top = sorted(sect, key=lambda j: -expo[j][m])[:5]
        L.append("[%s 상위 5개 표본 부문] " % METAL_KO[m]
                 + ", ".join("%s %s%%" % (col_names.get(j, j), pct(expo[j][m])) for j in top))
    report = "\n".join(L) + "\n"
    (out / ("io_report_%s.txt" % y)).write_text(report, encoding="utf-8")
    print(report)
    return 0


if __name__ == "__main__":
    sys.exit(main())
