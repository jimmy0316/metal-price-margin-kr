# -*- coding: utf-8 -*-
"""
io_exposure.py 오프라인 테스트. 가상 산업연관표와 가상 비교표(xlsx)를 직접 만들어
  1) 이름 규칙이 금속 행(구리·알루미늄·철강)만 고르고 비슷한 이름은 거르는지,
  2) 부문별 직접 투입계수 합계와 음(−)의 계수 처리(기본 공표값, --zero-negative면 0)가 맞는지,
  3) 비교표의 빈 칸 이어받기, 8자리 품목코드를 KSIC 5자리로 묶기, 형식이 다른 항목 제외,
     여러 부문 대응의 총산출 가중평균이 맞는지,
  4) 계수 시트가 없을 때 총거래표 금액 ÷ 총투입계로 같은 계수를 만드는지
확인합니다. 숫자는 모두 가상입니다.

실행:  python tests/test_io_offline.py
"""
import csv
import importlib.util
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parents[1]

# ---------------------------------------------------------------- 가상 xlsx 만들기

def _col(j):
    s = ""
    j += 1
    while j:
        j, r = divmod(j - 1, 26)
        s = chr(65 + r) + s
    return s


def write_xlsx(path, sheets):
    """sheets: [(이름, [[값, ...], ...])]. 글자는 공유 문자열과 인라인 문자열을 번갈아 써서 두 방식을 모두 시험."""
    shared, sidx = [], {}
    parts = {}
    for k, (name, rows) in enumerate(sheets, 1):
        xml_rows = []
        for i, row in enumerate(rows, 1):
            cells = []
            for j, v in enumerate(row):
                if v is None:
                    continue
                ref = "%s%d" % (_col(j), i)
                if isinstance(v, (int, float)):
                    cells.append('<c r="%s"><v>%r</v></c>' % (ref, v))
                elif (i + j) % 2:
                    if v not in sidx:
                        sidx[v] = len(shared)
                        shared.append(v)
                    cells.append('<c r="%s" t="s"><v>%d</v></c>' % (ref, sidx[v]))
                else:
                    cells.append('<c r="%s" t="inlineStr"><is><t>%s</t></is></c>' % (ref, escape(v)))
            xml_rows.append('<row r="%d">%s</row>' % (i, "".join(cells)))
        parts["xl/worksheets/sheet%d.xml" % k] = (
            '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/'
            'spreadsheetml/2006/main"><sheetData>%s</sheetData></worksheet>' % "".join(xml_rows))
    wb = "".join('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (escape(n), k, k)
                 for k, (n, _) in enumerate(sheets, 1))
    parts["xl/workbook.xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/'
        'spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/'
        'relationships"><sheets>%s</sheets></workbook>' % wb)
    rels = "".join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                   'relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (k, k)
                   for k in range(1, len(sheets) + 1))
    rels += ('<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
             'relationships/sharedStrings" Target="sharedStrings.xml"/>')
    parts["xl/_rels/workbook.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/'
        'package/2006/relationships">%s</Relationships>' % rels)
    parts["xl/sharedStrings.xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/'
        'spreadsheetml/2006/main">%s</sst>' % "".join("<si><t>%s</t></si>" % escape(s) for s in shared))
    parts["[Content_Types].xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/'
        'package/2006/content-types"></Types>')
    with zipfile.ZipFile(path, "w") as z:
        for name, xml in parts.items():
            z.writestr(name, xml.encode("utf-8"))


# ---------------------------------------------------------------- 가상 자료

# 투입 상품(행). 1313·4101은 '강'이 들어가지만 철강 1차제품이 아니어서 걸러져야 함
ROWS = [("1313", "강화 및 재생목재"), ("2711", "선철"), ("2725", "열연강판"), ("2730", "냉간압연강재"),
        ("2811", "동 제련, 정련 및 합금제품"), ("2812", "알루미늄 제련, 정련 및 합금제품"),
        ("2813", "연 및 아연 제련, 정련 및 합금제품"), ("2821", "동 1차제품"), ("2822", "알루미늄 1차제품"),
        ("4101", "강철제 선박")]
# 부문(열)
COLS = [("3022", "금속압형제품"), ("3740", "전선 및 케이블"), ("3941", "반도체 제조용 기계"),
        ("3942", "디스플레이 제조용 기계"), ("4032", "자동차 부분품")]
# 투입계수 A[행][열]
A = {
    "1313": {"3022": 0.01, "4032": 0.02},
    "2711": {"3022": 0.001},
    "2725": {"3022": 0.10, "4032": 0.04, "3941": 0.005},
    "2730": {"3022": 0.03, "4032": 0.02, "3740": 0.004},
    "2811": {"3740": 0.30, "3941": 0.001},
    "2812": {"4032": 0.01, "3942": 0.002},
    "2813": {"3740": 0.02},
    "2821": {"3740": 0.10, "3022": -0.0012, "3942": 0.001},
    "2822": {"4032": 0.008, "3740": 0.013, "3941": 0.004},
    "4101": {"4032": 0.005},
}
X = {"3022": 500.0, "3740": 800.0, "3941": 300.0, "3942": 100.0, "4032": 2000.0}   # 총투입(=총산출)


def matrix_rows(title, values):
    head = [[title], ["2020년"], ["생산자가격"], [None],
            ["   ", None] + [c for c, _ in COLS] + ["9090"],
            [None, None] + [n for _, n in COLS] + ["중간수요계"]]
    body = [[r, n] + [values(r, c) for c, _ in COLS] + [0] for r, n in ROWS]
    tail = [["9590", "중간투입계"] + [1 for _ in COLS] + [0],
            ["9790", "총투입계"] + [values("9790", c) for c, _ in COLS] + [0]]
    return head + body + tail


def coef_value(r, c):
    return 1 if r == "9790" else A.get(r, {}).get(c, 0)


def flow_value(r, c):
    return X[c] if r == "9790" else A.get(r, {}).get(c, 0) * X[c]


CONCORD = [["2020 IO상품_KSIC 비교표"], ["IO상품코드", "부문명", "관련KSIC코드"],
           ["3022", "금속압형제품", "25911"], [None, None, "25912"],
           ["3740", "전선 및 케이블", "28301"], [None, None, "28302"],
           ["3941", "반도체 제조용 기계", "29271101"],          # 8자리 품목코드 → KSIC 29271
           ["3942", "디스플레이 제조용 기계", "29271"],      # 같은 KSIC가 두 부문에 대응 → 총산출 가중평균
           ["4032", "자동차 부분품", "30320"], [None, None, "30399"],
           ["4401", "제조임가공서비스", "25111sc1-25999sc1"],  # 5자리가 아니므로 제외
           ["0811", "도정곡물", "10611"]]                      # 표본 업종 밖


def load_module():
    spec = importlib.util.spec_from_file_location("io_exposure", ROOT / "io_exposure.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def read(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def main():
    tmp = Path(tempfile.mkdtemp(prefix="io_test_"))
    results = []

    def check(name, ok):
        results.append((name, bool(ok)))
        print(("  통과  " if ok else "  실패  ") + name)

    try:
        table = tmp / "table.xlsx"
        write_xlsx(table, [("A표_총거래표(생산자)", matrix_rows("총거래표", flow_value)),
                           ("총투입계수(A)", matrix_rows("총투입계수", coef_value)),
                           ("생산유발계수", [["생산유발계수"]])])
        flows_only = tmp / "flows_only.xlsx"
        write_xlsx(flows_only, [("A표_총거래표(생산자)", matrix_rows("총거래표", flow_value))])
        concord = tmp / "concord.xlsx"
        write_xlsx(concord, [("IO코드와 KSIC 비교표", CONCORD)])

        mod = load_module()
        out = tmp / "out"
        mod.main(["--table", str(table), "--concord", str(concord), "--year", "2020", "--out", str(out)])

        rows = {r["code"]: r["metal"] for r in read(out / "metal_rows_2020.csv")}
        check("금속 행 7개를 고르고 '강화 및 재생목재'·'강철제 선박'·'연 및 아연'은 제외",
              rows == {"2711": "fe", "2725": "fe", "2730": "fe", "2811": "cu", "2812": "al",
                       "2821": "cu", "2822": "al"})

        io = {r["io_code"]: r for r in read(out / "exposure_io_2020.csv")}
        f = lambda code, k: float(io[code][k])
        check("전선 및 케이블: 구리 0.40, 알루미늄 0.013, 철강 0.004",
              abs(f("3740", "cu") - 0.40) < 1e-9 and abs(f("3740", "al") - 0.013) < 1e-9
              and abs(f("3740", "fe") - 0.004) < 1e-9)
        check("자동차 부분품: 철강 0.06, 알루미늄 0.018, 합계 0.078 ('강화 및 재생목재' 제외)",
              abs(f("4032", "fe") - 0.06) < 1e-9 and abs(f("4032", "al") - 0.018) < 1e-9
              and abs(f("4032", "metal_total") - 0.078) < 1e-9)
        check("음(−)의 계수(금속압형제품의 구리 −0.0012)는 기본으로 공표값 그대로", abs(f("3022", "cu") + 0.0012) < 1e-9)
        check("총산출을 총거래표의 총투입계에서 읽음", io["4032"]["total_output"] == "2000")

        ks = {r["ksic"]: r for r in read(out / "exposure_ksic_2020.csv")}
        check("빈 칸은 위 부문 코드를 이어받음(25912 → 3022, 28302 → 3740)",
              ks["25912"]["io_codes"] == "3022" and ks["28302"]["io_codes"] == "3740")
        check("5자리가 아닌 KSIC와 표본 업종 밖 KSIC는 제외",
              not any(k.startswith("25111sc") for k in ks) and "10611" not in ks)
        w = (300 * 0.010 + 100 * 0.003) / 400   # 29271: 3941(합계 0.010)과 3942(0.003)의 총산출 가중평균
        check("8자리 품목코드도 KSIC 5자리로 묶고, 여러 부문 대응(29271)은 총산출 가중평균",
              ks["29271"]["n_io"] == "2" and abs(float(ks["29271"]["metal_total"]) - w) < 1e-9)
        check("그룹 이름: 28301은 C283 전선, 30320은 C303 자동차 부품",
              ks["28301"]["group"] == "C283 전선" and ks["30320"]["group"] == "C303 자동차 부품")

        report = (out / "io_report_2020.txt").read_text(encoding="utf-8")
        check("보고서에 음의 계수 1칸과 대표 부문이 나옴",
              "금속 행에서 1칸" in report and "전선 및 케이블" in report and "반도체 제조용 기계" in report)

        out2 = tmp / "out_zero"
        mod.main(["--table", str(table), "--concord", str(concord), "--year", "2020", "--out", str(out2),
                  "--zero-negative"])
        io2 = {r["io_code"]: r for r in read(out2 / "exposure_io_2020.csv")}
        check("--zero-negative면 음의 계수를 0으로", abs(float(io2["3022"]["cu"])) < 1e-12
              and abs(float(io2["3022"]["metal_total"]) - (0.10 + 0.03 + 0.001)) < 1e-9)

        out3 = tmp / "out_flows"
        mod.main(["--table", str(flows_only), "--concord", str(concord), "--year", "2020", "--out", str(out3)])
        io3 = {r["io_code"]: r for r in read(out3 / "exposure_io_2020.csv")}
        check("계수 시트가 없으면 총거래표 ÷ 총투입계로 같은 값",
              all(abs(float(io3[c][k]) - float(io[c][k])) < 1e-9 for c in io for k in ("cu", "al", "fe")))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    failed = [n for n, ok in results if not ok]
    print("\n%d개 중 %d개 통과" % (len(results), len(results) - len(failed)))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
