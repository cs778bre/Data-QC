"""분기별 피드백 PDF를 공종별 누적 PDF로 나누는 스크립트.

사용법 (저장소 맨 위 폴더에서):
    python3 _도구/공종별_피드백_만들기.py

입력
  01_원본데이터/2026/피드백/*.pdf        분기별 피드백 원본
  02_정리데이터/2026/피드백_공종분류.csv  쪽마다 주공종·관련공종을 적은 분류표
출력
  03_결과보고서/2026/공종별_피드백/<공종>_피드백_누적.pdf
  03_결과보고서/2026/공종별_피드백/공종별_피드백_분류표.xlsx

분류표에 없는 피드백 쪽이 원본에 있으면 목록을 출력하고 멈춥니다.
"""
import csv
import re
import subprocess
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pypdf import PdfReader, PdfWriter

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "01_원본데이터/2026/피드백"
CSV = ROOT / "02_정리데이터/2026/피드백_공종분류.csv"
OUT = ROOT / "03_결과보고서/2026/공종별_피드백"

TRADES = {
    "0": "0.공통", "1": "1.골조", "2": "2.습식(조적,미장)", "3": "3.방수", "4": "4.타일",
    "5": "5.석공사", "6": "6.도장", "7": "7.내장", "8": "8.유리", "8-1": "8-1.창호",
    "9": "9.(건축)기타", "10": "10.기계", "11": "11.전기", "14": "14.인프라(토목)",
}


def report_key(name):
    m = re.search(r"(\d{6})\.pdf$", name)
    return m.group(1) if m else name


def report_label(name):
    m = re.search(r"(\d\d)년[ _]*([^_ ]+?)_", name)
    return f"{m.group(1)}년 {m.group(2)}" if m else name


def page_text(pdf, p):
    return subprocess.run(["pdftotext", "-f", str(p), "-l", str(p), "-layout", str(pdf), "-"],
                          capture_output=True, text=True, check=True).stdout


def clean(s):
    return re.sub(r"\s{2,}", " ", s).strip()


def scan(pdf):
    """원본 PDF의 피드백 쪽 정보를 읽는다. {쪽: dict}"""
    info, section = {}, ""
    for p in range(1, len(PdfReader(pdf).pages) + 1):
        t = page_text(pdf, p)
        m = re.search(r"(\S+(?:공종|파트))\s+주요\s*항목", t)
        if m:
            section = m.group(1)
        if "FEEDBACK" not in t:
            continue
        lines = [l for l in t.splitlines() if l.strip()]
        no = re.search(r"NO\.\s*(\d+)", t)
        d = re.search(r"보고\s+(\S+)\s+(\d\d)-(\d\d)-(\d\d)", t)
        title = next((clean(l) for l in lines[1:4] if "NO." not in l and "FEEDBACK" not in l), "")
        cls = next((l for l in lines if "분류" in l), "")
        marks = [n for k, n in (("품질", "품질안전"), ("법규", "법규/지침"), ("(하자|사용)", "하자/사용성"))
                 if re.search(r"■\s*" + k, cls)]
        body, keep = [], False
        for l in lines:
            if re.match(r"\s*요\s*약", l):
                keep = True
            elif "세부내용" in l:
                break
            if keep:
                l = clean(re.sub(r"^\s*요\s*약", "", l).split(" | ")[0] if "|" in l else re.sub(r"^\s*요\s*약", "", l))
                l = re.sub(r"\s*관련현장$", "", l)
                if l:
                    body.append(l)
        info[p] = {
            "구분": section, "번호": f"NO.{no.group(1)}" if no else "",
            "보고일": f"20{d.group(2)}-{d.group(3)}-{d.group(4)}" if d else "",
            "제목": title, "분류": ", ".join(marks), "요약": "\n".join(body),
        }
    return info


def main():
    rows = list(csv.DictReader(CSV.open(encoding="utf-8")))
    scans = {f.name: scan(f) for f in sorted(SRC.glob("*.pdf"))}

    listed = {(r["원본파일"], int(r["쪽"])) for r in rows}
    missing = [(f, p, i["제목"]) for f, s in scans.items() for p, i in s.items() if (f, p) not in listed]
    if missing:
        print("분류표에 없는 피드백 쪽이 있습니다. 피드백_공종분류.csv에 추가하세요:")
        for f, p, t in missing:
            print(f"  {f}, {p}쪽, {t}")
        sys.exit(1)

    items = []
    for r in rows:
        f, p = r["원본파일"], int(r["쪽"])
        if f not in scans or p not in scans[f]:
            sys.exit(f"원본에 없는 쪽: {f} {p}쪽")
        trades = [r["주공종"]] + [x for x in r["관련공종"].split(";") if x]
        for t in trades:
            if t not in TRADES:
                sys.exit(f"알 수 없는 공종 '{t}': {f} {p}쪽")
        items.append({**scans[f][p], "원본파일": f, "쪽": p, "주공종": r["주공종"],
                      "관련공종": trades[1:], "비고": r["비고"]})
    # 원본 쪽의 보고일이 갱신되지 않은 경우가 있어, 보고서 파일 날짜(파일명 끝 6자리) 순으로 정렬
    items.sort(key=lambda i: (report_key(i["원본파일"]), i["쪽"]))

    OUT.mkdir(parents=True, exist_ok=True)
    for old in OUT.glob("*_피드백_누적.pdf"):
        old.unlink()
    readers = {f: PdfReader(SRC / f) for f in scans}
    counts = {}
    for code, name in TRADES.items():
        sel = [i for i in items if i["주공종"] == code or code in i["관련공종"]]
        if not sel:
            continue
        w = PdfWriter()
        for i in sel:
            w.add_page(readers[i["원본파일"]].pages[i["쪽"] - 1])
            mark = "" if i["주공종"] == code else " (관련)"
            w.add_outline_item(f"{report_label(i['원본파일'])} {i['구분']} {i['번호']} {i['제목']}{mark}", len(w.pages) - 1)
        w.add_metadata({"/Title": f"{name} 피드백 누적본"})
        with open(OUT / f"{name}_피드백_누적.pdf", "wb") as fh:
            w.write(fh)
        counts[name] = (sum(i["주공종"] == code for i in sel), len(sel))

    write_xlsx(items, counts)
    for name, (main_n, total) in counts.items():
        print(f"{name}: {total}쪽 (주공종 {main_n}, 관련 {total - main_n})")


def write_xlsx(items, counts):
    wb = Workbook()
    ws = wb.active
    ws.title = "분류표"
    hdr = ["보고서", "보고일", "원본 구분", "번호", "제목", "요약(문제 ⇒ 개선)", "분류", "주공종", "관련공종", "비고", "원본파일", "쪽"]
    ws.append(hdr)
    for i in items:
        ws.append([report_label(i["원본파일"]), i["보고일"], i["구분"], i["번호"], i["제목"], i["요약"], i["분류"], TRADES[i["주공종"]],
                   ", ".join(TRADES[t] for t in i["관련공종"]), i["비고"], i["원본파일"], i["쪽"]])
    style(ws, [12, 11, 11, 8, 34, 70, 16, 16, 24, 30, 40, 6])
    for row in ws.iter_rows(min_row=2):
        row[7].fill = PatternFill("solid", fgColor="FFF2CC")
    ws.freeze_panes = "F2"
    ws.auto_filter.ref = f"A1:L{len(items) + 1}"

    ws2 = wb.create_sheet("공종별 건수")
    ws2.append(["공종", "주공종", "관련공종", "PDF 쪽수"])
    for name, (m, t) in counts.items():
        ws2.append([name, m, t - m, t])
    style(ws2, [20, 10, 10, 10])
    wb.save(OUT / "공종별_피드백_분류표.xlsx")


def style(ws, widths):
    thin = Side(style="thin", color="BFBFBF")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for k, w in enumerate(widths):
        ws.column_dimensions[chr(65 + k)].width = w


if __name__ == "__main__":
    main()
