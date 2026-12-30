"""우리카드 이용내역 엑셀 월별 분석. '이용내역' 폴더에 엑셀을 넣고 실행.
사용법: python card.py [YYYY-MM]  (생략하면 지난달) / python card.py --test"""
import csv, re, shutil, sys, tempfile, traceback, zipfile
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

FROZEN = getattr(sys, "frozen", False)  # exe로 실행 중
HERE = Path(sys.executable if FROZEN else __file__).resolve().parent
INBOX = HERE / "이용내역"
# shortcut: 실제 우리카드 파일 없이 추정한 열 이름, 못 읽는 파일이 나오면 여기에 추가 (앞에 있는 이름이 우선)
COLUMNS = {
    "date": ["이용일시", "이용일자", "이용일", "승인일시", "승인일자", "승인일", "거래일시", "거래일자", "거래일"],
    "time": ["이용시간", "승인시간", "승인시각", "거래시간"],
    "merchant": ["이용가맹점명", "이용가맹점", "가맹점명", "가맹점", "이용처", "사용처", "이용하신곳"],
    "amount": ["이용금액", "승인금액", "거래금액", "사용금액", "국내이용금액", "금액"],
    "cancel_amount": ["취소금액"],
    "status": ["취소여부", "승인상태", "이용상태", "거래상태", "처리상태", "상태", "승인구분", "취소"],
    "approval_no": ["승인번호"],
    "currency": ["통화", "통화코드", "거래통화"],
    "installment": ["할부개월", "할부개월수", "할부기간", "할부"],
    "industry": ["업종", "업종명", "가맹점업종"],
    "card": ["이용카드", "카드명", "카드번호", "이용카드번호", "카드"],
}


def prev_month(ym):
    return (date.fromisoformat(ym + "-01") - timedelta(days=1)).strftime("%Y-%m")


def find_header(rows):
    """이용일·가맹점·금액이 모두 있는 첫 줄을 제목 줄로 본다."""
    for i, row in enumerate(rows[:40]):
        names = [re.sub(r"\((원|krw)\)", "", norm(str(v or ""))) for v in row]
        cols = {f: next(names.index(a) for a in al if a in names) for f, al in COLUMNS.items() if set(al) & set(names)}
        if {"date", "merchant", "amount"} <= cols.keys():
            return i, cols
    return None


def parse_date(day, clock):
    if isinstance(day, datetime):
        day = day.strftime("%Y-%m-%d %H:%M")
    m = re.match(r"\s*(\d{4}|\d{2}(?=\D))\D*(\d{1,2})\D*(\d{1,2})(.*)", str(day or ""), re.S)
    if not m:
        return None
    try:
        d = date(int(m[1]) + (2000 if len(m[1]) == 2 else 0), int(m[2]), int(m[3]))
    except ValueError:
        return None
    hm = re.search(r"(\d{1,2}):(\d{2})", str(clock or "") or m[4])
    return f"{d} {int(hm[1]):02}:{hm[2]}" if hm else str(d)


def parse_amount(v):
    if isinstance(v, (int, float)):
        return v
    m = re.fullmatch(r"([-−]?)[₩\\]?([\d,]+(?:\.\d+)?)원?", norm(str(v or "")))
    if not m:
        return None
    n = float(m[2].replace(",", ""))
    return (-1 if m[1] else 1) * (int(n) if n.is_integer() else n)


def read_file(path):
    if not zipfile.is_zipfile(path):  # 옛 .xls 이거나 HTML을 .xls로 내려준 파일
        raise SystemExit(f"{path.name}: 옛 형식이거나 암호가 걸린 파일입니다. 엑셀에서 열어 "
                         "'Excel 통합 문서(.xlsx)'로 암호 없이 다시 저장하고 원본은 폴더에서 빼 주세요.")
    txs, skipped, found = [], 0, False
    with path.open("rb") as f:  # 확장자가 .xls인 xlsx도 읽는다
        sheets = [list(ws.iter_rows(values_only=True)) for ws in load_workbook(f, data_only=True).worksheets]
    for rows in sheets:
        header = find_header(rows)
        if not header:
            continue
        found = True
        start, cols = header
        for row in rows[start + 1:]:
            get = lambda f: row[cols[f]] if f in cols else None
            when, amount, name = parse_date(get("date"), get("time")), parse_amount(get("amount")), str(get("merchant") or "").strip()
            if when is None or amount is None or not name:
                skipped += any(v not in (None, "") for v in row)
                continue
            status, cancel_amount = norm(str(get("status") or "")), abs(parse_amount(get("cancel_amount")) or 0)
            canceled = cancel_amount > 0 or status == "y" or ("취소" in status and "미취소" not in status)
            if "부분취소" in status and not cancel_amount:
                raise SystemExit(f"{path.name}: {when} {name} 부분취소 금액을 찾을 수 없어 중단합니다.")
            currency = str(get("currency") or "").strip().upper()
            txs.append({"approvedAt": when, "merchantName": name, "amount": amount, "canceled": canceled,
                        "canceledAmount": cancel_amount or abs(amount), "currency": "KRW" if currency in ("", "원", "원화") else currency,
                        "approvalNo": str(get("approval_no") or ""), "installment": get("installment"),
                        "industry": str(get("industry") or "") or "업종 정보 없음", "card": str(get("card") or "")})
    if not found:
        raise SystemExit(f"{path.name}: 이용일·가맹점·금액 제목 줄을 찾지 못했습니다. card.py의 COLUMNS에 열 이름을 추가해야 합니다.")
    print(f"  {path.name}: {len(txs)}건" + (f" (거래가 아닌 것으로 보고 건너뛴 줄 {skipped}개)" if skipped else ""))
    return txs


def load_all(folder):
    """기간이 겹치는 파일의 같은 거래는 최신 파일 것만 쓴다(그 사이 취소됐을 수 있다)."""
    files = sorted((p for p in folder.iterdir() if p.suffix.lower() in (".xlsx", ".xls") and not p.name.startswith("~$")),
                   key=lambda p: p.stat().st_mtime)
    if not files:
        raise SystemExit(f"엑셀 파일이 없습니다. 이 폴더에 넣어 주세요: {folder}")
    merged = {}
    for p in files:
        groups = defaultdict(list)
        for t in read_file(p):
            groups[t["approvedAt"], t["merchantName"], t["amount"], t["approvalNo"], t["card"]].append(t)
        merged.update(groups)
    return [t for g in merged.values() for t in g]


def load_rules():
    path = HERE / "분류규칙.csv"
    if not path.exists():  # exe 첫 실행: 고칠 수 있게 기본 규칙을 옆에 꺼내 둔다
        shutil.copyfile(Path(__file__).parent / "분류규칙.csv", path)
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:  # 엑셀에서 저장하면 cp949로 바뀔 수 있다
        text = raw.decode("cp949")
    return [(r[0], r[1].strip()) for r in list(csv.reader(text.splitlines()))[1:] if len(r) >= 2 and r[0].strip()]


def norm(s):
    return "".join(s.split()).casefold()


def classify(name, rules):
    return next((cat for word, cat in rules if norm(word) in norm(name)), "미분류")


def net(t):
    """취소를 뺀 실제 사용액. 음수 금액은 별도 취소 줄로 보고 그대로 더한다."""
    if t["canceled"] and t["amount"] > 0:
        return t["amount"] - t["canceledAmount"]
    return t["amount"]


def compare(txs, ym, keyfn):
    """[항목, 당월 건수, 당월, 전월, 증감액, 증감률] 당월 금액 큰 순. 원화가 아닌 거래는 뺀다."""
    now, before, count = defaultdict(int), defaultdict(int), defaultdict(int)
    for t in txs:
        if t["currency"] != "KRW":
            continue
        k, m = keyfn(t), t["approvedAt"][:7]
        if m == ym:
            now[k] += net(t)
            count[k] += net(t) != 0
        elif m == prev_month(ym):
            before[k] += net(t)
    rows = [[k, count[k], now[k], before[k], now[k] - before[k], (now[k] - before[k]) / before[k] if before[k] else None]
            for k in sorted(now.keys() | before.keys(), key=lambda k: (-now[k], -before[k]))]
    a, b = sum(now.values()), sum(before.values())
    return rows + [["합계", sum(count.values()), a, b, a - b, (a - b) / b if b else None]]


def add_sheet(wb, title, header, rows, money=(), percent=()):
    ws = wb.create_sheet(title)
    for r, row in enumerate([header, *rows], 1):
        for c, v in enumerate(row, 1):
            cell = ws.cell(r, c, v)
            if isinstance(v, str):
                cell.data_type = "s"  # '='로 시작하는 가맹점명이 수식으로 실행되지 않게
            if r == 1:
                cell.font = Font(bold=True)
            elif c in money:
                cell.number_format = "#,##0"
            elif c in percent:
                cell.number_format = "+0.0%;-0.0%;0.0%"
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 26 if col[0].column == 1 else 16
    ws.freeze_panes = "A2"
    return ws


def build(txs, ym, rules):
    cat = lambda t: classify(t["merchantName"], rules)
    wb = Workbook()
    wb.remove(wb.active)
    cols = ["당월 건수", ym, prev_month(ym), "증감액", "증감률"]
    for title, fn in (("분류별", cat), ("업종별", lambda t: t["industry"]), ("가맹점별", lambda t: t["merchantName"])):
        add_sheet(wb, title, [title[:-1], *cols], compare(txs, ym, fn), money=(3, 4, 5), percent=(6,))
    detail = [[t["approvedAt"], t["merchantName"], cat(t), net(t), t["amount"], "취소" if t["canceled"] else "",
               t["currency"], t["installment"], t["industry"], t["card"]]
              for t in sorted(txs, key=lambda t: t["approvedAt"], reverse=True)]
    ws = add_sheet(wb, "사용건별", ["이용일시", "가맹점", "분류", "실사용액", "이용금액", "취소", "통화", "할부",
                                "업종", "카드"], detail, money=(4, 5))
    ws.auto_filter.ref = ws.dimensions
    return wb


def main(ym):
    ym = ym or prev_month(date.today().strftime("%Y-%m"))
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", ym):
        raise SystemExit("월은 2026-11 형식으로 입력하세요.")
    rules = load_rules()
    INBOX.mkdir(exist_ok=True)
    print("파일 읽는 중")
    txs = load_all(INBOX)
    months = sorted({t["approvedAt"][:7] for t in txs})
    if ym not in months:
        raise SystemExit(f"{ym} 거래가 없습니다. 파일에 있는 달: {', '.join(months) or '없음'}")
    txs = [t for t in txs if t["approvedAt"][:7] in (ym, prev_month(ym))]
    out = HERE / f"카드분석_{ym}_{datetime.now():%Y%m%d-%H%M%S}.xlsx"
    build(txs, ym, rules).save(out)

    print(f"\n{'분류':<12}{'당월':>14}{'전월':>14}{'증감':>14}")
    for k, _, a, b, d, _ in compare(txs, ym, lambda t: classify(t["merchantName"], rules)):
        print(f"{k:<12}{a:>14,}{b:>14,}{d:>+14,}")
    print(f"\n취소 {sum(t['canceled'] or t['amount'] < 0 for t in txs)}건 반영")
    if prev_month(ym) not in months:
        print(f"※ {prev_month(ym)} 내역이 없어 전월이 0으로 나옵니다. 전월 파일도 넣어 주세요.")
    foreign = sum(t["currency"] != "KRW" for t in txs)
    if foreign:
        print(f"※ 원화가 아닌 거래 {foreign}건은 합계에서 뺐습니다. '사용건별' 시트에서 확인하세요.")
    print(f"저장: {out}")


def test():
    import os
    head = ["이용일자", "이용시간", "승인번호", "이용가맹점명", "이용금액(원)", "취소 금액", "상태", "통화"]
    old = [["우리카드 이용내역"], [], head,
           ["2026.10.03", "09:00", "1", "스타벅스", "4,000", None, "매입", None],
           ["2026.11.03", "12:00", "2", "스타 벅스 강남점", "6,000원", None, "매입", None],
           ["2026.11.05", "12:00", "3", "무신사", 9000, None, "매입", None], ["합계", None, None, None, "19,000"]]
    new = [head, ["2026-11-05", "12:00", "3", "무신사", 9000, None, "취소", None],
           [datetime(2026, 11, 4), "12:00", "4", "무신사", 50000, 20000, "부분취소", None],
           ["20261106", "12:00", "5", "AWS", 30.5, None, "매입", "USD"],
           ["2026-11-07", "12:00", "6", "=1+1", 100, None, "매입", None],
           ["2026-11-08", "12:00", "7", "없는가게", 700, None, "매입", None],
           ["2026-11-09", "12:00", "7", "없는가게", -700, None, "취소", None]]
    with tempfile.TemporaryDirectory() as d:
        for i, rows in enumerate((old, new)):
            wb = Workbook()
            for r, row in enumerate(rows, 1):
                for c, v in enumerate(row, 1):
                    cell = wb.active.cell(r, c, v)
                    if isinstance(v, str):
                        cell.data_type = "s"
            p = Path(d) / f"{i}.xlsx"
            wb.save(p)
            os.utime(p, (i + 1, i + 1))
        txs = load_all(Path(d))
        (Path(d) / "old.xls").write_text("<table>")
        try:
            load_all(Path(d))
            raise AssertionError("옛 형식을 거르지 못함")
        except SystemExit:
            pass
    rules = load_rules()
    rows = {r[0]: r[1:] for r in compare(txs, "2026-11", lambda t: classify(t["merchantName"], rules))}
    assert rows["식비"] == [1, 6000, 4000, 2000, 0.5], rows
    assert rows["의류"][:2] == [1, 30000], rows  # 새 파일의 취소가 옛 파일을 덮는다
    assert rows["합계"][1:3] == [36100, 4000], rows
    assert parse_date("26.11.03", None) == "2026-11-03" and parse_date("합계", None) is None
    wb = build(txs, "2026-11", rules)
    assert [c.data_type for c in wb["사용건별"]["B"] if c.value == "=1+1"] == ["s"]
    print("테스트 통과")


def run_exe():
    """더블클릭 실행: 창이 바로 닫히지 않게 결과나 오류를 보여주고 기다린다."""
    try:
        INBOX.mkdir(exist_ok=True)
        print(f"카드 이용내역 엑셀을 이 폴더에 넣어 주세요:\n  {INBOX}\n")
        main(input("분석할 달 (예: 2026-11, 그냥 엔터 = 지난달): ").strip())
    except SystemExit as e:
        print(e)
    except Exception:
        traceback.print_exc()
    input("\n엔터를 누르면 닫힙니다.")


if __name__ == "__main__":
    arg = sys.argv[1] if len(sys.argv) > 1 else None
    if arg == "--test":
        test()
    elif FROZEN and not arg:
        run_exe()
    else:
        main(arg)
