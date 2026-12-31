"""우리카드 이용대금명세서 분석. 화면은 ui.html, 이 파일은 명세서 읽기와 저장, 창을 맡는다.
사용법: python card.py / python card.py --test / python card.py --icon <파일.ico>"""
import ctypes, csv, hashlib, json, os, re, subprocess, sys, tempfile, threading, time, urllib.request, winreg
from collections import Counter
from ctypes import wintypes
from datetime import date, datetime, timedelta
from pathlib import Path

HERE = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
DATA = Path(os.environ.get("CARDREPORT_DIR") or Path(os.environ["LOCALAPPDATA"]) / "CardReport")
NONE = "미분류"
VERSION = "2.5.0"
LATEST = "https://api.github.com/repos/hyojun956/card-report/releases/latest"


class Unreadable(Exception):
    """(짧은 상태, 해결 방법) 화면에 그대로 보여준다."""


# ---------- 명세서 읽기 ----------
def norm(v):
    return "".join(str(v if v is not None else "").split()).casefold()


def money(v):
    """'16,837 \\n USD12.46'처럼 뒤에 외화가 붙어도 앞의 원화를 읽는다. 빈 칸은 0."""
    if isinstance(v, (int, float)):
        return round(v)
    s = str(v if v is not None else "").strip()
    if not s:
        return 0
    m = re.match(r"([-−]?)\s*([\d,]+(?:\.\d+)?)(?=\s|\\n|$)", s)
    if not m:
        raise ValueError(s)
    return (-1 if m[1] else 1) * round(float(m[2].replace(",", "")))


def find_columns(rows):
    """제목이 두 줄로 나뉘어 있어 위아래 줄을 함께 본다."""
    want = {"day": "이용일자", "kind": "매출구분", "name": "이용가맹점", "used": "이용금액", "months": "할부개월",
            "no": "회차", "amt": "원금", "ben": "혜택금액", "fee": "수수료"}
    for i, row in enumerate(rows[:40]):
        below = rows[i + 1] if i + 1 < len(rows) else []
        cols = {}
        for names in (row, below):
            for c, v in enumerate(names):
                for key, head in want.items():
                    if key not in cols and norm(v).startswith(head):
                        cols[key] = c
        if "day" in cols and norm(row[cols["day"]]).startswith("이용일자") and set(want) <= cols.keys():
            return i + 1, cols
    raise Unreadable("양식 다름", "이용일자, 이용가맹점, 원금 열을 찾지 못했습니다. 우리카드 이용대금명세서인지 확인하세요.")


def parse_rows(rows):
    start, cols = find_columns(rows)
    out, fee, total = [], 0, None
    for i, row in enumerate(rows[start:], start + 1):
        get = lambda k: row[cols[k]] if cols[k] < len(row) else ""
        kind, day = norm(get("kind")), str(get("day") or "").strip()
        m = re.fullmatch(r"(?:\d{2,4}\.)?(\d{1,2})\.(\d{1,2})", day)
        try:
            if not m:
                if kind == "합계":
                    total = [money(get("amt")), money(get("fee"))]
                elif day and kind:
                    raise ValueError(day)
                continue
            amt, ben, f, used = (money(get(k)) for k in ("amt", "ben", "fee", "used"))
            no, months = money(get("no")), money(get("months"))
        except ValueError as e:
            raise Unreadable("값을 읽지 못함", f"{i}번째 줄의 '{e}'를 읽지 못했습니다. 합계가 틀릴 수 있어 넣지 않았습니다.")
        if not (1 <= int(m[1]) <= 12 and 1 <= int(m[2]) <= 31):
            raise Unreadable("값을 읽지 못함", f"{i}번째 줄의 날짜 '{day}'가 올바르지 않습니다.")
        fee += f
        if not (amt or ben or used):
            continue  # 면제된 수수료 안내 줄
        check, abroad = "체크" in kind, re.search(r"([A-Z]{3})\s*([\d,.]+)", str(get("amt")))
        text = "체크" if check else f"할부 {no}/{months}회" if "할부" in kind else \
            f"해외 {abroad[1]} {abroad[2]}" if abroad else "해외" if "국외" in kind else kind.removeprefix("국내")
        out.append({"md": f"{int(m[1]):02}-{int(m[2]):02}", "name": " ".join(str(get("name")).split()), "kind": text,
                    "amt": used if check else amt, "ben": ben, "chk": check, "no": no if "할부" in kind else 0})
    if not out:
        raise Unreadable("내역 없음", "명세서에서 사용 내역을 찾지 못했습니다.")
    return {"rows": out, "fee": fee, "total": total}


def read_file(path):
    head = path.open("rb").read(8)
    if head[:4] == b"PK\3\4":
        from openpyxl import load_workbook
        with path.open("rb") as f:
            book = load_workbook(f, data_only=True)
            sheets = [[list(r) for r in ws.iter_rows(values_only=True)] for ws in book.worksheets]
    elif head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        import xlrd
        try:
            sheets = [[s.row_values(r) for r in range(s.nrows)] for s in xlrd.open_workbook(str(path)).sheets()]
        except xlrd.XLRDError as e:
            if "encrypt" in str(e).lower() or "workbook in ole2" in str(e).lower():
                raise Unreadable("암호 걸림", "엑셀에서 암호를 풀고 저장한 뒤 다시 추가하세요.")
            raise
    else:
        raise Unreadable("엑셀 파일 아님", "엑셀에서 열어 .xlsx로 저장한 뒤 다시 추가하세요.")
    error = Unreadable("내역 없음", "빈 파일입니다.")
    for rows in sheets:
        try:
            return parse_rows(rows)
        except Unreadable as e:
            error = e
            if e.args[0] != "양식 다름":
                break
    raise error


def shift(ym, n):
    k = int(ym[:4]) * 12 + int(ym[5:]) - 1 + n
    return f"{k // 12}-{k % 12 + 1:02}"


def guess_ym(rows, filename, made):
    """명세서에 결제월이 없어 파일 이름, 이용일, 파일 날짜로 짐작한다. 화면에서 고칠 수 있다."""
    m = re.search(r"(?<!\d)(20\d\d)\s*[년.\-_ ]?\s*(1[0-2]|0?[1-9])(?!\d)", filename)
    if m:
        return f"{m[1]}-{int(m[2]):02}"
    m = re.search(r"(?<!\d)(1[0-2]|0?[1-9])\s*월", filename)
    if m:
        month = int(m[1])
    else:
        days = [r["md"] for r in rows if not r["no"]] or [r["md"] for r in rows]
        count = Counter(int(d[:2]) for d in days)
        last = max((k for k in count if k % 12 + 1 not in count), key=lambda k: count[k], default=max(count))
        day = max(int(d[3:]) for d in days if int(d[:2]) == last)
        month = (date(2025, last, min(day, 28)) + timedelta(days=15 + max(0, day - 28))).month  # 결제일은 마감 약 보름 뒤
    limit = made + timedelta(days=31)
    return f"{limit.year if month <= limit.month else limit.year - 1}-{month:02}"


def full_date(row, ym):
    """연도가 없는 이용일에 연도를 붙인다. 할부는 회차만큼 거슬러 올라간다."""
    base = shift(ym, -row["no"]) if row["no"] else ym
    y, month = int(base[:4]), int(row["md"][:2])
    if row["no"]:
        y = min((y - 1, y, y + 1), key=lambda v: abs(v * 12 + month - (int(base[:4]) * 12 + int(base[5:]))))
    elif month > int(base[5:]):
        y -= 1
    return f"{y}-{row['md']}"


def load_rules():
    text = (HERE / "분류규칙.csv").read_text("utf-8-sig")
    return [(norm(r[0]), r[1].strip()) for r in list(csv.reader(text.splitlines()))[1:] if len(r) >= 2 and r[0].strip()]


def classify(name, rules):
    return next((cat for word, cat in rules if word in norm(name)), NONE)


# ---------- 저장 ----------
def read_json(path, default):
    try:
        return json.loads(path.read_text("utf-8"))
    except FileNotFoundError:
        return default
    except ValueError:  # 깨진 파일은 덮어쓰지 않고 남겨 둔다
        path.replace(path.with_name(f"{path.stem}_{datetime.now():%Y%m%d-%H%M%S}.bad"))
        return default


def write_json(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(value, ensure_ascii=False), "utf-8")
    tmp.replace(path)


def export_xlsx(path, sheets):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    book = Workbook()
    book.remove(book.active)
    for sheet in sheets:
        ws = book.create_sheet(sheet["title"])
        for r, row in enumerate(sheet["rows"], 1):
            for c, v in enumerate(row, 1):
                cell = ws.cell(r, c, v)
                if isinstance(v, str):
                    cell.data_type = "s"  # '='로 시작하는 가맹점명이 수식으로 실행되지 않게
                elif isinstance(v, (int, float)):
                    cell.number_format = "#,##0"
                if r == 1:
                    cell.font = Font(bold=True)
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 28 if col[0].column < 3 else 16
        ws.freeze_panes = "A2"
    book.save(path)


class Store:
    def __init__(self, folder):
        self.folder, self.lock, self.pending, self.rules = folder, threading.RLock(), {}, load_rules()
        self.files = read_json(folder / "statements.json", [])
        self.settings = read_json(folder / "settings.json", {})

    def view(self):
        """화면에 넘길 값. 최근 결제월이 앞."""
        out = []
        for f in sorted(self.files, key=lambda f: f["ym"], reverse=True):
            seen, rows = Counter(), []
            for r in f["rows"]:
                key = f"{f['ym']}|{r['md']}|{r['name']}|{r['amt']}"
                seen[key] += 1
                rows.append({**{k: r[k] for k in ("name", "kind", "amt", "ben", "chk")}, "id": f"{key}|{seen[key]}",
                             "ym": f["ym"], "date": full_date(r, f["ym"]), "cat": classify(r["name"], self.rules)})
            rows.sort(key=lambda r: r["date"], reverse=True)
            out.append({"ym": f["ym"], "name": f["name"], "fee": f["fee"], "rows": rows})
        return out

    def put(self, files):
        write_json(self.folder / "statements.json", files)
        self.files = files

    def find(self, ym):
        return next((f for f in self.files if f["ym"] == ym), None)

    def add(self, path):
        path = Path(path)
        base = {"name": path.name, "ym": "", "id": "", "ok": False}
        try:
            got = read_file(path)
        except Unreadable as e:
            return {**base, "state": e.args[0], "text": e.args[1]}
        except PermissionError:
            return {**base, "state": "열 수 없음", "text": "엑셀에서 열려 있으면 닫고 다시 추가하세요."}
        except Exception as e:
            return {**base, "state": "읽지 못함", "text": f"파일이 손상되었을 수 있습니다. ({type(e).__name__})"}
        ym = guess_ym(got["rows"], path.name, date.fromtimestamp(path.stat().st_mtime))
        new = {"ym": ym, "name": path.name, "rows": got["rows"], "fee": got["fee"]}
        paid = [sum(r["amt"] for r in got["rows"] if not r["chk"]), got["fee"]]
        n = len(got["rows"])
        text = f"{n}건, 명세서에 합계 줄이 없어 금액을 대조하지 못했습니다." if got["total"] is None else \
            f"{n}건, 청구 합계가 명세서와 같습니다." if paid == got["total"] else \
            f"{n}건, 명세서 합계와 {abs(sum(paid) - sum(got['total'])):,}원 다릅니다. 내역을 확인하세요."
        same = next((f for f in self.files if f["rows"] == new["rows"] and f["fee"] == new["fee"]), None)
        if same:
            return {**base, "ok": True, "ym": same["ym"], "state": "이미 있음", "text": "같은 내역이 이미 있어 새로 넣지 않았습니다."}
        if self.find(ym):
            key = f"p{len(self.pending) + 1}"
            self.pending[key] = new
            return {**base, "id": key, "ym": ym, "state": "결제월 겹침", "note": text,
                    "text": "이 결제월의 명세서가 이미 있습니다. 결제월을 바꾸거나 기존 내역을 바꾸세요."}
        self.put(self.files + [new])
        return {**base, "ok": True, "ym": ym, "state": "읽음", "text": text}

    def merge(self, changes):
        """휴대폰에서 바뀐 달만 바꾼다. 값이 없으면 다른 달로 옮겨진 것이다."""
        self.put([f for f in self.files if f["ym"] not in changes] + [{"ym": ym, **f} for ym, f in changes.items() if f])

    def place(self, key, ym, replace):
        """겹쳐서 미뤄 둔 명세서를 고른 결제월에 넣는다."""
        if key not in self.pending or not re.fullmatch(r"20\d\d-(0[1-9]|1[0-2])", ym) or (self.find(ym) and not replace):
            return False
        self.put([f for f in self.files if f["ym"] != ym] + [{**self.pending[key], "ym": ym}])
        del self.pending[key]
        return True

    def move(self, old, ym):
        f = self.find(old)
        if not f or self.find(ym) or not re.fullmatch(r"20\d\d-(0[1-9]|1[0-2])", ym):
            return False
        self.put([{**x, "ym": ym} if x is f else x for x in self.files])
        return True


# ---------- 업데이트 ----------
def fetch(url, timeout):
    return urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": "CardReport"}), timeout=timeout)


def newer(release):
    """새 버전이면 (버전, 주소, 해시). 해시가 없으면 받은 파일을 확인할 수 없어 알리지 않는다."""
    number = lambda v: tuple(int(n) for n in re.findall(r"\d+", v))
    asset = next((a for a in release["assets"] if a["name"] == "CardReport.exe"), {})
    digest = asset.get("digest") or ""
    if number(release["tag_name"]) > number(VERSION) and digest.startswith("sha256:"):
        return release["tag_name"].lstrip("v"), asset["browser_download_url"], digest[7:]


def swap(exe, data, digest):
    """받은 파일이 온전할 때만 바꾼다. 실행 중인 exe는 지울 수 없어 이름을 바꿔 두고 다음 실행 때 지운다."""
    if hashlib.sha256(data).hexdigest() != digest:
        raise ValueError("받은 파일이 온전하지 않습니다")
    new, old = exe.with_suffix(".new"), exe.with_suffix(".old")
    new.write_bytes(data)
    old.unlink(missing_ok=True)
    exe.rename(old)
    try:
        new.rename(exe)
    except OSError:
        old.rename(exe)
        raise


def sweep(exe):
    """업데이트가 남긴 이전 파일을 지운다. 이전 프로그램이 완전히 꺼질 때까지 잠시 기다린다."""
    for _ in range(20):
        try:
            exe.with_suffix(".old").unlink(missing_ok=True)
            return
        except OSError:
            time.sleep(0.5)


# ---------- 창 ----------
def brand_icon(text, path):
    from PIL import Image, ImageDraw, ImageFont
    im = Image.new("RGBA", (256, 256))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((10, 10, 246, 246), 51, fill="#3333A8")
    font = "malgunbd.ttf" if re.search("[가-힣]", text) else "arialbd.ttf"
    size = {1: 152, 2: 124}.get(len(text), 96)
    d.text((128, 128), text or "?", font=ImageFont.truetype(font, size), fill="white", anchor="mm")
    path.parent.mkdir(parents=True, exist_ok=True)
    im.save(path, sizes=[(n, n) for n in (16, 20, 24, 32, 48, 64, 128, 256)])


u32 = ctypes.WinDLL("user32")
comctl = ctypes.WinDLL("comctl32")
LRESULT = ctypes.c_ssize_t
SUBCLASS = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM, ctypes.c_size_t, ctypes.c_size_t)
comctl.DefSubclassProc.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
comctl.DefSubclassProc.restype = LRESULT
comctl.SetWindowSubclass.argtypes = [wintypes.HWND, SUBCLASS, ctypes.c_size_t, ctypes.c_size_t]
u32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND] + [ctypes.c_int] * 4 + [wintypes.UINT]
u32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]


@SUBCLASS
def no_caption(hwnd, msg, wp, lp, _id, _ref):
    """윈도우 제목 줄만 없앤다. 테두리는 남겨 크기 조절과 화면 맞춤이 그대로 된다."""
    if msg == 0x0083 and wp:  # WM_NCCALCSIZE
        rect = ctypes.cast(lp, ctypes.POINTER(wintypes.RECT))[0]
        top = rect.top
        result = comctl.DefSubclassProc(hwnd, msg, wp, lp)
        dpi = u32.GetDpiForWindow(hwnd)
        rect.top = top + (u32.GetSystemMetricsForDpi(33, dpi) + u32.GetSystemMetricsForDpi(92, dpi) if u32.IsZoomed(hwnd) else 0)
        return result
    return comctl.DefSubclassProc(hwnd, msg, wp, lp)


class Api:
    def __init__(self, store):
        self._store, self._window, self._found = store, None, None

    def _ui(self, fn):
        from System import Action
        form = self._window.native
        form.Invoke(Action(fn))

    def state(self):
        return {"files": self._store.view(), "settings": self._store.settings, "version": VERSION}

    def check(self):
        """새 버전 번호. 최신이면 빈 글자, 확인하지 못했으면 None."""
        self._found = None
        if getattr(sys, "frozen", False):
            try:
                with fetch(LATEST, 10) as r:
                    self._found = newer(json.load(r))
            except Exception:
                return None
        return self._found[0] if self._found else ""

    def update(self):
        """성공하면 새 프로그램을 켜고 이 창을 닫는다. 실패하면 이유를 돌려준다."""
        exe = Path(sys.executable)
        try:
            with fetch(self._found[1], 30) as r:
                swap(exe, r.read(), self._found[2])
        except PermissionError:
            return "이 폴더에는 새 파일을 쓸 수 없습니다. CardReport.exe를 바탕 화면 같은 곳으로 옮긴 뒤 다시 누르세요."
        except Exception as e:
            return f"업데이트하지 못했습니다. 지금 버전은 그대로 쓸 수 있습니다. ({e})"
        subprocess.Popen([str(exe), "--updated"], env={**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"})
        self._window.destroy()
        return ""

    def pick(self):
        import webview
        paths = self._window.create_file_dialog(webview.FileDialog.OPEN, allow_multiple=True, file_types=("엑셀 파일 (*.xls;*.xlsx)",))
        with self._store.lock:
            self._store.pending.clear()
            results = [self._store.add(p) for p in paths or ()]
        return {"files": self._store.view(), "results": results}

    def place(self, key, ym, replace):
        with self._store.lock:
            return {"ok": self._store.place(key, ym, replace), "files": self._store.view()}

    def move(self, old, ym):
        with self._store.lock:
            return {"ok": self._store.move(old, ym), "files": self._store.view()}

    def raw(self):
        return self._store.files

    def merge(self, changes):
        with self._store.lock:
            self._store.merge(changes)
            return self._store.view()

    def link(self):
        """모바일 연동 정보. 없으면 None."""
        return read_json(DATA / "sync.json", None)

    def keep_link(self, rec):
        write_json(DATA / "sync.json", rec)
        return True

    def qr(self, text):
        """QR의 검은 칸을 그리는 SVG 경로와 한 변의 칸 수."""
        import segno
        rows = [list(r) for r in segno.make(text, error="m", micro=False).matrix]
        return {"path": "".join(f"M{x} {y}h1v1h-1z" for y, r in enumerate(rows) for x, v in enumerate(r) if v), "size": len(rows)}

    def save(self, settings):
        with self._store.lock:
            old = self._store.settings
            self._store.settings = {**old, **settings}
            write_json(DATA / "settings.json", self._store.settings)
        if old.get("brand") != self._store.settings.get("brand"):
            self.brand()

    def brand(self):
        b = self._store.settings.get("brand") or {}
        path = DATA / "icon.ico"
        brand_icon(b.get("ini", ""), path)

        def apply():
            from System.Drawing import Icon
            self._window.native.Icon = Icon(str(path))
            self._window.native.Text = b.get("name") or "카드분석"
        self._ui(apply)

    def export(self, name, sheets):
        import webview
        got = self._window.create_file_dialog(webview.FileDialog.SAVE, save_filename=name, file_types=("엑셀 파일 (*.xlsx)",))
        if not got:
            return ""
        path = Path(got if isinstance(got, str) else got[0])
        path = path if path.suffix.lower() == ".xlsx" else path.with_name(path.name + ".xlsx")
        try:
            export_xlsx(path, sheets)
        except PermissionError:
            return "저장하지 못했습니다. 같은 이름의 파일이 엑셀에서 열려 있으면 닫고 다시 누르세요."
        subprocess.Popen(["explorer", "/select,", str(path)])
        return ""

    def backup(self):
        """휴대폰 웹앱(web/)이 읽는 파일."""
        import webview
        got = self._window.create_file_dialog(webview.FileDialog.SAVE, save_filename="카드분석 휴대폰용.json", file_types=("카드분석 파일 (*.json)",))
        if not got:
            return ""
        path = Path(got if isinstance(got, str) else got[0])
        path = path if path.suffix.lower() == ".json" else path.with_name(path.name + ".json")
        with self._store.lock:
            data = {"app": "CardReport", "files": self._store.files, "settings": {k: v for k, v in self._store.settings.items() if k != "size"}}
        try:
            write_json(path, data)
        except OSError:
            return "저장하지 못했습니다. 다른 폴더를 골라 다시 누르세요."
        subprocess.Popen(["explorer", "/select,", str(path)])
        return ""

    def minimize(self):
        self._window.minimize()

    def maximize(self):
        self._window.restore() if u32.IsZoomed(self._window.native.Handle.ToInt64()) else self._window.maximize()

    def close(self):
        self._window.destroy()

    def _hold(self, part):
        """누르고 있는 마우스를 윈도우에 넘겨 창을 옮기거나 크기를 바꾼다. 이미 뗐으면 넘기지 않는다."""
        def go():
            if u32.GetAsyncKeyState(2 if u32.GetSystemMetrics(23) else 1) & 0x8000:
                at = wintypes.POINT()
                u32.GetCursorPos(ctypes.byref(at))
                u32.ReleaseCapture()
                u32.PostMessageW(self._window.native.Handle.ToInt64(), 0x00A1, part, (at.y & 0xFFFF) << 16 | at.x & 0xFFFF)  # WM_NCLBUTTONDOWN
        self._ui(go)

    def drag(self):
        self._hold(2)  # HTCAPTION

    def grip(self):
        self._hold(12)  # HTTOP. 나머지 가장자리는 윈도우가 처리한다


def page():
    """함께 쓰는 스크립트를 본문에 끼워 넣는다."""
    ui = (HERE / "ui.html").read_text("utf-8")
    for n in ("common.js", "sync.js"):
        ui = ui.replace(f'<script src="{n}"></script>', f"<script>{(HERE / n).read_text('utf-8')}</script>")
    return ui


def message(text):
    u32.MessageBoxW(None, text, "카드분석", 0x40)


def has_webview2():
    for root, key in ((winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node"), (winreg.HKEY_LOCAL_MACHINE, "SOFTWARE"), (winreg.HKEY_CURRENT_USER, "SOFTWARE")):
        try:
            with winreg.OpenKey(root, key + r"\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}") as k:
                if winreg.QueryValueEx(k, "pv")[0] not in ("", "0.0.0.0"):
                    return True
        except OSError:
            pass
    return False


def main(updated=False):
    mutex = ctypes.WinDLL("kernel32", use_last_error=True)
    keep = mutex.CreateMutexW(None, False, "CardReport-" + re.sub(r"\W", "_", str(DATA)))
    busy = ctypes.get_last_error() == 183
    for _ in range(100 if updated else 0):  # 업데이트 직후에는 이전 창이 꺼지기를 기다린다
        if not busy:
            break
        time.sleep(0.2)
        mutex.CloseHandle(keep)
        keep = mutex.CreateMutexW(None, False, "CardReport-" + re.sub(r"\W", "_", str(DATA)))
        busy = ctypes.get_last_error() == 183
    if busy:
        return message("카드분석이 이미 실행 중입니다.")
    if not has_webview2():
        return message("이 PC에 Microsoft Edge WebView2 런타임이 없어 실행할 수 없습니다.\n마이크로소프트 홈페이지에서 'WebView2 런타임'을 설치한 뒤 다시 실행하세요.")
    if getattr(sys, "frozen", False):
        threading.Thread(target=sweep, args=(Path(sys.executable),), daemon=True).start()
    import webview
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("CardReport")
    store = Store(DATA)
    api, size = Api(store), store.settings.get("size") or {}
    brand = store.settings.get("brand") or {}
    dark = store.settings.get("theme") == "dark"
    DATA.mkdir(parents=True, exist_ok=True)
    (DATA / "page.html").write_text(page(), "utf-8")  # 연동 암호화는 파일이나 https 주소로 연 화면에서만 된다
    window = webview.create_window(brand.get("name") or "카드분석", url=(DATA / "page.html").as_uri(), js_api=api,
                                   width=size.get("w", 1200), height=size.get("h", 910), min_size=(860, 560),
                                   maximized=size.get("max", False), background_color="#16181d" if dark else "#ffffff")
    api._window = window

    def shown():
        def fix():
            hwnd = window.native.Handle.ToInt64()
            comctl.SetWindowSubclass(hwnd, no_caption, 1, 0)
            from System.Windows.Forms import Screen
            form, area = window.native, Screen.FromHandle(window.native.Handle).WorkingArea
            if not u32.IsZoomed(hwnd) and (form.Width > area.Width or form.Height > area.Height):  # 작은 모니터
                w, h = min(form.Width, area.Width), min(form.Height, area.Height)
                u32.SetWindowPos(hwnd, None, area.X + (area.Width - w) // 2, area.Y + (area.Height - h) // 2, w, h, 0x0014)
            u32.SetWindowPos(hwnd, None, 0, 0, 0, 0, 0x0037)  # 테두리 다시 계산
        api._ui(fix)
        api.brand()

    def closing():
        form = window.native
        zoomed, k = bool(u32.IsZoomed(form.Handle.ToInt64())), u32.GetDpiForWindow(form.Handle.ToInt64()) / 96
        old = store.settings.get("size") or {}
        now = {"w": old.get("w", 1200), "h": old.get("h", 910)} if zoomed or u32.IsIconic(form.Handle.ToInt64()) else {"w": round(form.Width / k), "h": round(form.Height / k)}
        with store.lock:
            store.settings = {**store.settings, "size": {**now, "max": zoomed}}
            write_json(DATA / "settings.json", store.settings)

    window.events.shown += shown
    window.events.closing += closing
    webview.start(gui="edgechromium")
    return keep


def test():
    head = [["이용대금명세서 상세 내역"], ["이용\n일자", "카드\n구분", "이용\n카드", "매출\n구분", "이용가맹점(은행)명", "이용금액\n(해외현지/\n체크카드)", "할부\n개월", "당월결제하실금액", "", "", "", "", "결제후 잔액", "할부가격"],
            ["", "", "", "", "", "", "", "회차", "원금", "혜택금액", "환율", "수수료"]]
    row = lambda day, kind, name, used, months, no, amt, ben, fee: [day, "신용", "1", kind, name, used, months, no, amt, ben, "0", fee, "0", "0"]
    rows = head + [row("10.01", "국내일시불", "문자 면제", "0", "0", "0", "0", "0", "0"), row("11.01", "국내체크", "와우", "7,890", "0", "0", "0", "0", "0"),
                   ["", "", "", "카드소계", "소계", "", "0", "0", "0", "0", "0", "0"],
                   row("03.17", "국내할부", "전자\u3000주\u3000", "240,000", "24", "21", "10,000", "0", "0"), row("10.23", "국내일시불", "스타벅스", "5,000", "0", "0", "4,965", "35", "0"),
                   row("11.21", "국외일시불", "=1+1", "12.34", "0", "0", "16,837 \\n USD12.46", "0", "50"), ["", "", "", "합계", "통합청구합계", "", "0", "0", "31,802", "35", "0", "50"]]
    got = parse_rows(rows)
    assert [r["kind"] for r in got["rows"]] == ["체크", "할부 21/24회", "일시불", "해외 USD 12.46"], got
    assert got["fee"] == 50 and got["total"] == [31802, 50] and got["rows"][1]["name"] == "전자 주"
    made = date(2026, 12, 30)
    assert guess_ym(got["rows"], "명세서.xls", made) == guess_ym(got["rows"], "20261230150755_12월 결제.xls", made) == "2026-12"
    assert guess_ym(got["rows"], "2025년 1월.xls", made) == guess_ym(got["rows"], "a_202501.xls", made) == "2025-01"
    assert guess_ym([{"md": "12-13", "no": 0}, {"md": "01-11", "no": 0}], "x.xls", date(2026, 1, 20)) == "2026-01"
    assert [full_date(r, "2026-12") for r in got["rows"]][1:3] == ["2025-03-17", "2026-10-23"]
    assert full_date({"md": "12-30", "no": 0}, "2026-01") == "2025-12-30"
    for bad in ("없음", "1.2.3"):
        try:
            parse_rows(head + [row("10.23", "국내일시불", "가게", "1", "0", "0", bad, "0", "0")])
            raise AssertionError("잘못된 금액을 거르지 못함")
        except Unreadable:
            pass
    from openpyxl import Workbook, load_workbook
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)

        def make(name, data):
            book = Workbook()
            for r, line in enumerate(data, 1):
                for c, v in enumerate(line, 1):
                    book.active.cell(r, c, v).data_type = "s"
            book.save(d / name)
            return d / name
        a, b = make("12월 결제.xlsx", rows), make("12월.xlsx", rows[:-3] + rows[-1:])
        (d / "x.xls").write_text("<table>")
        s = Store(d)
        first = s.add(a)
        assert first["ok"] and "명세서와 같습니다" in first["text"], first
        assert s.add(a)["state"] == "이미 있음" and s.add(d / "x.xls")["state"] == "엑셀 파일 아님"
        clash = s.add(b)
        assert clash["id"] and "다릅니다" in clash["note"] and len(s.files) == 1, clash
        assert not s.place(clash["id"], clash["ym"], False) and s.place(clash["id"], shift(clash["ym"], -1), False)
        assert not s.move(clash["ym"], shift(clash["ym"], -1)) and s.move(clash["ym"], "2024-02")
        assert [f["ym"] for f in Store(d).view()] == [shift(clash["ym"], -1), "2024-02"]
        s.merge({"2024-02": None, "2024-03": {k: v for k, v in s.find("2024-02").items() if k != "ym"}})
        assert [f["ym"] for f in Store(d).view()] == [shift(clash["ym"], -1), "2024-03"]
        (d / "settings.json").write_text("{깨짐", "utf-8")
        assert Store(d).settings == {} and list(d.glob("*.bad"))
        export_xlsx(d / "out.xlsx", [{"title": "사용건별", "rows": [["가맹점", "금액"], ["=1+1", 100]]}])
        assert load_workbook(d / "out.xlsx").active["A2"].data_type == "s"
        brand_icon("GT", d / "i.ico")
        exe, good = d / "CardReport.exe", hashlib.sha256(b"new").hexdigest()
        exe.write_bytes(b"now")
        try:
            swap(exe, b"broken", good)
            raise AssertionError("깨진 파일을 거르지 못함")
        except ValueError:
            assert exe.read_bytes() == b"now"
        swap(exe, b"new", good)
        assert exe.read_bytes() == b"new" and exe.with_suffix(".old").read_bytes() == b"now"
        sweep(exe)
        assert not exe.with_suffix(".old").exists() and not exe.with_suffix(".new").exists()
    release = lambda tag, digest="sha256:ab": {"tag_name": tag, "assets": [{"name": "CardReport.exe", "browser_download_url": "u", "digest": digest}]}
    assert newer(release("v99.0.0")) == ("99.0.0", "u", "ab") and not newer(release("v" + VERSION)) and not newer(release("v1.10.0")) and not newer(release("v99.0.0", None))
    assert classify("스타 벅스 강남점", load_rules()) == classify("동네커피 마트점", load_rules()) == "카페" and "const opinion" in page() and "class Sync " in page()
    code = Api(None).qr("https://example.com/#link=" + "a" * 43)
    assert code["size"] >= 33 and code["path"].startswith("M0 0h1")
    if sys.stdout:
        print("테스트 통과")


if __name__ == "__main__":
    arg = sys.argv[1] if len(sys.argv) > 1 else ""
    if arg == "--test":
        test()
    elif arg == "--icon":
        brand_icon("카드", Path(sys.argv[2]))
    elif arg == "--version":
        Path(sys.argv[2]).write_text(VERSION)
    else:
        main(arg == "--updated")
