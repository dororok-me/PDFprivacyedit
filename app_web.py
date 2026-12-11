"""PDF 개인정보 삭제 앱 — 웹 화면(pywebview) + 파이썬 엔진"""
import os, re, sys, json, threading, subprocess, traceback

def _crash(msg):
    """창 없는 exe에서 오류가 나면 파일로 남기고 알림창을 띄움"""
    try:
        d = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
        p = os.path.join(d, "오류기록.txt")
        with open(p, "a", encoding="utf-8") as fp:
            fp.write("=" * 60 + "\n" + msg + "\n")
    except Exception:
        p = "(기록 실패)"
    if sys.platform == "win32":
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, f"앱을 시작할 수 없습니다.\n\n{msg[-1500:]}\n\n기록: {p}", "PDF 개인 정보 제거기", 0x10)

try:
    import webview
except Exception:
    _crash(traceback.format_exc()); sys.exit(1)

if getattr(sys, "frozen", False):
    BASE = sys._MEIPASS
    sys.path.insert(0, BASE)
else:
    BASE = os.path.dirname(os.path.abspath(__file__))
from engine import redact_file, CATEGORIES, DEFAULT_ON

UI = os.path.join(BASE, "ui", "index.html")
_FD = getattr(webview, "FileDialog", None)                  # pywebview 6 은 FileDialog.OPEN/FOLDER, 5 는 OPEN_DIALOG/FOLDER_DIALOG
OPEN_DIALOG = _FD.OPEN if _FD else OPEN_DIALOG
FOLDER_DIALOG = _FD.FOLDER if _FD else FOLDER_DIALOG
def _read_build():
    """빌드 때 ui/build.txt 에 적어 둔 번호 (어느 exe 를 쓰는지 화면·로그에서 바로 알 수 있게)"""
    try:
        with open(os.path.join(BASE, "ui", "build.txt"), encoding="utf-8") as fp:
            return fp.read().strip() or "개발판"
    except OSError:
        return "개발판"
BUILD = _read_build()
LOG_FILE = os.path.join(os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__)), "로그.txt")

# 저장 파일명 규칙. {이름}=원본 파일 이름(확장자 제외), {번호}=목록 순번(001, 002, …)
# 명단 엑셀을 넣으면 {조번}(면접 조번) {수험번호} {접수번호} {대기실} 도 쓸 수 있다.
DEFAULT_NAME = "{이름}_삭제본"
ROSTER_NAME = "{조번}"                      # 명단을 넣었을 때 기본 규칙
ROSTER_FIELDS = ("조번", "수험번호", "접수번호", "대기실")
VAR_FIELDS = ("이름", "번호") + ROSTER_FIELDS
_BAD_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]')


def clean_pattern(pattern):
    pattern = _BAD_CHARS.sub("", (pattern or "").strip())
    if not pattern:
        pattern = DEFAULT_NAME
    if not any("{%s}" % k in pattern for k in VAR_FIELDS):   # 규칙에 변하는 부분이 없으면 순번을 붙여 겹치지 않게
        pattern += "_{번호}"
    return pattern


def make_name(pattern, path, n, total, info=None):
    """info: 명단에서 찾은 {조번, 수험번호, 접수번호, 대기실}. 없으면 그 자리에 '미확인'이 들어간다."""
    stem, ext = os.path.splitext(os.path.basename(path))
    width = max(3, len(str(total)))
    name = pattern.replace("{이름}", stem).replace("{번호}", str(n).zfill(width))
    for k in ROSTER_FIELDS:
        if "{%s}" % k in name:
            v = (info or {}).get(k) or ""
            name = name.replace("{%s}" % k, _BAD_CHARS.sub("", v) if v else "미확인_" + stem)
    return name + (ext if ext.lower() == ".pdf" else ".pdf")


# ---------------------------------------------------------------------------
# 명단 엑셀: 접수번호 → 면접 조번 등. 파일 이름 속 숫자 중 접수번호와 맞는 것을 찾는다.
# ---------------------------------------------------------------------------
ROSTER_HEADERS = {           # 열 제목(공백 제거)에 이 글자가 들어 있으면 그 열로 본다
    "접수번호": ("접수번호", "접수번"),
    "조번":     ("면접조번", "조번", "면접조"),
    "수험번호": ("수험번호",),
    "대기실":   ("대기실",),
}


def _norm_no(v):
    """접수번호를 비교용 문자열로: 1062.0 → '1062', ' 0105 ' → '105'"""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return s.lstrip("0") or "0"


def load_roster(path):
    """엑셀에서 접수번호 표를 읽어 {접수번호: {조번, 수험번호, 접수번호, 대기실}} 반환. (시트 이름, 표) 튜플."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            for hi, row in enumerate(rows[:20]):
                cells = [str(c).replace(" ", "") if c is not None else "" for c in row]
                cols = {}
                for key, names in ROSTER_HEADERS.items():
                    for ci, c in enumerate(cells):
                        if c and any(n in c for n in names):
                            cols[key] = ci
                            break
                if "접수번호" in cols and "조번" in cols:
                    table = {}
                    for r in rows[hi + 1:]:
                        no = _norm_no(r[cols["접수번호"]] if cols["접수번호"] < len(r) else None)
                        if not no:
                            continue
                        info = {}
                        for k, ci in cols.items():
                            v = r[ci] if ci < len(r) else None
                            if isinstance(v, float) and v.is_integer():
                                v = int(v)
                            info[k] = "" if v is None else str(v).strip()
                        info["접수번호"] = no
                        table[no] = info
                    if table:
                        return ws.title, table
        raise ValueError("'접수번호'와 '면접 조번' 열이 있는 표를 찾지 못했습니다. 첫 줄에 열 제목이 있어야 합니다.")
    finally:
        wb.close()


def find_in_roster(path, table):
    """파일 이름에 들어 있는 숫자들 가운데 명단의 접수번호와 맞는 것 → 그 학생 정보. 없으면 None"""
    if not table:
        return None
    stem = os.path.splitext(os.path.basename(path))[0]
    nums = re.findall(r"\d+", stem)
    for m in sorted(nums, key=lambda x: -len(x.lstrip("0"))):   # 긴 숫자(접수번호 4자리)부터
        info = table.get(_norm_no(m))
        if info:
            return info
    return None


class Api:
    def __init__(self):
        self._win = None
        self._running = False
        self._logs = []
        self._roster = None          # {접수번호: {...}}  (밑줄 이름: pywebview 가 공개 속성을 JS 에 노출하며 창 객체를 재귀 탐색하다 멈추는 문제 방지)
        self._roster_path = None

    # ---------------- 상태 ----------------
    def categories(self):
        return {"all": CATEGORIES, "default": sorted(DEFAULT_ON), "name_pattern": DEFAULT_NAME,
                "roster_pattern": ROSTER_NAME, "build": BUILD}

    # ---------------- 명단 엑셀 (접수번호 → 면접 조번) ----------------
    def pick_roster(self):
        try:
            r = self._dialog(OPEN_DIALOG, allow_multiple=False,
                             file_types=("엑셀 파일 (*.xlsx;*.xlsm)",))
        except Exception:
            e = self._fail("명단 선택"); return {"ok": False, "msg": e["error"]}
        p = self._one_path(r)
        if not p:
            return {"ok": False, "msg": None}
        try:
            sheet, table = load_roster(p)
        except Exception as e:
            self._log(f"명단 읽기 실패 {p}: {e}")
            return {"ok": False, "msg": f"명단을 읽지 못했습니다: {e}"}
        self._roster, self._roster_path = table, p
        self._log(f"명단 불러옴: {p} (시트 '{sheet}', {len(table)}명)")
        return {"ok": True, "path": p, "name": os.path.basename(p), "count": len(table), "sheet": sheet}

    def clear_roster(self):
        self._roster, self._roster_path = None, None
        return True

    def lookup(self, paths):
        """각 파일이 명단의 누구인지 미리 보기. {path: {조번,…} | None}"""
        if not self._roster:
            return {}
        return {p: find_in_roster(p, self._roster) for p in paths}

    # ---------------- 파일 선택 ----------------
    def _dialog(self, *args, **kw):
        """파일 선택 창은 반드시 화면(UI) 스레드에서 열어야 함.
        윈도우에서 다른 스레드에서 열면 본 창이 '응답 없음'이 되고 선택 창이 뒤로 숨는다."""
        fn = lambda: self._win.create_file_dialog(*args, **kw)
        if sys.platform == "win32":
            try:
                form = self._win.native
                if form is not None and form.InvokeRequired:
                    from System import Func, Type
                    self._log("대화상자: UI 스레드로 넘겨서 엶")
                    box = {}
                    def _run():
                        try: box["v"] = fn()
                        except Exception: box["e"] = traceback.format_exc()
                    form.Invoke(Func[Type](_run))
                    if "e" in box: self._log("파일 선택 창 오류\n" + box["e"])
                    return box.get("v")
            except Exception:
                self._log("UI 스레드 호출 실패, 직접 실행\n" + traceback.format_exc())
        return fn()

    def pick_files(self):
        try:
            r = self._dialog(OPEN_DIALOG, allow_multiple=True, file_types=("PDF 파일 (*.pdf)",))
            self._log(f"파일 선택 대화상자 결과: {r!r}")
            return {"items": self.expand(list(r or []))}
        except Exception:
            return self._fail("파일 선택")

    def pick_folder(self):
        """폴더 하나를 고르면 그 폴더(와 하위 폴더) 안의 PDF. {folder, items[, error]} 반환"""
        try:
            r = self._dialog(FOLDER_DIALOG)
            self._log(f"폴더 선택 대화상자 결과: {r!r}")
            raw = self._one_path(r)
            if raw is None:
                return {"folder": None, "items": []}            # 취소
            folder = self._as_dir(raw)
            if not folder:
                self._log(f"폴더로 인식 못함: {raw!r}")
                return {"folder": None, "items": [], "error": f"폴더로 인식하지 못했습니다: {raw}"}
            return self._scan_folder(folder)
        except Exception:
            return self._fail("폴더 선택")

    def add_path(self, text):
        """사용자가 붙여넣은 경로(폴더 또는 PDF). 대화상자가 안 될 때의 우회로"""
        try:
            p = (text or "").strip().strip('"').strip()
            self._log(f"경로 직접 입력: {p!r}")
            if not p:
                return {"folder": None, "items": [], "error": "경로를 붙여넣어 주세요"}
            if os.path.isfile(p):
                return {"folder": None, "items": self.expand([p])}
            folder = self._as_dir(p)
            if not folder:
                return {"folder": None, "items": [], "error": f"그런 폴더나 파일이 없습니다: {p}"}
            return self._scan_folder(folder)
        except Exception:
            return self._fail("경로 입력")

    def _scan_folder(self, folder):
        items = self.expand([folder])
        if not items:
            try:
                names = sorted(os.listdir(folder))[:40]
            except OSError as e:
                names = [f"(읽기 실패: {e})"]
            self._log(f"폴더 '{folder}' 에 PDF 없음. 폴더 내용: " + " | ".join(names))
        else:
            self._log(f"폴더 '{folder}' 안의 PDF {len(items)}개 (하위 폴더 포함)")
        return {"folder": folder, "items": items}

    @staticmethod
    def _as_dir(p):
        """대화상자가 준 값을 폴더 경로로. 폴더가 아니면 끝 조각을 떼고(파일 경로·'Folders' 꼬리) 다시 본다"""
        p = str(p).strip().strip("{}").strip('"')
        for c in (p, p.rstrip("\\/"), os.path.dirname(p.rstrip("\\/"))):
            if c and os.path.isdir(c):
                return os.path.abspath(c)
        return None

    def pick_dst(self):
        try:
            r = self._dialog(FOLDER_DIALOG)
            self._log(f"저장 폴더 대화상자 결과: {r!r}")
            raw = self._one_path(r)
            return {"path": self._as_dir(raw) if raw else None}
        except Exception:
            return self._fail("저장 폴더 선택")

    @staticmethod
    def _one_path(r):
        """대화상자 결과(튜플/리스트/문자열/None)에서 경로 하나만 안전하게 꺼낸다"""
        if not r:
            return None
        if isinstance(r, str):
            return r
        return r[0] if len(r) else None

    def expand(self, paths):
        """폴더는 그 안의 PDF로 풀고(하위 폴더 포함, '_삭제본' 폴더는 제외), 파일은 그대로. [{path, name, dir}] 반환"""
        out = []
        if isinstance(paths, str):          # 문자열 하나가 오면 글자 단위로 쪼개지지 않게
            paths = [paths]
        for p in paths:
            if not isinstance(p, str):
                p = str(p)
            p = p.strip("{}")
            if os.path.isdir(p):
                cands = []
                for root, dirs, fnames in os.walk(p):
                    dirs[:] = sorted(d for d in dirs if not d.startswith(".") and not d.endswith("_삭제본"))
                    cands += [os.path.join(root, f) for f in sorted(fnames)
                              if f.lower().endswith(".pdf") and os.path.isfile(os.path.join(root, f))]
            elif p.lower().endswith(".pdf") and os.path.isfile(p):
                cands = [p]
            else:
                continue
            for c in cands:
                c = os.path.abspath(c)
                out.append({"path": c, "name": os.path.basename(c), "dir": os.path.dirname(c)})
        return out

    @staticmethod
    def _find_file(p):
        """그 경로의 파일을 돌려준다. 없으면 한글 정규화(NFC/NFD)·대소문자만 다른 같은 이름을 폴더에서 찾는다."""
        import unicodedata
        if os.path.isfile(p):
            return p
        for form in ("NFC", "NFD"):
            q = unicodedata.normalize(form, p)
            if os.path.isfile(q):
                return q
        d, b = os.path.dirname(p), os.path.basename(p)
        want = unicodedata.normalize("NFC", b).casefold()
        try:
            for n in os.listdir(d):
                if unicodedata.normalize("NFC", n).casefold() == want and os.path.isfile(os.path.join(d, n)):
                    return os.path.join(d, n)
        except OSError:
            pass
        return None

    @staticmethod
    def _missing_detail(p):
        d = os.path.dirname(p)
        if not os.path.isdir(d):
            return f"파일 없음: {p}\n  폴더 자체가 없음: {d}"
        try:
            names = [n for n in os.listdir(d) if n.lower().endswith(".pdf")][:30]
        except OSError as e:
            names = [f"(폴더를 읽지 못함: {e})"]
        return f"파일 없음: {p}\n  폴더는 있음. 폴더 안 PDF {len(names)}개: " + " | ".join(names)

    def default_dst(self, first_path):
        base = os.path.dirname(first_path)
        return os.path.join(os.path.dirname(base), os.path.basename(base) + "_삭제본")

    # ---------------- 실행 ----------------
    def run(self, jobs, dst, ocr, name_pattern=DEFAULT_NAME):
        """jobs: [{path, cats:[...]}], name_pattern: 저장 파일명 규칙 ({이름}=원본 이름, {번호}=순번)"""
        if self._running:
            return {"ok": False, "msg": "이미 실행 중입니다."}
        if not jobs:
            return {"ok": False, "msg": "PDF 파일을 먼저 추가하세요."}
        if not dst:
            return {"ok": False, "msg": "저장 폴더를 정하세요."}
        for j in jobs:                       # 경로가 조금 달라졌어도(한글 정규화·대소문자) 같은 파일을 다시 찾아 본다
            fixed = self._find_file(j["path"])
            if not fixed:
                self._log(self._missing_detail(j["path"]))
                return {"ok": False, "msg": f"파일을 찾을 수 없습니다: {j['path']}\n(옮기거나 지우지 않았는지 확인하고, 목록을 비운 뒤 다시 넣어 주세요. 자세한 내용은 '로그 보기')"}
            if fixed != j["path"]:
                self._log(f"경로 보정: {j['path']} → {fixed}")
                j["path"] = fixed
        dst = os.path.abspath(dst)
        if any(os.path.dirname(j["path"]) == dst for j in jobs):
            return {"ok": False, "msg": "원본이 있는 폴더를 저장 폴더로 쓸 수 없습니다."}
        name_pattern = clean_pattern(name_pattern)
        if any("{%s}" % k in name_pattern for k in ROSTER_FIELDS) and not self._roster:
            return {"ok": False, "msg": "파일명 규칙에 {조번} 같은 명단 항목이 있는데 명단 엑셀을 넣지 않았습니다."}
        os.makedirs(dst, exist_ok=True)
        dirs = sorted({os.path.dirname(j["path"]) for j in jobs})
        self._log(f"실행: 파일 {len(jobs)}개 (원본 폴더 {len(dirs)}곳: {'; '.join(dirs)}) → {dst}  파일명 규칙: {name_pattern}")
        self._running = True
        threading.Thread(target=self._work, args=(jobs, dst, ocr, name_pattern), daemon=True).start()
        return {"ok": True}

    def _emit(self, fn, payload):
        try:
            self._win.evaluate_js(f"{fn}({json.dumps(payload, ensure_ascii=False)})")
        except Exception:
            self._logs.append("화면 호출 실패 " + fn + "\n" + traceback.format_exc())

    def _log(self, s):
        self._logs.append(s)
        try:                                 # 화면이 안 보여도 exe 옆 로그.txt 에 남긴다
            with open(LOG_FILE, "a", encoding="utf-8") as fp:
                fp.write(s + "\n")
        except OSError:
            pass
        self._emit("onLog", s)

    def _fail(self, what):
        """API 메서드 안에서 난 예외를 로그에 남기고 화면에 보일 값으로 바꾼다 (예외가 그대로 나가면 화면에선 아무 일도 안 생김)"""
        tb = traceback.format_exc()
        self._log(f"{what} 오류\n{tb}")
        last = tb.strip().splitlines()[-1] if tb.strip() else "?"
        return {"error": f"{what} 중 오류: {last}"}

    def _work(self, jobs, dst, ocr, name_pattern=DEFAULT_NAME):
        report, used = {}, set()
        for n, j in enumerate(jobs, 1):
            path, cats = j["path"], set(j["cats"])
            info = find_in_roster(path, self._roster) if self._roster else None
            f = make_name(name_pattern, path, n, len(jobs), info)
            unmatched = bool(self._roster) and info is None and any("{%s}" % k in name_pattern for k in ROSTER_FIELDS)
            if unmatched:
                self._log(f"⚠ 명단에서 접수번호를 찾지 못함: {os.path.basename(path)} → {f}")
            if f in used:
                stem, ext = os.path.splitext(f); k = 2
                while f"{stem}({k}){ext}" in used: k += 1
                f = f"{stem}({k}){ext}"
            used.add(f)
            try:
                if not os.path.isfile(path):
                    raise FileNotFoundError(self._missing_detail(path))
                hits, sources = redact_file(path, os.path.join(dst, f), cats, ocr=ocr)
                report[f] = {"원본": path, "명단": info, "pages": {str(k + 1): v for k, v in sources.items()},
                             "hits": [h.as_dict() for h in hits]}
                warn = any(v == "none" for v in sources.values()) or unmatched
                self._emit("onFileDone", {"path": path, "hits": len(hits), "warn": warn, "n": n, "total": len(jobs)})
                src = {"text": 0, "ocr": 0, "none": 0}
                for v in sources.values(): src[v] = src.get(v, 0) + 1
                bycat = {}
                for h in hits: bycat[CATEGORIES[h.category]] = bycat.get(CATEGORIES[h.category], 0) + 1
                detail = ", ".join(f"{k} {v}" for k, v in bycat.items()) or "탐지 없음"
                self._log(f"[{n}/{len(jobs)}] {f} → {len(hits)}곳 삭제 ({detail})  "
                          f"페이지: 텍스트 {src['text']}, OCR {src['ocr']}, 없음 {src['none']}  항목: {','.join(sorted(cats))}"
                          + ("  ⚠ 텍스트 없음(OCR 실패)" if warn else ""))
            except Exception:
                self._emit("onFileDone", {"path": path, "hits": 0, "error": True, "n": n, "total": len(jobs)})
                self._log(f"[{n}/{len(jobs)}] {f} ✖ 오류\n{traceback.format_exc()}")
        with open(os.path.join(dst, "_report.json"), "w", encoding="utf-8") as fp:
            json.dump(report, fp, ensure_ascii=False, indent=1)
        try:                                 # 문제가 생기면 이 파일만 보내 주면 됨
            with open(os.path.join(dst, "_log.txt"), "w", encoding="utf-8") as fp:
                fp.write("\n".join(self._logs))
        except OSError:
            pass
        self._running = False
        self._log(f"완료. 저장 위치: {dst}")
        self._emit("onAllDone", {"dst": dst})

    # ---------------- 드래그 앤 드롭 (파이썬 쪽 리스너로만 전체 경로를 받을 수 있음) ----------------
    def attach_drop(self):
        try:
            el = self._win.dom.get_element("#drop")
            el.events.drop += self._on_drop
        except Exception:
            self._log("드롭 리스너 등록 실패\n" + traceback.format_exc())

    def _on_drop(self, e):
        files = (e.get("dataTransfer") or {}).get("files") or []
        paths = [f.get("pywebviewFullPath") for f in files if f.get("pywebviewFullPath")]
        self._log(f"드롭된 경로: {paths!r}")
        items = self.expand(paths)
        self._emit("onDropped", {"items": items, "raw": len(files)})

    # ---------------- 성적 추출 ----------------
    def extract_grades(self, paths, dst):
        if self._running:
            return {"ok": False, "msg": "이미 실행 중입니다."}
        if not paths:
            return {"ok": False, "msg": "PDF 파일을 먼저 추가하세요."}
        if not dst:
            return {"ok": False, "msg": "저장 폴더를 정하세요."}
        os.makedirs(dst, exist_ok=True)
        self._running = True
        threading.Thread(target=self._grades_work, args=(paths, dst), daemon=True).start()
        return {"ok": True}

    def _grades_work(self, paths, dst):
        try:
            from grades import extract_to_xlsx
            out = os.path.join(dst, "성취도_추출.xlsx")
            n, errors, out = extract_to_xlsx(paths, out)
            for e in errors: self._log("성적 추출 오류: " + e)
            self._log(f"성적 추출 완료: {n}개 → {out}")
            self._emit("onGradesDone", {"ok": True, "n": n, "errors": len(errors), "out": out})
        except Exception:
            self._log("성적 추출 실패\n" + traceback.format_exc())
            self._emit("onGradesDone", {"ok": False})
        finally:
            self._running = False

    # ---------------- 기타 ----------------
    def open_folder(self, d):
        if not d or not os.path.isdir(d):
            return False
        if sys.platform == "win32": os.startfile(d)
        elif sys.platform == "darwin": subprocess.Popen(["open", d])
        else: subprocess.Popen(["xdg-open", d])
        return True

    def get_logs(self):
        return self._logs


if __name__ == "__main__":
    try:
        api = Api()
        api._logs.append(f"빌드 {BUILD}")
        api._win = webview.create_window("PDF 개인 정보 제거기", UI, js_api=api, width=1060, height=780,
                                        min_size=(900, 620), background_color="#f3efe6", text_select=True)
        api._win.events.loaded += api.attach_drop
        webview.start(debug=False)
    except Exception:
        _crash(traceback.format_exc()); sys.exit(1)
