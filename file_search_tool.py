"""
ファイル文字列検索ツール（高速版）
対象: PDF / Excel (.xlsx) / Word (.docx)
最適化:
  - 並列処理 (ThreadPoolExecutor)
  - キーワード発見時の早期終了
  - PyMuPDF による高速PDFテキスト抽出（未インストール時はpypdfにフォールバック）
キーワード: カンマ区切りで複数指定可能（AND / OR 選択）
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import shutil
from pathlib import Path
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
import os

# ── ライブラリ確認 ──────────────────────────
try:
    import fitz  # PyMuPDF
    PYMUPDF_OK = True
except ImportError:
    PYMUPDF_OK = False

try:
    from pypdf import PdfReader
    PYPDF_OK = True
except ImportError:
    PYPDF_OK = False

try:
    import openpyxl
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

try:
    import docx as docxlib
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

PDF_OK = PYMUPDF_OK or PYPDF_OK


# ========== テキスト抽出（早期終了対応） ==========

def _match(text: str, keywords: list[str], and_mode: bool) -> list[str]:
    """
    テキストにキーワードが含まれるか判定。
    and_mode=True  → 全キーワードが含まれる場合のみヒット
    and_mode=False → いずれか1つでもヒット
    戻り値: ヒットしたキーワードのリスト（空リスト = ヒットなし）
    """
    hit = [kw for kw in keywords if kw in text]
    if and_mode:
        return hit if len(hit) == len(keywords) else []
    return hit


def extract_pdf(path: Path, keywords: list[str], case: bool,
                and_mode: bool) -> tuple[list[str], str]:
    """PDFを1ページずつ読み、ヒットしたキーワードリストを返す"""
    kws = keywords if case else [k.lower() for k in keywords]

    if PYMUPDF_OK:
        try:
            doc = fitz.open(str(path))
            found: set[str] = set()
            for page in doc:
                text = page.get_text()
                if not case:
                    text = text.lower()
                for kw in kws:
                    if kw in text:
                        found.add(kw)
                # AND: 全部揃ったら早期終了
                if and_mode and len(found) == len(kws):
                    break
            doc.close()
            result = _match("", kws, and_mode) if not found else (
                list(found) if not and_mode else
                (list(found) if len(found) == len(kws) else []))
            # ※ 上記を簡潔に書き直す
            if and_mode:
                hit_kws = list(found) if len(found) == len(kws) else []
            else:
                hit_kws = list(found)
            # 元のキーワード（大文字小文字保持）に変換して返す
            kw_map = {(k if case else k.lower()): k for k in keywords}
            return [kw_map.get(k, k) for k in hit_kws], ""
        except Exception as e:
            return [], str(e)

    if PYPDF_OK:
        try:
            reader = PdfReader(str(path))
            found: set[str] = set()
            for page in reader.pages:
                text = page.extract_text() or ""
                if not case:
                    text = text.lower()
                for kw in kws:
                    if kw in text:
                        found.add(kw)
                if and_mode and len(found) == len(kws):
                    break
            if and_mode:
                hit_kws = list(found) if len(found) == len(kws) else []
            else:
                hit_kws = list(found)
            kw_map = {(k if case else k.lower()): k for k in keywords}
            return [kw_map.get(k, k) for k in hit_kws], ""
        except Exception as e:
            return [], str(e)

    return [], "PDF読取ライブラリなし"


def extract_xlsx(path: Path, keywords: list[str], case: bool,
                 and_mode: bool) -> tuple[list[str], str]:
    """Excelをセル単位で読み、ヒットしたキーワードリストを返す"""
    kws = keywords if case else [k.lower() for k in keywords]
    try:
        wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
        found: set[str] = set()
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for cell in row:
                    if cell is None:
                        continue
                    text = str(cell)
                    if not case:
                        text = text.lower()
                    for kw in kws:
                        if kw in text:
                            found.add(kw)
                    if and_mode and len(found) == len(kws):
                        break
        wb.close()
        if and_mode:
            hit_kws = list(found) if len(found) == len(kws) else []
        else:
            hit_kws = list(found)
        kw_map = {(k if case else k.lower()): k for k in keywords}
        return [kw_map.get(k, k) for k in hit_kws], ""
    except Exception as e:
        return [], str(e)


def extract_docx(path: Path, keywords: list[str], case: bool,
                 and_mode: bool) -> tuple[list[str], str]:
    """Wordを段落単位で読み、ヒットしたキーワードリストを返す"""
    kws = keywords if case else [k.lower() for k in keywords]
    try:
        doc = docxlib.Document(str(path))
        found: set[str] = set()
        for para in doc.paragraphs:
            text = para.text
            if not case:
                text = text.lower()
            for kw in kws:
                if kw in text:
                    found.add(kw)
            if and_mode and len(found) == len(kws):
                break
        if and_mode:
            hit_kws = list(found) if len(found) == len(kws) else []
        else:
            hit_kws = list(found)
        kw_map = {(k if case else k.lower()): k for k in keywords}
        return [kw_map.get(k, k) for k in hit_kws], ""
    except Exception as e:
        return [], str(e)


def search_file(path: Path, keywords: list[str], case: bool,
                and_mode: bool) -> tuple[list[str], str]:
    """
    ファイル1件を検索。
    戻り値: (ヒットしたキーワードリスト, エラーメッセージ)
    """
    ext = path.suffix.lower()
    if ext == ".pdf":
        return extract_pdf(path, keywords, case, and_mode)
    elif ext in (".xlsx", ".xlsm"):
        if not OPENPYXL_OK:
            return [], "openpyxl未インストール"
        return extract_xlsx(path, keywords, case, and_mode)
    elif ext == ".docx":
        if not DOCX_OK:
            return [], "python-docx未インストール"
        return extract_docx(path, keywords, case, and_mode)
    return [], "非対応形式"


def find_files(root: Path, exts: set[str], recursive: bool) -> list[Path]:
    result = []
    for ext in exts:
        if recursive:
            result.extend(root.rglob(f"*{ext}"))
        else:
            result.extend(root.glob(f"*{ext}"))
    return sorted(set(result))


# ========== GUI ==========

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("ファイル文字列検索ツール（高速版）ver3.0")
        self.resizable(True, True)
        self.minsize(760, 620)
        self._hit_files: list[Path] = []
        self._build_ui()

    # ── UI構築 ───────────────────────────────

    def _build_ui(self):
        pad = dict(padx=10, pady=5)

        # ライブラリ状況バー
        lib_frame = ttk.LabelFrame(self, text=" ライブラリ状況 ")
        lib_frame.pack(fill="x", **pad)
        libs = [
            ("PyMuPDF（高速PDF）", PYMUPDF_OK),
            ("pypdf（PDF）",       PYPDF_OK),
            ("openpyxl（Excel）",  OPENPYXL_OK),
            ("python-docx（Word）",DOCX_OK),
        ]
        row = ttk.Frame(lib_frame)
        row.pack(fill="x", padx=8, pady=4)
        for name, ok in libs:
            color = "#4ec94e" if ok else "#f44747"
            mark  = "✓" if ok else "✗"
            ttk.Label(row, text=f"{mark} {name}", foreground=color,
                      font=("", 9)).pack(side="left", padx=8)
        if not PYMUPDF_OK:
            ttk.Label(lib_frame,
                      text="  ★ PDF高速化: pip install pymupdf",
                      foreground="#dcdcaa", font=("", 8)).pack(
                anchor="w", padx=8, pady=(0, 4))

        # ─ 検索フォルダ ─
        sf = ttk.LabelFrame(self, text=" 検索対象フォルダ ")
        sf.pack(fill="x", **pad)
        self.dir_var = tk.StringVar(value=r"C:\検索したいフォルダ")
        ttk.Entry(sf, textvariable=self.dir_var, width=58).pack(
            side="left", padx=8, pady=6, fill="x", expand=True)
        ttk.Button(sf, text="参照…",
                   command=lambda: self._browse_dir(self.dir_var)).pack(
            side="left", padx=(0, 8))

        # ─ コピー先フォルダ ─
        cf = ttk.LabelFrame(self, text=" ヒットファイルのコピー先フォルダ ")
        cf.pack(fill="x", **pad)
        self.copy_var = tk.StringVar(value=r"C:\検索結果")
        ttk.Entry(cf, textvariable=self.copy_var, width=58).pack(
            side="left", padx=8, pady=6, fill="x", expand=True)
        ttk.Button(cf, text="参照…",
                   command=lambda: self._browse_dir(self.copy_var)).pack(
            side="left", padx=(0, 8))

        # ─ キーワード ─
        kf = ttk.LabelFrame(self, text=" 検索キーワード（カンマ区切りで複数指定可） ")
        kf.pack(fill="x", **pad)
        krow = ttk.Frame(kf)
        krow.pack(fill="x", padx=8, pady=(6, 2))
        ttk.Label(krow, text="キーワード:").pack(side="left")
        self.kw_var = tk.StringVar()
        ttk.Entry(krow, textvariable=self.kw_var, width=48,
                  font=("Consolas", 10)).pack(side="left", padx=6)
        ttk.Label(krow, text="例: 銘板,組立図,配管",
                  foreground="#888").pack(side="left")
        # AND / OR 選択
        krow2 = ttk.Frame(kf)
        krow2.pack(fill="x", padx=8, pady=(0, 6))
        self.andor_var = tk.StringVar(value="OR")
        ttk.Label(krow2, text="複数キーワードの条件:").pack(side="left")
        ttk.Radiobutton(krow2, text="OR（いずれかを含む）",
                        variable=self.andor_var, value="OR").pack(
            side="left", padx=(8, 4))
        ttk.Radiobutton(krow2, text="AND（すべてを含む）",
                        variable=self.andor_var, value="AND").pack(
            side="left", padx=4)

        # ─ オプション ─
        opt = ttk.Frame(self)
        opt.pack(fill="x", padx=12, pady=2)
        ttk.Label(opt, text="対象形式:").pack(side="left")
        self.chk_pdf  = tk.BooleanVar(value=True)
        self.chk_xlsx = tk.BooleanVar(value=True)
        self.chk_docx = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt, text="PDF",          variable=self.chk_pdf ).pack(side="left", padx=4)
        ttk.Checkbutton(opt, text="Excel(.xlsx)", variable=self.chk_xlsx).pack(side="left", padx=4)
        ttk.Checkbutton(opt, text="Word(.docx)",  variable=self.chk_docx).pack(side="left", padx=4)

        opt2 = ttk.Frame(self)
        opt2.pack(fill="x", padx=12, pady=2)
        self.case_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(opt2, text="大文字・小文字を区別",
                        variable=self.case_var).pack(side="left", padx=4)
        self.sub_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt2, text="サブフォルダも検索",
                        variable=self.sub_var).pack(side="left", padx=4)
        self.copy_chk = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt2, text="ヒットファイルをコピー",
                        variable=self.copy_chk).pack(side="left", padx=4)

        # 並列数
        opt3 = ttk.Frame(self)
        opt3.pack(fill="x", padx=12, pady=2)
        cpu = os.cpu_count() or 4
        ttk.Label(opt3, text=f"並列処理数（CPUコア数: {cpu}）:").pack(side="left")
        self.workers_var = tk.IntVar(value=min(cpu, 8))
        ttk.Spinbox(opt3, from_=1, to=32, textvariable=self.workers_var,
                    width=5).pack(side="left", padx=6)
        ttk.Label(opt3, text="※ 大きくするほど速いが、PCへの負荷も上がります",
                  foreground="#888").pack(side="left", padx=4)

        # ─ ボタン ─
        bf = ttk.Frame(self)
        bf.pack(fill="x", **pad)
        self.run_btn = ttk.Button(bf, text="🔍 検索実行",
                                  command=self._start_search, width=16)
        self.run_btn.pack(side="left", padx=4)
        ttk.Button(bf, text="ログをクリア",
                   command=self._clear_log, width=14).pack(side="left", padx=4)
        ttk.Button(bf, text="ログを保存",
                   command=self._save_log,  width=14).pack(side="left", padx=4)

        # ─ プログレス ─
        self.progress_var = tk.DoubleVar()
        ttk.Progressbar(self, variable=self.progress_var,
                        maximum=100).pack(fill="x", padx=10, pady=(4, 2))
        self.status_var = tk.StringVar(value="待機中")
        ttk.Label(self, textvariable=self.status_var,
                  anchor="w").pack(fill="x", padx=12)

        # ─ ログ ─
        lf = ttk.LabelFrame(self, text=" 検索ログ ")
        lf.pack(fill="both", expand=True, **pad)
        self.log_box = scrolledtext.ScrolledText(
            lf, state="disabled", font=("Consolas", 9),
            bg="#1e1e1e", fg="#d4d4d4")
        self.log_box.pack(fill="both", expand=True, padx=6, pady=6)
        self.log_box.tag_config("hit",   foreground="#4ec94e")
        self.log_box.tag_config("miss",  foreground="#666666")
        self.log_box.tag_config("copy",  foreground="#9cdcfe")
        self.log_box.tag_config("error", foreground="#f44747")
        self.log_box.tag_config("info",  foreground="#dcdcaa")
        self.log_box.tag_config("head",  foreground="#c586c0")

    # ── ヘルパー ─────────────────────────────

    def _browse_dir(self, var: tk.StringVar):
        d = filedialog.askdirectory()
        if d:
            var.set(d)

    def _log(self, msg: str, tag: str = "info"):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", msg + "\n", tag)
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _clear_log(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")
        self._hit_files = []

    def _save_log(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("テキストファイル", "*.txt")],
            initialfile=f"search_log_{datetime.now():%Y%m%d_%H%M%S}.txt")
        if path:
            Path(path).write_text(
                self.log_box.get("1.0", "end"), encoding="utf-8")
            messagebox.showinfo("保存完了", f"ログを保存しました:\n{path}")

    def _get_exts(self) -> set[str]:
        exts = set()
        if self.chk_pdf.get():  exts.add(".pdf")
        if self.chk_xlsx.get(): exts.update({".xlsx", ".xlsm"})
        if self.chk_docx.get(): exts.add(".docx")
        return exts

    # ── 検索実行 ─────────────────────────────

    def _start_search(self):
        raw = self.kw_var.get().strip()
        if not raw:
            messagebox.showwarning("入力なし", "キーワードを入力してください。")
            return
        # カンマ区切りで分割・空白トリム・空文字除去
        keywords = [k.strip() for k in raw.split(",") if k.strip()]
        if not keywords:
            messagebox.showwarning("入力なし", "有効なキーワードを入力してください。")
            return
        exts = self._get_exts()
        if not exts:
            messagebox.showwarning("形式未選択", "ファイル形式を選択してください。")
            return
        self.run_btn.configure(state="disabled")
        threading.Thread(
            target=self._run_search, args=(keywords, exts), daemon=True).start()

    def _run_search(self, keywords: list[str], exts: set[str]):
        root      = Path(self.dir_var.get().strip())
        copy_dir  = Path(self.copy_var.get().strip())
        case      = self.case_var.get()
        do_copy   = self.copy_chk.get()
        workers   = self.workers_var.get()
        and_mode  = self.andor_var.get() == "AND"

        if not root.exists():
            self._log(f"フォルダが見つかりません: {root}", "error")
            self.run_btn.configure(state="normal")
            return

        files = find_files(root, exts, self.sub_var.get())
        if not files:
            self._log("対象ファイルが見つかりませんでした。", "error")
            self.run_btn.configure(state="normal")
            return

        total    = len(files)
        engine   = "PyMuPDF" if PYMUPDF_OK else ("pypdf" if PYPDF_OK else "なし（未導入）")
        mode_str = "AND" if and_mode else "OR"
        kw_disp  = "、".join(f"「{k}」" for k in keywords)

        self._log(f"{'='*55}", "head")
        self._log(f"検索開始: {datetime.now():%Y-%m-%d %H:%M:%S}", "info")
        self._log(f"フォルダ  : {root}", "info")
        self._log(f"キーワード: {kw_disp}  [{mode_str}]", "info")
        self._log(f"対象: {total}件  並列数: {workers}  PDFエンジン: {engine}", "info")
        self._log(f"{'='*55}", "head")

        # 選択した形式に必要なライブラリが無ければ、検索前に明示警告
        if self.chk_pdf.get() and not PDF_OK:
            self._log("⚠ PDF検索にはライブラリが必要です → コマンドプロンプトで: python -m pip install pymupdf pypdf", "error")
        if self.chk_xlsx.get() and not OPENPYXL_OK:
            self._log("⚠ Excel検索には openpyxl が必要です → python -m pip install openpyxl", "error")
        if self.chk_docx.get() and not DOCX_OK:
            self._log("⚠ Word検索には python-docx が必要です → python -m pip install python-docx", "error")

        start_time = datetime.now()
        hit_count = err_count = copy_count = 0
        done_count = 0
        self._hit_files = []
        lock = threading.Lock()

        # ── 並列検索 ──────────────────────────
        with ThreadPoolExecutor(max_workers=workers) as executor:
            future_to_path = {
                executor.submit(search_file, f, keywords, case, and_mode): f
                for f in files
            }
            for future in as_completed(future_to_path):
                fpath = future_to_path[future]
                with lock:
                    done_count += 1
                    current = done_count

                self.status_var.set(
                    f"検索中 {current}/{total}  {fpath.name}")
                self.progress_var.set(current / total * 100)
                self.update_idletasks()

                try:
                    hit_kws, err = future.result()
                except Exception as e:
                    hit_kws, err = [], str(e)

                seiban = ""
                try:
                    parts = fpath.relative_to(root).parts
                    seiban = parts[0] if len(parts) > 1 else "-"
                except Exception:
                    seiban = "-"

                if err:
                    with lock:
                        err_count += 1
                    self._log(
                        f"[{current:>4}/{total}] ⚠ エラー  {seiban}/{fpath.name}  ({err})",
                        "error")
                elif hit_kws:
                    with lock:
                        hit_count += 1
                        self._hit_files.append(fpath)
                    kw_hit_str = " ".join(f"[{k}]" for k in hit_kws)
                    self._log(
                        f"[{current:>4}/{total}] ● HIT    {seiban} / {fpath.name}"
                        f"  {kw_hit_str}", "hit")

                    if do_copy:
                        try:
                            copy_dir.mkdir(parents=True, exist_ok=True)
                            dst = copy_dir / fpath.name
                            if dst.exists():
                                dst = copy_dir / f"{seiban}_{fpath.name}"
                            shutil.copy2(str(fpath), str(dst))
                            with lock:
                                copy_count += 1
                            self._log(f"           → コピー: {dst.name}", "copy")
                        except Exception as ce:
                            self._log(f"           → コピー失敗: {ce}", "error")
                else:
                    self._log(
                        f"[{current:>4}/{total}]   miss    {seiban} / {fpath.name}", "miss")

        elapsed = (datetime.now() - start_time).total_seconds()
        self._log(f"{'='*55}", "head")
        self._log(
            f"完了: {total}件検索  ヒット {hit_count}件  "
            f"コピー {copy_count}件  エラー {err_count}件  "
            f"処理時間 {elapsed:.1f}秒", "info")
        if do_copy and hit_count:
            self._log(f"コピー先: {copy_dir}", "copy")
        self._log(f"{'='*55}", "head")

        self.status_var.set(
            f"完了 — {total}件検索  ヒット:{hit_count}件  "
            f"コピー:{copy_count}件  {elapsed:.1f}秒")
        self.run_btn.configure(state="normal")


if __name__ == "__main__":
    app = App()
    app.mainloop()
