#!/usr/bin/env python3
"""图片合成 PDF 小软件：可通过 GUI 或命令行完成批量转换。

特性：
    * 选择单个或多个图片目录，并按自然顺序自动排序
    * 可配置统一输出目录，PDF 名称默认与各图片目录一致
    * 不额外压缩图片数据，保持原图像素尺寸
    * 支持 GUI 交互，也兼容命令行批处理
"""

from __future__ import annotations

import argparse
import fnmatch
import gc
import os
import re
import sys
import threading
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, List, Sequence

from PIL import Image

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except Exception:  # pragma: no cover - GUI 初始化异常时降级
    tk = None  # type: ignore
    filedialog = messagebox = ttk = None  # type: ignore

IS_WINDOWS = sys.platform.startswith('win')
if IS_WINDOWS:
    import ctypes
    from ctypes import wintypes

    class GUID(ctypes.Structure):
        _fields_ = [
            ('Data1', wintypes.DWORD),
            ('Data2', wintypes.WORD),
            ('Data3', wintypes.WORD),
            ('Data4', ctypes.c_ubyte * 8),
        ]

    _ole32 = ctypes.OleDLL('ole32')
    _ole32.CoInitializeEx.argtypes = [ctypes.c_void_p, wintypes.DWORD]
    _ole32.CoInitializeEx.restype = ctypes.HRESULT
    _ole32.CoUninitialize.argtypes = []
    _ole32.CoUninitialize.restype = None
    _ole32.CoCreateInstance.argtypes = [
        ctypes.POINTER(GUID),
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(GUID),
        ctypes.POINTER(ctypes.c_void_p),
    ]
    _ole32.CoCreateInstance.restype = ctypes.HRESULT
    _ole32.IIDFromString.argtypes = [wintypes.LPCWSTR, ctypes.POINTER(GUID)]
    _ole32.IIDFromString.restype = ctypes.HRESULT
    _ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]
    _ole32.CoTaskMemFree.restype = None

    CLSCTX_INPROC_SERVER = 1
    COINIT_APARTMENTTHREADED = 0x2
    RPC_E_CHANGED_MODE = 0x80010106
    FOS_PICKFOLDERS = 0x00000020
    FOS_ALLOWMULTISELECT = 0x00000200
    FOS_PATHMUSTEXIST = 0x00000800
    FOS_FORCEFILESYSTEM = 0x00000040
    SIGDN_FILESYSPATH = 0x80058000
    HRESULT_CANCELLED = 0x800704C7

    IFILEDIALOG_SHOW = 3
    IFILEDIALOG_SET_OPTIONS = 9
    IFILEDIALOG_GET_OPTIONS = 10
    IFILEDIALOG_SET_TITLE = 17
    IFILEOPENDIALOG_GET_RESULTS = 27
    ISHELLITEMARRAY_GETCOUNT = 7
    ISHELLITEMARRAY_GETITEMAT = 8
    ISHELLITEM_GETDISPLAYNAME = 5

    def _guid_from_string(value: str) -> GUID:
        guid = GUID()
        hr = _ole32.IIDFromString(ctypes.c_wchar_p(value), ctypes.byref(guid))
        if hr != 0:
            raise OSError(f"Invalid GUID: {value}")
        return guid

    CLSID_FILE_OPEN_DIALOG = _guid_from_string('{DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7}')
    IID_IFILEOPENDIALOG = _guid_from_string('{D57C7288-D4AD-4768-BE02-9D969532D960}')
    IID_ISHELLITEMARRAY = _guid_from_string('{B63EA76D-1F85-456F-A19C-48159EFA858B}')
    IID_ISHELLITEM = _guid_from_string('{43826D1E-E718-42EE-BC55-A1E261C37BFE}')

    def _com_call(ptr: ctypes.c_void_p, index: int, restype, argtypes: tuple, *args):
        if not ptr:
            raise ValueError('COM pointer is NULL')
        vtbl = ctypes.cast(ptr, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
        func_type = ctypes.WINFUNCTYPE(restype, ctypes.c_void_p, *argtypes)
        method = func_type(vtbl[index])
        return method(ptr, *args)

    def _release_com_ptr(ptr: ctypes.c_void_p) -> None:
        if ptr and ptr.value:
            _com_call(ptr, 2, wintypes.ULONG, ())

    def _win32_pick_directories(owner_hwnd: int | None, title: str) -> List[Path] | None:
        init_hr = _ole32.CoInitializeEx(None, COINIT_APARTMENTTHREADED)
        if init_hr == RPC_E_CHANGED_MODE or init_hr < 0:
            return None
        need_uninit = init_hr in (0, 1)

        dialog = ctypes.c_void_p()
        try:
            hr = _ole32.CoCreateInstance(
                ctypes.byref(CLSID_FILE_OPEN_DIALOG),
                None,
                CLSCTX_INPROC_SERVER,
                ctypes.byref(IID_IFILEOPENDIALOG),
                ctypes.byref(dialog),
            )
            if hr != 0 or not dialog.value:
                return None

            options = wintypes.DWORD()
            if _com_call(dialog, IFILEDIALOG_GET_OPTIONS, ctypes.HRESULT, (ctypes.POINTER(wintypes.DWORD),), ctypes.byref(options)) != 0:
                options = wintypes.DWORD()
            new_options = options.value | FOS_FORCEFILESYSTEM | FOS_PICKFOLDERS | FOS_ALLOWMULTISELECT | FOS_PATHMUSTEXIST
            if _com_call(dialog, IFILEDIALOG_SET_OPTIONS, ctypes.HRESULT, (wintypes.DWORD,), wintypes.DWORD(new_options)) != 0:
                return None
            if title:
                _com_call(dialog, IFILEDIALOG_SET_TITLE, ctypes.HRESULT, (wintypes.LPCWSTR,), ctypes.c_wchar_p(title))

            hwnd = wintypes.HWND(owner_hwnd or 0)
            hr = _com_call(dialog, IFILEDIALOG_SHOW, ctypes.HRESULT, (wintypes.HWND,), hwnd)
            if hr == HRESULT_CANCELLED:
                return []
            if hr != 0:
                return None

            results = ctypes.c_void_p()
            hr = _com_call(dialog, IFILEOPENDIALOG_GET_RESULTS, ctypes.HRESULT, (ctypes.POINTER(ctypes.c_void_p),), ctypes.byref(results))
            if hr != 0 or not results.value:
                return []

            try:
                count = wintypes.DWORD()
                if _com_call(results, ISHELLITEMARRAY_GETCOUNT, ctypes.HRESULT, (ctypes.POINTER(wintypes.DWORD),), ctypes.byref(count)) != 0:
                    return None

                picked: List[Path] = []
                for index in range(count.value):
                    item = ctypes.c_void_p()
                    hr = _com_call(
                        results,
                        ISHELLITEMARRAY_GETITEMAT,
                        ctypes.HRESULT,
                        (wintypes.DWORD, ctypes.POINTER(ctypes.c_void_p)),
                        wintypes.DWORD(index),
                        ctypes.byref(item),
                    )
                    if hr != 0 or not item.value:
                        continue
                    try:
                        name_ptr = ctypes.c_void_p()
                        hr = _com_call(
                            item,
                            ISHELLITEM_GETDISPLAYNAME,
                            ctypes.HRESULT,
                            (ctypes.c_int, ctypes.POINTER(ctypes.c_void_p)),
                            ctypes.c_int(SIGDN_FILESYSPATH),
                            ctypes.byref(name_ptr),
                        )
                        if hr == 0 and name_ptr.value:
                            try:
                                picked.append(Path(ctypes.wstring_at(name_ptr.value)))
                            finally:
                                _ole32.CoTaskMemFree(name_ptr.value)
                    finally:
                        _release_com_ptr(item)

                return picked
            finally:
                _release_com_ptr(results)
        finally:
            if dialog and dialog.value:
                _release_com_ptr(dialog)
            if need_uninit:
                _ole32.CoUninitialize()
else:
    def _win32_pick_directories(owner_hwnd: int | None, title: str) -> List[Path] | None:
        return None

SUPPORTED_SUFFIXES = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}
DEFAULT_PATTERNS = ("*.jpg", "*.jpeg", "*.png", "*.bmp", "*.tif", "*.tiff", "*.webp")

FILENAME_TOKEN_PATTERN = re.compile(
    r"(\d+|[mdclxvi]+|[零〇一二三四五六七八九十百千万亿兩两壹贰叁肆伍陆柒捌玖拾佰仟萬亿]+)",
    re.IGNORECASE,
)
ROMAN_NUMERAL_PATTERN = re.compile(
    r"^M{0,4}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})$",
    re.IGNORECASE,
)
ROMAN_VALUES = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
CHINESE_DIGITS = {
    "零": 0,
    "〇": 0,
    "一": 1,
    "壹": 1,
    "幺": 1,
    "二": 2,
    "贰": 2,
    "貳": 2,
    "两": 2,
    "兩": 2,
    "三": 3,
    "叁": 3,
    "參": 3,
    "四": 4,
    "肆": 4,
    "五": 5,
    "伍": 5,
    "六": 6,
    "陆": 6,
    "陸": 6,
    "七": 7,
    "柒": 7,
    "八": 8,
    "捌": 8,
    "九": 9,
    "玖": 9,
}
CHINESE_UNITS = {
    "十": 10,
    "拾": 10,
    "百": 100,
    "佰": 100,
    "千": 1000,
    "仟": 1000,
    "万": 10_000,
    "萬": 10_000,
    "亿": 100_000_000,
    "億": 100_000_000,
}
CHINESE_ALLOWED = set(CHINESE_DIGITS) | set(CHINESE_UNITS)
SCAN_EXCLUDE_DIRS = {".git", ".hg", ".svn", "__pycache__", "node_modules"}


def _roman_to_int(value: str) -> int:
    total = 0
    previous = 0
    for char in reversed(value.upper()):
        digit = ROMAN_VALUES[char]
        if digit < previous:
            total -= digit
        else:
            total += digit
            previous = digit
    return total


def _normalize_chinese_token(value: str) -> str:
    return "".join(ch for ch in value if ch in CHINESE_ALLOWED)


def _chinese_to_int(value: str) -> int:
    if not value:
        return 0
    total = 0
    section = 0
    number = 0
    for char in value:
        if char in CHINESE_DIGITS:
            number = CHINESE_DIGITS[char]
        elif char in CHINESE_UNITS:
            unit = CHINESE_UNITS[char]
            if unit == 10 and number == 0:
                number = 1
            if unit >= 10_000:
                section = (section + number) * unit
                total += section
                section = 0
            else:
                section += number * unit
            number = 0
        else:
            number = 0
    return total + section + number


def _parse_numeric_token(token: str) -> int | None:
    if token.isdigit():
        return int(token)
    upper = token.upper()
    if ROMAN_NUMERAL_PATTERN.fullmatch(upper):
        return _roman_to_int(upper)
    normalized = _normalize_chinese_token(token)
    if normalized:
        return _chinese_to_int(normalized)
    return None


def natural_key(text: str) -> List[object]:
    """更智能的自然排序，支持英文/中文编号"""

    result: List[object] = []
    last_index = 0
    for match in FILENAME_TOKEN_PATTERN.finditer(text):
        start_pos, end_pos = match.span()
        if start_pos > last_index:
            prefix = text[last_index:start_pos]
            if prefix:
                result.append(prefix.lower())
        token = match.group(0)
        numeric = _parse_numeric_token(token)
        if numeric is None:
            result.append(token.lower())
        else:
            result.append(numeric)
        last_index = end_pos
    if last_index < len(text):
        suffix = text[last_index:]
        if suffix:
            result.append(suffix.lower())
    return result


def gather_images(root: Path, patterns: Iterable[str]) -> List[Path]:
    """按指定通配符收集图片，并保证顺序稳定。"""

    seen = set()
    collected: List[Path] = []
    for pattern in patterns:
        for path in root.glob(pattern):
            if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES and path not in seen:
                collected.append(path)
                seen.add(path)
    return sorted(collected, key=lambda p: natural_key(p.name))



def detect_image_directories(base_path: Path, patterns: Sequence[str], min_images: int = 1) -> List[tuple[Path, List[Path]]]:
    """自动扫描 base_path 下的图片目录并返回排序后的图片列表"""

    if min_images < 1:
        raise ValueError('min_images 必须大于等于 1')
    base = base_path.expanduser().resolve()
    if not base.exists() or not base.is_dir():
        raise FileNotFoundError(f'扫描路径无效：{base_path}')

    normalized_patterns = tuple(pattern.lower() for pattern in patterns)
    detected: List[tuple[Path, List[Path]]] = []
    for current_root, dirnames, filenames in os.walk(base):
        dirnames[:] = [d for d in dirnames if d not in SCAN_EXCLUDE_DIRS]
        current_path = Path(current_root)
        image_files = []
        for filename in filenames:
            suffix = Path(filename).suffix.lower()
            lower_name = filename.lower()
            if suffix in SUPPORTED_SUFFIXES or any(fnmatch.fnmatch(lower_name, pattern) for pattern in normalized_patterns):
                image_files.append(current_path / filename)
        if len(image_files) >= min_images:
            image_files.sort(key=lambda p: natural_key(p.name))
            detected.append((current_path, image_files))

    def _sort_key(entry: tuple[Path, List[Path]]) -> List[object]:
        directory = entry[0]
        try:
            rel = directory.relative_to(base)
        except ValueError:
            rel = directory
        return natural_key(str(rel))

    detected.sort(key=_sort_key)
    return detected


def images_to_pdf(image_paths: Sequence[Path], output: Path) -> None:
    """将图片写入 PDF，保持原始尺寸，避免重复压缩。"""

    if not image_paths:
        raise ValueError("没有可转换的图片。")

    pages: List[Image.Image] = []
    try:
        for path in image_paths:
            with Image.open(path) as img:
                if img.mode not in ("RGB", "L"):
                    img = img.convert("RGB")
                pages.append(img.copy())  # copy 确保源文件及时关闭

        first, *rest = pages
        output.parent.mkdir(parents=True, exist_ok=True)
        first.save(output, format="PDF", save_all=True, append_images=rest)
    finally:
        for page in pages:
            try:
                page.close()
            except Exception:
                pass
        pages.clear()


def convert_directory_to_pdf(
    image_dir: Path,
    output_dir: Path,
    patterns: Iterable[str],
    pre_collected: Sequence[Path] | None = None,
) -> Path:
    """��Ŀ¼�е�ͼƬͳһд��һ�� PDF���������·����"""

    if not image_dir.exists() or not image_dir.is_dir():
        raise FileNotFoundError(f"ͼƬĿ¼�����ڣ�{image_dir}")

    images = list(pre_collected) if pre_collected is not None else gather_images(image_dir, patterns)
    if not images:
        raise FileNotFoundError("��ѡĿ¼��û��֧�ֵ�ͼƬ�ļ���")

    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{image_dir.name}.pdf"
    images_to_pdf(images, output_path)
    gc.collect()
    return output_path


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="��һ������Ŀ¼�µ�ͼƬ�����ϳ�Ϊ PDF��")
    parser.add_argument("directories", nargs="*", help="Ҫ������ͼƬĿ¼�������������� GUI��")
    parser.add_argument(
        "-o",
        "--output-dir",
        help="��� PDF ��Ŀ¼��Ĭ�ϣ���ͼƬĿ¼��ͬ����",
    )
    parser.add_argument(
        "--patterns",
        nargs="+",
        default=list(DEFAULT_PATTERNS),
        help="ͼƬƥ��ģʽ�����磺*.jpg *.png��",
    )
    parser.add_argument(
        "--scan",
        action="store_true",
        help="�Զ�ɨ��ָ����Ŀ¼�������ռ����а���ͼƬ����Ŀ¼",
    )
    parser.add_argument(
        "--scan-root",
        help="���� --scan ʹ�ã�����Ĭ�ϵ�ɨ���Ŀ¼��Ĭ�ϵ�ǰ����Ŀ¼��",
    )
    parser.add_argument(
        "--min-images",
        type=int,
        default=1,
        help="ɨ��ģʽ��Ŀ¼���ٰ���������ͼƬ�Żᱻʶ��Ĭ�� 1",
    )
    parser.add_argument("--gui", action="store_true", help="ǿ������ GUI��")
    return parser


@dataclass
class ConversionJob:
    image_dirs: Sequence[Path]
    output_dir: Path
    patterns: Sequence[str]



class ImageToPDFApp:
    """Tkinter 图形界面封装。"""

    def __init__(
        self,
        patterns: Sequence[str],
        default_dir: str | None = None,
        default_output: str | None = None,
        initial_dirs: Sequence[str] | None = None,
    ) -> None:
        if tk is None:
            raise RuntimeError("当前环境无法使用 GUI，请安装 Tkinter 或通过命令行模式运行。")

        self.patterns = patterns
        self.root = tk.Tk()
        self.root.title("图片转 PDF")
        self.root.resizable(False, False)

        self.dir_listbox: tk.Listbox
        self._output_dir_locked = bool(default_output)
        self._suppress_output_trace = False
        self.output_dir_var = tk.StringVar(value=default_output or "")
        self.output_dir_var.trace_add("write", self._handle_output_dir_var_change)
        self.status_var = tk.StringVar(value="请先添加一个或多个图片目录，并指定输出目录。")

        self._build_layout()
        seeds: List[str] = []
        if default_dir:
            seeds.append(default_dir)
        if initial_dirs:
            seeds.extend(initial_dirs)
        self._populate_initial_dirs(seeds)

    def _build_layout(self) -> None:
        frame = ttk.Frame(self.root, padding=16)
        frame.grid(row=0, column=0, sticky="nsew")

        ttk.Label(frame, text="图片目录列表：").grid(row=0, column=0, sticky="w")
        self.dir_listbox = tk.Listbox(frame, height=6, width=46, selectmode=tk.EXTENDED, exportselection=False)
        self.dir_listbox.grid(row=1, column=0, columnspan=2, sticky="we")
        btn_group = ttk.Frame(frame)
        btn_group.grid(row=1, column=2, padx=(8, 0), sticky="ns")
        ttk.Button(btn_group, text="添加…", command=self._add_image_dir).grid(row=0, column=0, pady=(0, 6))
        ttk.Button(btn_group, text="批量添加…", command=self._batch_add_dirs).grid(row=1, column=0, pady=(0, 6))
        ttk.Button(btn_group, text="移除选中", command=self._remove_selected_dir).grid(row=2, column=0)

        ttk.Label(frame, text="输出目录：").grid(row=2, column=0, sticky="w", pady=(12, 0))
        ttk.Entry(frame, textvariable=self.output_dir_var, width=48).grid(row=2, column=1, sticky="we", pady=(12, 0))
        ttk.Button(frame, text="浏览…", command=self._choose_output_dir).grid(row=2, column=2, padx=(8, 0), pady=(12, 0))

        self.convert_btn = ttk.Button(frame, text="开始合成", command=self._start_conversion)
        self.convert_btn.grid(row=3, column=0, columnspan=3, sticky="we", pady=(14, 6))

        ttk.Label(frame, textvariable=self.status_var, foreground="#444").grid(row=4, column=0, columnspan=3, sticky="w")

    def _populate_initial_dirs(self, seeds: Sequence[str]) -> None:
        if not seeds:
            return
        existing = set(self.dir_listbox.get(0, tk.END))
        inserted: List[Path] = []
        for entry in seeds:
            if not entry:
                continue
            path = Path(entry).expanduser()
            if not path.exists() or not path.is_dir():
                continue
            path_str = str(path)
            if path_str in existing:
                continue
            self.dir_listbox.insert(tk.END, path_str)
            existing.add(path_str)
            inserted.append(path)
        if inserted:
            self._maybe_set_output_dir(self._infer_selection_parent(inserted))


    def _handle_output_dir_var_change(self, *_: object) -> None:
        if self._suppress_output_trace:
            return
        value = self.output_dir_var.get().strip()
        self._output_dir_locked = bool(value)

    def _set_output_dir(self, target: Path | str, *, lock: bool = False) -> None:
        target_str = str(target).strip()
        if not target_str:
            return
        self._suppress_output_trace = True
        self.output_dir_var.set(target_str)
        self._suppress_output_trace = False
        if lock:
            self._output_dir_locked = True

    def _maybe_set_output_dir(self, candidate: Path | None) -> None:
        if candidate is None or self._output_dir_locked:
            return
        self._set_output_dir(candidate)

    def _infer_selection_parent(self, paths: Sequence[Path]) -> Path | None:
        if not paths:
            return None
        parents = [p.parent for p in paths]
        first_parent = parents[0]
        if all(parent == first_parent for parent in parents[1:]):
            return first_parent
        try:
            common_parent = Path(os.path.commonpath([str(parent) for parent in parents]))
        except ValueError:
            return first_parent
        return common_parent


    def _add_image_dir(self) -> None:
        directory = filedialog.askdirectory(title="选择图片所在目录")
        if directory:
            existing = set(self.dir_listbox.get(0, tk.END))
            if directory not in existing:
                self.dir_listbox.insert(tk.END, directory)
            self._maybe_set_output_dir(Path(directory).parent)

    def _remove_selected_dir(self) -> None:
        selection = list(self.dir_listbox.curselection())
        if not selection:
            return
        for index in reversed(selection):
            self.dir_listbox.delete(index)

    def _batch_add_dirs(self) -> None:
        selected = self._choose_directories_multi()
        if not selected:
            return
        existing = set(self.dir_listbox.get(0, tk.END))
        for path in selected:
            path_str = str(path)
            if path_str not in existing:
                self.dir_listbox.insert(tk.END, path_str)
                existing.add(path_str)
        self._maybe_set_output_dir(self._infer_selection_parent(selected))

    def _choose_directories_multi(self) -> List[Path]:
        if tk is None:
            return []
        win_selection = self._choose_directories_win32()
        if win_selection is not None:
            return win_selection
        if not self._native_multi_dialog_available():
            return self._choose_dirs_from_parent()
        try:
            raw = self.root.tk.call(
                "tk_chooseDirectory",
                "-title",
                "ѡ��ͼƬĿ¼���ɶ�ѡ��",
                "-mustexist",
                True,
                "-parent",
                self.root,
                "-multiple",
                True,
            )
        except tk.TclError:
            return self._choose_dirs_from_parent()

        paths = [Path(p) for p in self.root.tk.splitlist(raw) if p]
        if paths:
            return paths
        return self._choose_dirs_from_parent()

    def _choose_directories_win32(self) -> List[Path] | None:
        if not IS_WINDOWS:
            return None
        owner_hwnd: int | None = None
        try:
            self.root.update_idletasks()
        except tk.TclError:
            pass
        else:
            if self.root.winfo_viewable():
                raw_id = self.root.winfo_id()
                try:
                    if isinstance(raw_id, str):
                        owner_hwnd = int(raw_id, 0)
                    else:
                        owner_hwnd = int(raw_id)
                except (TypeError, ValueError):
                    owner_hwnd = None
        selection = _win32_pick_directories(owner_hwnd, "ѡ��ͼƬĿ¼���ɶ�ѡ��")
        return selection

    def _native_multi_dialog_available(self) -> bool:
        """�жϵ�ǰ Tk ƽ̨�Ƿ�߱�֧�ֶ�ѡĿ¼��ԭ���Ի���"""

        try:
            window_system = self.root.tk.call("tk", "windowingsystem")
        except tk.TclError:
            return False
        # Ŀǰֻ�� macOS (Aqua) �� tk_chooseDirectory ֧�� -multiple������ƽ̨һ���˻��Զ��嵯��
        return window_system == "aqua"


    def _choose_dirs_from_parent(self) -> List[Path]:
        base = filedialog.askdirectory(title="选择包含多个子目录的父目录")
        if not base:
            return []
        base_path = Path(base)
        subdirs = sorted([p for p in base_path.iterdir() if p.is_dir()], key=lambda p: natural_key(p.name))
        if not subdirs:
            messagebox.showinfo("提示", "所选目录下没有任何子目录。")
            return []
        return self._show_batch_select_dialog(base_path, subdirs)

    def _show_batch_select_dialog(self, base_path: Path, subdirs: Sequence[Path]) -> List[Path]:
        dialog = tk.Toplevel(self.root)
        dialog.title(f"选择子目录 - {base_path}")
        dialog.grab_set()

        ttk.Label(dialog, text="按住鼠标拖动可一次选中多个目录，或使用 Shift / Ctrl 多选。").grid(row=0, column=0, columnspan=2, padx=12, pady=(12, 6), sticky="w")

        listbox = tk.Listbox(dialog, height=12, width=60, selectmode=tk.EXTENDED, exportselection=False)
        listbox.grid(row=1, column=0, columnspan=2, padx=12, sticky="nsew")
        dialog.grid_rowconfigure(1, weight=1)
        dialog.grid_columnconfigure(0, weight=1)

        for subdir in subdirs:
            listbox.insert(tk.END, str(subdir))

        selected_paths: List[Path] = []

        def on_confirm() -> None:
            indices = listbox.curselection()
            selected = [Path(listbox.get(i)) for i in indices]
            selected_paths.extend(selected)
            dialog.destroy()

        def on_cancel() -> None:
            dialog.destroy()

        button_frame = ttk.Frame(dialog)
        button_frame.grid(row=2, column=0, columnspan=2, pady=12)
        ttk.Button(button_frame, text="全选", command=lambda: listbox.select_set(0, tk.END)).grid(row=0, column=0, padx=6)
        ttk.Button(button_frame, text="确定添加", command=on_confirm).grid(row=0, column=1, padx=6)
        ttk.Button(button_frame, text="取消", command=on_cancel).grid(row=0, column=2, padx=6)

        dialog.bind("<Return>", lambda _: on_confirm())
        dialog.bind("<Escape>", lambda _: on_cancel())

        self.root.wait_window(dialog)
        return selected_paths

    def _choose_output_dir(self) -> None:
        directory = filedialog.askdirectory(title="选择输出目录")
        if directory:
            self._set_output_dir(directory, lock=True)

    def _start_conversion(self) -> None:
        directories = [Path(item.strip()) for item in self.dir_listbox.get(0, tk.END) if item.strip()]
        if not directories:
            messagebox.showerror("提示", "请至少添加一个图片目录。")
            return

        for directory in directories:
            if not directory.exists() or not directory.is_dir():
                messagebox.showerror("提示", f"目录无效：{directory}")
                return

        output_dir_value = self.output_dir_var.get().strip()
        output_dir = Path(output_dir_value) if output_dir_value else directories[0].parent

        self.status_var.set("正在转换，请稍候…")
        self.convert_btn.state(["disabled"])

        job = ConversionJob(image_dirs=directories, output_dir=output_dir, patterns=self.patterns)
        threading.Thread(target=self._run_job, args=(job,), daemon=True).start()

    def _run_job(self, job: ConversionJob) -> None:
        generated: list[Path] = []
        try:
            for image_dir in job.image_dirs:
                pdf_path = convert_directory_to_pdf(image_dir, job.output_dir, job.patterns)
                generated.append(pdf_path)
        except Exception as exc:  # pragma: no cover - GUI 异常仅提示
            self.root.after(0, lambda: self._on_failure(exc))
        else:
            self.root.after(0, lambda: self._on_success(generated))

    def _on_success(self, pdf_paths: Sequence[Path]) -> None:
        self.convert_btn.state(["!disabled"])
        self.status_var.set(f"转换完成，共生成 {len(pdf_paths)} 个 PDF。")
        messagebox.showinfo("成功", "PDF 已全部生成：\n" + "\n".join(str(p) for p in pdf_paths[-5:]) + ("\n..." if len(pdf_paths) > 5 else ""))

    def _on_failure(self, exc: Exception) -> None:
        self.convert_btn.state(["!disabled"])
        self.status_var.set("转换失败，请查看提示。")
        messagebox.showerror("失败", str(exc))

    def run(self) -> None:
        self.root.mainloop()


def run_cli(
    directories: Sequence[str],
    output_dir: str | None,
    patterns: Sequence[str],
    pre_collected: dict[Path, Sequence[Path]] | None = None,
) -> None:
    if not directories:
        raise SystemExit("������ָ��һ��Ŀ¼�������� --gui ʹ��ͼ�ν��档")

    image_dirs = [Path(d).expanduser().resolve() for d in directories]
    target_dir = Path(output_dir).expanduser().resolve() if output_dir else image_dirs[0].parent
    target_dir.mkdir(parents=True, exist_ok=True)

    generated = []
    for image_dir in image_dirs:
        cached = pre_collected.get(image_dir) if pre_collected else None
        pdf_path = convert_directory_to_pdf(image_dir, target_dir, patterns, cached)
        generated.append(pdf_path)
        print(f"[OK] {pdf_path}")

    print(f"������ {len(generated)} �� PDF��ȫ������ڣ�{target_dir}")


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    detected_map: dict[Path, Sequence[Path]] = {}
    directories: List[Path] = []
    seen: set[Path] = set()

    def add_directory(target: str | Path) -> None:
        path = Path(target).expanduser().resolve()
        if path not in seen:
            seen.add(path)
            directories.append(path)

    for raw in args.directories:
        add_directory(raw)

    if args.scan:
        scan_root_input = Path(args.scan_root or os.getcwd())
        min_images = max(1, args.min_images)
        try:
            detections = detect_image_directories(scan_root_input, args.patterns, min_images)
        except FileNotFoundError as exc:
            raise SystemExit(str(exc)) from exc
        if not detections:
            raise SystemExit(f"�� {scan_root_input} �����ҵ������ͼƬĿ¼��")
        for directory, images in detections:
            normalized = directory.expanduser().resolve()
            detected_map[normalized] = images
            add_directory(normalized)

    dir_strings = [str(p) for p in directories]

    if args.gui or not dir_strings:
        default_dir = dir_strings[0] if dir_strings else None
        initial_dirs = dir_strings if dir_strings else None
        app = ImageToPDFApp(
            patterns=args.patterns,
            default_dir=default_dir,
            default_output=args.output_dir,
            initial_dirs=initial_dirs,
        )
        app.run()
        return

    run_cli(dir_strings, args.output_dir, args.patterns, detected_map or None)


if __name__ == "__main__":
    main()
