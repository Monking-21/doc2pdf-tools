import os
import sys
import argparse
import subprocess
import shutil
import re
import hashlib
import time
from typing import List, Tuple
try:  # Optional import, used to catch com_error
    import pywintypes  # type: ignore
except (ImportError, OSError):
    pywintypes = None  # type: ignore


# Prefer win32com (more flexible, fine-grained control)
# If it fails, try docx2pdf (if installed)

def try_import_win32():
    try:
        import win32com.client  # type: ignore
        return win32com.client
    except (ImportError, OSError):
        return None

def try_import_docx2pdf():
    try:
        from docx2pdf import convert  # type: ignore
        return convert
    except (ImportError, OSError):
        return None


def find_soffice(explicit: str | None = None) -> str | None:
    """Find the LibreOffice soffice executable path.
    Priority: explicit argument -> SOFFICE_PATH env var -> PATH -> common install dirs.
    """
    candidates: List[str] = []
    if explicit:
        candidates.append(explicit)
    env_path = os.environ.get('SOFFICE_PATH')
    if env_path:
        candidates.append(env_path)
    # PATH
    found_in_path = shutil.which('soffice') or shutil.which('soffice.exe')
    if found_in_path:
        candidates.append(found_in_path)
    # 常见默认安装目录 (Windows)
    common_dirs = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    candidates.extend(common_dirs)
    for c in candidates:
        if c and os.path.isfile(c):
            return c
    return None


def collect_word_files(root: str, recursive: bool) -> List[str]:
    exts = {".doc", ".docx"}
    files: List[str] = []
    if recursive:
        for base, _, fns in os.walk(root):
            for f in fns:
                ext = os.path.splitext(f)[1].lower()
                if ext in exts:
                    files.append(os.path.join(base, f))
    else:
        for f in os.listdir(root):
            p = os.path.join(root, f)
            if os.path.isfile(p) and os.path.splitext(f)[1].lower() in exts:
                files.append(p)
    return files


def ensure_dir(path: str):
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)


def sanitize_filename(name: str, max_base_len: int = 120) -> str:
    # Replace full-width colon and other common symbols
    name = name.replace('：', ':')
    # Remove illegal characters
    name = re.sub(r'[\\/:*?"<>|]', '_', name)
    name = name.strip().rstrip('.')
    if len(name) > max_base_len:
        head = name[:80]
        tail_hash = hashlib.md5(name.encode('utf-8')).hexdigest()[:8]
        name = f"{head}_{tail_hash}"
    return name or 'document'


def convert_with_win32(word_paths: List[str], output_dir: str, overwrite: bool, force_visible: bool = False,
                       fallback_docx2pdf: bool = True, method: str = 'auto') -> Tuple[int, int, List[str]]:
    """Use win32com to invoke locally installed Microsoft Word for conversion.

    Common causes of AttributeError("<unknown>.Open"):
    1. Word is starting for the first time or license agreement not accepted, blocked in GUI (cannot interact in hidden mode).
    2. Office COM not registered correctly (may need repair/reinstall, or 32/64 bit/permission issues).
    3. Temporary process from DispatchEx fails during initialization.
    4. Path contains special characters and not using absolute path (rare).
    Enhancements here:
    - Use EnsureDispatch for strong-typed wrapper (preferred).
    - Fallback to DispatchEx on failure.
    - Force absolute path.
    - Catch AttributeError/pywintypes.com_error, provide clear hints.
    - Optionally fallback to docx2pdf single file conversion.
    """
    win32 = try_import_win32()
    if not win32:
        return (0, 0, ["未安装 pywin32，无法使用 win32com 模式"])

    messages: List[str] = []
    success = 0
    failed = 0
    app = None
    # Failing to get constants is not fatal
    # constants placeholder: can be used for enums if needed, not required here
    try:
        try:
            app = win32.gencache.EnsureDispatch("Word.Application")  # type: ignore[attr-defined]
        except (AttributeError, OSError):
            app = win32.DispatchEx("Word.Application")
        if force_visible:
            app.Visible = True
        else:
            app.Visible = False
        try:
            app.DisplayAlerts = 0  # 0 = wdAlertsNone
        except (AttributeError, OSError):
            pass
        try:
            _ = win32.constants  # noqa: F841
        except (AttributeError, OSError):
            pass

        for idx, in_file in enumerate(word_paths, 1):
            abs_path = os.path.abspath(in_file)
            try:
                base_raw = os.path.splitext(os.path.basename(abs_path))[0]
                base = sanitize_filename(base_raw)
                pdf_path = os.path.join(output_dir, base + ".pdf")
                # Try to shorten path if too long (< 240 to avoid old API 260 limit, do not use \\?\ prefix for Word compatibility)
                if len(pdf_path) >= 240:
                    short_dir = output_dir
                    if len(short_dir) > 50:
                        short_dir = os.path.dirname(output_dir) or output_dir
                    short_base = sanitize_filename(base[:60])
                    pdf_path = os.path.join(short_dir, short_base + '.pdf')
                if (not overwrite) and os.path.exists(pdf_path):
                    messages.append(f"Skipped (already exists): {pdf_path}")
                    continue
                # Some environments need to wait briefly for Word to initialize the first time
                for _retry in range(2):
                    try:
                        doc = app.Documents.Open(FileName=abs_path, ReadOnly=True)
                        break
                    except AttributeError as e:  # 未初始化完全
                        if _retry == 0:
                            time.sleep(0.8)
                            continue
                        raise e
                save_ok = False
                last_err: str | None = None
                # method: saveas / export / auto
                methods_try: List[str] = []
                if method == 'auto':
                    methods_try = ['saveas', 'export']
                elif method in ('saveas', 'export'):
                    methods_try = [method]
                else:
                    methods_try = ['saveas']
                for mtd in methods_try:
                    try:
                        if mtd == 'saveas':
                            # 17 = wdFormatPDF
                            doc.SaveAs(FileName=pdf_path, FileFormat=17)
                        else:  # export
                            # ExportAsFixedFormat params: OutputFileName, ExportFormat(17=PDF)
                            doc.ExportAsFixedFormat(OutputFileName=pdf_path, ExportFormat=17)
                        save_ok = True
                        break
                    except (OSError, RuntimeError) as e_save:  # noqa: PERF203
                        last_err = str(e_save)
                        continue
                if not save_ok:
                    raise RuntimeError(f"Save failed (tried {methods_try}) -> {last_err}")
                doc.Close(False)
                success += 1
                messages.append(f"Converted successfully [{idx}/{len(word_paths)}]: {pdf_path}")
            except AttributeError as e:
                failed += 1
                msg = (
                    "Word COM object missing Open/Quit methods. Possible reasons: not finished first launch/license agreement, "
                    "Office installation corrupted, or 32/64 bit + permission issues. Try: 1) Manually open Word and accept agreement; "
                    "2) Run as administrator; 3) Repair Office installation."
                )
                messages.append(f"Conversion failed (attribute error): {abs_path} -> {e}\n{msg}")
                if fallback_docx2pdf and try_import_docx2pdf():
                    try:
                        convert = try_import_docx2pdf()
                        out_pdf = os.path.join(output_dir, os.path.splitext(os.path.basename(abs_path))[0] + ".pdf")
                        convert(abs_path, out_pdf)  # type: ignore[misc]
                        success += 1
                        failed -= 1  # Fallback succeeded, offset failure
                        messages.append(f"(Fallback docx2pdf succeeded): {out_pdf}")
                    except (OSError, RuntimeError) as e2:  # Fallback failed, just log
                        messages.append(f"(Fallback docx2pdf failed): {abs_path} -> {e2}")
            except OSError as e:
                failed += 1
                messages.append(f"Conversion failed: {abs_path} -> {e}")
            except RuntimeError as e:
                failed += 1
                messages.append(f"Conversion failed (save stage): {abs_path} -> {e}")
            except TypeError as e:  # noqa: BLE001
                # May include pywintypes.com_error
                if pywintypes and isinstance(e, getattr(pywintypes, 'com_error', ())):  # type: ignore[arg-type]
                    failed += 1
                    messages.append(f"Conversion failed (COM): {abs_path} -> {e}")
                else:
                    failed += 1
                    messages.append(f"Conversion failed (unknown): {abs_path} -> {e}")
    finally:
        if app is not None:
            try:
                # Sometimes Quit also raises AttributeError, ignore it
                app.Quit()
            except (AttributeError, OSError):
                pass
    return success, failed, messages


def convert_with_docx2pdf(word_paths: List[str], output_dir: str, overwrite: bool) -> Tuple[int, int, List[str]]:
    convert = try_import_docx2pdf()
    if not convert:
        return (0, 0, ["docx2pdf not installed"])
    messages: List[str] = []
    success = 0
    failed = 0
    for idx, in_file in enumerate(word_paths, 1):
        try:
            base = os.path.splitext(os.path.basename(in_file))[0]
            pdf_path = os.path.join(output_dir, base + ".pdf")
            if (not overwrite) and os.path.exists(pdf_path):
                messages.append(f"Skipped (already exists): {pdf_path}")
                continue
            convert(in_file, pdf_path)
            success += 1
            messages.append(f"Converted successfully [{idx}/{len(word_paths)}]: {pdf_path}")
        except (OSError, RuntimeError) as e:
            failed += 1
            messages.append(f"Conversion failed: {in_file} -> {e}")
    return success, failed, messages


def convert_with_soffice(word_paths: List[str], output_dir: str, overwrite: bool, soffice_path: str | None) -> Tuple[int, int, List[str]]:
    """Use LibreOffice (soffice --headless) for conversion.
    Requirement: LibreOffice installed.
    """
    exe = find_soffice(soffice_path)
    if not exe:
        return 0, 0, ["未找到 soffice，可安装 LibreOffice 或指定 --soffice 路径"]
    messages: List[str] = []
    success = 0
    failed = 0
    for idx, in_file in enumerate(word_paths, 1):
        abs_path = os.path.abspath(in_file)
        base = os.path.splitext(os.path.basename(abs_path))[0]
        pdf_path = os.path.join(output_dir, base + '.pdf')
        if (not overwrite) and os.path.exists(pdf_path):
            messages.append(f"Skipped (already exists): {pdf_path}")
            continue
        cmd = [exe, '--headless', '--convert-to', 'pdf', '--outdir', output_dir, abs_path]
        try:
            proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=180, check=False)
            if proc.returncode == 0 and os.path.exists(pdf_path):
                success += 1
                messages.append(f"转换成功[{idx}/{len(word_paths)}]: {pdf_path}")
                continue
            # On first failure, try short filename retry (long path/special chars/Chinese brackets etc. may cause UNO parse failure even if return code is 0)
            reason: List[str] = []
            if len(abs_path) > 180:
                reason.append('Path too long')
            if any(ch in base for ch in '（）“”" '):
                reason.append('Contains Chinese brackets/quotes/space')
            if proc.returncode != 0:
                reason.append(f'Exit code {proc.returncode}')
            # Even if code=0 but no PDF output, still try
            short_hash = hashlib.md5(abs_path.encode('utf-8')).hexdigest()[:10]
            ext = os.path.splitext(abs_path)[1]
            tmp_doc = os.path.join(output_dir, f'_tmp_{short_hash}{ext}')
            tmp_pdf = os.path.join(output_dir, f'_tmp_{short_hash}.pdf')
            try:
                # Copy to short name
                shutil.copy2(abs_path, tmp_doc)
                cmd2 = [exe, '--headless', '--convert-to', 'pdf', '--outdir', output_dir, tmp_doc]
                proc2 = subprocess.run(cmd2, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=180, check=False)
                if proc2.returncode == 0 and os.path.exists(tmp_pdf):
                    # Rename to original target name
                    try:
                        if os.path.exists(pdf_path):
                            os.remove(pdf_path)
                        os.replace(tmp_pdf, pdf_path)
                        success += 1
                        messages.append(
                            f"Converted successfully [{idx}/{len(word_paths)}] (short name retry): {pdf_path} Reason={'/'.join(reason) or 'unknown'}"
                        )
                    except OSError as rerr:
                        failed += 1
                        messages.append(f"Rename failed: {pdf_path} -> {rerr}")
                else:
                    failed += 1
                    messages.append(
                        f"Conversion failed: {abs_path} -> Retry still failed code={proc2.returncode} stderr={proc2.stderr.strip()[:160]}"
                    )
            finally:
                # Clean up temp doc
                try:
                    if os.path.exists(tmp_doc):
                        os.remove(tmp_doc)
                except OSError:
                    pass
        except subprocess.TimeoutExpired:
            failed += 1
            messages.append(f"Conversion timed out: {abs_path}")
        except OSError as e:
            failed += 1
            messages.append(f"Execution failed: {abs_path} -> {e}")
    return success, failed, messages


def main():
    parser = argparse.ArgumentParser(description="Batch convert Word (doc/docx) files to PDF")
    parser.add_argument("input", help="Input directory containing Word files to convert")
    parser.add_argument("-o", "--output", help="Output directory (default: _pdf_output subdir in input)")
    parser.add_argument("-r", "--recursive", action="store_true", help="Recursively scan subdirectories")
    parser.add_argument("-f", "--force", action="store_true", help="Overwrite existing PDF files")
    parser.add_argument("--engine", choices=["auto", "win32", "docx2pdf", "soffice"], default="auto", help="Select conversion engine, default is auto")
    parser.add_argument("--visible", action="store_true", help="Debug: make Word visible when starting (win32 engine)")
    parser.add_argument("--no-fallback", action="store_true", help="Do not fallback to docx2pdf on win32 failure")
    parser.add_argument("--method", choices=["auto", "saveas", "export"], default="auto", help="win32 save method: SaveAs / ExportAsFixedFormat")
    parser.add_argument("--soffice", help="Specify soffice executable path (optional)")
    args = parser.parse_args()

    input_dir = os.path.abspath(args.input)
    if not os.path.isdir(input_dir):
        print(f"Input directory does not exist: {input_dir}")
        sys.exit(1)

    output_dir = os.path.abspath(args.output) if args.output else os.path.join(input_dir, "_pdf_output")
    ensure_dir(output_dir)

    files = collect_word_files(input_dir, args.recursive)
    if not files:
        print("No .doc/.docx files found")
        return

    print(f"Found {len(files)} files to convert")

    engine = args.engine
    success = failed = 0
    messages: List[str] = []

    if engine == "auto":
        # Priority: win32 -> docx2pdf (requires Word) -> soffice
        if try_import_win32():
            engine = "win32"
        elif try_import_docx2pdf():
            engine = "docx2pdf"
        elif find_soffice(args.soffice):
            engine = "soffice"
        else:
            print("No available engine found. Please install Microsoft Word or LibreOffice, or install docx2pdf/pywin32.")
            sys.exit(2)

    print(f"Using engine: {engine}")

    if engine == "win32":
        success, failed, messages = convert_with_win32(
            files, output_dir, args.force, force_visible=args.visible, fallback_docx2pdf=(not args.no_fallback), method=args.method
        )
    elif engine == "docx2pdf":
        success, failed, messages = convert_with_docx2pdf(files, output_dir, args.force)
    elif engine == "soffice":
        success, failed, messages = convert_with_soffice(files, output_dir, args.force, args.soffice)

    for m in messages:
        print(m)

    print("-" * 60)
    print(f"Done: {success} succeeded, {failed} failed, output directory: {output_dir}")
    if failed:
        print("Some files failed to convert, please check the above logs.")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("Interrupted")
