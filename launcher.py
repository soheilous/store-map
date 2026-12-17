"""Double-click launcher for Windows (packaged as StoreMap.exe by PyInstaller).

1. Takes the Excel file dropped onto the exe, or asks for it with a file picker.
2. Optionally asks for a metro stations CSV.
3. Builds the map into a "store-map-output" folder next to the Excel file.
4. Opens the map in the default browser.
"""
import io
import sys
import traceback
import webbrowser
from contextlib import redirect_stdout
from pathlib import Path
from tkinter import Tk, filedialog, messagebox

import build

TITLE = "نقشه فروشگاه‌ها"


def bundle_dir() -> Path:
    # PyInstaller unpacks bundled files to sys._MEIPASS; otherwise use the source folder.
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))


def main():
    root = Tk()
    root.withdraw()

    args = [a for a in sys.argv[1:] if a.lower().endswith((".xlsx", ".xls"))]
    xlsx = args[0] if args else filedialog.askopenfilename(
        title="فایل اکسل فروشگاه‌ها را انتخاب کنید",
        filetypes=[("Excel", "*.xlsx *.xls")])
    if not xlsx:
        return

    stations = None
    if messagebox.askyesno(TITLE, "فایل CSV ایستگاه‌های مترو (name, lat, lng) دارید؟\n"
                                  "(اختیاری؛ بعداً از نوار کناری نقشه هم می‌شود بارگذاری کرد)"):
        stations = filedialog.askopenfilename(
            title="فایل ایستگاه‌های مترو",
            filetypes=[("CSV / GeoJSON", "*.csv *.geojson *.json")]) or None

    out_root = Path(xlsx).resolve().parent / "store-map-output"
    out_root.mkdir(exist_ok=True)
    build.APP = bundle_dir() / "app"
    build.OUT_ROOT = out_root

    log = io.StringIO()
    try:
        with redirect_stdout(log):
            html = build.write_outputs(build.build(xlsx, stations), inline=True)
    except Exception:
        messagebox.showerror(TITLE, "ساخت نقشه با خطا روبه‌رو شد:\n\n"
                             + traceback.format_exc()[-1500:])
        return

    final = out_root / "store-map.html"
    html.replace(final)
    html.parent.rmdir()
    webbrowser.open(final.as_uri())
    messagebox.showinfo(TITLE, f"نقشه ساخته شد و در مرورگر باز شد:\n{final}\n\n"
                               f"فهرست مختصات مشکوک:\n{out_root / 'out' / 'coord_issues.csv'}\n\n"
                               + log.getvalue())


if __name__ == "__main__":
    main()
