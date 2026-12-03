"""Headless LibreOffice chart capture (no Excel, no GUI).

This module drives a persistent
LibreOffice UNO service and exports each embedded chart shape to PNG via
``com.sun.star.drawing.GraphicExportFilter`` — deterministic, crash-free, and
with the SAME export_charts/export_all_charts_stitched/close contract as the
win32com and Mac exporters, so it drops straight into the VLM eval.

Reuses the UNO service plumbing in open_spreadsheet.py (socket port 2002, run via
LibreOffice's bundled Python).
"""

import os
import subprocess
import tempfile
from typing import List, Optional

import open_spreadsheet as _los  # service start/stop + LO-python env helpers


# UNO worker: connect to the running service, open ONE workbook hidden, export
# every embedded chart shape to <out_dir>/<prefix>_<n>.png, print one path/line.
_WORKER = r'''
import sys, uno
from com.sun.star.beans import PropertyValue

file_path, out_dir, prefix = sys.argv[1], sys.argv[2], sys.argv[3]

def pv(name, value):
    p = PropertyValue(); p.Name = name; p.Value = value; return p

ctx_local = uno.getComponentContext()
resolver = ctx_local.ServiceManager.createInstanceWithContext(
    "com.sun.star.bridge.UnoUrlResolver", ctx_local)
ctx = resolver.resolve(
    "uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext")
smgr = ctx.ServiceManager
desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)

url = uno.systemPathToFileUrl(file_path)
doc = desktop.loadComponentFromURL(url, "_blank", 0, (pv("Hidden", True),))
written = []
try:
    n = 0
    sheets = doc.Sheets
    for si in range(sheets.Count):
        dp = sheets.getByIndex(si).DrawPage
        for i in range(dp.Count):
            shape = dp.getByIndex(i)
            # Keep only embedded chart OLE shapes (skip pictures, textboxes, ...).
            try:
                model = shape.Model
                is_chart = bool(model) and model.supportsService("com.sun.star.chart2.ChartDocument")
            except Exception:
                is_chart = False
            if not is_chart:
                continue
            n += 1
            out_png = "%s/%s_%d.png" % (out_dir, prefix, n)
            exporter = smgr.createInstance("com.sun.star.drawing.GraphicExportFilter")
            exporter.setSourceDocument(shape)
            # Render at ~2x the shape's natural size (size is in 1/100 mm; 1mm ~= 3.78px
            # at 96dpi, *2 for a crisp image) so the VLM gets a legible chart.
            try:
                sz = shape.Size
                px_w = max(640, int(sz.Width / 100.0 * 3.78 * 2))
                px_h = max(400, int(sz.Height / 100.0 * 3.78 * 2))
                fd = (pv("PixelWidth", px_w), pv("PixelHeight", px_h))
                filt = (pv("URL", uno.systemPathToFileUrl(out_png)),
                        pv("MediaType", "image/png"),
                        pv("FilterData", uno.Any("[]com.sun.star.beans.PropertyValue", fd)))
            except Exception:
                filt = (pv("URL", uno.systemPathToFileUrl(out_png)),
                        pv("MediaType", "image/png"))
            exporter.filter(filt)
            written.append(out_png)
finally:
    try:
        doc.close(False)
    except Exception:
        pass

for p in written:
    print(p)
'''


def _img_ok(path: str) -> bool:
    try:
        from PIL import Image
        im = Image.open(path)
        w, h = im.size
        if w < 80 or h < 60:
            return False
        g = im.convert("L")
        px = list(g.get_flattened_data()) if hasattr(g, "get_flattened_data") else list(g.getdata())
        nonwhite = sum(1 for v in px if v < 245) / len(px)
        return nonwhite >= 0.01
    except Exception:
        return os.path.exists(path) and os.path.getsize(path) > 1500


class LibreOfficeChartExporter:
    """Drop-in for ChartImageExporter, rendering charts via headless LibreOffice."""

    _service_up = False

    def __init__(self, output_dir: Optional[str] = None):
        self.output_dir = output_dir
        self._worker_path = None

    def _ensure_service(self) -> bool:
        if LibreOfficeChartExporter._service_up and _los._check_service_ready():
            return True
        if _los.start_libreoffice_service():
            LibreOfficeChartExporter._service_up = True
            return True
        return False

    def _worker_file(self) -> str:
        if not self._worker_path:
            fp = tempfile.NamedTemporaryFile(prefix="lo_chartexport_", suffix=".py",
                                             delete=False, mode="w")
            fp.write(_WORKER)
            fp.close()
            self._worker_path = fp.name
        return self._worker_path

    def export_charts(self, xlsx_path: str, prefix: str = "chart") -> List[str]:
        if not os.path.exists(xlsx_path):
            print(f"[Warn] File not found: {xlsx_path}")
            return []
        if not self._ensure_service():
            print("[Warn] LibreOffice UNO service unavailable, skipping chart export.")
            return []

        out_dir = os.path.abspath(self.output_dir or os.path.dirname(xlsx_path))
        os.makedirs(out_dir, exist_ok=True)
        try:
            proc = subprocess.run(
                [_los._lo_python(), self._worker_file(), os.path.abspath(xlsx_path), out_dir, prefix],
                capture_output=True, text=True, env=_los._env_for_lo_python(), timeout=120,
            )
        except subprocess.TimeoutExpired:
            print(f"[Warn] LibreOffice export timed out: {xlsx_path}")
            return []
        if proc.returncode != 0:
            print(f"[Warn] LibreOffice export failed for {os.path.basename(xlsx_path)}: "
                  f"{(proc.stderr or '').strip()[:160]}")
            return []
        paths = [ln.strip() for ln in proc.stdout.splitlines() if ln.strip().endswith(".png")]
        good = []
        for p in paths:
            if os.path.exists(p) and _img_ok(p):
                good.append(p)
                print(f"  [Export-LO] {os.path.basename(p)} ({os.path.getsize(p)} bytes)")
            else:
                print(f"  [Warn] LibreOffice produced a blank/missing image: {os.path.basename(p)}")
        return good

    def export_all_charts_stitched(self, xlsx_path: str, output_path: Optional[str] = None) -> Optional[str]:
        paths = self.export_charts(xlsx_path, prefix="_stitch_tmp")
        if not paths:
            return None
        if len(paths) == 1 and output_path:
            try:
                os.replace(paths[0], output_path); return output_path
            except OSError:
                return paths[0]
        try:
            from PIL import Image
        except Exception:
            return paths[0]
        imgs = [Image.open(p).convert("RGB") for p in paths]
        w = max(i.width for i in imgs); h = sum(i.height for i in imgs)
        canvas = Image.new("RGB", (w, h), "white")
        y = 0
        for im in imgs:
            canvas.paste(im, (0, y)); y += im.height
        out = output_path or os.path.join(
            os.path.dirname(paths[0]),
            os.path.splitext(os.path.basename(xlsx_path))[0] + "_stitched_charts.png")
        canvas.save(out)
        return out

    def close(self):
        if LibreOfficeChartExporter._service_up:
            _los.stop_libreoffice_service()
            LibreOfficeChartExporter._service_up = False
        if self._worker_path and os.path.exists(self._worker_path):
            try:
                os.remove(self._worker_path)
            except OSError:
                pass


def _cli():
    import argparse
    ap = argparse.ArgumentParser(description="Render Excel charts to PNG headlessly via LibreOffice.")
    ap.add_argument("xlsx")
    ap.add_argument("-o", "--out-dir", default=None)
    ap.add_argument("--prefix", default="chart")
    a = ap.parse_args()
    exp = LibreOfficeChartExporter(a.out_dir)
    try:
        paths = exp.export_charts(a.xlsx, prefix=a.prefix)
        print("\n".join(paths) if paths else "(no charts captured)")
    finally:
        exp.close()


if __name__ == "__main__":
    _cli()
