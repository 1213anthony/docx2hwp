"""Drive Hancom Office Hangul (한글) through COM to convert between HWP / HWPX / PDF."""
from __future__ import annotations

import os

FORMATS = {".hwp": "HWP", ".hwpx": "HWPX", ".pdf": "PDF"}


class Hangul:
    def __init__(self, visible: bool = False):
        try:
            import win32com.client as wc
        except ImportError as e:  # pragma: no cover
            raise RuntimeError("pywin32가 필요합니다: pip install pywin32") from e
        try:
            self.h = wc.gencache.EnsureDispatch("HWPFrame.HwpObject")
        except Exception:
            self.h = wc.Dispatch("HWPFrame.HwpObject")
        try:
            # 보안 모듈이 등록되어 있으면 '파일 접근 허용' 창을 띄우지 않는다. 없으면 창이 뜰 수 있다.
            self.h.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        except Exception:
            pass
        try:
            self.h.XHwpWindows.Item(0).Visible = visible
        except Exception:
            pass

    def convert(self, src: str, outs: list[str]) -> int:
        """Open src and save it once per output path (format from the extension). Returns page count."""
        src = os.path.abspath(src)
        if not self.h.Open(src, "", "forceopen:true"):
            raise RuntimeError(f"한글이 파일을 열지 못했습니다: {src}")
        try:
            for o in outs:
                o = os.path.abspath(o)
                fmt = FORMATS[os.path.splitext(o)[1].lower()]
                if not self.h.SaveAs(o, fmt, ""):
                    raise RuntimeError(f"{fmt}로 저장하지 못했습니다: {o}")
            return int(self.h.PageCount)
        finally:
            self.h.Clear(1)

    def quit(self):
        try:
            self.h.Quit()
        except Exception:
            pass
