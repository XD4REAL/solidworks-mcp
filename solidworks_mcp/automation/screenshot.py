"""
SolidWorks Screenshot Utility
-----------------------------
Take screenshots of the SolidWorks viewport with view control.
Enables programmatic visual verification of model geometry.

Usage:
    take_screenshot("Front")   -> Front view screenshot
    take_screenshot("Top")     -> Top view screenshot
    take_screenshot("Isometric") -> Isometric view screenshot
"""

import os
import time
import logging
import traceback
from typing import Optional, Dict

from ..constants import SwErrors

logger = logging.getLogger(__name__)


class ScreenshotOperations:
    """
    Mixin class for screenshot operations.

    Requires parent class to have:
    - get_active_doc(): Document access
    - _result(): Result factory
    """

    # SW view shortcuts via Ctrl+key (PostMessage to window)
    # Ctrl+1=Front, Ctrl+5=Top, Ctrl+4=Right, Ctrl+7=Isometric
    VIEW_KEYS = {
        "front": 0x31,    # Ctrl+1
        "top": 0x35,      # Ctrl+5
        "right": 0x34,    # Ctrl+4
        "isometric": 0x37, # Ctrl+7
        "iso": 0x37,
    }

    @staticmethod
    def _send_view_shortcut(hwnd, view_key):
        """Send Ctrl+key shortcut to SW window via PostMessage."""
        import ctypes
        user32 = ctypes.windll.user32
        WM_KEYDOWN, WM_KEYUP = 0x0100, 0x0101
        VK_CONTROL = 0x11
        # Ctrl down
        user32.PostMessageW(hwnd, WM_KEYDOWN, VK_CONTROL, 0)
        time.sleep(0.05)
        # Key down
        user32.PostMessageW(hwnd, WM_KEYDOWN, view_key, 0)
        time.sleep(0.05)
        # Key up
        user32.PostMessageW(hwnd, WM_KEYUP, view_key, 0)
        time.sleep(0.05)
        # Ctrl up
        user32.PostMessageW(hwnd, WM_KEYUP, VK_CONTROL, 0)
        time.sleep(0.5)

    def take_screenshot(self, view: str = "isometric",
                        zoom_fit: bool = True,
                        save_path: str = None) -> Dict:
        """
        Take a screenshot of the SolidWorks viewport.

        Controls the SW view orientation, zooms to fit,
        then captures a clean screenshot.

        Args:
            view: View orientation - "front", "top", "right", "isometric", "iso"
            zoom_fit: Zoom to fit before capture (default True)
            save_path: Output file path (default: screenshots/sw_{view}_{timestamp}.png)

        Returns:
            Result with screenshot file path and dimensions

        Example:
            take_screenshot("front")  -> saves front view screenshot
            take_screenshot("iso", save_path="D:/my_screenshot.png")
        """
        try:
            import win32gui
            import win32con
            import win32ui
            from PIL import Image
        except ImportError as e:
            return self._result(False,
                f"Missing dependency: {e}. Need pywin32 and Pillow.",
                SwErrors.swUnknownError)

        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # 1. Find SW window (prefer active document's window)
            sw_hwnd = None
            sw_title = ""

            # Get active document title from COM
            active_title = ""
            try:
                active_title = doc.GetTitle
            except:
                pass

            def callback(hwnd, _):
                nonlocal sw_hwnd, sw_title
                if win32gui.IsWindowVisible(hwnd):
                    title = win32gui.GetWindowText(hwnd)
                    if "SOLIDWORKS" in title or "SolidWorks" in title:
                        # Prefer window matching active document
                        if active_title and active_title in title:
                            sw_hwnd = hwnd
                            sw_title = title
                        elif sw_hwnd is None:
                            sw_hwnd = hwnd
                            sw_title = title

            win32gui.EnumWindows(callback, None)

            if sw_hwnd is None:
                return self._result(False, "SolidWorks window not found", SwErrors.swSolidWorksNotFound)

            # Only minimize MY tool windows (terminal, browser), leave user's workspace intact
            MY_KEYWORDS = ["clawd", "Clawd", "Claude", "claude", "Playwright", "RocketView"]
            minimized_hwnds = []
            def minimize_mine(hwnd, _):
                if hwnd == sw_hwnd: return
                if not win32gui.IsWindowVisible(hwnd): return
                title = win32gui.GetWindowText(hwnd)
                for kw in MY_KEYWORDS:
                    if kw in title:
                        try:
                            win32gui.ShowWindow(hwnd, win32con.SW_MINIMIZE)
                            minimized_hwnds.append(hwnd)
                        except: pass
                        return
            win32gui.EnumWindows(minimize_mine, None)
            time.sleep(0.2)

            # Maximize SW for clean full capture
            try:
                win32gui.ShowWindow(sw_hwnd, win32con.SW_MAXIMIZE)
                time.sleep(0.3)
            except:
                pass

            # 2. Set view orientation via PostMessage Ctrl+key shortcut
            view_lower = view.lower()
            view_key = self.VIEW_KEYS.get(view_lower, self.VIEW_KEYS["isometric"])
            self._send_view_shortcut(sw_hwnd, view_key)

            # 3. Zoom to fit (Send F key to SW window)
            if zoom_fit:
                import ctypes
                user32 = ctypes.windll.user32
                user32.PostMessageW(sw_hwnd, 0x0100, 0x46, 0)  # F key down
                time.sleep(0.05)
                user32.PostMessageW(sw_hwnd, 0x0101, 0x46, 0)  # F key up
                time.sleep(0.5)
                try:
                    doc.WindowRedraw()
                except:
                    pass
                time.sleep(0.3)

            # 5. Determine views to capture
            if view_lower == "all":
                views_to_capture = ["isometric", "front", "top", "right"]
            else:
                views_to_capture = [view_lower]

            saved_files = []
            for v in views_to_capture:
                if v != views_to_capture[0]:
                    vk = self.VIEW_KEYS.get(v)
                    if vk:
                        self._send_view_shortcut(sw_hwnd, vk)
                        if zoom_fit:
                            import ctypes
                            user32 = ctypes.windll.user32
                            user32.PostMessageW(sw_hwnd, 0x0100, 0x46, 0)
                            time.sleep(0.05)
                            user32.PostMessageW(sw_hwnd, 0x0101, 0x46, 0)
                            time.sleep(0.5)
                        try: doc.WindowRedraw()
                        except: pass
                        time.sleep(0.3)

                # Capture SW window using PrintWindow (bypasses overlay windows)
                import win32ui, ctypes
                rect = win32gui.GetWindowRect(sw_hwnd)
                w, h = rect[2] - rect[0], rect[3] - rect[1]
                img = None

                try:
                    hwndDC = win32gui.GetWindowDC(sw_hwnd)
                    mfcDC = win32ui.CreateDCFromHandle(hwndDC)
                    saveDC = mfcDC.CreateCompatibleDC()
                    saveBitMap = win32ui.CreateBitmap()
                    saveBitMap.CreateCompatibleBitmap(mfcDC, w, h)
                    saveDC.SelectObject(saveBitMap)
                    user32 = ctypes.windll.user32
                    if user32.PrintWindow(sw_hwnd, saveDC.GetSafeHdc(), 0):
                        bmpinfo = saveBitMap.GetInfo()
                        bmpstr = saveBitMap.GetBitmapBits(True)
                        img = Image.frombuffer('RGB',
                            (bmpinfo['bmWidth'], bmpinfo['bmHeight']),
                            bmpstr, 'raw', 'BGRX', 0, 1)
                    # Cleanup
                    win32gui.DeleteObject(saveBitMap.GetHandle())
                    saveDC.DeleteDC()
                    mfcDC.DeleteDC()
                    win32gui.ReleaseDC(sw_hwnd, hwndDC)
                except Exception as e:
                    logger.debug(f"PrintWindow failed: {e}")

                # Fallback to ImageGrab if PrintWindow didn't work
                if img is None:
                    from PIL import ImageGrab
                    img = ImageGrab.grab(bbox=(rect[0]+8, rect[1]+8, rect[2]-8, rect[3]-8))

                # Save
                from datetime import datetime
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                if save_path and len(views_to_capture) == 1:
                    out = save_path
                else:
                    base_dir = os.path.dirname(os.path.dirname(os.path.dirname(
                        os.path.abspath(__file__))))
                    output_dir = os.path.join(base_dir, "screenshots")
                    os.makedirs(output_dir, exist_ok=True)
                    out = os.path.join(output_dir, f"sw_{v}_{ts}.png")

                img.save(out, quality=85)
                saved_files.append((out, img.size, v))

            # 7. Restore: SW to normal, then my minimized windows
            try:
                win32gui.ShowWindow(sw_hwnd, win32con.SW_RESTORE)
            except:
                pass
            for h in minimized_hwnds:
                try:
                    win32gui.ShowWindow(h, win32con.SW_RESTORE)
                except:
                    pass

            # 8. Format result
            if len(saved_files) == 1:
                fp, sz, vw = saved_files[0]
                return self._result(True,
                    f"Screenshot saved: {os.path.basename(fp)} ({sz[0]}x{sz[1]}, view={vw})",
                    SwErrors.swSuccess,
                    {"filepath": fp, "width": sz[0], "height": sz[1],
                     "view": vw, "window_title": sw_title})
            else:
                return self._result(True,
                    f"{len(saved_files)} screenshots saved",
                    SwErrors.swSuccess,
                    {"files": [{"filepath": fp, "width": s[0], "height": s[1], "view": v}
                               for fp, s, v in saved_files],
                     "window_title": sw_title})

        except Exception as e:
            # Restore on error too
            try:
                win32gui.ShowWindow(sw_hwnd, win32con.SW_RESTORE)
            except:
                pass
            for h in minimized_hwnds:
                try: win32gui.ShowWindow(h, win32con.SW_RESTORE)
                except: pass
            logger.error(f"Screenshot error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Screenshot failed: {e}", SwErrors.swUnknownError)
