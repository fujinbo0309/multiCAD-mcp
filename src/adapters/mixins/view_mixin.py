"""
View mixin for AutoCAD adapter.

Handles view operations (zoom, refresh, undo, redo).
"""

import logging
import base64
import os
import time
import re
import win32gui
import win32con
from typing import TYPE_CHECKING, Dict
from PIL import Image, ImageGrab

logger = logging.getLogger(__name__)


class ViewMixin:
    """Mixin for view operations."""

    if TYPE_CHECKING:
        # Tell type checker this mixin is used with CADAdapterProtocol
        from typing import Any

        # Attributes from AutoCADAdapter
        cad_type: str

        def _get_application(self, operation: str = "operation") -> Any: ...
        def _get_document(self, operation: str = "operation") -> Any: ...
        def _simulate_autocad_click(self) -> bool: ...
        def _validate_connection(self) -> None: ...
        def resolve_export_path(
            self, filename: str, folder_type: str = "drawings"
        ) -> str: ...

    def _sanitize_command_input(self, user_input: str) -> str:
        """Sanitize input for SendCommand to prevent command injection.

        Restricts input to safe characters that are common in file paths and CAD commands.
        Non-matching characters are removed.

        Args:
            user_input: The user-provided input to sanitize

        Returns:
            str: The sanitized input safe for SendCommand
        """
        safe_pattern = re.compile(r"^[a-zA-Z0-9\s\\/._\-:()]+$")
        if not safe_pattern.match(user_input):
            logger.warning(f"Input sanitized due to unsafe characters: {user_input}")
            # Remove all characters that don't match safe pattern
            sanitized = re.sub(r"[^a-zA-Z0-9\s\\/._\-:()]", "", user_input)
            logger.debug(f"Sanitized to: {sanitized}")
            return sanitized
        return user_input

    def _find_cad_window(self) -> int:
        """Find the main CAD application window handle.

        Asks the COM application for its ``HWND`` first, which is reliable across
        AutoCAD releases whose window class names change (e.g. ``AfxMDIFrame140u``).
        Falls back to enumerating windows by title and known window classes.

        Returns:
            int: Window handle (HWND) of the CAD application

        Raises:
            Exception: If no CAD window can be found
        """
        # Preferred: the application knows its own main window handle
        try:
            hwnd = int(self._get_application("find_window").HWND)
            if hwnd and win32gui.IsWindow(hwnd) and win32gui.IsWindowVisible(hwnd):
                return hwnd
        except Exception as e:
            logger.debug(f"Could not read application HWND: {e}")

        from mcp_tools.constants import CAD_WINDOW_SEARCH_TERMS, AUTOCAD_WINDOW_CLASSES

        search_term = CAD_WINDOW_SEARCH_TERMS.get(self.cad_type, "").lower()
        matches = []

        def enum_windows_callback(h, _result):
            if not win32gui.IsWindowVisible(h):
                return
            title = win32gui.GetWindowText(h)
            if not title or "VBA" in title:
                return
            if search_term and search_term not in title.lower():
                return

            class_name = win32gui.GetClassName(h)
            class_match = any(p in class_name for p in AUTOCAD_WINDOW_CLASSES)

            area = 0
            try:
                rect = win32gui.GetWindowRect(h)
                area = max(0, rect[2] - rect[0]) * max(0, rect[3] - rect[1])
            except Exception:
                pass
            # Rank by class match first, then by window area (main frame is biggest)
            matches.append((1 if class_match else 0, area, h, title, class_name))

        win32gui.EnumWindows(enum_windows_callback, None)

        if not matches:
            raise Exception(f"Could not find window for {self.cad_type}")

        matches.sort(reverse=True)
        best = matches[0]
        logger.debug(
            f"Found CAD window: title='{best[3]}', class='{best[4]}', hwnd={best[2]}"
        )
        return best[2]

    def get_screenshot(self) -> Dict[str, str]:
        """Capture a screenshot of the CAD application window.

        Renders the window through PrintWindow, so the capture contains the
        window content only (no overlapping windows) and works while the window
        is partly obscured. Falls back to a screen grab if rendering is
        unsupported by the driver.

        Returns:
            dict: Dictionary with 'path' and 'data' (base64)

        Raises:
            Exception: If screenshot fails
        """
        try:
            self._validate_connection()

            # Find the CAD window handle
            hwnd = self._find_cad_window()

            # Restore/focus so the frame is painted
            if win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                time.sleep(0.3)
            try:
                win32gui.SetForegroundWindow(hwnd)
                time.sleep(0.3)
            except Exception as e:
                logger.warning(f"Could not bring window to front: {e}")

            # Prepare filename and resolve path using centralized utility
            filename = f"cad_screenshot_{os.getpid()}.png"
            filepath = self.resolve_export_path(filename, "images")

            rect = win32gui.GetWindowRect(hwnd)
            x, y, w, h = rect[0], rect[1], rect[2] - rect[0], rect[3] - rect[1]
            logger.debug(f"Capturing screenshot for HWND {hwnd} at {x},{y} {w}x{h}")

            captured = self._capture_window_image(hwnd, filepath)
            if not captured:
                logger.debug("PrintWindow capture unavailable, using screen grab")
                image = ImageGrab.grab(bbox=(x, y, x + w, y + h), all_screens=True)
                image.save(filepath, "PNG")

            # Convert to base64
            with open(filepath, "rb") as image_file:
                encoded_string = base64.b64encode(image_file.read()).decode("utf-8")

            logger.info(f"Screenshot saved to {filepath}")

            return {"path": filepath, "data": encoded_string}

        except Exception as e:
            logger.error(f"Screenshot failed: {e}")
            raise Exception(f"Failed to capture screenshot: {e}")

    def _capture_window_image(self, hwnd: int, filepath: str) -> bool:
        """Render a window into a PNG file using PrintWindow.

        Args:
            hwnd: Window handle to render
            filepath: Destination PNG path

        Returns:
            bool: True when the window content was rendered, False otherwise
        """
        try:
            import ctypes
            import win32ui

            left, top, right, bottom = win32gui.GetWindowRect(hwnd)
            width, height = right - left, bottom - top
            if width <= 0 or height <= 0:
                return False

            hwnd_dc = win32gui.GetWindowDC(hwnd)
            src_dc = win32ui.CreateDCFromHandle(hwnd_dc)
            mem_dc = src_dc.CreateCompatibleDC()
            bitmap = win32ui.CreateBitmap()
            bitmap.CreateCompatibleBitmap(src_dc, width, height)
            mem_dc.SelectObject(bitmap)

            # PW_RENDERFULLCONTENT (2) is required for DirectComposition windows
            rendered = ctypes.windll.user32.PrintWindow(hwnd, mem_dc.GetSafeHdc(), 2)

            bmp_path = f"{filepath}.bmp"
            bitmap.SaveBitmapFile(mem_dc, bmp_path)

            mem_dc.DeleteDC()
            src_dc.DeleteDC()
            win32gui.ReleaseDC(hwnd, hwnd_dc)
            win32gui.DeleteObject(bitmap.GetHandle())

            if not rendered:
                if os.path.exists(bmp_path):
                    os.remove(bmp_path)
                return False

            with Image.open(bmp_path) as img:
                img.convert("RGB").save(filepath, "PNG")
            os.remove(bmp_path)
            return True
        except Exception as e:
            logger.warning(f"PrintWindow capture failed: {e}")
            return False

    def export_view(self) -> Dict[str, str]:
        """Export the current view of the drawing to an image.

        Plots the active layout through AutoCAD's plotting pipeline, so it works
        even when the window is minimized or obscured and captures only the
        drawing content (no UI chrome).

        Falls back to a window screenshot if plotting is unavailable.

        Returns:
            Dictionary with 'path' and 'data' (base64 encoded image)

        Raises:
            Exception: If export fails
        """
        try:
            self._validate_connection()
            document = self._get_document("export_view")

            filename = f"cad_export_{os.getpid()}.png"
            filepath = self.resolve_export_path(filename, "images")

            logger.debug(f"Exporting view to {filepath}")

            try:
                self._plot_view_to_image(document, filepath)
                if not os.path.exists(filepath):
                    raise RuntimeError(f"plot produced no file at {filepath}")
            except Exception as e:
                logger.warning(
                    f"Plot-based view export failed ({e}); falling back to screenshot"
                )
                return self.get_screenshot()

            with open(filepath, "rb") as image_file:
                encoded_string = base64.b64encode(image_file.read()).decode("utf-8")

            logger.info(f"View exported to {filepath}")
            return {"path": filepath, "data": encoded_string}

        except Exception as e:
            logger.error(f"Export view failed: {e}")
            raise Exception(f"Failed to export view: {e}")

    # Raster plotters tried in order when rendering the view to an image
    _VIEW_PLOTTERS = ("PublishToWeb PNG.pc3", "PublishToWeb JPG.pc3")

    @staticmethod
    def _drawing_aspect(document) -> float | None:
        """Return width/height ratio of the drawing extents, or None if unknown."""
        try:
            ext_min = document.GetVariable("EXTMIN")
            ext_max = document.GetVariable("EXTMAX")
            width = float(ext_max[0]) - float(ext_min[0])
            height = float(ext_max[1]) - float(ext_min[1])
            if width <= 0 or height <= 0:
                return None
            return width / height
        except Exception as e:
            logger.debug(f"Could not read drawing extents: {e}")
            return None

    @staticmethod
    def _ensure_image_orientation(filepath: str, aspect: float | None) -> None:
        """Rotate the plotted raster when it disagrees with the drawing orientation.

        Raster plotters such as ``PublishToWeb PNG.pc3`` default to portrait
        media, so a landscape sheet can come out rotated 90 degrees. When the
        explicit plot rotation below is honoured this never triggers; it is a
        safety net so callers always receive an image matching the sheet.
        """
        if not aspect:
            return
        try:
            with Image.open(filepath) as img:
                width, height = img.size
                landscape = aspect >= 1.0
                if (width >= height) == landscape:
                    return
                logger.debug(
                    f"Rotating exported image {width}x{height} to match aspect {aspect:.2f}"
                )
                img.transpose(Image.ROTATE_90 if landscape else Image.ROTATE_270).save(
                    filepath, "PNG"
                )
        except Exception as e:
            logger.warning(f"Could not normalise exported image orientation: {e}")

    def _plot_view_to_image(self, document, filepath):
        """Plot the active layout to an image file using a raster plotter."""
        layout = document.ActiveLayout

        previous_config = ""
        try:
            previous_config = layout.ConfigName
        except Exception:
            pass

        previous_rotation = None
        try:
            previous_rotation = layout.PlotRotation
        except Exception:
            pass

        aspect = self._drawing_aspect(document)

        plotter = None
        for name in self._VIEW_PLOTTERS:
            try:
                layout.ConfigName = name
                plotter = name
                break
            except Exception:
                continue
        if plotter is None:
            raise RuntimeError("No raster plotter (.pc3) configuration available")

        try:
            layout.PlotType = 1  # acExtents
            layout.CenterPlot = True
            layout.PlotWithPlotStyles = True
        except Exception as e:
            logger.debug(f"Plot property warning: {e}")

        # Portrait media would make AutoCAD rotate a landscape sheet by 90 degrees,
        # so the plot rotation is set explicitly from the drawing orientation.
        if aspect is not None:
            try:
                layout.PlotRotation = 0 if aspect >= 1.0 else 1
            except Exception as e:
                logger.debug(f"Plot rotation warning: {e}")

        try:
            document.SetVariable("BACKGROUNDPLOT", 0)
        except Exception as e:
            logger.debug(f"BACKGROUNDPLOT warning: {e}")

        try:
            document.Plot.PlotToFile(filepath, plotter)
        finally:
            try:
                if previous_rotation is not None:
                    layout.PlotRotation = previous_rotation
                if previous_config:
                    layout.ConfigName = previous_config
            except Exception:
                pass

        self._ensure_image_orientation(filepath, aspect)

        logger.debug(f"Plotted view to {filepath} using {plotter}")

    def zoom_extents(self) -> bool:
        """Zoom the active viewport to fit all drawing entities via COM.

        Returns:
            True if successful, False otherwise.
        """
        try:
            application = self._get_application("zoom_extents")
            application.ZoomExtents()
            logger.debug("Zoomed to extents")
            return True
        except Exception as e:
            logger.error(f"Failed to zoom extents: {e}")
            return False

    def refresh_view(self) -> bool:
        """Refresh the view using multiple techniques for maximum compatibility.

        Uses a combination of techniques in fallback order:
        1. Application.Refresh() (COM API - no undo/redo impact)
        2. SendCommand with REDRAW (most reliable visual update)
        3. Window click simulation (forces UI update)

        Note: REDRAW command is not wrapped in UNDO to avoid complicating
        the undo/redo stack. If refresh_view is called during user operations,
        the REDRAW will be undone by the user's undo command anyway.

        Returns:
            True if refresh was attempted (best effort approach)
        """
        try:
            application = self._get_application("refresh_view")
            document = self._get_document("refresh_view")

            # Technique 1: COM API Refresh (doesn't affect undo/redo)
            try:
                application.Refresh()
                logger.debug("Refresh: COM Refresh executed")
            except Exception as e:
                logger.debug(f"COM Refresh failed: {e}")

            # Technique 2: Send REDRAW command (most reliable visual update)
            try:
                document.SendCommand("_redraw\n")
                logger.debug("Refresh: REDRAW command sent")
            except Exception as e:
                logger.debug(f"REDRAW command failed: {e}")

            # Technique 3: Simulate click on CAD window (forces UI update)
            self._simulate_autocad_click()

            return True
        except Exception as e:
            logger.debug(f"refresh_view error: {e}")
            return False

    def undo(self, count: int = 1) -> bool:
        """Undo last action(s).

        Args:
            count: Number of operations to undo (default: 1)

        Returns:
            True if successful, False otherwise
        """
        try:
            self._validate_connection()
            if count < 1:
                logger.warning(f"Invalid undo count: {count}. Must be >= 1")
                return False

            app = self._get_application("undo")
            app.ActiveDocument.SendCommand(f"_undo {count}\n")
            logger.info(f"Undo executed ({count} operation(s))")
            return True
        except Exception as e:
            logger.error(f"Failed to undo: {e}")
            return False

    def redo(self, count: int = 1) -> bool:
        """Redo last undone action(s).

        Args:
            count: Number of operations to redo (default: 1)

        Returns:
            True if successful, False otherwise
        """
        try:
            self._validate_connection()
            if count < 1:
                logger.warning(f"Invalid redo count: {count}. Must be >= 1")
                return False

            app = self._get_application("redo")
            app.ActiveDocument.SendCommand(f"_redo {count}\n")
            logger.info(f"Redo executed ({count} operation(s))")
            return True
        except Exception as e:
            logger.error(f"Failed to redo: {e}")
            return False
