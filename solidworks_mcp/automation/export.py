"""
SolidWorks Export Operations
----------------------------
Multi-format export: STEP, STL, IGES, Parasolid.
Ported from solidworks-automation-skill sw_export.py.
"""

import os
import logging
import traceback
from typing import Dict

import win32com.client
import pythoncom

from ..constants import SwErrors

logger = logging.getLogger(__name__)


# STL quality settings
STL_QUALITY_COARSE = 1
STL_QUALITY_FINE = 0


class ExportOperations:
    """
    Mixin class for multi-format export operations.

    Requires parent class to have:
    - get_active_doc(): Document access method
    - _result(): Result factory method
    - _units: UnitConverter instance
    """

    def export_document(self, output_path: str, export_format: str = "step",
                        stl_quality: str = "fine") -> Dict:
        """
        Export the active document to STEP, STL, IGES, or Parasolid format.

        Args:
            output_path: Absolute output file path
            export_format: "step", "stl", "iges", "parasolid"
            stl_quality: "fine" or "coarse" (STL only)

        Returns:
            Result dictionary with success status and error/warning codes
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Normalize path
            output_path = os.path.abspath(os.path.expandvars(output_path))

            # Ensure parent directory exists
            parent = os.path.dirname(output_path)
            if parent:
                os.makedirs(parent, exist_ok=True)

            fmt = export_format.lower().strip()
            doc.ClearSelection2(True)

            errors = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            warnings = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)

            # Set STL quality before export
            if fmt in ("stl", ".stl"):
                quality_val = STL_QUALITY_FINE if stl_quality == "fine" else STL_QUALITY_COARSE
                try:
                    doc.SetUserPreferenceIntegerValue(78, quality_val)  # swSTLQuality
                except Exception:
                    pass  # Non-critical, proceed anyway

            # Use generic Extension.SaveAs — SolidWorks auto-detects format from extension
            empty_export = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
            success = doc.Extension.SaveAs(
                output_path, 0, 1, empty_export, errors, warnings
            )

            ext = os.path.splitext(output_path)[1].upper()
            error_code = errors.value
            warning_code = warnings.value

            exists = os.path.exists(output_path)
            size = os.path.getsize(output_path) if exists else 0

            return self._result(
                bool(success) and exists and size > 0,
                f"Export to {ext}: {'OK' if (success and exists) else 'FAILED'} "
                f"(errors={error_code}, warnings={warning_code}, size={size}B)",
                SwErrors.swSuccess if (success and exists) else SwErrors.swExportError,
                {
                    "output_path": output_path,
                    "format": fmt,
                    "exists": exists,
                    "size_bytes": size,
                    "solidworks_error_code": error_code,
                    "solidworks_warning_code": warning_code,
                    "stl_quality": stl_quality if fmt in ("stl", ".stl") else None,
                }
            )

        except Exception as e:
            logger.error(f"Export error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Export error: {e}", SwErrors.swExportError,
                              {"traceback": traceback.format_exc()})
