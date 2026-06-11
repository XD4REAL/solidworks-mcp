"""
SolidWorks Airfoil Import
-------------------------
Import UIUC airfoil DAT files as sketch curves.

Part of the enhanced MCP toolset for BWB aircraft modeling.
Critical for three-segment airfoil system import.
"""

import os
import math
import logging
import traceback
from typing import Optional, Dict, List

import win32com.client
import pythoncom

from ..constants import SwErrors, SwPlanes

logger = logging.getLogger(__name__)


class AirfoilOperations:
    """
    Mixin class for airfoil DAT file import.

    Requires parent class to have:
    - get_active_doc(): Document access
    - _result(): Result factory
    - _units: UnitConverter instance
    """

    # Common UIUC airfoil database URLs for reference
    AIRFOIL_SOURCES = {
        "e398": "https://m-selig.ae.illinois.edu/ads/coord/e398.dat",
        "sg6042": "https://m-selig.ae.illinois.edu/ads/coord/sg6042.dat",
        "naca2410": "https://m-selig.ae.illinois.edu/ads/coord/naca2410.dat",
    }

    # ========================================================================
    # Import Airfoil DAT
    # ========================================================================

    def import_airfoil_dat(self,
                           dat_path: str = "",
                           airfoil_name: str = "",
                           chord_mm: float = None,
                           plane: str = "",
                           unit: str = None) -> Dict:
        """
        Import a UIUC-format airfoil DAT file as a sketch curve.
        Creates a new sketch on the specified plane and inserts
        the airfoil profile.

        The DAT file format is standard UIUC:
            AIRFOIL NAME
            X1  Y1
            X2  Y2
            ...
        Coordinates are in fractions of chord (0.0 to 1.0).

        Args:
            dat_path: Full path to the .dat file
            airfoil_name: Pre-defined airfoil name to auto-download
                         ("e398", "sg6042", "naca2410")
            chord_mm: Desired chord length in mm.
                     If None, defaults to chord from sketch context.
            plane: Target plane name. Use "Front", "Top", "Right" for
                   standard planes, or exact name for reference planes.
                   If empty and a sketch is already active, imports into
                   the active sketch. Defaults to "Right" for BWB wing root.
            unit: Unit for chord length

        Returns:
            Result dictionary

        Example:
            import_airfoil_dat("C:/airfoils/e398.dat", chord_mm=167, plane="Right")
            import_airfoil_dat(airfoil_name="e398", chord_mm=167, plane="Right")
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            unit_str = unit or self._units.default_unit.value

            # Step 1: Resolve DAT file path
            if not dat_path and airfoil_name:
                # Look in common locations
                search_paths = [
                    os.path.join(os.path.dirname(__file__), "..", "..", "airfoils",
                                f"{airfoil_name}.dat"),
                    os.path.join(os.path.expanduser("~"), "Downloads",
                                f"{airfoil_name}.dat"),
                    f"C:/airfoils/{airfoil_name}.dat",
                ]
                for path in search_paths:
                    if os.path.exists(path):
                        dat_path = path
                        break

                if not dat_path:
                    return self._result(False,
                        f"DAT file not found for '{airfoil_name}'. "
                        f"Download from UIUC database and provide full path.\n"
                        f"Sources: {self.AIRFOIL_SOURCES.get(airfoil_name, 'N/A')}",
                        SwErrors.swFileNotFoundError)

            if not dat_path or not os.path.exists(dat_path):
                return self._result(False,
                    f"DAT file not found: {dat_path}",
                    SwErrors.swFileNotFoundError)

            # Step 2: Parse DAT file
            try:
                with open(dat_path, 'r', encoding='utf-8', errors='ignore') as f:
                    lines = f.readlines()
            except Exception as e:
                return self._result(False,
                    f"Failed to read DAT file: {e}",
                    SwErrors.swFileLoadError)

            # Parse coordinates
            points = []
            header = ""
            for line in lines:
                line = line.strip()
                if not line or line.startswith('#'):
                    continue
                parts = line.split()
                if len(parts) >= 2:
                    try:
                        x = float(parts[0])
                        y = float(parts[1])
                        points.append((x, y))
                    except ValueError:
                        # Probably the header line (airfoil name)
                        if not points and not header:
                            header = line
                        continue

            if len(points) < 10:
                return self._result(False,
                    f"DAT file has only {len(points)} points. Invalid or corrupt file.",
                    SwErrors.swInvalidInput)

            logger.info(f"Parsed {len(points)} points from {dat_path} ({header})")

            # Step 3: Scale to chord length if specified
            chord_scale = 1.0
            if chord_mm is not None:
                chord_m = self._units.to_meters(chord_mm, unit)
                chord_scale = chord_m
            else:
                # Use 1 meter = 1000mm default
                chord_scale = self._units.to_meters(1000.0, unit)

            # Scale and shift (airfoil DAT coords are 0-1 in X, -0.5 to 0.5 in Y typically)
            scaled_points = []
            for x, y in points:
                scaled_points.append((
                    (x - 0.5) * chord_scale,  # Center X around origin
                    y * chord_scale,           # Scale Y
                    0.0                        # Z = 0 (2D sketch)
                ))

            # Step 4: Ensure a sketch is active on the target plane
            # Determine target plane: explicit plane > active sketch > "Right" (BWB default)
            sketch_was_open = False
            try:
                active_sketch = doc.SketchManager.ActiveSketch
                sketch_was_open = active_sketch is not None
            except:
                pass

            if not sketch_was_open:
                # Select target plane
                target_plane = None
                if plane:
                    # Try as standard plane short name first
                    target_plane = SwPlanes.get(plane)
                    if target_plane == SwPlanes.FRONT and plane.lower() not in ("front",):
                        # SwPlanes.get returned default (Front) — use plane name directly
                        # (it could be a custom reference plane name like "基准面1")
                        target_plane = plane
                else:
                    # Default: Right plane (symmetry plane for BWB wing root)
                    target_plane = SwPlanes.RIGHT

                empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
                selected = doc.Extension.SelectByID2(
                    target_plane, "PLANE", 0, 0, 0, False, 0, empty_callout, 0
                )
                if not selected:
                    return self._result(False,
                        f"Could not select plane: {target_plane}",
                        SwErrors.swSelectionError)
                doc.InsertSketch2(True)

            # Step 5: Draw airfoil curve
            # Method 1: CreateSpline3 (SW 2018+, 9 params) — most reliable
            #   CreateSpline3(pointArray, useConstraint2, startTanX, startTanY, startTanZ,
            #                  endTanX, endTanY, endTanZ, simplifyOption)
            spline = None
            method_used = ""

            try:
                # Build flat point array [x1,y1,z1, x2,y2,z2, ...]
                flat = []
                for p in scaled_points:
                    flat.extend([p[0], p[1], 0.0])
                spline = doc.SketchManager.CreateSpline3(
                    flat,     # pointArray
                    False,    # useConstraint2
                    0.0,      # startTangentX (ignored when useConstraint2=False)
                    0.0,      # startTangentY
                    0.0,      # startTangentZ
                    0.0,      # endTangentX
                    0.0,      # endTangentY
                    0.0,      # endTangentZ
                    0         # simplifyOption
                )
                if spline:
                    method_used = "CreateSpline3"
            except Exception as e:
                logger.debug(f"CreateSpline3 failed: {e}")

            # Method 2: CreateSpline2 with Python list (SW 2014+)
            if spline is None:
                try:
                    flat = []
                    for p in scaled_points:
                        flat.extend([p[0], p[1], 0.0])
                    spline = doc.SketchManager.CreateSpline2(flat, 0)
                    if spline:
                        method_used = "CreateSpline2"
                except Exception as e:
                    logger.debug(f"CreateSpline2 failed: {e}")

            # Method 3: Line segments (fallback — works on all SW versions)
            if spline is None:
                try:
                    for i in range(len(scaled_points) - 1):
                        p1 = scaled_points[i]
                        p2 = scaled_points[i + 1]
                        doc.SketchManager.CreateLine(p1[0], p1[1], 0, p2[0], p2[1], 0)
                    method_used = "CreateLine_chain"
                    spline = True  # Mark as ok
                except Exception as e:
                    logger.debug(f"CreateLine chain failed: {e}")

            if spline is None:
                return self._result(False,
                    "Failed to create airfoil curve. "
                    "Try a simpler DAT file or reduce point count.",
                    SwErrors.swSketchError)

            # Step 6: Draw chord line to close the airfoil
            if scaled_points:
                first = scaled_points[0]
                last = scaled_points[-1]
                try:
                    doc.SketchManager.CreateLine(first[0], first[1], 0,
                                                last[0], last[1], 0)
                except:
                    pass  # Closing line is optional

            return self._result(True,
                f"Airfoil imported: {len(points)} points, "
                f"chord={self._units.from_meters(chord_scale, unit):.0f}{unit_str} "
                f"[{method_used}]",
                SwErrors.swSuccess,
                {
                    "point_count": len(points),
                    "chord_display": self._units.from_meters(chord_scale, unit),
                    "chord_unit": unit_str,
                    "airfoil_name": header or os.path.basename(dat_path),
                    "api_method": method_used,
                })

        except Exception as e:
            logger.error(f"Import airfoil error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Import error: {e}", SwErrors.swUnknownError)

    # ========================================================================
    # Import Airfoil from URL
    # ========================================================================

    def download_airfoil(self, airfoil_code: str = "e398") -> Dict:
        """
        Attempt to download an airfoil DAT file from UIUC database.

        Args:
            airfoil_code: Airfoil code ("e398", "sg6042", "naca2410")

        Returns:
            Result dictionary with local path to downloaded file
        """
        try:
            import urllib.request

            if airfoil_code.lower() not in self.AIRFOIL_SOURCES:
                return self._result(False,
                    f"Unknown airfoil code: {airfoil_code}. "
                    f"Known codes: {list(self.AIRFOIL_SOURCES.keys())}. "
                    f"Provide a full URL or local DAT path instead.",
                    SwErrors.swInvalidInput)

            url = self.AIRFOIL_SOURCES[airfoil_code.lower()]

            # Download to airfoils directory
            airfoil_dir = os.path.join(os.path.dirname(__file__), "..", "..", "airfoils")
            os.makedirs(airfoil_dir, exist_ok=True)

            dest_path = os.path.join(airfoil_dir, f"{airfoil_code.lower()}.dat")

            logger.info(f"Downloading {url} → {dest_path}")
            urllib.request.urlretrieve(url, dest_path)

            return self._result(True,
                f"Downloaded {airfoil_code} to {dest_path}",
                SwErrors.swSuccess,
                {"local_path": dest_path, "url": url})

        except Exception as e:
            logger.error(f"Download airfoil error: {e}")
            return self._result(False,
                f"Download failed: {e}. Download manually from "
                f"https://m-selig.ae.illinois.edu/ads/coord_database.html "
                f"and use import_airfoil_dat with the local path.",
                SwErrors.swFileNotFoundError)

    # ========================================================================
    # Browser-based Airfoil Download (for when HTTP is blocked)
    # ========================================================================

    def download_airfoil_via_browser(self,
                                      airfoil_code: str = "",
                                      save_dir: str = "") -> Dict:
        """
        Download airfoil data by saving browser-fetched content.

        This method is designed to work with the Playwright browser MCP.
        The workflow is:
        1. Use browser MCP to navigate to UIUC URL and get page content
        2. Call this method with the raw content to save as DAT and XYZ files

        Alternatively, use this to save coordinates that were manually obtained.

        Args:
            airfoil_code: Airfoil code (e.g. "ag35", "e398")
            save_dir: Directory to save files (default: package airfoils/ dir)

        Returns:
            Result dict with file paths
        """
        try:
            if not airfoil_code:
                return self._result(False,
                    "airfoil_code is required",
                    SwErrors.swInvalidInput)

            if not save_dir:
                save_dir = os.path.join(os.path.dirname(__file__),
                                        "..", "..", "airfoils")
            os.makedirs(save_dir, exist_ok=True)

            # Check if file already exists
            dat_path = os.path.join(save_dir, f"{airfoil_code.lower()}.dat")
            if os.path.exists(dat_path):
                return self._result(True,
                    f"Airfoil {airfoil_code} already exists at {dat_path}. "
                    f"Use import_airfoil_dat to import it.",
                    SwErrors.swSuccess,
                    {"local_path": dat_path, "already_exists": True})

            # Build URL for reference
            url = f"https://m-selig.ae.illinois.edu/ads/coord/{airfoil_code.lower()}.dat"

            return self._result(False,
                f"Airfoil {airfoil_code} not found locally. "
                f"Use the browser MCP to navigate to: {url}\n"
                f"Then copy the coordinate data and save it to: {dat_path}\n"
                f"Or provide coordinates via import_curve_xyz with points parameter.",
                SwErrors.swFileNotFoundError,
                {"expected_path": dat_path, "source_url": url})

        except Exception as e:
            logger.error(f"download_airfoil_via_browser error: {e}")
            return self._result(False, f"Error: {e}", SwErrors.swUnknownError)

    def save_airfoil_xyz(self,
                          airfoil_code: str = "",
                          dat_path: str = "",
                          chord_mm: float = 250.0,
                          save_dir: str = "",
                          unit: str = "mm") -> Dict:
        """
        Convert an airfoil DAT file to XYZ format for smooth curve import.
        Creates a .xyz file that can be used with import_curve_xyz.

        Args:
            airfoil_code: Airfoil name for the file
            dat_path: Path to existing DAT file
            chord_mm: Chord length in mm for scaling
            save_dir: Where to save the XYZ file
            unit: Unit for coordinates

        Returns:
            Result with XYZ file path
        """
        try:
            if not dat_path or not os.path.exists(dat_path):
                return self._result(False,
                    f"DAT file not found: {dat_path}",
                    SwErrors.swFileNotFoundError)

            # Parse DAT file
            with open(dat_path, 'r') as f:
                lines = f.readlines()

            coords = []
            for line in lines:
                parts = line.strip().split()
                if len(parts) >= 2:
                    try:
                        x = float(parts[0])
                        y = float(parts[1])
                        coords.append((x, y))
                    except ValueError:
                        continue

            if not coords:
                return self._result(False,
                    "No valid coordinates found in DAT file",
                    SwErrors.swFileError)

            # Scale and center
            chord_m = self._units.to_meters(chord_mm, unit)
            scaled = [((x - 0.5) * chord_m, y * chord_m, 0.0) for x, y in coords]

            # Save XYZ file
            if not save_dir:
                save_dir = os.path.dirname(dat_path)
            os.makedirs(save_dir, exist_ok=True)

            xyz_name = f"{airfoil_code.lower()}_chord{int(chord_mm)}mm.xyz"
            xyz_path = os.path.join(save_dir, xyz_name)

            with open(xyz_path, 'w') as f:
                f.write("# Airfoil XYZ coordinates\n")
                f.write(f"# Source: {os.path.basename(dat_path)}\n")
                f.write(f"# Chord: {chord_mm}mm\n")
                f.write(f"# Points: {len(scaled)}\n")
                f.write("X Y Z\n")
                for x, y, z in scaled:
                    f.write(f"{x:.6f} {y:.6f} {z:.6f}\n")

            return self._result(True,
                f"XYZ file saved: {xyz_path} ({len(scaled)} points, "
                f"chord={chord_mm}mm)",
                SwErrors.swSuccess,
                {"xyz_path": xyz_path, "point_count": len(scaled),
                 "chord_mm": chord_mm})

        except Exception as e:
            logger.error(f"save_airfoil_xyz error: {e}")
            return self._result(False, f"Error: {e}", SwErrors.swUnknownError)
