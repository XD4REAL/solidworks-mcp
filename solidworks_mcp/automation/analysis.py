"""
SolidWorks Analysis Tools
-------------------------
Mass properties, measurement, and model inspection.

Part of the enhanced MCP toolset for BWB aircraft modeling.
"""

import logging
import traceback
from typing import Optional, Dict, List

import win32com.client
import pythoncom

from ..constants import SwErrors

logger = logging.getLogger(__name__)


class AnalysisOperations:
    """
    Mixin class for analysis and measurement operations.

    Requires parent class to have:
    - get_active_doc(): Document access
    - _result(): Result factory
    - _units: UnitConverter instance
    """

    # ========================================================================
    # Mass Properties
    # ========================================================================

    def get_mass_properties(self, unit: str = None) -> Dict:
        """
        Get mass properties of the active part/assembly.
        For BWB: verify structural weight targets (120g structure, 280g AUW).

        Args:
            unit: Display unit for dimensions (uses default if None)

        Returns:
            Result dictionary with:
            - volume (m³)
            - surface_area (m²)
            - mass (kg, if material assigned)
            - center_of_mass (x, y, z in display units)
            - moments_of_inertia
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            unit_str = unit or self._units.default_unit.value

            mass_props = None
            method_used = ""

            # Try newer API first
            try:
                mass_props = doc.Extension.CreateMassProperty()
                if mass_props:
                    method_used = "CreateMassProperty"
            except:
                pass

            # Fallback
            if mass_props is None:
                try:
                    mass_props = doc.GetMassProperties(0)
                    if mass_props:
                        method_used = "GetMassProperties"
                except:
                    pass

            if mass_props is None:
                return self._result(False,
                    "Could not compute mass properties. Ensure model is a solid body.",
                    SwErrors.swUnknownError)

            # Extract properties
            volume_m3 = 0
            surface_area_m2 = 0
            mass_kg = 0
            com = [0, 0, 0]
            moi = {}

            try:
                volume_m3 = mass_props.Volume
            except:
                pass

            try:
                surface_area_m2 = mass_props.SurfaceArea
            except:
                pass

            try:
                mass_kg = mass_props.Mass
            except:
                pass

            try:
                com = [
                    mass_props.CenterOfMassX,
                    mass_props.CenterOfMassY,
                    mass_props.CenterOfMassZ,
                ]
            except:
                pass

            # Convert to display units
            volume_display = volume_m3 * 1e9  # m³ → mm³
            area_display = self._units.from_meters(self._units.from_meters(surface_area_m2, "m"))
            mass_display_g = mass_kg * 1000  # kg → g
            com_display = [self._units.from_meters(v, unit) for v in com]

            # Format for BWB-style weight reporting
            weight_report = ""
            if mass_display_g > 0:
                weight_report = (f"Mass: {mass_display_g:.1f}g, "
                               f"Volume: {volume_display:.0f}mm³, "
                               f"Surface: {area_display:.0f}mm²")

            return self._result(True,
                f"Mass Properties [{method_used}]: " + weight_report,
                SwErrors.swSuccess,
                {
                    "volume_m3": volume_m3,
                    "volume_mm3": volume_display,
                    "surface_area_m2": surface_area_m2,
                    "mass_kg": mass_kg,
                    "mass_g": mass_display_g,
                    "center_of_mass_m": com,
                    "center_of_mass_display": com_display,
                    "display_unit": unit_str,
                })

        except Exception as e:
            logger.error(f"Mass properties error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swUnknownError)

    # ========================================================================
    # Measure Distance
    # ========================================================================

    def measure_distance(self,
                         x1: float = 0, y1: float = 0, z1: float = 0,
                         x2: float = 0, y2: float = 0, z2: float = 100,
                         entity1_name: str = "",
                         entity2_name: str = "",
                         entity1_type: str = "VERTEX",
                         entity2_type: str = "VERTEX",
                         unit: str = None) -> Dict:
        """
        Measure distance between two points or entities.
        For BWB: verify wingspan (600mm), chord lengths, equipment bay dimensions.

        Two modes:
        1. By coordinates: provide (x1,y1,z1) and (x2,y2,z2)
        2. By entities: provide entity1_name/type and entity2_name/type

        Args:
            x1,y1,z1: First point coordinates
            x2,y2,z2: Second point coordinates
            entity1_name: Name of first entity (overrides coordinates)
            entity2_name: Name of second entity (overrides coordinates)
            entity1_type: "VERTEX", "EDGE", "FACE", "PLANE"
            entity2_type: Entity type for second
            unit: Display unit

        Returns:
            Result dictionary with delta_x, delta_y, delta_z, total_distance
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            unit_str = unit or self._units.default_unit.value

            # Convert coordinates to meters
            x1_m = self._units.to_meters(x1, unit)
            y1_m = self._units.to_meters(y1, unit)
            z1_m = self._units.to_meters(z1, unit)
            x2_m = self._units.to_meters(x2, unit)
            y2_m = self._units.to_meters(y2, unit)
            z2_m = self._units.to_meters(z2, unit)

            doc.ClearSelection2(True)
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            # Mode 1: Select entities by name
            if entity1_name:
                doc.Extension.SelectByID2(entity1_name, entity1_type,
                                         x1_m, y1_m, z1_m,
                                         False, 0, empty_callout, 0)
            if entity2_name:
                doc.Extension.SelectByID2(entity2_name, entity2_type,
                                         x2_m, y2_m, z2_m,
                                         True, 0, empty_callout, 0)

            # Get measurement
            delta_x = x2_m - x1_m
            delta_y = y2_m - y1_m
            delta_z = z2_m - z1_m

            import math
            total_distance_m = math.sqrt(delta_x**2 + delta_y**2 + delta_z**2)

            # Try SW measurement tool for more accuracy if entities selected
            if entity1_name and entity2_name:
                try:
                    measure = doc.Extension.GetMeasurementsCount()
                    if measure > 0:
                        total_distance_m = doc.Extension.GetMeasurements(0)
                except:
                    pass

            # Convert to display units
            dx_display = self._units.from_meters(delta_x, unit)
            dy_display = self._units.from_meters(delta_y, unit)
            dz_display = self._units.from_meters(delta_z, unit)
            total_display = self._units.from_meters(total_distance_m, unit)

            return self._result(True,
                f"Distance: {total_display:.2f}{unit_str} "
                f"(Δx={dx_display:.2f}, Δy={dy_display:.2f}, Δz={dz_display:.2f})",
                SwErrors.swSuccess,
                {
                    "delta_x": dx_display,
                    "delta_y": dy_display,
                    "delta_z": dz_display,
                    "total_distance": total_display,
                    "total_distance_m": total_distance_m,
                    "unit": unit_str,
                })

        except Exception as e:
            logger.error(f"Measure distance error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swUnknownError)

    # ========================================================================
    # Get Bounding Box
    # ========================================================================

    def get_bounding_box(self, unit: str = None) -> Dict:
        """
        Get the 3D bounding box of the model.
        For BWB: verify model fits within 220×220mm print bed.

        Args:
            unit: Display unit

        Returns:
            Result dictionary with width(X), height(Y), depth(Z)
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            unit_str = unit or self._units.default_unit.value

            # Try to get bounding box
            bbox = None
            try:
                bbox = doc.Extension.GetBoundingBox2(0, False, 0, 0)
            except:
                try:
                    bbox = doc.GetBoundingBox(0, False)
                except:
                    pass

            if bbox is None:
                # Fallback: use mass properties center + estimate
                return self._result(False,
                    "Could not compute bounding box. Use get_mass_properties instead.",
                    SwErrors.swUnknownError)

            # Extract dimensions
            try:
                x_min, y_min, z_min = bbox[0], bbox[1], bbox[2]
                x_max, y_max, z_max = bbox[3], bbox[4], bbox[5]
            except:
                x_min = y_min = z_min = x_max = y_max = z_max = 0

            width_m = x_max - x_min
            height_m = y_max - y_min
            depth_m = z_max - z_min

            width_display = self._units.from_meters(width_m, unit)
            height_display = self._units.from_meters(height_m, unit)
            depth_display = self._units.from_meters(depth_m, unit)

            # Check print bed compatibility (220mm standard)
            max_dim_mm = max(width_display, height_display, depth_display)
            print_check = "✅ Fits 220mm bed" if max_dim_mm <= 220 else \
                         f"⚠️ Exceeds 220mm bed (max={max_dim_mm:.0f}mm)"

            return self._result(True,
                f"Bounding Box: {width_display:.0f}×{height_display:.0f}×{depth_display:.0f} "
                f"{unit_str} [X×Y×Z] — {print_check}",
                SwErrors.swSuccess,
                {
                    "width": width_display,
                    "height": height_display,
                    "depth": depth_display,
                    "max_dimension": max_dim_mm,
                    "print_bed_compatible": max_dim_mm <= 220,
                    "unit": unit_str,
                })

        except Exception as e:
            logger.error(f"Bounding box error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swUnknownError)
