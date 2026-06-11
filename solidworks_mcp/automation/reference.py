"""
SolidWorks Reference Geometry
-----------------------------
Create reference planes, axes, and coordinate systems.

Part of the enhanced MCP toolset for BWB aircraft modeling.
"""

import math
import logging
import traceback
from typing import Optional, Dict

import win32com.client
import pythoncom

from ..constants import SwErrors, SwPlanes

logger = logging.getLogger(__name__)


class ReferenceGeometryOperations:
    """
    Mixin class for reference geometry operations.

    Requires parent class to have:
    - get_active_doc(): Document access
    - _result(): Result factory
    - _units: UnitConverter instance
    """

    # ========================================================================
    # Create Reference Plane
    # ========================================================================

    def create_reference_plane(self,
                               plane_type: str = "offset",
                               reference: str = "Right",
                               distance: float = 100.0,
                               angle_deg: float = 0.0,
                               point_x: float = 0.0,
                               point_y: float = 0.0,
                               point_z: float = 0.0,
                               unit: str = None) -> Dict:
        """
        Create a reference plane.
        Essential for BWB: create offset planes at different span positions
        for multi-section airfoil lofting.

        Types:
        - "offset": Offset from an existing plane (use distance)
        - "angle": At angle to an existing plane (use angle_deg)
        - "parallel": Parallel to plane through a point (use point_x/y/z)
        - "three_point": Through three points

        Args:
            plane_type: "offset", "angle", "parallel", "three_point"
            reference: Reference plane name ("Front", "Top", "Right")
            distance: Offset distance (for "offset" type)
            angle_deg: Angle in degrees (for "angle" type)
            point_x, point_y, point_z: Point coordinates
            unit: Unit for distance and coordinates

        Returns:
            Result dictionary

        Example:
            # Create planes at BWB span stations
            create_reference_plane("offset", "Right", 100)   # Mid wing
            create_reference_plane("offset", "Right", 250)   # Outer wing
            create_reference_plane("offset", "Right", 300)   # Wing tip
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            unit_str = unit or self._units.default_unit.value

            distance_m = self._units.to_meters(distance, unit)
            px_m = self._units.to_meters(point_x, unit)
            py_m = self._units.to_meters(point_y, unit)
            pz_m = self._units.to_meters(point_z, unit)

            ref_plane = SwPlanes.get(reference)

            doc.ClearSelection2(True)
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            # Select reference plane
            selected = doc.Extension.SelectByID2(ref_plane, "PLANE", 0, 0, 0,
                                                 False, 0, empty_callout, 0)
            if not selected:
                return self._result(False,
                    f"Could not select reference plane: {ref_plane}",
                    SwErrors.swSelectionError)

            plane_feat = None
            method_used = ""

            if plane_type == "offset":
                # Create offset plane
                try:
                    plane_feat = doc.FeatureManager.InsertRefPlane(
                        8,     # swRefPlaneType_Offset
                        distance_m,
                        0, 0, 0, 0
                    )
                    if plane_feat:
                        method_used = "InsertRefPlane_Offset"
                except Exception as e:
                    logger.debug(f"InsertRefPlane offset failed: {e}")

            elif plane_type == "angle":
                angle_rad = math.radians(angle_deg)
                try:
                    plane_feat = doc.FeatureManager.InsertRefPlane(
                        4,     # swRefPlaneType_Angle
                        angle_rad,
                        0, 0, 0, 0
                    )
                    if plane_feat:
                        method_used = "InsertRefPlane_Angle"
                except Exception as e:
                    logger.debug(f"InsertRefPlane angle failed: {e}")

            elif plane_type == "parallel":
                # Parallel plane through point - first select reference, then point
                try:
                    # Select the point
                    doc.Extension.SelectByID2("", "VERTEX",
                                             px_m, py_m, pz_m,
                                             True, 0, empty_callout, 0)
                    plane_feat = doc.FeatureManager.InsertRefPlane(
                        8,     # Offset type with zero = parallel through point
                        0.0,
                        0, 0, 0, 0
                    )
                    if plane_feat:
                        method_used = "InsertRefPlane_Parallel"
                except Exception as e:
                    logger.debug(f"InsertRefPlane parallel failed: {e}")

            elif plane_type == "three_point":
                # Select three vertices/points
                try:
                    # First point
                    doc.Extension.SelectByID2("", "VERTEX",
                                             px_m, py_m, pz_m,
                                             False, 0, empty_callout, 0)
                    # Second point (100mm offset in X)
                    doc.Extension.SelectByID2("", "VERTEX",
                                             px_m + 0.1, py_m, pz_m,
                                             True, 0, empty_callout, 0)
                    # Third point (100mm offset in Y)
                    doc.Extension.SelectByID2("", "VERTEX",
                                             px_m, py_m + 0.1, pz_m,
                                             True, 0, empty_callout, 0)

                    plane_feat = doc.FeatureManager.InsertRefPlane(
                        8, 0.0, 0, 0, 0, 0
                    )
                    if plane_feat:
                        method_used = "InsertRefPlane_3Point"
                except Exception as e:
                    logger.debug(f"InsertRefPlane 3-point failed: {e}")

            else:
                return self._result(False,
                    f"Unknown plane type: {plane_type}. "
                    f"Use: offset, angle, parallel, three_point",
                    SwErrors.swInvalidInput)

            if plane_feat is None:
                return self._result(False,
                    f"Reference plane creation failed ({plane_type}). "
                    f"Try a different plane type or parameters.",
                    SwErrors.swFeatureError)

            # Get the name of the new plane
            plane_name = "Plane?"
            try:
                plane_name = plane_feat.Name
            except:
                pass

            return self._result(True,
                f"Reference plane '{plane_name}': {plane_type} from {reference} "
                f"(dist={distance}{unit_str}) [{method_used}]",
                SwErrors.swSuccess,
                {"plane_name": plane_name, "type": plane_type,
                 "reference": reference, "distance": distance,
                 "unit": unit_str, "api_method": method_used})

        except Exception as e:
            logger.error(f"Create reference plane error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swFeatureError)

    # ========================================================================
    # Create Axis
    # ========================================================================

    def create_axis(self,
                    axis_type: str = "plane_intersection",
                    plane1: str = "Front",
                    plane2: str = "Right",
                    unit: str = None) -> Dict:
        """
        Create a reference axis.

        Args:
            axis_type: "plane_intersection", "line_edge", "point_plane"
            plane1: First reference plane
            plane2: Second reference plane (for intersection)
            unit: Unit

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            p1_name = SwPlanes.get(plane1)
            p2_name = SwPlanes.get(plane2)

            doc.ClearSelection2(True)
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            # Select two planes
            doc.Extension.SelectByID2(p1_name, "PLANE", 0, 0, 0,
                                     False, 0, empty_callout, 0)
            doc.Extension.SelectByID2(p2_name, "PLANE", 0, 0, 0,
                                     True, 0, empty_callout, 0)

            axis_feat = None
            try:
                axis_feat = doc.FeatureManager.InsertAxis2(True)
            except Exception as e:
                logger.debug(f"InsertAxis2 failed: {e}")

            if axis_feat is None:
                return self._result(False,
                    f"Axis creation failed. Selected: {p1_name} & {p2_name}",
                    SwErrors.swFeatureError)

            axis_name = "Axis?"
            try:
                axis_name = axis_feat.Name
            except:
                pass

            return self._result(True,
                f"Reference axis '{axis_name}': {p1_name} ∩ {p2_name}",
                SwErrors.swSuccess,
                {"axis_name": axis_name, "plane1": p1_name, "plane2": p2_name})

        except Exception as e:
            logger.error(f"Create axis error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swFeatureError)
