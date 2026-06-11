"""
SolidWorks Advanced Sketch Operations
--------------------------------------
Advanced 2D sketch tools: splines, dimensions, sketch transforms.

Part of the enhanced MCP toolset for BWB aircraft modeling.
"""

import math
import logging
import traceback
from typing import Optional, Dict, List, Tuple

import win32com.client
import pythoncom

from ..constants import SwErrors

logger = logging.getLogger(__name__)


class SketchAdvancedOperations:
    """
    Mixin class for advanced sketch operations.

    Requires parent class to have:
    - get_active_doc(): Document access
    - _result(): Result factory
    - _units: UnitConverter instance
    """

    # ========================================================================
    # Spline Drawing
    # ========================================================================

    def draw_spline(self, points: List[Tuple[float, float]] = None,
                    unit: str = None) -> Dict:
        """
        Draw a spline curve through a list of points.
        Essential for W-shaped trailing edges and smooth transitions.

        Args:
            points: List of (x, y) tuples defining the spline path.
                    Example: [(0,0), (10,5), (20,-3), (30,0)]
            unit: Unit for coordinates (uses default if None)

        Returns:
            Result dictionary

        Example:
            # W-shaped trailing edge
            draw_spline([(-50,0), (-30,10), (0,-5), (30,10), (50,0)])
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            if points is None:
                points = [(0, 0), (50, 10), (100, 0)]

            if len(points) < 2:
                return self._result(False, "Need at least 2 points for a spline",
                                  SwErrors.swInvalidInput)

            unit_str = unit or self._units.default_unit.value

            # Convert points to meters
            pts_m = [(self._units.to_meters(x, unit), self._units.to_meters(y, unit))
                     for x, y in points]

            # Build point arrays for COM
            point_count = len(pts_m)
            x_array = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                                              [x for x, y in pts_m])
            y_array = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                                              [y for x, y in pts_m])
            z_array = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                                              [0.0] * point_count)

            # Create spline
            spline = doc.SketchManager.CreateSpline(point_count, x_array, y_array, z_array)

            if spline is None:
                return self._result(False, "Spline creation failed - ensure sketch is active",
                                  SwErrors.swSketchError)

            return self._result(True,
                f"Spline created with {point_count} points ({unit_str})",
                SwErrors.swSuccess,
                {"point_count": point_count, "unit": unit_str})

        except Exception as e:
            logger.error(f"Draw spline error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    # ========================================================================
    # Dimension Tools
    # ========================================================================

    def add_dimension(self, entity_type: str = "distance",
                      x1: float = -50, y1: float = 0,
                      x2: float = 50, y2: float = 0,
                      text_x: float = 0, text_y: float = 20,
                      value: float = None,
                      unit: str = None) -> Dict:
        """
        Add a dimension to the active sketch.
        For SW 2024, uses AddDimension2 with proper VARIANT parameters.

        Args:
            entity_type: Type of dimension - "distance", "diameter", "radius", "angle"
            x1, y1: First reference point
            x2, y2: Second reference point
            text_x, text_y: Dimension text position
            value: Specific dimension value (None = driven by geometry)
            unit: Unit for coordinates

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            unit_str = unit or self._units.default_unit.value

            # Convert to meters
            x1_m = self._units.to_meters(x1, unit)
            y1_m = self._units.to_meters(y1, unit)
            x2_m = self._units.to_meters(x2, unit)
            y2_m = self._units.to_meters(y2, unit)
            tx_m = self._units.to_meters(text_x, unit)
            ty_m = self._units.to_meters(text_y, unit)

            # Try AddDimension2 - the most reliable across SW versions
            dim = None
            method_used = ""

            try:
                dim = doc.AddDimension2(x1_m, y1_m, 0, x2_m, y2_m, 0, tx_m, ty_m, 0)
                if dim:
                    method_used = "AddDimension2"
            except Exception as e:
                logger.debug(f"AddDimension2 failed: {e}")

            if dim is None:
                try:
                    # Older API
                    dim = doc.AddDimension(x1_m, y1_m, 0, x2_m, y2_m, 0)
                    if dim:
                        method_used = "AddDimension"
                except Exception as e:
                    logger.debug(f"AddDimension failed: {e}")

            if dim is None:
                return self._result(False,
                    "Dimension creation failed. Ensure sketch is active and points are valid.",
                    SwErrors.swSketchError)

            # Set specific value if requested
            if value is not None:
                try:
                    dim_value_m = self._units.to_meters(value, unit)
                    dim.SystemValue = dim_value_m
                except Exception as e:
                    logger.debug(f"Could not set dimension value: {e}")

            return self._result(True,
                f"Dimension added ({entity_type}) [{method_used}]",
                SwErrors.swSuccess,
                {"type": entity_type, "unit": unit_str,
                 "value": value, "api_method": method_used})

        except Exception as e:
            logger.error(f"Add dimension error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def add_relation(self, relation_type: str = "horizontal",
                     entity1_name: str = "", entity2_name: str = "") -> Dict:
        """
        Add geometric relations (constraints) to sketch entities.

        Args:
            relation_type: One of "horizontal", "vertical", "parallel",
                          "perpendicular", "tangent", "concentric", "coincident",
                          "equal", "fix", "midpoint", "collinear"
            entity1_name: First entity (leave empty to use selected)
            entity2_name: Second entity (leave empty if relation needs only one)

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Map relation types to swConstraintType constants
            relation_map = {
                "horizontal": 1,
                "vertical": 2,
                "parallel": 3,
                "perpendicular": 4,
                "tangent": 5,
                "concentric": 6,
                "coincident": 7,
                "equal": 8,
                "fix": 9,
                "midpoint": 10,
                "collinear": 11,
            }

            if relation_type.lower() not in relation_map:
                return self._result(False,
                    f"Unknown relation type: {relation_type}. "
                    f"Valid: {list(relation_map.keys())}",
                    SwErrors.swInvalidInput)

            constraint_type = relation_map[relation_type.lower()]

            # If entity names provided, select them first
            if entity1_name:
                doc.ClearSelection2(True)
                empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
                doc.Extension.SelectByID2(entity1_name, "SKETCHSEGMENT", 0, 0, 0,
                                         False, 0, empty_callout, 0)
                if entity2_name:
                    doc.Extension.SelectByID2(entity2_name, "SKETCHSEGMENT", 0, 0, 0,
                                             True, 0, empty_callout, 0)

            # Add relation
            try:
                doc.SketchAddConstraints(constraint_type)
                return self._result(True,
                    f"Added '{relation_type}' relation",
                    SwErrors.swSuccess,
                    {"relation": relation_type, "constraint_id": constraint_type})
            except Exception as e:
                # Try alternative API
                doc.AddRelation(constraint_type)
                return self._result(True,
                    f"Added '{relation_type}' relation (AddRelation)",
                    SwErrors.swSuccess,
                    {"relation": relation_type})

        except Exception as e:
            logger.error(f"Add relation error: {e}\n{traceback.format_exc()}")
            return self._result(False,
                f"Relation error: {e}. Select entities first or provide entity names.",
                SwErrors.swSketchError)

    # ========================================================================
    # Sketch Transform
    # ========================================================================

    def rotate_sketch(self, angle_deg: float = -3,
                      center_x: float = 0, center_y: float = 0,
                      unit: str = None) -> Dict:
        """
        Rotate the active sketch around a point.
        Essential for wing twist (negative washout).

        For BWB: rotate wingtip airfoil -3° around leading edge to implement
        aerodynamic washout, ensuring root stalls before tip.

        Args:
            angle_deg: Rotation angle in degrees (negative = leading edge up / washout)
            center_x, center_y: Rotation pivot point
            unit: Unit for pivot coordinates

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            unit_str = unit or self._units.default_unit.value

            cx_m = self._units.to_meters(center_x, unit)
            cy_m = self._units.to_meters(center_y, unit)

            # Select all sketch entities
            doc.ClearSelection2(True)

            # Select the sketch itself
            try:
                active_sketch = doc.SketchManager.ActiveSketch
                if active_sketch is None:
                    return self._result(False,
                        "No active sketch. Create a sketch first.",
                        SwErrors.swSketchError)
            except:
                return self._result(False,
                    "Cannot access sketch. Ensure a sketch is active.",
                    SwErrors.swSketchError)

            # Method 1: Edit Sketch and rotate entities
            try:
                # Select all in sketch
                doc.Extension.SelectAll()

                # Create rotation transform
                angle_rad = math.radians(angle_deg)

                # Use SketchModifyTransform for rotation
                transform_data = [
                    math.cos(angle_rad), math.sin(angle_rad), 0,
                    -math.sin(angle_rad), math.cos(angle_rad), 0,
                    0, 0, 1,
                    cx_m, cy_m, 0,
                    1
                ]

                transform = win32com.client.VARIANT(
                    pythoncom.VT_ARRAY | pythoncom.VT_R8, transform_data)

                doc.SketchManager.SketchModifyTransform(transform)

                return self._result(True,
                    f"Sketch rotated {angle_deg}° around ({center_x}, {center_y}) {unit_str}",
                    SwErrors.swSuccess,
                    {"angle_deg": angle_deg, "pivot": {"x": center_x, "y": center_y}})

            except Exception as e:
                logger.debug(f"SketchModifyTransform failed: {e}")

            # Method 2: Simple approach - rotate via InsertSketch2 with transform
            try:
                angle_rad = math.radians(angle_deg)
                cos_a = math.cos(angle_rad)
                sin_a = math.sin(angle_rad)

                # Build rotation matrix
                rotation = [
                    cos_a, sin_a, 0, 0,
                    -sin_a, cos_a, 0, 0,
                    0, 0, 1, 0,
                    0, 0, 0, 1
                ]

                doc.InsertSketch2(True)
                doc.SketchModifyTransform(rotation)

                return self._result(True,
                    f"Sketch rotated {angle_deg}° (fallback method)",
                    SwErrors.swSuccess,
                    {"angle_deg": angle_deg})

            except Exception as e2:
                return self._result(False,
                    f"Rotation failed: {e2}. "
                    f"As fallback, recreate the sketch at the rotated angle.",
                    SwErrors.swSketchError)

        except Exception as e:
            logger.error(f"Rotate sketch error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)
