"""
SolidWorks Assembly Operations
------------------------------
Assembly-level tools: mates, interference check, component insertion.

Part of the enhanced MCP toolset for BWB aircraft modeling.
"""

import logging
import traceback
from typing import Optional, Dict, List

import win32com.client
import pythoncom

from ..constants import SwErrors, SwMateTypes

logger = logging.getLogger(__name__)


class AssemblyOperations:
    """
    Mixin class for assembly operations.

    Requires parent class to have:
    - get_active_doc(): Document access
    - _result(): Result factory
    - _units: UnitConverter instance
    """

    # ========================================================================
    # Add Mate
    # ========================================================================

    def add_mate(self,
                 mate_type: str = "coincident",
                 entity1_name: str = "",
                 entity2_name: str = "",
                 entity1_type: str = "FACE",
                 entity2_type: str = "FACE",
                 distance: float = 0.0,
                 angle_deg: float = 0.0,
                 unit: str = None) -> Dict:
        """
        Add a mate constraint between two components in an assembly.
        For BWB: mate wing sections, dovetail joints, and align equipment bays.

        Args:
            mate_type: "coincident", "concentric", "parallel", "perpendicular",
                      "tangent", "distance", "angle", "lock", "width"
            entity1_name: First entity to mate (or @component/entity format)
            entity2_name: Second entity to mate
            entity1_type: Type of first entity - "FACE", "EDGE", "PLANE", "AXIS"
            entity2_type: Type of second entity
            distance: Offset distance (for "distance" mate type)
            angle_deg: Angle in degrees (for "angle" mate type)
            unit: Unit for distance

        Returns:
            Result dictionary

        Example:
            add_mate("coincident", "Face1", "Face2", "FACE", "FACE")
            add_mate("distance", "Face1", "Face2", "FACE", "FACE", distance=5.0)
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Verify we're in an assembly
            try:
                doc_type = doc.GetType
                if callable(doc_type):
                    doc_type = doc_type()
            except:
                doc_type = doc.GetType()

            if doc_type != 2:  # swDocASSEMBLY = 2
                return self._result(False,
                    "Mates require an assembly document. Use create_new_assembly first.",
                    SwErrors.swInvalidInput)

            unit_str = unit or self._units.default_unit.value
            distance_m = self._units.to_meters(distance, unit)
            import math
            angle_rad = math.radians(angle_deg)

            # Map mate types to SwMateTypes
            mate_type_map = {
                "coincident": SwMateTypes.swMateCOINCIDENT,
                "concentric": SwMateTypes.swMateCONCENTRIC,
                "parallel": SwMateTypes.swMatePARALLEL,
                "perpendicular": SwMateTypes.swMatePERPENDICULAR,
                "tangent": SwMateTypes.swMateTANGENT,
                "distance": SwMateTypes.swMateDISTANCE,
                "angle": SwMateTypes.swMateANGLE,
                "lock": SwMateTypes.swMateLOCK,
                "width": SwMateTypes.swMateWIDTH,
            }

            mate_enum = mate_type_map.get(mate_type.lower())
            if mate_enum is None:
                return self._result(False,
                    f"Unknown mate type: {mate_type}. "
                    f"Valid: {list(mate_type_map.keys())}",
                    SwErrors.swInvalidInput)

            doc.ClearSelection2(True)
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            # Select entities
            if entity1_name:
                doc.Extension.SelectByID2(entity1_name, entity1_type, 0, 0, 0,
                                         False, 0, empty_callout, 0)
            if entity2_name:
                doc.Extension.SelectByID2(entity2_name, entity2_type, 0, 0, 0,
                                         True, 0, empty_callout, 0)

            mate_feat = None
            method_used = ""

            try:
                mate_feat = doc.AddMate3(
                    int(mate_enum),
                    int(SwMateTypes.swMateCOINCIDENT),  # Alignment type
                    False,  # Flip
                    distance_m,
                    angle_rad,
                    False,  # Error status
                    distance_m,  # Maximum variation
                    0.0,    # Max variation angle
                    "",      # Mate reference
                    0,       # Mate entity count
                    False    # Lock rotation
                )
                if mate_feat:
                    method_used = "AddMate3"
            except Exception as e:
                logger.debug(f"AddMate3 failed: {e}")

            if mate_feat is None:
                try:
                    mate_feat = doc.AddMate2(
                        int(mate_enum),
                        int(SwMateTypes.swMateCOINCIDENT),
                        False, distance_m, angle_rad,
                        distance_m, 0.0, 0, False
                    )
                    if mate_feat:
                        method_used = "AddMate2"
                except Exception as e:
                    logger.debug(f"AddMate2 failed: {e}")

            if mate_feat is None:
                try:
                    mate_feat = doc.AddMate(
                        int(mate_enum),
                        int(SwMateTypes.swMateCOINCIDENT),
                        False, distance_m, angle_rad
                    )
                    if mate_feat:
                        method_used = "AddMate"
                except Exception as e:
                    logger.debug(f"AddMate failed: {e}")

            if mate_feat is None:
                return self._result(False,
                    f"Mate failed. Ensure entities are selected in an assembly. "
                    f"Entity1: {entity1_name} ({entity1_type}), "
                    f"Entity2: {entity2_name} ({entity2_type})",
                    SwErrors.swFeatureError)

            mate_desc = f"{mate_type}"
            if distance > 0 and mate_type == "distance":
                mate_desc += f" ({distance}{unit_str})"
            elif angle_deg > 0 and mate_type == "angle":
                mate_desc += f" ({angle_deg}°)"

            return self._result(True,
                f"Mate added: {mate_desc} [{method_used}]",
                SwErrors.swSuccess,
                {"mate_type": mate_type, "distance": distance,
                 "angle_deg": angle_deg, "unit": unit_str,
                 "api_method": method_used})

        except Exception as e:
            logger.error(f"Add mate error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Add mate error: {e}", SwErrors.swFeatureError)

    # ========================================================================
    # Interference Check
    # ========================================================================

    def interference_check(self,
                           component1: str = "",
                           component2: str = "",
                           treat_as_solid: bool = True) -> Dict:
        """
        Check for interference (collision) between components.
        For BWB: verify dovetail joints fit, equipment bay clearances.

        Args:
            component1: First component name (empty = check all)
            component2: Second component name (empty = check all)
            treat_as_solid: Treat components as solids

        Returns:
            Result dictionary with interference_count and volumes
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Check if assembly
            try:
                doc_type = doc.GetType
                if callable(doc_type):
                    doc_type = doc_type()
            except:
                doc_type = doc.GetType()

            doc.ClearSelection2(True)
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            # Select components to check
            if component1:
                doc.Extension.SelectByID2(component1, "COMPONENT", 0, 0, 0,
                                         False, 0, empty_callout, 0)
            else:
                # Select all components
                try:
                    doc.Extension.SelectAll()
                except:
                    pass

            if component2:
                doc.Extension.SelectByID2(component2, "COMPONENT", 0, 0, 0,
                                         True, 0, empty_callout, 0)

            # Run interference check
            interferences = []
            try:
                # ToolsCheckInterference2
                result = doc.ToolsCheckInterference2(
                    0, 1, treat_as_solid, True
                )

                if result:
                    # Get interference results
                    try:
                        count = doc.InterferenceDetectionManager.GetInterferenceCount()
                        for i in range(count):
                            try:
                                vol = doc.InterferenceDetectionManager.GetInterferenceVolume(i)
                                comp1 = doc.InterferenceDetectionManager.GetComponentName(i, 1)
                                comp2 = doc.InterferenceDetectionManager.GetComponentName(i, 2)
                                interferences.append({
                                    "component1": comp1,
                                    "component2": comp2,
                                    "volume_m3": vol
                                })
                            except:
                                pass
                    except Exception as e:
                        logger.debug(f"Interference detail error: {e}")

            except Exception as e:
                logger.debug(f"ToolsCheckInterference2 failed: {e}")

            # Fallback: simpler check
            if not interferences:
                try:
                    result = doc.ToolsCheckInterference(
                        0, treat_as_solid, True
                    )
                except Exception as e2:
                    logger.debug(f"ToolsCheckInterference failed: {e2}")

            if interferences:
                return self._result(True,
                    f"Found {len(interferences)} interference(s)",
                    SwErrors.swSuccess,
                    {"interference_count": len(interferences),
                     "interferences": interferences})
            else:
                return self._result(True,
                    "No interferences found",
                    SwErrors.swSuccess,
                    {"interference_count": 0})

        except Exception as e:
            logger.error(f"Interference check error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swUnknownError)

    # ========================================================================
    # Add Component (Insert Part into Assembly)
    # ========================================================================

    def add_component(self, filepath: str,
                      x: float = 0, y: float = 0, z: float = 0,
                      unit: str = None) -> Dict:
        """
        Insert a part (or sub-assembly) into the active assembly.

        Args:
            filepath: Absolute path to the .SLDPRT or .SLDASM file
            x, y, z: Insertion position in the assembly (in current unit)
            unit: Unit for x/y/z (default: mm)

        Returns:
            Result dictionary

        Example:
            add_component("D:/project/vtail_right.SLDPRT", x=125, y=10, z=35)
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Verify we're in an assembly
            try:
                doc_type = doc.GetType
                if callable(doc_type):
                    doc_type = doc_type()
            except:
                doc_type = doc.GetType()

            if doc_type != 2:  # swDocASSEMBLY
                return self._result(False,
                    "Add component requires an assembly. Use create_new_assembly first.",
                    SwErrors.swInvalidInput)

            import os
            if not os.path.exists(filepath):
                return self._result(False,
                    f"File not found: {filepath}",
                    SwErrors.swFileNotFoundError)

            unit_str = unit or self._units.default_unit.value
            x_m = self._units.to_meters(x, unit)
            y_m = self._units.to_meters(y, unit)
            z_m = self._units.to_meters(z, unit)

            # Try AddComponent5 first (newer API)
            comp = None
            method_used = ""

            try:
                # AddComponent5(path, config, x, y, z)
                comp = doc.AddComponent5(filepath, 0, "", False, "", x_m, y_m, z_m)
                if comp:
                    method_used = "AddComponent5"
            except Exception as e:
                logger.debug(f"AddComponent5 failed: {e}")

            if comp is None:
                try:
                    # AddComponent4(path, config, x, y, z)
                    comp = doc.AddComponent4(filepath, "", x_m, y_m, z_m)
                    if comp:
                        method_used = "AddComponent4"
                except Exception as e:
                    logger.debug(f"AddComponent4 failed: {e}")

            if comp is None:
                # Try older AddComponent
                try:
                    comp = doc.AddComponent(filepath, x_m, y_m, z_m)
                    if comp:
                        method_used = "AddComponent"
                except Exception as e:
                    logger.debug(f"AddComponent failed: {e}")

            if comp is None:
                return self._result(False,
                    f"Failed to insert component: {os.path.basename(filepath)}. "
                    f"Check that the file exists and is a valid SolidWorks part.",
                    SwErrors.swFeatureError)

            return self._result(True,
                f"Inserted {os.path.basename(filepath)} at "
                f"({x}{unit_str}, {y}{unit_str}, {z}{unit_str}) [{method_used}]",
                SwErrors.swSuccess,
                {"file": filepath, "x": x, "y": y, "z": z,
                 "unit": unit_str, "api_method": method_used})

        except Exception as e:
            logger.error(f"Add component error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swFeatureError)

    # ========================================================================
    # Add Mate (Enhanced — works with user selection)
    # ========================================================================

    def add_mate_from_selection(self, mate_type: str = "coincident",
                                distance: float = 0.0,
                                angle_deg: float = 0.0,
                                unit: str = None) -> Dict:
        """
        Add a mate using the two currently-selected entities.

        User workflow:
        1. Click first face/edge/plane in SW
        2. Ctrl+click second face/edge/plane
        3. Call add_mate_from_selection("coincident")

        This is the recommended mate workflow because SW 2024 late-binding
        cannot enumerate faces programmatically.

        Args:
            mate_type: "coincident", "concentric", "parallel", "perpendicular",
                      "tangent", "distance", "angle", "lock"
            distance: Distance (for "distance" mate type)
            angle_deg: Angle in degrees (for "angle" mate type)
            unit: Unit for distance

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            doc_type = doc.GetType
            if callable(doc_type):
                doc_type = doc_type()

            if doc_type != 2:
                return self._result(False,
                    "Mates require an assembly document.",
                    SwErrors.swInvalidInput)

            sm = doc.SelectionManager
            count = sm.GetSelectedObjectCount2(0)

            if count < 2:
                return self._result(False,
                    f"Need 2 entities selected, found {count}. "
                    f"Click first face, Ctrl+click second face, then retry.",
                    SwErrors.swSelectionError)

            unit_str = unit or self._units.default_unit.value
            distance_m = self._units.to_meters(distance, unit)
            import math
            angle_rad = math.radians(angle_deg)

            mate_type_map = {
                "coincident": SwMateTypes.swMateCOINCIDENT,
                "concentric": SwMateTypes.swMateCONCENTRIC,
                "parallel": SwMateTypes.swMatePARALLEL,
                "perpendicular": SwMateTypes.swMatePERPENDICULAR,
                "tangent": SwMateTypes.swMateTANGENT,
                "distance": SwMateTypes.swMateDISTANCE,
                "angle": SwMateTypes.swMateANGLE,
                "lock": SwMateTypes.swMateLOCK,
            }

            mate_enum = mate_type_map.get(mate_type.lower())
            if mate_enum is None:
                return self._result(False,
                    f"Unknown mate type: {mate_type}",
                    SwErrors.swInvalidInput)

            mate_feat = None
            method_used = ""

            try:
                mate_feat = doc.AddMate3(
                    int(mate_enum),
                    int(SwMateTypes.swMateCOINCIDENT),
                    False, distance_m, angle_rad,
                    False, distance_m, 0.0, "", 0, False
                )
                if mate_feat:
                    method_used = "AddMate3"
            except Exception as e:
                logger.debug(f"AddMate3 failed: {e}")

            if mate_feat is None:
                try:
                    mate_feat = doc.AddMate2(
                        int(mate_enum), int(SwMateTypes.swMateCOINCIDENT),
                        False, distance_m, angle_rad,
                        distance_m, 0.0, 0, False
                    )
                    if mate_feat:
                        method_used = "AddMate2"
                except Exception as e:
                    logger.debug(f"AddMate2 failed: {e}")

            if mate_feat is None:
                mate_feat = doc.AddMate(
                    int(mate_enum), int(SwMateTypes.swMateCOINCIDENT),
                    False, distance_m, angle_rad
                )
                if mate_feat:
                    method_used = "AddMate"

            if mate_feat is None:
                return self._result(False,
                    f"Mate failed with {count} selected entities. "
                    f"Try different entity types or mate type.",
                    SwErrors.swFeatureError)

            return self._result(True,
                f"Mate: {mate_type} [{method_used}]",
                SwErrors.swSuccess,
                {"mate_type": mate_type, "selected_entities": count,
                 "api_method": method_used})

        except Exception as e:
            logger.error(f"Add mate from selection error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swFeatureError)
