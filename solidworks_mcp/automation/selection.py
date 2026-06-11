"""
SolidWorks Selection Utilities
-------------------------------
Entity selection tools for the "user selects in SW, MCP reads and acts" pattern.

Key insight: SW 2024 late-binding COM cannot enumerate faces/edges/bodies, but CAN:
- Select entities by name via SelectByID2
- Read what the user manually selected via SelectionManager
- Execute feature operations on selected entities

This module bridges the gap: user clicks in SW → MCP reads selection → MCP creates features.
"""

import logging
import traceback
from typing import Optional, Dict, List

import win32com.client
import pythoncom

from ..constants import SwErrors, SwPlanes

logger = logging.getLogger(__name__)


class SelectionOperations:
    """
    Mixin class for entity selection operations.

    Requires parent class to have:
    - get_active_doc(): Document access
    - _result(): Result factory
    """

    # ========================================================================
    # Get User Selection
    # ========================================================================

    def get_selection(self) -> Dict:
        """
        Read the current user selection in SolidWorks.

        After the user manually clicks a face/edge/body/plane in SW,
        call this to get its name and type for use in subsequent operations.

        Returns:
            Result with list of selected entities (name, type, coordinates)

        Usage pattern:
            1. User clicks a face in SolidWorks
            2. Call get_selection() → returns entity name/type
            3. Use the entity info for mate, mirror, fillet, etc.
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            sm = doc.SelectionManager
            count = sm.GetSelectedObjectCount2(0)

            if count == 0:
                return self._result(True,
                    "No entities selected. Click a face, edge, or body in SolidWorks first.",
                    SwErrors.swSuccess,
                    {"selected_count": 0, "entities": []})

            entities = []
            type_map = {
                0: "UNKNOWN",
                1: "EDGE",
                2: "FACE",
                3: "COMPONENT",
                4: "PLANE",
                5: "BODY",
                6: "VERTEX",
                7: "AXIS",
                8: "SKETCH",
            }

            for i in range(1, count + 1):
                entity_info = {"index": i}

                # Get entity type
                try:
                    etype = sm.GetSelectedObjectType3(i, 0)
                    entity_info["type_int"] = etype
                    entity_info["type"] = type_map.get(etype, f"TYPE_{etype}")
                except:
                    entity_info["type"] = "UNKNOWN"

                # Get the COM object
                try:
                    obj = sm.GetSelectedObject6(i, 0)
                    if obj:
                        try:
                            entity_info["name"] = obj.Name
                        except:
                            pass
                        try:
                            entity_info["entity_type"] = obj.GetType
                        except:
                            pass
                except:
                    pass

                # Get selection point
                try:
                    x, y, z = sm.GetSelectionPoint2(i, 0)
                    entity_info["x_m"] = x
                    entity_info["y_m"] = y
                    entity_info["z_m"] = z
                    entity_info["x_mm"] = round(x * 1000, 2)
                    entity_info["y_mm"] = round(y * 1000, 2)
                    entity_info["z_mm"] = round(z * 1000, 2)
                except:
                    pass

                entities.append(entity_info)

            return self._result(True,
                f"{count} entity(s) selected",
                SwErrors.swSuccess,
                {"selected_count": count, "entities": entities})

        except Exception as e:
            logger.error(f"Get selection error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSelectionError)

    # ========================================================================
    # Select By Name
    # ========================================================================

    def select_by_name(self, name: str, entity_type: str = "FACE",
                       x: float = 0, y: float = 0, z: float = 0,
                       append: bool = False) -> Dict:
        """
        Select an entity by its name in the SolidWorks feature tree.

        Args:
            name: Entity name as shown in SW (e.g., "凸台-拉伸1", "前视基准面", "面<1>")
            entity_type: "FACE", "EDGE", "PLANE", "BODYFEATURE", "SOLIDBODY",
                        "SKETCH", "COMPONENT", "BODY", "VERTEX", "AXIS"
            x, y, z: Coordinates to disambiguate (in meters). Use 0,0,0 if unambiguous.
            append: If True, add to existing selection instead of replacing.

        Returns:
            Result with selection status

        Example:
            select_by_name("前视基准面", "PLANE") → select Front plane
            select_by_name("凸台-拉伸1", "BODYFEATURE") → select extrude feature
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            if not append:
                doc.ClearSelection2(True)

            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            # Track how many are selected before
            sm = doc.SelectionManager
            before_count = sm.GetSelectedObjectCount2(0)

            selected = doc.Extension.SelectByID2(
                name, entity_type, x, y, z,
                append, 0, empty_callout, 0
            )

            if not selected and entity_type == "PLANE":
                # Try standard plane name variations
                for variant in [SwPlanes.FRONT, SwPlanes.TOP, SwPlanes.RIGHT]:
                    if variant.lower() == name.lower():
                        continue  # Already tried
                    selected = doc.Extension.SelectByID2(
                        variant, "PLANE", 0, 0, 0,
                        append, 0, empty_callout, 0
                    )
                    if selected:
                        name = variant
                        break

            after_count = sm.GetSelectedObjectCount2(0)

            if not selected:
                return self._result(False,
                    f"Could not select '{name}' as {entity_type}. "
                    f"Check the name spelling and entity type. "
                    f"Use get_selection() after manually clicking to verify names.",
                    SwErrors.swSelectionError,
                    {"name": name, "entity_type": entity_type})

            return self._result(True,
                f"Selected '{name}' ({entity_type})",
                SwErrors.swSuccess,
                {"name": name, "entity_type": entity_type,
                 "selected_count": after_count,
                 "appended": append})

        except Exception as e:
            logger.error(f"Select by name error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSelectionError)

    # ========================================================================
    # Get Feature Tree
    # ========================================================================

    def get_feature_tree(self, max_depth: int = 3,
                         include_system: bool = False) -> Dict:
        """
        List all features in the document with their types.
        Useful for discovering feature names for select_by_name().

        Args:
            max_depth: How deep to traverse sub-features (1-5)
            include_system: Include system folders (annotations, lights, etc.)

        Returns:
            Result with feature tree as a flat list
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            features = []
            system_types = ("FavoriteFolder", "HistoryFolder", "SelectionSetFolder",
                          "SensorFolder", "DocsFolder", "DetailCabinet",
                          "InkMarkupFolder", "EnvFolder", "CommentsFolder",
                          "EqnFolder", "ConfigTableFolder", "NotesAreaFtrFolder",
                          "AnnotationViewFeat", "FtrFolder")

            def traverse(feat, depth=0):
                """Recursively traverse feature tree"""
                if feat is None or depth > max_depth:
                    return

                while feat is not None:
                    try:
                        name = feat.Name
                        ftype = feat.GetTypeName2

                        # Filter system features unless requested
                        if include_system or ftype not in system_types:
                            entry = {
                                "name": name,
                                "type": ftype,
                                "depth": depth,
                            }
                            # Add hint for common types
                            if ftype == "Extrusion":
                                entry["hint"] = "Use BODYFEATURE for select_by_name"
                            elif ftype == "RefPlane":
                                entry["hint"] = "Use PLANE for select_by_name"
                            elif ftype == "ProfileFeature":
                                entry["hint"] = "Use SKETCH for select_by_name"
                            elif ftype == "SolidBodyFolder":
                                entry["hint"] = "Contains solid bodies"
                            elif ftype == "CutExtrusion":
                                entry["hint"] = "Use BODYFEATURE for select_by_name"

                            features.append(entry)

                        # Traverse sub-features
                        if depth < max_depth:
                            try:
                                sub = feat.GetFirstSubFeature
                                if sub:
                                    traverse(sub, depth + 1)
                            except:
                                pass
                    except:
                        pass

                    try:
                        feat = feat.GetNextFeature
                    except:
                        break

            try:
                top_feat = doc.FirstFeature
                traverse(top_feat)
            except Exception as e:
                logger.debug(f"Feature tree traversal error: {e}")

            # Count by type
            type_counts = {}
            for f in features:
                t = f["type"]
                type_counts[t] = type_counts.get(t, 0) + 1

            return self._result(True,
                f"{len(features)} features found",
                SwErrors.swSuccess,
                {"feature_count": len(features),
                 "type_summary": type_counts,
                 "features": features})

        except Exception as e:
            logger.error(f"Get feature tree error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swUnknownError)
