"""
SolidWorks Advanced Feature Operations
---------------------------------------
Advanced 3D features: loft, revolve, sweep, shell, mirror, linear pattern.

Part of the enhanced MCP toolset for BWB aircraft modeling.
"""

import math
import logging
import traceback
from typing import Optional, Dict, List

import win32com.client
import pythoncom

from ..constants import SwErrors, SwEndConditions, SwPlanes

logger = logging.getLogger(__name__)


class FeatureAdvancedOperations:
    """
    Mixin class for advanced feature operations.

    Requires parent class to have:
    - get_active_doc(): Document access
    - _result(): Result factory
    - _units: UnitConverter instance
    - _close_and_select_sketch(doc): Sketch selection helper
    - _find_last_sketch(doc): Find last sketch by name
    """

    # ========================================================================
    # Loft (放样) — THE critical tool for BWB airfoil transitions
    # ========================================================================

    def loft(self, profile_names: List[str] = None,
             guide_curve_names: List[str] = None,
             start_constraint: str = "none",
             end_constraint: str = "none",
             merge: bool = True) -> Dict:
        """
        Create a loft through multiple sketch profiles.
        CRITICAL for BWB: transitions between 3 airfoil sections along the span.

        Args:
            profile_names: List of sketch names to loft through, in order.
                          If None, auto-selects all sketches.
                          Example: ["Sketch1", "Sketch2", "Sketch3"]
            guide_curve_names: Optional guide curves for loft path
            start_constraint: Start constraint - "none", "normal", "direction"
            end_constraint: End constraint - "none", "normal", "direction"
            merge: Merge result with existing body

        Returns:
            Result dictionary

        Example (BWB wing):
            # After creating 3 airfoil sketches on offset planes:
            loft(["Root Airfoil", "Mid Airfoil", "Tip Airfoil"])
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Step 1: Close any active sketch
            try:
                doc.SketchManager.InsertSketch(True)
            except:
                try:
                    doc.InsertSketch2(True)
                except:
                    pass

            doc.ClearSelection2(True)

            # Step 2: Determine profiles to loft
            if profile_names is None:
                # Auto-discover all sketches
                profile_names = []
                try:
                    feat = doc.FirstFeature
                    while feat is not None:
                        try:
                            if feat.GetTypeName2 == "ProfileFeature":
                                profile_names.append(feat.Name)
                        except:
                            pass
                        try:
                            feat = feat.GetNextFeature
                        except:
                            break
                except:
                    pass

                if len(profile_names) < 2:
                    return self._result(False,
                        f"Need at least 2 sketch profiles for loft. "
                        f"Found: {len(profile_names)}. "
                        f"Create sketches on different planes first.",
                        SwErrors.swFeatureError,
                        {"found_profiles": profile_names})

            # Step 3: Select all profiles in order
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
            selected_count = 0
            for i, name in enumerate(profile_names):
                try:
                    selected = doc.Extension.SelectByID2(
                        name, "SKETCH", 0, 0, 0,
                        i > 0,  # Add to selection after first
                        i,      # Mark
                        empty_callout, 0
                    )
                    if selected:
                        selected_count += 1
                    else:
                        logger.warning(f"Could not select sketch: {name}")
                except Exception as e:
                    logger.warning(f"Selection error for {name}: {e}")

            if selected_count < 2:
                return self._result(False,
                    f"Need at least 2 profiles selected. Selected: {selected_count}/{len(profile_names)}",
                    SwErrors.swSelectionError,
                    {"attempted": profile_names, "selected": selected_count})

            # Step 3.5: Select guide curves (if provided)
            guide_selected = 0
            if guide_curve_names:
                for j, name in enumerate(guide_curve_names):
                    try:
                        gs = doc.Extension.SelectByID2(
                            name, "SKETCH", 0, 0, 0,
                            True,  # Add to existing selection
                            len(profile_names) + j,  # Mark distinct from profiles
                            empty_callout, 0
                        )
                        if gs:
                            guide_selected += 1
                        else:
                            logger.warning(
                                f"Could not select guide curve: {name}")
                    except Exception as e:
                        logger.warning(
                            f"Guide curve selection error for {name}: {e}")

            # Step 4: Create loft
            loft_feat = None
            method_used = ""

            # Map constraints
            constraint_map = {
                "none": 0,
                "normal": 1,
                "direction": 2,
            }
            start_cond = constraint_map.get(start_constraint.lower(), 0)
            end_cond = constraint_map.get(end_constraint.lower(), 0)

            # Method 1: InsertProtrusionBlend2 with 18 params (SW 2020+)
            # Signature: (useStart, useEnd, startMag, endMag, thin, thick1, thick2,
            #             merge, featScope, autoSelect, ...8 more...)
            # VBScript confirmed: 18 params accepted without error
            try:
                loft_feat = doc.FeatureManager.InsertProtrusionBlend2(
                    False,      # useStartConstraint
                    False,      # useEndConstraint
                    1.0,        # startTangentMagnitude
                    1.0,        # endTangentMagnitude
                    False,      # thinFeature
                    0.001,      # thinThickness1
                    0.001,      # thinThickness2
                    merge,      # merge
                    False,      # useFeatScope
                    False,      # useAutoSelect
                    False,      # 10: closed
                    False,      # 11: keepTangency
                    False,      # 12: mergeResult
                    False,      # 13
                    False,      # 14
                    False,      # 15
                    False,      # 16
                    False       # 17
                )
                if loft_feat:
                    method_used = "InsertProtrusionBlend2_18p"
            except Exception as e:
                logger.debug(f"InsertProtrusionBlend2 (18p) failed: {e}")

            # Method 2: InsertProtrusionBlend with 17 params (older compatible)
            # VBScript confirmed: 17 params accepted without error
            if loft_feat is None:
                try:
                    loft_feat = doc.FeatureManager.InsertProtrusionBlend(
                        False,      # useStartConstraint
                        False,      # useEndConstraint
                        1.0,        # startTangentMagnitude
                        1.0,        # endTangentMagnitude
                        False,      # thinFeature
                        0.001,      # thinThickness1
                        0.001,      # thinThickness2
                        merge,      # merge
                        False,      # useFeatScope
                        False,      # useAutoSelect
                        False,      # 10
                        False,      # 11
                        False,      # 12
                        False,      # 13
                        False,      # 14
                        False,      # 15
                        False       # 16
                    )
                    if loft_feat:
                        method_used = "InsertProtrusionBlend_17p"
                except Exception as e:
                    logger.debug(f"InsertProtrusionBlend (17p) failed: {e}")

            # Method 3: InsertProtrusionBlend2 with 10 params (legacy)
            if loft_feat is None:
                try:
                    loft_feat = doc.FeatureManager.InsertProtrusionBlend2(
                        False, False, 1.0, 1.0, False, 0.001, 0.001,
                        merge, False, False
                    )
                    if loft_feat:
                        method_used = "InsertProtrusionBlend2_10p"
                except Exception as e:
                    logger.debug(f"InsertProtrusionBlend2 (10p) failed: {e}")

            if loft_feat is None:
                return self._result(False,
                    f"Loft failed. {selected_count} profiles selected: {profile_names}. "
                    f"Ensure all profiles are closed and on different planes.",
                    SwErrors.swFeatureError,
                    {"profiles": profile_names})

            guide_info = ""
            if guide_selected > 0:
                guide_info = f", {guide_selected} guide curves"

            return self._result(True,
                f"Loft created through {selected_count} profiles{guide_info} [{method_used}]",
                SwErrors.swSuccess,
                {"profile_count": selected_count,
                 "profiles": profile_names,
                 "guide_curves": guide_curve_names or [],
                 "guide_selected": guide_selected,
                 "api_method": method_used})

        except Exception as e:
            logger.error(f"Loft error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Loft error: {e}", SwErrors.swFeatureError)

    # ========================================================================
    # Revolve (旋转凸台)
    # ========================================================================

    def revolve(self, angle_deg: float = 360,
                both_directions: bool = False,
                unit: str = None) -> Dict:
        """
        Revolve a sketch profile around a centerline axis.

        Args:
            angle_deg: Revolution angle (default 360 for full rotation)
            both_directions: Revolve in both directions
            unit: Not used (angle is always degrees)

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Close sketch and select it
            success, sketch_name, error_msg = self._close_and_select_sketch(doc)
            if not success:
                return self._result(False,
                    f"Revolve failed: {error_msg}",
                    SwErrors.swFeatureError)

            angle_rad = math.radians(angle_deg)

            # Determine end condition
            end_cond = 6 if both_directions else 0  # MidPlane or Blind

            feat = None
            method_used = ""

            # Method 1: FeatureRevolve2 (most common)
            try:
                feat = doc.FeatureManager.FeatureRevolve2(
                    True,       # Single direction
                    False,      # Flip
                    False,      # Dir
                    end_cond,   # End condition
                    0,          # T2
                    angle_rad,  # Angle
                    0,          # D2
                    False,      # Draft out
                    False,      # Draft out 2
                    0,          # Draft angle
                    0,          # Draft angle 2
                    False,      # Offset reverse
                    False,      # Offset reverse 2
                    False,      # Translate surface
                    False,      # Translate surface 2
                    True,       # Merge
                    True,       # UseFeatScope
                    True        # UseAutoSelect
                )
                if feat:
                    method_used = "FeatureRevolve2"
            except Exception as e:
                logger.debug(f"FeatureRevolve2 failed: {e}")

            # Method 2: FeatureRevolve (older simpler API)
            if feat is None:
                try:
                    feat = doc.FeatureManager.FeatureRevolve(
                        angle_rad, end_cond == 6, False, False
                    )
                    if feat:
                        method_used = "FeatureRevolve"
                except Exception as e:
                    logger.debug(f"FeatureRevolve failed: {e}")

            if feat is None:
                return self._result(False,
                    "Revolve failed. Ensure sketch has a centerline and a closed profile.",
                    SwErrors.swFeatureError)

            return self._result(True,
                f"Revolved {angle_deg}° [{method_used}]",
                SwErrors.swSuccess,
                {"angle_deg": angle_deg, "sketch": sketch_name,
                 "api_method": method_used})

        except Exception as e:
            logger.error(f"Revolve error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Revolve error: {e}", SwErrors.swFeatureError)

    # ========================================================================
    # Sweep (扫描)
    # ========================================================================

    def sweep(self, path_sketch_name: str = None,
              merge: bool = True) -> Dict:
        """
        Sweep a profile along a path.

        Args:
            path_sketch_name: Name of the sketch to use as sweep path.
                             If None, uses the next-to-last sketch as path.
            merge: Merge result with existing body

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Close sketch
            try:
                doc.SketchManager.InsertSketch(True)
            except:
                pass

            doc.ClearSelection2(True)

            # Find profile sketch (last sketch)
            profile_name = self._find_last_sketch(doc)
            if not profile_name:
                return self._result(False,
                    "No sketch found for profile",
                    SwErrors.swFeatureError)

            # Find path sketch
            if path_sketch_name is None:
                # Auto-find the second-to-last sketch
                sketches = []
                try:
                    feat = doc.FirstFeature
                    while feat is not None:
                        try:
                            if feat.GetTypeName2 == "ProfileFeature":
                                sketches.append(feat.Name)
                        except:
                            pass
                        try:
                            feat = feat.GetNextFeature
                        except:
                            break
                except:
                    pass

                if len(sketches) < 2:
                    return self._result(False,
                        f"Need 2 sketches (profile + path). Found: {len(sketches)}",
                        SwErrors.swFeatureError)
                path_sketch_name = sketches[-2]  # Second-to-last is path
                profile_name = sketches[-1]       # Last is profile

            # Select path first, then profile
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
            doc.Extension.SelectByID2(path_sketch_name, "SKETCH", 0, 0, 0,
                                     False, 0, empty_callout, 0)
            doc.Extension.SelectByID2(profile_name, "SKETCH", 0, 0, 0,
                                     True, 1, empty_callout, 0)

            feat = None
            method_used = ""

            # Method 1: InsertProtrusionSwept3
            try:
                feat = doc.FeatureManager.InsertProtrusionSwept3(
                    False, False, 0, False, False, 0, 0,
                    False, 0, 0, 0, 0,
                    True, True, 0,
                    False, 0, 0, 0,  # guide curves
                    merge, False, False
                )
                if feat:
                    method_used = "InsertProtrusionSwept3"
            except Exception as e:
                logger.debug(f"InsertProtrusionSwept3 failed: {e}")

            if feat is None:
                try:
                    feat = doc.FeatureManager.InsertProtrusionSwept(
                        merge, False, False
                    )
                    if feat:
                        method_used = "InsertProtrusionSwept"
                except Exception as e:
                    logger.debug(f"InsertProtrusionSwept failed: {e}")

            if feat is None:
                return self._result(False,
                    f"Sweep failed. Profile: {profile_name}, Path: {path_sketch_name}",
                    SwErrors.swFeatureError)

            return self._result(True,
                f"Sweep: {profile_name} along {path_sketch_name} [{method_used}]",
                SwErrors.swSuccess,
                {"profile": profile_name, "path": path_sketch_name,
                 "api_method": method_used})

        except Exception as e:
            logger.error(f"Sweep error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Sweep error: {e}", SwErrors.swFeatureError)

    # ========================================================================
    # Shell (抽壳)
    # ========================================================================

    def shell(self, thickness: float = 1.2,
              face_to_remove: str = "",
              unit: str = None) -> Dict:
        """
        Hollow out a solid body with uniform wall thickness.
        For BWB: create hollow wing structure with 5% infill.

        Args:
            thickness: Wall thickness
            face_to_remove: Name of face to remove (leave open).
                           If empty, creates a fully enclosed shell.
            unit: Unit for thickness

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            thickness_m = self._units.to_meters(thickness, unit)
            unit_str = unit or self._units.default_unit.value

            doc.ClearSelection2(True)

            # Select face to remove if specified
            if face_to_remove:
                empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
                selected = doc.Extension.SelectByID2(
                    face_to_remove, "FACE", 0, 0, 0, False, 0, empty_callout, 0
                )
                if not selected:
                    logger.warning(f"Could not select face: {face_to_remove}")

            feat = None
            method_used = ""

            # Method 1: FeatureShell with face removal
            try:
                feat = doc.FeatureManager.FeatureShell(thickness_m, False)
                if feat:
                    method_used = "FeatureShell"
            except Exception as e:
                logger.debug(f"FeatureShell failed: {e}")

            # Method 2: Simple shell
            if feat is None:
                try:
                    feat = doc.FeatureManager.InsertShell(thickness_m,
                        0, 0, 0, 0, 0, 0, 0, 0)
                    if feat:
                        method_used = "InsertShell"
                except Exception as e:
                    logger.debug(f"InsertShell failed: {e}")

            if feat is None:
                return self._result(False,
                    f"Shell failed. Thickness: {thickness}{unit_str}. "
                    f"Ensure body is a solid with appropriate wall thickness.",
                    SwErrors.swFeatureError)

            return self._result(True,
                f"Shell created: wall={thickness}{unit_str} [{method_used}]",
                SwErrors.swSuccess,
                {"thickness": thickness, "unit": unit_str,
                 "face_removed": face_to_remove or "none",
                 "api_method": method_used})

        except Exception as e:
            logger.error(f"Shell error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Shell error: {e}", SwErrors.swFeatureError)

    # ========================================================================
    # Mirror (镜像)
    # ========================================================================

    def mirror(self, plane: str = "Right",
               feature_name: str = None,
               mirror_body: bool = True,
               use_selection: bool = False) -> Dict:
        """
        Mirror a body or feature across a plane.

        Two modes:
        1. use_selection=True: User manually selects what to mirror + the plane,
           then calls mirror(). Reads from SelectionManager.
        2. use_selection=False (default): Specify plane and feature_name.

        For BWB: mirror wing body across Right or Front plane.

        Args:
            plane: Mirror plane - "Front", "Top", or "Right"
            feature_name: Feature/body name to mirror (e.g., "凸台-拉伸1", "实体").
                         If None and mirror_body=True, mirrors entire body.
            mirror_body: If True, mirror the solid body.
            use_selection: If True, use the entities the user has already selected.

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            plane_name = SwPlanes.get(plane)
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
            method_used = ""

            if use_selection:
                # User has already selected entities to mirror + plane
                # The Mirror feature will use whatever is selected
                pass
            else:
                doc.ClearSelection2(True)

                # Step 1: Select the mirror plane first
                plane_selected = doc.Extension.SelectByID2(
                    plane_name, "PLANE", 0, 0, 0, False, 0, empty_callout, 0
                )
                if not plane_selected:
                    return self._result(False,
                        f"Could not select mirror plane: {plane_name}",
                        SwErrors.swSelectionError)

                # Step 2: Select the body or feature to mirror
                if feature_name:
                    # Select specific feature
                    feat_sel = doc.Extension.SelectByID2(
                        feature_name, "BODYFEATURE", 0, 0, 0,
                        True, 1, empty_callout, 0
                    )
                    if not feat_sel:
                        logger.warning(f"Could not select feature: {feature_name}")

            # Try mirror methods
            feat = None

            # Method 1: InsertMirrorFeature3 (SW 2020+)
            try:
                feat = doc.FeatureManager.InsertMirrorFeature3(
                    mirror_body,  # Mirror body
                    False,        # Geometry pattern
                    False,        # Pattern bodies only
                    False,        # Merge
                    False,        # Cut
                    False         # Knit
                )
                if feat:
                    method_used = "InsertMirrorFeature3"
            except Exception as e:
                logger.debug(f"InsertMirrorFeature3 failed: {e}")

            # Method 2: InsertMirrorFeature2 (SW 2015+)
            if feat is None:
                try:
                    feat = doc.FeatureManager.InsertMirrorFeature2(
                        mirror_body, False, False, False, False
                    )
                    if feat:
                        method_used = "InsertMirrorFeature2"
                except Exception as e:
                    logger.debug(f"InsertMirrorFeature2 failed: {e}")

            # Method 3: InsertMirrorFeature (older)
            if feat is None:
                try:
                    feat = doc.FeatureManager.InsertMirrorFeature(
                        False, False, False, False
                    )
                    if feat:
                        method_used = "InsertMirrorFeature"
                except Exception as e:
                    logger.debug(f"InsertMirrorFeature failed: {e}")

            if feat is None:
                target_desc = feature_name or "solid body"
                return self._result(False,
                    f"Mirror failed across {plane_name}. "
                    f"Target: {target_desc}. "
                    f"Tip: select the plane and body manually in SW, "
                    f"then call mirror(use_selection=True).",
                    SwErrors.swFeatureError,
                    {"plane": plane_name, "feature_name": feature_name})

            target_desc = "user selection" if use_selection else \
                (feature_name if feature_name else "entire body")

            return self._result(True,
                f"Mirrored {target_desc} across {plane_name} [{method_used}]",
                SwErrors.swSuccess,
                {"plane": plane_name, "mirror_body": mirror_body,
                 "feature_name": feature_name, "api_method": method_used})

        except Exception as e:
            logger.error(f"Mirror error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Mirror error: {e}", SwErrors.swFeatureError)

    # ========================================================================
    # Linear Pattern (线性阵列)
    # ========================================================================

    def linear_pattern(self, direction: str = "x",
                       count: int = 10, spacing: float = 20,
                       feature_name: str = None,
                       unit: str = None) -> Dict:
        """
        Create a linear pattern of features.
        For BWB: triangular grid reinforcement ribs, battery slot positions.

        Args:
            direction: Pattern direction - "x", "y", "z",
                      or use "axis_x"/"axis_y"/"axis_z" for world axes
            count: Number of instances (including original)
            spacing: Distance between instances
            feature_name: Feature to pattern (None = auto-select last feature)
            unit: Unit for spacing

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            spacing_m = self._units.to_meters(spacing, unit)
            unit_str = unit or self._units.default_unit.value

            doc.ClearSelection2(True)

            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            # Select feature to pattern
            if feature_name:
                doc.Extension.SelectByID2(feature_name, "BODYFEATURE", 0, 0, 0,
                                         False, 0, empty_callout, 0)
            else:
                # Auto-select last feature
                last_feat = None
                try:
                    feat = doc.FirstFeature
                    while feat is not None:
                        last_feat = feat
                        try:
                            feat = feat.GetNextFeature
                        except:
                            break
                except:
                    pass

                if last_feat:
                    try:
                        doc.Extension.SelectByID2(last_feat.Name, "BODYFEATURE",
                                                 0, 0, 0, False, 0, empty_callout, 0)
                    except:
                        pass

            # Determine direction vector
            dir_map = {
                "x": (1.0, 0.0, 0.0),
                "y": (0.0, 1.0, 0.0),
                "z": (0.0, 0.0, 1.0),
                "-x": (-1.0, 0.0, 0.0),
                "-y": (0.0, -1.0, 0.0),
                "-z": (0.0, 0.0, -1.0),
            }
            dx, dy, dz = dir_map.get(direction.lower(), (1.0, 0.0, 0.0))

            # Scale direction by spacing
            dx *= spacing_m
            dy *= spacing_m
            dz *= spacing_m

            feat = None
            method_used = ""

            # Try linear pattern methods
            try:
                feat = doc.FeatureManager.FeatureLinearPattern3(
                    count, spacing_m,
                    False,  # Reverse direction
                    False,  # Geometry pattern
                    False,  # Pattern seed only
                    False,  # Vary sketch
                    0, 0,   # Direction 2
                    "NULL",  # Pattern dimension
                    False    # Dimension reverse
                )
                if feat:
                    method_used = "FeatureLinearPattern3"
            except Exception as e:
                logger.debug(f"FeatureLinearPattern3 failed: {e}")

            if feat is None:
                try:
                    # Simpler API
                    feat = doc.FeatureManager.FeatureLinearPattern2(
                        count, spacing_m, False, False
                    )
                    if feat:
                        method_used = "FeatureLinearPattern2"
                except Exception as e:
                    logger.debug(f"FeatureLinearPattern2 failed: {e}")

            if feat is None:
                return self._result(False,
                    f"Linear pattern failed. Select a feature first or provide feature_name.",
                    SwErrors.swFeatureError)

            return self._result(True,
                f"Linear pattern: {count} instances, {spacing}{unit_str} spacing [{method_used}]",
                SwErrors.swSuccess,
                {"count": count, "spacing": spacing, "direction": direction,
                 "unit": unit_str, "api_method": method_used})

        except Exception as e:
            logger.error(f"Linear pattern error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Linear pattern error: {e}", SwErrors.swFeatureError)

    # ========================================================================
    # Draft (拔模)
    # ========================================================================

    def draft(self, angle_deg: float = 2,
              neutral_plane: str = "Top",
              face_names: List[str] = None) -> Dict:
        """
        Add draft angle to faces.
        For BWB: add draft to dovetail joints and motor mount slots.

        Args:
            angle_deg: Draft angle in degrees
            neutral_plane: Neutral reference plane
            face_names: Faces to draft (None = use selected faces)

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            angle_rad = math.radians(angle_deg)

            plane_name = SwPlanes.get(neutral_plane)

            doc.ClearSelection2(True)

            # Select neutral plane
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
            doc.Extension.SelectByID2(plane_name, "PLANE", 0, 0, 0,
                                     False, 0, empty_callout, 0)

            # Select faces to draft
            if face_names:
                for name in face_names:
                    doc.Extension.SelectByID2(name, "FACE", 0, 0, 0,
                                             True, 0, empty_callout, 0)

            feat = None
            method_used = ""

            try:
                feat = doc.FeatureManager.InsertDraft(angle_rad, False,
                    0, 0, 0, 0, 1)
                if feat:
                    method_used = "InsertDraft"
            except Exception as e:
                logger.debug(f"InsertDraft failed: {e}")

            if feat is None:
                try:
                    feat = doc.FeatureManager.FeatureDraft(angle_rad,
                        True, False, 0, 0, 1, True)
                    if feat:
                        method_used = "FeatureDraft"
                except Exception as e:
                    logger.debug(f"FeatureDraft failed: {e}")

            if feat is None:
                return self._result(False,
                    f"Draft failed. Select faces to draft first.",
                    SwErrors.swFeatureError)

            return self._result(True,
                f"Draft: {angle_deg}° from {neutral_plane} [{method_used}]",
                SwErrors.swSuccess,
                {"angle_deg": angle_deg, "neutral_plane": plane_name,
                 "api_method": method_used})

        except Exception as e:
            logger.error(f"Draft error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Draft error: {e}", SwErrors.swFeatureError)
