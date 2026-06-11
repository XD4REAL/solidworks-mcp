"""
SolidWorks Review Operations
----------------------------
Multi-view BMP preview export and structured JSON review report.
Ported from solidworks-automation-skill sw_review.py.
"""

import os
import json
import logging
import traceback
from typing import Dict, List, Optional
from pathlib import Path

from ..constants import SwErrors

logger = logging.getLogger(__name__)


# Standard view name → SolidWorks view ID
STANDARD_VIEWS = {
    "front": 1,
    "back": 2,
    "left": 3,
    "right": 4,
    "top": 5,
    "bottom": 6,
    "isometric": 7,
    "trimetric": 8,
    "dimetric": 9,
}

# Preset colors for appearance (ported from sw_appearance.py)
PRESET_COLORS = {
    "iron_red": "#8A0E0E",
    "armor_gold": "#D99A22",
    "dark_gunmetal": "#1F2328",
    "arc_blue": "#2AA8FF",
    "black": "#050505",
    "white": "#F2F2F2",
    "silver": "#BFC4C8",
    "carbon": "#2D2D2D",
    "neon_green": "#39FF14",
    "safety_orange": "#FF6600",
}


class ReviewOperations:
    """
    Mixin class for model review and self-inspection.

    Requires parent class to have:
    - self._sw_app: SolidWorks application object
    - get_active_doc(): Document access method
    - _result(): Result factory method
    """

    # ========================================================================
    # Preview Generation
    # ========================================================================

    def _zoom_to_fit(self, doc) -> None:
        """Zoom to fit and redraw graphics."""
        try:
            doc.ViewZoomtofit2()
            doc.GraphicsRedraw2()
        except Exception:
            pass

    def _set_view(self, doc, view_name: str) -> None:
        """Set document to a standard view orientation."""
        view_id = STANDARD_VIEWS.get(str(view_name).lower())
        if view_id is not None:
            doc.ShowNamedView2("", view_id)
        else:
            doc.ShowNamedView2(str(view_name), -1)
        self._zoom_to_fit(doc)

    def _save_bmp(self, doc, output_path: str, view_name: str = "isometric",
                  width: int = 1600, height: int = 1000) -> str:
        """Export current view as BMP."""
        output_path = os.path.abspath(os.path.expandvars(output_path))
        if not output_path.lower().endswith(".bmp"):
            output_path += ".bmp"
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        self._set_view(doc, view_name)
        ok = doc.SaveBMP(output_path, int(width), int(height))
        if not ok or not os.path.exists(output_path):
            raise RuntimeError(f"BMP export failed: {output_path}")
        return output_path

    def _inspect_bmp(self, path: str, sample_limit: int = 200000) -> Dict:
        """Lightweight BMP inspection for blank/file-size issues."""
        info = {
            "path": path,
            "exists": os.path.exists(path),
            "size_bytes": 0,
            "width": None,
            "height": None,
            "unique_sample_values": 0,
            "likely_blank": True,
        }
        if not info["exists"]:
            return info

        info["size_bytes"] = os.path.getsize(path)
        if info["size_bytes"] == 0:
            return info

        try:
            with open(path, "rb") as f:
                data = f.read()
            if len(data) < 26:
                return info
            # Read BMP dimensions from header
            header = data[:26]
            if header[:2] == b"BM":
                w = int.from_bytes(header[18:22], "little", signed=True)
                h = int.from_bytes(header[22:26], "little", signed=True)
                info["width"] = abs(w)
                info["height"] = abs(h)
            # Sample pixel data for blank detection
            sample = data[54:54 + sample_limit] if len(data) > 54 else data
            info["unique_sample_values"] = len(set(sample))
            info["likely_blank"] = info["unique_sample_values"] < 8
        except Exception as e:
            info["error"] = str(e)
        return info

    def _collect_model_summary(self, doc) -> Dict:
        """Collect basic model metadata from feature tree."""
        features = []
        feature_error = None
        try:
            feat = doc.FirstFeature
            while feat:
                try:
                    feat_type = feat.GetTypeName2
                    if callable(feat_type):
                        feat_type = feat_type()
                    features.append({
                        "name": feat.Name,
                        "type": feat_type,
                    })
                except Exception:
                    pass
                try:
                    next_feat = feat.GetNextFeature
                    if callable(next_feat):
                        next_feat = next_feat()
                    feat = next_feat
                except Exception:
                    break
        except Exception as exc:
            feature_error = str(exc)

        summary = {
            "title": self._get_doc_title(doc) if hasattr(self, '_get_doc_title') else "",
            "path": self._get_doc_path(doc) if hasattr(self, '_get_doc_path') else "",
            "type": doc.GetType() if doc else -1,
            "feature_count": len(features),
            "features": features,
        }
        if feature_error:
            summary["feature_error"] = feature_error
        return summary

    # ========================================================================
    # Review Report
    # ========================================================================

    def _evaluate_report(self, report: Dict) -> Dict:
        """Rule-based scoring of review report."""
        checks = report.get("checks", {})
        previews = report.get("previews", [])
        expected = report.get("expected_outputs", [])
        issues = []
        recommendations = []
        score = 100
        hard_fail = False

        def add_issue(code, severity, message, recommendation, penalty):
            nonlocal score, hard_fail
            issues.append({"code": code, "severity": severity, "message": message})
            if recommendation not in recommendations:
                recommendations.append(recommendation)
            score -= penalty
            if severity == "fail":
                hard_fail = True

        if not checks.get("model_available"):
            add_issue("model_missing", "fail",
                      "No SolidWorks model object available for review.",
                      "Connect to SolidWorks and open or create a document first.", 40)

        if not checks.get("previews_created"):
            add_issue("previews_missing", "fail",
                      "Preview BMPs were not generated.",
                      "Check SaveBMP permissions, output directory, and model visibility.", 35)

        if checks.get("previews_created") and not checks.get("previews_not_blank"):
            add_issue("previews_blank", "fail",
                      "At least one preview appears blank/empty.",
                      "Model might be empty or not zoomed to fit. Try ForceRebuild3 first.", 35)

        if checks.get("expected_outputs_exist") is False:
            add_issue("expected_outputs_missing", "fail",
                      "Expected output files missing or zero size.",
                      "Check save/export paths and SolidWorks SaveAs error codes.", 30)

        if len(previews) < 2:
            add_issue("too_few_previews", "warn",
                      "Too few preview angles for thorough 3D inspection.",
                      "Export at least isometric, front, top, and right views.", 8)

        for pv in previews:
            if pv.get("exists") and pv.get("size_bytes", 0) < 10000:
                add_issue("preview_file_too_small", "warn",
                          f"Preview file unusually small: {pv.get('path')}",
                          "Re-export BMP — the file may be incomplete.", 5)
            w, h = pv.get("width"), pv.get("height")
            if w and h and (w < 640 or h < 480):
                add_issue("preview_resolution_low", "warn",
                          f"Preview resolution low ({w}x{h}): {pv.get('path')}",
                          "Use at least 1600x1000 for review screenshots.", 4)

        for out in expected:
            if out.get("exists") and out.get("size_bytes", 0) < 1024:
                add_issue("output_file_too_small", "warn",
                          f"Output file suspiciously small: {out.get('path')}",
                          "Check if export completed or left an empty file.", 6)

        score = max(0, min(100, score))
        if hard_fail:
            status = "fail"
        elif issues:
            status = "warn"
        else:
            status = "pass"

        return {
            "status": status,
            "score": score,
            "issues": issues,
            "recommendations": recommendations,
            "manual_review_required": True,
            "manual_review_reason": (
                "Rule-based checks can only detect obvious failures. "
                "Human or visual-model review of preview images is still needed "
                "to confirm geometry matches design intent."
            ),
        }

    def run_review(self, output_dir: str, basename: str = "review",
                   views: Optional[List[str]] = None,
                   expected_outputs: Optional[List[str]] = None) -> Dict:
        """
        Generate multi-view BMP previews and a structured JSON review report.

        Args:
            output_dir: Directory for BMP previews and review_report.json.
            basename: Output filename prefix.
            views: List of view names (default: isometric, front, top, right).
            expected_outputs: List of file paths that should exist (for verification).

        Returns:
            Result dict with report_path, evaluation (pass/warn/fail + score),
            checks, and issues.
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            output_dir = os.path.abspath(os.path.expandvars(output_dir))
            os.makedirs(output_dir, exist_ok=True)
            views = views or ["isometric", "front", "top", "right"]

            # Force rebuild and zoom
            doc.ForceRebuild3(False)
            self._zoom_to_fit(doc)

            # Export previews
            preview_paths = []
            for view in views:
                path = os.path.join(output_dir, f"{basename}_{view}.bmp")
                try:
                    saved = self._save_bmp(doc, path, view)
                    preview_paths.append(saved)
                except Exception as exc:
                    logger.warning(f"Preview {view} failed: {exc}")

            # Inspect previews
            previews = [self._inspect_bmp(p) for p in preview_paths]

            # Check expected outputs
            expected_info = []
            for ep in (expected_outputs or []):
                ep = os.path.abspath(os.path.expandvars(ep))
                expected_info.append({
                    "path": ep,
                    "exists": os.path.exists(ep),
                    "size_bytes": os.path.getsize(ep) if os.path.exists(ep) else 0,
                })

            # Collect model summary
            summary = self._collect_model_summary(doc)

            # Build checks
            checks = {
                "model_available": doc is not None,
                "previews_created": all(p["exists"] and p["size_bytes"] > 0 for p in previews),
                "previews_not_blank": all(not p["likely_blank"] for p in previews),
                "expected_outputs_exist": (
                    all(e["exists"] and e["size_bytes"] > 0 for e in expected_info)
                    if expected_info else None
                ),
                "feature_summary_available": "feature_error" not in summary,
            }

            report = {
                "model": summary,
                "previews": previews,
                "expected_outputs": expected_info,
                "checks": checks,
            }
            report["evaluation"] = self._evaluate_report(report)

            # Write JSON report
            report_path = os.path.join(output_dir, f"{basename}_review_report.json")
            with open(report_path, "w", encoding="utf-8") as f:
                json.dump(report, f, ensure_ascii=False, indent=2)

            # Build result message
            ev = report["evaluation"]
            issues_str = "; ".join(f"[{i['severity']}] {i['code']}: {i['message']}"
                                   for i in ev["issues"][:5])
            if len(ev["issues"]) > 5:
                issues_str += f" ... (+{len(ev['issues']) - 5} more)"

            return self._result(
                True,
                f"Review: {ev['status'].upper()} (score={ev['score']}/100). "
                f"Previews: {len(previews)}/{len(views)}. "
                f"{'Issues: ' + issues_str if issues_str else 'No rule-based issues.'}",
                SwErrors.swSuccess,
                {
                    "report_path": report_path,
                    "evaluation": ev,
                    "checks": checks,
                    "preview_count": len(previews),
                    "views_exported": views,
                }
            )

        except Exception as e:
            logger.error(f"Review error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Review error: {e}", SwErrors.swUnknownError,
                              {"traceback": traceback.format_exc()})

    # ========================================================================
    # Enhanced Appearance (P1)
    # ========================================================================

    def set_appearance_enhanced(self, color: str, target: str = "document",
                                component_keyword: str = None) -> Dict:
        """
        Set appearance color with preset palette support and multi-interface fallback.

        Args:
            color: Preset name (e.g. "iron_red"), hex "#RRGGBB", or RGB tuple.
            target: "document" or "component".
            component_keyword: Component name keyword (required for target="component").

        Returns:
            Result dictionary.
        """
        import re

        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Resolve color to RGB 0-1
            if isinstance(color, str):
                color_str = PRESET_COLORS.get(color, color).strip()
                match = re.fullmatch(r"#?([0-9a-fA-F]{6})", color_str)
                if not match:
                    return self._result(False,
                        f"Unknown color: '{color}'. Use preset names ({', '.join(PRESET_COLORS.keys())}) or #RRGGBB hex.",
                        SwErrors.swInvalidInput)
                hex_val = match.group(1)
                rgb = tuple(int(hex_val[i:i+2], 16) / 255.0 for i in (0, 2, 4))
            elif len(color) == 3:
                if max(color) > 1:
                    rgb = tuple(float(v) / 255.0 for v in color)
                else:
                    rgb = tuple(float(v) for v in color)
            else:
                return self._result(False, "Color must be name, #RRGGBB, or 3-element tuple.",
                                  SwErrors.swInvalidInput)

            r, g, b = rgb
            # Material property values: R,G,B, ambient, diffuse, specular, shininess, transparency, emission
            mat_values = [r, g, b, 0.35, 0.75, 0.45, 0.35, 0.0, 0.0]

            target_obj = None
            if target == "component":
                if not component_keyword:
                    return self._result(False, "component_keyword required for component target.",
                                      SwErrors.swInvalidInput)
                if doc.GetType() != 2:
                    return self._result(False, "Component appearance requires an active assembly.",
                                      SwErrors.swInvalidInput)
                # Find component by keyword
                target_obj = self._find_component_by_keyword(doc, component_keyword)
                if target_obj is None:
                    return self._result(False,
                        f"Component containing '{component_keyword}' not found.",
                        SwErrors.swSelectionError)
            else:
                target_obj = doc

            # Try multiple COM interfaces for robustness
            ok = False
            methods_tried = []

            # Method 1: SetMaterialPropertyValues2
            try:
                rv = target_obj.SetMaterialPropertyValues2(mat_values, 0, "")
                ok = bool(rv) if rv is not None else True
                methods_tried.append("SetMaterialPropertyValues2")
            except Exception:
                pass

            # Method 2: ISetMaterialPropertyValues2
            if not ok:
                try:
                    rv = target_obj.ISetMaterialPropertyValues2(mat_values, 0, "")
                    ok = bool(rv) if rv is not None else True
                    methods_tried.append("ISetMaterialPropertyValues2")
                except Exception:
                    pass

            # Method 3: MaterialPropertyValues property
            if not ok:
                try:
                    target_obj.MaterialPropertyValues = mat_values
                    ok = True
                    methods_tried.append("MaterialPropertyValues")
                except Exception:
                    pass

            doc.ForceRebuild3(False)

            return self._result(
                ok,
                f"Appearance {'applied' if ok else 'failed'}: {color} → {target} "
                f"(methods: {methods_tried})",
                SwErrors.swSuccess if ok else SwErrors.swFeatureError,
                {
                    "color": color,
                    "rgb_01": list(rgb),
                    "target": target,
                    "methods_tried": methods_tried,
                    "component": component_keyword if target == "component" else None,
                }
            )

        except Exception as e:
            logger.error(f"Appearance error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Appearance error: {e}", SwErrors.swFeatureError)

    def _find_component_by_keyword(self, asm_doc, keyword: str):
        """Find an assembly component by keyword in its name."""
        try:
            components = []
            # Walk configuration components
            try:
                conf = asm_doc.GetActiveConfiguration()
                if conf:
                    root = conf.GetRootComponent3(True)
                    if root:
                        children = root.GetChildren()
                        if children:
                            components.extend(children)
            except Exception:
                pass

            for comp in components:
                try:
                    name = comp.Name2
                    if callable(name):
                        name = name()
                    if keyword.lower() in str(name).lower():
                        return comp
                except Exception:
                    continue
            return None
        except Exception:
            return None
