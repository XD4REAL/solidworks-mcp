"""
SolidWorks Automation Package
-----------------------------
Complete automation class combining all operations.

Enhanced for BWB aircraft modeling with:
- Advanced features: loft, revolve, sweep, shell, mirror, linear pattern
- Advanced sketches: spline, dimensions, geometric relations
- Reference geometry: planes, axes
- Assembly: mates, interference check
- Analysis: mass properties, measurement, bounding box
- Airfoil: DAT file import from UIUC database
"""

from .base import SolidWorksAutomation as _BaseAutomation
from .documents import DocumentOperations
from .sketches import SketchOperations
from .features import FeatureOperations

# Enhanced modules
from .sketches_advanced import SketchAdvancedOperations
from .features_advanced import FeatureAdvancedOperations
from .reference import ReferenceGeometryOperations
from .assembly import AssemblyOperations
from .analysis import AnalysisOperations
from .airfoil import AirfoilOperations
from .curves import CurveOperations
from .selection import SelectionOperations
from .screenshot import ScreenshotOperations
from .export import ExportOperations
from .review import ReviewOperations


class SolidWorksAutomation(_BaseAutomation, DocumentOperations,
                           SketchOperations, FeatureOperations,
                           SketchAdvancedOperations,
                           FeatureAdvancedOperations,
                           ReferenceGeometryOperations,
                           AssemblyOperations,
                           AnalysisOperations,
                           AirfoilOperations,
                           CurveOperations,
                           SelectionOperations,
                           ScreenshotOperations,
                           ExportOperations,
                           ReviewOperations):
    """
    Enhanced SolidWorks automation class.

    Combines all operation mixins:
    - Base: Connection, document access, utilities
    - Documents: Create, open, save, close documents
    - Sketches: Create sketches, draw 2D geometry (lines, circles, rectangles, arcs, polygons)
    - Features: Extrude, cut, fillet, chamfer, list features
    - SketchAdvanced: Spline, dimensions, geometric relations, sketch rotate
    - FeatureAdvanced: Loft, revolve, sweep, shell, mirror, linear pattern, draft
    - ReferenceGeometry: Reference planes, axes
    - Assembly: Mates, interference check
    - Analysis: Mass properties, measurement, bounding box
    - Airfoil: DAT file import from UIUC database
    - Curves: XYZ file import, composite curves (smooth spline via "Insert Curve Through XYZ")
    - Export: Multi-format export (STEP, STL, IGES, Parasolid)
    - Review: Multi-view BMP previews and structured JSON review report

    Example:
        sw = SolidWorksAutomation()
        sw.connect()
        sw.create_new_part()
        sw.import_airfoil_dat("C:/airfoils/e398.dat", chord_mm=167)
        sw.create_reference_plane("offset", "Right", 100)
        sw.create_sketch("Front")
        sw.loft(["Sketch1", "Sketch2", "Sketch3"])
        sw.mirror("Right", mirror_body=True)
    """
    pass


__all__ = [
    "SolidWorksAutomation",
    "DocumentOperations",
    "SketchOperations",
    "FeatureOperations",
    "SketchAdvancedOperations",
    "FeatureAdvancedOperations",
    "ReferenceGeometryOperations",
    "AssemblyOperations",
    "AnalysisOperations",
    "AirfoilOperations",
    "CurveOperations",
    "SelectionOperations",
    "ScreenshotOperations",
    "ExportOperations",
    "ReviewOperations",
]
