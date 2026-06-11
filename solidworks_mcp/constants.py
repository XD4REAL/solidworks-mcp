"""
SolidWorks MCP Constants
------------------------
All constants, enums, and error codes for SolidWorks automation.
"""

from enum import IntEnum


# ============================================================================
# Error Codes
# ============================================================================

class SwErrors(IntEnum):
    """SolidWorks MCP error codes"""
    swSuccess = 0
    swFileNotFoundError = 2
    swFileLoadError = 3
    swFileSaveError = 4
    swInvalidFileType = 5
    swConnectionError = 100
    swNoActiveDocument = 101
    swSketchError = 102
    swFeatureError = 103
    swSelectionError = 104
    swSolidWorksNotFound = 105
    swTemplateNotFound = 106
    swInvalidInput = 107
    swSimulationError = 108
    swExportError = 109
    swUnknownError = 999


# ============================================================================
# Document Types
# ============================================================================

class SwDocumentTypes(IntEnum):
    """SolidWorks document types"""
    swDocNONE = 0
    swDocPART = 1
    swDocASSEMBLY = 2
    swDocDRAWING = 3


# ============================================================================
# Plane Names
# ============================================================================

class SwPlanes:
    """
    Standard SolidWorks plane names with language auto-detection.

    SolidWorks uses localized plane names depending on the UI language.
    This class tries all known translations for each plane name and caches
    the first one that works for the current SW instance.

    Supported languages:
    - English: "Front Plane", "Top Plane", "Right Plane"
    - Chinese (Simplified): "前视基准面", "上视基准面", "右视基准面"
    """

    # English names (default)
    FRONT_EN = "Front Plane"
    TOP_EN = "Top Plane"
    RIGHT_EN = "Right Plane"

    # Chinese (Simplified) names
    FRONT_CN = "前视基准面"
    TOP_CN = "上视基准面"
    RIGHT_CN = "右视基准面"

    # All candidate names in priority order (CN first since it's the common mismatch case)
    _candidates = {
        "front": ["前视基准面", "Front Plane"],
        "top": ["上视基准面", "Top Plane"],
        "right": ["右视基准面", "Right Plane"],
    }

    _detected_names = {}  # Cache: {"front": "前视基准面", ...}
    _detection_done = False

    # Class-level attributes with English defaults (overridden after detection)
    FRONT = FRONT_EN
    TOP = TOP_EN
    RIGHT = RIGHT_EN

    @classmethod
    def _select_plane_by_name(cls, doc, name: str) -> bool:
        """
        Try to select a plane by name in the given document.

        Args:
            doc: Active SolidWorks document (ModelDoc2)
            name: Plane name to try

        Returns:
            True if selection succeeded
        """
        try:
            import win32com.client
            import pythoncom
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
            result = doc.Extension.SelectByID2(
                name, "PLANE", 0, 0, 0, False, 0, empty_callout, 0
            )
            if result:
                doc.ClearSelection2(True)
                return True
        except:
            pass
        return False

    @classmethod
    def _detect(cls, doc) -> None:
        """
        Detect plane names using the given document object.

        Tries all candidate names for each plane and caches the first match.

        Args:
            doc: Active SolidWorks ModelDoc2 object
        """
        if cls._detection_done:
            return

        for key, candidates in cls._candidates.items():
            for name in candidates:
                if cls._select_plane_by_name(doc, name):
                    cls._detected_names[key] = name
                    break
            # Fallback to English if none worked
            if key not in cls._detected_names:
                cls._detected_names[key] = candidates[-1]

        # Update class attributes
        cls.FRONT = cls._detected_names.get("front", cls.FRONT_EN)
        cls.TOP = cls._detected_names.get("top", cls.TOP_EN)
        cls.RIGHT = cls._detected_names.get("right", cls.RIGHT_EN)
        cls._detection_done = True

    @classmethod
    def detect_from_doc(cls, doc) -> None:
        """
        Public method: explicitly run plane name detection with given document.
        Call this after creating/opening a document to ensure correct names.
        """
        cls._detect(doc)

    @classmethod
    def get(cls, name: str) -> str:
        """
        Get plane name from short name.

        If detection hasn't been run yet via detect_from_doc(), returns
        the English default. Call detect_from_doc(doc) first for reliable
        localization.
        """
        plane_map = {
            "front": cls.FRONT,
            "top": cls.TOP,
            "right": cls.RIGHT,
        }
        return plane_map.get(name.lower(), cls.FRONT)

    @classmethod
    def all(cls) -> list:
        """Get all plane names"""
        return [cls.FRONT, cls.TOP, cls.RIGHT]

    @classmethod
    def reset(cls):
        """Reset language detection (useful for testing or language switch)"""
        cls._detected_names = {}
        cls._detection_done = False
        cls.FRONT = cls.FRONT_EN
        cls.TOP = cls.TOP_EN
        cls.RIGHT = cls.RIGHT_EN


# ============================================================================
# Feature End Conditions
# ============================================================================

class SwEndConditions(IntEnum):
    """Extrusion end conditions"""
    swEndCondBlind = 0
    swEndCondThroughAll = 1
    swEndCondThroughAllBoth = 2
    swEndCondThroughNext = 3
    swEndCondUpToVertex = 4
    swEndCondUpToSurface = 5
    swEndCondMidPlane = 6
    swEndCondOffsetFromSurface = 7


# ============================================================================
# Mate Types
# ============================================================================

class SwMateTypes(IntEnum):
    """Assembly mate types"""
    swMateCOINCIDENT = 0
    swMateCONCENTRIC = 1
    swMatePERPENDICULAR = 2
    swMatePARALLEL = 3
    swMateTANGENT = 4
    swMateDISTANCE = 5
    swMateANGLE = 6
    swMateLOCK = 16
    swMateWIDTH = 18


# ============================================================================
# View Types
# ============================================================================

class SwViews:
    """Standard view orientations"""
    FRONT = ("*Front", 1)
    BACK = ("*Back", 2)
    LEFT = ("*Left", 3)
    RIGHT = ("*Right", 4)
    TOP = ("*Top", 5)
    BOTTOM = ("*Bottom", 6)
    ISOMETRIC = ("*Isometric", 7)
    TRIMETRIC = ("*Trimetric", 8)
    DIMETRIC = ("*Dimetric", 9)
    
    @classmethod
    def get(cls, name: str):
        """Get view tuple from name"""
        view_map = {
            "front": cls.FRONT,
            "back": cls.BACK,
            "left": cls.LEFT,
            "right": cls.RIGHT,
            "top": cls.TOP,
            "bottom": cls.BOTTOM,
            "isometric": cls.ISOMETRIC,
            "trimetric": cls.TRIMETRIC,
            "dimetric": cls.DIMETRIC,
        }
        return view_map.get(name.lower(), cls.ISOMETRIC)


# ============================================================================
# File Extensions
# ============================================================================

class SwFileTypes:
    """SolidWorks file extensions"""
    PART = ".sldprt"
    ASSEMBLY = ".sldasm"
    DRAWING = ".slddrw"
    PART_TEMPLATE = ".prtdot"
    ASSEMBLY_TEMPLATE = ".asmdot"
    DRAWING_TEMPLATE = ".drwdot"
    
    # Export formats
    STEP = ".step"
    STEP_ALT = ".stp"
    STL = ".stl"
    IGES = ".igs"
    PARASOLID = ".x_t"
    DXF = ".dxf"
    DWG = ".dwg"
    PDF = ".pdf"
    
    @classmethod
    def is_valid_part(cls, ext: str) -> bool:
        return ext.lower() == cls.PART
    
    @classmethod
    def is_valid_export(cls, ext: str) -> bool:
        valid = [cls.STEP, cls.STEP_ALT, cls.STL, cls.IGES, cls.PARASOLID, cls.DXF, cls.DWG, cls.PDF]
        return ext.lower() in valid


# ============================================================================
# Selection Types
# ============================================================================

class SwSelectType:
    """Entity selection types for SelectByID2"""
    FACE = "FACE"
    EDGE = "EDGE"
    VERTEX = "VERTEX"
    PLANE = "PLANE"
    AXIS = "AXIS"
    SKETCH = "SKETCH"
    SKETCHSEGMENT = "SKETCHSEGMENT"
    SKETCHPOINT = "SKETCHPOINT"
    BODYFEATURE = "BODYFEATURE"
    COMPONENT = "COMPONENT"
    EXTSKETCHSEGMENT = "EXTSKETCHSEGMENT"


# ============================================================================
# Default Values
# ============================================================================

class Defaults:
    """Default values for operations"""
    EXTRUDE_DEPTH_MM = 10.0
    FILLET_RADIUS_MM = 2.0
    CHAMFER_DISTANCE_MM = 2.0
    CIRCLE_RADIUS_MM = 25.0
    RECTANGLE_WIDTH_MM = 100.0
    RECTANGLE_HEIGHT_MM = 50.0
    
    CONNECTION_TIMEOUT = 120  # seconds
    RETRY_INTERVAL = 5  # seconds
    MAX_RETRIES = 3
