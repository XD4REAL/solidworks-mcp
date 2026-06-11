"""
SolidWorks MCP Server
---------------------
Main MCP server entry point with all tools.

Version: 5.0.0 (Enhanced for BWB aircraft modeling)
Original Author: Samsaam Ali Baig
Enhanced by: Claude Code with 14 additional tools for advanced modeling

Fixes v4.0.0:
- execute_python now captures stdout/stderr
- FeatureExtrusion2 with correct 23 params for SW 2025
- list_features: property access instead of method calls
- extrude_sketch: proper sketch close + select before extrude
- cut_extrude: proper sketch handling
- NEW: close_sketch tool
- NEW: get_sketch_status tool for diagnostics
"""

import io
import sys
import json
import logging
import traceback
from typing import Dict
from pathlib import Path

# MCP imports
from mcp.server import Server
from mcp.server.stdio import stdio_server
from mcp.types import Tool, TextContent

# Local imports
from .automation import SolidWorksAutomation
from .constants import SwErrors
from .config import get_config, save_config
from .utils import get_solidworks_info, set_default_unit

# Configure logging
config = get_config()
LOG_FILE = Path(__file__).parent / config.log_file

logging.basicConfig(
    level=config.get_log_level_int(),
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[logging.FileHandler(LOG_FILE, encoding='utf-8')]
)
logger = logging.getLogger("SolidWorksMCP")

# ============================================================================
# Global Instances
# ============================================================================

sw_automation = SolidWorksAutomation()
server = Server("solidworks-mcp-server")


# ============================================================================
# Tool Definitions
# ============================================================================

@server.list_tools()
async def list_tools() -> list[Tool]:
    """List all available SolidWorks tools"""
    return [
        # Connection Tools
        Tool(
            name="connect_solidworks",
            description="Connect to SolidWorks. Launches if not running.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="get_solidworks_info",
            description="Get SolidWorks installation information.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        
        # Document Tools
        Tool(
            name="create_new_part",
            description="Create a new part document.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="create_new_assembly",
            description="Create a new assembly document.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="open_document",
            description="Open an existing SolidWorks document.",
            inputSchema={
                "type": "object",
                "properties": {
                    "filepath": {"type": "string", "description": "Path to file"}
                },
                "required": ["filepath"]
            }
        ),
        Tool(
            name="save_document",
            description="Save the active document.",
            inputSchema={
                "type": "object",
                "properties": {
                    "filepath": {"type": "string", "description": "Path to save (optional for Save As)"}
                },
                "required": []
            }
        ),
        Tool(
            name="close_document",
            description="Close the active document.",
            inputSchema={
                "type": "object",
                "properties": {
                    "save": {"type": "boolean", "default": False, "description": "Save before closing"}
                },
                "required": []
            }
        ),
        Tool(
            name="get_document_info",
            description="Get information about the active document.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="list_open_documents",
            description="List all open documents.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        
        # Sketch Tools
        Tool(
            name="create_sketch",
            description="Create a new sketch on a plane.",
            inputSchema={
                "type": "object",
                "properties": {
                    "plane": {
                        "type": "string",
                        "default": "Front",
                        "description": "Plane to sketch on: 'Front', 'Top', 'Right' for standard planes, or exact name of a reference plane (e.g., '基准面1')"
                    }
                },
                "required": []
            }
        ),
        Tool(
            name="create_sketch_on_face",
            description="Create a new sketch on an existing body face (by 3D coordinates). Use for cut-extrude on faces instead of reference planes.",
            inputSchema={
                "type": "object",
                "properties": {
                    "x": {"type": "number", "default": 0, "description": "X coordinate on the face"},
                    "y": {"type": "number", "default": 0, "description": "Y coordinate on the face"},
                    "z": {"type": "number", "default": 0, "description": "Z coordinate on the face"},
                    "unit": {"type": "string", "description": "Unit (mm, inch, m)"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_line",
            description="Draw a line in the active sketch.",
            inputSchema={
                "type": "object",
                "properties": {
                    "x1": {"type": "number", "default": 0, "description": "Start X"},
                    "y1": {"type": "number", "default": 0, "description": "Start Y"},
                    "x2": {"type": "number", "default": 100, "description": "End X"},
                    "y2": {"type": "number", "default": 0, "description": "End Y"},
                    "unit": {"type": "string", "description": "Unit (mm, inch, m)"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_circle",
            description="Draw a circle in the active sketch.",
            inputSchema={
                "type": "object",
                "properties": {
                    "x": {"type": "number", "default": 0, "description": "Center X"},
                    "y": {"type": "number", "default": 0, "description": "Center Y"},
                    "radius": {"type": "number", "default": 25, "description": "Radius"},
                    "unit": {"type": "string", "description": "Unit (mm, inch, m)"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_rectangle",
            description="Draw a rectangle in the active sketch.",
            inputSchema={
                "type": "object",
                "properties": {
                    "x1": {"type": "number", "default": -50, "description": "First corner X"},
                    "y1": {"type": "number", "default": -25, "description": "First corner Y"},
                    "x2": {"type": "number", "default": 50, "description": "Second corner X"},
                    "y2": {"type": "number", "default": 25, "description": "Second corner Y"},
                    "unit": {"type": "string", "description": "Unit (mm, inch, m)"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_arc",
            description="Draw an arc by center and angles.",
            inputSchema={
                "type": "object",
                "properties": {
                    "cx": {"type": "number", "default": 0, "description": "Center X"},
                    "cy": {"type": "number", "default": 0, "description": "Center Y"},
                    "radius": {"type": "number", "default": 25, "description": "Radius"},
                    "start_angle": {"type": "number", "default": 0, "description": "Start angle (degrees)"},
                    "end_angle": {"type": "number", "default": 90, "description": "End angle (degrees)"},
                    "unit": {"type": "string", "description": "Unit for radius"}
                },
                "required": []
            }
        ),
        Tool(
            name="draw_polygon",
            description="Draw a regular polygon.",
            inputSchema={
                "type": "object",
                "properties": {
                    "cx": {"type": "number", "default": 0, "description": "Center X"},
                    "cy": {"type": "number", "default": 0, "description": "Center Y"},
                    "radius": {"type": "number", "default": 25, "description": "Radius"},
                    "sides": {"type": "integer", "default": 6, "description": "Number of sides (3-100)"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        
        # Feature Tools
        Tool(
            name="extrude_sketch",
            description="Extrude the active sketch (Boss-Extrude).",
            inputSchema={
                "type": "object",
                "properties": {
                    "depth": {"type": "number", "default": 10, "description": "Extrusion depth"},
                    "both_directions": {"type": "boolean", "default": False, "description": "Extrude in both directions"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="cut_extrude",
            description="Cut extrude to remove material.",
            inputSchema={
                "type": "object",
                "properties": {
                    "depth": {"type": "number", "default": 10, "description": "Cut depth"},
                    "through_all": {"type": "boolean", "default": False, "description": "Cut through all"},
                    "both_directions": {"type": "boolean", "default": False, "description": "Cut both directions"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="fillet_edges",
            description="Add fillet to selected edges.",
            inputSchema={
                "type": "object",
                "properties": {
                    "radius": {"type": "number", "default": 2, "description": "Fillet radius"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="chamfer_edges",
            description="Add chamfer to selected edges.",
            inputSchema={
                "type": "object",
                "properties": {
                    "distance": {"type": "number", "default": 2, "description": "Chamfer distance"},
                    "angle": {"type": "number", "default": 45, "description": "Chamfer angle (degrees)"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="list_features",
            description="List all features in the model.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        
        # Sketch Management Tools
        Tool(
            name="close_sketch",
            description="Close/exit the active sketch. Call this before extrude if sketch is still open.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="get_sketch_status",
            description="Get diagnostic info: active sketch state, sketch count, sketch names in feature tree.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        
        # Utility Tools
        Tool(
            name="set_units",
            description="Set default unit for dimensions.",
            inputSchema={
                "type": "object",
                "properties": {
                    "unit": {
                        "type": "string",
                        "enum": ["mm", "inch", "m", "cm"],
                        "description": "Default unit"
                    }
                },
                "required": ["unit"]
            }
        ),
        Tool(
            name="execute_python",
            description="Execute custom Python code with stdout capture. Access 'sw' (app), 'doc' (active document). Use print() for debug output.",
            inputSchema={
                "type": "object",
                "properties": {
                    "code": {"type": "string", "description": "Python code to execute"}
                },
                "required": ["code"]
            }
        ),

        # ====================================================================
        # ENHANCED TOOLS v5.0 — Advanced Modeling for BWB Aircraft
        # ====================================================================

        # -- Advanced Sketch Tools --
        Tool(
            name="draw_spline",
            description="Draw a spline curve through a list of points. For W-shaped trailing edges and smooth transitions.",
            inputSchema={
                "type": "object",
                "properties": {
                    "points": {"type": "array", "description": "List of [x,y] point pairs. Example: [[0,0],[10,5],[20,-3],[30,0]]"},
                    "unit": {"type": "string", "description": "Unit (mm, inch, m)"}
                },
                "required": []
            }
        ),
        Tool(
            name="add_dimension",
            description="Add a dimension to the active sketch for parametric control.",
            inputSchema={
                "type": "object",
                "properties": {
                    "entity_type": {"type": "string", "default": "distance", "description": "distance, diameter, radius, angle"},
                    "x1": {"type": "number", "default": -50, "description": "First ref X"},
                    "y1": {"type": "number", "default": 0, "description": "First ref Y"},
                    "x2": {"type": "number", "default": 50, "description": "Second ref X"},
                    "y2": {"type": "number", "default": 0, "description": "Second ref Y"},
                    "text_x": {"type": "number", "default": 0, "description": "Dimension text X position"},
                    "text_y": {"type": "number", "default": 20, "description": "Dimension text Y position"},
                    "value": {"type": "number", "description": "Specific dimension value (omit for driven)"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="add_relation",
            description="Add geometric relation (constraint) to sketch entities. horizontal, vertical, parallel, perpendicular, tangent, concentric, coincident, equal, fix, midpoint, collinear.",
            inputSchema={
                "type": "object",
                "properties": {
                    "relation_type": {"type": "string", "description": "Relation type"},
                    "entity1_name": {"type": "string", "default": "", "description": "First entity name"},
                    "entity2_name": {"type": "string", "default": "", "description": "Second entity name"}
                },
                "required": []
            }
        ),
        Tool(
            name="rotate_sketch",
            description="Rotate active sketch around a point. For wing twist (negative washout).",
            inputSchema={
                "type": "object",
                "properties": {
                    "angle_deg": {"type": "number", "default": -3, "description": "Rotation angle in degrees"},
                    "center_x": {"type": "number", "default": 0, "description": "Pivot X"},
                    "center_y": {"type": "number", "default": 0, "description": "Pivot Y"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),

        # -- Advanced Feature Tools --
        Tool(
            name="loft",
            description="【CRITICAL for BWB】Create a loft through multiple sketch profiles. For multi-section airfoil transitions along the wingspan.",
            inputSchema={
                "type": "object",
                "properties": {
                    "profile_names": {"type": "array", "description": "Sketch names in order. None = auto-detect all sketches."},
                    "guide_curve_names": {"type": "array", "description": "Optional guide curves"},
                    "start_constraint": {"type": "string", "default": "none", "description": "none, normal, direction"},
                    "end_constraint": {"type": "string", "default": "none", "description": "none, normal, direction"},
                    "merge": {"type": "boolean", "default": True, "description": "Merge with existing body"}
                },
                "required": []
            }
        ),
        Tool(
            name="revolve",
            description="Revolve a sketch profile around a centerline axis.",
            inputSchema={
                "type": "object",
                "properties": {
                    "angle_deg": {"type": "number", "default": 360, "description": "Revolution angle"},
                    "both_directions": {"type": "boolean", "default": False},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="sweep",
            description="Sweep a profile along a path sketch.",
            inputSchema={
                "type": "object",
                "properties": {
                    "path_sketch_name": {"type": "string", "description": "Path sketch name (auto-detects if omitted)"},
                    "merge": {"type": "boolean", "default": True}
                },
                "required": []
            }
        ),
        Tool(
            name="shell",
            description="Hollow out a solid body with uniform wall thickness. For BWB hollow wing structure.",
            inputSchema={
                "type": "object",
                "properties": {
                    "thickness": {"type": "number", "default": 1.2, "description": "Wall thickness"},
                    "face_to_remove": {"type": "string", "default": "", "description": "Face to leave open"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="mirror",
            description="Mirror features or body across a plane. For symmetric wing creation. Two modes: specify feature_name+plane, or set use_selection=True and manually select first.",
            inputSchema={
                "type": "object",
                "properties": {
                    "plane": {"type": "string", "default": "Right", "description": "Mirror plane: Front, Top, Right"},
                    "feature_name": {"type": "string", "description": "Feature to mirror (e.g., '凸台-拉伸1'). None = entire body."},
                    "mirror_body": {"type": "boolean", "default": True, "description": "Mirror entire solid body"},
                    "use_selection": {"type": "boolean", "default": False, "description": "Use user's manual selection instead"}
                },
                "required": []
            }
        ),
        Tool(
            name="linear_pattern",
            description="Create linear pattern of features. For triangular grid ribs and battery slots.",
            inputSchema={
                "type": "object",
                "properties": {
                    "direction": {"type": "string", "default": "x", "description": "x, y, z, -x, -y, -z"},
                    "count": {"type": "integer", "default": 10, "description": "Number of instances"},
                    "spacing": {"type": "number", "default": 20, "description": "Spacing between instances"},
                    "feature_name": {"type": "string", "description": "Feature to pattern (auto-selects last if omitted)"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="draft",
            description="Add draft angle to faces. For dovetail joints and motor mount slots.",
            inputSchema={
                "type": "object",
                "properties": {
                    "angle_deg": {"type": "number", "default": 2, "description": "Draft angle in degrees"},
                    "neutral_plane": {"type": "string", "default": "Top", "description": "Neutral plane"},
                    "face_names": {"type": "array", "description": "Faces to draft"}
                },
                "required": []
            }
        ),

        # -- Reference Geometry Tools --
        Tool(
            name="create_reference_plane",
            description="Create a reference plane. Critical for BWB: offset planes at span stations for multi-section lofting.",
            inputSchema={
                "type": "object",
                "properties": {
                    "plane_type": {"type": "string", "default": "offset", "description": "offset, angle, parallel, three_point"},
                    "reference": {"type": "string", "default": "Right", "description": "Reference plane: Front, Top, Right"},
                    "distance": {"type": "number", "default": 100, "description": "Offset distance"},
                    "angle_deg": {"type": "number", "default": 0, "description": "Angle for angle type"},
                    "point_x": {"type": "number", "default": 0}, "point_y": {"type": "number", "default": 0}, "point_z": {"type": "number", "default": 0},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="create_axis",
            description="Create a reference axis from two intersecting planes.",
            inputSchema={
                "type": "object",
                "properties": {
                    "axis_type": {"type": "string", "default": "plane_intersection"},
                    "plane1": {"type": "string", "default": "Front"},
                    "plane2": {"type": "string", "default": "Right"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),

        # -- Assembly Tools --
        Tool(
            name="add_mate",
            description="Add a mate constraint in an assembly. coincident, concentric, parallel, perpendicular, tangent, distance, angle, lock.",
            inputSchema={
                "type": "object",
                "properties": {
                    "mate_type": {"type": "string", "default": "coincident"},
                    "entity1_name": {"type": "string", "default": ""}, "entity2_name": {"type": "string", "default": ""},
                    "entity1_type": {"type": "string", "default": "FACE"}, "entity2_type": {"type": "string", "default": "FACE"},
                    "distance": {"type": "number", "default": 0}, "angle_deg": {"type": "number", "default": 0},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="add_mate_from_selection",
            description="Add a mate using two user-selected entities. User clicks first face, Ctrl+clicks second face, then calls this. More reliable than add_mate because SW COM cannot enumerate faces.",
            inputSchema={
                "type": "object",
                "properties": {
                    "mate_type": {"type": "string", "default": "coincident", "description": "coincident, concentric, parallel, perpendicular, tangent, distance, angle, lock"},
                    "distance": {"type": "number", "default": 0},
                    "angle_deg": {"type": "number", "default": 0},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="add_component",
            description="Insert a part/sub-assembly into the active assembly. Use before add_mate.",
            inputSchema={
                "type": "object",
                "properties": {
                    "filepath": {"type": "string", "description": "Absolute path to .SLDPRT or .SLDASM file"},
                    "x": {"type": "number", "default": 0}, "y": {"type": "number", "default": 0}, "z": {"type": "number", "default": 0},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": ["filepath"]
            }
        ),
        Tool(
            name="interference_check",
            description="Check for interference between components. For verifying dovetail joints and bay clearances.",
            inputSchema={
                "type": "object",
                "properties": {
                    "component1": {"type": "string", "default": "", "description": "First component name (empty=all)"},
                    "component2": {"type": "string", "default": "", "description": "Second component name (empty=all)"},
                    "treat_as_solid": {"type": "boolean", "default": True}
                },
                "required": []
            }
        ),

        # -- Selection Tools (v5.1 key enhancement: "User selects, MCP acts" pattern) --
        Tool(
            name="get_selection",
            description="Read current user selection in SW. User clicks face/edge/body manually -> MCP reads its name/type. Critical because SW COM can't enumerate geometry.",
            inputSchema={"type": "object", "properties": {}, "required": []}
        ),
        Tool(
            name="select_by_name",
            description="Select an entity by its feature tree name. Use get_feature_tree to discover names.",
            inputSchema={
                "type": "object",
                "properties": {
                    "name": {"type": "string", "description": "Entity name (e.g. '前视基准面', '凸台-拉伸1')"},
                    "entity_type": {"type": "string", "default": "FACE", "description": "FACE, EDGE, PLANE, BODYFEATURE, SKETCH, COMPONENT, SOLIDBODY"},
                    "x": {"type": "number", "default": 0}, "y": {"type": "number", "default": 0}, "z": {"type": "number", "default": 0},
                    "append": {"type": "boolean", "default": False}
                },
                "required": ["name"]
            }
        ),
        Tool(
            name="get_feature_tree",
            description="List all features in the model. Use to discover entity names for select_by_name.",
            inputSchema={
                "type": "object",
                "properties": {
                    "max_depth": {"type": "integer", "default": 3, "description": "1-5"},
                    "include_system": {"type": "boolean", "default": False}
                },
                "required": []
            }
        ),

        # -- Analysis Tools --
        Tool(
            name="get_mass_properties",
            description="Get mass properties. For BWB: verify structural weight targets.",
            inputSchema={
                "type": "object",
                "properties": {
                    "unit": {"type": "string", "description": "Display unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="measure_distance",
            description="Measure distance between two points or entities. For verifying wingspan, chord, bay dimensions.",
            inputSchema={
                "type": "object",
                "properties": {
                    "x1": {"type": "number", "default": 0}, "y1": {"type": "number", "default": 0}, "z1": {"type": "number", "default": 0},
                    "x2": {"type": "number", "default": 0}, "y2": {"type": "number", "default": 0}, "z2": {"type": "number", "default": 100},
                    "entity1_name": {"type": "string", "default": ""}, "entity2_name": {"type": "string", "default": ""},
                    "entity1_type": {"type": "string", "default": "VERTEX"}, "entity2_type": {"type": "string", "default": "VERTEX"},
                    "unit": {"type": "string", "description": "Unit"}
                },
                "required": []
            }
        ),
        Tool(
            name="get_bounding_box",
            description="Get 3D bounding box. For verifying model fits within 220x220mm 3D print bed.",
            inputSchema={
                "type": "object",
                "properties": {
                    "unit": {"type": "string", "description": "Display unit"}
                },
                "required": []
            }
        ),

        # -- Airfoil Tools --
        Tool(
            name="import_airfoil_dat",
            description="【CRITICAL for BWB】Import a UIUC-format airfoil DAT file as a sketch curve. For Eppler 398, SG6042, NACA 2410.",
            inputSchema={
                "type": "object",
                "properties": {
                    "dat_path": {"type": "string", "default": "", "description": "Full path to .dat file"},
                    "airfoil_name": {"type": "string", "default": "", "description": "Pre-defined: e398, sg6042, naca2410"},
                    "chord_mm": {"type": "number", "description": "Chord length in mm"},
                    "unit": {"type": "string", "description": "Unit for chord"}
                },
                "required": []
            }
        ),
        Tool(
            name="download_airfoil",
            description="Download an airfoil DAT file from UIUC database. Supports: e398, sg6042, naca2410.",
            inputSchema={
                "type": "object",
                "properties": {
                    "airfoil_code": {"type": "string", "default": "e398", "description": "Airfoil code"}
                },
                "required": ["airfoil_code"]
            }
        ),

        # -- Curve Tools (BWB critical) --
        Tool(
            name="import_curve_xyz",
            description="【CRITICAL for BWB】Import a smooth spline curve from XYZ coordinates. Simulates 'Insert > Curve > Curve Through XYZ Points'. Creates smooth guide curves for lofting multi-section airfoil wings.",
            inputSchema={
                "type": "object",
                "properties": {
                    "file_path": {"type": "string", "default": "", "description": "Path to XYZ file (space/tab-separated: X Y Z per line)"},
                    "points": {"type": "array", "description": "List of [x, y, z] coordinate lists (alternative to file_path)"},
                    "unit": {"type": "string", "default": "mm", "description": "Unit for coordinates"}
                },
                "required": []
            }
        ),
        Tool(
            name="download_airfoil_via_browser",
            description="Download airfoil DAT data via browser (Playwright). Works when direct HTTP is blocked. Saves to local file for import.",
            inputSchema={
                "type": "object",
                "properties": {
                    "airfoil_code": {"type": "string", "description": "Airfoil code (e.g. ag35, e398, sg6042)"},
                    "save_dir": {"type": "string", "default": "D:/solidworks-mcp-enhanced/airfoils", "description": "Directory to save DAT file"}
                },
                "required": ["airfoil_code"]
            }
        ),
        Tool(
            name="save_airfoil_xyz",
            description="Convert airfoil DAT file to XYZ format for smooth curve import. Creates .xyz file for use with import_curve_xyz.",
            inputSchema={
                "type": "object",
                "properties": {
                    "airfoil_code": {"type": "string", "description": "Airfoil name"},
                    "dat_path": {"type": "string", "description": "Path to DAT file"},
                    "chord_mm": {"type": "number", "default": 250, "description": "Chord length in mm"},
                    "save_dir": {"type": "string", "default": "", "description": "Output directory"},
                    "unit": {"type": "string", "default": "mm"}
                },
                "required": ["dat_path"]
            }
        ),
        Tool(
            name="translate_curve",
            description="Translate (move) a curve or body by dx/dy/dz offset. For positioning airfoil curves at span stations.",
            inputSchema={
                "type": "object",
                "properties": {
                    "curve_name": {"type": "string", "description": "Name of curve/body to move"},
                    "dx": {"type": "number", "default": 0, "description": "X offset"},
                    "dy": {"type": "number", "default": 0, "description": "Y offset (span direction)"},
                    "dz": {"type": "number", "default": 0, "description": "Z offset (vertical)"},
                    "unit": {"type": "string", "default": "mm"}
                },
                "required": ["curve_name"]
            }
        ),
        Tool(
            name="copy_curve",
            description="Copy a curve/body with translation offset. For creating multiple airfoil sections.",
            inputSchema={
                "type": "object",
                "properties": {
                    "curve_name": {"type": "string", "description": "Name of feature to copy"},
                    "dx": {"type": "number", "default": 0},
                    "dy": {"type": "number", "default": 0},
                    "dz": {"type": "number", "default": 0},
                    "count": {"type": "integer", "default": 1, "description": "Number of copies"},
                    "unit": {"type": "string", "default": "mm"}
                },
                "required": ["curve_name"]
            }
        ),
        Tool(
            name="curve_to_surface",
            description="Extrude a curve into a surface body. For converting airfoil curves into wing surfaces.",
            inputSchema={
                "type": "object",
                "properties": {
                    "curve_name": {"type": "string", "description": "Name of curve to extrude"},
                    "direction": {"type": "string", "default": "z", "description": "Extrusion direction: x, y, z, -x, -y, -z"},
                    "depth": {"type": "number", "default": 100, "description": "Extrusion depth"},
                    "unit": {"type": "string", "default": "mm"}
                },
                "required": ["curve_name"]
            }
        ),
        Tool(
            name="take_screenshot",
            description="Take a screenshot of the SolidWorks viewport. Controls view orientation and zooms to fit before capture. Views: front, top, right, isometric.",
            inputSchema={
                "type": "object",
                "properties": {
                    "view": {"type": "string", "default": "isometric", "description": "View: front, top, right, isometric, iso"},
                    "zoom_fit": {"type": "boolean", "default": True},
                    "save_path": {"type": "string", "description": "Output path (default: auto-generated)"}
                },
                "required": []
            }
        ),

        # ====================================================================
        # P0 TOOLS v6.0 — Export + Review + Enhanced Appearance
        # ====================================================================

        Tool(
            name="export_document",
            description="Export the active document to STEP, STL, IGES, or Parasolid. Returns SolidWorks error/warning codes for diagnostics. STL quality is configurable for 3D printing.",
            inputSchema={
                "type": "object",
                "properties": {
                    "output_path": {"type": "string", "description": "Absolute output file path (e.g. C:/output/part.step)"},
                    "export_format": {"type": "string", "default": "step", "description": "Export format: step, stl, iges, parasolid"},
                    "stl_quality": {"type": "string", "default": "fine", "description": "STL quality: fine or coarse (STL only)"}
                },
                "required": ["output_path"]
            }
        ),
        Tool(
            name="run_review",
            description="【SELF-REVIEW】Export multi-view BMP previews (isometric/front/top/right) and generate a structured JSON review report with pass/warn/fail evaluation, score, issues list, and fix recommendations. Use after every modeling step to verify geometry.",
            inputSchema={
                "type": "object",
                "properties": {
                    "output_dir": {"type": "string", "description": "Directory for BMP previews and review_report.json"},
                    "basename": {"type": "string", "default": "review", "description": "Output filename prefix"},
                    "views": {"type": "array", "description": "View names to export. Default: ['isometric', 'front', 'top', 'right']"},
                    "expected_outputs": {"type": "array", "description": "List of expected file paths to verify (e.g. exported STEP/STL files)"}
                },
                "required": ["output_dir"]
            }
        ),
        Tool(
            name="set_appearance_enhanced",
            description="【ENHANCED】Set appearance color with preset palette (iron_red, armor_gold, dark_gunmetal, arc_blue, silver, carbon, black, white, etc.) or hex color. Supports document and component targets with multi-COM-interface fallback.",
            inputSchema={
                "type": "object",
                "properties": {
                    "color": {"type": "string", "description": "Preset name (iron_red, arc_blue, silver, carbon, etc.) or #RRGGBB hex color"},
                    "target": {"type": "string", "default": "document", "description": "document or component"},
                    "component_keyword": {"type": "string", "description": "Keyword in component name (required for target=component)"}
                },
                "required": ["color"]
            }
        ),
        Tool(
            name="list_mates",
            description="List all mates in the active assembly. Verifies mate types and helps debug assembly constraint issues.",
            inputSchema={
                "type": "object",
                "properties": {},
                "required": []
            }
        ),
    ]


# ============================================================================
# Result Formatter
# ============================================================================

def format_result(r: Dict) -> str:
    """Format result dictionary as readable text"""
    status = "SUCCESS" if r["success"] else "ERROR"
    lines = [f"[{status}] {r['message']}"]
    
    if not r["success"]:
        lines.append(f"Error Code: {r['error_code']} ({r['error_name']})")
    
    if r.get("data"):
        lines.append("Details: " + json.dumps(r["data"], indent=2))
    
    return "\n".join(lines)


# ============================================================================
# Tool Handlers
# ============================================================================

@server.call_tool()
async def call_tool(name: str, arguments: dict) -> list[TextContent]:
    """Handle MCP tool calls"""
    try:
        logger.info(f"Tool: {name}, Args: {arguments}")
        
        # Connection Tools
        if name == "connect_solidworks":
            result = sw_automation.connect()
        
        elif name == "get_solidworks_info":
            info = get_solidworks_info()
            result = {
                "success": info["found"],
                "message": f"SolidWorks {'found' if info['found'] else 'not found'}",
                "error_code": 0 if info["found"] else 105,
                "error_name": "swSuccess" if info["found"] else "swSolidWorksNotFound",
                "data": info
            }
        
        # Document Tools
        elif name == "create_new_part":
            result = sw_automation.create_new_part()
        
        elif name == "create_new_assembly":
            result = sw_automation.create_new_assembly()
        
        elif name == "open_document":
            result = sw_automation.open_document(arguments.get("filepath", ""))
        
        elif name == "save_document":
            result = sw_automation.save_document(arguments.get("filepath"))
        
        elif name == "close_document":
            result = sw_automation.close_document(arguments.get("save", False))
        
        elif name == "get_document_info":
            result = sw_automation.get_document_info()
        
        elif name == "list_open_documents":
            result = sw_automation.list_open_documents()
        
        # Sketch Tools
        elif name == "create_sketch":
            result = sw_automation.create_sketch(arguments.get("plane", "Front"))
        
        elif name == "create_sketch_on_face":
            result = sw_automation.create_sketch_on_face(
                arguments.get("x", 0),
                arguments.get("y", 0),
                arguments.get("z", 0),
                arguments.get("unit")
            )
        
        elif name == "draw_line":
            result = sw_automation.draw_line(
                arguments.get("x1", 0),
                arguments.get("y1", 0),
                arguments.get("x2", 100),
                arguments.get("y2", 0),
                arguments.get("unit")
            )
        
        elif name == "draw_circle":
            result = sw_automation.draw_circle(
                arguments.get("x", 0),
                arguments.get("y", 0),
                arguments.get("radius", 25),
                arguments.get("unit")
            )
        
        elif name == "draw_rectangle":
            result = sw_automation.draw_rectangle(
                arguments.get("x1", -50),
                arguments.get("y1", -25),
                arguments.get("x2", 50),
                arguments.get("y2", 25),
                arguments.get("unit")
            )
        
        elif name == "draw_arc":
            result = sw_automation.draw_arc_center(
                arguments.get("cx", 0),
                arguments.get("cy", 0),
                arguments.get("radius", 25),
                arguments.get("start_angle", 0),
                arguments.get("end_angle", 90),
                arguments.get("unit")
            )
        
        elif name == "draw_polygon":
            result = sw_automation.draw_polygon(
                arguments.get("cx", 0),
                arguments.get("cy", 0),
                arguments.get("radius", 25),
                arguments.get("sides", 6),
                arguments.get("unit")
            )
        
        # Feature Tools
        elif name == "extrude_sketch":
            result = sw_automation.extrude_sketch(
                arguments.get("depth", 10),
                arguments.get("both_directions", False),
                arguments.get("unit")
            )
        
        elif name == "cut_extrude":
            result = sw_automation.cut_extrude(
                arguments.get("depth", 10),
                arguments.get("through_all", False),
                arguments.get("both_directions", False),
                arguments.get("unit")
            )
        
        elif name == "fillet_edges":
            result = sw_automation.fillet_edges(
                arguments.get("radius", 2),
                arguments.get("unit")
            )
        
        elif name == "chamfer_edges":
            result = sw_automation.chamfer_edges(
                arguments.get("distance", 2),
                arguments.get("angle", 45),
                arguments.get("unit")
            )
        
        elif name == "list_features":
            result = _list_features_fixed()
        
        # Sketch Management Tools
        elif name == "close_sketch":
            result = _close_sketch_handler()
        
        elif name == "get_sketch_status":
            result = _get_sketch_status_handler()
        
        # Utility Tools
        elif name == "set_units":
            unit = arguments.get("unit", "mm")
            set_default_unit(unit)
            sw_automation._units.default_unit = unit
            result = {
                "success": True,
                "message": f"Default unit set to: {unit}",
                "error_code": 0,
                "error_name": "swSuccess",
                "data": {"unit": unit}
            }
        
        elif name == "execute_python":
            code = arguments.get("code", "")
            if not code:
                result = sw_automation._result(False, "Code is required", SwErrors.swInvalidInput)
            else:
                result = _execute_python_fixed(code)

        # ====================================================================
        # ENHANCED TOOL HANDLERS v5.0 — 14 New Tools
        # ====================================================================

        # -- Advanced Sketch Tools --
        elif name == "draw_spline":
            result = sw_automation.draw_spline(
                arguments.get("points"), arguments.get("unit"))

        elif name == "add_dimension":
            result = sw_automation.add_dimension(
                arguments.get("entity_type", "distance"),
                arguments.get("x1", -50), arguments.get("y1", 0),
                arguments.get("x2", 50), arguments.get("y2", 0),
                arguments.get("text_x", 0), arguments.get("text_y", 20),
                arguments.get("value"), arguments.get("unit"))

        elif name == "add_relation":
            result = sw_automation.add_relation(
                arguments.get("relation_type", "horizontal"),
                arguments.get("entity1_name", ""), arguments.get("entity2_name", ""))

        elif name == "rotate_sketch":
            result = sw_automation.rotate_sketch(
                arguments.get("angle_deg", -3),
                arguments.get("center_x", 0), arguments.get("center_y", 0),
                arguments.get("unit"))

        # -- Advanced Feature Tools --
        elif name == "loft":
            result = sw_automation.loft(
                arguments.get("profile_names"), arguments.get("guide_curve_names"),
                arguments.get("start_constraint", "none"),
                arguments.get("end_constraint", "none"),
                arguments.get("merge", True))

        elif name == "revolve":
            result = sw_automation.revolve(
                arguments.get("angle_deg", 360),
                arguments.get("both_directions", False), arguments.get("unit"))

        elif name == "sweep":
            result = sw_automation.sweep(
                arguments.get("path_sketch_name"), arguments.get("merge", True))

        elif name == "shell":
            result = sw_automation.shell(
                arguments.get("thickness", 1.2),
                arguments.get("face_to_remove", ""), arguments.get("unit"))

        elif name == "mirror":
            result = sw_automation.mirror(
                arguments.get("plane", "Right"),
                arguments.get("feature_name"),
                arguments.get("mirror_body", True),
                arguments.get("use_selection", False))

        elif name == "linear_pattern":
            result = sw_automation.linear_pattern(
                arguments.get("direction", "x"), arguments.get("count", 10),
                arguments.get("spacing", 20), arguments.get("feature_name"),
                arguments.get("unit"))

        elif name == "draft":
            result = sw_automation.draft(
                arguments.get("angle_deg", 2), arguments.get("neutral_plane", "Top"),
                arguments.get("face_names"))

        # -- Reference Geometry Tools --
        elif name == "create_reference_plane":
            result = sw_automation.create_reference_plane(
                arguments.get("plane_type", "offset"),
                arguments.get("reference", "Right"),
                arguments.get("distance", 100.0), arguments.get("angle_deg", 0.0),
                arguments.get("point_x", 0.0), arguments.get("point_y", 0.0),
                arguments.get("point_z", 0.0), arguments.get("unit"))

        elif name == "create_axis":
            result = sw_automation.create_axis(
                arguments.get("axis_type", "plane_intersection"),
                arguments.get("plane1", "Front"), arguments.get("plane2", "Right"),
                arguments.get("unit"))

        # -- Assembly Tools --
        elif name == "add_mate":
            result = sw_automation.add_mate(
                arguments.get("mate_type", "coincident"),
                arguments.get("entity1_name", ""), arguments.get("entity2_name", ""),
                arguments.get("entity1_type", "FACE"), arguments.get("entity2_type", "FACE"),
                arguments.get("distance", 0.0), arguments.get("angle_deg", 0.0),
                arguments.get("unit"))

        elif name == "add_mate_from_selection":
            result = sw_automation.add_mate_from_selection(
                arguments.get("mate_type", "coincident"),
                arguments.get("distance", 0.0),
                arguments.get("angle_deg", 0.0),
                arguments.get("unit"))

        elif name == "add_component":
            result = sw_automation.add_component(
                arguments.get("filepath", ""),
                arguments.get("x", 0), arguments.get("y", 0), arguments.get("z", 0),
                arguments.get("unit"))

        elif name == "interference_check":
            result = sw_automation.interference_check(
                arguments.get("component1", ""), arguments.get("component2", ""),
                arguments.get("treat_as_solid", True))

        # -- Selection Tools (v5.1) --
        elif name == "get_selection":
            result = sw_automation.get_selection()

        elif name == "select_by_name":
            result = sw_automation.select_by_name(
                arguments.get("name", ""),
                arguments.get("entity_type", "FACE"),
                arguments.get("x", 0), arguments.get("y", 0), arguments.get("z", 0),
                arguments.get("append", False))

        elif name == "get_feature_tree":
            result = sw_automation.get_feature_tree(
                arguments.get("max_depth", 3),
                arguments.get("include_system", False))

        # -- Analysis Tools --
        elif name == "get_mass_properties":
            result = sw_automation.get_mass_properties(arguments.get("unit"))

        elif name == "measure_distance":
            result = sw_automation.measure_distance(
                arguments.get("x1", 0), arguments.get("y1", 0), arguments.get("z1", 0),
                arguments.get("x2", 0), arguments.get("y2", 0), arguments.get("z2", 100),
                arguments.get("entity1_name", ""), arguments.get("entity2_name", ""),
                arguments.get("entity1_type", "VERTEX"), arguments.get("entity2_type", "VERTEX"),
                arguments.get("unit"))

        elif name == "get_bounding_box":
            result = sw_automation.get_bounding_box(arguments.get("unit"))

        # -- Airfoil Tools --
        elif name == "import_airfoil_dat":
            result = sw_automation.import_airfoil_dat(
                arguments.get("dat_path", ""), arguments.get("airfoil_name", ""),
                arguments.get("chord_mm"), arguments.get("unit"))

        elif name == "download_airfoil":
            result = sw_automation.download_airfoil(
                arguments.get("airfoil_code", "e398"))

        # -- Curve Tools (BWB critical) --
        elif name == "import_curve_xyz":
            result = sw_automation.import_curve_xyz(
                arguments.get("file_path", ""),
                arguments.get("points"),
                arguments.get("unit"))

        elif name == "download_airfoil_via_browser":
            result = sw_automation.download_airfoil_via_browser(
                arguments.get("airfoil_code", ""),
                arguments.get("save_dir", ""))

        elif name == "save_airfoil_xyz":
            result = sw_automation.save_airfoil_xyz(
                arguments.get("airfoil_code", ""),
                arguments.get("dat_path", ""),
                arguments.get("chord_mm", 250.0),
                arguments.get("save_dir", ""),
                arguments.get("unit", "mm"))

        elif name == "translate_curve":
            result = sw_automation.translate_curve(
                arguments.get("curve_name", ""),
                arguments.get("dx", 0), arguments.get("dy", 0),
                arguments.get("dz", 0), arguments.get("unit"))

        elif name == "copy_curve":
            result = sw_automation.copy_curve(
                arguments.get("curve_name", ""),
                arguments.get("dx", 0), arguments.get("dy", 0),
                arguments.get("dz", 0), arguments.get("count", 1),
                arguments.get("unit"))

        elif name == "curve_to_surface":
            result = sw_automation.curve_to_surface(
                arguments.get("curve_name", ""),
                arguments.get("direction", "z"),
                arguments.get("depth", 100),
                arguments.get("unit"))

        elif name == "take_screenshot":
            result = sw_automation.take_screenshot(
                arguments.get("view", "isometric"),
                arguments.get("zoom_fit", True),
                arguments.get("save_path"))

        # ====================================================================
        # P0 TOOL HANDLERS v6.0 — Export + Review + Enhanced Appearance + Mates
        # ====================================================================

        elif name == "export_document":
            result = sw_automation.export_document(
                arguments.get("output_path", ""),
                arguments.get("export_format", "step"),
                arguments.get("stl_quality", "fine"))

        elif name == "run_review":
            result = sw_automation.run_review(
                arguments.get("output_dir", ""),
                arguments.get("basename", "review"),
                arguments.get("views"),
                arguments.get("expected_outputs"))

        elif name == "set_appearance_enhanced":
            result = sw_automation.set_appearance_enhanced(
                arguments.get("color", ""),
                arguments.get("target", "document"),
                arguments.get("component_keyword"))

        elif name == "list_mates":
            result = _list_mates_handler()

        else:
            result = sw_automation._result(False, f"Unknown tool: {name}", SwErrors.swUnknownError)
        
        logger.info(f"Result: success={result['success']}")
        return [TextContent(type="text", text=format_result(result))]
        
    except Exception as e:
        logger.error(f"Tool error: {e}\n{traceback.format_exc()}")
        return [TextContent(type="text", text=f"[ERROR] {e}")]


# ============================================================================
# FIXED: Execute Python with stdout capture
# ============================================================================

def _execute_python_fixed(code: str) -> Dict:
    """
    Execute custom Python code with access to SolidWorks.
    FIXED: Now captures stdout, stderr, and 'result' variable.
    """
    try:
        if not sw_automation.is_connected:
            r = sw_automation.connect()
            if not r["success"]:
                return r
        
        import win32com.client
        import pythoncom
        import math
        import os as os_module
        
        # Prepare execution context with many useful objects
        exec_globals = {
            # SolidWorks objects
            'sw': sw_automation.app,
            'doc': sw_automation.app.ActiveDoc if sw_automation.app else None,
            'automation': sw_automation,
            
            # COM libraries
            'win32com': win32com,
            'pythoncom': pythoncom,
            
            # Standard libraries
            'math': math,
            'os': os_module,
            'json': json,
            
            # Result placeholder
            'result': None,
        }
        
        # Capture stdout and stderr
        old_stdout = sys.stdout
        old_stderr = sys.stderr
        captured_stdout = io.StringIO()
        captured_stderr = io.StringIO()
        
        try:
            sys.stdout = captured_stdout
            sys.stderr = captured_stderr
            
            # Execute the code
            exec(code, exec_globals)
            
        finally:
            # Always restore stdout/stderr
            sys.stdout = old_stdout
            sys.stderr = old_stderr
        
        # Get captured output
        stdout_text = captured_stdout.getvalue()
        stderr_text = captured_stderr.getvalue()
        result_val = exec_globals.get('result')
        
        # Build response message
        message_parts = []
        
        if stdout_text:
            message_parts.append(f"=== Output ===\n{stdout_text.rstrip()}")
        
        if stderr_text:
            message_parts.append(f"=== Stderr ===\n{stderr_text.rstrip()}")
        
        if result_val is not None:
            message_parts.append(f"=== Result ===\n{result_val}")
        
        if not message_parts:
            message_parts.append("Code executed successfully (no output)")
        
        return {
            "success": True,
            "message": "\n\n".join(message_parts),
            "error_code": 0,
            "error_name": "swSuccess",
            "data": {
                "stdout": stdout_text,
                "stderr": stderr_text,
                "result": str(result_val) if result_val is not None else None
            }
        }
        
    except SyntaxError as e:
        return {
            "success": False,
            "message": f"Syntax error: {e}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {"error_type": "SyntaxError", "details": str(e)}
        }
        
    except Exception as e:
        tb = traceback.format_exc()
        return {
            "success": False,
            "message": f"Execution error: {e}\n\nTraceback:\n{tb}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {
                "error_type": type(e).__name__,
                "error_message": str(e),
                "traceback": tb
            }
        }


# ============================================================================
# FIXED: list_features
# ============================================================================

def _list_features_fixed() -> Dict:
    """
    List all features in the active document.
    FIXED v4.1: Property access for SW 2025 (FirstFeature, GetNextFeature, GetTypeName2).
    """
    try:
        doc, err = sw_automation.get_active_doc()
        if err:
            return err
        
        features = []
        
        # FIXED: FirstFeature is a property in SW 2025 COM, not a method
        try:
            feat = doc.FirstFeature
        except AttributeError:
            feat = doc.FirstFeature()
        
        while feat is not None:
            try:
                name = ""
                feat_type = ""
                suppressed = False
                
                try:
                    name = feat.Name
                except:
                    name = "<unknown>"
                
                # FIXED: GetTypeName2 is a property in SW 2025 COM
                try:
                    feat_type = feat.GetTypeName2
                    if callable(feat_type):
                        feat_type = feat_type()
                except:
                    try:
                        feat_type = feat.GetTypeName()
                    except:
                        feat_type = "<unknown>"
                
                try:
                    suppressed = feat.IsSuppressed()
                except:
                    suppressed = False
                
                features.append({
                    "name": name,
                    "type": feat_type,
                    "suppressed": bool(suppressed)
                })
                
            except Exception as e:
                features.append({
                    "name": "<error>",
                    "type": str(e),
                    "suppressed": False
                })
            
            # FIXED: GetNextFeature is a property in SW 2025 COM
            try:
                feat = feat.GetNextFeature
                if callable(feat):
                    feat = feat()
            except:
                break
        
        return {
            "success": True,
            "message": f"{len(features)} features found",
            "error_code": 0,
            "error_name": "swSuccess",
            "data": {"features": features, "count": len(features)}
        }
        
    except Exception as e:
        logger.error(f"List features error: {e}\n{traceback.format_exc()}")
        return {
            "success": False,
            "message": f"Error: {e}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {}
        }

# ============================================================================
# NEW: close_sketch handler
# ============================================================================

def _close_sketch_handler() -> Dict:
    """
    Close the active sketch if one is open.
    Returns sketch status info.
    """
    try:
        doc, err = sw_automation.get_active_doc()
        if err:
            return err
        
        # Check if sketch is active
        had_active = False
        try:
            active_sketch = doc.SketchManager.ActiveSketch
            had_active = active_sketch is not None
        except:
            pass
        
        if had_active:
            try:
                doc.SketchManager.InsertSketch(True)
            except:
                try:
                    doc.InsertSketch2(True)
                except:
                    pass
            
            return {
                "success": True,
                "message": "Sketch closed successfully",
                "error_code": 0,
                "error_name": "swSuccess",
                "data": {"had_active_sketch": True, "action": "closed"}
            }
        else:
            return {
                "success": True,
                "message": "No active sketch to close",
                "error_code": 0,
                "error_name": "swSuccess",
                "data": {"had_active_sketch": False, "action": "none"}
            }
        
    except Exception as e:
        logger.error(f"Close sketch error: {e}\n{traceback.format_exc()}")
        return {
            "success": False,
            "message": f"Error: {e}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {"traceback": traceback.format_exc()}
        }


# ============================================================================
# NEW: get_sketch_status handler
# ============================================================================

def _get_sketch_status_handler() -> Dict:
    """
    Get diagnostic info about the current sketch state.
    Useful for debugging sketch/extrude issues.
    """
    try:
        doc, err = sw_automation.get_active_doc()
        if err:
            return err
        
        info = {
            "has_active_sketch": False,
            "active_sketch_name": None,
            "sketch_count": 0,
            "sketch_names": [],
            "feature_count": 0,
            "extrusion_count": 0,
        }
        
        # Check active sketch
        try:
            active_sketch = doc.SketchManager.ActiveSketch
            if active_sketch is not None:
                info["has_active_sketch"] = True
                try:
                    info["active_sketch_name"] = active_sketch.Name
                except:
                    info["active_sketch_name"] = "<unknown>"
        except:
            pass
        
        # Walk feature tree (using PROPERTIES not methods)
        try:
            feat = doc.FirstFeature
            while feat is not None:
                try:
                    feat_type = feat.GetTypeName2
                    info["feature_count"] += 1
                    
                    if feat_type == "ProfileFeature":
                        info["sketch_count"] += 1
                        info["sketch_names"].append(feat.Name)
                    elif feat_type == "Extrusion":
                        info["extrusion_count"] += 1
                except:
                    pass
                try:
                    feat = feat.GetNextFeature
                except:
                    break
        except:
            pass
        
        # Build readable message
        status = "OPEN" if info["has_active_sketch"] else "CLOSED"
        msg = (f"Sketch status: {status}. "
               f"Sketches: {info['sketch_count']} {info['sketch_names']}. "
               f"Extrusions: {info['extrusion_count']}. "
               f"Total features: {info['feature_count']}")
        
        return {
            "success": True,
            "message": msg,
            "error_code": 0,
            "error_name": "swSuccess",
            "data": info
        }
        
    except Exception as e:
        logger.error(f"Sketch status error: {e}\n{traceback.format_exc()}")
        return {
            "success": False,
            "message": f"Error: {e}",
            "error_code": 999,
            "error_name": "swUnknownError",
            "data": {"traceback": traceback.format_exc()}
        }


# ============================================================================
# NEW: list_mates handler (P1)
# ============================================================================

def _list_mates_handler() -> Dict:
    """
    List all mates in the active assembly with type and status info.
    Walk through MateGroup features to find all mate types.
    """
    try:
        doc, err = sw_automation.get_active_doc()
        if err:
            return err

        if doc.GetType() != 2:
            return sw_automation._result(False,
                "list_mates requires an active assembly document.",
                SwErrors.swInvalidInput)

        mates = []
        # Walk feature tree looking for mate-related features
        try:
            feat = doc.FirstFeature
            while feat:
                try:
                    feat_type = feat.GetTypeName2
                    if callable(feat_type):
                        feat_type = feat_type()

                    # Mate-related feature types
                    mate_types = [
                        "MateGroup", "MateFolder",
                        "MateCoincident", "MateConcentric", "MateParallel",
                        "MatePerpendicular", "MateTangent",
                        "MateDistance", "MateAngle", "MateGearDim",
                        "MateLock", "MateWidth", "MateSymmetric",
                        "MateLinearCoupler", "MateLimit",
                    ]

                    if any(t in str(feat_type) for t in mate_types):
                        mate_info = {
                            "name": feat.Name,
                            "type": feat_type,
                        }
                        # Try to get mate status
                        try:
                            suppressed = feat.IsSuppressed()
                            if callable(suppressed):
                                suppressed = suppressed()
                            mate_info["suppressed"] = bool(suppressed)
                        except:
                            pass
                        mates.append(mate_info)

                except Exception:
                    pass

                try:
                    next_feat = feat.GetNextFeature
                    if callable(next_feat):
                        next_feat = next_feat()
                    feat = next_feat
                except Exception:
                    break
        except Exception:
            pass

        # Count by type
        type_counts = {}
        for m in mates:
            t = m.get("type", "Unknown")
            type_counts[t] = type_counts.get(t, 0) + 1

        return sw_automation._result(
            True,
            f"{len(mates)} mate features found. "
            f"Types: {json.dumps(type_counts)}",
            SwErrors.swSuccess,
            {
                "mate_count": len(mates),
                "mate_types": type_counts,
                "mates": mates,
            }
        )

    except Exception as e:
        logger.error(f"List mates error: {e}\n{traceback.format_exc()}")
        return sw_automation._result(False, f"Error: {e}", SwErrors.swUnknownError)


# ============================================================================
# Main Entry Point
# ============================================================================

async def main():
    """Main entry point for MCP server"""
    logger.info("Starting SolidWorks MCP Server v4.0.0 (Fixed)...")
    logger.info(f"Log file: {LOG_FILE}")
    
    async with stdio_server() as (read_stream, write_stream):
        await server.run(read_stream, write_stream, server.create_initialization_options())


def run():
    """Run the server"""
    import asyncio
    asyncio.run(main())


if __name__ == "__main__":
    run()
