---
name: solidworks-automation
description: ">"
version: "1.0"
author: claude-office-skills
license: MIT

# Categorization
category: cad
tags:
  - solidworks
  - cad
  - automation
  - engineering
  - 3d-modeling
  - mechanical-design
department: Engineering

# AI Model Compatibility
models:
  recommended:
    - claude-sonnet-4
    - claude-opus-4
  compatible:
    - claude-3-5-sonnet
    - gpt-4

# Skill Capabilities
capabilities:
  - cad_automation
  - parametric_modeling
  - batch_processing
  - drawing_generation
  - file_conversion

# Language Support
languages:
  - en
  - zh
---

# SolidWorks Automation Skill

## Overview

This skill enables automation of **Dassault Systèmes SolidWorks** via its COM API using Python (`win32com.client`). It covers part modeling, assembly manipulation, drawing generation, file export, custom properties, and batch processing.

**Prerequisites:** Windows OS, SolidWorks installed, Python with `pywin32`.

## How to Use

1. Describe the SolidWorks task (e.g., "create a parametric bracket part", "batch export all parts in an assembly to STEP")
2. Specify if SolidWorks should run visible or in the background
3. I will generate and (with your approval) execute the Python automation script

**Example prompts:**
- "Create a new part with a rectangular base and four mounting holes"
- "Open this assembly and export BOM to Excel"
- "Batch convert all SLDPRT files in this folder to STEP format"
- "Generate a drawing from this part with front/top/right views"
- "Update custom properties for all parts in this assembly"
- "Create an assembly and mate these three components together"

## Domain Knowledge

### SolidWorks API Architecture

The SolidWorks API is a COM-based object model. Top-level hierarchy:

```
SldWorks (Application)
├── IModelDoc2 (active document)
│   ├── PartDoc → Features, Sketches, Bodies
│   ├── AssemblyDoc → Components, Mates
│   └── DrawingDoc → Views, Annotations, Sheets
├── CommandManager
├── TaskPaneView
└── UserProgressBar
```

### Python Connection Patterns

```python
import win32com.client

# Connect to running SolidWorks instance
sw = win32com.client.Dispatch("SldWorks.Application")
sw.Visible = True  # or False for background

# Or create a new instance
sw = win32com.client.DispatchEx("SldWorks.Application")

# Get active document
model = sw.ActiveDoc
# or open one
model = sw.OpenDoc(r"C:\path\to\file.SLDPRT", 1)  # 1=part, 2=assembly, 3=drawing

# Essential constants (SolidWorks type library)
swConst = win32com.client.constants
```

### Document Types
```python
swDocPART       = 1  # .SLDPRT
swDocASSEMBLY   = 2  # .SLDASM
swDocDRAWING    = 3  # .SLDDRW
```

---

## Part Modeling

### Creating a New Part

```python
import win32com.client

sw = win32com.client.Dispatch("SldWorks.Application")
sw.Visible = True

# Create new part (template path, or None for default)
part = sw.NewPart()

# Or from a template
part = sw.NewDocument(r"C:\ProgramData\SolidWorks\SolidWorks 2022\templates\Part.prtdot", 0, 0, 0)
```

### Sketching

#### Creating a Sketch Plane
```python
part = sw.ActiveDoc

# Select a plane and insert sketch
part.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, None, 0)
part.SketchManager.InsertSketch(True)
```

#### Drawing Sketch Entities
```python
sketch = part.SketchManager

# Line from (0,0,0) to (0.1,0.05,0) — units in meters by default
sketch.CreateLine(0.0, 0.0, 0.0, 0.1, 0.05, 0.0)

# Rectangle (two opposite corners)
sketch.CreateCornerRectangle(0.0, 0.0, 0.0, 0.1, 0.08, 0.0)

# Center-point rectangle
sketch.CreateCenterRectangle(0.05, 0.04, 0.0, 0.1, 0.08, 0.0)

# Circle (center + point on edge)
sketch.CreateCircle(0.05, 0.04, 0.0, 0.05, 0.06, 0.0)

# Circle by radius
sketch.CreateCircleByRadius(0.05, 0.04, 0.0, 0.02, 0.0, 0.0)

# Arc (center, start, end)
sketch.CreateArc(0.05, 0.04, 0.0, 0.08, 0.04, 0.0, 0.05, 0.08, 0.0)

# Three-point arc
sketch.Create3PointArc(0.0, 0.0, 0.0, 0.05, 0.05, 0.0, 0.1, 0.0, 0.0)

# Spline through an array of (x,y,z) points
points = [(0,0,0), (0.02,0.01,0), (0.04,-0.005,0), (0.06,0.0,0), (0.08,0.01,0), (0.1,0,0)]
sketch.CreateSpline(points)

# Centerline
sketch.CreateCenterLine(0.0, 0.0, 0.0, 0.1, 0.0, 0.0)

# Point
sketch.CreatePoint(0.05, 0.04, 0.0)

# Polygon / slot / ellipse
sketch.CreatePolygon(0.05, 0.05, 0.0, 0.05, 0.07, 0.0, 6, False)  # center, outer vertex, sides, inscribed
sketch.CreateEllipse(0.05, 0.04, 0.0, 0.08, 0.04, 0.0, 0.05, 0.06, 0.0)  # center, major, minor
```

#### Dimensioning and Constraints
```python
# Add a linear dimension
part.Extension.SelectByID2("Line1", "SKETCHSEGMENT", x1, y1, z1, True, 0, None, 0)
part.AddDimension2(0.05, 0.09, 0.0)  # dimension text position

# Add a diameter dimension (select circle center first)
part.Extension.SelectByID2("Arc1", "SKETCHSEGMENT", 0.05, 0.04, 0, True, 0, None, 0)
part.AddDimension2(0.07, 0.06, 0.0)

# Add geometric constraints
part.SketchAddConstraints("sgHORIZONTAL")       # horizontal
part.SketchAddConstraints("sgVERTICAL")         # vertical
part.SketchAddConstraints("sgCOINCIDENT")       # coincident
part.SketchAddConstraints("sgCONCENTRIC")       # concentric
part.SketchAddConstraints("sgPARALLEL")         # parallel
part.SketchAddConstraints("sgPERPENDICULAR")    # perpendicular
part.SketchAddConstraints("sgTANGENT")          # tangent
part.SketchAddConstraints("sgFIXED")            # fixed
part.SketchAddConstraints("sgEQUAL")            # equal
part.SketchAddConstraints("sgSYMMETRIC")        # symmetric

# Fix a point to fully define sketch
part.SketchAddConstraints("sgFIXED")
```

#### Close Sketch
```python
part.SketchManager.InsertSketch(True)  # Toggles — exits sketch
# or explicitly:
part.ClearSelection2(True)
```

### Features

#### Extrude (Boss/Cut)
```python
# Select the sketch first (e.g., after creating it)
# Boss-Extrude
part.FeatureManager.FeatureExtrusion2(
    True,       # single direction
    False,      # not a thin feature
    False,      # not flip side to cut
    swBlindEndCondition,  # end condition (0=blind, 1=through all, 2=up to vertex, etc.)
    swBlindEndCondition,
    0.01,       # depth in meters (10mm)
    0.0,        # depth in second direction
    False,      # draft
    False,
    0, 0,       # draft angles
    False,
    False,      # not a cut
    False,      # no offset from sketch plane
    0, 0,       # start offset
    False,      # no flip offset
    False,      # nothing to merge with
    False,      # not a boss from contours
    False,      # no selected contours
    False       # no auto-select contours
)

# Extruded Cut
part.Extension.SelectByID2("Sketch2", "SKETCH", 0, 0, 0, True, 0, None, 0)
part.FeatureManager.FeatureCut3(
    True, False, False,
    0, 0,         # end type, through-all flag
    0.005,        # depth
    0.0,
    False, False, 0, 0,
    False, False, False, False, False, False,
    False, False, 0, 0,
    False, False
)
```

#### Revolve (Boss/Cut)
```python
part.Extension.SelectByID2("Sketch1", "SKETCH", 0, 0, 0, True, 0, None, 0)
# Select the centerline axis first, then call revolve
part.Extension.SelectByID2("Line1@Sketch1", "EXSKETCHSEGMENT", 0, 0, 0, True, 0, None, 0)

# Revolve boss (360 degrees)
part.FeatureManager.FeatureRevolve2(
    True,         # single direction
    True,         # full 360 degrees
    False,        # not a thin feature
    False,        # not flip side
    6.283185307,  # angle in radians (2*pi = 360°)
    0.0,
    False, False, 0, 0,
    False, False, False,
    0, 0,
    False
)
```

#### Sweep
```python
# Need two sketches: profile and path
# Select profile sketch, then path sketch, then sweep
part.Extension.SelectByID2("Sketch1", "SKETCH", 0, 0, 0, True, 1, None, 0)  # profile
part.Extension.SelectByID2("Sketch2", "SKETCH", 0, 0, 0, True, 2, None, 0)  # path
part.FeatureManager.InsertProtrusionSwept3(
    False, False, 0,  # not thin
    False, False, 0,  # alignment
    False, 0, 0, 0,   # profile twist
    False,  # no guide curves
    True,   # merge
    False   # keep normal constant
)
```

#### Loft
```python
# Select multiple profile sketches in order
profiles = part.FeatureManager.GetLoftProfiles()
# or use SelectByID2 for each profile sketch
part.FeatureManager.InsertProtrusionBlend(
    False,  # not a thin feature
    True,   # merge result
    False,  # no guide curves
    False,  # close loft
    False   # keep tangency
)
```

#### Fillets
```python
# Edge fillet
part.Extension.SelectByID2("", "EDGE", x, y, z, True, 0, None, 0)  # select edge
part.FeatureManager.FeatureFillet(
    29,           # options (29 = constant radius, tangent propagation)
    0.002,        # radius (2mm)
    2,            # 0=constant, 2=variable, etc.
    0, 0, 0, 0    # extra params for variable radius
)

# Face fillet
part.FeatureManager.FeatureFaceFillet(
    0.005,        # radius
    False, False, False, False  # options
)
```

#### Chamfer
```python
part.Extension.SelectByID2("", "EDGE", x, y, z, True, 0, None, 0)
part.FeatureManager.FeatureChamfer(
    4,            # type (4=distance-distance, 1=angle-distance, 2=distance)
    0.001,        # distance/height
    0.0015,        # angle/second distance
    0, 0           # flip direction
)
```

#### Shell
```python
# Select faces to remove, then shell
part.Extension.SelectByID2("", "FACE", x, y, z, True, 0, None, 0)
part.FeatureManager.FeatureShell(
    0.002,        # thickness (2mm)
    False         # inward direction
)
```

#### Hole Wizard
```python
part.FeatureManager.HoleWizard(
    1,            # wizard type (1=standard, 2=legacy, 3=counterbore, 4=countersink, 5=tap)
    0,            # standard index (0=ANSI Metric)
    0,            # fastener type index
    0,            # fastener size index
    0.01,         # depth (for blind holes)
    0.02,         # diameter (for legacy holes)
    0,            # end condition
    0.0,          # diameter at bottom
    0,            # drill point
    False         # add smart fastener
)
```

#### Patterns
```python
# Linear pattern
part.Extension.SelectByID2("Boss-Extrude1", "BODYFEATURE", 0, 0, 0, True, 0, None, 0)
part.Extension.SelectByID2("", "EDGE", x, y, z, True, 0, None, 0)  # direction edge
part.FeatureManager.FeatureLinearPattern2(
    4,            # instances along direction 1
    0.02,         # spacing
    2,            # instances along direction 2
    0.02,         # spacing dir 2
    False, False, False, True,  # options
    False, False  # geometry pattern, vary sketch
)

# Circular pattern (mirror axis feature + count)
part.FeatureManager.FeatureCircularPattern2(
    6,                       # instances
    6.283185307179586 / 6,  # angular spacing (full circle / count)
    False,                   # equal spacing
    False, False, False, False, True
)

# Mirror feature
part.Extension.SelectByID2("Boss-Extrude1", "BODYFEATURE", 0, 0, 0, True, 0, None, 0)
part.Extension.SelectByID2("Right Plane", "PLANE", 0, 0, 0, True, 0, None, 0)
part.FeatureManager.InsertMirrorFeature(
    False, False, False, False
)
```

#### Reference Geometry
```python
# Create reference plane (offset from existing)
part.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, True, 0, None, 0)
part.FeatureManager.InsertRefPlane(8, 0.05, 0, 0, 0)  # 8=offset, 0.05m offset

# Create reference axis
part.Extension.SelectByID2("", "FACE", x, y, z, True, 0, None, 0)  # cylindrical face
part.FeatureManager.InsertAxis2(True)  # True=through cylindrical face
```

### Materials
```python
# Apply material
part.SetMaterialPropertyName2("", "solidworks materials.sldmat", "Steel")
part.SetMaterialPropertyName2("", "solidworks materials.sldmat", "6061 Alloy")

# Common material paths:
# "solidworks materials.sldmat" — standard SW materials
# "custom materials.sldmat" — custom library
# "sustainability materials.sldmat" — sustainability database

# Get material
material = part.GetMaterialPropertyName2("")
```

### Mass Properties
```python
mass_props = part.Extension.GetMassProperties(1, 0)  # accuracy level, status
# Returns: (Mass, CenterOfMass[x,y,z], Moments[Lxx,Lyy,Lzz,Lxy,Lxz,Lyz])

mass = mass_props[0]
cg = mass_props[1]
```

### Custom Properties
```python
# Read custom property
config_name = part.GetActiveConfiguration().Name
value = part.CustomInfo2(config_name, "Description")

# Write custom property
part.CustomInfo2(config_name, "Description") = "M8 Bracket"
part.CustomInfo2(config_name, "Material") = "304 Stainless Steel"
part.CustomInfo2(config_name, "PartNumber") = "BRK-001"
part.CustomInfo2(config_name, "Revision") = "A"
part.CustomInfo2(config_name, "Author") = "Engineering Team"

# Batch write properties
properties = {
    "Description": "Mounting Bracket",
    "Material": "6061-T6 Aluminum",
    "Weight": "0.45 kg",
    "SurfaceFinish": "Anodized Black",
    "PartNumber": "BRK-M8-001"
}
for name, value in properties.items():
    part.CustomInfo2(config_name, name) = value

# Read all custom property names (configuration-specific)
prop_names = part.GetCustomInfoNames(config_name)
```

### Configurations
```python
# Get active configuration
active_config = part.GetActiveConfiguration()
config_name = active_config.Name

# List all configurations
config_names = part.GetConfigurationNames()  # returns tuple

# Activate a configuration
part.ShowConfiguration2("Default")

# Add a new configuration
part.AddConfiguration2(
    "Long_Version",     # name
    "Longer version",   # comment
    "Default",          # alternate/copy from
    0                   # options (0=suppress new features, 128=suppress new mates)
)

# Delete a configuration
part.DeleteConfiguration2("Temp_Config")
```

### Equations / Design Table
```python
# Add an equation
part.AddEquation2(0.02, 0.01, 0.0, '"D1@Sketch1" = "D2@Sketch1" * 2', True, 0)
# AddEquation2(x, y, z, equation_string, angle_equation, config_option)

# Get/set equation value
equations = part.GetEquations()  # returns array of equation strings

# Rebuild after equation changes
part.EditRebuild3()
```

---

## Assembly Modeling

### Creating/Opening Assemblies
```python
# Create new assembly
asm = sw.NewAssembly()

# Open existing
asm = sw.OpenDoc(r"C:\parts\machine.SLDASM", 2)  # 2 = swDocASSEMBLY
```

### Inserting Components
```python
# Insert a component
asm.Extension.SelectByID2("", "PLANE", 0, 0, 0, True, 0, None, 0)
asm.AddComponent5(
    r"C:\parts\bracket.SLDPRT",
    0,      # config option (0=use last active)
    0,      # reference (0=don't break link)
    None,   # position (None = origin)
    None    # nothing (None = default)
)

# Insert with transform (position + orientation)
import math
transform = [
    1.0, 0.0, 0.0,    # X-axis direction
    0.0, 1.0, 0.0,    # Y-axis direction
    0.0, 0.0, 1.0,    # Z-axis direction
    0.1, 0.05, 0.0,   # translation (x, y, z)
    1.0                # scale
]
asm.AddComponent4(r"C:\parts\bracket.SLDPRT", "Default", 0, 0, 0, *transform)
```

### Mates
```python
# Standard mate types:
# swMateCOINCIDENT = 0
# swMateCONCENTRIC = 1
# swMatePERPENDICULAR = 2
# swMatePARALLEL = 3
# swMateTANGENT = 4
# swMateDISTANCE = 5
# swMateANGLE = 6

# Select two entities to mate
asm.Extension.SelectByID2("", "FACE", x1, y1, z1, True, 1, None, 0)  # entity on component 1
asm.Extension.SelectByID2("", "FACE", x2, y2, z2, True, 2, None, 0)  # entity on component 2

# Add coincident mate
asm.AddMate3(0,  # swMateCOINCIDENT
    0,            # alignment (0=aligned, 1=anti-aligned)
    False,        # don't flip
    0, 0, 0,      # distance/angle values
    0, 0, 0,
    False, 0      # error
)

# Distance mate
asm.AddMate3(5,  # swMateDISTANCE
    0,
    True,         # flip direction
    0.005,        # distance (5mm)
    0.005, 0.005, # min, max (for limit distance)
    0, 0, 0,
    False, 0
)

# Concentric mate (for shafts and holes)
asm.AddMate3(1, 0, False, 0, 0, 0, 0, 0, 0, False, 0)

# Angle mate
asm.AddMate3(6, 0, False, 1.5708, 0, 0, 0, 0, 0, False, 0)  # 90 degrees in radians
```

### Component Management
```python
# Get all components
components = asm.GetComponents(False)  # False = top-level only
for comp in components:
    print(comp.Name2)  # component instance name

# Suppress/unsuppress a component
asm.Extension.SelectByID2("bracket-1@machine", "COMPONENT", 0, 0, 0, False, 0, None, 0)
asm.EditSuppress2()

# Change component visibility
comp = asm.GetComponentByName("bracket-1")
comp.Visible = False  # or True

# Replace component
asm.Extension.SelectByID2("bracket-1@machine", "COMPONENT", 0, 0, 0, True, 0, None, 0)
asm.ReplaceComponents(
    r"C:\parts\bracket_v2.SLDPRT",
    "",             # configuration
    True,           # replace all instances
    False           # match name
)
```

### BOM (Bill of Materials)
```python
# Get BOM
bom = asm.GetBOMFeature()
# Get BOM table
bom_table = bom.GetTableAnnotations()[0]

# Read BOM data
table_data = []
row_count = bom_table.RowCount
col_count = bom_table.ColumnCount
for r in range(row_count):
    row = []
    for c in range(col_count):
        row.append(bom_table.Text(r, c))
    table_data.append(row)

# Export BOM to CSV
import csv
with open(r"C:\output\bom.csv", "w", newline="") as f:
    writer = csv.writer(f)
    writer.writerows(table_data)
```

---

## Drawing Generation

### Creating Drawings
```python
# Create drawing from template
drawing = sw.NewDocument(
    r"C:\ProgramData\SolidWorks\SolidWorks 2022\templates\Drawing.drwdot",
    0, 0, 0
)

# Or create blank drawing
drawing = sw.NewDrawing()
```

### Adding Drawing Views
```python
part_path = r"C:\parts\bracket.SLDPRT"

# Standard 3-view (front, top, right)
drawing.CreateDrawViewFromModelView3(
    part_path,
    "*Front",       # view name in model
    0.1, 0.2,       # location on sheet
    0, 0            # view center coordinates
)

# Named view
drawing.CreateDrawViewFromModelView3(part_path, "*Isometric", 0.3, 0.15, 0, 0)

# Projected view (from an existing view)
drawing.Extension.SelectByID2("Drawing View1", "DRAWINGVIEW", 0, 0, 0, True, 0, None, 0)
drawing.CreateUnfoldedViewAt3(0.25, 0.15, 0.0, False)

# Section view
drawing.Extension.SelectByID2("Drawing View1", "DRAWINGVIEW", 0, 0, 0, True, 0, None, 0)
# First draw a section line, then:
drawing.CreateSectionViewAt3(0.5, 0.2, 0.0, "", 0, False, 0)

# Detail view
drawing.CreateDetailViewAt3(0.55, 0.1, 0.0, 1, 1)  # scale numerator, denominator
```

### Annotations
```python
# Add dimensions from the model
drawing.Extension.SelectByID2("Drawing View1", "DRAWINGVIEW", 0, 0, 0, False, 0, None, 0)
drawing.InsertModelAnnotations3(
    0,          # option (0=import all, non-zero = no repeat)
    1,          # import type (1=dimensions, 2=annotations, etc.)
    True,       # include items from entire model
    True,       # include hidden features
    True,       # place dimensions from all features
    False,      # use dimension placement
    0           # mark dimensions imported
)

# Add note (text annotation)
drawing.Extension.SelectByID2("Sheet1", "SHEET", 0, 0, 0, False, 0, None, 0)
note = drawing.CreateText(
    "",             # text (empty = edit later)
    0.15, 0.27,     # position
    0,              # height
    0.0,            # angle
    0               # style
)
note.Text = "ALL DIMENSIONS IN MILLIMETERS\nUNLESS OTHERWISE SPECIFIED"

# Add geometric tolerance
drawing.AddGTol(0.08, 0.25, 0.0, "", "", "", "", "", "", 0, 0, 0)

# Add surface finish symbol
drawing.AddSFSymbol(0.12, 0.26, 0.0, "", "", "", "", "3.2", "", "", 0, 0)

# Add center mark
drawing.Extension.SelectByID2("", "EDGE", x, y, z, True, 0, None, 0)
drawing.AddCenterMarks(0, 0, 0)

# Add centerline
drawing.AddCenterLine(0, 0, 0, 0, 0, 0)
```

### Sheet Management
```python
# Add sheet
drawing.AddSheet2("Sheet2", 0, 0, 12, 12, 0, 0, 0)  # name, template, paper size, scale

# Activate sheet
drawing.ActivateSheet("Sheet2")

# Get sheet properties
sheet = drawing.GetCurrentSheet()
sheet_name = sheet.GetName()
sheet_size = sheet.GetSize()  # (width, height) in meters
sheet_scale = sheet.GetScale()  # (numerator, denominator)

# Set sheet scale
sheet.SetScale(1, 2, True, True)  # numerator, denominator, scale_text, scale_dims
```

---

## File Export

### Common Export Formats
```python
# Export constants
swSaveAsCurrentVersion = 0
swSaveAsOptions_Silent = 1
swSaveAsOptions_Copy = 2

# STEP AP203/AP214
model.Extension.SaveAs(
    r"C:\output\part.STEP", 0, swSaveAsOptions_Silent, None, 0, 0
)
# Or use the specific method:
model.SaveAs3(r"C:\output\part.STEP", 0, 2)  # 0=version, 2=options

# IGES
model.SaveAs3(r"C:\output\part.IGS", 0, 2)

# STL (for 3D printing)
model.SaveAs3(r"C:\output\part.STL", 0, 2)

# Parasolid
model.SaveAs3(r"C:\output\part.X_T", 0, 2)
model.SaveAs3(r"C:\output\part.X_B", 0, 2)  # binary

# DXF / DWG (from drawing)
drawing.SaveAs3(r"C:\output\drawing.DXF", 0, 2)
drawing.SaveAs3(r"C:\output\drawing.DWG", 0, 2)

# PDF (from drawing)
drawing.SaveAs3(r"C:\output\drawing.PDF", 0, 2)

# eDrawings
model.SaveAs3(r"C:\output\part.EASM", 0, 2)

# JPEG/PNG (screenshot)
model.SaveAs3(r"C:\output\part.JPG", 0, 2)
model.SaveAs3(r"C:\output\part.PNG", 0, 2)

# Export as version-specific (for compatibility)
model.SaveAs3(r"C:\output\part_2015.SLDPRT", 0, 2)
```

### Export with Options
```python
# STEP with specific options
# Set STEP export options before SaveAs3
sw.SetUserPreferenceIntegerValue(
    73,    # swStepAP (category)
    0      # 0=AP203, 1=AP214, 2=AP242
)

# STL with quality settings
sw.SetUserPreferenceIntegerValue(72, 1)  # STL quality: 0=coarse, 1=fine
sw.SetUserPreferenceToggle(300, 1, True)  # STL binary format

model.SaveAs3(r"C:\output\high_quality.STL", 0, 2)
```

---

## Selection and Navigation

### Selection Methods
```python
# SelectByID2 signature:
# SelectByID2(Name, Type, X, Y, Z, Append, Mark, Callout, SelectOption)

# Select a face by clicking on a point
model.Extension.SelectByID2("", "FACE", 0.05, 0.04, 0.01, False, 0, None, 0)

# Select by name
model.Extension.SelectByID2("Boss-Extrude1", "BODYFEATURE", 0, 0, 0, True, 0, None, 0)
model.Extension.SelectByID2("Sketch1", "SKETCH", 0, 0, 0, True, 0, None, 0)
model.Extension.SelectByID2("Front Plane", "PLANE", 0, 0, 0, False, 0, None, 0)

# Select multiple (append=True)
model.Extension.SelectByID2("", "FACE", x1, y1, z1, True, 1, None, 0)
model.Extension.SelectByID2("", "FACE", x2, y2, z2, True, 2, None, 0)

# Mark parameter for selection filtering:
# Mark=1 → first selection, Mark=2 → second, etc.
# Used for operations needing multiple selections (mates, loft, etc.)

# Clear selection
model.ClearSelection2(True)
```

### View Manipulation
```python
# Standard views
model.ShowNamedView2("*Front", -1)
model.ShowNamedView2("*Back", -1)
model.ShowNamedView2("*Top", -1)
model.ShowNamedView2("*Bottom", -1)
model.ShowNamedView2("*Right", -1)
model.ShowNamedView2("*Left", -1)
model.ShowNamedView2("*Isometric", -1)
model.ShowNamedView2("*Trimetric", -1)
model.ShowNamedView2("*Dimetric", -1)

# Zoom to fit
model.ViewZoomtofit2()

# Zoom to selection
model.ViewZoomToSelection()

# Rotate view
model.ActiveView().RotateAboutCenter(0.5, 0.3)  # radians around X, Y
```

---

## Document Operations

### Open, Save, Close
```python
# Open
options = 1  # 1=resolve, 2=lightweight, 4=large assembly mode, 8=read-only, 64=quick view
model = sw.OpenDoc(r"C:\parts\bracket.SLDPRT", 1)  # 1=part, 2=assembly, 3=drawing

# Open with options
model = sw.OpenDoc6(r"C:\parts\bracket.SLDPRT", 1, options, "", 0, 0)

# Open silently (no dialogs)
errors = win32com.client.VARIANT(win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0)
warnings = win32com.client.VARIANT(win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0)
model = sw.OpenDoc7(r"C:\parts\bracket.SLDPRT", 1, options, "", errors, warnings)

# Save
model.Save3(1, 0, 0)  # 1=save silently, no rebuild, no save-as-copy

# Save As
model.SaveAs3(r"C:\parts\bracket_v2.SLDPRT", 0, 2)

# Close
sw.CloseDoc("bracket.SLDPRT")

# Close all
sw.CloseAllDocuments(True)  # True = include read-only docs
sw.ExitApp()  # quit SolidWorks
```

### Get Document Info
```python
# Current document
model = sw.ActiveDoc
doc_type = model.GetType()  # 1=part, 2=assembly, 3=drawing
doc_path = model.GetPathName()
doc_title = model.GetTitle()

# List all open documents
docs = sw.GetDocuments()
for doc in docs:
    print(doc.GetTitle(), doc.GetPathName())

# Activate a specific document
sw.ActivateDoc2("bracket.SLDPRT", True, 0)
```

---

## Batch Processing Patterns

### Convert All Parts in a Folder to STEP
```python
import win32com.client
import os
from pathlib import Path

def batch_convert_to_step(input_folder, output_folder):
    sw = win32com.client.Dispatch("SldWorks.Application")
    sw.Visible = False  # background mode
    
    input_path = Path(input_folder)
    output_path = Path(output_folder)
    output_path.mkdir(parents=True, exist_ok=True)
    
    sldprt_files = list(input_path.glob("*.SLDPRT"))
    
    for i, file_path in enumerate(sldprt_files):
        print(f"[{i+1}/{len(sldprt_files)}] Converting: {file_path.name}")
        
        try:
            errors = win32com.client.VARIANT(
                win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0
            )
            warnings = win32com.client.VARIANT(
                win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0
            )
            
            model = sw.OpenDoc7(str(file_path), 1, 0, "", errors, warnings)
            
            if model is not None:
                step_file = output_path / f"{file_path.stem}.STEP"
                model.SaveAs3(str(step_file), 0, 2)
                sw.CloseDoc(file_path.name)
        
        except Exception as e:
            print(f"  ERROR: {e}")
    
    print("Batch conversion complete!")
    sw.ExitApp()

# Usage
# batch_convert_to_step(r"C:\CAD\Parts", r"C:\CAD\STEP_Export")
```

### Extract Custom Properties from Assembly Tree
```python
def extract_assembly_properties(assembly_path):
    sw = win32com.client.Dispatch("SldWorks.Application")
    sw.Visible = False
    
    errors = win32com.client.VARIANT(
        win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0
    )
    warnings = win32com.client.VARIANT(
        win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0
    )
    
    asm = sw.OpenDoc7(assembly_path, 2, 0, "", errors, warnings)
    
    results = []
    
    def traverse_components(parent, level=0):
        components = parent.GetComponents(False)
        for comp in components:
            model_doc = comp.GetModelDoc2()
            if model_doc is not None:
                config = comp.ReferencedConfiguration
                props = {}
                prop_names = model_doc.GetCustomInfoNames(config)
                if prop_names:
                    for name in prop_names:
                        props[name] = model_doc.CustomInfo2(config, name)
                
                results.append({
                    "name": comp.Name2,
                    "path": model_doc.GetPathName(),
                    "config": config,
                    "properties": props
                })
            
            traverse_components(comp, level + 1)
    
    traverse_components(asm)
    sw.CloseDoc(asm.GetTitle())
    sw.ExitApp()
    
    return results

# Export to CSV
import csv

def export_bom_to_csv(assembly_path, csv_path):
    data = extract_assembly_properties(assembly_path)
    if not data:
        print("No components found.")
        return
    
    all_keys = set()
    for item in data:
        all_keys.update(item["properties"].keys())
    all_keys = sorted(all_keys)
    
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["Name", "Path", "Config"] + all_keys)
        for item in data:
            row = [item["name"], item["path"], item["config"]]
            row += [item["properties"].get(k, "") for k in all_keys]
            writer.writerow(row)
    
    print(f"BOM exported to {csv_path}")
```

### Generate Drawing from Part Template
```python
def generate_part_drawing(part_path, drawing_template, output_path):
    sw = win32com.client.Dispatch("SldWorks.Application")
    sw.Visible = False
    
    try:
        drawing = sw.NewDocument(drawing_template, 0, 0, 0)
        
        # Front view
        drawing.CreateDrawViewFromModelView3(
            part_path, "*Front", 0.15, 0.2, 0, 0
        )
        
        # Top view (projected)
        drawing.Extension.SelectByID2("Drawing View1", "DRAWINGVIEW", 0, 0, 0, True, 0, None, 0)
        drawing.CreateUnfoldedViewAt3(0.15, 0.35, 0.0, True)
        
        # Right view (projected)
        drawing.CreateUnfoldedViewAt3(0.35, 0.2, 0.0, True)
        
        # Isometric view
        drawing.CreateDrawViewFromModelView3(
            part_path, "*Isometric", 0.38, 0.29, 0, 0
        )
        
        # Insert model dimensions into front view
        drawing.Extension.SelectByID2("Drawing View1", "DRAWINGVIEW", 0, 0, 0, True, 0, None, 0)
        drawing.InsertModelAnnotations3(0, 1, True, True, True, False, 0)
        
        drawing.SaveAs3(output_path, 0, 2)
        sw.CloseDoc(drawing.GetTitle())
    
    finally:
        sw.ExitApp()
    
    print(f"Drawing saved to {output_path}")
```

### Update Custom Properties for All Parts in Assembly
```python
def update_assembly_properties(assembly_path, properties_to_set):
    """Batch update custom properties on all components in an assembly."""
    sw = win32com.client.Dispatch("SldWorks.Application")
    sw.Visible = True
    
    errors = win32com.client.VARIANT(
        win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0
    )
    warnings = win32com.client.VARIANT(
        win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0
    )
    
    asm = sw.OpenDoc7(assembly_path, 2, 0, "", errors, warnings)
    
    updated_count = 0
    skipped_files = set()
    
    def update_recursive(comp):
        nonlocal updated_count
        model_doc = comp.GetModelDoc2()
        
        if model_doc is not None:
            path = model_doc.GetPathName()
            
            # Skip library/standard parts
            if any(kw in path.lower() for kw in ["toolbox", "library", "standard"]):
                return
            
            if path in skipped_files:
                return
            
            config = comp.ReferencedConfiguration
            
            for name, value in properties_to_set.items():
                try:
                    model_doc.CustomInfo2(config, name) = value
                except Exception:
                    pass
            
            model_doc.Save3(1, 0, 0)
            updated_count += 1
            skipped_files.add(path)
        
        for child in comp.GetChildren():
            update_recursive(child)
    
    for top_comp in asm.GetComponents(False):
        update_recursive(top_comp)
    
    asm.Save3(1, 0, 0)
    sw.CloseDoc(asm.GetTitle())
    sw.ExitApp()
    
    print(f"Updated {updated_count} unique part files.")

# Usage:
# update_assembly_properties(
#     r"C:\projects\Machine_v2.SLDASM",
#     {"Revision": "B", "ApprovedBy": "Engineering", "ProjectCode": "P2024-001"}
# )
```

---

## Units Reference

SolidWorks API uses **meters** for length, **radians** for angles, **kg** for mass.

```python
# Conversion helpers
def mm(val):
    return val / 1000.0

def cm(val):
    return val / 100.0

def inch(val):
    return val * 0.0254

def deg(val):
    return val * 3.141592653589793 / 180.0

# Usage:
# depth = mm(10)        # 10mm → 0.01m
# angle = deg(45)       # 45° → 0.7854 rad
# length = inch(2.5)    # 2.5in → 0.0635m
```

## Error Handling

```python
import win32com.client
import pythoncom

def safe_connect():
    """Connect to SolidWorks with error handling."""
    try:
        sw = win32com.client.Dispatch("SldWorks.Application")
        sw.Visible = True
        return sw
    except pythoncom.com_error as e:
        if e.hresult == -2147221164:  # Class not registered
            raise RuntimeError(
                "SolidWorks is not installed or not registered. "
                "Install SolidWorks and ensure COM registration is complete."
            )
        elif e.hresult == -2147221005:  # Invalid class string
            raise RuntimeError(
                "Failed to create SolidWorks instance. "
                "Verify SolidWorks installation."
            )
        else:
            raise RuntimeError(f"Failed to connect to SolidWorks: {e}")

def safe_open_doc(sw, path, doc_type):
    """Open document with error handling."""
    errors = win32com.client.VARIANT(
        win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0
    )
    warnings = win32com.client.VARIANT(
        win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0
    )
    
    model = sw.OpenDoc7(path, doc_type, 0, "", errors, warnings)
    
    if errors.value != 0 or warnings.value != 0:
        raise RuntimeError(
            f"Error opening {path}: errors={errors.value}, warnings={warnings.value}"
        )
    
    if model is None:
        raise RuntimeError(f"Failed to open {path} — file may be corrupt or unsupported.")
    
    return model
```

## Best Practices

1. **Use background mode** for batch operations: `sw.Visible = False`
2. **Suppress rebuilds** during bulk changes, rebuild once at the end: `model.EditRebuild3()`
3. **Use error handling** with `OpenDoc7` and COM errors
4. **Release COM objects** properly: `sw.ExitApp()` when done
5. **Convert units carefully**: All API values are in meters/radians
6. **Record macros first**: Use SolidWorks Macro Recorder (Tools → Macro → Record) to get the VBA equivalent, then translate to Python
7. **Test on a single file** before batch processing hundreds of files
8. **Skip Toolbox/standard parts** when updating properties in assemblies
9. **Use `ClearSelection2(True)`** before selecting entities to avoid stale selections
10. **Save frequently** during long operations

## VBA-to-Python Translation Guide

SolidWorks macro recorder generates VBA. Here's how to translate:

| VBA | Python |
|-----|--------|
| `Dim swApp As Object` | `sw = win32com.client.Dispatch("SldWorks.Application")` |
| `Set swApp = Application.SldWorks` | (handled by Dispatch) |
| `Set Part = swApp.ActiveDoc` | `part = sw.ActiveDoc` |
| `boolParam = True` | `True` |
| `swApp.OpenDoc6(path, 1, 0, "", errors, warnings)` | `sw.OpenDoc7(path, 1, 0, "", errors, warnings)` |
| `Part.Extension.SelectByID2 ...` | Same call, but remove `Set` keyword |
| `Part.ClearSelection2 True` | `part.ClearSelection2(True)` |
| `Dim myStr As String` | Just assign: `mystr = "value"` |
| `Part.Parameter("D1@Sketch1").SystemValue` | Same |

## Installation

```bash
pip install pywin32
# or
pip install pypiwin32

# For enhanced array/COM support
pip install comtypes
pip install numpy
```

## Limitations

- **Windows only** — SolidWorks API requires Windows COM
- **SolidWorks license required** — Cannot run without a licensed SolidWorks installation
- **Single-threaded** — SolidWorks is not thread-safe; run operations sequentially
- **Version compatibility** — API calls may differ between SolidWorks versions (test on your version first)
- **No headless server mode** — SolidWorks needs a GUI session (or use `Visible=False` which still requires a desktop session)
- **Large file handling** — Very large assemblies may need special options (lightweight, speedpak)

## Resources

- [SolidWorks API Help](https://help.solidworks.com/) — Official documentation (local or online)
- [SolidWorks API Support](https://help.solidworks.com/api/) — Detailed API reference
- [pywin32 Documentation](https://mhammond.github.io/pywin32/) — COM client library
- [SolidWorks Macro Tutorial](https://my.solidworks.com/solidworks/guide/SOLIDWORKS_Introduction_Macros_TOC.pdf) — Getting started with macros
- [CodeStack](https://www.codestack.net/solidworks-api/) — Community SolidWorks API examples
