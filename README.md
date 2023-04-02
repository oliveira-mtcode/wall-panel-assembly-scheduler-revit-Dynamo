## Wall Panel Assembly Scheduler (Dynamo Python for Revit)

### What this does
Automates BOM scheduling and costing for modular wall panel assemblies in Autodesk Revit:
- Extracts modular wall panels by configurable rules.
- Reads custom parameters (fire rating, acoustic, finish, company metadata, etc.).
- Computes net wall area with deductions for doors/windows/voids.
- Estimates panel, connector, and joint accessory counts.
- Groups by configurable properties and exports a formatted Excel BOM (itemized and grouped).

### Tech choices
- Runtime: Dynamo Python inside Revit (supports CPython3 or IronPython 2.7).
- API: Revit API via Dynamo context.
- Excel: `openpyxl` for writing and formatting.

### Repository layout
- `scripts/dynamo_wall_panel_bom.py` — main Dynamo Python script.
- `config/wall_panel_bom_config.json` — parameter map, filters, grouping, color rules.
- `excel_templates/` — optional: procurement Excel templates (drop your company template here).
  - If `excel.template.enabled` is true in config and the template is missing, a minimal template is auto-generated at the configured path.

### Quick start
1) Open your Revit model.
2) Launch Dynamo, create a Python node (prefer CPython3). Paste the contents of `scripts/dynamo_wall_panel_bom.py` or reference via a Python node that reads the file.
3) Ensure `openpyxl` is available to the Python engine:
   - CPython3 (Dynamo 3.0+): install with `pip install openpyxl` in the configured environment.
   - IronPython: place an `openpyxl` wheel/site-packages compatible with IronPython on `sys.path` (alternatively use xlwings via CPython3; adjust script if needed).
4) Save or adjust `config/wall_panel_bom_config.json` to match your parameter names and filters.
5) Run the node. The script exports the BOM to your Documents folder by default.

### Configuration
`config/wall_panel_bom_config.json` controls everything important:
- `modular_wall_filter.rules`: list of rules to include only modular panels (e.g., Type Comments contains "modular").
- `parameter_map`: names of parameters to read from instance or type.
- `group_by`: keys used for grouping in the grouped BOM.
- `panel_hardware_rules`: module length, connectors per joint, and accessory rules.
- `export.mode`: `itemized`, `grouped`, or `both`.
- `excel`: output path, sheet names, and color coding per group-key.
  - Supports `${DOCUMENTS}` and `${DATETIME}` variables in `output_dir` and `file_name`.

Tip: If your company template requires specific columns, align the `headers` within the script or map to template sheet columns.

### Flow (high-level)
1) Collect walls per filter rules.
2) For each wall: read parameters, compute net area, estimate counts.
3) Produce itemized rows and optional grouped aggregates.
4) Export to Excel; format headers, autofit, filters, color rows by group.

### Geometry and net area
- First tries `HOST_AREA_COMPUTED` (Revit's net area).
- Falls back to `length × height − sum(opening width × height)` for inserts cutting the host (windows/doors/custom cutting families).

### Panel and hardware counts
- Panels: wall length divided by `module_length_ft` (ceiling), or a dedicated parameter if configured.
- Connectors: `(panels − 1) × connectors_per_joint`.
- Joint accessories: per-connector or per-panel multiplier.

### Customizing grouping and coloring
- `group_by` determines procurement groups.
- Color rules map a concatenated group key to a fill color (ARGB), e.g. `"type-a|paint|1hr": "FFFFE699"`.

### Error handling and reruns
- Script is idempotent and safe to rerun; it overwrites the workbook if the same file name is used.
- Skips problematic elements but continues processing.

### Frequently asked
- Q: Can I use this as a Revit Add-in instead?  
  A: Yes. The logic here can be ported to a C# add-in. We chose Dynamo Python for faster deployment.
- Q: How do I map my company parameter names?  
  A: Edit `parameter_map` to match your Revit shared/project parameters.
- Q: Where is the file saved?  
  A: `Documents/WallPanelBOM/WallPanel_BOM_<timestamp>.xlsx` by default. Change in `excel.output_dir`.

### Support matrix
- Revit: 2020+ (tested via API features used). Older versions may work.
- Dynamo: 2.12+ with CPython3 preferred for easier `openpyxl`.

### Contributing and maintenance
- Keep business rules in config. Avoid editing code for every procurement tweak.
- Add new grouping fields by updating `group_by` and ensuring headers exist.





