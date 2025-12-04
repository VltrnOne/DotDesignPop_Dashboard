"""
JSON to PBIP Converter
======================
Converts dashboard JSON definitions to complete Power BI PBIP projects.

This is the main entry point for the template system.
Input: Dashboard definition JSON
Output: Complete PBIP folder ready for Power BI

Usage:
    python json_to_pbip.py dashboard.json --output ./output

Or via Python:
    from json_to_pbip import DashboardBuilder
    builder = DashboardBuilder("dashboard.json")
    builder.build("./output")
"""

import json
import os
import uuid
from pathlib import Path
from typing import Dict, List, Any, Optional
from dataclasses import dataclass


# Visual type mapping from JSON schema to Power BI visual types
VISUAL_TYPE_MAP = {
    "card": "card",
    "multiRowCard": "multiRowCard",
    "table": "tableEx",
    "matrix": "pivotTable",
    "clusteredBar": "clusteredBarChart",
    "clusteredColumn": "clusteredColumnChart",
    "stackedBar": "stackedBarChart",
    "stackedColumn": "stackedColumnChart",
    "line": "lineChart",
    "area": "areaChart",
    "combo": "comboChart",
    "pie": "pieChart",
    "donut": "donutChart",
    "treemap": "treemap",
    "funnel": "funnel",
    "gauge": "gauge",
    "kpi": "kpi",
    "slicer": "slicer",
    "dateSlicer": "advancedSlicerVisual",
    "map": "map",
    "filledMap": "filledMap",
    "textbox": "textbox",
    "image": "image",
    "shape": "shape",
    "button": "actionButton",
    "bookmark": "bookmarkNavigator"
}


@dataclass
class BuildConfig:
    """Build configuration options"""
    output_dir: Path
    data_source: Optional[str] = None
    validate: bool = True
    verbose: bool = True


class DashboardBuilder:
    """
    Builds Power BI PBIP projects from JSON dashboard definitions.

    The JSON defines:
    - Theme (colors, typography)
    - Data model (tables, measures, relationships)
    - Pages and visuals (layout, data bindings, formatting)

    Power BI Desktop connects to your actual data source when you open the PBIP.
    """

    def __init__(self, json_path: str):
        self.json_path = Path(json_path)
        self.config: Dict = {}
        self.project_name: str = ""
        self._load_config()

    def _load_config(self):
        """Load and parse the dashboard JSON"""
        with open(self.json_path, 'r', encoding='utf-8') as f:
            self.config = json.load(f)

        self.project_name = self.config.get("name", "Dashboard")

        if self.config.get("verbose", True):
            print(f"Loaded dashboard config: {self.project_name}")
            print(f"  Version: {self.config.get('version', '1.0.0')}")
            print(f"  Pages: {len(self.config.get('pages', []))}")

    def build(self, output_dir: str, data_source: Optional[str] = None) -> Path:
        """
        Build the complete PBIP project.

        Args:
            output_dir: Directory to create the PBIP project in
            data_source: Optional path to data file (Excel/CSV) for the model

        Returns:
            Path to the generated PBIP project
        """
        config = BuildConfig(
            output_dir=Path(output_dir),
            data_source=data_source,
            verbose=True
        )

        project_dir = config.output_dir / f"{self.project_name}_PBIP"

        # Create directory structure
        self._create_directories(project_dir)

        # Generate all files
        self._write_pbip_file(project_dir)
        self._write_semantic_model(project_dir, config)
        self._write_report(project_dir)
        self._write_theme(project_dir)

        print(f"\nPBIP project created at: {project_dir}")
        return project_dir

    def _create_directories(self, project_dir: Path):
        """Create the PBIP folder structure"""
        dirs = [
            project_dir,
            project_dir / f"{self.project_name}.SemanticModel",
            project_dir / f"{self.project_name}.SemanticModel" / "definition",
            project_dir / f"{self.project_name}.SemanticModel" / "definition" / "tables",
            project_dir / f"{self.project_name}.Report",
            project_dir / f"{self.project_name}.Report" / "StaticResources",
            project_dir / f"{self.project_name}.Report" / "StaticResources" / "SharedResources",
            project_dir / f"{self.project_name}.Report" / "StaticResources" / "SharedResources" / "BaseThemes",
        ]

        for d in dirs:
            d.mkdir(parents=True, exist_ok=True)

    def _write_pbip_file(self, project_dir: Path):
        """Write the main .pbip file"""
        pbip = {
            "version": "1.0",
            "artifacts": [
                {"report": {"path": f"{self.project_name}.Report"}}
            ],
            "settings": {
                "enableAutoRecovery": True
            }
        }

        with open(project_dir / f"{self.project_name}.pbip", 'w') as f:
            json.dump(pbip, f, indent=2)

    def _write_semantic_model(self, project_dir: Path, config: BuildConfig):
        """Write all semantic model definition files"""
        model_dir = project_dir / f"{self.project_name}.SemanticModel"
        def_dir = model_dir / "definition"
        tables_dir = def_dir / "tables"

        # .platform file
        platform = {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
            "metadata": {
                "type": "SemanticModel",
                "displayName": self.project_name
            },
            "config": {
                "version": "2.0",
                "logicalId": f"{self.project_name.lower().replace(' ', '-')}-model"
            }
        }
        with open(def_dir / ".platform", 'w') as f:
            json.dump(platform, f, indent=2)

        # item.config.json
        item_config = {
            "type": "semanticModel",
            "logicalId": f"{self.project_name.lower().replace(' ', '-')}-model"
        }
        with open(model_dir / "item.config.json", 'w') as f:
            json.dump(item_config, f, indent=2)

        # model.tmdl
        model_tmdl = """model Model
  culture: en-US
  defaultPowerBIDataSourceVersion: powerBI_V3
  sourceQueryCulture: en-US
"""
        with open(def_dir / "model.tmdl", 'w') as f:
            f.write(model_tmdl)

        # Write tables
        data_model = self.config.get("dataModel", {})
        tables = data_model.get("tables", [])

        for table in tables:
            self._write_table_tmdl(tables_dir, table, config)

        # Write measures table
        measures = data_model.get("measures", [])
        if measures:
            self._write_measures_tmdl(tables_dir, measures)

        # Write relationships
        relationships = data_model.get("relationships", [])
        if relationships:
            self._write_relationships_tmdl(def_dir, relationships)

    def _write_table_tmdl(self, tables_dir: Path, table: Dict, config: BuildConfig):
        """Write a single table TMDL file"""
        name = table["name"]
        source_sheet = table.get("sourceSheet", name)

        tmdl = f"""table '{name}'
  lineageTag: {uuid.uuid4()}

"""

        # Add columns
        for col in table.get("columns", []):
            col_name = col["name"]
            col_type = col.get("type", "string")
            tmdl += f"""  column '{col_name}'
    dataType: {col_type}
    lineageTag: {uuid.uuid4()}
    summarizeBy: none
    sourceColumn: {col_name}

"""

        # Add partition (M query)
        if config.data_source:
            data_path = str(config.data_source).replace("\\", "\\\\")
            tmdl += f"""  partition '{name}' = m
    mode: import
    source =
      let
        Source = Excel.Workbook(File.Contents("{data_path}"), null, true),
        {source_sheet}_Sheet = Source{{[Item="{source_sheet}",Kind="Sheet"]}}[Data],
        #"Promoted Headers" = Table.PromoteHeaders({source_sheet}_Sheet, [PromoteAllScalars=true])
      in
        #"Promoted Headers"
"""
        else:
            # Placeholder partition - user will connect data in Power BI
            tmdl += f"""  partition '{name}' = m
    mode: import
    source =
      let
        // Connect your data source here
        // This is a placeholder - configure in Power BI Desktop
        Source = #table({{{", ".join([f'"{c["name"]}"' for c in table.get("columns", [])])}}}, {{}})
      in
        Source
"""

        with open(tables_dir / f"{name}.tmdl", 'w') as f:
            f.write(tmdl)

    def _write_measures_tmdl(self, tables_dir: Path, measures: List[Dict]):
        """Write the Measures table with all DAX measures"""
        tmdl = f"""table Measures
  lineageTag: {uuid.uuid4()}

"""

        for measure in measures:
            name = measure["name"]
            expression = measure["expression"]
            folder = measure.get("displayFolder", "")
            format_str = measure.get("formatString", "")

            tmdl += f"""  measure '{name}' = {expression}
    lineageTag: {uuid.uuid4()}
"""
            if folder:
                tmdl += f"""    displayFolder: {folder}
"""
            if format_str:
                tmdl += f"""    formatString: {format_str}
"""
            tmdl += "\n"

        # Dummy column for measures table
        tmdl += f"""  column MeasuresColumn
    dataType: int64
    isHidden
    lineageTag: {uuid.uuid4()}
    summarizeBy: none
    sourceColumn: MeasuresColumn

  partition Measures = m
    mode: import
    source =
      let
        Source = #table({{"MeasuresColumn"}}, {{{{1}}}})
      in
        Source
"""

        with open(tables_dir / "Measures.tmdl", 'w') as f:
            f.write(tmdl)

    def _write_relationships_tmdl(self, def_dir: Path, relationships: List[Dict]):
        """Write relationships TMDL file"""
        tmdl = ""

        for rel in relationships:
            from_info = rel["from"]
            to_info = rel["to"]
            is_active = rel.get("isActive", True)

            tmdl += f"""relationship {str(uuid.uuid4())[:8]}
  fromColumn: '{from_info["table"]}'.'{from_info["column"]}'
  toColumn: '{to_info["table"]}'.'{to_info["column"]}'
"""
            if not is_active:
                tmdl += "  isActive: false\n"
            tmdl += "\n"

        with open(def_dir / "relationships.tmdl", 'w') as f:
            f.write(tmdl)

    def _write_report(self, project_dir: Path):
        """Write report definition files"""
        report_dir = project_dir / f"{self.project_name}.Report"
        theme_name = self.config.get("theme", {}).get("name", "Default")

        # .platform file
        platform = {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
            "metadata": {
                "type": "Report",
                "displayName": self.project_name
            },
            "config": {
                "version": "2.0",
                "logicalId": f"{self.project_name.lower().replace(' ', '-')}-report"
            }
        }
        with open(report_dir / ".platform", 'w') as f:
            json.dump(platform, f, indent=2)

        # item.config.json
        item_config = {
            "type": "report",
            "logicalId": f"{self.project_name.lower().replace(' ', '-')}-report"
        }
        with open(report_dir / "item.config.json", 'w') as f:
            json.dump(item_config, f, indent=2)

        # Convert pages to Power BI format
        pages = [self._convert_page(p) for p in self.config.get("pages", [])]

        # report.json
        canvas = self.config.get("canvas", {})
        report = {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/1.0.0/schema.json",
            "themeCollection": {
                "baseTheme": {
                    "name": theme_name,
                    "reportVersionAtImport": "5.51",
                    "type": "SharedResources"
                }
            },
            "datasetBinding": {
                "byConnection": {
                    "connectionString": f"Data Source=\"{self.project_name}.SemanticModel\";",
                    "pbiModelDatabaseName": self.project_name
                }
            },
            "defaultDrillFilterOtherVisuals": True,
            "pages": pages
        }

        with open(report_dir / "report.json", 'w') as f:
            json.dump(report, f, indent=2)

    def _convert_page(self, page_config: Dict) -> Dict:
        """Convert a page definition to Power BI format"""
        canvas = self.config.get("canvas", {})

        page = {
            "name": page_config.get("name", str(uuid.uuid4())[:8]),
            "displayName": page_config.get("displayName", "Page"),
            "displayOption": 0,
            "width": canvas.get("width", 1280),
            "height": canvas.get("height", 720),
            "visuals": []
        }

        for visual_config in page_config.get("visuals", []):
            visual = self._convert_visual(visual_config)
            page["visuals"].append(visual)

        return page

    def _convert_visual(self, visual_config: Dict) -> Dict:
        """Convert a visual definition to Power BI format"""
        visual_id = visual_config.get("id", str(uuid.uuid4()).replace("-", "")[:32])
        visual_type = VISUAL_TYPE_MAP.get(visual_config["type"], visual_config["type"])
        position = visual_config["position"]
        data = visual_config.get("data", {})

        visual = {
            "name": visual_id,
            "title": visual_config.get("title", ""),
            "visualType": visual_type,
            "position": {
                "x": position["x"],
                "y": position["y"],
                "width": position["width"],
                "height": position["height"],
                "tabOrder": 0
            },
            "prototypeQuery": self._build_query(data, visual_type),
            "visualConfiguration": self._build_visual_config(visual_config)
        }

        return visual

    def _build_query(self, data: Dict, visual_type: str) -> Dict:
        """Build the prototype query for a visual"""
        projections = {}
        select_items = []
        from_tables = set()

        # Process categories/dimensions
        categories = data.get("category", []) or data.get("rows", [])
        for i, field in enumerate(categories):
            table, column = self._parse_field(field)
            from_tables.add(table)

            select_items.append({
                "Column": {
                    "Expression": {"SourceRef": {"Entity": table}},
                    "Property": column
                },
                "Name": f"{table}.{column}"
            })

            role = "Rows" if "rows" in data else "Category"
            if role not in projections:
                projections[role] = []
            projections[role].append({"queryRef": f"{table}.{column}"})

        # Process columns (for matrix)
        for field in data.get("columns", []):
            table, column = self._parse_field(field)
            from_tables.add(table)

            select_items.append({
                "Column": {
                    "Expression": {"SourceRef": {"Entity": table}},
                    "Property": column
                },
                "Name": f"{table}.{column}"
            })

            if "Columns" not in projections:
                projections["Columns"] = []
            projections["Columns"].append({"queryRef": f"{table}.{column}"})

        # Process values/measures
        for field in data.get("values", []):
            table, measure = self._parse_field(field)
            from_tables.add(table)

            select_items.append({
                "Measure": {
                    "Expression": {"SourceRef": {"Entity": table}},
                    "Property": measure
                },
                "Name": f"{table}.{measure}"
            })

            if "Values" not in projections:
                projections["Values"] = []
            projections["Values"].append({"queryRef": f"{table}.{measure}"})

        # Build from clause
        from_clause = [{"Name": t, "Entity": t, "Type": 0} for t in from_tables]

        return {
            "Version": 2,
            "From": from_clause,
            "Select": select_items,
            "projections": projections
        }

    def _parse_field(self, field: str) -> tuple:
        """Parse a field reference like 'Table.Column' into (table, column)"""
        if "." in field:
            parts = field.split(".", 1)
            return parts[0], parts[1]
        return "Measures", field

    def _build_visual_config(self, visual_config: Dict) -> Dict:
        """Build visual configuration object"""
        formatting = visual_config.get("formatting", {})
        theme = self.config.get("theme", {}).get("colors", {})

        config = {
            "visualType": VISUAL_TYPE_MAP.get(visual_config["type"], visual_config["type"]),
            "drillFilterOtherVisuals": True,
            "objects": {}
        }

        # Add title configuration
        if visual_config.get("showTitle", True) and visual_config.get("title"):
            config["objects"]["title"] = [{
                "properties": {
                    "show": {"expr": {"Literal": {"Value": "true"}}},
                    "text": {"expr": {"Literal": {"Value": f"'{visual_config['title']}'"}}}
                }
            }]

        # Add background
        if formatting.get("background"):
            bg = formatting["background"]
            config["objects"]["background"] = [{
                "properties": {
                    "show": {"expr": {"Literal": {"Value": "true"}}},
                    "color": {"solid": {"color": bg.get("color", "#FFFFFF")}}
                }
            }]

        # Add border
        if formatting.get("border", {}).get("show"):
            border = formatting["border"]
            config["objects"]["border"] = [{
                "properties": {
                    "show": {"expr": {"Literal": {"Value": "true"}}},
                    "color": {"solid": {"color": border.get("color", "#E0E0E0")}}
                }
            }]

        # Add data colors from theme
        if theme.get("primary"):
            config["objects"]["dataPoint"] = [{
                "properties": {
                    "fill": {"solid": {"color": theme["primary"]}}
                }
            }]

        return config

    def _write_theme(self, project_dir: Path):
        """Write the theme JSON file"""
        theme_dir = project_dir / f"{self.project_name}.Report" / "StaticResources" / "SharedResources" / "BaseThemes"
        theme_config = self.config.get("theme", {})
        colors = theme_config.get("colors", {})

        theme = {
            "name": theme_config.get("name", "Default"),
            "dataColors": theme_config.get("dataColors", [
                colors.get("primary", "#5B4B8A"),
                colors.get("primaryLight", "#7B68A6"),
                colors.get("primaryLighter", "#9D8EC2"),
                colors.get("good", "#4CAF50"),
                colors.get("neutral", "#FFC107"),
                colors.get("bad", "#E57373")
            ]),
            "background": colors.get("surface", "#FFFFFF"),
            "foreground": colors.get("textPrimary", "#333333"),
            "tableAccent": colors.get("primary", "#5B4B8A"),
            "good": colors.get("good", "#4CAF50"),
            "neutral": colors.get("neutral", "#FFC107"),
            "bad": colors.get("bad", "#E57373"),
            "textClasses": {
                "title": {
                    "fontFace": theme_config.get("typography", {}).get("titleFont", "Segoe UI Semibold"),
                    "color": colors.get("primary", "#5B4B8A")
                },
                "header": {
                    "fontFace": theme_config.get("typography", {}).get("titleFont", "Segoe UI Semibold"),
                    "color": colors.get("textPrimary", "#333333")
                },
                "label": {
                    "fontFace": theme_config.get("typography", {}).get("bodyFont", "Segoe UI"),
                    "color": colors.get("textSecondary", "#666666")
                },
                "callout": {
                    "fontFace": "Segoe UI Light",
                    "color": colors.get("primary", "#5B4B8A")
                }
            },
            "visualStyles": {
                "*": {
                    "*": {
                        "background": [{"solid": {"color": colors.get("surface", "#FFFFFF")}}],
                        "border": [{"solid": {"color": "#E0E0E0"}}],
                        "visualHeader": [{"foreground": {"solid": {"color": colors.get("textPrimary", "#333333")}}}]
                    }
                }
            }
        }

        theme_name = theme_config.get("name", "Default").replace(" ", "")
        with open(theme_dir / f"{theme_name}.json", 'w') as f:
            json.dump(theme, f, indent=2)


def main():
    import argparse

    parser = argparse.ArgumentParser(
        description="Convert dashboard JSON to Power BI PBIP project"
    )
    parser.add_argument("json_file", help="Path to dashboard definition JSON")
    parser.add_argument("--output", "-o", default=".", help="Output directory")
    parser.add_argument("--data", "-d", help="Optional data source file (Excel/CSV)")

    args = parser.parse_args()

    builder = DashboardBuilder(args.json_file)
    builder.build(args.output, args.data)


if __name__ == "__main__":
    main()
