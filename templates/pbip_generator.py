"""
Power BI Project (PBIP) Generator
=================================
Generates complete Power BI projects from data and configuration.
Reverse-engineered from DataFlip Transportation & Logistics dashboard.

Usage:
    from pbip_generator import PBIPGenerator

    generator = PBIPGenerator(
        project_name="MyDashboard",
        data_source="path/to/data.xlsx",
        output_dir="./output"
    )
    generator.generate()
"""

import json
import os
import shutil
from pathlib import Path
from typing import Dict, List, Any, Optional
from dataclasses import dataclass, field
from enum import Enum
import uuid

class VisualType(Enum):
    CARD = "card"
    TABLE = "tableEx"
    MATRIX = "pivotTable"
    CLUSTERED_BAR = "clusteredBarChart"
    CLUSTERED_COLUMN = "clusteredColumnChart"
    LINE = "lineChart"
    AREA = "areaChart"
    DONUT = "donutChart"
    PIE = "pieChart"
    SLICER = "slicer"
    TEXTBOX = "textbox"
    IMAGE = "image"
    SHAPE = "shape"


@dataclass
class ThemeConfig:
    """Dashboard theme configuration"""
    name: str = "DataFlip Standard"
    primary: str = "#5B4B8A"
    primary_light: str = "#7B68A6"
    primary_lighter: str = "#9D8EC2"
    background: str = "#1E1E3F"
    surface: str = "#FFFFFF"
    text_primary: str = "#333333"
    text_secondary: str = "#666666"
    good: str = "#4CAF50"
    neutral: str = "#FFC107"
    bad: str = "#E57373"

    @property
    def data_colors(self) -> List[str]:
        return [
            self.primary,
            self.primary_light,
            self.primary_lighter,
            self.good,
            self.neutral,
            self.bad,
            "#00A1E4",
            "#FF9800"
        ]


@dataclass
class LayoutRegion:
    """Defines a region on the canvas"""
    x: int
    y: int
    width: int
    height: int


@dataclass
class CanvasLayout:
    """Standard canvas layout with regions"""
    width: int = 1280
    height: int = 720

    # Standard regions
    header: LayoutRegion = field(default_factory=lambda: LayoutRegion(0, 0, 1280, 60))
    nav_panel: LayoutRegion = field(default_factory=lambda: LayoutRegion(0, 60, 120, 660))
    main_content: LayoutRegion = field(default_factory=lambda: LayoutRegion(120, 60, 1160, 660))

    # Main content sub-regions
    kpi_row: LayoutRegion = field(default_factory=lambda: LayoutRegion(140, 80, 1100, 100))
    top_right_chart: LayoutRegion = field(default_factory=lambda: LayoutRegion(750, 80, 490, 200))
    center_left: LayoutRegion = field(default_factory=lambda: LayoutRegion(140, 200, 580, 280))
    center_right: LayoutRegion = field(default_factory=lambda: LayoutRegion(750, 300, 490, 180))
    bottom_section: LayoutRegion = field(default_factory=lambda: LayoutRegion(140, 500, 1100, 200))


@dataclass
class Visual:
    """Represents a Power BI visual"""
    name: str
    visual_type: VisualType
    x: int
    y: int
    width: int
    height: int
    title: str = ""
    measures: List[str] = field(default_factory=list)
    dimensions: List[str] = field(default_factory=list)
    filters: List[Dict] = field(default_factory=list)
    config: Dict = field(default_factory=dict)

    def to_dict(self) -> Dict:
        """Convert to Power BI report.json visual format"""
        visual_id = str(uuid.uuid4()).replace("-", "")[:32]

        return {
            "name": visual_id,
            "title": self.title,
            "visualType": self.visual_type.value,
            "position": {
                "x": self.x,
                "y": self.y,
                "width": self.width,
                "height": self.height,
                "tabOrder": 0
            },
            "prototypeQuery": self._build_query(),
            "visualConfiguration": self._build_config()
        }

    def _build_query(self) -> Dict:
        """Build prototype query for the visual"""
        projections = {}
        select_items = []

        # Add dimensions (categories)
        for i, dim in enumerate(self.dimensions):
            table, column = dim.split(".")
            select_items.append({
                "Column": {
                    "Expression": {"SourceRef": {"Entity": table}},
                    "Property": column
                },
                "Name": f"{table}.{column}"
            })
            if "Category" not in projections:
                projections["Category"] = []
            projections["Category"].append({"queryRef": f"{table}.{column}"})

        # Add measures (values)
        for i, measure in enumerate(self.measures):
            table, meas = measure.split(".")
            select_items.append({
                "Measure": {
                    "Expression": {"SourceRef": {"Entity": table}},
                    "Property": meas
                },
                "Name": f"{table}.{meas}"
            })
            if "Values" not in projections:
                projections["Values"] = []
            projections["Values"].append({"queryRef": f"{table}.{meas}"})

        return {
            "Version": 2,
            "From": self._get_from_clause(),
            "Select": select_items,
            "projections": projections
        }

    def _get_from_clause(self) -> List[Dict]:
        """Extract tables from dimensions and measures"""
        tables = set()
        for item in self.dimensions + self.measures:
            tables.add(item.split(".")[0])

        return [{"Name": t, "Entity": t, "Type": 0} for t in tables]

    def _build_config(self) -> Dict:
        """Build visual configuration"""
        return {
            "visualType": self.visual_type.value,
            "drillFilterOtherVisuals": True,
            "objects": self.config
        }


@dataclass
class ReportPage:
    """Represents a report page"""
    name: str
    display_name: str
    visuals: List[Visual] = field(default_factory=list)
    background_color: str = "#F5F5F5"

    def to_dict(self) -> Dict:
        """Convert to Power BI report.json page format"""
        return {
            "name": self.name,
            "displayName": self.display_name,
            "displayOption": 0,
            "width": 1280,
            "height": 720,
            "visuals": [v.to_dict() for v in self.visuals]
        }


class PBIPGenerator:
    """
    Generates complete Power BI PBIP projects.

    Features:
    - Creates semantic model with tables and measures
    - Generates report pages with configured visuals
    - Applies consistent theming
    - Supports multiple data sources (Excel, CSV, SQL)
    """

    def __init__(
        self,
        project_name: str,
        data_source: str,
        output_dir: str,
        theme: Optional[ThemeConfig] = None,
        layout: Optional[CanvasLayout] = None
    ):
        self.project_name = project_name
        self.data_source = Path(data_source)
        self.output_dir = Path(output_dir)
        self.theme = theme or ThemeConfig()
        self.layout = layout or CanvasLayout()

        self.tables: List[Dict] = []
        self.measures: List[Dict] = []
        self.relationships: List[Dict] = []
        self.pages: List[ReportPage] = []

    def add_table(
        self,
        name: str,
        source_sheet: str = None,
        columns: List[Dict] = None,
        is_date_table: bool = False
    ):
        """Add a table to the semantic model"""
        self.tables.append({
            "name": name,
            "source_sheet": source_sheet or name,
            "columns": columns or [],
            "is_date_table": is_date_table
        })

    def add_measure(
        self,
        name: str,
        expression: str,
        table: str = "Measures",
        format_string: str = None,
        display_folder: str = None
    ):
        """Add a DAX measure"""
        self.measures.append({
            "name": name,
            "expression": expression,
            "table": table,
            "format_string": format_string,
            "display_folder": display_folder
        })

    def add_relationship(
        self,
        from_table: str,
        from_column: str,
        to_table: str,
        to_column: str,
        is_active: bool = True
    ):
        """Add a relationship between tables"""
        self.relationships.append({
            "from_table": from_table,
            "from_column": from_column,
            "to_table": to_table,
            "to_column": to_column,
            "is_active": is_active
        })

    def add_page(self, page: ReportPage):
        """Add a report page"""
        self.pages.append(page)

    def create_overview_page(
        self,
        kpi_measures: List[str],
        trend_dimension: str,
        trend_measure: str,
        matrix_rows: List[str],
        matrix_cols: List[str],
        matrix_values: List[str]
    ) -> ReportPage:
        """
        Create a standard overview page based on the DataFlip template.

        Args:
            kpi_measures: List of measures for KPI cards (e.g., ["Measures.Total Bookings"])
            trend_dimension: Dimension for trend chart X-axis (e.g., "Date.Month")
            trend_measure: Measure for trend chart (e.g., "Measures.Total Bookings")
            matrix_rows: Row dimensions for the matrix
            matrix_cols: Column dimensions for the matrix
            matrix_values: Value measures for the matrix
        """
        page = ReportPage(
            name="OverviewPage",
            display_name="Overall"
        )

        # Create KPI cards row
        card_width = 140
        card_height = 90
        card_spacing = 20
        start_x = 150
        start_y = 90

        for i, measure in enumerate(kpi_measures[:6]):
            page.visuals.append(Visual(
                name=f"kpi_card_{i}",
                visual_type=VisualType.CARD,
                x=start_x + (card_width + card_spacing) * i,
                y=start_y,
                width=card_width,
                height=card_height,
                measures=[measure],
                config=self._card_config()
            ))

        # Trend line chart (top right)
        page.visuals.append(Visual(
            name="trend_chart",
            visual_type=VisualType.AREA,
            x=750,
            y=90,
            width=480,
            height=180,
            title="Monthly Trend",
            dimensions=[trend_dimension],
            measures=[trend_measure],
            config=self._line_chart_config()
        ))

        # Matrix heatmap (center left)
        page.visuals.append(Visual(
            name="detail_matrix",
            visual_type=VisualType.MATRIX,
            x=150,
            y=200,
            width=580,
            height=280,
            title="Detailed Analysis",
            dimensions=matrix_rows + matrix_cols,
            measures=matrix_values,
            config=self._matrix_config()
        ))

        # Donut charts (center right)
        page.visuals.append(Visual(
            name="donut_1",
            visual_type=VisualType.DONUT,
            x=750,
            y=290,
            width=230,
            height=180,
            title="By Category",
            dimensions=[matrix_rows[0]] if matrix_rows else [],
            measures=[matrix_values[0]] if matrix_values else [],
            config=self._donut_config()
        ))

        page.visuals.append(Visual(
            name="donut_2",
            visual_type=VisualType.DONUT,
            x=1000,
            y=290,
            width=230,
            height=180,
            title="By Type",
            dimensions=[matrix_cols[0]] if matrix_cols else [],
            measures=[matrix_values[0]] if matrix_values else [],
            config=self._donut_config()
        ))

        # Bottom bar charts
        page.visuals.append(Visual(
            name="bar_chart_1",
            visual_type=VisualType.CLUSTERED_BAR,
            x=750,
            y=490,
            width=230,
            height=180,
            title="Top Items",
            dimensions=[matrix_rows[0]] if matrix_rows else [],
            measures=[matrix_values[0]] if matrix_values else [],
            config=self._bar_chart_config()
        ))

        page.visuals.append(Visual(
            name="bar_chart_2",
            visual_type=VisualType.CLUSTERED_BAR,
            x=1000,
            y=490,
            width=230,
            height=180,
            title="Top Destinations",
            dimensions=[matrix_cols[0]] if matrix_cols else [],
            measures=[matrix_values[0]] if matrix_values else [],
            config=self._bar_chart_config()
        ))

        return page

    def create_detail_page(
        self,
        page_name: str,
        display_name: str,
        kpi_measures: List[str],
        main_chart_type: VisualType,
        main_dimension: str,
        main_measure: str,
        table_columns: List[str],
        table_measures: List[str]
    ) -> ReportPage:
        """Create a detail/analysis page"""
        page = ReportPage(
            name=page_name,
            display_name=display_name
        )

        # KPI cards
        card_width = 180
        start_x = 150

        for i, measure in enumerate(kpi_measures[:3]):
            page.visuals.append(Visual(
                name=f"kpi_{i}",
                visual_type=VisualType.CARD,
                x=start_x + (card_width + 20) * i,
                y=90,
                width=card_width,
                height=90,
                measures=[measure],
                config=self._card_config()
            ))

        # Main chart (left side)
        page.visuals.append(Visual(
            name="main_chart",
            visual_type=main_chart_type,
            x=150,
            y=200,
            width=400,
            height=250,
            title=f"{display_name} Chart",
            dimensions=[main_dimension],
            measures=[main_measure],
            config=self._bar_chart_config()
        ))

        # Summary table (right side)
        page.visuals.append(Visual(
            name="summary_table",
            visual_type=VisualType.TABLE,
            x=580,
            y=90,
            width=650,
            height=280,
            title=f"{display_name} Summary",
            dimensions=table_columns,
            measures=table_measures,
            config=self._table_config()
        ))

        # Detail table (bottom)
        page.visuals.append(Visual(
            name="detail_table",
            visual_type=VisualType.TABLE,
            x=150,
            y=470,
            width=1080,
            height=200,
            title="Detailed Data",
            dimensions=table_columns,
            measures=table_measures,
            config=self._table_config()
        ))

        return page

    def _card_config(self) -> Dict:
        """Configuration for KPI cards"""
        return {
            "general": [{"properties": {"responsive": {"expr": {"Literal": {"Value": "true"}}}}}],
            "categoryLabels": [{"properties": {"show": {"expr": {"Literal": {"Value": "true"}}}}}],
            "labels": [{"properties": {
                "color": {"solid": {"color": self.theme.primary}},
                "fontSize": {"expr": {"Literal": {"Value": "28D"}}}
            }}]
        }

    def _table_config(self) -> Dict:
        """Configuration for tables"""
        return {
            "general": [{"properties": {"responsive": {"expr": {"Literal": {"Value": "true"}}}}}],
            "columnHeaders": [{"properties": {
                "fontColor": {"solid": {"color": "#FFFFFF"}},
                "backColor": {"solid": {"color": self.theme.primary}}
            }}],
            "values": [{"properties": {
                "fontColorPrimary": {"solid": {"color": self.theme.text_primary}}
            }}],
            "grid": [{"properties": {
                "gridVertical": {"expr": {"Literal": {"Value": "true"}}},
                "gridHorizontal": {"expr": {"Literal": {"Value": "true"}}}
            }}]
        }

    def _matrix_config(self) -> Dict:
        """Configuration for matrix with heatmap"""
        return {
            "general": [{"properties": {"responsive": {"expr": {"Literal": {"Value": "true"}}}}}],
            "columnHeaders": [{"properties": {
                "fontColor": {"solid": {"color": "#FFFFFF"}},
                "backColor": {"solid": {"color": self.theme.primary}}
            }}],
            "rowHeaders": [{"properties": {
                "fontColor": {"solid": {"color": self.theme.text_primary}}
            }}],
            "values": [{"properties": {
                "backColorPrimary": {"solid": {"color": self.theme.primary_lighter}},
                "fontColorPrimary": {"solid": {"color": self.theme.text_primary}}
            }}]
        }

    def _bar_chart_config(self) -> Dict:
        """Configuration for bar charts"""
        return {
            "dataPoint": [{"properties": {
                "fill": {"solid": {"color": self.theme.primary}}
            }}],
            "categoryAxis": [{"properties": {
                "labelColor": {"solid": {"color": self.theme.text_primary}}
            }}],
            "valueAxis": [{"properties": {
                "labelColor": {"solid": {"color": self.theme.text_secondary}}
            }}]
        }

    def _line_chart_config(self) -> Dict:
        """Configuration for line/area charts"""
        return {
            "dataPoint": [{"properties": {
                "fill": {"solid": {"color": self.theme.primary}}
            }}],
            "fillPoint": [{"properties": {
                "show": {"expr": {"Literal": {"Value": "true"}}}
            }}],
            "lineStyles": [{"properties": {
                "strokeWidth": {"expr": {"Literal": {"Value": "2D"}}}
            }}]
        }

    def _donut_config(self) -> Dict:
        """Configuration for donut charts"""
        return {
            "slices": [{"properties": {
                "fill": {"solid": {"color": self.theme.primary}}
            }}],
            "labels": [{"properties": {
                "show": {"expr": {"Literal": {"Value": "true"}}},
                "labelStyle": {"expr": {"Literal": {"Value": "'Both'"}}}
            }}]
        }

    def generate(self):
        """Generate the complete PBIP project"""
        project_dir = self.output_dir / f"{self.project_name}_PBIP"

        # Create directory structure
        self._create_directories(project_dir)

        # Generate files
        self._write_pbip_file(project_dir)
        self._write_semantic_model(project_dir)
        self._write_report(project_dir)
        self._write_theme(project_dir)

        print(f"PBIP project generated at: {project_dir}")
        return project_dir

    def _create_directories(self, project_dir: Path):
        """Create PBIP directory structure"""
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
        """Write main .pbip file"""
        pbip_content = {
            "version": "1.0",
            "artifacts": [
                {
                    "report": {
                        "path": f"{self.project_name}.Report"
                    }
                }
            ],
            "settings": {
                "enableAutoRecovery": True
            }
        }

        with open(project_dir / f"{self.project_name}.pbip", "w") as f:
            json.dump(pbip_content, f, indent=2)

    def _write_semantic_model(self, project_dir: Path):
        """Write semantic model definition files"""
        model_dir = project_dir / f"{self.project_name}.SemanticModel"
        def_dir = model_dir / "definition"
        tables_dir = def_dir / "tables"

        # Write .platform file
        platform = {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
            "metadata": {
                "type": "SemanticModel",
                "displayName": self.project_name
            },
            "config": {
                "version": "2.0",
                "logicalId": f"{self.project_name.lower()}-semantic-model"
            }
        }

        with open(def_dir / ".platform", "w") as f:
            json.dump(platform, f, indent=2)

        # Write item.config.json
        item_config = {
            "type": "semanticModel",
            "logicalId": f"{self.project_name.lower()}-semantic-model"
        }

        with open(model_dir / "item.config.json", "w") as f:
            json.dump(item_config, f, indent=2)

        # Write model.tmdl
        model_tmdl = f'''model Model
  culture: en-US
  defaultPowerBIDataSourceVersion: powerBI_V3
  sourceQueryCulture: en-US
'''

        with open(def_dir / "model.tmdl", "w") as f:
            f.write(model_tmdl)

        # Write table TMDL files
        for table in self.tables:
            self._write_table_tmdl(tables_dir, table)

        # Write Measures table
        if self.measures:
            self._write_measures_tmdl(tables_dir)

        # Write relationships
        if self.relationships:
            self._write_relationships_tmdl(def_dir)

    def _write_table_tmdl(self, tables_dir: Path, table: Dict):
        """Write a table TMDL file"""
        name = table["name"]
        source = table.get("source_sheet", name)

        tmdl = f'''table '{name}'
  lineageTag: {str(uuid.uuid4())}

'''

        # Add columns if specified
        for col in table.get("columns", []):
            col_name = col.get("name", "Column")
            col_type = col.get("type", "string")
            tmdl += f'''  column '{col_name}'
    dataType: {col_type}
    lineageTag: {str(uuid.uuid4())}
    summarizeBy: none
    sourceColumn: {col_name}

'''

        # Add partition (data source)
        data_source_path = str(self.data_source).replace("\\", "\\\\")
        tmdl += f'''  partition '{name}' = m
    mode: import
    source =
      let
        Source = Excel.Workbook(File.Contents("{data_source_path}"), null, true),
        {source}_Sheet = Source{{[Item="{source}",Kind="Sheet"]}}[Data],
        #"Promoted Headers" = Table.PromoteHeaders({source}_Sheet, [PromoteAllScalars=true])
      in
        #"Promoted Headers"
'''

        with open(tables_dir / f"{name}.tmdl", "w") as f:
            f.write(tmdl)

    def _write_measures_tmdl(self, tables_dir: Path):
        """Write Measures table TMDL"""
        tmdl = f'''table Measures
  lineageTag: {str(uuid.uuid4())}

'''

        for measure in self.measures:
            name = measure["name"]
            expr = measure["expression"]
            folder = measure.get("display_folder", "")
            format_str = measure.get("format_string", "")

            tmdl += f'''  measure '{name}' = {expr}
    lineageTag: {str(uuid.uuid4())}
'''
            if folder:
                tmdl += f'''    displayFolder: {folder}
'''
            if format_str:
                tmdl += f'''    formatString: {format_str}
'''
            tmdl += "\n"

        # Add a dummy column for the measures table
        tmdl += f'''  column MeasuresColumn
    dataType: int64
    isHidden
    lineageTag: {str(uuid.uuid4())}
    summarizeBy: none
    sourceColumn: MeasuresColumn

  partition Measures = m
    mode: import
    source =
      let
        Source = #table({{"MeasuresColumn"}}, {{{{1}}}})
      in
        Source
'''

        with open(tables_dir / "Measures.tmdl", "w") as f:
            f.write(tmdl)

    def _write_relationships_tmdl(self, def_dir: Path):
        """Write relationships TMDL file"""
        tmdl = ""

        for rel in self.relationships:
            from_table = rel["from_table"]
            from_col = rel["from_column"]
            to_table = rel["to_table"]
            to_col = rel["to_column"]
            is_active = rel.get("is_active", True)

            tmdl += f'''relationship {str(uuid.uuid4())[:8]}
  fromColumn: '{from_table}'.'{from_col}'
  toColumn: '{to_table}'.'{to_col}'
'''
            if not is_active:
                tmdl += "  isActive: false\n"
            tmdl += "\n"

        with open(def_dir / "relationships.tmdl", "w") as f:
            f.write(tmdl)

    def _write_report(self, project_dir: Path):
        """Write report definition files"""
        report_dir = project_dir / f"{self.project_name}.Report"

        # Write .platform file
        platform = {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
            "metadata": {
                "type": "Report",
                "displayName": self.project_name
            },
            "config": {
                "version": "2.0",
                "logicalId": f"{self.project_name.lower()}-report"
            }
        }

        with open(report_dir / "definition" / ".platform" if (report_dir / "definition").exists() else report_dir / ".platform", "w") as f:
            json.dump(platform, f, indent=2)

        # Write item.config.json
        item_config = {
            "type": "report",
            "logicalId": f"{self.project_name.lower()}-report"
        }

        with open(report_dir / "item.config.json", "w") as f:
            json.dump(item_config, f, indent=2)

        # Write report.json
        report = {
            "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/1.0.0/schema.json",
            "themeCollection": {
                "baseTheme": {
                    "name": self.theme.name,
                    "reportVersionAtImport": "5.51",
                    "type": "SharedResources"
                }
            },
            "datasetBinding": {
                "byConnection": {
                    "connectionString": f"Data Source=\"{self.project_name}.SemanticModel\";",
                    "pbiModelDatabaseName": f"{self.project_name}"
                }
            },
            "pages": [p.to_dict() for p in self.pages]
        }

        with open(report_dir / "report.json", "w") as f:
            json.dump(report, f, indent=2)

    def _write_theme(self, project_dir: Path):
        """Write theme JSON file"""
        theme_dir = project_dir / f"{self.project_name}.Report" / "StaticResources" / "SharedResources" / "BaseThemes"

        theme = {
            "name": self.theme.name,
            "dataColors": self.theme.data_colors,
            "background": self.theme.surface,
            "foreground": self.theme.text_primary,
            "tableAccent": self.theme.primary,
            "good": self.theme.good,
            "neutral": self.theme.neutral,
            "bad": self.theme.bad,
            "textClasses": {
                "title": {
                    "fontFace": "Segoe UI Semibold",
                    "color": self.theme.primary
                },
                "header": {
                    "fontFace": "Segoe UI Semibold",
                    "color": self.theme.text_primary
                },
                "label": {
                    "fontFace": "Segoe UI",
                    "color": self.theme.text_secondary
                },
                "callout": {
                    "fontFace": "Segoe UI Light",
                    "color": self.theme.primary
                }
            },
            "visualStyles": {
                "*": {
                    "*": {
                        "background": [{"solid": {"color": self.theme.surface}}],
                        "border": [{"solid": {"color": "#E0E0E0"}}],
                        "visualHeader": [{"foreground": {"solid": {"color": self.theme.text_primary}}}]
                    }
                }
            }
        }

        with open(theme_dir / f"{self.theme.name.replace(' ', '')}.json", "w") as f:
            json.dump(theme, f, indent=2)


# Convenience functions for quick generation

def create_dashboard_from_excel(
    excel_path: str,
    project_name: str,
    output_dir: str,
    sheet_configs: List[Dict] = None,
    theme: ThemeConfig = None
) -> Path:
    """
    Quick function to create a dashboard from an Excel file.

    Args:
        excel_path: Path to Excel data file
        project_name: Name for the Power BI project
        output_dir: Output directory for the PBIP
        sheet_configs: List of sheet configurations
        theme: Optional theme configuration

    Returns:
        Path to the generated PBIP project
    """
    generator = PBIPGenerator(
        project_name=project_name,
        data_source=excel_path,
        output_dir=output_dir,
        theme=theme
    )

    # Add tables from sheets
    if sheet_configs:
        for config in sheet_configs:
            generator.add_table(
                name=config.get("name"),
                source_sheet=config.get("sheet"),
                columns=config.get("columns", [])
            )

    return generator.generate()


if __name__ == "__main__":
    # Example usage
    print("PBIP Generator - DataFlip Standard Template")
    print("=" * 50)
    print("\nUsage:")
    print("  from pbip_generator import PBIPGenerator, ThemeConfig")
    print("  ")
    print("  generator = PBIPGenerator(")
    print("      project_name='MyDashboard',")
    print("      data_source='data.xlsx',")
    print("      output_dir='./output'")
    print("  )")
    print("  ")
    print("  generator.add_table('Sales', source_sheet='Sales_Data')")
    print("  generator.add_measure('Total Sales', 'SUM(Sales[Amount])')")
    print("  generator.generate()")
