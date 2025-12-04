# Power BI Dashboard Template System

A Python-based system for generating complete Power BI PBIP projects from any dataset.
Reverse-engineered from professional DataFlip dashboard standards.

## Quick Start

### 1. Auto-Generate from Any Dataset

```bash
python auto_dashboard.py your_data.xlsx --name "MyDashboard" --theme dataflip
```

### 2. Generate DotDesignPop Dashboard

```bash
python generate_dotdesignpop.py
```

### 3. Custom Generation (Python API)

```python
from pbip_generator import PBIPGenerator, ThemeConfig

# Create generator
gen = PBIPGenerator(
    project_name="MyProject",
    data_source="data.xlsx",
    output_dir="./output"
)

# Add tables
gen.add_table("Sales", source_sheet="Sales_Data")
gen.add_table("Products", source_sheet="Products")

# Add measures
gen.add_measure("Total Sales", "SUM(Sales[Amount])")
gen.add_measure("Avg Price", "AVERAGE(Products[Price])")

# Add relationships
gen.add_relationship("Sales", "Product_ID", "Products", "Product_ID")

# Generate
gen.generate()
```

## Files

| File | Description |
|------|-------------|
| `pbip_generator.py` | Core PBIP generation engine |
| `auto_dashboard.py` | Auto-generates dashboards from any dataset |
| `generate_dotdesignpop.py` | Specific generator for DotDesignPop |
| `dashboard_config.json` | Template configuration (layout, colors, components) |

## Template Layout

```
┌─────────────────────────────────────────────────────────────────┐
│ HEADER: Title                          User Welcome + Reset     │
├────────┬────────────────────────────────────────────────────────┤
│        │  ┌─────┬─────┬─────┬─────┐  ┌──────────────────────┐  │
│  NAV   │  │ KPI │ KPI │ KPI │ KPI │  │    TREND CHART       │  │
│        │  └─────┴─────┴─────┴─────┘  └──────────────────────┘  │
│ [Page] │  ┌────────────────────────┐  ┌──────────┬───────────┐ │
│ [Page] │  │                        │  │  DONUT   │   DONUT   │ │
│ [Page] │  │     MATRIX/TABLE       │  └──────────┴───────────┘ │
│        │  │     (heatmap)          │  ┌──────────┬───────────┐ │
│ [Logo] │  │                        │  │   BAR    │    BAR    │ │
│        │  └────────────────────────┘  └──────────┴───────────┘ │
└────────┴────────────────────────────────────────────────────────┘
```

## Color Themes

### DataFlip Purple (Default)
```json
{
  "primary": "#5B4B8A",
  "primaryLight": "#7B68A6",
  "background": "#1E1E3F",
  "good": "#4CAF50",
  "neutral": "#FFC107",
  "bad": "#E57373"
}
```

### DotDesignPop Blue
```json
{
  "primary": "#00A1E4",
  "primaryLight": "#33B4EA",
  "background": "#131515",
  "good": "#A1EF8B",
  "neutral": "#FFD400",
  "bad": "#DB2B39"
}
```

## Visual Components

### KPI Cards
- Position: Top row
- Size: 140x90 px
- Shows: Single measure value with label
- Color: Primary theme color

### Trend Charts (Area/Line)
- Position: Top right
- Size: 480x200 px
- X-Axis: Date/Time dimension
- Y-Axis: Primary measure

### Matrix/Heatmap
- Position: Center left
- Size: 580x280 px
- Rows: Primary dimension
- Columns: Secondary dimension
- Values: Measures with conditional formatting

### Donut Charts
- Position: Center right (2 side-by-side)
- Size: 230x170 px each
- Shows: Category breakdown

### Bar Charts
- Position: Bottom right (2 side-by-side)
- Size: 230x180 px each
- Shows: Top N items

## Generated Output Structure

```
MyProject_PBIP/
├── MyProject.pbip
├── MyProject.SemanticModel/
│   ├── item.config.json
│   └── definition/
│       ├── .platform
│       ├── model.tmdl
│       ├── relationships.tmdl
│       └── tables/
│           ├── TableName.tmdl
│           └── Measures.tmdl
└── MyProject.Report/
    ├── item.config.json
    ├── .platform
    ├── report.json
    └── StaticResources/
        └── SharedResources/
            └── BaseThemes/
                └── Theme.json
```

## Requirements

- Python 3.11+
- pandas (for auto_dashboard.py)
- Power BI Desktop (to open generated projects)

## Opening in Power BI

1. Open Power BI Desktop
2. File → Open report
3. Navigate to generated `*.pbip` file
4. Click Open

The semantic model will load from the Excel data source and the report pages will render with all visuals.

## Customization

### Adding New Themes

```python
from pbip_generator import ThemeConfig

my_theme = ThemeConfig(
    name="My Custom Theme",
    primary="#1A73E8",
    primary_light="#4285F4",
    primary_lighter="#8AB4F8",
    background="#202124",
    surface="#FFFFFF",
    text_primary="#202124",
    good="#34A853",
    neutral="#FBBC04",
    bad="#EA4335"
)
```

### Adding Custom Pages

```python
from pbip_generator import ReportPage, Visual, VisualType

page = ReportPage(
    name="CustomPage",
    display_name="My Custom Page"
)

page.visuals.append(Visual(
    name="my_chart",
    visual_type=VisualType.CLUSTERED_BAR,
    x=150, y=100, width=400, height=300,
    title="Sales by Region",
    dimensions=["Geography.Region"],
    measures=["Measures.Total Sales"]
))

generator.add_page(page)
```

## License

MIT License - Use freely for any project.
