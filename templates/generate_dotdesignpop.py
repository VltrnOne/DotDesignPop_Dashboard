"""
DotDesignPop Dashboard Generator
================================
Generates the DotDesignPop Power BI dashboard using the PBIP Generator.

This script demonstrates how to use the template system to create
a complete dashboard with the DataFlip standard layout.

Run with:
    python generate_dotdesignpop.py
"""

import sys
from pathlib import Path

# Add templates directory to path
sys.path.insert(0, str(Path(__file__).parent))

from pbip_generator import (
    PBIPGenerator,
    ThemeConfig,
    ReportPage,
    Visual,
    VisualType
)


def create_dotdesignpop_theme() -> ThemeConfig:
    """Create DotDesignPop brand theme"""
    return ThemeConfig(
        name="DotDesignPop",
        primary="#00A1E4",        # DotDesignPop Blue
        primary_light="#33B4EA",
        primary_lighter="#66C7F0",
        background="#131515",     # DotDesignPop Black
        surface="#FFFFFF",
        text_primary="#131515",
        text_secondary="#666666",
        good="#A1EF8B",           # DotDesignPop Green
        neutral="#FFD400",        # DotDesignPop Yellow
        bad="#DB2B39"             # DotDesignPop Red
    )


def create_executive_dashboard(generator: PBIPGenerator) -> ReportPage:
    """Create Executive Dashboard page"""
    page = ReportPage(
        name="ExecutiveDashboard",
        display_name="Executive Dashboard"
    )

    # Row 1: KPI Cards
    kpi_measures = [
        ("Measures.Total Revenue", "Total Revenue"),
        ("Measures.Total Net Price", "Total Net Price"),
        ("Measures.Total Shipping Cost", "Shipping Cost"),
        ("Measures.Revenue Achievement %", "Revenue Achievement"),
        ("Measures.Total Clients", "Total Clients"),
        ("Measures.Avg Customer Satisfaction", "Avg Satisfaction")
    ]

    for i, (measure, title) in enumerate(kpi_measures):
        page.visuals.append(Visual(
            name=f"kpi_{i}",
            visual_type=VisualType.CARD,
            x=150 + (i * 170),
            y=90,
            width=150,
            height=90,
            title=title,
            measures=[measure]
        ))

    # Revenue Trend Chart (top right)
    page.visuals.append(Visual(
        name="revenue_trend",
        visual_type=VisualType.AREA,
        x=750,
        y=90,
        width=480,
        height=180,
        title="Revenue Trend",
        dimensions=["Date_Dimension.Month"],
        measures=["Measures.Total Revenue"]
    ))

    # Revenue by Geography (matrix)
    page.visuals.append(Visual(
        name="geo_matrix",
        visual_type=VisualType.MATRIX,
        x=150,
        y=200,
        width=580,
        height=260,
        title="Revenue by Region",
        dimensions=["Geography.Region", "Geography.Country"],
        measures=["Measures.Total Revenue", "Measures.Revenue Achievement %"]
    ))

    # Revenue by Category (donut)
    page.visuals.append(Visual(
        name="category_donut",
        visual_type=VisualType.DONUT,
        x=750,
        y=290,
        width=230,
        height=170,
        title="Revenue by Category",
        dimensions=["SKU_Master.Category"],
        measures=["Measures.Total Revenue"]
    ))

    # Revenue by Client Type (donut)
    page.visuals.append(Visual(
        name="client_donut",
        visual_type=VisualType.DONUT,
        x=1000,
        y=290,
        width=230,
        height=170,
        title="Revenue by Client Type",
        dimensions=["Clients.Client_Type"],
        measures=["Measures.Total Revenue"]
    ))

    # Top Clients Bar Chart
    page.visuals.append(Visual(
        name="top_clients",
        visual_type=VisualType.CLUSTERED_BAR,
        x=750,
        y=480,
        width=230,
        height=180,
        title="Top 5 Clients",
        dimensions=["Clients.Client_Name"],
        measures=["Measures.Total Revenue"]
    ))

    # Top Products Bar Chart
    page.visuals.append(Visual(
        name="top_products",
        visual_type=VisualType.CLUSTERED_BAR,
        x=1000,
        y=480,
        width=230,
        height=180,
        title="Top 5 Products",
        dimensions=["SKU_Master.Product_Name"],
        measures=["Measures.Total Net Price"]
    ))

    # Date Slicer
    page.visuals.append(Visual(
        name="date_slicer",
        visual_type=VisualType.SLICER,
        x=150,
        y=480,
        width=580,
        height=60,
        dimensions=["Date_Dimension.Date"]
    ))

    return page


def create_inventory_page(generator: PBIPGenerator) -> ReportPage:
    """Create Inventory Analytics page"""
    page = ReportPage(
        name="InventoryAnalytics",
        display_name="Inventory Analytics"
    )

    # KPI Cards
    kpis = [
        ("Measures.Total Inventory Value", "Inventory Value"),
        ("Measures.Total Inventory Records", "Total Records"),
        ("Measures.Avg Stock Level", "Avg Stock Level")
    ]

    for i, (measure, title) in enumerate(kpis):
        page.visuals.append(Visual(
            name=f"inv_kpi_{i}",
            visual_type=VisualType.CARD,
            x=150 + (i * 200),
            y=90,
            width=180,
            height=90,
            title=title,
            measures=[measure]
        ))

    # Inventory by Warehouse (bar chart)
    page.visuals.append(Visual(
        name="warehouse_chart",
        visual_type=VisualType.CLUSTERED_COLUMN,
        x=150,
        y=200,
        width=400,
        height=250,
        title="Inventory by Warehouse",
        dimensions=["Inventory.Warehouse_Location"],
        measures=["Measures.Total Inventory Value"]
    ))

    # Inventory Summary Table
    page.visuals.append(Visual(
        name="inventory_table",
        visual_type=VisualType.TABLE,
        x=580,
        y=90,
        width=650,
        height=360,
        title="Inventory Details",
        dimensions=["SKU_Master.Product_Name", "Inventory.Warehouse_Location"],
        measures=["Measures.Total Inventory Value", "Measures.Avg Stock Level"]
    ))

    # Inventory by Category (donut)
    page.visuals.append(Visual(
        name="category_inv",
        visual_type=VisualType.DONUT,
        x=150,
        y=470,
        width=250,
        height=200,
        title="By Category",
        dimensions=["SKU_Master.Category"],
        measures=["Measures.Total Inventory Value"]
    ))

    # Trend Chart
    page.visuals.append(Visual(
        name="inv_trend",
        visual_type=VisualType.LINE,
        x=420,
        y=470,
        width=400,
        height=200,
        title="Inventory Trend",
        dimensions=["Date_Dimension.Month"],
        measures=["Measures.Total Inventory Value"]
    ))

    return page


def create_shipment_page(generator: PBIPGenerator) -> ReportPage:
    """Create Shipment Performance page"""
    page = ReportPage(
        name="ShipmentPerformance",
        display_name="Shipment Performance"
    )

    # KPI Cards
    kpis = [
        ("Measures.Total Shipments", "Total Shipments"),
        ("Measures.Total Shipping Cost", "Shipping Cost"),
        ("Measures.Avg Delivery Rating", "Avg Rating"),
        ("Measures.On-Time Delivery %", "On-Time %")
    ]

    for i, (measure, title) in enumerate(kpis):
        page.visuals.append(Visual(
            name=f"ship_kpi_{i}",
            visual_type=VisualType.CARD,
            x=150 + (i * 180),
            y=90,
            width=160,
            height=90,
            title=title,
            measures=[measure]
        ))

    # Shipments by Carrier (bar)
    page.visuals.append(Visual(
        name="carrier_chart",
        visual_type=VisualType.CLUSTERED_BAR,
        x=150,
        y=200,
        width=350,
        height=250,
        title="Shipments by Carrier",
        dimensions=["Shipments.Carrier"],
        measures=["Measures.Total Shipments"]
    ))

    # Shipping Cost Trend
    page.visuals.append(Visual(
        name="ship_trend",
        visual_type=VisualType.AREA,
        x=520,
        y=200,
        width=450,
        height=250,
        title="Shipping Cost Trend",
        dimensions=["Date_Dimension.Month"],
        measures=["Measures.Total Shipping Cost"]
    ))

    # Delivery Status (donut)
    page.visuals.append(Visual(
        name="status_donut",
        visual_type=VisualType.DONUT,
        x=990,
        y=200,
        width=240,
        height=200,
        title="Delivery Status",
        dimensions=["Shipments.Delivery_Status"],
        measures=["Measures.Total Shipments"]
    ))

    # Shipment Detail Table
    page.visuals.append(Visual(
        name="shipment_table",
        visual_type=VisualType.TABLE,
        x=150,
        y=470,
        width=1080,
        height=200,
        title="Shipment Details",
        dimensions=["Shipments.Shipment_ID", "Shipments.Carrier", "Shipments.Delivery_Status"],
        measures=["Measures.Total Shipping Cost", "Measures.Avg Delivery Rating"]
    ))

    return page


def create_service_page(generator: PBIPGenerator) -> ReportPage:
    """Create Service Analytics page"""
    page = ReportPage(
        name="ServiceAnalytics",
        display_name="Service Analytics"
    )

    # KPI Cards
    kpis = [
        ("Measures.Total Service Records", "Service Records"),
        ("Measures.Service Completion Rate", "Completion Rate"),
        ("Measures.Avg Service Cost", "Avg Service Cost")
    ]

    for i, (measure, title) in enumerate(kpis):
        page.visuals.append(Visual(
            name=f"svc_kpi_{i}",
            visual_type=VisualType.CARD,
            x=150 + (i * 200),
            y=90,
            width=180,
            height=90,
            title=title,
            measures=[measure]
        ))

    # Service by Type (bar)
    page.visuals.append(Visual(
        name="service_type_chart",
        visual_type=VisualType.CLUSTERED_COLUMN,
        x=150,
        y=200,
        width=400,
        height=250,
        title="Services by Type",
        dimensions=["Service_Records.Service_Type"],
        measures=["Measures.Total Service Records"]
    ))

    # Service Status (donut)
    page.visuals.append(Visual(
        name="service_status",
        visual_type=VisualType.DONUT,
        x=580,
        y=200,
        width=250,
        height=200,
        title="Service Status",
        dimensions=["Service_Records.Service_Status"],
        measures=["Measures.Total Service Records"]
    ))

    # Service Trend
    page.visuals.append(Visual(
        name="service_trend",
        visual_type=VisualType.LINE,
        x=850,
        y=200,
        width=380,
        height=200,
        title="Service Trend",
        dimensions=["Date_Dimension.Month"],
        measures=["Measures.Total Service Records"]
    ))

    # Service Detail Table
    page.visuals.append(Visual(
        name="service_table",
        visual_type=VisualType.TABLE,
        x=150,
        y=470,
        width=1080,
        height=200,
        title="Service Details",
        dimensions=["Service_Records.Service_ID", "Service_Records.Service_Type", "Service_Records.Service_Status"],
        measures=["Measures.Avg Service Cost"]
    ))

    return page


def create_customer_page(generator: PBIPGenerator) -> ReportPage:
    """Create Customer Insights page"""
    page = ReportPage(
        name="CustomerInsights",
        display_name="Customer Insights"
    )

    # KPI Cards
    kpis = [
        ("Measures.Total Clients", "Total Clients"),
        ("Measures.Avg Customer Satisfaction", "Avg Satisfaction"),
        ("Measures.Total Revenue", "Customer Revenue")
    ]

    for i, (measure, title) in enumerate(kpis):
        page.visuals.append(Visual(
            name=f"cust_kpi_{i}",
            visual_type=VisualType.CARD,
            x=150 + (i * 200),
            y=90,
            width=180,
            height=90,
            title=title,
            measures=[measure]
        ))

    # Clients by Type (bar)
    page.visuals.append(Visual(
        name="client_type_chart",
        visual_type=VisualType.CLUSTERED_COLUMN,
        x=150,
        y=200,
        width=350,
        height=250,
        title="Clients by Type",
        dimensions=["Clients.Client_Type"],
        measures=["Measures.Total Clients"]
    ))

    # Clients by Region (bar)
    page.visuals.append(Visual(
        name="client_region",
        visual_type=VisualType.CLUSTERED_BAR,
        x=520,
        y=200,
        width=350,
        height=250,
        title="Clients by Region",
        dimensions=["Geography.Region"],
        measures=["Measures.Total Clients"]
    ))

    # Revenue by Client (table)
    page.visuals.append(Visual(
        name="client_revenue_table",
        visual_type=VisualType.TABLE,
        x=890,
        y=90,
        width=340,
        height=360,
        title="Top Clients by Revenue",
        dimensions=["Clients.Client_Name"],
        measures=["Measures.Total Revenue", "Measures.Avg Customer Satisfaction"]
    ))

    # Customer Satisfaction Trend
    page.visuals.append(Visual(
        name="satisfaction_trend",
        visual_type=VisualType.LINE,
        x=150,
        y=470,
        width=500,
        height=200,
        title="Satisfaction Trend",
        dimensions=["Date_Dimension.Month"],
        measures=["Measures.Avg Customer Satisfaction"]
    ))

    return page


def create_jobs_page(generator: PBIPGenerator) -> ReportPage:
    """Create Jobs & Revenue page"""
    page = ReportPage(
        name="JobsRevenue",
        display_name="Jobs & Revenue"
    )

    # KPI Cards
    kpis = [
        ("Measures.Total Jobs", "Total Jobs"),
        ("Measures.Total Revenue", "Total Revenue"),
        ("Measures.Revenue vs Target", "vs Target")
    ]

    for i, (measure, title) in enumerate(kpis):
        page.visuals.append(Visual(
            name=f"job_kpi_{i}",
            visual_type=VisualType.CARD,
            x=150 + (i * 200),
            y=90,
            width=180,
            height=90,
            title=title,
            measures=[measure]
        ))

    # Jobs by Status (bar)
    page.visuals.append(Visual(
        name="job_status_chart",
        visual_type=VisualType.CLUSTERED_COLUMN,
        x=150,
        y=200,
        width=400,
        height=250,
        title="Jobs by Status",
        dimensions=["Jobs.Job_Status"],
        measures=["Measures.Total Jobs"]
    ))

    # Revenue vs Target (clustered)
    page.visuals.append(Visual(
        name="rev_vs_target",
        visual_type=VisualType.CLUSTERED_COLUMN,
        x=580,
        y=200,
        width=450,
        height=250,
        title="Revenue vs Target by Month",
        dimensions=["Date_Dimension.Month"],
        measures=["Measures.Total Revenue", "Measures.Total Target Revenue"]
    ))

    # Job Details Table
    page.visuals.append(Visual(
        name="job_table",
        visual_type=VisualType.TABLE,
        x=150,
        y=470,
        width=1080,
        height=200,
        title="Job Details",
        dimensions=["Jobs.Job_ID", "Jobs.Job_Type", "Jobs.Job_Status"],
        measures=["Measures.Total Revenue"]
    ))

    return page


def create_performance_page(generator: PBIPGenerator) -> ReportPage:
    """Create Performance Overview page"""
    page = ReportPage(
        name="PerformanceOverview",
        display_name="Performance Overview"
    )

    # KPI Cards Row 1
    kpis_row1 = [
        ("Measures.Total Revenue", "Revenue"),
        ("Measures.Revenue Achievement %", "Achievement"),
        ("Measures.YoY Growth", "YoY Growth")
    ]

    for i, (measure, title) in enumerate(kpis_row1):
        page.visuals.append(Visual(
            name=f"perf_kpi_{i}",
            visual_type=VisualType.CARD,
            x=150 + (i * 200),
            y=90,
            width=180,
            height=90,
            title=title,
            measures=[measure]
        ))

    # Performance Matrix
    page.visuals.append(Visual(
        name="perf_matrix",
        visual_type=VisualType.MATRIX,
        x=150,
        y=200,
        width=580,
        height=280,
        title="Performance by Period",
        dimensions=["Date_Dimension.Year", "Date_Dimension.Quarter", "Date_Dimension.Month"],
        measures=["Measures.Total Revenue", "Measures.Revenue Achievement %"]
    ))

    # Revenue Trend
    page.visuals.append(Visual(
        name="perf_trend",
        visual_type=VisualType.AREA,
        x=750,
        y=90,
        width=480,
        height=200,
        title="Revenue Over Time",
        dimensions=["Date_Dimension.Date"],
        measures=["Measures.Total Revenue"]
    ))

    # Performance by Region
    page.visuals.append(Visual(
        name="region_perf",
        visual_type=VisualType.CLUSTERED_BAR,
        x=750,
        y=310,
        width=230,
        height=170,
        title="By Region",
        dimensions=["Geography.Region"],
        measures=["Measures.Total Revenue"]
    ))

    # Performance by Category
    page.visuals.append(Visual(
        name="category_perf",
        visual_type=VisualType.CLUSTERED_BAR,
        x=1000,
        y=310,
        width=230,
        height=170,
        title="By Category",
        dimensions=["SKU_Master.Category"],
        measures=["Measures.Total Revenue"]
    ))

    # Detail Table
    page.visuals.append(Visual(
        name="perf_detail",
        visual_type=VisualType.TABLE,
        x=150,
        y=500,
        width=1080,
        height=170,
        title="Performance Details",
        dimensions=["Date_Dimension.Month", "Geography.Region"],
        measures=["Measures.Total Revenue", "Measures.Total Target Revenue", "Measures.Revenue Achievement %"]
    ))

    return page


def main():
    """Generate the DotDesignPop dashboard"""
    print("=" * 60)
    print("DotDesignPop Dashboard Generator")
    print("=" * 60)

    # Paths
    project_dir = Path(__file__).parent.parent
    data_source = project_dir / "DotDesignPop_Ultimate_PowerBI_Dataset.xlsx"
    output_dir = project_dir

    print(f"\nData source: {data_source}")
    print(f"Output dir: {output_dir}")

    # Create generator with DotDesignPop theme
    generator = PBIPGenerator(
        project_name="DotDesignPop_Generated",
        data_source=str(data_source),
        output_dir=str(output_dir),
        theme=create_dotdesignpop_theme()
    )

    # Add tables
    print("\nAdding tables...")
    tables = [
        {"name": "Date_Dimension", "source_sheet": "Date_Dimension", "is_date_table": True},
        {"name": "Geography", "source_sheet": "Geography"},
        {"name": "SKU_Master", "source_sheet": "SKU_Master"},
        {"name": "Clients", "source_sheet": "Clients"},
        {"name": "Inventory", "source_sheet": "Inventory"},
        {"name": "Shipments", "source_sheet": "Shipments"},
        {"name": "Service_Records", "source_sheet": "Service_Records"},
        {"name": "Jobs", "source_sheet": "Jobs"},
        {"name": "Budget_Targets", "source_sheet": "Budget_Targets"},
        {"name": "Sales_Transactions", "source_sheet": "Sales_Transactions"},
        {"name": "Performance_Over_Time", "source_sheet": "Performance_Over_Time"}
    ]

    for table in tables:
        generator.add_table(**table)
        print(f"  + {table['name']}")

    # Add measures
    print("\nAdding measures...")
    measures = [
        # Revenue & Financial
        {"name": "Total Revenue", "expression": "SUM('Performance_Over_Time'[Revenue])", "display_folder": "Financial"},
        {"name": "Total Net Price", "expression": "SUM('Sales_Transactions'[Net_Price])", "display_folder": "Financial"},
        {"name": "Total Shipping Cost", "expression": "SUM('Shipments'[Shipping_Cost])", "display_folder": "Financial"},
        {"name": "Total Target Revenue", "expression": "SUM('Budget_Targets'[Target_Revenue])", "display_folder": "Financial"},
        {"name": "Revenue vs Target", "expression": "[Total Revenue] - [Total Target Revenue]", "display_folder": "Financial"},
        {"name": "Revenue Achievement %", "expression": "DIVIDE([Total Revenue], [Total Target Revenue], 0)", "format_string": "0.0%", "display_folder": "Financial"},

        # Inventory
        {"name": "Total Inventory Value", "expression": "SUM('Inventory'[Inventory_Value])", "display_folder": "Inventory"},
        {"name": "Total Inventory Records", "expression": "COUNTROWS('Inventory')", "display_folder": "Inventory"},
        {"name": "Avg Stock Level", "expression": "AVERAGE('Inventory'[Stock_Level])", "display_folder": "Inventory"},

        # Shipments
        {"name": "Total Shipments", "expression": "COUNTROWS('Shipments')", "display_folder": "Shipments"},
        {"name": "Avg Delivery Rating", "expression": "AVERAGE('Shipments'[Delivery_Rating])", "display_folder": "Shipments"},
        {"name": "On-Time Delivery %", "expression": "DIVIDE(COUNTROWS(FILTER('Shipments', 'Shipments'[Delivery_Status] = \"On-Time\")), COUNTROWS('Shipments'), 0)", "format_string": "0.0%", "display_folder": "Shipments"},

        # Service
        {"name": "Total Service Records", "expression": "COUNTROWS('Service_Records')", "display_folder": "Service"},
        {"name": "Service Completion Rate", "expression": "DIVIDE(COUNTROWS(FILTER('Service_Records', 'Service_Records'[Service_Status] = \"Completed\")), COUNTROWS('Service_Records'), 0)", "format_string": "0.0%", "display_folder": "Service"},
        {"name": "Avg Service Cost", "expression": "AVERAGE('Service_Records'[Service_Cost])", "display_folder": "Service"},

        # Customers
        {"name": "Total Clients", "expression": "COUNTROWS('Clients')", "display_folder": "Customers"},
        {"name": "Avg Customer Satisfaction", "expression": "AVERAGE('Clients'[Customer_Satisfaction])", "display_folder": "Customers"},

        # Jobs
        {"name": "Total Jobs", "expression": "COUNTROWS('Jobs')", "display_folder": "Jobs"},

        # Growth
        {"name": "YoY Growth", "expression": "VAR CurrentYear = [Total Revenue] VAR PreviousYear = CALCULATE([Total Revenue], SAMEPERIODLASTYEAR('Date_Dimension'[Date])) RETURN DIVIDE(CurrentYear - PreviousYear, PreviousYear, 0)", "format_string": "0.0%", "display_folder": "Growth"}
    ]

    for measure in measures:
        generator.add_measure(**measure)
        print(f"  + {measure['name']}")

    # Add relationships
    print("\nAdding relationships...")
    relationships = [
        ("Sales_Transactions", "Date_ID", "Date_Dimension", "Date_ID"),
        ("Sales_Transactions", "Geography_ID", "Geography", "Geography_ID"),
        ("Sales_Transactions", "SKU_ID", "SKU_Master", "SKU_ID"),
        ("Sales_Transactions", "Client_ID", "Clients", "Client_ID"),
        ("Inventory", "SKU_ID", "SKU_Master", "SKU_ID"),
        ("Inventory", "Date_ID", "Date_Dimension", "Date_ID"),
        ("Shipments", "Date_ID", "Date_Dimension", "Date_ID"),
        ("Shipments", "Client_ID", "Clients", "Client_ID"),
        ("Service_Records", "Date_ID", "Date_Dimension", "Date_ID"),
        ("Service_Records", "Client_ID", "Clients", "Client_ID"),
        ("Jobs", "Date_ID", "Date_Dimension", "Date_ID"),
        ("Jobs", "Client_ID", "Clients", "Client_ID"),
        ("Budget_Targets", "Date_ID", "Date_Dimension", "Date_ID"),
        ("Performance_Over_Time", "Date_ID", "Date_Dimension", "Date_ID"),
        ("Clients", "Geography_ID", "Geography", "Geography_ID")
    ]

    for from_table, from_col, to_table, to_col in relationships:
        generator.add_relationship(from_table, from_col, to_table, to_col)
        print(f"  + {from_table}.{from_col} -> {to_table}.{to_col}")

    # Create pages
    print("\nCreating report pages...")

    pages = [
        ("Executive Dashboard", create_executive_dashboard),
        ("Inventory Analytics", create_inventory_page),
        ("Shipment Performance", create_shipment_page),
        ("Service Analytics", create_service_page),
        ("Customer Insights", create_customer_page),
        ("Jobs & Revenue", create_jobs_page),
        ("Performance Overview", create_performance_page)
    ]

    for name, creator in pages:
        page = creator(generator)
        generator.add_page(page)
        print(f"  + {name} ({len(page.visuals)} visuals)")

    # Generate the project
    print("\nGenerating PBIP project...")
    output_path = generator.generate()

    print("\n" + "=" * 60)
    print("GENERATION COMPLETE!")
    print("=" * 60)
    print(f"\nProject created at: {output_path}")
    print("\nTo use this dashboard:")
    print("1. Open Power BI Desktop")
    print("2. File > Open report")
    print(f"3. Navigate to: {output_path}")
    print("4. Open: DotDesignPop_Generated.pbip")
    print("\nThe dashboard includes:")
    print(f"  - {len(tables)} data tables")
    print(f"  - {len(measures)} DAX measures")
    print(f"  - {len(relationships)} relationships")
    print(f"  - {len(pages)} report pages")
    print("  - DotDesignPop brand theme")


if __name__ == "__main__":
    main()
