"""
Auto Dashboard Generator
========================
Automatically generates Power BI dashboards from any dataset.

This script analyzes your data and creates an appropriate dashboard
using the DataFlip standard template.

Usage:
    python auto_dashboard.py path/to/data.xlsx --name "MyDashboard"
"""

import argparse
import json
import sys
from pathlib import Path
from typing import Dict, List, Tuple, Optional
from dataclasses import dataclass
from enum import Enum

# Try to import pandas
try:
    import pandas as pd
    HAS_PANDAS = True
except ImportError:
    HAS_PANDAS = False
    print("Warning: pandas not installed. Install with: pip install pandas")

sys.path.insert(0, str(Path(__file__).parent))
from pbip_generator import PBIPGenerator, ThemeConfig, ReportPage, Visual, VisualType


class ColumnType(Enum):
    """Detected column types for auto-classification"""
    NUMERIC = "numeric"
    DATE = "date"
    TEXT = "text"
    ID = "id"
    CATEGORY = "category"
    BOOLEAN = "boolean"


@dataclass
class ColumnInfo:
    """Information about a detected column"""
    name: str
    dtype: str
    column_type: ColumnType
    unique_count: int
    null_count: int
    sample_values: List
    is_key: bool = False
    is_foreign_key: bool = False


@dataclass
class TableInfo:
    """Information about a detected table"""
    name: str
    row_count: int
    columns: List[ColumnInfo]
    primary_key: Optional[str] = None
    date_column: Optional[str] = None
    numeric_columns: List[str] = None
    category_columns: List[str] = None


class DataAnalyzer:
    """Analyzes data to understand structure and suggest visualizations"""

    def __init__(self, file_path: str):
        self.file_path = Path(file_path)
        self.tables: Dict[str, TableInfo] = {}
        self.relationships: List[Tuple[str, str, str, str]] = []

    def analyze(self) -> Dict[str, TableInfo]:
        """Analyze the data file and return table information"""
        if not HAS_PANDAS:
            raise ImportError("pandas is required for data analysis")

        ext = self.file_path.suffix.lower()

        if ext in ['.xlsx', '.xls']:
            self._analyze_excel()
        elif ext == '.csv':
            self._analyze_csv()
        else:
            raise ValueError(f"Unsupported file format: {ext}")

        self._detect_relationships()
        return self.tables

    def _analyze_excel(self):
        """Analyze Excel file with multiple sheets"""
        xl = pd.ExcelFile(self.file_path)

        for sheet_name in xl.sheet_names:
            df = pd.read_excel(xl, sheet_name=sheet_name)
            self.tables[sheet_name] = self._analyze_dataframe(sheet_name, df)

    def _analyze_csv(self):
        """Analyze single CSV file"""
        df = pd.read_csv(self.file_path)
        name = self.file_path.stem
        self.tables[name] = self._analyze_dataframe(name, df)

    def _analyze_dataframe(self, name: str, df: pd.DataFrame) -> TableInfo:
        """Analyze a single DataFrame"""
        columns = []
        numeric_cols = []
        category_cols = []
        date_col = None
        primary_key = None

        for col in df.columns:
            col_info = self._analyze_column(col, df[col])
            columns.append(col_info)

            # Track column types
            if col_info.column_type == ColumnType.NUMERIC:
                numeric_cols.append(col)
            elif col_info.column_type == ColumnType.CATEGORY:
                category_cols.append(col)
            elif col_info.column_type == ColumnType.DATE and not date_col:
                date_col = col
            elif col_info.column_type == ColumnType.ID and not primary_key:
                if col_info.unique_count == len(df):
                    primary_key = col
                    col_info.is_key = True

        return TableInfo(
            name=name,
            row_count=len(df),
            columns=columns,
            primary_key=primary_key,
            date_column=date_col,
            numeric_columns=numeric_cols,
            category_columns=category_cols
        )

    def _analyze_column(self, name: str, series: pd.Series) -> ColumnInfo:
        """Analyze a single column"""
        dtype = str(series.dtype)
        unique_count = series.nunique()
        null_count = series.isna().sum()
        sample_values = series.dropna().head(5).tolist()

        # Detect column type
        col_type = self._detect_column_type(name, series, dtype, unique_count)

        return ColumnInfo(
            name=name,
            dtype=dtype,
            column_type=col_type,
            unique_count=unique_count,
            null_count=null_count,
            sample_values=sample_values
        )

    def _detect_column_type(
        self,
        name: str,
        series: pd.Series,
        dtype: str,
        unique_count: int
    ) -> ColumnType:
        """Detect the semantic type of a column"""
        name_lower = name.lower()

        # Check for ID columns
        if name_lower.endswith('_id') or name_lower.endswith('id') or name_lower == 'id':
            return ColumnType.ID

        # Check for date columns
        if 'date' in dtype or 'datetime' in dtype:
            return ColumnType.DATE
        if any(kw in name_lower for kw in ['date', 'time', 'day', 'month', 'year', 'created', 'updated']):
            return ColumnType.DATE

        # Check for boolean
        if dtype == 'bool' or unique_count == 2:
            return ColumnType.BOOLEAN

        # Check for numeric
        if 'int' in dtype or 'float' in dtype:
            # High cardinality numeric = measure
            if unique_count > 20:
                return ColumnType.NUMERIC
            else:
                return ColumnType.CATEGORY

        # Check for category (low cardinality text)
        if unique_count < 50 and unique_count < len(series) * 0.5:
            return ColumnType.CATEGORY

        return ColumnType.TEXT

    def _detect_relationships(self):
        """Detect potential relationships between tables"""
        table_keys = {}

        # Collect all ID columns
        for table_name, table_info in self.tables.items():
            for col in table_info.columns:
                if col.column_type == ColumnType.ID:
                    key = col.name.lower().replace('_id', '').replace('id', '')
                    if key:
                        if key not in table_keys:
                            table_keys[key] = []
                        table_keys[key].append((table_name, col.name))

        # Find matching keys across tables
        for key, locations in table_keys.items():
            if len(locations) >= 2:
                # Find the primary table (where it's likely the PK)
                primary = None
                for table_name, col_name in locations:
                    table_info = self.tables[table_name]
                    if table_info.primary_key == col_name:
                        primary = (table_name, col_name)
                        break

                if not primary:
                    primary = locations[0]

                # Create relationships from other tables to primary
                for table_name, col_name in locations:
                    if (table_name, col_name) != primary:
                        self.relationships.append((
                            table_name, col_name,
                            primary[0], primary[1]
                        ))


class AutoDashboardGenerator:
    """Generates a complete dashboard from analyzed data"""

    def __init__(
        self,
        data_path: str,
        project_name: str,
        output_dir: str,
        theme: Optional[ThemeConfig] = None
    ):
        self.data_path = Path(data_path)
        self.project_name = project_name
        self.output_dir = Path(output_dir)
        self.theme = theme or ThemeConfig()
        self.analyzer = DataAnalyzer(data_path)
        self.tables: Dict[str, TableInfo] = {}

    def generate(self) -> Path:
        """Generate the complete dashboard"""
        print(f"\nAnalyzing data: {self.data_path}")
        self.tables = self.analyzer.analyze()

        print(f"\nDetected {len(self.tables)} tables:")
        for name, info in self.tables.items():
            print(f"  - {name}: {info.row_count} rows, {len(info.columns)} columns")

        # Create generator
        generator = PBIPGenerator(
            project_name=self.project_name,
            data_source=str(self.data_path),
            output_dir=str(self.output_dir),
            theme=self.theme
        )

        # Add tables
        self._add_tables(generator)

        # Add measures
        self._add_measures(generator)

        # Add relationships
        self._add_relationships(generator)

        # Create pages
        self._create_pages(generator)

        # Generate
        return generator.generate()

    def _add_tables(self, generator: PBIPGenerator):
        """Add all detected tables"""
        print("\nAdding tables...")
        for name, info in self.tables.items():
            columns = [
                {"name": col.name, "type": self._map_dtype(col.dtype)}
                for col in info.columns
            ]
            generator.add_table(
                name=name,
                source_sheet=name,
                columns=columns,
                is_date_table=(info.date_column is not None and 'date' in name.lower())
            )
            print(f"  + {name}")

    def _add_measures(self, generator: PBIPGenerator):
        """Auto-generate measures based on numeric columns"""
        print("\nGenerating measures...")

        for table_name, table_info in self.tables.items():
            for col in table_info.columns:
                if col.column_type == ColumnType.NUMERIC and not col.is_key:
                    # Create SUM measure
                    measure_name = f"Total {col.name.replace('_', ' ').title()}"
                    generator.add_measure(
                        name=measure_name,
                        expression=f"SUM('{table_name}'[{col.name}])",
                        display_folder=table_name
                    )
                    print(f"  + {measure_name}")

                    # Create AVERAGE measure
                    avg_name = f"Avg {col.name.replace('_', ' ').title()}"
                    generator.add_measure(
                        name=avg_name,
                        expression=f"AVERAGE('{table_name}'[{col.name}])",
                        display_folder=table_name
                    )
                    print(f"  + {avg_name}")

        # Add count measures for each table
        for table_name in self.tables.keys():
            count_name = f"Total {table_name.replace('_', ' ')} Records"
            generator.add_measure(
                name=count_name,
                expression=f"COUNTROWS('{table_name}')",
                display_folder="Counts"
            )
            print(f"  + {count_name}")

    def _add_relationships(self, generator: PBIPGenerator):
        """Add detected relationships"""
        print("\nAdding relationships...")
        for from_table, from_col, to_table, to_col in self.analyzer.relationships:
            generator.add_relationship(from_table, from_col, to_table, to_col)
            print(f"  + {from_table}.{from_col} -> {to_table}.{to_col}")

    def _create_pages(self, generator: PBIPGenerator):
        """Create report pages based on data structure"""
        print("\nCreating pages...")

        # Overview page
        overview = self._create_overview_page()
        generator.add_page(overview)
        print(f"  + Overview ({len(overview.visuals)} visuals)")

        # Create a page for each major table
        for table_name, table_info in self.tables.items():
            if table_info.numeric_columns and len(table_info.numeric_columns) >= 2:
                page = self._create_detail_page(table_name, table_info)
                generator.add_page(page)
                print(f"  + {table_name} ({len(page.visuals)} visuals)")

    def _create_overview_page(self) -> ReportPage:
        """Create the overview/executive page"""
        page = ReportPage(
            name="Overview",
            display_name="Overview"
        )

        # Collect all numeric measures for KPIs
        all_numeric = []
        for table_name, table_info in self.tables.items():
            for col in table_info.columns:
                if col.column_type == ColumnType.NUMERIC and not col.is_key:
                    all_numeric.append((table_name, col.name))

        # Add KPI cards (max 6)
        for i, (table, col) in enumerate(all_numeric[:6]):
            page.visuals.append(Visual(
                name=f"kpi_{i}",
                visual_type=VisualType.CARD,
                x=150 + (i * 170),
                y=90,
                width=150,
                height=90,
                title=col.replace('_', ' ').title(),
                measures=[f"Measures.Total {col.replace('_', ' ').title()}"]
            ))

        # Find a date dimension for trend
        date_table = None
        date_col = None
        for table_name, table_info in self.tables.items():
            if table_info.date_column:
                date_table = table_name
                date_col = table_info.date_column
                break

        # Trend chart
        if date_table and all_numeric:
            first_measure = all_numeric[0]
            page.visuals.append(Visual(
                name="trend_chart",
                visual_type=VisualType.AREA,
                x=750,
                y=90,
                width=480,
                height=200,
                title="Trend Over Time",
                dimensions=[f"{date_table}.{date_col}"],
                measures=[f"Measures.Total {first_measure[1].replace('_', ' ').title()}"]
            ))

        # Find category columns for charts
        all_categories = []
        for table_name, table_info in self.tables.items():
            for col in table_info.columns:
                if col.column_type == ColumnType.CATEGORY:
                    all_categories.append((table_name, col.name))

        # Donut charts
        for i, (table, col) in enumerate(all_categories[:2]):
            page.visuals.append(Visual(
                name=f"donut_{i}",
                visual_type=VisualType.DONUT,
                x=750 + (i * 250),
                y=310,
                width=230,
                height=170,
                title=f"By {col.replace('_', ' ').title()}",
                dimensions=[f"{table}.{col}"],
                measures=[f"Measures.Total {all_numeric[0][1].replace('_', ' ').title()}"] if all_numeric else []
            ))

        # Bar charts
        for i, (table, col) in enumerate(all_categories[2:4]):
            page.visuals.append(Visual(
                name=f"bar_{i}",
                visual_type=VisualType.CLUSTERED_BAR,
                x=750 + (i * 250),
                y=500,
                width=230,
                height=170,
                title=f"Top {col.replace('_', ' ').title()}",
                dimensions=[f"{table}.{col}"],
                measures=[f"Measures.Total {all_numeric[0][1].replace('_', ' ').title()}"] if all_numeric else []
            ))

        return page

    def _create_detail_page(self, table_name: str, table_info: TableInfo) -> ReportPage:
        """Create a detail page for a specific table"""
        page = ReportPage(
            name=table_name.replace(' ', '').replace('_', ''),
            display_name=table_name.replace('_', ' ')
        )

        # KPI cards for numeric columns
        for i, col_name in enumerate(table_info.numeric_columns[:3]):
            page.visuals.append(Visual(
                name=f"kpi_{i}",
                visual_type=VisualType.CARD,
                x=150 + (i * 200),
                y=90,
                width=180,
                height=90,
                title=col_name.replace('_', ' ').title(),
                measures=[f"Measures.Total {col_name.replace('_', ' ').title()}"]
            ))

        # Main chart using first category and first numeric
        if table_info.category_columns and table_info.numeric_columns:
            page.visuals.append(Visual(
                name="main_chart",
                visual_type=VisualType.CLUSTERED_COLUMN,
                x=150,
                y=200,
                width=400,
                height=250,
                title=f"By {table_info.category_columns[0].replace('_', ' ').title()}",
                dimensions=[f"{table_name}.{table_info.category_columns[0]}"],
                measures=[f"Measures.Total {table_info.numeric_columns[0].replace('_', ' ').title()}"]
            ))

        # Detail table
        dim_cols = [f"{table_name}.{col.name}" for col in table_info.columns
                    if col.column_type in [ColumnType.TEXT, ColumnType.CATEGORY, ColumnType.ID]][:5]
        measure_cols = [f"Measures.Total {col.replace('_', ' ').title()}"
                        for col in table_info.numeric_columns[:3]]

        page.visuals.append(Visual(
            name="detail_table",
            visual_type=VisualType.TABLE,
            x=580,
            y=90,
            width=650,
            height=360,
            title=f"{table_name.replace('_', ' ')} Details",
            dimensions=dim_cols,
            measures=measure_cols
        ))

        return page

    def _map_dtype(self, dtype: str) -> str:
        """Map pandas dtype to Power BI type"""
        if 'int' in dtype:
            return 'int64'
        elif 'float' in dtype:
            return 'double'
        elif 'datetime' in dtype or 'date' in dtype:
            return 'dateTime'
        elif 'bool' in dtype:
            return 'boolean'
        else:
            return 'string'


def main():
    parser = argparse.ArgumentParser(
        description='Auto-generate Power BI dashboard from any dataset'
    )
    parser.add_argument('data_path', help='Path to data file (Excel or CSV)')
    parser.add_argument('--name', '-n', default='AutoDashboard',
                        help='Project name (default: AutoDashboard)')
    parser.add_argument('--output', '-o', default='.',
                        help='Output directory (default: current directory)')
    parser.add_argument('--theme', '-t', choices=['dataflip', 'dotdesignpop', 'default'],
                        default='dataflip', help='Theme to use')

    args = parser.parse_args()

    # Select theme
    if args.theme == 'dotdesignpop':
        theme = ThemeConfig(
            name="DotDesignPop",
            primary="#00A1E4",
            primary_light="#33B4EA",
            primary_lighter="#66C7F0",
            background="#131515",
            good="#A1EF8B",
            neutral="#FFD400",
            bad="#DB2B39"
        )
    elif args.theme == 'dataflip':
        theme = ThemeConfig()  # Uses default DataFlip purple theme
    else:
        theme = ThemeConfig(
            name="Default",
            primary="#1F77B4",
            primary_light="#4A9BD9",
            primary_lighter="#7DBFEE"
        )

    # Generate
    generator = AutoDashboardGenerator(
        data_path=args.data_path,
        project_name=args.name,
        output_dir=args.output,
        theme=theme
    )

    output_path = generator.generate()

    print("\n" + "=" * 60)
    print("AUTO DASHBOARD GENERATION COMPLETE!")
    print("=" * 60)
    print(f"\nProject: {output_path}")
    print("\nOpen in Power BI Desktop to view and customize.")


if __name__ == "__main__":
    main()
