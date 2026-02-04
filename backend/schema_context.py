"""
Schema context management for LLM prompts.
Handles Excel column definitions and generates context for the LLM.
"""

import json
from pathlib import Path
from typing import Dict, List, Optional, Any
import duckdb
import pandas as pd


# Default B2B opportunity schema - will be overridden by sample_schema.json if present
DEFAULT_SCHEMA: Dict[str, str] = {
    "Opportunity_ID": "Unique identifier for each sales opportunity",
    "Year": "The calendar year of the opportunity (e.g., 2024, 2025)",
    "Quarter": "The quarter of the year (Q1, Q2, Q3, Q4)",
    "Product": "Product code or identifier (e.g., S25, A52, Galaxy Tab)",
    "Product_Category": "Category of the product (e.g., Smartphones, Tablets, Wearables)",
    "State": "Current status of the opportunity (Won, Lost, Pending, In Progress)",
    "Quantity": "Number of units in the opportunity",
    "Revenue": "Total revenue value of the opportunity in USD",
    "Region": "Geographic region (e.g., APAC, EMEA, Americas)",
    "Country": "Country where the opportunity is located",
    "Customer_Name": "Name of the customer or company",
    "Sales_Rep": "Name of the sales representative",
    "Close_Date": "Date when the opportunity was closed or expected to close",
    "Created_Date": "Date when the opportunity was created",
}


class SchemaContext:
    """Manages Excel column schema for LLM context generation."""
    
    def __init__(self, schema_file: Optional[Path] = None):
        """
        Initialize schema context.
        
        Args:
            schema_file: Optional path to JSON file with custom schema definitions
        """
        self.schema: Dict[str, str] = DEFAULT_SCHEMA.copy()
        self._detected_columns: List[str] = []
        
        if schema_file and schema_file.exists():
            self._load_schema_file(schema_file)
    
    def _load_schema_file(self, schema_file: Path) -> None:
        """Load schema definitions from a JSON file."""
        try:
            with open(schema_file, 'r', encoding='utf-8') as f:
                data = json.load(f)
                if 'columns' in data:
                    self.schema.update(data['columns'])
                else:
                    self.schema.update(data)
        except (json.JSONDecodeError, IOError) as e:
            print(f"Warning: Could not load schema file: {e}")
    
    def detect_columns_from_excel(self, file_path: Path) -> List[str]:
        """
        Detect columns from an Excel file.
        
        Args:
            file_path: Path to the Excel file
            
        Returns:
            List of column names found in the file
        """
        try:
            df = pd.read_excel(file_path, nrows=0)
            self._detected_columns = list(df.columns)
            return self._detected_columns
        except Exception as e:
            print(f"Warning: Could not detect columns from Excel: {e}")
            return []
    
    def detect_columns_from_duckdb(self, conn: duckdb.DuckDBPyConnection, table_name: str) -> List[str]:
        """
        Detect columns from a DuckDB table.
        
        Args:
            conn: DuckDB connection
            table_name: Name of the table to inspect
            
        Returns:
            List of column names
        """
        try:
            result = conn.execute(f"DESCRIBE {table_name}").fetchall()
            self._detected_columns = [row[0] for row in result]
            return self._detected_columns
        except Exception as e:
            print(f"Warning: Could not detect columns from DuckDB: {e}")
            return []
    
    def get_column_description(self, column_name: str) -> str:
        """Get description for a column, with fallback to generic description."""
        # Try exact match first
        if column_name in self.schema:
            return self.schema[column_name]
        
        # Try case-insensitive match
        for key, value in self.schema.items():
            if key.lower() == column_name.lower():
                return value
        
        # Fallback
        return f"Column containing {column_name.replace('_', ' ')} data"
    
    def generate_llm_context(self, columns: Optional[List[str]] = None) -> str:
        """
        Generate context string for LLM prompts.
        
        Args:
            columns: Optional list of columns to include. 
                    If None, uses detected columns or all schema columns.
                    
        Returns:
            Formatted string with column descriptions for LLM context
        """
        if columns is None:
            columns = self._detected_columns if self._detected_columns else list(self.schema.keys())
        
        context_lines = ["Available columns in the Excel data and their meanings:"]
        for col in columns:
            description = self.get_column_description(col)
            context_lines.append(f"- {col}: {description}")
        
        return "\n".join(context_lines)
    
    def update_schema(self, column_name: str, description: str) -> None:
        """Update or add a column description."""
        self.schema[column_name] = description
    
    def save_schema(self, schema_file: Path) -> None:
        """Save current schema to a JSON file."""
        with open(schema_file, 'w', encoding='utf-8') as f:
            json.dump({"columns": self.schema}, f, indent=2)
    
    def get_sample_values(self, conn: duckdb.DuckDBPyConnection, 
                          table_name: str, column: str, limit: int = 5) -> List[Any]:
        """Get sample values from a column to help with context."""
        try:
            result = conn.execute(
                f"SELECT DISTINCT {column} FROM {table_name} LIMIT {limit}"
            ).fetchall()
            return [row[0] for row in result]
        except Exception:
            return []


# Global schema context instance
schema_context = SchemaContext()
