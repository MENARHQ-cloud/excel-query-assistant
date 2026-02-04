"""
Query engine using DuckDB to execute SQL queries against Excel files.
"""

import duckdb
import pandas as pd
from pathlib import Path
from typing import Optional, Dict, Any, List, Union
from .config import settings
from .schema_context import schema_context


class QueryEngine:
    """DuckDB-based query engine for Excel files."""
    
    TABLE_NAME = "excel_data"
    
    def __init__(self):
        """Initialize the query engine with an in-memory DuckDB connection."""
        self.conn = duckdb.connect(":memory:")
        self._install_extensions()
        self._current_file: Optional[Path] = None
        self._columns: List[str] = []
    
    def _install_extensions(self) -> None:
        """Install required DuckDB extensions for Excel support."""
        try:
            # Install and load spatial extension for Excel reading
            self.conn.execute("INSTALL spatial;")
            self.conn.execute("LOAD spatial;")
        except Exception as e:
            print(f"Note: Could not install spatial extension: {e}")
            print("Falling back to pandas-based Excel loading")
    
    def load_excel(self, file_path: Union[str, Path], sheet_name: Optional[str] = None) -> Dict[str, Any]:
        """
        Load an Excel file into the DuckDB database.
        
        Args:
            file_path: Path to the Excel file
            sheet_name: Optional specific sheet to load
            
        Returns:
            Dictionary with loading status and column information
        """
        file_path = Path(file_path)
        
        if not file_path.exists():
            return {
                "success": False,
                "error": f"File not found: {file_path}"
            }
        
        if not file_path.suffix.lower() in ['.xlsx', '.xls']:
            return {
                "success": False,
                "error": "File must be an Excel file (.xlsx or .xls)"
            }
        
        try:
            # Drop existing table if any
            self.conn.execute(f"DROP TABLE IF EXISTS {self.TABLE_NAME}")
            
            # Try using DuckDB's spatial extension first
            try:
                # Use st_read from spatial extension
                self.conn.execute(f"""
                    CREATE TABLE {self.TABLE_NAME} AS 
                    SELECT * FROM st_read('{str(file_path).replace("\\", "/")}')
                """)
            except Exception:
                # Fallback to pandas
                df = pd.read_excel(file_path, sheet_name=sheet_name or 0)
                self.conn.register('temp_df', df)
                self.conn.execute(f"""
                    CREATE TABLE {self.TABLE_NAME} AS 
                    SELECT * FROM temp_df
                """)
                self.conn.unregister('temp_df')
            
            # Get column information
            self._columns = schema_context.detect_columns_from_duckdb(
                self.conn, self.TABLE_NAME
            )
            self._current_file = file_path
            
            # Get row count
            row_count = self.conn.execute(
                f"SELECT COUNT(*) FROM {self.TABLE_NAME}"
            ).fetchone()[0]
            
            return {
                "success": True,
                "file": str(file_path),
                "columns": self._columns,
                "row_count": row_count,
                "message": f"Loaded {row_count} rows with {len(self._columns)} columns"
            }
            
        except Exception as e:
            return {
                "success": False,
                "error": f"Failed to load Excel file: {str(e)}"
            }
    
    def execute_query(self, sql_query: str) -> Dict[str, Any]:
        """
        Execute a SQL query against the loaded Excel data.
        
        Args:
            sql_query: SQL query to execute
            
        Returns:
            Dictionary with query results or error information
        """
        if not self._current_file:
            return {
                "success": False,
                "error": "No Excel file loaded. Please upload a file first."
            }
        
        try:
            # Validate query doesn't contain dangerous operations
            query_upper = sql_query.upper()
            dangerous_keywords = ['DROP', 'DELETE', 'UPDATE', 'INSERT', 'ALTER', 'CREATE', 'TRUNCATE']
            for keyword in dangerous_keywords:
                if keyword in query_upper and keyword not in ['CREATE TABLE']:
                    return {
                        "success": False,
                        "error": f"Query contains forbidden operation: {keyword}"
                    }
            
            # Execute query
            result = self.conn.execute(sql_query)
            df = result.fetchdf()
            
            # Convert to records for JSON serialization
            records = df.to_dict(orient='records')
            columns = list(df.columns)
            
            return {
                "success": True,
                "data": records,
                "columns": columns,
                "row_count": len(records),
                "query": sql_query
            }
            
        except duckdb.Error as e:
            return {
                "success": False,
                "error": f"SQL execution error: {str(e)}",
                "query": sql_query
            }
        except Exception as e:
            return {
                "success": False,
                "error": f"Unexpected error: {str(e)}",
                "query": sql_query
            }
    
    def get_table_info(self) -> Dict[str, Any]:
        """Get information about the currently loaded table."""
        if not self._current_file:
            return {
                "loaded": False,
                "message": "No file loaded"
            }
        
        try:
            # Get column info
            columns_info = self.conn.execute(
                f"DESCRIBE {self.TABLE_NAME}"
            ).fetchall()
            
            row_count = self.conn.execute(
                f"SELECT COUNT(*) FROM {self.TABLE_NAME}"
            ).fetchone()[0]
            
            return {
                "loaded": True,
                "file": str(self._current_file),
                "table_name": self.TABLE_NAME,
                "columns": [
                    {"name": col[0], "type": col[1]} 
                    for col in columns_info
                ],
                "row_count": row_count
            }
        except Exception as e:
            return {
                "loaded": False,
                "error": str(e)
            }
    
    def get_columns(self) -> List[str]:
        """Get list of column names in the current table."""
        return self._columns.copy()
    
    def preview_data(self, limit: int = 10) -> Dict[str, Any]:
        """Get a preview of the loaded data."""
        return self.execute_query(f"SELECT * FROM {self.TABLE_NAME} LIMIT {limit}")
    
    def get_column_stats(self, column: str) -> Dict[str, Any]:
        """Get statistics for a specific column."""
        try:
            # Get distinct values count
            distinct_count = self.conn.execute(
                f"SELECT COUNT(DISTINCT \"{column}\") FROM {self.TABLE_NAME}"
            ).fetchone()[0]
            
            # Get sample values
            samples = self.conn.execute(
                f"SELECT DISTINCT \"{column}\" FROM {self.TABLE_NAME} LIMIT 10"
            ).fetchall()
            
            return {
                "column": column,
                "distinct_count": distinct_count,
                "sample_values": [s[0] for s in samples]
            }
        except Exception as e:
            return {"error": str(e)}
    
    def close(self) -> None:
        """Close the DuckDB connection."""
        if self.conn:
            self.conn.close()


# Global query engine instance
query_engine = QueryEngine()
