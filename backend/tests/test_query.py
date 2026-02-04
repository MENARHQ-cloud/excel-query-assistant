"""
Unit tests for the query engine.
"""

import pytest
from pathlib import Path
import sys

# Add parent directory to path
sys.path.insert(0, str(Path(__file__).parent.parent))

from backend.query_engine import QueryEngine


class TestQueryEngine:
    """Tests for QueryEngine class."""
    
    def setup_method(self):
        """Set up test fixtures."""
        self.engine = QueryEngine()
    
    def teardown_method(self):
        """Clean up after tests."""
        self.engine.close()
    
    def test_engine_initialization(self):
        """Test that engine initializes correctly."""
        assert self.engine.conn is not None
        assert self.engine._current_file is None
        assert self.engine._columns == []
    
    def test_execute_query_without_file(self):
        """Test query execution when no file is loaded."""
        result = self.engine.execute_query("SELECT * FROM excel_data")
        assert result["success"] is False
        assert "No Excel file loaded" in result["error"]
    
    def test_get_table_info_no_file(self):
        """Test table info when no file is loaded."""
        info = self.engine.get_table_info()
        assert info["loaded"] is False
    
    def test_dangerous_query_blocked(self):
        """Test that dangerous queries are blocked."""
        # Simulate a loaded file by setting the current file
        self.engine._current_file = Path("test.xlsx")
        
        dangerous_queries = [
            "DROP TABLE excel_data",
            "DELETE FROM excel_data",
            "TRUNCATE TABLE excel_data",
            "UPDATE excel_data SET x = 1"
        ]
        
        for query in dangerous_queries:
            result = self.engine.execute_query(query)
            assert result["success"] is False
            assert "forbidden" in result["error"].lower()


class TestSchemaContext:
    """Tests for SchemaContext class."""
    
    def test_default_schema_loaded(self):
        """Test that default schema is loaded."""
        from backend.schema_context import SchemaContext
        
        ctx = SchemaContext()
        assert "Year" in ctx.schema
        assert "Product" in ctx.schema
        assert "State" in ctx.schema
    
    def test_column_description_fallback(self):
        """Test fallback for unknown columns."""
        from backend.schema_context import SchemaContext
        
        ctx = SchemaContext()
        desc = ctx.get_column_description("UnknownColumn")
        assert "UnknownColumn" in desc or "unknown" in desc.lower()
    
    def test_generate_llm_context(self):
        """Test LLM context generation."""
        from backend.schema_context import SchemaContext
        
        ctx = SchemaContext()
        context = ctx.generate_llm_context(["Year", "Product"])
        
        assert "Year" in context
        assert "Product" in context
        assert "Available columns" in context


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
