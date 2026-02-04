"""
FastAPI application for Excel Query Assistant.
Provides REST API endpoints for Excel querying via natural language.
"""

import shutil
from pathlib import Path
from typing import Optional
from fastapi import FastAPI, File, UploadFile, HTTPException, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
from pydantic import BaseModel

from .config import settings
from .query_engine import query_engine
from .llm_client import llm_client
from .schema_context import schema_context


# FastAPI app instance
app = FastAPI(
    title="Excel Query Assistant",
    description="Natural language query interface for Excel files using LLM and DuckDB",
    version="1.0.0",
)

# Enable CORS for Excel add-in
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # In production, restrict to specific origins
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# Request/Response Models
class QueryRequest(BaseModel):
    """Request model for natural language queries."""
    query: str
    
    class Config:
        json_schema_extra = {
            "example": {
                "query": "What opportunities were won in 2025?"
            }
        }


class QueryResponse(BaseModel):
    """Response model for query results."""
    success: bool
    natural_query: str
    sql_query: Optional[str] = None
    data: Optional[list] = None
    columns: Optional[list] = None
    row_count: Optional[int] = None
    error: Optional[str] = None


class UploadResponse(BaseModel):
    """Response model for file upload."""
    success: bool
    file: Optional[str] = None
    columns: Optional[list] = None
    row_count: Optional[int] = None
    message: Optional[str] = None
    error: Optional[str] = None


# API Endpoints
@app.get("/")
async def root():
    """Root endpoint with API information."""
    return {
        "name": "Excel Query Assistant API",
        "version": "1.0.0",
        "endpoints": {
            "POST /upload": "Upload an Excel file",
            "POST /query": "Submit a natural language query",
            "GET /schema": "Get current table schema",
            "GET /preview": "Preview loaded data",
            "GET /health": "Health check"
        }
    }


@app.get("/health")
async def health_check():
    """Health check endpoint."""
    return {
        "status": "healthy",
        "llm_endpoint": settings.llm_api_endpoint,
        "llm_model": settings.llm_model_id
    }


@app.post("/upload", response_model=UploadResponse)
async def upload_file(file: UploadFile = File(...)):
    """
    Upload an Excel file for querying.
    
    Args:
        file: Excel file (.xlsx or .xls)
        
    Returns:
        Upload status with column information
    """
    # Validate file type
    if not file.filename.endswith(('.xlsx', '.xls')):
        raise HTTPException(
            status_code=400,
            detail="Invalid file type. Please upload an Excel file (.xlsx or .xls)"
        )
    
    # Check file size
    file_content = await file.read()
    file_size_mb = len(file_content) / (1024 * 1024)
    if file_size_mb > settings.max_file_size_mb:
        raise HTTPException(
            status_code=400,
            detail=f"File too large. Maximum size is {settings.max_file_size_mb}MB"
        )
    
    # Save file
    file_path = settings.upload_dir / file.filename
    with open(file_path, "wb") as f:
        f.write(file_content)
    
    # Load into DuckDB
    result = query_engine.load_excel(file_path)
    
    if result["success"]:
        # Update schema context with detected columns
        schema_context._detected_columns = result["columns"]
        
        return UploadResponse(
            success=True,
            file=file.filename,
            columns=result["columns"],
            row_count=result["row_count"],
            message=result["message"]
        )
    else:
        return UploadResponse(
            success=False,
            error=result["error"]
        )


@app.post("/query", response_model=QueryResponse)
async def process_query(request: QueryRequest):
    """
    Process a natural language query against the loaded Excel data.
    
    Args:
        request: QueryRequest with natural language query
        
    Returns:
        Query results or error information
    """
    # Check if data is loaded
    table_info = query_engine.get_table_info()
    if not table_info.get("loaded"):
        raise HTTPException(
            status_code=400,
            detail="No Excel file loaded. Please upload a file first using /upload"
        )
    
    # Get current columns for context
    columns = query_engine.get_columns()
    
    # Convert natural language to SQL using LLM
    llm_result = await llm_client.generate_sql_query(
        user_query=request.query,
        columns=columns
    )
    
    if not llm_result["success"]:
        return QueryResponse(
            success=False,
            natural_query=request.query,
            error=f"Failed to generate SQL: {llm_result.get('error', 'Unknown error')}"
        )
    
    sql_query = llm_result["sql_query"]
    
    # Execute the SQL query
    query_result = query_engine.execute_query(sql_query)
    
    if query_result["success"]:
        return QueryResponse(
            success=True,
            natural_query=request.query,
            sql_query=sql_query,
            data=query_result["data"],
            columns=query_result["columns"],
            row_count=query_result["row_count"]
        )
    else:
        return QueryResponse(
            success=False,
            natural_query=request.query,
            sql_query=sql_query,
            error=query_result.get("error", "Query execution failed")
        )


@app.post("/query/direct")
async def direct_query(sql_query: str = Form(...)):
    """
    Execute a SQL query directly (for testing/debugging).
    
    Args:
        sql_query: SQL query to execute
        
    Returns:
        Query results
    """
    result = query_engine.execute_query(sql_query)
    return result


@app.get("/schema")
async def get_schema():
    """Get information about the currently loaded table."""
    table_info = query_engine.get_table_info()
    
    if not table_info.get("loaded"):
        return {
            "loaded": False,
            "message": "No file loaded"
        }
    
    # Add column descriptions from schema context
    columns_with_descriptions = []
    for col_info in table_info.get("columns", []):
        col_name = col_info["name"]
        columns_with_descriptions.append({
            **col_info,
            "description": schema_context.get_column_description(col_name)
        })
    
    return {
        "loaded": True,
        "file": table_info.get("file"),
        "table_name": table_info.get("table_name"),
        "columns": columns_with_descriptions,
        "row_count": table_info.get("row_count")
    }


@app.get("/preview")
async def preview_data(limit: int = 10):
    """Get a preview of the loaded data."""
    if limit > 100:
        limit = 100
    return query_engine.preview_data(limit)


@app.get("/column/{column_name}/stats")
async def get_column_stats(column_name: str):
    """Get statistics for a specific column."""
    return query_engine.get_column_stats(column_name)


# Startup event
@app.on_event("startup")
async def startup_event():
    """Initialize resources on startup."""
    # Ensure upload directory exists
    settings.upload_dir.mkdir(parents=True, exist_ok=True)
    
    # Load schema file if exists
    if settings.schema_file.exists():
        schema_context._load_schema_file(settings.schema_file)
    
    print(f"Excel Query Assistant started")
    print(f"LLM Endpoint: {settings.llm_api_endpoint}")
    print(f"LLM Model: {settings.llm_model_id}")


# Run with uvicorn
if __name__ == "__main__":
    import uvicorn
    uvicorn.run(
        "backend.main:app",
        host=settings.host,
        port=settings.port,
        reload=settings.debug
    )
