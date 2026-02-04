"""
Configuration management for Excel Query Assistant.
Loads settings from environment variables with sensible defaults.
"""

import os
from pathlib import Path
from typing import Optional
from pydantic_settings import BaseSettings
from pydantic import Field


class Settings(BaseSettings):
    """Application settings loaded from environment variables."""
    
    # LLM API Configuration
    llm_api_endpoint: str = Field(
        default="http://localhost:8080/v1/chat/completions",
        description="Endpoint URL for the LLM API"
    )
    llm_api_key: str = Field(
        default="",
        description="API key for LLM authentication"
    )
    llm_model_id: str = Field(
        default="gpt-oss-20b",
        description="Model ID to use for query generation"
    )
    llm_temperature: float = Field(
        default=0.1,
        description="Temperature for LLM responses (lower = more deterministic)"
    )
    llm_max_tokens: int = Field(
        default=500,
        description="Maximum tokens for LLM response"
    )
    
    # Server Configuration
    host: str = Field(default="0.0.0.0")
    port: int = Field(default=8000)
    debug: bool = Field(default=True)
    
    # File Upload Configuration
    upload_dir: Path = Field(default=Path("./data"))
    max_file_size_mb: int = Field(default=50)
    
    # Schema Configuration
    schema_file: Path = Field(
        default=Path("./sample_schema.json"),
        description="Path to JSON file with column schema definitions"
    )
    
    class Config:
        env_file = ".env"
        env_file_encoding = "utf-8"
        case_sensitive = False


# Global settings instance
settings = Settings()

# Ensure upload directory exists
settings.upload_dir.mkdir(parents=True, exist_ok=True)
