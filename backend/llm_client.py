"""
LLM client for converting natural language queries to SQL.
Connects to the gpt-oss-20b model API.
"""

import re
import httpx
from typing import Optional, Dict, Any
from .config import settings
from .schema_context import schema_context


class LLMClient:
    """Client for interacting with the LLM API."""
    
    SYSTEM_PROMPT = """You are an expert SQL query generator for Excel data analysis. Your task is to convert natural language questions into DuckDB SQL queries.

IMPORTANT RULES:
1. The table is ALWAYS named 'excel_data'
2. Use DuckDB SQL syntax
3. Return ONLY the SQL query, no explanations or markdown
4. Use appropriate WHERE clauses to filter data based on the question
5. Use COUNT(*), SUM(), AVG() for aggregate questions
6. For "opportunities won" questions, filter by State = 'Won'
7. For "opportunities lost" questions, filter by State = 'Lost'
8. Column names may have spaces - use double quotes if needed
9. Be case-insensitive when matching text values (use LOWER() or ILIKE)
10. For year-based queries, filter on the Year column if available

Example queries:
- "What opportunities were won in 2025?" → SELECT * FROM excel_data WHERE LOWER(State) = 'won' AND Year = 2025
- "How many opportunities in Q1?" → SELECT COUNT(*) as count FROM excel_data WHERE Quarter = 'Q1'
- "Total revenue by product" → SELECT Product, SUM(Revenue) as total_revenue FROM excel_data GROUP BY Product
- "What was the quantity for S25 in 2025?" → SELECT * FROM excel_data WHERE Product = 'S25' AND Year = 2025"""

    def __init__(
        self,
        api_endpoint: Optional[str] = None,
        api_key: Optional[str] = None,
        model_id: Optional[str] = None
    ):
        """
        Initialize LLM client.
        
        Args:
            api_endpoint: Override API endpoint from settings
            api_key: Override API key from settings
            model_id: Override model ID from settings
        """
        self.api_endpoint = api_endpoint or settings.llm_api_endpoint
        self.api_key = api_key or settings.llm_api_key
        self.model_id = model_id or settings.llm_model_id
        self.temperature = settings.llm_temperature
        self.max_tokens = settings.llm_max_tokens
    
    def _build_prompt(self, user_query: str, columns: Optional[list] = None) -> str:
        """
        Build the complete prompt with schema context.
        
        Args:
            user_query: The natural language question from user
            columns: Optional list of available columns
            
        Returns:
            Complete prompt string
        """
        column_context = schema_context.generate_llm_context(columns)
        
        prompt = f"""{column_context}

User question: {user_query}

Generate a DuckDB SQL query to answer this question. Return ONLY the SQL query."""
        
        return prompt
    
    async def generate_sql_query(
        self, 
        user_query: str, 
        columns: Optional[list] = None
    ) -> Dict[str, Any]:
        """
        Convert natural language query to SQL using the LLM.
        
        Args:
            user_query: Natural language question
            columns: Optional list of available columns for context
            
        Returns:
            Dictionary with 'sql_query' and 'success' keys
        """
        prompt = self._build_prompt(user_query, columns)
        
        headers = {
            "Content-Type": "application/json",
        }
        if self.api_key:
            headers["Authorization"] = f"Bearer {self.api_key}"
        
        payload = {
            "model": self.model_id,
            "messages": [
                {"role": "system", "content": self.SYSTEM_PROMPT},
                {"role": "user", "content": prompt}
            ],
            "temperature": self.temperature,
            "max_tokens": self.max_tokens
        }
        
        try:
            async with httpx.AsyncClient(timeout=30.0) as client:
                response = await client.post(
                    self.api_endpoint,
                    json=payload,
                    headers=headers
                )
                response.raise_for_status()
                
                data = response.json()
                sql_query = self._extract_sql(data)
                
                return {
                    "success": True,
                    "sql_query": sql_query,
                    "raw_response": data
                }
                
        except httpx.TimeoutException:
            return {
                "success": False,
                "error": "LLM API request timed out",
                "sql_query": None
            }
        except httpx.HTTPStatusError as e:
            return {
                "success": False,
                "error": f"LLM API error: {e.response.status_code} - {e.response.text}",
                "sql_query": None
            }
        except Exception as e:
            return {
                "success": False,
                "error": f"Unexpected error: {str(e)}",
                "sql_query": None
            }
    
    def _extract_sql(self, response_data: dict) -> str:
        """
        Extract SQL query from LLM response.
        
        Args:
            response_data: Raw response from LLM API
            
        Returns:
            Cleaned SQL query string
        """
        try:
            # Standard OpenAI-compatible format
            content = response_data["choices"][0]["message"]["content"]
            
            # Clean up the response
            sql_query = content.strip()
            
            # Remove markdown code blocks if present
            if sql_query.startswith("```sql"):
                sql_query = sql_query[6:]
            elif sql_query.startswith("```"):
                sql_query = sql_query[3:]
            
            if sql_query.endswith("```"):
                sql_query = sql_query[:-3]
            
            sql_query = sql_query.strip()
            
            # Basic validation
            if not sql_query.upper().startswith(("SELECT", "WITH")):
                # Try to find SELECT in the response
                match = re.search(r'(SELECT\s+.+)', sql_query, re.IGNORECASE | re.DOTALL)
                if match:
                    sql_query = match.group(1)
            
            return sql_query
            
        except (KeyError, IndexError) as e:
            raise ValueError(f"Could not extract SQL from response: {e}")
    
    def generate_sql_query_sync(
        self, 
        user_query: str, 
        columns: Optional[list] = None
    ) -> Dict[str, Any]:
        """
        Synchronous version of generate_sql_query for non-async contexts.
        """
        import asyncio
        return asyncio.run(self.generate_sql_query(user_query, columns))


# Global LLM client instance
llm_client = LLMClient()
