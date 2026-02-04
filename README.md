# Excel Query Assistant

A Python-powered Excel add-in that lets you query your Excel data using natural language. Ask questions like "What opportunities were won in 2025?" and get instant results.

## Features

- 🗣️ **Natural Language Queries**: Ask questions in plain English
- 🤖 **AI-Powered SQL Generation**: Uses LLM (gpt-oss-20b) to convert questions to SQL
- 🦆 **DuckDB Backend**: Fast, in-memory SQL queries on Excel data
- 📊 **Excel Add-in**: Taskpane interface integrated into Excel
- 📥 **Insert Results**: Directly insert query results into your spreadsheet

## Architecture

```
┌─────────────────────┐     ┌──────────────────┐     ┌─────────────┐
│  Excel Add-in       │────▶│  Python Backend  │────▶│  LLM API    │
│  (Taskpane UI)      │     │  (FastAPI)       │     │  gpt-oss-20b│
└─────────────────────┘     └────────┬─────────┘     └─────────────┘
                                     │
                                     ▼
                            ┌──────────────────┐
                            │  DuckDB Engine   │
                            │  (Excel → SQL)   │
                            └──────────────────┘
```

## Quick Start

### 1. Install Dependencies

```bash
cd excel-query-assistant
pip install -r requirements.txt
```

### 2. Configure Environment

```bash
# Copy the example env file
cp .env.example .env

# Edit .env with your settings
# - LLM_API_ENDPOINT: Your LLM API URL
# - LLM_API_KEY: Your API key
# - LLM_MODEL_ID: gpt-oss-20b (or your model)
```

### 3. Start the Backend Server

```bash
# From the project root
python -m uvicorn backend.main:app --reload --port 8000
```

The API will be available at `http://localhost:8000`. Open `http://localhost:8000/docs` for the Swagger UI.

### 4. Test the API

```bash
# Upload an Excel file
curl -X POST -F "file=@your_data.xlsx" http://localhost:8000/upload

# Run a query
curl -X POST http://localhost:8000/query \
  -H "Content-Type: application/json" \
  -d '{"query": "What opportunities were won in 2025?"}'
```

## API Endpoints

| Endpoint | Method | Description |
|----------|--------|-------------|
| `/` | GET | API information |
| `/health` | GET | Health check |
| `/upload` | POST | Upload Excel file |
| `/query` | POST | Submit natural language query |
| `/schema` | GET | Get loaded table schema |
| `/preview` | GET | Preview loaded data |

## Excel Add-in Setup

### Development (Sideloading)

1. **Host the add-in files locally**:
   ```bash
   cd addin
   npx http-server -p 3000 --cors -S -C cert.pem -K key.pem
   ```
   
   > Note: You'll need to generate SSL certificates for HTTPS

2. **Sideload in Excel**:
   - Open Excel
   - Go to Insert → Office Add-ins → Upload My Add-in
   - Browse to `addin/manifest.xml`

### Production Deployment

For production, deploy the add-in files to a web server with HTTPS and update the URLs in `manifest.xml`.

## Configuration

### Schema Configuration

The LLM uses column descriptions to understand your data. Edit `sample_schema.json` to match your Excel columns:

```json
{
  "columns": {
    "Year": "The calendar year of the opportunity",
    "Product": "Product code (e.g., S25, A52)",
    "State": "Status: Won, Lost, Pending, In Progress",
    "Quantity": "Number of units",
    "Revenue": "Total revenue in USD"
  }
}
```

### Environment Variables

| Variable | Description | Default |
|----------|-------------|---------|
| `LLM_API_ENDPOINT` | LLM API URL | `http://localhost:8080/v1/chat/completions` |
| `LLM_API_KEY` | API authentication key | - |
| `LLM_MODEL_ID` | Model identifier | `gpt-oss-20b` |
| `LLM_TEMPERATURE` | Response determinism | `0.1` |
| `PORT` | Backend server port | `8000` |
| `UPLOAD_DIR` | File upload directory | `./data` |

## Example Queries

| Natural Language | Generated SQL |
|-----------------|---------------|
| "What opportunities were won in 2025?" | `SELECT * FROM excel_data WHERE LOWER(State) = 'won' AND Year = 2025` |
| "Total revenue by region" | `SELECT Region, SUM(Revenue) as total FROM excel_data GROUP BY Region` |
| "Count of S25 products" | `SELECT COUNT(*) FROM excel_data WHERE Product = 'S25'` |
| "Show all pending deals over $10000" | `SELECT * FROM excel_data WHERE State = 'Pending' AND Revenue > 10000` |

## Project Structure

```
excel-query-assistant/
├── backend/
│   ├── __init__.py
│   ├── main.py              # FastAPI application
│   ├── config.py            # Configuration settings
│   ├── query_engine.py      # DuckDB query execution
│   ├── llm_client.py        # LLM API integration
│   └── schema_context.py    # Column schema management
├── addin/
│   ├── manifest.xml         # Office add-in manifest
│   ├── taskpane.html        # Add-in UI
│   ├── taskpane.css         # Styles
│   └── taskpane.js          # JavaScript logic
├── data/                    # Uploaded Excel files
├── requirements.txt
├── sample_schema.json
├── .env.example
└── README.md
```

## Development

### Running Tests

```bash
pytest tests/ -v
```

### API Documentation

When the server is running, visit:
- Swagger UI: `http://localhost:8000/docs`
- ReDoc: `http://localhost:8000/redoc`

## Troubleshooting

### "No Excel file loaded" error
Upload a file first using the `/upload` endpoint or the add-in's upload button.

### LLM connection failed
Check your `.env` configuration and ensure the LLM API endpoint is accessible.

### SQL execution error
The LLM may generate incorrect SQL. Check the column names in your schema match the Excel file.

## License

MIT License
