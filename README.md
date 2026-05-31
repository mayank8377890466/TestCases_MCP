# VWO Test Case Manager — MCP Server

## Stack

| Layer | Technology | Purpose |
|-------|-----------|---------|
| Runtime | Python 3.11.8 | Server execution |
| MCP SDK | FastMCP 3.3.1 | Model Context Protocol server framework |
| Data | pandas 2.2.2 + openpyxl 3.1.5 | Excel ingestion and tabular querying |
| Transport | stdio (JSON-RPC) | MCP client-server communication |
| Inspection | @modelcontextprotocol/inspector | Web UI for interactive tool testing |

## Architecture

```
┌──────────────────────────────────────────────────────────┐
│                      LLM Client                          │
│          (Claude Desktop, Cursor, Continue, etc.)        │
└─────────────────────┬────────────────────────────────────┘
                      │ stdio (JSON-RPC)
┌─────────────────────▼────────────────────────────────────┐
│                    server.py                              │
│  ┌──────────────────────────────────────────────────┐   │
│  │              Data Layer (startup)                 │   │
│  │  VWO_TestCases_2000.xlsx ──► pandas DataFrame    │   │
│  │  16 sheets, 2000 rows, 11 columns, loaded once   │   │
│  └──────────────────────┬───────────────────────────┘   │
│                         │                                │
│  ┌──────────────────────▼───────────────────────────┐   │
│  │              10 MCP Tools                         │   │
│  │  list_sheets          get_summary                 │   │
│  │  list_all_test_cases  search_by_priority          │   │
│  │  search_by_status     search_by_category          │   │
│  │  search_by_test_type  search_by_name_or_id        │   │
│  │  search_by_metadata   get_test_case_detail        │   │
│  └──────────────────────────────────────────────────┘   │
└──────────────────────────────────────────────────────────┘
```

**Data flow:**
1. On startup, `server.py` loads `VWO_TestCases_2000.xlsx` into memory using pandas
2. The Summary sheet (sheet 1) is kept separately for `get_summary`
3. All 15 data sheets (sheets 2-16) are concatenated into a single DataFrame with a `_sheet` column tracking origin
4. Column names are normalized (lowercase, underscores)
5. Each tool performs in-memory pandas filtering and returns JSON-safe dicts with `count` + `results`
6. Results capped at 200 per call; truncation noted when it occurs

## Tools Reference

### Discovery

| Tool | Params | Description |
|------|--------|-------------|
| `list_sheets` | none | All 16 sheets — name, type, row count, columns |
| `get_summary` | none | Summary sheet — test case counts per module by priority |
| `get_available_values` | none | All valid values for priority, status, test_type, sheet names |

### Browse & Filter

| Tool | Params | Description |
|------|--------|-------------|
| `list_all_test_cases` | `sheet` (optional) | All 2000 cases, optionally filtered by sheet name |
| `search_by_priority` | `priority: str` | Case-insensitive substring match on priority |
| `search_by_status` | `status: str` | Case-insensitive substring match on status |
| `search_by_category` | `category: str` | Searches both Module and Sub-Module columns |
| `search_by_test_type` | `test_type: str` | Case-insensitive substring match on test type |
| `search_by_name_or_id` | `query: str` | Searches TC ID and test case title |
| `search_by_metadata` | `field: str, value: str` | Generic search on any column by name |
| `get_test_case_detail` | `test_case_id: str` | Exact match on TC ID, returns full record |

### Write

| Tool | Params | Description |
|------|--------|-------------|
| `add_test_case` | `tc_id` (required), `module`, `sub_module`, `test_case_title`, `pre_conditions`, `test_steps`, `expected_result`, `priority` (default: Medium), `test_type` (default: Functional), `status` (default: Not Executed), `sheet` (optional) | Create a new test case — appended to in-memory data and persisted to Excel. TC ID must be unique. Returns error with available sheets if sheet is invalid, or error if ID already exists. |

### Available columns for `search_by_metadata`

`tc_id`, `module`, `sub_module`, `test_case_title`, `pre_conditions`, `test_steps`, `expected_result`, `priority`, `test_type`, `status`, `_sheet`

### Return format

Every tool returns:
```json
{
  "count": 223,
  "results": [
    { "tc_id": "DASH-0001", "module": "Dashboard Overview", ... },
    ...
  ],
  "note": "Showing first 200 of 223 results. Narrow your search for the rest."
}
```
`note` only appears when results exceed 200.

## Data

- **Source:** `VWO_TestCases_2000.xlsx` (16 sheets, 2000 test cases)
- **Data sheets:** Sheet 2-16 share identical structure — 10 columns: TC ID, Module, Sub-Module, Test Case Title, Pre-conditions, Test Steps, Expected Result, Priority, Test Type, Status
- **Summary sheet:** Sheet 1 — per-module counts by priority level
- **Priority distribution:** Low (1556), High (223), Medium (221)
- **Export:** `testcases_vwo_100.csv` — first 100 cases for quick offline reference

## How to Start

### 1. Install dependencies
```cmd
cd D:\LLM_Project_10
pip install -r requirements.txt
```

### 2. Start the MCP server (stdio — for LLM clients)
```cmd
cd D:\LLM_Project_10
python server.py
```
The server starts in stdio mode and waits for JSON-RPC messages from an MCP client.

### 3. Open MCP Inspector (interactive testing)
```cmd
cd D:\LLM_Project_10
npx @modelcontextprotocol/inspector python server.py
```
Opens a web UI (default: `http://localhost:6274`) with tools listed in the sidebar. Click any tool, fill parameters, and run.

## How to Connect an LLM

### Claude Desktop
Add to `claude_desktop_config.json`:
```json
{
  "mcpServers": {
    "vwo-testcases": {
      "command": "python",
      "args": ["D:\\LLM_Project_10\\server.py"]
    }
  }
}
```

### Cursor / Continue / Other MCP clients
Configure with:
```json
{
  "command": "python",
  "args": ["D:\\LLM_Project_10\\server.py"]
}
```

## How to Stop

- **Stdio mode:** `Ctrl+C` in the terminal where `python server.py` is running
- **MCP Inspector:** `Ctrl+C` in the terminal where `npx @modelcontextprotocol/inspector` is running — kills both the inspector proxy and the MCP server child process
- **Kill by port** (if stuck):
  ```cmd
  netstat -ano | findstr :6274
  taskkill /PID <PID> /F
  ```

## Files

```
D:\LLM_Project_10\
├── server.py                  # FastMCP server — 10 tools
├── requirements.txt           # Python dependencies
├── VWO_TestCases_2000.xlsx    # Source data (16 sheets, 2000 cases)
└── testcases_vwo_100.csv      # First 100 cases as CSV export
```
