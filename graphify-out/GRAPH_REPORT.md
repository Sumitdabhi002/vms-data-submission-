# Graph Report - vms submition  (2026-11-12)

## Corpus Check
- Corpus is ~11,362 words - fits in a single context window. You may not need a graph.

## Summary
- 69 nodes · 112 edges · 13 communities (11 shown, 2 thin omitted)
- Extraction: 100% EXTRACTED · 0% INFERRED · 0% AMBIGUOUS
- Token cost: 0 input · 0 output

## Community Hubs (Navigation)
- Frontend Column & File Handling
- CLI Workbook Cleaner
- Date Window Validation
- FastAPI Download & Health Endpoints
- Client-Side Cleaning Engine
- Frontend Email Mappings Manager
- Rate Normalization & Tests
- Backend Workbook Processor
- FastAPI Mappings Loader
- FastAPI Clean Upload Endpoint
- FastAPI Mappings Persistence
- Audit Results Renderer
- Sample Workbook Generator

## God Nodes (most connected - your core abstractions)
1. `process_vms_workbook()` - 10 edges
2. `cleanAndVerifyWorkbook()` - 7 edges
3. `normalize_name()` - 6 edges
4. `validate_submission_dates()` - 6 edges
5. `normalize_rate()` - 6 edges
6. `clean_submissions_file()` - 6 edges
7. `loadMappingsFromLocalStorage()` - 5 edges
8. `renderMappingTables()` - 5 edges
9. `normalize_rate()` - 4 edges
10. `get_week_window()` - 4 edges

## Surprising Connections (you probably didn't know these)
- `test_process_vms_workbook_success()` --calls--> `process_vms_workbook()`  [EXTRACTED]
  test_fastapi_server.py → cleaner_engine.py
- `test_rate_normalization()` --calls--> `normalize_rate()`  [EXTRACTED]
  test_fastapi_server.py → cleaner_engine.py
- `clean_submissions_file()` --calls--> `process_vms_workbook()`  [EXTRACTED]
  main.py → cleaner_engine.py

## Import Cycles
- None detected.

## Communities (13 total, 2 thin omitted)

### Community 0 - "Frontend Column & File Handling"
Cohesion: 0.27
Nodes (7): analyzeWorksheetColumns(), DEFAULT_CONSULTANTS, DEFAULT_MARKETERS, findCol(), handleFileSelect(), resetFileUpload(), state

### Community 1 - "CLI Workbook Cleaner"
Cohesion: 0.43
Nodes (6): clean_workbook(), normalize_name(), normalize_rate(), Any, VMS Submissions Data Cleanser - Standalone Python CLI Tool…, Normalizes rate values into an integer. Returns (success, new_value, reason,…

### Community 2 - "Date Window Validation"
Cohesion: 0.43
Nodes (6): get_week_window(), cleaner_engine.py - Core VMS Excel Cleaner Engine…, Returns (last_friday, this_thursday) for the current submission week. The week…, Read-only date check. Finds the 'Submission Date' column and validates: 1.…, validate_submission_dates(), datetime

### Community 3 - "FastAPI Download & Health Endpoints"
Cohesion: 0.29
Nodes (7): get, download_cleaned_file(), download_sample_file(), health_check(), Download endpoint — filename is embedded in the URL path so browsers save it…, Download a sample VMS Submissions Excel file for testing., read_root()

### Community 4 - "Client-Side Cleaning Engine"
Cohesion: 0.33
Nodes (5): areValuesEqual(), cleanAndVerifyWorkbook(), normalizeName(), normalizeRate(), validateDates()

### Community 5 - "Frontend Email Mappings Manager"
Cohesion: 0.47
Nodes (6): checkBackendAndLoadMappings(), getSortedFilteredMappings(), loadMappingsFromLocalStorage(), renderMappingTables(), saveMappings(), sortMappings()

### Community 6 - "Rate Normalization & Tests"
Cohesion: 0.40
Nodes (5): normalize_rate(), Normalizes a rate cell value to an Excel numeric integer. Returns: (success:…, test_fastapi_server.py - Automated Unit & Integration Tests for FastAPI Backend…, test_process_vms_workbook_success(), test_rate_normalization()

### Community 7 - "Backend Workbook Processor"
Cohesion: 0.50
Nodes (5): normalize_name(), process_vms_workbook(), Any, Processes the uploaded workbook, strictly modifies only the 4 allowed columns,…, Normalizes names by lowercasing and trimming extra internal and external…

### Community 8 - "FastAPI Mappings Loader"
Cohesion: 0.67
Nodes (3): get_mappings(), load_persistent_mappings(), main.py - FastAPI Application for VMS Submissions Cleaner…

### Community 9 - "FastAPI Clean Upload Endpoint"
Cohesion: 0.50
Nodes (4): clean_submissions_file(), Upload an Excel file (.xlsx) and clean strictly the 4 allowed columns: 1.…, post, UploadFile

### Community 10 - "FastAPI Mappings Persistence"
Cohesion: 1.00
Nodes (3): Any, save_persistent_mappings(), update_mappings()

## Knowledge Gaps
- **3 isolated node(s):** `DEFAULT_MARKETERS`, `DEFAULT_CONSULTANTS`, `state`
  These have ≤1 connection - possible missing edges or undocumented components. (Counts symbols only; 22 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)
- **2 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `process_vms_workbook()` connect `Backend Workbook Processor` to `FastAPI Mappings Loader`, `FastAPI Clean Upload Endpoint`, `Date Window Validation`, `Rate Normalization & Tests`?**
  _High betweenness centrality (0.073) - this node is a cross-community bridge._
- **Why does `clean_submissions_file()` connect `FastAPI Clean Upload Endpoint` to `FastAPI Mappings Loader`, `Backend Workbook Processor`?**
  _High betweenness centrality (0.042) - this node is a cross-community bridge._
- **Why does `normalize_name()` connect `Backend Workbook Processor` to `FastAPI Mappings Loader`, `Date Window Validation`, `Rate Normalization & Tests`?**
  _High betweenness centrality (0.024) - this node is a cross-community bridge._
- **What connects `DEFAULT_MARKETERS`, `DEFAULT_CONSULTANTS`, `state` to the rest of the system?**
  _3 weakly-connected nodes found - possible documentation gaps or missing edges._