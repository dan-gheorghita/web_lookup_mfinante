# web_lookup_mfinante.py

**Overview**
This script automates the extraction of fiscal/financial data from the Romanian Ministry of Finance's public inquiry tool (`mfinante.gov.ro`) for companies identified by their unique CUI (Romanian tax ID). It reads company codes from an Excel spreadsheet or command-line arguments, submits web forms on their behalf, handles CAPTCHA challenges, iterates over available reporting years, and saves each result as a static HTML file in a locally organized folder structure.

**Core Workflow**
1. **Input**: Either an Excel file (with a CUI column) or one/more CUI codes passed via the command line.
2. **Session Setup**: Creates a `requests` session with browser-like headers, connection pooling, and optional cookie reuse. Pre-loads the base page to establish session state.
3. **Per-CUI Processing**:
   - Submits a "view" form for the CUI.
   - Detects if a CAPTCHA is required; if so, pauses execution and prompts the user for the CAPTCHA text (only one thread at a time, with a global lock).
   - Parses the response to find a dropdown of reporting years.
   - For each available year, posts a targeted request and saves the returned HTML page locally.
4. **Output Organization**: HTML files are saved under a `Date financiare firma` directory, bucketed by the first or last two digits of the CUI, named `{CUI}_{year-label}.html`.
5. **Concurrency**: Uses `ThreadPoolExecutor` to process multiple firms in parallel (configurable worker count), with thread-safe locks for printing, CAPTCHA solving, and debug-file writing.
6. **Resilience**: Retries on network errors/429/5xx responses, skips firms whose folders already exist, and reports a summary of successes, firms with no reported years, and failures.

**Key Features**
- Excel or CLI-driven CUI list
- Parallel batch processing with configurable thread count
- Automatic CAPTCHA detection and interactive solving (single-threaded)
- Retry logic with backoff for transient HTTP errors
- Folder-based skip mode (skip entire firm if output already exists) or per-file skip
- Directory bucketing (`first`/`last` 2 digits of CUI, or flat) to avoid filesystem limits
- Debug HTML capture of the last response for troubleshooting
- Command-line flags for targeting a specific year, overriding input paths, and reusing session cookies

**Typical Use Case**
Batch download fiscal reports for hundreds of Romanian companies and store them as static HTML archives for later parsing or archival, with built-in protection against re-processing already-completed firms and graceful handling of rate limits or CAPTCHA challenges.