# AI-Powered Excel Assistant using MCP

A command-line AI assistant that lets users query Excel workbook data using natural-language questions. It uses **Granite 4.1 3B** locally through **Ollama** and connects to the **Marketplace Excel MCP server (`xlsx-tools-mcp`)** to retrieve, filter, and aggregate spreadsheet data.

The application also performs application-level sorting and ranking on records returned by the MCP server.

## Features

- Ask natural-language questions about workbook data.
- Dynamically discover available MCP tools.
- Apply a read-only MCP tool allowlist.
- Profile workbooks and discover available sheets.
- Filter records using `query_sheet`.
- Group and aggregate data using `aggregate_sheet`.
- Sort MCP-returned records by supported subject marks.
- Perform Top-N ranking while preserving ties at the cutoff.
- Check answer completeness and provide fallback output when the LLM omits returned records.
- Display timing information for LLM inference and MCP execution.

## Architecture

```text
User question
     |
     v
Granite 4.1 3B (Ollama)
     |
     | Selects an MCP tool and prepares arguments
     v
Marketplace Excel MCP (xlsx-tools-mcp)
     |
     | Returns structured workbook results
     v
Python application
     |
     | Sorts MCP-returned records for ranking requests
     v
Granite 4.1 3B (Ollama)
     |
     v
Final answer
```

For each successfully processed question, the application uses two Granite inference calls and one MCP tool call:

1. The first model call selects an MCP tool and prepares its arguments.
2. The MCP server executes the selected operation and returns structured results.
3. The second model call generates the final answer using the returned results.

**Data handling:** Workbook retrieval, filtering, and aggregation are performed by the MCP server. Python does not independently open or read the workbook. For ranking requests, Python sorts only the records already returned by MCP.

## Technology Stack

- Python 3.11
- Granite 4.1 3B
- Ollama
- Model Context Protocol (MCP)
- Marketplace Excel MCP: `xlsx-tools-mcp`
- `ollama` Python package
- `mcp` Python package
- `uv` / `uvx` for launching the MCP server

## Repository Structure

```text
ai-powered-excel-assistant-mcp/
├── data/
│   ├── student_data.xlsx
│   └── student_data_cleaned.xlsx
├── excel_agent.py
├── questions.txt
├── requirements.txt
├── .gitignore
└── README.md
```

The project uses synthetic student data for demonstration and testing. The cleaned sample workbook is included in the project. The application configuration also expects `student_data.xlsx`; make sure this workbook is present in the `data/` directory before running the application.

Do not replace the synthetic sample data with real student, employee, customer, or confidential company data when publishing the repository.

## Workbook Requirements

The current application configuration expects:

- **Worksheet:** `Sheet1`
- **Student data range:** `A1:H21` (header plus 20 student records in the original test dataset)
- **Columns:**
  - `USN`
  - `student_name`
  - `student_gender`
  - `science_marks`
  - `maths_marks`
  - `biology_marks`
  - `python_marks`
  - `all_students`

The workbook configuration and data range are currently fixed in `excel_agent.py`. If you use a workbook with a different worksheet, range, or column names, update the corresponding configuration and system prompt.

## Prerequisites

Before running the application, install or configure:

1. Python 3.11
2. [Ollama](https://ollama.com/) installed and running
3. Granite 4.1 3B available locally
4. `uv` installed so that `uvx` can launch the Excel MCP server
5. Both compatible workbook files in the local `data/` directory

Pull the Granite model:

```powershell
ollama pull granite4.1:3b
```

Install `uv` by following the official instructions:

https://docs.astral.sh/uv/

## Installation

Clone the repository:

```powershell
git clone <your-repository-url>
cd ai-powered-excel-assistant-mcp
```

Create and activate a Python virtual environment:

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
```

Upgrade pip and install the Python dependencies:

```powershell
python -m pip install --upgrade pip
pip install -r requirements.txt
```

Verify that both workbook files are present:

```text
data/
├── student_data.xlsx
└── student_data_cleaned.xlsx
```

The application currently expects both files. The cleaned sample workbook is included; add the original synthetic workbook if it is not present in your cloned repository.

## Running the Application

Make sure Ollama is running and the Granite model has been downloaded.

Start the application:

```powershell
python excel_agent.py
```

The application will:

1. Launch the Excel MCP server through `uvx`.
2. Initialize the MCP session.
3. Dynamically discover the available MCP tools.
4. Apply the configured read-only allowlist.
5. Start an interactive question loop.

Type `exit` or `quit` to close the assistant.

## Example Questions

The application was tested with questions from the following categories.

### Basic Workbook Queries

- How many students are there?
- What are the column names in the workbook?

### Conditional Filtering

- Find students who scored above 90 in Python.
- Show students who scored below 80 in Mathematics.
- List students whose Science marks are greater than 85.
- Find male students who scored above 85 in Biology.

### Sorting and Ranking

- Sort students by Mathematics marks from highest to lowest.
- Show the top 3 students in Mathematics.
- Find the top 3 female students based on Python marks.

### Aggregation and Grouping

- Calculate the average Science marks for each gender.
- Calculate the average Python marks for male and female students separately.
- Find the highest Mathematics mark for each gender.
- Group students by gender.

The current implementation supports sorting-column mappings for Mathematics, Science, Biology, and Python. Ranking detection and Top-N parsing depend on the patterns implemented in `excel_agent.py`; not every possible natural-language phrasing is guaranteed to be recognized.

Additional example questions are available in `questions.txt`.

## MCP Tools

The application dynamically discovers tools from the Excel MCP server and applies a read-only allowlist.

The current allowlist contains:

- `list_sheets`
- `profile_sheet`
- `query_sheet`
- `aggregate_sheet`

The MCP server is launched using:

```powershell
uvx --python 3.11 --from xlsx-tools-mcp xlsx-tools-mcp
```

The Excel MCP package is installed and executed through `uvx`; it is not installed through `requirements.txt`.

## Important Implementation Notes

- The application is configured for a specific workbook schema and data range.
- The MCP server performs workbook retrieval, filtering, and aggregation.
- Python sorting operates only on records returned by MCP; it does not independently read the workbook.
- Top-N ranking preserves records tied at the cutoff score.
- The completeness fallback checks whether returned student names appear in the model answer. It is a presence check, not a complete verification of output ordering.
- The ranking candidate retrieval uses a fixed `max_rows=20`, matching the original 20-student test dataset. Adjust this deliberately if the dataset size changes.
- The application is a local command-line prototype and does not currently provide a web interface.

## Privacy and Security

- The included student dataset is synthetic and intended for demonstration.
- Do not commit real student, employee, customer, or company workbooks.
- Do not commit virtual environments, local caches, or logs containing private information.
- Do not expose API keys, passwords, or other secrets in source code or screenshots.
- Review screenshots and terminal output before publishing.
- Check internship and organizational intellectual-property and confidentiality requirements before making the repository public.

## Acknowledgements

This project uses:

- [Ollama](https://ollama.com/)
- [Granite](https://www.ibm.com/granite)
- [Model Context Protocol](https://modelcontextprotocol.io/)
- [xlsx-tools-mcp](https://pypi.org/)

Refer to the respective projects for their documentation and licence terms.

## License

No open-source licence is included yet. Add a licence only after confirming that you have the right to publish and license this internship project.