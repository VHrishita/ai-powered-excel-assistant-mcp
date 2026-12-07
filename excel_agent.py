import asyncio
import json
import os
import re
import time
from pathlib import Path
import ollama
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
ORIGINAL = DATA / "student_data.xlsx"
CLEANED = DATA / "student_data_cleaned.xlsx"
MODEL = "granite4.1:3b"
SHEET = "Sheet1"
STUDENT_RANGE = "A1:H21"
ALLOWED_TOOLS = {
    "list_sheets",
    "profile_sheet",
    "query_sheet",
    "aggregate_sheet",
}
NUM_CTX = 4096
NUM_PREDICT = 180
KEEP_ALIVE = "30m"
def duration(ns):
    return "n/a" if ns is None else f"{ns / 1_000_000_000:.2f}s"
def show_timing(response, wall, label):
    print(f"\n--- {label} ---")
    print(f"[WALL TIME] {wall:.2f}s")
    print(f"[MODEL LOAD] {duration(getattr(response, 'load_duration', None))}")
    print(f"[PROMPT EVAL] {duration(getattr(response, 'prompt_eval_duration', None))}")
    print(f"[TOKEN GENERATION] {duration(getattr(response, 'eval_duration', None))}")
    print(f"[OLLAMA TOTAL] {duration(getattr(response, 'total_duration', None))}")
    print(f"[PROMPT TOKENS] {getattr(response, 'prompt_eval_count', None)}")
    print(f"[OUTPUT TOKENS] {getattr(response, 'eval_count', None)}")
# -------------------- MCP SERVER --------------------
def server_parameters():
    if not ORIGINAL.exists():
        raise FileNotFoundError(f"Missing workbook: {ORIGINAL}")
    if not CLEANED.exists():
        raise FileNotFoundError(f"Missing workbook: {CLEANED}")
    env = os.environ.copy()
    env["XLSX_MCP_FILES"] = f"students={ORIGINAL};cleaned={CLEANED}"
    env["XLSX_MCP_ALLOWED_DIRS"] = str(DATA)
    return StdioServerParameters(
        command="uvx",
        args=["--python", "3.11", "--from", "xlsx-tools-mcp", "xlsx-tools-mcp"],
        env=env,
        cwd=str(ROOT),
    )
async def discover_tools(session):
    response = await session.list_tools()
    discovered = {tool.name: tool for tool in response.tools}

    for required_tool in ("query_sheet", "aggregate_sheet"):
        if required_tool not in discovered:
            raise RuntimeError(f"MCP server did not expose {required_tool}.")

    selected = [
        discovered[name]
        for name in ALLOWED_TOOLS
        if name in discovered
    ]

    ollama_tools = []
    for tool in selected:
        schema = dict(tool.input_schema)
        schema["properties"] = dict(schema.get("properties", {}))

        if "path" in schema["properties"]:
            required = list(schema.get("required", []))
            if "path" not in required:
                required.append("path")
            schema["required"] = required

        ollama_tools.append({
            "type": "function",
            "function": {
                "name": tool.name,
                "description": tool.description or tool.name,
                "parameters": schema,
            },
        })

    return discovered, selected, ollama_tools
def system_prompt():
    return f"""
You are an Excel assistant connected to a real workbook through Marketplace MCP.

Workbook: {CLEANED}
Worksheet: {SHEET}
Columns: USN, student_name, student_gender, science_marks, maths_marks,
biology_marks, python_marks, all_students.

DATA QUALITY:
Use only cell range {STUDENT_RANGE} for student records.
It contains the header and 20 actual students. The AVG summary row and
blank trailing row are outside this range and must not be counted.

GENDER:
The exact student_gender values are F and M.
Interpret female as F and male as M. Never query for literal 'Female' or 'Male'.

TOOL SELECTION:
- aggregate_sheet for averages, totals, counts, minimums and maximums.
- For an overall average across all students, use group_by=["all_students"]
  because all valid student rows have all_students="All".
- For subject averages, use agg with the requested mark column(s) mapped
  to "mean". Do not calculate the averages yourself.
- For counting students, use group_by=["all_students"] and
  agg={{"student_name": "count"}}. The agg dictionary format is
  {{COLUMN_NAME: AGGREGATION_FUNCTION}}; keys must be real workbook columns.
  NEVER use {{"count": "count"}}, because "count" is a function, not a column.
- query_sheet for filtering and returning records.
- For all student records (for a ranking), use filter_query:
  "student_name == student_name" and retrieve all matching rows.
- For female students, use filter_query: "student_gender == 'F'".
- profile_sheet for workbook structure, column names, column types,
  missing values or sample information.
- If the user asks for column names, headers, fields, or schema, ALWAYS
  select profile_sheet. It provides column-level information.
- list_sheets is ONLY for worksheet names and sheet dimensions (row/column
  counts). It does NOT return column names. Never use it to answer a
  column-name or header question.
- For top-N/ranking/sorting requests, use query_sheet to retrieve the
  complete matching candidate set. Set max_rows=20 for this workbook,
  even when the user asks for top 3 or top 5. NEVER set max_rows equal
  to the requested number of winners.
- Preserve any requested gender or other filters in filter_query.
- NEVER add a gender filter unless the user explicitly asks for male/female
  students. An unrestricted "top students" question means all genders.
- Do not infer filters from the requested subject or ranking direction.
- query_sheet has NO sorting parameter. max_rows only limits rows; it does
  not return the top values. Never claim otherwise.
- The answer-generation stage must compare ALL returned candidate records
  by the requested numeric column, then return only the requested N winners.
- If the MCP result says limited=true, do not claim the ranking is complete.

STRICT RULES:
1. Make exactly ONE MCP tool call for each question.
2. Preserve every user-requested filter. Never weaken or remove conditions.
3. If a filter returns zero records, report zero. Do not retry more broadly.
4. Use only actual MCP results. Never invent data.
5. Never use Python, pandas, openpyxl, formulas, or direct file access
   to read the workbook or perform workbook filtering/aggregation.
6. The application may sort records already returned by MCP in memory;
   it must never open the workbook or independently obtain workbook data.
7. If the result is incomplete/limited, disclose that limitation.
8. For averages, report the value returned by aggregate_sheet; do not
   recalculate it yourself.
9. Use the exact workbook path and worksheet supplied by the application.

Answer briefly and clearly. If the MCP result does not support an answer,
say so instead of guessing.
"""
def is_ranking_request(question):
    """Identify requests that compare records rather than only filter them."""
    q = question.casefold()
    terms = (
        "top ", "bottom ", "highest", "lowest", "rank", "ranking",
        "sort ", "sorted", "descending", "ascending", "from highest",
        "from lowest", "greatest", "smallest",
    )
    return any(term in q for term in terms)


def is_top_n_request(question):
    """Identify requests asking for a specific number of top/bottom records."""
    import re
    q = question.casefold()
    words = ("one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten")
    return bool(
        re.search(r"\b(top|bottom)\s+\d+\b", q)
        or re.search(r"\b(top|bottom)\s+(" + "|".join(words) + r")\b", q)
    )

def ensure_complete_ranking_candidates(question, name, arguments):
    """
    Ensure ranking uses all candidates and does not add filters the user
    never requested. This validates MCP arguments only; it never reads or
    processes workbook data.
    """
    args = dict(arguments)
    if not (is_ranking_request(question) and name == "query_sheet"):
        return args

    args["max_rows"] = 20
    question_lower = question.casefold()
    requested_gender = (
        re.search(r"\b(female|women|woman|girls?)\b", question_lower)
        or re.search(r"\b(male|men|man|boys?)\b", question_lower)
    )

    filter_query = str(args.get("filter_query", "")).strip()
    if not requested_gender and "student_gender" in filter_query:
        clauses = re.split(r"\s+and\s+", filter_query, flags=re.IGNORECASE)
        retained = [
            clause for clause in clauses
            if "student_gender" not in clause.casefold()
        ]
        corrected_filter = " and ".join(retained).strip()
        if not corrected_filter:
            corrected_filter = "student_name == student_name"
        print(
            "[FILTER VALIDATION] Removed an unrequested gender condition "
            "from the ranking query."
        )
        args["filter_query"] = corrected_filter

    if not args.get("filter_query"):
        args["filter_query"] = "student_name == student_name"

    print(
        "[RANKING GUARD] max_rows=20; candidate filters checked against "
        "the user's explicit request."
    )
    return args

def requested_sort_column(question):
    """Map the subject named by the user to its workbook marks column."""
    q = question.casefold()
    if re.search(r"\b(math|mathematics)\b", q):
        return "maths_marks"
    if re.search(r"\b(science)\b", q):
        return "science_marks"
    if re.search(r"\b(biology)\b", q):
        return "biology_marks"
    if re.search(r"\b(python|programming)\b", q):
        return "python_marks"
    return None

def requested_sort_direction(question):
    """Return ascending for lowest/bottom requests, descending otherwise."""
    q = question.casefold()
    if any(term in q for term in (
        "lowest to highest", "low to high", "ascending",
        "smallest", "bottom "
    )):
        return "ascending"
    return "descending"


def requested_top_n(question):
    """Return (N, keep_ties) for explicit top/bottom N requests."""
    q = question.casefold()
    words = {
        "one": 1, "two": 2, "three": 3, "four": 4, "five": 5,
        "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
    }
    match = re.search(r"\b(top|bottom)\s+(\d+|one|two|three|four|five|six|seven|eight|nine|ten)\b", q)
    if not match:
        return None
    raw = match.group(2)
    count = int(raw) if raw.isdigit() else words[raw]
    return count, True


def sort_mcp_records(question, output):
    """
    Sort only records already returned by Marketplace MCP.
    Never opens the workbook or retrieves additional data.
    Returns transformed JSON text and metadata for safe answer validation.
    """
    if not is_ranking_request(question):
        return output, None

    try:
        data = json.loads(output)
    except json.JSONDecodeError:
        return output, None

    records = data.get("records") if isinstance(data, dict) else None
    column = requested_sort_column(question)
    if not isinstance(records, list) or not records or not column:
        return output, None

    descending = requested_sort_direction(question) == "descending"

    def numeric_value(record):
        value = record.get(column) if isinstance(record, dict) else None
        try:
            return float(value)
        except (TypeError, ValueError):
            return None

    # Stable sort keeps original MCP order for equal scores.
    valid = [r for r in records if numeric_value(r) is not None]
    missing = [r for r in records if numeric_value(r) is None]
    valid.sort(key=numeric_value, reverse=descending)
    sorted_records = valid + missing

    top_n = requested_top_n(question)
    if top_n:
        count, keep_ties = top_n
        if len(valid) > count:
            cutoff_value = numeric_value(valid[count - 1])
            winners = valid[:count]
            if keep_ties:
                winners.extend(
                    r for r in valid[count:]
                    if numeric_value(r) == cutoff_value
                )
            sorted_records = winners
        else:
            sorted_records = valid

    data["records"] = sorted_records
    transformed = json.dumps(data, ensure_ascii=False)
    meta = {
        "column": column,
        "direction": "descending" if descending else "ascending",
        "candidate_count": len(records),
        "result_count": len(sorted_records),
        "top_n": top_n[0] if top_n else None,
        "expected_names": [
            str(r.get("student_name"))
            for r in sorted_records
            if isinstance(r, dict) and r.get("student_name") is not None
        ],
        "limited": data.get("limited") is True,
    }
    print(
        f"[APPLICATION SORT] Sorted {len(records)} MCP-returned records by "
        f"{column} ({meta['direction']})."
    )
    if top_n:
        print(
            f"[APPLICATION RANKING] Selected top/bottom {top_n[0]} "
            f"positions; ties at the cutoff are preserved "
            f"({len(sorted_records)} result records)."
        )
    return transformed, meta


def contains_expected_ranked_students(answer, sort_meta):
    """Check that Granite included every ranked result supplied to it."""
    if not sort_meta:
        return True
    answer_text = (answer or "").casefold()
    return all(name.casefold() in answer_text
               for name in sort_meta["expected_names"])


def format_sorted_records(sort_meta, mcp_data):
    """Fallback formatter for the already sorted MCP-returned records."""
    records = mcp_data.get("records", [])
    column = sort_meta["column"]
    lines = []
    for index, record in enumerate(records, start=1):
        if isinstance(record, dict):
            lines.append(
                f"{index}. {record.get('student_name', 'Unknown')} "
                f"— {record.get(column)}"
            )
    return "\n".join(lines) if lines else "No matching records were returned."

def prepare_arguments(name, arguments, discovered):
    if name not in ALLOWED_TOOLS or name not in discovered:
        raise ValueError(f"Tool is not permitted or was not discovered: {name}")
    if not isinstance(arguments, dict):
        raise ValueError("Tool arguments must be an object.")
    schema = discovered[name].input_schema
    properties = schema.get("properties", {})
    required = schema.get("required", [])
    args = dict(arguments)
    if "path" in properties:
        args["path"] = str(CLEANED)
    if "sheet" in properties:
        args["sheet"] = SHEET
    if name in {"query_sheet", "aggregate_sheet"} and "cell_range" in properties:
        args["cell_range"] = STUDENT_RANGE

    if name == "aggregate_sheet":
        agg = args.get("agg")
        if isinstance(agg, dict) and agg.get("count") == "count":
            corrected_agg = dict(agg)
            corrected_agg.pop("count")
            corrected_agg.setdefault("student_name", "count")
            args["agg"] = corrected_agg
            print(
                "[ARGUMENT CORRECTION] Replaced malformed "
                "{'count': 'count'} with {'student_name': 'count'}."
            )

    missing = [key for key in required if key not in args]
    unknown = [key for key in args if key not in properties]
    if missing:
        raise ValueError(f"Missing required arguments: {missing}")
    if unknown:
        raise ValueError(f"Unsupported arguments: {unknown}")
    return args

async def execute_mcp(session, name, args):
    print("\n" + "=" * 58)
    print(f"MARKETPLACE MCP TOOL: {name}")
    print(json.dumps(args, indent=2, ensure_ascii=False))

    started = time.perf_counter()
    result = await session.call_tool(name, arguments=args)
    elapsed = time.perf_counter() - started

    output = "\n".join(
        item.text for item in result.content if hasattr(item, "text")
    )
    print(f"\n[MCP EXECUTION TIME] {elapsed:.2f}s")

    if result.is_error:
        raise RuntimeError(output or "MCP tool execution failed.")

    print("[MCP EXECUTION] SUCCESS")
    print("[MCP RESULT]")
    print(output)
    return output, elapsed

def granite_call(messages, tools=None):
    options = {
        "temperature": 0,
        "num_ctx": NUM_CTX,
        "num_predict": NUM_PREDICT,
    }
    kwargs = {
        "model": MODEL,
        "messages": messages,
        "options": options,
        "keep_alive": KEEP_ALIVE,
    }
    if tools is not None:
        kwargs["tools"] = tools

    started = time.perf_counter()
    response = ollama.chat(**kwargs)
    return response, time.perf_counter() - started

def parse_mcp_json(output):
    """Parse JSON text returned by Marketplace MCP; never opens the workbook."""
    try:
        data = json.loads(output)
    except json.JSONDecodeError:
        return None
    return data if isinstance(data, dict) else None

def build_complete_records_answer(question, mcp_data):
    """
    Deterministically format records already returned by MCP.
    This is a completeness guard, not workbook reading/filtering/calculation.
    """
    records = mcp_data.get("records")
    if not isinstance(records, list):
        return None

    if not records:
        return "No matching records were returned by Marketplace MCP."

    q = question.lower()
    mark_column = None
    for subject, column in (
        ("python", "python_marks"),
        ("math", "maths_marks"),
        ("science", "science_marks"),
        ("biology", "biology_marks"),
    ):
        if subject in q:
            mark_column = column
            break
    lines = []
    for index, record in enumerate(records, start=1):
        if not isinstance(record, dict):
            lines.append(f"{index}. {record}")
            continue
        name = record.get("student_name")
        if name is None:
            lines.append(f"{index}. {json.dumps(record, ensure_ascii=False)}")
            continue
        if mark_column and mark_column in record:
            value = record.get(mark_column)
            lines.append(f"- {name} ({mark_column}: {value})")
        else:
            lines.append(f"- {name}")

    return "\n".join(lines)

def contains_every_mcp_student(answer, mcp_data):
    """Check that Granite's answer mentions every student returned by MCP."""
    records = mcp_data.get("records")
    if not isinstance(records, list):
        return True
    answer_text = (answer or "").casefold()
    names = [
        str(record.get("student_name"))
        for record in records
        if isinstance(record, dict) and record.get("student_name") is not None
    ]
    return all(name.casefold() in answer_text for name in names)

async def answer_question(session, discovered, ollama_tools, question):
    started = time.perf_counter()

    messages = [
        {"role": "system", "content": system_prompt()},
        {
            "role": "user",
            "content": (
                f"User question: {question}\n"
                "Select exactly one appropriate MCP tool. "
                "Do not answer from memory. Make one tool call only."
            ),
        },
    ]

    print("\nGRANITE IS SELECTING THE MCP TOOL...")
    selection, selection_wall = granite_call(messages, ollama_tools)
    show_timing(selection, selection_wall, "GRANITE TOOL SELECTION")

    calls = selection.message.tool_calls or []
    if len(calls) != 1:
        print("\nNo single valid MCP tool call was produced.")
        print("No workbook answer has been guessed.")
        return

    call = calls[0]
    name = call.function.name
    print(f"\nGRANITE SELECTED: {name}")

    try:
        args = prepare_arguments(name, call.function.arguments, discovered)
        args = ensure_complete_ranking_candidates(question, name, args)
        output, mcp_wall = await execute_mcp(session, name, args)
        output, sort_meta = sort_mcp_records(question, output)
    except Exception as error:
        print(f"\nMCP REQUEST FAILED: {type(error).__name__}: {error}")
        print("No answer has been guessed.")
        return

    final_messages = [
        {
            "role": "system",
            "content": (
                "You are the answer-generation stage of an Excel AI assistant. "
                "The supplied Marketplace MCP result is the only source of "
                "workbook facts. Do not call tools or use prior knowledge. "
                "Preserve every requested filter. Never invent, skip, merge, "
                "or summarize matching records. "
                "CRITICAL COMPLETENESS RULE FOR RECORD RESULTS: when the MCP "
                "result contains a records array, include EVERY object in that "
                "array in your answer when the user asks which people/items "
                "match. Do not give examples or only the first and last names. "
                "Use the supplied record order. The application has already sorted "
                "records when sorting/ranking was requested; do not reorder "
                "them again. For each matching student, print one separate "
                "bullet containing the exact student_name; include the relevant "
                "mark value when it is present. The number of bullets must equal "
                "the number of objects in the MCP records array. Before answering, "
                "check that you have accounted for every object exactly once. "
                "For aggregate results, report the returned value exactly; "
                "do not recalculate it. For count questions, report the count "
                "returned by MCP. For top-N questions, compare ALL records in the supplied "
                "MCP records array by the requested numeric column, then return "
                "the N requested positions. Include every student tied at the "
                "cutoff score, even if this means more than N names. Never "
                "assume the first N MCP records are the winners. For general sorting, order "
                "every returned record by the requested numeric column and "
                "direction, preserving ties. If limited=true, disclose that the "
                "candidate set is incomplete and do not claim a definitive "
                "ranking. Use a compact numbered list. Do not claim "
                "a person's name from an aggregate value if no matching record "
                "was returned. If the result is limited or insufficient, say so. "
                "Keep the answer concise, but completeness is more important "
                "than brevity."
            ),
        },
        {
            "role": "user",
            "content": (
                f"Original question: {question}\n"
                f"MCP tool used: {name}\n"
                f"Marketplace MCP result:\n{output}\n\n"
                "Answer the original question using only this MCP result. "
                + ("For top-N, rank the complete candidate set and return "
                   "the requested positions, including ties at the cutoff."
                   if is_top_n_request(question) else
                   "For a records array, enumerate every returned record. "
                   "Do not leave out any matching student.")
            ),
        },
    ]

    print("\nGRANITE IS FORMULATING THE ANSWER...")
    final_options = {
        "temperature": 0,
        "num_ctx": NUM_CTX,
        "num_predict": 256,
    }
    final_started = time.perf_counter()
    final = ollama.chat(
        model=MODEL,
        messages=final_messages,
        options=final_options,
        keep_alive=KEEP_ALIVE,
    )
    final_wall = time.perf_counter() - final_started
    show_timing(final, final_wall, "GRANITE FINAL ANSWER")

    granite_answer = (final.message.content or "").strip()
    mcp_data = parse_mcp_json(output)

    print("\n" + "=" * 58)
    print("FINAL ANSWER")
    print("=" * 58)
    if isinstance(mcp_data, dict) and isinstance(mcp_data.get("records"), list):
        if sort_meta:
            if sort_meta["limited"]:
                print("[RANKING WARNING] MCP marked the candidate set as limited; ranking may be incomplete.")
            if not contains_expected_ranked_students(granite_answer, sort_meta):
                print("[SORT COMPLETENESS CHECK] Granite omitted one or more sorted result records.")
                print("[SAFE FALLBACK] Showing the application-sorted MCP records.")
                print(format_sorted_records(sort_meta, mcp_data))
            else:
                print(granite_answer or "No sorted answer was generated.")
        elif not contains_every_mcp_student(granite_answer, mcp_data):
            print("[COMPLETENESS CHECK] Granite omitted one or more MCP records.")
            print("[SAFE FALLBACK] Showing every record returned by Marketplace MCP.")
            print(build_complete_records_answer(question, mcp_data))
        else:
            print(granite_answer or "No final answer was generated.")
    else:
        print(granite_answer or "No final answer was generated.")

    print("\n========== QUESTION PERFORMANCE ==========")
    print(f"[TOTAL QUESTION TIME] {time.perf_counter() - started:.2f}s")
    print("[GRANITE INFERENCE CALLS] 2")
    print("[MCP TOOL CALLS] 1")
    print(f"[MCP EXECUTION TIME] {mcp_wall:.2f}s")
    print("===========================================")

async def main():
    print("=" * 66)
    print("             GRANITE EXCEL AI ASSISTANT")
    print("=" * 66)
    print(f"\nModel: {MODEL}")
    print(f"Workbook: {CLEANED}")
    print(f"Student data range: {STUDENT_RANGE}")
    print("Workbook reads/filters/aggregations use Marketplace MCP; sorting is applied in-memory to MCP-returned records.")

    startup = time.perf_counter()
    async with stdio_client(server_parameters()) as (read, write):
        async with ClientSession(read, write) as session:
            await session.initialize()
            print("\nMarketplace MCP connection: SUCCESSFUL")
            print(f"[MCP STARTUP] {time.perf_counter() - startup:.2f}s")

            discovered, available, tools = await discover_tools(session)
            print("\nDYNAMICALLY DISCOVERED READ-ONLY TOOLS:")
            for tool in available:
                print(f"- {tool.name}")

            print("\nAssistant ready. Type 'exit' to close.")
            while True:
                question = input("\nAsk Excel Assistant: ").strip()
                if question.lower() in {"exit", "quit"}:
                    print("\nClosing assistant.")
                    break
                if not question:
                    continue

                try:
                    await answer_question(session, discovered, tools, question)
                except Exception as error:
                    print(f"\nQUESTION FAILED: {type(error).__name__}: {error}")


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("\nAssistant stopped by user.")