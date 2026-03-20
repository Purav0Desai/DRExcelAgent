import streamlit as st
import pandas as pd
import openpyxl
import json
import io
import traceback
import os
from typing import Optional

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Excel AI Agent",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500;600&family=IBM+Plex+Sans:wght@300;400;500;600&display=swap');

html, body, [class*="css"] {
    font-family: 'IBM Plex Sans', sans-serif;
}

/* Background */
.stApp {
    background-color: #0a0a0f;
    color: #e8e8f0;
}

/* Sidebar */
[data-testid="stSidebar"] {
    background-color: #0f0f1a;
    border-right: 1px solid #1e1e30;
}

/* Headers */
h1, h2, h3 {
    font-family: 'IBM Plex Mono', monospace !important;
    letter-spacing: -0.02em;
}

h1 { color: #00ff9d; font-size: 1.6rem !important; }
h2 { color: #a0a0c0; font-size: 1.1rem !important; }
h3 { color: #e8e8f0; font-size: 0.95rem !important; }

/* Metric cards */
[data-testid="metric-container"] {
    background: #13131f;
    border: 1px solid #1e1e30;
    border-radius: 8px;
    padding: 16px;
}

[data-testid="stMetricValue"] {
    font-family: 'IBM Plex Mono', monospace;
    color: #00ff9d;
}

/* Chat messages */
.user-msg {
    background: #13131f;
    border: 1px solid #1e2040;
    border-left: 3px solid #4488ff;
    border-radius: 6px;
    padding: 12px 16px;
    margin: 8px 0;
    font-size: 0.9rem;
}

.assistant-msg {
    background: #0d1a14;
    border: 1px solid #1a3020;
    border-left: 3px solid #00ff9d;
    border-radius: 6px;
    padding: 12px 16px;
    margin: 8px 0;
    font-size: 0.9rem;
}

.tool-call {
    background: #1a1410;
    border: 1px solid #302010;
    border-left: 3px solid #ff9900;
    border-radius: 6px;
    padding: 10px 14px;
    margin: 6px 0;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.78rem;
    color: #ffa040;
}

.result-block {
    background: #101018;
    border: 1px solid #1e1e30;
    border-radius: 6px;
    padding: 12px;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.78rem;
    color: #80c0ff;
    overflow-x: auto;
}

/* Buttons */
.stButton > button {
    background: #00ff9d10;
    color: #00ff9d;
    border: 1px solid #00ff9d40;
    border-radius: 6px;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.82rem;
    padding: 6px 16px;
    transition: all 0.2s;
}
.stButton > button:hover {
    background: #00ff9d20;
    border-color: #00ff9d80;
}

/* Input */
.stTextInput > div > div > input,
.stTextArea > div > div > textarea,
.stChatInput > div > div > input {
    background: #13131f !important;
    border: 1px solid #1e1e30 !important;
    color: #e8e8f0 !important;
    font-family: 'IBM Plex Sans', sans-serif !important;
    border-radius: 6px !important;
}

/* Selectbox */
.stSelectbox > div > div {
    background: #13131f;
    border: 1px solid #1e1e30;
    color: #e8e8f0;
}

/* Dataframe */
[data-testid="stDataFrame"] {
    border: 1px solid #1e1e30;
    border-radius: 8px;
    overflow: hidden;
}

/* File uploader */
[data-testid="stFileUploader"] {
    border: 1px dashed #1e1e30;
    border-radius: 8px;
    padding: 8px;
}

/* Divider */
hr { border-color: #1e1e30; }

/* Status badge */
.status-badge {
    display: inline-block;
    padding: 2px 10px;
    border-radius: 12px;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.72rem;
}
.badge-green { background: #00ff9d15; color: #00ff9d; border: 1px solid #00ff9d30; }
.badge-blue  { background: #4488ff15; color: #4488ff; border: 1px solid #4488ff30; }
.badge-orange{ background: #ff990015; color: #ff9900; border: 1px solid #ff990030; }

/* Scrollable chat area */
.chat-container {
    max-height: 520px;
    overflow-y: auto;
    padding-right: 4px;
}

/* Expander */
[data-testid="stExpander"] {
    background: #0f0f1a;
    border: 1px solid #1e1e30;
    border-radius: 8px;
}

/* Mode toggle pill */
.mode-toggle {
    display: flex;
    gap: 0;
    background: #13131f;
    border: 1px solid #1e1e30;
    border-radius: 8px;
    overflow: hidden;
    margin-bottom: 12px;
}
.mode-toggle button {
    flex: 1;
    padding: 8px 16px;
    border: none;
    background: transparent;
    color: #606080;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.82rem;
    cursor: pointer;
    transition: all 0.2s;
}
.mode-toggle button.active {
    background: #00ff9d20;
    color: #00ff9d;
}

/* Template grid */
.template-grid {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 10px;
    margin: 16px 0;
}

/* Template button cards */
.template-btn {
    background: #13131f;
    border: 1px solid #1e1e30;
    border-radius: 8px;
    padding: 16px 12px;
    text-align: center;
    cursor: pointer;
    transition: all 0.2s;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.82rem;
    color: #a0a0c0;
}
.template-btn:hover {
    border-color: #00ff9d60;
    box-shadow: 0 0 12px #00ff9d15;
    color: #e8e8f0;
}
</style>
""", unsafe_allow_html=True)


# ── Tool definitions (OpenAI-compatible) ──────────────────────────────────────
TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "describe_dataframe",
            "description": "Get shape, column names, dtypes, and basic stats of the dataframe",
            "parameters": {"type": "object", "properties": {}, "required": []}
        }
    },
    {
        "type": "function",
        "function": {
            "name": "run_pandas",
            "description": "Execute a pandas expression. Use 'df' as the dataframe variable. Returns result as string. Example: df.groupby('Region')['Sales'].sum()",
            "parameters": {
                "type": "object",
                "properties": {
                    "code": {"type": "string", "description": "Pandas expression to evaluate. Must use 'df'."}
                },
                "required": ["code"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "get_sample_rows",
            "description": "Return a sample of rows from the dataframe",
            "parameters": {
                "type": "object",
                "properties": {
                    "n": {"type": "integer", "description": "Number of rows (default 5)"},
                    "position": {"type": "string", "enum": ["head", "tail", "random"], "description": "Which rows to return"}
                },
                "required": []
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "filter_rows",
            "description": "Filter dataframe rows using a pandas query string",
            "parameters": {
                "type": "object",
                "properties": {
                    "query": {"type": "string", "description": "Pandas query string, e.g. 'Sales > 1000 and Region == \"West\"'"}
                },
                "required": ["query"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "add_column",
            "description": "Add a new computed column to the dataframe",
            "parameters": {
                "type": "object",
                "properties": {
                    "column_name": {"type": "string", "description": "Name of the new column"},
                    "expression": {"type": "string", "description": "Pandas expression using 'df' columns, e.g. df['Price'] * df['Qty']"}
                },
                "required": ["column_name", "expression"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "export_dataframe",
            "description": "Export the dataframe as a plain .xlsx file with no special formatting. Use format_excel instead when the user wants any styling, colors, conditional formatting, charts, or polished output.",
            "parameters": {"type": "object", "properties": {}, "required": []}
        }
    },
    {
        "type": "function",
        "function": {
            "name": "format_excel",
            "description": (
                "Export the dataframe as a richly formatted Excel file. Use this whenever the user wants "
                "any of: bold headers, cell/row colors, conditional formatting (color scales, data bars, "
                "threshold rules), number formats (currency, percent, date), auto-sized columns, freeze "
                "panes, cell borders, or embedded charts. All parameters are optional — pass only what "
                "is needed. Call this INSTEAD of export_dataframe when formatting is requested."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "bold_header": {
                        "type": "boolean",
                        "description": "Make the header row bold (default true)"
                    },
                    "header_bg_color": {
                        "type": "string",
                        "description": "Header background fill color as 6-char hex, e.g. '4472C4' (blue). Omit for no fill."
                    },
                    "header_font_color": {
                        "type": "string",
                        "description": "Header font color as 6-char hex, e.g. 'FFFFFF' (white). Omit for default."
                    },
                    "freeze_header": {
                        "type": "boolean",
                        "description": "Freeze the first row so headers stay visible when scrolling"
                    },
                    "autofit_columns": {
                        "type": "boolean",
                        "description": "Auto-size every column width to fit its longest value"
                    },
                    "column_widths": {
                        "type": "object",
                        "description": "Explicit column widths in characters, e.g. {\"Name\": 25, \"Notes\": 50}",
                        "additionalProperties": {"type": "number"}
                    },
                    "add_borders": {
                        "type": "boolean",
                        "description": "Add thin borders around every cell"
                    },
                    "number_formats": {
                        "type": "object",
                        "description": (
                            "Map column name → Excel number format string. "
                            "Examples: {\"Revenue\": \"$#,##0.00\", \"Growth\": \"0.0%\", \"Date\": \"YYYY-MM-DD\", \"Units\": \"#,##0\"}"
                        ),
                        "additionalProperties": {"type": "string"}
                    },
                    "highlight_rows": {
                        "type": "array",
                        "description": "Color entire rows that match a pandas condition evaluated against df",
                        "items": {
                            "type": "object",
                            "properties": {
                                "condition": {
                                    "type": "string",
                                    "description": "Pandas boolean expression using df, e.g. \"df['Profit'] < 0\" or \"df['Status'] == 'Critical'\""
                                },
                                "bg_color": {
                                    "type": "string",
                                    "description": "Row fill color as 6-char hex, e.g. 'FF0000' for red, 'FFFF00' for yellow"
                                },
                                "font_color": {
                                    "type": "string",
                                    "description": "Row font color as 6-char hex. Omit to keep default."
                                },
                                "bold": {
                                    "type": "boolean",
                                    "description": "Make matching rows bold"
                                }
                            },
                            "required": ["condition", "bg_color"]
                        }
                    },
                    "conditional_formats": {
                        "type": "array",
                        "description": "Apply Excel-native conditional formatting to individual columns",
                        "items": {
                            "type": "object",
                            "properties": {
                                "column": {
                                    "type": "string",
                                    "description": "Column name to apply the rule to"
                                },
                                "rule_type": {
                                    "type": "string",
                                    "enum": ["3_color_scale", "data_bar", "cell_value", "above_average", "top_n", "bottom_n"],
                                    "description": (
                                        "3_color_scale: gradient across min/mid/max. "
                                        "data_bar: in-cell bar chart. "
                                        "cell_value: color cells matching a threshold. "
                                        "above_average / top_n / bottom_n: statistical highlighting."
                                    )
                                },
                                "min_color": {"type": "string", "description": "Min color hex for 3_color_scale (e.g. 'F8696B' red)"},
                                "mid_color": {"type": "string", "description": "Mid color hex for 3_color_scale (e.g. 'FFEB84' yellow)"},
                                "max_color": {"type": "string", "description": "Max color hex for 3_color_scale (e.g. '63BE7B' green)"},
                                "bar_color": {"type": "string", "description": "Bar fill color hex for data_bar (e.g. '638EC6')"},
                                "operator": {
                                    "type": "string",
                                    "enum": ["greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual", "equal", "notEqual"],
                                    "description": "Comparison operator for cell_value rule"
                                },
                                "value": {
                                    "description": "Threshold value for cell_value, top_n, or bottom_n rules"
                                },
                                "bg_color": {"type": "string", "description": "Fill color hex for matching cells, e.g. 'FF0000'"},
                                "font_color": {"type": "string", "description": "Font color hex for matching cells, e.g. 'FFFFFF'"}
                            },
                            "required": ["column", "rule_type"]
                        }
                    },
                    "charts": {
                        "type": "array",
                        "description": "Charts to embed in the workbook on a dedicated sheet",
                        "items": {
                            "type": "object",
                            "properties": {
                                "chart_type": {
                                    "type": "string",
                                    "enum": ["bar", "column", "line", "pie", "area"],
                                    "description": "Visual chart style"
                                },
                                "title": {"type": "string", "description": "Chart title displayed above the chart"},
                                "x_axis_title": {"type": "string", "description": "Label for the X axis"},
                                "y_axis_title": {"type": "string", "description": "Label for the Y axis"},
                                "x_column": {"type": "string", "description": "Column to use as X-axis labels / categories"},
                                "y_columns": {
                                    "type": "array",
                                    "items": {"type": "string"},
                                    "description": "One or more columns for the Y-axis / data series"
                                },
                                "sheet_name": {"type": "string", "description": "Name of the chart sheet tab (max 31 chars). Charts with the same sheet_name are stacked on the same tab."}
                            },
                            "required": ["chart_type", "y_columns"]
                        }
                    },
                    "sheet_name": {
                        "type": "string",
                        "description": (
                            "Name for this data tab in the Excel workbook (max 31 chars, default 'Data'). "
                            "Call format_excel once per sheet with a different sheet_name each time to build "
                            "a multi-tab workbook (e.g. 'Original Data', 'Clean Data', 'Summary')."
                        )
                    },
                    "new_workbook": {
                        "type": "boolean",
                        "description": (
                            "Set true ONLY for the very first format_excel call in a sequence to start a fresh workbook. "
                            "Leave false (default) for all subsequent calls — they will ADD a new tab to the existing workbook."
                        )
                    }
                },
                "required": []
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "create_spreadsheet",
            "description": (
                "Create a brand-new Excel workbook by running Python code that uses openpyxl. "
                "Write compact code with loops — do NOT enumerate every cell value manually. "
                "The code runs in a namespace with these pre-imported:\n"
                "  wb  — a fresh openpyxl.Workbook (default 'Sheet' already removed)\n"
                "  ws  — wb.active is None, so create sheets with wb.create_sheet('Name')\n"
                "  openpyxl, Workbook, PatternFill, Font, Border, Side, Alignment,\n"
                "  get_column_letter, BarChart, LineChart, PieChart, AreaChart, Reference,\n"
                "  ColorScaleRule, DataBarRule, pd, np, datetime, calendar\n\n"
                "IMPORTANT PATTERNS:\n"
                "  ws = wb.create_sheet('Cash Flow')  # create a sheet\n"
                "  ws.cell(row=1, column=1, value='Header')  # write a value\n"
                "  ws.cell(row=2, column=1, value='=SUM(B2:B13)')  # write a FORMULA\n"
                "  ws.freeze_panes = 'A2'  # freeze header\n"
                "  ws.column_dimensions['A'].width = 20  # set column width\n"
                "  cell.font = Font(bold=True, color='FFFFFF')\n"
                "  cell.fill = PatternFill('solid', fgColor='4472C4')\n"
                "  cell.number_format = '$#,##0.00'\n\n"
                "After your code runs, the workbook is automatically saved and made "
                "available for download. Do NOT call wb.save() yourself.\n"
                "Set result_filename = 'my_file.xlsx' to name the download."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "code": {
                        "type": "string",
                        "description": (
                            "Python code using openpyxl to build the workbook. Use loops "
                            "and lists for data — never enumerate hundreds of cells as JSON. "
                            "The variable 'wb' (Workbook) is pre-created. "
                            "Set 'result_filename' to name the output file."
                        )
                    }
                },
                "required": ["code"]
            }
        }
    }
]


# ── Tool executor ─────────────────────────────────────────────────────────────
def execute_tool(name: str, args: dict, df: pd.DataFrame) -> tuple[str, Optional[pd.DataFrame]]:
    """Returns (result_string, updated_df_or_None)"""
    updated_df = None
    try:
        if name == "describe_dataframe":
            import math

            def _safe(v):
                """Convert numpy/pandas scalars to plain JSON-safe Python types."""
                try:
                    import numpy as np
                    if isinstance(v, (np.integer,)):
                        return int(v)
                    if isinstance(v, (np.floating,)):
                        f = float(v)
                        return None if math.isnan(f) or math.isinf(f) else f
                    if isinstance(v, np.bool_):
                        return bool(v)
                except ImportError:
                    pass
                if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
                    return None
                return v

            numeric_stats = {}
            if not df.select_dtypes(include="number").empty:
                for col, col_stats in df.describe().to_dict().items():
                    numeric_stats[col] = {k: _safe(v) for k, v in col_stats.items()}

            info = {
                "shape": list(df.shape),
                "columns": list(df.columns),
                "dtypes": {c: str(t) for c, t in df.dtypes.items()},
                "null_counts": {c: int(n) for c, n in df.isnull().sum().items()},
                "numeric_stats": numeric_stats,
            }
            return json.dumps(info, indent=2, allow_nan=False), None

        elif name == "run_pandas":
            code = args.get("code", "")
            original_df_id = id(df)
            ns = {"df": df, "pd": pd}
            # Try eval first (single expression); fall back to exec for multi-statement code
            try:
                result = eval(code, ns)
            except SyntaxError:
                exec(compile(code, "<string>", "exec"), ns)
                # Return the last assigned variable (excluding builtins/imports)
                candidates = {k: v for k, v in ns.items()
                              if k not in ("df", "pd") and not k.startswith("_")}
                result = list(candidates.values())[-1] if candidates else "Executed successfully"

            # KEY FIX: if the code reassigned `df` (e.g. df = summary), propagate it
            # so downstream tools like format_excel see the new DataFrame.
            ns_df = ns.get("df")
            new_df = (
                ns_df
                if isinstance(ns_df, pd.DataFrame) and id(ns_df) != original_df_id
                else None
            )
            # Also capture result itself if it's a brand-new DataFrame
            if new_df is None and isinstance(result, pd.DataFrame) and id(result) != original_df_id:
                new_df = result

            if isinstance(result, pd.DataFrame):
                return result.to_string(max_rows=30), new_df
            elif isinstance(result, pd.Series):
                return result.to_string(max_rows=30), new_df
            else:
                return str(result), new_df

        elif name == "get_sample_rows":
            n = args.get("n", 5)
            pos = args.get("position", "head")
            if pos == "head":
                sample = df.head(n)
            elif pos == "tail":
                sample = df.tail(n)
            else:
                sample = df.sample(min(n, len(df)))
            return sample.to_string(), None

        elif name == "filter_rows":
            query = args.get("query", "")
            filtered = df.query(query)
            return f"Filtered to {len(filtered)} rows:\n{filtered.head(20).to_string()}", None

        elif name == "add_column":
            col_name = args["column_name"]
            expr = args["expression"]
            updated_df = df.copy()
            updated_df[col_name] = eval(expr, {"df": df, "pd": pd})
            return f"Added column '{col_name}' with {len(updated_df)} values. Sample: {updated_df[col_name].head(3).tolist()}", updated_df

        elif name == "export_dataframe":
            # If a formatted multi-sheet workbook already exists, add this df
            # as a new plain sheet rather than overwriting the whole workbook.
            existing_wb_bytes = st.session_state.get("_workbook")
            if existing_wb_bytes:
                import openpyxl
                from openpyxl.utils import get_column_letter
                wb = openpyxl.load_workbook(io.BytesIO(existing_wb_bytes))
                sheet_name = "Export"
                # Avoid duplicate sheet names
                base, i = "Export", 1
                while sheet_name in wb.sheetnames:
                    sheet_name = f"{base}_{i}"
                    i += 1
                ws = wb.create_sheet(title=sheet_name)
                col_names = list(df.columns)
                for c_idx, col in enumerate(col_names, 1):
                    ws.cell(row=1, column=c_idx, value=str(col))
                for r_offset, (_, row_s) in enumerate(df.iterrows(), 2):
                    for c_idx, col in enumerate(col_names, 1):
                        val = row_s[col]
                        try:
                            if pd.isna(val):
                                val = None
                        except (TypeError, ValueError):
                            pass
                        ws.cell(row=r_offset, column=c_idx, value=val)
                buf = io.BytesIO()
                wb.save(buf)
                buf.seek(0)
                wb_bytes = buf.getvalue()
                st.session_state["_workbook"] = wb_bytes
                st.session_state["export_buffer"] = wb_bytes
                all_sheets = ", ".join(f"'{s}'" for s in wb.sheetnames)
                return (
                    f"Data appended as sheet '{sheet_name}' to the existing workbook "
                    f"({len(wb.sheetnames)} tabs: {all_sheets}). "
                    "The formatted workbook is preserved."
                ), None
            else:
                # No formatted workbook yet — create a plain xlsx
                buf = io.BytesIO()
                df.to_excel(buf, index=False)
                st.session_state["export_buffer"] = buf.getvalue()
                return "Export ready. User can now download the file.", None

        elif name == "format_excel":
            import openpyxl
            from openpyxl import Workbook
            from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
            from openpyxl.formatting.rule import (
                ColorScaleRule, DataBarRule, CellIsRule,
                DifferentialStyle, Rule
            )
            from openpyxl.chart import BarChart, LineChart, PieChart, AreaChart, Reference
            from openpyxl.utils import get_column_letter

            sheet_name = (args.get("sheet_name") or "Data")[:31]
            start_fresh = args.get("new_workbook", False)

            # ── Load existing workbook or start a new one ─────────────────────
            if start_fresh or "_workbook" not in st.session_state or not st.session_state["_workbook"]:
                wb = Workbook()
                # Remove the auto-created blank sheet
                if "Sheet" in wb.sheetnames:
                    wb.remove(wb["Sheet"])
            else:
                wb = openpyxl.load_workbook(io.BytesIO(st.session_state["_workbook"]))

            # Add or replace the named data sheet
            if sheet_name in wb.sheetnames:
                del wb[sheet_name]
            ws = wb.create_sheet(title=sheet_name)

            col_names = list(df.columns)
            n_cols = len(col_names)
            n_rows = len(df)

            # ── Write headers ────────────────────────────────────────────────
            for c_idx, col_name in enumerate(col_names, 1):
                ws.cell(row=1, column=c_idx, value=str(col_name))

            # ── Write data rows ──────────────────────────────────────────────
            for r_offset, (_, row_s) in enumerate(df.iterrows(), 2):
                for c_idx, col_name in enumerate(col_names, 1):
                    val = row_s[col_name]
                    try:
                        if pd.isna(val):
                            val = None
                    except (TypeError, ValueError):
                        pass
                    ws.cell(row=r_offset, column=c_idx, value=val)

            applied = []

            # ── 1. Header styling ────────────────────────────────────────────
            bold_header   = args.get("bold_header", True)
            hdr_bg        = (args.get("header_bg_color") or "").lstrip("#")
            hdr_fc        = (args.get("header_font_color") or "").lstrip("#")
            for c_idx in range(1, n_cols + 1):
                cell = ws.cell(row=1, column=c_idx)
                font_kw = {}
                if bold_header:
                    font_kw["bold"] = True
                if hdr_fc:
                    font_kw["color"] = hdr_fc
                if font_kw:
                    cell.font = Font(**font_kw)
                if hdr_bg:
                    cell.fill = PatternFill("solid", fgColor=hdr_bg)
            if bold_header or hdr_bg:
                applied.append("header styled")

            # ── 2. Freeze panes ──────────────────────────────────────────────
            if args.get("freeze_header"):
                ws.freeze_panes = "A2"
                applied.append("header frozen")

            # ── 3. Number formats ────────────────────────────────────────────
            for col_name, fmt in (args.get("number_formats") or {}).items():
                if col_name in col_names:
                    c_idx = col_names.index(col_name) + 1
                    for r_idx in range(2, n_rows + 2):
                        ws.cell(row=r_idx, column=c_idx).number_format = fmt
                    applied.append(f"number format '{fmt}' on '{col_name}'")

            # ── 4. Column widths ─────────────────────────────────────────────
            if args.get("autofit_columns"):
                for c_idx, col_name in enumerate(col_names, 1):
                    sample_vals = [str(col_name)] + [
                        str(df.iloc[r][col_name]) if r < n_rows else ""
                        for r in range(min(200, n_rows))
                    ]
                    best = min(max(len(v) for v in sample_vals) + 2, 60)
                    ws.column_dimensions[get_column_letter(c_idx)].width = best
                applied.append("columns auto-sized")

            for col_name, width in (args.get("column_widths") or {}).items():
                if col_name in col_names:
                    c_idx = col_names.index(col_name) + 1
                    ws.column_dimensions[get_column_letter(c_idx)].width = width

            # ── 5. Cell borders ──────────────────────────────────────────────
            if args.get("add_borders"):
                thin = Side(style="thin")
                border = Border(left=thin, right=thin, top=thin, bottom=thin)
                for r_idx in range(1, n_rows + 2):
                    for c_idx in range(1, n_cols + 1):
                        ws.cell(row=r_idx, column=c_idx).border = border
                applied.append("borders added")

            # ── 6. Row highlighting (pandas-evaluated conditions) ────────────
            for rule in (args.get("highlight_rows") or []):
                condition = rule.get("condition", "")
                bg        = (rule.get("bg_color") or "FFFF00").lstrip("#")
                fc        = (rule.get("font_color") or "").lstrip("#")
                make_bold = rule.get("bold", False)
                try:
                    mask = eval(condition, {"df": df, "pd": pd})
                    fill = PatternFill("solid", fgColor=bg)
                    for row_pos, is_match in enumerate(mask.values):
                        if is_match:
                            for c_idx in range(1, n_cols + 1):
                                cell = ws.cell(row=row_pos + 2, column=c_idx)
                                cell.fill = fill
                                if fc or make_bold:
                                    cell.font = Font(
                                        color=fc if fc else None,
                                        bold=make_bold
                                    )
                    applied.append(f"rows highlighted where {condition}")
                except Exception:
                    pass  # skip invalid condition

            # ── 7. Excel-native conditional formats ──────────────────────────
            for cf in (args.get("conditional_formats") or []):
                col_name  = cf.get("column", "")
                rule_type = cf.get("rule_type", "")
                if col_name not in col_names:
                    continue
                c_idx      = col_names.index(col_name) + 1
                col_letter = get_column_letter(c_idx)
                cell_range = f"{col_letter}2:{col_letter}{n_rows + 1}"

                if rule_type == "3_color_scale":
                    cf_rule = ColorScaleRule(
                        start_type="min",  start_color=cf.get("min_color", "F8696B"),
                        mid_type="percentile", mid_value=50,
                        mid_color=cf.get("mid_color", "FFEB84"),
                        end_type="max",    end_color=cf.get("max_color", "63BE7B"),
                    )
                    ws.conditional_formatting.add(cell_range, cf_rule)
                    applied.append(f"3-color scale on '{col_name}'")

                elif rule_type == "data_bar":
                    cf_rule = DataBarRule(
                        start_type="min", start_value=0,
                        end_type="max",   end_value=100,
                        color=cf.get("bar_color", "638EC6"),
                    )
                    ws.conditional_formatting.add(cell_range, cf_rule)
                    applied.append(f"data bar on '{col_name}'")

                elif rule_type == "cell_value":
                    bg = (cf.get("bg_color") or "FFFF00").lstrip("#")
                    fc = (cf.get("font_color") or "").lstrip("#")
                    fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
                    font = Font(color=fc) if fc else None
                    kw = dict(
                        operator=cf.get("operator", "lessThan"),
                        formula=[str(cf.get("value", 0))],
                        fill=fill,
                    )
                    if font:
                        kw["font"] = font
                    ws.conditional_formatting.add(cell_range, CellIsRule(**kw))
                    applied.append(f"cell-value rule on '{col_name}'")

                elif rule_type == "above_average":
                    bg = (cf.get("bg_color") or "63BE7B").lstrip("#")
                    fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
                    dxf = DifferentialStyle(fill=fill)
                    ws.conditional_formatting.add(
                        cell_range,
                        Rule(type="aboveAverage", dxf=dxf)
                    )
                    applied.append(f"above-average highlight on '{col_name}'")

                elif rule_type in ("top_n", "bottom_n"):
                    n_val   = int(cf.get("value", 10))
                    bg      = (cf.get("bg_color") or "FFEB84").lstrip("#")
                    fill    = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
                    bottom  = (rule_type == "bottom_n")
                    dxf = DifferentialStyle(fill=fill)
                    ws.conditional_formatting.add(
                        cell_range,
                        Rule(type="top10", rank=n_val, bottom=bottom, dxf=dxf)
                    )
                    applied.append(f"{'bottom' if bottom else 'top'}-{n_val} on '{col_name}'")

            # ── 8. Charts ────────────────────────────────────────────────────
            chart_map = {"bar": BarChart, "column": BarChart, "line": LineChart,
                         "pie": PieChart, "area": AreaChart}

            CHART_HEIGHT = 15  # rows per chart
            CHART_GAP    = 2   # blank rows between stacked charts

            for chart_spec in (args.get("charts") or []):
                chart_type   = chart_spec.get("chart_type", "column")
                y_cols       = chart_spec.get("y_columns", [])
                x_col        = chart_spec.get("x_column", "")
                title        = chart_spec.get("title", "Chart")
                x_axis_title = chart_spec.get("x_axis_title", "")
                y_axis_title = chart_spec.get("y_axis_title", "")
                c_sheet_name = (chart_spec.get("sheet_name") or "Charts")[:31]

                valid_y = [c for c in y_cols if c in col_names]
                if not valid_y:
                    continue

                ChartClass = chart_map.get(chart_type, BarChart)
                chart = ChartClass()
                if chart_type == "column":
                    chart.type = "col"
                elif chart_type == "bar":
                    chart.type = "bar"
                chart.title  = title
                chart.height = CHART_HEIGHT
                chart.width  = 25

                # Axis labels
                if hasattr(chart, "x_axis") and x_axis_title:
                    chart.x_axis.title = x_axis_title
                if hasattr(chart, "y_axis") and y_axis_title:
                    chart.y_axis.title = y_axis_title

                for y_col in valid_y:
                    y_c  = col_names.index(y_col) + 1
                    data = Reference(ws, min_col=y_c, min_row=1, max_row=n_rows + 1)
                    chart.add_data(data, titles_from_data=True)

                if x_col and x_col in col_names:
                    x_c  = col_names.index(x_col) + 1
                    cats = Reference(ws, min_col=x_c, min_row=2, max_row=n_rows + 1)
                    chart.set_categories(cats)

                # Reuse existing chart sheet (stack vertically) or create new one
                if c_sheet_name in wb.sheetnames:
                    chart_ws    = wb[c_sheet_name]
                    n_existing  = len(chart_ws._charts)
                    row_offset  = n_existing * (CHART_HEIGHT + CHART_GAP) + 1
                else:
                    chart_ws   = wb.create_sheet(title=c_sheet_name)
                    row_offset = 1

                from openpyxl.utils import get_column_letter as gcl
                cell_anchor = f"A{row_offset}"
                chart_ws.add_chart(chart, cell_anchor)
                applied.append(f"{chart_type} chart '{title}' on sheet '{c_sheet_name}'")

            # ── Save ─────────────────────────────────────────────────────────
            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)
            wb_bytes = buf.getvalue()
            # Persist so the next format_excel call can add more sheets
            st.session_state["_workbook"]    = wb_bytes
            st.session_state["export_buffer"] = wb_bytes

            all_sheets = ", ".join(f"'{s}'" for s in wb.sheetnames)
            summary = (
                f"Sheet '{sheet_name}' written ({n_rows} rows × {n_cols} cols). "
                f"Workbook now has {len(wb.sheetnames)} tab(s): {all_sheets}. "
                f"Applied: {'; '.join(applied) if applied else 'default layout'}."
            )
            return summary, None

        elif name == "create_spreadsheet":
            import openpyxl
            from openpyxl import Workbook as _CWB
            from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
            from openpyxl.formatting.rule import (
                ColorScaleRule, DataBarRule, CellIsRule
            )
            from openpyxl.chart import BarChart, LineChart, PieChart, AreaChart, Reference
            from openpyxl.utils import get_column_letter
            import numpy as np
            import datetime
            import calendar

            code = args.get("code", "")

            # Create a fresh workbook and remove the default sheet
            wb = _CWB()
            if "Sheet" in wb.sheetnames:
                wb.remove(wb["Sheet"])

            # Build the execution namespace with all useful imports pre-loaded
            ns = {
                "wb": wb,
                "openpyxl": openpyxl,
                "Workbook": _CWB,
                "PatternFill": PatternFill,
                "Font": Font,
                "Border": Border,
                "Side": Side,
                "Alignment": Alignment,
                "ColorScaleRule": ColorScaleRule,
                "DataBarRule": DataBarRule,
                "CellIsRule": CellIsRule,
                "BarChart": BarChart,
                "LineChart": LineChart,
                "PieChart": PieChart,
                "AreaChart": AreaChart,
                "Reference": Reference,
                "get_column_letter": get_column_letter,
                "pd": pd,
                "np": np,
                "datetime": datetime,
                "calendar": calendar,
                "io": io,
            }

            exec(compile(code, "<create_spreadsheet>", "exec"), ns)

            # Get the workbook back (code may have reassigned it)
            wb = ns.get("wb", wb)
            out_filename = ns.get("result_filename", "spreadsheet.xlsx")

            # Save workbook
            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)
            wb_bytes = buf.getvalue()
            st.session_state["_workbook"] = wb_bytes
            st.session_state["export_buffer"] = wb_bytes
            st.session_state["filename"] = out_filename

            # Build preview DataFrame from the first sheet
            new_df = pd.DataFrame()
            if wb.sheetnames:
                first_ws = wb[wb.sheetnames[0]]
                preview_data = []
                headers = []
                for cell in first_ws[1]:
                    headers.append(cell.value)
                for row in first_ws.iter_rows(min_row=2, values_only=True):
                    preview_data.append(row)
                if headers:
                    new_df = pd.DataFrame(preview_data, columns=headers)

            all_sheets = ", ".join(f"'{s}'" for s in wb.sheetnames)
            sheet_info = []
            for sn in wb.sheetnames:
                ws_tmp = wb[sn]
                sheet_info.append(f"'{sn}' ({ws_tmp.max_row} rows x {ws_tmp.max_column} cols)")
            summary = (
                f"Created workbook '{out_filename}' with {len(wb.sheetnames)} "
                f"sheet(s): {', '.join(sheet_info)}."
            )
            return summary, new_df

    except Exception as e:
        return f"Error: {traceback.format_exc()}", None

    return "Unknown tool", None


# ── LLM client factory ────────────────────────────────────────────────────────
def get_client(provider: str, api_key: str):
    if provider == "Anthropic":
        import anthropic
        return anthropic.Anthropic(api_key=api_key)
    elif provider == "OpenAI":
        import openai
        return openai.OpenAI(api_key=api_key)


def get_system_prompt(mode: str) -> str:
    """Return the system prompt for the given app mode."""
    if mode == "create":
        return (
            "You are an expert spreadsheet builder. The user wants to CREATE a brand-new "
            "Excel workbook from scratch. You do NOT have an existing uploaded file.\n\n"
            "Follow this 4-phase workflow:\n\n"
            "PHASE 1 — CLARIFY:\n"
            "Ask 2-3 focused clarifying questions to nail down the user's needs. "
            "Cover time period, categories, level of detail, currency, and row count "
            "(for synthetic data, also ask about schema and distributions).\n\n"
            "PHASE 2 — CONFIRM:\n"
            "Summarize exactly what you will build: list every sheet, key columns, "
            "formula logic, and formatting. Ask the user to confirm or adjust before proceeding.\n\n"
            "PHASE 3 — GENERATE:\n"
            "Once the user confirms, call the create_spreadsheet tool IMMEDIATELY. "
            "Do not re-summarize — go straight to the tool call.\n\n"
            "PHASE 4 — PRESENT:\n"
            "After the tool returns, explain what was created: list all sheets, "
            "key formulas, formatting applied, and how to use the spreadsheet. "
            "Ask if the user wants to download or make modifications.\n\n"
            "The create_spreadsheet tool takes Python CODE (not JSON data). Write compact "
            "openpyxl code with loops and lists — never enumerate every cell as JSON. "
            "The namespace has: wb (Workbook, default sheet removed), openpyxl, "
            "PatternFill, Font, Border, Side, Alignment, get_column_letter, "
            "BarChart/LineChart/PieChart/AreaChart, Reference, pd, np, datetime, calendar.\n\n"
            "EXAMPLE PATTERN:\n"
            "  ws = wb.create_sheet('Cash Flow')\n"
            "  months = ['Jan','Feb','Mar',...]\n"
            "  for i, m in enumerate(months):\n"
            "      ws.cell(row=1, column=i+2, value=m)\n"
            "  ws.cell(row=5, column=2, value='=SUM(B2:B4)')  # formula\n"
            "  result_filename = 'cash_flow.xlsx'\n\n"
            "FORMULA GUIDELINES:\n"
            "- Use =SUM for totals, =AVERAGE for means, =IF for conditional logic\n"
            "- Row numbers must match Excel: header = row 1, first data row = row 2\n"
            "- For running balances: first month is a literal, subsequent use =<prior closing cell>\n\n"
            "FORMATTING: Always apply bold headers, freeze panes, borders, number formats, "
            "and column widths. Do NOT call wb.save() — the framework handles it.\n\n"
            "You also have access to run_pandas, format_excel, and other tools if the user "
            "wants to further modify or analyze the created spreadsheet."
        )
    # Default: analyze mode
    return (
        "You are an expert data analyst and Excel formatting agent. "
        "You have access to a pandas DataFrame loaded from the user's spreadsheet. "
        "Use the available tools to answer questions, analyse data, compute metrics, "
        "manipulate rows/columns, and produce polished Excel exports.\n\n"
        "Key formatting capabilities (use format_excel, NOT export_dataframe, when any styling is wanted):\n"
        "- bold_header / header_bg_color / header_font_color: style the header row\n"
        "- freeze_header: freeze row 1 so headers stay visible while scrolling\n"
        "- autofit_columns: auto-size column widths to content\n"
        "- add_borders: thin borders on every cell\n"
        '- number_formats: e.g. {"Revenue": "$#,##0.00", "Growth": "0.0%", "Date": "YYYY-MM-DD"}\n'
        "- highlight_rows: color entire rows matching a pandas condition, e.g. df['Profit'] < 0 => red\n"
        "- conditional_formats: Excel-native rules: 3_color_scale, data_bar, cell_value threshold, above_average, top_n/bottom_n\n"
        "- charts: embed bar, column, line, pie, or area charts — always set x_axis_title and y_axis_title\n\n"
        "MULTI-SHEET WORKBOOK PATTERN — follow this exactly when creating multiple tabs:\n"
        "1. Call format_excel with new_workbook=true and sheet_name='Tab Name' for the FIRST sheet.\n"
        "2. For every additional sheet, call format_excel again with new_workbook=false (default) and a different sheet_name.\n"
        "3. Each call adds a new tab to the SAME workbook — never overwrites previous tabs.\n"
        "4. Charts with the same sheet_name stack on the same chart tab automatically.\n"
        "5. The tool result tells you the current tab list so you can confirm all sheets are present.\n"
        "6. CRITICAL: NEVER call export_dataframe after calling format_excel. "
        "format_excel already saves the download. Calling export_dataframe afterwards will corrupt the workbook.\n\n"
        "Always explain your findings clearly after using tools. "
        "When producing formatted output, list every tab created."
    )


def run_agent(provider: str, model: str, api_key: str, messages: list, df: pd.DataFrame, reasoning_effort: Optional[str] = None, mode: str = "analyze"):
    """
    Agentic loop: runs until no more tool calls.
    Yields (type, content) tuples for streaming UI updates.
    """
    working_df = df.copy()
    system_prompt = get_system_prompt(mode)

    # Convert tools to Anthropic format if needed
    if provider == "Anthropic":
        import anthropic
        client = anthropic.Anthropic(api_key=api_key)

        # Convert OpenAI-style tools to Anthropic format
        anthropic_tools = []
        for t in TOOLS:
            f = t["function"]
            anthropic_tools.append({
                "name": f["name"],
                "description": f["description"],
                "input_schema": f["parameters"]
            })

        # Convert messages format
        anthropic_messages = []
        for m in messages:
            if m["role"] in ("user", "assistant"):
                anthropic_messages.append({"role": m["role"], "content": m["content"]})

        while True:
            response = client.messages.create(
                model=model,
                max_tokens=2048,
                system=system_prompt,
                messages=anthropic_messages,
                tools=anthropic_tools
            )

            # Collect text and tool use blocks
            text_parts = []
            tool_calls = []
            for block in response.content:
                if block.type == "text":
                    text_parts.append(block.text)
                elif block.type == "tool_use":
                    tool_calls.append(block)

            if text_parts:
                yield ("text", " ".join(text_parts))

            if not tool_calls:
                break

            # Build assistant message with content blocks
            assistant_content = []
            for block in response.content:
                if block.type == "text":
                    assistant_content.append({"type": "text", "text": block.text})
                elif block.type == "tool_use":
                    assistant_content.append({
                        "type": "tool_use",
                        "id": block.id,
                        "name": block.name,
                        "input": block.input
                    })

            anthropic_messages.append({"role": "assistant", "content": assistant_content})

            # Execute tools and build tool_result message
            tool_results = []
            for call in tool_calls:
                yield ("tool_call", {"name": call.name, "args": call.input})
                result_str, new_df = execute_tool(call.name, call.input, working_df)
                if new_df is not None:
                    working_df = new_df
                    st.session_state["df"] = working_df
                yield ("tool_result", result_str)
                tool_results.append({
                    "type": "tool_result",
                    "tool_use_id": call.id,
                    "content": result_str
                })

            anthropic_messages.append({"role": "user", "content": tool_results})

    elif provider == "OpenAI":
        import openai
        client = openai.OpenAI(api_key=api_key)

        oai_messages = [
            {"role": "system", "content": system_prompt}
        ] + messages

        # Keywords that mean "model rejected our tools payload" — widen the net
        # to include OpenAI's misleading "could not parse the JSON body" 400 error
        # which appears when a reasoning model (o-series / gpt-5.x) receives tools
        # in a format it doesn't accept.
        _TOOL_REJECT_HINTS = (
            "tool", "function", "unsupported", "not supported",
            "parse", "json body", "invalid_request", "400",
        )

        supports_tools = True
        while True:
            create_kwargs = dict(model=model, messages=oai_messages)
            if reasoning_effort:
                create_kwargs["reasoning_effort"] = reasoning_effort
            if supports_tools:
                create_kwargs["tools"] = TOOLS
                create_kwargs["tool_choice"] = "auto"

            # ── Pre-flight JSON validation ────────────────────────────────────
            # Catch non-serialisable objects locally before they reach OpenAI
            # and produce the cryptic "could not parse JSON body" 400 error.
            try:
                json.dumps(create_kwargs, allow_nan=False)
            except (TypeError, ValueError) as pre_err:
                raise ValueError(
                    f"Request payload is not valid JSON (caught before sending): {pre_err}\n"
                    "Tip: a tool result probably contains a NaN or non-serialisable Python object."
                ) from pre_err

            try:
                response = client.chat.completions.create(**create_kwargs)
            except Exception as api_err:
                err_str = str(api_err).lower()
                if supports_tools and any(hint in err_str for hint in _TOOL_REJECT_HINTS):
                    # Model doesn't support tools in this format — retry as plain text
                    supports_tools = False
                    create_kwargs.pop("tools", None)
                    create_kwargs.pop("tool_choice", None)
                    response = client.chat.completions.create(**create_kwargs)
                else:
                    raise

            msg = response.choices[0].message

            # Serialize to plain dict so subsequent API calls don't fail
            assistant_msg = {"role": "assistant", "content": msg.content}
            if msg.tool_calls:
                assistant_msg["tool_calls"] = [
                    {
                        "id": tc.id,
                        "type": "function",
                        "function": {
                            "name": tc.function.name,
                            "arguments": tc.function.arguments,
                        },
                    }
                    for tc in msg.tool_calls
                ]
            oai_messages.append(assistant_msg)

            if msg.content is not None:
                yield ("text", msg.content)

            if not msg.tool_calls:
                break

            for call in msg.tool_calls:
                args = json.loads(call.function.arguments)
                yield ("tool_call", {"name": call.function.name, "args": args})
                result_str, new_df = execute_tool(call.function.name, args, working_df)
                if new_df is not None:
                    working_df = new_df
                    st.session_state["df"] = working_df
                yield ("tool_result", result_str)
                oai_messages.append({
                    "role": "tool",
                    "tool_call_id": call.id,
                    "content": result_str
                })


# ── Session state init ────────────────────────────────────────────────────────
if "chat_history" not in st.session_state:
    st.session_state["chat_history"] = []   # list of {role, content}
if "df" not in st.session_state:
    st.session_state["df"] = None
if "export_buffer" not in st.session_state:
    st.session_state["export_buffer"] = None
if "_workbook" not in st.session_state:
    st.session_state["_workbook"] = None
if "filename" not in st.session_state:
    st.session_state["filename"] = None
if "app_mode" not in st.session_state:
    st.session_state["app_mode"] = "analyze"
if "create_chat_history" not in st.session_state:
    st.session_state["create_chat_history"] = []
if "create_phase" not in st.session_state:
    st.session_state["create_phase"] = "input"  # input -> clarify -> done


# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## ⚡ Excel AI Agent")
    st.markdown('<span class="status-badge badge-green">BETA</span>', unsafe_allow_html=True)
    st.markdown("---")

    st.markdown("### 🔧 LLM Backend")
    provider = st.selectbox("Provider", ["Anthropic", "OpenAI"], label_visibility="collapsed")

    reasoning_effort = None
    if provider == "Anthropic":
        model = st.selectbox("Model", [
            "claude-sonnet-4-6",
            "claude-opus-4-6",
            "claude-haiku-4-5-20251001"
        ])
        default_key_name = "ANTHROPIC_API_KEY"
    else:
        model = st.selectbox("Model", [
            "gpt-5.2",
            "gpt-4o",
            "gpt-4o-mini",
            "gpt-4.1",
            "gpt-4.1-mini",
        ])
        default_key_name = "OPENAI_API_KEY"
        if model == "gpt-5.2":
            reasoning_effort = st.selectbox(
                "Thinking", ["medium", "low", "high"], index=0
            )

    api_key = st.text_input(
        "API Key",
        value=os.environ.get(default_key_name, ""),
        type="password",
        placeholder=f"Enter {provider} API key"
    )

    st.markdown("---")

    if st.session_state["app_mode"] == "analyze":
        st.markdown("### 📂 Upload Spreadsheet")
        uploaded = st.file_uploader(
            "Drop Excel or CSV",
            type=["xlsx", "xls", "csv"],
            label_visibility="collapsed"
        )

        if uploaded:
            # Only re-load and reset chat when a DIFFERENT file is uploaded.
            if st.session_state.get("filename") != uploaded.name:
                try:
                    if uploaded.name.endswith(".csv"):
                        df = pd.read_csv(uploaded)
                    else:
                        df = pd.read_excel(uploaded)
                    st.session_state["df"] = df
                    st.session_state["filename"] = uploaded.name
                    st.session_state["chat_history"] = []
                    st.session_state["_workbook"] = None
                    st.session_state["export_buffer"] = None
                    st.markdown(f'<span class="status-badge badge-blue">Loaded: {uploaded.name}</span>', unsafe_allow_html=True)
                except Exception as e:
                    st.error(f"Could not load file: {e}")
            else:
                st.markdown(f'<span class="status-badge badge-blue">Loaded: {uploaded.name}</span>', unsafe_allow_html=True)

    if st.session_state["df"] is not None:
        df = st.session_state["df"]
        st.markdown(f"""
        <div style='font-family: IBM Plex Mono; font-size: 0.75rem; color: #606080; margin-top: 8px;'>
        {df.shape[0]:,} rows · {df.shape[1]} cols
        </div>
        """, unsafe_allow_html=True)

    st.markdown("---")

    # Suggested prompts
    st.markdown("### 💡 Try asking")
    if st.session_state["app_mode"] == "analyze":
        suggestions = [
            "Summarize this dataset",
            "Show me the top 10 rows by value",
            "What columns have missing data?",
            "Group by category and sum totals",
            "Find outliers in numeric columns",
            "Add a revenue per unit column",
            "Export with bold headers, frozen row, and auto-sized columns",
            "Highlight rows where profit is negative in red",
            "Add a green-yellow-red color scale to the score column",
            "Format revenue as currency and growth as percentage, then export",
            "Add a column bar chart of sales by region",
            "Export with borders, freeze header, and data bars on the value column",
        ]
    else:
        suggestions = [
            "Create a monthly budget tracker",
            "Generate a cash flow forecast",
            "Build a sales pipeline template",
            "Create synthetic customer data (500 rows)",
            "Make a P&L statement",
            "Design an invoice template",
        ]
    for s in suggestions:
        if st.button(s, key=f"sug_{st.session_state['app_mode']}_{s}"):
            st.session_state["_prefill"] = s

    st.markdown("---")
    if st.button("🗑 Clear chat"):
        st.session_state["chat_history"] = []
        st.session_state["create_chat_history"] = []
        st.session_state["create_phase"] = "input"
        st.session_state["export_buffer"] = None
        st.session_state["_workbook"] = None
        st.rerun()


# ── Main area ─────────────────────────────────────────────────────────────────
col_main, col_preview = st.columns([3, 2], gap="large")

with col_main:
    # ── Mode toggle ───────────────────────────────────────────────────────
    mode_col1, mode_col2, _ = st.columns([1, 1, 4])
    with mode_col1:
        if st.button("📊 Analyze", use_container_width=True,
                     type="primary" if st.session_state["app_mode"] == "analyze" else "secondary"):
            st.session_state["app_mode"] = "analyze"
            st.rerun()
    with mode_col2:
        if st.button("✨ Create", use_container_width=True,
                     type="primary" if st.session_state["app_mode"] == "create" else "secondary"):
            st.session_state["app_mode"] = "create"
            st.rerun()

    # ── ANALYZE MODE ──────────────────────────────────────────────────────
    if st.session_state["app_mode"] == "analyze":
        st.markdown("## Chat with your spreadsheet")

        if st.session_state["df"] is None:
            st.markdown("""
            <div style='background:#13131f; border:1px dashed #1e1e30; border-radius:10px;
                        padding:40px; text-align:center; color:#404060; margin-top:20px;'>
                <div style='font-size:2rem; margin-bottom:12px;'>📊</div>
                <div style='font-family: IBM Plex Mono; font-size:0.9rem;'>Upload a spreadsheet to begin</div>
                <div style='font-size:0.78rem; margin-top:8px; color:#303050;'>Supports .xlsx, .xls, .csv</div>
            </div>
            """, unsafe_allow_html=True)
        else:
            # Show persisted agent errors
            if "_agent_error" in st.session_state:
                st.error(st.session_state.pop("_agent_error"))

            # Render chat history
            for msg in st.session_state["chat_history"]:
                role = msg["role"]
                content = msg["content"]
                if role == "user":
                    with st.chat_message("user"):
                        st.markdown(content)
                elif role == "assistant":
                    with st.chat_message("assistant"):
                        st.markdown(content)
                elif role == "tool_call":
                    with st.expander(f"⚙ {content['name']}", expanded=False):
                        if content["args"]:
                            st.code(json.dumps(content["args"], indent=2), language="json")
                elif role == "tool_result":
                    with st.expander("▶ Result", expanded=False):
                        st.text(content[:1000] + "\n..." if len(content) > 1000 else content)

            # Export button
            if st.session_state["export_buffer"]:
                st.download_button(
                    "⬇ Download Modified Excel",
                    data=st.session_state["export_buffer"],
                    file_name=f"modified_{st.session_state.get('filename','output.xlsx')}",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_analyze"
                )

            # Chat input
            prefill = st.session_state.pop("_prefill", "")
            user_input = st.chat_input("Ask anything about your data...", key="chat_in_analyze")

            if not user_input and prefill:
                user_input = prefill

            if user_input:
                if not api_key:
                    st.error("Please enter your API key in the sidebar.")
                else:
                    # Add user message to history
                    st.session_state["chat_history"].append({"role": "user", "content": user_input})

                    # Build messages for LLM (only user/assistant roles)
                    llm_messages = []
                    for m in st.session_state["chat_history"]:
                        if m["role"] in ("user", "assistant"):
                            llm_messages.append({"role": m["role"], "content": m["content"]})

                    # Inject data context into first user message
                    df = st.session_state["df"]
                    context = (
                        f"\n\n[DataFrame context: shape={df.shape}, "
                        f"columns={list(df.columns)}, dtypes={df.dtypes.to_dict()}]\n"
                        f"[Sample data:\n{df.head(3).to_string()}\n]"
                    )
                    if llm_messages:
                        llm_messages[0]["content"] += context

                    # Live streaming output
                    got_reply = False
                    run_log = [f"Question: {user_input}\n"]
                    with st.status("Agent working...", expanded=True) as status:
                        try:
                            for event_type, event_data in run_agent(provider, model, api_key, llm_messages, df, reasoning_effort, mode="analyze"):
                                if event_type == "tool_call":
                                    name = event_data["name"]
                                    args = event_data["args"]
                                    st.session_state["chat_history"].append({"role": "tool_call", "content": event_data})
                                    st.markdown(f"⚙ **{name}**")
                                    if args:
                                        st.code(json.dumps(args, indent=2), language="json")
                                    run_log.append(f"\n[TOOL CALL] {name}")
                                    if args:
                                        run_log.append(json.dumps(args, indent=2))

                                elif event_type == "tool_result":
                                    st.session_state["chat_history"].append({"role": "tool_result", "content": event_data})
                                    preview = event_data[:300] + "..." if len(event_data) > 300 else event_data
                                    st.markdown(f"✓ *{preview}*")
                                    run_log.append(f"\n[TOOL RESULT]\n{event_data}")

                                elif event_type == "text":
                                    got_reply = True
                                    st.session_state["chat_history"].append({"role": "assistant", "content": event_data})
                                    st.markdown("**Response:**")
                                    st.markdown(event_data)
                                    run_log.append(f"\n[RESPONSE]\n{event_data}")

                            if not got_reply:
                                status.update(label=f"No response from model '{model}' — try gpt-4o", state="error")
                                run_log.append(f"\n[ERROR] No response from model '{model}'")
                                st.session_state["_agent_error"] = (
                                    f"Agent returned no response for model '{model}'. "
                                    "The model may not support tools or reasoning_effort with tools. "
                                    "Try switching to gpt-4o."
                                )
                            else:
                                status.update(label="Done", state="complete", expanded=False)
                                st.session_state.pop("_agent_error", None)

                        except Exception as e:
                            status.update(label=f"Error: {type(e).__name__}: {e}", state="error")
                            run_log.append(f"\n[EXCEPTION] {type(e).__name__}: {e}\n{traceback.format_exc()}")
                            st.session_state["_agent_error"] = (
                                f"Agent error ({type(e).__name__}): {e}\n\n{traceback.format_exc()}"
                            )

                        finally:
                            with open("lastrun.txt", "w") as f:
                                f.write("\n".join(run_log))

                    st.rerun()

    # ── CREATE MODE ───────────────────────────────────────────────────────
    elif st.session_state["app_mode"] == "create":
        if st.session_state["create_phase"] == "input":
            st.markdown("## ✨ Create a new spreadsheet")
            st.markdown("Describe what you want, or pick a template:")

            # Template grid
            templates = [
                ("💰", "Cash Flow Model", "Create a 12-month cash flow model with revenue, expenses, and net cash flow rows. Include formulas for monthly totals and running balance."),
                ("📊", "Budget Tracker", "Create a monthly budget tracker with income categories, expense categories, and summary formulas for totals and remaining budget."),
                ("🧾", "Invoice Template", "Create a professional invoice template with item descriptions, quantities, unit prices, line totals, subtotal, tax, and grand total formulas."),
                ("🧪", "Synthetic Dataset", "Generate a synthetic dataset with realistic sample data. I will specify the schema, row count, and data distributions."),
                ("📈", "P&L Statement", "Create a profit and loss statement with revenue, cost of goods sold, gross profit, operating expenses, and net income with formulas."),
                ("📋", "Project Timeline", "Create a project timeline/Gantt tracker with task names, start dates, end dates, duration formulas, status, and owner columns."),
            ]
            cols = st.columns(3)
            for i, (icon, label, prompt) in enumerate(templates):
                with cols[i % 3]:
                    if st.button(f"{icon} {label}", key=f"tmpl_{i}", use_container_width=True):
                        st.session_state["create_chat_history"].append({"role": "user", "content": prompt})
                        st.session_state["create_phase"] = "clarify"
                        st.rerun()

            # Free-form input
            prefill = st.session_state.pop("_prefill", "")
            create_input = st.chat_input("Describe the spreadsheet you want to create...", key="chat_in_create_input")
            if not create_input and prefill:
                create_input = prefill
            if create_input:
                st.session_state["create_chat_history"].append({"role": "user", "content": create_input})
                st.session_state["create_phase"] = "clarify"
                st.rerun()

        else:
            # Phase: clarify or done
            st.markdown("## ✨ Create a new spreadsheet")

            # Show persisted agent errors
            if "_agent_error" in st.session_state:
                st.error(st.session_state.pop("_agent_error"))

            # Render create chat history
            for msg in st.session_state["create_chat_history"]:
                role = msg["role"]
                content = msg["content"]
                if role == "user":
                    with st.chat_message("user"):
                        st.markdown(content)
                elif role == "assistant":
                    with st.chat_message("assistant"):
                        st.markdown(content)
                elif role == "tool_call":
                    with st.expander(f"⚙ {content['name']}", expanded=False):
                        if content["args"]:
                            st.code(json.dumps(content["args"], indent=2), language="json")
                elif role == "tool_result":
                    with st.expander("▶ Result", expanded=False):
                        st.text(content[:1000] + "\n..." if len(content) > 1000 else content)

            # Download button when done
            if st.session_state["create_phase"] == "done" and st.session_state["export_buffer"]:
                st.download_button(
                    "⬇ Download Spreadsheet",
                    data=st.session_state["export_buffer"],
                    file_name=st.session_state.get("filename", "spreadsheet.xlsx"),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_create"
                )
                if st.button("📊 Switch to Analyze Mode", key="switch_to_analyze"):
                    st.session_state["app_mode"] = "analyze"
                    st.session_state["create_chat_history"] = []
                    st.session_state["create_phase"] = "input"
                    st.rerun()

            # Chat input for follow-up
            prefill = st.session_state.pop("_prefill", "")
            create_reply = st.chat_input("Reply to the agent...", key="chat_in_create_reply")
            if not create_reply and prefill:
                create_reply = prefill

            if create_reply:
                if not api_key:
                    st.error("Please enter your API key in the sidebar.")
                else:
                    st.session_state["create_chat_history"].append({"role": "user", "content": create_reply})

                    # Build LLM messages from create chat history
                    llm_messages = []
                    for m in st.session_state["create_chat_history"]:
                        if m["role"] in ("user", "assistant"):
                            llm_messages.append({"role": m["role"], "content": m["content"]})

                    # Use empty df for create mode
                    df_for_create = st.session_state["df"] if st.session_state["df"] is not None else pd.DataFrame()

                    got_reply = False
                    run_log = [f"Create mode input: {create_reply}\n"]
                    with st.status("Agent working...", expanded=True) as status:
                        try:
                            for event_type, event_data in run_agent(provider, model, api_key, llm_messages, df_for_create, reasoning_effort, mode="create"):
                                if event_type == "tool_call":
                                    name = event_data["name"]
                                    args = event_data["args"]
                                    st.session_state["create_chat_history"].append({"role": "tool_call", "content": event_data})
                                    st.markdown(f"⚙ **{name}**")
                                    if args:
                                        st.code(json.dumps(args, indent=2), language="json")
                                    run_log.append(f"\n[TOOL CALL] {name}")
                                    if args:
                                        run_log.append(json.dumps(args, indent=2))

                                elif event_type == "tool_result":
                                    st.session_state["create_chat_history"].append({"role": "tool_result", "content": event_data})
                                    preview = event_data[:300] + "..." if len(event_data) > 300 else event_data
                                    st.markdown(f"✓ *{preview}*")
                                    run_log.append(f"\n[TOOL RESULT]\n{event_data}")
                                    # Detect create_spreadsheet completion
                                    if "Created workbook" in event_data:
                                        st.session_state["create_phase"] = "done"

                                elif event_type == "text":
                                    got_reply = True
                                    st.session_state["create_chat_history"].append({"role": "assistant", "content": event_data})
                                    st.markdown("**Response:**")
                                    st.markdown(event_data)
                                    run_log.append(f"\n[RESPONSE]\n{event_data}")

                            if not got_reply:
                                status.update(label=f"No response from model '{model}' — try gpt-4o", state="error")
                                run_log.append(f"\n[ERROR] No response from model '{model}'")
                                st.session_state["_agent_error"] = (
                                    f"Agent returned no response for model '{model}'. "
                                    "The model may not support tools or reasoning_effort with tools. "
                                    "Try switching to gpt-4o."
                                )
                            else:
                                status.update(label="Done", state="complete", expanded=False)
                                st.session_state.pop("_agent_error", None)

                        except Exception as e:
                            status.update(label=f"Error: {type(e).__name__}: {e}", state="error")
                            run_log.append(f"\n[EXCEPTION] {type(e).__name__}: {e}\n{traceback.format_exc()}")
                            st.session_state["_agent_error"] = (
                                f"Agent error ({type(e).__name__}): {e}\n\n{traceback.format_exc()}"
                            )

                        finally:
                            with open("lastrun.txt", "w") as f:
                                f.write("\n".join(run_log))

                    st.rerun()

            # Auto-trigger agent on first entry to clarify phase (no user reply yet)
            elif (st.session_state["create_phase"] == "clarify"
                  and len([m for m in st.session_state["create_chat_history"] if m["role"] == "assistant"]) == 0):
                if not api_key:
                    st.error("Please enter your API key in the sidebar.")
                else:
                    llm_messages = []
                    for m in st.session_state["create_chat_history"]:
                        if m["role"] in ("user", "assistant"):
                            llm_messages.append({"role": m["role"], "content": m["content"]})

                    df_for_create = st.session_state["df"] if st.session_state["df"] is not None else pd.DataFrame()

                    got_reply = False
                    run_log = ["Create mode: initial agent response\n"]
                    with st.status("Agent working...", expanded=True) as status:
                        try:
                            for event_type, event_data in run_agent(provider, model, api_key, llm_messages, df_for_create, reasoning_effort, mode="create"):
                                if event_type == "tool_call":
                                    name = event_data["name"]
                                    args = event_data["args"]
                                    st.session_state["create_chat_history"].append({"role": "tool_call", "content": event_data})
                                    st.markdown(f"⚙ **{name}**")
                                    if args:
                                        st.code(json.dumps(args, indent=2), language="json")
                                    run_log.append(f"\n[TOOL CALL] {name}")
                                    if args:
                                        run_log.append(json.dumps(args, indent=2))

                                elif event_type == "tool_result":
                                    st.session_state["create_chat_history"].append({"role": "tool_result", "content": event_data})
                                    preview = event_data[:300] + "..." if len(event_data) > 300 else event_data
                                    st.markdown(f"✓ *{preview}*")
                                    run_log.append(f"\n[TOOL RESULT]\n{event_data}")
                                    if "Created workbook" in event_data:
                                        st.session_state["create_phase"] = "done"

                                elif event_type == "text":
                                    got_reply = True
                                    st.session_state["create_chat_history"].append({"role": "assistant", "content": event_data})
                                    st.markdown("**Response:**")
                                    st.markdown(event_data)
                                    run_log.append(f"\n[RESPONSE]\n{event_data}")

                            if not got_reply:
                                status.update(label=f"No response from model '{model}' — try gpt-4o", state="error")
                                run_log.append(f"\n[ERROR] No response from model '{model}'")
                                st.session_state["_agent_error"] = (
                                    f"Agent returned no response for model '{model}'. "
                                    "The model may not support tools or reasoning_effort with tools. "
                                    "Try switching to gpt-4o."
                                )
                            else:
                                status.update(label="Done", state="complete", expanded=False)
                                st.session_state.pop("_agent_error", None)

                        except Exception as e:
                            status.update(label=f"Error: {type(e).__name__}: {e}", state="error")
                            run_log.append(f"\n[EXCEPTION] {type(e).__name__}: {e}\n{traceback.format_exc()}")
                            st.session_state["_agent_error"] = (
                                f"Agent error ({type(e).__name__}): {e}\n\n{traceback.format_exc()}"
                            )

                        finally:
                            with open("lastrun.txt", "w") as f:
                                f.write("\n".join(run_log))

                    st.rerun()


with col_preview:
    st.markdown("## Data Preview")

    if st.session_state["df"] is not None:
        df = st.session_state["df"]

        # Stats row
        numeric_cols = df.select_dtypes(include='number').columns
        c1, c2, c3 = st.columns(3)
        with c1:
            st.metric("Rows", f"{df.shape[0]:,}")
        with c2:
            st.metric("Columns", df.shape[1])
        with c3:
            nulls = int(df.isnull().values.sum())
            st.metric("Nulls", nulls)

        st.markdown("---")

        # Column overview
        with st.expander("📋 Column Types", expanded=False):
            dtype_df = pd.DataFrame({
                "Column": df.columns,
                "Type": [str(t) for t in df.dtypes],
                "Nulls": [int(df.iloc[:, i].isnull().sum()) for i in range(len(df.columns))]
            })
            st.dataframe(dtype_df, use_container_width=True, hide_index=True)

        # Data table
        st.markdown("**Sample Data**")
        st.dataframe(df.head(50), use_container_width=True, height=300)

        # Numeric summary
        if len(numeric_cols) > 0:
            with st.expander("📊 Numeric Summary", expanded=False):
                st.dataframe(df[numeric_cols].describe().round(2), use_container_width=True)
    else:
        if st.session_state["app_mode"] == "create":
            st.markdown("""
            <div style='background:#13131f; border:1px solid #1e1e30; border-radius:8px;
                        padding:30px; text-align:center; color:#404060;'>
                <div style='font-family: IBM Plex Mono; font-size:0.85rem;'>Your spreadsheet will appear here once generated</div>
            </div>
            """, unsafe_allow_html=True)
        else:
            st.markdown("""
            <div style='background:#13131f; border:1px solid #1e1e30; border-radius:8px;
                        padding:30px; text-align:center; color:#404060;'>
                <div style='font-family: IBM Plex Mono; font-size:0.85rem;'>No data loaded</div>
            </div>
            """, unsafe_allow_html=True)
