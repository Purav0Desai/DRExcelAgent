# ⚡ Excel AI Agent

A Streamlit app that brings Claude-in-Excel and OpenAI-style spreadsheet analysis to any `.xlsx`, `.xls`, or `.csv` file — using Anthropic or OpenAI as the LLM backend.

---

## Quickstart

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Run the app
```bash
streamlit run app.py
```

### 3. Open in browser
```
http://localhost:8501
```

---

## Features

| Feature | Description |
|---|---|
| **Chat interface** | Ask questions in natural language about your data |
| **Agentic tool loop** | LLM autonomously calls tools, inspects results, chains operations |
| **Pandas execution** | Runs real pandas expressions against your dataframe |
| **Column creation** | Add computed columns via natural language |
| **Row filtering** | Filter by conditions described in plain English |
| **Export** | Download modified Excel files |
| **Multi-provider** | Switch between Anthropic (Claude) and OpenAI (GPT-4o) |

---

## Available Tools (LLM can use these)

| Tool | What it does |
|---|---|
| `describe_dataframe` | Shape, dtypes, null counts, stats |
| `run_pandas` | Execute any pandas expression |
| `get_sample_rows` | Head / tail / random sample |
| `filter_rows` | Pandas query-string filtering |
| `add_column` | Compute and add a new column |
| `export_dataframe` | Prepare file for download |

---

## Swapping LLM Providers

In the sidebar, select **Anthropic** or **OpenAI** and paste your API key. Models available:

**Anthropic:**
- `claude-sonnet-4-20250514` (recommended)
- `claude-opus-4-20250514`
- `claude-haiku-4-5-20251001` (fastest/cheapest)

**OpenAI:**
- `gpt-4o` (recommended)
- `gpt-4o-mini`
- `gpt-4-turbo`

---

## Adding Ollama (local/open source)

To extend this with Ollama, install `litellm` and replace the `run_agent` provider block:

```python
# pip install litellm ollama
import litellm

response = litellm.completion(
    model="ollama/llama3.1",   # or qwen2.5:14b for better tool use
    messages=oai_messages,
    tools=TOOLS,
    tool_choice="auto"
)
```

Best open source models for tool use:
- `ollama pull qwen2.5:14b` — best tool use
- `ollama pull llama3.1:8b` — fast, decent tool use
- `ollama pull deepseek-coder-v2` — best for data/code tasks

---

## Environment Variables (optional)

```bash
export ANTHROPIC_API_KEY="sk-ant-..."
export OPENAI_API_KEY="sk-..."
```

The app will auto-populate the API key field from these env vars.
