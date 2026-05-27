# GST Intelligence MCP — for CA Firms

A plug-and-play **MCP (Model Context Protocol) server** that connects Claude Desktop directly to your GST data files. Once set up, you can ask Claude questions like *"Which vendors have not filed their returns?"* or *"Show me the ITC reconciliation for April"* — and get instant, accurate answers without opening Excel.

---

## What is MCP?

MCP (Model Context Protocol) is an open standard by Anthropic that lets Claude Desktop connect to external tools, files, and data sources. Think of it as giving Claude a direct "plugin" into your data — instead of copy-pasting spreadsheet data into the chat, Claude reads it automatically in the background.

> **This works only in Claude Desktop** (the downloadable app).  
> It does **not** work on claude.ai (the website) or the mobile app.  
> It is available on **both Free and Paid Claude accounts**.

---

## What This MCP Can Answer

Once set up, simply ask Claude in plain English:

| Question Type | Example |
|---|---|
| GSTIN Lookup | *"What is the GSTIN of Efficient Corporates Pvt Ltd?"* |
| ITC Reconciliation | *"Which invoices are in my books but missing from GSTR2A?"* |
| Amount Mismatches | *"Find invoices where the tax amount in my books differs from GSTR2A"* |
| Vendor Compliance | *"Which vendors are not filing their GST returns? Show defaulters."* |
| Duplicate Invoices | *"Are there any double-booked invoices in my Purchase Register?"* |
| Monthly ITC Summary | *"Give me a month-wise ITC summary — available vs booked"* |

---

## Files in This Repository

```
gstin_lookup_mcp.py          ← The MCP server (only file you need to download)
Combined_GSTR2A.xlsx         ← Your GSTR2A data (not included — bring your own)
Combined_Purchase_Register.xlsx  ← Your Purchase Register (not included — bring your own)
```

> The `.xlsx` files are excluded from this repo (they contain client data).  
> You must place **your own** files in the same folder as `gstin_lookup_mcp.py`.

---

## Prerequisites

### 1. Python

This code requires **Python 3.10 or higher**.  
Recommended: **Python 3.12** (tested and verified).

> **Important:** Python 3.9 and below are NOT supported.  
> Python 3.10 / 3.11 / 3.12 are all compatible.

Download Python from: https://www.python.org/downloads/

During installation on Windows, **check the box** that says _"Add Python to PATH"_.

### 2. Required Python Packages

Open a terminal / command prompt and run:

```bash
pip install mcp openpyxl pandas
```

### 3. Claude Desktop

Download from: https://claude.ai/download  
Available for Windows and Mac. Works on Free and Paid accounts.

---

## Setup Instructions

### Step 1 — Download the MCP file

Download `gstin_lookup_mcp.py` from this repository and save it somewhere on your computer.

Example path: `C:\GST-MCP\gstin_lookup_mcp.py`

### Step 2 — Place your Excel files in the same folder

The server expects these two files **in the exact same folder** as the `.py` file:

```
C:\GST-MCP\
    gstin_lookup_mcp.py
    Combined_GSTR2A.xlsx
    Combined_Purchase_Register.xlsx
```

**Column requirements:**

| File | Required Columns |
|---|---|
| `Combined_GSTR2A.xlsx` | `Legal_Name_Of Supplier`, `GSTIN_of_Supplier`, `Inv_CN_DN_Number_Final`, `Total_Tax`, `IGST_Rs`, `CGST_Rs`, `SGST_Rs`, `GSTR_1_5_Filing_Period` |
| `Combined_Purchase_Register.xlsx` | `Supplier Name`, `Vendor_GST_REG`, `Invoice_Number`, `Total_Tax`, `Integrated Tax`, `Central Tax`, `State Tax`, `Month`, `GSTR Filed` |

> If your column names are different, open `gstin_lookup_mcp.py` and update the column names at the top of each function.

### Step 3 — Find your Claude Desktop config file

Open **Claude Desktop**, then:

```
Top-left menu → Claude → Settings → Developer → Edit Config
```

This opens a file called `claude_desktop_config.json`.

**Where this file lives on your computer:**

| Setup | Path |
|---|---|
| Windows (direct installer / .exe) | `C:\Users\<YourName>\AppData\Roaming\Claude\claude_desktop_config.json` |
| Windows (Microsoft Store version) | `C:\Users\<YourName>\AppData\Local\Packages\Claude_pzs8sxrjxfjjc\LocalCache\Roaming\Claude\claude_desktop_config.json` |
| Mac | `~/Library/Application Support/Claude/claude_desktop_config.json` |

> **Tip:** The easiest way to find the correct file is always through  
> **Claude Desktop → Settings → Developer → Edit Config**.  
> It will open the right file regardless of which version you have.

### Step 4 — Edit the config file

Open `claude_desktop_config.json`. You will see existing content (preferences, etc.).

Add the `"mcpServers"` block at the very top, **before** the `"preferences"` key:

```json
{
  "mcpServers": {
    "gstin-lookup": {
      "command": "C:\\Users\\<YourName>\\AppData\\Local\\Programs\\Python\\Python312\\python.exe",
      "args": [
        "C:\\GST-MCP\\gstin_lookup_mcp.py"
      ]
    }
  },
  "preferences": {
    ...existing content stays here...
  }
}
```

**Things to update in the config:**

1. **`command`** — Replace with the actual path to your Python executable.  
   To find it, open a terminal and run:
   ```
   where python        (Windows)
   which python3       (Mac)
   ```
   Copy the full path and replace every `\` with `\\` in the JSON.

2. **`args`** — Replace with the full path to where you saved `gstin_lookup_mcp.py`.  
   Use `\\` instead of `\` in Windows paths.

**Example for Mac:**
```json
{
  "mcpServers": {
    "gstin-lookup": {
      "command": "/usr/bin/python3",
      "args": ["/Users/yourname/GST-MCP/gstin_lookup_mcp.py"]
    }
  }
}
```

> **JSON formatting rules:**
> - No trailing commas after the last item in any `{ }` block
> - All keys and string values must be in double quotes `" "`
> - Use a JSON validator (e.g. jsonlint.com) if Claude Desktop shows an error

### Step 5 — Restart Claude Desktop

Fully quit and reopen Claude Desktop. The MCP server will start automatically.

To verify it's connected:
- Click the **`+`** button at the bottom-left of the chat input
- You should see **`gstin-lookup`** listed as an available tool

---

## First-Run Behaviour (Cache Build)

The first time Claude calls any tool, the server reads both Excel files and builds a fast `.pkl` cache file next to each `.xlsx`. This takes about **10–15 seconds** on first use.

From the second query onwards, every response is near-instant (under 1 second).

> If you update your Excel files, delete the `.pkl` files next to them.  
> The cache will rebuild automatically on the next query.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| Tool not visible in Claude Desktop | Restart Claude Desktop fully (quit from system tray, not just close window) |
| `ModuleNotFoundError: mcp` | Run `pip install mcp openpyxl pandas` in terminal |
| `python` not found | Ensure Python is added to PATH during install, or use the full path in config |
| JSON error in config | Validate your JSON at jsonlint.com — check for missing commas or quotes |
| Slow first response | Normal — cache is building. Subsequent queries are fast |
| Column not found error | Check that your Excel column names match exactly (including spaces and capitalisation) |

---

## Python Version Compatibility

| Python Version | Status |
|---|---|
| 3.12 | Recommended — fully tested |
| 3.11 | Compatible |
| 3.10 | Compatible |
| 3.9 and below | Not supported (uses `list[str]` type hints and `match` syntax) |

---

## Disclaimer

- This tool reads your local Excel files and processes data entirely on your machine.  
  No data is sent to any server other than the Claude API (Anthropic) for the AI response.
- The Excel files are excluded from this repository. You are responsible for your own data.
- Ensure your Excel files follow the column structure described above — the tool will not work with differently named columns without code changes.
- This project is provided as-is for educational and productivity purposes.

---

*Built by Pranav P Tulshyan - in collboration woth Efficient Corporates Technologies Private Limited.*

*Contact: pranavpratiktulshyan@gmail.com*

*Demo of the Tool was shown with ICAI-Pune Branch Collaboration*
