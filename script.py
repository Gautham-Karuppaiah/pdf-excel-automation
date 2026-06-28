import os
import shutil
import asyncio
import argparse
import base64
import json
from io import BytesIO

from anthropic import Anthropic
from dotenv import load_dotenv
from pdf2image import convert_from_path
from openpyxl import load_workbook
from mcp.client.stdio import stdio_client, StdioServerParameters
from mcp import ClientSession

load_dotenv()
client = Anthropic(max_retries=0)

MCP = os.path.join(os.path.dirname(os.path.abspath(__file__)), "venv/bin/excel-mcp-server")


def pdf_to_b64(path):
    imgs = convert_from_path(path, dpi=100)
    out = []
    for img in imgs:
        buf = BytesIO()
        img.save(buf, format="PNG")
        out.append(base64.b64encode(buf.getvalue()).decode())
    return out


def read_formatting(path):
    wb = load_workbook(path)
    seen = set()
    lines = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                f = cell.font
                fi = cell.fill
                try:
                    fc = f.color.rgb if f.color and f.color.type == "rgb" else f.color.type
                except Exception:
                    fc = "unknown"
                try:
                    bg = fi.fgColor.rgb if fi.fgColor and fi.fgColor.type == "rgb" else fi.fgColor.type
                except Exception:
                    bg = "none"
                key = (f.name, f.size, f.bold, fc, bg)
                if key not in seen:
                    seen.add(key)
                    lines.append(f"  {cell.coordinate}: font={f.name!r} size={f.size} bold={f.bold} color={fc} bg={bg}")
    wb.close()
    return "\n".join(lines)


def img_block(b64):
    return {"type": "image", "source": {"type": "base64", "media_type": "image/png", "data": b64}}


def get_tools(session_tools):
    return [{"name": t.name, "description": t.description, "input_schema": t.inputSchema} for t in session_tools]


async def call_tools(session, response):
    results = []
    for block in response.content:
        if block.type == "tool_use":
            print(f"  [call] {block.name} {block.input}")
            r = await session.call_tool(block.name, block.input)
            text = "\n".join(c.text for c in r.content if hasattr(c, "text"))
            print(f"  [result] {text[:120]}")
            if block.name == "read_data_from_excel":
                try:
                    data = json.loads(text)
                    cells = data.get("cells", [])
                    rows = {}
                    for c in cells:
                        rn = c["address"][1:]
                        parts = [f"{c['address']}:{c['value']}"]
                        if c.get("type"):
                            parts.append(f"t={c['type']}")
                        fmt = c.get("format") or c.get("style") or c.get("number_format")
                        if fmt:
                            parts.append(f"fmt={fmt}")
                        rows.setdefault(rn, []).append(" ".join(parts))
                    compact = f"sheet={data.get('sheet_name')} range={data.get('range')}\n" + "\n".join(" | ".join(rows[rn]) for rn in sorted(rows, key=lambda x: int(x)))
                except Exception:
                    compact = text
                content = [{"type": "text", "text": compact}]
            else:
                content = text
            results.append({"type": "tool_result", "tool_use_id": block.id, "content": content})
    return results


async def chat(session, messages, tools, max_tokens=4096):
    while True:
        total_chars = sum(len(str(m.get("content", ""))) for m in messages)
        print(f"[send] {len(messages)} messages, ~{total_chars} chars")
        while True:
            try:
                res = client.messages.create(model="claude-haiku-4-5-20251001", max_tokens=max_tokens, tools=tools, messages=messages)
                break
            except Exception as e:
                if "rate_limit" in str(e).lower():
                    print("[rate limit] waiting 60s...")
                    await asyncio.sleep(60)
                else:
                    raise
        u = res.usage
        print(f"[tok] in:{u.input_tokens} out:{u.output_tokens} stop:{res.stop_reason}")
        messages.append({"role": "assistant", "content": res.content})

        for msg in messages:
            if isinstance(msg["content"], list):
                msg["content"] = [b for b in msg["content"] if not (isinstance(b, dict) and b.get("type") == "image")]

        if res.stop_reason == "tool_use" and session is not None:
            messages.append({"role": "user", "content": await call_tools(session, res)})
        else:
            return next((b.text for b in res.content if hasattr(b, "text")), "")


async def run(excel, pdfs, extra=""):
    out = excel.rsplit(".", 1)[0] + "_filled.xlsx"
    shutil.copy2(excel, out)
    out = os.path.abspath(out)

    fmt = read_formatting(excel)
    wb_tmp = load_workbook(excel)
    sheet_names = wb_tmp.sheetnames
    wb_tmp.close()

    images = [b for pdf in pdfs for b in pdf_to_b64(pdf)]
    content = [img_block(b) for b in images]
    content.append({"type": "text", "text": f"pull all data from this pdf — every item, every section. table with columns: section | model | description | qty | unit_price. no tools.{chr(10) + extra if extra else ''}"})
    messages = [{"role": "user", "content": content}]

    print("\nextracting...")
    data_table = await chat(None, messages, [])
    print(f"\n{data_table}\n")

    while True:
        user_input = input("ok? (enter to continue, or correct something): ").strip()
        if not user_input:
            break
        messages.append({"role": "user", "content": user_input})
        data_table = await chat(None, messages, [])
        print(f"\n{data_table}\n")

    async with stdio_client(StdioServerParameters(command=MCP, args=["stdio"])) as (r, w):
        async with ClientSession(r, w) as session:
            await session.initialize()
            tools = get_tools((await session.list_tools()).tools)

            print("\nplanning...")
            messages.append({"role": "user", "content": f"""good. now read the excel and produce a write plan.

excel is at {out}. sheets: {sheet_names}.
call get_workbook_metadata, read_data_from_excel on the relevant sheet(s), and get_merged_cells on each sheet you'll write to. understand the structure fully.

then output a complete plan to fill the excel with the confirmed data above. format — one operation per line:
1,<sheet>,<row>,<count>                          (insert rows)
2,<sheet>,<row>,<col>=<value>,<col>=<value>,...  (write a row, include every column)
3,<sheet>,<cell>,<formula>                       (formula for a single cell)
4,<sheet>,<range>,<style description>            (format a range)

inserts go first. every data row must appear, no skipping. don't reference merged cells. output the plan only.

existing formatting to mimic:
{fmt}"""})

            plan = await chat(session, messages, tools, max_tokens=8096)
            print(f"\n{plan}\n")

            print("\nexecuting...")
            msgs = [{"role": "user", "content": f"""execute this plan exactly. excel is at {out}.

{plan}

inserts first, then writes row by row. don't read any data, don't ask for confirmation, don't write into merged cells."""}]

            reply = await chat(session, msgs, tools, max_tokens=4096)
            print(f"\n{reply}")

    print(f"\nsaved to {out}")


parser = argparse.ArgumentParser()
parser.add_argument("excel")
parser.add_argument("pdfs", nargs="+")
parser.add_argument("-p", "--prompt", default="")
args = parser.parse_args()

asyncio.run(run(args.excel, args.pdfs, args.prompt))
