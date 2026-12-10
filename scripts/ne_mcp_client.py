#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Minimal stdlib MCP client for the local NoteExpress MCP server (ne-mcp).

Why this exists: a review needs 20-50 full records, and hand-copying that many
`noteexpress_get_ref` replies into a JSON file is slow and silently corrupts
metadata. This client speaks the same streamable-HTTP MCP endpoint, so a script
can list a folder, fetch every chosen UID and write the raw JSON to disk -- the
builder then consumes the untouched bytes, and only a short digest is read.

Usage:
    python ne_mcp_client.py status
    python ne_mcp_client.py folders
    python ne_mcp_client.py list --category 499 --page-size 500
    python ne_mcp_client.py fetch --uids uids.txt --out ne-review/refs.raw.json \
        --digest ne-review/digest.txt [--dbuid {库UID}]
    python ne_mcp_client.py call noteexpress_get_ref uid=00000000-0000-4000-8000-000000000004

`uids.txt` holds one reference UID per line; blank lines and everything after
`#` are ignored. Exit code is 1 when any UID failed, and the partial result is
still written with a `failed` list -- never silently drop the gaps.

Environment: NE_MCP_URL (default http://127.0.0.1:49527/mcp).
NoteExpress must already be running; this server has no ensure/launch call.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
import urllib.error
import urllib.request

DEFAULT_URL = os.environ.get("NE_MCP_URL", "http://127.0.0.1:49527/mcp")


class MCPError(Exception):
    pass


class MCP:
    """Just enough of the MCP protocol to call tools on ne-mcp."""

    def __init__(self, url: str = DEFAULT_URL, timeout: int = 120):
        self.url = url
        self.timeout = timeout
        self.session = None
        self._id = 0
        self.initialize()

    # -- transport ---------------------------------------------------------
    def _post(self, payload: dict) -> str:
        body = json.dumps(payload).encode("utf-8")
        request = urllib.request.Request(self.url, data=body, method="POST")
        request.add_header("Content-Type", "application/json")
        request.add_header("Accept", "application/json, text/event-stream")
        if self.session:
            request.add_header("Mcp-Session-Id", self.session)
        with urllib.request.urlopen(request, timeout=self.timeout) as response:
            text = response.read().decode("utf-8", "replace")
            session = response.headers.get("Mcp-Session-Id")
            if session:
                self.session = session
        return text

    @staticmethod
    def _reply(text: str):
        text = text.strip()
        if not text:
            return None
        if text.startswith("{"):
            return json.loads(text)
        # SSE framing: the last data: block carrying JSON wins.
        for chunk in reversed(text.split("\n\n")):
            data = "\n".join(
                line[5:].strip() for line in chunk.splitlines() if line.startswith("data:")
            )
            if not data:
                continue
            try:
                return json.loads(data)
            except json.JSONDecodeError:
                continue
        return None

    # -- protocol ----------------------------------------------------------
    def initialize(self) -> None:
        reply = self._reply(self._post({
            "jsonrpc": "2.0",
            "id": 1,
            "method": "initialize",
            "params": {
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": "ne-mcp-client", "version": "1.0"},
            },
        }))
        if not reply or "result" not in reply:
            raise MCPError("initialize failed: %s" % (reply,))
        self._post({"jsonrpc": "2.0", "method": "notifications/initialized", "params": {}})

    def call(self, tool: str, arguments: dict | None = None):
        self._id += 1
        reply = self._reply(self._post({
            "jsonrpc": "2.0",
            "id": 100 + self._id,
            "method": "tools/call",
            "params": {"name": tool, "arguments": arguments or {}},
        }))
        if not reply:
            raise MCPError("empty response from %s" % tool)
        if "error" in reply:
            raise MCPError("%s: %s" % (tool, reply["error"]))
        result = reply.get("result") or {}
        text = "".join(
            part.get("text", "")
            for part in result.get("content") or []
            if part.get("type") == "text"
        )
        if result.get("isError"):
            raise MCPError("%s: %s" % (tool, text[:400]))
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            return {"_raw_text": text}


# -- helpers ---------------------------------------------------------------
def read_uids(path: str) -> list[str]:
    uids: list[str] = []
    with open(path, encoding="utf-8-sig") as handle:
        for line in handle:
            line = line.split("#", 1)[0].strip()
            if line:
                uids.append(line)
    return uids


def write_digest(items: list[dict], path: str, abstract_chars: int = 900) -> None:
    """Compact view to write the prose from: no full records into chat context."""
    with open(path, "w", encoding="utf-8") as handle:
        for index, ref in enumerate(items, 1):
            fields = ref.get("fields") or {}
            handle.write("### [%02d] uid=%s | id=%s\n" % (index, ref.get("uid"), ref.get("id")))
            handle.write("标题: %s\n" % (fields.get("Title") or ""))
            handle.write("作者: %s | 年: %s | 类型: %s\n" % (
                fields.get("Author") or "", fields.get("Year"), ref.get("template")))
            handle.write("来源: %s %s(%s):%s | DOI: %s\n" % (
                fields.get("Journal") or fields.get("Publisher") or "",
                fields.get("Volume") or "", fields.get("Issue") or "",
                fields.get("Pages") or "", fields.get("DOI") or "-"))
            abstract = (fields.get("Abstract") or "").strip()
            handle.write("摘要: %s\n" % (abstract[:abstract_chars] if abstract else "(无摘要)"))
            handle.write("关键词: %s\n\n" % (fields.get("Keywords") or "-"))


# -- commands --------------------------------------------------------------
def cmd_status(args) -> int:
    status = MCP(args.url).call("noteexpress_get_server_status", {})
    library = status.get("current_library") or {}
    print("library: %s" % library.get("title"))
    print("library_id: %s" % library.get("library_id"))
    print("ref_count: %s" % library.get("ref_count"))
    print("path: %s" % library.get("path"))
    return 0


def cmd_folders(args) -> int:
    tree = MCP(args.url).call("noteexpress_list_categories", {}).get("tree") or []

    def walk(nodes, depth=0):
        for node in nodes:
            print("%s[%s] %s (%s)" % ("  " * depth, node.get("id"),
                                      node.get("title"), node.get("ref_count")))
            walk(node.get("children") or [], depth + 1)

    walk(tree)
    return 0


def cmd_list(args) -> int:
    result = MCP(args.url).call("noteexpress_list_refs", {
        "category_id": args.category,
        "page_size": args.page_size,
        "page": args.page,
        "recursive": args.recursive,
        "summary_mode": True,
        "order_by": args.order_by,
        "order": args.order,
    })
    for item in result.get("items") or []:
        print("%s\t%s\t%s\t%s" % (item.get("uid"), item.get("id"),
                                  item.get("year") or "", item.get("title") or ""))
    print("-- total=%s shown=%s" % (result.get("total"), len(result.get("items") or [])),
          file=sys.stderr)
    return 0


def cmd_fetch(args) -> int:
    client = MCP(args.url)
    status = client.call("noteexpress_get_server_status", {})
    library = status.get("current_library") or {}
    # get_ref does not return the library GUID; take it from server status so the
    # builder writes a usable <Extra><DBUID> even without --dbuid.
    dbuid = (args.dbuid or library.get("library_id") or "").strip()
    uids = read_uids(args.uids)
    items: list[dict] = []
    failed: list[dict] = []
    for index, uid in enumerate(uids, 1):
        try:
            ref = client.call("noteexpress_get_ref", {"uid": uid, "main_fields_only": False})
            if isinstance(ref, dict) and dbuid and not ref.get("dbuid"):
                ref["dbuid"] = dbuid
            items.append(ref)
            title = ((ref.get("fields") or {}).get("Title") or "")[:44]
            print("[%02d/%02d] ok   %s" % (index, len(uids), title))
        except (MCPError, OSError, urllib.error.URLError) as exc:
            failed.append({"uid": uid, "error": str(exc)[:300]})
            print("[%02d/%02d] FAIL %s %s" % (index, len(uids), uid, str(exc)[:120]))

    raw = {
        "provider": "ne-mcp",
        "library": {"id": dbuid, "title": library.get("title"),
                    "path": library.get("path")},
        "fetched_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "requested": len(uids),
        "items": items,
        "failed": failed,
    }
    directory = os.path.dirname(os.path.abspath(args.out))
    if directory:
        os.makedirs(directory, exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as handle:
        json.dump(raw, handle, ensure_ascii=False, indent=1)
    if args.digest:
        write_digest(items, args.digest, args.abstract_chars)
    print("wrote %s (%d items, %d failed)" % (args.out, len(items), len(failed)))
    if args.digest:
        print("wrote %s" % args.digest)
    return 1 if failed else 0


def cmd_call(args) -> int:
    arguments = {}
    for pair in args.argument:
        if "=" not in pair:
            raise SystemExit("argument %r must be key=value" % pair)
        key, value = pair.split("=", 1)
        arguments[key] = value
    print(json.dumps(MCP(args.url).call(args.tool, arguments), ensure_ascii=False, indent=1))
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Minimal ne-mcp client (stdlib only)")
    parser.add_argument("--url", default=DEFAULT_URL, help="MCP endpoint")
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("status", help="active library and server state").set_defaults(func=cmd_status)
    sub.add_parser("folders", help="reference folder tree").set_defaults(func=cmd_folders)

    listing = sub.add_parser("list", help="page a folder (summary rows)")
    listing.add_argument("--category", type=int, default=-3)
    listing.add_argument("--page", type=int, default=1)
    listing.add_argument("--page-size", dest="page_size", type=int, default=500)
    listing.add_argument("--recursive", action="store_true")
    listing.add_argument("--order-by", dest="order_by", default="modified")
    listing.add_argument("--order", default="desc")
    listing.set_defaults(func=cmd_list)

    fetch = sub.add_parser("fetch", help="get_ref every UID into refs.raw.json + digest")
    fetch.add_argument("--uids", required=True, help="text file, one UID per line")
    fetch.add_argument("--out", required=True, help="raw JSON path (feeds build_ne_docx --refs)")
    fetch.add_argument("--digest", default="", help="optional compact digest path")
    fetch.add_argument("--abstract-chars", dest="abstract_chars", type=int, default=900)
    fetch.add_argument("--dbuid", default="",
                       help="override library DBUID (default: current library from server status)")
    fetch.set_defaults(func=cmd_fetch)

    call = sub.add_parser("call", help="call any ne-mcp tool: call <tool> key=value ...")
    call.add_argument("tool")
    call.add_argument("argument", nargs="*")
    call.set_defaults(func=cmd_call)

    args = parser.parse_args()
    try:
        return args.func(args)
    except MCPError as exc:
        print("ERROR: %s" % exc, file=sys.stderr)
        print("NoteExpress must be running and the MCP endpoint reachable.", file=sys.stderr)
        return 2
    except urllib.error.URLError as exc:
        print("ERROR: cannot reach %s (%s)" % (args.url, exc), file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
