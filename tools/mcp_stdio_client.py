#!/usr/bin/env python3
"""Minimal MCP stdio client to verify docx-merger-mcp end-to-end.

Usage:
    python tools/mcp_stdio_client.py
It launches the MCP server (thin jar + classpath) in --transport stdio,
performs initialize -> initialized -> tools/list -> tools/call(merge/list),
and prints the results.
"""
import json
import os
import subprocess
import sys
import threading
import time
import tempfile
from collections import deque

# 全部可从环境变量覆盖；缺省时自动探测项目根、java 走 PATH
ROOT = os.environ.get("DOCX_MERGER_HOME") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
JAVA = os.environ.get("DOCX_MERGER_JAVA") or "java"
CP_FILE = os.environ.get("DOCX_MERGER_CP") or ""
OUT_PATH = os.path.join(tempfile.gettempdir(), "mcp_merge_out.docx")
THIN_JAR = os.path.join(ROOT, "mcp", "target", "docx-merger-mcp-server.jar")


def build_classpath():
    if not CP_FILE:
        print("[ERROR] 请设置环境变量 DOCX_MERGER_CP（主模块依赖 classpath 文件）")
        sys.exit(1)
    with open(CP_FILE, encoding="utf-8") as f:
        return f.read().strip()


def main():
    cp = build_classpath()
    full_cp = THIN_JAR + ";" + cp
    # Java-direct mode (no bash). 运行环境所需的 DOCX_MERGER_* 由外部环境变量提供。
    env = dict(os.environ)

    proc = subprocess.Popen(
        [JAVA, "-cp", full_cp,
         "com.docxmerger.mcp.DocxMergerMcpApp", "--transport", "stdio"],
        cwd=ROOT,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        env=env,
        text=True,
        bufsize=1,
    )

    out_lines = deque()
    err_lines = deque()
    lock = threading.Lock()
    stop = threading.Event()

    def reader(stream, bucket):
        for line in stream:
            with lock:
                bucket.append(line.rstrip("\n"))
        stop.set()

    t_out = threading.Thread(target=reader, args=(proc.stdout, out_lines), daemon=True)
    t_err = threading.Thread(target=reader, args=(proc.stderr, err_lines), daemon=True)
    t_out.start()
    t_err.start()

    def send(obj):
        proc.stdin.write(json.dumps(obj) + "\n")
        proc.stdin.flush()

    def wait_response(req_id, timeout=120):
        deadline = time.time() + timeout
        while time.time() < deadline:
            with lock:
                ready = [l for l in out_lines if l.strip().startswith("{")]
            for l in ready:
                try:
                    msg = json.loads(l)
                except Exception:
                    continue
                if msg.get("id") == req_id:
                    with lock:
                        out_lines.remove(l)
                    return msg
            time.sleep(0.05)
        return None

    def wait_line_contains(sub, timeout=10):
        deadline = time.time() + timeout
        while time.time() < deadline:
            with lock:
                for l in list(err_lines):
                    if sub in l:
                        return l
            time.sleep(0.05)
        return None

    try:
        # 1) initialize
        send({"jsonrpc": "2.0", "id": 1, "method": "initialize",
              "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                         "clientInfo": {"name": "verify", "version": "1"}}})
        resp = wait_response(1, 20)
        print("[initialize] ->", json.dumps(resp, ensure_ascii=False)[:300] if resp else "TIMEOUT")

        # 2) initialized notification (no response expected)
        send({"jsonrpc": "2.0", "method": "notifications/initialized"})

        # 3) tools/list
        send({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
        resp = wait_response(2, 20)
        tools = []
        if resp and "result" in resp:
            tools = [t["name"] for t in resp["result"].get("tools", [])]
        print("[tools/list] ->", tools)

        # 4) tools/call list_sections on A.docx
        send({"jsonrpc": "2.0", "id": 3, "method": "tools/call",
              "params": {"name": "list_sections",
                         "arguments": {"file": "fixtures/A.docx"}}})
        resp = wait_response(3, 30)
        if resp and "result" in resp:
            txt = resp["result"].get("content", [{}])[0].get("text", "")
            print("[list_sections A.docx] isError=", resp["result"].get("isError"),
                  "len=", len(txt))
            print("    >>>", txt[:400].replace("\n", " | "))
        else:
            print("[list_sections] TIMEOUT/ERR:", resp)

        # 5) tools/call merge_documents: A ch2 -> B after ch1 (sibling)
        out_path = OUT_PATH
        if os.path.exists(out_path):
            os.remove(out_path)
        send({"jsonrpc": "2.0", "id": 4, "method": "tools/call",
              "params": {"name": "merge_documents",
                         "arguments": {"target": "fixtures/B.docx",
                                       "output": out_path,
                                       "rules": "fixtures/A.docx:2->1:sibling"}}})
        resp = wait_response(4, 180)
        if resp and "result" in resp:
            txt = resp["result"].get("content", [{}])[0].get("text", "")
            print("[merge_documents] isError=", resp["result"].get("isError"),
                  "out_len=", len(txt))
            print("    >>>", txt[:400].replace("\n", " | "))
            print("[merge_documents] output exists:", os.path.exists(out_path),
                  "size:", os.path.getsize(out_path) if os.path.exists(out_path) else 0)
        else:
            print("[merge_documents] TIMEOUT/ERR:", resp)

    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()
        # drain a bit of stderr for diagnostics
        print("---- server stderr (last lines) ----")
        with lock:
            for l in list(err_lines)[-15:]:
                print("   ", l)


if __name__ == "__main__":
    main()
