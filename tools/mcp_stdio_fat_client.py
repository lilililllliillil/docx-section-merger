#!/usr/bin/env python3
"""Verify the FAT jar (java -jar) end-to-end over stdio, including a real merge."""
import json
import os
import subprocess
import sys
import threading
import time
import tempfile
from collections import deque

ROOT = os.environ.get("DOCX_MERGER_HOME") or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
JAVA = os.environ.get("DOCX_MERGER_JAVA") or "java"
FAT_JAR = os.path.join(ROOT, "mcp", "target", "docx-merger-mcp-server.jar")
OUT_PATH = os.path.join(tempfile.gettempdir(), "mcp_fat_merge_out.docx")


def main():
    # 运行环境所需的 DOCX_MERGER_*（JAVA/REPO/CP/CLASSES）由外部环境变量提供。
    env = dict(os.environ)

    jvm_args = [
        f"-Ddocx.merger.java={env.get('DOCX_MERGER_JAVA', JAVA)}",
        f"-Ddocx.merger.repo={env.get('DOCX_MERGER_REPO', '')}",
        f"-Ddocx.merger.cp={env.get('DOCX_MERGER_CP', '')}",
        f"-Ddocx.merger.classes={env.get('DOCX_MERGER_CLASSES', '')}",
    ]
    proc = subprocess.Popen(
        [JAVA, *jvm_args, "-jar", FAT_JAR, "--transport", "stdio"],
        cwd=ROOT, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
        stderr=subprocess.PIPE, env=env, text=True, bufsize=1,
    )

    out_lines, err_lines, lock, stop = deque(), deque(), threading.Lock(), threading.Event()

    def reader(stream, bucket):
        for line in stream:
            with lock:
                bucket.append(line.rstrip("\n"))
        stop.set()

    threading.Thread(target=reader, args=(proc.stdout, out_lines), daemon=True).start()
    threading.Thread(target=reader, args=(proc.stderr, err_lines), daemon=True).start()

    def send(o):
        proc.stdin.write(json.dumps(o) + "\n"); proc.stdin.flush()

    def wait_response(rid, timeout=120):
        end = time.time() + timeout
        while time.time() < end:
            with lock:
                ready = [l for l in out_lines if l.strip().startswith("{")]
            for l in ready:
                try:
                    msg = json.loads(l)
                except Exception:
                    continue
                if msg.get("id") == rid:
                    with lock:
                        out_lines.remove(l)
                    return msg
            time.sleep(0.05)
        return None

    try:
        send({"jsonrpc": "2.0", "id": 1, "method": "initialize",
              "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                         "clientInfo": {"name": "fat-verify", "version": "1"}}})
        print("[initialize] ->", json.dumps(wait_response(1, 20), ensure_ascii=False)[:200])
        send({"jsonrpc": "2.0", "method": "notifications/initialized"})
        send({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
        r = wait_response(2, 20)
        print("[tools/list] ->", [t["name"] for t in r["result"]["tools"]] if r else "TIMEOUT")

        out_path = OUT_PATH
        if os.path.exists(out_path):
            os.remove(out_path)
        send({"jsonrpc": "2.0", "id": 4, "method": "tools/call",
              "params": {"name": "merge_documents",
                         "arguments": {"target": "fixtures/B.docx", "output": out_path,
                                       "rules": "fixtures/A.docx:2->1:sibling"}}})
        r = wait_response(4, 180)
        if r and "result" in r:
            print("[merge_documents] isError=", r["result"].get("isError"),
                  "out_len=", len(r["result"].get("content", [{}])[0].get("text", "")))
            print("[merge_documents] output exists:", os.path.exists(out_path),
                  "size:", os.path.getsize(out_path) if os.path.exists(out_path) else 0)
        else:
            print("[merge_documents] TIMEOUT/ERR:", r)
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()
        with lock:
            print("---- server stderr (last 8) ----")
            for l in list(err_lines)[-8:]:
                print("   ", l)


if __name__ == "__main__":
    main()
