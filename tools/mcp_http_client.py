#!/usr/bin/env python3
# 基于 http.client 的稳健 MCP HTTP/SSE 客户端（无第三方依赖）。
# 验证 3 个工具在 HTTP/SSE 传输下的可用性。
import http.client, json, threading, queue, sys, os, tempfile

HOST, PORT = "127.0.0.1", 18080
OUT_DIR = tempfile.gettempdir()
NORM_OUT = os.path.join(OUT_DIR, "mcp_http_norm_out.docx")
MERGE_OUT = os.path.join(OUT_DIR, "mcp_http_merge_out2.docx")
responses = queue.Queue()
endpoint = None
endpoint_event = threading.Event()


def sse_reader():
    global endpoint
    conn = http.client.HTTPConnection(HOST, PORT, timeout=120)
    conn.request("GET", "/mcp/sse")
    resp = conn.getresponse()
    while True:
        line = resp.fp.readline()
        if not line:
            break
        line = line.decode("utf-8", "replace").rstrip("\n")
        if not line.startswith("data:"):
            continue
        data = line[5:].strip()
        if data.startswith("/mcp/message"):
            endpoint = data
            endpoint_event.set()
        else:
            try:
                responses.put(json.loads(data))
            except Exception:
                pass


def post(obj):
    conn = http.client.HTTPConnection(HOST, PORT, timeout=120)
    body = json.dumps(obj).encode()
    conn.request("POST", endpoint, body, {"Content-Type": "application/json"})
    r = conn.getresponse()
    r.read()
    conn.close()


def wait_response(msg_id, timeout=120):
    deadline = threading.get_ident()  # placeholder
    end = __import__("time").time() + timeout
    while __import__("time").time() < end:
        try:
            obj = responses.get(timeout=0.5)
        except queue.Empty:
            continue
        if obj.get("id") == msg_id:
            return obj
        responses.put(obj)  # not ours, requeue (shouldn't happen)
    return None


def main():
    t = threading.Thread(target=sse_reader, daemon=True)
    t.start()
    endpoint_event.wait(15)
    if not endpoint:
        print("ERROR: 未收到 endpoint 事件")
        sys.exit(1)
    print("endpoint:", endpoint)

    post({"jsonrpc": "2.0", "id": 1, "method": "initialize",
          "params": {"protocolVersion": "2024-11-05", "capabilities": {},
                     "clientInfo": {"name": "py-verify", "version": "1"}}})
    print("initialize:", wait_response(1, 20))

    post({"jsonrpc": "2.0", "method": "notifications/initialized"})
    post({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
    tl = wait_response(2, 20)
    names = [x["name"] for x in tl.get("result", {}).get("tools", [])] if tl else []
    print("tools/list 工具名:", names)

    post({"jsonrpc": "2.0", "id": 10, "method": "tools/call",
          "params": {"name": "list_sections",
                     "arguments": {"file": "fixtures/A.docx"}}})
    r = wait_response(10, 40)
    print("list_sections isError:", r.get("result", {}).get("isError") if r else None,
          "| 文本长度:", len((r.get("result", {}).get("content", [{}])[0].get("text", "")) if r else ""))

    post({"jsonrpc": "2.0", "id": 11, "method": "tools/call",
          "params": {"name": "normalize_document",
                     "arguments": {"file": "fixtures/A.docx",
                                   "output": NORM_OUT}}})
    r = wait_response(11, 60)
    print("normalize_document isError:", r.get("result", {}).get("isError") if r else None)

    post({"jsonrpc": "2.0", "id": 12, "method": "tools/call",
          "params": {"name": "merge_documents",
                     "arguments": {"target": "fixtures/B.docx",
                                   "output": MERGE_OUT,
                                   "rules": "fixtures/A.docx:2->1:sibling"}}})
    r = wait_response(12, 120)
    print("merge_documents isError:", r.get("result", {}).get("isError") if r else None)

    import os
    print("合并产物大小:", os.path.getsize(MERGE_OUT)
          if os.path.exists(MERGE_OUT) else "缺失")
    print("=== 全部工具 HTTP/SSE 验证完成 ===")


if __name__ == "__main__":
    main()
