#!/usr/bin/env bash
# 用 curl 验证 MCP HTTP/SSE 传输（stdio 之外的第二通道）。
# 用法（服务已在 18080 启动）：bash tools/mcp_http_test.sh
set -uo pipefail

BASE="http://127.0.0.1:18080"
SSE="$BASE/mcp/sse"
SSE_LOG="/tmp/sse_stream.txt"
: > "$SSE_LOG"

echo ">>> 打开 SSE 流: $SSE"
curl -sN "$SSE" > "$SSE_LOG" 2>&1 &
SSE_PID=$!

# 等待 endpoint 事件
ENDPOINT=""
for i in $(seq 1 15); do
  EP=$(grep -m1 'data:.*message?sessionId' "$SSE_LOG" 2>/dev/null | sed 's/^data: *//')
  if [ -n "$EP" ]; then ENDPOINT="$EP"; break; fi
  sleep 0.5
done
if [ -z "$ENDPOINT" ]; then
  echo "ERROR: 未收到 endpoint 事件"; kill $SSE_PID 2>/dev/null; cat "$SSE_LOG"; exit 1
fi
echo ">>> endpoint: $ENDPOINT"
MSG_URL="$BASE$ENDPOINT"

post_and_wait() {
  local id="$1"; local json="$2"; local timeout="${3:-120}"
  curl -s -X POST "$MSG_URL" -H "Content-Type: application/json" -d "$json" >/dev/null 2>&1
  for i in $(seq 1 $((timeout*2))); do
    LINE=$(grep -m1 "\"id\":$id" "$SSE_LOG" 2>/dev/null)
    if [ -n "$LINE" ]; then echo "$LINE"; return 0; fi
    sleep 0.5
  done
  echo "TIMEOUT waiting id=$id"
  return 1
}

echo ">>> initialize"
post_and_wait 1 '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"curl-verify","version":"1"}}}' 20 | sed 's/^data: //' | head -c 300; echo

echo ">>> initialized (notification)"
curl -s -X POST "$MSG_URL" -H "Content-Type: application/json" -d '{"jsonrpc":"2.0","method":"notifications/initialized"}' >/dev/null 2>&1

echo ">>> tools/list"
post_and_wait 2 '{"jsonrpc":"2.0","id":2,"method":"tools/list","params":{}}' 20 | sed 's/^data: //' | head -c 400; echo

OUT="${TMPDIR:-/tmp}/mcp_http_merge_out.docx"
rm -f "$OUT"
echo ">>> tools/call merge_documents (A ch2 -> B after ch1)"
post_and_wait 3 "{\"jsonrpc\":\"2.0\",\"id\":3,\"method\":\"tools/call\",\"params\":{\"name\":\"merge_documents\",\"arguments\":{\"target\":\"fixtures/B.docx\",\"output\":\"$OUT\",\"rules\":\"fixtures/A.docx:2->1:sibling\"}}}" 180 | sed 's/^data: //' | head -c 400; echo
echo ">>> 输出文件: $(ls -la "$OUT" 2>/dev/null | awk '{print $5, $9}')"

kill $SSE_PID 2>/dev/null
echo "=== 完成 ==="
