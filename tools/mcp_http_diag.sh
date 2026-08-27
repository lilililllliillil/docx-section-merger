#!/usr/bin/env bash
# 详细诊断 MCP HTTP/SSE：记录每个 POST 的 HTTP 状态码与响应体，
# 并完整保存 SSE 流，便于定位 500。
set -uo pipefail

BASE="http://127.0.0.1:18080"
SSE="$BASE/mcp/sse"
SSE_LOG="/tmp/sse_stream.txt"
: > "$SSE_LOG"

echo ">>> 打开 SSE 流: $SSE"
curl -sN "$SSE" > "$SSE_LOG" 2>&1 &
SSE_PID=$!

ENDPOINT=""
for i in $(seq 1 20); do
  EP=$(grep -m1 'data:.*message?sessionId' "$SSE_LOG" 2>/dev/null | sed 's/^data: *//')
  if [ -n "$EP" ]; then ENDPOINT="$EP"; break; fi
  sleep 0.5
done
if [ -z "$ENDPOINT" ]; then
  echo "ERROR: 未收到 endpoint 事件"; kill $SSE_PID 2>/dev/null; echo "--- SSE_LOG ---"; cat "$SSE_LOG"; exit 1
fi
echo ">>> endpoint: $ENDPOINT"
MSG_URL="$BASE$ENDPOINT"

post_with_status() {
  local id="$1"; local json="$2"; local timeout="${3:-30}"
  local bodyfile="/tmp/post_${id}_body.txt"
  local code
  code=$(curl -s -o "$bodyfile" -w "%{http_code}" -X POST "$MSG_URL" \
      -H "Content-Type: application/json" -d "$json")
  echo "    [POST id=$id] HTTP $code ; body: $(head -c 200 "$bodyfile")"
  for i in $(seq 1 $((timeout*2))); do
    LINE=$(grep -m1 "\"id\":$id" "$SSE_LOG" 2>/dev/null)
    if [ -n "$LINE" ]; then echo "    [SSE id=$id] $LINE"; return 0; fi
    sleep 0.5
  done
  echo "    [SSE id=$id] TIMEOUT"
  return 1
}

echo ">>> initialize"
post_with_status 1 '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"curl-verify","version":"1"}}}' 20
echo ">>> initialized (notification)"
curl -s -o /dev/null -w "    [notif] HTTP %{http_code}\n" -X POST "$MSG_URL" -H "Content-Type: application/json" -d '{"jsonrpc":"2.0","method":"notifications/initialized"}'
echo ">>> tools/list"
post_with_status 2 '{"jsonrpc":"2.0","id":2,"method":"tools/list","params":{}}' 20
echo ">>> tools/call merge_documents"
OUT="${TMPDIR:-/tmp}/mcp_http_merge_out.docx"
rm -f "$OUT"
post_with_status 3 "{\"jsonrpc\":\"2.0\",\"id\":3,\"method\":\"tools/call\",\"params\":{\"name\":\"merge_documents\",\"arguments\":{\"target\":\"fixtures/B.docx\",\"output\":\"$OUT\",\"rules\":\"fixtures/A.docx:2->1:sibling\"}}}" 180
echo ">>> 输出文件: $(ls -la "$OUT" 2>/dev/null | awk '{print $5, $9}')"

kill $SSE_PID 2>/dev/null
echo "=== 完成 ==="
echo "=== 完整 SSE_LOG ==="
cat "$SSE_LOG"
