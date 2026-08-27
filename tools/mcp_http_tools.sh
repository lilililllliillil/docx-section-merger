#!/usr/bin/env bash
# 验证全部 3 个工具在 HTTP/SSE 下可用（自包含：不带 set -e）。
BASE="http://127.0.0.1:18080"
SSE="$BASE/mcp/sse"
SSE_LOG="/tmp/sse_tools.txt"
: > "$SSE_LOG"
curl -sN "$SSE" > "$SSE_LOG" 2>&1 &
SSE_PID=$!
ENDPOINT=""
for i in $(seq 1 20); do
  EP=$(grep -m1 'data:.*message?sessionId' "$SSE_LOG" 2>/dev/null | sed 's/^data: *//')
  if [ -n "$EP" ]; then ENDPOINT="$EP"; break; fi
  sleep 0.5
done
if [ -z "$ENDPOINT" ]; then echo "ERROR: 无 endpoint 事件"; kill $SSE_PID 2>/dev/null; cat "$SSE_LOG"; exit 2; fi
MSG_URL="$BASE$ENDPOINT"

post() {
  local id="$1"; local json="$2"; local t="${3:-30}"
  curl -s -o /dev/null -X POST "$MSG_URL" -H "Content-Type: application/json" -d "$json"
  for i in $(seq 1 $((t*2))); do
    L=$(grep -m1 "\"id\":$id" "$SSE_LOG" 2>/dev/null)
    if [ -n "$L" ]; then echo "$L"; return 0; fi
    sleep 0.5
  done
  echo "TIMEOUT id=$id"
  return 1
}

echo ">>> list_sections(A.docx)"
R=$(post 10 "{\"jsonrpc\":\"2.0\",\"id\":10,\"method\":\"tools/call\",\"params\":{\"name\":\"list_sections\",\"arguments\":{\"file\":\"fixtures/A.docx\"}}}" 30)
echo "$R" | sed 's/^data: //' | head -c 220; echo

echo ">>> normalize_document(A.docx -> out)"
NOUT="${TMPDIR:-/tmp}/mcp_http_norm_out.docx"; rm -f "$NOUT"
R=$(post 11 "{\"jsonrpc\":\"2.0\",\"id\":11,\"method\":\"tools/call\",\"params\":{\"name\":\"normalize_document\",\"arguments\":{\"file\":\"fixtures/A.docx\",\"output\":\"$NOUT\"}}}" 60)
echo "$R" | sed 's/^data: //' | head -c 160; echo
echo "    规范化产物: $(ls -la "$NOUT" 2>/dev/null | awk '{print $5, $9}')"

echo ">>> merge_documents(B <- A:2->1:sibling)"
MOUT="${TMPDIR:-/tmp}/mcp_http_merge_out2.docx"; rm -f "$MOUT"
R=$(post 12 "{\"jsonrpc\":\"2.0\",\"id\":12,\"method\":\"tools/call\",\"params\":{\"name\":\"merge_documents\",\"arguments\":{\"target\":\"fixtures/B.docx\",\"output\":\"$MOUT\",\"rules\":\"fixtures/A.docx:2->1:sibling\"}}}" 120)
echo "$R" | sed 's/^data: //' | grep -o '"isError":[a-z]*' ; echo
echo "    合并产物: $(ls -la "$MOUT" 2>/dev/null | awk '{print $5, $9}')"

kill $SSE_PID 2>/dev/null
echo "=== 完成 ==="