import json
import urllib.request
MAX_RESPONSE = 8 * 1024 * 1024

class ProbeError(Exception):
    pass

class MissingResponse(ProbeError):
    pass

class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        raise ProbeError("接口返回重定向；已停止，未向其他地址发送令牌。")

def parse_response(raw, request_id):
    text = raw.decode("utf-8-sig")
    try:
        messages = [json.loads(text)]
    except ValueError:
        messages = []
        normalized = text.replace("\r\n", "\n").replace("\r", "\n")
        for event in normalized.split("\n\n"):
            data = "\n".join(
                line[5:].lstrip(" ") for line in event.split("\n")
                if line.startswith("data:")
            )
            if not data or data == "[DONE]":
                continue
            try:
                messages.append(json.loads(data))
            except ValueError:
                continue
    for message in messages:
        if not isinstance(message, dict) or message.get("id") != request_id:
            continue
        if "error" in message:
            error = message["error"]
            code = error.get("code", "unknown") if isinstance(error, dict) else "unknown"
            raise ProbeError("接口返回错误代码 %s。" % code)
        result = message.get("result")
        if isinstance(result, dict):
            return result
    raise MissingResponse("未收到有效的 MCP 响应。")

def read_response(response, request_id):
    if "text/event-stream" not in response.headers.get("Content-Type", ""):
        raw = response.read(MAX_RESPONSE + 1)
        if len(raw) > MAX_RESPONSE:
            raise ProbeError("接口响应过大，已停止。")
        return parse_response(raw, request_id)
    total = 0
    event = []
    while True:
        line = response.readline(MAX_RESPONSE - total + 1)
        total += len(line)
        if total > MAX_RESPONSE:
            raise ProbeError("接口响应过大，已停止。")
        if not line:
            if event:
                return parse_response(b"".join(event), request_id)
            raise MissingResponse("事件流已结束，未收到工具清单。")
        if line in (b"\n", b"\r\n"):
            if event:
                try:
                    return parse_response(b"".join(event), request_id)
                except MissingResponse:
                    event = []
            continue
        event.append(line)

def redact(value, token):
    if isinstance(value, str):
        return value.replace(token, "[REDACTED]")
    if isinstance(value, dict):
        return {k: redact(v, token) for k, v in value.items()}
    if isinstance(value, list):
        return [redact(v, token) for v in value]
    return value
