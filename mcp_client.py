import json,urllib.request,urllib.error
from mcp_wire import NoRedirect, ProbeError, read_response, redact

class AuthorizationError(ProbeError):
    pass


class Client:
    def __init__(self, token):
        self.token = token
        self.next_id = 0
        self.opener = urllib.request.build_opener(NoRedirect())

    def call(self, name, arguments):
        self.next_id += 1
        body = json.dumps({"jsonrpc": "2.0", "id": self.next_id, "method": "tools/call",
                           "params": {"name": name, "arguments": arguments}}, ensure_ascii=False).encode("utf-8")
        request = urllib.request.Request("https://docs.qq.com/openapi/mcp", data=body, method="POST", headers={
            "Authorization": self.token, "Content-Type": "application/json",
            "Accept": "application/json, text/event-stream"})
        try:
            with self.opener.open(request, timeout=45) as response:
                result = read_response(response, self.next_id)
        except urllib.error.HTTPError as exc:
            if exc.code in (401, 403):
                raise AuthorizationError("腾讯文档拒绝授权或访问权限（HTTP %s）。" % exc.code) from None
            raise ProbeError("%s 请求失败（HTTP %s）" % (name, exc.code)) from None
        except (urllib.error.URLError, TimeoutError, OSError):
            raise ProbeError("%s 网络请求失败；写入状态可能尚未确认。" % name)
        if result.get("isError"):
            raise ProbeError("%s 返回执行错误：%s" % (name, json.dumps(redact(result, self.token), ensure_ascii=False)[:2500]))
        data = result.get("structuredContent")
        if not isinstance(data, dict):
            texts = [b.get("text", "") for b in result.get("content", []) if b.get("type") == "text"]
            try:
                data = json.loads("\n".join(texts))
            except (ValueError, TypeError):
                raise ProbeError("%s 未返回结构化数据：%s" % (name, redact("\n".join(texts), self.token)[:2500]))
        if not isinstance(data, dict):
            raise ProbeError("%s 返回数据结构异常。" % name)
        if data.get("error"):
            raise ProbeError("%s：%s" % (name, redact(str(data["error"]), self.token)[:2500]))
        if isinstance(data.get("data"), dict) and not any(k in data for k in ("sheets", "cells")):
            data = data["data"]
        if data.get("error"):
            raise ProbeError("%s：%s" % (name, redact(str(data["error"]), self.token)[:2500]))
        return data
