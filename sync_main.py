#!/usr/bin/env python3
"""将本地表格同步到配置指定的腾讯文档。"""
import argparse
import datetime
import fcntl
import getpass
import hashlib
import importlib
import json
import os
import re
import sys
import time
import uuid
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from engine import Engine, atomic_json
from mcp_client import AuthorizationError, Client
from mcp_wire import ProbeError, redact
from token_keychain import KeychainError, account_for, write_token
from xlsx_model import Model, digest, source_signature

ROOT = Path(__file__).resolve().parent
CONFIG = ROOT / "config.json"
STATE = ROOT / "state.json"
LOCK = ROOT / ".sync.lock"

def now():
    return datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).isoformat(timespec="seconds")

def load_config():
    try:
        config = json.loads(CONFIG.read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise ProbeError("请复制 config.example.json 为 config.json，并填写同步目标。") from None
    except json.JSONDecodeError as exc:
        raise ProbeError(f"config.json 无法解析，请检查第 {exc.lineno} 行。") from None
    if not isinstance(config, dict):
        raise ProbeError("config.json 必须包含一个配置对象。")
    for key in ("source_file", "source_sheet", "target_sheet", "file_id", "sheet_id"):
        if not isinstance(config.get(key), str) or not config[key].strip():
            raise ProbeError("请在 config.json 中填写 " + key + "。")
    for key in ("file_id", "sheet_id"):
        if not re.fullmatch(r"[A-Za-z0-9_-]+", config[key]):
            raise ProbeError(key + " 应填写链接中的 ID。")
    for key, minimum, maximum, default in (
        ("columns", 1, 26, 5),
        ("max_rows", 2, 10000, 5000),
        ("header_row", 1, 10000, 1),
    ):
        value = config.setdefault(key, default)
        if type(value) is not int or not minimum <= value <= maximum:
            raise ProbeError(f"{key} 应为 {minimum} 至 {maximum} 的整数。")
    if config["header_row"] > config["max_rows"]:
        raise ProbeError("header_row 超过 max_rows。")
    fill_columns = config.setdefault("row_fill_columns", config["columns"])
    if type(fill_columns) is not int or not config["columns"] <= fill_columns <= 26:
        raise ProbeError("row_fill_columns 应为 columns 至 26 之间的整数。")
    source = Path(config["source_file"]).expanduser()
    if source.suffix.lower() != ".xlsx":
        raise ProbeError("source_file 应指向 .xlsx 文件。")
    config["source_file"] = str((CONFIG.parent / source).resolve())
    config["document_url"] = f"https://docs.qq.com/sheet/{config['file_id']}?tab={config['sheet_id']}"
    return config

def read_state():
    try:
        return json.loads(STATE.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {}


def acquire_lock(run_id):
    # The file stays in place so overlapping starts always lock the same inode.
    fd = os.open(LOCK, os.O_RDWR | os.O_CREAT, 0o600)
    try:
        fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
        os.ftruncate(fd, 0)
        os.write(fd, run_id.encode("ascii"))
        return fd
    except BaseException:
        os.close(fd)
        raise


def locked_run():
    try:
        lock = LOCK.open("rb")
    except FileNotFoundError:
        return None
    with lock:
        try:
            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            return lock.read(32).decode("ascii")
    return None


def previous_active(state):
    if not state.get("running"):
        return False
    if state.get("lock_managed"):
        return locked_run() == state["run_id"]
    if time.time() - state.get("last_seen_at", 0) >= 120:
        return False
    if state.get("started_monotonic", 0) > time.monotonic():
        return False
    try:
        pid = int(state.get("pid", 0))
        if pid <= 0:
            return False
        os.kill(pid, 0)
        return True
    except (ProcessLookupError, ValueError, TypeError):
        return False
    except PermissionError:
        return True

def submit_request(state, action):
    run_id = state["run_id"]
    if not valid_run_id(run_id):
        raise ProbeError("控制目录编号无效。")
    directory = Path(state["request_dir"]).resolve()
    base = ROOT / "connection" / run_id
    replies = Path(state["response_dir"]).resolve()
    if directory != base / "requests" or replies != base / "responses":
        raise ProbeError("控制目录无效。")
    request_id = uuid.uuid4().hex
    temporary = directory / (request_id + ".tmp")
    temporary.write_text(json.dumps({"id": request_id, "action": action}), encoding="utf-8")
    os.chmod(temporary, 0o600)
    temporary.replace(directory / (request_id + ".json"))
    return {"request_id": request_id, "response": str(replies / (request_id + ".json"))}


def valid_run_id(value):
    return isinstance(value, str) and len(value) == 32 and all(c in "0123456789abcdef" for c in value)


def control(action):
    state = read_state()
    if not state:
        raise ProbeError("表格同步进程尚未启动。")
    if action == "status":
        state["process_live"] = previous_active(state)
        print(json.dumps(state, ensure_ascii=False, indent=2))
        return
    if not previous_active(state):
        raise ProbeError("表格同步进程已停止。")
    print(json.dumps(submit_request(state, action), ensure_ascii=False))

class Application:
    def __init__(self, config, token, run_id, token_mode="temporary"):
        self.config = config
        self.token = token
        self.token_mode = token_mode
        self.client = Client(token)
        self.engine = Engine(config, ROOT, self.client, self.update)
        base = ROOT / "connection" / run_id
        self.requests, self.responses = base / "requests", base / "responses"
        self.requests.mkdir(parents=True, mode=0o700)
        self.responses.mkdir(mode=0o700)
        os.chmod(base, 0o700)
        previous = read_state()
        self.state = {"running": True, "pid": os.getpid(), "run_id": run_id, "phase": "preflight",
                      "lock_managed": True,
                      "source_file": config["source_file"], "document_url": config["document_url"],
                      "sheet_id": config["sheet_id"], "managed_columns": config["columns"], "token_saved": token_mode == "saved",
                      "sync_scope": {key: config[key] for key in
                                     ("source_sheet", "target_sheet", "header_row", "columns", "row_fill_columns")},
                      "artificial_session_limit": False, "started_at": now(), "started_monotonic": time.monotonic(), "last_seen_at": time.time(),
                      "request_dir": str(self.requests), "response_dir": str(self.responses), "sync_count": 0}
        if previous.get("document_url") == config["document_url"]:
            if "keychain_rejected" in previous:
                self.state["keychain_rejected"] = previous["keychain_rejected"]
            if previous.get("sync_scope") == self.state["sync_scope"]:
                for key in ("last_sync_at", "last_result"):
                    if key in previous:
                        self.state[key] = previous[key]
        self.active = False
        self.stopping = False
        self.last_signature = None
        self.dirty_since = None
        self.observed_signature = None
        self.update()

    def update(self, **values):
        self.state.update(redact(values, self.token))
        self.state["last_seen_at"] = time.time()
        atomic_json(STATE, self.state)

    def error(self, exc):
        self.active = False
        message = redact(str(exc), self.token)
        self.record_authorization_error(exc)
        self.update(phase="error", active=False, error=message)
        print("同步已暂停：" + message, flush=True)

    def record_authorization_error(self, exc):
        if self.state["token_saved"] and isinstance(exc, AuthorizationError):
            self.state["keychain_rejected"] = True

    def prepare(self):
        self.update(phase="preflight", active=False, error=None)
        plan = self.engine.prepare()
        if self.token_mode == "remember":
            # Only persist credentials after successful read-only preflight.
            self.token_mode = "temporary"
            try:
                write_token(account_for(self.config), self.token)
            except KeychainError as exc:
                self.update(keychain_save_error=str(exc))
            else:
                self.token_mode = "saved"
                self.update(token_saved=True, keychain_rejected=False, keychain_saved_now=True)
        elif self.token_mode == "saved":
            self.state["keychain_rejected"] = False
        self.update(phase="ready", range=plan["range"], records=plan["records"], backup=plan["backup"],
                    content_difference_count=plan["content_difference_count"], plan_file=str(ROOT / "preflight.json"))
        print("表格连接已就绪：%s，%s 条记录，正文差异 %s 处；在线 Excel 备份已保存。" %
              (plan["range"], plan["records"], plan["content_difference_count"]), flush=True)
        print("只读核对完成。等待启用或继续执行已请求的同步。", flush=True)
        return plan

    def synchronize(self, force=False):
        candidate = Model(self.config["source_file"], self.config)
        self.update(phase="stopping" if self.stopping else "syncing", stage="read",
                    range=candidate.range_address, records=candidate.records, error=None)
        result = self.engine.apply(candidate, force=force)
        self.last_signature = candidate.source_signature
        phase = "watching" if self.active else "ready"
        if self.stopping:
            phase = "stopping"
        self.update(phase=phase, last_sync_at=now(),
                    sync_count=self.state["sync_count"] + 1, last_result=result, error=None)
        print("%s 表格同步成功：%s，提交 %s 个单元格，清空 %s 个单元格。" %
              (self.state["last_sync_at"], result["range"], result["values_submitted"], result["cleared_cells"]), flush=True)
        if result.get("native_verification_passed"):
            print("在线导出格式核对通过。", flush=True)
        for warning in result.get("warnings", []):
            print("布局提示：" + warning, flush=True)
        return result

    def stable_source_hash(self):
        source = Path(self.config["source_file"])
        delay = self.config.get("debounce_seconds", 3)
        deadline = time.monotonic() + delay + 12
        observed = None
        while time.monotonic() < deadline:
            try:
                signature = source_signature(source.stat())
                now_monotonic = time.monotonic()
                if signature != observed:
                    observed, since = signature, now_monotonic
                elif now_monotonic - since >= delay:
                    digest = hashlib.sha256(source.read_bytes()).hexdigest()
                    if signature == source_signature(source.stat()):
                        return digest
            except FileNotFoundError:
                observed = None
            time.sleep(0.2)
        raise ProbeError("本地表格找不到或仍在保存，无法确认最后版本。")

    def finish_stop(self):
        # Let a running upload finish before this request is handled. A paused
        # or failed session must not resume and overwrite a conflicting edit.
        can_sync = self.active
        prior_error = self.state.get("error")
        self.stopping = True
        self.active = False
        self.update(phase="stopping", stage="check_saved", active=False)
        result = {"verified": False}
        try:
            for attempt in range(4):
                digest = self.stable_source_hash()
                last_result = self.state.get("last_result", {})
                if not prior_error and digest == last_result.get("source_sha256"):
                    result["verified"] = True
                    break
                if not can_sync:
                    raise ProbeError(prior_error or "自动同步已暂停或尚未启用。")
                if attempt == 3:
                    raise ProbeError("结束时本地表格仍有新的保存。")
                self.synchronize()
                self.update(stage="check_saved")
        except Exception as exc:
            self.record_authorization_error(exc)
            result["reason"] = redact(str(exc), self.token)
        self.update(shutdown=result)
        return result

    def execute(self, action):
        global Engine, Model
        if action == "reload":
            if self.active:
                raise ProbeError("请先暂停自动同步再重新加载程序。")
            config = load_config()
            if config != self.config:
                raise ProbeError("配置已修改。请结束同步并重新启动。")
            for name in ("xlsx_model", "native_verify", "engine"):
                module = importlib.import_module(name)
                importlib.reload(module)
            Engine = sys.modules["engine"].Engine
            Model = sys.modules["xlsx_model"].Model
            self.config = config
            self.engine = Engine(config, ROOT, self.client, self.update)
            self.observed_signature = None
            self.dirty_since = None
            return self.prepare()
        if action == "status":
            return dict(self.state)
        if action == "prepare":
            if self.active:
                raise ProbeError("请先暂停自动同步再重新核对。")
            return self.prepare()
        if action == "start":
            if self.active:
                return {"already_watching": True}
            if self.engine.remote is None:
                self.prepare()
            self.active = True
            try:
                result = self.synchronize(force=True)
            except Exception:
                self.active = False
                raise
            self.update(phase="watching", active=True)
            return result
        if action == "sync_now":
            if self.engine.remote is None:
                self.prepare()
            return self.synchronize(force=False)
        if action == "pause":
            self.active = False
            self.update(phase="paused", active=False)
            return {"paused": True}
        if action == "finish_stop":
            return self.finish_stop()
        if action == "stop":
            self.stopping = True
            self.active = False
            return {"stopping": True}
        raise ProbeError("未知的表格控制操作。")

    def process(self, path):
        request_id = path.stem
        if not valid_run_id(request_id):
            return
        response = self.responses / (request_id + ".json")
        if response.exists():
            path.unlink()
            return
        processing = path.with_suffix(".processing")
        path.replace(processing)
        try:
            if processing.stat().st_size > 8192:
                raise ProbeError("控制请求过大。")
            command = json.loads(processing.read_text(encoding="utf-8"))
            if command.get("id") != request_id:
                raise ProbeError("控制请求编号无效。")
            data = self.execute(command.get("action"))
            result = {"id": request_id, "ok": True, "result": data}
        except Exception as exc:
            self.error(exc)
            result = {"id": request_id, "ok": False, "error": redact(str(exc), self.token)}
        atomic_json(response, result)
        processing.unlink()

    def process_requests(self):
        for path in sorted(self.requests.glob("*.json"), key=lambda p: p.stat().st_mtime_ns):
            self.process(path)
            if self.stopping:
                break

    def loop(self, start=False):
        try:
            try:
                self.prepare()
                if start:
                    self.process_requests()
                    if not self.stopping and self.state["phase"] == "ready":
                        self.execute("start")
            except Exception as exc:
                self.error(exc)
                print("进程仍保持授权连接，可修正问题后重试核对。", flush=True)
            while not self.stopping:
                self.process_requests()
                if self.stopping:
                    break
                if self.active:
                    try:
                        info = Path(self.config["source_file"]).stat()
                        signature = source_signature(info)
                        if signature != self.last_signature:
                            if signature != self.observed_signature:
                                self.observed_signature = signature
                                self.dirty_since = time.monotonic()
                            elif time.monotonic() - self.dirty_since >= self.config.get("debounce_seconds", 3):
                                try:
                                    self.synchronize()
                                    self.observed_signature = None
                                    self.dirty_since = None
                                except (zipfile.BadZipFile, ET.ParseError, OSError):
                                    self.dirty_since = time.monotonic()
                        else:
                            self.observed_signature = None
                    except FileNotFoundError:
                        pass
                    except Exception as exc:
                        self.error(exc)
                if time.time() - self.state["last_seen_at"] > 2:
                    self.update()
                time.sleep(0.2)
        finally:
            self.update(running=False, active=False, phase="stopped", stopped_at=now())

def validate_token(token):
    token = token.strip()
    if not token or any(c in token for c in "\r\n"):
        raise ProbeError("Token 为空或含换行。")
    return token


def prompt_token():
    if not sys.stdin.isatty():
        raise ProbeError("请在本地终端运行并输入腾讯文档 Token。")
    return validate_token(getpass.getpass("请输入腾讯文档 Token（隐藏输入）："))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--start", action="store_true", help="核对备份后立即同步并监听；默认等待首次启用")
    parser.add_argument("--status", action="store_true")
    parser.add_argument("--reload", action="store_true", help="暂停后重载本地代码并只读核对；不重新输入 Token")
    parser.add_argument("--stop", action="store_true")
    parser.add_argument("--activate", action="store_true", help="向已运行进程发送开始同步命令")
    parser.add_argument("--pause", action="store_true")
    parser.add_argument("--check-local", action="store_true", help="仅检查本地表格和配置，不联网")
    parser.add_argument("--background", nargs=3, metavar=("LOCK_FD", "RUN_ID", "CONFIG_DIGEST"),
                        help=argparse.SUPPRESS)
    parser.add_argument("--token-mode", choices=("temporary", "remember", "saved"),
                        default="temporary", help=argparse.SUPPRESS)
    args = parser.parse_args()
    for flag, action in ((args.status,"status"),(args.stop,"stop"),(args.activate,"start"),(args.pause,"pause"),(args.reload,"reload")):
        if flag:
            control(action)
            return 0
    config = load_config()
    if args.check_local:
        model = Model(config["source_file"], config)
        print(json.dumps({"source": str(model.path), "target": config["document_url"], "rows": model.rows,
                          "source_sheet": model.sheet_name, "target_sheet": config["target_sheet"], "range": model.range_address,
                          "records": model.records, "nonempty_cells": model.nonempty, "style_rectangles": len(model.style_plan),
                          "sha256": model.sha256}, ensure_ascii=False))
        return 0
    if args.background:
        fd, run_id, expected_config = args.background
        # The launcher passes its open lock through exec. Keep it open until
        # process exit, including through the final state update.
        if not valid_run_id(run_id) or os.fstat(int(fd)).st_ino != LOCK.stat().st_ino or locked_run() != run_id:
            raise ProbeError("后台启动锁无效。")
        if digest(config) != expected_config:
            raise ProbeError("启动期间配置已修改，请重新启动。")
        os.set_inheritable(int(fd), False)
        token = validate_token(sys.stdin.read())
        sys.stdin.close()
        Application(config, token, run_id, token_mode=args.token_mode).loop(start=True)
        return 0
    run_id = uuid.uuid4().hex
    try:
        fd = acquire_lock(run_id)
    except BlockingIOError:
        raise ProbeError("已有表格同步进程正在启动或运行。") from None
    try:
        if previous_active(read_state()):
            raise ProbeError("已有表格同步进程正在运行。")
        print("本地：" + config["source_file"] + "\n在线：" + config["document_url"], flush=True)
        env_token = os.environ.get("TENCENT_DOCS_TOKEN", "").strip()
        token = validate_token(env_token) if env_token else prompt_token()
        Application(config, token, run_id).loop(start=args.start)
    finally:
        os.close(fd)
    return 0

if __name__ == "__main__":
    try:
        sys.exit(main())
    except ProbeError as exc:
        print("表格同步未启动：" + str(exc), file=sys.stderr)
        sys.exit(1)
    except KeyboardInterrupt:
        print("\n表格同步已停止，内存中的 Token 已释放。")
        sys.exit(130)
