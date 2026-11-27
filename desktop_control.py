#!/usr/bin/env python3
"""macOS 桌面入口的启动进度和退出确认。"""
import argparse
import os
import subprocess
import sys
import time
import uuid
from pathlib import Path

import sync_main as sync
from mcp_wire import ProbeError
from token_keychain import KeychainError, account_for, read_token


def say(message):
    print(message, flush=True)


def last_success(state):
    say("最后成功同步时间：" + (state.get("last_sync_at") or "暂无记录"))


def report_shutdown(state):
    last_success(state)
    result = state.get("shutdown", {})
    if result.get("reason"):
        say("最后一次保存可能尚未同步：" + result["reason"])
        return 1
    if result.get("verified"):
        say("结束检查时，本地已保存的版本已完成同步。")
    return 0


def report_existing():
    state = sync.read_state()
    phase = state.get("phase")
    if not sync.previous_active(state):
        say("另一个窗口正在启动表格同步。")
    elif phase == "watching" and state.get("active"):
        say("表格同步已在运行，正在监听本地保存。")
    elif phase in ("error", "paused", "ready"):
        say("表格同步进程已运行，当前未自动同步。")
        if state.get("error"):
            say(state["error"])
        say("可双击「结束表格同步」后再启动。")
        return 1
    elif phase == "stopping":
        say("表格同步正在结束。结束后可再次启动。")
    else:
        say("表格同步已在运行，正在核对、备份或上传。")
    return 0


def wait_for_first_sync(worker, run_id):
    deadline = time.monotonic() + 900
    shown = None
    storage_reported = False
    while time.monotonic() < deadline:
        state = sync.read_state()
        if state.get("run_id") == run_id and state.get("running") and worker.poll() is None:
            phase = state["phase"]
            if not storage_reported:
                if state.get("keychain_saved_now"):
                    say("Token 已保存在 macOS 钥匙串。")
                    storage_reported = True
                elif state.get("keychain_save_error"):
                    say(state["keychain_save_error"] + "本次仍会继续同步。")
                    storage_reported = True
            if phase == "watching" and state.get("active"):
                say("自动同步已开启。首轮同步已完成，可以关闭此窗口。")
                if state.get("last_result", {}).get("native_verification_passed"):
                    say("在线导出格式核对通过。")
                last_success(state)
                return 0
            if phase in ("error", "paused"):
                say("同步已暂停：" + (state.get("error") or "自动同步已暂停。"))
                if state.get("keychain_rejected"):
                    say("双击「结束表格同步」后再启动，按提示输入新 Token。")
                else:
                    say("可双击「结束表格同步」后再启动。")
                return 1
            if phase == "stopping":
                say("已收到结束请求，请在结束窗口查看结果。")
                return 0
            if phase != shown:
                if phase == "preflight":
                    say("正在连接腾讯文档、核对表格并保存在线备份…")
                elif phase == "syncing":
                    say("正在同步本地表格并核对在线格式…")
                shown = phase
        if worker.poll() is not None:
            if state.get("run_id") == run_id and state.get("stopped_at"):
                say("同步进程已结束，可在结束窗口查看结果。")
                return 0
            raise ProbeError("后台进程提前退出，请检查同步程序目录是否完整、可写。")
        time.sleep(0.25)
    say("首轮核对仍未确认。后台进程会继续运行，可稍后查看状态。")
    return 1


def choose_token(config, new_token):
    if not new_token:
        state = sync.read_state()
        if state.get("document_url") == config["document_url"] and state.get("keychain_rejected"):
            say("腾讯文档拒绝了已记住的授权，请输入有效 Token。")
        else:
            try:
                saved = read_token(account_for(config))
                if saved is not None:
                    token = sync.validate_token(saved)
                    say("已从 macOS 钥匙串读取 Token。")
                    return token, "saved"
            except (KeychainError, ProbeError) as exc:
                say(str(exc) + "可手动输入 Token 继续。")
    token = sync.prompt_token()
    reply = input("在 macOS 钥匙串中记住这个 Token？输入 y 保存，直接回车仅本次使用：")
    return token, "remember" if reply.strip().lower() == "y" else "temporary"


def start(new_token=False):
    config = sync.load_config()
    if not Path(config["source_file"]).is_file():
        raise ProbeError("找不到本地表格：" + config["source_file"])
    run_id = uuid.uuid4().hex
    try:
        fd = sync.acquire_lock(run_id)
    except BlockingIOError:
        return report_existing()
    try:
        if sync.previous_active(sync.read_state()):
            return report_existing()
        say("表格同步将以本地 Excel 为准更新腾讯文档。")
        token, token_mode = choose_token(config, new_token)
        env = os.environ.copy()
        env.pop("TENCENT_DOCS_TOKEN", None)
        worker = subprocess.Popen(
            [sys.executable, str(sync.ROOT / "sync_main.py"), "--background", str(fd), run_id, sync.digest(config),
             "--token-mode", token_mode],
            stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            start_new_session=True, pass_fds=(fd,), cwd=sync.ROOT, env=env,
        )
        with worker.stdin:
            worker.stdin.write(token.encode("utf-8"))
        del token
    finally:
        os.close(fd)
    say("后台进程已启动。关闭此窗口后，后台仍会继续。")
    return wait_for_first_sync(worker, run_id)


def stop():
    # Allow a just-launched worker to publish its control directories.
    deadline = time.monotonic() + 3
    while True:
        owner = sync.locked_run()
        state = sync.read_state()
        if owner is None or state.get("run_id") == owner:
            break
        if time.monotonic() >= deadline:
            say("启动窗口可能仍在等待输入授权。可到启动窗口按 Control-C 取消。")
            return 1
        time.sleep(0.2)
    if owner is None:
        if sync.previous_active(state):
            raise ProbeError("检测到旧版同步进程。请先在原启动窗口按 Control-C 结束。")
        say("表格同步当前未在运行。")
        return report_shutdown(state)

    if state.get("running") and state.get("phase") != "stopping":
        sync.submit_request(state, "finish_stop")
    say("正在结束表格同步，将等当前操作完成并检查最后一次保存…")

    deadline = time.monotonic() + 900
    while time.monotonic() < deadline and sync.locked_run() == owner:
        time.sleep(0.25)
    if sync.locked_run() == owner:
        say("结束请求已发送，后台进程尚未退出。稍后再双击可查看进度。")
        return 1

    final = sync.read_state()
    if final.get("run_id") != owner or final.get("phase") != "stopped" or "shutdown" not in final:
        say("原同步进程已退出，最后一次保存的同步结果未能确认。")
        last_success(final)
        return 1
    say("表格同步已结束。")
    return report_shutdown(final)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=("start", "stop"))
    parser.add_argument("--new-token", action="store_true", help="启动时手动输入新 Token")
    args = parser.parse_args()
    try:
        sys.exit(start(args.new_token) if args.action == "start" else stop())
    except (ProbeError, OSError, ValueError) as exc:
        say("表格同步操作未完成：" + str(exc))
        sys.exit(1)
    except (KeyboardInterrupt, EOFError):
        say("\n提示窗口已取消。已启动的后台同步或已发出的结束请求会继续处理。")
        sys.exit(130)
