"""Use the macOS keychain helper without passing secrets in arguments."""
import subprocess
from pathlib import Path

HELPER = Path(__file__).resolve().with_name("keychain_helper")


class KeychainError(Exception):
    pass


def account_for(config):
    return config["file_id"] + "." + config["sheet_id"]


def call_helper(action, account, data=b""):
    try:
        return subprocess.run([str(HELPER), action, account], input=data, capture_output=True, timeout=60)
    except subprocess.TimeoutExpired:
        raise KeychainError("钥匙串等待超时。") from None
    except OSError:
        raise KeychainError("无法启动钥匙串程序。") from None


def read_token(account):
    result = call_helper("read", account)
    if result.returncode == 3:
        return None
    if result.returncode != 0:
        raise KeychainError("无法读取钥匙串中的授权。")
    try:
        return result.stdout.decode("utf-8")
    except UnicodeError:
        raise KeychainError("钥匙串中的授权格式无效。") from None


def write_token(account, token):
    if call_helper("write", account, token.encode("utf-8")).returncode != 0:
        raise KeychainError("无法保存到钥匙串。")
