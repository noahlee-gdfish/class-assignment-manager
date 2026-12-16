"""설정(레지스트리) 저장과 경로 계산"""

from datetime import datetime
import os
import sys

try:
    import winreg
except ImportError:
    winreg = None

from .constants import REG_PATH


def _reg_read(key, name, default=""):
    try:
        val, _ = winreg.QueryValueEx(key, name)
        return str(val) if val is not None else default
    except OSError:
        return default


def load_config() -> dict[str, str]:
    """레지스트리에 저장된 값을 읽는다. 읽을 수 없으면 빈 dict."""
    if winreg is None:
        return {}
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, REG_PATH, 0, winreg.KEY_READ) as key:
            return {
                name: _reg_read(key, name, default)
                for name, default in (
                    ("student_file", ""),
                    ("basic_cond_file", ""),
                    ("class_count", "6"),
                    ("easyedu", "0"),
                )
            }
    except Exception:
        return {}


def save_config(values: dict[str, str]):
    if winreg is None:
        return
    try:
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, REG_PATH, 0, winreg.KEY_SET_VALUE) as key:
            for name, val in values.items():
                winreg.SetValueEx(key, name, 0, winreg.REG_SZ, val)
    except Exception:
        pass


def get_app_base_dir() -> str:
    if getattr(sys, "frozen", False) and getattr(sys, "executable", None):
        return os.path.dirname(os.path.abspath(sys.executable))
    if sys.argv and sys.argv[0]:
        return os.path.dirname(os.path.abspath(sys.argv[0]))
    return os.getcwd()


def build_output_paths(student_file_path: str, make_hwpx: bool):
    base_dir = get_app_base_dir()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_dir = os.path.join(base_dir, f"결과_{timestamp}")
    excel_path = os.path.join(out_dir, "반배치_결과.xlsx")
    hwpx_paths = None
    if make_hwpx:
        hwpx_paths = {
            "current": os.path.join(out_dir, "반배치_결과_현재반_기준.hwpx"),
            "assigned": os.path.join(out_dir, "반배치_결과_진급반_기준.hwpx"),
        }
    return out_dir, excel_path, hwpx_paths
