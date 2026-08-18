"""run_tests.py — 統一測試入口，依序跑完所有 test_*.py 並彙總結果。

用法:
    python run_tests.py

先跑 demo_run.py 產生 test_gui_logic.py / test_gui_smoke.py 需要的共用測試資料
（test_sap_reconcile.py 不依賴這份資料，自己合成，沒有也能跑），
接著依序執行每個 test_*.py，任何一個回傳非 0 就視為失敗，
最後印出總表；只要有一個測試檔失敗，整體結束碼就是 1。
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).parent

TEST_FILES = [
    "test_gui_logic.py",
    "test_gui_smoke.py",
    "test_sap_reconcile.py",
    "test_sap_import_mapper.py",
    "test_regression_fixes.py",
]


def run(script: str) -> bool:
    print(f"\n{'=' * 60}\n>> {script}\n{'=' * 60}")
    r = subprocess.run([sys.executable, str(HERE / script)], cwd=HERE)
    return r.returncode == 0


def main() -> int:
    print(f"{'=' * 60}\n>> demo_run.py（產生共用測試資料）\n{'=' * 60}")
    demo_ok = subprocess.run([sys.executable, str(HERE / "demo_run.py")], cwd=HERE).returncode == 0
    if not demo_ok:
        print("[警告] demo_run.py 失敗，仍繼續跑各測試檔（可能因缺資料而失敗）", file=sys.stderr)

    results = {name: run(name) for name in TEST_FILES}

    print(f"\n{'=' * 60}\n總結\n{'=' * 60}")
    for name, ok in results.items():
        print(f"  {'PASS' if ok else 'FAIL'}  {name}")

    return 0 if all(results.values()) else 1


if __name__ == "__main__":
    raise SystemExit(main())
