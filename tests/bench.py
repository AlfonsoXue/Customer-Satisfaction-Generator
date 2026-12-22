# -*- coding: utf-8 -*-
"""基準測試：以合成的大型問卷資料量測產製時間、記憶體，並確認各版本輸出相同。

  python tests/bench.py                         目前版本：FULL(2 個月) 與 DATA_ONLY(加入第 3 個月)
  python tests/bench.py 279fed1 .               與 v3.3.1 比較(舊版較久，約需數分鐘)
  python tests/bench.py 279fed1 . --surveys 2000 -n 3
參數為 git 版本或資料夾；每次都以全新程序執行，與 GUI 相同走 run_job()。
"""
import argparse
import os
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

import evakit as kit

RUN = """import sys
sys.path.insert(0, sys.argv[1])
import build_dashboard as b
class Conn:
    def send(self, m):
        if m[0] == "done" and m[1]:
            sys.__stderr__.write(m[1]); sys.exit(3)
    def close(self): pass
b.run_job(Conn(), {})
try:
    peak = [int(x.split()[1]) // 1024 for x in open("/proc/self/status") if x.startswith("VmHWM")][0]
except OSError:                                              # 非 Linux：不量記憶體
    peak = 0
sys.__stdout__.write(str(peak))
"""


def run(folder, inputs, out, mode):
    env = {k: v for k, v in os.environ.items() if not k.startswith("EVA_")}
    env.update(EVA_INPUT_FILES=os.pathsep.join(inputs), EVA_OUTPUT_FILE=str(out), EVA_UPDATE_MODE=mode,
               EVA_CLEAN="auto", EVA_CLEAN_SAVE="0", PYTHONIOENCODING="utf-8", PYTHONDONTWRITEBYTECODE="1")
    t = time.perf_counter()
    p = subprocess.run([sys.executable, "-c", RUN, str(folder)], env=env, capture_output=True, text=True, encoding="utf-8")
    if p.returncode:
        sys.exit(p.stderr)
    return time.perf_counter() - t, int(p.stdout or 0)


def parts(path):
    """活頁簿內每個檔案的內容(略過存檔時間)。"""
    with zipfile.ZipFile(path) as z:
        return {n: re.sub(rb"\d{4}-\d\d-\d\dT[\d:]+Z", b"", z.read(n)) if n == "docProps/core.xml" else z.read(n)
                for n in z.namelist()}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("versions", nargs="*", default=["."])
    ap.add_argument("-n", type=int, default=1, help="每項重複次數，取中位數")
    ap.add_argument("--surveys", type=int, default=17500, help="每月問卷份數(每份 5 題)")
    a = ap.parse_args()
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        print(f"產生 3 個月、每月 {a.surveys:,} 份問卷 ...", flush=True)
        months = [kit.write_export(tmp / f"m{m}.xlsx", kit.random_surveys(m * 100000, a.surveys, seed=m, months=(m,), reasons=29))
                  for m in (1, 2, 3)]
        first, base = {}, None
        for i, ver in enumerate(a.versions):
            folder = kit.REPO if ver == "." else Path(ver).resolve()
            if not (folder / "build_dashboard.py").exists():
                folder = tmp / f"v{i}"
                folder.mkdir()
                src = kit.git_show(ver)
                if src is None:
                    sys.exit(f"找不到版本 {ver}")
                (folder / "build_dashboard.py").write_bytes(src)
            for mode, inputs in (("FULL", months[:2]), ("DATA_ONLY", months[2:])):
                got = []
                for _ in range(a.n):
                    out = tmp / f"{i}_{mode}.xlsx"
                    if mode == "DATA_ONLY":
                        shutil.copy(base, out)
                    got.append(run(folder, inputs, out, mode))
                sec, mem = statistics.median(g[0] for g in got), max(g[1] for g in got)
                note = ""
                if i == 0:
                    first[mode] = (sec, parts(out))
                else:
                    note = f"  {first[mode][0] / sec:.1f} 倍  輸出{'相同' if parts(out) == first[mode][1] else '不同！'}"
                if mode == "FULL" and base is None:
                    base = tmp / "base.xlsx"
                    shutil.copy(out, base)
                print(f"{ver:>10}  {mode:<9} {sec:6.1f} 秒  {mem:5d} MB{note}", flush=True)


if __name__ == "__main__":
    main()
