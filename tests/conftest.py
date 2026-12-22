# -*- coding: utf-8 -*-
"""執行方式見 test_golden.py 開頭說明；一般： python -m pytest tests"""
import os
import sys
import tempfile
from pathlib import Path

import pytest

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))

import evakit as kit  # noqa: E402

os.environ.setdefault("HYPOTHESIS_STORAGE_DIRECTORY", os.path.join(tempfile.gettempdir(), "eva-hypothesis"))  # 不在專案內留檔
try:
    from hypothesis import HealthCheck, settings
    settings.register_profile("eva", deadline=None, database=None, derandomize=True, print_blob=False,
                              suppress_health_check=list(HealthCheck))
    settings.load_profile("eva")
except ImportError:
    collect_ignore = ["test_properties.py"]


@pytest.fixture
def build(tmp_path):
    """build(問卷清單或多份清單, ...) → 輸出檔路徑；build.log 為最後一次的處理記錄。"""
    state = {"n": 0}

    def _build(*months, out="out.xlsx", mode="FULL", engine=kit.ENGINE, progress=None, write=None, **env):
        files = []
        for surveys in months:
            state["n"] += 1
            files.append(kit.write_export(tmp_path / f"DataExport{state['n']}.xlsx", surveys, **(write or {})))
        _build.log = kit.run_engine(files, tmp_path / out, mode, engine=engine, progress=progress, **env)
        return tmp_path / out
    return _build


@pytest.fixture
def old_engine(tmp_path):
    """取得舊版引擎；沒有 git 歷史時略過測試。"""
    def _get(rev):
        path = kit.engine_source(rev, tmp_path)
        if path is None:
            pytest.skip(f"沒有 git 歷史版本 {rev}")
        return path
    return _get


@pytest.fixture
def recalc(tmp_path):
    if not kit.SOFFICE:
        pytest.skip("未安裝 LibreOffice，無法獨立重算")
    return lambda cases: kit.recalc(cases, tmp_path)
