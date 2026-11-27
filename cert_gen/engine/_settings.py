# -*- coding: utf-8 -*-
"""配置读写（便携：优先 exe 同目录 config.json）。"""
from __future__ import annotations

import json
import os

from ._paths import config_path

DEFAULTS: dict = {
    # 生成后是否用本机 Word 导出 PDF（没装 Word 的电脑用不了，故默认关闭）
    "auto_pdf": False,
    # 是否按学院顺序 + 年级排序
    "sort_people": False,
    # 学院顺序清单（每行一个学院，未列出的排在最后）
    "college_order": [],
    # 上次使用的目录
    "last_input_dir": "",
    "last_output_dir": "",
}


def load_settings() -> dict:
    cfg = dict(DEFAULTS)
    try:
        p = config_path()
        if os.path.isfile(p):
            with open(p, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                cfg.update({k: v for k, v in data.items() if k in DEFAULTS})
    except Exception:
        pass
    return cfg


def save_settings(data: dict) -> None:
    try:
        p = config_path()
        os.makedirs(os.path.dirname(p), exist_ok=True)
        merged = load_settings()
        merged.update({k: v for k, v in (data or {}).items() if k in DEFAULTS})
        with open(p, "w", encoding="utf-8") as f:
            json.dump(merged, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
