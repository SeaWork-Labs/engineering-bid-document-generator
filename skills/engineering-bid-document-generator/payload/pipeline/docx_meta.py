# -*- coding: utf-8 -*-
"""docx 元数据清洗（**zip 级最小改写**）。

## 为什么单独成模块

`PageTruthStage`（测页数）与 `entry.py`（收尾）都要调它，而 entry 又 import stage ——
放 entry 里会形成循环 import。抽出来两边共用。

## 为什么不能用 python-docx 的 `doc.save()`

2026-10-27 事故：原实现 `Document(path).save(path)` **重写整个 package**，
而这一步跑在页数实测**之后**，于是
「报告写 59 页 PASS（sha 26d976ec / 66888 B），磁盘交付 49 页（sha e0bce9f3 / 68752 B）」。

虽然 python-docx 的二次保存本身幂等（同一文件 49→49 页、字节数不变），
但它改变了文件的**身份**（sha256 / zip 成员顺序 / 压缩参数）。
只要"测页数"和"交付文件"不是同一个字节序列，报告就不可复核。

现在：只替换 `docProps/core.xml` 与 `docProps/app.xml` 里的字段文本，
其余成员**逐字节原样复制**；**无字段可清时一个字节都不动**。

⚠️ 即便如此，重写 zip 仍会改变 sha256（压缩时间戳）。所以本函数
**必须排在页数实测之前** —— 由 `PageTruthStage` 统一调度，顺序固定为
「表格加固 → 元数据清洗 → 测页数」。
"""
from __future__ import annotations

import io
import logging
import os
import re
import zipfile

log = logging.getLogger(__name__)


def sanitize_docx_metadata(path: str) -> dict:
    """清除 author / lastModifiedBy / title / Company；返回 ``{'changed': bool, ...}``。"""
    if not path or not os.path.exists(path):
        return {"changed": False, "reason": "文件不存在"}

    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            payload: dict[str, bytes] = {}

            if "docProps/core.xml" in names:
                core = z.read("docProps/core.xml").decode("utf-8", "ignore")
                new_core = core
                for tag in ("dc:creator", "cp:lastModifiedBy", "dc:title"):
                    new_core = re.sub(
                        rf"(<{tag}\b[^>]*>)(.*?)(</{tag}>)", r"\1\3", new_core, flags=re.S
                    )
                if new_core != core:
                    payload["docProps/core.xml"] = new_core.encode("utf-8")

            if "docProps/app.xml" in names:
                app = z.read("docProps/app.xml").decode("utf-8", "ignore")
                new_app = re.sub(
                    r"(<Company\b[^>]*>)(.*?)(</Company>)", r"\1\3", app, flags=re.S
                )
                if new_app != app:
                    payload["docProps/app.xml"] = new_app.encode("utf-8")

            if not payload:
                # 已无可清字段 → 一个字节都不动，sha256 保持稳定
                return {"changed": False, "fields": []}

            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as out:
                for item in z.infolist():
                    out.writestr(item, payload.get(item.filename) or z.read(item.filename))

        with open(path, "wb") as f:
            f.write(buf.getvalue())
        return {"changed": True, "fields": sorted(payload)}
    except Exception as e:  # noqa: BLE001 — 清洗失败不阻断交付
        log.warning("文档元数据清洗跳过（不影响生成）: %s", e)
        return {"changed": False, "reason": f"{type(e).__name__}: {e}"}
