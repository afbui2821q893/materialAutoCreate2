#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
materialAutoModify.py —— 料号修改申请 自动改 PLM（reviseMaterialFromOA）

流程：
    1. 读取 toBeModified.xlsx（由 zctest003 从 OA 「料号修改申请」采集生成）
    2. 按「物料编码」分组，将每组要修改的字段汇成 items 数组
    3. 一次调用 PLM ERPIService.reviseMaterialFromOA 推送所有修改
    4. 打印 Results 里每条明细的执行结果；失败时在 console 输出原因

Excel 列结构（9 列，A:I）：
    申请人 | 申请日期 | 类型 | 序号 | 物料编码 | 修改前主体项 | 修改后主体项 | 修改原因 | 备注

PLM reviseMaterialFromOA 请求格式（items 数组）：
    {
        "userId": "CJ6149",
        "items": [
            {"itemId": "1090110065A", "fieldName": "Specification",
             "oldValue": "...", "newValue": "..."},
            {"itemId": "1090110065A", "fieldName": "Remark",
             "oldValue": "...", "newValue": "..."}
        ]
    }

依赖安装：
    pip install openpyxl

用法：
    set PLM_USERID=CJ6149& python materialAutoModify.py
"""

from __future__ import annotations

import json
import logging
import os
import sys
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook

# ------------------------------------------------------------------ 配置 --

BASE_DIR = Path(r"D:\pythonProjects\materialAutoCreate2")
INPUT_XLSX = BASE_DIR / "toBeModified.xlsx"

PLM_URL = "http://191.168.5.87:38080/axis2/services/ERPIService"
PLM_NS = "http://service.dcis"
PLM_OPERATION = "reviseMaterialFromOA"
PLM_TIMEOUT_SEC = 60
PLM_USER_ID = os.environ.get("PLM_USERID", "CJ6149").strip()

log = logging.getLogger("materialAutoModify")


# ------------------------------------------------------------------ 字段映射 --

# Excel 里的「类型」值 → PLM 字段名（reviseMaterialFromOA 用 fieldName 参数指定）。
# 后续如果 OA 里出现了新的"类型"枚举值，直接在这里补一行即可。
TYPE_TO_FIELD = {
    "规格": "Specification",
    "规格型号": "Specification",
    "备注": "Remark",
    "名称": "name$",
    "品名": "name$",
    "分类": "classification$",
    "来源码": "SourceType",
    "单位": "UOM",
    "品牌": "BRAND",
    "重量": "Weight",
    "材质": "Material",
}

# Excel 表头 → 列索引（0-based）
EXCEL_COL_INDEX = {
    "申请人": 0,
    "申请日期": 1,
    "类型": 2,
    "序号": 3,
    "物料编码": 4,
    "修改前主体项": 5,
    "修改后主体项": 6,
    "修改原因": 7,
    "备注": 8,
}


# ------------------------------------------------------------------ Excel --

def load_modify_rows(path: Path) -> list[dict]:
    """读取 toBeModified.xlsx 并转成标准化的字典列表。"""
    if not path.exists():
        raise FileNotFoundError(f"待修改 Excel 不存在: {path}")

    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if len(rows) < 2:
        log.warning("Excel 只有表头，无数据行")
        return []

    header = rows[0]
    # 校验关键字段是否存在
    for col in ("物料编码", "类型", "修改前主体项", "修改后主体项"):
        if col not in header:
            log.error("Excel 缺少必需列: %s（现有列: %s）", col, list(header))
            return []

    result: list[dict] = []
    for i, raw in enumerate(rows[1:], start=2):       # Excel 行号，便于日志定位
        if not any(raw):                              # 空行跳过
            continue
        row = dict(zip(header, raw))
        row["__excel_row__"] = i
        result.append(row)
    return result


# ------------------------------------------------------------------ PLM 接口 --

def call_plm_revise(items: list[dict]) -> list[dict]:
    """调用 PLM ERPIService.reviseMaterialFromOA。

    items 结构：[{"itemId": "xxx", "fieldName": "xxx",
                   "oldValue": "xxx", "newValue": "xxx"}, ...]

    返回 PLM Results 原始数组（每行对应一个 item 的执行结果）。
    真实返回结构参考 materialModifyTest.py + 实测：
        {"Success": true, "TotalCount": N,
         "Results": [{"Index": 1, "Message": "修改成功"},
                      {"Index": 2, "Message": "..."}]}
    """
    payload = {"userId": PLM_USER_ID, "items": items}
    json_param = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))

    body = f"""<?xml version="1.0" encoding="UTF-8"?>
<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"
                  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
                  xmlns:xsd="http://www.w3.org/2001/XMLSchema">
  <soapenv:Body>
    <ns1:{PLM_OPERATION} xmlns:ns1="{PLM_NS}">
      <ns1:jsonParam xsi:type="xsd:string">{escape(json_param)}</ns1:jsonParam>
    </ns1:{PLM_OPERATION}>
  </soapenv:Body>
</soapenv:Envelope>"""

    request = urllib.request.Request(
        PLM_URL,
        data=body.encode("utf-8"),
        headers={"Content-Type": "text/xml; charset=utf-8", "SOAPAction": ""},
        method="POST",
    )

    try:
        xml_bytes = urllib.request.urlopen(request, timeout=PLM_TIMEOUT_SEC).read()
    except urllib.error.HTTPError as exc:
        log.error("PLM HTTP %d: %s", exc.code, exc.read().decode("utf-8", "ignore")[:300])
        return []
    except Exception as exc:
        log.error("PLM 请求失败: %s", exc)
        return []

    try:
        root = ET.fromstring(xml_bytes)
        return_elem = next((e for e in root.iter() if e.tag.endswith("return")), None)
        if return_elem is None or not return_elem.text:
            log.error("SOAP 响应中找不到 return 节点")
            return []
        parsed = json.loads(return_elem.text)
    except (ET.ParseError, json.JSONDecodeError) as exc:
        log.error("SOAP XML 或 return JSON 解析失败: %s", exc)
        return []

    log.info("PLM 原始响应: %s", return_elem.text[:500])
    return parsed.get("Results", [])


# ------------------------------------------------------------------ 主流程 --

def build_revise_items(rows: list[dict]) -> tuple[list[dict], list[str]]:
    """把 Excel 行转成 PLM reviseMaterialFromOA 需要的 items 数组。

    返回 (items, warnings)：无法识别类型时加入 warnings，不生成 item。
    """
    items: list[dict] = []
    warnings: list[str] = []
    # PLM 数组要求 Index 字段（materialCreateTest.py 的样例有 Index），
    # reviseMaterialFromOA 示例没给 Index，但保险起见加上
    seq = 1
    for row in rows:
        item_id = str(row["物料编码"]).strip() if row["物料编码"] is not None else ""
        field_type = str(row["类型"]).strip() if row["类型"] is not None else ""
        old_value = str(row["修改前主体项"]).strip() if row["修改前主体项"] is not None else ""
        new_value = str(row["修改后主体项"]).strip() if row["修改后主体项"] is not None else ""

        if not item_id:
            warnings.append(f"Excel 第 {row['__excel_row__']} 行物料编码为空，跳过")
            continue
        if field_type not in TYPE_TO_FIELD:
            warnings.append(
                f"Excel 第 {row['__excel_row__']} 行类型={field_type!r} 未收录，跳过"
                f"（已收录: {list(TYPE_TO_FIELD.keys())}）")
            continue
        if not old_value and not new_value:
            warnings.append(f"Excel 第 {row['__excel_row__']} 行新值旧值都为空，跳过")
            continue
        if not old_value:
            warnings.append(
                f"Excel 第 {row['__excel_row__']} 行 oldValue 为空，PLM 要求"
                f" oldValue 必须与系统里当前存储的值完全一致，跳过。"
                f" 请核对 PLM 里该字段的原值后再填。")
            continue

        items.append({
            "Index": seq,
            "itemId": item_id,
            "fieldName": TYPE_TO_FIELD[field_type],
            "oldValue": old_value,
            "newValue": new_value,
        })
        seq += 1

    return items, warnings


def run() -> int:
    rows = load_modify_rows(INPUT_XLSX)
    log.info("读取到 %d 条 Excel 行", len(rows))
    if not rows:
        log.error("无可用数据，退出")
        return 1

    items, warnings = build_revise_items(rows)
    for w in warnings:
        log.warning(w)

    if not items:
        log.error("没有能转成 PLM 请求的字段，退出")
        return 1

    log.info("构造 PLM 修改请求 %d 项（userId=%s）", len(items), PLM_USER_ID)
    # 按物料编码分组汇总，方便 console 直观预览"将要改什么"
    by_code: dict[str, list[str]] = {}
    for it in items:
        by_code.setdefault(it["itemId"], []).append(
            f"{it['fieldName']}: {it['oldValue']!r} → {it['newValue']!r}")
    for code, changes in by_code.items():
        log.info("  料号 %s:", code)
        for c in changes:
            log.info("    - %s", c)

    results = call_plm_revise(items)
    if not results:
        log.error("PLM 无响应或全部失败")
        return 1

    ok = fail = 0
    # PLM reviseMaterialFromOA 返回真实结构：
    #   Results 每项含 itemId / fieldName / Message，Index 是 0-based
    # 用 (itemId, fieldName) 做键对齐，不能靠 zip 顺序——PLM 可能内部重排。
    result_by_key = {
        (raw.get("itemId"), raw.get("fieldName")): raw
        for raw in results
    }
    for item in items:
        raw = result_by_key.get((item["itemId"], item["fieldName"]))
        msg = str(raw.get("Message", "") if raw else "(未返回)").strip()
        if not raw:
            fail += 1
            log.error("  ❌ %s %s PLM 未返回结果", item["itemId"], item["fieldName"])
        elif "成功" in msg or msg == "":
            # 实测成功时 Message 通常是空串或包含"成功"；
            # 外层也有 parsed.Success 判定，但以每条明细的 Message 为准更细粒度。
            ok += 1
            log.info("  ✅ %s %s %s", item["itemId"], item["fieldName"],
                     msg or "修改成功")
        else:
            fail += 1
            log.error("  ❌ %s %s 失败: %s", item["itemId"], item["fieldName"], msg)
            if "修改前值与系统不匹配" in msg:
                log.error("     → oldValue 必须与 PLM 系统里当前存储的值完全一致"
                          "（包括全半角标点），请核对系统原值后重填 Excel。")
    log.info("统计: 共 %d 项，成功 %d，失败 %d", len(items), ok, fail)
    return 0 if fail == 0 else 1


def main() -> int:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )
    return run()


if __name__ == "__main__":
    sys.exit(main())
