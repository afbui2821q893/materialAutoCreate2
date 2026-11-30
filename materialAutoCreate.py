#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
materialAutoCreate.py —— 料号申请 自动化全流程（采集 + PLM 创建 + 回填编码）

合并自 zctest001（采集）+ materialCreateTest（PLM 接口）+ zctest002（回填）：
    1. 登录 OA → 搜索「料号申请」待处理列表
    2. 逐条打开详情页（每条一个新标签页，跑完保持打开，留给用户手动提交）
    3. 解析明细表 → 清洗字段 → 调用 PLM ERPIService 创建物料
    4. 取接口返回的料号，校验「前 6 位是否匹配分类」，不匹配时 console 提示
    5. 创建成功且校验通过 → 填入对应的料号输入框（填入前先清空旧值）
    6. 创建失败 / 分类不匹配 → 不填，console 输出原因，继续下一行
    7. 所有申请处理完后浏览器保持打开，用户手动提交/关闭

依赖安装：
    pip install playwright
    playwright install chromium

用法：
    set OA_USERNAME=xxx& set OA_PASSWORD=yyy& set PLM_USERID=CJ6149& python materialAutoCreate.py
    set HEADLESS=1  可切换无头模式
"""

from __future__ import annotations

import getpass
import json
import logging
import os
import re
import sys
import time
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from pathlib import Path
from xml.sax.saxutils import escape

from playwright.sync_api import TimeoutError as PWTimeoutError
from playwright.sync_api import sync_playwright

# ------------------------------------------------------------------ 配置 --

BASE_DIR = Path(r"D:\pythonProjects\materialAutoCreate2")

OA_URL = (
    "http://191.168.5.50:8001/wui/index.html#/main/workflow/listDoing"
    "?menuIds=1,13&menuPathIds=1,13"
)
PROCESS_TITLE = "料号申请"

# PLM SOAP 接口
PLM_URL = "http://191.168.5.87:38080/axis2/services/ERPIService"
PLM_NS = "http://service.dcis"
PLM_CLASS_NAME = "CGJ"            # ERP 物料分类代号
MACHINE_MODEL = "CZ采购件"         # MRP 机型
SOURCE_TYPE = "M"                 # 来源码固定值（不再从 OA 读取，统一写 M）
PLM_USER_ID = os.environ.get("PLM_USERID", "CJ6149").strip()

HEADLESS = os.environ.get("HEADLESS", "0") == "1"

PAGE_TIMEOUT_MS = 30_000
POPUP_TIMEOUT_MS = 5_000
DETAIL_TIMEOUT_MS = 20_000
NEW_TAB_TIMEOUT_MS = 15_000
PLM_TIMEOUT_SEC = 60
# 料号回填后的回读校验：每次填完等多久确认值真的落进输入框
FILL_VERIFY_TIMEOUT_MS = 15_000
FILL_RETRY_INTERVAL_MS = 500
FILL_MAX_ATTEMPTS = 3
# 全部料号写入后，需要保持匹配的最短时长（防页面重渲染把值冲掉）
FILL_STABLE_MS = 1_200
# 搜索结果确认：轮询间隔 / 判定"稳定"所需时长 / 点击后最小等待
SEARCH_POLL_MS = 250
SEARCH_SETTLE_MS = 1_200
SEARCH_MIN_WAIT_MS = 800

# 列表页每行的第 2 列（流程标题），点击可打开详情
ROW_CELL_SELECTOR = "tbody.ant-table-tbody tr.ant-table-row td:nth-child(2)"
# 详情页里料号输入框（对应 zctest002 的输入选择器）
CODE_INPUT_SELECTOR = "input.wf-input-field11039"
# 有附件则整单跳过（对应原 field11036 附件字段）
ATTACHMENT_SELECTOR = "div.field11036_swapDiv .wea-upload-list-item-filesize"

# 详情页明细表字段 -> 候选 CSS 选择器列表（按顺序尝试，取第一个非空结果）。
# 分类是异步渲染字段，给出多层兜底；其余字段渲染稳定，一个选择器即可。
# 来源码不再从 OA 读取，统一写 SOURCE_TYPE 常量。
DETAIL_FIELDS = {
    "name":           ("td.detail_1_3_3.etype_3 > div > span > span",),
    "classification": ("td.detail_1_3_4.etype_3 a",
                       "td.detail_1_3_4.etype_3 > div > span > span",
                       "td.detail_1_3_4.etype_3"),
    "specification":  ("td.detail_1_3_5.etype_3 > div > span > span",),
    "brand":          ("td.detail_1_3_6.etype_3 > div > span > span",),
    "unit":           ("td.detail_1_3_7.etype_3 > div > span > span",),
    "weight":         ("td.detail_1_3_9.etype_3 > div > span > span",),
    "material":       ("td.detail_1_3_10.etype_3 > div > span > span",),
    "remark":         ("td.detail_1_3_11.etype_3 > div > span > span",),
    "instruction":    ("td.detail_1_3_12.etype_3 > div > span > span",),
}

# 必须有值的字段，异步字段短时重读时优先保证这些能读到
REQUIRED_FIELDS = {"classification", "unit"}
FIELD_RETRY_TIMEOUT_MS = 6_000   # 单字段最多等多久（毫秒）

# 单位映射表：页面单位值（为其子串）-> 表尾 [CODE] 中的标准单位码
UNIT_LIST = [
    "件（本、批、盆、束、项、次、个、件、只、支、栋、辆）[PCS]",
    "台[SET]",
    "套[SUIT]",
    "升[L]",
    "条（根）[SLIP]",
    "张(块、板)[SHEET]",
    "箱[BOX]",
    "卷[ROL]",
    "管[TUBE]",
    "瓶（罐）[BOT]",
    "盒[CAS]",
    "袋（包）[BAG]",
    "桶[BU]",
    "米[M]",
    "克[G]",
    "千克[KG]",
    "平方米[M2]",
    "毫米[MM]",
    "排[ROW]",
    "组[GROUP]",
    "小时[H]",
    "毫升[ML]",
    "吨[T]",
    "瓦[W]",
    "双[SHA]",
]

log = logging.getLogger("materialAutoCreate")


# ------------------------------------------------------------------ 数据 --

@dataclass
class MaterialRow:
    """一行物料（与 SOAP 接口 items 数组的单项一一对应）。"""
    index: int
    name: str
    classification: str          # 6 位分类编码（用于分类一致性校验）
    specification: str
    brand: str
    unit: str
    machine_model: str
    weight: str
    material: str
    remark: str

    def to_soap_item(self) -> dict:
        """转成 PLM SOAP 请求 items 数组里的一个元素。

        字段名以 materialCreateTest.py 里的 SOAP 样例为准：
            classification$ / SourceType / MRPJX / name$ / Specification / BRAND / UOM / Remark
        SourceType 不读 OA，固定为 SOURCE_TYPE 常量。
        """
        return {
            "Index": self.index,
            "name$": self.name,
            "classification$": self.classification,
            "Specification": self.specification,
            "BRAND": self.brand,
            "UOM": self.unit,
            "SourceType": SOURCE_TYPE,
            "MRPJX": self.machine_model,
            "Weight": self.weight,
            "Material": self.material,
            "Remark": self.remark,
        }


@dataclass
class PLMMaterialResult:
    """PLM 接口对单行明细的处理结果。"""
    index: int
    success: bool
    material_code: str = ""       # 创建成功时由接口返回
    message: str = ""             # 成功时为空，失败时存原因
    classification: str = ""      # 便于后续分类一致性校验


# -------------------------------------------------------------- 清洗工具 --

def q2b(ch: str) -> str:
    """单字符全角转半角。"""
    code = ord(ch)
    if code == 0x3000:
        return " "
    code -= 0xFEE0
    if 0x20 <= code <= 0x7E:
        return chr(code)
    return ch


def q2b_str(text: str) -> str:
    return "".join(q2b(ch) for ch in text)


def clean_text(text: str, space_replacement: str) -> str:
    """先全角转半角，再做符号替换。

    OA 单元格常用 &nbsp; 占位，取到的是 U+00A0，普通 replace(" ") 匹配不到，
    所以先把所有 Unicode 空白统一成半角空格再替换。
    """
    text = q2b_str(text.strip())
    text = re.sub(r"\s+", " ", text)
    return text.replace(" ", space_replacement).replace("*", "x")


def normalize_unit(unit: str) -> str:
    """页面单位 -> 标准单位码（只保留大写英文）。

    单位不在映射表里时不能留空——PLM 的单位是必填项，空值会导致整条物料
    创建失败，所以统一兜底为 PCS。
    """
    unit = q2b_str(unit.strip())
    if unit in ("g", "G", "克"):
        return "G"
    for pattern in UNIT_LIST:
        if unit in q2b_str(pattern):
            return re.search(r"[A-Za-z0-9]+", pattern).group().upper()

    log.warning("  单位不在映射表中: %r，按默认单位 PCS 写入", unit)
    return "PCS"


# -------------------------------------------------------------- PLM 接口 --

def call_plm_create(items: list[dict]) -> list[PLMMaterialResult]:
    """调用 PLM ERPIService.createMaterialFromOA 创建物料。

    返回值按索引对齐传入 items；SOAP 响应格式以 materialCreateTest.py 为准：
        <return>{"Results": [...]}</return>
    Results 数组每项至少包含 Index、Success、MaterialCode（或 Message）三个字段。
    """
    payload = {
        "userId": PLM_USER_ID,
        "className": PLM_CLASS_NAME,
        "items": items,
    }
    json_param = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))

    body = f"""<?xml version="1.0" encoding="UTF-8"?>
<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"
                  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
                  xmlns:xsd="http://www.w3.org/2001/XMLSchema">
  <soapenv:Body>
    <ns1:createMaterialFromOA xmlns:ns1="{PLM_NS}">
      <ns1:jsonParam xsi:type="xsd:string">{escape(json_param)}</ns1:jsonParam>
    </ns1:createMaterialFromOA>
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
        http_ok = True
    except urllib.error.HTTPError as exc:
        xml_bytes = exc.read()
        http_ok = False
        log.error("PLM HTTP %d", exc.code)
    except Exception as exc:
        log.error("PLM 请求失败: %s", exc)
        # 接口根本打不通时，所有行标记为失败
        return [PLMMaterialResult(index=it["Index"], success=False, message=str(exc))
                for it in items]

    try:
        root = ET.fromstring(xml_bytes)
        return_elem = next((e for e in root.iter() if e.tag.endswith("return")), None)
        if return_elem is None or not return_elem.text:
            log.error("PLM 响应中找不到 return 节点: %s", xml_bytes[:300])
            return [PLMMaterialResult(index=it["Index"], success=False,
                                       message="SOAP 响应无 return 节点")
                    for it in items]

        parsed = json.loads(return_elem.text)
        raw_results = parsed.get("Results", [])
        if not raw_results:
            log.error("PLM 返回 Results 为空，原始响应: %s", return_elem.text[:300])
            return [PLMMaterialResult(index=it["Index"], success=False,
                                       message="接口返回 Results 为空")
                    for it in items]
    except ET.ParseError as exc:
        log.error("SOAP XML 解析失败: %s", exc)
        return [PLMMaterialResult(index=it["Index"], success=False,
                                   message=f"SOAP XML 解析失败: {exc}")
                for it in items]
    except json.JSONDecodeError as exc:
        log.error("PLM return 节点不是合法 JSON: %s", exc)
        return [PLMMaterialResult(index=it["Index"], success=False,
                                   message=f"return 节点 JSON 解析失败: {exc}")
                for it in items]

    results: list[PLMMaterialResult] = []
    for raw, soap_item in zip(raw_results, items):
        # PLM 返回真实结构：每行只有 Index / Message / ID
        # - 成功与否：Message 包含"成功"即为成功（失败时 Message 是失败原因）
        # - 料号字段名：ID（原始字段）
        msg = (raw.get("Message") or raw.get("message") or "").strip()
        # 兼容旧假设的 MaterialCode / Code 兜底，但以 ID 为主
        code = (raw.get("ID") or raw.get("id") or
                raw.get("MaterialCode") or raw.get("Code") or "").strip()
        success = "成功" in msg and bool(code)
        results.append(PLMMaterialResult(
            index=raw.get("Index", soap_item["Index"]),
            success=success,
            material_code=code,
            message=msg,
            classification=soap_item.get("classification$", ""),
        ))
    log.info("PLM Results 原始: %s", json.dumps(raw_results, ensure_ascii=False))
    return results


# -------------------------------------------------------------- 页面交互 --

def login(page, username: str, password: str) -> None:
    log.info("打开 OA 并登录")
    page.goto(OA_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT_MS)
    page.fill("#loginid", username)
    page.fill("#userpassword", password)
    page.click("#submit")
    page.wait_for_load_state("domcontentloaded")

    try:
        page.locator(".anticon-cross").first.click(timeout=POPUP_TIMEOUT_MS)
    except PWTimeoutError:
        log.debug("未出现提示浮层，跳过关闭")
    page.reload(wait_until="domcontentloaded")


def _read_row_texts(page) -> list[str]:
    """读取当前列表所有行的标题文本（用于判断表格内容是否还在变化）。"""
    return [t.strip() for t in page.locator(ROW_CELL_SELECTOR).all_text_contents()]


def _spinner_visible(page) -> bool:
    return page.locator(".ant-spin-spinning").count() > 0


def wait_search_settled(page, before: list[str],
                        timeout_ms: int = DETAIL_TIMEOUT_MS) -> list[str]:
    """等搜索结果真正渲染完毕，返回最终列表内容。

    只判断"内容和搜索前不同"并不可靠：搜索请求返回之前，旧的表格可能还在
    继续渲染，行数会从已渲染的几行涨到全量（曾出现实际 2 条、却读到 11 条）。
    所以改用"内容稳定"作为收敛条件：
      1. 点击后先等一小段时间，让请求发出去、loading 遮罩有机会出现；
      2. 每 SEARCH_POLL_MS 读一次行文本，内容一变就重置稳定计时；
      3. loading 消失、且内容连续 SEARCH_SETTLE_MS 不再变化，才认为渲染完成。
    """
    deadline = time.monotonic() + timeout_ms / 1000
    started = time.monotonic()
    last = _read_row_texts(page)
    stable_since = time.monotonic()
    spinner_seen = False

    while True:
        page.wait_for_timeout(SEARCH_POLL_MS)
        now = time.monotonic()
        spinning = _spinner_visible(page)
        if spinning:
            spinner_seen = True
            stable_since = now          # loading 期间不算稳定

        current = _read_row_texts(page)
        if current != last:
            last = current
            stable_since = now
            continue

        settled = (now - stable_since) * 1000 >= SEARCH_SETTLE_MS
        waited_enough = (now - started) * 1000 >= SEARCH_MIN_WAIT_MS
        # 内容一直没变时，要求至少完整观察过一个 loading 周期，避免请求还没
        # 发出去就按旧列表收工
        observed_load = spinner_seen or (now - started) * 1000 >= SEARCH_SETTLE_MS * 2

        if settled and waited_enough and not spinning and observed_load:
            empty = page.locator(".ant-table-placeholder").count() > 0
            if current or empty:
                if current == before:
                    log.info("搜索结果与搜索前一致（均为 %d 条）", len(current))
                else:
                    log.info("搜索结果已刷新，共 %d 条", len(current))
                return current

        if now >= deadline:
            log.warning("等待搜索结果稳定超时，按当前列表继续（共 %d 条）", len(current))
            return current


def search_pending_requests(page) -> None:
    log.info("高级搜索: %s / 待处理", PROCESS_TITLE)
    page.locator(".wea-advanced-search").first.click()
    page.fill("#requestname--1", PROCESS_TITLE)

    page.click("#weaSelect_3 .ant-select-selection-selected-value")
    page.locator("li[title='待处理']").first.click()

    search_btn = page.locator("button.ant-btn-primary").filter(
        has_text=re.compile(r"^\s*搜\s*索\s*$"))
    if search_btn.count() == 0:
        search_btn = page.get_by_role(
            "button", name=re.compile(r"^\s*搜\s*索\s*$"))

    # 点击前先抓一份快照，仅用于日志判断结果是否真的变化
    before = _read_row_texts(page)
    search_btn.first.click()
    wait_search_settled(page, before)


def open_detail(context, page, cell) -> tuple[object, bool]:
    """点击列表行打开详情页。

    优先在新标签页打开；返回 (detail, is_new_tab)。
    5 秒无响应时补一次双击（泛微部分列表是双击打开）。
    """
    link = cell.locator("a").first
    target = link if link.count() > 0 else cell
    log.info("  点击行: %s（%s）",
             cell.inner_text().strip().replace("\n", " ")[:40],
             "标题链接" if target is link else "单元格")

    pages_before = len(context.pages)
    url_before = page.url
    start = time.monotonic()
    dbl_clicked = False
    target.click()

    while time.monotonic() - start < NEW_TAB_TIMEOUT_MS / 1000:
        if len(context.pages) > pages_before:
            log.info("  详情页已在新标签页打开")
            return context.pages[-1], True
        if page.url != url_before:
            log.info("  详情页在当前标签页打开")
            return page, False
        if (page.locator(CODE_INPUT_SELECTOR).count() > 0
                or page.locator(ATTACHMENT_SELECTOR).count() > 0):
            log.info("  详情页在当前标签页打开")
            return page, False

        if not dbl_clicked and time.monotonic() - start >= 5:
            log.warning("  单击无响应，尝试双击")
            target.dblclick()
            dbl_clicked = True
        page.wait_for_timeout(500)

    raise PWTimeoutError(
        f"点击后无响应（pages={len(context.pages)}，url={page.url}）")


def back_to_list(page) -> None:
    """详情在当前标签页打开后返回列表；表格没恢复时重新搜索。"""
    try:
        page.go_back(wait_until="domcontentloaded")
        page.wait_for_selector(
            "tbody.ant-table-tbody tr.ant-table-row, .ant-table-placeholder",
            timeout=DETAIL_TIMEOUT_MS,
        )
    except PWTimeoutError:
        log.warning("  返回列表失败，重新执行搜索")
        try:
            search_pending_requests(page)
        except Exception:
            log.exception("  重新搜索失败，后续申请可能无法处理")


def _pick(detail, selectors: tuple[str, ...], expect: int) -> list[str]:
    """按候选顺序取列文本：优先列数与 expect 一致的选择器，否则取第一个非空。"""
    fallback: list[str] | None = None
    for selector in selectors:
        texts = detail.locator(selector).all_text_contents()
        if not texts:
            continue
        if expect <= 0 or len(texts) == expect:
            return texts
        fallback = fallback or texts
    return fallback if fallback is not None else []


def parse_detail(detail) -> list[MaterialRow] | None:
    """解析一条申请的明细表。

    返回 None 表示带附件（按原逻辑整单跳过）。
    """
    # 等明细表渲染完成（先用 name 列确定行数）
    detail.wait_for_selector(
        DETAIL_FIELDS["name"][0].split(">")[0].strip(),
        timeout=DETAIL_TIMEOUT_MS,
    )

    if detail.locator(ATTACHMENT_SELECTOR).count() > 0:
        log.info("  该申请带附件，跳过")
        return None

    # 先抓一轮，确定行数
    values: dict[str, list[str]] = {"name": _pick(detail, DETAIL_FIELDS["name"], 0)}
    expected = len(values["name"])
    if expected == 0:
        log.info("  明细表无数据行，跳过")
        return []

    deadline = time.monotonic() + FIELD_RETRY_TIMEOUT_MS / 1000
    while True:
        ok = True
        for key, selectors in DETAIL_FIELDS.items():
            if key == "name":
                continue
            texts = _pick(detail, selectors, expected)
            values[key] = texts
            if key in REQUIRED_FIELDS and not texts:
                ok = False
        if ok:
            break
        if time.monotonic() >= deadline:
            log.warning("  重试超时，部分异步字段仍未渲染完成，按空值补齐")
            break
        detail.wait_for_timeout(300)

    # 最终规整：确保所有字段列数一致，空列补齐
    for key in DETAIL_FIELDS:
        if key == "name":
            continue
        texts = values.get(key, [])
        if not texts:
            log.warning("  字段 %s 未匹配到内容，按空值写入", key)
            values[key] = [""] * expected
        elif len(texts) != expected:
            log.warning("  字段 %s 列数 %d != 行数 %d，按空值补齐",
                        key, len(texts), expected)
            values[key] = [""] * expected

    rows: list[MaterialRow] = []
    for i in range(expected):
        remark = values["remark"][i].strip()
        instruction = values["instruction"][i].strip()
        if remark == "" and instruction != "":
            remark = instruction

        rows.append(MaterialRow(
            index=i + 1,
            name=clean_text(values["name"][i], "_"),
            classification=q2b_str(values["classification"][i].strip()),
            specification=clean_text(values["specification"][i], "_"),
            brand=clean_text(values["brand"][i], "_"),
            unit=normalize_unit(values["unit"][i]),
            machine_model=MACHINE_MODEL,
            weight=q2b_str(values["weight"][i].strip()),
            material=q2b_str(values["material"][i].strip()),
            remark=q2b_str(remark),
        ))
    return rows


def fill_code_item(box, code: str, attempts: int = FILL_MAX_ATTEMPTS) -> bool:
    """向单个料号输入框填入料号，并回读确认真的写进去了。

    泛微的自定义输入组件在已有值时会把 fill 当成继续输入，导致料号拼在旧值
    后面；这里先点击聚焦、Ctrl+A 全选、Delete 清空，再 fill 写入。
    另外组件在异步重渲染时可能把刚填入的值清掉，所以写完要回读校验，
    不一致就重试；返回是否最终写入成功。
    """
    for attempt in range(1, attempts + 1):
        box.click()
        box.press("Control+A")
        box.press("Delete")
        box.fill(code)
        try:
            if box.input_value(timeout=2_000).strip() == code:
                return True
        except PWTimeoutError:
            pass
        if attempt < attempts:
            log.warning("  料号 %s 第 %d 次填入后回读不一致，重试", code, attempt)
    return False


def wait_detail_data_ready(detail) -> None:
    """等详情页的数据加载完成（表单被服务端数据回填/重渲染结束）。

    第一条申请打开时页面脚本、字典项都是首次加载，DOM 骨架先出现、随后
    才用接口数据把整个表单重渲染一遍；如果这次重渲染发生在我们的填充动作
    之后，刚写进去的料号会被清掉（表现为"第一条填不上，后面几条正常"）。
    这里显式等一次 networkidle，再留一小段静置时间，尽量避免撞上重渲染。
    """
    try:
        detail.wait_for_load_state("networkidle", timeout=DETAIL_TIMEOUT_MS)
    except PWTimeoutError:
        log.warning("  详情页 networkidle 超时，继续尝试填充")
    detail.wait_for_timeout(FILL_RETRY_INTERVAL_MS)


def ensure_codes_filled(page, inputs, targets: dict[int, str]) -> list[tuple[int, str]]:
    """等所有料号真正填进输入框并保持稳定后，才允许切换页面。

    除逐项回读外，还要求「全部匹配」的状态持续 FILL_STABLE_MS：详情页在
    数据加载完成前做过一次整体重渲染，会把已填内容冲掉，只在瞬间回读是
    检测不到的。

    targets: {输入框下标(0-based): 料号}
    返回最终仍未写入成功的 [(输入框下标, 料号)]，空列表表示全部确认完成。
    """
    if not targets:
        return []

    deadline = time.monotonic() + FILL_VERIFY_TIMEOUT_MS / 1000
    stable_since: float | None = None

    while True:
        missing: list[tuple[int, str]] = []
        for idx, code in targets.items():
            try:
                actual = inputs.nth(idx).input_value(timeout=2_000).strip()
            except Exception:
                actual = None
            if actual != code:
                missing.append((idx, code))

        now = time.monotonic()
        if not missing:
            # 全部就位：再观察一段时间，确认没有被页面重渲染覆盖
            if stable_since is None:
                stable_since = now
            if (now - stable_since) * 1000 >= FILL_STABLE_MS:
                return []
        else:
            stable_since = None
            if now >= deadline:
                return missing
            log.warning("  还有 %d 个料号未写入，重新填充", len(missing))
            for idx, code in missing:
                fill_code_item(inputs.nth(idx), code, attempts=1)

        if now >= deadline:
            return missing
        page.wait_for_timeout(FILL_RETRY_INTERVAL_MS)


# ------------------------------------------------------------------ 主流程 --

def run(username: str, password: str) -> int:
    stats = {"requests": 0, "success": 0, "skipped": 0, "failed": 0,
             "filled": 0, "mismatch": 0, "empty": 0}

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=HEADLESS)
        context = browser.new_context()
        page = context.new_page()
        page.set_default_timeout(PAGE_TIMEOUT_MS)

        completed = False
        try:
            login(page, username, password)
            search_pending_requests(page)

            cells = page.locator(ROW_CELL_SELECTOR)
            total = cells.count()
            log.info("待处理申请共 %d 条", total)
            if total == 0:
                log.warning("没有待处理的料号申请")

            for idx in range(total):
                stats["requests"] += 1
                log.info("处理第 %d/%d 条申请", idx + 1, total)

                # 打开详情页（新标签页优先，详情页跑完保持打开）
                try:
                    detail, is_new_tab = open_detail(context, page, cells.nth(idx))
                except PWTimeoutError:
                    stats["failed"] += 1
                    log.error("  点击后未打开详情页，跳过")
                    continue

                try:
                    detail.wait_for_load_state("domcontentloaded")
                    wait_detail_data_ready(detail)
                    rows = parse_detail(detail)
                    if rows is None:
                        stats["skipped"] += 1
                        continue
                    if not rows:
                        stats["empty"] += 1
                        log.info("  明细表无行，跳过")
                        continue

                    log.info("  解析到 %d 行物料，调用 PLM 接口创建...", len(rows))
                    items = [r.to_soap_item() for r in rows]
                    plm_results = call_plm_create(items)

                    inputs = detail.locator(CODE_INPUT_SELECTOR)
                    input_count = inputs.count()
                    log.info("  详情页有 %d 个料号输入框", input_count)

                    fill_targets: dict[int, str] = {}
                    for plm_res in plm_results:
                        row = next((r for r in rows if r.index == plm_res.index), None)
                        if row is None:
                            log.warning("  PLM 返回 Index=%d，本地明细行无匹配", plm_res.index)
                            continue

                        if not plm_res.success:
                            stats["failed"] += 1
                            log.error("  明细第 %d 行 PLM 创建失败: %s",
                                      plm_res.index, plm_res.message or plm_res.material_code)
                            continue

                        if not plm_res.material_code:
                            stats["failed"] += 1
                            log.error("  明细第 %d 行 PLM 返回 Success 但无 MaterialCode",
                                      plm_res.index)
                            continue

                        # 分类一致性校验：分类（6 位编码）应是料号前缀
                        if plm_res.material_code[:len(row.classification)] != row.classification:
                            stats["mismatch"] += 1
                            log.warning("  [分类不匹配] 料号前 6 位与分类不一致: 料号=%s, 分类=%s",
                                        plm_res.material_code, row.classification)
                            print(f"[分类不匹配] 料号={plm_res.material_code}, 分类={row.classification}")
                            continue

                        # 校验通过 → 记录待填（行号 1 对应第 0 个输入框，依次类推）
                        inp_idx = plm_res.index - 1
                        if inp_idx < input_count:
                            fill_targets[inp_idx] = plm_res.material_code
                            log.info("  明细第 %d 行填入 %s", plm_res.index, plm_res.material_code)
                        else:
                            log.error("  明细第 %d 行找不到对应的料号输入框（共 %d 个）",
                                      plm_res.index, input_count)

                    # 逐个写入并回读校验，全部确认写完才允许切到下一页；
                    # 否则页面切走会让 input 失去焦点、已填内容来不及提交到表单。
                    for inp_idx, code in fill_targets.items():
                        fill_code_item(inputs.nth(inp_idx), code)
                    unfilled = ensure_codes_filled(detail, inputs, fill_targets)
                    verified = len(fill_targets) - len(unfilled)
                    stats["filled"] += verified
                    if unfilled:
                        log.error("  以下输入框的料号未能写入（行号 → 料号）: %s，请人工核对",
                                  {idx + 1: code for idx, code in unfilled})
                        log.error("  已确认写入 %d/%d 个料号后才继续处理下一条申请",
                                  verified, len(fill_targets))
                    else:
                        log.info("  已确认 %d 个料号全部写入完成", verified)

                    stats["success"] += 1

                except PWTimeoutError:
                    stats["failed"] += 1
                    log.error("  详情页加载超时，跳过")
                except Exception:
                    stats["failed"] += 1
                    log.exception("  处理详情页失败，跳过")
                finally:
                    # 详情页跑完保持打开（留给用户手动提交），切回列表继续下一条
                    if is_new_tab:
                        # 不关闭详情标签页，切回列表页
                        page.bring_to_front()
                    else:
                        back_to_list(page)

            log.info("统计: 申请 %d 条，PLM 成功 %d 条（填回 %d 行），"
                     "分类不匹配 %d 行，创建失败 %d 行，带附件跳过 %d，无明细 %d，详情页失败 %d",
                     stats["requests"], stats["success"], stats["filled"],
                     stats["mismatch"], stats["failed"], stats["skipped"],
                     stats["empty"], stats["requests"] - stats["success"] - stats["skipped"] - stats["empty"])

            # 所有详情页保持打开，等待用户手动提交/关闭浏览器
            completed = True
            if HEADLESS:
                browser.close()
            elif browser.is_connected():
                log.info("浏览器保持打开，所有已处理的详情页请人工确认/提交后手动关闭"
                         "（脚本将自动退出）")
                waited = 0
                while context.pages:
                    try:
                        context.wait_for_event("close", timeout=1000)
                        break
                    except PWTimeoutError:
                        waited += 1
                        if waited % 30 == 0:
                            log.info("  仍在等待：还有 %d 个页面未关闭", len(context.pages))
                    except Exception:
                        break
                log.info("浏览器已关闭，脚本退出")
        finally:
            if not completed:
                browser.close()
    return 0


def main() -> int:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )
    username = os.environ.get("OA_USERNAME", "").strip() or input("OA 账号: ").strip()
    password = os.environ.get("OA_PASSWORD", "").strip() or getpass.getpass("OA 密码: ")
    if not username or not password:
        log.error("未提供账号或密码（可设置环境变量 OA_USERNAME / OA_PASSWORD）")
        return 1
    try:
        return run(username, password)
    except Exception:
        log.exception("脚本执行失败")
        return 1


if __name__ == "__main__":
    sys.exit(main())
