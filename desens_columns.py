# -*- coding: utf-8 -*-
"""
文档脱敏助手 v2.1.0 —— Excel 列级识别与规则记忆
================================================

针对“一整列都是人名/身份证/电话”的台账场景：
  · 按表头名称 + 单元格内容采样识别每一列；
  · 整列收集唯一值并复用固定化名库，同一人跨列/跨表同名；
  · 表头规则与“模板位置”规则持久化到 列规则.json，可导入导出；
  · 长文本列（服务跟进/成效等）默认不动，可在界面改为内容扫描；
  · 写回时保留格式、公式、合并单元格。

本模块不依赖 tkinter，可单独调用。全程离线。
"""

import os
import re
import json
import random
import hashlib
import datetime
from difflib import SequenceMatcher

import desens_core as C

COLUMN_RULES_FILE = os.path.join(C.BASE_DIR, "列规则.json")

# 处理模式
MODE_COLUMN = "column"   # 整列值映射
MODE_SCAN = "scan"       # 单元格内片段扫描（长文本）
MODE_SKIP = "skip"       # 不处理

MODE_TEXT = {
    MODE_COLUMN: "整列替换",
    MODE_SCAN: "内容扫描",
    MODE_SKIP: "不处理",
}

# 界面可选择的列类别
UI_LABELS = [
    "人名", "地名", "地址", "机构",
    "身份证号", "手机号", "固定电话", "银行卡号",
    "电子邮箱", "微信号", "QQ号", "档案编号",
    "金额", "出生日期", "日期",
    "性别", "年龄", "民族", "亲属关系", "职业",
    "长文本", "其它/保留",
]

# 默认整列替换的高置信类别（标准档）
DEFAULT_COLUMN_LABELS = {
    "人名", "地名", "地址", "机构",
    "身份证号", "手机号", "固定电话", "银行卡号",
    "电子邮箱", "微信号", "QQ号", "档案编号",
}

# 同一值在不同列被判成不同类别时，采用优先级更高的类别生成化名
LABEL_PRIORITY = {
    "身份证号": 100, "银行卡号": 95, "手机号": 90, "固定电话": 85,
    "电子邮箱": 80, "微信号": 75, "QQ号": 70, "档案编号": 60,
    "地址": 50, "地名": 45, "机构": 40, "人名": 35,
    "金额": 30, "出生日期": 25, "日期": 20,
}

# 有序表头规则：(类别, 命中关键词, 命中后排除词)。顺序即优先级。
HEADER_RULES = [
    ("亲属关系", ["与户主关系", "与本人关系", "家庭成员关系", "家庭关系", "关系", "称谓"], []),
    ("身份证号", ["身份证", "身份号码", "证件号码", "身份证号"],
     ["类型", "有效期", "签发", "起止", "地址"]),
    ("银行卡号", ["银行卡号", "银行账号", "银行卡", "收款账号", "补贴账号",
                  "存折号", "一卡通号", "账号", "卡号"],
     ["开户行", "银行名称", "网点"]),
    ("手机号", ["手机号码", "联系电话", "联系方式", "手机号", "联系号码", "电话",
                "手机"],
     ["型号", "品牌", "版本", "归属地"]),
    ("地址", ["家庭住址", "居住地址", "户籍地址", "住址", "地址", "门牌号", "门牌", "居住地"], []),
    ("地名", ["村/社区", "村（社区）", "村(社区)", "行政村", "自然村", "社区",
              "村名", "社区名", "户籍地", "籍贯", "乡镇", "街道", "镇街", "村居"],
     ["地址", "电话", "编号", "手机"]),
    ("机构", ["工作单位", "单位名称", "就读学校", "医疗机构", "村委会", "居委会",
              "社工站", "学校", "医院", "单位", "机构", "银行", "支行"],
     ["姓名", "账号", "卡号", "身份证", "账户", "类型", "号码", "金额", "手机", "电话"]),
    ("档案编号", ["档案编号", "户编号", "户号", "学号", "合同编号", "订单编号",
                  "编号", "编码"],
     ["序号", "名称", "类型"]),
    ("金额", ["补贴金额", "低保金", "特困金", "补助金额", "补贴标准", "月补贴",
              "发放金额", "金额", "收入", "补助", "补贴"], []),
    ("出生日期", ["出生日期", "出生年月", "生日"], []),
    ("日期", ["更新时间", "填报时间", "登记时间", "走访时间", "日期", "时间"], []),
    ("性别", ["性别"], []),
    ("年龄", ["年龄", "岁数"], []),
    ("民族", ["民族"], []),
    ("职业", ["职业", "工种"], []),
    ("人名", ["户主姓名", "成员姓名", "学生姓名", "儿童姓名", "老人姓名",
              "监护人姓名", "联系人姓名", "姓名", "户主", "监护人", "跟进人",
              "帮扶人", "经办人", "联系人", "申请人", "委托人", "负责人",
              "当事人", "案主"],
     ["关系", "类别", "类型", "人数", "数量", "签字", "日期", "时间",
      "电话", "手机", "地址", "编号", "名称", "等级", "状况", "情况",
      "性别", "年龄", "民族", "职业", "程度", "文化", "面貌", "事项",
      "是否", "病种", "疾病", "证号", "编码", "号码", "备注", "说明", "单位"]),
    ("长文本", ["身体情况", "健康状况", "住房情况", "享受政策", "政策情况",
                "资源情况", "服务需求", "需求情况", "服务目标", "跟进情况",
                "服务跟进", "跟进记录", "服务记录", "服务过程", "服务成效",
                "帮扶措施", "服务内容", "情况说明", "备注", "情况", "需求",
                "目标", "成效"], []),
]

# 单元格内容采样正则
_RE_ID = re.compile(r"^\d{17}[\dXx]$")
_RE_PHONE = re.compile(r"^1[3-9]\d{9}$")
_RE_TEL = re.compile(r"^0\d{2,3}-?\d{7,8}$")
_RE_BANK = re.compile(r"^\d{16,19}$")
_RE_DATE = re.compile(r"(?:19|20)\d{2}\s*[-年/.]\s*\d{1,2}")
_RE_GENDER = re.compile(r"^[男女]$")
_RE_REL = re.compile(r"(户主|配偶|夫|妻|儿子|女儿|子|女|父亲|母亲|父|母|孙|儿媳|女婿|兄|弟|姐|妹|祖父|祖母|外公|外婆|亲属)")
_RE_ADDR = re.compile(r"(省|市|区|县|镇|乡|村|社|路|街|巷|组|号|栋|幢|单元|室|屯|坡|队)")
_RE_ORG = re.compile(r"(局|站|中心|学校|小学|中学|医院|卫生院|公司|委员会|村委|居委会|政府|银行|派出所|幼儿园)")
_RE_NAME = re.compile(r"^[一-龥]{2,4}$")

# 可由单元格内容格式“强判定”的类别（号码类）；弱信号（人名/地址等）不参与自动改类
STRONG_KINDS = ("身份证号", "手机号", "银行卡号", "固定电话")


# ============================================================
# 表头与列识别
# ============================================================

def norm_header(v) -> str:
    if v is None:
        return ""
    return re.sub(r"\s+", "", str(v).replace("\n", "").replace("\r", "")).strip()


def classify_header(header) -> tuple:
    """返回 (类别, 置信来源 header/none/empty)。"""
    n = norm_header(header)
    if not n:
        return None, "empty"
    for label, kws, excludes in HEADER_RULES:
        if any(kw in n for kw in kws):
            if any(ex in n for ex in excludes):
                continue
            return label, "header"
    return "其它/保留", "none"


def kind_of_value(v):
    """根据单个单元格的值判断强格式类别；弱信号（姓名等）不在此判定。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        s = str(abs(v))
        if len(s) == 18:
            return "身份证号"
        if len(s) == 11 and s.startswith("1"):
            return "手机号"
        if 16 <= len(s) <= 19:
            return "银行卡号"
        return None
    if isinstance(v, float):
        if not v.is_integer():
            return None
        s = str(int(abs(v)))
        if len(s) == 18:
            return "身份证号"
        if len(s) == 11 and s.startswith("1"):
            return "手机号"
        if 16 <= len(s) <= 19:
            return "银行卡号"
        return None

    s = str(v).strip()
    if not s:
        return None
    if _RE_ID.match(s):
        return "身份证号"
    if _RE_PHONE.match(s):
        return "手机号"
    if _RE_TEL.match(s):
        return "固定电话"
    if _RE_BANK.match(s.replace(" ", "")):
        return "银行卡号"
    if _RE_DATE.search(s):
        return "日期"
    if _RE_GENDER.match(s):
        return "性别"
    if len(s) <= 8 and _RE_REL.search(s):
        return "亲属关系"
    if _RE_ADDR.search(s) and len(s) >= 6:
        return "地址"
    if _RE_ORG.search(s):
        return "机构"
    if _RE_NAME.match(s):
        return "疑似人名"
    return None


def default_mode(label: str) -> str:
    if label in DEFAULT_COLUMN_LABELS:
        return MODE_COLUMN
    return MODE_SKIP


def _merged_prefixes(ws, header_row: int, max_col: int) -> dict:
    """表头行存在横向合并分组时，返回 {列号: 分组标题}。"""
    prefix = {}
    try:
        for rng in ws.merged_cells.ranges:
            if rng.min_row == header_row and rng.max_row == header_row \
                    and rng.max_col > rng.min_col:
                top = ws.cell(header_row, rng.min_col).value
                top = norm_header(top)
                if top:
                    for c in range(rng.min_col, rng.max_col + 1):
                        prefix[c] = top
    except Exception:
        pass
    return prefix


def _row_header_hits(ws, r: int, max_col: int):
    vals, hits, nonempty = [], 0, 0
    for c in range(1, max_col + 1):
        v = ws.cell(r, c).value
        vals.append(v)
        if v is not None and str(v).strip():
            nonempty += 1
            if classify_header(v)[1] == "header":
                hits += 1
    return vals, hits, nonempty


def _row_data_signals(ws, r: int, max_col: int) -> int:
    """一行中像“业务数据”而非字段名的单元格数量：数值、号码、日期等。"""
    n = 0
    for c in range(1, max_col + 1):
        v = ws.cell(r, c).value
        if v is None:
            continue
        if isinstance(v, bool):
            continue
        if isinstance(v, (int, float)):
            n += 1
        elif isinstance(v, str):
            k = kind_of_value(v)
            if k in ("身份证号", "手机号", "银行卡号", "固定电话", "日期"):
                n += 1
    return n


def detect_header_row(ws, scan_limit: int = 12):
    """返回 (主表头行号, 表头列表, 数据起始行号)。支持简单两级表头。"""
    max_col = max(ws.max_column or 1, 1)
    max_row = min(ws.max_row or 1, scan_limit)

    best_r, best_score = 1, -1e9
    for r in range(1, max_row + 1):
        _vals, hits, nonempty = _row_header_hits(ws, r, max_col)
        if nonempty == 0:
            continue
        data_sig = _row_data_signals(ws, r, max_col)
        # 表头行以文字字段为主；号码/数值等数据信号会显著降权，避免选到数据行
        score = hits * 3.0 + nonempty / max_col * 1.5 - data_sig * 5.0
        if score > best_score:
            best_r, best_score = r, score

    headers_raw = [ws.cell(best_r, c).value for c in range(1, max_col + 1)]
    data_start = best_r + 1

    # 下一行只有在“绝大多数是字段名且没有号码/日期/数值”时，才按两级表头处理
    if best_r + 1 <= (ws.max_row or 0):
        sub_vals, sub_hits, sub_nonempty = _row_header_hits(ws, best_r + 1, max_col)
        sub_data = _row_data_signals(ws, best_r + 1, max_col)
        is_subheader = (
            sub_hits >= 2 and sub_nonempty >= 2 and sub_data == 0 and
            sub_hits / max(sub_nonempty, 1) >= 0.6
        )
        if is_subheader:
            prefixes = _merged_prefixes(ws, best_r, max_col)
            merged_headers = []
            for c, sub in enumerate(sub_vals, 1):
                sub_n = norm_header(sub)
                pre = prefixes.get(c, "")
                if sub_n and pre and sub_n != pre:
                    merged_headers.append("%s-%s" % (pre, sub_n))
                elif sub_n:
                    merged_headers.append(sub_n)
                elif pre:
                    merged_headers.append(pre)
                else:
                    merged_headers.append(None)
            if any(norm_header(x) for x in merged_headers):
                return best_r, merged_headers, best_r + 2

    headers = []
    prefixes = _merged_prefixes(ws, best_r, max_col)
    for c, v in enumerate(headers_raw, 1):
        n = norm_header(v)
        if not n and c in prefixes:
            n = prefixes[c]
            headers.append(n)
        else:
            headers.append(v)
    return best_r, headers, data_start


def profile_sheet(ws, max_data_rows: int = 5000) -> dict:
    header_row, headers, data_start = detect_header_row(ws)
    max_col = len(headers)

    last_row = min(ws.max_row or data_start, data_start + max_data_rows - 1)
    stats = [{"nonempty": 0, "kind_count": {}, "numeric_id": 0, "max_len": 0}
             for _ in range(max_col)]
    if max_col > 0 and last_row >= data_start:
        # 按行一次性迭代，比逐格 ws.cell 快很多（大表关键优化）
        for row in ws.iter_rows(min_row=data_start, max_row=last_row,
                                min_col=1, max_col=max_col, values_only=True):
            for i, v in enumerate(row):
                if i >= max_col:
                    break
                if v is None or (isinstance(v, str) and not v.strip()):
                    continue
                st = stats[i]
                st["nonempty"] += 1
                sv = str(v)
                if len(sv) > st["max_len"]:
                    st["max_len"] = len(sv)
                k = kind_of_value(v)
                if k:
                    st["kind_count"][k] = st["kind_count"].get(k, 0) + 1
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    av = abs(int(v)) if isinstance(v, float) else abs(v)
                    if 10 ** 14 <= av < 10 ** 19:
                        st["numeric_id"] += 1

    columns = []
    for idx in range(1, max_col + 1):
        header = headers[idx - 1]
        label, confidence = classify_header(header)
        st = stats[idx - 1]
        nonempty = st["nonempty"]
        kind_count = st["kind_count"]
        numeric_id = st["numeric_id"]
        max_len = st["max_len"]

        # 表头识别不出来时，只用“号码格式”这类强信号兜底；
        # 任意 2-4 字中文都会被当成“疑似人名”，不能再据此把类别/状况列判成人名。
        data_label = None
        if confidence in ("none", "empty") and nonempty > 0 and kind_count:
            strong = {k: n for k, n in kind_count.items() if k in STRONG_KINDS}
            if strong:
                top_k, top_n = max(strong.items(), key=lambda x: x[1])
                if top_n / nonempty >= 0.6:
                    data_label = top_k
            elif confidence == "empty":
                n_name = kind_count.get("疑似人名", 0)
                if n_name and n_name / nonempty >= 0.6:
                    data_label = "人名"
            if data_label:
                label = data_label
                confidence = "data"

        if label is None:
            label = "其它/保留"
        mode = default_mode(label)

        hints = []
        if nonempty:
            top_kinds = sorted(kind_count.items(), key=lambda x: -x[1])[:2]
            if top_kinds:
                hints.append("、".join("%s×%d" % (k, n) for k, n in top_kinds))
            if numeric_id:
                hints.append("⚠%d个长数字为数值格式，可能已丢精度" % numeric_id)
        else:
            hints.append("无数据")

        columns.append({
            "index": idx,
            "header": norm_header(header) or "",
            "raw_header": "" if header is None else str(header),
            "label": label,
            "mode": mode,
            "confidence": confidence,
            "nonempty": nonempty,
            "max_len": max_len,
            "numeric_id": numeric_id,
            "kind_count": dict(kind_count),
            "hint": "；".join(hints),
            "dirty": False,
            "rule_from": "builtin",
        })

    nonempty_headers = sum(1 for h in headers if norm_header(h))
    header_hits = sum(1 for h in headers if classify_header(h)[1] == "header")
    list_layout = (
        max_col >= 5 and nonempty_headers >= 4 and
        (header_hits >= 2 or nonempty_headers / max(max_col, 1) >= 0.6)
    )

    return {
        "sheet": ws.title,
        "header_row": header_row,
        "data_start": data_start,
        "headers": [norm_header(h) for h in headers],
        "columns": columns,
        "list_layout": list_layout,
        "template": None,
    }


def analyze_workbook(path: str) -> dict:
    """返回 {工作表名: profile}。只读采样，不修改文件。"""
    if not C.HAS_XLSX:
        raise RuntimeError("缺少 openpyxl，无法读取 Excel 文件")
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
    try:
        profiles = {}
        for ws in wb.worksheets:
            profiles[ws.title] = profile_sheet(ws)
        return profiles
    finally:
        wb.close()


# ============================================================
# 规则存储：全局表头规则 + 模板位置规则
# ============================================================

class ColumnRuleStore:
    def __init__(self, path: str = COLUMN_RULES_FILE):
        self.path = path
        self.data = {"version": C.VERSION, "header_rules": {}, "templates": {}}
        self.load()

    def load(self):
        try:
            if os.path.exists(self.path):
                with open(self.path, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                if isinstance(raw, dict):
                    self.data["header_rules"] = raw.get("header_rules", {}) or {}
                    self.data["templates"] = raw.get("templates", {}) or {}
        except Exception:
            pass

    def save(self):
        try:
            self.data["version"] = C.VERSION
            with open(self.path, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    @staticmethod
    def fingerprint(headers) -> str:
        n = "|".join(norm_header(h) for h in headers)
        return hashlib.sha1(n.encode("utf-8")).hexdigest()[:12]

    def set_header_rule(self, header: str, label: str, mode: str):
        n = norm_header(header)
        if not n:
            return
        self.data["header_rules"][n] = {
            "label": label, "mode": mode,
            "updated": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        }

    def match_sheet(self, sheet: str, headers):
        """返回 (template_id, template, score)，低于阈值返回 None。"""
        cur = [norm_header(h) for h in headers]
        best = None
        for tid, tpl in self.data["templates"].items():
            old = [norm_header(h) for h in tpl.get("headers", [])]
            if not old:
                continue
            score = SequenceMatcher(None, cur, old).ratio()
            if tpl.get("sheet") == sheet:
                score = min(1.0, score + 0.05)
            if score >= 0.72 and (best is None or score > best[2]):
                best = (tid, tpl, score)
        return best

    def apply(self, prof: dict):
        """把已保存规则套用到探测结果。表头全局规则优先，模板位置仅兜底。"""
        sheet = prof["sheet"]
        headers = prof["headers"]

        for col in prof["columns"]:
            n = col["header"]
            hr = self.data["header_rules"].get(n) if n else None
            if hr and hr.get("label") in UI_LABELS:
                col["label"] = hr["label"]
                col["mode"] = hr.get("mode") or default_mode(hr["label"])
                col["rule_from"] = "header"

        m = self.match_sheet(sheet, headers)
        if m:
            tid, tpl, score = m
            prof["template"] = {"id": tid, "name": tpl.get("name", ""),
                                "score": score}
            saved_cols = tpl.get("columns", {})
            for col in prof["columns"]:
                if col["rule_from"] == "header":
                    continue
                pc = saved_cols.get(str(col["index"]))
                if not pc:
                    continue
                # 模板位置只在表头为空/合并列时兜底；有表头但认不出时靠内容强格式判断，
                # 不再套用旧模板里可能误判的类别
                if not col["header"]:
                    if pc.get("label") in UI_LABELS:
                        col["label"] = pc["label"]
                        col["mode"] = pc.get("mode") or default_mode(pc["label"])
                        col["rule_from"] = "position"

        self._sanity_check(prof)
        return prof

    @staticmethod
    def _sanity_check(prof):
        """内容格式兜底：一列里 ≥60% 的非空值是手机号/身份证/银行卡/固话格式时，
        无论表头或旧模板把它叫成什么，都纠正成对应的号码类别，
        避免“手机号列被当成人名列”换出中文化名。"""
        for col in prof["columns"]:
            ne = col.get("nonempty") or 0
            kc = col.get("kind_count") or {}
            if ne <= 0 or not kc:
                continue
            strong = {k: n for k, n in kc.items() if k in STRONG_KINDS}
            if not strong:
                continue
            top_k, top_n = max(strong.items(), key=lambda x: x[1])
            if top_n / ne >= 0.6 and col.get("label") != top_k:
                col["label"] = top_k
                col["confidence"] = "data"
                col["rule_from"] = "content"

    def remember(self, source_name: str, profiles: dict,
                 remember_headers: bool = True, remember_template: bool = True):
        stem = os.path.splitext(os.path.basename(source_name or "表格"))[0]
        now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        for sheet, prof in profiles.items():
            if remember_headers:
                for col in prof["columns"]:
                    if col.get("dirty") and col["header"]:
                        self.set_header_rule(col["header"], col["label"], col["mode"])

            if not remember_template:
                continue

            tid = (prof.get("template") or {}).get("id") or self.fingerprint(prof["headers"])
            cols = {}
            for col in prof["columns"]:
                cols[str(col["index"])] = {
                    "header": col["header"],
                    "label": col["label"],
                    "mode": col["mode"],
                }
            self.data["templates"][tid] = {
                "name": stem,
                "source_name": os.path.basename(source_name or ""),
                "sheet": sheet,
                "header_row": prof["header_row"],
                "data_start": prof["data_start"],
                "headers": prof["headers"],
                "columns": cols,
                "updated": now,
            }
            if not isinstance(prof.get("template"), dict):
                prof["template"] = {}
            prof["template"]["id"] = tid

        self.save()

    def export_to(self, path: str):
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=2)

    def import_from(self, path: str, mode: str = "merge") -> int:
        with open(path, "r", encoding="utf-8") as f:
            incoming = json.load(f)
        if not isinstance(incoming, dict):
            raise ValueError("列规则文件格式不正确")
        if mode == "replace":
            self.data["header_rules"] = incoming.get("header_rules", {}) or {}
            self.data["templates"] = incoming.get("templates", {}) or {}
        else:
            self.data["header_rules"].update(incoming.get("header_rules", {}) or {})
            self.data["templates"].update(incoming.get("templates", {}) or {})
        self.save()
        return len(self.data["header_rules"]) + len(self.data["templates"])


# ============================================================
# 列值收集与按列写回
# ============================================================

def cell_to_key(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return ("%.15g" % v)
    return str(v).strip()


def is_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def collect_column_items(ws, data_start: int, col_labels: dict) -> list:
    """收集整列替换所需的唯一值。col_labels: {列号: 类别}。返回 [(值, 类别)]。"""
    best = {}
    if not col_labels:
        return []
    max_col = max(col_labels)
    last_row = ws.max_row or data_start - 1
    if last_row < data_start:
        return []
    for row in ws.iter_rows(min_row=data_start, max_row=last_row,
                            min_col=1, max_col=max_col, values_only=True):
        for idx, label in col_labels.items():
            if idx - 1 >= len(row):
                continue
            v = row[idx - 1]
            if v is None or isinstance(v, bool) or is_formula(v):
                continue
            key = cell_to_key(v)
            if not key:
                continue
            pri = LABEL_PRIORITY.get(label, 10)
            old = best.get(key)
            if old is None or pri > LABEL_PRIORITY.get(old, 10):
                best[key] = label
    return list(best.items())


def collect_workbook_items(path: str, plans: dict,
                           modes=(MODE_COLUMN,)) -> list:
    """跨工作表汇总指定模式列的唯一值，并按类别优先级去重。返回 [(值, 类别)]。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    merged = {}
    try:
        for ws in wb.worksheets:
            plan = plans.get(ws.title)
            if not plan:
                continue
            col_labels = {}
            for idx, cfg in plan.get("columns", {}).items():
                if isinstance(cfg, dict) and cfg.get("mode") in modes:
                    col_labels[int(idx)] = cfg.get("label", "其它/保留")
            if not col_labels:
                continue
            for key, label in collect_column_items(
                    ws, int(plan.get("data_start", 2)), col_labels):
                pri = LABEL_PRIORITY.get(label, 10)
                old = merged.get(key)
                if old is None or pri > LABEL_PRIORITY.get(old, 10):
                    merged[key] = label
    finally:
        wb.close()
    return list(merged.items())


def collect_scan_text(path: str, plans: dict) -> str:
    """把“内容扫描”列的单元格文本拼成一段，供规则扫描与上下文预览。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    parts = []
    try:
        for ws in wb.worksheets:
            plan = plans.get(ws.title)
            if not plan:
                continue
            scan_cols = [int(idx) for idx, cfg in plan.get("columns", {}).items()
                         if isinstance(cfg, dict) and cfg.get("mode") == MODE_SCAN]
            if not scan_cols:
                continue
            data_start = int(plan.get("data_start", 2))
            last_row = ws.max_row or data_start - 1
            if max(scan_cols) > (ws.max_column or 0) or last_row < data_start:
                continue
            for row in ws.iter_rows(min_row=data_start, max_row=last_row,
                                    min_col=1, max_col=max(scan_cols),
                                    values_only=True):
                for idx in scan_cols:
                    if idx - 1 >= len(row):
                        continue
                    v = row[idx - 1]
                    if v is None or isinstance(v, bool):
                        continue
                    s = v if isinstance(v, str) else cell_to_key(v)
                    if s and s.strip():
                        parts.append(s.strip())
    finally:
        wb.close()
    return "\n".join(parts)


def active_columns(plan: dict) -> dict:
    """从 {列号: {label,mode}} 中取出需要写回的列 {列号: mode}。"""
    out = {}
    for idx, cfg in (plan or {}).items():
        mode = cfg.get("mode") if isinstance(cfg, dict) else cfg
        if mode in (MODE_COLUMN, MODE_SCAN):
            out[int(idx)] = mode
    return out


def apply_column_mapping(src: str, dst: str, plans: dict, mapping: dict,
                         progress=None) -> int:
    """按列写回脱敏结果。

    plans: {工作表名: {"data_start": int,
                       "columns": {列号: {"label":..., "mode":...}}}}
    只有 column/scan 列会被处理；skip 列完全不触碰。
    """
    if not C.HAS_XLSX:
        raise RuntimeError("缺少 openpyxl，无法处理 Excel 文件")
    import openpyxl
    from openpyxl.cell.cell import MergedCell

    rep = C.Replacer(mapping or {})
    wb = openpyxl.load_workbook(src, data_only=False)
    total = 0

    try:
        for ws in wb.worksheets:
            plan = plans.get(ws.title)
            if not plan:
                continue
            cols = active_columns(plan.get("columns", {}))
            if not cols:
                continue
            data_start = int(plan.get("data_start", 2))
            sheet_changed = 0
            last_row = ws.max_row or data_start - 1
            max_col = max(cols)
            if last_row < data_start or max_col > (ws.max_column or 0):
                continue

            for row in ws.iter_rows(min_row=data_start, max_row=last_row,
                                    min_col=1, max_col=max_col):
                for idx in cols:
                    if idx - 1 >= len(row):
                        continue
                    cell = row[idx - 1]
                    if isinstance(cell, MergedCell):
                        continue
                    v = cell.value
                    if v is None or isinstance(v, bool) or is_formula(v):
                        continue

                    if isinstance(v, str):
                        nv = rep.apply(v)
                        if nv != v:
                            cell.value = nv
                            total += 1
                            sheet_changed += 1
                    else:
                        key = cell_to_key(v)
                        if not key:
                            continue
                        if key in mapping:
                            cell.value = mapping[key]
                            total += 1
                            sheet_changed += 1
                        else:
                            nv = rep.apply(key)
                            if nv != key:
                                cell.value = nv
                                total += 1
                                sheet_changed += 1

            if progress:
                try:
                    progress("工作表《%s》按列处理完成，改动 %d 个单元格"
                             % (ws.title, sheet_changed))
                except Exception:
                    pass
        wb.save(dst)
    finally:
        wb.close()
    return total


def render_preview(src: str, plans: dict, mapping: dict,
                   max_rows: int = 5) -> str:
    """生成“仅含被处理列”的文本预览，避免未脱敏列被复制外发。"""
    import openpyxl
    rep = C.Replacer(mapping or {})
    wb = openpyxl.load_workbook(src, data_only=True, read_only=True)
    lines = ["【Excel 整列脱敏预览】以下只展示将被替换的列，未勾选列不展示原值。", ""]
    try:
        for ws in wb.worksheets:
            plan = plans.get(ws.title)
            if not plan:
                continue
            cols = active_columns(plan.get("columns", {}))
            if not cols:
                continue
            data_start = int(plan.get("data_start", 2))
            headers = plan.get("headers", {})
            title = []
            for idx in sorted(cols):
                h = headers.get(str(idx)) if isinstance(headers, dict) else None
                title.append(h or ("第%d列" % idx))
            lines.append("◆ 工作表《%s》：%s" % (ws.title, "、".join(title)))

            shown = 0
            for row in ws.iter_rows(min_row=data_start, values_only=True):
                if shown >= max_rows:
                    break
                cells = []
                has_value = False
                for idx in sorted(cols):
                    v = row[idx - 1] if idx - 1 < len(row) else None
                    if v is None or str(v).strip() == "":
                        cells.append("")
                        continue
                    has_value = True
                    if isinstance(v, str):
                        cells.append(rep.apply(v))
                    else:
                        key = cell_to_key(v)
                        cells.append(mapping.get(key, rep.apply(key)))
                if has_value:
                    lines.append("  " + " | ".join(cells))
                    shown += 1
            if shown == 0:
                lines.append("  （数据行暂无内容）")
            lines.append("")
    finally:
        wb.close()
    lines.append("完整效果请点“保存脱敏文档…”生成新的 Excel，原文件不会被覆盖。")
    return "\n".join(lines)
