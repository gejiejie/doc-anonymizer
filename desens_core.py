# -*- coding: utf-8 -*-
"""
文档脱敏助手 - 核心逻辑模块 v2.0.0
==================================
检测 / 化名生成 / 替换还原 / Word·Excel·TXT 读写 /
DPAPI 本机加密 / 固定化名库 / 批量处理。

不依赖 tkinter，可单独被界面或命令行调用。全程离线。
"""

import os
import re
import sys
import json
import random
import datetime
import base64
import hashlib
import shutil

APP_NAME = "文档脱敏助手"
VERSION = "2.1.7"

# ------------------------------------------------------------
# 路径
# ------------------------------------------------------------
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

WORDLIST_FILE = os.path.join(BASE_DIR, "我的词表.json")
KEY_DIR = os.path.join(BASE_DIR, "映射表_勿发")
PSEUDO_DB_FILE = os.path.join(KEY_DIR, "固定化名库.dat")
LOG_FILE = os.path.join(KEY_DIR, "操作日志.jsonl")

try:
    os.makedirs(KEY_DIR, exist_ok=True)
except Exception:
    pass

# 词表类别（“地址”是 v2 新增）
CATEGORIES = ["人名", "地名", "机构", "地址", "其它"]
# 高置信号码/账号类别（批量时可自动替换）
NUMBER_LABELS = {"手机号", "身份证号", "银行卡号", "固定电话",
                 "电子邮箱", "微信号", "QQ号", "车牌号"}
# 默认不自动勾选的低置信/需判断类别
SOFT_LABELS = {"金额", "出生日期", "地址"}

try:
    from docx import Document
    from docx.text.paragraph import Paragraph
    from docx.oxml.ns import qn
    HAS_DOCX = True
except Exception:
    HAS_DOCX = False

try:
    import openpyxl
    HAS_XLSX = True
except Exception:
    HAS_XLSX = False


# ============================================================
# 一、加密：本机 DPAPI + 口令迁移包
# ============================================================

class CryptoError(Exception):
    pass


class NeedPasswordError(CryptoError):
    pass


def _dpapi_protect(data: bytes) -> bytes:
    import ctypes
    from ctypes import wintypes

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD),
                    ("pbData", ctypes.POINTER(ctypes.c_char))]

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    buf = ctypes.create_string_buffer(data, len(data))
    in_blob = DATA_BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out_blob = DATA_BLOB()
    if not crypt32.CryptProtectData(ctypes.byref(in_blob), None, None,
                                    None, None, 0, ctypes.byref(out_blob)):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


def _dpapi_unprotect(data: bytes) -> bytes:
    import ctypes
    from ctypes import wintypes

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD),
                    ("pbData", ctypes.POINTER(ctypes.c_char))]

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    buf = ctypes.create_string_buffer(data, len(data))
    in_blob = DATA_BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out_blob = DATA_BLOB()
    if not crypt32.CryptUnprotectData(ctypes.byref(in_blob), None, None,
                                      None, None, 0, ctypes.byref(out_blob)):
        raise CryptoError("无法解密：这是绑定其他 Windows 用户/电脑的映射表。")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


def _password_key(password: str, salt: bytes, iterations: int = 200_000) -> bytes:
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
    from cryptography.hazmat.primitives import hashes
    kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32,
                     salt=salt, iterations=iterations)
    return base64.urlsafe_b64encode(kdf.derive(password.encode("utf-8")))


def password_encrypt(raw: bytes, password: str) -> dict:
    """口令加密，用于换电脑迁移。返回可 JSON 序列化的外壳。"""
    from cryptography.fernet import Fernet
    salt = os.urandom(16)
    iterations = 200_000
    token = Fernet(_password_key(password, salt, iterations)).encrypt(raw)
    return {"enc": "password", "kdf": "pbkdf2-sha256",
            "iter": iterations, "salt": base64.b64encode(salt).decode(),
            "data": token.decode()}


def password_decrypt(shell: dict, password: str) -> bytes:
    from cryptography.fernet import Fernet, InvalidToken
    try:
        salt = base64.b64decode(shell["salt"])
        iterations = int(shell.get("iter", 200_000))
        f = Fernet(_password_key(password, salt, iterations))
        return f.decrypt(shell["data"].encode())
    except InvalidToken:
        raise CryptoError("密码错误，或文件已损坏。")


def save_secret_json(path: str, obj, password: str = None):
    """把敏感 JSON 加密落盘。默认 DPAPI 绑定本机；给 password 则用口令包。"""
    raw = json.dumps(obj, ensure_ascii=False, indent=2).encode("utf-8")
    if password:
        shell = password_encrypt(raw, password)
    else:
        shell = {"app": APP_NAME, "version": VERSION, "enc": "dpapi",
                 "data": base64.b64encode(_dpapi_protect(raw)).decode()}
    with open(path, "w", encoding="utf-8") as f:
        json.dump(shell, f, ensure_ascii=False, indent=2)


def load_secret_json(path: str, password: str = None):
    """读取加密/明文 JSON。
    - 旧版明文 key.json：直接返回
    - DPAPI：本机解密
    - 口令包：给 password 解密，否则抛 NeedPasswordError
    """
    with open(path, "r", encoding="utf-8") as f:
        shell = json.load(f)

    if not isinstance(shell, dict) or "enc" not in shell:
        return shell  # 旧版明文映射表

    enc = shell.get("enc")
    if enc == "dpapi":
        raw = _dpapi_unprotect(base64.b64decode(shell["data"]))
        return json.loads(raw.decode("utf-8"))
    if enc == "password":
        if not password:
            raise NeedPasswordError("该文件已用密码加密，请输入密码。")
        return json.loads(password_decrypt(shell, password).decode("utf-8"))
    raise CryptoError("未知的加密格式：%s" % enc)


def is_encrypted_key(path: str) -> str:
    """返回 key 文件的加密类型：dpapi / password / none / unknown。"""
    try:
        with open(path, "r", encoding="utf-8") as f:
            head = json.load(f)
        if isinstance(head, dict) and head.get("enc"):
            return head["enc"]
        return "none"
    except Exception:
        return "unknown"


# ============================================================
# 二、词表
# ============================================================

def empty_wordlist() -> dict:
    return {c: [] for c in CATEGORIES}


def load_wordlist() -> dict:
    d = empty_wordlist()
    if os.path.exists(WORDLIST_FILE):
        try:
            with open(WORDLIST_FILE, "r", encoding="utf-8") as f:
                raw = json.load(f)
            for c in CATEGORIES:
                vals = raw.get(c, []) if isinstance(raw, dict) else []
                d[c] = [str(x).strip() for x in vals if str(x).strip()]
        except Exception:
            pass
    return d


def save_wordlist(d: dict):
    out = empty_wordlist()
    for c in CATEGORIES:
        out[c] = list(dict.fromkeys(str(x).strip() for x in d.get(c, []) if str(x).strip()))
    with open(WORDLIST_FILE, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)


def export_wordlist(path: str, d: dict):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=2)


def read_wordlist_file(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        raw = json.load(f)
    if not isinstance(raw, dict):
        raise ValueError("文件格式不正确：应为词表 JSON。")
    d = empty_wordlist()
    for c in CATEGORIES:
        vals = raw.get(c, [])
        if isinstance(vals, list):
            d[c] = [str(x).strip() for x in vals if str(x).strip()]
    # 兼容旧版只有四类、或把词放在别的键里
    if not any(d.values()):
        for key, val in raw.items():
            if isinstance(val, list):
                bucket = guess_label(key) if key in CATEGORIES else "其它"
                d[bucket].extend(str(x).strip() for x in val if str(x).strip())
    return d


def merge_wordlist(base: dict, incoming: dict, mode: str = "merge") -> dict:
    """mode: merge=合并去重；replace=用 incoming 覆盖。"""
    if mode == "replace":
        result = empty_wordlist()
        for c in CATEGORIES:
            result[c] = list(dict.fromkeys(incoming.get(c, [])))
        return result
    result = {c: list(base.get(c, [])) for c in CATEGORIES}
    for c in CATEGORIES:
        for w in incoming.get(c, []):
            if w and w not in result[c]:
                result[c].append(w)
    return result


# ============================================================
# 三、检测规则
# ============================================================

SURNAMES = set(
    "王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤"
    "常温康施文牛樊葛邢安齐易乔伍庞颜倪庄聂章鲁岳翟殷詹申欧耿关兰焦俞左柳甘祝包宁尚符舒阮柯纪梅童凌毕单季裴霍涂成苗谷盛曲翁冉骆蓝路游辛靳管柴蒙鲍华喻祁蒲房滕屈饶解牟艾尤阳时穆农司卓古吉缪简车项连芦麦褚娄窦戚岑景党宫费卜冷晏席卫米柏宗瞿桂全佟应臧闵苟邬边卞姬师和仇栾隋商刁沙荣巫寇桑郎甄丛仲虞敖巩明佘池查麻苑迟邝"
)

FALSE_POSITIVE = set("""
黄金 王国 江湖 程度 苏联 万一 马上 高兴 毛病 安全 白色 毛发 石头 阳光 时间 周日 徐徐 干部 于是
方便 周边 李子 林区 陈述 张开 朱红 胡说 何况 高大 罗列 郑重 宋体 许多 韩国 田野 董事 程序 苏醒
范围 金额 石油 万元 严查 戴好 莫非 孔雀 向来 汤水 齐全 应尽 米面 柏树 宗族 桂树 全程
""".split())

SURNAME_RE = re.compile("[" + "".join(sorted(SURNAMES)) + "]")

COMPOUND_SURNAMES = ("欧阳", "司马", "上官", "诸葛", "东方", "独孤", "南宫", "夏侯", "公孙",
                     "慕容", "长孙", "宇文", "司徒", "鲜于", "司空", "令狐", "皇甫", "尉迟",
                     "端木", "轩辕", "澹台", "公冶", "太史", "申屠", "呼延", "赫连", "宗政",
                     "濮阳", "淳于", "单于", "万俟", "闻人", "钟离", "拓跋", "完颜", "第五")

LOC_SUFFIX = ["村委会", "居委会", "街道办", "街道", "社区", "小区", "村", "镇", "乡", "屯", "寨", "县", "区"]
ORG_SUFFIX = ["有限责任公司", "有限公司", "社工服务中心", "社工站", "服务中心", "合作社", "幼儿园",
              "小学", "中学", "初中", "高中", "大学", "学校", "卫生院", "卫生站", "卫生室", "医院",
              "派出所", "事务所", "协会", "基金会", "委员会", "联合会", "残联", "公司", "工厂",
              "银行", "供电所", "民政局", "人民政府"]

LOC_STOP = {"全村", "各村", "本村", "该村", "自然村", "行政村", "村里", "村中", "该镇", "全镇",
            "各镇", "本镇", "镇上", "镇里", "该乡", "全乡", "社区内", "社区里", "本社区",
            "辖区", "地区", "城区", "郊区", "山区", "园区", "片区", "灾区", "病区", "工区", "学区",
            "景区", "服务区", "保护区", "管理区", "开发区", "示范区", "试验区", "该区", "本区", "全区",
            "各区", "老区", "该县", "本县", "全县", "各县", "跨区", "本辖区"}

NAME_POOL = [
    "陈晓东", "林雅雯", "黄志强", "吴淑芬", "周文斌", "郑丽君", "何俊杰", "梁美玲", "罗建平", "谢桂英",
    "许嘉豪", "邓秀兰", "曾德明", "彭小燕", "苏永康", "叶春梅", "程国华", "魏子涵", "吕志伟", "姚凤英",
    "蔡文静", "钟伟成", "谭美霞", "陆伟明", "汪丽萍", "范志刚", "金晓红", "石永强", "廖雪梅", "贾建国",
    "夏雨薇", "韦志远", "白雅婷", "孟庆华", "熊海燕", "秦振宇", "邱文杰", "江丽华", "薛伟东", "段秀英",
]

# 人名池用完后的补充用字（常见、中性）
GIVEN_CHARS = ("伟芳娜敏静秀丽强磊军洋勇艳杰娟涛明超霞平刚桂英华红玉素云淑贞玲燕鹏浩宇"
               "欣怡轩泽涵然诗梦琪嘉俊志建国春梅海燕晓东雅雯俊杰美玲丽君")

CODE_CHARS = "甲乙丙丁戊己庚辛壬癸子丑寅卯辰巳午未申酉戌亥"
CN_NUM = "一二三四五六七八九十"

# group=1 表示只替换第一个捕获组（保留“微信：”这类前缀）
REGEX_RULES = [
    {"label": "手机号", "default": True, "gen": "phone",
     "pattern": r"(?<!\d)1[3-9]\d{9}(?!\d)"},
    {"label": "身份证号", "default": True, "gen": "id",
     "pattern": r"(?<!\d)\d{6}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?!\d)"},
    {"label": "电子邮箱", "default": True, "gen": "email",
     "pattern": r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}"},
    {"label": "微信号", "default": True, "gen": "account", "group": 1,
     "pattern": r"(?:微信|vx|VX|Vx|wechat|WeChat|Wechat)[号]?[\s:：]+([A-Za-z][A-Za-z0-9_\-]{5,19})(?![A-Za-z0-9_\-])"},
    {"label": "QQ号", "default": True, "gen": "account", "group": 1,
     "pattern": r"(?<![A-Za-z0-9])(?:QQ|qq|Qq)[号]?[\s:：]*(\d{5,12})(?!\d)"},
    {"label": "车牌号", "default": True, "gen": "plate",
     "pattern": r"[京津沪渝冀豫云辽黑湘皖鲁新苏浙赣鄂桂甘晋蒙陕吉闽贵粤青藏川宁琼][A-HJ-NP-Z][A-HJ-NP-Z0-9]{5}"},
    {"label": "固定电话", "default": True, "gen": "tel",
     "pattern": r"(?<!\d)0\d{2,3}[-\s]?\d{7,8}(?!\d)"},
    {"label": "银行卡号", "default": True, "gen": "bank",
     "pattern": r"(?<!\d)\d{16,19}(?!\d)"},
    # 金额、出生日期：误报较多，默认不勾
    {"label": "金额", "default": False, "gen": "money",
     "pattern": r"(?<!\d)(\d+(?:\.\d{1,2})?)\s*(万元|万|元|块钱|块)(?!\d)"},
    {"label": "出生日期", "default": False, "gen": "date", "group": 1,
     "pattern": r"(?:出生(?:日期|年月|时间)?|生于|出生日期为)[：:\s]*((?:19|20)\d{2}\s*[-年/.]\s*\d{1,2}\s*[-月/.]\s*\d{1,2}\s*日?)"},
]

# 详细门牌/楼栋地址
ADDR_PATTERNS = [
    re.compile(r"[一-龥A-Za-z0-9]{1,10}?(?:大道|大街|路|街|巷|弄)\d{1,5}号"
               r"(?:[A-Za-z0-9]{1,3}(?:栋|幢|号楼|单元|层)|\d{1,5}室|\d{1,4}(?:栋|幢|号楼))*"),
    re.compile(r"\d{1,3}(?:栋|幢|号楼)\d{1,4}(?:单元)?\d{1,5}室"),
]

HEAD_CLUES = ("社工", "案主", "服务对象", "对象", "村民", "父亲", "母亲", "儿子", "女儿",
              "妻子", "丈夫", "前妻", "监护人", "来访者", "老人", "儿童", "先生", "女士",
              "委员", "主任", "书记", "组长", "村长", "队长", "老师", "医生", "护士",
              "工作人员", "残疾人", "低保户", "户主", "家长", "同学", "夫妇", "一家",
              "联系人", "负责人", "经办人", "申请人", "当事人", "受助人", "帮扶人",
              "哥哥", "弟弟", "姐姐", "妹妹", "爷爷", "奶奶", "外公", "外婆", "叔叔", "婶婶",
              "儿媳", "女婿", "孙子", "孙女", "配偶", "家庭主要成员")
TAIL_CHARS = set("，。、；：？！）)]】\"”’ （(的说表示反映称讲提到在往去来和今年现居工作就职务")
ENUM_PREV = ("、", "和", "与", "及", "同")
TAIL_CLUES = ("委员", "主任", "书记", "组长", "村长", "队长", "老师", "医生", "护士",
              "社工", "村民", "户主", "监护人", "案主", "对象", "同志", "先生", "女士")

LEAD_STOP = set("到在于往从向给和与是的了赴回离至由及被把为对跟同请让使随按经沿朝因就也都还又最很更不没可要将把")
LEAD_WORDS = ("走访", "联系", "来到", "前往", "位于", "属于", "就读于", "居住在", "住在",
              "社工站", "社工", "干部", "陪同", "带领", "慰问", "探访", "回访")
FUNC_CHARS = "到在于为往从给就都又读被把请让使随按朝至住赴"


def _strip_lead(head: str) -> str:
    origin = head
    for kw in LEAD_WORDS:
        if kw in head:
            head = head[head.rindex(kw) + len(kw):]
    for ch in FUNC_CHARS:
        if ch in head:
            cut = head[head.rindex(ch) + 1:]
            if cut:
                head = cut
    while head and head[0] in LEAD_STOP:
        head = head[1:]
    return head or origin


def _trim_loc(s: str) -> str:
    for suf in LOC_SUFFIX:
        if s.endswith(suf):
            head = s[: -len(suf)]
            cut_chars = [c for c in "省市区县镇乡村组" if c not in suf]
            for ch in cut_chars:
                if ch in head:
                    head = head[head.rindex(ch) + 1:]
            head = _strip_lead(head)
            if not head:
                return ""
            return head + suf
    return s


def guess_label(word: str) -> str:
    for s in LOC_SUFFIX:
        if word.endswith(s):
            return "地名"
    for s in ORG_SUFFIX:
        if word.endswith(s):
            return "机构"
    if re.search(r"(?:大道|大街|路|街|巷|弄)\d*号|\d+室$|\d+栋", word):
        return "地址"
    if 2 <= len(word) <= 4 and all('一' <= c <= '龥' for c in word) and word[0] in SURNAMES:
        return "人名"
    return "其它"


class SpanSet:
    def __init__(self):
        self.items = []

    def claim(self, s, e):
        import bisect
        i = bisect.bisect_left(self.items, (s, e))
        if i > 0 and self.items[i - 1][1] > s:
            return False
        if i < len(self.items) and self.items[i][0] < e:
            return False
        self.items.insert(i, (s, e))
        return True


def scan_sensitive(text: str, wordlist=None) -> dict:
    """返回 {值: {label,count,checked,src?}}。
    wordlist 支持五类 dict；兼容旧版扁平 list。
    """
    result = {}
    claimed = SpanSet()

    def put(val, label, checked, src=None):
        if not val or not str(val).strip():
            return
        val = str(val)
        if val in result:
            result[val]["count"] += 1
            if checked:
                result[val]["checked"] = True
            if src == "dict":
                result[val]["src"] = "dict"
        else:
            info = {"label": label, "count": 1, "checked": checked}
            if src:
                info["src"] = src
            result[val] = info

    # 兼容旧版 list 入参
    if isinstance(wordlist, (list, tuple)):
        wl = empty_wordlist()
        for w in wordlist:
            wl[guess_label(str(w))].append(str(w))
        wordlist = wl

    # 1) 正则规则
    for rule in REGEX_RULES:
        try:
            for m in re.finditer(rule["pattern"], text):
                g = rule.get("group", 0)
                s, e = m.span(g)
                if not claimed.claim(s, e):
                    continue
                put(m.group(g), rule["label"], bool(rule.get("default", True)))
        except re.error:
            continue

    # 2) 用户词表（明确类别，自动勾选置顶）
    for cat in CATEGORIES:
        for w in (wordlist or {}).get(cat, []):
            w = str(w).strip()
            if not w or w not in text:
                continue
            n = text.count(w)
            if w in result:
                result[w]["count"] = max(result[w]["count"], n)
                result[w]["checked"] = True
                result[w]["src"] = "dict"
                # 词表类别优先于自动判断
                result[w]["label"] = cat
            else:
                result[w] = {"label": cat, "count": n, "checked": True, "src": "dict"}

    # 3) 地名
    loc_re = re.compile(r"[一-龥]{2,4}(?:村委会|居委会|社区|小区|村|镇|乡|屯|寨|县|区)")
    # 常见“……村民”前面的泛称，不能当成村名（如“各位村民”“广大村民”）
    VILLAGE_MOD_STOP = {"各位", "广大", "全体", "所有", "很多", "许多", "部分", "每个",
                        "这个", "那个", "某个", "一些", "所在", "辖区", "周边", "附近",
                        "当地", "本地", "外地", "城市", "乡镇", "农村"}
    loc_count = {}
    # 词表里已命中且包含该地名的词条，避免自动地名主干与词表重复分配化名
    dict_terms = []
    for cat in CATEGORIES:
        for w in (wordlist or {}).get(cat, []):
            w = str(w).strip()
            if w and w in text:
                dict_terms.append(w)

    def _add_loc(v, c):
        if not v or len(v) < 2:
            return
        suf = ""
        for s in ("村委会", "居委会", "社区", "小区", "村", "镇", "乡", "屯", "寨", "县", "区"):
            if v.endswith(s):
                suf = s
                break
        stem = v[:-len(suf)] if suf else v
        if suf == "村委会":
            stem = v[:-3]
        # 村/镇/社区级地名只保留主干作键，便于同时覆盖“甲庄村/甲庄村委会/甲庄小学/甲庄村民”
        if suf in ("村委会", "村", "镇", "乡", "屯", "寨", "社区", "小区") and len(stem) >= 2:
            key = stem
            auto_checked = True
        else:
            key = v
            auto_checked = False
        if key in LOC_STOP or key in VILLAGE_MOD_STOP:
            return
        # 与已有词表词条重叠时不再另建自动地名，防止两个化名不一致
        for d in dict_terms:
            if d == key or key in d or d in key:
                if d in result:
                    return
        if any(d in text for d in (key,)) is False:
            return
        loc_count[key] = [loc_count.get(key, [0, auto_checked])[0] + c, auto_checked]

    for m in loc_re.finditer(text):
        raw = m.group(0)
        nxt = text[m.end():m.end() + 1]
        if raw.endswith("村") and nxt == "民":
            if raw[:-1] in VILLAGE_MOD_STOP:
                continue
        if raw.endswith("村委会"):
            raw = raw[:-3] + "村"
        v = _trim_loc(raw)
        if len(v) < 2 or v in LOC_STOP:
            continue
        # 关键地名主干至少两字，避免把“村委会”本身留下
        stem0 = v
        for s in ("村", "镇", "乡", "屯", "寨", "社区", "小区", "县", "区"):
            if stem0.endswith(s):
                stem0 = stem0[:-len(s)]
                break
        if len(stem0) < 2:
            continue
        _add_loc(v, 1)

    # 3b) “甲庄服务点”这类服务点/站点地名
    SP_HEAD_STOP = {"社区", "社工", "社工站", "志愿", "党群", "便民", "村级", "镇级", "这个", "那个", "本", "该"}
    for m in re.finditer(r"[一-龥]{2,6}服务点", text):
        head = m.group(0)[:-3]
        # 站点前缀常见结构：某镇社工站甲庄服务点 → 取“甲庄”
        for kw in ("社工站", "社工服务中心", "服务中心", "站点"):
            if kw in head:
                head = head[head.rindex(kw) + len(kw):]
        head = _strip_lead(head)
        if len(head) < 2 or head in SP_HEAD_STOP or head in LOC_STOP:
            continue
        for s in ("村", "镇", "乡", "社区"):
            if head.endswith(s) and len(head) - len(s) >= 2:
                head = head[:-len(s)]
                break
        if len(head) < 2 or head in SP_HEAD_STOP or head in LOC_STOP:
            continue
        if any(d == head or head in d or d in head for d in dict_terms if d in result):
            continue
        loc_count[head] = [loc_count.get(head, [0, True])[0] + 1, True]

    for v, (c, auto_checked) in loc_count.items():
        if v in result:
            result[v]["count"] = max(result[v]["count"], c)
        else:
            result[v] = {"label": "地名", "count": c, "checked": auto_checked}

    # 4) 机构
    org_re = re.compile(
        r"[一-龥A-Za-z0-9]{2,10}(?:有限责任公司|有限公司|社工服务中心|社工站|服务中心|合作社|幼儿园|"
        r"小学|中学|初中|高中|大学|学校|卫生院|卫生站|卫生室|医院|派出所|事务所|协会|基金会|委员会|"
        r"联合会|残联|公司|工厂|银行|供电所|民政局|人民政府)")
    org_count = {}
    for m in org_re.finditer(text):
        v = m.group(0)
        suf = ""
        for s in ORG_SUFFIX:
            if v.endswith(s):
                suf = s
                break
        head = v[: -len(suf)] if suf else v
        for kw in ("活动地点", "开展地点", "活动场地", "地点", "前往", "位于", "设在", "到达"):
            if kw in head:
                head = head[head.rindex(kw) + len(kw):]
        for ch in "市区县":
            if ch in head:
                head = head[head.rindex(ch) + 1:]
        head = _strip_lead(head)
        if len(head) < 2:
            continue
        org_count[head + suf] = org_count.get(head + suf, 0) + 1
    place_auto_keys = [k for k, v in result.items() if v["label"] == "地名" and len(k) >= 2]
    for v, c in org_count.items():
        # 已被自动地名主干覆盖的机构称呼（如“甲庄小学”里的“甲庄”）不再重复列一条
        if any(pk in v for pk in place_auto_keys):
            continue
        if v in result:
            result[v]["count"] = max(result[v]["count"], c)
        else:
            result[v] = {"label": "机构", "count": c, "checked": False}

    # 5) 详细地址
    addr_count = {}
    for rx in ADDR_PATTERNS:
        for m in rx.finditer(text):
            v = _strip_lead(m.group(0).strip())
            if len(v) < 5 or not re.search(r"\d", v):
                continue
            addr_count[v] = addr_count.get(v, 0) + 1
    for v, c in addr_count.items():
        if v in result:
            result[v]["count"] = max(result[v]["count"], c)
        else:
            result[v] = {"label": "地址", "count": c, "checked": False}

    # 6) 同类长词包含短词时删短词
    for lab in ("地名", "机构", "地址"):
        keys = [k for k, v in result.items() if v["label"] == lab]
        for a in keys:
            for b in keys:
                if a != b and a in b:
                    result.pop(b, None)
                    break

    # 7) 人名
    known = [k for k, v in result.items() if v["label"] in ("地名", "机构", "地址")]
    cand = {}
    standalone = set()
    n = len(text)

    def _line_at(idx, end):
        a = text.rfind("\n", 0, idx) + 1
        b = text.find("\n", end)
        if b < 0:
            b = n
        return text[a:b].strip()

    NON_SURNAME_START = set("和与及等的了在是有为到把被将向于给对从跟就都也还又很更最不没可要会能这那哪每各某该本其之所而且但并如果因")
    for m0 in SURNAME_RE.finditer(text):
        i = m0.start()
        if text[i] in NON_SURNAME_START:
            continue
        compound = ""
        for cs in COMPOUND_SURNAMES:
            if text.startswith(cs, i):
                compound = cs
                break
        for L in ((3, 4) if compound else (2, 3)):
            j = i + L
            if j > n:
                continue
            seg = text[i:j]
            if not all('一' <= c <= '龥' for c in seg):
                continue
            if seg[-1] in "的了是和与及等们个位名在到说也就都还又很更最不没有一二三四五六七八九十区县市镇乡村组省年月日住赴来去出进":
                continue
            if len(seg) >= 3 and seg[1] in "村镇乡县区组":
                continue
            if seg in FALSE_POSITIVE:
                continue
            if any(seg in k or k in seg for k in known):
                continue
            # 表格单元格/签名里独占一行的人名（如“负责人”列的每个格子）
            if _line_at(i, j) == seg:
                standalone.add(seg)
                cand[seg] = cand.get(seg, 0) + 1
                continue
            tail = text[j:j + 4]
            if tail[:1] in "村镇乡县区组路街巷号楼室0123456789" or \
                    tail.startswith(("小学", "中学", "医院", "公司", "站", "所", "局", "办", "科", "股", "处")):
                continue
            cand[seg] = cand.get(seg, 0) + 1

    kept = []
    for seg in sorted(cand, key=len, reverse=True):
        if any(seg in k for k in kept):
            continue
        kept.append(seg)

    hot_surname = set()
    for seg in kept:
        if cand[seg] >= 3:
            hot_surname.add(seg[0] if seg[:2] not in COMPOUND_SURNAMES else seg[:2])

    for seg in kept:
        c = cand[seg]
        if seg in result:
            continue
        hit = c >= 2 or seg in standalone
        if not hit and (seg[0] in hot_surname or seg[:2] in hot_surname):
            hit = True
        if not hit:
            for m in re.finditer(re.escape(seg), text):
                head = text[max(0, m.start() - 6): m.start()]
                tail = text[m.end(): m.end() + 3]
                behind = text[m.end(): m.end() + 6]
                prev = text[m.start() - 1:m.start()] if m.start() > 0 else ""
                if prev in ENUM_PREV or any(w in head for w in HEAD_CLUES) \
                        or any(w in behind for w in TAIL_CLUES) \
                        or (tail and tail[0] in TAIL_CHARS):
                    hit = True
                    break
        if hit:
            # 独占一行的名字（Word 表格格子）通常是明确的姓名，默认勾选
            auto = seg in standalone and c < 2
            result[seg] = {"label": "人名", "count": c, "checked": bool(auto)}

    return result


def find_contexts(text: str, word: str, limit: int = 3, radius: int = 32):
    """返回该词在原文中的若干上下文片段。"""
    out = []
    if not word:
        return out
    start = 0
    while len(out) < limit:
        i = text.find(word, start)
        if i < 0:
            break
        a = max(0, i - radius)
        b = min(len(text), i + len(word) + radius)
        snippet = text[a:b].replace("\n", " ").replace("\r", " ")
        if a > 0:
            snippet = "…" + snippet
        if b < len(text):
            snippet = snippet + "…"
        out.append(snippet.strip())
        start = i + len(word)
    return out


# ============================================================
# 四、化名库 + 映射生成
# ============================================================

class PseudoDB:
    """固定化名库（DPAPI 加密落盘）。同一原文跨文档使用同一化名。"""

    def __init__(self, path: str = PSEUDO_DB_FILE):
        self.path = path
        self.data = {}
        self.load()

    def load(self):
        try:
            if os.path.exists(self.path):
                obj = load_secret_json(self.path)
                self.data = obj.get("data", {}) if isinstance(obj, dict) else {}
        except Exception:
            self.data = {}
        if not isinstance(self.data, dict):
            self.data = {}
        # 清理历史误分类条目：例如手机号曾被按“人名”记进固定化名库
        try:
            self.sanitize()
        except Exception:
            pass

    def sanitize(self) -> int:
        """删除明显类别错配的条目：非号码类别下挂了纯数字长串（如号码存成人名）。"""
        removed = 0
        for cat in list(self.data.keys()):
            bucket = self.data.get(cat)
            if not isinstance(bucket, dict):
                continue
            for src in list(bucket.keys()):
                s = str(src).strip()
                if cat in ("人名", "地名", "机构", "地址") and s.isdigit() and len(s) >= 5:
                    del bucket[src]
                    removed += 1
            if not bucket:
                self.data.pop(cat, None)
        if removed:
            self.save()
        return removed

    def save(self):
        try:
            save_secret_json(self.path, {"version": VERSION, "data": self.data})
        except Exception:
            pass

    def get(self, label: str, src: str):
        return self.data.get(label, {}).get(src)

    def put(self, label: str, src: str, pseudo: str):
        self.data.setdefault(label, {})[src] = pseudo

    def delete(self, label: str, src: str):
        if label in self.data and src in self.data[label]:
            del self.data[label][src]
            self.save()
            return True
        return False

    def labels(self):
        return [k for k, v in self.data.items() if isinstance(v, dict) and v]

    def items(self, label: str):
        return sorted(self.data.get(label, {}).items())


def _fake_digits(src: str, keep_head: int = 3, rng: random.Random = None) -> str:
    rng = rng or random
    head = src[:keep_head]
    body = "".join(str(rng.randint(0, 9)) for _ in range(len(src) - keep_head))
    return head + body


def _fake_money(src: str, rng: random.Random) -> str:
    m = re.match(r"([\d.]+)(.*)", src)
    if not m:
        return src
    num, unit = m.group(1), m.group(2)
    factor = rng.uniform(0.85, 1.15)
    if "." in num:
        new_num = "%.2f" % (float(num) * factor)
    else:
        new_num = str(max(1, int(round(int(num) * factor))))
    return new_num + unit


def _fake_date(src: str, rng: random.Random) -> str:
    def repl_year(_m):
        return str(rng.randint(1955, 2015))

    def repl_month(m):
        sep = m.group(1)
        return sep + "%02d" % rng.randint(1, 12)

    def repl_day(m):
        sep = m.group(1)
        return sep + "%02d" % rng.randint(1, 28)

    s = re.sub(r"(?:19|20)\d{2}", repl_year, src)
    s = re.sub(r"([-年/.])\d{1,2}(?=[-月/.])", repl_month, s)
    s = re.sub(r"([-月/.])\d{1,2}", repl_day, s)
    return s


# 不对应粤西本地的身份证地区码（外省/外地市），仅用于生成格式合法的假号
_FAKE_REGION_CODES = (
    "110101", "120101", "310101", "330102", "320102",
    "420102", "510104", "500103", "610102", "440103",
)
_ID_WEIGHTS = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
_ID_CHECK = "10X98765432"


def _id_check_code(first17: str) -> str:
    total = sum(int(ch) * w for ch, w in zip(first17, _ID_WEIGHTS))
    return _ID_CHECK[total % 11]


def fake_idcard(rng: random.Random = None) -> str:
    """生成符合 GB11643 校验规则、地区码与生日均为虚构的 18 位身份证号。"""
    rng = rng or random
    region = rng.choice(_FAKE_REGION_CODES)
    year = rng.randint(1955, 2012)
    month = rng.randint(1, 12)
    # 日期上限取 28，避免处理大小月/闰年
    day = rng.randint(1, 28)
    seq = "%03d" % rng.randint(1, 999)
    first17 = "%s%04d%02d%02d%s" % (region, year, month, day, seq)
    return first17 + _id_check_code(first17)


def fake_identity_like(src: str, rng: random.Random = None) -> str:
    """身份证列：18 位主体换成合法假号；残疾证号等“身份证+后缀”保留后缀。
    非标准长度证件号按原长度与字符构成随机生成。"""
    rng = rng or random
    s = str(src or "").strip()
    m = re.match(r"^(\d{17}[\dXx])(.*)$", s)
    if m:
        return fake_idcard(rng) + m.group(2)
    return fake_code_like(s, rng)


def fake_code_like(src: str, rng: random.Random = None) -> str:
    """保持原编号长度与字符类型（数字/字母/分隔符）随机生成，避免破坏格式。"""
    rng = rng or random
    out = []
    for ch in str(src or ""):
        if ch.isdigit():
            out.append(str(rng.randint(0, 9)))
        elif ch.isalpha():
            out.append(chr(rng.randint(ord("A"), ord("Z"))) if ch.isupper()
                       else chr(rng.randint(ord("a"), ord("z"))))
        else:
            out.append(ch)
    return "".join(out)


class _NameGen:
    def __init__(self):
        self.i = 0
        self.surnames = list(dict.fromkeys(SURNAMES))

    def next(self) -> str:
        if self.i < len(NAME_POOL):
            name = NAME_POOL[self.i]
            self.i += 1
            return name
        j = self.i - len(NAME_POOL)
        sn = self.surnames[j % len(self.surnames)]
        g1 = GIVEN_CHARS[(j // len(self.surnames)) % len(GIVEN_CHARS)]
        g2 = GIVEN_CHARS[(j // (len(self.surnames) * len(GIVEN_CHARS))) % len(GIVEN_CHARS)]
        self.i += 1
        return sn + g1 + g2


class _CodeGen:
    """天干地支 22 个用完后加中文层号：甲村、乙村…亥村、甲一村…"""

    def __init__(self):
        self.idx = 0

    def next(self) -> str:
        k = self.idx
        self.idx += 1
        if k < len(CODE_CHARS):
            return CODE_CHARS[k]
        layer = k // len(CODE_CHARS)
        ch = CODE_CHARS[k % len(CODE_CHARS)]
        layer_s = CN_NUM[layer - 1] if 1 <= layer <= 10 else str(layer)
        return ch + layer_s


def build_mapping(items, source_text: str = "", db: PseudoDB = None,
                  stable: bool = True, rng_seed=None) -> dict:
    """items: [(原文, 类别)]。返回 {原文: 化名}。
    若提供固定化名库，已登记的词优先沿用，新化名同步入库。

    冲突检查全部用预计算集合完成（O(1)），并对所有生成循环设置尝试上限，
    避免整列收集到单字/通用短词时陷入死循环（v2.1.0 大数据卡死的根因）。
    """
    rng = random.Random(rng_seed)
    mapping = {}
    session_used = set()   # 本次文档已分配，防止同文档重名
    history_used = set()   # 固定化名库里的所有历史化名，防止新化名与旧化名撞车
    keys = [str(v) for v, _ in items if str(v)]

    if db is not None:
        for cat in db.labels():
            history_used.update(db.data[cat].values())

    # ---- 冲突检测的预计算结构（替代逐词遍历 keys / 全文搜索） ----
    key_set = set(k for k in keys if len(k) >= 2)
    search_text = source_text if source_text else "\n".join(keys)
    # 全文较长时用 2 字组合做预筛：候选的前两字不在原文任何相邻双字里，就不可能出现在原文中
    grams = None
    if len(search_text) > 50_000:
        grams = set(a + b for a, b in zip(search_text, search_text[1:]))

    def in_source(cand: str) -> bool:
        if not search_text:
            return False
        if grams is not None and len(cand) >= 2 and cand[:2] not in grams:
            return False
        return cand in search_text

    def conflicts_with_keys(cand: str) -> bool:
        """k in cand 检查：只可能发生在长度不超过候选的 key 上，直接枚举候选子串查集合。"""
        n = len(cand)
        if n < 2 or not key_set:
            return False
        for L in range(2, n + 1):
            if L > 12 and cand not in key_set:
                break
            for i in range(0, n - L + 1):
                if cand[i:i + L] in key_set:
                    return True
        return False

    def text_ok(cand: str, cached: bool = False) -> bool:
        # 缓存复用的化名本身就在 history_used 里，不能因此判冲突；
        # 但本次文档内仍不能重复分配。
        if not cand:
            return False
        if cand in session_used:
            return False
        if not cached and cand in history_used:
            return False
        if conflicts_with_keys(cand):
            return False
        if in_source(cand):
            return False
        return True

    # 任一生成器连续尝试上限；超过就转入确定性兜底，保证一定终止
    MAX_TRIES = 2000

    def fallback_unique(make_cand, alt_prefixes=("匿名", "代称", "化名", "对象", "编号")):
        """尝试上限用尽后的兜底，分三级，保证一定终止且不泄露原词。

        v2.1.1 的兜底是“固定 base + 递增序号”，若 base 自身就含有原词（例如
        机构后缀“社工站”恰好也是某列收集到的原值/词条），序号怎么变都判冲突，
        仍会死循环；现改为逐级换新候选。
        """
        # 1) 候选 + 序号（最多 200 次）
        base = make_cand()
        for n in range(1, 201):
            cand = "%s%d" % (base, n)
            if cand not in session_used and cand not in history_used \
                    and not conflicts_with_keys(cand) and not in_source(cand):
                return cand
        # 2) 换不含类别后缀的短化名：前缀 + 序号
        for pref in alt_prefixes:
            for n in range(1, 5001):
                cand = "%s%d" % (pref, n)
                if cand not in session_used and cand not in history_used \
                        and not conflicts_with_keys(cand) and not in_source(cand):
                    return cand
        # 3) 特殊字符兜底：生僻私用区单字，不会与任何真实词条/原文冲突
        for k in range(1, 5000):
            cand = chr(0xE000 + k)
            if cand not in session_used and cand not in history_used and not in_source(cand):
                return cand
        # 4) 理论上到不了的最后保底（纯序号，只保证唯一）
        n = 1
        while True:
            cand = "〔%d〕" % n
            if cand not in session_used and cand not in history_used:
                return cand
            n += 1

    def choose_suffix(preferred, pool, defaults):
        """为地名/机构挑选一个不会与已有词条冲突的后缀，避免所有候选都带冲突后缀。"""
        seen = set()
        for s in [preferred] + list(defaults) + list(pool):
            if s in seen:
                continue
            seen.add(s)
            if not s:
                continue
            probe = "甲" + s
            if not conflicts_with_keys(probe) and not in_source(probe):
                return s
        return preferred

    def unique(generator, suffix=""):
        for _ in range(MAX_TRIES):
            cand = generator.next() + suffix
            if text_ok(cand):
                return cand
        return fallback_unique(lambda: generator.next() + suffix)

    def unique_value(gen_fn, suffix=""):
        for _ in range(MAX_TRIES):
            cand = gen_fn() + suffix
            if text_ok(cand):
                return cand
        return fallback_unique(lambda: gen_fn() + suffix)

    def unique_by_counter(make_fn):
        """按全局计数器生成化名（邮箱/账号等），有上限与兜底，保证一定终止。"""
        nonlocal acct_i
        for _ in range(MAX_TRIES):
            acct_i += 1
            cand = make_fn(acct_i)
            if text_ok(cand):
                return cand
        acct_i += 1
        base = make_fn(acct_i)
        n = 1
        while True:
            cand = "%s-%d" % (base, n)
            if cand not in session_used and cand not in history_used:
                return cand
            n += 1

    name_gen = _NameGen()
    loc_gens = {}
    org_gens = {}
    addr_gen = _CodeGen()
    other_gen = _CodeGen()
    acct_i = 0

    # 长词优先，避免短词吃掉长词
    for val, label in sorted(items, key=lambda x: -len(str(x[0]))):
        val = str(val)
        if not val:
            continue

        pseudo = None
        # 1) 固定化名库命中（且在本文不冲突）
        if stable and db is not None and label not in ("金额",):
            cached_pseudo = db.get(label, val)
            if cached_pseudo and text_ok(cached_pseudo, cached=True):
                pseudo = cached_pseudo

        # 2) 生成新化名
        if pseudo is None:
            if label == "人名":
                pseudo = unique(name_gen)
            elif label == "地名":
                suf = ""
                for s in LOC_SUFFIX:
                    if val.endswith(s):
                        suf = s
                        break
                if suf:
                    suf = choose_suffix(suf, LOC_SUFFIX, ("村", "镇"))
                else:
                    # 村名主干（如“甲庄”）配“甲庄/乙庄”这类两字化名：
                    # 原文“甲庄村/甲庄村委会/甲庄小学/甲庄村民”都会变成“甲庄村/甲庄村委会/甲庄小学/甲庄村民”
                    suf = choose_suffix("庄", LOC_SUFFIX, ("庄", "村", "镇"))
                gen = loc_gens.setdefault(suf, _CodeGen())
                pseudo = unique(gen, suf)
            elif label == "机构":
                suf = "单位"
                for s in ORG_SUFFIX:
                    if val.endswith(s):
                        suf = s
                        break
                suf = choose_suffix(suf, ORG_SUFFIX, ("单位", "机构"))
                gen = org_gens.setdefault(suf, _CodeGen())
                pseudo = unique(gen, suf)
            elif label == "地址":
                pseudo = None
                for _ in range(MAX_TRIES):
                    addr_gen.idx += 1
                    cand = "住址%03d" % addr_gen.idx
                    if text_ok(cand):
                        pseudo = cand
                        break
                if pseudo is None:
                    pseudo = fallback_unique(
                        lambda: "住址%03d" % (addr_gen.idx + 1))
            elif label == "手机号":
                pseudo = _fake_digits(val, 3, rng)
            elif label == "身份证号":
                pseudo = fake_identity_like(val, rng)
            elif label == "银行卡号":
                pseudo = _fake_digits(val, 4, rng)
            elif label in ("档案编号", "编号"):
                pseudo = unique_value(lambda: fake_code_like(val, rng))
            elif label == "固定电话":
                pseudo = _fake_digits(val, 4, rng)
            elif label == "车牌号":
                pseudo = val[0] + val[1] + "".join(str(rng.randint(0, 9)) for _ in range(5))
            elif label == "电子邮箱":
                pseudo = unique_by_counter(lambda i: "user%d@example.com" % i)
            elif label in ("QQ号", "微信号"):
                if label == "微信号":
                    pseudo = unique_by_counter(lambda i: "anon%03d" % i)
                else:
                    pseudo = unique_by_counter(lambda i: str(1000000 + i))
            elif label == "金额":
                pseudo = _fake_money(val, rng)
                guard = 0
                while not text_ok(pseudo) and guard < 20:
                    pseudo = _fake_money(val, rng)
                    guard += 1
            elif label == "出生日期":
                pseudo = _fake_date(val, rng)
            else:
                pseudo = None
                for _ in range(MAX_TRIES):
                    cand = "信息" + other_gen.next()
                    if text_ok(cand):
                        pseudo = cand
                        break
                if pseudo is None:
                    pseudo = fallback_unique(lambda: "信息" + other_gen.next())

        mapping[val] = pseudo
        session_used.add(pseudo)
        history_used.add(pseudo)
        if stable and db is not None and label != "金额":
            db.put(label, val, pseudo)

    if stable and db is not None:
        db.save()
    return mapping


class Replacer:
    """字典树多关键词替换；fuzzy 时容忍化名内部被插入空白。"""

    END = "\x00"

    def __init__(self, mapping: dict, fuzzy: bool = False):
        self.mapping = mapping
        self.fuzzy = fuzzy
        self.root = {}
        for k, v in mapping.items():
            if not k:
                continue
            node = self.root
            for ch in k:
                node = node.setdefault(ch, {})
            node[self.END] = v
        self.firsts = set(ch for ch in self.root if ch != self.END)

    def apply(self, text: str) -> str:
        if not text or not self.firsts:
            return text
        root, firsts, fuzzy, END = self.root, self.firsts, self.fuzzy, self.END
        out = []
        i, n = 0, len(text)
        while i < n:
            c = text[i]
            if c in firsts:
                node = root
                j = i
                best_end = -1
                best_val = None
                while j < n:
                    cj = text[j]
                    if fuzzy and cj.isspace():
                        j += 1
                        continue
                    nxt = node.get(cj)
                    if nxt is None:
                        break
                    node = nxt
                    j += 1
                    if END in node:
                        best_end = j
                        best_val = node[END]
                if best_val is not None:
                    out.append(best_val)
                    i = best_end
                    continue
            out.append(c)
            i += 1
        return "".join(out)


def make_restorer(mapping: dict) -> Replacer:
    return Replacer({v: k for k, v in mapping.items()}, fuzzy=True)


def restore(text: str, mapping: dict) -> str:
    if not text or not mapping:
        return text
    return make_restorer(mapping).apply(text)


def _mask_original_values(norm_text: str, mapping: dict) -> str:
    """把已经还原出来的原词从文本里遮掉，避免原词本身包含另一个化名时误报残留。"""
    masked = norm_text
    for k in sorted({str(k) for k in mapping if k}, key=len, reverse=True):
        kn = re.sub(r"\s+", "", k)
        if len(kn) >= 2 and kn in masked:
            masked = masked.replace(kn, "\x00" * len(kn))
    return masked


def find_unrestored(text: str, mapping: dict):
    """还原后检查仍残留的化名（忽略空白，并排除原词本身含化名的误报）。
    返回 [(化名, 次数)]。"""
    if not text or not mapping:
        return []
    norm = re.sub(r"\s+", "", text)
    masked = _mask_original_values(norm, mapping)
    hits = []
    seen = set()
    for pseudo in mapping.values():
        if not pseudo:
            continue
        p = re.sub(r"\s+", "", str(pseudo))
        if len(p) < 2 or p in seen:
            continue
        seen.add(p)
        c = masked.count(p)
        if c:
            hits.append((pseudo, c))
    hits.sort(key=lambda x: -x[1])
    return hits


def find_unrestored_detail(text: str, mapping: dict, limit: int = 30):
    """返回残留化名明细：[{pseudo, original, count, snippets}]，便于逐条核对。"""
    if not text or not mapping:
        return []
    norm = re.sub(r"\s+", "", text)
    masked = _mask_original_values(norm, mapping)
    rev = {}
    for k, v in mapping.items():
        if v is not None:
            rev.setdefault(str(v), str(k))
    hits = []
    seen = set()
    for pseudo, original in rev.items():
        p = re.sub(r"\s+", "", pseudo)
        if len(p) < 2 or p in seen:
            continue
        seen.add(p)
        c = masked.count(p)
        if not c:
            continue
        snippets = []
        try:
            rx = re.compile(r"\s*".join(re.escape(ch) for ch in p))
            for m in rx.finditer(text):
                a = max(0, m.start() - 22)
                b = min(len(text), m.end() + 22)
                sn = text[a:b].replace("\r", " ").replace("\n", " ").strip()
                if a > 0:
                    sn = "…" + sn
                if b < len(text):
                    sn = sn + "…"
                snippets.append(sn)
                if len(snippets) >= 3:
                    break
        except Exception:
            pass
        hits.append({"pseudo": pseudo, "original": original,
                     "count": c, "snippets": snippets})
    hits.sort(key=lambda x: -x["count"])
    return hits[:limit]


def find_unrestored_locations(path: str, mapping: dict, detail=None, limit_per: int = 8):
    """对 Excel 文件定位残留化名所在的单元格：返回 {化名: [(Sheet!坐标, 片段), ...]}。"""
    if not mapping or not HAS_XLSX or not str(path).lower().endswith(XLSX_EXT):
        return {}
    if detail is None:
        try:
            detail = find_unrestored_detail(read_any(path), mapping)
        except Exception:
            return {}
    pseudos = []
    for h in detail:
        p = re.sub(r"\s+", "", str(h.get("pseudo", "")))
        if p:
            pseudos.append((h.get("pseudo"), p))
    if not pseudos:
        return {}
    out = {}
    try:
        wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
    except Exception:
        return {}
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    v = cell.value
                    if v is None or isinstance(v, bool):
                        continue
                    s = str(v)
                    if not s:
                        continue
                    try:
                        norm = re.sub(r"\s+", "", s)
                        masked = _mask_original_values(norm, mapping)
                    except Exception:
                        continue
                    for pseudo, p in pseudos:
                        if p in masked:
                            locs = out.setdefault(pseudo, [])
                            if len(locs) < limit_per:
                                sn = s.replace("\r", " ").replace("\n", " ").strip()
                                if len(sn) > 64:
                                    sn = sn[:62] + "…"
                                locs.append(("%s!%s" % (ws.title, cell.coordinate), sn))
    except Exception:
        pass
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return out


# ============================================================
# 五、Word / Excel / 文本读写
# ============================================================

LEGACY_EXT = {
    ".doc": "Word 97-2003 旧版文档（.doc）",
    ".wps": "WPS 文字文档（.wps）",
    ".pdf": "PDF 文件",
    ".et": "WPS 表格（.et）",
    ".ppt": "PowerPoint 演示文稿",
    ".pptx": "PowerPoint 演示文稿",
}

TEXT_EXT = (".txt", ".md", ".csv", ".json", ".log")
DOCX_EXT = (".docx",)
XLSX_EXT = (".xlsx", ".xlsm")


def ensure_supported(path: str):
    low = path.lower()
    for ext, name in LEGACY_EXT.items():
        if low.endswith(ext):
            raise RuntimeError(
                "暂不支持%s。请用 WPS/Office 打开后“另存为” .docx（表格另存为 .xlsx）再处理。" % name)


def _iter_table_paragraphs(table):
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                yield p
            for t in cell.tables:
                yield from _iter_table_paragraphs(t)


def _docx_parts(doc):
    """正文、页眉页脚、脚注尾注、批注所在的 XML 部件。"""
    parts = [doc.part]
    try:
        for rel in doc.part.rels.values():
            rt = rel.reltype
            if rt.endswith(("/header", "/footer", "/footnotes", "/endnotes", "/comments")):
                target = getattr(rel, "target_part", None)
                if target is not None:
                    parts.append(target)
    except Exception:
        pass
    return parts


def iter_docx_paragraphs(doc):
    """遍历文档内所有段落（含表格嵌套、页眉页脚、文本框、脚注批注）。

    注意：不能用 id(p_el) 去重——lxml 元素代理是临时对象，代理回收后 id 会被
    后续段落复用，导致表格后面的段落被误判“已遍历”而漏读/漏替换
    （v2.1.4 下方“负责人”列整列没替换的根因）。这里按部件去重即可，
    同一部件内 root.iter 不会重复产出同一个段落节点。
    """
    seen_parts = set()
    for part in _docx_parts(doc):
        try:
            root = part.element
        except Exception:
            continue
        try:
            part_key = str(getattr(part, "partname", "")) or str(id(part))
        except Exception:
            part_key = str(id(part))
        if part_key in seen_parts:
            continue
        seen_parts.add(part_key)
        for p_el in root.iter(qn("w:p")):
            try:
                yield Paragraph(p_el, doc)
            except Exception:
                continue


def _clear_doc_properties(doc):
    """清空作者、最后保存者、单位等身份属性。"""
    try:
        cp = doc.core_properties
        for attr in ("author", "last_modified_by", "title", "subject",
                     "keywords", "comments", "category", "content_status",
                     "identifier", "language", "version", "revision"):
            try:
                setattr(cp, attr, "")
            except Exception:
                pass
    except Exception:
        pass
    # 扩展属性里的 Company / Manager
    try:
        for part in doc.part.package.iter_parts():
            pn = str(getattr(part, "partname", ""))
            if pn.endswith("/app.xml") and hasattr(part, "_element"):
                for el in part._element.iter():
                    tag = el.tag.split("}")[-1]
                    if tag in ("Company", "Manager", "Application", "AppVersion"):
                        el.text = ""
    except Exception:
        pass


def _docx_collect_text_nodes(p_el):
    """收集段落自身所有文本节点 w:t（含超链接/修订插入/内容控件/域内的文字），
    跳过嵌套在文本框里的子段落，返回 (节点列表, 展示文本)。"""
    W_P, W_T = qn("w:p"), qn("w:t")
    W_TAB, W_BR, W_CR = qn("w:tab"), qn("w:br"), qn("w:cr")
    nodes, parts = [], []

    def walk(el):
        for ch in el:
            tag = ch.tag
            if tag == W_P:
                continue
            if tag == W_T:
                nodes.append(ch)
                parts.append(ch.text or "")
            elif tag == W_TAB:
                parts.append("\t")
            elif tag in (W_BR, W_CR):
                parts.append("\n")
            else:
                walk(ch)

    walk(p_el)
    return nodes, "".join(parts)


def _docx_paragraph_text(p_el) -> str:
    return _docx_collect_text_nodes(p_el)[1]


def _docx_replace_paragraph(p_el, func) -> bool:
    """对段落做替换，覆盖所有 w:t（不受 run 拆分、超链接、修订、控件影响）。"""
    nodes, old = _docx_collect_text_nodes(p_el)
    if not nodes:
        return False
    node_old = "".join(t.text or "" for t in nodes)
    if not node_old or not node_old.strip():
        return False
    new = func(node_old)
    if new == node_old:
        return False
    # 1) 能逐个文本节点替换时保留原有格式（加粗/字体等）
    parts = []
    changed = False
    for t in nodes:
        ot = t.text or ""
        nt = func(ot)
        if nt != ot:
            changed = True
        parts.append(nt)
    if changed and "".join(parts) == new:
        for t, nt in zip(nodes, parts):
            if nt != (t.text or ""):
                t.text = nt
                t.set(qn("xml:space"), "preserve")
        return True
    # 2) 跨节点：合并到第一个文本节点（段落/单元格格式保留，局部格式可能丢失）
    nodes[0].text = new
    nodes[0].set(qn("xml:space"), "preserve")
    for t in nodes[1:]:
        t.text = ""
    return True


def read_docx(path: str) -> str:
    if not HAS_DOCX:
        raise RuntimeError("缺少 python-docx，无法读取 Word 文件")
    doc = Document(path)
    lines = [_docx_paragraph_text(p._p) for p in iter_docx_paragraphs(doc)]
    return "\n".join(x for x in lines if x is not None)


def replace_docx(src: str, dst: str, func, clear_props: bool = True):
    if not HAS_DOCX:
        raise RuntimeError("缺少 python-docx，无法处理 Word 文件")
    doc = Document(src)

    for p in iter_docx_paragraphs(doc):
        try:
            _docx_replace_paragraph(p._p, func)
        except Exception:
            continue

    if clear_props:
        _clear_doc_properties(doc)
    doc.save(dst)


def read_xlsx(path: str) -> str:
    if not HAS_XLSX:
        raise RuntimeError("缺少 openpyxl，无法读取 Excel 文件")
    wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
    parts = []
    for ws in wb.worksheets:
        parts.append("【工作表：%s】" % ws.title)
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if v is None:
                    continue
                s = str(v)
                if s.strip():
                    parts.append(s)
    wb.close()
    return "\n".join(parts)


def detect_numeric_id_cells(path: str, limit: int = 30):
    """检测被存成数值的 15 位以上整数（身份证/卡号可能已在 Excel 中丢精度）。"""
    if not HAS_XLSX or not path.lower().endswith(XLSX_EXT):
        return []
    hits = []
    try:
        wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if isinstance(v, bool) or not isinstance(v, (int, float)):
                        continue
                    av = abs(v)
                    if 1e14 <= av < 1e19:
                        hits.append((ws.title, c.coordinate, str(v)))
                        if len(hits) >= limit:
                            wb.close()
                            return hits
        wb.close()
    except Exception:
        return []
    return hits


def replace_xlsx(src: str, dst: str, func, progress=None):
    if not HAS_XLSX:
        raise RuntimeError("缺少 openpyxl，无法处理 Excel 文件")
    from openpyxl.cell.cell import MergedCell
    wb = openpyxl.load_workbook(src, data_only=False)
    total = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                # 合并区域中除左上格外都是只读 MergedCell，赋值会抛异常
                if isinstance(cell, MergedCell):
                    continue
                v = cell.value
                if v is None:
                    continue
                if isinstance(v, str):
                    if v.startswith("="):
                        continue
                    nv = func(v)
                    if nv != v:
                        cell.value = nv
                        total += 1
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    if isinstance(v, float) and v.is_integer():
                        s = str(int(v))
                    else:
                        s = str(v)
                    nv = func(s)
                    if nv != s:
                        cell.value = nv
                        total += 1
        if progress:
            progress("工作表《%s》处理完，已改 %d 个单元格" % (ws.title, total))
    wb.save(dst)
    return total


def read_text_file(path: str) -> str:
    for enc in ("utf-8-sig", "utf-8", "gbk", "utf-16"):
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
    raise RuntimeError("无法识别文件编码")


def read_any(path: str) -> str:
    ensure_supported(path)
    low = path.lower()
    if low.endswith(DOCX_EXT):
        return read_docx(path)
    if low.endswith(XLSX_EXT):
        return read_xlsx(path)
    return read_text_file(path)


def replace_any(src: str, dst: str, func, progress=None):
    ensure_supported(src)
    low = src.lower()
    if low.endswith(DOCX_EXT):
        replace_docx(src, dst, func)
    elif low.endswith(XLSX_EXT):
        return replace_xlsx(src, dst, func, progress)
    else:
        with open(dst, "w", encoding="utf-8") as f:
            f.write(func(read_text_file(src)))
    return None


def output_ext(src: str) -> str:
    low = src.lower()
    if low.endswith(DOCX_EXT):
        return ".docx"
    if low.endswith(XLSX_EXT):
        return ".xlsx"
    return ".txt"


def is_office(src: str) -> bool:
    low = src.lower()
    return low.endswith(DOCX_EXT + XLSX_EXT)


def backup_file(path: str) -> str:
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    base, ext = os.path.splitext(path)
    bak = "%s_原始备份_%s%s" % (base, ts, ext)
    shutil.copy2(path, bak)
    return bak


# ============================================================
# 六、映射表归档 / 日志
# ============================================================

def archive_key_path(source_name: str) -> str:
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = os.path.splitext(os.path.basename(source_name or "文档"))[0]
    stem = re.sub(r'[\\/:*?"<>|]', "_", stem)[:40]
    return os.path.join(KEY_DIR, "%s_%s.key.json" % (stem, ts))


def list_archived_keys():
    if not os.path.isdir(KEY_DIR):
        return []
    out = []
    for fn in os.listdir(KEY_DIR):
        if fn.endswith(".key.json") or fn.endswith(".key.enc"):
            p = os.path.join(KEY_DIR, fn)
            try:
                out.append((p, os.path.getmtime(p), os.path.getsize(p)))
            except OSError:
                pass
    out.sort(key=lambda x: -x[1])
    return out


def append_log(action: str, **detail):
    try:
        os.makedirs(KEY_DIR, exist_ok=True)
        rec = {"t": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
               "action": action}
        rec.update(detail)
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except Exception:
        pass


# ============================================================
# 七、批量处理
# ============================================================

def batch_process(files, out_dir: str, wordlist: dict, db: PseudoDB,
                  replace_numbers: bool = True, progress=None, should_stop=None):
    """只自动替换：词表命中词 + 可选的高置信号码。
    其余疑似词不替换，汇总到报告。返回报告文本与统计。
    """
    os.makedirs(out_dir, exist_ok=True)
    all_words = wordlist or empty_wordlist()
    report_lines = []
    stats = {"files": 0, "changed_files": 0, "replacements": 0,
             "skipped": [], "keys": []}
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    for idx, path in enumerate(files, 1):
        if should_stop and should_stop():
            break
        name = os.path.basename(path)
        if progress:
            progress(idx, len(files), name)
        try:
            ensure_supported(path)
        except Exception as e:
            stats["skipped"].append((name, str(e)))
            report_lines.append("【跳过】%s\n  原因：%s\n" % (name, e))
            continue

        try:
            text = read_any(path)
            found = scan_sensitive(text, all_words)
        except Exception as e:
            stats["skipped"].append((name, "读取失败：%s" % e))
            report_lines.append("【跳过】%s\n  读取失败：%s\n" % (name, e))
            continue

        selected = []
        leftovers = []
        n_dict = n_num = 0
        for v, info in found.items():
            is_dict = info.get("src") == "dict"
            is_num = info["label"] in NUMBER_LABELS
            if is_dict:
                selected.append((v, info["label"]))
                n_dict += 1
            elif replace_numbers and is_num and info.get("checked"):
                selected.append((v, info["label"]))
                n_num += 1
            else:
                leftovers.append((v, info))

        stats["files"] += 1
        ext = output_ext(path)
        out_path = os.path.join(out_dir, os.path.splitext(name)[0] + "_脱敏" + ext)

        if not selected:
            report_lines.append("【无词表命中，未生成】%s" % name)
            if leftovers:
                report_lines.append("  疑似词（未替换，需人工确认）：")
                for v, info in sorted(leftovers, key=lambda x: -x[1]["count"])[:50]:
                    report_lines.append("    · %s（%s，%d 次）"
                                        % (v, info["label"], info["count"]))
                if len(leftovers) > 50:
                    report_lines.append("    …另有 %d 条" % (len(leftovers) - 50))
            report_lines.append("")
            continue

        mapping = build_mapping(selected, text, db=db, stable=True)
        rep = Replacer(mapping)
        try:
            replace_any(path, out_path, rep.apply)
        except Exception as e:
            stats["skipped"].append((name, "写出失败：%s" % e))
            report_lines.append("【失败】%s\n  写出失败：%s\n" % (name, e))
            continue

        key_path = archive_key_path(name)
        try:
            save_secret_json(key_path, {
                "app": APP_NAME, "version": VERSION,
                "created": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "source_file": name, "mapping": mapping})
            stats["keys"].append(key_path)
        except Exception:
            key_path = ""

        stats["changed_files"] += 1
        stats["replacements"] += len(mapping)
        report_lines.append("【已脱敏】%s → %s" % (name, os.path.basename(out_path)))
        report_lines.append("  替换词条 %d（词表 %d、号码 %d）；映射表：%s"
                            % (len(mapping), n_dict, n_num,
                               os.path.basename(key_path) if key_path else "保存失败"))
        if leftovers:
            report_lines.append("  未替换的疑似词（建议人工确认后单独处理）：")
            for v, info in sorted(leftovers, key=lambda x: -x[1]["count"])[:50]:
                mark = "＊" if info.get("src") == "dict" else ""
                report_lines.append("    · %s（%s%s，%d 次）"
                                    % (v, info["label"], mark, info["count"]))
            if len(leftovers) > 50:
                report_lines.append("    …另有 %d 条" % (len(leftovers) - 50))
        report_lines.append("")

    header = [
        "批量脱敏扫描报告",
        "生成时间：%s" % datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "处理文件：%d；生成脱敏文件：%d；替换词条：%d"
        % (stats["files"], stats["changed_files"], stats["replacements"]),
        "说明：批量模式只自动替换词表确认词%s；其余疑似词未改动，见各文件清单。"
        % ("和高置信号码" if replace_numbers else ""),
        "=" * 60,
        "",
    ]
    report = "\n".join(header + report_lines)
    report_path = os.path.join(out_dir, "批量扫描报告_%s.txt" % ts)
    try:
        with open(report_path, "w", encoding="utf-8-sig") as f:
            f.write(report)
    except Exception:
        report_path = ""

    append_log("batch", files=stats["files"], changed=stats["changed_files"],
               replacements=stats["replacements"], out_dir=out_dir)
    return report, report_path, stats
