#!/usr/bin/env python3
"""sms-sign-doctor：国内短信签名体检。

两件事：
  name  申请签名前，按云厂商公开的签名规范预检签名名称（长度、符号、连续子串、地域、来源类型）
  log   读短信发送记录导出表（CSV/XLSX），按签名 × 运营商统计失败，
        找出“报备没完成/已失效”“单网全挂”“闲置太久可能已被运营商作废”的签名

只读本地文件，不联网，不调用任何云厂商接口，也不发短信。纯 Python 标准库（3.9+）。
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import re
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

__version__ = "0.1.0"

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}

# ================================================================== 签名名称预检

PROVINCES = ["北京", "天津", "上海", "重庆", "河北", "山西", "辽宁", "吉林", "黑龙江", "江苏", "浙江",
             "安徽", "福建", "江西", "山东", "河南", "湖北", "湖南", "广东", "海南", "四川", "贵州",
             "云南", "陕西", "甘肃", "青海", "台湾", "内蒙古", "广西", "西藏", "宁夏", "新疆", "香港", "澳门"]

CITIES = """石家庄 唐山 秦皇岛 邯郸 邢台 保定 张家口 承德 沧州 廊坊 衡水 太原 大同 阳泉 长治 晋城 朔州 晋中 运城 忻州 临汾 吕梁
呼和浩特 包头 乌海 赤峰 通辽 鄂尔多斯 呼伦贝尔 巴彦淖尔 乌兰察布 沈阳 大连 鞍山 抚顺 本溪 丹东 锦州 营口 阜新 辽阳 盘锦 铁岭 朝阳 葫芦岛
长春 四平 辽源 通化 白山 松原 白城 延边 哈尔滨 齐齐哈尔 鸡西 鹤岗 双鸭山 大庆 伊春 佳木斯 七台河 牡丹江 黑河 绥化
南京 无锡 徐州 常州 苏州 南通 连云港 淮安 盐城 扬州 镇江 泰州 宿迁 杭州 宁波 温州 嘉兴 湖州 绍兴 金华 衢州 舟山 台州 丽水
合肥 芜湖 蚌埠 淮南 马鞍山 淮北 铜陵 安庆 黄山 滁州 阜阳 宿州 六安 亳州 池州 宣城 福州 厦门 莆田 三明 泉州 漳州 南平 龙岩 宁德
南昌 景德镇 萍乡 九江 新余 鹰潭 赣州 吉安 宜春 抚州 上饶 济南 青岛 淄博 枣庄 东营 烟台 潍坊 济宁 泰安 威海 日照 临沂 德州 聊城 滨州 菏泽
郑州 开封 洛阳 平顶山 安阳 鹤壁 新乡 焦作 濮阳 许昌 漯河 三门峡 南阳 商丘 信阳 周口 驻马店 济源 武汉 黄石 十堰 宜昌 襄阳 鄂州 荆门 孝感 荆州 黄冈 咸宁 随州 恩施 仙桃 潜江 天门
长沙 株洲 湘潭 衡阳 邵阳 岳阳 常德 张家界 益阳 郴州 永州 怀化 娄底 湘西 广州 韶关 深圳 珠海 汕头 佛山 江门 湛江 茂名 肇庆 惠州 梅州 汕尾 河源 阳江 清远 东莞 中山 潮州 揭阳 云浮
南宁 柳州 桂林 梧州 北海 防城港 钦州 贵港 玉林 百色 贺州 河池 来宾 崇左 海口 三亚 三沙 儋州
成都 自贡 攀枝花 泸州 德阳 绵阳 广元 遂宁 内江 乐山 南充 眉山 宜宾 广安 达州 雅安 巴中 资阳 阿坝 甘孜 凉山 贵阳 六盘水 遵义 安顺 毕节 铜仁 黔西南 黔东南 黔南
昆明 曲靖 玉溪 保山 昭通 丽江 普洱 临沧 楚雄 红河 文山 西双版纳 大理 德宏 怒江 迪庆 拉萨 日喀则 昌都 林芝 山南 那曲
西安 铜川 宝鸡 咸阳 渭南 延安 汉中 榆林 安康 商洛 兰州 嘉峪关 金昌 白银 天水 武威 张掖 平凉 酒泉 庆阳 定西 陇南 临夏 甘南
西宁 海东 海北 黄南 果洛 玉树 海西 银川 石嘴山 吴忠 固原 中卫 乌鲁木齐 克拉玛依 吐鲁番 哈密 昌吉 博尔塔拉 巴音郭楞 阿克苏 克孜勒苏 喀什 和田 伊犁 塔城 阿勒泰 石河子
义乌 昆山 江阴 张家港 常熟 太仓 宜兴 晋江 石狮 南安 福清 慈溪 余姚 诸暨 瑞安 乐清 永康 海宁 桐乡 温岭 寿光 胶州 平度 即墨 荣成 顺德 浦东""".split()
REGIONS = sorted(set(PROVINCES + CITIES), key=len, reverse=True)

ORG_SUFFIX = ["股份有限公司", "有限责任公司", "有限公司", "集团", "公司", "合伙企业", "工作室", "事务所",
              "研究院", "中心", "协会", "学校", "医院"]

BAD_SOURCES = {
    "app": "运营商已明确不再支持以已上线 APP（含软著）为来源的签名（阿里云签名规范）",
    "mp": "公众号/小程序来源可能极大程度面临发送失败（阿里云）；腾讯云建议停用 APP/网站/公众号/小程序类型，改用公司或商标",
    "shop": "电商店铺名来源可能极大程度面临发送失败（阿里云）",
    "website": "已备案网站来源可能极大程度面临发送失败（阿里云）；腾讯云建议改用公司或商标",
    "test": "测试/学习、线上试用来源可能极大程度面临发送失败（阿里云），正式业务别用",
}

_BRACKETS = "()（）【】[]［］〔〕{}<>《》"


def _is_emoji(ch):
    cp = ord(ch)
    return (0x1F000 <= cp <= 0x1FAFF or 0x2600 <= cp <= 0x27BF or 0xFE00 <= cp <= 0xFE0F
            or cp == 0x200D or 0x1F900 <= cp <= 0x1F9FF)


def _allowed_char(ch):
    if "一" <= ch <= "鿿" or "㐀" <= ch <= "䶿":
        return True
    return ch.isascii() and ch.isalnum()


def company_variants(company):
    """全称去括号的两种写法：只去括号符号保留里面的字 / 连括号内容一起去掉。"""
    c = re.sub(r"\s+", "", company)
    keep = "".join(ch for ch in c if ch not in _BRACKETS)
    drop = re.sub(r"[（(【\[［〔][^）)】\]］〕]*[）)】\]］〕]", "", c)
    out = []
    for v in (c, keep, drop):
        if v and v not in out:
            out.append(v)
    return out


def bracket_region(company):
    m = re.search(r"[（(]([^）)]{2,8})[）)]", company)
    if not m:
        return None
    inner = m.group(1)
    if any(inner.startswith(p) for p in REGIONS) or re.search(r"(省|市|区|县|自治州|盟)$", inner):
        return inner
    return None


def leading_region(company):
    c = re.sub(r"\s+", "", company)
    for p in REGIONS:
        if c.startswith(p):
            m = re.match(p + r"(省|市|自治区|壮族自治区|回族自治区|维吾尔自治区|特别行政区|自治州|地区|县|区)?", c)
            return m.group(0)
    m = re.match(r"([一-鿿]{2,4}?(?:市|县|区|州|盟))", c)
    if m:
        return m.group(1)
    return None


def check_name(sign, company=None, source="company", trademark=None, region=None, max_len=18):
    """返回 {"sign", "level": 不通过/有风险/通过, "items": [(级别, 说明)]}。"""
    items = []
    s = sign
    if s.startswith("【") and s.endswith("】") and len(s) > 2:
        items.append(("提示", "签名名称不用带【】，平台发送时会自动加；这里按去掉【】检查"))
        s = s[1:-1]
    n = len(s)
    if n < 2 or n > max_len:
        items.append(("不通过", f"长度 {n} 个字符，阿里云短信签名限 2～{max_len} 个字符（中英文、数字都按 1 个算）"))
    if re.search(r"\s", s):
        items.append(("不通过", "含空格或换行，签名不支持空格"))
    if any(ch in _BRACKETS for ch in s):
        items.append(("不通过", "含括号（中英文圆括号、【】、[] 等），签名不支持；全称带括号的去掉括号保持文字连续"))
    emo = [ch for ch in s if _is_emoji(ch)]
    if emo:
        items.append(("不通过", "含 emoji：" + "".join(emo)))
    other = sorted({ch for ch in s if not _allowed_char(ch) and not ch.isspace() and ch not in _BRACKETS
                    and not _is_emoji(ch) and unicodedata.east_asian_width(ch) != "F"})
    if other:
        items.append(("不通过", "含特殊符号：" + " ".join(other) + "（只支持中文、英文、数字）"))
    if re.search(r"测试|test", s, re.I):
        items.append(("不通过", "含“测试/test”，签名规范明确不支持"))
    if any(unicodedata.east_asian_width(ch) == "F" for ch in s):
        items.append(("不通过", "含全角英文或数字，改成半角"))

    src = (source or "company").lower()
    if src in BAD_SOURCES:
        items.append(("不通过" if src == "app" else "有风险", BAD_SOURCES[src]))
    elif src == "trademark":
        if not trademark:
            items.append(("有风险", "商标来源要给出商标注册证上的名称（--trademark），签名必须与之完全一致"))
        elif s != re.sub(r"\s+", "", trademark):
            items.append(("不通过", f"商标来源要求签名与注册证名称“{trademark}”完全一致，不能加字、减字或只用一部分"))
        items.append(("提示", "运营商对商标来源报备明显慢于企业名来源（阿里云），能用企业名就用企业名"))
    elif src == "company":
        if not company:
            items.append(("有风险", "没给企业全称（--company），没法核对是不是全称的连续子串"))
        else:
            vs = company_variants(company)
            full_forms = [re.sub(r"\s+", "", company)] + vs
            if s in full_forms:
                items.append(("通过", "与营业执照全称一致"))
            else:
                hit = [v for v in vs if s in v]
                if not hit:
                    items.append(("不通过", "不是营业执照全称从左到右的连续子串（跳字、乱序、加字都不行），例：全称"
                                  f"“{vs[0]}”"))
                else:
                    reg = region or bracket_region(company) or leading_region(company)
                    if reg:
                        reg_core = re.sub(r"(省|市|自治区|壮族自治区|回族自治区|维吾尔自治区|特别行政区|自治州|地区|县|区)$", "", reg)
                        if reg not in s and reg_core not in s:
                            items.append(("不通过", f"简称没带地域“{reg}”：阿里云要求企业简称必须包含省/市/区等地域名称"))
                    else:
                        items.append(("有风险", "全称里没认出地域名（字号在前、地名在中间的，用 --region 指定），"
                                      "阿里云要求简称带地域，请人工核对"))
                    if len(s) < 4:
                        items.append(("有风险", "简称不足 4 个字，阿里云建议 4 个字以上，太短可能对应多家企业"))
                    if not any(sfx in s for sfx in ORG_SUFFIX) and len(s) <= 4 and reg and s.replace(reg, "") == "":
                        items.append(("不通过", "简称只剩地名，不能唯一标识企业"))
    else:
        items.append(("有风险", f"不认识的来源类型 {source}，可选 company/trademark/app/mp/shop/website/test"))

    if not any(lv in ("不通过", "有风险", "通过") for lv, _ in items):
        items.append(("通过", "名称规则检查没发现问题；还要等平台审核和三家运营商实名制报备（通常 5～10 个工作日）"))
    level = "不通过" if any(lv == "不通过" for lv, _ in items) else ("有风险" if any(lv == "有风险" for lv, _ in items) else "通过")
    return {"sign": sign, "level": level, "items": items}


# ================================================================== 读表

def _col_num(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def read_xlsx_rows(path, sheet=None):
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t")))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = {}
        if "xl/_rels/workbook.xml.rels" in names:
            for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")).findall("pr:Relationship", NS):
                tgt = r.get("Target", "").lstrip("/")
                if not tgt.startswith("xl/"):
                    tgt = "xl/" + tgt
                rels[r.get("Id")] = tgt
        sheets = [(sh.get("name"), rels.get(sh.get(f"{{{NS['r']}}}id"))) for sh in wb.findall("m:sheets/m:sheet", NS)]
        if not sheets:
            raise ValueError("xlsx 里没有工作表")
        part = sheets[0][1]
        if sheet is not None:
            hit = [p for nm, p in sheets if nm == sheet]
            if not hit:
                raise ValueError(f"没有名为“{sheet}”的工作表")
            part = hit[0]
        grid = {}
        root = ET.fromstring(z.read(part))
        for c in root.iter(f"{{{NS['m']}}}c"):
            m = re.match(r"([A-Z]+)(\d+)$", c.get("r") or "")
            if not m:
                continue
            t = c.get("t")
            v_el = c.find("m:v", NS)
            if t == "s" and v_el is not None:
                val = shared[int(v_el.text)]
            elif t == "inlineStr":
                val = "".join(x.text or "" for x in c.iter(f"{{{NS['m']}}}t"))
            elif v_el is not None:
                val = v_el.text or ""
            else:
                continue
            grid[(int(m.group(2)), _col_num(m.group(1)))] = val
    if not grid:
        return []
    nr = max(r for r, _ in grid)
    nc = max(c for _, c in grid)
    return [[grid.get((r, c), "") for c in range(1, nc + 1)] for r in range(1, nr + 1)]


def read_rows(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        return read_xlsx_rows(path, sheet)
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = raw.decode("latin-1")
    return [row for row in csv.reader(io.StringIO(text)) if any(x.strip() for x in row)]


# ================================================================== 号段 → 运营商

_P3 = {}
for _c, _ps in {
    "移动": "134 135 136 137 138 139 147 148 150 151 152 157 158 159 165 172 178 182 183 184 187 188 195 197 198",
    "联通": "130 131 132 145 146 155 156 166 167 171 175 176 185 186 196",
    "电信": "133 149 153 162 173 177 180 181 189 190 191 193 199",
    "广电": "192",
}.items():
    for _p in _ps.split():
        _P3[_p] = _c
_P4_170 = {"0": "电信", "1": "电信", "2": "电信", "3": "移动", "5": "移动", "6": "移动",
           "4": "联通", "7": "联通", "8": "联通", "9": "联通"}


def norm_phone(s):
    d = re.sub(r"\D", "", str(s or ""))
    if d.startswith("0086"):
        d = d[4:]
    elif d.startswith("86") and len(d) == 13:
        d = d[2:]
    return d


_MASKED = re.compile(r"^(?:\+?86[\s-]?)?(1\d{2,3})[\s-]?([*xX]{4,5})[\s-]?(\d{3,4})$")


def carrier_of(phone):
    s = str(phone or "").strip()
    m = _MASKED.match(s)
    if m and sum(len(g) for g in m.groups()) == 11:  # 平台导出的脱敏号码：138****8000，只看露出来的号段
        head = m.group(1)
        if head[:3] in ("170", "134", "174"):
            if len(head) == 4:
                if head[:3] == "170":
                    return _P4_170.get(head[3], "未知")
                if head in ("1349", "1740"):
                    return "卫星"
                return _P3.get(head[:3], "未知")
            return "未知"
        return _P3.get(head[:3], "未知")
    d = norm_phone(phone)
    if len(d) != 11 or not d.startswith("1"):
        return "未知"
    if d[:3] == "170":
        return _P4_170.get(d[3], "未知")
    if d[:4] == "1349":
        return "卫星"
    if d[:4] == "1740":
        return "卫星"
    return _P3.get(d[:3], "未知")


# ================================================================== 错误码分类

REG_CODES = {"PORT_NOT_REGISTERED", "ISP.PORT_NOT_REGISTERED", "E:EXT", "YX:8023", "HD:23", "SIGFAIL",
             "JL:0022", "AP:17"}
SIGN_CODES = {"ISV.SIGN_STATE_ILLEGAL", "ISV.SMS_SIGN_ILLEGAL", "ISV.SMS_SIGNATURE_ILLEGAL", "SIGNERR", "SIGN",
              "E:SIGN", "JL:0023", "YX:9431", "-15", "YX:9429", "YX:9425", "S:6", "SIGNATURE_BLACKLIST",
              "ISV.SMS_SIGNATURE_SCENE_ILLEGAL", "ISV.SIGN_NAME_ILLEGAL", "ISV.SIGN_SOURCE_ILLEGAL"}
BLACK_CODES = {"MOBILE_IN_BLACK", "MBBLACK", "BLACK", "TUIDING", "YX:8008", "-144", "JL:0028",
               "ISV.BLACK_KEY_CONTROL_LIMIT"}
MAYBE_REG_CODES = {"REJECTD", "REJECTED", "UNDELIV", "SP_UNKNOWN_ERROR", "CONTENT_KEYWORD"}
OK_CODES = {"", "OK", "DELIVRD", "DELIVERED", "0", "SUCCESS", "成功", "发送成功", "接收成功", "用户接收成功", "3"}

CAT_LABEL = {"reg": "报备类", "sign": "签名不可用", "black": "黑名单/退订", "maybe": "可疑（报备没完成时也报这些）",
             "other": "其他"}


def classify_code(code):
    c = str(code or "").strip()
    u = c.upper()
    if u in REG_CODES or "未报备" in c or "实名制报备" in c or "端口号尚未" in c or "PORT_NOT_REGISTERED" in u:
        return "reg"
    if u in SIGN_CODES or "签名" in c and ("错误" in c or "不可用" in c or "禁止" in c or "屏蔽" in c or "无效" in c):
        return "sign"
    if u in BLACK_CODES or "黑名单" in c or "退订" in c:
        return "black"
    if u in MAYBE_REG_CODES:
        return "maybe"
    return "other"


# ================================================================== 发送记录

COLS = {
    "phone": ["手机号", "手机号码", "接收号码", "号码", "phonenum", "phone_number", "phonenumber", "phone", "mobile", "receiver"],
    "sign": ["签名", "签名名称", "短信签名", "signname", "sign_name", "sign"],
    "status": ["发送状态", "状态", "回执状态", "接收状态", "sendstatus", "report_status", "status"],
    "code": ["错误码", "回执码", "状态码", "运营商错误码", "errcode", "err_code", "errorcode", "error_code", "code"],
    "desc": ["错误信息", "失败原因", "回执描述", "描述", "errmsg", "description", "desc", "message"],
    "time": ["发送时间", "提交时间", "发送日期", "接收时间", "senddate", "send_date", "user_receive_time", "time", "date"],
}


def _norm_h(h):
    return re.sub(r"[\s_]+", "_", str(h).strip().lower()).strip("_")


def map_columns(header, overrides=None):
    overrides = overrides or {}
    hn = [_norm_h(h) for h in header]
    out = {}
    for key, cands in COLS.items():
        if overrides.get(key):
            want = _norm_h(overrides[key])
            if want not in hn:
                raise ValueError(f"找不到列“{overrides[key]}”，表头是：{', '.join(header)}")
            out[key] = hn.index(want)
            continue
        for cand in cands:
            cn = _norm_h(cand)
            if cn in hn and hn.index(cn) not in out.values():
                out[key] = hn.index(cn)
                break
    for need in ("phone", "sign"):
        if need not in out:
            raise ValueError(f"认不出“{need}”列（{'/'.join(COLS[need][:4])}…），用 --col-{need} 指定。表头：{', '.join(header)}")
    if "status" not in out and "code" not in out:
        raise ValueError("既没有状态列也没有错误码列，没法判断成功失败；用 --col-status 或 --col-code 指定")
    return out


def parse_time(s):
    s = str(s or "").strip()
    if not s:
        return None
    if re.fullmatch(r"\d{5}(\.\d+)?", s):  # Excel 序列日期
        return dt.datetime(1899, 12, 30) + dt.timedelta(days=float(s))
    if re.fullmatch(r"\d{13}", s):
        return dt.datetime.fromtimestamp(int(s) / 1000)
    if re.fullmatch(r"\d{10}", s):
        return dt.datetime.fromtimestamp(int(s))
    s2 = s.replace("/", "-").replace("T", " ").replace("年", "-").replace("月", "-").replace("日", "")
    s2 = re.sub(r"(\.\d+)?([+-]\d{2}:?\d{2}|Z)?$", "", s2)
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%Y%m%d%H%M%S", "%Y%m%d"):
        try:
            return dt.datetime.strptime(s2.strip(), fmt)
        except ValueError:
            continue
    return None


SUCCESS_STATUS = {"成功", "发送成功", "接收成功", "用户接收成功", "success", "succeeded", "delivrd", "delivered", "3"}
PENDING_STATUS = {"等待回执", "发送中", "1", "pending", "sending", "waiting", "未知"}


def row_outcome(status, code, desc):
    st = str(status or "").strip().lower()
    cd = str(code or "").strip()
    if st in PENDING_STATUS and not cd:
        return "pending", ""
    if st in SUCCESS_STATUS:
        return "ok", ""
    if not st and cd.upper() in OK_CODES:
        return "ok", ""
    key = cd or str(desc or "").strip() or st or "(无错误码)"
    return "fail", key


def analyze_log(rows, today=None, overrides=None, min_sends=5):
    if not rows:
        raise ValueError("表是空的")
    header, body = rows[0], rows[1:]
    cm = map_columns(header, overrides)

    def get(r, k):
        i = cm.get(k)
        return r[i] if i is not None and i < len(r) else ""

    sigs = {}
    tmax = None
    for r in body:
        sign = str(get(r, "sign")).strip().strip("【】") or "(空签名)"
        car = carrier_of(get(r, "phone"))
        out, key = row_outcome(get(r, "status"), get(r, "code"), get(r, "desc"))
        t = parse_time(get(r, "time"))
        if t and (tmax is None or t > tmax):
            tmax = t
        s = sigs.setdefault(sign, {"total": 0, "ok": 0, "fail": 0, "pending": 0, "cars": {}, "codes": {},
                                   "cats": {}, "last_ok": None, "last_send": None, "reg_cars": set()})
        c = s["cars"].setdefault(car, {"total": 0, "ok": 0, "fail": 0, "last_ok": None})
        s["total"] += 1
        c["total"] += 1
        s[out] += 1
        if out in ("ok", "fail"):
            c[out] += 1
        if t and (s["last_send"] is None or t > s["last_send"]):
            s["last_send"] = t
        if out == "ok" and t:
            if s["last_ok"] is None or t > s["last_ok"]:
                s["last_ok"] = t
            if c["last_ok"] is None or t > c["last_ok"]:
                c["last_ok"] = t
        if out == "fail":
            cat = classify_code(key)
            s["codes"][key] = s["codes"].get(key, 0) + 1
            s["cats"][cat] = s["cats"].get(cat, 0) + 1
            if cat == "reg":
                s["reg_cars"].add(car)

    if today is None:
        today = (tmax or dt.datetime.now()).date()
    elif isinstance(today, str):
        today = dt.date.fromisoformat(today)

    report = []
    for sign, s in sorted(sigs.items(), key=lambda kv: -kv[1]["total"]):
        flags = []
        done = s["ok"] + s["fail"]
        if s["cats"].get("reg"):
            flags.append(("高", f"有 {s['cats']['reg']} 条报备类失败（PORT_NOT_REGISTERED 一类），涉及 "
                          + "、".join(sorted(s["reg_cars"])) + "：这个签名在这些网的实名制报备没完成或已失效，"
                          "先去控制台看“报备结果”，资质不对就换绑资质，对的就继续少量多批次往三网发"))
        if s["cats"].get("sign"):
            flags.append(("高", f"有 {s['cats']['sign']} 条签名不可用/签名错误，签名本身被拒或被屏蔽，按规范重申"))
        big3 = {k: v for k, v in s["cars"].items() if k in ("移动", "联通", "电信")}
        for car, c in big3.items():
            n = c["ok"] + c["fail"]
            if n < min_sends:
                continue
            fr = c["fail"] / n
            others = [o for k, o in big3.items() if k != car and (o["ok"] + o["fail"]) >= min_sends]
            if fr >= 0.8 and others and all(o["fail"] / (o["ok"] + o["fail"]) <= 0.2 for o in others):
                flags.append(("高", f"单网全挂：{car} 失败率 {fr:.0%}（{c['fail']}/{n}），另外几网基本正常，"
                              f"像是{car}这一网的报备没过或被停用"))
        if s["cats"].get("maybe") and done and s["cats"]["maybe"] / done >= 0.3:
            flags.append(("中", f"REJECTD/UNDELIV/SP_UNKNOWN_ERROR 一类占 {s['cats']['maybe'] / done:.0%}：阿里云说明签名还在"
                          "“报备中/已报备待验证”时也会报这些，先查报备结果再查号码和文案"))
        ref = s["last_ok"]
        if ref is None:
            flags.append(("高" if done else "中", "表里这个签名没有一条成功记录"))
        else:
            idle = (today - ref.date()).days
            if idle >= 180:
                flags.append(("高", f"最后一次发成功是 {ref:%Y-%m-%d}，已闲置 {idle} 天：阿里云写超过 6 个月无发送记录"
                              "通常会变“报备失效”，腾讯云超 3 个月显示“已失效-长期未使用”，基本要重新报备（5～10 个工作日）"))
            elif idle >= 90:
                flags.append(("高", f"最后一次发成功是 {ref:%Y-%m-%d}，已闲置 {idle} 天：腾讯云超 3 个月未使用就显示"
                              "“已失效”，阿里云 6 个月；赶紧少量发几条看还通不通，不通就重新报备"))
            elif idle >= 7:
                flags.append(("中", f"最后一次发成功是 {ref:%Y-%m-%d}，已闲置 {idle} 天：运营商闲置失效时限各省不统一，"
                              "最短 7 天，失效前不通知；要长期留着用的签名，每天三网各有少量真实发送"))
            for car, c in big3.items():
                if c["last_ok"] is not None:
                    ci = (today - c["last_ok"].date()).days
                    if ci >= 7 and idle < 7:
                        flags.append(("中", f"{car} 已 {ci} 天没有成功记录（别的网有）：单网闲置也可能单网失效"))
            missing = [k for k in ("移动", "联通", "电信") if k not in big3 or big3[k]["ok"] == 0]
            if missing and idle < 7 and done >= min_sends:
                flags.append(("中", "这段记录里 " + "、".join(missing) + " 一条成功都没有：没发过的网，报备可能一直没被“验证”"))
        level = "高" if any(f[0] == "高" for f in flags) else ("中" if flags else "正常")
        report.append({
            "sign": sign, "level": level, "total": s["total"], "ok": s["ok"], "fail": s["fail"],
            "pending": s["pending"],
            "fail_rate": (s["fail"] / done) if done else None,
            "last_ok": s["last_ok"].strftime("%Y-%m-%d %H:%M") if s["last_ok"] else "",
            "cars": {k: {"total": v["total"], "ok": v["ok"], "fail": v["fail"],
                         "last_ok": v["last_ok"].strftime("%Y-%m-%d") if v["last_ok"] else ""}
                     for k, v in sorted(s["cars"].items())},
            "top_codes": sorted(s["codes"].items(), key=lambda kv: -kv[1])[:8],
            "cats": {CAT_LABEL[k]: v for k, v in s["cats"].items()},
            "flags": flags,
        })
    return {"today": today.isoformat(), "rows": len(body), "signs": report}


# ================================================================== 输出

def md_name(results):
    out = ["# 短信签名名称预检", "", "| 签名 | 结论 | 说明 |", "|---|---|---|"]
    for r in results:
        notes = "<br>".join(f"【{lv}】{t}" for lv, t in r["items"])
        out.append(f"| {r['sign']} | {r['level']} | {notes} |")
    out += ["", "> 依据：阿里云短信签名规范、腾讯云签名实名制报备说明。名称过了只说明不违反公开规则，"
            "平台审核和运营商报备另算。"]
    return "\n".join(out)


def md_log(res):
    out = [f"# 短信签名体检（按 {res['today']} 算闲置天数，共 {res['rows']} 条记录）", ""]
    out += ["| 签名 | 风险 | 条数 | 成功 | 失败 | 失败率 | 最后成功 | 移动 成/败 | 联通 成/败 | 电信 成/败 |",
            "|---|---|---|---|---|---|---|---|---|---|"]
    for s in res["signs"]:
        def cb(k):
            c = s["cars"].get(k)
            return f"{c['ok']}/{c['fail']}" if c else "-"
        fr = f"{s['fail_rate']:.0%}" if s["fail_rate"] is not None else "-"
        out.append(f"| {s['sign']} | {s['level']} | {s['total']} | {s['ok']} | {s['fail']} | {fr} | {s['last_ok'] or '无'} "
                   f"| {cb('移动')} | {cb('联通')} | {cb('电信')} |")
    for s in res["signs"]:
        out += ["", f"## {s['sign']}（{s['level']}）", ""]
        if s["flags"]:
            out += [f"- 【{lv}】{t}" for lv, t in s["flags"]]
        else:
            out.append("- 没发现问题")
        if s["top_codes"]:
            out.append("- 失败码前几名：" + "；".join(f"{k} ×{v}（{CAT_LABEL[classify_code(k)]}）" for k, v in s["top_codes"]))
    out += ["", "> 运营商按号段判断，携号转网的号码会算错网；“未知”多半是固话、国际号或号码列被脱敏。",
            "> 闲置时限：腾讯云写 7 天～3 个月不等（部分页面写 6 个月），阿里云写超过 6 个月无发送记录通常会失效；"
            "各省运营商不统一，失效前不通知。"]
    return "\n".join(out)


def write_csv(res, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["签名", "风险", "条数", "成功", "失败", "失败率", "最后成功", "移动成功", "移动失败", "联通成功", "联通失败",
                    "电信成功", "电信失败", "问题"])
        for s in res["signs"]:
            row = [s["sign"], s["level"], s["total"], s["ok"], s["fail"],
                   f"{s['fail_rate']:.4f}" if s["fail_rate"] is not None else "", s["last_ok"]]
            for k in ("移动", "联通", "电信"):
                c = s["cars"].get(k, {"ok": 0, "fail": 0})
                row += [c["ok"], c["fail"]]
            row.append("；".join(f"[{lv}]{t}" for lv, t in s["flags"]))
            w.writerow(row)


# ================================================================== 命令行

def main(argv=None):
    ap = argparse.ArgumentParser(prog="sms_sign_doctor", description="国内短信签名体检：名称预检 + 发送记录体检（离线）")
    ap.add_argument("--version", action="version", version=__version__)
    sub = ap.add_subparsers(dest="cmd", required=True)

    pn = sub.add_parser("name", help="预检签名名称")
    pn.add_argument("sign", nargs="?", help="签名名称（不带【】）")
    pn.add_argument("--company", help="营业执照上的企业全称")
    pn.add_argument("--source", default="company", help="来源：company/trademark/app/mp/shop/website/test")
    pn.add_argument("--trademark", help="商标注册证上的名称（来源为 trademark 时）")
    pn.add_argument("--region", help="手动指定地域（全称里地名不在开头时）")
    pn.add_argument("--max-len", type=int, default=18)
    pn.add_argument("--batch", help="批量：CSV 列 签名,企业全称[,来源,商标,地域]")
    pn.add_argument("--json", action="store_true")

    pl = sub.add_parser("log", help="体检发送记录导出表")
    pl.add_argument("file", help="CSV 或 XLSX")
    pl.add_argument("--sheet")
    pl.add_argument("--today", help="按哪天算闲置（YYYY-MM-DD，默认取表里最晚时间那天）")
    pl.add_argument("--min-sends", type=int, default=5, help="某网至少多少条才判断单网全挂（默认 5）")
    for k in COLS:
        pl.add_argument(f"--col-{k}", help=f"指定{k}列的表头")
    pl.add_argument("--md", help="另存 Markdown 报告")
    pl.add_argument("--csv", help="另存 CSV 汇总")
    pl.add_argument("--json", action="store_true")
    pl.add_argument("--fail-on", choices=["高", "中", "never"], default="never",
                    help="有该级别及以上问题时退出码为 1（放进定时任务里用）")

    a = ap.parse_args(argv)
    if a.cmd == "name":
        jobs = []
        if a.batch:
            rows = read_rows(a.batch)
            if rows and rows[0] and rows[0][0].strip() in ("签名", "sign", "签名名称"):
                rows = rows[1:]
            for r in rows:
                r = r + [""] * 5
                jobs.append(dict(sign=r[0].strip(), company=r[1].strip() or None, source=r[2].strip() or "company",
                                 trademark=r[3].strip() or None, region=r[4].strip() or None))
        elif a.sign:
            jobs.append(dict(sign=a.sign, company=a.company, source=a.source, trademark=a.trademark, region=a.region))
        else:
            ap.error("给一个签名名称，或用 --batch")
        res = [check_name(max_len=a.max_len, **j) for j in jobs]
        print(json.dumps(res, ensure_ascii=False, indent=1) if a.json else md_name(res))
        return 1 if any(r["level"] == "不通过" for r in res) else 0

    rows = read_rows(a.file, a.sheet)
    ov = {k: getattr(a, f"col_{k}") for k in COLS}
    res = analyze_log(rows, today=a.today, overrides=ov, min_sends=a.min_sends)
    text = md_log(res)
    if a.md:
        Path(a.md).write_text(text, encoding="utf-8")
    if a.csv:
        write_csv(res, a.csv)
    print(json.dumps(res, ensure_ascii=False, indent=1, default=str) if a.json else text)
    if a.fail_on == "高":
        return 1 if any(s["level"] == "高" for s in res["signs"]) else 0
    if a.fail_on == "中":
        return 1 if any(s["level"] in ("高", "中") for s in res["signs"]) else 0
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (ValueError, FileNotFoundError, zipfile.BadZipFile) as e:
        print(f"出错：{e}", file=sys.stderr)
        sys.exit(2)
