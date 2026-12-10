import contextlib
import csv
import io
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HERE))

import sms_sign_doctor as d  # noqa: E402


def lv(r):
    return r["level"]


class NameTests(unittest.TestCase):
    CO = "杭州阿里云网络技术有限公司"

    def test_official_good_example(self):
        # 阿里云签名规范里的合规示例
        self.assertEqual(lv(d.check_name("杭州阿里云网络技术", company=self.CO)), "通过")

    def test_official_bad_examples(self):
        # 规范里的不合规示例：跳字、跳字
        for bad in ("杭里网络", "杭州阿里网"):
            self.assertEqual(lv(d.check_name(bad, company=self.CO)), "不通过", bad)

    def test_out_of_order(self):
        self.assertEqual(lv(d.check_name("奇商瑞深圳", company="深圳奇商瑞科技有限公司")), "不通过")

    def test_missing_region(self):
        r = d.check_name("阿里云网络技术", company=self.CO)
        self.assertEqual(lv(r), "不通过")
        self.assertTrue(any("地域" in t for _, t in r["items"]))

    def test_full_name(self):
        self.assertEqual(lv(d.check_name(self.CO, company=self.CO)), "通过")

    def test_bracket_company(self):
        co = "腾讯科技（深圳）有限公司"
        self.assertEqual(lv(d.check_name("腾讯科技深圳", company=co)), "通过")
        self.assertEqual(lv(d.check_name("腾讯科技深圳有限公司", company=co)), "通过")
        self.assertEqual(lv(d.check_name("腾讯科技(深圳)", company=co)), "不通过")  # 签名里不能有括号
        self.assertEqual(lv(d.check_name("腾讯科技", company=co)), "不通过")  # 丢了括号里的地域

    def test_length_and_symbols(self):
        self.assertEqual(lv(d.check_name("杭", company=self.CO)), "不通过")
        self.assertEqual(lv(d.check_name("杭州" * 10, company=None)), "不通过")
        self.assertEqual(lv(d.check_name("杭州阿里云_网络", company=self.CO)), "不通过")
        self.assertEqual(lv(d.check_name("杭州阿里云😀", company=self.CO)), "不通过")
        self.assertEqual(lv(d.check_name("杭州阿里云ＡＢ", company=self.CO)), "不通过")
        self.assertEqual(lv(d.check_name("杭州Test网络", company=self.CO)), "不通过")

    def test_brackets_stripped_hint(self):
        r = d.check_name("【杭州阿里云网络技术】", company=self.CO)
        self.assertEqual(lv(r), "通过")
        self.assertTrue(any(k == "提示" for k, _ in r["items"]))

    def test_sources(self):
        self.assertEqual(lv(d.check_name("某某App", source="app")), "不通过")
        self.assertEqual(lv(d.check_name("某某小程序", source="mp")), "有风险")
        self.assertEqual(lv(d.check_name("小示例", source="trademark", trademark="小示例")), "通过")
        self.assertEqual(lv(d.check_name("小示例商城", source="trademark", trademark="小示例")), "不通过")

    def test_explicit_region(self):
        co = "示例数据（中国）有限公司"  # 括号里不是具体地域
        r = d.check_name("示例数据", company=co)
        self.assertEqual(lv(r), "有风险")
        self.assertEqual(lv(d.check_name("示例数据", company=co, region="北京")), "不通过")


class CarrierTests(unittest.TestCase):
    def test_prefixes(self):
        self.assertEqual(d.carrier_of("138" + "00138000"), "移动")
        self.assertEqual(d.carrier_of("+86 186-0000-0000"), "联通")
        self.assertEqual(d.carrier_of("86189" + "00000000"), "电信")
        self.assertEqual(d.carrier_of("192" + "00000000"), "广电")
        self.assertEqual(d.carrier_of("170" + "00000000"), "电信")
        self.assertEqual(d.carrier_of("170" + "50000000"), "移动")
        self.assertEqual(d.carrier_of("170" + "90000000"), "联通")
        self.assertEqual(d.carrier_of("134" + "90000000"), "卫星")
        self.assertEqual(d.carrier_of("0571-88888888"), "未知")
        self.assertEqual(d.carrier_of("138****8000"), "移动")
        self.assertEqual(d.carrier_of("186****0000"), "联通")
        self.assertEqual(d.carrier_of("170****0000"), "未知")
        self.assertEqual(d.carrier_of("1705***0000"), "未知")
        self.assertEqual(d.carrier_of("1705****000"), "移动")


class CodeTests(unittest.TestCase):
    def test_classify(self):
        self.assertEqual(d.classify_code("isp.PORT_NOT_REGISTERED"), "reg")
        self.assertEqual(d.classify_code("PORT_NOT_REGISTERED"), "reg")
        self.assertEqual(d.classify_code("YX:8023"), "reg")
        self.assertEqual(d.classify_code("E:EXT"), "reg")
        self.assertEqual(d.classify_code("签名实名制报备问题。应运营商要求，各短信发送通道需完成对应签名的实名制报备"), "reg")
        self.assertEqual(d.classify_code("isv.SIGN_STATE_ILLEGAL"), "sign")
        self.assertEqual(d.classify_code("MOBILE_IN_BLACK"), "black")
        self.assertEqual(d.classify_code("REJECTD"), "maybe")
        self.assertEqual(d.classify_code("isv.BUSINESS_LIMIT_CONTROL"), "other")

    def test_time_parse(self):
        self.assertEqual(d.parse_time("2026-12-01 09:00:00").day, 1)
        self.assertEqual(d.parse_time("2026/12/01 09:00").hour, 9)
        self.assertEqual(d.parse_time("2026-12-01T09:00:00+08:00").minute, 0)
        self.assertEqual(d.parse_time("46357").year, 2026)  # Excel 序列日期
        self.assertIsNone(d.parse_time("昨天"))


def make_log(rows, header=("手机号码", "签名名称", "发送时间", "发送状态", "错误码")):
    return [list(header)] + [list(r) for r in rows]


class LogTests(unittest.TestCase):
    def demo(self):
        return d.read_rows(HERE / "examples" / "send_log_demo.csv")

    def test_demo_levels(self):
        res = d.analyze_log(self.demo(), today="2026-12-10")
        lv_ = {s["sign"]: s["level"] for s in res["signs"]}
        self.assertEqual(lv_["杭州示例网络科技"], "正常")
        self.assertEqual(lv_["示例商城"], "高")
        self.assertEqual(lv_["上海示例物业服务"], "高")
        shop = [s for s in res["signs"] if s["sign"] == "示例商城"][0]
        self.assertTrue(any("单网全挂：电信" in t for _, t in shop["flags"]))
        self.assertEqual(shop["cars"]["电信"]["fail"], 20)

    def test_idle_thresholds(self):
        rows = make_log([("138" + "00000001", "甲", "2026-12-01 10:00:00", "成功", "DELIVRD")])
        def flag(today):
            s = d.analyze_log(rows, today=today)["signs"][0]
            return s["level"], " ".join(t for _, t in s["flags"])
        self.assertEqual(flag("2026-12-05")[0], "正常")  # 闲置 4 天、记录太少，不报
        lvl, txt = flag("2026-12-09")
        self.assertIn("闲置 8 天", txt)
        lvl, txt = flag("2027-03-05")
        self.assertEqual(lvl, "高")
        self.assertIn("3 个月", txt)
        lvl, txt = flag("2027-06-10")
        self.assertIn("6 个月", txt)

    def test_aliyun_status_codes(self):
        # 阿里云 SendStatus：1 等待回执、2 失败、3 成功
        rows = make_log([("138" + "00000001", "乙", "2026-12-01 10:00:00", "3", ""),
                         ("138" + "00000002", "乙", "2026-12-01 10:00:00", "2", "isv.MOBILE_NUMBER_ILLEGAL"),
                         ("138" + "00000003", "乙", "2026-12-01 10:00:00", "1", "")])
        s = d.analyze_log(rows, today="2026-12-01")["signs"][0]
        self.assertEqual((s["ok"], s["fail"], s["pending"]), (1, 1, 1))

    def test_english_headers_and_override(self):
        rows = [["PhoneNum", "SignName", "SendDate", "ErrCode"],
                ["138" + "00000001", "丙", "2026-12-01 10:00:00", "DELIVRD"],
                ["189" + "00000001", "丙", "2026-12-01 10:00:00", "PORT_NOT_REGISTERED"]]
        s = d.analyze_log(rows, today="2026-12-01")["signs"][0]
        self.assertEqual((s["ok"], s["fail"]), (1, 1))
        self.assertEqual(s["level"], "高")
        rows2 = [["接收人", "模板签名", "结果"], ["138" + "00000001", "丁", "成功"]]
        with self.assertRaises(ValueError):
            d.analyze_log(rows2)
        s2 = d.analyze_log(rows2, overrides={"phone": "接收人", "sign": "模板签名", "status": "结果"},
                           today="2026-12-01")["signs"][0]
        self.assertEqual(s2["ok"], 1)

    def test_gbk_csv_and_xlsx(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "g.csv"
            p.write_bytes(("手机号码,签名名称,发送状态\n138" + "00000001,戊,成功\n").encode("gb18030"))
            self.assertEqual(d.read_rows(p)[1][1], "戊")
            x = Path(td) / "a.xlsx"
            sheet = ('<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                     '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>手机号码</t></is></c>'
                     '<c r="B1" t="inlineStr"><is><t>签名</t></is></c><c r="C1" t="inlineStr"><is><t>状态</t></is></c></row>'
                     '<row r="2"><c r="A2"><v>138' '00000001</v></c><c r="B2" t="inlineStr"><is><t>己</t></is></c>'
                     '<c r="C2" t="inlineStr"><is><t>成功</t></is></c></row></sheetData></worksheet>')
            wb = ('<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                  '<sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>')
            rels = ('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Target="worksheets/sheet1.xml" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"/></Relationships>')
            with zipfile.ZipFile(x, "w") as z:
                z.writestr("xl/workbook.xml", wb)
                z.writestr("xl/_rels/workbook.xml.rels", rels)
                z.writestr("xl/worksheets/sheet1.xml", sheet)
            rows = d.read_rows(x)
            self.assertEqual(rows[1], ["138" + "00000001", "己", "成功"])
            self.assertEqual(d.analyze_log(rows, today="2026-12-01")["signs"][0]["ok"], 1)

    def test_cli_outputs(self):
        with tempfile.TemporaryDirectory() as td:
            md, cs = Path(td) / "r.md", Path(td) / "r.csv"
            with contextlib.redirect_stdout(io.StringIO()):
                rc = d.main(["log", str(HERE / "examples" / "send_log_demo.csv"), "--today", "2026-12-10",
                             "--md", str(md), "--csv", str(cs), "--fail-on", "高"])
            self.assertEqual(rc, 1)
            self.assertIn("单网全挂", md.read_text(encoding="utf-8"))
            rows = list(csv.reader(io.StringIO(cs.read_text(encoding="utf-8-sig"))))
            self.assertEqual(rows[0][0], "签名")
            self.assertEqual(len(rows), 4)
            with contextlib.redirect_stdout(io.StringIO()):
                rc2 = d.main(["name", "杭州阿里云网络技术", "--company", "杭州阿里云网络技术有限公司"])
            self.assertEqual(rc2, 0)


if __name__ == "__main__":
    unittest.main()
