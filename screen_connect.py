# -*- coding: utf-8 -*-
"""港股通低估重筛。规则见 2026-11-26 的筛选说明，不沿用市盈率 12 倍、负债率 45% 那一套。"""

import json
import math
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import requests

ASOF = "2026-11-26"
CACHE = Path(__file__).resolve().parent / "cache"
OUT_MD = Path(__file__).resolve().parent / "liucheng-hk-screen-20261126.md"
OUT_XLSX = Path(__file__).resolve().parent / "liucheng-hk-screen-20261126.xlsx"
DC = "https://datacenter.eastmoney.com/securities/api/data/v1/get"
WORKERS = 6
MIN_EQUITY_HKD = 100 * 10**8
BOOK_SIZE = 30
INDUSTRY_CAP = 6  # 30 只等权时，6 只是股票资产的 20%
# 可投资金约 100 万港元时，一手超过 2 万就先不买。到 200 万再拿掉这条。
LOT_MAX_HKD = 20_000
# 已对照公开募资派现的公司。数值是百分数。没分析的不在这里，表上留空。
# 口径：已实施现金分红 / (首发 + 配股 + 增发) 的募资总额。借款、发债、可转债不进分母。
VERIFIED_DIV_FIN_PCT = {
    "06178": 94.23,   # 光大证券
    "06881": 586.41,  # 中国银河
    "03958": 52.78,   # 东方证券
    "02333": 952.92,  # 长城汽车
    "00874": 83.84,   # 白云山
    "03996": 34.91,   # 中国能源建设
    "02016": 113.55,  # 浙商银行
    "00390": 110.35,  # 中国中铁
    "00564": 278.86,  # 中创智领
    "06886": 67.02,   # 华泰证券
    "00956": 81.03,   # 新天绿色能源。A股查股网总额加2025年H股配售，未含2010年H股首发
    "00525": 89.81,   # 广深铁路。查股网派现92.79亿 / A股首发总额103.32亿。1996年H股首发净值未计入；公司称上市以来累计股息约132亿，加上该净值后仍低于100%
}
# 分析之后先拿出股票池，不是永久黑名单。利润和分红稳住之后可以删掉再重跑。
MANUAL_OUT = {
    "01999.HK": "利润和分红已明显下降，手动排除",
    "00392.HK": "公用事业股息和十年现金分红偏低，手动排除",
    "00819.HK": "2026年上半年借款翻倍、经营现金转负，手动排除",
    "00152.HK": "近两年自由现金流为负、建设靠借款，手动排除",
    "00956.HK": "建设开支大于经营现金，手动排除",
    "00855.HK": "特许经营投入后自由现金流为负、股息在降，手动排除",
}

BIG4 = (
    "罗兵咸永道",
    "罗兵咸",
    "普华永道",
    "德勤",
    "安永",
    "毕马威",
    "pricewaterhouse",
    "deloitte",
    "ernst",
    "kpmg",
)
# 披露出来的股东经常是集团，不是国资委本身。只认这些集团全称里的字样，避免把普通民企算进去。
CENTRAL_GROUPS = (
    "中国核工业",
    "中国航天",
    "中国航空工业",
    "中国船舶集团",
    "中国兵器",
    "中国电子科技",
    "中国航空发动机",
    "中国石油天然气",
    "中国石油化工",
    "中国海洋石油",
    "国家管网",
    "国家电网",
    "中国南方电网",
    "中国华能",
    "中国大唐",
    "中国华电",
    "国家电力投资",
    "中国长江三峡",
    "国家能源集团",
    "中国电信集团",
    "中国联合网络",
    "中国移动通信",
    "中国电子信息产业",
    "中国第一汽车",
    "东风汽车集团",
    "中国机械工业",
    "哈尔滨电气",
    "中国东方电气",
    "鞍钢集团",
    "中国宝武",
    "中国铝业集团",
    "中国远洋海运",
    "中国远洋运输",
    "中国航空集团",
    "中国东方航空",
    "中国南方航空",
    "中国中化",
    "中粮集团",
    "中国五矿",
    "中国通用技术",
    "中国建筑集团",
    "中国储备粮",
    "国家开发投资",
    "招商局集团",
    "华润集团",
    "华润股份",
    "中国旅游集团",
    "中国节能",
    "中国诚通",
    "中国中煤",
    "中国煤炭科工",
    "中国钢研",
    "中国化学工程",
    "中国盐业",
    "中国建材",
    "中国有色",
    "中国稀土",
    "中国黄金",
    "中国铁路工程",
    "中国铁建",
    "中国交通建设",
    "中国医药集团",
    "中国保利",
    "中国民航信息",
    "中国航空油料",
    "中国电力建设",
    "中国能源建设",
    "中国广核",
    "中国中车",
    "中国国新",
    "中国电气装备",
    "中国物流集团",
    "中国中信集团",
    "中国光大集团",
    "中国人寿保险",
    "中国人民保险",
    "中国太平保险",
    "中国太平洋保险",
    "国家能源",
)
GOV_WORDS = (
    "国务院",
    "国资委",
    "国有资产",
    "财政部",
    "中央汇金",
    "中国投资有限责任公司",
    "全国社会保障基金",
    "社保基金理事会",
    "人民政府",
    "财政厅",
    "财政局",
    "国有独资",
    "国有控股",
    "国有资本",
    "城投",
    "交投",
    "产投",
    "港务集团",
    "国资经营",
    "国资运营",
    "国资投资",
)
NOMINEE_WORDS = ("香港中央结算", "HKSCC", "中央结算代理人", "Nominees")
DPS_CCY = {"港币": "HKD", "港元": "HKD", "人民币": "CNY", "美元": "USD", "美金": "USD"}


def session():
    s = requests.Session()
    s.headers["User-Agent"] = "Mozilla/5.0"
    return s


def get_json(url, params=None, headers=None, tries=4):
    last = None
    for i in range(tries):
        for trust in (True, False):
            s = session()
            s.trust_env = trust
            try:
                r = s.get(url, params=params, headers=headers, timeout=25)
                r.raise_for_status()
                return r.json()
            except Exception as e:
                last = e
        time.sleep(0.4 * (i + 1))
    raise RuntimeError(f"请求失败 {url} {last}")


def dc_rows(report, columns, filt, sort_cols="", sort_types="", page_size=200):
    rows = []
    page = 1
    while True:
        data = get_json(
            DC,
            params={
                "reportName": report,
                "columns": columns,
                "quoteColumns": "",
                "filter": filt,
                "pageNumber": str(page),
                "pageSize": str(page_size),
                "sortTypes": sort_types,
                "sortColumns": sort_cols,
                "source": "F10",
                "client": "PC",
            },
        )
        if not data.get("success"):
            msg = data.get("message") or ""
            if "返回数据为空" in msg:
                return []
            raise RuntimeError(f"{report} {msg}")
        result = data["result"] or {}
        chunk = result.get("data") or []
        rows.extend(chunk)
        count = result.get("count") or 0
        if len(rows) >= count or not chunk:
            return rows
        page += 1


def num(value):
    if value is None or value == "-" or value == "":
        return None
    try:
        out = float(value)
    except (TypeError, ValueError):
        return None
    if math.isnan(out) or math.isinf(out):
        return None
    return out


def ymd(text):
    if not text:
        return None
    return str(text)[:10]


def is_year_end(day, mmdd):
    """年结 2 月 28 日的公司，闰年报表日会写成 2 月 29 日。"""
    if not day or not mmdd:
        return False
    got = day[5:10]
    if got == mmdd:
        return True
    return mmdd == "02-28" and got == "02-29"


def sina_fx():
    s = session()
    r = s.get(
        "https://hq.sinajs.cn/list=fx_susdhkd,fx_shkdcny",
        headers={"Referer": "https://finance.sina.com.cn"},
        timeout=20,
    )
    text = r.content.decode("gbk", errors="ignore")
    rates = {}
    for key, label in (("fx_susdhkd", "USDHKD"), ("fx_shkdcny", "HKDCNY")):
        m = re.search(rf'hq_str_{key}="([^"]*)"', text)
        if not m:
            raise RuntimeError(f"没有取到 {label}")
        parts = m.group(1).split(",")
        rates[label] = float(parts[8])
    rates["CNYHKD"] = 1.0 / rates["HKDCNY"]
    return rates


def to_hkd_fx(currency, rates):
    if currency in ("港元", "港币", "HKD"):
        return 1.0
    if currency in ("人民币", "CNY"):
        return rates["CNYHKD"]
    if currency in ("美元", "USD"):
        return rates["USDHKD"]
    return None


def is_etf(name, code, security_type=""):
    upper = f"{name or ''} {security_type or ''}".upper()
    if "ETF" in upper or "交易型开放式" in (name or "") or "基金" in (security_type or ""):
        return True
    return str(code).startswith("8")


def tencent_quotes(codes):
    """腾讯行情。索引：3 现价，45 总市值（亿港元），47 股息率，57 市盈率。"""
    out = {}
    s = session()
    for i in range(0, len(codes), 40):
        chunk = codes[i:i + 40]
        query = ",".join(f"hk{code}" for code in chunk)
        text = ""
        last = None
        for _ in range(3):
            try:
                r = s.get(f"https://qt.gtimg.cn/q={query}", timeout=20)
                r.raise_for_status()
                text = r.content.decode("gbk", errors="ignore")
                break
            except Exception as e:
                last = e
                time.sleep(0.5)
        if not text:
            raise RuntimeError(f"行情失败 {last}")
        for line in text.split(";"):
            if '"' not in line or "~" not in line:
                continue
            parts = line.split('"')[1].split("~")
            if len(parts) < 58:
                continue
            code = str(parts[2]).zfill(5)
            mkt = num(parts[45])
            out[code] = {
                "f14": parts[1],
                "f2": num(parts[3]),
                "f20": mkt * 10**8 if mkt is not None else None,
                "f133": num(parts[47]),
                "f115": num(parts[57]),
                "f9": num(parts[57]),
                "lot": num(parts[60]) if len(parts) > 60 else None,
            }
        time.sleep(0.15)
    return out


def fetch_board_lots(codes):
    """腾讯行情第 60 项是每手股数。只补缓存里没有的代码，不改数据日的价格。"""
    path = CACHE / "board-lots.json"
    cached = {}
    if path.exists():
        cached = json.loads(path.read_text(encoding="utf-8"))
    missing = [code for code in codes if cached.get(code) is None]
    if missing:
        s = session()
        for i in range(0, len(missing), 40):
            chunk = missing[i:i + 40]
            query = ",".join(f"hk{code}" for code in chunk)
            text = ""
            last = None
            for _ in range(3):
                try:
                    r = s.get(f"https://qt.gtimg.cn/q={query}", timeout=20)
                    r.raise_for_status()
                    text = r.content.decode("gbk", errors="ignore")
                    break
                except Exception as e:
                    last = e
                    time.sleep(0.5)
            if not text:
                raise RuntimeError(f"每手股数失败 {last}")
            for line in text.split(";"):
                if '"' not in line or "~" not in line:
                    continue
                parts = line.split('"')[1].split("~")
                if len(parts) <= 60:
                    continue
                code = str(parts[2]).zfill(5)
                lot = num(parts[60])
                if lot:
                    cached[code] = lot
            time.sleep(0.15)
        path.write_text(json.dumps(cached, ensure_ascii=False), encoding="utf-8")
    return cached


def universe():
    path = CACHE / f"universe-{ASOF}.json"
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    stocks = {}
    counts = {}
    columns = "SECURITY_CODE,SECURITY_NAME_ABBR,SECURITY_TYPE,GANGGUTONGBIAODIHU,GANGGUTONGBIAODISHEN"
    for flag, label in (("GANGGUTONGBIAODIHU", "沪"), ("GANGGUTONGBIAODISHEN", "深")):
        rows = dc_rows(
            "RPT_HKF10_INFO_SECURITYINFO",
            columns,
            f'({flag}="是")',
            page_size=500,
        )
        counts[label] = len(rows)
        for row in rows:
            code = str(row.get("SECURITY_CODE") or "").zfill(5)
            name = row.get("SECURITY_NAME_ABBR") or ""
            if not code or is_etf(name, code, row.get("SECURITY_TYPE") or ""):
                continue
            stocks[code] = {"f14": name}
    quotes = tencent_quotes(sorted(stocks))
    for code, base in stocks.items():
        base.update(quotes.get(code) or {})
        base["f14"] = base.get("f14") or stocks[code]["f14"]
    out = {"counts": counts, "rows": stocks}
    path.write_text(json.dumps(out, ensure_ascii=False), encoding="utf-8")
    return out


def kline_closes(code):
    url = "https://web.ifzq.gtimg.cn/appstock/app/kline/kline"
    first = get_json(url, params={"param": f"hk{code},day,,,2000,"})
    bars = (((first.get("data") or {}).get(f"hk{code}") or {}).get("day")) or []
    if bars:
        start = bars[0][0]
        y, m, d = (int(x) for x in start.split("-"))
        # 再往前取一段，凑满大约十年
        back = get_json(url, params={"param": f"hk{code},day,,{y:04d}-{m:02d}-{d:02d},900,"})
        older = (((back.get("data") or {}).get(f"hk{code}") or {}).get("day")) or []
        bars = older + bars
    closes = {}
    for bar in bars:
        closes[bar[0]] = float(bar[2])
    return closes


def fetch_raw(code):
    path = CACHE / "stocks" / f"{code}.json"
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    sec = f"{code}.HK"
    profile = dc_rows(
        "RPT_HKF10_INFO_ORGPROFILE",
        "SECUCODE,ORG_NAME,BELONG_INDUSTRY,ACCOUNT_FIRM,YEAR_SETTLE_DAY,CURRENCY",
        f'(SECUCODE="{sec}")',
        page_size=5,
    )
    indicator = dc_rows(
        "RPT_HKF10_FN_MAININDICATOR",
        "SECUCODE,REPORT_DATE,HOLDER_PROFIT,BPS",
        f'(SECUCODE="{sec}")',
        "REPORT_DATE",
        "-1",
    )
    latest = dc_rows(
        "RPT_CUSTOM_HKF10_FN_MAININDICATORMAX",
        "SECUCODE,REPORT_DATE,PE_TTM,PB_TTM,DIVI_RATIO,BPS,ISSUED_COMMON_SHARES,HK_COMMON_SHARES,DIVIDEND_TTM",
        f'(SECUCODE="{sec}")',
        "REPORT_DATE",
        "-1",
        page_size=1,
    )
    dividend = dc_rows(
        "RPT_HKF10_MAIN_DIVBASIC",
        "SECURITY_CODE,YEAR,REPORT_TYPE,PLAN_EXPLAIN,EX_DIVIDEND_DATE",
        f'(SECURITY_CODE="{code}")(IS_BFP="0")',
        "EX_DIVIDEND_DATE",
        "-1",
    )
    equity = []
    for item in ("归属于母公司股东权益", "股东权益"):
        equity = dc_rows(
            "RPT_HKF10_FN_BALANCE",
            "REPORT_DATE,ITEM_NAME,AMOUNT,CURRENCY,FISCAL_YEAR",
            f'(SECUCODE="{sec}")(ITEM_NAME="{item}")',
            "REPORT_DATE",
            "-1",
        )
        if equity:
            break
    holders = dc_rows(
        "RPT_HKF10_EQUITYCHG_HOLDER",
        "REPORT_DATE,HOLDER_NAME,TOTAL_SHARES_RATIO,EQUITY_TYPE,HOLD_IDENTITY",
        f'(SECURITY_CODE="{code}")',
        "REPORT_DATE,TOTAL_SHARES_RATIO",
        "-1,-1",
        page_size=40,
    )
    closes = kline_closes(code)
    raw = {
        "profile": profile[:1],
        "indicator": indicator,
        "latest": latest[:1],
        "dividend": dividend,
        "equity": equity,
        "holders": holders,
        "closes": closes,
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
    tmp.replace(path)
    return raw


ASSET_PREFIXES = ("001001", "002001", "003001", "003002", "004001", "004002")
INTEREST_NAMES = (
    "短期贷款", "长期贷款", "短期借款", "长期借款", "银行贷款", "银行借款",
    "应付债券", "已发行债券", "可转债", "可转换债券",
    "融资租赁负债", "租赁负债",
    "吸收存款", "客户存款", "同业存放", "银行同业及其他金融机构存款(负债)",
    "拆入资金", "向中央银行借款", "卖出回购金融资产",
    "指定以公允价值记账之金融负债", "交易性金融负债", "短期融资",
)


def fetch_listing(code):
    path = CACHE / "listing" / f"{code}.json"
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8")).get("date")
    rows = dc_rows(
        "RPT_HKF10_INFO_ORGPROFILE",
        "SECUCODE,LISTING_DATE",
        f'(SECUCODE="{code}.HK")',
        page_size=1,
    )
    date = ymd((rows[0] or {}).get("LISTING_DATE")) if rows else None
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({"date": date}, ensure_ascii=False), encoding="utf-8")
    return date


def dividend_year_count(raw):
    years = set()
    for row in raw.get("dividend") or []:
        year = str(row.get("YEAR") or "")[:4]
        if year.isdigit() and parse_dps(row.get("PLAN_EXPLAIN") or ""):
            years.add(year)
    return len(years)


LENDER_ASSET_NAMES = ("贷款及垫款", "应收融资租赁", "应收保理")


def nonbank_lender(industry, rows):
    """融资租赁、保理这类放贷。银行、保险不按这条剔除。券商没有这些资产科目。"""
    if industry in ("银行", "保险"):
        return False
    assets = None
    loans = 0.0
    for row in rows or []:
        name = row.get("ITEM_NAME") or ""
        amount = num(row.get("AMOUNT"))
        if name == "总资产" and amount:
            assets = amount
        if amount and amount > 0 and any(key in name for key in LENDER_ASSET_NAMES):
            loans += amount
    if not assets or assets <= 0:
        return False
    return loans / assets >= 0.30


AR_INCLUDE = ("应收账款", "应收帐款", "贸易应收", "应收票据")
AR_SKIP = ("长期应收", "合同资产", "合约客户", "特许", "贷款及垫款", "应付票据", "预付", "预缴")
REVENUE_NAMES = ("营业额", "营业收入", "营运收入")


def trade_receivable_ratio(industry, debt_rows, income_rows):
    """非金融公司的应收账款占年收入。银行、保险、券商不套。"""
    if industry in ("银行", "保险", "其他金融"):
        return None
    revenue = None
    for name in REVENUE_NAMES:
        for row in income_rows or []:
            if row.get("ITEM_NAME") == name:
                revenue = num(row.get("AMOUNT"))
                if revenue:
                    break
        if revenue:
            break
    if not revenue or revenue <= 0:
        return None
    hits = []
    for row in debt_rows or []:
        name = row.get("ITEM_NAME") or ""
        amount = num(row.get("AMOUNT"))
        if not amount or amount <= 0:
            continue
        if any(key in name for key in AR_SKIP):
            continue
        if any(key in name for key in AR_INCLUDE):
            hits.append(amount)
    if len(hits) >= 2:
        total = sum(hits)
        kept = []
        for amount in hits:
            others = total - amount
            if others > 0 and abs(amount - others) / others < 0.01:
                continue
            kept.append(amount)
        hits = kept or hits
    if not hits:
        return None
    return sum(hits) / revenue


def gold_related(name, org_name, industry):
    """金矿、金店。名称里的「金」不够，避免金蝶、金风、金茂这类。"""
    if industry == "黄金及贵金属":
        return True
    text = f"{name or ''}{org_name or ''}"
    return any(key in text for key in ("黄金", "珠宝", "六福"))


def listed_ten_years(day):
    if not day:
        return False
    y, m, d = (int(x) for x in ASOF.split("-"))
    return day <= f"{y - 10:04d}-{m:02d}-{d:02d}"


def latest_report_day(raw):
    mmdd = fiscal_mmdd(raw.get("equity") or [], raw.get("profile"))
    days = []
    for row in (raw.get("equity") or []) + (raw.get("indicator") or []):
        day = ymd(row.get("REPORT_DATE"))
        if day and is_year_end(day, mmdd) and day <= ASOF:
            days.append(day)
    return max(days) if days else None


def fetch_debt(code, day):
    path = CACHE / "debt" / f"{code}.json"
    if path.exists():
        cached = json.loads(path.read_text(encoding="utf-8"))
        if cached.get("day") == day:
            return cached.get("rows") or []
    if not day:
        return []
    rows = dc_rows(
        "RPT_HKF10_FN_BALANCE",
        "REPORT_DATE,STD_ITEM_CODE,ITEM_NAME,AMOUNT",
        f'(SECUCODE="{code}.HK")(REPORT_DATE=\'{day}\')',
        page_size=200,
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({"day": day, "rows": rows}, ensure_ascii=False), encoding="utf-8")
    return rows


PARENT_NAMES = (
    "股东应占溢利",
    "本公司拥有人应占溢利",
    "本公司股东应占溢利",
    "归属于母公司股东的净利润",
)
TOTAL_NAMES = ("除税后溢利", "期内溢利", "本年度溢利", "年度溢利")
PRETAX_NAMES = ("除税前溢利",)
TAX_NAMES = ("税项", "所得税开支", "所得税")
NONRECUR_EXACT = {
    "其他收益",
    "其他收益及亏损",
    "其他利得",
    "其他亏损",
    "其他收益净额",
    "其他亏损净额",
}
NONRECUR_PARTS = (
    "公允价值变动",
    "政府补助",
    "政府补贴",
    "处置收益",
    "资产处置",
    "出售资产",
    "汇兑收益",
    "汇兑亏损",
    "汇兑净",
)


OCF_CODE = "003999"
CAPEX_CODES = ("005005", "005007")
DIVIDEND_PAID_CODE = "007004"
SHARE_ISSUE_CODE = "007005"
CASH_CODES = {OCF_CODE, DIVIDEND_PAID_CODE, SHARE_ISSUE_CODE, *CAPEX_CODES}
FINANCIAL_INDUSTRIES = ("银行", "保险", "其他金融")
# 简称里没有「证券」的券商。其他金融里还有期货、金控、租赁，不按这条豁免。
BROKER_NAMES = {"中国银河", "国联民生", "中金公司", "国泰海通", "国泰君安国际", "申万宏源"}
# 港股通里名称带「证券」、但不是内地券商的。中资证券不要求上市满十年，也不要求五个年度现金分红。
HK_LOCAL_BROKERS = {"耀才证券金融"}
# 2025年营业收入前十里能在港股通出现的公司。国信证券只有 A 股。
# 2026年前三季度第十名换成国信，港股买入名单仍用这十家。不是前十的留在股票池，不进买入名单。
BROKER_TOP10 = {
    "06030",  # 中信证券
    "02611",  # 国泰海通
    "06886",  # 华泰证券
    "01776",  # 广发证券
    "03908",  # 中金公司
    "06881",  # 中国银河
    "06099",  # 招商证券
    "06066",  # 中信建投
    "06806",  # 申万宏源
    "03958",  # 东方证券
}


def is_broker(name):
    text = name or ""
    return "证券" in text or text in BROKER_NAMES


def is_mainland_broker(name):
    text = name or ""
    return is_broker(text) and text not in HK_LOCAL_BROKERS


def fetch_cashflow(code):
    path = CACHE / "cashflow" / f"{code}.json"
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    rows = dc_rows(
        "RPT_HKF10_FN_CASHFLOW_PC",
        "REPORT_DATE,STD_ITEM_CODE,AMOUNT",
        f'(SECUCODE="{code}.HK")(STD_ITEM_CODE in ("003999","005005","005007","007004","007005"))',
        "REPORT_DATE",
        "-1",
        page_size=500,
    )
    kept = [row for row in rows if row.get("STD_ITEM_CODE") in CASH_CODES]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(kept, ensure_ascii=False), encoding="utf-8")
    return kept


def cashflow_flags(rows, mmdd):
    """最近五个完整财年的自由现金流，以及报表覆盖年份的分红融资比。"""
    years = {}
    for row in rows or []:
        day = ymd(row.get("REPORT_DATE"))
        if not is_year_end(day, mmdd) or day > ASOF:
            continue
        code = row.get("STD_ITEM_CODE")
        amount = num(row.get("AMOUNT"))
        if amount is None or code not in CASH_CODES:
            continue
        bucket = years.setdefault(day, {})
        if code == OCF_CODE:
            bucket["ocf"] = amount
        elif code in CAPEX_CODES:
            bucket["capex"] = bucket.get("capex", 0.0) + abs(amount)
        elif code == DIVIDEND_PAID_CODE:
            bucket["div"] = bucket.get("div", 0.0) + abs(amount)
        elif code == SHARE_ISSUE_CODE:
            bucket["issue"] = bucket.get("issue", 0.0) + abs(amount)
    dividends = 0.0
    issued = 0.0
    measured = []
    for day in sorted(years):
        bucket = years[day]
        dividends += bucket.get("div", 0.0)
        issued += bucket.get("issue", 0.0)
        if "ocf" in bucket:
            measured.append(bucket["ocf"] - bucket.get("capex", 0.0))
    recent = measured[-5:]
    fcf_negative = len(recent) == 5 and all(value < 0 for value in recent)
    ratio = dividends / issued if issued > 0 else None
    return fcf_negative, ratio


def fetch_income(code, day):
    path = CACHE / "income" / f"{code}.json"
    if path.exists():
        cached = json.loads(path.read_text(encoding="utf-8"))
        if cached.get("day") == day:
            return cached.get("rows") or []
    if not day:
        return []
    rows = dc_rows(
        "RPT_HKF10_FN_INCOME",
        "REPORT_DATE,STD_ITEM_CODE,ITEM_NAME,AMOUNT",
        f'(SECUCODE="{code}.HK")(REPORT_DATE=\'{day}\')',
        page_size=200,
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps({"day": day, "rows": rows}, ensure_ascii=False), encoding="utf-8")
    return rows


def line_amount(rows, names):
    for name in names:
        for row in rows or []:
            if row.get("ITEM_NAME") == name and num(row.get("AMOUNT")) is not None:
                return num(row.get("AMOUNT"))
    return None


def is_nonrecurring(name, code):
    if not name or "全面收益" in name or "金融工具" in name:
        return False
    if str(code or "").startswith(("004030", "004039", "004040", "004027", "004025")):
        return False
    if name in NONRECUR_EXACT or name.startswith("其他收益"):
        return True
    return any(part in name for part in NONRECUR_PARTS)


def core_profit(rows):
    """港股没有证监会扣非科目。用归母净利润减去单独列示的非经常项目。"""
    parent = line_amount(rows, PARENT_NAMES)
    if parent is None:
        return None
    extra = 0.0
    for row in rows or []:
        name = row.get("ITEM_NAME") or ""
        amount = num(row.get("AMOUNT"))
        if amount is None or not is_nonrecurring(name, row.get("STD_ITEM_CODE")):
            continue
        extra += amount
    if extra == 0:
        return parent
    pretax = line_amount(rows, PRETAX_NAMES)
    tax = line_amount(rows, TAX_NAMES)
    total = line_amount(rows, TOTAL_NAMES)
    keep = 1.0
    if pretax and pretax > 0 and tax is not None:
        keep = 1.0 - min(max(tax / pretax, 0.0), 0.5)
    share = 1.0
    if total and parent and total != 0:
        share = parent / total
    return parent - extra * keep * share


def goodwill_amount(rows):
    total = 0.0
    found = False
    for row in rows or []:
        if row.get("ITEM_NAME") != "商誉":
            continue
        amount = num(row.get("AMOUNT"))
        if amount is None:
            continue
        total += amount
        found = True
    return total if found else 0.0


def price_rise(closes, price):
    """现价相对三年内最低收盘价的涨幅，百分比。日线未复权。"""
    if price is None or price <= 0 or not closes:
        return None
    y, m, d = (int(x) for x in ASOF.split("-"))
    start = f"{y - 3:04d}-{m:02d}-{d:02d}"
    lows = [px for day, px in closes.items() if start <= day <= ASOF and px and px > 0]
    if not lows:
        return None
    low = min(lows)
    return (price - low) / low * 100


CASH_NAMES = ("货币资金", "现金及等价物", "现金及银行结余", "银行存款及现金")


def cash_amount(rows):
    """货币资金优先。没有这一行时，现金及等价物（含非流动）和银行存款及现金相加。"""
    named = {}
    for row in rows or []:
        name = row.get("ITEM_NAME") or ""
        amount = num(row.get("AMOUNT"))
        if amount is None or amount == 0:
            continue
        if name == "货币资金" or name in CASH_NAMES or name.startswith("现金及等价物"):
            named[name] = named.get(name, 0.0) + amount
    if named.get("货币资金"):
        return named["货币资金"]
    return sum(named.values())


def debt_ratios(rows):
    assets = None
    liabilities = None
    interest = 0.0
    for row in rows or []:
        name = row.get("ITEM_NAME") or ""
        code = row.get("STD_ITEM_CODE") or ""
        amount = num(row.get("AMOUNT"))
        if name == "总资产" and amount is not None:
            assets = amount
        elif name == "总负债" and amount is not None:
            liabilities = amount
        if amount is None or code.startswith(ASSET_PREFIXES):
            continue
        if any(key in name for key in INTEREST_NAMES):
            interest += amount
    if not assets or assets <= 0:
        return None, None, interest, cash_amount(rows)
    debt_ratio = liabilities / assets * 100 if liabilities is not None else None
    return debt_ratio, interest / assets * 100, interest, cash_amount(rows)


def is_big4(name):
    text = (name or "").lower()
    return any(k.lower() in text for k in BIG4)


def state_holder(name):
    if not name:
        return False
    if any(k in name for k in GOV_WORDS):
        return True
    return any(k in name for k in CENTRAL_GROUPS)


def soe_from_holders(holders):
    if not holders:
        return False, ""
    latest = ymd(holders[0].get("REPORT_DATE"))
    best_name = ""
    best_ratio = -1
    hit = ""
    for row in holders:
        if ymd(row.get("REPORT_DATE")) != latest:
            continue
        if row.get("EQUITY_TYPE") not in (None, "", "股东"):
            continue
        name = row.get("HOLDER_NAME") or ""
        if any(k.lower() in name.lower() for k in NOMINEE_WORDS):
            continue
        ratio = num(row.get("TOTAL_SHARES_RATIO")) or 0
        if ratio > best_ratio:
            best_ratio = ratio
            best_name = name
        if ratio >= 15 and state_holder(name) and not hit:
            hit = name
    label = hit or best_name
    if best_ratio >= 0 and label:
        label = f"{label}（{best_ratio:.1f}%）" if label == best_name and not hit else (
            f"{hit}（不低于15%）" if hit else label
        )
    if hit:
        return True, hit
    return False, best_name


def fiscal_mmdd(equity, profile):
    for row in equity:
        fy = row.get("FISCAL_YEAR") or ""
        if re.fullmatch(r"\d{2}-\d{2}", fy):
            return fy
    settle = ((profile or [{}])[0].get("YEAR_SETTLE_DAY") or "").strip()
    if re.fullmatch(r"\d{2}-\d{2}", settle):
        return settle
    return "12-31"


def dedupe_by_date(rows, value_key):
    out = {}
    for row in rows:
        day = ymd(row.get("REPORT_DATE"))
        if not day:
            continue
        out[day] = row
    return out


def close_on_or_before(closes, day, limit_days=40):
    if not closes or not day:
        return None
    dates = [d for d in closes if d <= day]
    if not dates:
        return None
    last = max(dates)
    y1, m1, d1 = (int(x) for x in last.split("-"))
    y2, m2, d2 = (int(x) for x in day.split("-"))
    gap = (y2 * 365 + m2 * 30 + d2) - (y1 * 365 + m1 * 30 + d1)
    if gap > limit_days:
        return None
    return closes[last]


def parse_dps(text):
    if not text:
        return []
    cut = re.sub(r"[（(]相当于.*?[)）]", "", text)
    found = [(DPS_CCY[m.group(1)], float(m.group(2))) for m in re.finditer(
        r"(港币|港元|人民币|美元|美金)\s*([0-9]+(?:\.[0-9]+)?)", cut
    )]
    if found:
        return found
    return [(DPS_CCY[m.group(2)], float(m.group(1))) for m in re.finditer(
        r"([0-9]+(?:\.[0-9]+)?)\s*(港币|港元|人民币|美元|美金)", cut
    )]


def build(code, quote, raw, rates):
    profile = (raw.get("profile") or [{}])[0]
    industry = profile.get("BELONG_INDUSTRY") or "未分类"
    auditor = profile.get("ACCOUNT_FIRM") or ""
    mmdd = fiscal_mmdd(raw.get("equity") or [], raw.get("profile"))
    equity_rows = {}
    for row in raw.get("equity") or []:
        day = ymd(row.get("REPORT_DATE"))
        if day and is_year_end(day, mmdd) and day <= ASOF:
            equity_rows[day] = row
    ind_rows = {}
    for row in raw.get("indicator") or []:
        day = ymd(row.get("REPORT_DATE"))
        if day and is_year_end(day, mmdd) and day <= ASOF:
            ind_rows[day] = row
    years = sorted(set(equity_rows) | set(ind_rows))
    latest_day = years[-1] if years else None
    latest_eq = equity_rows.get(latest_day) if latest_day else None
    latest_ind = ind_rows.get(latest_day) if latest_day else None
    currency = (latest_eq or {}).get("CURRENCY")
    fx = to_hkd_fx(currency, rates) if currency else None
    equity_amt = num((latest_eq or {}).get("AMOUNT"))
    equity_hkd = equity_amt * fx if equity_amt is not None and fx else None

    closes = raw.get("closes") or {}
    history = []
    for day in years:
        ind = ind_rows.get(day) or {}
        eq = equity_rows.get(day) or {}
        bps = num(ind.get("BPS"))
        profit = num(ind.get("HOLDER_PROFIT"))
        ccy = eq.get("CURRENCY") or currency
        year_fx = to_hkd_fx(ccy, rates) if ccy else None
        eq_amt = num(eq.get("AMOUNT"))
        shares = None
        if eq_amt and bps and bps > 0:
            shares = eq_amt / bps
        price = close_on_or_before(closes, day)
        pb = None
        if price and bps and bps > 0 and year_fx:
            pb = price / (bps * year_fx)
        history.append({
            "year": day,
            "pb": pb,
            "profit": profit,
            "currency": ccy,
            "shares": shares,
            "fx": year_fx,
        })

    latest_meta = (raw.get("latest") or [{}])[0]
    fallback = num(latest_meta.get("ISSUED_COMMON_SHARES")) or num(latest_meta.get("HK_COMMON_SHARES"))
    known = [h["shares"] for h in history if h["shares"]]
    fill = known[-1] if known else fallback
    for h in history:
        if not h["shares"]:
            h["shares"] = fill

    div_by_year = {}
    for row in raw.get("dividend") or []:
        year = str(row.get("YEAR") or "")[:4]
        if not year.isdigit():
            continue
        cash = div_by_year.setdefault(year, {"hkd": 0.0, "report": 0.0})
        for ccy, amt in parse_dps(row.get("PLAN_EXPLAIN") or ""):
            piece_fx = {"HKD": 1.0, "CNY": rates["CNYHKD"], "USD": rates["USDHKD"]}[ccy]
            cash["hkd"] += amt * piece_fx
            if fx and ccy == {"港元": "HKD", "人民币": "CNY", "美元": "USD"}.get(currency, ""):
                cash["report"] += amt
            elif fx:
                cash["report"] += amt * piece_fx / fx

    for h in history:
        bucket = div_by_year.get(h["year"][:4], {"hkd": 0.0, "report": 0.0})
        shares = h["shares"] or 0
        h["dividend_hkd"] = bucket["hkd"] * shares
        h["dividend_report"] = bucket["report"] * shares

    recent = history[-10:]
    prior = history[-11:-1]
    max_pb = max((h["pb"] for h in recent if h["pb"] is not None), default=None)
    profit_spike = False
    dividend_spike = False
    if history and prior:
        last_profit = history[-1]["profit"]
        prior_profit = [h["profit"] for h in prior if h["profit"] is not None]
        if last_profit is not None and prior_profit and sum(prior_profit) > 0 and last_profit > sum(prior_profit):
            profit_spike = True
        last_div = history[-1]["dividend_hkd"]
        prior_div = sum(h["dividend_hkd"] for h in prior)
        if prior_div > 0 and last_div > prior_div:
            dividend_spike = True

    price = num(quote.get("f2"))
    mkt = num(quote.get("f20"))
    deducted = core_profit(raw.get("income_rows"))
    pe = None
    if deducted is not None and deducted <= 0:
        pe = -1.0
    elif deducted and fx and mkt:
        pe = mkt / (deducted * fx)
    goodwill = goodwill_amount(raw.get("debt_rows"))
    tangible = equity_amt - goodwill if equity_amt is not None else None
    tangible_hkd = tangible * fx if tangible is not None and fx else None
    pb = None
    if tangible is not None and tangible > 0 and tangible_hkd and mkt:
        pb = mkt / tangible_hkd
    rise = price_rise(closes, price)
    div_yield = num(quote.get("f133"))
    if div_yield is None and price and num(latest_meta.get("DIVIDEND_TTM")):
        div_yield = num(latest_meta.get("DIVIDEND_TTM")) / price * 100
    payout = None
    if history and history[-1]["profit"] and history[-1]["profit"] > 0:
        payout = history[-1]["dividend_report"] / history[-1]["profit"] * 100
    elif num(latest_meta.get("DIVI_RATIO")) is not None:
        payout = num(latest_meta.get("DIVI_RATIO"))

    debt_ratio, interest_ratio, interest_amt, cash_amt = debt_ratios(raw.get("debt_rows"))
    net_debt_ratio = None
    if equity_amt and equity_amt > 0:
        net_debt_ratio = (interest_amt - cash_amt) / equity_amt * 100
    soe, holder = soe_from_holders(raw.get("holders") or [])
    reasons = []
    if equity_hkd is None:
        reasons.append("净资产缺失")
    elif equity_hkd < MIN_EQUITY_HKD:
        reasons.append("净资产低于100亿港元")
    if not is_big4(auditor) and not soe:
        reasons.append("审计不是四大，也不是国央企")
    if div_yield is None or div_yield <= 0:
        reasons.append("股息率不为正")
    if deducted is None:
        reasons.append("扣非净利润缺失")
    if tangible is not None and tangible <= 0:
        reasons.append("扣除商誉后账面净资产不为正")
    elif pb is None:
        reasons.append("市净率缺失")
    elif not (0 < pb <= 1):
        reasons.append("市净率不在0到1之间")
    if rise is not None and rise >= 100:
        reasons.append("三年内最低价至今涨幅达到100%")
    if max_pb is None:
        reasons.append("没有年末市净率")
    elif max_pb <= 1:
        reasons.append("过去十年年末市净率未曾高于1")
    if profit_spike:
        reasons.append("最近财年净利润高于此前十年合计")
    if dividend_spike:
        reasons.append("最近财年现金分红高于此前十年合计")
    listing = raw.get("listing_date")
    div_years = dividend_year_count(raw)
    # 中资证券不看上市满十年，也不看五个年度现金分红。股息率仍要大于 0。
    if not is_mainland_broker(quote.get("f14")):
        if not listing:
            reasons.append("上市日期缺失")
        elif not listed_ten_years(listing):
            reasons.append("上市不满十年")
        if div_years < 5:
            reasons.append("现金分红不足五年")
    if nonbank_lender(industry, raw.get("debt_rows")):
        reasons.append("非银放贷，不纳入股票池")
    if industry == "银行":
        reasons.append("银行整类暂不纳入股票池")
    if industry == "地产" and debt_ratio is not None and debt_ratio > 40:
        reasons.append("地产资产负债率高于40%")
    if gold_related(quote.get("f14"), profile.get("ORG_NAME"), industry):
        reasons.append("黄金相关，暂不纳入股票池")
    lot = num(quote.get("lot"))
    if price and lot and price * lot > LOT_MAX_HKD:
        reasons.append("一手超过2万港元，暂不纳入股票池")
    ar_ratio = trade_receivable_ratio(industry, raw.get("debt_rows"), raw.get("income_rows"))
    if ar_ratio is not None and ar_ratio >= 0.50:
        reasons.append("应收账款达到年收入50%")
    fcf_negative, _ = cashflow_flags(raw.get("cash_rows"), mmdd)
    if industry not in FINANCIAL_INDUSTRIES and fcf_negative:
        reasons.append("连续五年自由现金流为负")
    div_fin_pct = VERIFIED_DIV_FIN_PCT.get(code)
    if (
        div_fin_pct is not None
        and div_fin_pct < 100
        and not is_broker(quote.get("f14"))
    ):
        reasons.append(f"历史分红融资比{div_fin_pct:.2f}%")

    return {
        "code": f"{code}.HK",
        "raw_code": code,
        "name": quote.get("f14") or profile.get("ORG_NAME") or "",
        "industry": "证券" if is_broker(quote.get("f14")) else industry,
        "price": price,
        "pe": pe,
        "pb": pb,
        "rise": rise,
        "yield": div_yield,
        "div_fin_ratio": div_fin_pct,
        "payout": payout,
        "debt_ratio": debt_ratio,
        "interest_ratio": interest_ratio,
        "net_debt_ratio": net_debt_ratio,
        "equity_hkd": equity_hkd,
        "mkt_hkd": mkt,
        "auditor": auditor,
        "soe": soe,
        "holder": holder,
        "report": latest_day,
        "currency": currency,
        "max_pb": max_pb,
        "listing": listing,
        "div_years": div_years,
        "reasons": reasons,
        "history": history[-10:],
    }


def rank_scores(pool):
    by_pb = sorted(pool, key=lambda s: (s["pb"], s["code"]))
    for i, s in enumerate(by_pb, 1):
        s["pb_score"] = i
    profitable = [s for s in pool if s["pe"] is not None and s["pe"] > 0]
    loss_score = len(profitable)
    by_pe = sorted(profitable, key=lambda s: (s["pe"], s["code"]))
    for i, s in enumerate(by_pe, 1):
        s["pe_score"] = i
    for s in pool:
        if s.get("pe_score") is None:
            s["pe_score"] = loss_score
    by_yield = sorted(pool, key=lambda s: (-s["yield"], s["code"]))
    for i, s in enumerate(by_yield, 1):
        s["yield_score"] = i
    for s in pool:
        s["score"] = s["pb_score"] + s["pe_score"] + s["yield_score"]
    pool.sort(key=lambda s: (s["pb"], s["code"]))


def pick_book(pool):
    chosen = []
    counts = {}
    for s in pool:
        if is_mainland_broker(s["name"]) and s["raw_code"] not in BROKER_TOP10:
            s["skipped"] = "不是证券业营收前十"
            continue
        ind = s["industry"]
        if counts.get(ind, 0) >= INDUSTRY_CAP:
            s["skipped"] = "行业已满6只"
            continue
        chosen.append(s)
        counts[ind] = counts.get(ind, 0) + 1
        s["skipped"] = ""
        if len(chosen) >= BOOK_SIZE:
            break
    for s in pool:
        s.setdefault("skipped", "市净率在已选之后" if len(chosen) >= BOOK_SIZE else "")
    return chosen


def yi(value):
    if value is None:
        return None
    return value / 10**8


def fmt(value, digits=2):
    if value is None:
        return ""
    return f"{value:.{digits}f}"


def pct(value, digits=2):
    text = fmt(value, digits)
    return f"{text}%" if text else ""


def apply_formats(ws, formats):
    for col, code in formats.items():
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row, col)
            if isinstance(cell.value, (int, float)):
                cell.number_format = code


# 插件按存进去的数字显示，不认 Excel 的小数格式。打分在写表之前已经完成。
SHOW_DIGITS = {
    "股价": 3,
    "市盈率": 2,
    "市净率": 2,
    "股息率%": 2,
    "三年低点涨幅%": 1,
    "分红融资比%": 2,
    "股利支付率%": 1,
    "资产负债率%": 1,
    "有息负债率%": 1,
    "净负债率%": 1,
    "净资产亿港元": 1,
    "总市值亿港元": 1,
    "十年最高市净率": 2,
    "年末市净率": 2,
    "归母净利润": 2,
    "现金分红亿港元": 2,
}


def show(value, digits):
    if not isinstance(value, (int, float)):
        return value
    return round(value, digits)


def write_xlsx(pool, rejected, book, rates, counts):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    bold = Font(bold=True)

    def head(ws, titles):
        ws.append(titles)
        for cell in ws[1]:
            cell.font = bold

    def put(ws, titles, values, rise):
        shown = [show(value, SHOW_DIGITS[title]) if title in SHOW_DIGITS else value for title, value in zip(titles, values)]
        ws.append(shown)
        if rise is not None and rise > 50 and "三年低点涨幅%" in titles:
            ws.cell(ws.max_row, titles.index("三年低点涨幅%") + 1).font = bold

    buy_head = ["序号", "代码", "名称", "行业", "股价", "市盈率", "市净率", "股息率%", "股利支付率%", "三年低点涨幅%",
                "资产负债率%", "有息负债率%", "净负债率%", "净资产亿港元", "总市值亿港元", "分红融资比%", "审计机构", "国央企", "判定股东",
                "市净率分", "市盈率分", "股息率分", "总分", "参考仓位%", "报表日", "十年最高市净率"]
    ws = wb.active
    ws.title = "买入名单"
    head(ws, buy_head)
    if len(book) < BOOK_SIZE:
        ws.append(["凑不满30只，不买入"])
    else:
        for i, s in enumerate(book, 1):
            put(ws, buy_head, [
                i, s["code"], s["name"], s["industry"], s["price"], s["pe"], s["pb"], s["yield"],
                s["payout"], s.get("rise"), s["debt_ratio"], s["interest_ratio"], s.get("net_debt_ratio"),
                yi(s["equity_hkd"]), yi(s["mkt_hkd"]), s.get("div_fin_ratio"),
                s["auditor"], "是" if s["soe"] else "", s["holder"], s["pb_score"], s["pe_score"],
                s["yield_score"], s["score"], round(100 / BOOK_SIZE, 2), s["report"], s["max_pb"],
            ], s.get("rise"))
    apply_formats(ws, {6: "0.00", 7: "0.00", 8: "0.00", 9: "0.0", 10: "0.0", 11: "0.0", 12: "0.0", 13: "0.0", 14: "0.0", 15: "0.0", 16: "0.00", 26: "0.00"})

    pool_head = ["序号", "代码", "名称", "行业", "股价", "市盈率", "市净率", "股息率%", "股利支付率%", "三年低点涨幅%",
                 "资产负债率%", "有息负债率%", "净负债率%", "净资产亿港元", "总市值亿港元", "分红融资比%", "审计机构", "国央企",
                 "市净率分", "市盈率分", "股息率分", "总分", "是否买入", "未入选原因", "报表日", "十年最高市净率"]
    ws = wb.create_sheet("股票池")
    head(ws, pool_head)
    bought = {s["code"] for s in book} if len(pool) >= BOOK_SIZE else set()
    for i, s in enumerate(pool, 1):
        put(ws, pool_head, [
            i, s["code"], s["name"], s["industry"], s["price"], s["pe"], s["pb"], s["yield"],
            s["payout"], s.get("rise"), s["debt_ratio"], s["interest_ratio"], s.get("net_debt_ratio"),
            yi(s["equity_hkd"]), yi(s["mkt_hkd"]), s.get("div_fin_ratio"),
            s["auditor"], "是" if s["soe"] else "", s["pb_score"], s["pe_score"], s["yield_score"],
            s["score"], "是" if s["code"] in bought else "", s.get("skipped") or "", s["report"], s["max_pb"],
        ], s.get("rise"))
    apply_formats(ws, {6: "0.00", 7: "0.00", 8: "0.00", 9: "0.0", 10: "0.0", 11: "0.0", 12: "0.0", 13: "0.0", 14: "0.0", 15: "0.0", 16: "0.00", 26: "0.00"})

    drop_head = ["代码", "名称", "行业", "市盈率", "市净率", "股息率%", "股利支付率%", "三年低点涨幅%", "资产负债率%",
                 "有息负债率%", "净负债率%", "净资产亿港元", "总市值亿港元", "分红融资比%", "审计机构", "国央企", "上市日期", "分红年数", "剔除原因"]
    ws = wb.create_sheet("剔除")
    head(ws, drop_head)
    for s in rejected:
        put(ws, drop_head, [
            s["code"], s["name"], s["industry"], s["pe"], s["pb"], s["yield"], s.get("payout"), s.get("rise"),
            s.get("debt_ratio"), s.get("interest_ratio"), s.get("net_debt_ratio"),
            yi(s["equity_hkd"]), yi(s["mkt_hkd"]), s.get("div_fin_ratio"), s["auditor"], "是" if s["soe"] else "",
            s.get("listing") or "", s.get("div_years") if s.get("div_years") is not None else "",
            "；".join(s["reasons"]),
        ], s.get("rise"))
    apply_formats(ws, {4: "0.00", 5: "0.00", 6: "0.00", 7: "0.0", 8: "0.0", 9: "0.0", 10: "0.0", 11: "0.0", 12: "0.0", 13: "0.0", 14: "0.00"})

    ws = wb.create_sheet("十年")
    head(ws, ["代码", "名称", "财年", "年末市净率", "归母净利润", "币种", "现金分红亿港元"])
    for s in pool + rejected:
        for h in s["history"]:
            profit = h["profit"] / 10**8 if h["profit"] is not None else None
            div = h["dividend_hkd"] / 10**8 if h["dividend_hkd"] else 0
            ws.append([
                s["code"], s["name"], h["year"], show(h["pb"], 2), show(profit, 2), h["currency"], show(div, 2),
            ])
    apply_formats(ws, {4: "0.00"})

    ws = wb.create_sheet("说明")
    lines = [
        f"数据日 {ASOF} 港股收盘",
        f"1港元兑人民币 {rates['HKDCNY']:.4f}，1人民币兑港元 {rates['CNYHKD']:.4f}，1美元兑港元 {rates['USDHKD']:.4f}",
        f"港股通(沪) {counts.get('沪')} 只，港股通(深) {counts.get('深')} 只，去掉 ETF 和 8 字头人民币柜台后参与筛选",
        "净资产是最近一个完整财年的归母权益，按上表汇率折成港元",
        "年末市净率 = 该财年最后一个交易日收盘价 / 每股净资产折港元",
        "现金分红 = 该财年派息公告里的每股现金 × 当年归母权益/每股净资产。括号里的“相当于”不重复计算",
        "国央企：最新股东里，持股不低于15%、且不是中央结算代理人的名称，命中政府机构或央企集团",
        "市盈率 = 总市值 / 最近一个完整财年的扣非归母净利润。港股没有证监会扣非科目：从归母净利润里减去利润表单独列示的其他收益、公允价值变动、政府补助、资产处置和汇兑损益，再按实际税率和归母占比折算。其他收入里混在一起的补助减不掉。扣非不为正视作亏损",
        "市净率 = 总市值 / (归母权益 - 商誉)。没有商誉科目按 0。过去十年的年末市净率仍用每股净资产",
        "三年低点涨幅 = (现价 - 三年内最低收盘价) / 该低点，用腾讯未复权日线。达到 100% 剔除。超过 50% 只加粗，不剔除",
        "上市日取东方财富公司资料。不满十年剔除。现金分红按派息公告的年度计数，少于五个年度剔除。中资证券这两条都不要求，香港本地券商仍要求",
        "贷款及垫款、应收融资租赁或应收保理达到总资产 30% 的不进股票池。银行、保险、券商不按这条剔除",
        "行业为银行的整类暂不进股票池。券商和保险保留。这不是永久否决，判断银行调整到位后拿掉这条再重跑",
        "非金融公司的应收账款达到年收入 50% 的剔除。只算应收账款、贸易应收款和应收票据，流动和非流动相加。合同资产、长期应收、特许经营应收款不算。银行、保险、券商不套这条",
        "手动排除的代码先不进股票池，不是永久否决。敏华控股因利润和分红已明显下降先排除。北京控股因公用事业股息和十年现金分红偏低先排除。天能动力因2026年上半年借款翻倍、经营现金转负先排除。深圳国际因近两年自由现金流为负、建设靠借款先排除。新天绿色能源因建设开支大于经营现金先排除。中国水务因特许经营投入后自由现金流为负、股息在降先排除",
        "行业为黄金及贵金属，或名称含黄金、珠宝、六福的，这个阶段整类不进股票池。金价波动大，而且已经另有黄金仓位。周大福创建是综合企业，名称里没有这几个词，不按这条剔除。这不是永久否决",
        "每手股数取腾讯行情。数据日收盘价乘每手股数超过 2 万港元的，这个阶段不进股票池。可投资金约 100 万港元，一手超过 2 万先不买。可投资金到 200 万港元再拿掉这条。这不是永久否决",
        "历史分红融资比在逐只分析时对照公开的募资派现再填，保留两位小数。已实施现金分红合计 / 首发、配股、增发的募资总额。不含借款、发债和可转债。小于 100% 不进股票池。证券业豁免：券商资本靠发行股份补充，破净不等于没有投资价值。没分析的留空，不按现金流量表逐年相加。这不是永久否决",
        "自由现金流 = 经营现金净额 − 购建固定资产 − 购建无形资产及其他资产。最近五个完整财年每年都为负的不进股票池。凑不满五年的不按这条剔除。银行、保险、券商豁免。这不是永久否决",
        "资产负债率、有息负债率、股利支付率只作参考，不参与打分。行业为地产且资产负债率高于 40% 的不进股票池，口径是总负债除以总资产，等于 40% 的留下。这不是永久否决。三年低点涨幅写在表里，只有达到 100% 才剔除",
        "资产负债率 = 最近一个完整财年的总负债 / 总资产",
        "有息负债率 = 贷款、债券、租赁负债，以及银行的存款、同业、回购和向央行借款，除以总资产。应付账款和保险合同负债不算",
        "净负债率 = (有息负债 - 现金) / 归母权益。有货币资金用货币资金，否则用现金及等价物（含非流动）和银行存款及现金。现金多于有息负债时为负。不参与筛选，也不决定顺序",
        "股利支付率 = 该财年现金分红 / 归母净利润。利润不为正时留空",
        "分红融资比只填已经对照公开募资派现的公司，百分数，保留两位小数。没分析的留空。小于 100% 不进股票池。证券业豁免。这一列不另打分",
        "打分只在通过硬条件的股票里进行。亏损公司的市盈率分都等于盈利公司家数",
        "等权前30，同一行业最多6只。中资证券还要是2025年营业收入前十，否则不进买入名单，仍留在股票池。前十是中信证券、国泰海通、华泰证券、广发证券、中金公司、中国银河、招商证券、中信建投、申万宏源、东方证券。国信证券只有A股。股票池少于30只则不买入",
        "下次按同一规则重跑：2027-02-26",
        "blacklist.md 里的代码永久剔除，不进股票池",
        "表内市盈率、市净率、十年最高市净率、分红融资比和各年年末市净率保留两位小数。三年低点涨幅、股利支付率、资产负债率、有息负债率、净负债率、净资产和总市值保留一位小数。总分仍按完整数字计算，只供对照",
    ]
    for line in lines:
        ws.append([line])
    wb.save(OUT_XLSX)


def blacklist_codes():
    path = Path(__file__).resolve().parent / "blacklist.md"
    found = {}
    if not path.exists():
        return found
    for line in path.read_text(encoding="utf-8").splitlines():
        if not line.strip().startswith("|"):
            continue
        match = re.search(r"(\d{5}\.HK)", line)
        if not match:
            continue
        parts = [p.strip() for p in line.strip().strip("|").split("|")]
        found[match.group(1)] = parts[-1] if parts else "永久否决"
    return found


def write_md(pool, book, rates, counts, scanned, rejected):
    invest = len(pool) >= BOOK_SIZE and len(book) == BOOK_SIZE
    if len(pool) < BOOK_SIZE:
        conclusion = f"股票池只有 {len(pool)} 只，不足 30 只。按这套标准，这个市场现在不值得投资，不组买入名单。"
    elif len(book) < BOOK_SIZE:
        conclusion = (
            f"股票池有 {len(pool)} 只，但行业 20% 上限下只能放入 {len(book)} 只，凑不满 30 只等权。"
            "不组买入名单。"
        )
    elif len(pool) == BOOK_SIZE:
        conclusion = f"股票池刚好 {len(pool)} 只，可以等权买入，没有备选，三个月后无法在池内轮动。"
    else:
        conclusion = (
            f"股票池 {len(pool)} 只，超过 30 只。等权买入市净率最低的 30 只，同一行业最多 {INDUSTRY_CAP} 只，每只 {100 / BOOK_SIZE:.2f}%。中资证券只买 2025 年营业收入前十。"
            f"其余 {len(pool) - len(book)} 只留在池里，供三个月后轮动。"
        )
    lines = [
        "# 港股通低估股票重筛",
        "",
        f"数据日：**{ASOF}** 港股收盘。名单是东方财富港股通（沪）和港股通（深）的并集，去掉 ETF 和 8 字头人民币柜台，共 {scanned} 只。",
        "",
        conclusion,
        "",
        "## 筛选",
        "",
        "不再使用市盈率不超过 12、负债率不超过 45%、股息率不低于 3%、总市值不低于 100 亿港元。",
        "",
        "全部同时满足才进股票池：",
        "",
        "- 最近一个完整财年的归母权益，按数据日汇率折成港元后不低于 **100 亿港元**",
        "- 审计机构是四大（罗兵咸永道、普华永道、德勤、安永、毕马威，含成员所；联合审计里有一家即可）。国央企不必是四大",
        "- 股息率大于 0",
        "- 市净率大于 0 且不超过 1。市净率 = 总市值 / (归母权益 − 商誉)",
        "- 过去最多十个财年里，至少有一个年末市净率大于 1。这一条仍用每股净资产，不含商誉调整",
        "- 最近一个完整财年的归母净利润，不超过此前最多十个财年归母净利润之和；此前合计小于等于 0 的不按这条剔除。现金分红同样处理",
        "- 现价相对三年内最低收盘价的涨幅低于 100%。超过 50% 的留在表里，涨幅加粗",
        "- 上市满十年。数据日往前推十年，上市日晚于这一天的剔除。中资证券不要求",
        "- 至少有五个年度派过现金股息。同一年多次派息只算一年。可选择以股代息、但方案里写了现金金额的，算有分红记录。中资证券不要求。香港本地券商仍按上市年限和分红年数这两条",
        "- 贷款及垫款、应收融资租赁或应收保理达到总资产 30% 的不进股票池。银行、保险不按这条剔除。券商资产负债表上没有这几项，也保留",
        "- 行业为银行的，这个阶段整类不进股票池。券商和保险仍按其余条件筛选。这不是永久否决，不写入黑名单。人为判断银行股调整到位之后，拿掉这条再重跑",
        "- 非金融公司的应收账款达到年收入 50% 的不进股票池。只算应收账款、贸易应收款和应收票据。合同资产、长期应收、特许经营应收款不算。银行、保险、券商不套这条",
        "- 分析后先拿出股票池的公司，写在脚本的手动排除里，不是永久黑名单。敏华控股因中期利润和分红已明显下降。北京控股作为公用事业，股息和十年现金分红都偏低。天能动力 2026 年上半年借款翻倍、经营现金转负。深圳国际近两年自由现金流为负、建设靠借款。新天绿色能源建设开支大于经营现金。中国水务特许经营投入后自由现金流为负、股息在降。这六只先不进股票池",
        "- 行业为地产且资产负债率高于 40% 的不进股票池。口径是总负债除以总资产，和表上的资产负债率相同。等于 40% 的留下。这不是永久否决",
        "- 黄金相关的这个阶段整类不进股票池：行业为黄金及贵金属，或公司名称含黄金、珠宝、六福。金矿和金店都算。金价波动大，而且已经另有黄金仓位。不是永久否决。周大福创建不按这条剔除",
        "- 数据日收盘价乘每手股数超过 2 万港元的，这个阶段不进股票池。可投资金约 100 万港元。可投资金到 200 万港元再拿掉这条。不是永久否决",
        "- 历史分红融资比小于 100% 的不进股票池。数字来自逐只分析时对照的公开募资派现：已实施现金分红合计除以首发、配股、增发的募资总额，写成百分数，保留两位小数。不含借款、发债和可转债。证券业豁免，破净的券商不按这条剔除。没分析的这一列留空，不用现金流量表逐年相加。不是永久否决",
        "- 最近五个完整财年的自由现金流每年都为负的不进股票池。自由现金流 = 经营现金净额 − 购建固定资产 − 购建无形资产及其他资产。凑不满五年的不按这条剔除。银行、保险、券商豁免。不是永久否决",
        "",
        "国央企看最新一期股东：持股不低于 15%、并且不是中央结算代理人的名称里，出现国务院、国资委、财政部、中央汇金、中投、社保基金、人民政府、财政厅局，或央企集团、城投交投港务这类地方国有主体。",
        "",
        f"汇率用新浪 {ASOF} 晚间报价：1 港元 = {rates['HKDCNY']:.4f} 人民币，1 人民币 = {rates['CNYHKD']:.4f} 港元，1 美元 = {rates['USDHKD']:.4f} 港元。",
        "",
        "打分只在池内计算，留在表里作参考，不决定顺序。市净率从低到高，第 1 名 1 分。市盈率用扣非归母净利润，从低到高，扣非不为正的全部记盈利公司的家数。股息率从高到低，第 1 名 1 分。三项相加是总分。买入名单按市净率从低到高取，同一行业最多 6 只。中资证券还要是 2025 年营业收入前十，否则不进买入名单。",
        "",
        "市盈率 = 总市值 / 最近一个完整财年的扣非归母净利润。港股利润表没有证监会口径的扣非科目，所以从归母净利润里减去单独列示的其他收益、公允价值变动、政府补助、资产处置和汇兑损益，再按实际税率和归母占比折回。混在其他收入里的补助减不掉。",
        "",
        "三年低点涨幅 = (现价 − 三年内最低收盘价) / 该低点，用腾讯未复权日线。达到 100% 的不进股票池。超过 50% 的在表里加粗。",
        "",
        "资产负债率、有息负债率、净负债率和股利支付率写在表里供对照，不参与筛选，也不决定买入顺序。都取最近一个完整财年。资产负债率是总负债除以总资产。有息负债率是贷款、债券、租赁负债，加上银行的存款、同业、回购和向央行借款，再除以总资产。应付账款和保险合同负债不算有息负债。净负债率是（有息负债减现金）除以归母权益。有货币资金用货币资金，否则用现金及等价物（含非流动）和银行存款及现金。现金多于有息负债时，这个数是负的。股利支付率是该财年现金分红除以归母净利润，利润不为正时留空。",
        "",
        "下次轮动：**2027-02-26**，用同一脚本重跑。`blacklist.md` 里的代码永久剔除。",
        "",
    ]
    banned = [s for s in rejected if any(str(r).startswith("黑名单") for r in s.get("reasons") or [])]
    if banned:
        bits = "、".join(f"{s['name']}（{s['code']}）" for s in banned)
        lines += [
            f"黑名单剔除：{bits}。原因在 `blacklist.md`。",
            "",
        ]
    if len(book) == BOOK_SIZE:
        lines += [
            f"## {len(book)} 只",
            "",
            "| 序号 | 代码 | 名称 | 行业 | 市盈率 | 市净率 | 股息率 | 股利支付率 | 三年低点涨幅 | 资产负债率 | 有息负债率 | 净负债率 | 分红融资比 | 总分 | 仓位 |",
            "| ---: | --- | --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |",
        ]
        for i, s in enumerate(book, 1):
            pe = "亏损" if s["pe"] is None or s["pe"] <= 0 else fmt(s["pe"])
            rise = pct(s.get("rise"), 1)
            if s.get("rise") is not None and s["rise"] > 50:
                rise = f"**{rise}**"
            lines.append(
                f"| {i} | {s['code']} | {s['name']} | {s['industry']} | {pe} | {fmt(s['pb'])} | {pct(s['yield'])} | {pct(s['payout'], 1)} | {rise} | {pct(s['debt_ratio'], 1)} | {pct(s['interest_ratio'], 1)} | {pct(s.get('net_debt_ratio'), 1)} | {pct(s.get('div_fin_ratio'))} | {s['score']} | {100 / BOOK_SIZE:.2f}% |"
            )
        lines.append("")
        ind_count = {}
        for s in book:
            ind_count[s["industry"]] = ind_count.get(s["industry"], 0) + 1
        lines.append("行业只数：" + "，".join(f"{k} {v}" for k, v in sorted(ind_count.items(), key=lambda kv: -kv[1])))
        lines.append("")
        hot = [s for s in book if s["yield"] is not None and s["yield"] >= 15]
        if hot:
            bits = "、".join(f"{s['name']} {s['yield']:.2f}%" for s in hot)
            lines.append(
                f"股息率在 15% 以上的有：{bits}。异常分红比较的是最近一个财年的现金金额和此前十年合计，这些公司的最近一年分红没有超过该合计。"
            )
            lines.append("")
    lines += [
        f"港股通（沪）标记 {counts.get('沪')} 只，港股通（深）标记 {counts.get('深')} 只，并集 {scanned} 只。",
        "",
        "明细、剔除原因和十年市净率、净利润、现金分红在 `liucheng-hk-screen-20261126.xlsx`。",
        "",
        "来源：腾讯行情的收盘价、总市值和股息率；扣非净利润用东方财富利润表，商誉用资产负债表；公司资料、年报指标、分红和股东用东方财富数据中心。三年最低价和年末价格用腾讯未复权日线。",
        "",
        "这是按规则做的机械筛选，不是买入建议。",
        "",
    ]
    OUT_MD.write_text("\n".join(lines), encoding="utf-8")


def main():
    CACHE.mkdir(parents=True, exist_ok=True)
    (CACHE / "stocks").mkdir(parents=True, exist_ok=True)
    fx_path = CACHE / f"fx-{ASOF}.json"
    if fx_path.exists():
        rates = json.loads(fx_path.read_text(encoding="utf-8"))
    else:
        rates = sina_fx()
        fx_path.write_text(json.dumps(rates), encoding="utf-8")
    print("fx", rates, flush=True)
    uni = universe()
    quotes = uni["rows"]
    print("universe", uni["counts"], "kept", len(quotes), flush=True)
    lots = fetch_board_lots(sorted(quotes))
    for code, quote in quotes.items():
        quote["lot"] = lots.get(code)
    print("lots", sum(1 for code in quotes if quotes[code].get("lot")), flush=True)
    def load(code):
        raw = fetch_raw(code)
        if not raw.get("error"):
            day = latest_report_day(raw)
            raw["debt_rows"] = fetch_debt(code, day)
            raw["income_rows"] = fetch_income(code, day)
            raw["cash_rows"] = fetch_cashflow(code)
            raw["listing_date"] = fetch_listing(code)
        return raw

    raws = {}
    codes = sorted(quotes)
    with ThreadPoolExecutor(max_workers=WORKERS) as pool:
        futures = {pool.submit(load, code): code for code in codes}
        done = 0
        for fut in as_completed(futures):
            code = futures[fut]
            done += 1
            try:
                raws[code] = fut.result()
            except Exception as e:
                raws[code] = {"error": str(e)}
            if done % 40 == 0 or done == len(codes):
                print(f"fetched {done}/{len(codes)}", flush=True)
    built = []
    failed = []
    for code in codes:
        raw = raws[code]
        if raw.get("error"):
            failed.append({
                "code": f"{code}.HK",
                "name": quotes[code].get("f14") or "",
                "industry": "",
                "pe": num(quotes[code].get("f115")),
                "pb": num(quotes[code].get("f23")),
                "yield": num(quotes[code].get("f133")),
                "div_fin_ratio": None,
                "payout": None,
                "debt_ratio": None,
                "net_debt_ratio": None,
                "interest_ratio": None,
                "equity_hkd": None,
                "mkt_hkd": num(quotes[code].get("f20")),
                "auditor": "",
                "soe": False,
                "reasons": [f"数据拉取失败：{raw['error'][:80]}"],
                "history": [],
            })
            continue
        built.append(build(code, quotes[code], raw, rates))
    banned = blacklist_codes()
    for s in built:
        if s["code"] in banned:
            s["reasons"].append("黑名单永久否决")
        if s["code"] in MANUAL_OUT:
            s["reasons"].append(MANUAL_OUT[s["code"]])
    pool = [s for s in built if not s["reasons"]]
    rejected = [s for s in built if s["reasons"]] + failed
    rejected.sort(key=lambda s: s["code"])
    rank_scores(pool)
    book = pick_book(pool) if len(pool) >= BOOK_SIZE else []
    write_md(pool, book, rates, uni["counts"], len(quotes), rejected)
    try:
        write_xlsx(pool, rejected, book, rates, uni["counts"])
    except PermissionError:
        print("xlsx is open, not overwritten", flush=True)
    print("pool", len(pool), "book", len(book), "rejected", len(rejected), flush=True)
    print(OUT_MD, flush=True)
    print(OUT_XLSX, flush=True)


if __name__ == "__main__":
    main()
