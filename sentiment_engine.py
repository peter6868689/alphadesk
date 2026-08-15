# -*- coding: utf-8 -*-
# ==========================================================================
#   PETER 市场情绪引擎 · AI Market Emotion Index (sentiment_engine.py)
#   —— "别人贪婪我恐惧，别人恐惧我贪婪" 的纪律仪表盘。
#
#   独立于「ai final.py」总看板：单独一个按钮、单独生成 Market_Sentiment.xlsx，
#   绝不并进你最后那张总表。专门回答一个问题：
#       现在到底有多少人在贪婪？还有多少子弹？还有多少傻钱？谁还在接盘？
#
#   评分体系（Peter 亲定 100 分权重）：
#       杠杆资金(两融) 25% | 成交热度 20% | 散户评论NLP 20%
#       新闻情绪 15% | 波动率 10% | 全球风险联动 10%
#   另附机构级因子：拥挤度 Crowding、市场广度 Breadth。
#
#   数据源（全部公开、免密钥；LLM 与 B站为增强层，失败自动降级不崩）：
#     · 东方财富 datacenter：融资融券市场汇总（含1年历史→Z-score/分位）
#     · 东方财富 push2 / push2his：各大指数实时成交额 + 日K（均线/波动/成交额分位）
#     · 东方财富 push2ex：涨停/跌停家数（打板情绪）
#     · yfinance：VIX / 标普 / 纳指 / 美元 / 黄金 / 原油 / 铜 / 美债 / 港股
#     · alternative.me：币圈恐慌贪婪
#     · 东方财富股吧 + B站财经UP评论区（示例：李大霄等）→ 散户NLP
#     · DeepSeek：把全部因子读数写成一段机构级中文解读（失败→规则文本兜底）
#
#   依赖：requests / pandas / numpy / yfinance / openpyxl / matplotlib（缺谁降级谁）
# ==========================================================================
import os
import sys
import json
import math
import time
import datetime as _dt

import numpy as np

try:
    import requests
except Exception:
    requests = None
try:
    from bs4 import BeautifulSoup
except Exception:
    BeautifulSoup = None
try:
    import yfinance as yf
except Exception:
    yf = None

HERE = os.path.dirname(os.path.abspath(__file__))
UA = {"User-Agent": ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                     "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36")}

# 带自动退避重试的会话：东财 push2his 在连发请求时会间歇性掐断连接（RemoteDisconnected），
# urllib3.Retry 会自动对连接错误/5xx 退避重试，复用连接池，是抗抽风限流的关键。
SESSION = None
if requests is not None:
    try:
        from requests.adapters import HTTPAdapter
        try:
            from urllib3.util.retry import Retry
        except Exception:
            from requests.packages.urllib3.util.retry import Retry  # 老版本兜底
        SESSION = requests.Session()
        _retry = Retry(total=2, connect=2, read=2, backoff_factor=0.4,
                       status_forcelist=[429, 500, 502, 503, 504],
                       allowed_methods=frozenset(["GET"]))
        _adapter = HTTPAdapter(max_retries=_retry, pool_connections=8, pool_maxsize=8)
        SESSION.mount("http://", _adapter)
        SESSION.mount("https://", _adapter)
        SESSION.headers.update(UA)
    except Exception:
        SESSION = None
HISTORY_PATH = os.path.join(HERE, "sentiment_history.json")

# —— Peter 亲定的 6 模块权重（合计 100）——
WEIGHTS = {
    "leverage":  25,   # 杠杆资金（两融）
    "liquidity": 20,   # 市场成交热度
    "retail":    20,   # 散户评论 NLP
    "news":      15,   # 新闻情绪
    "vol":       10,   # 波动率
    "global":    10,   # 全球风险资产联动
}

# 主要指数 secid（东财：1=沪 0=深 100/124/128=港/外）
INDEX_SECID = {
    "上证指数":   "1.000001",
    "深证成指":   "0.399001",
    "沪深300":    "1.000300",
    "创业板指":   "0.399006",
    "科创50":     "1.000688",
    "上证50":     "1.000016",
    "北证50":     "0.899050",
    "恒生指数":   "100.HSI",
    "恒生科技":   "124.HSTECH",
}
# 板块轮动：科技（进攻） vs 老登/红利（防守）
SECTOR_SECID = {
    "科技": {"科创50": "1.000688", "创业板指": "0.399006", "恒生科技": "124.HSTECH",
             "半导体": "0.399995", "计算机": "0.399363"},
    "老登": {"中证红利": "1.000922", "上证50": "1.000016", "中证白酒": "0.399997",
             "银行": "0.399986", "煤炭": "0.399998"},
}


# ==========================================================================
#   通用小工具
# ==========================================================================
def clamp(x, lo=0.0, hi=100.0):
    try:
        return max(lo, min(hi, float(x)))
    except Exception:
        return (lo + hi) / 2


def emap(v, lo, hi):
    """把 v 从 [lo,hi] 线性映射到 [0,100]（lo→0, hi→100），越界夹紧。lo>hi 即反向。"""
    try:
        v = float(v)
        if hi == lo:
            return 50.0
        return clamp((v - lo) / (hi - lo) * 100.0)
    except Exception:
        return 50.0


def pct_rank(series, value):
    """value 在 series 中的历史百分位（0~100）。"""
    try:
        arr = np.asarray([x for x in series if x is not None and not (isinstance(x, float) and math.isnan(x))],
                         dtype=float)
        if len(arr) < 5:
            return None
        return float((arr < value).mean() * 100.0)
    except Exception:
        return None


def zscore(series, value):
    try:
        arr = np.asarray([x for x in series if x is not None], dtype=float)
        if len(arr) < 10 or arr.std() == 0:
            return None
        return float((value - arr.mean()) / arr.std())
    except Exception:
        return None


def _get_json(url, timeout=12):
    if requests is None:
        return None
    try:
        sess = SESSION or requests
        return sess.get(url, headers=UA, timeout=timeout).json()
    except Exception:
        return None


_KLINE_CACHE = {}


def _em_kline_eastmoney(secid, lmt):
    u = ("https://push2his.eastmoney.com/api/qt/stock/kline/get"
         f"?secid={secid}&fields1=f1,f2&fields2=f51,f53,f57&klt=101&fqt=1&lmt={lmt}&end=20500101")
    out = []
    j = _get_json(u, timeout=9)   # 重试交给 Session(带退避)；此处短超时快速失败
    try:
        for row in ((j.get("data") or {}).get("klines") or []):
            p = row.split(",")
            out.append((p[0], float(p[1]), float(p[2])))
    except Exception:
        pass
    return out


def _secid_to_tencent(secid):
    """东财 secid → 腾讯代码：1→sh 0→sz 899→bj 港股→hk。"""
    try:
        mkt, code = secid.split(".")
    except Exception:
        return None
    if code[:3] in ("899", "830", "831", "832", "833", "870", "871", "872"):
        return "bj" + code
    if mkt == "1":
        return "sh" + code
    if mkt == "0":
        return "sz" + code
    if mkt in ("100", "124", "128", "116", "119"):     # 港股/港指
        return "hk" + code
    return None


def _tencent_kline(secid, lmt):
    """腾讯日K兜底（不同主机 gtimg.cn，东财被限流时救场）。返回 [(date, close, amount/vol)]。"""
    code = _secid_to_tencent(secid)
    if not code:
        return []
    u = f"http://web.ifzq.gtimg.cn/appstock/app/fqkline/get?param={code},day,,,{lmt},qfq"
    j = _get_json(u, timeout=9)
    out = []
    try:
        node = (j.get("data") or {}).get(code, {})
        kl = node.get("qfqday") or node.get("day") or []
        for it in kl:
            # [日期, 开, 收, 高, 低, 量/额, ...]
            out.append((it[0], float(it[2]), float(it[5]) if len(it) > 5 else 0.0))
    except Exception:
        pass
    return out


def stock_code_to_secid(code):
    """个股/ETF 代码 → 东财 secid。600519.SS→1.600519 / 300750.SZ→0.300750 / 0981.HK→116.00981。"""
    c = (code or "").strip().upper()
    if c.endswith(".SS"):
        return "1." + c[:-3]
    if c.endswith((".SZ", ".BJ")):
        return "0." + c[:-3]
    if c.endswith(".HK"):
        return "116." + c[:-3].zfill(5)
    return None


def _tencent_kline_ohlc(secid, lmt):
    """腾讯 OHLCV 日K兜底 → DataFrame[Open,High,Low,Close,Volume]（qfq前复权）。"""
    code = _secid_to_tencent(secid)
    if not code:
        return None
    u = f"http://web.ifzq.gtimg.cn/appstock/app/fqkline/get?param={code},day,,,{lmt},qfq"
    j = _get_json(u, timeout=9)
    try:
        node = (j.get("data") or {}).get(code, {})
        kl = node.get("qfqday") or node.get("day") or []
        # 腾讯每行：[日期, 开, 收, 高, 低, 量]
        rows = [(it[0], float(it[1]), float(it[3]), float(it[4]), float(it[2]),
                 float(it[5]) if len(it) > 5 else 0.0) for it in kl]
        if not rows:
            return None
        df = pd.DataFrame(rows, columns=["Date", "Open", "High", "Low", "Close", "Volume"])
        df["Date"] = pd.to_datetime(df["Date"])
        return df.set_index("Date")[["Open", "High", "Low", "Close", "Volume"]]
    except Exception:
        return None


def em_kline_ohlc(secid, lmt=110):
    """准确的 A股/港股 OHLCV 日K（qfq前复权）→ DataFrame。专治 yfinance 对中国资产不准。
    腾讯 gtimg 优先（连发36个更耐操），东财 push2his 兜底。"""
    df = _tencent_kline_ohlc(secid, lmt)       # 腾讯优先（gtimg 更耐连发）
    if df is None or len(df) < 30:
        u = ("https://push2his.eastmoney.com/api/qt/stock/kline/get"
             f"?secid={secid}&fields1=f1,f2&fields2=f51,f52,f53,f54,f55,f56,f57"
             f"&klt=101&fqt=1&lmt={lmt}&end=20500101")
        j = _get_json(u, timeout=8)
        rows = []
        try:
            for row in ((j.get("data") or {}).get("klines") or []):
                p = row.split(",")     # 日期,开,收,高,低,量,额
                rows.append((p[0], float(p[1]), float(p[3]), float(p[4]), float(p[2]), float(p[5])))
        except Exception:
            rows = []
        if rows:
            d2 = pd.DataFrame(rows, columns=["Date", "Open", "High", "Low", "Close", "Volume"])
            d2["Date"] = pd.to_datetime(d2["Date"])
            df = d2.set_index("Date")[["Open", "High", "Low", "Close", "Volume"]]
    time.sleep(0.12)
    return df


def em_kline(secid, lmt=260):
    """日K双源：东财 push2his 优先，失败/被限流 → 腾讯 gtimg 兜底。返回 [(date, close, amount)]。
    进程内缓存（同一 secid 只抓一次）+ 礼貌节流。"""
    ck = (secid, lmt)
    if ck in _KLINE_CACHE:
        return _KLINE_CACHE[ck]
    out = _em_kline_eastmoney(secid, lmt)
    if not out:                          # 东财空/被限流 → 换腾讯（不同主机，救场关键）
        out = _tencent_kline(secid, lmt)
    if out:                              # 只缓存成功结果
        _KLINE_CACHE[ck] = out
    time.sleep(0.25)                     # 礼貌节流
    return out


def em_kline_bulk(secids, lmt=70, passes=2, budget=45):
    """批量抓日K：多遍补抓 + 总时间预算。东财对连发请求偶发返回『200但空K线』，
    第一遍失败的挑出来喘口气再补；超过 budget 秒即停、返回已抓到的（优雅降级不卡死）。"""
    kmap = {}
    todo = list(dict.fromkeys(secids))     # 去重保序
    t0 = time.time()
    for p in range(passes):
        still = []
        for sid in todo:
            if time.time() - t0 > budget:  # 预算用尽（多半是被限流），停手用已有数据
                return kmap
            k = em_kline(sid, lmt)
            if k:
                kmap[sid] = k
            else:
                still.append(sid)
        todo = still
        if not todo:
            break
        time.sleep(1.6)                    # 被限流了，喘口气再补抓剩下的
    return kmap


def _q_eastmoney(secid):
    # f59 = 小数位数。港股、以及很多 ETF（如黄金ETF/纳指ETF）是 3 位，A股/指数是 2 位。
    # 旧版写死 /100 → 3 位标的价格全部贵 10 倍（腾讯 440→4400、黄金ETF 9→90）。按 f59 自适应。
    u = (f"https://push2.eastmoney.com/api/qt/stock/get?secid={secid}"
         "&fields=f43,f47,f48,f170,f59")
    d = (_get_json(u, timeout=8) or {}).get("data") or {}
    amt = float(d.get("f48") or 0)
    if amt > 0:
        try:
            scale = 10 ** int(d.get("f59"))
        except (TypeError, ValueError):
            scale = 100                       # 缺小数位字段 → 退回两位（A股/指数）
        return {"price": (d.get("f43") or 0) / scale,
                "chg_pct": (d.get("f170") or 0) / 100.0, "amount": amt,
                "vol": float(d.get("f47") or 0)}
    return None


def _q_sina(secid):
    code = _secid_to_tencent(secid)          # sh000001 / sz399001（沪深指数与腾讯同码）
    if not code or code.startswith(("hk", "bj")):
        return None
    try:
        r = (SESSION or requests).get(
            f"http://hq.sinajs.cn/list={code}",
            headers={**UA, "Referer": "https://finance.sina.com.cn"}, timeout=8)
        r.encoding = "gbk"
        p = r.text.split('="', 1)[1].strip('";\n').split(",")
        price = float(p[3]); prev = float(p[2]); amt = float(p[9])
        if amt > 0:
            return {"price": price, "chg_pct": (price / prev - 1) * 100 if prev else 0.0,
                    "amount": amt, "vol": float(p[8])}
    except Exception:
        pass
    return None


def _q_tencent(secid):
    code = _secid_to_tencent(secid)
    if not code:
        return None
    try:
        r = (SESSION or requests).get(f"http://qt.gtimg.cn/q={code}", headers=UA, timeout=8)
        r.encoding = "gbk"
        p = r.text.split('="', 1)[1].strip('";\n').split("~")
        amt = float(p[37]) * 1e4 if len(p) > 37 and p[37] else 0.0   # 万元→元
        if amt > 0:
            return {"price": float(p[3]),
                    "chg_pct": float(p[32]) if len(p) > 32 and p[32] else 0.0,
                    "amount": amt, "vol": float(p[6]) if p[6] else 0.0}
    except Exception:
        pass
    return None


def em_quote(secid):
    """指数实时（成交额/现价/涨跌%）·三源兜底：东财push2 → 新浪 → 腾讯。
    保证反复多次跑也拿得到——任一源活着即可，不再因单源限流而归零。"""
    for fn in (_q_eastmoney, _q_sina, _q_tencent):
        r = fn(secid)
        if r:
            return r
    return {"price": None, "chg_pct": None, "amount": 0.0, "vol": 0.0}


def yf_close(ticker, period="200d"):
    """yfinance 收盘价 Series，失败 None。"""
    if yf is None:
        return None
    try:
        df = yf.download(ticker, period=period, interval="1d",
                         auto_adjust=False, progress=False)
        if df is None or df.empty:
            return None
        if hasattr(df.columns, "get_level_values"):
            df.columns = df.columns.get_level_values(0)
        return df["Close"].dropna()
    except Exception:
        return None


def ret_pct(series, n):
    try:
        if series is None or len(series) <= n:
            return None
        return float((series.iloc[-1] / series.iloc[-1 - n] - 1) * 100)
    except Exception:
        return None


def hist_vol(closes, n=20):
    """年化历史波动率（%）。closes 为 list/Series。"""
    try:
        c = np.asarray(list(closes), dtype=float)[-(n + 1):]
        if len(c) < n // 2:
            return None
        r = np.diff(np.log(c))
        return float(np.std(r) * math.sqrt(252) * 100)
    except Exception:
        return None


# ==========================================================================
#   模块 1：杠杆资金（融资融券）—— 权重最高 25%
# ==========================================================================
def fetch_margin(days=260):
    """东财融资融券市场历史汇总。返回 dict：今日/昨日余额、净买入、占比、变化率、Z、分位。"""
    u = ("https://datacenter-web.eastmoney.com/api/data/v1/get"
         "?reportName=RPTA_RZRQ_LSHJ&columns=ALL&source=WEB&client=WEB"
         f"&sortColumns=dim_date&sortTypes=-1&pageSize={days}&pageNumber=1")
    j = _get_json(u)
    rows = ((j or {}).get("result") or {}).get("data") or []
    if not rows:
        return {"ok": False, "note": "两融数据抓取失败"}
    try:
        # rows[0] 最新
        def col(r, k):
            return r.get(k)
        rzrq = [col(r, "RZRQYE") for r in rows]        # 两融余额
        rzye = [col(r, "RZYE") for r in rows]          # 融资余额
        dates = [str(col(r, "DIM_DATE"))[:10] for r in rows]
        cur, prev = rows[0], rows[1] if len(rows) > 1 else rows[0]

        rzrq_now = float(cur.get("RZRQYE") or 0)
        rzrq_prev = float(prev.get("RZRQYE") or 0)
        rzye_now = float(cur.get("RZYE") or 0)
        rzye_prev = float(prev.get("RZYE") or 0)

        def chg_rate(series, n):
            try:
                if len(series) > n and series[n] not in (None, 0):
                    return float((series[0] / series[n] - 1) * 100)
            except Exception:
                pass
            return None

        r5 = chg_rate(rzrq, 5)
        r20 = chg_rate(rzrq, 20)
        r60 = chg_rate(rzrq, 60)

        # Z-score / 分位：用近1年两融余额
        z = zscore(rzrq, rzrq_now)
        pr = pct_rank(rzrq, rzrq_now)
        # 融资余额占流通市值比（RZYEZB，%），及其分位
        zb_series = [float(r.get("RZYEZB") or 0) for r in rows]
        zb_now = float(cur.get("RZYEZB") or 0)
        zb_pr = pct_rank(zb_series, zb_now)

        rzmre = float(cur.get("RZMRE") or 0)     # 融资买入额
        rzche = float(cur.get("RZCHE") or 0)     # 融资偿还额
        rzjme = float(cur.get("RZJME") or 0)     # 融资净买入（今日）
        rzjme5 = float(cur.get("RZJME5D") or 0)  # 5日净买入
        rzjme10 = float(cur.get("RZJME10D") or 0)
        rqye = float(cur.get("RQYE") or 0)       # 融券余额
        ltsz = float(cur.get("LTSZ") or 0)       # 流通市值

        # —— 评分：结构性杠杆水平(占比分位) + 动量(净买入方向) 融合 ——
        # 占比分位越高=杠杆越满=越贪婪；净买入连续为正=加杠杆=贪婪
        s_level = zb_pr if zb_pr is not None else 50.0
        # 净买入动量：5日/10日净买入相对买入额规模，归一到 -1~1 再映射
        mom_raw = 0.0
        if rzmre > 0:
            mom_raw = (rzjme5 / (abs(rzmre) * 5 + 1e-9))
        s_mom = clamp(50 + mom_raw * 400)     # 净买入占买入额比例，放大映射
        score = clamp(0.6 * s_level + 0.4 * s_mom)

        return {"ok": True, "date": dates[0],
                "rzrq_now": rzrq_now, "rzrq_prev": rzrq_prev,
                "rzrq_chg": rzrq_now - rzrq_prev,
                "rzye_now": rzye_now, "rzye_prev": rzye_prev,
                "rzye_chg": rzye_now - rzye_prev,
                "chg5": r5, "chg20": r20, "chg60": r60,
                "zscore": z, "pctile": pr, "zb": zb_now, "zb_pctile": zb_pr,
                "rzmre": rzmre, "rzche": rzche, "rzjme": rzjme,
                "rzjme5": rzjme5, "rzjme10": rzjme10, "rqye": rqye, "ltsz": ltsz,
                "series_rzrq": list(zip(dates, rzrq)),
                "score": score, "note": "OK"}
    except Exception as e:
        return {"ok": False, "note": f"两融解析失败：{e}"}


# ==========================================================================
#   模块 2：市场成交热度（量能）—— 20%
# ==========================================================================
def fetch_liquidity():
    """全市场成交额（沪+深）、1年分位、换手率代理、连续放量/缩量。"""
    try:
        sh = em_quote("1.000001")
        sz = em_quote("0.399001")
        sh_amt = sh["amount"] or 0
        sz_amt = sz["amount"] or 0

        # 1年成交额历史（沪+深逐日相加）
        k_sh = em_kline("1.000001", 260)
        k_sz = em_kline("0.399001", 260)
        d2a_sz = {d: a for (d, _c, a) in k_sz}
        daily = [(d, a + d2a_sz.get(d, 0.0)) for (d, _c, a) in k_sh if d in d2a_sz]
        amt_series = [a for (_d, a) in daily]

        # 盘前/收盘后/新交易日：实时成交额=0 → 用上一个完整交易日兜底
        # （仅当 K 线是"成交额(元)"量级>1000亿；避免腾讯K线给的是"成交量(手)"被误用）
        premarket = False
        if (sh_amt + sz_amt) < 1e10 and amt_series and amt_series[-1] > 1e11:
            premarket = True
            if k_sh:
                sh_amt = k_sh[-1][2]
            if k_sz:
                sz_amt = k_sz[-1][2]
        total_amt = sh_amt + sz_amt                               # 元
        total_wanyi = total_amt / 1e12                            # 万亿

        # 用历史日成交额分位（今日实时可能未收盘/盘前，用最近完整日近似）
        hist_amt = amt_series[:-1] if len(amt_series) > 30 else amt_series
        today_ref = amt_series[-1] if amt_series else total_amt
        pr = pct_rank(hist_amt, today_ref)

        # 连续放量/缩量：最近5日 vs 前20日均量
        streak = ""
        if len(amt_series) > 25:
            recent = amt_series[-5:]
            base = np.mean(amt_series[-25:-5])
            up = sum(1 for x in recent if x > base * 1.05)
            dn = sum(1 for x in recent if x < base * 0.9)
            if up >= 4:
                streak = f"连续放量（近5日 {up} 天高于前20日均量）"
            elif dn >= 4:
                streak = f"连续缩量（近5日 {dn} 天低于前20日均量）"
            else:
                streak = "量能温和/无明显放缩"

        # 换手率代理：总成交额 / 两融给出的流通市值（后填），先留 None
        # 评分：成交额分位为主（越高越贪婪/亢奋）
        score = pr if pr is not None else emap(total_wanyi, 0.6, 2.2)

        if premarket and streak:
            streak += "（盘前/休市，取上一交易日）"
        return {"ok": True, "total_wanyi": total_wanyi, "sh_wanyi": sh_amt / 1e12,
                "sz_wanyi": sz_amt / 1e12, "pctile": pr,
                "streak": streak, "amt_series": daily[-120:], "today_ref_wanyi": today_ref / 1e12,
                "score": clamp(score), "note": "OK"}
    except Exception as e:
        return {"ok": False, "score": 50, "note": f"成交热度失败：{e}"}


# ==========================================================================
#   模块 广度/拥挤度：涨停跌停 + 板块轮动
# ==========================================================================
def fetch_breadth():
    """涨停/跌停家数（打板情绪）+ 主要指数 vs MA20 广度 + 科技vs老登轮动。"""
    out = {"ok": True}
    # 涨停/跌停
    today = _dt.date.today().strftime("%Y%m%d")
    def pool_count(kind):
        u = (f"https://push2ex.eastmoney.com/getTopic{kind}Pool"
             f"?ut=7eea3edcaed734bea9cbfc24409ed989&dpt=wz.ztzt"
             f"&Pageindex=0&pagesize=5&sort=fbt%3Aasc&date={today}")
        j = _get_json(u)
        d = (j or {}).get("data")
        return (d or {}).get("tc") if isinstance(d, dict) else None
    zt = pool_count("ZT")
    dt = pool_count("DT")
    out["zt"] = zt
    out["dt"] = dt
    # 打板情绪分：涨停多、跌停少=贪婪
    if zt is not None and dt is not None:
        ratio = (zt + 1) / (dt + 1)
        out["limit_score"] = clamp(emap(math.log10(ratio + 0.01), -1.0, 2.0))
    else:
        out["limit_score"] = 50.0

    # 统一取所有需要的指数/板块日K：每个 secid 只抓一次(lmt=70)，走缓存+Session重试，
    # 消除 index 与 sector 重叠的重复请求，避免连发触发东财掐连接。
    need = dict(INDEX_SECID)
    for grp in SECTOR_SECID.values():
        need.update(grp)
    kmap = em_kline_bulk(list(need.values()), lmt=70, passes=3, budget=75)

    def closes_of(sid):
        return [c for (_d, c, _a) in kmap.get(sid, [])]

    # 主要指数 vs MA20/MA60 广度
    above20 = above60 = tot = 0
    idx_pos = {}
    for nm, sid in INDEX_SECID.items():
        closes = closes_of(sid)
        if len(closes) >= 60:
            last = closes[-1]
            ma20 = np.mean(closes[-20:]); ma60 = np.mean(closes[-60:])
            hi60 = max(closes[-60:])
            idx_pos[nm] = {"last": last, "vs20": last > ma20, "vs60": last > ma60,
                           "off_high": (last / hi60 - 1) * 100}
            tot += 1
            above20 += int(last > ma20); above60 += int(last > ma60)
    out["idx_pos"] = idx_pos
    out["above20_ratio"] = (above20 / tot * 100) if tot else None
    out["above60_ratio"] = (above60 / tot * 100) if tot else None

    # 科技 vs 老登 轮动（5日/20日动量差）
    def basket_mom(secids, n):
        vals = []
        for sid in secids.values():
            closes = closes_of(sid)
            if len(closes) > n:
                vals.append((closes[-1] / closes[-1 - n] - 1) * 100)
        return float(np.mean(vals)) if vals else None
    tech5 = basket_mom(SECTOR_SECID["科技"], 5)
    old5 = basket_mom(SECTOR_SECID["老登"], 5)
    tech20 = basket_mom(SECTOR_SECID["科技"], 20)
    old20 = basket_mom(SECTOR_SECID["老登"], 20)
    out["tech_mom5"], out["old_mom5"] = tech5, old5
    out["tech_mom20"], out["old_mom20"] = tech20, old20
    if tech5 is not None and old5 is not None:
        out["rotation"] = tech5 - old5      # >0 科技强(进攻/贪婪) <0 老登强(防守/避险)
    else:
        out["rotation"] = None
    return out


# ==========================================================================
#   模块 3：散户评论 NLP（东财股吧 + B站财经UP评论区）—— 20%
# ==========================================================================
# 情绪桶（多标签，一条评论可命中多个）
EMOTION_LEX = {
    "FOMO追高":   ["满仓", "梭哈", "上车", "干进去", "冲进去", "无脑买", "追高", "不买后悔",
                 "踏空", "现在还能上", "赶紧买", "买买买", "all in", "allin", "重仓", "加仓"],
    "亢奋看多":   ["牛市", "起飞", "拉升", "新高", "突破", "涨停", "翻倍", "暴富", "financial freedom",
                 "财富自由", "稳了", "会涨", "大涨", "反攻", "主升浪", "干就完了", "冲冲冲"],
    "炫耀盈利":   ["赚翻", "吃肉", "落袋", "又赚", "盈利", "赚麻", "回本了", "解套了", "翻红", "浮盈"],
    "恐慌割肉":   ["崩盘", "暴跌", "跳水", "完了", "崩了", "要死", "血亏", "亏麻", "爆仓", "熔断",
                 "跌停", "逃命", "清仓", "割肉", "腰斩", "深套", "套牢", "亏惨", "受不了", "绝望"],
    "抄底博反弹": ["抄底", "低吸", "捡便宜", "黄金坑", "机会来了", "错杀", "布局", "越跌越买", "补仓"],
    "空仓踏空":   ["空仓", "观望", "不敢买", "等回调", "踏空", "没上车", "卖飞", "卖早了"],
    "骂市场抱怨": ["垃圾", "骗子", "割韭菜", "圈钱", "退市", "黑幕", "操纵", "坑爹", "恶心", "抽血",
                 "证监会", "散户永远", "又是绿的", "骂"],
    "看空谨慎":   ["看空", "要跌", "顶了", "见顶", "风险", "减仓", "跑路", "出货", "回调", "高位",
                 "小心", "谨慎", "别接盘", "泡沫"],
}
# 热词库（词云/高频词）
HOT_WORDS = ["牛市", "熊市", "满仓", "空仓", "起飞", "崩盘", "暴跌", "暴涨", "涨停", "跌停",
             "国家队", "券商", "抄底", "割肉", "套牢", "反弹", "见顶", "放量", "缩量", "主升浪",
             "AI", "算力", "芯片", "半导体", "机器人", "固态电池", "稳定币", "创新药", "白酒",
             "银行", "地产", "煤炭", "黄金", "红利", "军工", "光伏", "新能源", "降息", "降准",
             "关税", "美联储", "特朗普", "泡沫", "接盘", "韭菜", "梭哈", "踏空", "回本"]

# 贪婪/恐惧桶归类（用于把 NLP → 0~100 情绪分）
GREED_BUCKETS = ["FOMO追高", "亢奋看多", "炫耀盈利", "抄底博反弹"]
FEAR_BUCKETS = ["恐慌割肉", "空仓踏空", "骂市场抱怨", "看空谨慎"]


def _guba_titles(bar_code, pages=1):
    """东财股吧某吧最新帖标题。bar_code 如 zssh000001(上证吧)/000001。"""
    if requests is None or BeautifulSoup is None:
        return []
    out = []
    for pn in range(1, pages + 1):
        suffix = "" if pn == 1 else f"_{pn}"
        url = f"https://guba.eastmoney.com/list,{bar_code}{suffix}.html"
        try:
            r = requests.get(url, headers=UA, timeout=10)
            r.encoding = "utf-8"
            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.select("a"):
                t = a.get_text(strip=True)
                if 8 <= len(t) <= 60 and not t.startswith("http"):
                    out.append(t)
        except Exception:
            pass
        time.sleep(0.4)
    # 去重去导航
    bad = ("股吧", "登录", "注册", "客户端", "免责声明", "关于我们", "下载")
    seen, clean = set(), []
    for t in out:
        if t in seen or any(b in t for b in bad):
            continue
        seen.add(t); clean.append(t)
    return clean


def _bili_comments(up_list, per_up_videos=2, per_video_pages=1):
    """B站财经UP最近视频热评。up_list: [(名字, mid或None)]。失败降级返回已得部分。"""
    texts, sources = [], {}
    try:
        sys.path.insert(0, HERE)
        from bili import Bili, load_sessdata
        b = Bili(load_sessdata())
    except Exception as e:
        return texts, {"_error": f"B站客户端初始化失败：{e}"}
    for name, mid in up_list:
        got = 0
        try:
            if not mid:
                users = b.search_user(name)
                mid = users[0].get("mid") if users else None
            if not mid:
                sources[name] = 0
                continue
            vids = b.list_videos(int(mid), page_size=6, max_pages=1)[:per_up_videos]
            for v in vids:
                try:
                    for c in b.comments(v["aid"], pages=per_video_pages):
                        msg = (c.get("msg") or "").strip()
                        if msg and not msg.startswith("http") and len(msg) >= 4:
                            texts.append(msg); got += 1
                except Exception:
                    continue
                time.sleep(0.6)
        except Exception:
            pass
        sources[name] = got
        time.sleep(0.8)
    return texts, sources


def classify_emotions(texts):
    """词典多标签情绪分类 + 高频热词。返回占比、计数、热词、情绪分。"""
    n = len(texts)
    bucket_hits = {k: 0 for k in EMOTION_LEX}
    word_freq = {w: 0 for w in HOT_WORDS}
    classified = 0
    for t in texts:
        low = t.lower()
        hit_any = False
        for bucket, kws in EMOTION_LEX.items():
            if any(kw.lower() in low for kw in kws):
                bucket_hits[bucket] += 1
                hit_any = True
        if hit_any:
            classified += 1
        for w in HOT_WORDS:
            if w.lower() in low:
                word_freq[w] += 1
    # 占比（相对命中情绪的评论数）
    base = max(classified, 1)
    bucket_pct = {k: round(v / base * 100, 1) for k, v in bucket_hits.items()}
    # 情绪分：贪婪桶 vs 恐惧桶
    greed = sum(bucket_hits[b] for b in GREED_BUCKETS)
    fear = sum(bucket_hits[b] for b in FEAR_BUCKETS)
    if greed + fear > 0:
        score = clamp(50 + 50 * (greed - fear) / (greed + fear))
    else:
        score = 50.0
    hot = sorted([(w, c) for w, c in word_freq.items() if c > 0],
                 key=lambda x: -x[1])[:20]
    return {"n": n, "classified": classified, "bucket_hits": bucket_hits,
            "bucket_pct": bucket_pct, "hot_words": hot,
            "greed": greed, "fear": fear, "score": score}


def fetch_retail_nlp():
    """聚合股吧 + B站财经UP评论，做情绪分类。"""
    texts = []
    src_stats = {}
    # 1) 东财股吧：大盘吧 + 几个人气吧
    guba_bars = [("上证指数吧", "zssh000001"), ("深证成指吧", "zssz399001"),
                 ("创业板吧", "zssz399006"), ("贵州茅台", "600519"),
                 ("东方财富", "300059"), ("中芯国际", "688981")]
    guba_texts = []
    for label, code in guba_bars:
        ts = _guba_titles(code, pages=1)
        guba_texts += ts
        src_stats[f"股吧·{label}"] = len(ts)
        time.sleep(0.3)
    texts += guba_texts

    # 2) B站财经UP评论区（已知 mid 直连，省一次搜索）
    ups = [("李大霄", 2137589551)]  # (财经UP主名, mid)；按需增删，mid=None 会自动按名字搜索
    bili_texts, bili_src = _bili_comments(ups, per_up_videos=2, per_video_pages=1)
    for k, v in bili_src.items():
        src_stats[f"B站·{k}"] = v
    texts += bili_texts

    res = classify_emotions(texts)
    res["src_stats"] = src_stats
    res["sample"] = texts[:40]
    res["guba_sample"] = guba_texts[:12]
    res["bili_sample"] = bili_texts[:12]
    res["ok"] = len(texts) >= 5
    if not res["ok"]:
        res["score"] = 50.0
        res["note"] = "散户样本过少，情绪分取中性"
    else:
        res["note"] = "OK"
    return res


# ==========================================================================
#   模块 4：新闻情绪（财联社电报 + 东财快讯）—— 15%（best-effort）
# ==========================================================================
NEWS_POS = ["利好", "大涨", "突破", "新高", "增持", "回购", "超预期", "复苏", "宽松", "降息",
            "降准", "刺激", "提振", "反弹", "创新高", "订单", "涨价", "扭亏", "中标", "签约"]
NEWS_NEG = ["利空", "大跌", "暴跌", "下跌", "减持", "亏损", "低于预期", "衰退", "加息", "违约",
            "退市", "处罚", "调查", "裁员", "爆雷", "跳水", "风险", "下调", "承压", "冲突"]
NEWS_POLICY = ["证监会", "央行", "国常会", "政治局", "发改委", "财政部", "政策", "国务院",
               "关税", "美联储", "监管", "降印花税"]


def _news_sina():
    """新浪 7x24 财经直播（最稳，主源）。"""
    out = []
    try:
        u = ("https://zhibo.sina.com.cn/api/zhibo/feed"
             "?page=1&page_size=40&zhibo_id=152&type=0")
        j = _get_json(u, timeout=10)
        feed = (((j or {}).get("result") or {}).get("data") or {}).get("feed") or {}
        for it in (feed.get("list") or []):
            t = (it.get("rich_text") or it.get("text") or "").strip().replace("\n", " ")
            if t:
                out.append(t[:80])
    except Exception:
        pass
    return out


def _news_eastmoney():
    """东财全球财经快讯（兜底，注意需 sortEnd 参数）。"""
    out = []
    try:
        u = ("https://np-listapi.eastmoney.com/comm/web/getFastNewsList"
             "?client=web&biz=web_724&fastColumn=102&sortEnd=&pageSize=40&req_trace=1")
        j = _get_json(u, timeout=10)
        for it in (((j or {}).get("data") or {}).get("fastNewsList") or []):
            t = (it.get("title") or it.get("summary") or "").strip()
            if t:
                out.append(t)
    except Exception:
        pass
    return out


def _news_cls():
    """财联社电报（第三源，接口偶尔改版，best-effort）。"""
    out = []
    try:
        u = ("https://www.cls.cn/nodeapi/updateTelegraphList?app=CailianpressWeb"
             "&category=&os=web&rn=40&sv=8.4.6")
        j = _get_json(u, timeout=10)
        for it in (((j or {}).get("data") or {}).get("roll_data") or []):
            t = (it.get("title") or it.get("brief") or "").strip()
            if t:
                out.append(t)
    except Exception:
        pass
    return out


def fetch_news():
    """财经快讯标题情绪 · 多源兜底：新浪7x24 → 东财快讯 → 财联社。反复跑也拿得到。"""
    titles = _news_sina()
    if len(titles) < 8:
        titles += _news_eastmoney()
    if len(titles) < 8:
        titles += _news_cls()
    # 去重保序
    seen, uniq = set(), []
    for t in titles:
        if t not in seen:
            seen.add(t); uniq.append(t)
    titles = uniq

    if not titles:
        return {"ok": False, "score": 50.0, "note": "新闻抓取失败", "titles": [],
                "pos": 0, "neg": 0, "policy": 0}

    pos = neg = policy = 0
    tagged = []
    for t in titles:
        p = sum(1 for w in NEWS_POS if w in t)
        n = sum(1 for w in NEWS_NEG if w in t)
        is_pol = any(w in t for w in NEWS_POLICY)
        tag = "利好" if p > n else ("利空" if n > p else "中性")
        pos += int(tag == "利好"); neg += int(tag == "利空"); policy += int(is_pol)
        tagged.append((t, tag, is_pol))
    # 用『相对全部标题』而非仅方向性标题算净倾向 → 小样本不会被几条打到极值（更准）
    denom = max(len(titles), 15)
    score = clamp(50 + 65 * (pos - neg) / denom)
    return {"ok": True, "score": score, "titles": tagged[:30],
            "pos": pos, "neg": neg, "policy": policy, "n": len(titles), "note": "OK"}


# ==========================================================================
#   模块 5：波动率 —— 10%（真正的恐惧是波动率，不是下跌）
# ==========================================================================
def fetch_volatility():
    """VIX + A股/港股/纳指历史波动率。波动率高=恐惧(低分)。"""
    out = {"ok": True}
    vix = yf_close("^VIX", "30d")
    vix_val = float(vix.iloc[-1]) if vix is not None and len(vix) else None
    out["vix"] = vix_val
    # 历史波动率（20/60d）
    hv = {}
    for nm, sid in (("上证", "1.000001"), ("创业板", "0.399006"), ("恒生科技", "124.HSTECH")):
        k = em_kline(sid, 70)
        closes = [c for (_d, c, _a) in k]
        hv[nm] = {"hv20": hist_vol(closes, 20), "hv60": hist_vol(closes, 60)}
    ndx = yf_close("^NDX", "80d")
    hv["纳指"] = {"hv20": hist_vol(list(ndx), 20) if ndx is not None else None,
                "hv60": hist_vol(list(ndx), 60) if ndx is not None else None}
    out["hv"] = hv
    # 评分：VIX 为主（12→贪婪90 / 30→恐惧10），叠加上证HV20
    s_vix = emap(vix_val, 32, 11) if vix_val is not None else 50.0   # 反向：低VIX=高分
    sh_hv = hv.get("上证", {}).get("hv20")
    s_hv = emap(sh_hv, 30, 8) if sh_hv is not None else 50.0
    out["score"] = clamp(0.6 * s_vix + 0.4 * s_hv)
    return out


# ==========================================================================
#   模块 6：全球风险资产联动 —— 10%
# ==========================================================================
def fetch_global_risk():
    """美元/黄金/原油/铜/美债/BTC/ETH/标普/纳指 → risk-on/off。"""
    out = {"ok": True, "assets": {}}
    tks = {"标普500": "^GSPC", "纳指100": "^NDX", "美元指数": "DX-Y.NYB",
           "黄金": "GC=F", "原油": "CL=F", "铜": "HG=F", "美债10Y": "^TNX",
           "离岸人民币": "CNH=X", "比特币": "BTC-USD", "以太坊": "ETH-USD"}
    series = {}
    for nm, tk in tks.items():
        s = yf_close(tk, "90d")
        series[nm] = s
        out["assets"][nm] = {"last": float(s.iloc[-1]) if s is not None and len(s) else None,
                             "r5": ret_pct(s, 5), "r20": ret_pct(s, 20)}
    # risk-on 得分：风险资产涨(+)、避险资产涨(-)
    def r5(nm):
        return out["assets"].get(nm, {}).get("r5")
    votes = []
    for nm, sign in (("标普500", 1), ("纳指100", 1), ("铜", 1), ("原油", 1),
                     ("比特币", 1), ("黄金", -1), ("美元指数", -1)):
        v = r5(nm)
        if v is not None:
            votes.append(clamp(50 + sign * v * 8))     # 每 1% ≈ 8 分
    # 美债收益率上行=风险偏好升（经济好）但过高压制，这里温和计入
    tnx = r5("美债10Y")
    if tnx is not None:
        votes.append(clamp(50 + tnx * 2))
    out["score"] = clamp(np.mean(votes)) if votes else 50.0
    # 币圈恐慌贪婪（alternative.me）
    try:
        j = requests.get("https://api.alternative.me/fng/?limit=1", timeout=8).json()
        out["crypto_fng"] = int(j["data"][0]["value"])
        out["crypto_fng_txt"] = j["data"][0]["value_classification"]
    except Exception:
        out["crypto_fng"] = None
    return out


def us_fear_greed():
    """自建美股恐惧贪婪（0~100）：动量/波动率/避险/垃圾债/强度。"""
    spx = yf_close("^GSPC", "200d")
    vix = yf_close("^VIX", "40d")
    tlt = yf_close("TLT", "40d")
    hyg = yf_close("HYG", "40d")
    lqd = yf_close("LQD", "40d")
    ndx = yf_close("^NDX", "80d")
    comps = {}
    # 动量：SPX vs 125日均线
    if spx is not None and len(spx) > 125:
        ma125 = spx.rolling(125).mean().iloc[-1]
        comps["动量(标普vs125MA)"] = emap((spx.iloc[-1] / ma125 - 1) * 100, -6, 6)
    # 波动率：VIX 反向
    if vix is not None and len(vix):
        comps["波动率(VIX反向)"] = emap(float(vix.iloc[-1]), 32, 11)
    # 避险需求：SPX 20日 - TLT 20日
    if spx is not None and tlt is not None:
        d = (ret_pct(spx, 20) or 0) - (ret_pct(tlt, 20) or 0)
        comps["避险需求(股-债)"] = emap(d, -8, 8)
    # 垃圾债需求：HYG 20日 - LQD 20日
    if hyg is not None and lqd is not None:
        d = (ret_pct(hyg, 20) or 0) - (ret_pct(lqd, 20) or 0)
        comps["垃圾债需求(HYG-LQD)"] = emap(d, -3, 3)
    # 强度：NDX vs 50日均线
    if ndx is not None and len(ndx) > 50:
        ma50 = ndx.rolling(50).mean().iloc[-1]
        comps["强度(纳指vs50MA)"] = emap((ndx.iloc[-1] / ma50 - 1) * 100, -5, 5)
    score = clamp(np.mean(list(comps.values()))) if comps else 50.0
    return {"score": score, "components": comps}


# ==========================================================================
#   评分标签 + 历史
# ==========================================================================
def label_of(score):
    """0~100 → (emoji, 中文, 英文, 星级, 建议基调)。"""
    s = score
    if s < 20:
        return ("🧊", "极度恐惧 / 绝望", "Extreme Fear", "★☆☆☆☆",
                "别人恐惧我贪婪——历史底部区，分批建仓的黄金窗口。")
    if s < 40:
        return ("😨", "恐惧 / 悲观", "Fear", "★★☆☆☆",
                "情绪偏冷，子弹充足。可逢低分批，不必追杀跌。")
    if s < 55:
        return ("😐", "中性偏冷", "Neutral", "★★★☆☆",
                "多空胶着，按纪律执行既定计划，不急于加减。")
    if s < 70:
        return ("😊", "乐观 / 偏热", "Greed", "★★★★☆",
                "人气回暖但未失控。持股为主，开始留意杠杆是否加速。")
    if s < 85:
        return ("🤑", "贪婪 / 亢奋", "High Greed", "★★★★★",
                "⚠️ 人声鼎沸区。这正是你过去没减仓的位置——开始分批止盈、降杠杆。")
    return ("🔥", "极度亢奋 / 泡沫", "Extreme Greed", "★★★★★",
            "🚨 全民狂欢、傻钱接盘。清仓级警报——大幅减仓、锁定利润、严禁加杠杆。")


def load_history():
    try:
        with open(HISTORY_PATH, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, list) else []
    except Exception:
        return []


def save_history(entry):
    hist = load_history()
    today = entry["date"]
    hist = [h for h in hist if h.get("date") != today]   # 同日覆盖
    hist.append(entry)
    hist = sorted(hist, key=lambda h: h.get("date", ""))[-400:]
    try:
        with open(HISTORY_PATH, "w", encoding="utf-8") as f:
            json.dump(hist, f, ensure_ascii=False, indent=1)
    except Exception as e:
        print(f"   ⚠️ 历史写入失败：{e}")
    return hist


# ==========================================================================
#   AI 解读（DeepSeek；失败→规则文本兜底）
# ==========================================================================
def _deepseek_key():
    k = os.environ.get("DEEPSEEK_API_KEY")
    if k:
        return k
    for p in (os.path.join(HERE, "keys.env"),):
        if os.path.exists(p):
            for line in open(p, encoding="utf-8"):
                if line.strip().startswith("DEEPSEEK_API_KEY"):
                    return line.split("=", 1)[1].strip().strip('"').strip("'")
    return None


def ai_interpret(report):
    """把全部因子读数交给 DeepSeek 写成机构级中文解读；失败用规则文本。"""
    facts = _facts_block(report)
    key = _deepseek_key()
    if key and requests is not None:
        try:
            sys_p = ("你是顶级对冲基金的市场情绪策略师，信奉『别人贪婪我恐惧』。"
                     "根据给定的量化情绪因子读数，写一段150-260字的中文解读，"
                     "点明：当前贪婪/恐惧程度、杠杆资金动向、散户情绪、风险信号，"
                     "并给出纪律性操作基调（该减仓还是可布局）。语气冷静、专业、直接，"
                     "不要罗列数字清单，要像基金晨会纪要。不要免责声明。")
            r = requests.post("https://api.deepseek.com/chat/completions",
                              headers={"Authorization": f"Bearer {key}",
                                       "Content-Type": "application/json"},
                              json={"model": "deepseek-chat",
                                    "messages": [{"role": "system", "content": sys_p},
                                                 {"role": "user", "content": facts}],
                                    "temperature": 0.7, "max_tokens": 600},
                              timeout=45)
            if r.status_code == 200:
                txt = r.json()["choices"][0]["message"]["content"].strip()
                if txt:
                    return txt, "DeepSeek"
        except Exception:
            pass
    return _rule_interpret(report), "规则引擎"


def _facts_block(report):
    c = report["composite"]
    lev = report["leverage"]; liq = report["liquidity"]; ret = report["retail"]
    nws = report["news"]; vol = report["volatility"]; glb = report["global"]
    brd = report.get("breadth", {})
    lines = [f"综合情绪指数：{c['score']:.0f}/100（{c['label_cn']}）"]
    if lev.get("ok"):
        lines.append(f"两融余额：{lev['rzrq_now']/1e8:.0f}亿，较昨日{'+' if lev['rzrq_chg']>=0 else ''}{lev['rzrq_chg']/1e8:.1f}亿；"
                     f"占流通市值{lev['zb']:.2f}%（历史分位{_p(lev['zb_pctile'])}）；"
                     f"融资净买入今日{lev['rzjme']/1e8:+.0f}亿、5日{lev['rzjme5']/1e8:+.0f}亿、10日{lev['rzjme10']/1e8:+.0f}亿；"
                     f"两融余额历史分位{_p(lev['pctile'])}、Z={_z(lev['zscore'])}。")
    if liq.get("ok"):
        lines.append(f"两市成交额{liq['total_wanyi']:.2f}万亿（历史分位{_p(liq['pctile'])}）；{liq.get('streak','')}。")
    if brd:
        lines.append(f"涨停{brd.get('zt')}家/跌停{brd.get('dt')}家；主要指数站上20日线比例{_p(brd.get('above20_ratio'))}；"
                     f"科技vs老登5日动量差{_f(brd.get('rotation'))}%（正=科技强/进攻，负=红利强/避险）。")
    if ret.get("ok"):
        top = "、".join(f"{w}×{n}" for w, n in ret.get("hot_words", [])[:6])
        bp = ret.get("bucket_pct", {})
        lines.append(f"散户NLP（{ret['n']}条评论）：FOMO追高{bp.get('FOMO追高',0)}%、亢奋看多{bp.get('亢奋看多',0)}%、"
                     f"恐慌割肉{bp.get('恐慌割肉',0)}%、骂市场{bp.get('骂市场抱怨',0)}%；高频词：{top}。")
    if nws.get("ok"):
        lines.append(f"新闻情绪：利好{nws['pos']}条/利空{nws['neg']}条/政策{nws['policy']}条。")
    if vol.get("vix") is not None:
        lines.append(f"波动率：VIX={vol['vix']:.1f}；上证HV20={_f(vol['hv'].get('上证',{}).get('hv20'))}%。")
    if glb.get("score") is not None:
        lines.append(f"全球风险偏好分{glb['score']:.0f}/100；币圈恐慌贪婪{glb.get('crypto_fng')}（{glb.get('crypto_fng_txt','')}）。")
    return "\n".join(lines)


def _rule_interpret(report):
    c = report["composite"]
    lev = report["leverage"]; liq = report["liquidity"]; ret = report["retail"]
    parts = [f"今日市场情绪评分 {c['score']:.0f}（{c['label_en']} / {c['label_cn']}）。"]
    if lev.get("ok"):
        trend = "持续加杠杆" if (lev.get("rzjme5") or 0) > 0 else "融资盘净流出、去杠杆"
        parts.append(f"两融余额{lev['rzrq_now']/1e8:.0f}亿、占流通市值{lev['zb']:.2f}%"
                     f"（历史分位{_p(lev['zb_pctile'])}），近5日{trend}。")
    if liq.get("ok"):
        parts.append(f"两市成交{liq['total_wanyi']:.2f}万亿（分位{_p(liq['pctile'])}），{liq.get('streak','')}。")
    if ret.get("ok"):
        parts.append(f"散户评论中贪婪信号{ret.get('greed',0)}次、恐惧信号{ret.get('fear',0)}次。")
    parts.append(c["advice"])
    return "".join(parts)


def _p(x):
    return f"{x:.0f}%" if isinstance(x, (int, float)) else "—"


def _z(x):
    return f"{x:+.2f}" if isinstance(x, (int, float)) else "—"


def _f(x):
    return f"{x:+.2f}" if isinstance(x, (int, float)) else "—"


# ==========================================================================
#   总装：跑全部模块 → 综合评分 → 分市场仪表盘 → AI解读
# ==========================================================================
def build_sentiment_report(verbose=True, progress=None):
    """progress: 可选回调 progress(pct:int, label:str)，给 GUI 显示扫描进度。"""
    def log(m):
        if verbose:
            print(m)

    def prog(p, label):
        log(label)
        if progress:
            try:
                progress(int(p), label)
            except Exception:
                pass

    log("=" * 70)
    log("🌡️  PETER 市场情绪引擎 · AI Market Emotion Index")
    log("=" * 70)

    prog(4, "◈ 扫描两融杠杆资金")
    leverage = fetch_margin()
    prog(18, "◈ 拉取全市场成交量能")
    liquidity = fetch_liquidity()
    # 换手率代理（需两融流通市值）
    try:
        if liquidity.get("ok") and leverage.get("ok") and leverage.get("ltsz"):
            liquidity["turnover_rate"] = liquidity["total_wanyi"] * 1e12 / leverage["ltsz"] * 100
    except Exception:
        pass
    prog(30, "◈ 统计涨跌停 · 市场广度 · 板块轮动")
    breadth = fetch_breadth()
    prog(48, "◈ 爬取散户评论(股吧+B站) · NLP情绪分类")
    retail = fetch_retail_nlp()
    prog(66, "◈ 抓取财经快讯 · 结构化分类")
    news = fetch_news()
    prog(76, "◈ 计算波动率 · VIX")
    volatility = fetch_volatility()
    prog(86, "◈ 全球风险资产联动")
    glob = fetch_global_risk()
    prog(90, "◈ 自建美股恐惧贪婪")
    usfg = us_fear_greed()

    # —— 综合评分（Peter 权重）——
    subs = {"leverage": leverage.get("score", 50), "liquidity": liquidity.get("score", 50),
            "retail": retail.get("score", 50), "news": news.get("score", 50),
            "vol": volatility.get("score", 50), "global": glob.get("score", 50)}
    total_w = sum(WEIGHTS.values())
    composite = sum(subs[k] * WEIGHTS[k] for k in WEIGHTS) / total_w
    emoji, cn, en, stars, advice = label_of(composite)

    # —— 分市场仪表盘 ——
    arenas = _arena_dials(breadth, volatility, glob, usfg, leverage, liquidity, retail)

    report = {
        "date": _dt.date.today().strftime("%Y-%m-%d"),
        "ts": _dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "leverage": leverage, "liquidity": liquidity, "breadth": breadth,
        "retail": retail, "news": news, "volatility": volatility,
        "global": glob, "us_fg": usfg,
        "composite": {"score": composite, "emoji": emoji, "label_cn": cn,
                      "label_en": en, "stars": stars, "advice": advice,
                      "subs": subs, "weights": WEIGHTS},
        "arenas": arenas,
    }
    # AI 解读
    prog(94, "◈ DeepSeek 生成机构级解读")
    text, engine = ai_interpret(report)
    report["ai_text"] = text
    report["ai_engine"] = engine

    # 历史
    hist_entry = {"date": report["date"], "score": round(composite, 1),
                  **{k: round(v, 1) for k, v in subs.items()}}
    report["history"] = save_history(hist_entry)
    prog(100, "✓ 情绪扫描完成")

    if verbose:
        _print_report(report)
    return report


def _arena_dials(breadth, volatility, glob, usfg, leverage, liquidity, retail):
    """六大战场情绪仪表盘：全球美股/A股/科技/老登/港股/币圈。"""
    a = {}
    # A股：杠杆+成交+散户+涨停 融合
    a_score = np.mean([leverage.get("score", 50), liquidity.get("score", 50),
                       retail.get("score", 50), breadth.get("limit_score", 50)])
    a["A股大盘"] = clamp(a_score)
    # 美股：自建F&G
    a["全球·美股"] = clamp(usfg.get("score", 50))
    # 科技 vs 老登：用轮动 + 各自动量映射
    rot = breadth.get("rotation")
    tech = clamp(50 + (breadth.get("tech_mom5") or 0) * 5)
    old = clamp(50 + (breadth.get("old_mom5") or 0) * 5)
    a["科技板块"] = tech
    a["老登/红利"] = old
    # 港股：恒生+恒生科技位置
    hk_pos = breadth.get("idx_pos", {})
    hk_votes = []
    for nm in ("恒生指数", "恒生科技"):
        p = hk_pos.get(nm)
        if p:
            hk_votes.append(60 if p["vs20"] else 40)
            hk_votes.append(clamp(50 + p["off_high"] * 2))
    a["港股"] = clamp(np.mean(hk_votes)) if hk_votes else 50.0
    # 币圈
    a["币圈"] = clamp(glob.get("crypto_fng")) if glob.get("crypto_fng") is not None else 50.0
    return a


def _print_report(r):
    c = r["composite"]
    print("\n" + "=" * 70)
    print(f"  {c['emoji']}  AI 市场情绪指数：{c['score']:.0f} / 100   {c['stars']}")
    print(f"      {c['label_cn']}（{c['label_en']}）")
    print("=" * 70)
    print("  分项得分（权重）：")
    names = {"leverage": "杠杆两融", "liquidity": "成交热度", "retail": "散户NLP",
             "news": "新闻情绪", "vol": "波动率", "global": "全球风险"}
    for k, w in c["weights"].items():
        print(f"    {names[k]:8s} {c['subs'][k]:5.0f}   ×{w}%")
    print("\n  六大战场：")
    for k, v in r["arenas"].items():
        bar = "█" * int(v / 5)
        print(f"    {k:10s} {v:5.0f}  {bar}")
    print("\n  🤖 AI 解读（" + r["ai_engine"] + "）：")
    print("  " + r["ai_text"].replace("\n", "\n  "))
    print("\n  🎯 纪律建议：" + c["advice"])
    print("=" * 70)


# ==========================================================================
#   Excel 落盘：独立 Market_Sentiment.xlsx（绝不并进 ai final.py 总看板）
# ==========================================================================
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.drawing.image import Image as XLImage
    _HAS_XLSX = True
except Exception:
    _HAS_XLSX = False

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    matplotlib.rcParams["font.sans-serif"] = ["Arial Unicode MS", "Heiti TC", "STHeiti", "sans-serif"]
    matplotlib.rcParams["axes.unicode_minus"] = False
    _HAS_CHART = True
except Exception:
    _HAS_CHART = False

# —— 调色板（情绪主题：贪婪=红/危险，恐惧=绿/机会）——
C_TITLE = PatternFill("solid", fgColor="1A2332") if _HAS_XLSX else None
C_HDR = PatternFill("solid", fgColor="2E4057") if _HAS_XLSX else None
C_SUB = PatternFill("solid", fgColor="DDE3EA") if _HAS_XLSX else None
C_FEAR = PatternFill("solid", fgColor="C8E6C9") if _HAS_XLSX else None      # 绿=恐惧/机会
C_GREED = PatternFill("solid", fgColor="FFCDD2") if _HAS_XLSX else None     # 红=贪婪/危险
C_WARN = PatternFill("solid", fgColor="FFF176") if _HAS_XLSX else None
C_NEUTRAL = PatternFill("solid", fgColor="ECEFF1") if _HAS_XLSX else None
if _HAS_XLSX:
    _thin = Side(style="thin", color="B0B7C0")
    BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
    CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _color_for(score):
    """按情绪分给单元格底色：越贪婪越红，越恐惧越绿。"""
    if score is None:
        return C_NEUTRAL
    if score >= 75:
        return C_GREED
    if score >= 60:
        return PatternFill("solid", fgColor="FFE0B2")   # 橙=偏热
    if score < 25:
        return PatternFill("solid", fgColor="A5D6A7")   # 深绿=极度恐惧
    if score < 45:
        return C_FEAR
    return C_NEUTRAL


def _widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _title(ws, cell_range, text, size=15, fill=None, fg="FFFFFF", h=34):
    ws.merge_cells(cell_range)
    c = ws[cell_range.split(":")[0]]
    c.value = text
    c.font = Font(bold=True, size=size, color=fg)
    c.fill = fill or C_TITLE
    c.alignment = CEN
    ws.row_dimensions[int(''.join(filter(str.isdigit, cell_range.split(":")[0])))].height = h


def _fmt_yi(x):
    """元 → 亿元 字符串。"""
    try:
        return f"{x/1e8:,.1f} 亿"
    except Exception:
        return "—"


def _pf(x, suffix="", nd=1):
    try:
        return f"{float(x):.{nd}f}{suffix}"
    except Exception:
        return "—"


# ---------------- 图表 ----------------
def _chart_gauge(score, label_cn, path):
    """半环恐惧贪婪仪表盘。"""
    if not _HAS_CHART:
        return None
    try:
        import numpy as _np
        fig, ax = plt.subplots(figsize=(4.4, 2.5), subplot_kw={"aspect": "equal"})
        zones = [(0, 25, "#2E7D32", "极度恐惧"), (25, 45, "#81C784", "恐惧"),
                 (45, 55, "#BDBDBD", "中性"), (55, 75, "#FF9800", "贪婪"),
                 (75, 100, "#C62828", "极度贪婪")]
        for lo, hi, col, _lab in zones:
            th = _np.linspace(_np.pi * (1 - lo / 100), _np.pi * (1 - hi / 100), 40)
            ax.plot(_np.cos(th), _np.sin(th), lw=22, color=col, solid_capstyle="butt")
        ang = _np.pi * (1 - score / 100)
        ax.plot([0, 0.72 * _np.cos(ang)], [0, 0.72 * _np.sin(ang)], lw=3.5, color="#1A2332")
        ax.plot(0, 0, "o", ms=11, color="#1A2332")
        ax.text(0, -0.28, f"{score:.0f}", ha="center", va="center", fontsize=34,
                fontweight="bold", color="#1A2332")
        ax.text(0, -0.52, label_cn, ha="center", va="center", fontsize=13, color="#555")
        ax.set_xlim(-1.2, 1.2); ax.set_ylim(-0.6, 1.15); ax.axis("off")
        fig.tight_layout(pad=0.1)
        fig.savefig(path, dpi=110, transparent=True); plt.close(fig)
        return path
    except Exception:
        return None


def _chart_barh(pairs, path, title="", color="#2E4057", unit=""):
    """横向条形图（热词/情绪桶）。pairs=[(label,val),...]"""
    if not _HAS_CHART or not pairs:
        return None
    try:
        pairs = list(pairs)[::-1]
        labels = [p[0] for p in pairs]; vals = [p[1] for p in pairs]
        fig, ax = plt.subplots(figsize=(4.8, max(2.2, len(pairs) * 0.32)))
        bars = ax.barh(labels, vals, color=color)
        for b, v in zip(bars, vals):
            ax.text(b.get_width(), b.get_y() + b.get_height() / 2, f" {v:g}{unit}",
                    va="center", fontsize=9, color="#333")
        ax.set_title(title, fontsize=12, color="#1A2332")
        ax.tick_params(labelsize=9); ax.spines[["top", "right"]].set_visible(False)
        fig.tight_layout(); fig.savefig(path, dpi=120, transparent=True); plt.close(fig)
        return path
    except Exception:
        return None


def _chart_history(history, path):
    """情绪指数历史趋势 + 贪婪/恐惧背景带。"""
    if not _HAS_CHART or not history or len(history) < 2:
        return None
    try:
        xs = [h.get("date", "")[5:] for h in history][-60:]
        ys = [h.get("score", 50) for h in history][-60:]
        fig, ax = plt.subplots(figsize=(9.2, 3.2))
        ax.axhspan(75, 100, color="#C62828", alpha=0.10)
        ax.axhspan(55, 75, color="#FF9800", alpha=0.08)
        ax.axhspan(45, 55, color="#BDBDBD", alpha=0.10)
        ax.axhspan(25, 45, color="#81C784", alpha=0.10)
        ax.axhspan(0, 25, color="#2E7D32", alpha=0.12)
        ax.plot(range(len(ys)), ys, "-o", color="#1A2332", ms=3, lw=1.6)
        ax.set_xticks(range(0, len(xs), max(1, len(xs) // 12)))
        ax.set_xticklabels([xs[i] for i in range(0, len(xs), max(1, len(xs) // 12))],
                           rotation=45, fontsize=8, ha="right")
        ax.set_ylim(0, 100); ax.set_ylabel("情绪指数", fontsize=10)
        ax.set_title("AI 市场情绪指数 · 历史趋势（红=贪婪危险 / 绿=恐惧机会）", fontsize=12)
        ax.spines[["top", "right"]].set_visible(False)
        fig.tight_layout(); fig.savefig(path, dpi=120, transparent=True); plt.close(fig)
        return path
    except Exception:
        return None


# ---------------- 各 Sheet ----------------
def _png_size(path):
    """读 PNG 宽高（像素），依赖无关（直接解析 IHDR）。失败返回 (None, None)。"""
    try:
        with open(path, "rb") as f:
            head = f.read(24)
        if head[:8] == b"\x89PNG\r\n\x1a\n":
            import struct
            w, h = struct.unpack(">II", head[16:24])
            return int(w), int(h)
    except Exception:
        pass
    return None, None


def _place_image(ws, path, row, col_letter="A", pad_rows=2):
    """把图片放在 (col,row)，按其真实像素高度换算占用行数，返回图片下方第一个空行。
    这样后续文字/图片绝不会被图片压住（Excel 图片会跨很多格）。"""
    if not path or not os.path.exists(path):
        return row
    try:
        img = XLImage(path)
        img.anchor = f"{col_letter}{row}"
        ws.add_image(img)
        _w, h = _png_size(path)
        h = h or getattr(img, "height", None) or 300
        return row + int(math.ceil(h / 20.0)) + pad_rows   # 每行≈20px
    except Exception:
        return row + 1


def _sheet_summary(wb, r, chart_dir):
    c = r["composite"]
    ws = wb.active
    ws.title = "🌡️ 情绪总览"
    ws.sheet_view.showGridLines = False
    _widths(ws, [22, 15, 15, 16, 34])
    names = {"leverage": "杠杆·两融", "liquidity": "成交热度", "retail": "散户NLP",
             "news": "新闻情绪", "vol": "波动率", "global": "全球风险"}

    _title(ws, "A1:E1", f"🌡️ AI 市场情绪指数 · {r['date']}", size=17, h=30)
    _title(ws, "A2:E2", "别人贪婪我恐惧 · 别人恐惧我贪婪", size=11, fill=C_HDR, h=22)
    _title(ws, "A3:E3", f"{c['emoji']}  {c['score']:.0f} / 100   {c['stars']}   "
                        f"{c['label_cn']}（{c['label_en']}）",
           size=15, fill=PatternFill("solid", fgColor=_hex_for(c['score'])), fg="1A2332", h=34)

    # 仪表盘：独占一段（下面所有内容按图片真实高度顺延，绝不重叠）
    rr = 4
    if chart_dir:
        g = _chart_gauge(c["score"], c["label_cn"], os.path.join(chart_dir, "gauge.png"))
        rr = _place_image(ws, g, 4, "A", pad_rows=1)

    # 六大模块得分（表格，位于仪表盘下方）
    _title(ws, f"A{rr}:E{rr}", "📊 六大模块得分（Peter 权重体系）", size=12, fill=C_HDR, h=24)
    rr += 1
    for c1, c2, c3 in (("模块", "情绪分", "权重"),):
        ws.cell(row=rr, column=1, value=c1); ws.cell(row=rr, column=2, value=c2)
        ws.cell(row=rr, column=4, value=c3)
        for cc in (1, 2, 4):
            ws.cell(row=rr, column=cc).font = Font(bold=True)
            ws.cell(row=rr, column=cc).fill = C_SUB
            ws.cell(row=rr, column=cc).alignment = CEN
    rr += 1
    for k, w in c["weights"].items():
        ws.cell(row=rr, column=1, value=names[k]).alignment = LEFT
        sc = c["subs"][k]
        cell = ws.cell(row=rr, column=2, value=round(sc))
        cell.alignment = CEN; cell.fill = _color_for(sc); cell.border = BORDER
        ws.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=5)
        ws.cell(row=rr, column=4, value=f"权重 {w}%").alignment = LEFT
        rr += 1

    # 六大战场情绪
    rr += 1
    _title(ws, f"A{rr}:E{rr}", "🎯 六大战场情绪（全球/A股/科技/老登/港股/币圈）",
           size=12, fill=C_HDR, h=24)
    rr += 1
    for arena, sc in r["arenas"].items():
        ws.cell(row=rr, column=1, value=arena).alignment = LEFT
        cell = ws.cell(row=rr, column=2, value=round(sc))
        cell.alignment = CEN; cell.fill = _color_for(sc); cell.border = BORDER
        emj, lab, _e, _s, _a = label_of(sc)
        ws.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=5)
        ws.cell(row=rr, column=4, value=f"{emj} {lab}").alignment = LEFT
        rr += 1

    # AI 解读
    rr += 1
    _title(ws, f"A{rr}:E{rr}", f"🤖 AI 情绪解读（{r.get('ai_engine','')}）",
           size=13, fill=C_HDR, h=26)
    rr += 1
    ws.merge_cells(f"A{rr}:E{rr}")
    cell = ws.cell(row=rr, column=1, value=r.get("ai_text", ""))
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    cell.font = Font(size=12)
    ws.row_dimensions[rr].height = 200

    # Peter 专属纪律
    rr += 1
    _title(ws, f"A{rr}:E{rr}", "🎯 纪律建议（针对你『人声鼎沸时没减仓』的痛点）",
           size=13, fill=PatternFill("solid", fgColor="8B0000"), h=26)
    rr += 1
    ws.merge_cells(f"A{rr}:E{rr}")
    cell = ws.cell(row=rr, column=1, value=_discipline_text(c))
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    cell.font = Font(size=12, bold=True, color="8B0000")
    ws.row_dimensions[rr].height = 100


def _hex_for(score):
    if score is None:
        return "ECEFF1"
    if score >= 75:
        return "EF9A9A"
    if score >= 60:
        return "FFCC80"
    if score < 25:
        return "A5D6A7"
    if score < 45:
        return "C8E6C9"
    return "ECEFF1"


def _discipline_text(c):
    s = c["score"]
    base = c["advice"]
    if s >= 75:
        return ("🚨 " + base + "\n执行清单：① 分批止盈涨幅最大/换手最高的品种；② 融资/杠杆一律不加，"
                "有则降低；③ 设好移动止盈线，别再『赚了不舍得走』；④ 留出现金子弹，等情绪回落。")
    if s >= 60:
        return ("⚠️ " + base + "\n执行清单：① 不追高、不加杠杆；② 检查最贪婪的持仓，先减一部分锁利；"
                "③ 盯紧两融是否加速——加速见顶信号出现就动手。")
    if s < 25:
        return ("🟢 " + base + "\n执行清单：① 别割在最恐慌处；② 按计划分批买入优质错杀品种；"
                "③ 保持纪律，恐惧是买方的朋友。")
    if s < 45:
        return ("🟢 " + base + "\n执行清单：① 情绪偏冷，可逢低分批；② 保留子弹，不必一次打满。")
    return ("😐 " + base + "\n执行清单：① 按既定计划执行，不因短期波动乱动；② 等情绪走向极端再做大动作。")


def _sheet_leverage(wb, r):
    lev = r["leverage"]
    ws = wb.create_sheet("⚙️ 杠杆·两融")
    ws.sheet_view.showGridLines = False
    _widths(ws, [26, 22, 46])
    _title(ws, "A1:C1", "⚙️ 杠杆资金 · 融资融券（权重最高 25% —— 大顶部一定有人疯狂加杠杆）",
           size=14, h=32)
    if not lev.get("ok"):
        ws["A3"] = lev.get("note", "两融数据抓取失败")
        return
    rows = [
        ("统计日期", lev.get("date", "—"), ""),
        ("两融余额（今日）", _fmt_yi(lev["rzrq_now"]), f"较昨日 {'+' if lev['rzrq_chg']>=0 else ''}{lev['rzrq_chg']/1e8:.1f} 亿"),
        ("两融余额（昨日）", _fmt_yi(lev["rzrq_prev"]), ""),
        ("融资余额（今日）", _fmt_yi(lev["rzye_now"]), f"较昨日 {'+' if lev['rzye_chg']>=0 else ''}{lev['rzye_chg']/1e8:.1f} 亿"),
        ("融券余额", _fmt_yi(lev["rqye"]), "（融券=看空力量，通常远小于融资）"),
        ("——变化率——", "", ""),
        ("近5日两融变化率", _pf(lev.get("chg5"), "%"), _trend_word(lev.get("chg5"))),
        ("近20日两融变化率", _pf(lev.get("chg20"), "%"), _trend_word(lev.get("chg20"))),
        ("近60日两融变化率", _pf(lev.get("chg60"), "%"), _trend_word(lev.get("chg60"))),
        ("——历史极值——", "", ""),
        ("两融余额 历史分位", _pf(lev.get("pctile"), "%", 0), "越高=杠杆越满=越贪婪"),
        ("两融余额 Z-score", _pf(lev.get("zscore"), "", 2), "|Z|>2 即历史极值区"),
        ("融资余额/流通市值", _pf(lev.get("zb"), "%", 2), f"历史分位 {_pf(lev.get('zb_pctile'),'%',0)}"),
        ("——资金动向——", "", ""),
        ("融资买入额（今日）", _fmt_yi(lev["rzmre"]), ""),
        ("融资偿还额（今日）", _fmt_yi(lev["rzche"]), ""),
        ("融资净买入（今日）", _fmt_yi(lev["rzjme"]), _flow_word(lev.get("rzjme"))),
        ("融资净买入（近5日）", _fmt_yi(lev["rzjme5"]), _flow_word(lev.get("rzjme5"))),
        ("融资净买入（近10日）", _fmt_yi(lev["rzjme10"]), _flow_word(lev.get("rzjme10"))),
    ]
    _title(ws, "A2:C2", f"杠杆情绪分：{lev.get('score',50):.0f}/100", size=12,
           fill=_color_for(lev.get('score')), fg="1A2332", h=24)
    rr = 3
    for a, b, cc in rows:
        _kv_row(ws, rr, a, b, cc)
        rr += 1
    _note(ws, rr + 1, _module_read("leverage", r), span=3)


def _sheet_liquidity(wb, r):
    liq = r["liquidity"]
    ws = wb.create_sheet("🌊 成交热度")
    ws.sheet_view.showGridLines = False
    _widths(ws, [26, 22, 46])
    _title(ws, "A1:C1", "🌊 市场成交热度 · 量能（权重 20% —— 天量见天价，冰点出黄金坑）", size=14, h=34)
    if not liq.get("ok"):
        ws["A3"] = liq.get("note", "成交数据抓取失败")
        return
    _title(ws, "A2:C2", f"成交热度分：{liq.get('score',50):.0f}/100", size=12,
           fill=_color_for(liq.get('score')), fg="1A2332", h=24)
    rows = [
        ("两市总成交额", f"{liq['total_wanyi']:.2f} 万亿", _amt_word(liq['total_wanyi'])),
        ("　沪市成交", f"{liq.get('sh_wanyi',0):.2f} 万亿", ""),
        ("　深市成交", f"{liq.get('sz_wanyi',0):.2f} 万亿", ""),
        ("成交额 历史分位（近1年）", _pf(liq.get("pctile"), "%", 0), "越高=越亢奋/越接近天量"),
        ("换手率（成交额/流通市值）", _pf(liq.get("turnover_rate"), "%", 2), "活跃度代理"),
        ("量能形态", liq.get("streak", "—"), "连续放量=情绪升温 / 连续缩量=退潮"),
    ]
    rr = 3
    for a, b, cc in rows:
        _kv_row(ws, rr, a, b, cc)
        rr += 1
    _note(ws, rr + 1, _module_read("liquidity", r), span=3)


def _sheet_retail(wb, r, chart_dir):
    ret = r["retail"]
    ws = wb.create_sheet("💬 散户NLP")
    ws.sheet_view.showGridLines = False
    _widths(ws, [20, 12, 44, 20])
    _title(ws, "A1:D1", "💬 散户评论情绪 NLP（权重 20% —— 股吧+B站财经UP评论区）", size=14, h=34)
    if not ret.get("ok"):
        ws["A3"] = ret.get("note", "散户样本不足")
    _title(ws, "A2:D2",
           f"散户情绪分：{ret.get('score',50):.0f}/100   "
           f"样本 {ret.get('n',0)} 条（命中情绪 {ret.get('classified',0)} 条）"
           f"｜贪婪信号 {ret.get('greed',0)} vs 恐惧信号 {ret.get('fear',0)}",
           size=12, fill=_color_for(ret.get('score')), fg="1A2332", h=24)

    # 情绪分类表（左=分类 中=占比 右=方向）
    _title(ws, "A3:D3", "🧠 情绪分类占比（多标签，散户是反向指标）", size=12, fill=C_HDR, h=24)
    rr = 4
    for bucket, pct in sorted(ret.get("bucket_pct", {}).items(), key=lambda x: -x[1]):
        ws.cell(row=rr, column=1, value=bucket).alignment = LEFT
        cell = ws.cell(row=rr, column=2, value=f"{pct}%"); cell.alignment = CEN
        cell.fill = C_GREED if bucket in GREED_BUCKETS else C_FEAR
        cell.border = BORDER
        ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
        ws.cell(row=rr, column=3, value=("🔴 贪婪侧" if bucket in GREED_BUCKETS else "🟢 恐惧侧")).alignment = LEFT
        rr += 1

    # 高频热词图：整幅放在表格下方（按真实高度顺延，不压后续文字）
    rr += 1
    if chart_dir:
        _title(ws, f"A{rr}:D{rr}", "🔥 散户高频热词", size=12, fill=C_HDR, h=22)
        rr += 1
        hp = _chart_barh(ret.get("hot_words", [])[:15],
                         os.path.join(chart_dir, "hotwords.png"),
                         title="散户高频热词", color="#C62828")
        rr = _place_image(ws, hp, rr, "A", pad_rows=1)

    # 来源统计
    src = ret.get("src_stats", {})
    sc_row = rr
    _title(ws, f"A{sc_row}:D{sc_row}", "📡 抓取来源（条数）", size=12, fill=C_HDR, h=22)
    sc_row += 1
    for k, v in src.items():
        ws.cell(row=sc_row, column=1, value=k).alignment = LEFT
        ws.cell(row=sc_row, column=2, value=v).alignment = CEN
        note = "未抓到/风控" if not v else ""
        ws.cell(row=sc_row, column=3, value=note).alignment = LEFT
        sc_row += 1

    # 样本评论
    sc_row += 1
    ws.cell(row=sc_row, column=1, value="🗣️ 样本评论（节选）").font = Font(bold=True, size=12)
    sc_row += 1
    for t in (ret.get("guba_sample", []) + ret.get("bili_sample", []))[:24]:
        ws.merge_cells(start_row=sc_row, start_column=1, end_row=sc_row, end_column=4)
        cell = ws.cell(row=sc_row, column=1, value="· " + t)
        cell.alignment = LEFT; cell.font = Font(size=10, color="444444")
        sc_row += 1


def _sheet_news(wb, r):
    nws = r["news"]
    ws = wb.create_sheet("📰 新闻情绪")
    ws.sheet_view.showGridLines = False
    _widths(ws, [70, 12, 10])
    _title(ws, "A1:C1", "📰 新闻情绪（权重 15% —— 财联社电报 / 东财快讯 结构化分类）", size=14, h=34)
    if not nws.get("ok"):
        ws["A3"] = nws.get("note", "新闻抓取失败")
        return
    _title(ws, "A2:C2",
           f"新闻情绪分：{nws.get('score',50):.0f}/100   "
           f"利好 {nws.get('pos',0)} / 利空 {nws.get('neg',0)} / 政策 {nws.get('policy',0)}（共 {nws.get('n',0)} 条）",
           size=12, fill=_color_for(nws.get('score')), fg="1A2332", h=24)
    rr = _note(ws, 3, _module_read("news", r), span=3)
    for col, h in enumerate(["标题", "情绪", "政策"], 1):
        c = ws.cell(row=rr, column=col, value=h)
        c.font = Font(bold=True, color="FFFFFF"); c.fill = C_HDR; c.border = BORDER; c.alignment = CEN
    rr += 1
    for t, tag, is_pol in nws.get("titles", []):
        ws.cell(row=rr, column=1, value=t).alignment = LEFT
        cell = ws.cell(row=rr, column=2, value=tag); cell.alignment = CEN
        cell.fill = C_GREED if tag == "利好" else (C_FEAR if tag == "利空" else C_NEUTRAL)
        ws.cell(row=rr, column=3, value="🏛️" if is_pol else "").alignment = CEN
        for col in range(1, 4):
            ws.cell(row=rr, column=col).border = BORDER
        rr += 1


def _sheet_global(wb, r):
    glb = r["global"]; vol = r["volatility"]; usfg = r["us_fg"]
    ws = wb.create_sheet("🌍 全球风险")
    ws.sheet_view.showGridLines = False
    _widths(ws, [16, 12, 11, 11, 32])
    _title(ws, "A1:E1", "🌍 全球风险资产联动 ＋ 波动率（权重合计 20%）", size=14, h=32)
    _title(ws, "A2:E2",
           f"全球风险偏好分 {glb.get('score',50):.0f}/100　｜　币圈恐惧贪婪 "
           f"{glb.get('crypto_fng','—')}（{glb.get('crypto_fng_txt','')}）",
           size=12, fill=_color_for(glb.get('score')), fg="1A2332", h=24)

    # 全球风险资产表（每个都有解读）
    rr = _section(ws, 3, "🌐 全球主要风险 / 避险资产")
    rows = []
    for nm, d in glb.get("assets", {}).items():
        rd = _asset_read(nm, d)
        fill = C_GREED if rd.startswith("🔴") else (C_FEAR if rd.startswith("🟢") else None)
        rows.append([nm, _pf(d.get("last"), "", 2), _pf(d.get("r5"), "%"),
                     _pf(d.get("r20"), "%"), (rd, fill)])
    rr = _table(ws, rr, ["资产", "最新", "5日%", "20日%", "解读(risk-on/off)"], rows)
    rr = _note(ws, rr, _module_read("global", r))
    rr += 1

    # 波动率表
    rr = _section(ws, rr, "🫨 波动率（真正的恐惧是波动率，不是下跌）")
    vrows = [["VIX 美股恐慌指数", _pf(vol.get("vix"), "", 1), "—",
              (_hv_word(vol.get("vix")) if isinstance(vol.get("vix"), (int, float)) and vol.get("vix") > 25
               else ("🟢 极低·自满" if isinstance(vol.get("vix"), (int, float)) and vol.get("vix") < 13 else "⚪ 常态"))]]
    for nm, hv in vol.get("hv", {}).items():
        vrows.append([f"{nm} 历史波动率", _pf(hv.get("hv20"), "%", 1),
                      _pf(hv.get("hv60"), "%", 1), _hv_word(hv.get("hv20"))])
    rr = _table(ws, rr, ["标的", "HV20 / 现值", "HV60", "解读"], vrows)
    rr += 1

    # 自建美股恐惧贪婪表
    rr = _section(ws, rr, f"🇺🇸 自建美股恐惧贪婪（不依赖CNN私有接口）：{usfg.get('score',50):.0f}/100")
    urows = []
    for k, v in usfg.get("components", {}).items():
        urows.append([k, (round(v), _color_for(v)),
                      "🔴 偏贪婪" if v >= 60 else ("🟢 偏恐惧" if v < 40 else "⚪ 中性")])
    rr = _table(ws, rr, ["分项", "得分", "解读"], urows)


def _sheet_crowding(wb, r):
    brd = r["breadth"]
    cs, ctxt = _crowding_score(r)
    ws = wb.create_sheet("🀄 拥挤度·广度")
    ws.sheet_view.showGridLines = False
    _widths(ws, [22, 14, 14, 34])
    _title(ws, "A1:D1", "🀄 机构级因子 · 拥挤度 Crowding ＋ 市场广度 Breadth", size=14, h=32)
    _title(ws, "A2:D2", f"拥挤度 {cs:.0f}/100　｜　指数创新高但广度恶化＝顶部背离；拥挤交易＝踩踏风险",
           size=12, fill=_color_for(cs), fg="1A2332", h=24)

    # 打板情绪
    rr = _section(ws, 3, "🔥 打板情绪（游资温度计）")
    zt, dt = brd.get("zt"), brd.get("dt")
    rows = [
        ["涨停家数", (zt if zt is not None else "—", C_GREED), "", "越多越亢奋"],
        ["跌停家数", (dt if dt is not None else "—", C_FEAR), "", "越多越绝望"],
        ["打板情绪分", (round(brd.get("limit_score", 50)), _color_for(brd.get("limit_score"))), "",
         ("🔴 打板火热" if (brd.get("limit_score") or 50) > 65 else
          "🟢 打板冰点" if (brd.get("limit_score") or 50) < 35 else "⚪ 常态")],
    ]
    rr = _table(ws, rr, ["指标", "数值", "", "解读"], rows)
    rr += 1

    # 市场广度
    rr = _section(ws, rr, "📐 市场广度 Breadth（指数虚胖 vs 内里健康）")
    a20 = brd.get("above20_ratio"); a60 = brd.get("above60_ratio")
    brows = [
        ["主要指数站上20日线比例", (_pf(a20, "%", 0), _color_for(a20)), "",
         "越低广度越差、赚钱效应越集中"],
        ["主要指数站上60日线比例", (_pf(a60, "%", 0), _color_for(a60)), "", "中期趋势广度"],
    ]
    rr = _table(ws, rr, ["指标", "数值", "", "解读"], brows)
    rr = _note(ws, rr, _breadth_read(brd) + "。", span=4)
    rr += 1

    # 板块轮动
    rr = _section(ws, rr, "🔁 板块轮动（科技=进攻 vs 老登/红利=防守）")
    rrows = [
        ["科技板块", _pf(brd.get("tech_mom5"), "%"), _pf(brd.get("tech_mom20"), "%"), "进攻/风险偏好"],
        ["老登·红利", _pf(brd.get("old_mom5"), "%"), _pf(brd.get("old_mom20"), "%"), "防守/避险"],
        ["科技-老登 轮动差", (_pf(brd.get("rotation"), "%"), None), "—", _rotation_word(brd.get("rotation"))],
    ]
    rr = _table(ws, rr, ["板块", "5日动量", "20日动量", "含义"], rrows)
    rr += 1

    # 主要指数位置
    rr = _section(ws, rr, "📍 主要指数位置（均线 + 距60日高）")
    prows = []
    for nm, p in brd.get("idx_pos", {}).items():
        pos = ("🔴 站上20/60日线" if p["vs20"] and p["vs60"] else
               "🟠 站上20日线" if p["vs20"] else
               "🟢 跌破20/60日线" if not p["vs60"] else "🟢 跌破20日线")
        prows.append([nm, _pf(p.get("last"), "", 1), pos, _pf(p.get("off_high"), "%")])
    if prows:
        rr = _table(ws, rr, ["指数", "现价", "均线位置", "距60日高"], prows)


def _sheet_history(wb, r, chart_dir):
    hist = r.get("history", [])
    ws = wb.create_sheet("📈 历史")
    ws.sheet_view.showGridLines = False
    _widths(ws, [14, 10, 10, 10, 10, 10, 10, 10])
    _title(ws, "A1:H1", "📈 情绪指数历史（每天跑一次自动累积，用来回测：哪种极端对应顶/底）", size=13, h=32)
    start = 2
    if chart_dir and len(hist) >= 2:
        hp = _chart_history(hist, os.path.join(chart_dir, "history.png"))
        start = _place_image(ws, hp, 2, "A", pad_rows=1)
    heads = ["日期", "综合", "杠杆", "成交", "散户", "新闻", "波动", "全球"]
    keys = ["date", "score", "leverage", "liquidity", "retail", "news", "vol", "global"]
    for col, h in enumerate(heads, 1):
        cell = ws.cell(row=start, column=col, value=h)
        cell.font = Font(bold=True); cell.fill = C_SUB; cell.border = BORDER; cell.alignment = CEN
    rr = start + 1
    for h in hist[::-1][:120]:
        ws.cell(row=rr, column=1, value=h.get("date")).alignment = CEN
        sc = h.get("score")
        cell = ws.cell(row=rr, column=2, value=sc); cell.alignment = CEN; cell.fill = _color_for(sc)
        for i, k in enumerate(keys[2:], 3):
            ws.cell(row=rr, column=i, value=h.get(k)).alignment = CEN
        rr += 1


def _sheet_playbook(wb, r=None):
    ws = wb.create_sheet("🧭 因子说明书")
    ws.sheet_view.showGridLines = False
    _widths(ws, [13, 21, 19, 19, 26, 8])
    _title(ws, "A1:F1", "🧭 情绪因子说明书 · 华尔街/对冲基金/巴菲特怎么看情绪（含今日实时打分）", size=14, h=32)
    heads = ["因子", "谁在用 / 逻辑", "🔴 贪婪(该减仓)长这样",
             "🟢 恐惧(可布局)长这样", "📍 当前状况", "当前分"]
    for col, h in enumerate(heads, 1):
        cell = ws.cell(row=2, column=col, value=h)
        cell.font = Font(bold=True, color="FFFFFF"); cell.fill = C_HDR
        cell.border = BORDER; cell.alignment = CEN
    ws.row_dimensions[2].height = 26
    play = [
        ("两融/杠杆余额", "融资盘=最激进的钱。大顶必有人疯狂加杠杆(巴菲特:退潮才知谁裸泳)",
         "余额历史分位>80%、连续净买入、占流通市值创新高", "余额分位<20%、连续净偿还、杠杆出清"),
        ("成交额/换手", "量价第一。天量见天价，地量见地价", "成交>1.8万亿、分位>85%、连续放量", "成交<0.7万亿、分位<15%、地量冰点"),
        ("涨停/跌停家数", "打板情绪，游资温度计", "涨停>80家、跌停≈0、连板高度攀升", "跌停潮、涨停个位数、炸板率高"),
        ("散户评论NLP", "散户是反向指标。人声鼎沸=顶，无人问津=底",
         "FOMO/满仓/牛市/起飞刷屏、晒盈利", "割肉/崩盘/退市刷屏、骂市场、销户"),
        ("VIX/波动率", "恐惧指数。真正的恐惧是波动率不是下跌(华尔街恐慌表)",
         "VIX<13、波动率极低=麻痹自满", "VIX>30、波动率飙升=恐慌抛售"),
        ("新闻情绪", "利好出尽是利空。头条全是喜讯往往接近顶",
         "满屏利好、券商喊'看到XX点'、大妈进场", "满屏利空、无人看多、政策底出现"),
        ("市场广度Breadth", "指数创新高但广度恶化=顶部背离(机构必看)",
         "少数权重顶指数、多数股已下跌", "普跌后广度先修复、超跌反弹"),
        ("拥挤度Crowding", "交易过度拥挤=踩踏风险(量化基金核心)",
         "资金/涨幅/仓位高度集中在少数热门赛道", "无人关注、成交分散、题材熄火"),
        ("全球风险偏好", "Risk-On/Off。黄金↑美元↑债↑股↓=避险",
         "股/铜/油/币齐涨、黄金滞涨=risk-on", "避险资产齐涨、股跌=risk-off"),
        ("巴菲特总原则", "别人贪婪我恐惧，别人恐惧我贪婪；能力圈+安全边际",
         "全民炒股、擦鞋童荐股、估值透支未来", "血流成河、优质资产错杀、PB历史低位"),
    ]
    live = _playbook_live(r) if r else {}
    rr = 3
    for a, b, c, d in play:
        ws.cell(row=rr, column=1, value=a).alignment = LEFT
        ws.cell(row=rr, column=1).font = Font(bold=True)
        ws.cell(row=rr, column=2, value=b).alignment = LEFT
        cell_c = ws.cell(row=rr, column=3, value=c); cell_c.alignment = LEFT; cell_c.fill = C_GREED
        cell_d = ws.cell(row=rr, column=4, value=d); cell_d.alignment = LEFT; cell_d.fill = C_FEAR
        status, score = live.get(a, ("—", None))
        ws.cell(row=rr, column=5, value=status).alignment = LEFT
        sc_cell = ws.cell(row=rr, column=6,
                          value=(round(score) if isinstance(score, (int, float)) else "—"))
        sc_cell.alignment = CEN
        sc_cell.font = Font(bold=True, size=12)
        sc_cell.fill = _color_for(score if isinstance(score, (int, float)) else None)
        for col in range(1, 7):
            ws.cell(row=rr, column=col).border = BORDER
        ws.row_dimensions[rr].height = 48
        rr += 1
    # 说明脚注
    ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
    foot = ws.cell(row=rr, column=1,
                   value="打分口径：0=极度恐惧(绿/机会) · 50=中性 · 100=极度贪婪(红/危险)。"
                         "当前分越靠右(红)越该减仓、越靠左(绿)越可布局。")
    foot.alignment = LEFT; foot.font = Font(size=10, italic=True, color="666666")


# ---------------- 小工具 ----------------
def _kv_row(ws, rr, a, b, cc):
    is_sec = str(a).startswith("——")
    ws.cell(row=rr, column=1, value=a).alignment = LEFT
    if is_sec:
        ws.cell(row=rr, column=1).font = Font(bold=True, color="2E4057")
        ws.cell(row=rr, column=1).fill = C_SUB
        return
    ws.cell(row=rr, column=2, value=b).alignment = CEN
    ws.cell(row=rr, column=3, value=cc).alignment = LEFT
    for col in range(1, 4):
        ws.cell(row=rr, column=col).border = BORDER


def _trend_word(x):
    if not isinstance(x, (int, float)):
        return ""
    if x > 3:
        return "🔴 加杠杆升温"
    if x < -3:
        return "🟢 去杠杆退潮"
    return "⚪ 平稳"


def _flow_word(x):
    if not isinstance(x, (int, float)):
        return ""
    return "🔴 净买入(加仓)" if x > 0 else "🟢 净卖出(撤退)"


def _amt_word(w):
    if not isinstance(w, (int, float)):
        return ""
    if w > 1.8:
        return "🔴 天量·亢奋"
    if w > 1.2:
        return "🟠 活跃"
    if w < 0.7:
        return "🟢 地量·冰点"
    return "⚪ 常态"


def _rotation_word(x):
    if not isinstance(x, (int, float)):
        return ""
    if x > 2:
        return "🔴 科技强=进攻/贪婪"
    if x < -2:
        return "🟢 红利强=防守/避险"
    return "⚪ 均衡"


# ---------------- 标准表格 + 解读工具 ----------------
def _table(ws, start_row, headers, rows, header_fill=None, zebra=True):
    """画带表头+边框的标准表格；rows 单元格可为 值 或 (值, 底色)。返回表格下方第一个空行。"""
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.font = Font(bold=True, color="FFFFFF"); c.fill = header_fill or C_HDR
        c.alignment = CEN; c.border = BORDER
    ws.row_dimensions[start_row].height = 22
    r = start_row + 1
    for row in rows:
        for j, cell in enumerate(row, 1):
            fill = None
            val = cell
            if isinstance(cell, tuple):
                val, fill = cell
            c = ws.cell(row=r, column=j, value=val)
            c.alignment = LEFT if j == 1 else CEN
            c.border = BORDER
            if fill:
                c.fill = fill
            elif zebra and (r - start_row) % 2 == 0:
                c.fill = PatternFill("solid", fgColor="F6F8FB")
        r += 1
    return r


def _section(ws, row, text, span=5, fill=None):
    """小节标题条。"""
    _title(ws, f"A{row}:{get_column_letter(span)}{row}", text, size=12,
           fill=fill or C_HDR, h=24)
    return row + 1


def _note(ws, row, text, span=5, color="1A2332"):
    """一行解读文字（浅底、跨列）。"""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    c = ws.cell(row=row, column=1, value="📝 解读：" + text)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c.font = Font(size=11, color=color)
    c.fill = PatternFill("solid", fgColor="FFF9E6")
    for j in range(1, span + 1):
        ws.cell(row=row, column=j).border = BORDER
    ws.row_dimensions[row].height = 44
    return row + 1


_RISK_ASSETS = {"标普500", "纳指100", "铜", "原油", "比特币", "以太坊"}   # 涨=risk-on
_SAFE_ASSETS = {"黄金", "美元指数"}                                     # 涨=risk-off/避险


def _asset_read(nm, d):
    r5 = d.get("r5")
    if not isinstance(r5, (int, float)):
        return "—"
    up = r5 > 0.3
    dn = r5 < -0.3
    if nm in _RISK_ASSETS:
        return "🔴 风险偏好升(risk-on)" if up else ("🟢 风险资产走弱" if dn else "⚪ 走平")
    if nm in _SAFE_ASSETS:
        return "🟢 避险升温(risk-off)" if up else ("🔴 避险降温" if dn else "⚪ 走平")
    if nm == "美债10Y":     # 是收益率：上行=债券被卖(risk-on)、压制成长股估值
        return "🔴 收益率上行·压估值" if up else ("🟢 收益率下行·利好成长" if dn else "⚪ 走平")
    if nm == "离岸人民币":   # CNH=X 上行=人民币贬值
        return "🟢 人民币贬值·外流压力" if up else ("🔴 人民币走强·资金回流" if dn else "⚪ 平稳")
    return "⚪"


def _hv_word(hv):
    if not isinstance(hv, (int, float)):
        return "—"
    if hv > 40:
        return "🔴 极高波动·恐慌"
    if hv > 25:
        return "🟠 波动偏高"
    if hv < 12:
        return "🟢 极低波动·自满"
    return "⚪ 常态"


def _crowding_score(r):
    """拥挤度：两融占比分位 + 成交额分位 + 打板情绪 融合。越高=交易越拥挤=踩踏风险。"""
    lev = r["leverage"]; liq = r["liquidity"]; brd = r["breadth"]
    parts = []
    if lev.get("zb_pctile") is not None:
        parts.append(lev["zb_pctile"])
    if liq.get("pctile") is not None:
        parts.append(liq["pctile"])
    if brd.get("limit_score") is not None:
        parts.append(brd["limit_score"])
    score = clamp(float(np.mean(parts))) if parts else 50.0
    txt = (f"两融占比分位{_p(lev.get('zb_pctile'))}、成交分位{_p(liq.get('pctile'))}、"
           f"涨停{brd.get('zt')}家")
    return score, txt


def _breadth_read(brd):
    a20 = brd.get("above20_ratio")
    zt, dt = brd.get("zt"), brd.get("dt")
    rot = brd.get("rotation")
    bits = []
    if isinstance(a20, (int, float)):
        if a20 < 40:
            bits.append(f"仅{a20:.0f}%指数站上20日线，广度差、赚钱效应集中")
        else:
            bits.append(f"{a20:.0f}%指数站上20日线")
    if isinstance(zt, int) and isinstance(dt, int):
        bits.append(f"涨停{zt}/跌停{dt}，" + ("打板情绪healthy" if zt > dt * 3 else "打板降温"))
    if isinstance(rot, (int, float)):
        bits.append("资金偏防守(红利强)" if rot < -2 else ("资金偏进攻(科技强)" if rot > 2 else "轮动均衡"))
    return "；".join(bits) or "数据不足"


def _module_read(key, r):
    """各模块一句话解读（规则生成，确定性）。"""
    if key == "leverage":
        lev = r["leverage"]
        if not lev.get("ok"):
            return "两融数据缺失。"
        d10 = lev.get("rzjme10") or 0
        lvl = ("处历史高位" if (lev.get("zb_pctile") or 0) > 70 else
               "处历史低位" if (lev.get("zb_pctile") or 0) < 30 else "处中位")
        flow = f"近10日净{'买入' if d10 >= 0 else '卖出'}{abs(d10)/1e8:.0f}亿"
        return (f"融资余额占流通市值{lev.get('zb',0):.2f}%（分位{_p(lev.get('zb_pctile'))}，{lvl}），{flow}。"
                + ("结构性杠杆重且资金在撤退＝高位去杠杆，警惕。" if (lev.get('zb_pctile') or 0) > 70 and d10 < 0
                   else "杠杆水平与资金流向相对温和。"))
    if key == "liquidity":
        liq = r["liquidity"]
        if not liq.get("ok"):
            return "成交数据缺失。"
        return (f"两市成交{liq.get('total_wanyi',0):.2f}万亿（分位{_p(liq.get('pctile'))}）。{liq.get('streak','')}。"
                + ("量能亢奋，留意见顶。" if (liq.get('pctile') or 0) > 80
                   else "量能冰点，情绪低迷。" if (liq.get('pctile') or 0) < 20 else "量能常态。"))
    if key == "global":
        glb = r["global"]
        return (f"全球风险偏好{glb.get('score',50):.0f}/100，币圈恐惧贪婪{glb.get('crypto_fng')}"
                f"（{glb.get('crypto_fng_txt','')}）。"
                + ("外部偏risk-off，不支撑A股独立亢奋。" if (glb.get('score') or 50) < 45
                   else "外部风险偏好尚可。"))
    if key == "crowding":
        cs, ctxt = _crowding_score(r)
        return f"拥挤度{cs:.0f}/100（{ctxt}）。" + _breadth_read(r["breadth"]) + "。"
    if key == "retail":
        ret = r["retail"]
        if not ret.get("ok"):
            return "散户样本不足。"
        bp = ret.get("bucket_pct", {})
        return (f"贪婪侧(FOMO{bp.get('FOMO追高',0)}%+亢奋{bp.get('亢奋看多',0)}%) vs "
                f"恐惧侧(恐慌{bp.get('恐慌割肉',0)}%+骂市场{bp.get('骂市场抱怨',0)}%)；散户是反向指标。")
    if key == "news":
        nws = r["news"]
        if not nws.get("ok"):
            return "新闻抓取失败。"
        p, n = nws["pos"], nws["neg"]
        if p >= 5 and p > n * 2:
            tone = "消息面偏多，留意利好出尽"
        elif n >= 5 and n > p * 2:
            tone = "消息面偏空，政策底往往此时出现"
        else:
            tone = "消息面多空基本均衡、以中性事件为主"
        return f"利好{p}/利空{n}/政策{nws['policy']}条（共{nws.get('n',0)}条），{tone}。"
    return ""


def _playbook_live(r):
    """给因子说明书每个因子算『当前状况 + 当前打分』（打分复用各模块子分）。"""
    lev = r["leverage"]; liq = r["liquidity"]; brd = r["breadth"]; ret = r["retail"]
    vol = r["volatility"]; nws = r["news"]; glb = r["global"]; c = r["composite"]
    live = {}
    if lev.get("ok"):
        live["两融/杠杆余额"] = (
            f"占流通市值{lev['zb']:.2f}%(分位{_p(lev['zb_pctile'])})，"
            f"10日净{'买' if (lev.get('rzjme10') or 0)>=0 else '卖'}{abs(lev.get('rzjme10') or 0)/1e8:.0f}亿",
            lev.get("score", 50))
    if liq.get("ok"):
        live["成交额/换手"] = (f"{liq['total_wanyi']:.2f}万亿(分位{_p(liq['pctile'])})，{liq.get('streak','')}",
                          liq.get("score", 50))
    live["涨停/跌停家数"] = (f"涨停{brd.get('zt')}家 / 跌停{brd.get('dt')}家", brd.get("limit_score", 50))
    if ret.get("ok"):
        bp = ret.get("bucket_pct", {})
        live["散户评论NLP"] = (f"亢奋{bp.get('亢奋看多',0)}%+FOMO{bp.get('FOMO追高',0)}% vs 恐慌{bp.get('恐慌割肉',0)}%",
                          ret.get("score", 50))
    live["VIX/波动率"] = (f"VIX={_pf(vol.get('vix'),'',1)}、上证HV20={_pf(vol['hv'].get('上证',{}).get('hv20'),'%',0)}",
                       vol.get("score", 50))
    if nws.get("ok"):
        live["新闻情绪"] = (f"利好{nws['pos']}/利空{nws['neg']}/政策{nws['policy']}", nws.get("score", 50))
    a20 = brd.get("above20_ratio")
    live["市场广度Breadth"] = (f"站上20日线{_p(a20)}、站上60日线{_p(brd.get('above60_ratio'))}",
                          a20 if isinstance(a20, (int, float)) else 50)
    cs, ctxt = _crowding_score(r)
    live["拥挤度Crowding"] = (ctxt, cs)
    live["全球风险偏好"] = (f"风险偏好{glb.get('score',50):.0f}、币圈{glb.get('crypto_fng')}", glb.get("score", 50))
    live["巴菲特总原则"] = (f"综合情绪{c['score']:.0f}/100 {c['label_cn']}", c["score"])
    return live


def generate_excel(report, open_after=True):
    """把报告写成独立 Market_Sentiment.xlsx 落桌面并弹出。"""
    if not _HAS_XLSX:
        print("❌ 缺 openpyxl，无法生成 Excel")
        return None
    import shutil
    import tempfile
    chart_dir = tempfile.mkdtemp(prefix="senti_") if _HAS_CHART else None
    try:
        wb = Workbook()
        _sheet_summary(wb, report, chart_dir)
        _sheet_leverage(wb, report)
        _sheet_liquidity(wb, report)
        _sheet_retail(wb, report, chart_dir)
        _sheet_news(wb, report)
        _sheet_global(wb, report)
        _sheet_crowding(wb, report)
        _sheet_history(wb, report, chart_dir)
        _sheet_playbook(wb, report)

        ts = _dt.datetime.now().strftime("%m%d_%H%M")
        path = os.path.expanduser(f"~/Desktop/Market_Sentiment_{ts}.xlsx")
        try:
            wb.save(path)
        except Exception:
            path = os.path.expanduser(f"~/Desktop/Market_Sentiment_{_dt.datetime.now().strftime('%m%d_%H%M%S')}.xlsx")
            wb.save(path)
        print(f"✅ 情绪面板已生成：{path}")
        if open_after:
            try:
                if sys.platform == "darwin":
                    os.system(f'open "{path}"')
                elif sys.platform.startswith("win"):
                    os.startfile(path)  # noqa
                else:
                    os.system(f'xdg-open "{path}"')
            except Exception:
                pass
        return path
    finally:
        if chart_dir:
            shutil.rmtree(chart_dir, ignore_errors=True)


def main():
    report = build_sentiment_report(verbose=True)
    print("\n📒 正在生成独立情绪面板 Excel ...")
    generate_excel(report, open_after=True)
    print("✨ 完成！情绪面板已落桌面（独立文件，未并入总看板）。")


if __name__ == "__main__":
    main()
