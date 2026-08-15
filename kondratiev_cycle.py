# -*- coding: utf-8 -*-
"""
kondratiev_cycle.py
================================
模块定位: 每日看盘报告 [周期支柱] —— 为 ai final.py 的 Excel 看板增补一页:
    🌀 周期罗盘 (康波·中周期·短周期·美林时钟·供给侧·美元周期)

思想来源
---------------------------------------------------------------------------
  周金涛《涛动周期论》全书框架 + 美林投资时钟 + 熊彼特三周期嵌套。把书里那套
  "看不见摸不着" 的大周期, 落成一套【可计算 + 可映射到你持仓】的罗盘:

    1) 康波周期 (Kondratiev, 50~60 年) : 回升→繁荣→衰退→萧条。 "人生发财靠康波"。
       周天王口径: 第五次康波 1982 回升 / 1991 繁荣 / 2004 衰退 / 2015 萧条 / ~2030 触底新生。
    2) 中周期   (Juglar, 9~10 年, 固定资产/产能投资周期)。
    3) 短周期   (Kitchin, 3~4 年/约 40 个月, 库存周期): 主动补→被动补→主动去→被动去。
    4) 美林时钟 (复苏/过热/滞胀/衰退): 用【增长动能 × 通胀动能】实时定位象限。
    5) 供给侧/产能周期: 产能出清 → 供给收缩 → 涨价 → 扩产 → 过剩, 循环往复。
    6) 美元周期 (约 16~17 年强弱交替): 强美元抽水新兴市场, 弱美元利好大宗/黄金/新兴。

诚实声明
---------------------------------------------------------------------------
  · 康波/中周期/短周期/美元周期的【相位定位】= 周金涛历史框架按当前年份推演 (规则内置,
    不依赖联网), 属于"大方向锚", 非精确择时。
  · 美林时钟象限 + 美元强弱微调 = 用 yfinance 实时抓 (美债收益率/铜/油/金/美元指数/标普)
    的 60 日动能算出来, 抓不到则用缺省口径, 绝不崩。
  · 周期是慢变量, 用来定"战略仓位与赛道", 不用来定"今天买不买"。决策请配合技术/基本面页。
"""

from __future__ import annotations

from datetime import datetime
from typing import Dict, List, Optional, Tuple

try:
    import yfinance as yf
except Exception:
    yf = None

import pandas as pd


# ==========================================================================
#   一、实时数据底座 (全程 try-except, 抓不到给 None, 绝不抛错)
# ==========================================================================
# 周期罗盘要用到的"大宗 + 利率 + 汇率 + 权益"温度计
_PROBES = {
    "us10y":  "^TNX",        # 美债 10 年收益率 (利率/通胀之锚)
    "dxy":    "DX-Y.NYB",    # 美元指数
    "gold":   "GC=F",        # 黄金期货
    "copper": "HG=F",        # 铜 ("铜博士", 全球增长温度计)
    "oil":    "CL=F",        # WTI 原油 (通胀/需求)
    "spx":    "^GSPC",       # 标普 500 (风险资产/增长)
}


def _fetch_close(code: str, period: str = "200d") -> Optional[pd.Series]:
    """抓某代码的收盘价序列, 失败返回 None。"""
    if yf is None:
        return None
    try:
        df = yf.download(code, period=period, interval="1d",
                         auto_adjust=False, progress=False)
        if df is None or df.empty:
            return None
        if isinstance(df.columns, pd.MultiIndex):
            df.columns = df.columns.get_level_values(0)
        return df["Close"].dropna()
    except Exception:
        return None


def _momentum(s: Optional[pd.Series], n: int = 60) -> Optional[float]:
    """近 n 日动量 (百分比涨跌), 数据不足返回 None。"""
    if s is None or len(s) < 5:
        return None
    seg = s.tail(n)
    if len(seg) < 2 or seg.iloc[0] == 0:
        return None
    return float((seg.iloc[-1] / seg.iloc[0] - 1) * 100)


def fetch_probes() -> Dict[str, dict]:
    """抓全部温度计, 返回 {key: {last, mom60, mom20}}。抓不到的项为 {}。"""
    out: Dict[str, dict] = {}
    for key, code in _PROBES.items():
        s = _fetch_close(code)
        if s is None:
            out[key] = {}
            continue
        out[key] = {
            "last": float(s.iloc[-1]),
            "mom60": _momentum(s, 60),
            "mom20": _momentum(s, 20),
        }
    return out


# ==========================================================================
#   二、康波 / 中周期 / 短周期 / 美元周期 —— 相位定位 (规则内置)
# ==========================================================================
def kondratiev_phase(year: int) -> dict:
    """第五次康波相位定位 (周金涛口径)。返回相位+历史类比+资产含义。"""
    if year < 1991:
        phase, sub = "回升期", "技术扩散、新主导产业崛起"
    elif year < 2004:
        phase, sub = "繁荣期", "主导产业全面繁荣、资产价格大牛"
    elif year < 2015:
        phase, sub = "衰退期", "2008 为衰退第一次冲击, 高位震荡、泡沫与危机交织"
    elif year < 2030:
        phase, sub = "萧条期", "产能出清、债务通缩、二次/三次冲击探底"
    else:
        phase, sub = "新康波·回升期", "新一轮技术革命 (AI/机器人/能源) 主导产业起飞"

    # 萧条末段 (2025~2030) 是周天王口径里"人生级"的财富再配置窗口
    if 2024 <= year < 2030:
        window = ("⭐ 康波萧条末段 → 触底反转预备期: 大宗与权益的历史性低位区, "
                  "周天王所谓『人生发财靠康波』的战略性建仓窗口正在打开。")
        analog = "历史类比: 1940s 末 / 1980s 初 —— 萧条尾声、新主导产业 (当年是电子, 这轮是 AI/机器人) 蓄势。"
    elif year >= 2030:
        window = "🚀 新康波回升期: 主导产业进入扩散红利期, 战略性超配科技成长。"
        analog = "历史类比: 1950s 战后重建 / 1990s 信息技术起飞。"
    else:
        window = "周期相位仅作战略锚, 配合中短周期择时。"
        analog = ""

    return {"phase": phase, "sub": sub, "window": window, "analog": analog}


def juglar_phase(year: int) -> dict:
    """中周期 (Juglar 固定资产/产能投资, ~9~10 年)。以 2009/2019/2029 为节点近似。"""
    pos = (year - 2009) % 10  # 0~9, 0≈复苏起点
    if pos <= 2:
        st = "中周期上行初段 (设备投资企稳回升, 制造业资本开支重启)"
    elif pos <= 5:
        st = "中周期繁荣段 (产能扩张高峰, 资本开支与利润同步走强)"
    elif pos <= 7:
        st = "中周期见顶回落 (产能过剩苗头, 投资增速放缓)"
    else:
        st = "中周期下行段 (设备投资收缩、产能出清, 等待下一轮重置)"
    return {"pos": pos, "state": st}


def kitchin_phase(probes: Dict[str, dict]) -> dict:
    """短周期 (Kitchin 库存周期, ~40 个月): 用铜/油 (需求侧) 动能近似判断补/去库相位。"""
    cu = probes.get("copper", {}).get("mom60")
    oil = probes.get("oil", {}).get("mom60")
    vals = [v for v in (cu, oil) if v is not None]
    if not vals:
        return {"state": "库存相位数据缺省: 经验上 2024~2025 处主动去库尾声→被动去库/补库切换。",
                "demand": None}
    demand = sum(vals) / len(vals)
    if demand > 5:
        st = "需求回暖 → 主动补库存 (量价齐升, 顺周期最佳进攻段)"
    elif demand > 0:
        st = "需求温和 → 被动去库转补库 (库存见底, 顺周期布局窗口)"
    elif demand > -5:
        st = "需求转弱 → 主动去库存 (顺周期承压, 防守为主)"
    else:
        st = "需求低迷 → 被动补库/深度去库 (衰退尾声, 等待需求拐点)"
    return {"state": st, "demand": demand}


def dollar_cycle_phase(year: int, probes: Dict[str, dict]) -> dict:
    """美元周期 (~16~17 年强弱交替) + 实时 DXY 动能微调。"""
    # 历史强/弱区间 (近似): 强 1980-85 / 弱 85-95 / 强 95-01 / 弱 01-11 / 强 11-25 / 弱 25+
    if 2011 <= year < 2025:
        base = ("强美元周期尾声", "强美元十余年抽水新兴市场, 周期已步入尾部, 拐点临近")
    elif year >= 2025:
        base = ("弱美元周期开启", "美元见顶回落 → 黄金/大宗/新兴市场 (A股·港股) 系统性受益")
    else:
        base = ("美元周期切换区", "强弱转换期, 波动加大")

    dxy = probes.get("dxy", {})
    mom = dxy.get("mom60")
    if mom is not None:
        tilt = ("近 60 日美元走强, 短期对大宗/新兴有压制 (与长周期弱美元方向相悖, 视为回抽)"
                if mom > 1 else
                "近 60 日美元走弱, 与长周期弱美元方向共振, 利好黄金/大宗/新兴" if mom < -1 else
                "近 60 日美元横盘, 趋势待变")
    else:
        tilt = "美元指数实时动能数据缺省"
    return {"phase": base[0], "desc": base[1], "tilt": tilt,
            "dxy_last": dxy.get("last"), "dxy_mom": mom}


# ==========================================================================
#   三、美林时钟 —— 用实时动能定位象限
# ==========================================================================
def merrill_clock(probes: Dict[str, dict]) -> dict:
    """
    美林投资时钟: 用【增长动能】×【通胀动能】定位四象限。
      增长动能 = 铜(0.5) + 标普(0.5) 的 60 日动量 (实体+风险资产共振)
      通胀动能 = 油(0.5) + 美债收益率(0.5) 的 60 日动量 (需求+利率之锚)
    返回象限 + 推荐资产 + 与你持仓的对应。
    """
    cu = probes.get("copper", {}).get("mom60")
    spx = probes.get("spx", {}).get("mom60")
    oil = probes.get("oil", {}).get("mom60")
    r10 = probes.get("us10y", {}).get("mom60")

    def _avg(xs):
        xs = [x for x in xs if x is not None]
        return sum(xs) / len(xs) if xs else None

    growth = _avg([cu, spx])
    infl = _avg([oil, r10])

    if growth is None or infl is None:
        return {"quad": "数据缺省", "growth": growth, "infl": infl,
                "best": "经验口径: 萧条末期通常由『衰退(债券/黄金)→复苏(股票)』切换, 哑铃配置股+金。",
                "tip": ""}

    g_up, i_up = growth > 0, infl > 0
    if g_up and not i_up:
        quad = "复苏 (增长↑ 通胀↓)"
        best = "🟢 最佳: 股票 (尤其成长/科技)。利率温和、盈利修复, 进攻。"
        tip = "对应板块: 芯片/AI/机器人/恒生科技/纳指 —— 复苏期主升赛道。"
    elif g_up and i_up:
        quad = "过热 (增长↑ 通胀↑)"
        best = "🟠 最佳: 大宗商品/资源股/能源。需求与通胀齐升。"
        tip = "对应板块: 上游资源/黄金 (抗通胀) —— 过热期跑赢; 高估值成长注意杀估值。"
    elif (not g_up) and i_up:
        quad = "滞胀 (增长↓ 通胀↑)"
        best = "🔴 最佳: 现金/黄金。增长熄火+成本高企, 防守。"
        tip = "对应板块: 黄金/现金为王; 减高 Beta 成长, 留足子弹。"
    else:
        quad = "衰退 (增长↓ 通胀↓)"
        best = "🔵 最佳: 债券/黄金。需求与通胀双落, 避险。"
        tip = "对应板块: 黄金避险; 成长股可在恐慌超卖区左侧分批潜伏, 等复苏切换。"

    return {"quad": quad, "growth": growth, "infl": infl, "best": best, "tip": tip}


# ==========================================================================
#   四、把周期结论映射到资产篮子的赛道
# ==========================================================================
# 持仓按"康波/美林"赛道归类 —— 供周期罗盘给出超配/标配/低配建议
SECTOR_MAP = {
    "科技成长 (AI/机器人/半导体)": ["机器人", "半导体", "人工智能", "AI", "芯片", "中芯",
                              "恒生科技", "纳指", "腾讯", "光模块", "算力"],
    "上游资源 (有色/锂/能源)":     ["资源", "有色", "锂", "能源", "卫星"],
    "避险硬通货 (黄金)":           ["黄金"],
    "海外宽基 (美/日)":            ["标普", "日经", "纳指"],
    "数字资产 (加密)":             ["比特币", "以太坊", "BTC", "ETH"],
}


def _classify(name: str) -> str:
    for sector, kws in SECTOR_MAP.items():
        if any(k in name for k in kws):
            return sector
    return "其他/宽基"


def sector_tilt(kw: dict, clock: dict, dollar: dict) -> List[Tuple[str, str, str]]:
    """综合康波相位 + 美林象限 + 美元周期, 给各赛道一句超/标/低配建议。
    返回 [(赛道, 配置档, 理由)]。"""
    phase = kw["phase"]
    quad = clock.get("quad", "")
    weak_usd = "弱美元" in dollar.get("phase", "")

    tilts = []
    # 科技成长
    if "回升" in phase or "复苏" in quad:
        tilts.append(("科技成长 (AI/机器人/半导体)", "🟢 超配",
                      "康波新主导产业 (AI/机器人) + 复苏期主升赛道, 战略性核心仓。"))
    elif "滞胀" in quad:
        tilts.append(("科技成长 (AI/机器人/半导体)", "🟡 标配偏低",
                      "滞胀杀估值, 留核心仓但控节奏, 超卖再加。"))
    else:
        tilts.append(("科技成长 (AI/机器人/半导体)", "🟢 标配偏高",
                      "萧条末段→新康波主导产业, 逢深调分批潜伏, 这是『人生级』赛道。"))
    # 上游资源
    if "过热" in quad or weak_usd:
        tilts.append(("上游资源 (有色/锂/能源)", "🟢 超配",
                      "过热期/弱美元共振, 资源涨价弹性最大 (上游有色/能源)。"))
    else:
        tilts.append(("上游资源 (有色/锂/能源)", "🟡 标配",
                      "供给出清后等需求拐点, 库存周期回补即放量。"))
    # 黄金
    if weak_usd or "衰退" in quad or "滞胀" in quad:
        tilts.append(("避险硬通货 (黄金)", "🟢 超配",
                      "弱美元 + 衰退/滞胀避险 + 央行购金, 黄金是周期压舱石。"))
    else:
        tilts.append(("避险硬通货 (黄金)", "🟢 标配偏高", "长周期弱美元支撑, 作组合对冲底仓。"))
    # 海外宽基
    tilts.append(("海外宽基 (美/日)", "🟡 标配",
                  "美股估值偏高但 AI 盈利支撑, 作分散; 日经受益弱日元出口。"))
    # 数字资产
    if "复苏" in quad or "回升" in phase:
        tilts.append(("数字资产 (加密)", "🟡 标配 (高波动卫星仓)",
                      "复苏期风险偏好回升利好, 但波动极大, 严控仓位。"))
    else:
        tilts.append(("数字资产 (加密)", "🟠 低配 (卫星仓)",
                      "高 Beta 风险资产, 周期下行先杀, 仅小仓试探。"))
    return tilts


# ==========================================================================
#   五、Excel 渲染
# ==========================================================================
def _styler():
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    THIN = Side(style="thin", color="D9D9D9")
    return {
        "Font": Font, "Fill": PatternFill, "Align": Alignment,
        "BORDER": Border(left=THIN, right=THIN, top=THIN, bottom=THIN),
        "LEFT": Alignment(horizontal="left", vertical="center", wrap_text=True),
        "CENTER": Alignment(horizontal="center", vertical="center", wrap_text=True),
    }


def _bar(ws, r, text, S, fill, color="FFFFFF", size=12, h=24):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value=text)
    c.fill = S["Fill"]("solid", fgColor=fill)
    c.font = S["Font"](bold=True, size=size, color=color)
    c.alignment = S["LEFT"]
    ws.row_dimensions[r].height = h
    return r + 1


def _line(ws, r, text, S, color="222222", size=11, indent=True, h=18):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value=("   " + text) if indent else text)
    c.font = S["Font"](size=size, color=color)
    c.alignment = S["LEFT"]
    ws.row_dimensions[r].height = h
    return r + 1


def _kv_header(ws, r, cols, S, fill="375623"):
    for i, h in enumerate(cols, 1):
        c = ws.cell(row=r, column=i, value=h)
        c.fill = S["Fill"]("solid", fgColor=fill)
        c.font = S["Font"](bold=True, size=10, color="FFFFFF")
        c.alignment = S["CENTER"]
        c.border = S["BORDER"]
    ws.row_dimensions[r].height = 20
    return r + 1


def build_cycle_sheet(wb, probes: Optional[Dict[str, dict]] = None,
                      year: Optional[int] = None) -> None:
    """追加「🌀 周期罗盘」页。probes 为空则内部实时抓取; year 为空取当前年。"""
    S = _styler()
    if probes is None:
        probes = fetch_probes()
    if year is None:
        year = datetime.now().year

    kw = kondratiev_phase(year)
    jug = juglar_phase(year)
    kit = kitchin_phase(probes)
    clock = merrill_clock(probes)
    dollar = dollar_cycle_phase(year, probes)
    tilts = sector_tilt(kw, clock, dollar)

    ws = wb.create_sheet("🌀 周期罗盘")
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCD", [30, 24, 24, 60]):
        ws.column_dimensions[col].width = w

    # 大标题
    ws.merge_cells("A1:D1")
    t = ws["A1"]
    t.value = (f"🌀 周期罗盘 · 涛动周期论框架  ·  {year} 年定位  ·  "
               f"生成于 {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    t.font = S["Font"](bold=True, size=14, color="FFFFFF")
    t.fill = S["Fill"]("solid", fgColor="1F4E78"); t.alignment = S["CENTER"]
    ws.row_dimensions[1].height = 30
    r = 2
    r = _line(ws, r, "『人生发财靠康波』—— 周金涛。周期定战略赛道与仓位, 不定当日买卖; 请配合技术/基本面页。",
              S, color="C55A11", size=9, indent=False, h=18)
    r += 1

    # —— ① 康波周期 ——
    r = _bar(ws, r, "① 康波周期 (Kondratiev, 50~60 年) —— 决定你站在哪个时代", S, "7030A0")
    r = _line(ws, r, f"当前相位: 【{kw['phase']}】  ·  {kw['sub']}", S, color="7030A0", size=12)
    r = _line(ws, r, kw["window"], S)
    if kw["analog"]:
        r = _line(ws, r, kw["analog"], S, color="666666")
    r = _line(ws, r, "操作含义: 萧条末段是大宗与权益的历史低位区, 战略上『别在底部恐慌割肉, 要在恐慌里分批攒筹码』。", S)
    r += 1

    # —— ② 三周期嵌套: 中周期 + 短周期 ——
    r = _bar(ws, r, "② 三周期嵌套 (熊彼特: 康波套中周期套短周期)", S, "1F4E78")
    r = _line(ws, r, f"中周期 (Juglar 产能投资, ~9-10y): {jug['state']}", S)
    r = _line(ws, r, f"短周期 (Kitchin 库存, ~40 个月): {kit['state']}", S)
    if kit.get("demand") is not None:
        r = _line(ws, r, f"   (需求温度 = 铜·油 60 日动量均值 = {kit['demand']:+.1f}%)", S, color="888888", size=9)
    r += 1

    # —— ③ 美林时钟 ——
    r = _bar(ws, r, "③ 美林投资时钟 (实时象限 = 增长动能 × 通胀动能)", S, "C55A11")
    r = _line(ws, r, f"当前象限: 【{clock['quad']}】", S, color="C55A11", size=12)
    if clock.get("growth") is not None:
        r = _line(ws, r, f"   增长动能 (铜·标普 60 日) = {clock['growth']:+.1f}%   |   "
                         f"通胀动能 (油·美债 60 日) = {clock['infl']:+.1f}%", S, color="888888", size=9)
    r = _line(ws, r, clock["best"], S)
    if clock.get("tip"):
        r = _line(ws, r, clock["tip"], S, color="375623")
    r += 1

    # —— ④ 供给侧 / 产能周期 ——
    r = _bar(ws, r, "④ 供给侧 · 产能周期 (出清→收缩→涨价→扩产→过剩)", S, "375623")
    r = _line(ws, r, "逻辑: 萧条期资本开支萎缩→落后产能出清→供给收缩。一旦需求 (库存回补) 起来, "
                     "供需缺口最大、价格弹性最猛的就是上游资源 (有色/锂/能源)。", S)
    r = _line(ws, r, "对应板块: 上游资源看『产能出清是否到位 + 库存周期是否回补』的共振点。", S, color="375623")
    r += 1

    # —— ⑤ 美元周期 ——
    r = _bar(ws, r, "⑤ 美元周期 (~16-17 年强弱交替) —— 全球流动性的总闸门", S, "203864")
    r = _line(ws, r, f"长周期相位: 【{dollar['phase']}】  ·  {dollar['desc']}", S, color="203864", size=12)
    if dollar.get("dxy_last") is not None:
        mom_txt = f"{dollar['dxy_mom']:+.1f}%" if dollar.get("dxy_mom") is not None else "—"
        r = _line(ws, r, f"   美元指数 DXY 现值 ≈ {dollar['dxy_last']:.2f}  ·  近 60 日 {mom_txt}", S,
                  color="888888", size=9)
    r = _line(ws, r, f"短期微调: {dollar['tilt']}", S)
    r += 1

    # —— ⑥ 周期 → 持仓赛道 配置建议 ——
    r = _bar(ws, r, "⑥ 周期结论 → 你的持仓赛道配置建议 (战略仓位锚)", S, "C00000")
    r = _kv_header(ws, r, ["赛道", "配置档", "—", "周期理由"], S, fill="C00000")
    for sector, level, reason in tilts:
        ws.cell(row=r, column=1, value=sector).alignment = S["LEFT"]
        ws.cell(row=r, column=1).font = S["Font"](bold=True, size=10)
        m = ws.cell(row=r, column=2, value=level); m.alignment = S["CENTER"]; m.font = S["Font"](bold=True, size=10)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.cell(row=r, column=4, value=reason).alignment = S["LEFT"]
        ws.cell(row=r, column=4).font = S["Font"](size=10)
        for col in range(1, 5):
            ws.cell(row=r, column=col).border = S["BORDER"]
        ws.row_dimensions[r].height = 32
        r += 1
    r += 1
    r = _line(ws, r, "说明: 配置档是『相对基准的超/标/低配』战略建议, 非满仓/空仓指令; "
                     "具体点位与买卖节奏请回到技术页与中长线加仓页。", S, color="999999", size=9, indent=False)


# ==========================================================================
#   独立调试
# ==========================================================================
if __name__ == "__main__":
    print("抓取周期温度计 ...")
    p = fetch_probes()
    for k, v in p.items():
        print(f"  {k:7s}: {v}")
    y = datetime.now().year
    print("\n康波:", kondratiev_phase(y))
    print("中周期:", juglar_phase(y))
    print("短周期:", kitchin_phase(p))
    print("美林时钟:", merrill_clock(p))
    print("美元周期:", dollar_cycle_phase(y, p))
