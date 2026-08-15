# -*- coding: utf-8 -*-
"""
munger_models.py
================================
模块定位: 每日看盘报告 [理性决策支柱] —— 为 ai final.py 的 Excel 看板增补一页:
    🧠 芒格多元思维模型 (跨学科格栅 + 心理学误判 + 逆向思考)

思想来源
---------------------------------------------------------------------------
  《穷查理宝典: 查理·芒格智慧箴言录 (全新增订本)》—— 彼得·考夫曼 编。
  芒格的"生态/格栅 (latticework) 投资分析法": 几乎每个系统都受多因素影响, 必须把多个
  学科的核心模型同时挂上, 才能看清一只标的的全貌。本页把以下模型落成【逐标的可执行清单】:

    · 数学   —— 复利模型 (时间的朋友) / 概率与期望值 (赔率思维)
    · 物理   —— 临界点 (tipping point) / 倾覆力矩 (杠杆与失衡)
    · 化学   —— 自我催化 (autocatalysis, 趋势自我强化)
    · 生物   —— 现代达尔文综合 (护城河、适者生存、竞争优势)
    · 工程   —— 冗余备份 (margin of safety, 安全边际/留子弹)
    · 经济   —— 规模优势 / 能力圈 (circle of competence)
    · 心理学 —— 人类误判心理学 (25 种认知偏误) ← 芒格最看重, 软科学的核心
    · 方法论 —— 逆向思考 (Invert, always invert): 先想"怎样会死", 反着走

  软科学 + 心理学权重最高: 市场短期是投票机, 投票的是"人性的偏误"。本页对每只标的
  实时扫描【当下最可能让你犯错的偏误】, 并给出逆向纠偏。

诚实声明
---------------------------------------------------------------------------
  · 本页是【决策质量框架】, 不是行情预测。它把技术页已算出的指标 (RSI/回撤/MACD/形态/
    研判) 重新喂进芒格的多模型格栅, 输出"该用哪个模型看、当下最该防哪种心理误判、
    逆向问题是什么"。让你在按钮前慢三秒, 少干蠢事。
  · 评分 0~100 仅为"决策理性度/赔率友好度"的相对刻度, 非涨跌概率。
"""

from __future__ import annotations

from datetime import datetime
from typing import Dict, List, Optional


# ==========================================================================
#   一、芒格 "人类误判心理学" 25 种偏误 (清单 + 本页实时扫描用的关键几种)
# ==========================================================================
MISJUDGMENT_25 = [
    "1 奖励/惩罚超级反应 (激励决定行为)", "2 喜爱/热爱倾向", "3 讨厌/憎恨倾向",
    "4 避免怀疑倾向 (急于下结论)", "5 避免不一致性 (路径依赖/不愿改观点)",
    "6 好奇心倾向", "7 康德式公平倾向", "8 艳羡/妒忌倾向",
    "9 回馈倾向 (互惠)", "10 受简单联想影响 (锚定/光环)",
    "11 简单的避免痛苦的心理否认", "12 自视过高倾向 (过度自信)",
    "13 过度乐观倾向", "14 被剥夺超级反应 (损失厌恶/赌徒回本)",
    "15 社会认同倾向 (羊群效应)", "16 对比错误反应 (相对锚定)",
    "17 压力影响倾向", "18 易得性误导倾向 (近期/生动信息)",
    "19 不用就忘倾向", "20 化学物质错误影响", "21 衰老导致错误",
    "22 权威错误影响倾向", "23 废话倾向", "24 重视理由倾向",
    "25 Lollapalooza (多种心理倾向叠加共振, 合力放大)",
]


# ==========================================================================
#   二、把技术指标喂进多模型格栅 —— 逐标的分析
# ==========================================================================
def _moat_by_sector(name: str) -> str:
    """生物·达尔文: 按赛道粗判护城河 (定性, 非财务)。"""
    n = name
    if any(k in n for k in ["茅", "腾讯", "黄金"]):
        return "宽护城河 (品牌/网络效应/硬通货), 适者长存"
    if any(k in n for k in ["中芯", "半导体", "芯片", "国产替代", "晶圆"]):
        return "技术+客户壁垒, 国产替代赛道, 护城河成长中 (但资本开支重、周期性强)"
    if any(k in n for k in ["机器人", "人工智能", "AI", "激光雷达", "卫星"]):
        return "新物种/高成长, 护城河尚浅, 靠技术迭代速度求生 (达尔文式军备竞赛)"
    if any(k in n for k in ["资源", "有色", "锂", "能源", "黄金"]):
        return "资源禀赋型护城河, 成本曲线决定生死, 强周期"
    if any(k in n for k in ["ETF", "纳指", "标普", "日经", "恒生", "指数"]):
        return "宽基/篮子, 天然分散=工程冗余, 个体死亡风险低"
    if any(k in n for k in ["比特币", "以太坊", "BTC", "ETH"]):
        return "共识型资产, 网络效应是唯一护城河, 高波动/无现金流"
    return "护城河待评估, 落在能力圈边缘需谨慎"


def analyze_one(name: str, ana: Optional[dict],
                sentiment: Optional[str] = None) -> dict:
    """对单个标的套用芒格多模型格栅, 返回结构化结论。"""
    if not ana:
        return {"name": name, "ok": False}

    rsi = ana.get("rsi")
    dd = ana.get("dd")          # 距 100 日高点回撤 (负数)
    macd = ana.get("macd")
    price = ana.get("price")
    up, low = ana.get("up"), ana.get("low")
    ma5, ma60 = ana.get("ma5"), ana.get("ma60")
    verdict = ana.get("verdict", "")

    score = 50  # 决策理性度/赔率友好度基准分
    biases: List[str] = []     # 当下最该防的误判
    models: List[str] = []     # 本标的最该挂的模型读数

    # —— 工程·冗余备份 / 安全边际 (越跌越有安全边际, 但要分批留子弹) ——
    if dd is not None:
        if dd < -25:
            score += 18
            models.append(f"🛠️ 安全边际(工程冗余): 已回撤 {dd:.0f}%, 深度折价, 安全边际厚 → 分批补、留后手")
        elif dd < -15:
            score += 10
            models.append(f"🛠️ 安全边际: 回撤 {dd:.0f}%, 折价初现, 小步建仓")
        elif dd < -8:
            score += 4
            models.append(f"🛠️ 安全边际: 回撤 {dd:.0f}%, 略有缓冲")
        else:
            score -= 6
            models.append(f"🛠️ 安全边际: 距高点仅 {dd:.0f}%, 高位无折价, 追高=安全边际薄")

    # —— 心理学·社会认同 + 过度乐观 (RSI 过热 + 偏多研判 = 羊群追高) ——
    if rsi is not None:
        if rsi > 75:
            score -= 14
            biases.append("⚠️ #15 社会认同 + #13 过度乐观: RSI 严重超买, 人人喊多正是羊群顶部信号, 别接最后一棒")
            models.append("⚛️ 临界点(物理): RSI>75 接近倾覆力矩, 趋势随时反转")
        elif rsi > 70:
            score -= 8
            biases.append("⚠️ #15 社会认同: RSI 超买, 警惕跟风追高的过度乐观")
        elif rsi < 25:
            score += 12
            biases.append("✅ 逆向机会: RSI 极度超卖, 此刻多数人因 #14 被剥夺反应而恐慌割肉 — 别人恐惧我贪婪")
            models.append("⚛️ 临界点(物理): RSI<25 超跌, 易触发均值回归的反向临界")
        elif rsi < 30:
            score += 7
            biases.append("✅ 逆向倾向: RSI 超卖, 情绪偏恐慌, 逆向布局区")

    # —— 化学·自我催化 / 道氏趋势 (MACD + 均线给趋势是否自我强化) ——
    if macd is not None and ma5 is not None and ma60 is not None:
        if macd > 0 and ma5 > ma60:
            score += 6
            models.append("🧪 自我催化(化学): 多头排列 + MACD 红柱, 趋势自我强化, 顺势是朋友")
        elif macd < 0 and ma5 < ma60:
            score -= 4
            models.append("🧪 自我催化(逆向): 空头排列 + 绿柱, 下跌自我强化, 别用感觉抄底, 等右侧企稳")
        else:
            models.append("🧪 趋势胶着: 多空力矩平衡, 等方向明朗 (避免 #4 急于下结论)")

    # —— 锚定/对比误判 (价格贴近布林上下轨) ——
    if price is not None and up is not None and low is not None:
        if price >= up:
            biases.append("⚠️ #10 锚定/光环: 突破布林上轨, 易被『还能涨』的近期生动行情 (#18 易得性) 带偏")
        elif price <= low:
            models.append("📉 跌破布林下轨: 统计极值区, 概率上偏向均值回归 (数学·赔率)")

    # —— 数学·复利 (长期赛道质量 → 是否值得用复利去等) ——
    moat = _moat_by_sector(name)
    if any(k in moat for k in ["宽护城河", "成长中", "新物种", "国产替代"]):
        score += 6
        models.append(f"➗ 复利(数学): 赛道具成长性, 是『时间的朋友』, 适合在低位用复利思维长持 — {moat}")
    else:
        models.append(f"🧬 达尔文(生物): {moat}")

    # —— 情绪面 (币圈恐慌贪婪 / 散户情绪) 叠加心理学读数 ——
    if sentiment:
        s = str(sentiment)
        if any(k in s for k in ["Greed", "贪婪", "Extreme Greed"]):
            score -= 6
            biases.append(f"⚠️ #15 社会认同: 市场情绪『{s}』偏贪婪, 逆向需警惕")
        elif any(k in s for k in ["Fear", "恐慌", "Extreme Fear"]):
            score += 6
            biases.append(f"✅ 逆向: 市场情绪『{s}』偏恐慌, 别人恐惧时往往是赔率友好区")

    # —— Lollapalooza: 多模型同向叠加 → 信号放大 ——
    bull_stack = (dd is not None and dd < -15) + (rsi is not None and rsi < 30) + \
                 (macd is not None and ma5 is not None and ma60 is not None and macd > 0 and ma5 > ma60)
    bear_stack = (dd is not None and dd > -8) + (rsi is not None and rsi > 70) + \
                 (macd is not None and ma5 is not None and ma60 is not None and macd < 0 and ma5 < ma60)
    lolla = ""
    if bull_stack >= 2:
        score += 8
        lolla = "🎰 Lollapalooza(多因素共振·偏多): 折价+超卖/企稳多重利好叠加, 合力放大 → 重点逆向候选"
    elif bear_stack >= 2:
        score -= 8
        lolla = "🎰 Lollapalooza(多因素共振·偏空): 高位+超买/转弱多重风险叠加, 合力放大 → 别贪、先减"

    score = max(0, min(100, score))

    # —— 逆向思考 (Invert): 给一句"怎样会死"的反向拷问 ——
    if "偏空" in verdict or bear_stack >= 2:
        invert = "逆向拷问: 『如果我现在满仓追进, 最可能怎么亏?』→ 答案是追高被套。故反着做: 不追、等回调。"
        munger = "🟠 别干蠢事: 高位勿追, 控制仓位, 等安全边际。"
    elif "偏多" in verdict or bull_stack >= 2:
        invert = "逆向拷问: 『如果我现在因恐慌不敢买, 最可能错过什么?』→ 错过低位筹码。故反着做: 分批、敢于逆向。"
        munger = "🟢 好赛道 + 好价格: 在别人恐惧时分批, 用复利与安全边际站在赔率一边。"
    else:
        invert = "逆向拷问: 『这笔交易最大的隐藏风险是什么?』→ 方向不明时的频繁操作。故反着做: 少动、等信号。"
        munger = "🟡 能力圈内耐心等待: 没有胖球不挥棒, 现金也是仓位。"

    return {
        "name": name, "ok": True, "score": int(score),
        "moat": moat, "models": models, "biases": biases,
        "lolla": lolla, "invert": invert, "munger": munger,
        "rsi": rsi, "dd": dd, "verdict": verdict,
    }


# ==========================================================================
#   三、Excel 渲染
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


def _merged(ws, r, text, S, fill=None, color="222222", bold=False, size=11, h=18, align="left"):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value=text)
    if fill:
        c.fill = S["Fill"]("solid", fgColor=fill)
    c.font = S["Font"](bold=bold, size=size, color=color)
    c.alignment = S["LEFT"] if align == "left" else S["CENTER"]
    ws.row_dimensions[r].height = h
    return r + 1


def _score_fill(score: int) -> str:
    if score >= 65:
        return "C6EFCE"   # 绿: 赔率友好/逆向候选
    if score >= 45:
        return "FFEB9C"   # 黄: 中性
    return "FFC7CE"       # 红: 追高/风险


def build_munger_sheet(wb, holdings_rows: List[dict],
                       crypto_sentiment: Optional[str] = None) -> None:
    """
    追加「🧠 芒格多元思维模型」页。
    holdings_rows: ai final.py 里收集的 [{name, ana, ...}], 复用其已算指标。
    crypto_sentiment: 币圈恐慌贪婪指数串 (给加密标的叠加情绪面)。
    """
    S = _styler()
    ws = wb.create_sheet("🧠 芒格思维模型")
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCD", [22, 14, 14, 74]):
        ws.column_dimensions[col].width = w

    # —— 大标题 ——
    ws.merge_cells("A1:D1")
    t = ws["A1"]
    t.value = (f"🧠 查理·芒格 多元思维模型决策格栅  ·  生成于 "
               f"{datetime.now().strftime('%Y-%m-%d %H:%M')}")
    t.font = S["Font"](bold=True, size=14, color="FFFFFF")
    t.fill = S["Fill"]("solid", fgColor="1F4E78"); t.alignment = S["CENTER"]
    ws.row_dimensions[1].height = 30
    r = 2
    r = _merged(ws, r, "『要带着多元思维模型的格栅去看世界; 手里只有锤子的人, 看什么都像钉子。』—— 查理·芒格",
                S, color="C55A11", size=10)
    r = _merged(ws, r, "本页把技术页的指标重新喂进跨学科格栅 (数学·物理·化学·生物·工程·经济·心理学) + 逆向思考, "
                       "输出『当下该防哪种心理误判 + 逆向纠偏』。软科学与心理学权重最高。", S, color="666666", size=9, h=26)
    r += 1

    # —— 模型速查条 ——
    r = _merged(ws, r, "🧰 多元思维模型格栅 (本页所挂的核心模型)", S, fill="375623", color="FFFFFF", bold=True, size=12, h=22)
    grid = [
        "➗ 数学: 复利 (时间的朋友) · 概率与期望值 (赔率思维)",
        "⚛️ 物理: 临界点 (tipping point) · 倾覆力矩 (杠杆/失衡)",
        "🧪 化学: 自我催化 (趋势自我强化)",
        "🧬 生物: 达尔文综合 (护城河·适者生存)",
        "🛠️ 工程: 冗余备份 = 安全边际 (留子弹·分批)",
        "💰 经济: 规模优势 · 能力圈 (不懂不做)",
        "🧠 心理学: 人类误判心理学 25 种偏误 (软科学核心, 权重最高)",
        "🔄 方法论: 逆向思考 (Invert, always invert) —— 先想怎样会死",
    ]
    for g in grid:
        r = _merged(ws, r, "   " + g, S, size=10)
    r += 1

    # —— 心理学 25 误判清单 ——
    r = _merged(ws, r, "🧠 人类误判心理学 · 25 种认知偏误清单 (芒格: 投资最该补的软科学)", S,
                fill="7030A0", color="FFFFFF", bold=True, size=12, h=22)
    # 两列排版塞进 A:D
    half = (len(MISJUDGMENT_25) + 1) // 2
    for i in range(half):
        left = MISJUDGMENT_25[i]
        right = MISJUDGMENT_25[i + half] if i + half < len(MISJUDGMENT_25) else ""
        ws.cell(row=r, column=1, value="  " + left).font = S["Font"](size=9)
        ws.cell(row=r, column=1).alignment = S["LEFT"]
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(row=r, column=3, value="  " + right).font = S["Font"](size=9)
        ws.cell(row=r, column=3).alignment = S["LEFT"]
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        ws.row_dimensions[r].height = 15
        r += 1
    r += 1

    # —— 逐标的格栅分析 ——
    r = _merged(ws, r, "🔬 逐标的多模型格栅扫描 (决策理性度评分 + 当下该防的误判 + 逆向纠偏)", S,
                fill="C00000", color="FFFFFF", bold=True, size=12, h=22)

    sent_kw = ("比特币", "以太坊", "BTC", "ETH")
    analyses = []
    for row in holdings_rows:
        name = row.get("name", "")
        ana = row.get("ana")
        sent = crypto_sentiment if any(k in name for k in sent_kw) else None
        analyses.append(analyze_one(name, ana, sent))

    # 评分从高到低 (赔率友好/逆向候选排前面)
    ok = [a for a in analyses if a.get("ok")]
    bad = [a for a in analyses if not a.get("ok")]
    ok.sort(key=lambda a: a["score"], reverse=True)

    for a in ok:
        # 标的标题条 (按评分着色)
        head = (f"📌 {a['name']}   决策理性度: {a['score']}/100   "
                f"(RSI {a['rsi']:.0f} · 回撤 {a['dd']:+.0f}%)   {a['munger']}")
        r = _merged(ws, r, head, S, fill=_score_fill(a["score"]), bold=True, size=11, h=24)
        # 模型读数
        for m in a["models"]:
            r = _merged(ws, r, "   " + m, S, size=10)
        # 心理误判预警
        for b in a["biases"]:
            col = "C00000" if "⚠️" in b else "375623"
            r = _merged(ws, r, "   " + b, S, color=col, size=10)
        # Lollapalooza
        if a["lolla"]:
            r = _merged(ws, r, "   " + a["lolla"], S, color="7030A0", bold=True, size=10)
        # 逆向拷问
        r = _merged(ws, r, "   🔄 " + a["invert"], S, color="1F4E78", size=10, h=20)
        # 间隔
        ws.row_dimensions[r].height = 6
        r += 1

    for a in bad:
        r = _merged(ws, r, f"📌 {a['name']}: 数据不足, 无法套用格栅 (需至少 26 根日K)", S,
                    color="999999", size=10)

    r += 1
    r = _merged(ws, r, "结语: 芒格说『反过来想, 总是反过来想』。本页不预测涨跌, 只帮你在下单前识别"
                       "自己正被哪种心理偏误推着走 —— 少犯大错, 长期自然跑赢。", S, color="999999", size=9, h=24)


# ==========================================================================
#   独立调试
# ==========================================================================
if __name__ == "__main__":
    demo = [
        {"name": "示例资源股", "ana": {"rsi": 28, "dd": -22, "macd": 0.1, "price": 30,
                                  "up": 35, "low": 29, "ma5": 30, "ma60": 31, "verdict": "🟢 偏多"}},
        {"name": "示例AI-ETF", "ana": {"rsi": 78, "dd": -3, "macd": 0.2, "price": 1.5,
                                      "up": 1.45, "low": 1.2, "ma5": 1.5, "ma60": 1.3, "verdict": "🔴 偏空"}},
    ]
    for d in demo:
        a = analyze_one(d["name"], d["ana"])
        print(f"\n{a['name']}  得分 {a['score']}  {a['munger']}")
        for m in a["models"]:
            print("  ", m)
        for b in a["biases"]:
            print("  ", b)
        print("  ", a["invert"])
