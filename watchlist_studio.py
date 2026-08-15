# -*- coding: utf-8 -*-
# ==========================================================================
#   AlphaDesk · 阿尔法终端 · 标的指挥中心 (watchlist_studio.py)
#   —— 原「加标的」的 iOS 液态玻璃版外壳。
#
#   设计：pywebview 原生窗口(WKWebView) + HTML/CSS 液态玻璃 UI。
#   底层架构不变：直接复用 manage_watchlist.py 的全部后端逻辑
#   （行情验证 / watchlist.json 读写 / 调 ai final.py / 调 sentiment_engine.py）。
#   仅重做界面外观与交互，功能一一对应。
#
#   为什么换掉 tkinter：① tkinter 在 macOS 常开在后台、Dock 点了「打不开」；
#   pywebview 走原生窗口会正确弹到最前。② tkinter 做不了液态玻璃。
# ==========================================================================
import os
import sys
import json
import subprocess

HERE = os.path.dirname(os.path.abspath(__file__))

# —— 复用原后端（底层架构不变）——
import manage_watchlist as mw   # noqa: E402

HTML_PATH = os.path.join(HERE, "watchlist_studio.html")
SENTI_CACHE = os.path.join(HERE, "sentiment_last.json")   # 上次情绪面板结果（打开即看，不必重跑）
BOARD_CACHE = os.path.join(HERE, "board_last.json")        # 上次看板结果


class Api:
    """暴露给前端 JS 的接口，全部转调 manage_watchlist 的既有逻辑。"""

    # 行情验证（与原「🔍 搜索验证」同款）
    def search(self, category, code, name):
        try:
            return mw.resolve_and_validate(category, code, name)
        except Exception as e:
            return {"ok": False, "msg": f"验证异常：{e}"}

    # 读清单
    def list(self):
        return mw.load_watchlist()

    # 执行三选一（与原 on_go 逻辑一致）
    def execute(self, action, name, code, market, kind, category):
        did = []
        items = mw.load_watchlist()
        if action in ("pool", "both"):
            dup = any((it.get("name") == name or it.get("code") == code) for it in items)
            if dup:
                if action == "pool":
                    return {"ok": False, "msg": f"「{name}」已在清单里了", "items": items}
            else:
                items.append({"name": name, "code": code, "market": market,
                              "kind": kind, "category": category or "other"})
                mw.save_watchlist(items)
                did.append("已加入清单")
        if action in ("single", "both"):
            if self._run_single(name, code, kind, market):
                did.append("已启动单标的分析")
        return {"ok": bool(did), "did": did, "items": mw.load_watchlist(),
                "msg": "" if did else "没有可执行的动作"}

    def delete(self, code):
        items = [it for it in mw.load_watchlist() if it.get("code") != code]
        mw.save_watchlist(items)
        return {"items": items}

    def refresh_names(self):
        items = mw.load_watchlist()
        changed = 0
        for it in items:
            if it.get("kind") == "crypto" or mw._has_cjk(it.get("name", "")):
                continue
            cn = mw._chinese_name(it.get("code", ""))
            if cn and cn != it.get("name"):
                it["name"] = cn
                changed += 1
        if changed:
            mw.save_watchlist(items)
        msg = (f"✓ 已把 {changed} 个英文名换成中文" if changed
               else "中文名已是最新（美股/指数无中文名）")
        return {"items": items, "msg": msg}

    # 生成总看板（ai final.py 全量）
    def run_board(self):
        try:
            subprocess.Popen([sys.executable, mw.ENGINE_PATH], cwd=HERE)
            return {"ok": True, "msg": "看板生成中，跑完桌面弹出 Excel"}
        except Exception as e:
            return {"ok": False, "msg": f"启动失败：{e}"}

    # 情绪面板（旧：后台出 Excel，保留兜底）
    def run_sentiment(self):
        try:
            subprocess.Popen([sys.executable, mw.SENTIMENT_PATH], cwd=HERE)
            return {"ok": True, "msg": "情绪分析中，跑完桌面弹出 Market_Sentiment.xlsx"}
        except Exception as e:
            return {"ok": False, "msg": f"启动失败：{e}"}

    # 🌡️ 情绪面板 · 在 app 内跑引擎并返回结构化数据（带扫描进度回调）
    def run_sentiment_data(self):
        try:
            import sentiment_engine as se
        except Exception as e:
            return {"error": f"情绪引擎加载失败：{e}"}

        def prog(p, label):
            win = getattr(self, "window", None)
            if win is not None:
                try:
                    win.evaluate_js("window.__setProgress && window.__setProgress(%d,%s)"
                                    % (int(p), json.dumps(label, ensure_ascii=False)))
                except Exception:
                    pass
        try:
            rep = se.build_sentiment_report(verbose=False, progress=prog)
            self._last_report = rep
            safe = json.loads(json.dumps(rep, default=str))   # 转成纯 JSON 安全对象
            try:                                              # 存缓存：打开即看、重扫才覆盖
                with open(SENTI_CACHE, "w", encoding="utf-8") as f:
                    json.dump(safe, f, ensure_ascii=False)
            except Exception:
                pass
            return safe
        except Exception as e:
            return {"error": f"扫描失败：{e}"}

    # 读上次缓存的情绪面板（app 打开就能直接看，不用重跑）
    def get_cached_sentiment(self):
        try:
            with open(SENTI_CACHE, "r", encoding="utf-8") as f:
                rep = json.load(f)
            self._last_report = rep
            return rep
        except Exception:
            return {"none": True}

    # 把上次的情绪报告导出成 Excel（复用现有导出，Peter 爱的那套）
    def export_sentiment_excel(self):
        rep = getattr(self, "_last_report", None)
        if not rep:
            return {"ok": False, "msg": "请先生成情绪面板"}
        try:
            import sentiment_engine as se
            path = se.generate_excel(rep, open_after=True)
            return {"ok": True, "msg": "已导出并打开：" + os.path.basename(path)}
        except Exception as e:
            return {"ok": False, "msg": f"导出失败：{e}"}

    # 📊 生成看板 · 在 app 内分析全部标的并返回结构化数据（带进度）
    def run_board_data(self):
        import importlib.util
        import datetime as _dt
        try:
            spec = importlib.util.spec_from_file_location("ai_final", os.path.join(HERE, "ai final.py"))
            m = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(m)
        except Exception as e:
            return {"error": f"看板引擎加载失败：{e}"}

        def prog(p, label):
            win = getattr(self, "window", None)
            if win is not None:
                try:
                    win.evaluate_js("window.__setProgress && window.__setProgress(%d,%s)"
                                    % (int(p), json.dumps(label, ensure_ascii=False)))
                except Exception:
                    pass

        specs = []   # (name, code, market, kind)
        for n, (c, mk) in m.ASSETS.items():
            specs.append((n, c, mk, "stock"))
        for n, (c, mk) in getattr(m, "INDEX", {}).items():
            specs.append((n, c, mk, "index"))
        for n, s in m.CRYPTO.items():
            specs.append((n, s, "币圈", "crypto"))

        try:
            import sentiment_engine as se
        except Exception:
            se = None
        import time as _t
        from concurrent.futures import ThreadPoolExecutor, as_completed
        total = max(len(specs), 1)
        _t0 = _t.time()

        def _analyze_one(spec):
            """抓单个标的（供线程池并行调用，只做 I/O，不碰 UI）。成功返回 row，失败返回 None。"""
            n, c, mk, kind = spec
            try:
                secid = se.stock_code_to_secid(c) if (se and kind != "crypto") else None
                if secid:
                    # ⭐ A股/港股：价格+涨跌 em_quote(3源准)；技术面 em_kline收盘价+_quick_ta(都最稳)。
                    #    不碰 yfinance(对中国资产全错)、不碰易限流的OHLC(看板不显示蜡烛)。
                    q = se.em_quote(secid)
                    kcloses = [cl for (_d, cl, _a) in se.em_kline(secid, 120)]
                    ta = _quick_ta(kcloses)
                    price = q.get("price") if q.get("price") else (kcloses[-1] if kcloses else None)
                    if price is None:
                        return None
                    if q.get("price") is not None:
                        chg = q.get("chg_pct")
                    else:
                        chg = (kcloses[-1] / kcloses[-2] - 1) * 100 if len(kcloses) >= 2 else None
                    rsi = ta.get("rsi") if ta else None
                    macd = ta.get("macd") if ta else None
                    dd = ta.get("dd") if ta else None
                    trend = ta.get("trend") if ta else ""
                    verdict = ta.get("verdict") if ta else "🔵 技术面数据获取中"
                    golden = False
                else:
                    # 美股(yfinance) / 币圈(ccxt) → 原引擎分析
                    df = m.fetch_crypto_okx(c) if kind == "crypto" else m.fetch_stock(c)
                    ana = m.analyze_asset(df)
                    if not ana or df is None:
                        return None
                    closes = list(df["Close"].dropna())
                    price = ana.get("price")
                    chg = (closes[-1] / closes[-2] - 1) * 100 if len(closes) >= 2 else None
                    rsi = ana.get("rsi"); macd = ana.get("macd"); dd = ana.get("dd")
                    trend = ana.get("trend"); verdict = ana.get("verdict")
                    golden = bool(m.detect_golden_signal(df))

                cat = m._category_of(n) if hasattr(m, "_category_of") else "other"
                if kind == "index":
                    cat = "index_etf"
                return {"name": n, "code": c, "market": mk, "category": cat, "kind": kind,
                        "price": price, "chg": chg, "rsi": rsi, "macd": macd, "candle": "",
                        "trend": trend, "verdict": verdict, "dd": dd, "golden": golden}
            except Exception:
                return None

        # ⚡ 并行抓取：全是 HTTP I/O，串行时每个 3~5s、30+ 标的必爆 100s 预算被砍半；
        #    8 线程≈5 倍速，几十个标的十几秒抓完，不再"很多爬不到就不显示"。150s 硬预算兜底。
        results = {}
        done = 0
        with ThreadPoolExecutor(max_workers=8) as ex:
            futs = {ex.submit(_analyze_one, sp): i for i, sp in enumerate(specs)}
            for fut in as_completed(futs):
                i = futs[fut]
                done += 1
                prog(int(done / total * 96), "◈ 分析 " + specs[i][0])
                r = None
                try:
                    r = fut.result()
                except Exception:
                    r = None
                if r is not None:
                    results[i] = r
                if _t.time() - _t0 > 150:      # 兜底：被限流也绝不卡死，用已抓到的
                    prog(96, "◈ 部分行情限流，已用抓到的 %d 个" % len(results))
                    break
        rows = [results[i] for i in sorted(results)]   # 保持原始展示顺序
        prog(98, "◈ 抓取财经要闻 · 智囊研判")
        news = []
        try:
            import sentiment_engine as se
            news = se._news_sina()[:16] or se._news_eastmoney()[:16]
        except Exception:
            pass
        prog(100, "✓ 看板分析完成")
        rep = {"date": _dt.date.today().strftime("%Y-%m-%d"),
               "ts": _dt.datetime.now().strftime("%Y-%m-%d %H:%M"), "rows": rows, "news": news}
        self._last_board = rep
        safe = json.loads(json.dumps(rep, default=str))
        try:
            with open(BOARD_CACHE, "w", encoding="utf-8") as f:
                json.dump(safe, f, ensure_ascii=False)
        except Exception:
            pass
        return safe

    def get_cached_board(self):
        try:
            with open(BOARD_CACHE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {"none": True}

    # 首页市场速览：主要指数点位+涨跌 + 头条新闻（多源，较快）
    def get_market_strip(self):
        try:
            import sentiment_engine as se
        except Exception as e:
            return {"indices": [], "news": [], "error": str(e)}
        out = {"indices": [], "news": []}
        idx = [("上证指数", "1.000001"), ("深证成指", "0.399001"), ("创业板指", "0.399006"),
               ("科创50", "1.000688"), ("沪深300", "1.000300"),
               ("恒生指数", "100.HSI"), ("恒生科技", "124.HSTECH")]
        for nm, sid in idx:
            try:
                q = se.em_quote(sid)
                if q and q.get("price"):
                    out["indices"].append({"name": nm, "price": q["price"], "chg": q.get("chg_pct")})
            except Exception:
                pass
        for nm, tk in [("纳斯达克", "^IXIC"), ("标普500", "^GSPC"), ("VIX恐慌", "^VIX"),
                       ("黄金", "GC=F"), ("比特币", "BTC-USD")]:
            try:
                s = se.yf_close(tk, "5d")
                if s is not None and len(s) >= 2:
                    out["indices"].append({"name": nm, "price": float(s.iloc[-1]),
                                           "chg": float((s.iloc[-1] / s.iloc[-2] - 1) * 100)})
            except Exception:
                pass
        try:
            out["news"] = se._news_sina()[:12] or se._news_eastmoney()[:12]
        except Exception:
            pass
        return out

    # 全屏切换
    def toggle_fullscreen(self):
        try:
            self.window.toggle_fullscreen()
            return {"ok": True}
        except Exception as e:
            return {"ok": False, "msg": str(e)}

    def _run_single(self, name, code, kind, market):
        try:
            subprocess.Popen([sys.executable, mw.ENGINE_PATH, "--single",
                              name, code, kind, market], cwd=HERE)
            return True
        except Exception:
            return False


def _quick_ta(closes):
    """从收盘价算 RSI/MACD/回撤/趋势/研判（RSI·MACD 只需收盘价，最稳）。"""
    try:
        import pandas as pd
        s = pd.Series([float(x) for x in closes if x])
        if len(s) < 20:
            return None
        delta = s.diff()
        gain = delta.clip(lower=0).rolling(14).mean()
        loss = (-delta.clip(upper=0)).rolling(14).mean()
        rsi = float((100 - 100 / (1 + gain / (loss + 1e-9))).iloc[-1])
        dif = s.ewm(span=12, adjust=False).mean() - s.ewm(span=26, adjust=False).mean()
        dea = dif.ewm(span=9, adjust=False).mean()
        macd = float((dif.iloc[-1] - dea.iloc[-1]) * 2)
        ma5 = float(s.rolling(5).mean().iloc[-1])
        ma60 = float(s.rolling(60).mean().iloc[-1]) if len(s) >= 60 else float(s.mean())
        dd = float((s.iloc[-1] / s.max() - 1) * 100)
        last = float(s.iloc[-1])
        if last > ma5 and ma5 > ma60 and macd > 0:
            verdict = "🟢 偏多, 均线多头排列"
        elif last < ma5 and ma5 < ma60 and macd < 0:
            verdict = "🔴 偏空, 注意风险控制"
        elif rsi > 70:
            verdict = "🔴 偏空, 超买回调风险"
        elif rsi < 30:
            verdict = "🟢 偏多, 超卖或反弹"
        else:
            verdict = "🟡 中性, 震荡区间高抛低吸"
        trend = "多头排列, 顺势可持有" if ma5 > ma60 else "空头排列, 反弹减磅"
        return {"rsi": rsi, "macd": macd, "dd": dd, "trend": trend, "verdict": verdict}
    except Exception:
        return None


def _load_html():
    with open(HTML_PATH, "r", encoding="utf-8") as f:
        return f.read()


def _run_tk_fallback():
    """pywebview 不可用时，回退到原 tkinter 界面，保证『永远打得开』。"""
    import tkinter as tk
    root = tk.Tk()
    mw.App(root)
    root.mainloop()


APP_NAME = "Alpha"


def _brand_menubar():
    """菜单栏加粗应用名 = mainBundle 的 CFBundleName。
    进程被 exec 成外部 python 后 mainBundle 变成 Python 框架（于是显示 "Python"），
    这里在 NSApplication 初始化前把 CFBundleName 注入 info 字典 → 菜单栏显示 AlphaDesk。
    pywebview 的「关于/隐藏/退出 XXX」也读同一个键，一并正名。
    必须在 import webview 之前调用。"""
    try:
        from Foundation import NSBundle
        b = NSBundle.mainBundle()
        info = b.localizedInfoDictionary() or b.infoDictionary()
        info["CFBundleName"] = APP_NAME
        info["CFBundleDisplayName"] = APP_NAME
    except Exception:
        pass


def _brand_dock_icon():
    """Dock 图标换成 AlphaDesk 自制图标（而非通用 Python 火箭）。"""
    try:
        from AppKit import NSApplication, NSImage
        png = os.path.join(HERE, "assets", "appicon.png")
        if os.path.exists(png):
            img = NSImage.alloc().initByReferencingFile_(png)
            if img is not None:
                NSApplication.sharedApplication().setApplicationIconImage_(img)
    except Exception:
        pass


def _style_titlebar():
    """把 macOS 白色标题栏改成暗色透明、无标题，融入贾维斯深色界面（去掉突兀白边）。"""
    try:
        from AppKit import NSApp, NSAppearance, NSColor
        c = NSColor.colorWithSRGBRed_green_blue_alpha_(3 / 255.0, 10 / 255.0, 15 / 255.0, 1.0)
        for w in NSApp.windows():
            try:
                w.setTitlebarAppearsTransparent_(True)   # 标题栏透明→显窗口暗底
                w.setTitleVisibility_(1)                 # NSWindowTitleHidden 不显示标题字
                w.setBackgroundColor_(c)                 # 暗底(与界面同色,无缝)
                w.setAppearance_(NSAppearance.appearanceNamed_("NSAppearanceNameDarkAqua"))
            except Exception:
                pass
    except Exception:
        pass


def _post_start():
    """GUI 起来后在主线程给窗口做暗色标题栏处理。"""
    try:
        from PyObjCTools import AppHelper
        import time
        time.sleep(0.35)
        AppHelper.callAfter(_style_titlebar)
    except Exception:
        pass


def main():
    _brand_menubar()          # 必须在 import webview / NSApplication 之前
    try:
        import webview
    except Exception:
        print("⚠️ 未装 pywebview，回退 tkinter 界面")
        return _run_tk_fallback()

    _brand_dock_icon()
    api = Api()
    win = webview.create_window(
        APP_NAME,
        html=_load_html(),
        js_api=api,
        width=1280, height=760,          # 16:9 贾维斯指挥中心（可全屏、可缩小）
        min_size=(920, 600),
        background_color="#04070E",
        text_select=False,
    )
    api.window = win                     # 供进度回调 / 全屏切换用
    # 不用 vibrancy：界面自带深色渐变底 + CSS backdrop-filter 玻璃，vibrancy 反而可能
    # 让 WKWebView 透出纯黑。start 后在主线程处理暗色标题栏。
    webview.start(_post_start)


if __name__ == "__main__":
    main()
