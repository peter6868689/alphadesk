# -*- coding: utf-8 -*-
# ==========================================================================
#   Peter 自选标的管理器 · 带搜索栏的小窗口 (manage_watchlist.py)
#   作用：不用改代码就能加标的。
#       输代码 → 「🔍 搜索验证」→ 能抓到行情就 ✅（带出名字+现价）→「➕ 添加」
#       添加的标的写进 watchlist.json，下次跑「ai final.py」Excel 里就自动多出来。
#   依赖：tkinter(自带) + yfinance + ccxt（项目里已装）
#   启动：.venv/bin/python "manage_watchlist.py"
# ==========================================================================
import os
import sys
import json
import threading
import subprocess

import tkinter as tk
from tkinter import ttk, messagebox

try:
    import yfinance as yf
except Exception:
    yf = None
try:
    import ccxt
except Exception:
    ccxt = None
try:
    import requests
except Exception:
    requests = None

HERE = os.path.dirname(os.path.abspath(__file__))
WATCHLIST_PATH = os.path.join(HERE, "watchlist.json")
ENGINE_PATH = os.path.join(HERE, "ai final.py")
SENTIMENT_PATH = os.path.join(HERE, "sentiment_engine.py")   # 情绪引擎（独立面板）


# ==========================================================================
#   行情验证底座（与 ai final.py 同款逻辑的精简版，只为"能不能抓到"做校验）
# ==========================================================================
def _normalize_hk(code):
    """港股代码掰成雅虎认的 4 位格式：00981.HK -> 0981.HK"""
    if isinstance(code, str) and code.upper().endswith(".HK"):
        num = code.upper().replace(".HK", "").lstrip("0")
        return num.zfill(4) + ".HK"
    return code


def _chinese_name(code):
    """用腾讯行情接口查 A股/港股中文名（雅虎给的是英文，这里换成中文更好认）。
    美股/指数等没有中文名 → 返回 None，让上层退回英文名。"""
    if requests is None:
        return None
    c = (code or "").strip().upper()
    if c.endswith(".SS"):
        q = "sh" + c[:-3]
    elif c.endswith(".SZ"):
        q = "sz" + c[:-3]
    elif c.endswith(".BJ"):
        q = "bj" + c[:-3]
    elif c.endswith(".HK"):
        q = "hk" + c[:-3].zfill(5)          # 腾讯港股用 5 位：0700 -> 00700
    else:
        return None                          # 美股 / 指数(^...) 无中文名
    try:
        r = requests.get("http://qt.gtimg.cn/q=" + q, timeout=6,
                         headers={"User-Agent": "Mozilla/5.0"})
        r.encoding = "gbk"                    # 腾讯返回 GBK 编码
        t = r.text
        if '="' in t:                        # v_sh600519="1~贵州茅台~600519~...";
            body = t.split('="', 1)[1].split('"')[0]
            parts = body.split("~")
            name = parts[1].strip() if len(parts) > 1 else ""
            return name or None
    except Exception:
        return None
    return None


def _has_cjk(s):
    """串里是否含中文字符（用来判断名字是不是已经是中文）。"""
    return any("一" <= ch <= "鿿" for ch in (s or ""))


def _hk_price_tencent(code):
    """港股腾讯实时价兜底（雅虎不收的杠杆/反向 ETP 等，如 07709）。失败 None。"""
    if requests is None:
        return None
    num = str(code).upper().replace(".HK", "").lstrip("0").zfill(5)
    try:
        r = requests.get("http://qt.gtimg.cn/q=hk" + num, timeout=6,
                         headers={"User-Agent": "Mozilla/5.0"})
        r.encoding = "gbk"
        body = r.text.split('="', 1)[1].split('"')[0]   # v_hk07709="100~XL二南方海力士~07709~146.8~..."
        parts = body.split("~")
        return float(parts[3]) if len(parts) > 3 and parts[3] else None
    except Exception:
        return None


def _fetch_stock_quick(code):
    """抓最近几天日K，只为验证 + 取现价。成功返回现价(float)，失败 None。
    港股雅虎抓不到时用腾讯兜底（杠杆/反向 ETP 等）。"""
    if yf is not None:
        try:
            df = yf.download(code, period="5d", interval="1d",
                             auto_adjust=False, progress=False)
            if df is not None and not df.empty:
                if hasattr(df.columns, "get_level_values"):
                    try:
                        df.columns = df.columns.get_level_values(0)
                    except Exception:
                        pass
                return float(df["Close"].dropna().iloc[-1])
        except Exception:
            pass
    if str(code).upper().endswith(".HK"):       # 港股兜底走腾讯
        return _hk_price_tencent(code)
    return None


def _fetch_crypto_quick(symbol):
    """OKX→币安→Gate→Kraken 依次试，第一个成功即返回现价；全失败 None。"""
    if ccxt is None:
        return None
    for ex_id in ("okx", "binance", "gateio", "kraken"):
        try:
            ex = getattr(ccxt, ex_id)({'timeout': 8000, 'enableRateLimit': True})
            ohlcv = ex.fetch_ohlcv(symbol, timeframe="1d", limit=2)
            if ohlcv:
                return float(ohlcv[-1][4])  # 收盘价
        except Exception:
            continue
    return None


def _lookup_name(code):
    """尽力从雅虎拿个名字当默认显示名；拿不到就用代码本身。"""
    if yf is None:
        return code
    try:
        info = yf.Ticker(code).get_info()
        return info.get("longName") or info.get("shortName") or code
    except Exception:
        return code


def resolve_and_validate(category, raw, custom_name):
    """核心：识别 + 验证。返回 dict（含 category，给持仓页分组用）。
    category: index_etf / tech_ai / resource / crypto；crypto→按币搜，其余→按股票搜。
    """
    kind = "crypto" if category == "crypto" else "stock"
    raw = (raw or "").strip()
    custom_name = (custom_name or "").strip()
    if not raw:
        return {"ok": False, "msg": "请先输入代码"}

    # -------- 币圈 --------
    if kind == "crypto":
        s = raw.upper().replace(" ", "")
        if "/" not in s:
            s = s + "/USDT"   # 只输 SOL 自动补成 SOL/USDT
        price = _fetch_crypto_quick(s)
        if price is None:
            return {"ok": False,
                    "msg": f"❌ 没找到「{s}」\n（试试标准写法，如 SOL/USDT、DOGE/USDT）"}
        name = custom_name or s
        return {"ok": True, "kind": "crypto", "category": "crypto", "name": name, "code": s,
                "market": "币圈", "price": price,
                "msg": f"✅ 找到了！{name}\n交易对 {s}   现价 {price:,.4f}"}

    # -------- 股票 / ETF / 指数 --------
    up = raw.upper()
    if up.endswith((".SS", ".SZ", ".HK")):
        cands = [_normalize_hk(up)]
    elif raw.isdigit() and len(raw) == 6:
        f = raw[0]                                # 按首位定上海/深圳，另一所兜底
        if f in "03":                             # 0深主板 / 3创业板
            cands = [raw + ".SZ", raw + ".SS"]
        elif f == "1":                            # 1 深圳基金ETF(15x/16x)
            cands = [raw + ".SZ", raw + ".SS"]
        elif f in "84":                           # 8/4 北交所
            cands = [raw + ".BJ", raw + ".SS", raw + ".SZ"]
        else:                                     # 6沪主板/科创 · 5沪基金ETF · 9沪B股
            cands = [raw + ".SS", raw + ".SZ"]
    elif raw.isdigit() and 1 <= len(raw) <= 5:
        cands = [_normalize_hk(raw + ".HK")]      # 短数字：当港股试
    else:
        cands = [up]                              # 美股/指数：AAPL、^GSPC、^N225 …

    for c in cands:
        price = _fetch_stock_quick(c)
        if price is not None:
            if c.upper().endswith((".SS", ".SZ")):
                market = "A股"
            elif c.upper().endswith(".HK"):
                market = "港股"
            elif c.startswith("^"):
                market = "指数"
            else:
                market = "美股"
            name = custom_name or _chinese_name(c) or _lookup_name(c)
            return {"ok": True, "kind": "stock", "category": category, "name": name, "code": c,
                    "market": market, "price": price,
                    "msg": f"✅ 找到了！{name}\n代码 {c}（{market}）   现价 {price:,.3f}"}

    return {"ok": False,
            "msg": f"❌ 没找到「{raw}」\nA股填6位(600519)，港股填代码(0700.HK)，\n"
                   f"美股/指数填代号(AAPL / ^GSPC)"}


# ==========================================================================
#   watchlist.json 读写
# ==========================================================================
def load_watchlist():
    try:
        with open(WATCHLIST_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, list) else []
    except FileNotFoundError:
        return []
    except Exception:
        return []


def save_watchlist(items):
    with open(WATCHLIST_PATH, "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False, indent=2)


# ==========================================================================
#   图形界面
# ==========================================================================
class App:
    def __init__(self, root):
        self.root = root
        self.pending = None          # 验证通过、等待添加的标的
        self.items = load_watchlist()

        root.title("📋 Peter 自选标的管理器")
        root.geometry("620x720")
        root.configure(bg="#F4F6F8")

        pad = {"padx": 14, "pady": 4}

        tk.Label(root, text="加新标的（不用改代码）", font=("PingFang SC", 17, "bold"),
                 bg="#F4F6F8", fg="#1F4E78").pack(anchor="w", padx=14, pady=(14, 2))
        tk.Label(root, text="输代码 → 搜索验证 → 选「加入清单／马上分析／两者都要」→ 执行",
                 font=("PingFang SC", 11), bg="#F4F6F8", fg="#666").pack(anchor="w", padx=14)

        # ---- 分类（同时决定按股票还是按币搜；Excel 持仓页据此分组）----
        self.category = tk.StringVar(value="tech_ai")
        kf = tk.Frame(root, bg="#F4F6F8"); kf.pack(anchor="w", **pad)
        tk.Label(kf, text="分类：", font=("PingFang SC", 12), bg="#F4F6F8").pack(side="left")
        for val, txt in [("index_etf", "指数/ETF"), ("tech_ai", "科技AI"),
                         ("resource", "资源大宗"), ("crypto", "加密货币")]:
            tk.Radiobutton(kf, text=txt, variable=self.category, value=val,
                           font=("PingFang SC", 12), bg="#F4F6F8").pack(side="left", padx=(0, 6))

        # ---- 搜索栏 ----
        sf = tk.Frame(root, bg="#F4F6F8"); sf.pack(fill="x", **pad)
        tk.Label(sf, text="代码：", font=("PingFang SC", 12), bg="#F4F6F8").pack(side="left")
        self.entry_code = tk.Entry(sf, font=("Menlo", 14), width=20)
        self.entry_code.pack(side="left", padx=(0, 8))
        self.entry_code.bind("<Return>", lambda e: self.on_search())
        self.btn_search = tk.Button(sf, text="🔍 搜索验证", font=("PingFang SC", 12, "bold"),
                                    command=self.on_search, bg="#2E86C1", fg="white",
                                    activebackground="#21618C", relief="flat", padx=10)
        self.btn_search.pack(side="left")

        # ---- 名称（可空）----
        nf = tk.Frame(root, bg="#F4F6F8"); nf.pack(fill="x", **pad)
        tk.Label(nf, text="名称：", font=("PingFang SC", 12), bg="#F4F6F8").pack(side="left")
        self.entry_name = tk.Entry(nf, font=("PingFang SC", 13), width=28)
        self.entry_name.pack(side="left", padx=(0, 8))
        tk.Label(nf, text="(可留空，自动获取)", font=("PingFang SC", 10),
                 bg="#F4F6F8", fg="#999").pack(side="left")

        # ---- 结果显示 ----
        self.result = tk.Label(root, text="先选分类 → A股填 600519 / 港股 0700.HK；选「加密货币」后填 SOL",
                               font=("PingFang SC", 13), bg="#FFFFFF", fg="#444",
                               width=58, height=4, relief="solid", bd=1, justify="left",
                               anchor="w", wraplength=540)
        self.result.pack(padx=14, pady=8)

        # ---- 三选一：验证通过后做什么 ----
        self.action = tk.StringVar(value="both")
        af = tk.LabelFrame(root, text=" 验证通过后 ", font=("PingFang SC", 11),
                           bg="#F4F6F8", fg="#1F4E78", padx=8, pady=2)
        af.pack(fill="x", padx=14, pady=(0, 4))
        for val, txt in [("both",   "✅ 加入清单 ＋ 马上分析这一个（默认）"),
                         ("single", "📈 只马上分析这一个（不加入清单）"),
                         ("pool",   "➕ 只加入清单（留着下次整体生成）")]:
            tk.Radiobutton(af, text=txt, variable=self.action, value=val,
                           font=("PingFang SC", 12), bg="#F4F6F8",
                           anchor="w", justify="left").pack(fill="x", anchor="w")
        self.btn_go = tk.Button(root, text="✅ 执行", font=("PingFang SC", 13, "bold"),
                                command=self.on_go, state="disabled", bg="#27AE60",
                                fg="white", activebackground="#1E8449", relief="flat", pady=6)
        self.btn_go.pack(fill="x", padx=14, pady=(0, 8))

        ttk.Separator(root).pack(fill="x", padx=14, pady=6)

        # ---- 当前清单 ----
        tk.Label(root, text="我的自选清单（这些会出现在 Excel 里）",
                 font=("PingFang SC", 13, "bold"), bg="#F4F6F8",
                 fg="#1F4E78").pack(anchor="w", padx=14)
        lf = tk.Frame(root, bg="#F4F6F8"); lf.pack(fill="both", expand=True, padx=14, pady=4)
        self.listbox = tk.Listbox(lf, font=("Menlo", 12), height=8,
                                  selectbackground="#AED6F1", activestyle="none")
        self.listbox.pack(side="left", fill="both", expand=True)
        sb = tk.Scrollbar(lf, command=self.listbox.yview); sb.pack(side="right", fill="y")
        self.listbox.config(yscrollcommand=sb.set)

        bf = tk.Frame(root, bg="#F4F6F8"); bf.pack(fill="x", padx=14, pady=(2, 8))
        tk.Button(bf, text="🗑 删除选中", font=("PingFang SC", 12), command=self.on_delete,
                  bg="#E74C3C", fg="white", activebackground="#B03A2E",
                  relief="flat", padx=10).pack(side="left")
        self.btn_cn = tk.Button(bf, text="🈶 刷新中文名", font=("PingFang SC", 12),
                                command=self.on_refresh_names, bg="#8E44AD", fg="white",
                                activebackground="#6C3483", relief="flat", padx=10)
        self.btn_cn.pack(side="left", padx=6)
        tk.Button(bf, text="📊 立即生成今日看板", font=("PingFang SC", 12, "bold"),
                  command=self.on_generate, bg="#1F4E78", fg="white",
                  activebackground="#163A5A", relief="flat", padx=10).pack(side="right")
        # 🌡️ 情绪面板：独立引擎，单独生成 Market_Sentiment.xlsx，绝不并进总看板
        tk.Button(bf, text="🌡️ 情绪面板", font=("PingFang SC", 12, "bold"),
                  command=self.on_sentiment, bg="#8B0000", fg="white",
                  activebackground="#6B0000", relief="flat", padx=10).pack(side="right", padx=6)

        self.status = tk.Label(root, text="就绪", font=("PingFang SC", 11),
                               bg="#E8EDF2", fg="#555", anchor="w")
        self.status.pack(fill="x", side="bottom")

        self.refresh_list()

    # ---------------- 搜索验证（放后台线程，界面不卡）----------------
    def on_search(self):
        raw = self.entry_code.get().strip()
        if not raw:
            self.set_result("请先输入代码", "#C0392B")
            return
        self.pending = None
        self.btn_go.config(state="disabled")
        self.btn_search.config(state="disabled", text="搜索中…")
        self.set_status("正在联网抓行情验证…")
        category = self.category.get()
        name = self.entry_name.get().strip()
        threading.Thread(target=self._search_worker, args=(category, raw, name), daemon=True).start()

    def _search_worker(self, category, raw, name):
        res = resolve_and_validate(category, raw, name)
        self.root.after(0, self._search_done, res)

    def _search_done(self, res):
        self.btn_search.config(state="normal", text="🔍 搜索验证")
        if res.get("ok"):
            self.pending = res
            self.set_result(res["msg"], "#1E7E34")
            self.btn_go.config(state="normal")
            if not self.entry_name.get().strip():
                self.entry_name.insert(0, res["name"])
            self.set_status("验证通过 → 选下面的动作，点「执行」")
        else:
            self.pending = None
            self.btn_go.config(state="disabled")
            self.set_result(res["msg"], "#C0392B")
            self.set_status("没找到，换个写法试试")

    # ---------------- 执行（按三选一动作）----------------
    def on_go(self):
        if not self.pending:
            return
        name = self.entry_name.get().strip() or self.pending["name"]
        code = self.pending["code"]
        market = self.pending["market"]
        kind = self.pending["kind"]
        category = self.pending.get("category", "other")
        action = self.action.get()
        did = []

        if action in ("pool", "both"):
            if self._add_to_pool(name, code, market, kind, category):
                did.append("已加入清单")
            elif action == "pool":
                return  # 只加入却已存在：弹窗提示过了，结束

        if action in ("single", "both"):
            if self._run_single(name, code, kind, market):
                did.append("已启动单标的分析")

        if did:
            self.entry_code.delete(0, "end")
            self.entry_name.delete(0, "end")
            self.pending = None
            self.btn_go.config(state="disabled")
            self.set_result("✅ " + " ＋ ".join(did) + f"：{name}", "#1E7E34")
            self.set_status("　".join(did) + f"（清单 {len(self.items)} 个）")

    def _add_to_pool(self, name, code, market, kind, category="other"):
        """加入 watchlist.json；同名或同代码已存在则提示并返回 False。"""
        for ex in self.items:
            if ex.get("name") == name or ex.get("code") == code:
                messagebox.showinfo("已存在", f"「{name}」已在清单里了，无需重复添加。")
                return False
        self.items.append({"name": name, "code": code, "market": market,
                           "kind": kind, "category": category})
        save_watchlist(self.items)
        self.refresh_list()
        return True

    def _run_single(self, name, code, kind, market):
        """后台调用 ai final.py 的 --single 模式，单跑这一个标的并弹出 Excel。"""
        if not os.path.exists(ENGINE_PATH):
            messagebox.showerror("找不到引擎", f"没找到：{ENGINE_PATH}")
            return False
        try:
            subprocess.Popen([sys.executable, ENGINE_PATH, "--single", name, code, kind, market],
                             cwd=HERE)
            messagebox.showinfo("分析中",
                                f"正在分析「{name}」，跑完会自动在桌面弹出 Excel。\n"
                                f"（只跑这一个，比整池快很多）")
            return True
        except Exception as e:
            messagebox.showerror("启动失败", str(e))
            return False

    # ---------------- 删除 ----------------
    def on_delete(self):
        sel = self.listbox.curselection()
        if not sel:
            self.set_status("先在清单里点选一个再删")
            return
        idx = sel[0]
        name = self.items[idx].get("name", "")
        if messagebox.askyesno("确认删除", f"把「{name}」从自选清单移除？"):
            self.items.pop(idx)
            save_watchlist(self.items)
            self.refresh_list()
            self.set_status(f"已删除 {name}")

    # ---------------- 刷新中文名 ----------------
    def on_refresh_names(self):
        if not self.items:
            self.set_status("清单是空的，没什么可刷新")
            return
        self.btn_cn.config(state="disabled", text="查询中…")
        self.set_status("正在用腾讯接口查 A股/港股中文名…")
        threading.Thread(target=self._refresh_names_worker, daemon=True).start()

    def _refresh_names_worker(self):
        changed = 0
        for it in self.items:
            if it.get("kind") == "crypto":
                continue
            if _has_cjk(it.get("name", "")):       # 已是中文/自定义中文名 → 保留不动
                continue
            cn = _chinese_name(it.get("code", ""))
            if cn and cn != it.get("name"):
                it["name"] = cn
                changed += 1
        self.root.after(0, self._refresh_names_done, changed)

    def _refresh_names_done(self, changed):
        self.btn_cn.config(state="normal", text="🈶 刷新中文名")
        if changed:
            save_watchlist(self.items)
            self.refresh_list()
            self.set_status(f"✅ 已把 {changed} 个英文名换成中文")
        else:
            self.set_status("中文名已是最新（美股/指数无中文名，已保留英文）")

    # ---------------- 生成看板 ----------------
    def on_generate(self):
        if not os.path.exists(ENGINE_PATH):
            messagebox.showerror("找不到引擎", f"没找到：{ENGINE_PATH}")
            return
        try:
            subprocess.Popen([sys.executable, ENGINE_PATH], cwd=HERE)
            self.set_status("已启动看板生成，完成后桌面会自动弹出 Excel（约 1~3 分钟）")
            messagebox.showinfo("已启动",
                                "看板正在后台生成，跑完会自动在桌面弹出 Excel。\n"
                                "（这期间可以关掉本窗口）")
        except Exception as e:
            messagebox.showerror("启动失败", str(e))

    # ---------------- 情绪面板（独立引擎，不并入总看板） ----------------
    def on_sentiment(self):
        if not os.path.exists(SENTIMENT_PATH):
            messagebox.showerror("找不到情绪引擎", f"没找到：{SENTIMENT_PATH}")
            return
        try:
            subprocess.Popen([sys.executable, SENTIMENT_PATH], cwd=HERE)
            self.set_status("已启动情绪分析，跑完桌面会弹出 Market_Sentiment.xlsx（约 1~3 分钟）")
            messagebox.showinfo("情绪分析中",
                                "正在抓取两融/成交/涨跌停/散户评论/新闻/全球风险 ...\n"
                                "跑完会在桌面弹出【独立】的 Market_Sentiment.xlsx，\n"
                                "不会并进你的总看板。（这期间可以关掉本窗口）")
        except Exception as e:
            messagebox.showerror("启动失败", str(e))

    # ---------------- 小工具 ----------------
    def refresh_list(self):
        self.listbox.delete(0, "end")
        tags = {"index_etf": "指数/ETF", "tech_ai": "科技AI",
                "resource": "资源大宗", "crypto": "加密货币"}
        for it in self.items:
            cat = it.get("category") or ("crypto" if it.get("kind") == "crypto" else "")
            tag = tags.get(cat, it.get("market", "") or "未分类")
            self.listbox.insert("end", f"{it.get('name',''):<16} {it.get('code',''):<14} [{tag}]")

    def set_result(self, text, color="#444"):
        self.result.config(text=text, fg=color)

    def set_status(self, text):
        self.status.config(text=text)


if __name__ == "__main__":
    if yf is None and ccxt is None:
        print("⚠️ 缺 yfinance / ccxt，请先 pip install yfinance ccxt")
    root = tk.Tk()
    App(root)
    root.mainloop()
