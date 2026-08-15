#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
bili.py —— B站 web 接口最小封装（带 WBI 签名 + buvid cookie）
专为爬某个 UP 主：搜用户 / 列全部视频 / 取字幕。

B站现在所有 web 接口都要 WBI 签名，否则返回 v_voucher（风控）。
这里实现了标准 WBI 算法 + 自动获取 buvid cookie。
"""
import time
import hashlib
import urllib.parse
import functools
import requests

UA = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")


def load_sessdata():
    """从环境变量或 keys.env 读 B站 SESSDATA（登录令牌），供字幕/动态等需要登录的接口用。"""
    import os
    k = os.environ.get("BILI_SESSDATA")
    if k:
        return k
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "keys.env")
    if os.path.exists(p):
        for line in open(p, encoding="utf-8"):
            if line.strip().startswith("BILI_SESSDATA"):
                return line.split("=", 1)[1].strip().strip('"').strip("'")
    return None

# WBI 混淆密钥重排表（B站固定）
MIXIN_KEY_ENC_TAB = [
    46, 47, 18, 2, 53, 8, 23, 32, 15, 50, 10, 31, 58, 3, 45, 35, 27, 43, 5, 49,
    33, 9, 42, 19, 29, 28, 14, 39, 12, 38, 41, 13, 37, 48, 7, 16, 24, 55, 40,
    61, 26, 17, 0, 1, 60, 51, 30, 4, 22, 25, 54, 21, 56, 59, 6, 63, 57, 62, 11,
    36, 20, 34, 44, 52,
]


class Bili:
    def __init__(self, sessdata: str | None = None):
        self.s = requests.Session()
        self.s.headers.update({
            "User-Agent": UA,
            "Referer": "https://www.bilibili.com/",
            "Origin": "https://www.bilibili.com",
        })
        if sessdata:
            self.s.cookies.set("SESSDATA", sessdata, domain=".bilibili.com")
        self._wbi = None
        self._bootstrap_cookies()

    def _bootstrap_cookies(self):
        """访问主页拿 buvid3 等 cookie，否则会被风控。"""
        try:
            self.s.get("https://www.bilibili.com/", timeout=15)
        except Exception:
            pass

    # ---------- WBI 签名 ----------
    def _get_wbi_keys(self):
        if self._wbi:
            return self._wbi
        r = self.s.get("https://api.bilibili.com/x/web-interface/nav", timeout=15).json()
        img = r["data"]["wbi_img"]["img_url"]
        sub = r["data"]["wbi_img"]["sub_url"]
        img_key = img.rsplit("/", 1)[-1].split(".")[0]
        sub_key = sub.rsplit("/", 1)[-1].split(".")[0]
        raw = img_key + sub_key
        mixin = "".join(raw[i] for i in MIXIN_KEY_ENC_TAB)[:32]
        self._wbi = mixin
        return mixin

    def _sign(self, params: dict) -> dict:
        mixin = self._get_wbi_keys()
        params = dict(params)
        params["wts"] = int(time.time())
        params = {k: params[k] for k in sorted(params)}
        # 过滤特殊字符
        for k, v in params.items():
            params[k] = "".join(c for c in str(v) if c not in "!'()*")
        query = urllib.parse.urlencode(params)
        params["w_rid"] = hashlib.md5((query + mixin).encode()).hexdigest()
        return params

    def get(self, url: str, params: dict, signed=True, retries=3):
        last = None
        for i in range(retries):
            p = self._sign(params) if signed else params
            try:
                r = self.s.get(url, params=p, timeout=20)
                j = r.json()
                if j.get("code") == 0 and not (isinstance(j.get("data"), dict) and j["data"].get("v_voucher") and not j["data"].get("result") and not j["data"].get("list")):
                    return j
                last = j
            except Exception as e:
                last = {"err": str(e)}
            time.sleep(1.5 * (i + 1))
        return last

    # ---------- 业务接口 ----------
    def search_user(self, keyword: str):
        j = self.get("https://api.bilibili.com/x/web-interface/wbi/search/type",
                     {"search_type": "bili_user", "keyword": keyword})
        users = (j.get("data") or {}).get("result") or []
        return users

    def user_info(self, mid: int):
        j = self.get("https://api.bilibili.com/x/space/wbi/acc/info", {"mid": mid})
        return j.get("data") or {}

    # space/arc/search 风控用的额外参数（固定值即可绕过大部分风控）
    _DM = {
        "dm_img_list": "[]",
        "dm_img_str": "V2ViR0wgMS4wIChPcGVuR0wgRVMgMi4wIENocm9taXVtKQ",
        "dm_cover_img_str": "QU5HTEUgKEFwcGxlLCBBcHBsZSBNMSBQcm8sIE9wZW5HTCA0LjEpR29vZ2xlIEluYy4gKEFwcGxlKQ",
        "dm_img_inter": '{"ds":[],"wh":[0,0,0],"of":[0,0,0]}',
    }

    def list_videos(self, mid: int, page_size=30, max_pages=200):
        """列出 UP 主全部投稿视频，返回 [{bvid, aid, title, created, length, desc}]。"""
        out = []
        pn = 1
        empty_streak = 0
        while pn <= max_pages:
            params = {"mid": mid, "ps": page_size, "pn": pn, "order": "pubdate",
                      "tid": 0, "keyword": "", "platform": "web", "web_location": "1550101"}
            params.update(self._DM)
            j = self.get("https://api.bilibili.com/x/space/wbi/arc/search", params)
            data = j.get("data") or {}
            vlist = ((data.get("list") or {}).get("vlist")) or []
            if not vlist:
                empty_streak += 1
                print(f"  [pn={pn}] 空/被挡，重试…（已得 {len(out)}）")
                if empty_streak >= 4:
                    break
                time.sleep(5 * empty_streak)
                continue
            empty_streak = 0
            for v in vlist:
                out.append({
                    "bvid": v.get("bvid"),
                    "aid": v.get("aid"),
                    "title": v.get("title"),
                    "created": v.get("created"),
                    "length": v.get("length"),
                    "play": v.get("play"),
                    "desc": v.get("description"),
                })
            count = (data.get("page") or {}).get("count", 0)
            print(f"  [pn={pn}] +{len(vlist)} -> {len(out)}/{count}")
            if pn * page_size >= count:
                break
            pn += 1
            time.sleep(2.5)
        return out

    def dynamics(self, mid: int, max_pages=300):
        """抓 UP 主全部动态（图文/转发/纯文字观点）。返回 [{id, ts, type, text}]。"""
        out = []
        offset = ""
        for _ in range(max_pages):
            params = {"host_mid": mid, "timezone_offset": -480, "platform": "web",
                      "features": "itemOpusStyle", "web_location": "333.999"}
            if offset:
                params["offset"] = offset
            j = self.get("https://api.bilibili.com/x/polymer/web-dynamic/v1/feed/space", params)
            data = j.get("data") or {}
            items = data.get("items") or []
            if not items:
                break
            for it in items:
                out.append(self._parse_dyn(it))
            offset = data.get("offset") or ""
            if not data.get("has_more") or not offset:
                break
            time.sleep(2.0)
        return out

    @staticmethod
    def _parse_dyn(it):
        modules = it.get("modules") or {}
        dyn = modules.get("module_dynamic") or {}
        author = modules.get("module_author") or {}
        text = ""
        desc = dyn.get("desc") or {}
        if desc:
            text = desc.get("text") or ""
        major = dyn.get("major") or {}
        # 图文 opus
        opus = major.get("opus") or {}
        if opus:
            summ = (opus.get("summary") or {}).get("text") or ""
            title = opus.get("title") or ""
            text = (title + "\n" + summ).strip() or text
        # 视频附文
        arch = major.get("archive") or {}
        return {
            "id": it.get("id_str"),
            "ts": author.get("pub_ts"),
            "type": it.get("type"),
            "text": text,
            "video_title": arch.get("title"),
            "video_bvid": arch.get("bvid"),
            "video_desc": arch.get("desc"),
        }

    def comments(self, aid: int, pages: int = 1):
        """取视频热评（含置顶），返回 [{like, msg, pics:[(url,w,h)]}]。"""
        out = []
        for pn in range(1, pages + 1):
            j = self.get("https://api.bilibili.com/x/v2/reply/wbi/main",
                         {"oid": aid, "type": 1, "mode": 3, "pn": pn, "ps": 20,
                          "plat": 1, "web_location": "1315875"})
            data = j.get("data") or {}
            reps = list(data.get("replies") or [])
            if pn == 1:
                reps = list(data.get("top_replies") or []) + reps
            if not reps:
                break
            for r in reps:
                c = r.get("content") or {}
                pics = [(p.get("img_src"), p.get("img_width"), p.get("img_height"))
                        for p in (c.get("pictures") or [])]
                out.append({"like": r.get("like", 0), "msg": c.get("message", ""), "pics": pics})
            time.sleep(1.0)
        return out

    def video_view(self, bvid: str):
        j = self.get("https://api.bilibili.com/x/web-interface/wbi/view", {"bvid": bvid})
        return j.get("data") or {}

    def subtitles(self, bvid: str, cid: int, aid: int):
        """取字幕列表（需要 SESSDATA 才有 AI 字幕）。返回 [{lan, url}]。"""
        j = self.get("https://api.bilibili.com/x/player/wbi/v2", {"bvid": bvid, "cid": cid, "aid": aid})
        subs = ((j.get("data") or {}).get("subtitle") or {}).get("subtitles") or []
        return [{"lan": s.get("lan"), "url": s.get("subtitle_url")} for s in subs]

    def fetch_subtitle_text(self, sub_url: str):
        if sub_url.startswith("//"):
            sub_url = "https:" + sub_url
        j = self.s.get(sub_url, timeout=20).json()
        return "".join(b["content"] for b in j.get("body", []))


if __name__ == "__main__":
    import sys, json
    b = Bili()
    kw = sys.argv[1] if len(sys.argv) > 1 else "财经"
    users = b.search_user(kw)
    for u in users[:8]:
        print(u.get("mid"), "|", u.get("uname"), "| 粉丝", u.get("fans"),
              "| 视频", u.get("videos"), "|", (u.get("usign") or "")[:40])
