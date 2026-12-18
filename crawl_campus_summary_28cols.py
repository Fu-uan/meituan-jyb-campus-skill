# -*- coding: utf-8 -*-
"""
美团经营宝 · 28 列校区经营汇总表（含同表城市汇总）一键在线抓取脚本
（crawl_campus_summary_28cols.py）

核心特性：
1. 100% 纯在线接口实时抓取，不依赖、不读取任何本地 Excel 或静态名单文件；
2. 动态获取经营宝账号下全部门店（后期新增校区自动纳入），也支持 --shops 指定门店；
3. 考核指标读取独立配置文件 config/campus_targets.json（按城市默认 + 特殊校区关键词覆盖）；
4. 严格输出 28 列（A~AB），并在同一张 Sheet 下方自动生成「按城市汇总」区（Excel 动态公式联动）。

使用示例：
    python crawl_campus_summary_28cols.py --shops all --range 2026-12-01,2026-12-10 --out output/校区经营汇总_28列_20261201_20261210.xlsx
"""

import argparse
import calendar
import datetime
import io
import json
import os
import random
import re
import sys
import time
from collections import defaultdict
from typing import Dict, List, Optional, Set, Tuple

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from business_score.client import BusinessScoreClient, load_credentials as _fallback_load_credentials
from common.credentials import (
    list_available_accounts,
    load_credentials as load_account_credentials,
    normalize_account_name,
)

ADVISER_URL = "https://e.dianping.com/gateway/adviser/data"
PRD_ALL = "1,2,3,4,5,6,11,12,13,14,15,16,17,18,19,20"
DEFAULT_TARGETS_CFG = os.path.join(ROOT_DIR, "config", "campus_targets.json")
PLATFORM_SHORT = {1: "点评", 2: "美团"}


def _to_num(val, as_int: bool = False):
    if val is None:
        return None
    s = str(val).strip().replace(",", "").replace("星", "").replace("%", "")
    if s in ("", "-", "--", "暂无", "None"):
        return None
    try:
        f = float(s)
        if as_int or f.is_integer():
            return int(round(f))
        return round(f, 2)
    except Exception:
        return val


def _iter_dates(start_str: str, end_str: str) -> List[str]:
    d1 = datetime.date.fromisoformat(start_str)
    d2 = datetime.date.fromisoformat(end_str)
    out = []
    cur = d1
    while cur <= d2:
        out.append(cur.isoformat())
        cur += datetime.timedelta(days=1)
    return out


def _split_natural_months(start_str: str, end_str: str) -> List[Tuple[str, str, str, bool]]:
    """
    将 [start_str, end_str] 按自然月切分。
    返回 [(sheet_name, seg_start, seg_end, is_full_month), ...]
    """
    d1 = datetime.date.fromisoformat(start_str)
    d2 = datetime.date.fromisoformat(end_str)
    if d1 > d2:
        raise ValueError(f"开始日期 {start_str} 不能晚于结束日期 {end_str}")

    segments = []
    cur = d1
    while cur <= d2:
        last_day = calendar.monthrange(cur.year, cur.month)[1]
        month_end = datetime.date(cur.year, cur.month, last_day)
        seg_end = min(month_end, d2)
        is_full = (cur.day == 1 and seg_end.day == last_day)
        ym = f"{cur.year}-{cur.month:02d}"
        sheet_name = ym if is_full else f"{ym}({cur.day}-{seg_end.day}日)"
        segments.append((sheet_name, cur.isoformat(), seg_end.isoformat(), is_full))
        cur = month_end + datetime.timedelta(days=1)
    return segments


def load_targets_config(cfg_path: str) -> Dict:
    with open(cfg_path, encoding="utf-8") as f:
        return json.load(f)


def _short_campus_name(shop_name: str, branch: str) -> str:
    """提取简短校区名（如 '万江校区'、'虎门地标校区'），去除品牌前缀与括号。"""
    if branch and branch.strip():
        return branch.strip()
    m = re.search(r"[（(]([^）)]+)[）)]", shop_name or "")
    if m:
        return m.group(1).strip()
    return (shop_name or "").strip()


def resolve_shop_targets(cfg: Dict, city: str, shop_name: str) -> Tuple[int, int, int]:
    """按城市默认 + 特殊校区关键词覆盖，返回 (月新增好评指标, 月核销金额指标, 月核销人数指标)。"""
    base = dict(cfg.get("default") or {})
    city_cfg = (cfg.get("by_city") or {}).get(city) or {}
    base.update(city_cfg)

    for rule in cfg.get("special_overrides") or []:
        rule_city = rule.get("city")
        if rule_city and rule_city != city:
            continue
        kws = rule.get("name_keywords") or []
        if any(kw in shop_name for kw in kws):
            for k in ("good_review_target", "redeem_amount_target", "redeem_user_target"):
                if k in rule:
                    base[k] = rule[k]

    return (
        int(base.get("good_review_target", 10)),
        int(base.get("redeem_amount_target", 1000)),
        int(base.get("redeem_user_target", 10)),
    )


class CampusSummary28Crawler:
    """28 列校区经营汇总表（纯在线接口采集器）"""

    def __init__(self, cookie: str = "", mtgsig: str = "", account: str = "本部"):
        self.account = normalize_account_name(account)
        c, s = load_account_credentials(self.account)
        if (not c or not s) and self.account == "本部":
            c, s = _fallback_load_credentials()
        self.cookie = cookie or c
        self.mtgsig = mtgsig or s
        if not self.cookie or not self.mtgsig:
            raise RuntimeError(
                f"账号「{self.account}」尚未登录或凭证无效，请先运行 python common/credentials.py --account {self.account} 扫码登录"
            )

        self.score_client = BusinessScoreClient(cookie=self.cookie, mtgsig=self.mtgsig)
        self.score_client.session.trust_env = False

        self.sess = requests.Session()
        self.sess.trust_env = False
        self.sess.headers.update({
            "Cookie": self.cookie,
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36"
            ),
            "Origin": "https://h5.dianping.com",
            "Referer": "https://h5.dianping.com/",
        })

    def _adviser_get(self, params: Dict, retries: int = 3, allow_codes: Tuple[int, ...] = (200,)) -> Dict:
        base_params = {
            "source": "1",
            "device": "pc",
            "platform": "0",
            "yodaReady": "h5",
            "csecplatform": "4",
            "csecversion": "4.2.0",
            "mtgsig": self.mtgsig,
        }
        base_params.update(params)
        last_err = None
        for attempt in range(retries):
            try:
                resp = self.sess.get(ADVISER_URL, params=base_params, timeout=25)
                data = resp.json()
                if data.get("code") in allow_codes:
                    return data
                last_err = RuntimeError(f"adviser 返回异常: code={data.get('code')}, msg={data.get('msg')}")
            except Exception as e:
                last_err = e
            if attempt < retries - 1:
                time.sleep(random.uniform(2.0, 4.0))
        raise last_err

    def fetch_star(self, shop_id: str, date_range: str) -> Tuple[Optional[float], Optional[float]]:
        data = self._adviser_get({
            "pageType": "starInfoRealtime",
            "date": date_range,
            "shopIds": shop_id,
        })
        body = ((data.get("data") or [{}])[0].get("body")) or []
        mt_star = dp_star = None
        for item in body:
            name = item.get("name")
            if name == "美团星级":
                mt_star = _to_num(item.get("value"))
            elif name == "点评星级":
                dp_star = _to_num(item.get("value"))
        return mt_star, dp_star

    def fetch_review_summary(self, shop_id: str, date_range: str) -> Dict[str, Optional[int]]:
        data = self._adviser_get({
            "pageType": "reviewAnalysisV2",
            "date": date_range,
            "shopIds": shop_id,
        })
        kv = {}
        for comp in data.get("data") or []:
            if comp.get("componentId") == "reviewAnalysisV2PCSummary":
                for it in (comp.get("body") or {}).get("data") or []:
                    kv[it.get("name")] = it.get("value")
        return {
            "新增好评数": _to_num(kv.get("新增好评数"), as_int=True) or 0,
            "累计评价数": _to_num(kv.get("累计评价数"), as_int=True) or 0,
        }

    def fetch_trade_redeem_map(self, shop_ids: List[str], date_range: str, batch_size: int = 10) -> Dict[str, Dict[str, float]]:
        """批量拉取选定区间的门店核销金额与核销人数（每批最多 10 家，失败自动二分拆批重试）。"""
        result: Dict[str, Dict[str, float]] = defaultdict(lambda: {"amount": 0.0, "users": 0})

        def _fetch_batch(batch: List[str]):
            if not batch:
                return
            try:
                data = self._adviser_get({
                    "pageType": "v5Trade",
                    "componentId": "shopTradeShopRankDownload",
                    "date": date_range,
                    "shopIds": ",".join(batch),
                    "prdIds": PRD_ALL,
                })
                file_url = (((data.get("data") or [{}])[0].get("body")) or {}).get("fileUrl")
                if not file_url:
                    raise RuntimeError("shopTradeShopRankDownload 未返回 fileUrl")
                xb = self.sess.get(file_url, timeout=30).content
                wb = load_workbook(io.BytesIO(xb), data_only=True)
                ws = wb.worksheets[0]
                rows = list(ws.iter_rows(values_only=True))
                if not rows:
                    return
                hdr = [str(h).strip() if h is not None else "" for h in rows[0]]
                id_idx = next((idx for idx, h in enumerate(hdr) if "点评门店ID" in h or "点评门店id" in h), None)
                amt_idx = next((idx for idx, h in enumerate(hdr) if h == "核销金额"), None)
                usr_idx = next((idx for idx, h in enumerate(hdr) if h == "核销人数"), None)
                if id_idx is None:
                    return
                for r in rows[1:]:
                    if not r or r[id_idx] is None:
                        continue
                    sid = str(r[id_idx]).strip()
                    if amt_idx is not None:
                        v = _to_num(r[amt_idx])
                        if isinstance(v, (int, float)):
                            result[sid]["amount"] += float(v)
                    if usr_idx is not None:
                        u = _to_num(r[usr_idx], as_int=True)
                        if isinstance(u, (int, float)):
                            result[sid]["users"] += int(u)
            except Exception as e:
                if len(batch) > 1:
                    mid = len(batch) // 2
                    print(f"      核销批次({len(batch)}家)失败，自动二分拆批重试: {e}")
                    time.sleep(1.0)
                    _fetch_batch(batch[:mid])
                    time.sleep(1.0)
                    _fetch_batch(batch[mid:])
                else:
                    print(f"      [警告] 单店核销拉取失败 ({batch[0]}): {e}")

        for i in range(0, len(shop_ids), batch_size):
            _fetch_batch(shop_ids[i:i + batch_size])
            if i + batch_size < len(shop_ids):
                time.sleep(1.0 + random.uniform(0, 0.3))

        out = {}
        for sid, d in result.items():
            amt = d["amount"]
            out[sid] = {
                "amount": int(round(amt)) if abs(amt - round(amt)) < 1e-6 else round(amt, 2),
                "users": int(d["users"]),
            }
        return out

    def fetch_ranking_stats(
        self,
        shop_ids: List[str],
        start_date: str,
        end_date: str,
        delay: float = 0.5,
    ) -> Tuple[Dict[str, str], Dict[str, int]]:
        """
        在线逐日抓取区间内双端榜单：
        返回：
          - latest_rank_text: {dpShopId: "美团·销量榜(市3/区2/商1)；点评·销量榜(商2)"}（仅 end_date 当天）
          - on_board_days: {dpShopId: 累计上榜天数}（start_date..end_date 任一榜单有排名即计 1 天）
        """
        # 1. 拉取榜单目录（美团 + 点评）
        sample_sid = shop_ids[0]
        boards = []
        seen_b = set()
        for pf in (2, 1):
            r = self._adviser_get({
                "pageType": "shopRankDataInfo",
                "shopIds": sample_sid,
                "platform": str(pf),
                "componentId": "shopRankCategoryInfo",
            })
            for comp in r.get("data") or []:
                if comp.get("componentId") == "shopRankCategoryInfo":
                    body = comp.get("body") or {}
                    items = body.get("datas") or body.get("data") or []
                    for t in items:
                        rid = t.get("id")
                        bname = t.get("name") or ""
                        # 仅保留有效主榜（美团好评/人气/销量 + 点评销量），避免无效空榜拖慢速度
                        if pf == 1 and "销量" not in bname:
                            continue
                        for kid in (t.get("children") or [{"id": "", "name": ""}]):
                            cid = kid.get("id") or ""
                            k = (pf, rid, cid)
                            if k not in seen_b:
                                seen_b.add(k)
                                boards.append({"platform": pf, "rank_id": rid, "board": bname, "cat_id": cid})
            time.sleep(0.3)

        if not boards:
            print("      [警告] 未获取到榜单目录，榜单列将置为未上榜")
            return {}, {}

        # 2. 探测有榜单权限的门店集合（自动剔除 noRightsShop）
        alive = list(shop_ids)
        probe = boards[0]
        dropped = []
        for _ in range(30):
            if not alive:
                break
            r = self._adviser_get(
                {
                    "pageType": "shopRankDataInfo",
                    "shopIds": ",".join(alive),
                    "platform": str(probe["platform"]),
                    "date": f"{end_date},{end_date}",
                    "rank_id": probe["rank_id"],
                    "category_id": probe["cat_id"],
                    "componentId": "shopRankMultiShopTable",
                    "typeIds": "1",
                    "pageNum": "0",
                    "pageSize": "200",
                },
                allow_codes=(200, 10009),
            )
            if r.get("code") == 200:
                break
            m = re.search(r"noRightsShop\.(\d+)", str(r.get("msg")))
            if m:
                bad_sid = m.group(1)
                dropped.append(bad_sid)
                alive = [x for x in alive if x != bad_sid]
                time.sleep(0.3)
            else:
                break

        print(f"      榜单权限门店 {len(alive)} 家（剔除无榜单权限 {len(dropped)} 家），共 {len(boards)} 个有效榜单组合")
        if not alive:
            return {}, {}

        # 3. 逐日抓取 start_date..end_date
        dates = _iter_dates(start_date, end_date)
        shop_days: Dict[str, Set[str]] = defaultdict(set)
        latest_entries: Dict[str, Dict[Tuple[int, str], Dict[str, int]]] = defaultdict(dict)

        for d_idx, dt in enumerate(dates, 1):
            for b in boards:
                r = self._adviser_get(
                    {
                        "pageType": "shopRankDataInfo",
                        "shopIds": ",".join(alive),
                        "platform": str(b["platform"]),
                        "date": f"{dt},{dt}",
                        "rank_id": b["rank_id"],
                        "category_id": b["cat_id"],
                        "componentId": "shopRankMultiShopTable",
                        "typeIds": "1",
                        "pageNum": "0",
                        "pageSize": "200",
                    },
                    allow_codes=(200, 10009),
                )
                if r.get("code") != 200:
                    continue
                for comp in r.get("data") or []:
                    for tr in (comp.get("body") or {}).get("tr") or []:
                        sid = str(tr.get("dp_shop_id") or "")
                        if not sid:
                            continue
                        cr = tr.get("city_ranking")
                        dr = tr.get("district_ranking")
                        rr = tr.get("region_ranking")
                        if cr is not None or dr is not None or rr is not None:
                            shop_days[sid].add(dt)
                            if dt == end_date:
                                key = (b["platform"], b["board"])
                                cur = latest_entries[sid].setdefault(key, {})
                                if cr is not None and ("市" not in cur or cr < cur["市"]):
                                    cur["市"] = int(cr)
                                if dr is not None and ("区" not in cur or dr < cur["区"]):
                                    cur["区"] = int(dr)
                                if rr is not None and ("商" not in cur or rr < cur["商"]):
                                    cur["商"] = int(rr)
                if delay > 0:
                    time.sleep(delay + random.uniform(0, 0.15))
            print(f"      榜单进度: {dt} ({d_idx}/{len(dates)})")

        latest_text: Dict[str, str] = {}
        for sid, bmap in latest_entries.items():
            parts = []
            for (pf, bname), ranks in sorted(bmap.items(), key=lambda x: (-x[0][0], x[0][1])):
                r_str = "/".join(f"{k}{ranks[k]}" for k in ("市", "区", "商") if k in ranks)
                parts.append(f"{PLATFORM_SHORT.get(pf, pf)}·{bname}({r_str})")
            latest_text[sid] = "；".join(parts)

        on_board_days = {sid: len(ds) for sid, ds in shop_days.items()}
        return latest_text, on_board_days

    def crawl(
        self,
        shops: str,
        start_date: str,
        end_date: str,
        targets_cfg: Dict,
        delay: float = 1.0,
    ) -> Tuple[List[str], List[Dict]]:
        date_range = f"{start_date},{end_date}"
        columns = [
            "点评门店ID",
            "美团门店ID",
            "门店名称",
            "门店城市",
            "美团星级满分",
            "美团星级",
            "点评星级满分",
            "点评星级",
            "月新增好评指标",
            "当月新增好评数",
            "好评完成率",
            "累计评价数",
            "月核销金额指标",
            "当月核销金额",
            "核销金额完成率",
            "月核销人数指标",
            "当月核销人数",
            "核销人数完成率",
            "经营评分满分",
            "经营评分等级",
            "经营评分总分",
            "基础信息",
            "商品丰富度",
            "服务质量",
            "商家经营",
            "附加分",
            "最新上榜榜单及排名",
            "区间累计上榜天数",
        ]

        print(f"[1/5] 在线拉取账号门店列表与经营评分概览 (shops={shops})...")
        spec = (shops or "all").strip()
        is_all = spec.lower() in ("all", "0", "*", "")
        tokens = [t.strip() for t in re.split(r"[,，\s;；]+", spec) if t.strip()] if not is_all else []
        all_numeric = bool(tokens) and all(t.isdigit() for t in tokens)

        # 若传入纯数字 ID，直接按 ID 拉取；若传入 all 或中文店名/城市关键词，先拉全量再精准匹配
        overviews = self.score_client.get_multi_shop_overview(spec if all_numeric else "all")
        ov_map = {str(x.get("dpShopId")): x for x in overviews if x.get("dpShopId") is not None}

        if is_all:
            target_ids = list(ov_map.keys())
        elif all_numeric:
            target_ids = tokens
        else:
            target_ids = []
            for sid, ov in ov_map.items():
                short_name = _short_campus_name(ov.get("shopName") or "", ov.get("shopBrunchName") or "")
                full_raw = f"{ov.get('shopName') or ''}{ov.get('shopBrunchName') or ''}"
                city_name = ov.get("cityName") or ""
                if any(
                    tok == sid
                    or tok == str(ov.get("mtShopId") or "")
                    or tok in short_name
                    or tok in full_raw
                    or tok == city_name
                    or (len(tok) >= 2 and tok in city_name)
                    for tok in tokens
                ):
                    target_ids.append(sid)
            if not target_ids:
                raise RuntimeError(f"未在账号门店列表中匹配到任何门店，请检查关键词：{shops}")
        print(f"      共动态锁定 {len(target_ids)} 家门店")

        print(f"[2/5] 批量拉取区间核销金额与核销人数 ({date_range})...")
        trade_map = self.fetch_trade_redeem_map(target_ids, date_range)
        print(f"      已获取 {len(trade_map)} 家门店交易核销数据")

        print(f"[3/5] 在线逐日抓取双端榜单 ({date_range})...")
        latest_rank_map, rank_days_map = self.fetch_ranking_stats(target_ids, start_date, end_date, delay=delay)

        print(f"[4/5] 逐店拉取星级、评价统计({date_range})与经营评分五大维度...")
        rows: List[Dict] = []
        for idx, sid in enumerate(target_ids, 1):
            ov = ov_map.get(sid, {})
            shop_name = ov.get("shopName") or ""
            branch = ov.get("shopBrunchName") or ""
            full_name = _short_campus_name(shop_name, branch)
            city = ov.get("cityName") or ""
            grade = ((ov.get("gradeInfo") or {}).get("gradeName")) if ov else self.score_client.get_shop_grade(sid)

            detail = self.score_client.get_shop_score_detail(sid)
            cats = detail["categories"]

            mt_star, dp_star = self.fetch_star(sid, date_range)
            rv = self.fetch_review_summary(sid, date_range)
            tr = trade_map.get(sid, {"amount": 0, "users": 0})

            t_good, t_amt, t_usr = resolve_shop_targets(targets_cfg, city, full_name)

            rows.append({
                "点评门店ID": sid,
                "美团门店ID": str(ov.get("mtShopId") or ""),
                "门店名称": full_name,
                "门店城市": city,
                "美团星级满分": 5.0,
                "美团星级": mt_star,
                "点评星级满分": 5.0,
                "点评星级": dp_star,
                "月新增好评指标": t_good,
                "当月新增好评数": rv["新增好评数"],
                "好评完成率": None,  # 导出时写入 Excel 公式
                "累计评价数": rv["累计评价数"],
                "月核销金额指标": t_amt,
                "当月核销金额": tr["amount"],
                "核销金额完成率": None,  # 导出时写入 Excel 公式
                "月核销人数指标": t_usr,
                "当月核销人数": tr["users"],
                "核销人数完成率": None,  # 导出时写入 Excel 公式
                "经营评分满分": 100,
                "经营评分等级": grade or "暂无等级",
                "经营评分总分": _to_num(detail.get("经营评分总分")),
                "基础信息": _to_num(cats.get("基础信息")),
                "商品丰富度": _to_num(cats.get("商品丰富度")),
                "服务质量": _to_num(cats.get("服务质量")),
                "商家经营": _to_num(cats.get("商家经营")),
                "附加分": _to_num(cats.get("附加分")),
                "最新上榜榜单及排名": latest_rank_map.get(sid, "未上榜"),
                "区间累计上榜天数": rank_days_map.get(sid, 0),
            })
            if idx % 10 == 0 or idx == len(target_ids):
                print(f"      门店进度: {idx}/{len(target_ids)} (最新: {full_name or sid})")
            if idx < len(target_ids) and delay > 0:
                time.sleep(delay + random.uniform(0, 0.15))

        # 按城市顺序 + 经营评分总分降序排列
        city_order = ["深圳市", "广州市", "东莞市", "佛山市", "中山市", "珠海市", "江门市"]
        rows.sort(
            key=lambda x: (
                city_order.index(x["门店城市"]) if x["门店城市"] in city_order else 99,
                x["门店城市"],
                -(x["经营评分总分"] or 0),
            )
        )
        return columns, rows


def _resolve_target_accounts(accounts_spec: str) -> List[str]:
    """解析 --accounts 参数（all / 本部 / 广分 / 本部,广分）。"""
    spec = (accounts_spec or "all").strip()
    avail = list_available_accounts()
    if spec.lower() in ("all", "*", "全部", "双账号", "合并"):
        if avail:
            return avail
        # 兜底：检查全局旧凭证（本部）
        c, s = _fallback_load_credentials()
        if c and s:
            return ["本部"]
        raise RuntimeError("未找到任何已登录账号凭证，请先运行 python common/credentials.py --account 本部 登录")

    requested = []
    for tok in re.split(r"[,，\s;；+＋]+", spec):
        if tok.strip():
            acc = normalize_account_name(tok.strip())
            if acc not in requested:
                requested.append(acc)

    # 若请求多个账号但其中部分未登录：仅跳过未登录账号并提示，保证已登录账号不受影响；
    # 若显式只请求 1 个未登录账号，则直接报错提示登录。
    valid = []
    missing = []
    for acc in requested:
        c, s = load_account_credentials(acc)
        if (not c or not s) and acc == "本部":
            c, s = _fallback_load_credentials()
        if c and s:
            valid.append(acc)
        else:
            missing.append(acc)

    if not valid:
        raise RuntimeError(
            f"指定账号 {', '.join(missing)} 尚未登录，请先运行 python common/credentials.py --account {missing[0]} 扫码登录"
        )
    if missing:
        print(f"[提示] 以下账号尚未登录，本次将自动跳过（不影响已登录账号）：{', '.join(missing)}")
    return valid


def _merge_account_rows(all_rows: List[Dict]) -> List[Dict]:
    """按点评门店ID去重并按城市顺序 + 经营评分降序排列。"""
    deduped = []
    seen_ids = set()
    for r in all_rows:
        sid = str(r.get("点评门店ID") or "").strip()
        if sid and sid in seen_ids:
            continue
        if sid:
            seen_ids.add(sid)
        deduped.append(r)

    city_order = ["深圳市", "广州市", "东莞市", "佛山市", "中山市", "珠海市", "江门市"]
    deduped.sort(
        key=lambda x: (
            city_order.index(x["门店城市"]) if x["门店城市"] in city_order else 99,
            x["门店城市"],
            -(x["经营评分总分"] or 0),
        )
    )
    return deduped


def _write_sheet_with_city_summary(
    ws,
    columns: List[str],
    rows: List[Dict],
    date_range: str,
) -> None:
    thin = Side(style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    fill_hdr = PatternFill("solid", fgColor="DCE6F1")
    fill_subhdr = PatternFill("solid", fgColor="E2EFDA")
    fill_sum_hdr = PatternFill("solid", fgColor="1F4E78")
    fill_sum_row = PatternFill("solid", fgColor="F2F7FC")
    fill_total_row = PatternFill("solid", fgColor="FFF2CC")

    font_hdr = Font(name="Microsoft YaHei", size=10, bold=True, color="1F2328")
    font_sum_hdr = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    font_body = Font(name="Microsoft YaHei", size=10, color="1F2328")
    font_bold = Font(name="Microsoft YaHei", size=10, bold=True, color="1F2328")

    align_hdr = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    green_cols = {"基础信息", "商品丰富度", "服务质量", "商家经营", "附加分"}

    # 1. 写入明细表头
    ws.append(columns)
    ws.row_dimensions[1].height = 38
    for c_idx, col_name in enumerate(columns, 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.font = font_hdr
        cell.fill = fill_subhdr if col_name in green_cols else fill_hdr
        cell.alignment = align_hdr
        cell.border = border

    # 2. 写入全部校区明细行（行 2 ~ last_data_row）
    for r_idx, row in enumerate(rows, 2):
        ws.row_dimensions[r_idx].height = 22
        for c_idx, col_name in enumerate(columns, 1):
            if col_name == "好评完成率":
                val = f"=IF(I{r_idx}>0,J{r_idx}/I{r_idx},0)"
            elif col_name == "核销金额完成率":
                val = f"=IF(M{r_idx}>0,N{r_idx}/M{r_idx},0)"
            elif col_name == "核销人数完成率":
                val = f"=IF(P{r_idx}>0,Q{r_idx}/P{r_idx},0)"
            else:
                val = row.get(col_name)

            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = font_body
            cell.alignment = align_left if col_name in ("门店名称", "门店城市", "最新上榜榜单及排名", "点评门店ID", "美团门店ID") else align_center
            cell.border = border
            if col_name in ("好评完成率", "核销金额完成率", "核销人数完成率"):
                cell.number_format = "0.0%"
            elif col_name in ("美团星级满分", "点评星级满分"):
                cell.number_format = "0.0"

    last_data_row = len(rows) + 1

    # 3. 同一张表下方空 1 行，写入「按城市汇总」区（动态 Excel 公式联动）
    sum_title_row = last_data_row + 2
    ws.row_dimensions[sum_title_row].height = 26
    ws.cell(row=sum_title_row, column=1, value=f"按城市汇总（统计区间：{date_range}，公式自动联动上方明细）")
    ws.merge_cells(start_row=sum_title_row, start_column=1, end_row=sum_title_row, end_column=len(columns))
    for c_idx in range(1, len(columns) + 1):
        c = ws.cell(row=sum_title_row, column=c_idx)
        c.fill = fill_sum_hdr
        c.font = font_sum_hdr
        c.alignment = align_left if c_idx == 1 else align_center
        c.border = border

    # 汇总表头行
    sum_hdr_row = sum_title_row + 1
    ws.row_dimensions[sum_hdr_row].height = 30
    for c_idx, col_name in enumerate(columns, 1):
        label = col_name
        if c_idx == 1:
            label = "汇总维度"
        elif c_idx == 2:
            label = "门店数"
        elif c_idx == 3:
            label = "口径说明"
        cell = ws.cell(row=sum_hdr_row, column=c_idx, value=label)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = align_hdr
        cell.border = border

    # 提取城市列表（保持出现顺序）
    cities = []
    for r in rows:
        c = r.get("门店城市") or "未知城市"
        if c not in cities:
            cities.append(c)

    avg_cols = {"F", "H", "U", "V", "W", "X", "Y", "Z"}
    sum_cols = {"I", "J", "L", "M", "N", "P", "Q", "AB"}

    cur_row = sum_hdr_row + 1
    for city in cities:
        ws.row_dimensions[cur_row].height = 22
        for c_idx in range(1, len(columns) + 1):
            col_let = get_column_letter(c_idx)
            val = ""
            if c_idx == 1:
                val = "城市汇总"
            elif c_idx == 2:
                val = f'=COUNTIF($D$2:$D${last_data_row},$D{cur_row})'
            elif c_idx == 3:
                val = f"{city}汇总"
            elif c_idx == 4:
                val = city
            elif col_let in avg_cols:
                val = f'=IFERROR(AVERAGEIF($D$2:$D${last_data_row},$D{cur_row},{col_let}$2:{col_let}${last_data_row}),0)'
            elif col_let in sum_cols:
                val = f'=SUMIF($D$2:$D${last_data_row},$D{cur_row},{col_let}$2:{col_let}${last_data_row})'
            elif col_let == "K":
                val = f"=IF(I{cur_row}>0,J{cur_row}/I{cur_row},0)"
            elif col_let == "O":
                val = f"=IF(M{cur_row}>0,N{cur_row}/M{cur_row},0)"
            elif col_let == "R":
                val = f"=IF(P{cur_row}>0,Q{cur_row}/P{cur_row},0)"
            elif col_let in ("E", "G"):
                val = 5.0
            elif col_let == "S":
                val = 100

            cell = ws.cell(row=cur_row, column=c_idx, value=val)
            cell.font = font_bold
            cell.fill = fill_sum_row
            cell.alignment = align_center
            cell.border = border
            if col_let in ("K", "O", "R"):
                cell.number_format = "0.0%"
            elif col_let in avg_cols:
                cell.number_format = "0.00"
            elif col_let in ("E", "G"):
                cell.number_format = "0.0"
        cur_row += 1

    # 全公司总计/均值行
    ws.row_dimensions[cur_row].height = 24
    for c_idx in range(1, len(columns) + 1):
        col_let = get_column_letter(c_idx)
        val = ""
        if c_idx == 1:
            val = "全量总计"
        elif c_idx == 2:
            val = f"=COUNTA($C$2:$C${last_data_row})"
        elif c_idx == 3:
            val = "全部门店汇总/均值"
        elif c_idx == 4:
            val = "全部城市"
        elif col_let in avg_cols:
            val = f"=IFERROR(AVERAGE({col_let}$2:{col_let}${last_data_row}),0)"
        elif col_let in sum_cols:
            val = f"=SUM({col_let}$2:{col_let}${last_data_row})"
        elif col_let == "K":
            val = f"=IF(I{cur_row}>0,J{cur_row}/I{cur_row},0)"
        elif col_let == "O":
            val = f"=IF(M{cur_row}>0,N{cur_row}/M{cur_row},0)"
        elif col_let == "R":
            val = f"=IF(P{cur_row}>0,Q{cur_row}/P{cur_row},0)"
        elif col_let in ("E", "G"):
            val = 5.0
        elif col_let == "S":
            val = 100

        cell = ws.cell(row=cur_row, column=c_idx, value=val)
        cell.font = font_bold
        cell.fill = fill_total_row
        cell.alignment = align_center
        cell.border = border
        if col_let in ("K", "O", "R"):
            cell.number_format = "0.0%"
        elif col_let in avg_cols:
            cell.number_format = "0.00"
        elif col_let in ("E", "G"):
            cell.number_format = "0.0"

    # 列宽设置
    col_widths = {
        "点评门店ID": 14,
        "美团门店ID": 14,
        "门店名称": 20,
        "门店城市": 10,
        "美团星级满分": 10,
        "美团星级": 9,
        "点评星级满分": 10,
        "点评星级": 9,
        "月新增好评指标": 12,
        "当月新增好评数": 12,
        "好评完成率": 11,
        "累计评价数": 11,
        "月核销金额指标": 12,
        "当月核销金额": 12,
        "核销金额完成率": 12,
        "月核销人数指标": 12,
        "当月核销人数": 12,
        "核销人数完成率": 12,
        "经营评分满分": 10,
        "经营评分等级": 11,
        "经营评分总分": 11,
        "基础信息": 9,
        "商品丰富度": 10,
        "服务质量": 9,
        "商家经营": 9,
        "附加分": 8,
        "最新上榜榜单及排名": 36,
        "区间累计上榜天数": 13,
    }
    for c_idx, col_name in enumerate(columns, 1):
        ws.column_dimensions[get_column_letter(c_idx)].width = col_widths.get(col_name, 12)

    ws.freeze_panes = "E2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{last_data_row}"


def export_excel_with_city_summary(
    columns: List[str],
    sheets_data: List[Tuple[str, List[Dict], str]],
    out_path: str,
) -> str:
    """支持单月单 Sheet，跨月自动按自然月拆多 Sheet 导出（每个 Sheet 均带同表城市汇总）。"""
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb = Workbook()
    for idx, (sheet_name, rows, date_range) in enumerate(sheets_data):
        ws = wb.active if idx == 0 else wb.create_sheet(title=sheet_name)
        ws.title = sheet_name
        _write_sheet_with_city_summary(ws, columns, rows, date_range)
    wb.save(out_path)
    return out_path


def main():
    parser = argparse.ArgumentParser(description="美团经营宝 · 28 列校区经营汇总表一键在线抓取工具（支持单/双账号合并）")
    parser.add_argument("--accounts", default="all", help="账号范围：all（全部已登录账号合并）/ 本部 / 广分 / 本部,广分")
    parser.add_argument("--shops", default="all", help="门店点评ID/中文店名/城市（逗号分隔）或 all 表示账号下全部门店")
    parser.add_argument("--range", dest="date_range", default="2026-12-01,2026-12-10", help="统计区间 YYYY-MM-DD,YYYY-MM-DD")
    parser.add_argument("--targets", default=DEFAULT_TARGETS_CFG, help="指标配置文件路径")
    parser.add_argument("--delay", type=float, default=1.0, help="请求间隔（秒），默认 1.0")
    parser.add_argument("--out", default="", help="输出 Excel 路径")
    args = parser.parse_args()

    parts = [p.strip() for p in args.date_range.split(",")]
    if len(parts) != 2:
        raise ValueError("--range 格式必须为 YYYY-MM-DD,YYYY-MM-DD")
    start_date, end_date = parts[0], parts[1]

    out_path = args.out or os.path.join(
        ROOT_DIR, "output", f"校区经营汇总_28列_{start_date.replace('-', '')}_{end_date.replace('-', '')}.xlsx"
    )

    targets_cfg = load_targets_config(args.targets)
    accounts = _resolve_target_accounts(args.accounts)
    print(f"本次参与采集账号：{', '.join(accounts)}")

    segments = _split_natural_months(start_date, end_date)
    is_single_month = len(segments) == 1

    sheets_data: List[Tuple[str, List[Dict], str]] = []
    columns: List[str] = []
    for seg_name, seg_start, seg_end, _is_full in segments:
        sheet_title = "校区经营汇总" if is_single_month else seg_name
        if not is_single_month:
            print(f"\n=== 跨月自动拆分：正在抓取 {sheet_title} ({seg_start} ~ {seg_end}) ===")

        seg_rows: List[Dict] = []
        for acc in accounts:
            print(f"\n--- 正在采集账号：{acc} ---")
            crawler = CampusSummary28Crawler(account=acc)
            try:
                cols, acc_rows = crawler.crawl(
                    shops=args.shops,
                    start_date=seg_start,
                    end_date=seg_end,
                    targets_cfg=targets_cfg,
                    delay=args.delay,
                )
                columns = cols
                seg_rows.extend(acc_rows)
            except RuntimeError as e:
                # 多账号按门店关键词过滤时，某个账号下无匹配门店属正常情况，继续采集下一个账号
                if len(accounts) > 1 and "未在账号门店列表中匹配到任何门店" in str(e):
                    print(f"      账号「{acc}」下无匹配门店，跳过。")
                    continue
                raise

        if not seg_rows:
            raise RuntimeError(f"在账号 {', '.join(accounts)} 下均未匹配到任何门店，请检查门店关键词：{args.shops}")

        merged_rows = _merge_account_rows(seg_rows)
        sheets_data.append((sheet_title, merged_rows, f"{seg_start},{seg_end}"))

    print(f"\n[5/5] 导出 Excel（共 {len(sheets_data)} 个 Sheet，含同表城市汇总）-> {out_path}")
    export_excel_with_city_summary(columns, sheets_data, out_path)
    print("完成！")


if __name__ == "__main__":
    main()
