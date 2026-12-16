# -*- coding: utf-8 -*-
"""
美团经营宝 · 20 列校区经营汇总表一键抓取脚本（crawl_campus_summary_20cols.py）

严格按最新 20 列需求表头，纯接口实时抓取并生成标准 Excel 汇总表：
  1. 点评门店ID
  2. 美团门店ID
  3. 门店名称
  4. 门店城市
  5. 美团星级
  6. 点评星级
  7. 近7天新增好评数
  8. {自定义区间}新增好评数（默认 12.1-12.10新增好评数）
  9. 累计评价数
 10. 近30天核销金额
 11. 门店等级
 12. 经营评分总分
 13. 基础信息
 14. 商品丰富度
 15. 服务质量
 16. 商家经营
 17. 附加分
 18. 近30天内新增好评数-分值
 19. 近30天内新增差评数
 20. 近30天IM60秒回复率（含自动回复）

使用示例：
    # 抓取指定测试校区（快速验证）
    python crawl_campus_summary_20cols.py --shops 889156735,6098439,5752181 --out output/校区经营汇总_20列_实测.xlsx

    # 抓取账号下全部校区（自定义好评区间）
    python crawl_campus_summary_20cols.py --shops all --good-review-range 2026-12-01,2026-12-10
"""

import argparse
import datetime
import io
import os
import random
import sys
import time
from collections import defaultdict
from typing import Dict, List, Optional, Tuple

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from business_score.client import BusinessScoreClient, load_credentials

ADVISER_URL = "https://e.dianping.com/gateway/adviser/data"
PRD_ALL = "1,2,3,4,5,6,11,12,13,14,15,16,17,18,19,20"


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


def _format_range_label(date_range: str) -> str:
    """将 '2026-12-01,2026-12-10' 转为 '12.1-12.10'。"""
    parts = [p.strip() for p in date_range.split(",")]
    if len(parts) != 2:
        return date_range
    try:
        d1 = datetime.date.fromisoformat(parts[0])
        d2 = datetime.date.fromisoformat(parts[1])
        return f"{d1.month}.{d1.day}-{d2.month}.{d2.day}"
    except Exception:
        return f"{parts[0]}~{parts[1]}"


def _default_ranges(today: Optional[datetime.date] = None) -> Tuple[str, str, str]:
    today = today or datetime.date.today()
    yesterday = today - datetime.timedelta(days=1)
    r7_start = yesterday - datetime.timedelta(days=6)
    r30_start = yesterday - datetime.timedelta(days=29)
    recent7 = f"{r7_start.isoformat()},{yesterday.isoformat()}"
    trade30 = f"{r30_start.isoformat()},{yesterday.isoformat()}"
    custom_good = f"{today.year}-12-01,{today.year}-12-10"
    return recent7, custom_good, trade30


class CampusSummary20Crawler:
    """20 列校区经营汇总表采集器"""

    def __init__(self, cookie: str = "", mtgsig: str = ""):
        c, s = load_credentials()
        self.cookie = cookie or c
        self.mtgsig = mtgsig or s
        if not self.cookie or not self.mtgsig:
            raise RuntimeError("未找到有效登录凭证（cookie / mtgsig），请先运行 python common/credentials.py 登录")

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

    def _adviser_get(self, params: Dict, retries: int = 3) -> Dict:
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
                if data.get("code") == 200:
                    return data
                last_err = RuntimeError(f"adviser 返回异常: code={data.get('code')}, msg={data.get('msg')}")
            except Exception as e:
                last_err = e
            if attempt < retries - 1:
                time.sleep(1.0 + random.uniform(0.2, 0.8))
        raise last_err

    def fetch_star(self, shop_id: str, date_range: str) -> Tuple[Optional[float], Optional[float]]:
        """拉取单店美团星级与点评星级。"""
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
        """拉取单店指定区间的新增好评数与累计评价数。"""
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
            "新增好评数": _to_num(kv.get("新增好评数"), as_int=True),
            "累计评价数": _to_num(kv.get("累计评价数"), as_int=True),
        }

    def fetch_trade30_redeem_map(self, shop_ids: List[str], trade30_range: str) -> Dict[str, float]:
        """批量拉取近30天门店核销金额（1 次接口请求下载官方汇总表并按点评门店ID聚合）。"""
        redeem_map: Dict[str, float] = defaultdict(float)
        # 若门店数较多，分批每批 50 家请求，防止 URL 过长
        batch_size = 50
        for i in range(0, len(shop_ids), batch_size):
            batch = shop_ids[i:i + batch_size]
            data = self._adviser_get({
                "pageType": "v5Trade",
                "componentId": "shopTradeShopRankDownload",
                "date": trade30_range,
                "shopIds": ",".join(batch),
                "prdIds": PRD_ALL,
            })
            file_url = (((data.get("data") or [{}])[0].get("body")) or {}).get("fileUrl")
            if not file_url:
                continue
            xb = self.sess.get(file_url, timeout=30).content
            wb = load_workbook(io.BytesIO(xb), data_only=True)
            ws = wb.worksheets[0]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            hdr = [str(h).strip() if h is not None else "" for h in rows[0]]
            id_idx = next((idx for idx, h in enumerate(hdr) if "点评门店ID" in h or "点评门店id" in h), None)
            amt_idx = next((idx for idx, h in enumerate(hdr) if h == "核销金额"), None)
            if id_idx is None or amt_idx is None:
                continue
            for r in rows[1:]:
                if not r or r[id_idx] is None:
                    continue
                sid = str(r[id_idx]).strip()
                val = _to_num(r[amt_idx])
                if isinstance(val, (int, float)):
                    redeem_map[sid] += float(val)
            if i + batch_size < len(shop_ids):
                time.sleep(0.5)
        return {k: (int(round(v)) if abs(v - round(v)) < 1e-6 else round(v, 2)) for k, v in redeem_map.items()}

    def crawl(
        self,
        shops: str = "all",
        recent7_range: str = "",
        good_review_range: str = "",
        trade30_range: str = "",
        limit: int = 0,
        delay: float = 0.4,
    ) -> Tuple[List[str], List[Dict]]:
        d_r7, d_custom, d_t30 = _default_ranges()
        recent7_range = recent7_range or d_r7
        good_review_range = good_review_range or d_custom
        trade30_range = trade30_range or d_t30
        custom_col_name = f"{_format_range_label(good_review_range)}新增好评数"

        columns = [
            "点评门店ID",
            "美团门店ID",
            "门店名称",
            "门店城市",
            "美团星级",
            "点评星级",
            "近7天新增好评数",
            custom_col_name,
            "累计评价数",
            "近30天核销金额",
            "门店等级",
            "经营评分总分",
            "基础信息",
            "商品丰富度",
            "服务质量",
            "商家经营",
            "附加分",
            "近30天内新增好评数-分值",
            "近30天内新增差评数",
            "近30天IM60秒回复率（含自动回复）",
        ]

        print(f"[1/4] 拉取门店列表与经营评分概览 (shops={shops})...")
        overviews = self.score_client.get_multi_shop_overview(shops)
        ov_map = {str(x.get("dpShopId")): x for x in overviews if x.get("dpShopId") is not None}

        norm = self.score_client._normalize_shop_ids(shops)
        target_ids = [x for x in norm.split(",") if x] if norm else list(ov_map.keys())
        if limit and limit > 0:
            target_ids = target_ids[:limit]
        print(f"      共锁定 {len(target_ids)} 家门店")

        print(f"[2/4] 批量拉取近30天门店核销金额 ({trade30_range})...")
        redeem_map = self.fetch_trade30_redeem_map(target_ids, trade30_range)
        print(f"      已获取 {len(redeem_map)} 家门店核销金额")

        print(f"[3/4] 逐店拉取星级、评价统计({recent7_range} & {good_review_range})与经营评分细项...")
        rows: List[Dict] = []
        for idx, sid in enumerate(target_ids, 1):
            ov = ov_map.get(sid, {})
            shop_name = ov.get("shopName") or ""
            branch = ov.get("shopBrunchName") or ""
            full_name = (
                f"{shop_name}（{branch}）"
                if (shop_name and branch and branch not in shop_name)
                else (shop_name or branch)
            )
            city = ov.get("cityName") or ""
            grade = ((ov.get("gradeInfo") or {}).get("gradeName")) if ov else self.score_client.get_shop_grade(sid)

            detail = self.score_client.get_shop_score_detail(sid)
            cats = detail["categories"]
            items = detail["items"]
            im_score = items.get("近30天IM60秒回复率 （含自动回复）")
            if im_score is None:
                im_score = items.get("近30天IM60秒回复率（含自动回复）")

            mt_star, dp_star = self.fetch_star(sid, trade30_range)
            rv7 = self.fetch_review_summary(sid, recent7_range)
            rv_custom = self.fetch_review_summary(sid, good_review_range)

            row = {
                "点评门店ID": sid,
                "美团门店ID": str(ov.get("mtShopId") or ""),
                "门店名称": full_name,
                "门店城市": city,
                "美团星级": mt_star,
                "点评星级": dp_star,
                "近7天新增好评数": rv7.get("新增好评数", 0),
                custom_col_name: rv_custom.get("新增好评数", 0),
                "累计评价数": rv7.get("累计评价数", 0),
                "近30天核销金额": redeem_map.get(sid, 0),
                "门店等级": grade or "暂无等级",
                "经营评分总分": _to_num(detail.get("经营评分总分")),
                "基础信息": _to_num(cats.get("基础信息")),
                "商品丰富度": _to_num(cats.get("商品丰富度")),
                "服务质量": _to_num(cats.get("服务质量")),
                "商家经营": _to_num(cats.get("商家经营")),
                "附加分": _to_num(cats.get("附加分")),
                "近30天内新增好评数-分值": _to_num(items.get("近30天内新增好评数")),
                "近30天内新增差评数": _to_num(items.get("近30天内新增差评数")),
                "近30天IM60秒回复率（含自动回复）": _to_num(im_score),
            }
            rows.append(row)
            print(
                f"      ({idx}/{len(target_ids)}) {full_name or sid} | 星级 {mt_star}/{dp_star} | "
                f"好评7d={row['近7天新增好评数']} 区间={row[custom_col_name]} 累计={row['累计评价数']} | "
                f"核销={row['近30天核销金额']} | {row['门店等级']} {row['经营评分总分']}分"
            )
            if idx < len(target_ids) and delay > 0:
                time.sleep(delay + random.uniform(0, 0.2))

        return columns, rows


def export_excel(columns: List[str], rows: List[Dict], out_path: str) -> str:
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "校区经营汇总"

    thin = Side(style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    fill_blue = PatternFill("solid", fgColor="DCE6F1")
    fill_green = PatternFill("solid", fgColor="E2EFDA")
    font_hdr = Font(name="Microsoft YaHei", size=10, bold=True, color="1F2328")
    font_body = Font(name="Microsoft YaHei", size=10, color="1F2328")
    font_red_bold = Font(name="Microsoft YaHei", size=10, bold=True, color="C00000")

    align_hdr = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    # 绿色高亮表头列（对应截图中的服务质量及 3 项服务质量细项分值）
    green_cols = {
        "服务质量",
        "近30天内新增好评数-分值",
        "近30天内新增差评数",
        "近30天IM60秒回复率（含自动回复）",
    }
    red_value_cols = {"近30天核销金额", "经营评分总分"}

    ws.append(columns)
    ws.row_dimensions[1].height = 38
    for c_idx, col_name in enumerate(columns, 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.font = font_hdr
        cell.fill = fill_green if col_name in green_cols else fill_blue
        cell.alignment = align_hdr
        cell.border = border

    for r_idx, row in enumerate(rows, 2):
        ws.row_dimensions[r_idx].height = 22
        for c_idx, col_name in enumerate(columns, 1):
            val = row.get(col_name)
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = font_red_bold if col_name in red_value_cols else font_body
            cell.alignment = align_left if col_name in ("门店名称", "点评门店ID", "美团门店ID") else align_center
            cell.border = border

    col_widths = {
        "点评门店ID": 13,
        "美团门店ID": 13,
        "门店名称": 30,
        "门店城市": 10,
        "美团星级": 9,
        "点评星级": 9,
        "近7天新增好评数": 11,
        "累计评价数": 10,
        "近30天核销金额": 13,
        "门店等级": 10,
        "经营评分总分": 11,
        "基础信息": 9,
        "商品丰富度": 10,
        "服务质量": 9,
        "商家经营": 9,
        "附加分": 8,
        "近30天内新增好评数-分值": 14,
        "近30天内新增差评数": 13,
        "近30天IM60秒回复率（含自动回复）": 16,
    }
    for c_idx, col_name in enumerate(columns, 1):
        w = col_widths.get(col_name, 13)
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{max(len(rows) + 1, 2)}"

    wb.save(out_path)
    return out_path


def main():
    d_r7, d_custom, d_t30 = _default_ranges()
    parser = argparse.ArgumentParser(description="美团经营宝 · 20 列校区经营汇总表一键抓取工具")
    parser.add_argument("--shops", default="all", help="门店点评ID（逗号分隔）或 all 表示账号下全部门店")
    parser.add_argument("--recent7-range", default=d_r7, help=f"近7天好评区间，默认 {d_r7}")
    parser.add_argument("--good-review-range", default=d_custom, help=f"自定义好评区间，默认 {d_custom}")
    parser.add_argument("--trade30-range", default=d_t30, help=f"近30天核销金额区间，默认 {d_t30}")
    parser.add_argument("--limit", type=int, default=0, help="仅抓取前 N 家门店（用于快速测试，0 表示不限制）")
    parser.add_argument("--delay", type=float, default=0.4, help="每家门店请求间隔（秒），默认 0.4")
    parser.add_argument(
        "--out",
        default="",
        help="输出 Excel 路径（默认 output/校区经营汇总_20列_YYYYMMDD.xlsx）",
    )
    args = parser.parse_args()

    out_path = args.out or os.path.join(
        ROOT_DIR, "output", f"校区经营汇总_20列_{datetime.date.today().strftime('%Y%m%d')}.xlsx"
    )

    crawler = CampusSummary20Crawler()
    columns, rows = crawler.crawl(
        shops=args.shops,
        recent7_range=args.recent7_range,
        good_review_range=args.good_review_range,
        trade30_range=args.trade30_range,
        limit=args.limit,
        delay=args.delay,
    )
    print(f"[4/4] 导出 Excel -> {out_path}")
    export_excel(columns, rows, out_path)
    print(f"完成！共写入 {len(rows)} 行 × {len(columns)} 列。")


if __name__ == "__main__":
    main()
