# -*- coding: utf-8 -*-
"""
交易分析细分表采集客户端（trade_analysis/detail_client.py）

覆盖桌面官方导出的全部交易细分报表，支持按任意门店（单店、多店逗号拼接、或 `0` 代表全部门店）
和任意起止日期（YYYY-MM-DD）一次性拉取与官方导出 100% 同构的明细表或 JSON 汇总：

1. new_old        -> 交易分析-分新老客数据（13 列）
2. product        -> 商品交易数据（18 列）
3. redeem_status  -> 交易分析-核销情况数据（10 列）
4. refund_reason  -> 交易分析-退款原因数据（12 列）
5. shop_daily     -> 门店交易数据（15 列，逐日×门店完整版）

命令行示例：
    python -m trade_analysis.detail_client --table all --shops 889156735,6098439 --begin 2026-11-01 --end 2026-11-30 --out-dir output/sample
"""
import argparse
import io
import json
import os
import time
from typing import Dict, List, Optional, Sequence, Tuple, Union

import requests
from openpyxl import load_workbook

_CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_ROOT = os.path.dirname(_CURRENT_DIR)


def load_credentials() -> Tuple[str, str]:
    candidates = [
        os.path.join(_PROJECT_ROOT, "auth", "credentials.json"),
        os.path.expanduser(r"~\.workbuddy\skills\meituan-jyb-automation\auth\credentials.json"),
    ]
    for fp in candidates:
        if os.path.exists(fp):
            with open(fp, encoding="utf-8") as f:
                data = json.load(f)
                c, s = data.get("cookie", ""), data.get("mtgsig", "")
                if c and s:
                    return c, s
    return "", ""


PRD_IDS_ALL = "1,2,3,4,5,6,11,12,13,14,15,16,17,18,19,20"

TABLE_SPECS: Dict[str, Dict] = {
    "new_old": {
        "cn_name": "交易分析-分新老客数据",
        "pageType": "v5Trade",
        "downloadComponentId": "newAndOldGtvDataDownload",
        "summaryComponentId": "newAndOldUserTable",
        "extra": {},
        "locked_columns": [
            "日期", "省份", "城市", "点评门店ID", "门店名称",
            "新客下单人数", "新客下单券数", "新客下单金额（原价）", "新客下单金额",
            "老客下单人数", "老客下单券数", "老客下单金额（原价）", "老客下单金额",
        ],
    },
    "product": {
        "cn_name": "商品交易数据",
        "pageType": "v5Trade",
        "downloadComponentId": "shopTradeProductRankDownload",
        "summaryComponentId": None,
        "extra": {"prdIds": PRD_IDS_ALL},
        "locked_columns": [
            "日期", "商品类型", "商品ID", "商品名称", "省份", "城市", "点评门店ID", "门店名称",
            "下单人数", "下单券数", "下单金额（原价）", "下单金额",
            "核销人数", "核销券数", "核销金额（原价）", "核销金额",
            "退款券数", "退款金额（原价）",
        ],
    },
    "redeem_status": {
        "cn_name": "交易分析-核销情况数据",
        "pageType": "shopRedeemedInfo",
        "downloadComponentId": "shopRedeemedDataDownload",
        "summaryComponentId": "shopRedeemedTable",
        "extra": {},
        "locked_columns": [
            "下单日期", "商品类型", "商品ID", "商品名称",
            "已核销券数", "待使用券数", "已退款券数",
            "已核销售价金额", "待使用售价金额", "已退款售价金额",
        ],
    },
    "refund_reason": {
        "cn_name": "交易分析-退款原因数据",
        "pageType": "shopRefundInfo",
        "downloadComponentId": "RefundDataDownload",
        "summaryComponentId": "shopRefundData",
        "extra": {},
        "locked_columns": [
            "日期", "商品类型", "商品ID", "商品名称", "省份", "城市", "点评门店ID", "门店名称",
            "退款一级原因", "退款二级原因", "退款券数", "退款售价金额",
        ],
    },
    "shop_daily": {
        "cn_name": "门店交易数据",
        "pageType": "v5Trade",
        "downloadComponentId": "shopTradeShopRankDownload",
        "summaryComponentId": None,
        "extra": {"prdIds": PRD_IDS_ALL},
        "locked_columns": [
            "日期", "省份", "城市", "点评门店ID", "门店名称",
            "下单人数", "下单券数", "下单金额（原价）", "下单金额",
            "核销人数", "核销券数", "核销金额（原价）", "核销金额",
            "退款券数", "退款金额（原价）",
        ],
    },
    "product_type_summary": {
        "cn_name": "商品类型交易汇总数据",
        "pageType": "v5Trade",
        "downloadComponentId": "shopTradeTendencyDownload",
        "summaryComponentId": None,
        "extra": {"prdIds": PRD_IDS_ALL},
        "locked_columns": [
            "日期", "商品类型",
            "下单人数", "下单券数", "下单金额（原价）", "下单金额",
            "核销人数", "核销券数", "核销金额（原价）", "核销金额",
            "退款券数", "退款金额（原价）",
        ],
    },
}


class TradeDetailClient:
    """美团经营宝 - 交易分析全系列细分表客户端"""

    ADVISER_URL = "https://e.dianping.com/gateway/adviser/data"

    DEFAULT_HEADERS = {
        "Accept": "application/json, text/plain, */*",
        "Origin": "https://h5.dianping.com",
        "Referer": "https://h5.dianping.com/",
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36"
        ),
    }

    def __init__(self, cookie: str = None, mtgsig: str = None):
        c, s = load_credentials()
        self.cookie = cookie or c
        self.mtgsig = mtgsig or s
        if not self.cookie or not self.mtgsig:
            raise RuntimeError("未找到有效登录凭证（cookie / mtgsig），请先运行 python common/credentials.py 登录")
        self.session = requests.Session()
        self.session.headers.update(self.DEFAULT_HEADERS)
        self.session.headers["Cookie"] = self.cookie

    @staticmethod
    def _normalize_shop_ids(shop_ids: Union[None, str, Sequence[str]]) -> str:
        if not shop_ids or str(shop_ids).strip() in ("0", "all", "ALL", "*"):
            return "0"
        if isinstance(shop_ids, (list, tuple, set)):
            return ",".join(str(x).strip() for x in shop_ids if str(x).strip())
        return ",".join(x.strip() for x in str(shop_ids).split(",") if x.strip())

    def get_summary_json(
        self,
        table_key: str,
        begin_date: str,
        end_date: str,
        shop_ids: Union[None, str, Sequence[str]] = "0",
        platform: str = "0",
    ) -> List[Dict]:
        """获取页面 JSON 汇总表（适用于 new_old / redeem_status / refund_reason）。"""
        spec = TABLE_SPECS[table_key]
        if not spec["summaryComponentId"]:
            raise ValueError(f"{table_key} 请使用 fetch_table / download_excel 获取明细")
        params = {
            "source": "1",
            "device": "pc",
            "pageType": spec["pageType"],
            "componentId": spec["summaryComponentId"],
            "date": f"{begin_date},{end_date}",
            "shopIds": self._normalize_shop_ids(shop_ids),
            "platform": str(platform),
            "yodaReady": "h5",
            "csecplatform": "4",
            "csecversion": "4.2.0",
            "mtgsig": self.mtgsig,
        }
        params.update(spec["extra"])
        resp = self.session.get(self.ADVISER_URL, params=params, timeout=25).json()
        if resp.get("code") != 200:
            raise RuntimeError(f"{table_key} summary 调用失败: {resp}")
        comp = (resp.get("data") or [{}])[0]
        return ((comp.get("body") or {}).get("tr")) or []

    def fetch_xlsx_bytes(
        self,
        table_key: str,
        begin_date: str,
        end_date: str,
        shop_ids: Union[None, str, Sequence[str]] = "0",
        platform: str = "0",
    ) -> bytes:
        """调用经营参谋官方明细导出端点，1 次请求直接拉取单店/多店/全店官方同构 xlsx 字节流。"""
        if table_key not in TABLE_SPECS:
            raise KeyError(f"未知表名 {table_key}，可选: {list(TABLE_SPECS.keys())}")
        spec = TABLE_SPECS[table_key]
        params = {
            "source": "1",
            "device": "pc",
            "pageType": spec["pageType"],
            "componentId": spec["downloadComponentId"],
            "date": f"{begin_date},{end_date}",
            "shopIds": self._normalize_shop_ids(shop_ids),
            "platform": str(platform),
            "yodaReady": "h5",
            "csecplatform": "4",
            "csecversion": "4.2.0",
            "mtgsig": self.mtgsig,
        }
        params.update(spec["extra"])
        resp = self.session.get(self.ADVISER_URL, params=params, timeout=30).json()
        if resp.get("code") != 200:
            raise RuntimeError(f"{spec['cn_name']} 接口返回错误: {resp}")
        comp = (resp.get("data") or [{}])[0]
        file_url = ((comp.get("body") or {}).get("fileUrl")) if isinstance(comp.get("body"), dict) else None
        if not file_url:
            raise RuntimeError(f"{spec['cn_name']} 未返回 fileUrl: {resp}")
        dl = requests.get(file_url, timeout=30)
        dl.raise_for_status()
        return dl.content

    def fetch_table(
        self,
        table_key: str,
        begin_date: str,
        end_date: str,
        shop_ids: Union[None, str, Sequence[str]] = "0",
        platform: str = "0",
    ) -> Dict:
        """拉取明细并解析为 {'headers': [...], 'rows': [...]} 结构化字典。"""
        xb = self.fetch_xlsx_bytes(table_key, begin_date, end_date, shop_ids=shop_ids, platform=platform)
        wb = load_workbook(io.BytesIO(xb), data_only=True)
        ws = wb.worksheets[0]
        all_rows = list(ws.iter_rows(values_only=True))
        headers = list(all_rows[0]) if all_rows else TABLE_SPECS[table_key]["locked_columns"]
        rows = [list(r) for r in all_rows[1:] if any(x not in (None, "") for x in r)]
        return {"headers": headers, "rows": rows}

    def save_excel(
        self,
        table_key: str,
        out_path: str,
        begin_date: str,
        end_date: str,
        shop_ids: Union[None, str, Sequence[str]] = "0",
        platform: str = "0",
    ) -> str:
        """直接保存为官方同构 .xlsx 文件。"""
        xb = self.fetch_xlsx_bytes(table_key, begin_date, end_date, shop_ids=shop_ids, platform=platform)
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        with open(out_path, "wb") as f:
            f.write(xb)
        return out_path


def main():
    ap = argparse.ArgumentParser(description="抓取美团经营宝交易分析细分表（分新老客 / 商品交易 / 核销情况 / 退款原因 / 门店交易）")
    ap.add_argument("--table", default="all", choices=["all", *TABLE_SPECS.keys()], help="要抓取的表类型")
    ap.add_argument("--shops", default="0", help="点评门店ID，多个用逗号分隔；0 代表全部门店")
    ap.add_argument("--begin", required=True, help="开始日期 YYYY-MM-DD")
    ap.add_argument("--end", required=True, help="结束日期 YYYY-MM-DD")
    ap.add_argument("--platform", default="0", help="0=全平台, 1=点评, 2=美团")
    ap.add_argument("--out-dir", default=os.path.join(_PROJECT_ROOT, "output"), help="输出目录")
    args = ap.parse_args()

    cli = TradeDetailClient()
    keys = ["new_old", "product", "redeem_status", "refund_reason"] if args.table == "all" else [args.table]
    for idx, k in enumerate(keys):
        if idx > 0:
            time.sleep(1.0)
        cn = TABLE_SPECS[k]["cn_name"]
        out_fp = os.path.join(args.out_dir, f"{cn}_{args.begin}_{args.end}.xlsx")
        cli.save_excel(k, out_fp, args.begin, args.end, shop_ids=args.shops, platform=args.platform)
        t = cli.fetch_table(k, args.begin, args.end, shop_ids=args.shops, platform=args.platform) if False else None
        wb = load_workbook(out_fp, data_only=True)
        ws = wb.worksheets[0]
        print(f"[OK] {cn} -> {out_fp} ({ws.max_row - 1} 行 x {ws.max_column} 列)")


if __name__ == "__main__":
    main()
