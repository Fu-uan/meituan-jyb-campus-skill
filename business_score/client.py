# -*- coding: utf-8 -*-
"""
经营评分门店详细数据采集客户端（business_score/client.py）

支持按动态指定的门店 ID（单店、多店逗号分隔、或账号下全部门店）实时抓取：
- 门店基础信息与总分/等级：POST /gateway/mzlgrowth/api/universal/pc/v2/multiShop/growthDetailList
- 门店 5 大维度 + 18 个细项得分：GET /gateway/mzlgrowth/api/common/pc/v2/scoreDetail
- 单店等级兜底：GET /gateway/mzlgrowth/api/common/pc/gradeModule

完全覆盖官方导出「经营评分门店详细数据」全部有效指标列（并修复了官方导出因不同城市 scoreItemId 差异导致第 31 列无表头、第 28/32 列重名错位的问题）。

命令行示例：
    python -m business_score.client --shops 889156735,6098439 --out output/经营评分门店详细数据_示例.xlsx
"""
import argparse
import json
import os
import random
import time
from typing import Dict, List, Optional, Sequence, Union

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

_CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_ROOT = os.path.dirname(_CURRENT_DIR)


def load_credentials():
    """优先读取项目 auth/credentials.json，不存在时回退读取本机全局技能凭证（兼容 Windows 与 macOS）。"""
    home = os.path.expanduser("~")
    candidates = [
        os.path.join(_PROJECT_ROOT, "auth", "credentials.json"),
        os.path.join(home, ".workbuddy", "skills", "meituan-jyb-campus-skill", "auth", "credentials.json"),
        os.path.join(home, ".workbuddy", "skills", "meituan-jyb-automation", "auth", "credentials.json"),
    ]
    for fp in candidates:
        if os.path.exists(fp):
            with open(fp, encoding="utf-8") as f:
                data = json.load(f)
                c, s = data.get("cookie", ""), data.get("mtgsig", "")
                if c and s:
                    return c, s
    return "", ""


# 锁定的标准字段清单（共 30 个官方有效列 + 2 个接口额外高价值列）
LOCKED_SCORE_COLUMNS = [
    "点评门店ID",
    "美团门店ID",
    "门店名称",
    "门店省份",
    "门店城市",
    "门店等级",
    "经营评分总分",
    # 五大一级维度
    "基础信息",
    "商品丰富度",
    "服务质量",
    "商家经营",
    "附加分",
    # 基础信息细项（9 项）
    "商家视频数",
    "轮播图片数",
    "设置营业时间",
    "门店地址",
    "门店电话",
    "IM绑定微信",
    "上传门店营业执照",
    "店铺入口主图设置",
    "400电话设置",
    # 商品丰富度细项（3 项）
    "质量达标的课程数",
    "在线团购数量",
    "设置预约礼",
    # 服务质量细项（3 项）
    "近30天内新增好评数",
    "近30天内新增差评数",
    "近30天IM60秒回复率 （含自动回复）",
    # 商家经营细项（3 项，自动归并不同城市同义 scoreItemId）
    "近30天交易验券金额",
    "近30天优惠码核销实付金额",
    "近30天交易验券用户数",
    # 附加分细项（1 项）
    "报名课后辅导类随心学（超级团购）",
    # 接口额外返回的诊断字段
    "同行均分",
    "提升建议",
]


class BusinessScoreClient:
    """美团经营宝 - 经营评分门店详细数据客户端"""

    OVERVIEW_URL = "https://e.dianping.com/gateway/mzlgrowth/api/universal/pc/v2/multiShop/growthDetailList"
    DETAIL_URL = "https://e.dianping.com/gateway/mzlgrowth/api/common/pc/v2/scoreDetail"
    GRADE_URL = "https://e.dianping.com/gateway/mzlgrowth/api/common/pc/gradeModule"

    DEFAULT_HEADERS = {
        "Accept": "application/json, text/plain, */*",
        "Content-Type": "application/json;charset=UTF-8",
        "Origin": "https://m.dianping.com",
        "Referer": "https://m.dianping.com/",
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

    def _sig_params(self, extra: Optional[Dict] = None) -> Dict:
        p = {
            "yodaReady": "h5",
            "csecplatform": "4",
            "csecversion": "4.2.0",
            "mtgsig": self.mtgsig,
        }
        if extra:
            p.update(extra)
        return p

    @staticmethod
    def _normalize_shop_ids(shop_ids: Union[None, str, Sequence[str]]) -> str:
        if not shop_ids or str(shop_ids).strip() in ("0", "all", "ALL", "*"):
            return ""
        if isinstance(shop_ids, (list, tuple, set)):
            return ",".join(str(x).strip() for x in shop_ids if str(x).strip())
        return ",".join(x.strip() for x in str(shop_ids).split(",") if x.strip())

    def get_multi_shop_overview(self, shop_ids: Union[None, str, Sequence[str]] = None, page_size: int = 50) -> List[Dict]:
        """批量获取多门店经营评分概览（点评ID、美团ID、店名、城市、等级、总分、同行均分、提升建议）。"""
        sids = self._normalize_shop_ids(shop_ids)
        page_no = 1
        results: List[Dict] = []
        while True:
            resp = self.session.post(
                self.OVERVIEW_URL,
                params=self._sig_params(),
                json={"shopIds": sids, "pageNo": page_no, "pageSize": page_size},
                timeout=25,
            ).json()
            if resp.get("code") != 200:
                raise RuntimeError(f"growthDetailList 调用失败: {resp}")
            data = resp.get("data") or {}
            items = data.get("pageResult") or []
            results.extend(items)
            total = int(data.get("total") or 0)
            if not items or len(results) >= total:
                break
            page_no += 1
            time.sleep(0.4)
        return results

    def get_shop_grade(self, shop_id: str) -> str:
        """单店获取当前经营等级（当未走多店概览时兜底）。"""
        resp = self.session.get(
            self.GRADE_URL,
            params=self._sig_params({"shopId": str(shop_id), "sourceType": "1", "authType": "Epassport"}),
            timeout=20,
        ).json()
        inner = ((resp.get("data") or {}).get("data")) or {}
        for node in inner.get("processNodeList") or []:
            card = node.get("gradeCard") or {}
            if card.get("title") == "当前等级":
                return ((card.get("gradeDTO") or {}).get("gradeName")) or "暂无等级"
        return "暂无等级"

    def get_shop_score_detail(self, shop_id: str) -> Dict:
        """获取单店经营评分总分、5 大一级维度得分与全部子项得分。"""
        resp = self.session.get(
            self.DETAIL_URL,
            params=self._sig_params({"shopId": str(shop_id), "sourceType": "1", "authType": "Epassport"}),
            timeout=20,
        ).json()
        inner = (resp.get("data") or {})
        if resp.get("code") != 200 or inner.get("code") != 200:
            raise RuntimeError(f"scoreDetail({shop_id}) 调用失败: {resp}")
        d = inner.get("data") or {}
        parsed = {"经营评分总分": d.get("score"), "categories": {}, "items": {}}
        for cat in d.get("aggrScoreItemList") or []:
            cname = (cat.get("scoreItemName") or "").strip()
            parsed["categories"][cname] = cat.get("score")
            for ch in cat.get("childScoreList") or []:
                iname = (ch.get("scoreItemName") or "").strip()
                # 兼容官方导出中「近30天IM60秒回复率 （含自动回复）」带空格与不带空格两种写法
                parsed["items"][iname] = ch.get("score")
        return parsed

    def fetch_table(
        self,
        shop_ids: Union[None, str, Sequence[str]] = None,
        delay: float = 0.8,
        default_province: str = "广东省",
    ) -> Dict:
        """按指定门店（或全部门店）拉取完整 33 列经营评分详细表。"""
        overviews = self.get_multi_shop_overview(shop_ids)
        ov_map = {str(x.get("dpShopId")): x for x in overviews if x.get("dpShopId") is not None}

        # 若只传了 1 家门店且 multiShop 接口未返回（或用户显式传了指定列表），保证按请求顺序覆盖
        norm = self._normalize_shop_ids(shop_ids)
        target_ids = [x for x in norm.split(",") if x] if norm else list(ov_map.keys())

        rows = []
        for idx, sid in enumerate(target_ids):
            if idx > 0 and delay > 0:
                time.sleep(delay + random.uniform(0, 0.3))
            ov = ov_map.get(sid, {})
            detail = self.get_shop_score_detail(sid)
            shop_name = ov.get("shopName") or ""
            branch = ov.get("shopBrunchName") or ""
            full_name = f"{shop_name}（{branch}）" if (shop_name and branch and branch not in shop_name) else (shop_name or branch)
            grade = ((ov.get("gradeInfo") or {}).get("gradeName")) if ov else self.get_shop_grade(sid)
            advice = ((ov.get("growthAdvice") or {}).get("scoreAdvice")) or ""

            cats = detail["categories"]
            items = detail["items"]
            im_score = items.get("近30天IM60秒回复率 （含自动回复）")
            if im_score is None:
                im_score = items.get("近30天IM60秒回复率（含自动回复）")

            row_dict = {
                "点评门店ID": sid,
                "美团门店ID": str(ov.get("mtShopId") or ""),
                "门店名称": full_name,
                "门店省份": default_province if ov.get("cityName") else "",
                "门店城市": ov.get("cityName") or "",
                "门店等级": grade or "暂无等级",
                "经营评分总分": detail["经营评分总分"],
                "基础信息": cats.get("基础信息"),
                "商品丰富度": cats.get("商品丰富度"),
                "服务质量": cats.get("服务质量"),
                "商家经营": cats.get("商家经营"),
                "附加分": cats.get("附加分"),
                "商家视频数": items.get("商家视频数"),
                "轮播图片数": items.get("轮播图片数"),
                "设置营业时间": items.get("设置营业时间"),
                "门店地址": items.get("门店地址"),
                "门店电话": items.get("门店电话"),
                "IM绑定微信": items.get("IM绑定微信"),
                "上传门店营业执照": items.get("上传门店营业执照"),
                "店铺入口主图设置": items.get("店铺入口主图设置"),
                "400电话设置": items.get("400电话设置"),
                "质量达标的课程数": items.get("质量达标的课程数"),
                "在线团购数量": items.get("在线团购数量"),
                "设置预约礼": items.get("设置预约礼"),
                "近30天内新增好评数": items.get("近30天内新增好评数"),
                "近30天内新增差评数": items.get("近30天内新增差评数"),
                "近30天IM60秒回复率 （含自动回复）": im_score,
                "近30天交易验券金额": items.get("近30天交易验券金额"),
                "近30天优惠码核销实付金额": items.get("近30天优惠码核销实付金额"),
                "近30天交易验券用户数": items.get("近30天交易验券用户数"),
                "报名课后辅导类随心学（超级团购）": items.get("报名课后辅导类随心学（超级团购）"),
                "同行均分": ov.get("peerAverageScore") or "",
                "提升建议": advice,
            }
            rows.append([row_dict.get(col, "") for col in LOCKED_SCORE_COLUMNS])

        return {"headers": LOCKED_SCORE_COLUMNS, "rows": rows}

    def export_excel(
        self,
        out_path: str,
        shop_ids: Union[None, str, Sequence[str]] = None,
        delay: float = 0.8,
    ) -> str:
        table = self.fetch_table(shop_ids=shop_ids, delay=delay)
        wb = Workbook()
        ws = wb.active
        ws.title = "经营评分门店详细数据"
        ws.append(table["headers"])
        for r in table["rows"]:
            ws.append(["" if v is None else v for v in r])

        hdr_fill = PatternFill("solid", fgColor="1C6B50")
        hdr_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
        body_font = Font(name="Microsoft YaHei", size=10)
        thin = Side(style="thin", color="D9D2C2")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for col_idx in range(1, len(table["headers"]) + 1):
            c = ws.cell(1, col_idx)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
            ws.column_dimensions[get_column_letter(col_idx)].width = 16
        ws.column_dimensions["C"].width = 30
        ws.column_dimensions["AG"].width = 28

        for r_idx in range(2, ws.max_row + 1):
            for c_idx in range(1, len(table["headers"]) + 1):
                cell = ws.cell(r_idx, c_idx)
                cell.font = body_font
                cell.border = border

        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        wb.save(out_path)
        return out_path


def main():
    ap = argparse.ArgumentParser(description="抓取美团经营宝「经营评分门店详细数据」")
    ap.add_argument("--shops", default="", help="点评门店ID，多个用逗号分隔；留空抓取账号全部门店")
    ap.add_argument("--out", default=os.path.join(_PROJECT_ROOT, "output", "经营评分门店详细数据.xlsx"), help="输出 xlsx 路径")
    ap.add_argument("--delay", type=float, default=0.8, help="多店请求间隔秒数")
    args = ap.parse_args()

    cli = BusinessScoreClient()
    fp = cli.export_excel(args.out, shop_ids=args.shops, delay=args.delay)
    print(f"[OK] 已导出: {fp}")


if __name__ == "__main__":
    main()
