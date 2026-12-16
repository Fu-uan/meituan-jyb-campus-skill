# 美团经营宝 · 多校区经营数据自动采集 Skill

基于美团/大众点评经营宝后台接口的**多校区经营数据一键采集与 Excel 汇总工具**（内置 `SKILL.md`，可直接作为 Agent Skill 使用）。

- **100% 在线实时抓取**：复用商家后台登录态，自动获取账号下全部门店（新增校区自动纳入，无需维护静态名单）。
- **28 列标准汇总表 + 同表城市汇总**：一键输出双端星级、当月新增好评与完成率、核销金额/人数与完成率、经营评分等级/总分/5 大维度、双端榜单最新排名与区间累计上榜天数，并在同一张 Sheet 下方自动生成各城市汇总与全量总计（Excel 动态公式联动）。
- **单月 / 跨月自适应**：单月区间输出 1 个 Sheet；跨月/多月区间自动按自然月拆分为多个 Sheet，每个 Sheet 独立对照当月指标。
- **内置多模块采集客户端**：集成经营评分（`business_score`）、榜单分析（`ranking_analysis`）以及 [`Meituan-Business-Management-Assistant-for-Automation`](https://github.com/morisakana6-lang/Meituan-Business-Management-Assistant-for-Automation) 的 9 大经营宝实时采集客户端。

---

## 目录结构

```text
meituan-jyb-campus-dashboard/
├─ SKILL.md                        # Agent Skill 定义与自然语言调用规范
├─ crawl_campus_summary_28cols.py  # 28 列校区经营汇总一键抓取入口（含同表城市汇总）
├─ crawl_campus_summary_20cols.py  # 20 列精简版汇总抓取入口
├─ config/
│  └─ campus_targets.json          # 各城市/特殊校区月度考核指标配置
├─ business_score/                 # 经营评分（总分、等级、5 大维度与细项）采集客户端
├─ ranking_analysis/               # 经营参谋双端榜单采集模块
├─ common/                         # 登录态与凭证管理（Edge 弹窗扫码）、公共样式
├─ trade_analysis/                 # 交易分析实时采集客户端（含多店批量下载）
├─ star_rating/                    # 星级评分实时采集客户端
├─ review_statistics/              # 评价统计实时采集客户端
├─ shop_review/                    # 门店评论明细采集客户端
├─ simple_board/                   # 简版看板采集客户端
├─ customer_flow/                  # 客流分析采集客户端
├─ online_consultation/            # 在线咨询采集客户端
├─ quantianzhan/                   # 全站推广采集客户端
├─ tuiguangtong/                   # 推广通采集客户端
├─ output/                         # 导出的 Excel 产物（已 gitignore）
├─ auth/                           # 登录态与凭证，自动生成（已 gitignore，绝不入库）
├─ requirements.txt
└─ .gitignore
```

---

## 快速开始

### 1. 安装依赖

```powershell
pip install -r requirements.txt
```

### 2. 首次扫码登录（凭证仅保存在本机）

```powershell
python common\credentials.py
```

弹出 Edge 窗口登录美团经营宝账号后，自动保存本地登录态至 `auth/auth.json` 与 `auth/credentials.json`（有效期内可重复使用，无需每次扫码）。

### 3. 一键导出 28 列校区经营汇总 Excel

```powershell
# 导出所有门店当月数据
python crawl_campus_summary_28cols.py --shops all --range 2026-12-01,2026-12-15

# 导出指定门店（支持中文店名关键词、城市名或点评门店 ID）
python crawl_campus_summary_28cols.py --shops "万江校区,常平校区" --range 2026-12-01,2026-12-10

# 导出跨两个月数据（自动按自然月拆 Sheet）
python crawl_campus_summary_28cols.py --shops all --range 2026-11-01,2026-12-15
```

考核指标可在 `config/campus_targets.json` 中按城市或校区关键词自由调整，修改即生效，无需改动代码。
