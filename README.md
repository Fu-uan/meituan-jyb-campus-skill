# 美团经营宝 · 多校区运营数据看板

把美团/大众点评经营宝后台的**多校区运营数据采集 → 汇总 → 可视化看板 / Excel 报表**串成一条可重复运行的流水线。

- **数据获取**：复用 Edge 登录态，按店抓取经营参谋「榜单分析」30 天逐日排名与「评价统计」逐日真实新增好评，低频请求、断点续跑。
- **数据汇总**：合并经营宝官方导出的经营评分、交易、新老客、星级、评价等报表，输出一份 `dashboard_data.json`。
- **可视化看板**：把 JSON 注入单文件模板，生成**离线可用、数据内嵌**的 HTML 看板（按周/按月看波动、筛选联动、明细排序、CSV 导出、校区档案抽屉）。
- **Excel 报表**：输出以下 8 个独立 `.xlsx` 文件，约 5~13 秒导出：
  - `经营总览_<起>_<止>.xlsx`
  - `经营评分门店详细数据_<起>_<止>.xlsx`
  - `评价数据_<起>_<止>.xlsx`
  - `星级排名数据_<起>_<止>.xlsx`
  - `星级变化数据_<起>_<止>.xlsx`
  - `门店交易数据_<起>_<止>.xlsx`
  - `交易分析-分新老客数据_<起>_<止>.xlsx`
  - `各校区榜单分析_<起>_<止>.xlsx`（含 `各校区榜单分析` / `上榜汇总` / `月度校区榜单汇总` 3 个子表）
- **内置开源采集模块**：已完整融合 [`Meituan-Business-Management-Assistant-for-Automation`](https://github.com/morisakana6-lang/Meituan-Business-Management-Assistant-for-Automation) 的 9 大经营宝实时采集客户端（交易分析、星级评分、评论统计、门店评论、简版看板、客流分析、在线咨询、全站推广、推广通），克隆本仓库即可直接使用。

---

## 目录结构

```text
meituan-jyb-campus-dashboard/
├─ common/                      # 登录、凭证与通用样式
│  ├─ credentials.py            # 首次登录 / 登录态刷新（Edge 弹窗）
│  ├─ fetch_mtgsig.py           # 用已有登录态补抓 mtgsig
│  └─ excel_styles.py           # Excel 公共样式
├─ trade_analysis/              # 交易分析实时采集客户端（/mda/v5/trade）
├─ star_rating/                 # 星级评分实时采集客户端（starInfoRealtime）
├─ review_statistics/           # 评价统计实时采集客户端（reviewAnalysisV2）
├─ shop_review/                 # 门店评论明细采集客户端
├─ simple_board/                # 简版看板采集客户端
├─ customer_flow/               # 客流分析采集客户端
├─ online_consultation/         # 在线咨询采集客户端
├─ quantianzhan/                # 全站推广采集客户端
├─ tuiguangtong/                # 推广通采集客户端
├─ summary_report_generator.py  # 多板块汇总报表生成器
├─ ranking_analysis/            # 经营参谋榜单 / 星级 / 评价等扩展模块
│  ├─ client.py                 # 浏览器上下文调用 /gateway/adviser/data（新鲜 mtgsig）
│  ├─ all_shops.py              # 多店榜单宽表构建、门店解析、字段映射
│  ├─ monthly_rank.py           # 30 天逐日榜单抓取（检查点续跑、权限剔除）
│  ├─ monthly_report.py         # 30 天榜单宽表 / 上榜汇总构建（供导出脚本生成独立榜单工作簿）
│  ├─ score_panel.py            # 经营评分 + 双平台星级整理
│  ├─ reconcile.py              # 官方导出 vs 抓取结果对账
│  ├─ shops.example.json        # 门店名单模板（复制为 shops.json 使用）
│  └─ shop_config.json          # 单板块板块配置模板
├─ dashboard/                   # 看板数据汇总与页面生成
│  ├─ build_dashboard_data.py   # 官方导出 + 原始 JSON → dashboard_data.json
│  ├─ crawl_review_daily.py     # 逐日真实新增好评抓取（评价统计日趋势接口）
│  ├─ render_dashboard.py       # JSON 注入模板 → 单文件 HTML
│  ├─ export_metrics_excel.py   # dashboard_data.json + 榜单原始档 → 7 个独立经营单表 + 1 个榜单分析工作簿（3 子表）
│  └─ dashboard_template.html   # 看板模板（占位符 /*__DATA__*/）
├─ crawl_rank_monthly.py        # 30 天榜单逐日抓取入口（读 config.json）
├─ config/config.example.json   # 配置模板（复制为根目录 config.json）
├─ data/exports/                # 放经营宝官方导出的 xlsx（已 gitignore）
├─ output/                      # 看板 HTML / 中间 JSON / 报表产物（已 gitignore）
├─ auth/                        # 登录态与凭证，自动生成（已 gitignore，绝不入库）
├─ requirements.txt
└─ .gitignore
```

---

## 环境要求

- Windows 10/11 + **Microsoft Edge**（Playwright 使用 `channel="msedge"`）
- Python 3.10+（开发环境 3.11）
- 依赖：`pip install -r requirements.txt`
- 若 Playwright 自带的 `driver/node.exe` 缺失，可设置环境变量 `PLAYWRIGHT_NODEJS_PATH` 指向任意 Node 18+ 可执行文件

首次登录必须在本机有图形界面的会话中运行（会弹出 Edge 窗口）。

---

## 快速开始

### 1. 安装依赖

```powershell
pip install -r requirements.txt
```

### 2. 准备配置与门店名单

```powershell
Copy-Item config\config.example.json config.json
Copy-Item ranking_analysis\shops.example.json ranking_analysis\shops.json
```

- `config.json`：填写统计起止日期（默认 30 天窗口，用于 5 个自然周划分）、各官方导出文件的路径、原始抓取档路径。
- `ranking_analysis/shops.json`：填写自己账号下的门店，至少包含 `shopId`（点评门店 ID）、`name`、`mtShopId`、`cityId`。
  门店 ID 必须是当前登录账号有权限的门店，否则接口返回 `noRightsShop`。

### 3. 登录经营宝（首次 / 登录态过期）

```powershell
python common\credentials.py
# 强制重新登录
python common\credentials.py --force
```

弹出 Edge → 使用自己的经营宝账号登录（账号/验证码登录）→ 自动保存：
- `auth/auth.json`：Playwright 登录态（可复用数天到数周）
- `auth/credentials.json`：Cookie + mtgsig

> 登录成功但未捕获 mtgsig 时可运行 `python common\fetch_mtgsig.py` 补抓，不必重登。

### 4. 抓取 30 天逐日榜单

```powershell
python crawl_rank_monthly.py
```

- 逐日请求多店榜单（每请求间隔约 `rank_sleep` 秒，默认 3.3 秒并加随机抖动），每完成一天即落盘。
- 中途停止后重跑会自动跳过已完成日期。
- 默认跳过近 7 天确认全月无上榜记录的 2 个点评榜单，只抓 4 个有效榜单。
- 输出：`ranking_analysis/reports/all_shops_raw_<begin>_<end>_daily.json`（路径写入 `config.json` 的 `paths.rank_raw`）。

### 5. 抓取 30 天逐日新增好评

```powershell
python dashboard\crawl_review_daily.py
```

- 接口：`pageType=reviewAnalysisV2&componentId=reviewAnalysisV2PCTendency&typeIds=6`，返回单店 30 天新增好评日序列。
- 逐店保存检查点，输出路径为 `config.json` 的 `paths.review_daily`。

### 6. 放置经营宝官方导出文件

从经营宝后台导出以下 6 类报表，按 `config.json` 中 `paths` 的文件名放入 `data/exports/`：

| 配置键 | 建议文件名 | 说明 |
|---|---|---|
| `score` | `经营评分门店详细数据.xlsx` | 经营评分总分、等级、五维分项、门店列表基准（76 家） |
| `tx` | `门店交易数据.xlsx` | 30 天按店×日：下单/核销金额、券数、人数、退款 |
| `newold` | `交易分析-分新老客数据.xlsx` | 30 天按店×日：新客/老客下单金额、券数、人数 |
| `star` | `星级排名数据.xlsx` | 期末快照：美团星级、大众点评星级 |
| `star_daily` | `星级变化数据.xlsx` | 30 天按店×日：美团/点评星级 |
| `review7` | `评价数据.xlsx` | 近 7 天评价数据（累计评价数、新增好评/差评） |

> 导出文件名带时间戳时，直接把 `config.json` 里的路径改成实际文件名即可。

### 7. 生成看板与 Excel

```powershell
# 汇总数据（约 1~2 秒）
python dashboard\build_dashboard_data.py

# 注入模板生成单文件看板（约 0.2 秒）
python dashboard\render_dashboard.py
# → output\校区经营看板.html

# 导出 8 个独立 Excel 文件（约 5~13 秒）
python dashboard\export_metrics_excel.py
# → output\经营总览_<起>_<止>.xlsx
# → output\经营评分门店详细数据_<起>_<止>.xlsx
# → output\评价数据_<起>_<止>.xlsx
# → output\星级排名数据_<起>_<止>.xlsx
# → output\星级变化数据_<起>_<止>.xlsx
# → output\门店交易数据_<起>_<止>.xlsx
# → output\交易分析-分新老客数据_<起>_<止>.xlsx
# → output\各校区榜单分析_<起>_<止>.xlsx
```

`output\校区经营看板.html` 双击即可在 Edge 打开，数据已内嵌，断网可用。

---

## 看板功能

- **按周 / 按月切换**：5 个自然周（期初周单独标注）或近 30 天；周环比对比上一周，月环比为后 15 天 vs 前 15 天。
- **6 个核心指标**：核销金额、新增好评数、经营评分（快照）、累计评价数（历史累计）、美团/点评星级（快照）、榜单上榜校区数。
- **周期波动分析**：核销金额 / 新增好评 / 星级可切换；月度 30 天逐日走势（金额与好评带 7 日均线），周度 5 周柱状对比（点击柱子切换周）。
- **经营质量**：评分等级分布、五维得分对比、双平台星级分布、城市运营对比。
- **榜单统计**：4 个有效榜单统计卡、日/周上榜趋势堆叠图、选中榜单的 TOP 校区。
- **校区明细**：可排序表格 + CSV 导出；点击任意行弹出右侧**校区档案**（8 项本期概览、近 5 周波动表、评分分项、30 天迷你趋势图、榜单热力条），周表行可点击跳转周。
- **筛选联动**：城市、等级、校区下拉（按城市分组，随城市/等级联动），零结果分支友好提示。

---

## 数据口径与已知边界

| 项目 | 口径 |
|---|---|
| 经营评分 | 官方导出时点的**当前快照**，不是 30 天均值；无逐日历史 |
| 近 30 天新增好评 | ⚠️ 经营评分导出的 `近30天内新增好评数` 实际是**评分项得分**（仅 0/2/4/6/8/10/15，封顶 15），不是条数；看板使用经营宝「评价统计」接口逐日抓取后求和作为真实条数 |
| 累计好评数 | 官方无该字段；看板展示「累计评价数 + 近 30 天新增好评」，不混用 |
| 美团星级 / 大众点评星级 | 来自官方星级报表；`queryShopsV2.fiveScore` 实测恒等于**大众点评星级**，不是美团星级 |
| 30 天交易 / 新老客 | 按经营评分名单（76 家）过滤后的 30 天合计；星级/交易导出可能覆盖 78 家，多出的 2 家不纳入看板汇总 |
| 榜单 | 只统计实际有上榜记录的 4 个榜单：大众点评·销量榜；美团·好评榜、人气榜、销量榜。大众点评好评榜/热门榜全月无上榜记录 |
| 评价明细 | 官方导出只有近 7 天，无法直接导出 30 天评价明细/评价词 |
| IM 回复率 | 导出中的 `近30天IM60秒回复率` 实际只有 10/8/0 三个值，是评分项得分，不是百分比 |

### 导出 Excel 报表清单（8 个独立文件）

由 `dashboard/export_metrics_excel.py` 读取 `dashboard_data.json` 与榜单原始档一次性生成：

| 文件名（日期随统计区间自动变化） | 内容 |
|---|---|
| `经营总览_<起>_<止>.xlsx` | 汇总表，一店一行：城市/商圈、经营等级与评分、美团 & 点评星级、区间新增好评、累计评价、核销/下单金额与券数、上榜天数、最佳排名 |
| `经营评分门店详细数据_<起>_<止>.xlsx` | 对应官方「经营评分门店详细数据」：经营等级、总分 + 五维分项（基础信息 / 商品丰富度 / 服务质量 / 商家经营 / 附加分）、近30天新增差评数、近30天IM60秒回复率（含自动回复） |
| `评价数据_<起>_<止>.xlsx` | 对应官方「评价数据」（近 7 天）：近7天新增好评 / 差评；区间新增好评（逐日求和）、日均、累计评价数 |
| `星级排名数据_<起>_<止>.xlsx` | 对应官方「星级排名数据」：美团星级、大众点评星级（最新快照） |
| `星级变化数据_<起>_<止>.xlsx` | 对应官方「星级变化数据」：区间内逐日美团星级、大众点评星级（门店 × 日期长表，D × N 行） |
| `门店交易数据_<起>_<止>.xlsx` | 对应官方「门店交易数据」：核销/下单金额、券数、人数、退款金额（原价）、核销客单价 |
| `交易分析-分新老客数据_<起>_<止>.xlsx` | 对应官方「交易分析-分新老客数据」：新客/老客下单金额与下单券数 |
| `各校区榜单分析_<起>_<止>.xlsx` | 榜单分析工作簿，含 3 个子表：`各校区榜单分析`（16 列宽表，D × 4 × N 行）、`上榜汇总`（仅实际上榜记录）、`月度校区榜单汇总`（门店 × 榜单汇总） |

### 性能说明

- `export_metrics_excel.py` 的榜单宽表 Sheet 走 `iter_rows` 批量样式、所有样式对象复用模块级常量；全部 8 个工作簿（含 9,120 行榜单明细）导出约 **5 秒**（早期逐格新建样式时仅榜单就要约 64 秒）。
- 看板数据读取 JSON 解析在毫秒级；网页运行时使用内嵌 JSON 而非 Excel（Excel 解析需额外库且慢得多）。

---

## 防封号与合规提醒

- 抓取请求间隔刻意放慢（榜单约 3.3 秒/次，评价约 3.5 秒/次并加随机抖动）；建议保持或更慢。
- 同一账号单会话复用，不重放失败请求，遇到权限错误只剔除对应门店。
- 请仅用于**自己有权管理的经营宝账号与门店**；遵守平台服务条款，不要高频抓取或用于未授权用途。
- `auth/` 目录包含登录 Cookie，**绝不提交到仓库**，也不要在团队间共享登录态。

---

## 说明与致谢

- 登录与凭证获取部分（`common/`）基于开源项目 [`morisakana6-lang/Meituan-Business-Management-Assistant-for-Automation`](https://github.com/morisakana6-lang/Meituan-Business-Management-Assistant-for-Automation) 并在本地做了 Edge 最大化、无头兼容、mtgsig 解码保存等修复。
- `ranking_analysis/`、看板汇总/模板、月度报表脚本为本项目扩展。
- 本项目仅用于经营数据整理与内部分析，与美团/大众点评官方无关。
