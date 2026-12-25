# 账面毛利核算工具

服务销售事业部《账面毛利》季度核算流程的桌面工具：按季度把销售明细透视成账面毛利，从华为“订单全字段报表”与两张外挂毛利表取值计算运费、现金返点、总成本、毛利、毛利率，并把结果写回销售明细同一 Excel 的 `账面毛利` sheet。

需求与口径见 [账面毛利核算_需求与实施方案.md](账面毛利核算_需求与实施方案.md)；已确认口径（Q1–Q15）汇总见下节。工程规范遵循 `D:/project/rpa_standard/RPA项目最佳实践.md` 第 4、5、6、10 节。

## 已确认口径（Q1–Q15）

| 编号 | 结论 |
| --- | --- |
| Q1 | 销售类型包含“冲红”字样的行全部不参与透视；冲销、退货、预开系列正常参与；预提行最后补录 |
| Q2 | 下单合同号=外购 的行保留输出，不参与订单全字段/外挂匹配，运费、返点留空，总成本=成本总价 |
| Q3 | 类型(Z)、产品线(AA)、毛利表合同金额(AD) 留空 |
| Q4 | 合同税后金额为 0/空时毛利率留空 |
| Q5 | 实际毛利率(V) 留空；毛利率差异 W = 毛利率 − 毛利表毛利率，任一方空则留空 |
| Q6 | 金额相等判定容差 1 元；金额写入两位小数 |
| Q7 | 利润与分析：运费取“成本”=运费的行、返点取“成本”=现金折扣的行，取“成本金额”；多行时优先税率一致的行，税率也相同取后一行。成本与总价：优先税率与账面毛利行一致，否则取最后一行 |
| Q8 | 考试券：二级部门=培训 且 项目名称含 考试券/囤券/半导体客户培训项目；毛利表毛利率=毛利率，返点=成本总价×1.5%，运费=0 |
| Q9 | 按年度文件名合并已覆盖区间，在 [2024-01-01, 昨日] 内找差补缺（缺失的整年/整月区间都列出），每片按 3 个月且年边界切断，成功后按年合并并按已查询范围改名（含空数据日），分批下载原件并入后删除 |
| Q10 | 路线 A：PyQt6 + 独立 worker |
| Q11 | 浏览器目录按 rpa_standard 第 4 节登记固定本机目录；账号密码写入本地 config.yaml（git 忽略，示例配置只放占位），日志脱敏 |
| Q12 | 采购类型按下单合同号前缀判断：CY 开头用超聚变毛利表，否则用毛利表格2026 |
| Q13 | 一对多两税率（利润与分析）：每行直接取本行税率组的“现金折扣”成本金额作为返点，不再除以 (1+税率) |
| Q14 | 登录：检测到 Uniportal 登录页时自动填账号密码并登录一次；验证码/二次验证进入 needs_user 等待人工 |
| Q15 | 《成本与总价》两个税率合并行：Σ合同税后金额 = 外挂合同金额 且 Σ总成本 = 分析成本 → 各行毛利表毛利率都填外挂毛利率；若毛利率差异仍不为 0，备注写“毛利率ok”；“毛利表激励”只填第一行 |

范围说明：v1.0 说明书中的“含考试券：返点=成本总价×0.015”和“未匹配到时人工登录华为网站一对一查看”不纳入。

## 运行形态

- PyQt6 主窗口 + QProcess 独立 worker + 单次 CLI；GUI 只做交互壳，任何阶段都能脱离 GUI 单独运行、单独审计。
- 阶段：`输入预检 → 下载订单全字段报表（分片） → 按年合并 → 透视/匹配/计算 → 发布`，阶段状态 `success / no_data / failed / needs_user / unknown`。
- 运行模式：`demo`（样例验证，结果写 `runtime/<run_id>/output/`）、`preview`（真实站点只截图不导出）、`live`（正式执行）。

## 环境

```powershell
uv sync                 # 使用 pyproject 中锁定的清华镜像；创建 .venv 并安装依赖
.\.venv\Scripts\python.exe -m pytest -q tests
```

真实配置在 `config/config.yaml`（首次启动自动从 `config.example.yaml` 复制；含账号口令，已排除出 git）。相对路径以配置文件所在目录为基准。

修改配置的两种方式：直接用文本编辑器改 `config/config.yaml`（每个键都有中文注释，程序保存时会保留注释）；或在 GUI 的“华为站点”“文件与目录”区域填写网址、账号、密码和各项路径，点运行时写回配置文件。`browser.profile_dir`（浏览器用户数据目录）与 `runtime.mode`（运行模式）不在界面展示，需直接改 `config.yaml`；`browser.profile_dir` 必须是专用的 Chrome 用户数据目录（如 `C:/RPAProfiles/chrome/huawei/hfszsm`），不要填下载文件夹。

浏览器目录按 rpa_standard 第 4 节使用固定本机目录（默认 `C:/RPAProfiles/chrome/huawei/hfszsm`），首次登录可由程序自动填写账号密码，验证码时进入 `needs_user` 等待人工完成。

## 启动

```powershell
.\run.ps1                                           # 启动 GUI
.\.venv\Scripts\python.exe -X utf8 -m book_gross_profit --worker --mode demo --stage build --overwrite yes
.\.venv\Scripts\python.exe -X utf8 -m book_gross_profit --worker --mode live   # 一键：下载合并 + 生成 + 发布
```

CLI 参数：`--config`、`--mode demo|preview|live`、`--stage all|download|build`、`--start/--end YYYY-MM-DD`（下载区间，默认按年度文件自动推算）、`--overwrite ask|yes|no`、`--sales`。

## 目录

```
src/book_gross_profit/
  __main__.py            入口：GUI 或 --worker 流水线
  config.py              YAML 配置，相对路径以配置文件目录为基准
  runtime.py             run_id、runtime/<run_id>/{run.log,result.json,downloads,backups}、人工等待/确认
  pipeline.py            阶段编排
  excel_io.py            格式识别、表头探测、数值/日期/税率解析
  pivot.py               销售明细透视（冲红剔除、预提补录、13 行字段分组）
  margin_tables.py       外挂毛利表读取（利润与分析 / 成本与总价）
  order_report.py        订单全字段报表索引（华为合同号 → 多行）
  yearly_report.py       年度文件扫描、分片、按年合并改名
  matching.py / calc.py  匹配、计算、备注
  audit.py               每行取值来源与差额审计（audit.csv）
  publish.py             写 账面毛利 sheet：临时文件 → 校验 → 同卷替换，旧表备份
  adapters/huawei_export.py   Playwright 持久化上下文：登录、导出、轮询“我的导出”、下载
  gui/                   主窗口与 QProcess 运行器
tests/                   pytest 单元测试（样例锚点与合成数据）
```

## 订单全字段报表年度文件

保存在 `paths.order_report_archive`，文件名 `订单全字段报表_YYYYMMDD-YYYYMMDD.xlsx`。程序按文件名推算下一次下载起点（无文件则从 `download.export_start_date` 起），按 `download.segment_months`（默认 3 个月）分片并在年份边界切断，每片成功后并入对应年度表并按实际数据起止日改名，改名前的旧文件备份到 `runtime/<run_id>/backups/`。

## 打包

```powershell
.\build.ps1 -PrepareOnly   # 预检
.\build.ps1                # PyInstaller onedir → dist/<时间>/账面毛利核算工具/
.\build.ps1 -OneFile       # 单个 exe → dist/<时间>/账面毛利核算工具/账面毛利核算工具.exe
```

onedir 需要复制整个产物目录（exe 与 `_internal` 必须同层）；目标机需安装 Google Chrome（`channel="chrome"`，无需下载 Chromium）。
`-OneFile` 可只拷贝单个 exe，首次启动会在 exe 旁自动生成 `config/config.yaml`，并把 `runtime/` 也建在 exe 同目录（因此不要放在无写权限目录）；代价是约 300MB 每次启动解压到 `%TEMP%`，启动慢几秒到十几秒。

## 注意

- 结果直接写回销售明细文件的新 `账面毛利` sheet；已有该 sheet 时弹窗确认是否覆盖，覆盖前旧表另存备份，不覆盖时写到 `账面毛利_<run_id>`。
- openpyxl 写回时不保留工作簿内的透视表/图表定义（销售明细中的旧透视残留 sheet 只保留单元格值）。
- 华为页面截图只在 `preview` 模式或失败时保留（`runtime/<run_id>/*.png` 与 `report-page.txt`）；`live` 成功流程不落盘。
