# 账号诊断链路 · 服务接口说明

脚本 `scripts/wx_analyze.py` 已封装全部调用，本文档供排障与参数对照用。
状态机：`pending → processing → analyzed →（groupings/insights）→ completed`；`failed` 终态。

- Base URL：`config.json` 的 `BASE_URL`（或环境变量 `WX_ANALYZE_BASE_URL`、`--base-url` 参数）
- 路由前缀：`/api/v1/wechatmp-ops`
- 鉴权头：`Authorization: <api_key>`（裸 key，不带 Bearer）
- User-Agent：`wx-analyze-client/1.0`
- 响应信封：`{api_version, result, code, biz_code, message, timestamp, data}`，`code=200` 且 `biz_code=0` 为成功

## 业务码（biz_code）

8 位整数，结构 `1 SS DDD EEE`：`SS=52` 是本服务编号，`DDD` 是业务大类，`EEE` 是序号。
脚本按 `DDD` 段翻译退出码（公式 `(biz_code - 10000000) // 1000 % 1000`），无需逐个记忆：

| 大类 DDD | 含义 | 典型 biz_code | 脚本退出码 |
|---|---|---|---|
| 001 VALIDATION | 参数/输入校验失败（两层均缺、文件类型非法等） | 62001xxx | 2 |
| 002 AUTH | 用户 api_key 校验不通过 | 62002xxx | 3 |
| 005 QUOTA | 账户点数不足 / 配额用尽 | 62005xxx | 4 |
| 003 / 004 等其它 | 任务不存在、状态不允许该步骤（跳步）等 | 62003xxx / 62004xxx | 按命令语义保底（提交 4 / 其余 5） |
| — | HTTP 401/403 | — | 3 |
| — | HTTP 5xx、网络不可达、请求超时 | — | 6 |
| — | 文件直传对象存储非 2xx（含连接失败/超时） | — | 6 |

## 端点

### 0. 公众号账号搜索（账号直连模式前置步骤）

`GET /account-search?keyword=<关键词>&page=1`

- 响应 `data.accounts[]`：`name`/`ghid`/`biz`/`wxid`/`owner_name`/`customer_type`/`fans`/`avg_top_read`/`avg_top_zan`/`week_articles`（数字字段可能是松散标量：字符串/浮点/空，客户端按原样透出）
- **`direct_available`**（`bool`）：该候选能否直接用 `ghid` 发起分析——服务端按 `ghid` 是否非空判定，`true` 的候选**排在前面**。**这是判断候选可用性的唯一依据**：`ghid` 形如 `wxid_…` 而非 `gh_…` 同样正常可用，客户端不得因为前缀不对就自行判为不可用
- 脚本子命令：`search --keyword "..." [--page 1]`——候选表打 stderr（序号/名称/主体/类型/粉丝/周更/均阅/**可直连**/ghid，`direct_available` 为 true 显示 ✓、false 显示 ✗），完整 JSON（含 `direct_available` 原值）emit 到 stdout；空数组退出码 7
- **全部候选 `direct_available` 都是 false** 时（上游账号记录残缺，ghid 为空），脚本在 stderr 追加一行降级提示：换更具体的关键词重搜，或改用 `--account-url` 提交该号任意一篇文章链接。这两条出路效果等价，客户端不得就此判定"账号直连不可行"并结束
- 搜索不扣点；**候选结果必须经用户确认后才能拿 ghid 发起分析**

### 1a. 全量层表格的上传（票据 → 直传 → 确认，仅在给了 `--tables` 时发生；表格是可选增强，不给也有全量层，见 1b）

表格**不再随任务接口以 multipart 上传**：先申请上传票据、按票据把文件直传对象存储、再调确认接口让服务端落库，
最后把拿到的 `upload_id` 随任务 JSON body 提交。四步由 `account submit` 一条命令自动完成，
命令行参数与用户可见流程不变。多文件时**逐个文件走完 ①②③ 再处理下一个**，任一文件在任一步失败当场退出并在
stderr 指明是哪个文件的哪一步，不会带着半截上传去建任务。本地预检（文件存在、扩展名为 `.xlsx`/`.csv`、内容非空；
深度层文章文件同理）在申请票据**之前**全部做完，任一不合格直接退出码 2，一个请求都不发。

**① 申请上传票据**

`POST /upload-tickets` — `application/json`，带 `Authorization`（裸 key）

```json
{ "filename": "导出.xlsx", "content_type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }
```

- `content_type` 可省；脚本按扩展名给出提示值（`.xlsx` → `…spreadsheetml.sheet`，`.csv` → `text/csv`）
- 响应 `data`：`{upload_id, upload_url, method, content_type, expires_in}`
- 鉴权失败退 3；扩展名不支持等校验类 `biz_code`（62001xxx）按上表翻译退 2

**② 直传对象存储**

按票据的 `method`（`PUT`）把**文件原始字节**发到 `upload_url`，请求头只带 `Content-Type: <票据返回的 content_type>`。

- **这一步的对端是对象存储、不是本服务：绝对不能带 `Authorization`** —— `upload_url` 已自带预签名，
  多一个鉴权头会被 OSS 判为签名冲突直接拒绝
- `Content-Type` 必须与票据返回值逐字一致（签名的一部分），脚本只认票据返回值、不用本地猜测值
- 非 2xx（含连接失败、超时）一律视为上传失败 → **退出码 6**（沿用「网络 / 服务不可用」那一档）；
  此时任务尚未发起，不扣点，重跑整条 `submit` 即可

**③ 确认落库**

`POST /upload-tickets/{upload_id}/confirm` — `application/json`，空 body（`{}`），带 `Authorization`（裸 key）

- 响应 `data`：`{upload_id, asset_id, filename, size, content_type}`
- **确认失败就不提交任务**：服务端只认自己库里的记录，未确认的直传等同没传。
  失败时 stderr 打「上传确认失败（文件名）」并按服务端 `biz_code` 语义退出（默认退 4，鉴权 3 / 校验 2 / 5xx 与网络 6）
- 确认成功后脚本打一行进度：`· 上传 导出.xlsx (123 KB) → 已确认`

### 1. 提交账号诊断

`POST /account-diagnoses` — `application/json`（不再有 multipart / Form 字段）：

| 字段 | 类型 | 说明 |
|---|---|---|
| `account_label` | `str`，必填 | 账号标识（区分多账号；同账号跨批次累积评分语料，重复标题保最早；账号直连模式脚本缺省用 `--account-name` 充当） |
| `table_uploads` | `[{"upload_id"}]`，可选增强 | 全量层表格的上传凭证，来自上面的「票据 → 直传 → 确认」；元素**只带 `upload_id`**（不传 `filename`、更不传 URL），顺序与 `--tables` 一致。**不传也能出全量层**（见 1b） |
| `articles` | `[{"title","text"}]`，可选 | 深度层文章**数组**（不再是 Form 里的 JSON 字符串；docx 文本抽取在客户端完成） |
| `account_ghid` | `str`，可选 | 账号直连入口 A：公众号 ghid（来自 account-search，须经用户确认，且该候选 `direct_available` 为 `true`）。服务端据此**同时**组装全量层指标与深度层评分语料；**与 `articles` 互斥，可与 `table_uploads` 并存** |
| `account_url` | `str`，可选 | 账号直连入口 B：该号**任意一篇** mp.weixin.qq.com 文章链接（必须是该域名），服务端据此反查账号——候选不可直连时的兜底。**与 `account_ghid` 二选一**（都给时服务端以 `account_ghid` 为准，客户端提前拦截退 2）；与 `articles` 互斥、可与 `table_uploads` 并存，与入口 A 完全同权 |
| `count` | `int`，可选 | 账号直连取最近 N 篇（1–20，脚本默认 10），仅随 `account_ghid`/`account_url` 提交；这 N 篇同时充当全量层与深度层样本 |
| `stated_positioning` | `str`，可选 | 账号定位自述；缺省服务端降级为纯反推描述 |

```json
{
  "account_label": "我的号",
  "stated_positioning": "写给一线运营的实操方法",
  "articles": [{"title": "文章A", "text": "…"}],
  "table_uploads": [{"upload_id": "…"}]
}
```

- 可选字段脚本**按缺省即不发**处理（不发 `null` 键），服务端按未提供解释
- `table_uploads` / `articles` / 账号直连（`account_ghid` 或 `account_url`）至少其一；账号直连与 `articles` 互斥（客户端提前校验同样规则，脚本参数 `--account-ghid` / `--account-url` / `--account-name` / `--count`）
- 两个账号直连入口的产出与扣点口径**完全一致**，`account_url` 不是"降级方案"，也不因此需要用户补传后台表格
- 深度层文章（本地或账号直连拉取）入队评分并累积进账号语料；响应 `data`：`{task_id, status, points_cost}`；建任务只做余额预检，不扣点

### 1b. 全量层数据的两种来源（服务端自动获取 vs 上传表格）

全量层（选题分布 / 发文频率 / 阅读与互动表现）不再依赖用户上传表格：

| 来源 | 触发条件 | 覆盖指标 | 精度 |
|---|---|---|---|
| **服务端自动获取**（默认） | 提交带 `account_ghid`（或 `account_url`）+ `count`，未带 `table_uploads` | 最近 N 篇的标题 / 发布时间 / 阅读 / 在看 / 分享 / 收藏 / 评论 | 阅读数超 10 万被封顶为 `100001`（见下） |
| **用户上传的后台导出表格** | 提交带 `table_uploads` | 表格里有什么就有什么，通常另含涨粉、流量来源、完读等私域口径 | 精确值 |

- **表格优先**：两者并存时全量层以表格为准（后台导出是精确值且口径更全），自动获取的那份不覆盖表格数据
- 客户端**不需要为此传任何新参数**：请求字段仍是 `account_ghid`（或 `account_url`）/ `count` / 可选 `table_uploads`，用哪一份由服务端按有无 `table_uploads` 自行决定
- 服务端把两种来源归一成同一份**全量层解析产物 `parse_report`**（客户端不直接读它，但它的两个字段决定了下面的封顶口径）：
  - **`parse_report.source`**：`"table"` = 用户上传表格 / `"api"` = 服务端自动获取
  - **`parse_report.capped_row_count`**：其中阅读数为 10万+ 封顶值（`100001`）的行数
- 账号直连模式下同一批 N 篇文章同时充当全量层指标来源与深度层评分语料，因此 `table_layer_sample_size` 与 `deep_layer_sample_size` 可能相等——两个数字仍按服务端返回值分别展示，不合并
- 只上传表格、不带 `account_ghid`/`articles` 时行为不变：只有全量层，没有深度层评分

**阅读数 10万+ 封顶口径**

微信对外只暴露「10万+」，超过 10 万的阅读数一律返回封顶值 `100001`。全量层走服务端自动获取时：

- 服务端按 `parse_report.capped_row_count` 识别封顶篇目，并在**洞察响应**里生成好一句中文口径提示：
  **`data.account_stats.table_layer_note`**（`str | null`），形如
  「全量层 N 篇中有 M 篇阅读数为微信「10万+」封顶值（100001）……」
- 客户端**只读这一个字段**：非空就**原样逐字转述**给用户——不要自己拼措辞、不要改写里面的数字、不要只讲一半；
  为 `null`（表格来源，或没有任何封顶行）时**什么都不加**，不要自造提示
- 不得把 `100001` 讲成精确阅读量，也不得据此推算真实阅读量、倍数或排名
- 想拿到这些篇目的精确阅读数只有一条路：让用户上传后台导出表格（表格优先规则生效后该篇即用精确值）
- 表格来源的全量层没有封顶问题（`source="table"`、`capped_row_count=0`），此时 `table_layer_note` 为 `null`

### 2. 轮询任务状态

`GET /account-diagnoses/{task_id}`

- 进行中：`{status: "processing", done, total}`（深度层逐篇评分进度）
- 终态 `analyzed`：`{status, table_layer_sample_size, deep_layer_sample_size, skipped_duplicates, failed, points_charged}`——表格解析与深度层评分完成，等待归纳/洞察
- 扣点按深度层**成功篇数**计（评分批落库后一次扣）；仅全量层时该部分为 0

### 3. 选题归纳 / 覆盖

`POST /account-diagnoses/{task_id}/topic-groupings` — 空 body；同账号已有类目时只补新标签、不新增类目
`PUT  /account-diagnoses/{task_id}/topic-groupings` — 用户调整后覆盖：

```json
{
  "topics": [{"key": "career", "label": "职业成长"}],
  "article_tags": [{"title": "…", "topic_key": "career"}]
}
```

- 两者响应 `data` 同构：`{task_id, topics, article_tags, reused_existing}`
- 归纳/覆盖不扣洞察点

### 4. 生成诊断洞察

`POST /account-diagnoses/{task_id}/insights` — 空 body

响应 `data`（`status` 转 `completed`）——七区块结论：

```json
{
  "task_id": "...", "status": "completed",
  "overview": {"table_layer_sample_size": 42, "deep_layer_sample_size": 20},
  "account_stats": {"table_layer_note": "全量层 42 篇中有 3 篇阅读数为微信「10万+」封顶值（100001）… | null"},
  "topic_distribution": [{"label": "…", "count": 25, "ratio": 0.595}],
  "posting_interval": {"median_interval_days": 6, "mad_interval_days": 2,
                       "gaps": [{"start": "…", "end": "…", "weeks": 6}],
                       "insufficient": false, "reason": null},
  "positioning_consistency": {"stated_positioning": "… | null",
                              "inferred_positioning": "…", "consistency_note": "…"},
  "content_pillars": {"mode": "full | production_only", "pillars": [...],
                      "pseudo_pillars": [...], "opportunity_gaps": [...]},
  "content_gaps": {"positioning_gaps": ["…"], "opportunity_gaps": ["…"]},
  "content_matrix_health": [
    {"key": "…", "label": "选题集中度", "value": 0.62, "light": "yellow"}
  ],
  "dimension_weak_ratio": [
    {"label": "…", "ratio": 0.62, "low_count": 25, "total": 40,
     "cases": [{"title": "…", "evidence": "…", "next_tier_gap": "…"}]}
  ],
  "grade_distribution": {"distribution": {"S": 2, "A": 9, "B": 21, "C": 8}, "median_grade": "B"},
  "strategy_suggestions": [{"conclusion": "…", "evidence": "…", "action": "…"}],
  "points_charged": 30
}
```

- `content_matrix_health` 固定 4 项独立指标（选题集中度/定位一致率/支柱依赖度/断更占比），各自带灯，不做跨指标汇总
- `dimension_weak_ratio` 的 `cases[].evidence`/`next_tier_gap` 供逐字引用
- `grade_distribution` 不含账号平均总分字段——客户端也不得自行计算
- `account_stats.table_layer_note`（`str | null`）：全量层阅读数口径提示原句，非空**逐字转述**、为 `null` 不加任何提示（见 1b）
- 洞察成功后扣一笔洞察点数

### 5. 生成 HTML 报告

`POST /account-diagnoses/{task_id}/reports`

```json
{ "include_html": true }
```

- 响应 `data`：`{task_id, report_html, filename, size_bytes, url, points_charged}`
- 脚本把 `report_html` 写入本地文件（`--out` 可为目录或文件，默认 `./{filename}`），打印 `WX_ANALYZE_REPORT_FILE=<绝对路径>`
- 报告渲染/重跑不扣点

## 轮询建议

- 默认 `--interval 5`（秒）、`--max-wait 1200`（秒）；深度层篇数多时适当加大 `--max-wait`
- 上传各步的超时：申请票据 60 秒，直传对象存储 300 秒，确认落库 60 秒；上传阶段失败时还没有 `task_id`，重跑 `submit` 会重新申请票据、重新直传与确认，不扣点
- 退出码 124（超时）不代表任务失败：用 `account status --task-id <id>`（或 `account submit --task-id <id>`）恢复轮询，不重复扣点
- 固定顺序：`submit → status(analyzed) → groupings → insights → report`；跳步会收到状态冲突类业务码（退出码 5），按序补调即可

## stdout 契约

```
WX_ANALYZE_TASK_ID=<任务 ID>            # 建任务成功后
WX_ANALYZE_POINTS_USED=<实际扣点>       # 终态 / insights / report 后（可能为空）
WX_ANALYZE_REPORT_FILE=<报告绝对路径>   # report 落地后
=== WX_ANALYZE_RESULT_START ===
<结构化结果 JSON（已剥 report_html）>
=== WX_ANALYZE_RESULT_END ===
```

进度信息只走 stderr（状态或 done/total 变化才打一行），stdout 只有标记行与结果块。

## 计费

- 深度层评分按**成功篇数**计（落库后一次扣）；与已有语料重复的标题不重复扣
- 洞察（insights）成功后扣一笔洞察点数
- 上传票据、文件直传、上传确认、归纳/覆盖、报告渲染、重复轮询（`--task-id` 恢复）不扣点
