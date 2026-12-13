# Valmet 操作与报警事件看板

Flask + ECharts 的 Web 看板，直接扫描 `data/` 目录下的 Pareto Excel（DCS 导出的原始版式），
按小时 / 按天统计 Operation 与 Alarm 事件，两类事件全程分开统计。**不使用任何模拟数据**。

## 运行

```bash
./venv/bin/pip install -r requirements.txt
./venv/bin/python app.py
# 浏览器打开 http://127.0.0.1:5055/
```

端口可用环境变量覆盖：`PORT=8080 ./venv/bin/python app.py`

## 采集配置（config.ini）

DCS 的域账号、密码、报表服务地址、四张报表路径都放在**程序所在目录**的 `config.ini`：

- 打包后 = exe 所在目录；源码运行 = 项目根目录；
- 首次运行若不存在会自动生成（地址/账号等为内置默认值，**密码留空需自行填写**；未填密码时采集会明确报错），之后直接改 ini 并重启进程即可生效；
- 也可用环境变量 `DASHBOARD_CONFIG` 指定别的配置文件；
- 模板见 `config.example.ini`；`config.ini` 含明文密码，已在 `.gitignore` 中排除；
- `DNA_USER` / `DNA_PASS` 环境变量仍优先于 ini 中的账号密码。

```ini
[dcs]
base_url = http://fh01/dna/DNAreport
username = Administrator
password = 在此填写密码

[reports]
alarm_day  = Users/administrator/Alarm-day
alarm_hour = Users/administrator/Alarm-hour
oper_day   = Users/administrator/Operation-day
oper_hour  = Users/administrator/Operation-hour
```

## 看板内容

| 区域 | 内容 |
|------|------|
| 近 24 小时趋势 | 操作 / 报警两条折线，24 个整点，带圆点标记；**点击任意圆点直接下载该小时的原始 Excel** |
| 近 7 天趋势 | 操作 / 报警两条折线，7 天，带圆点标记；**点击任意圆点直接下载该天的原始 Excel** |
| 近 24 小时 TOP10 Tag · 操作 | 横向条形图，Tag 名在左，柱端标注 `次数 + 占该类事件百分比` |
| 近 24 小时 TOP10 Tag · 报警 | 同上（报警用橙色，与折线图配色一致） |
| 近 7 天 TOP10 Tag · 操作 | 按 Tag 7 天合计排序 |
| 近 7 天 TOP10 Tag · 报警 | 同上 |

- 四张排行图 2×2 排列，操作/报警各自成图、互不混算。
- 点击任意柱子弹出该 Tag 的名称 / 描述 / 类型 / 次数 / 占比。
- 每张排行图下方有按钮，下载**该时段该类事件的全部原始明细**（不只是 TOP10）。
- 深浅色主题、每 5 分钟自动刷新，顶栏显示数据截止时间与文件数量。

> 排行图为什么用横向条形图：2×2 排布下每张图只有半屏宽，10 个 Tag 名再加
> 「名称+次数+占比」标签在竖向柱状图上必然重叠（ECharts 会隐藏部分标签或互相压字）。
> 横向排布后 Tag 名完整显示在左侧、数值标在柱端，任何窗口宽度下都不会重叠。

## 统计口径

- **基准时间取机器当前时间，不取数据里最新的文件**：这样采集断掉的时段会老老实实
  缺在图上，而不是被"挪出"窗口之后看起来一切正常。顶栏「数据截止」写的是数据里
  最新的一格；数据比当前时间旧时，后面会追一句「数据比当前时间旧 N 小时」。
- 近 24 小时 → 取 `data/hourly`，从**最后一个走完的整点**往前 24 个整点
  （17:13 打开 → 末点到 16:00）。正在走的这一小时只统计了十几分钟，画上去最后一个点
  必然偏低，所以不进窗口（采集端照常采，只是不参与统计）；页面副标题会写明
  「末点 … （最后一个走完的整点）」。末点那个小时要是还没采到，就断线并计入缺失。
- 近 7 天 → 取 `data/daily`，从**昨天**往前 7 天，同理（当天那份日报只走了半天）。
  **两个窗口都到"最后一个走完的时段"为止**，口径一致。
- **操作与报警分开统计**：TOP10 的占比分母是同时段**同类事件**总数
  （操作图的分母只算操作事件，报警图只算报警事件），图上标注会写明。
- 缺数据的时段在折线图上留空（不是 0），避免把"没采集到"画成"没有事件"。

## 数据缺失时怎么表现

看板把三种情况严格分开，**不会把"没采到"画成"没有事件"**：

| 情况 | 折线 | 排行图 / 总量 | 页面提示 |
|------|------|--------------|----------|
| 某小时/某天**没有 Excel 文件** | 该点为 `null`，折线**断开**，并在图上画出灰色缺口带 | 不计入总量、不计入 TOP10 | 顶部红色横幅 + 图下方红字，列出缺哪几个时段 |
| 文件存在但**只有一类**（比如只有 Operation，Alarm 文件没导出） | 该类断线，另一类照常有数 | 只统计实际有的那一类 | 同上 |
| 文件存在但**里面 0 条明细** | 画成真实的 `0`（不是断线） | 计 0，不影响总量 | 单独提示「N 个文件里没有明细记录」 |
| 某个窗口**一个文件都没有** | 折线整段断开，图上显示「暂无数据」 | 总量 0、TOP10 为空 | 区分两种成因：目录里没文件 →「data/hourly 下没有任何符合命名规范的小时文件」；文件都在窗口之外（采集停过 / 看的是历史数据）→「这 24 个整点都没有数据文件（data/hourly 里最新的到 …）」 |
| `hourly` 和 `daily` **都为空** | 页面显示中文错误提示 | — | 接口返回 `ok=false` 并说明数据目录 |

- 每张图的副标题都带 `数据覆盖 21/24 个整点` 这样的覆盖率，一眼能看出这段统计完整不完整。
- 缺文件的小时点不出圆点，即使直接请求接口也会返回 404（而不是给一个空文件）。
- 空文件那个小时仍可下载——文件确实存在，只是没有事件记录。
- 单文件坏掉（不是合法 xlsx、表头找不到）只跳过该文件并在横幅里列出，不影响其它数据。

## 数据目录约定

数据统一存放在**程序所在目录**下的 `data/`，不存在会自动创建：

- 打包成 exe 后 = exe 旁边的 `data/`（用 `sys.executable` 推目录，避开 PyInstaller
  临时解包目录 `_MEIxxxxxx`）；
- 源码运行时 = 项目根目录下的 `data/`；
- macOS / Windows 10 通用。要改位置就设环境变量 `DASHBOARD_DATA_DIR`
  （看板进程和采集进程必须设成同一个）。

```
data/
  hourly/
    Alarm_YYYYMMDD_HHMM.xls        # 某一小时的 Alarm Pareto 明细
    Operation_YYYYMMDD_HHMM.xls    # 某一小时的 Operation Pareto 明细
  daily/
    Alarm_YYYYMMDD.xls             # 某一天的 Alarm Pareto 明细
    Operation_YYYYMMDD.xls         # 某一天的 Operation Pareto 明细
```

扩展名 `.xls` 和 `.xlsx` 都认：DCS 的 `ExcelPreview.aspx` 导出的是老式 `.xls`（OLE2），
而看板的下载接口产出的是 `.xlsx`。同一时段两种格式同时存在会被**重复计入**，别混放。

文件版式就是 DCS 导出的原始 Pareto Report —— 顶部几行报表头（`Start:` / `End:` /
`Row limit` / `Rows retrieved` / `Bar limit`），下面是 `Type | Tag | Description | Count`
明细表，末尾可能还跟着 `Filter criteria:` 页脚。真实 `.xls` 里标签和值分处两格
（`r2c1="Start:"`、`r2c2="2026/9/20 8:00:00"`），数据落在第 1/3/5/7 列。

解析器按表头定位列、从报表头读取 Start 时间，两类版式（标签与值同格 / 分格）都认，
因此列顺序、报表头行数有出入也能读。把新导出的 Excel 按上面的命名规则丢进对应目录，
刷新页面即可，无需改代码。

> 时段归属优先取文件里的 `Start`，取不到才退回文件名。文件名不合规范的文件会被跳过，
> 并在页面上以提示条列出，不会影响其它数据。

## 接口

| 接口 | 说明 |
|------|------|
| `GET /api/data` | 看板聚合数据（两条趋势 + 四张排行图），单次请求拿全 |
| `GET /api/download/hour?key=YYYYMMDDHH` | 该小时的原始明细（操作 + 报警，两张 sheet） |
| `GET /api/download/day?key=YYYY-MM-DD` | 该天的原始明细（操作 + 报警，两张 sheet） |
| `GET /api/download/window?range=24h\|7d&type=Operation\|Alarm` | 该时段该类事件的全部原始明细 |

下载文件的 `Tag汇总` 表与页面柱状图**逐字一致**（含占比小数位），可直接核对。
`全部原始明细` 表保留源文件的 `Type / Tag / Description / Count` 列；跨时段下载会多一列 `时间`。

## 自测

```bash
./venv/bin/python data_generator.py     # 演示数据得是"现在"的：窗口按当前时间定
./venv/bin/python selftest.py
```

自测脚本自己起服务（自动挑空闲端口，并在启动后校验读的确实是目标数据目录，避免端口撞车
连到别的实例上），**不调用 app.py 里的任何函数**，直接用 pandas 把 Excel 重算一遍，再逐项
比对接口返回值、三个下载接口产出的 Excel 内容以及页面 HTML；最后再另起一个服务，喂一份
**造出来的残缺数据**（缺 4 个整点含当前整点、只有一类文件、空文件、缺 2 天、目录全空），
验证上表中的每种表现。共 150+ 项断言，含 400/404 等异常分支。

> 窗口基准是机器当前时间，所以自测依赖 `data/` 里的演示数据覆盖当前那个 24 小时 /
> 7 天窗口 —— 放旧了第一段就会红（脚本会直说是数据旧了，让先跑 `data_generator.py`）。

## 离线授权

看板与内部「激活码生成器」组成一套**纯离线**授权体系，不依赖任何联网校验。

### 设计要点

- **不生成明文授权文件**：真正的授权状态藏在用户看不到的地方 ——
  Windows 写注册表 `HKCU\Software\PerformanceDashboard\License`，macOS / Linux
  写隐藏目录（`~/Library/Application Support/...` / `~/.local/share/...`）。
  前端 `localStorage` 只是展示镜像，清浏览器缓存**不能**重置去重与时间水位。
- **Ed25519 非对称签名**：客户端只内嵌公钥（`licensing/_keys.py`，只能验签）；
  私钥只在内部生成器机器上，签发出激活码后再交给客户。
- **只存剩余额度 + 时间水位**，不存到期日期。结算时取
  `max(墙钟差, 单调时钟差)` 扣减额度，额度**只减不增**。
- **防时间作弊**：回拨超过 1 小时不退还额度并记一次异常；单次快进超过 30 天记一次异常；
  异常累计 3 次冻结授权，需输入新激活码恢复（新码可解冻 / 续费）。
- **同码不可重复激活**：已用 `code_id` 落在隐藏状态里，重复提交返回 E004，不重复累加。
- **换机失效**：状态里保存机器码，与当前机器不符时按新机器重建，旧码返回 E003。

### 激活流程

1. 客户打开看板，右上角显示「未激活」，点「🔑 激活」看到**本机机器码**；
2. 客户把机器码发给授权方；
3. 授权方在内部用生成器 `tools/keygen_gui.py` 输入机器码 + 天数，生成 `AC-` 开头的激活码；
4. 客户粘贴激活码 → 激活 / 续费。授权可用时 `/api/data` 返回数据，否则数据整体置空。

### 接口

| 接口 | 说明 |
|------|------|
| `GET /api/license/status` | 授权状态（state / 剩余时长 / 机器码 / anomaly / frozen） |
| `POST /api/license/activate` | 提交 `{"code": "AC-..."}`，激活或续费 |

### 错误码

| 码 | 含义 |
|----|------|
| E001 | 激活码格式不正确 |
| E002 | 激活码无效（验签失败 / 被改动） |
| E003 | 与当前机器不匹配 |
| E004 | 该激活码已在本机使用 |
| E005 | 超过使用有效期 |
| E006 | 授权信息损坏 |
| E007 | 系统时间异常，授权暂停 |
| E008 | 激活码版本过新 |
| E009 | 无法写入授权信息 |

### 移植到其他工程

授权模块是纯 Python，可直接复制 `licensing/` 目录复用。其他工程只需要**一个判断**：

```python
from licensing import LicenseEngine, HiddenOsStore

engine = LicenseEngine(HiddenOsStore("YourApp"))
if engine.is_expired():
    ...   # 未激活 / 过期 / 冻结：关闭功能
else:
    ...   # 正常使用
```

存储后端是 `load()/save()` 两个方法的接口（`licensing/store.py`），可接数据库、Redis 等。
依赖仅标准库 + `cryptography`。

> 私钥 `keys/private_key.hex` 已在 `.gitignore` 中，**禁止提交仓库或打包进客户端**；
> 生成器 exe 运行时通过环境变量 `LICENSE_PRIVATE_KEY_HEX` 或 exe 旁的
> `keys/private_key.hex` 读取私钥。

### 构建两个 exe

CI（`.github/workflows/build.yml`）在 Windows 上产出：

- `Performance Dashboard.exe`：看板客户端（含界面、静态资源、`licensing` 公钥）；
- `LicenseKeygen.exe`：内部激活码生成器（仅内网使用，**不含私钥**）。

### 测试旁路（仅源码模式）

CI / 自测起子进程时可设 `DASHBOARD_LICENSE_DISABLED=1` 跳过授权拦截；
**打包成 exe 后该变量一律忽略**（`sys.frozen` 为真），不会成为客户端后门。

## 文件说明

```
app.py                 后端：Excel 解析 / 聚合 / 接口
templates/index.html   前端：看板页面（ECharts 走本地 static，内网离线可用）
selftest.py            自测脚本
data_generator.py      造演示数据的工具（可选，与看板运行无关）
alarm_pool.json        演示用 Tag 池
licensing/             离线授权核心库（可移植；只含公钥）
tools/keygen_gui.py    内部激活码生成器（持有私钥，仅内网使用）
test_licensing.py      授权核心库测试 / 验收用例
```
