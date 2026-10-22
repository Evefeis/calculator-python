# 研发工具箱 v2.3.8 · Tauri 线

> 派能科技 · 研发工具箱 **Tauri 2 + Python 引擎** 版本（**Tauri 线起点**）。
> Python 线停在 `..\v2.3.7\`，两条线**不混号、互不影响**。
>
> **版本口径**（与 `..\_索引.md` 的「两个版本号不要混」同一套）：
>
> | 号 | 值 | 说明 |
> |---|---|---|
> | 外壳号 | **研发工具箱 v2.3.8** | 接在 Python 线 v2.3.7 之后，只 +0.0.1；文件夹名用的就是它 |
> | 内嵌号 | **account_v2.9.3** | 外壳里装的那份成本核算。算法与 v2.9.2 一致，**唯一差异是 USD 折算系数 1.3 → 1.13**（13% 增值税；1.3 属笔误），见下文「业务源码逐字节比对」 |
>
> ⚠️ `2.8.x` 是**成本核算自己的老序列**（v2.8.1~v2.8.7），不是工具箱的号 ——
> 本目录一度被误命名为 `v2.8.8`，那是把两条序列混了号，已更正为 `v2.3.8`。

## 为什么另起一条线

Python 线（v2.3.7）是「外壳 + 同进程 exec 内嵌 3 个 tkinter 程序」，
`HostFrame` 伪装成 Tk 主窗口 —— 这套机制换任何 GUI 框架都会当场作废。
本线把界面整体换成 Web（Tauri 2 + 系统 WebView2），**业务逻辑一行不搬**，
由 Python 引擎以 sidecar 形式承担。

## 三层分工

| 层 | 位置 | 职责 | 不做什么 |
|---|---|---|---|
| Web 前端 | `ui/` | 界面与交互、三工具页签 | 不碰业务规则 |
| Rust 薄壳 | `src-tauri/` | 窗口、原生文件对话框、打开结果目录、**引擎生死与转发** | 不碰业务规则 |
| Python 引擎 | `engine/` | 协议层 + 全部业务逻辑 + **openpyxl 出表** | 不做界面 |

- 通信：**JSON Lines over stdio**，且**只传文件路径不传数据**（大表不走管道，避免 PIPE 缓冲打满挂死）。
- 前端零 npm 依赖：`withGlobalTauri = true`，直接用 `window.__TAURI__.core.invoke` + `event.listen`。
- 出表仍是 openpyxl 原码，**Excel 保真度风险归零**。

## 交付物

**安装包（唯一交付形态）**：

```
src-tauri/target/release/bundle/nsis/研发工具箱_2.3.8_x64-setup.exe     # ~35 MB
dist/研发工具箱_2.3.8_x64-setup.exe                                     # 同一份的副本，便于取用
```

> **产物指纹（2026-10-22 10:40 出，**同号重发第六次**：研发订单清洗新增「取数范围」
> —— 起点可选、默认「上周一 ~ 今天」，旧版写死「今天-7 ~ 今天」）**
> —— 认 md5 别认版本号（这条已经同号重发过六次）：
>
> | 文件 | 字节 | md5 |
> |---|---|---|
> | `研发工具箱_2.3.8_x64-setup.exe` | 37,292,006 | `b2887da78976169eac81373eddb4090a` |
> | `rd-toolbox.exe`（主程序） | 3,515,392 | `6e5a45d6e5856a21cc8a6571e63ea076` |
> | `engine.exe`（sidecar） | 36,293,236 | `c1b1e6f01f22267cdded9cb203931071` |
>
> (10-22 10:22：安装包 `32864a0b578b61d2d6a952ce5019b7fb` / 主程序
> `9cfad8a3ba434a1bd9f6a48296491a0a` / 引擎 `065c8229caca018cd30971a1dad1244b`
> —— USD 系数 1.3 → 1.13；
> 10-21 15:59：安装包 `45e80db1c8f224521526d7fb551d3322` / 主程序
> `9d4795716939933f22cfd45a541a486c` / 引擎 `bb6777ec3e091ee45996d7117cf25f4d`
> —— 文件对话框起始目录按用途隔离；
> 10-20 11:59：安装包 `2aa742e23710375f599675b580b1537b` / 主程序
> `0aa68d73e5016f854f62a1a580c08d9d` / 引擎同上 —— 输出品类列开关；
> 10-19 09:37：安装包 `917dfc70c3654c62403593da09f0bec0` / 主程序
> `dd53d518337cee3326833cffed7cef26` / 引擎 `2fc2eba20c47fb82e131352a9ca359d5`；
> 10-16 15:35：安装包 `86e72eda2dcd8e54ad9ac334699f878f` / 主程序
> `161f5075a95badedccfdec239a52b36a`；
> 10-16 10:09：安装包 `6275fa83710bc00fb7a45f528f121b91` / 主程序
> `73e103912f2c910dc4feebc9546d74d9` / 引擎 `4750764a8755c338918eab98596048e0`。)

- 双击即装，**装机不需要管理员**（`installMode = currentUser`，
  默认落到 `%LOCALAPPDATA%\研发工具箱`），**不需要装 Python**
  （引擎已冻结进安装包，与主程序同级落盘；`engine.exe` 约 34.5 MB，
  体积里含 Pillow —— 见「只有装成 exe 才炸的一类坑」一节，那个不能省）。
- 目标机缺 WebView2 时安装器会自动静默下载安装
  （`downloadBootstrapper`；内网离线机改 `offlineInstaller`，安装包 +约 130MB）。
- 静默安装（批量部署用）：`研发工具箱_2.3.8_x64-setup.exe /S /D=D:\研发工具箱`
  —— `/D` 必须放最后且**不能加引号**。
- 卸载：开始菜单 → 派能科技 → 卸载，或 `<安装目录>\uninstall.exe /S`。
  安装目录会被清空；`%APPDATA%\com.pylon.rdtoolbox\` 里的用户设置**有意保留**。

**回归现状**（全部以「源码直调」为基准逐格比对，详见「自检」一节）：

| 脚本 | 结果 |
|---|---|
| `verify_protocol.py` 协议（取消 / 忙拒绝 / 日志落盘 / 孤儿回收） | 12 / 0 |
| `verify_watchdog.py` 外壳被强杀 → 引擎自退（含对照组复现「坑」） | 4 / 0 |
| `verify_stubs.py` 冻结后无 tkinter / PIL 仍能加载三份源码（两个场景） | 13 / 0 |
| `verify_cost.py -n 3` 成本核算 3 份 × 4 组选项 | 12 / 0 |
| `verify_cost_extra.py` 多文件 / 总览 / 列映射 / 选项方向性 | 22 / 0 |
| `verify_inspect_json.py` 探表回包 JSON 序列化（datetime 不再炸整份回包） | 26 / 0 |
| `verify_second.py -n 2` 二供识别主流程 + 选项 | 16 / 0 |
| `verify_rd_multifile.py` 订单清洗**多文件合并**（加法断言：合并 = 逐份之和） | 18 / 0 |
| `verify_rd_supplier.py` **按供应商拆分导出**（一供一表 / 文件名 / 空行 / 黑框 / 拒绝未清洗） | 18 / 0 |
| `verify_install.py` 安装包（装 / **冻结后三源码可加载** / 起 / 强杀回收 / 卸） | 14 / 0 |

## 目录

```
v2.3.8/
├─ ui/                 静态前端（HTML/CSS/JS，无需构建）
│   ├─ index.html      三页签布局（成本核算 / 二供识别 / 研发订单清洗）
│   ├─ app.css
│   ├─ app.js          共用层：invoke / 日志 / 表格 / 图例 / 页签路由 / 事件总线
│   ├─ page_cost.js    成本核算页（对应 account_v2.9.3.py 的四张卡）
│   ├─ page_second.js  二供识别页（对应 BOM二供识别工具.py 的四张卡）
│   └─ page_rd.js      研发订单清洗页
├─ src-tauri/          Rust 薄壳
│   ├─ src/main.rs     命令（窗口 / 对话框 / 引擎通道 / 取消）
│   ├─ src/engine.rs   ★ 引擎生命周期与 stdio 通信（按 id 路由、cancel 不排队）
│   ├─ src/winstate.rs ★ 窗口尺寸与位置记忆（逻辑像素，越界夹取）
│   ├─ tauri.conf.json
│   ├─ capabilities/default.json
│   ├─ installer.nsh          ★ NSIS 钩子（卸载时清运行期产物 engine.log）
│   ├─ permissions/app.toml    ← 自定义命令白名单，加命令必须同步登记
│   └─ icons/icon.ico
├─ engine/             Python 引擎
│   ├─ engine_main.py  入口（握手 + 主循环 + 派发器 + 父进程守护）
│   ├─ protocol.py     协议层（JSON Lines，stdout 独占）+ 出站值规范化（jsonable / json_default）
│   ├─ loader.py       按路径加载业务源码（含 tkinter / PIL 空壳）+ base_dir/src_dir/data_dir
│   ├─ handlers_rd.py  RD 订单清洗 + 回读自检 + 预览
│   ├─ handlers_cost.py   ★ 成本核算（探表 / 参考库 / 核算 / 设置迁移）
│   ├─ handlers_second.py ★ 二供识别（订单库探表 / 主流程 / 设置迁移）
│   └─ build_engine.py ★ 引擎打包（权威定义，等价于 .spec）
├─ 工具源码/            业务逻辑快照（account_v2.9.3 / everyweek_RD_PO / BOM二供识别工具）
├─ _spike/             验证工具（见「自检」一节）
└─ (target/ dist/ build/ 均不进 git)
```

## 引擎协议

出站（引擎 → Rust，stdout 一行一个 JSON）：

```json
{"v":1,"type":"ready","engine":"pn-rd-toolbox-engine","version":"2.3.8","commands":[...]}
{"v":1,"id":"1","type":"progress","pct":40,"message":"正在读取：xxx.xlsx"}
{"v":1,"id":"1","type":"log","level":"info","message":"上海 → [上海] 保留 25 行"}
{"v":1,"id":"1","type":"done","ok":true,"data":{...}}
{"v":1,"id":"1","type":"done","ok":false,"error":{"message":"...","traceback":"..."}}
```

入站（Rust → 引擎，stdin 一行一个 JSON）：

```json
{"id":"1","cmd":"rd_clean","params":{"files":["D:\\a.xlsx"],"out_dir":"D:\\out"}}
```

现有指令：

| 指令 | 作用 |
|---|---|
| `ping` | 存活探测（插队同步执行，长任务期间照样秒回） |
| `cancel` | 取消当前长任务（**主循环内建**，不排队）—— 前端走 `cmd_engine_cancel` |
| `probe_imports` | 把三份业务源码各 import 一遍，验证**冻结后** GUI 依赖被空壳顶住（安装验收用） |
| `list_sheets` | 列 sheet 名 |
| `rd_clean` / `rd_preview` | 研发订单清洗 / 读回预览 |
| `cost_inspect` | 探一份 BOM：每 sheet 类型 + 列映射 + 手工预览 |
| `cost_prices` | 探一份价格参考库：列候选 + 样本数据 |
| `cost_list_excel` | 文件 / 文件夹混合列表 → xlsx 列表（目录递归） |
| `cost_clean` | 成本核算主流程（多文件、多参考库、三个处理选项） |
| `cost_settings` | 设置 load / save / import（老配置迁移） |
| `second_inspect` | 探一份采购订单表：列候选 + 样本透视 + 自动识别的三列 |
| `second_list_excel` | 文件 / 文件夹混合列表 → xlsx 列表 |
| `second_clean` | 二供识别主流程（BOM + 订单库 → 硬件 / 非硬件 / 总览） |
| `second_settings` | 设置 load / save / import（老配置迁移） |
| `debug_sleep` | 只在 `RD_ENGINE_DEBUG=1` 时注册，供协议自检造长任务 |

**三条铁律**（改引擎前先读 `engine/protocol.py` 顶部注释）：
1. stdout 只跑协议 —— 业务 print 一律被导到 stderr；
2. 只传路径不传数据 —— 大表进管道会挂死；
3. 一行一个 JSON 且写完立刻 flush。

**并发口径**：同一时刻只允许一个长任务（并发长指令明确回「引擎正忙」）；
`ping` / `cancel` 属插队同步指令，不受此限。取消靠「文件粒度安全点 +
Rust 侧 `CANCEL_GRACE = 8s` 看门狗强杀」两层兜底。

### ★★ 请求必须「先抢 stdout 锁、再发送」（并发会丢 done 且永久堵塞）

这是本线**最难归因**的一个坑，2026-10-16 由「成本页卡 3 第 2 个价格库永远探不完」暴露出来。

`engine.rs::call` 替每条请求做「发一行 → 读到**属于自己 id 的** done」这件事。
原来是 **`send_line(...)` 在前、`stdout.lock()` 在后**，于是两个并发请求会这样跑：

| 步骤 | 线程 A | 线程 B | 引擎 |
|---|---|---|---|
| ① | 发请求 → 抢到 stdout 锁 → 开始读 | | 开始跑 A 的任务（20 s+）|
| ② | | 把请求**也发了出去** | 收到 B → 单任务忙 → **立刻回 busy 的 done** |
| ③ | | 阻塞在 stdout 锁上 | |
| ④ | 读到这条 done，id 是 B 的 → 按 id 路由判定「不是我的」→ **丢弃** | | |
| ⑤ | 读完自己的 done，释放锁 | 拿到锁，开始读…**永远没有数据了** | 空闲 |

结果：B **永久挂起**，而且它**抱着 stdout 锁不放** —— 之后所有请求全排在它后面。
前端看不到任何报错，只是「界面不动了」。

**而这条路径每次启动都可能触发**：`app.js` 里三个页面的 `init` 互不 `await`
（`if (window.RDPage) RDPage.init(info);` 这样连写三行），页面初始化各自要读一次设置；
再叠上成本页挂库 / 自检时 `cost_prices` 要跑 20 s 以上，**必然撞上**。

**修法**：把 `send_line` 挪到 `stdout.lock()` **之内** —— 「发-收」成为一个原子事务，
并发请求于是变成**排队**。引擎本来就是单任务模型，「排队」才是对的口径，
既不会触发 busy 拒绝，也不会有别人的 done 被丢弃。

⚠️ 副作用是「快速失败」变成「排队等待」：以前并发请求会立刻拿到「引擎正忙」，
现在会一直等到前面那条跑完。这是**刻意的取舍** —— 对前端来说，
「等一下拿到正确结果」远比「拿不到结果还把通道堵死」好。`cancel` 不占这把锁，
所以长任务期间的取消依然立刻生效。

**怎么验**：`_spike/_probe_seq.py exe` 串行发三条 `cost_prices`，
打包版应该是 21.6 s / 2.3 s / 11.8 s 全部 `ok=True`；再配合
`shot_window.py --dbs "<三个库>"` 看界面是否三个库都从「探表中…」变成真实的列字母。

### 进程回收：三层兜底，且必须按「整棵树」杀（踩过）

引擎是 **PyInstaller `--onefile`**：`engine.exe` 先起一个 **bootloader** 进程把包解压到
`%TEMP%`，再由它 spawn 出真正跑 Python 的子进程。**外壳看到的 `child` 只是 bootloader**。
两处由此踩坑，都已修：

| 层 | 做法 | 踩过的坑 |
|---|---|---|
| ① 正常退出 | Rust `RunEvent::Exit` → `engine::stop()`：先关 stdin 让引擎 graceful 自退，800ms 超时再强杀 | — |
| ② 强杀 | 超时后走 `taskkill /PID <pid> /T /F`（**`/T` 杀整棵树**） | 原来只 `child.kill()`，杀掉的只是 bootloader，Python 子进程照活 → 硬孤儿（`verify_install` 报「主程序被杀后引擎不残留」失败） |
| ③ 壳被强杀（`taskkill /F`，Rust 代码根本没机会跑） | 引擎侧守护线程拿**壳进程句柄** `WaitForSingleObject`，1s 内自退 | 守护原来用 `os.getppid()`，onefile 下拿到的是 **bootloader** —— 壳死了 bootloader 还活着，看门狗永不触发。现改由 Rust 侧把自身 PID 通过 **`RD_SHELL_PID`** 环境变量传进来；拿不到该变量时才回退 `os.getppid()`（dev 模式直挂 `python.exe` 时够用） |

`RD_ENGINE_NO_WATCHDOG=1` 可关掉第 ③ 层（手工挂调试器时用）；握手回包里带
`pid` / `ppid` / `shell_pid` 三个字段，排查孤儿问题时先看这三个值。

## 构建

### dev：不开安装包，直接跑

```bash
export PATH="$HOME/.cargo/bin:$PATH"
cd src-tauri && cargo build --release        # → src-tauri/target/release/rd-toolbox.exe

# 引擎（冻结成单文件 sidecar，用户机无需装 Python）
cd .. && python engine/build_engine.py --deploy   # → dist/engine.exe 并拷到 target/release/
```

- 本机 rustc/cargo **1.99.0**（默认 `x86_64-pc-windows-msvc`），crates 缓存已齐。
- `rd-toolbox.exe` 与 `engine.exe` **同级**放置即可，Rust 侧自动识别
  （找不到 sidecar 时回退到 `engine/engine_main.py` 的 dev 模式）。
- 运行期依赖只有 **WebView2**（Win11 / 较新 Win10 自带）。

### 出安装包（NSIS）

**顺序不能颠倒** —— `bundle.resources` 会把 `../dist/engine.exe` 复制成
安装目录下的 `engine.exe`，所以引擎必须先打出来：

```bash
# 1) 先打引擎 → dist/engine.exe
python engine/build_engine.py

# 2) Tauri CLI 装在项目内 _tools/（npm 包，预编译二进制；不污染全局）
cd _tools && npm install @tauri-apps/cli@^2 && cd ..

# 3) 在 v2.3.8/ 根目录跑（CLI 靠这个位置找 src-tauri/tauri.conf.json）
_tools/node_modules/.bin/tauri.cmd build --bundles nsis
# → src-tauri/target/release/bundle/nsis/研发工具箱_2.3.8_x64-setup.exe
```

安装包口径（`tauri.conf.json: bundle.windows`）：

| 项 | 取值 | 说明 |
|---|---|---|
| `nsis.installMode` | `currentUser` | 装到 `%LOCALAPPDATA%\研发工具箱`，**不需要管理员**，配置可写 |
| `webviewInstallMode` | `downloadBootstrapper` + `silent` | 目标机缺 WebView2 时自动下载安装；内网离线机可改 `offlineInstaller`（安装包 +约 130MB） |
| `resources` | `../dist/engine.exe` → `engine.exe` | 引擎与主程序同级，`resolve_engine()` 直接认 |
| `icon` / `installerIcon` | `icons/icon.ico` | |
| `nsis.installerHooks` | `installer.nsh` | 卸载前删 `engine.log` 等运行期产物（安装器只登记自己装的文件，不删就留个非空目录） |
| `compression` | `lzma` | |

> **卸载口径**：安装目录**清空**（`engine.log` 由 `installer.nsh` 的
> `NSIS_HOOK_PREUNINSTALL` 删除）；但 `%APPDATA%\com.pylon.rdtoolbox\`
> 下的用户配置（窗口位置、各工具上次用的目录）**有意保留** —— 重装后设置还在。
> 要彻底清干净请手工删那个目录。

> ⚠️ **配置文件写在哪**：引擎侧 `loader.data_dir()` 会**试写一次**判断程序目录是否
> 可写，写不进去（比如被装进 `Program Files`）就自动退回 `%APPDATA%\com.pylon.rdtoolbox`
> （与窗口记忆 `window.json` 同目录）。Windows 的 ACL 用 `os.access` 判断不准，
> 必须真写一次。

## 自检

```bash
cd _spike
# --- RD 订单清洗 ---
python prep_input.py                     # 生成仿真输入（真实数据 + 补 ERP 版式）
python run_spike.py                      # 不开窗口跑完整链路 + 表头硬断言
python shot_window.py --name rd_ui.png   # 开窗口跑一遍并截图（RD 自检模式）

# --- 引擎协议（阶段 2）---
python verify_protocol.py                # 取消 / 忙拒绝 / ping 插队 / 孤儿回收 → 12/12
python verify_watchdog.py                # 外壳被强杀 → 引擎自退（含对照组复现「坑」）
python verify_stubs.py                   # 模拟「冻结后没有 tkinter / PIL」，三份源码仍可加载

# --- BOM 成本核算（阶段 3）---
python verify_cost.py -n 3               # 每份样本 × 4 组选项，**引擎产物 vs 源码直调**逐格比对
python verify_cost_extra.py              # 历史成品比不到的四条路径（见下）
python verify_inspect_json.py            # 探表回包能过 JSON 序列化（含日期列的系统/手工 BOM）
python diag_cost_baseline.py             # 三方对照 E/P/R，定位「差异出在谁身上」
python try_lowest.py --keep-lowest       # 单点试跑一组选项（隔离「卡住」是业务还是通道）
python shot_window.py --cost --name cost_ui.png   # 开窗口跑一遍并截图（成本自检模式）
python shot_window.py --dbs "库1.xlsx;库2.xlsx" --name cost_dbs.png --wait 75
# ↑ --dbs 只**挂价格参考库**、不跑核算：专门验卡 3 的界面刷新（RD_SELFTEST_COST_DBS）。
#   探表走非只读加载，13 MB 的 ERP 表一份要 ~25 s，三份要留 60 s 以上等待。
#   踩过：addDbs 漏了一次重绘 → 界面停在 `识别列 = -` / `透视标题 = <名> · undefined`，
#   看着像探表坏了，实际数据全好（点一下表格行就正常）。见「界面看着像坏了」一节。

# --- BOM 二供识别（阶段 4）---
python verify_second.py -n 2             # 引擎产物 vs 源码直调 run_task，逐格比对
python verify_second.py -A               # 只跑探表用例（最快，冒烟用）
python verify_second.py --cancel         # 追加取消链路用例（慢：要建一遍索引）
python shot_window.py --second --name second_ui.png  # 开窗口跑一遍并截图（二供自检模式）

# --- 界面 / 外壳（阶段 6）---
python shot_window.py --name rd_ui.png       # RD 页（不传工具参数即 RD 自检模式）
python shot_window.py --page home --name home_ui.png       # 首页
python shot_window.py --page settings --name settings_ui.png   # 设置页
python shot_window.py --page settings --theme blue --name set_blue.png  # 设置页 · 工作台蓝
# ↑ --page / --theme 是**只读自检**通道：Rust 侧读 RD_UI_PAGE / RD_UI_THEME 透传给前端
#   （见 main.rs cmd_app_info），主题只改这一次外观、**不写进本机偏好**（applyTheme(t,false)）。
#   `--theme` 取 light / warm / blue 三套之一。
#   `--page <任意页>` 一律摘掉三个 SELFTEST 变量 = 只看界面不跑业务；要「落到某页并跑一遍」
#   就用 --cost / --second / 默认的 RD 自检（这些路径不传 --page）。
#
# ★ 截图脚本四个坑（都踩过；改布局后特别容易撞）
#   ① **按标题找窗口会抓到旧实例**：taskkill 返回 ≠ 进程退干净，`FindWindowW(标题)`
#      可能返回上一个实例的窗口 —— 标题一模一样、内容却是上一张的页面，表现为
#      「截设置页却得到二供页」，而单跑怎么也复现不出来，极易误判成前端路由坏了。
#      现改为**按 PID 找窗口**（`find_window_by_pid`：EnumWindows +
#      GetWindowThreadProcessId，只认本次 Popen 起来那个进程的窗口）。
#   ② **别的窗口压在上面**：企业微信一类的置顶会话窗口会盖住工具箱，而 `ImageGrab`
#      抓的是**屏幕那块像素** —— 于是「工具箱截图」里全是人家的聊天记录（真实踩过）。
#      更坑的是：原来用「左上角一小块是不是浅色」判是不是自己，而**三套主题都是浅色底、
#      企微的聊天页也是白的**，判定静默通过，错图就这么交出去了。
#      现改为**几何遮挡自检**：用 `WindowFromPoint` 问系统「窗口中心 / 两个角上最顶层的
#      窗口是谁」，不是自己就 `SetWindowPos(HWND_TOPMOST)` 抢回前台重试，仍被挡则明确报警。
#      （顺带给 SetWindowPos 补了 argtypes —— hwndInsertAfter 是**指针**，不声明的话
#      传 -1 会按 32 位 int 走，置顶可能整个不生效。）
#   ③ **滚轮落点是按布局算的**：本版是「左侧栏 152px + 右侧工作区」，落点必须让出整个
#      侧栏（`pt.x + (152+4)*scale`）—— 落在侧栏上滚的是侧栏导航，`<main>` 一动不动，
#      截出来卡片 1 标题被切，看着像布局坏了。**改布局时必须同步改这里。**
#   ④ 中文 Windows 的 `tasklist` 输出是 **GBK**，用 `subprocess` 读要 `errors="replace"`，
#      否则 `text=True` 按 UTF-8 解会抛 UnicodeDecodeError。

# --- 安装包（阶段 5）---  ← 需先出好 src-tauri/target/release/bundle/nsis/*-setup.exe
python verify_install.py                 # 静默安装 → engine.exe 同级 → 拉得起引擎 → 不留孤儿 → 卸载清空
python verify_install.py --keep          # 验完保留安装结果（要手工进去看时用）
```

### 引擎 `reload` 怎么验

改过 `工具源码/*.py` 后点设置页「重新加载源码」（或直接调 `cmd_engine_call{cmd:"reload"}`）
应清掉三个业务模块的缓存，**下次调用重新从磁盘加载**。幂等语义：

| 次序 | 期望 `cleared` | 含义 |
|---|---|---|
| 先跑一次 `cost_inspect`（把模块载进 `sys.modules`） | — | 制造「已缓存」状态 |
| `reload` | **1** | 确实清掉了那一份 |
| 再 `reload` | **0** | 已经没了，不重复计数 |

`clear_source_cache()` 只清 `wb_cost` / `wb_second` / `wb_rd_po` 三个业务模块 —— **不能清
tkinter / PIL.ImageTk 的空壳**，否则业务源码顶层 `import tkinter` 会当场炸（`verify_stubs.py`
就是拦这一类问题的）。三个 handler 各自的模块级缓存（`handlers_cost.CURRENCY_MOD`、
`handlers_second._MOD`、`handlers_rd._MOD`）也必须一并置 `None`，漏一个就等于没重载。

窗口截图脚本会自动把页面**滚回顶部**（页面真正的滚动容器是 `<main>`，不是
`documentElement`，所以用滚轮而不是 `Ctrl+Home`）。要保留当前滚动位置加 `--keep-scroll`。
截图按**客户区**裁切（外框含 DWM 边框，本机 1462×980 vs 客户区 1440×924，会误判边缘）。

### `verify_cost.py` 覆盖什么

| | 内容 |
|---|---|
| 基准 | **源码直调** `process_excel_auto`（不是历史成品，原因见上一节第 2 条） |
| 样本 | 默认 3 份系统 BOM（`-n` 可调、`--file` 指定） |
| 选项矩阵 | 默认 / 保留所有含税单价 / 按最低价核算 / 核算总览 —— 4 组 × 每份 |
| 比对口径 | sheet 集合 + 单元格值（数值 round(6)、公式按文本）+ 黄/橙/蓝填充落点 |
| 前置 | 先跑 `selfcheck()`，比对函数不能证明自己能检出差异就直接退出（exit=2） |

### `verify_cost_extra.py` 覆盖什么

| 用例 | 为什么历史成品覆盖不到 | 断言 |
|---|---|---|
| A 多文件 | 历史成品是**一份一份**跑出来的 | 目录递归收集 3 份、产物份数与命名、批量产物 == 单独跑该份（文件间不串状态） |
| B 核算总览 | `cleaner_config.json` 里 `make_summary = False`，历史成品**从来没有总览** | 总览 sheet 生成 + 结构（SUMIF 活公式 / 品类 / 容量 / WH 成本）+ 除总览外逐格不变 + **== 源码直调 `process_excel_auto`**（验 flag 透传） |
| C 列映射手改 | 历史成品用的是自动识别 | 显式填「与自动识别相同」等价；**料号/价格列互换后结果必须变**（否则说明 `col_map` 被忽略） |
| D 处理选项 | 两个选项历史值都是 False | `keep_all_prices` 不减少已填价单元格；`keep_lowest` 总金额不高于基准 |

> ⚠️ C 的样本必须是**没被自动展开**的手工 BOM：`process_excel_auto` 对缩进式手工 BOM
> 先 `flatten_if_indented`，展开成功后会**丢弃 `sheet_col_map`**（列位变了），
> 那时 `col_map` 本来就不生效。脚本靠引擎日志里的「手工/常规 BOM」判定样本是否可用。

`shot_window.py` / `shot_shell.py` 靠环境变量 `RD_SELFTEST="<源文件>|<输出目录>"`、
`RD_SELFTEST_COST="<BOM文件>|<输出目录>"`、
`RD_SELFTEST_SECOND="<BOM或目录>|<输出目录>|<订单库路径,逗号分隔>"` 让前端预填并自动运行；
**正常启动不设这几个变量，行为完全不变**。

### `verify_second.py` 覆盖什么

| 用例 | 内容 |
|---|---|
| A 探表 | 待识别 BOM 能探到列（`second_inspect` 走非只读回退，见下） |
| B 订单表探表 | 列候选 + 样本透视 + **自动识别的料号列 / 供应商列** |
| C 主流程 | 引擎 `second_clean` 产物 **== 源码直调 `run_task()`**，逐格（值 + 填充色落点） |
| D 选项 | 关掉 `add_suffix` → 文件名换 `_二供识别结果.xlsx`，**内容不受影响** |
| E 取消 | `--cancel` 时：长任务跑到一半发 cancel，60s 内收敛且状态为「已取消 / 已完成」 |

> ⚠️ **二供识别的基准也是「源码直调」**。`D:\工作\在研项目\M9PACK\TR5\*.xlsx`
> 那批成品是**更早的工具版本**跑出来的（成品名就是老版 `OUT_SUFFIX`），代表不了
> 这份源码的结果 —— 与成本核算踩的是同一个坑。

> ⚠️ **探表为什么要「先只读、拿空表再退回非只读」**：ERP 导出的**一部分**工作簿
> dimension 元数据是坏的（声明成 A1），openpyxl 只读模式按声明范围读就只剩一格，
> 列识别与样本透视全部落空（Python 线 GUI 对这些文件同样表现，用户只能全手填列字母）。
> 但非只读要解析整本（28MB 的订单表要十几秒），所以 `_read_head()` 先走只读，
> **只有**拿回空表才回退 —— 快慢两条路都留着。

### `verify_watchdog.py`：孤儿回收为什么不能只看「引擎还在不在」

「外壳被强杀后引擎有没有变孤儿」这件事，一眼看上去断言「engine.exe 不在了」就行，
实际**测不出东西**，两个原因：

1. **引擎本来就有两条退路** —— stdin 管道 EOF（外壳一死，写端就关）通常**先赢**，
   于是守护线程有没有生效完全看不出来。要单独考守护线程，必须先堵住 EOF：
   脚本让假外壳再起一个**托管进程**，把引擎 stdin 的写端攥住（它自己不读不写），
   管道就永远不 EOF，只剩守护线程一条路。
2. **onefile 的死亡时机差一个数量级** —— 跑起来必然是**两个** engine.exe
   （bootloader + 真 Python），两者不同生同死：

   | 角色 | 外壳被强杀后 | 说明 |
   |---|---|---|
   | 真 Python 子进程 | **0.2s**（实测） | 守护线程 1s 轮询 + `RD_SHELL_PID` |
   | onefile bootloader | **~20s**（实测） | 它是子进程的父，**自行**收尾：删掉 `%TEMP%\_MEIxxxx` 解包目录 |

   所以断言拆两条：**真 Python 6s 内必退**（硬指标）+ **整棵树 40s 内归零**（无长期孤儿）。
   刻意**不**去强杀 bootloader —— 一强杀就没人清理临时目录了，拿「20s 后进程还在」
   换「永久留在 `%TEMP%` 的解包垃圾」不划算。

脚本还带一个**对照组**（不传 `RD_SHELL_PID`，回退 `os.getppid()`）：它会**永久残留**，
把「坑」本身摆出来当证据 —— 证明实验组的通过不是碰巧。

## ⚠️ 「只有装成 exe 才炸」的一类坑：业务源码顶层的 GUI 依赖

**症状**：所有回归都是绿的，装成 exe 之后点开**成本核算**页 → 直接报
`ModuleNotFoundError: No module named 'PIL'`，另外两个工具却好好的。

**原因**：三份业务源码顶层都有 GUI 依赖，而引擎是无界面进程、打包时把 tkinter
`--exclude-module` 摘掉了：

| 源码 | 顶层依赖 | 处理 |
|---|---|---|
| `account_v2.9.3.py` | `from PIL import Image, ImageTk`（**硬导入**） | `Image` 走真货；`ImageTk` 由空壳顶 |
| `everyweek_RD_PO.py` | `import tkinter as tk` | tkinter 空壳 |
| `BOM二供识别工具.py` | `import tkinter as tk` | tkinter 空壳 |

而**所有回归脚本跑的都是源码模式**（`engine/engine_main.py` + venv），
venv 里 tkinter / Pillow / pandas 一应俱全 —— 这类问题在整个测试矩阵里
**一个都照不出来**。这是本轮唯一一个「测全绿但产品是坏的」的缺陷。

**修法**：`loader._install_gui_stubs()` 统一处理。tkinter 一律顶空壳；
PIL 则分两种：**真 PIL 随包发**（删掉 `--exclude-module PIL`，加
`--hidden-import PIL`），只把真正依赖 tkinter 的 `PIL.ImageTk` 顶掉。

**为什么 PIL 本体不能顶空壳**（第二次踩）：openpyxl 读**带图片/图表**的 xlsx 时
会 `isinstance(obj, PILImage.Image)` —— `PIL.Image.Image` 本来是**类**，
空壳只能给它一个模块，于是当场
`TypeError: isinstance() arg 2 must be a type, a tuple of types, or a union`。
所以 PIL 只多 5.9MB（28.6 → 34.5MB）也得带；
兜底路径（真没有 PIL 时）的空壳也必须把 `PIL.Image.Image` 造成**类**。

**两层防线**（缺一不可）：

| 防线 | 脚本 | 考什么 |
|---|---|---|
| 源码侧 | `verify_stubs.py` | 挡掉 tkinter / PIL 两个**场景**再加载三份源码 + 验 `PIL.Image.Image` 是类 —— **秒级**，不用重新打包 |
| 真 exe | `verify_install.py` 的 `probe_imports` 用例 | 拿**装好的** `engine.exe` 跑一次 `probe_imports`，三份源码逐个试 import |

**为什么一开始没看出来**：探表抛错时前端只往日志写了一条 warn，
文件行上仍然是「探表中…」—— 看着像在慢慢跑，实际永远好不了。
现在失败会直接把 **红色「探表失败」** 落在那一行的计数位上（鼠标悬停看原因）。
`verify_install.py` 里新加的 `probe_imports` 用例则是从根上拦住这一类问题：
**任何「业务源码在冻结环境里导不进来」的情况，安装验收就会红。**

## ⚠️ 窗口尺寸口径：Tauri 的 width/height 是**逻辑像素**

**症状**：配置里写 `1440x920`，界面上看却比 Python 版（v2.3.7）**明显大一圈**。

**原因**：两边的单位不是一个东西。

| | 单位 | 本机（2560×1440 @150%）实际占屏 |
|---|---|---|
| Python 版 v2.3.7 | **物理像素**（`SetProcessDpiAwareness(2)` 后 `geometry('1440x920')`） | 1440×920 → 56% 屏宽 |
| Tauri v2.3.8 | **逻辑像素**（会乘系统缩放 1.5） | 2160×1380 → 84% 屏宽 |

回归口径：**1 逻辑 px = 1.5 物理 px（本机）**，所以对等尺寸 = 旧值 ÷ 1.5：

```
1440x920 物理  ÷ 1.5  →  width: 960, height: 616   （minWidth/minHeight 等比 800/500）
```

保持**逻辑像素**（而不是写死物理像素）的理由：内容永远占 960×616 CSS px，
换台不同缩放的机器布局不会跳；写死物理像素则 100% 屏上会变成 1440×920 CSS，
两栏布局与字号观感全变。

**连带影响**：窗口变小后 CSS 可用宽度只有 ~936px，界面密度必须压到
与旧 tkinter 版相当（旧版正文 9pt ≈ 18 物理 px ≈ 12px CSS）。所以 `app.css` 里
字号/间距统一走紧凑档，并把 `main`（纵向 flex）→ `.page` → `.log-preview`
串成一条可增长链：**日志栏与预览表用 `flex:1` 吃掉剩余高度**，不写死 px 高度，
窗口缩放时不出现多余滚动条。

### 尺寸基准（2026-10-16 排版整治）

界面的「松 / 挤 / 碎 / 不齐」从来不是单一数字的问题 —— 字号、行距、卡片内边距、
控件高度、卡片间距必须**成套**改。下表是本次定档（左列是顶栏布局那一版）：

| 位置 | 上一版 | 现在 |
|---|---|---|
| 正文字号 / 行距 | 12.5px / 1.45 | **12px / 1.5** |
| `main` 内边距 | 6 / 8 | **10 / 12** |
| 侧栏 | —（顶栏布局） | **152px 宽** |
| 状态栏高 | 22 | **22** |
| 卡片间距 | 5 | **8** |
| 卡片内边距 | 6 / 9 / 7 | **8 / 10 / 10** |
| 卡片标题带高 | ~22 | **28** |
| 按钮 / 小按钮高 | ~21 / ~19 | **22 / 20** |
| 输入框 / 下拉高 | ~21 | **22** |
| 表格行内边距 → 行高 | 1.5 / 6 → ~21px | **2 / 8 → ~22px** |
| 预览卡起步高 / 日志固定高 | 175 / 136 | **180 / 132** |
| 日志配色 | 深底浅字 | **白底黑字** |

> 只改字号会显得挤、只改间距会显得空 —— 所以按上面那六条规则成套改。
> 空状态下的预览卡尤其明显：`min-height` 太大时是一大片白，「松」的主要来源。

## 窗口尺寸与位置记忆

对齐 Python 线的 `toolbox_config.json: window_geometry`（形如 `"1440x920+620+162"`）。

- 存 `app_config_dir()/window.json`，**记的是逻辑像素**（与 `tauri.conf.json` 同一口径，
  换机器缩放不同也不会跳版式）。
- 启动时 `clamp_to_screen()` 夹取：显示器拔掉 / 分辨率变小后，旧坐标不会把窗口丢到屏外。
- 拖动改变尺寸时**不立刻写盘** —— 攒 1.2s 再由后台线程落盘，避免拖拽过程中反复 IO。
- 关窗走 `RunEvent::Exit` → `winstate::flush()`，保证最后一次尺寸一定落盘。

**注意**：`GetWindowRect` 拿到的是**含 DWM 不可见边框**的尺寸（本机左右各约 11px，
报 1462 而客户区是 1440）。核对窗口尺寸时别被这个差值骗到。

## ⚠️ 开发期最大的坑：WebView2 会缓存前端资源

**症状**：改完 `ui/` 里的文件、重新 `cargo build`，跑起来界面还是旧的
（页签、样式、文案都不更新）——容易误判成「资源没嵌进去」或「代码改错了」。

**原因**：WebView2 走 HTTP 缓存，`index.html` 这类固定 URL 会被缓存住。
任务栏 `identifier` 相同的应用共用 `%LOCALAPPDATA%\<identifier>\EBWebView`。

**已做的处理**：`tauri.conf.json` 的 windows 项里加了
`"additionalBrowserArgs": "... --disable-http-cache"`
（注意：该字段会**覆盖** Tauri 默认值，所以 `--disable-features=msWebOOUI,...` 必须一起写上）。

**另一半是「资源到底有没有重新内嵌」**：`frontendDist = "../ui"` 的内容是**编译期**
内嵌进 exe 的。`src-tauri/build.rs` 里显式写了 `cargo:rerun-if-changed=../ui`，
保证 `ui/` 一改 `cargo build` 必然重编 —— 否则「改了没生效」和「代码写错了」
现象完全一样，不值得靠猜。

**仍然遇到时的兜底**：把 `%LOCALAPPDATA%\com.pylon.rdtoolbox\EBWebView`
改名或清空即可（这是纯缓存，删了会重建）。

## 阶段

| 阶段 | 内容 | 状态 |
|---|---|---|
| 0 | 空壳 + 原生文件对话框 + 出 exe | ✅ 完成 |
| 1 | 竖切 spike：研发订单清洗全链路 + 引擎打包 | ✅ 完成 |
| 2 | 引擎协议层固化（取消 / 忙拒绝 / 日志落盘 / 孤儿回收） | ✅ 完成（`verify_protocol.py` **12/12** + `verify_watchdog.py` **4/4**） |
| 3 | BOM 成本核算工作台（v2.9.3） | ✅ 完成（`verify_cost.py` **12/12** + `verify_cost_extra.py`） |
| 4 | BOM 二供识别 + 工具箱壳收尾 | ✅ 完成（`verify_second.py` 引擎产物 **== 源码直调 `run_task`**，逐格一致） |
| 5 | 安装包（NSIS）/ 图标 / WebView2 引导 / 体积 | ✅ 完成（`verify_install.py` **14/14**，含冻结侧源码可加载） |
| 6 | 回归：真实源表逐格比对 | ✅ 三工具全部以「源码直调」为基准逐格比对 |
| 7 | 界面复刻 Python 线 + 全量功能对账 | ✅ 密度收紧 + 首页 / 设置页 / 主题 / 引擎 `reload` 全部补齐 |
| 8 | 界面改版：顶部导航 + 工具带 + 全宽表格区 | ⛔ **已回退** —— 用户否掉：「不是侧栏和顶栏的问题，感觉是排版的问题」 |
| 9 | 界面回退侧栏 + **排版整治**（六条硬规则）+ 主题三套 | ✅ 去深色（改标准白 / 护眼米 / 工作台蓝）+ 日志改白底黑字 |

## 布局：左侧栏 + 工作区

骨架对齐 **Windows 桌面工具 / 多维表**：侧栏一列到底（品牌 → 分组导航 → 底部），
右侧工作区自上而下是 `main`（自己滚）+ 吸底运行条 + 状态栏。

```
┌────────────┬─────────────────────────────────────────────────────────┐
│ ◆ 研发工具箱 v2.3.8 │  main（卡片列表，自己滚）                     │
│            │                                                         │
│ 总览        │                                                         │
│   首页      │                                                         │
│ 工具        │                                                         │
│   成本核算  │                                                         │
│   二供识别  │                                                         │
│   订单清洗  │                                                         │
│ 系统        │                                                         │
│   设置      │                                                         │
│            ├─────────────────────────────────────────────────────────┤
│ [使用说明]  │  .runbar（吸底运行条，按选中项显隐）                     │
│ ● 运行中    ├─────────────────────────────────────────────────────────┤
│            │  .statusbar                                             │
└────────────┴─────────────────────────────────────────────────────────┘
```

> **走过的弯路**：中途把侧栏换成过「顶部导航 + 工具带 + 全宽表格区」，理由很硬——
> 内容区能从 818px 涨到 960px、宽表多显示近 3 列。用户看完否掉了：
> **「不是侧栏和顶栏的问题，感觉是排版的问题」**。导航放哪儿不是重点，真正让界面
> 「不对味」的是细节排版。于是导航回到侧栏（152px），力气全押到下面那套排版规则上。

**导航 5 项**（纵向分三组：总览 / 工具 / 系统；条目 28px 高，选中项 = 左侧 2px 品牌色
条 + 淡品牌底 + 加粗）：

| 项 | 页 |
|---|---|
| 首页 | `#page-home` —— 三张工具卡，点卡直接进对应工具 |
| 成本核算 / 二供识别 / 订单清洗 | 三个业务页（各带吸底 `.runbar`） |
| 设置 | `#page-settings` —— 主题 / 引擎与业务源码 / 配置文件 |

- **侧栏**（`.sidebar`，152px）：`.brand`（logo + 名称 + 版本）→ `.nav`（分组标题
  `.nav-cap` + 条目）→ `.side-foot`（使用说明 + 引擎状态）。图标是内联 SVG
  **描边**风格、颜色走 `currentColor` —— 选中自动变品牌色，不用维护两份图标。
- **引擎状态**（`.side-state`）：`.dot-ok` 引擎起来是绿色、失败转红（`.bad`）；
  文字同步 `setStatus()` 写的状态（`#side-state`），与底部状态栏同源。
- **「使用说明」**：按钮在侧栏底部（`#ph-help`，`showPage` 会写它的 hover 提示）。
  内容来自 `app.js` 的 `PAGE_META`（源头是 Python 线 `TOOLS` 的 `desc` / `bullets`）；
  原来的第三条「内嵌模式已关闭拖放，请点浏览文件」在 Tauri 线**不成立**
  （这边拖放是好的），已改写成「拖进卡片也能添加」。
- **强调色 `--accent`** 由 `showPage` 按选中项写进 `:root`，只驱动**卡片编号徽标**：
  成本 `#0E9F6E` / 二供 `#2563EB` / 订单 `#D97706` / 设置 `#6B7280`。页面主体
  （按钮 / 进度 / 选中行 / 焦点框）统一用**品牌色 `--brand`** —— 小面积点缀各页有色、
  大面积保持克制，是这一版「不廉价」的关键。

## 排版：六条硬规则（本次整治的核心）

界面「不对味」多半不是配色，而是这些细节不齐 —— 所以把它们定成规则，全文件照此。

1. **间距只用 4 的倍数**：卡片之间 **8px**、卡片内边距 **10px**、卡片内相邻块 **6px**、
   侧栏底部 8px。以前 4 / 5 / 6 / 7px 混着来，单看都合理，叠在一起就是「不齐」。
   实现上用 `.card > * + *` / `.subcard > * + *` / `details > * + *` 三条统一纵节奏，
   放在样式表末尾，盖掉各处零散的 `margin-top`。
2. **控件等高**：按钮 **22px**（`.btn.tiny` 20px）、输入框 / 下拉 **22px**、表单行
   **24px**。控件一旦同高，成排的表单看起来就「齐」了 —— 这是性价比最高的一档。
3. **卡片两段式**：**28px 定高标题带**（灰底 + 下边框）+ 独立内容区。多张卡片叠在
   一起时标题带落在同一条水平线上，一眼看出「一组一组的栏」，而不是一堆各自为政的盒子。
4. **字号只有三档**：正文 / 表格 **12px**、说明 **11px**、强调 **12.5px**。
   以前 10.5 / 11 / 11.5 / 12 / 12.5 / 13.5 六种混用，是「碎」的主因。
5. **标题带里的操作控件一律靠右**：`.card-head > .btnrow / .ratebox / .chk` 加
   `margin-left: auto`，左标题右按钮各占一头，不必手写 spacer。
6. **不要 `<p>` 的默认外边距**：浏览器给 `<p>` 的 1em 上下边距会把「一行小字」撑成
   一大块空框（观感上很像布局坏了）。`.card p { margin: 0 }` 之后必须补
   `.card > * + p { margin-top: 6px }`，否则上面的 6px 节奏会断在这类元素上。

## 主题：标准白 / 护眼米 / 工作台蓝

**全部颜色都走 CSS 变量**（`app.css` 的 `:root`），另两套只在
`html[data-theme="warm"]` / `html[data-theme="blue"]` 里整份覆盖 ——
没有任何一处在组件里写死颜色，所以主题切换不用改第二遍。

| 主题 | `data-theme` | 特点 |
|---|---|---|
| 标准白 | `light` | 中性灰白底，`:root` 的默认值 |
| 护眼米 | `warm` | 暖白底（`#f3efe6` 系），长时间盯表格不刺眼 |
| 工作台蓝 | `blue` | 照 Python 线「BOM 智能成本核算工作台」：白底 + 主色 `#1e88e5` |

> **深色已移除**（2026-10-16 用户要求「去除深色，改成其他主题」）。
> `app.js` 里 `THEMES = ["light", "warm", "blue"]`，认不出的值（含旧版的
> `"dark"`）一律回落 `light` —— 老用户本机存着 `"dark"` 也不会卡在一个不存在的主题上。
>
> **状态栏不跟主色走**：`blue` 一开始把状态栏做成深蓝底白字（照着 Python 线仿的），
> 用户明确否掉 ——「这里不要弄成蓝的啊」。现在 `.statusbar` 统一用 `--panel`。

- `applyTheme(theme, persist)` 写 `document.documentElement.dataset.theme`；
  **`persist=false`** 是给自动化截图用的：只改这一次外观、**不落盘**
  （否则自检会把主题写进用户偏好）。
- 选择存 `localStorage["rdtoolbox.theme"]` —— 与**窗口几何**（`window.json`）分开存：
  一个是界面偏好，一个是窗口位置尺寸，混在一起改起来会互相牵连。
- 设置页的主题缩略图（`.theme-cell[data-theme]`）点一下就切，`applyTheme` 里
  顺带把 `.on` 类同步过去。缩略图用「左竖条 = 侧栏 + 右块 = 内容区」模拟当前骨架，
  与真界面同源。


## ⚠️ 探表回包里的日期格：一个 `datetime` 就能让整份回包丢掉

**症状**（2026-10-16 用户实测）：成本核算页添加系统 / 手工 BOM → 探表，前端连报
```
! 探表失败 260825-BOM OF MBUF_PXHB_V20R03C002_2PCBA01-00805_20240529.xlsx：
  Object of type datetime is not JSON serializable
  File "protocol.py", line 54, in write  →  json.dumps
```
**栈落在协议层**，看起来像「通道坏了」，其实只是某个日期格没转。

**根因**：`_sheet_payload` / `handle_cost_prices` 把 `raw_rows` 直接回传，而
`raw_rows` 是 openpyxl 的**原始**单元格值 —— 日期格是 `datetime.datetime`，
不是 JSON 原生类型。上面那份文件的「修订记录」sheet 里有
`2023-03-23 00:00` / `2024-05-29 00:00` 两个格，落在探表的前 25 行内。

> 顺带排除一个误判：这份 `BOM OF ...` **不是** ERP 系统 BOM，是人工整理表
> （sheet 名 = 图号，第 1 行就是 `物料编号 / 品名 / …`），所以探表判成
> `bom_type=manual` 是**对的** —— 第 38 行没有「子项类型」，不满足 system 判据。

**为什么只有成本页炸**：二供（`handlers_second._jsonable`）和 RD 预览
（`handlers_rd` 里显式 `strftime`）**各自记得转**，成本页这两处出口漏了。
「每个 handler 各自记得转」本身就是个易漏的设计，所以这次修在两层：

| 层 | 做法 | 职责 |
|---|---|---|
| 业务出口 | `protocol.jsonable(v)` | 定**显示口径**（日期 `YYYY-MM-DD`，纯日期不带 `00:00:00`） |
| 协议层 | `Emitter.write` 挂 `default=json_default` | **不许因为一个值的类型把整条通道打断**，宁可退化成字符串 |

只有第二层没有第一层，值就变成「一串不可预期的 `str()`」；只有第一层没有第二层，
下次谁再漏一处出口，用户看到的还是「探表失败」。**两层都要。**

顺带把二供那份本地 `_jsonable` 并到 `protocol.jsonable`（单一实现，
`handlers_second` 里留个别名，调用点不动）—— 两份口径漂移只是时间问题。

NaN / ±Inf 一并处理：`json.dumps` 会吐 `NaN` 字面量，那不是合法 JSON，
Rust 侧 serde_json 直接解析失败 —— 所以 `jsonable` 把它们转成字符串。

**回归见 `verify_inspect_json.py`**（12 / 0）。这个用例的设计有个坑值得记：

> ★ 断言**不能**对着 `handle_cost_inspect` 的返回值做 —— 修复后业务出口已经转过，
> 裸 `json.dumps` 必然成功，用例就变成**假绿**了。要绕过出口、
> 取 `_inspect_sheets` 的**原始** `raw_rows` 去断言「修复前那条路径必须抛 TypeError」。
> 用例里同时含**合成样本**（自带日期列，任何机器上都能跑）与**本机真实样本**
> （存在才跑）。合成样本覆盖不到 bug 时，脚本自己会报「用例无效」。

## ⚠️ 界面「看着像坏了」：先查渲染时序，别怀疑数据

**症状**（成本页卡 3「订单价格参考库矩阵」，2026-10-16 用户报「这几个为什么是 undefined」）：

- 「识别料号列 / 识别价格列」两列全显示 `-`；
- 「料号列 / 价格列」下拉只剩「（未指定）」；
- 「工作表」显示「（无工作表）」；
- 折叠标题渲染成 **`U8订单价格.xlsx · undefined`**。

**根因**：不是探表坏，是**探完了没重绘**。

```js
// 改之前（错）
renderDbs();                                        // ① 先画一次（此时 cols/rows/sheet 都还是空）
for (const d of st.dbs) if (!d.loaded) await inspectDb(d);
saveSettings();                                     // ② 探完了 —— 但没有第二次 renderDbs()
```

`inspectDb` 只在**成功时**才给 `d.sheet` / `d.cols` 赋值，所以 ① 那次渲染必然把它们画成空；
而 `renderDbDetail` 里 `· ${d.sheet}` 是**裸模板拼接**（没走 `esc`），空就成了字面量 `undefined`。

**为什么难发现**：点一下表格行（`renderDbs()`）、切一次工作表（`renderDbs()`）、
或者重开程序走「载入配置」那条路径 —— **全都会自动刷新**，界面立刻正常。
所以它只在「刚点完『+ 添加参考库』」这一个瞬间可见，截图和日志都容易看漏。

**对照**：二供页同样的结构是**对的**（`page_second.js` 里 `await inspectDb` 之后有一行 `renderDbs()`）。
成本页当时漏了这一行 —— 同一个模式在两个页面各写一遍，就是这么漏的。

**修法（三处一起改，缺一不可）**：

1. `addDbs` 改成**逐个探完立刻重绘**（不是等三个都探完）—— 长耗时的表能让用户先看到第一份；
2. `inspectDb` 失败写进 `d.err`，表格行显示红字「读取失败」+ `title` 带原因，详情区显示错误正文。
   **失败必须落在行上**，不能只写日志（同 `inspectFile` 的教训）；
3. `renderDbDetail` 里 `d.sheet` 加兜底（`|| "（工作表未探明）"`），未探完时标题写「探表中…」
   —— **永不把 `undefined` 渲染出去**。

⚠️ 顺带一个 CSS 陷阱：`.cnt.bad`（红字状态）原来只定义在 `.file-list .fi` 作用域下，
参考库表格里用同款 class **不会生效**（退成默认色、看着像没加样式）。现在补了一条全局 `.cnt / .cnt.bad`。

⚠️ 另外这条也值得记：这三个库（13 MB / 2.2 MB / 8.5 MB）探一遍要 **25 s / 5 s / 10 s**。
慢的原因是 `_inspect_sheets` 走**非只读**加载 —— ERP 导出的表 dimension 元数据是坏的，
只读模式会读成 1×1 空表，列识别全落空。这是刻意的取舍（见 `handlers_cost._inspect_sheets` 的注释），
不是 bug；但对用户就是「点了添加，几十秒没反应」，所以第 1 条修复（逐个刷）也是体感优化。

### 顺带：入口校验要给**人话**，别把 openpyxl 的英文异常丢出去

`protocol.ensure_workbook(path)` 是三处探表入口（`cost_inspect` / `cost_prices` /
`second_inspect`）共用的校验。不做这层的时候：

- 选到 `.csv` / `.xls` → openpyxl 抛
  `InvalidFileException: openpyxl does not support  file format, please check ...`
  （注意中间那个**双空格** —— 扩展名解析成空串了，所以连文件名都没带出来），
  用户在界面上看到的就是这一串看不懂的英文；
- 更糟的是文件选择对话框**曾经**把 `xls` / `csv` 列成推荐格式
  （`add_filter("Excel / CSV", &["xlsx","xls","xlsm","csv"])`），等于主动引导用户去踩。

现在：对话框只列 `xlsx / xlsm`（保留「所有文件」兜底），入口统一给中文提示
（「读不了 .xls（Excel 97-2003 老格式）：xxx，请在 Excel 里另存为 .xlsx 之后再选」）。

## ⚠️ 布局坑：`flex: 1 1 auto` 会把页面压扁且滚不动

**症状**：二供识别页比成本核算页多一张卡，结果**底部「运行日志 / 结果预览」被裁掉**，
右侧也没有滚动条 —— 看起来像「日志区丢了」。

**原因**：`main` 是滚动容器，`.page` 是它唯一的 flex item，写的是 `flex: 1 1 auto`。
`flex-shrink: 1` 允许它在内容超出时**被压扁到容器高度** —— 于是内容溢出 `.page`
的盒子，而 `main` 又因为 `.page` 的盒子没变高，**不产生滚动条**。

**修法**：`.page { flex: 1 0 auto }`（`flex-shrink: 0`）。

| 场景 | `1 1 auto` | `1 0 auto` |
|---|---|---|
| 内容比一屏矮 | grow 撑满，日志/预览吃掉余量 ✓ | 同左 ✓ |
| 内容比一屏高 | 被压扁 → 内容裁掉、且**滚不动** ✗ | 保持内容高度 → `main` 正常出滚动条 ✓ |

> 顺便：卡 4/5 是**上下排**的（`.log-preview`），**顺序为「结果预览在上、运行日志在下」**。
> 曾经用 `grid-template-columns: 1fr 1.2fr` 左右并排，960px 窗口下每栏只剩 ~430px ——
> 日志是等宽文本、预览是宽表格，**两边都不够用**（日志内容被截断、预览只剩一排页签）。
> 现在一列到底：预览 `min-height: 165px`（吃掉余量），日志固定 140px（约 9 行）。
> 卡片编号随之改为 **4 = 结果预览 / 5 = 运行日志**。

## ⚠️ 阶段 3 期间踩出来的三个「假证据」坑

都是「测试脚本骗人」这一类，写下来免得重犯。

### 1. 比对函数的返回值被用反了 —— 差点拿到一个假结论

`diff_sheets()` 返回的是 `(has_diff, diffs)`（**是否有差异**），调用处却写成
`same, diffs = ...; if same: 打印「逐格一致」`。结果是：**0 条差异时反而打「✗ 有差异」**，
而有差异时打「✓ 一致」。当时记录下来的「6/6 逐格一致」完全是反的。

修法：变量改名成 `has_diff`，调用处一律 `if not has_diff`；并且给比对函数自己加了
`selfcheck()`（同一份互比 → 无差异；改一格值 / 改一格填充 / 加一张 sheet → 必须检出）。
**测差异的函数自己先要有测试**，否则「全绿」可能只是它什么都没看。

### 2. 基准选错了 —— 历史成品是**更早的代码版本**跑出来的

`D:\工作\成本核算-脚本版\核算后数据\` 那 34 份成品一度被当基准。写完
`diag_cost_baseline.py` 做三方对照才发现：

| 对照 | 结果 | 含义 |
|---|---|---|
| 引擎产物 E vs 源码直调 P | **一致** | 引擎忠实复现 `account_v2.9.3.py` ✓ |
| 源码直调 P vs 历史成品 R | **不一致** | R 的表头是「标准用量 / 生效日期」，而 v2.9.3 是「实际用量 / 采购时间 / 币种 / 品类」 |

→ R 是更早的代码版本的结果，**不是「这份源码的结果」**，不能当标准。
基准已改为 **P（源码直调）**，并铺成「每份样本 × 4 组处理选项」的矩阵；
历史成品只在末尾打一行「跨版本参考」，不计入成败。

### 3. 引擎的 stderr 没人读 → 写满 64KB 管道假死

四个 Python 验证脚本都是 `stderr=subprocess.PIPE` 却从不读。而引擎把**业务 print
全部重定向到 stderr**，日志一多（`keep_lowest` 那组明显更多）就填满管道，
引擎阻塞在 `write` 上 → 表现为「跑到某一组选项就卡死」。

Rust 侧一开始就是对的：`engine.rs` 用独立线程读 stderr 落 `engine.log`
（该文件顶部注释第 3 条就写着「stderr 必须持续读」）。所以**生产无隐患**，
是测试脚手架漏抄了这一点。四个脚本现已统一补上排水线程。

## ★ 「一比一复刻」怎么证明：业务源码逐字节比对

本线**不重写业务逻辑**，引擎运行时加载的就是 `工具源码/*.py` 这三个文件本身
（`engine/loader.py` 把它们映射成 `wb_cost` / `wb_second` / `wb_rd_po` 三个模块名，
用 `importlib` 从磁盘 exec）。所以「有没有改功能」可以直接用 md5 查：

| 业务源码 | 与 Python 线原版的关系 | 证据 |
|---|---|---|
| `account_v2.9.3.py`（成本核算） | 相对 v2.9.2 **只改 USD 系数**（1.3 → 1.13），其余逐字节一致 | md5 `d3d23adc91dfacc284d856f8f2a1f306`（与 `pythonProject1\account_v2.9.3.py` 相同） |
| `BOM二供识别工具.py`（二供识别） | **从未被改过** | md5 `bd81519f14eb5ce9c61c3c0078be6382`，v2.3.5→v2.3.8 五版同值 |
| `everyweek_RD_PO.py`（订单清洗） | 只多 **21 行**，全是 v2.3.7 那两项追加 | 见下 |

> **`account_v2.9.3.py` 那次「唯一差异」是怎么回事**：v2.9.2 的 USD 含税系数写成 `1.3`，
> 而增值税税率是 13%，正确系数应为 `1.13`（1.3 是笔误，会把 USD 行多算 15%）。
> 改动就是 `USD_TAX_FACTOR = 1.3` → `1.13`，外加把注释/界面提示里的 `×1.3` 同步成 `×1.13`、
> 把「×13/10 最多多 1 位小数」的论证改成「×113/100 最多多 2 位小数」（所以修约位数
> 从「原位数+1」改成「原位数+2」，仍是**无损**的）。**算法、取价、比价、出表逻辑一行没动。**
> 复验：`python _spike/verify_usd_113.py`
> —— 真实样本里两行 USD 实测 `0.2042→0.230746`、`41.23499→46.5955387`，
> 85 个 CNY 行单价一个没动。`pythonProject1\account_v2.9.3.py` 同步改成同一份。

`everyweek_RD_PO.py` 的差异只有两处，都是 **Python 线 v2.3.7 自己加的**（不是移植时改的）：

1. `clean_table()` 末尾补一列**空白**「交期」（`if "交期" not in df.columns`）；
2. `format_worksheet()` 的边框色 `D1D5DB` → `border_color = "FF000000"`（黑框）。

复现命令：

```bash
cd D:/calculator_python
md5sum 研发工具箱/v2.3.8/工具源码/*.py pythonProject1/account_v2.9.3.py
diff -u pythonProject1/everyweek_RD_PO.py 研发工具箱/v2.3.8/工具源码/everyweek_RD_PO.py
```

> **界面这一侧**（`ui/*.js` / `index.html` / `app.css`）是重写的 —— 那是「外观更进一步」的部分，
> 它只负责调协议、渲染结果；任何会改变**结果数据**的规则都不在这里，全部在原版源码里。

## v2.3.7 功能对照表（还原清单）

Python 线 `研发工具箱v2.3.7.py` 的 `TOOLS`（L242-306）是本线「功能不许丢」的**权威清单**。
逐项对账如下 —— 状态列里「✅」= 本线可跑且验证过，「—」= 本线刻意不做（安全隔离）。

### 工具箱外壳

Python 线的外壳有 **5 个导航位**（总览/首页 · 工具×3 · 系统/设置），本线已全部对齐：

| v2.3.7 的能力 | v2.3.8 的对应 | 状态 |
|---|---|---|
| 顶部导航 5 个标签（首页 / 三个工具 / 设置） | `.titlebar` 里 5 个 `.nav-item` + `.nav-sep` 分隔 | ✅ |
| **首页**：三张工具卡（图标块 + 名称 + 一句话），点击进入 | `#page-home` 的 `.home-card`（图标与侧栏同源克隆） | ✅ |
| 首页「找不到源码」告警条 + 「去设置」 | `#home-alert`（引擎没起来时出现，按钮跳设置页） | ✅ |
| 底部「源码 3 / 3 就绪」状态 | 侧栏底部 `.side-state` 里随状态更新的 `#side-state` + `.dot-ok` | ✅ |
| 工具强调色 `#2563EB` / `#0E9F6E` / `#D97706` | `showPage` 写 `--accent`，驱动**卡片编号徽标**（首页三张卡的顶边色由 CSS 各自指定） | ✅ |
| **设置 · 主题**（标准白 / 护眼米 / 工作台蓝 + 缩略图预览） | 设置页 `.theme-cell` → `html[data-theme]`，整份变量覆盖 | ✅ |
| **设置 · 源码状态**（每个工具一行 ✓ / 路径） | 设置页引擎 pill（引擎状态 + 三份源码文件名） | ✅ |
| **设置 · 重新扫描 / 重新加载** | 引擎 `reload` 指令：清 3 个业务模块缓存，下次调用重读磁盘 | ✅ |
| **设置 · 打开配置目录** | `cmd_app_info.config_dir` + `cmd_open_folder` | ✅ |
| 窗口尺寸与位置记忆（`toolbox_config.json: window_geometry`） | `src-tauri/src/winstate.rs` → `window.json` | ✅ |
| 状态栏 / 版本号 | 侧栏品牌区的版本徽标 + `.statusbar` | ✅ |
| （Python 线）工具栏「重新加载」 | 设置页「重新加载源码」（统一放一处，不必每页一个按钮） | ✅ |
| 设置 · 优先读取外部脚本（内联 vs 外部两套源） | — | 本线业务源码只有一份（`工具源码/*.py`），没有「内联 / 外部」之分 |
| 设置 · 生成打包配置 | — | 打包流程本身就是脚本（`engine/build_engine.py` + `tauri build --bundles nsis`） |
| （Python 线）工具栏「独立窗口」按钮 | — | 本线**全程是独立进程**（壳 + 引擎 sidecar），不存在内嵌 exec 那种双模式 |
| （Python 线）工具栏 `_tool_pill`（内联 / 外部标记） | — | 同上，没有两套源可标 |
| 内嵌 `_EMBED_SRC['bom'/'cost'/'po']` 源码字典 | — | 本线业务源码是 `工具源码/*.py` 单一真源 |

### 工具 1 · BOM 二供识别（`bom` / `BOM二供识别工具.py` / `entry=App`）

原版的四张卡（`BOM二供识别工具.py` 的 `App._build()` L2102-2316）逐块对账：

| 原版卡片 / 控件 | v2.3.8 的对应 | 状态 |
|---|---|---|
| **卡1** 待识别 BOM：浏览文件 / 添加目录 / 清空 + 文件清单 | 卡 1 三个按钮 + `.file-list` | ✅ |
| **卡2** 采购订单数据库：+ 添加订单表 / 添加目录 / 删除 / ▲ 优先 / ▼ 下移 | 卡 2 五个按钮 | ✅ |
| 订单库表格（文件名 / 料号列 / 供应商列 / 下单日期列 / 所在路径） | `#sec-dbs` | ✅ |
| 选中行 · 列映射微调（料号列 / 供应商列 / 日期列 三下拉） | `#sec-c-code/sup/date` | ✅ |
| 订单表样本数据透视 | `<details id="sec-sample-box">` | ✅ |
| **卡3** 输出设置：输出目录（更改文件夹 / 打开）+「加 _二供拆分 后缀」勾选 | 卡 3 + `#sec-suffix` | ✅ |
| **卡4** 运行日志 | 卡 4 左栏 `#sec-log`（白底等宽） | ✅ |
| 底部 dock：标记图例 / 进度条 / 百分比 / 开始识别二供 | 吸底运行条 `#second-runbar` + `#sec-legend` | ✅ |
| BOM + 最新采购订单 → 输出「硬件 / 非硬件 / 总览」三张 sheet | `second_clean`（**引擎产物 == 源码直调 `run_task`，逐格一致**） | ✅ |
| 硬件 = PCBA 子树，供应商按最近下单倒序回溯；判定「否」的行整行标黄 | 同源码；预览还原 `#FFF3CD` 底色 | ✅ |
| 非硬件保留「是否有二供 / 备注 / 供应商1 / 供应商2」四列 | 同源码（结论看这两列，不着色） | ✅ |
| 把 Excel / 文件夹**拖进卡片**（原版自写 WNDPROC 子类化，因 windnd 在 64 位下有闪退史） | `ui/app.js` 的 `initDrop()` —— 三页共用，按落点 `[data-drop]` 分流 | ✅ |
| 设置持久化（`second_source_config.json`） | 同名文件 + 老配置迁移（旧版 `only_target` 已废弃，不迁移） | ✅ |
| 资产：`part_prefixes.json` / `remark_rules.json` / `remark_library.json` / `remark_rule_tables.json` | — | 这 4 个文件全盘不存在，业务源码本来就走 `BUILTIN_*` 常量，行为一致 |

### 工具 2 · BOM 成本核算（`cost` / `account_v2.9.3.py` / `entry=ModernCostCleanerApp`）

GUI 的四张卡（`account_v2.9.3.py` L3494-3872）逐块对账：

| 原版卡片 / 控件 | v2.3.8 的对应 | 状态 |
|---|---|---|
| **卡1** 待核算 BOM 任务中心：多选文件、选文件夹（递归）、清空 | 卡 1 三个按钮 → `cost_list_excel` | ✅ |
| 文件清单 + 当前文件 Combobox | `.file-list` + `#cost-file-sel` | ✅ |
| 逐 sheet 勾选（系统 / 手工）+ 全选 / 清空 | `.chips .chip` + `#cost-sheets-all/none` | ✅ |
| 列映射只读显示（料号列 / 单价列 / 金额列） | `#cost-map-code/price/amount` | ✅ |
| 手工 BOM 识别预览（料号/单价/金额下拉 + 样本表） | `<details id="cost-manual">` + 三个下拉 | ✅ |
| **卡2** 输出保存位置与汇率看板：输出目录（更改 / 打开） | 卡 2 输入框 + 更改 / 打开 | ✅ |
| 美元汇率（USD/CNY） | `#cost-usd`（默认 7.20） | ✅ |
| 处理选项：保留所有含税单价 / 按最低价核算 / 核算总览 + 口径提示 | `#cost-keep-all/low/summary` + `#cost-opt-hint` | ✅ |
| **输出品类列**（★ 10-20 新增，默认**不输出**）：引擎在核算完成后把源脚本自动新建的「品类」列摘掉，源算法不动 | `#cost-category` → `cost_clean{output_category}` → `handlers_cost._drop_category_col` | ✅ 默认无「品类」列；勾上则 13 列原样（`verify_category_toggle.py` 双向断言） |
| **文件对话框起始目录按用途隔离**（★ 10-21）：选 BOM / 价格库 / 输出目录各记各的，选完输出目录不会再把下次选文件带到输出目录 | `ui/app.js` 的 `PickDir`（localStorage，完整路径）+ `cmd_pick_input_files` / `cmd_pick_dir` 的 `startDir` + Rust 的 `start_dir_of()`（文件取 parent） | ✅ 三页 12 个选择入口全覆盖 |
| **卡3** 订单价格参考库矩阵：添加 / 删除 / 优先 / 下移 | 卡 3 四个按钮 | ✅ |
| 库表格（参考库文件名 / 识别料号列 / 识别价格列 / 本地路径） | `#cost-db-table` | ✅ |
| 选中库的列映射微调 + 工作表切换 | `#cost-db-sheet/code/price` | ✅ |
| 表格样本数据透视 | `<details id="cost-db-sample-box">` | ✅ |
| 把 Excel / 文件夹**拖进卡片**（原版用 tkinterdnd2） | `ui/app.js` 的 `initDrop()`（三页共用，按 `[data-drop]` 分流） | ✅ |
| 导入旧配置（`cleaner_config.json`） | `#cost-db-import` → `cost_settings{action:import}` | ✅ |
| **卡4** 运行日志 | 卡 4 左栏 `#cost-log`（白底等宽） | ✅ |
| 结果预览（含黄 / 橙 / 蓝底色还原 + 图例） | 卡 4 右栏 + `#cost-legend` | ✅ |
| 底部 dock：进度条 / 百分比 / 开始核算 / 取消 / 打开输出目录 | 吸底运行条 `#cost-runbar` | ✅ |
| 设置持久化（`cleaner_config.json`） | `toolbox_cost.json` + 老配置迁移 | ✅ |
| 资产：`calculator_hd.png` 等图标、LOGO | — | 界面已改版，不再引用 |

### 工具 3 · 研发订单清洗（`po` / `everyweek_RD_PO.py` / `kind=custom`）

| 能力 | 状态 |
|---|---|
| **源文件可多选**（原版 `filedialog.askopenfilenames`，标题写着「可按住 Ctrl/Shift 多选」） | ✅ `cmd_pick_input_files` + 已选清单 `#rd-src-list`（可单条移除 / 清空 / 拖入多份） |
| **添加目录**（该目录下所有 Excel 都会被加入） | ✅ `rd_list_excel`（**不递归**、只认 xlsx/xls、跳过 `~$`，同原版 `po_add_dir`） |
| **按供应商拆分导出**（★ v2.3.1 起的卡 3「账套按序合并 · 一供一表」） | ✅ `rd_export_supplier` + 供应商多选下拉（**页内展开**、带搜索、全选/清空/确定、默认全选） |
| 一供一表：文件/sheet 名 = `<缩写>研发订单<月.日>`，账套按序拼接、段间空一行 | ✅ 逐行照搬外壳 `export_by_supplier()`；缩写规则含 `supplier_shortnames.json` 覆盖 |
| 清洗结果 / 输出目录记忆（原版 `po_files` / `po_out_dir`） | ✅ `rd_settings` → `rd_source_config.json`（读回时自动剔除已不存在的文件） |
| 按 sheet 名 / 文件名识别表类型（上海 / 仪征 / 仪征委外 / 合肥 / 合肥委外） | ✅ `rd_clean` |
| **取数范围可选**（默认「上周一 ~ 今天」，另给本周一 / 两周前周一 / 滚动 7 天 / 自定义起止） | ✅ ★2026-10-22 加：`date_from`/`date_to` + 引擎侧重绑 `filter_by_date`，**业务源码零改动** |
| 只留研发部门；剔除认证费 / 测试费 / 指定采购员 | ✅ |
| 统一日期格式、调整列顺序、输出五张 sheet（多文件多 sheet 合并） | ✅ |
| 末列空白「交期」+ 全表黑框 | ✅（`patch_rd_export_v237.py` 的成果已并入业务源码） |
| 默认输出目录 `D:\工作\每周研发订单处理\处理后数据` | ✅ `page_rd.js` 的前端默认值 |

> **2026-10-16 补的两处移植漏项**（都是**界面外壳层**的能力，不在 `everyweek_RD_PO.py` 里，
> 所以第一次对账时漏掉了）：
> ① **源文件多选** —— 原版选文件本来就是多选，Tauri 版误用了单选命令 `cmd_pick_input_file`
>    （多选命令 `cmd_pick_input_files` 一直存在、成本页 / 二供页都在用），用户只能一份一份跑。
> ② **按供应商拆分导出 + 添加目录 + 输入记忆** —— 整套都在 Python 线工具箱外壳
>    `研发工具箱v2.3.7.py`（`export_by_supplier()` L5447 一带），已**逐行照搬**进
>    `engine/handlers_rd.py`（只把 `on_log` 回调换成 `ctx.log`）。
>
> 回归：`_spike/verify_rd_multifile.py`（**18 项**，加法断言锁死「合并 = 逐份之和」）+
> `_spike/verify_rd_supplier.py`（**18 项**，一供一表 / 文件名 / 行数 / 空行 / 黑框 / 未清洗拒绝）。

> **2026-10-22 加的「取数范围」**（用户要「起点可选、默认每周一」）：
>
> · 源码里那句是写死的滚动窗口 —— `filter_by_date(df, date_col="业务日期", days=7)`
>   → 「今天-7 ~ 今天」，**起点跟星期几完全无关**。以 10-22（周四）为例，它会取
>   10-15~10-22，而业务上期望的是「上一整周」。
> · 现在的默认：**上周一 ~ 今天**（周几跑都不漏；周一当天跑正好是上周一~本周一，8 天）。
>   界面下拉另有「本周一 ~ 今天 / 两周前周一 ~ 今天 / 滚动 7 天（= 旧行为）/ 自定义起止」，
>   行尾一句 hint 直接写出**真正会用的那一段**（含首尾天数），不用自己数。
> · ⚠️ **档位不落盘**：每次启动回到默认。刻意如此 —— 存下来容易出现「上次临时改成自定义、
>   这次忘了改回来 → 悄悄少取一周数据」。
> · 实现：`engine/handlers_rd.py` 的 `_resolve_window()` 在业务模块加载后**重绑**
>   `m.filter_by_date`（`clean_table` 是按模块全局名调用的，重绑即生效），
>   所以 `everyweek_RD_PO.py` **一个字节没改**（md5 `ebad0086c51d108dec94bc08fc3f5e5c`，
>   与 v2.3.7 完全相同）。若哪天源码里这个函数被改名/删掉，引擎会报错而不是静默按旧口径跑。
> · 回归：`_spike/verify_rd_window.py`（6 个档位逐档比行集合 + 默认兜底 + 起止填反拦截，
>   源表里故意放了 `2026-10-12` 与 `2026.10.12` 两行，顺带验点分隔日期写法）。


### 阶段 1 的实际产出

- `rd_clean`：多文件 / 多 sheet 清洗合并，按 `match_table_type` 自动识别
  （上海 / 仪征 / 仪征委外 / 合肥 / 合肥委外），输出末列空白「交期」+ 全表黑框。
- **导出后回读自检**（引擎内建，结果回传前端展示）：
  ① 末列必须是「交期」；② 交期列必须全空；③ 边框回读必须是 `FF000000`。
- `rd_preview`：预览**读的是导出的那个文件**，杜绝「预览好看、导出不一样」。
- 进程回收：关 stdin → 引擎 EOF 自退；Rust 侧 `RunEvent::Exit` 再兜一次。

## ⚠️ 口径约定（别踩）

- **USD 折算两条线不能合并**：BOM 表「币种=USD」的行数值本就是人民币，**只 ×1.13**（13% 增值税）；
  价格参考库里带 `USD`/`$` 的价是美元原价，**×汇率 ×1.13**。
  ⚠️ 系数曾误写为 `1.3`（多算 15%），v2.9.3 已改为 `1.13`；验证 `_spike/verify_usd_113.py`。
- **导出表末列「交期」留空是刻意的**（表内「要求交货日期」≠ 供应商实际交期）。
- **研发订单清洗的取数窗口默认「上周一 ~ 今天」**（源码里写死的是 `today-7 ~ today`）；
  要改窗口就传 `date_from` / `date_to`，**不改业务源码** —— 引擎侧重绑 `filter_by_date`。
- **openpyxl 边框色必须 8 位 ARGB**（`FF000000`），写 6 位会被补成 `00000000`（全透明）。
- **读表用 `skiprows=1`**，对应 ERP 版式「第 1 行标题 + 第 2 行列名」。源表版式不对会
  导致 `clean_table` 里所有按列名判断的分支**全部静默落空** —— 文件照样出、自检照样过，
  但清洗没执行。`_spike/run_spike.py` 有专门的表头硬断言防这个坑。
- `工具源码/` 是业务逻辑**快照**；Python 线改动后要同步过来。
- 自定义命令必须在 `src-tauri/permissions/app.toml` 里登记，否则前端调不动。
