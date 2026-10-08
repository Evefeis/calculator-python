# calculator-python

派能科技 BOM 成本核算工具集 —— 源码版本库。

> 本仓库只收录**源码与配置**，不含打包产物（exe）与真实 BOM 成本报表，详见下方「仓库范围」。

---

## 快速开始

### 环境准备

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

依赖：`openpyxl 3.1.5`、`Pillow 12.3.0`、`tkinterdnd2`（拖放）、`reportlab`（导出 PDF，可选）。

### 日常提交

**最省事**：双击 `_提交并推送.bat`，按提示输入提交说明即可。

或命令行：

```bash
git add -A
git commit -m "fix(v1.1.7): 说明这次改了什么"
git push
```

详细说明见 [`_Git使用手册.md`](_Git使用手册.md)。

---

## 目录结构

| 目录 | 内容 | 当前版本 |
|---|---|---|
| `pythonProject1/` | **源码主战场**：成本核算核心、工具箱主程序、BOM 预处理 | v2.9.1 / v3.1 |
| `BOM成本核算/` | 成本核算归档线，每版一个文件夹 | v1.1 ~ v2.9.1 |
| `研发工具箱/` | 工具箱外壳线 | v1.4 ~ v2.3.6、v3.0 |
| `BOM预处理/` | 手工 BOM 预处理 | v1.0 |

### 主程序

| 文件 | 用途 |
|---|---|
| `pythonProject1/account_v2.9.1.py` | 成本核算主程序（最新稳定版） |
| `pythonProject1/bom_flatten_v1.0.py` | 手工 BOM 预处理 |
| `pythonProject1/研发工具箱v1_5.py` | 研发工具箱 |

### 归档命名

版本按 `vX.Y.Z` 递增。**新 .py 与旧版同放** `pythonProject1/`，过程文件放对应 `BOM成本核算/vX.Y.Z/`。

---

## 仓库范围

总计 1.5 GB 的工作目录中，**仅 7.9 MB 入库**。未收录内容及原因：

| 未收录 | 体积 | 原因 |
|---|---|---|
| `*.exe` | 758 MB | 由 `build_exe_*.py` / `.spec` 重新生成 |
| `build/` | 470 MB | PyInstaller 中间件，100% 可重生成 |
| `.venv/` | 195 MB | 由 `requirements.txt` 重建 |
| 真实 BOM 报表 `.xlsx` | ~50 MB | **含派能真实含税单价，不外传** |
| `*_config.json` | — | 含本机绝对路径，会造成无意义 diff |
| `out_*/`、`_tmp_*/`、`_run_*/` | — | 验证过程可再生产物 |

**入库的 xlsx 仅 8 个**：3 个业务口径基准文件（`BOM成本核算/v1.1.7/品类映射-成本口径.xlsx` 等，程序运行前提）+ 5 个合成测试样本（`BOM预处理/v1.0/synthetic_bom*.xlsx`）。

---

## ⚠️ 注意事项

### 1. 本仓库必须保持 Private

源码内含本机绝对路径（如 `D:\工作\成本核算-脚本版\`）与价格库表结构信息。
**不要转为公开仓库。**

### 2. 源码保持 CRLF

已设 `core.autocrlf=false`，**不要改成 true**。
用工具写文件后若发现是 LF，提交前需转换：

```python
b = open(p, 'rb').read().replace(b'\r\n', b'\n').replace(b'\n', b'\r\n')
open(p, 'wb').write(b)
```

`.bat` 文件同样必须是 CRLF，否则 cmd 会错位读行。

### 3. SSH 推送

远程走 SSH over 443（`ssh.github.com:443`）——本机到 `github.com` 的 HTTPS 通道被代理拦截（502）。
配置见 `~/.ssh/config`，密钥 `~/.ssh/id_ed25519_github`。**该密钥不可删除。**

换电脑：`git clone git@github.com:Evefeis/calculator-python.git`，再重建 `.venv`。

### 4. 复制版本 vs Git 提交

| 场景 | 做法 |
|---|---|
| 试新功能，不确定对不对 | 复制成 `vX.Y.Z.py` |
| 改错了要退回上一版 | `git revert` / `git restore`，不要复制旧文件回来 |
| 想看这次改了什么 | `git diff` |
| 一个功能改了好几轮才定稿 | 每次尝试都 `git commit`，保留演进过程 |

---

## 相关文档

- [`_Git使用手册.md`](_Git使用手册.md) —— Git 操作详解与远程配置
- `BOM成本核算/_产品文档/` —— 产品说明
- `研发工具箱/_索引.md` —— 工具箱版本索引与 exe 清单
