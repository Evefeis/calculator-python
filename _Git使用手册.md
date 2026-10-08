# Git 使用手册

> 建立时间：2026-10-08
> 仓库位置：`D:\calculator_python\.git`
> 首次提交：`6399216`（462 个文件，源码 24.2 MB，仓库实际 7.8 MB）

---

## 一、这次做了什么

把四条源码线统一纳入 Git 管理，替代原来的「account_v1.1.5.py 改坏了就再复制一份」的做法。

| 目录 | 是什么 | 版本线 |
|---|---|---|
| `pythonProject1/` | 源码主战场 | account_v1.1.7 / v2.9.1 / v3.1、bom_flatten、overview_eval |
| `BOM成本核算/` | 成本核算归档 | v1.1 ~ v2.9.1（35 个版本文件夹） |
| `研发工具箱/` | 工具箱外壳线 | v1.4 ~ v2.3.6、v3.0 |
| `BOM预处理/` | 手工 BOM 预处理 | v1.0 |

**1.2 GB 的东西被排除在外**（可由打包脚本重新生成，不值得为它们做版本管理）：

| 被排除 | 体积 | 为什么 |
|---|---|---|
| `*.exe` | 758 MB | 跑一次 `build_exe_*.py` 就能重新生成 |
| `build/` | 470 MB | PyInstaller 中间件，100% 可重生成 |
| `.venv/` | 195 MB | 靠 `requirements.txt` 重建 |
| 真实 BOM 报表 `.xlsx` | ~50 MB | 含派能真实含税单价，不入远程库 |
| `*_config.json` | — | 含本机绝对路径，会造成无意义 diff |

**保留在库里的 xlsx** 只有两类：业务口径基准（`品类映射-成本口径.xlsx`，程序的运行前提）和合成测试样本（`synthetic_bom*.xlsx`，非真实数据）。

---

## 二、日常怎么用

在 `D:\calculator_python` 下开终端（或 PyCharm 的 Terminal）：

```bash
git status              # 看哪些文件改了
git add -A              # 暂存全部改动
git commit -m "说明这次改了什么"
git log --oneline       # 看历史
git diff                # 看还没暂存的具体改动
```

### 提交信息怎么写

用中文，说清「改了什么 + 为什么」，别只写「更新」：

```bash
git commit -m "fix(v1.1.7): 修复价税合计公式区间把合计行圈进去导致总计翻倍"
```

### 改坏了要退回去

```bash
# 还没提交，先看看改了啥
git diff

# 改错了，丢弃工作区改动（不可恢复，慎用）
git restore <文件名>

# 已提交，想撤销这次改动
git revert <commit-id>

# 想彻底回到某个历史版本（⚠️ 会丢弃之后的提交，慎用）
git log --oneline          # 找到目标 commit
git reset --hard <commit-id>
```

---

## 三、★ 这个项目特有的注意事项

### 1. 源码必须保持 CRLF

`.gitignore` 之外，已设 `core.autocrlf=false`（**不要改成 true**）。本项目源码约定是 CRLF，Git 不会替你转换。

用工具写文件后如果发现是 LF，提交前要转：
```python
b = open(p,'rb').read().replace(b'\r\n', b'\n').replace(b'\n', b'\r\n')
open(p,'wb').write(b)
```

### 2. 验证脚本里的中间产物会自动被忽略

`out_*/`、`_tmp_*/`、`_run_*/` 这些目录跑测试时会不断生成新文件，已在 `.gitignore` 里，不会污染 `git status`。

**但这也意味着**：如果你想保留某次验证的输出作为证据，要手动 `git add -f <路径>`。

### 3. 别把 `.venv` 提交进去

换电脑时的复现步骤（已在 `requirements.txt` 里写清）：
```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

### 4. exe 需要时怎么找

exe 全部排除在库外，但文件都还在磁盘上（`dist\` 和各版本文件夹里）。确实没了的话，用对应版本的 `build_exe_*.py` 或 `.spec` 重新打包。

---

## 四、推送到远程私有库

远程地址：`git@github.com:Evefeis/calculator-python.git`（仓库 `Evefeis/calculator-python`）

### 为什么走 SSH 而不是 HTTPS

本机到 `github.com` 的 HTTPS 通道被代理拦截，返回 502：

```
fatal: unable to access 'https://github.com/...': CONNECT tunnel failed, response 502
```

已验证 `ssh.github.com:443` 通道**网络可达**，因此改用 SSH。
配置写在 `~/.ssh/config`：把 `github.com` 指向 `ssh.github.com` 的 443 端口，
并指定专用的密钥 `~/.ssh/id_ed25519_github`。

好处是**以后推送再也不用输密码或 token**。

### 日常推送

```bash
cd /d/calculator_python
git add -A
git commit -m "说明这次改了什么"
git push
```

首次推送后 `git push` 即可，不必再带参数。

### 换电脑后如何恢复

1. 装 Git
2. 生成新密钥并贴到 GitHub（Settings → SSH and GPG keys）
3. `git clone git@github.com:Evefeis/calculator-python.git`
4. 重建虚拟环境：`python -m venv .venv` + `pip install -r requirements.txt`

### ⚠️ 关于真实成本数据

`.gitignore` 已把 160 份真实 BOM 报表挡在库外，**推上去的是纯源码**，
不含派能真实的含税单价和成本数据。

但源码内含本机绝对路径（如 `D:\工作\成本核算-脚本版\`）与价格库表结构信息，
**该仓库必须保持 Private，不要转公开**。

但请注意：源码里含有 `D:\工作\成本核算-脚本版\` 等**本机绝对路径**，以及价格库表结构信息。这些推私有库是可控的，**但不要推到公开仓库**。

---

## 四·五、提交后自动上传（已装好）

**以后不用再单独跑推送命令** —— 只要 `git commit` 成功，钩子会自动 `git push`。

| 项 | 说明 |
|---|---|
| 钩子文件 | `_git-hooks/post-commit`（**放在仓库里**，跟着版本管理走） |
| 为什么不用 `.git/hooks/` | 那个目录**不进版本库**，换台电脑 clone 下来就没了 |
| 启用命令 | `git config core.hooksPath _git-hooks`（本机已设，每台电脑做一次） |
| 日志 | `.git/auto_push.log`（只留最近 200 行） |

**两条保险**（避免「自动」变成负担）：

* 推送失败**绝不阻断提交** —— 断网 / SSH 没起来 / 远程有新提交，都只写日志，
  本地提交照样成功，回头 `git push origin main --follow-tags` 补推即可；
* SSH 连接超时压到 15 秒（`GIT_SSH_COMMAND` 里的 `ConnectTimeout=15`），
  避免网络卡住时把 `git commit` 一起拖死。

**临时不想推**：

```bash
NO_AUTO_PUSH=1 git commit -m "先本地提交，等下再推"
```

**不想用它了**：

```bash
git config --unset core.hooksPath     # 恢复默认（.git/hooks/）
```

细节见 `_git-hooks/README.md`。

---

## 五、什么时候该用 Git，什么时候仍用复制副本

之前的工作方式是「复制一份新版本文件」，那个习惯可以保留，但要分清场景：

| 场景 | 做法 |
|---|---|
| 想试个新功能，不确定对不对 | **复制成 vX.Y.Z.py**（保持你的归档习惯） |
| 改错了要退回上一版 | **用 git revert / git restore**，不要复制旧文件回来 |
| 想看这次到底改了什么 | **用 git diff**，比肉眼比两个文件准 |
| 一个功能改了好几轮才定稿 | **用 git commit 记录每次尝试**，回头能看清演进过程 |
| 要给别人看某版代码 | `git log -p` 直接生成改动说明 |

**核心收益**：以后说「v1.1.5 改成 v1.1.6」，能立刻告诉你这两个版本之间具体差在哪几行，而不用肉眼 diff 两个 2000 行的文件。
