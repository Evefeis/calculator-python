# _git-hooks —— 跟着仓库走的 Git 钩子

Git 默认的 `.git/hooks/` **不进版本库**，换台电脑 clone 下来就没了。
所以这里把钩子放在仓库里，再用 `core.hooksPath` 指过来 —— 钩子也受版本管理、也能 diff。

## 当前钩子

| 钩子 | 做什么 |
|---|---|
| `post-commit` | **提交后自动推送到 GitHub**（`git push origin HEAD:<当前分支> --follow-tags`） |

## 启用（每台电脑做一次）

```bash
cd /d/calculator_python
git config core.hooksPath _git-hooks
```

验证是否生效：

```bash
git config core.hooksPath        # 应输出 _git-hooks
```

## 关掉 / 临时跳过

```bash
git config --unset core.hooksPath        # 彻底关掉

NO_AUTO_PUSH=1 git commit -m "先不推"      # 只跳过这一次
```

## 推送失败怎么办

钩子**不会阻断提交** —— 提交一定成功，推送失败只写日志：

```bash
cat .git/auto_push.log      # 看最近 200 行
```

手动补推：

```bash
git push origin main --follow-tags
```

常见原因：断网；远程有新提交（被人推过）；SSH 密钥失效。

## 注意

* `post-commit` 必须保持 **LF** 换行，且要有可执行位：
  ```bash
  chmod +x _git-hooks/post-commit
  ```
  Windows 上 Git 用 `sh.exe` 跑钩子，可执行位一般不影响；但换行必须是 LF。
* 钩子里的 `GIT_SSH_COMMAND` 已设 `ConnectTimeout=15`，避免网络卡住时把 `git commit` 一起拖死。
