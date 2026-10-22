# -*- coding: utf-8 -*-
"""GUI 依赖空壳验证：模拟「冻结后没有 tkinter / PIL」，看三份业务源码还导不导得进。

守的是什么坑（**只有装成 exe 才炸**的那一类）：
    三份业务源码顶层都有 GUI 依赖 ——
        everyweek_RD_PO.py    `import tkinter as tk`（顶层）
        account_v2.9.3.py     `from PIL import Image, ImageTk`（顶层，硬导入）
        BOM二供识别工具.py     `import tkinter as tk`（顶层）
    引擎是无界面进程，打包时 tkinter 被 `--exclude-module` 摘掉省体积
    （PIL **不能摘**，见场景 2），由 `loader._install_gui_stubs()` 顶空壳。
    而所有回归脚本跑的都是**源码模式**（venv 里 tkinter / Pillow 都在），
    所以这类问题**一个都测不出来** —— 实测踩过：三工具里只有成本核算页在 exe 里点不开。

两个场景（都是真实踩过的，别删）：

    场景 1「真 PIL + 无 tkinter」—— 这就是**冻结后的实际形态**（PIL 随包发）。
        必须满足两点：
          · `from PIL import Image, ImageTk` 不炸（ImageTk 由空壳顶上）
          · `PIL.Image.Image` 还是**真类**（openpyxl 要拿它做 isinstance）

    场景 2「PIL 整包都不在」—— 兜底空壳路径（有人改打包参数时才会走到）。
        此时 `PIL.Image.Image` 必须是**类**而不是模块，否则 openpyxl 读带图片/
        图表的 xlsx 会当场 `TypeError: isinstance() arg 2 must be a type...`
        —— 实测踩过：冻结后 cost_inspect 打不开带图表的 BOM。

不需要重新打包 exe，几秒出结论。配套：`verify_install.py` 的 `probe_imports`
用例考的是**真 exe**，两者互补。

用法：
    python verify_stubs.py
"""

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(ROOT, "engine"))

ok_all, bad_all = [], []


def chk(cond, title, detail=""):
    if cond:
        ok_all.append(title)
        print(f"  ✓ {title}")
    else:
        bad_all.append(title)
        print(f"  ✗ {title}" + (f"  —— {detail}" if detail else ""))


class Blocker:
    """按前缀挡住某些顶层包，模拟冻结环境里被 --exclude-module 摘掉的状态。

    注意：只拦 `sys.modules` 里还没有的 —— `_install_tk_stub()` 会先把空壳塞进去，
    之后 `import tkinter` 直接命中 sys.modules，不会走到这里。这正是我们要的。
    """

    def __init__(self, prefixes):
        self.prefixes = tuple(prefixes)

    def find_spec(self, name, path=None, target=None):
        for p in self.prefixes:
            if name == p or name.startswith(p + "."):
                raise ImportError(f"模拟冻结环境：没有 {name}")
        return None


def fresh_import(prefixes):
    """清掉相关缓存 + 装上拦截器，返回一个干净环境里的 loader。"""
    for k in [k for k in list(sys.modules)
              if k == "loader" or k.startswith("loader.")
              or any(k == p or k.startswith(p + ".") for p in prefixes)]:
        del sys.modules[k]
    sys.meta_path.insert(0, Blocker(prefixes))
    import loader
    return loader


def drop_blockers():
    sys.meta_path[:] = [m for m in sys.meta_path if not isinstance(m, Blocker)]


def scenario(name, prefixes, expect_real_image):
    print(f"--- {name} ---")
    loader = fresh_import(prefixes)
    try:
        loader._install_gui_stubs()

        import tkinter                                   # noqa: F401
        from PIL import Image, ImageTk                   # noqa: F401

        chk(getattr(sys.modules.get("tkinter"), "_wb_stub", False),
            "tkinter 已由空壳顶上")
        chk(Image is not None and ImageTk is not None,
            "业务源码那句 `from PIL import Image, ImageTk` 能过")

        # ★ 关键：openpyxl 会 isinstance(obj, PIL.Image.Image)
        cls = getattr(Image, "Image", None)
        chk(isinstance(cls, type),
            "PIL.Image.Image 是**类**（openpyxl 的 isinstance 不会 TypeError）",
            f"拿到的是 {type(cls).__name__}")
        if isinstance(cls, type):
            try:
                isinstance(object(), cls)
            except TypeError as e:
                chk(False, "拿 PIL.Image.Image 做 isinstance 不报错", str(e))

        if expect_real_image:
            chk(not getattr(sys.modules.get("PIL"), "_wb_stub", False),
                "真 PIL 被保留（没被空壳顶掉）")

        for mod, fn in (("account_v2.9.3.py", "process_excel_auto"),
                        ("BOM二供识别工具.py", "run_task"),
                        ("everyweek_RD_PO.py", "clean_table")):
            m = loader.load_module("wb_probe_" + mod, mod)
            chk(hasattr(m, fn), f"{mod} 加载成功且 {fn} 在位")
    finally:
        drop_blockers()
    print()


def main():
    # 场景 1：真 PIL（冻结后的实际形态）+ 无 tkinter
    scenario("场景 1：真 PIL + 无 tkinter（= 冻结后的实际形态）",
             ["tkinter"], expect_real_image=True)

    # 场景 2：PIL 整包也不在（兜底空壳路径）
    scenario("场景 2：PIL 整包不在（兜底空壳路径）",
             ["tkinter", "PIL"], expect_real_image=False)

    print(f"===== 汇总：{len(ok_all)} 通过 / {len(bad_all)} 未通过 =====")
    for b in bad_all:
        print("  未通过：" + b)
    return 1 if bad_all else 0


if __name__ == "__main__":
    sys.exit(main())
