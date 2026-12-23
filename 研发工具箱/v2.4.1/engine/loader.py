# -*- coding: utf-8 -*-
"""按路径加载 `工具源码/` 里的业务模块，取纯函数用。

为什么不直接 import：
    业务源码的文件名带中文（everyweek_RD_PO 例外，但另外两个不是），且不在
    Python 包的搜索路径里。按文件路径加载最稳，也方便 dev / 冻结两种模式统一。

为什么要屏蔽 tkinter：
    `everyweek_RD_PO.py` 顶层写着 `import tkinter as tk`，只为它自己的 GUI 入口。
    引擎是无界面进程，真去加载 tkinter 会连带拖进 tcl/tk 运行时（PyInstaller
    冻结后体积 +10MB 上下，且在无桌面会话下容易出怪问题）。这里预置一个空壳
    模块顶上，业务代码 `import tkinter as tk` 拿到的是空壳 —— 只要它不实例化
    Tk()，纯函数就完全不受影响（已实测：clean_table / format_worksheet 均可
    正常调用）。

为什么要屏蔽 PIL（同样的套路，但这是个**只有装成 exe 才炸**的坑）：
    `account_v2.9.3.py` 顶层写着 `from PIL import Image, ImageTk`，只为它自己的
    窗口图标。打包时 PIL 被 `--exclude-module` 摘掉省体积，于是：
        dev（源码模式，venv 里有 Pillow）→ 一切正常
        装成 exe（没有 PIL）           → 打开成本核算页立刻
                                         `ModuleNotFoundError: No module named 'PIL'`
    实测踩过：三工具里只有成本核算页点不开，看日志才逮到。所以这里一并顶空壳。
"""

import importlib.util
import os
import sys
import types
from pathlib import Path

_TK_SUBMODULES = (
    "tkinter",
    "tkinter.ttk",
    "tkinter.filedialog",
    "tkinter.messagebox",
    "tkinter.scrolledtext",
    "tkinter.colorchooser",
    "tkinter.simpledialog",
    "tkinter.font",
    "tkinter.dnd",
)


def _install_tk_stub():
    """把 tkinter 及其子模块换成空壳，避免 headless 进程加载真 tk。"""
    if "tkinter" in sys.modules and not isinstance(sys.modules["tkinter"], types.ModuleType):
        return
    if getattr(sys.modules.get("tkinter"), "_wb_stub", False):
        return

    stub = types.ModuleType("tkinter")
    stub._wb_stub = True

    class _Any:
        def __init__(self, *a, **kw):
            pass

        def __getattr__(self, name):
            return _Any()

        def __call__(self, *a, **kw):
            return _Any()

    def _missing(name):
        m = types.ModuleType(name)
        m._wb_stub = True
        m.__getattr__ = lambda attr: _Any()  # noqa: B010  (PEP 562，py3.7+)
        return m

    for name in _TK_SUBMODULES:
        sys.modules.setdefault(name, _missing(name))
    sys.modules["tkinter"] = stub

    # ★ `from tkinter import scrolledtext` 这类写法：getattr 失败时会回退到
    #   sys.modules['tkinter.scrolledtext']，但只在部分版本成立。这里给 stub
    #   挂一个 PEP 562 的模块级 __getattr__，任何 `from tkinter import X` 都能兜住。
    stub.__getattr__ = lambda attr: _missing(f"tkinter.{attr}")   # noqa: B010
    stub.__path__ = []          # 让 importlib 认为它是个包，别去磁盘找子模块

    # 业务源码只在类定义/函数体里用到 tk 名字，函数不执行就不会碰。
    # 但类定义阶段可能引用（如 tk.Frame 作基类），给这几个常见名字兜住。
    for nm in ("Tk", "Frame", "Label", "Button", "Entry", "StringVar", "IntVar"):
        setattr(stub, nm, _Any)


# PIL 可能被用到的子模块（业务源码只碰 Image / ImageTk，其余兜个底）
_PIL_SUBMODULES = (
    "PIL",
    "PIL.Image",
    "PIL.ImageTk",
    "PIL.ImageDraw",
    "PIL.ImageFile",
    "PIL.ImageFilter",
    "PIL.ImageFont",
    "PIL.ImageOps",
)


def _stub_any():
    class _Any:
        def __init__(self, *a, **kw):
            pass

        def __getattr__(self, name):
            return self.__class__()

        def __call__(self, *a, **kw):
            return self.__class__()

    return _Any()


def _stub_module(name):
    m = types.ModuleType(name)
    m._wb_stub = True
    m.__getattr__ = lambda attr: _stub_any()       # noqa: B010  (PEP 562)
    return m


def _stub_class(name="Stub"):
    """空壳**类** —— 有些地方（openpyxl）拿它当 isinstance 的第二个参数，
    那时必须是 type，模块或实例都不行。类上取属性也给 _Any 兜住。"""

    class _Meta(type):
        def __getattr__(cls, attr):
            return _stub_any()

    def _init(self, *a, **kw):
        pass

    return _Meta(name, (), {"__init__": _init})


def _install_pil_stub():
    """PIL 相关：**真货能用就用真货**，只把 `ImageTk` 顶掉。

    ⚠️ 这里有两个独立的坑，别混在一起：
      ① 业务源码 `account_v2.9.3.py` 顶层 `from PIL import Image, ImageTk`
         —— 纯 import 问题，缺谁都不行。ImageTk 真依赖 tkinter，而 tkinter
         被 `--exclude-module` 摘掉，所以它是唯一需要空壳的那个。
      ② openpyxl 读**带图片/图表**的 xlsx 时会 `isinstance(obj, PILImage.Image)`
         —— `PIL.Image.Image` 本来是**类**，用空壳模块顶它会当场
         `TypeError: isinstance() arg 2 must be a type, a tuple of types, or a union`。
         实测踩过：冻结后 `cost_inspect` 打不开带图表的 BOM。
         所以 PIL 本体**随包发**（见 build_engine.py 的 hidden-import 说明），
         只有整包真的没有 PIL 时（有人改了打包参数）才走全空壳兜底 ——
         那种情况下也得把 `PIL.Image.Image` 造成类。
    """
    import PIL                    # noqa: F401  （没装的话直接进 except）

    # ① ImageTk：能导就万事大吉，导不了（tkinter 被排除）才顶空壳
    try:
        import PIL.ImageTk        # noqa: F401
        return
    except Exception:
        pass
    stub = _stub_module("PIL.ImageTk")
    setattr(stub, "PhotoImage", _stub_class("PhotoImage"))
    sys.modules["PIL.ImageTk"] = stub
    setattr(PIL, "ImageTk", stub)


def _install_pil_full_stub():
    """PIL 整包都不在时的兜底空壳（正常情况下走不到这里）。

    要点：`PIL.Image.Image` 必须是**类**，否则 openpyxl 的 isinstance 会炸。
    """
    for name in _PIL_SUBMODULES:
        sys.modules.setdefault(name, _stub_module(name))
    pkg = sys.modules["PIL"]
    pkg._wb_stub = True
    pkg.__path__ = []          # 认成包，别再往磁盘上找子模块
    pkg.__getattr__ = lambda attr: sys.modules.setdefault(   # noqa: B010
        f"PIL.{attr}", _stub_module(f"PIL.{attr}"))
    for name in _PIL_SUBMODULES[1:]:
        setattr(pkg, name.split(".", 1)[1], sys.modules[name])
    # PIL.Image.Image 是类，不是模块 —— openpyxl 拿它做 isinstance
    setattr(sys.modules["PIL.Image"], "Image", _stub_class("Image"))
    setattr(sys.modules["PIL.ImageTk"], "PhotoImage", _stub_class("PhotoImage"))


def _install_gui_stubs():
    """业务源码的 GUI 依赖一律顶空壳（引擎是无界面进程，用不到）。

    tkinter 每次都顶（`everyweek_RD_PO.py` / `BOM二供识别工具.py` 顶层 import）；
    PIL 走 `_install_pil_stub()` 的三段式判断。
    """
    _install_tk_stub()
    try:
        import PIL.Image           # noqa: F401
        # 真 PIL 有，但 ImageTk 可能因为 tkinter 被排除而导不进来
        _install_pil_stub()
    except Exception:
        _install_pil_full_stub()


def resource_root() -> Path:
    """返回 `工具源码/` 的父目录。

    dev  ：v2.3.8/          （本文件在 v2.3.8/engine/loader.py）
    冻结 ：sys._MEIPASS/    （PyInstaller 把 工具源码/ 打进来）
    """
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS"))
    return Path(__file__).resolve().parent.parent


def src_dir() -> Path:
    """业务源码目录。冻结后允许被外部目录覆盖（dev 场景：直接挂磁盘源码）。"""
    root = resource_root()
    d = root / "工具源码"
    return d


def base_dir() -> Path:
    """引擎的「程序目录」——配置文件默认落在这里。

    dev  ：v2.3.8/          （与 Python 线把 toolbox_config.json / cleaner_config.json
                             放在程序目录同级的习惯一致）
    冻结 ：engine.exe 所在目录（用户拿到的那一层）
    """
    if getattr(sys, "frozen", False):
        return Path(os.path.dirname(os.path.abspath(sys.executable)))
    return Path(__file__).resolve().parent.parent


_DATA_DIR = None


def data_dir() -> Path:
    """配置**实际**落盘目录：优先程序目录，写不进去才退回 %APPDATA%。

    为什么要这一步：安装包默认装到 `%LOCALAPPDATA%\\<产品名>`（可写），但也可能被
    装进 `Program Files`（普通用户只读）。那种情况下如果还往程序目录写配置，
    保存设置会静默失败。这里**试写一次**来判断（Windows 的 ACL 用 os.access
    判断不准，得真写），失败就退到 `%APPDATA%\\com.pylon.rdtoolbox` —— 与
    Rust 侧窗口记忆 `window.json` 同一个目录。

    结果缓存，只试写一次。
    """
    global _DATA_DIR
    if _DATA_DIR is not None:
        return _DATA_DIR

    cands = [base_dir()]
    appdata = os.environ.get("APPDATA")
    if appdata:
        cands.append(Path(appdata) / "com.pylon.rdtoolbox")

    for d in cands:
        try:
            d.mkdir(parents=True, exist_ok=True)
            probe = d / ".wb_write_probe"
            probe.write_text("1", encoding="utf-8")
            probe.unlink()
            _DATA_DIR = d
            return d
        except Exception:
            continue
    _DATA_DIR = base_dir()
    return _DATA_DIR


def load_module(module_name: str, filename: str):
    """按文件加载 工具源码/<filename>，返回模块对象。

    module_name 只用于 sys.modules 记账，与文件名无关。
    """
    path = src_dir() / filename
    if not path.exists():
        raise FileNotFoundError(f"业务源码不存在：{path}")

    _install_gui_stubs()

    spec = importlib.util.spec_from_file_location(module_name, str(path))
    if spec is None or spec.loader is None:
        raise ImportError(f"无法为 {path} 建立加载器")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = mod
    spec.loader.exec_module(mod)
    return mod


# 引擎加载过的**业务源码**模块名（三个工具各一个）。
# 注意别把 GUI 空壳的名字混进来 —— 那些是引擎自己的运行时依赖。
SOURCE_MODULES = ("wb_cost", "wb_second", "wb_rd_po")


def clear_source_cache():
    """清掉业务源码的模块缓存，下次调用时重新从磁盘加载。

    对应 Python 线的「重新扫描 / 重新加载」：改过 `工具源码/*.py` 之后
    不必重开程序。**只清这三个业务模块** —— tkinter / PIL.ImageTk 空壳
    是引擎给业务源码准备的运行时，清掉会让它们顶层那句 import 当场炸。

    返回清掉的模块个数（供 `reload` 指令回报）。
    """
    n = 0
    for name in SOURCE_MODULES:
        if name in sys.modules:
            del sys.modules[name]
            n += 1
    return n
