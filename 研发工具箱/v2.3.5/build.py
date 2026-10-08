# -*- coding: utf-8 -*-
"""
研发工具箱 · 一键打包脚本（v2）
================================================================
放在 研发工具箱v3.0.py 同一目录，双击运行即可。

修复记录：
  · v2：subprocess 显式 encoding='utf-8' + errors='replace' —— 解决 Windows
        GBK 环境下主程序打印 UTF-8 中文时 _readerthread 崩溃、r.stdout 变 None 的问题。
  · v2：给子进程设 RD_TOOLBOX_NO_DIALOG=1 —— 保证 --make-spec / --prepare
        这类入口绝不弹模态框阻塞打包流程。
  · v2：语法检查/spec 生成的输出全部**透传**（不再 capture），编码问题从根上绕开。
"""

import os
import shutil
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))

# -------------------- 可调参数 --------------------
APP_NAME_HINT = '研发工具箱'
MAIN_CANDIDATES = [
    '研发工具箱v3.0.py',
    '研发工具箱v3.1.py',
    '研发工具箱v3.py',
    '研发工具箱v2.3.py',
    '研发工具箱v2.2.py',
    '研发工具箱v2.1.py',
    '研发工具箱.py',
]
REQUIRED_MODS = [
    ('PyInstaller', 'pyinstaller'),
    ('PIL',         'pillow'),
    ('openpyxl',    'openpyxl'),
    ('pandas',      'pandas'),
]
SYNTAX_CHECK = True
OPEN_AFTER = True
# ------------------------------------------------

# ★ 给所有子进程一个统一的环境：UTF-8 输出 + 禁弹窗
CHILD_ENV = dict(os.environ)
CHILD_ENV['PYTHONIOENCODING'] = 'utf-8'
CHILD_ENV['PYTHONUTF8'] = '1'                    # Python 3.7+ UTF-8 mode
CHILD_ENV['RD_TOOLBOX_NO_DIALOG'] = '1'          # 主程序 CLI 入口绝不弹窗


def hr(title=''):
    line = '=' * 58
    print('\n' + line)
    if title:
        print('  ' + title)
        print(line)


def find_main():
    for name in MAIN_CANDIDATES:
        p = os.path.join(HERE, name)
        if os.path.isfile(p):
            return p
    for f in sorted(os.listdir(HERE)):
        if f.startswith('研发工具箱') and f.endswith('.py') \
                and f != os.path.basename(__file__):
            return os.path.join(HERE, f)
    return None


def check_python():
    v = sys.version_info
    print('Python %d.%d.%d  (%s)' % (v.major, v.minor, v.micro, sys.executable))
    if v < (3, 8):
        raise SystemExit('✗ 需要 Python 3.8 或更高版本（建议 3.9~3.12）')
    if v >= (3, 13):
        print('⚠ Python 3.13 上 PyInstaller / pandas 兼容性还在跟进，'
              '如果打包失败请换 3.11 或 3.12')


def ensure_deps():
    missing = []
    for mod, pkg in REQUIRED_MODS:
        try:
            __import__(mod)
        except ImportError:
            missing.append(pkg)
    if not missing:
        print('✓ 依赖齐全：' + '、'.join(p for _, p in REQUIRED_MODS))
        return
    print('缺少依赖：' + '、'.join(missing))
    print('正在安装（可能需要 1~2 分钟）...')
    cmd = [sys.executable, '-m', 'pip', 'install', '--upgrade'] + missing
    if subprocess.call(cmd, env=CHILD_ENV) != 0:
        raise SystemExit('✗ 依赖安装失败，请手动执行：\n    ' + ' '.join(cmd))
    print('✓ 依赖安装完成')


def syntax_check(main_py):
    """py_compile 检查主程序语法——用文件做输出，绕开跨进程编码问题。"""
    print('语法检查：%s' % os.path.basename(main_py))
    # ★ 关键：不用 capture_output（会踩 GBK 解码坑），让子进程直接透传 stderr
    r = subprocess.run([sys.executable, '-m', 'py_compile', main_py],
                       env=CHILD_ENV)
    if r.returncode != 0:
        raise SystemExit('✗ 语法检查未通过，请修好上面的错误再打包')
    print('✓ 语法通过')


def clean_old():
    for d in ('build', 'dist'):
        p = os.path.join(HERE, d)
        if os.path.isdir(p):
            print('清理 %s\\' % d)
            shutil.rmtree(p, ignore_errors=True)


def gen_spec(main_py):
    """让主程序自己生成 spec。★ 不捕获输出，直接透传（编码问题从根上绕开）。"""
    print('生成 spec ...')
    r = subprocess.run([sys.executable, main_py, '--make-spec'],
                       cwd=HERE, env=CHILD_ENV)
    if r.returncode != 0:
        raise SystemExit('✗ 生成 spec 失败（退出码 %d）' % r.returncode)
    spec = os.path.join(HERE, APP_NAME_HINT + '.spec')
    if not os.path.isfile(spec):
        raise SystemExit('✗ 没找到 %s —— 主程序可能没有正确生成 spec' % spec)
    print('✓ 已生成 %s' % os.path.basename(spec))


def run_pyinstaller():
    spec = os.path.join(HERE, APP_NAME_HINT + '.spec')
    print('开始打包（首次约 1~3 分钟，请耐心等待）...')
    t0 = time.time()
    cmd = [sys.executable, '-m', 'PyInstaller', spec, '--clean', '--noconfirm']
    r = subprocess.run(cmd, cwd=HERE, env=CHILD_ENV)
    if r.returncode != 0:
        raise SystemExit('✗ 打包失败（退出码 %d）' % r.returncode)
    print('✓ 打包完成，用时 %.1f 秒' % (time.time() - t0))


def report_and_open():
    exe_dir = os.path.join(HERE, 'dist', APP_NAME_HINT)
    exe = os.path.join(exe_dir, APP_NAME_HINT + '.exe')
    if not os.path.isfile(exe):
        raise SystemExit('✗ 没找到 exe，产物可能不完整：%s' % exe_dir)
    total = 0
    for root, _, files in os.walk(exe_dir):
        for f in files:
            try:
                total += os.path.getsize(os.path.join(root, f))
            except OSError:
                pass
    size_mb = total / 1024.0 / 1024.0

    hr('打包成功')
    print('  exe：%s' % exe)
    print('  目录：%s' % exe_dir)
    print('  大小：%.0f MB' % size_mb)
    print()
    print('  发布时请把整个「%s」文件夹拷给对方，' % APP_NAME_HINT)
    print('  不要只拷 exe（依赖都在 _internal\\ 里）。')
    hr()

    if OPEN_AFTER:
        try:
            os.startfile(exe_dir)
        except Exception:
            pass


def main():
    hr('研发工具箱 · 一键打包')
    check_python()

    main_py = find_main()
    if not main_py:
        raise SystemExit('✗ 没找到主程序。\n'
                         '  请把本脚本和「研发工具箱*.py」放在同一目录。\n'
                         '  当前目录：%s' % HERE)
    print('主程序：%s' % os.path.basename(main_py))

    hr('1/5  检查依赖')
    ensure_deps()

    if SYNTAX_CHECK:
        hr('2/5  语法检查')
        syntax_check(main_py)

    hr('3/5  清理旧产物')
    clean_old()

    hr('4/5  生成 spec + 打包')
    gen_spec(main_py)
    run_pyinstaller()

    hr('5/5  收尾')
    report_and_open()


if __name__ == '__main__':
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        import traceback
        traceback.print_exc()
        print()
        print('★ 打包失败。常见原因：')
        print('  1. 主程序里有语法错误 → 先 python 研发工具箱v3.0.py 跑一遍看报错')
        print('  2. 忘了装依赖 → pip install pyinstaller pillow openpyxl pandas')
        print('  3. Python 版本太新（3.13+）→ 换 3.11 或 3.12 更稳')
        print('  4. 杀毒软件在拦 PyInstaller → 把项目目录加白名单')
    finally:
        try:
            input('\n按回车关闭窗口...')
        except EOFError:
            pass