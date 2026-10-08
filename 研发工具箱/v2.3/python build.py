# -*- coding: utf-8 -*-
"""一键打包 研发工具箱 -> exe。放在与 研发工具箱v2.3.py 同一目录，直接 python build.py。"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PY = os.path.join(HERE, '研发工具箱v2.3.py')
NAME = '研发工具箱'
ICON = None   # 想手动指定图标就填绝对路径，例如 r'D:\...\calculator_hd.ico'


def ensure_deps():
    need = []
    for mod, pip in (('PyInstaller', 'pyinstaller'), ('PIL', 'pillow'),
                     ('openpyxl', 'openpyxl'), ('pandas', 'pandas')):
        try:
            __import__(mod)
        except ImportError:
            need.append(pip)
    if need:
        print('安装依赖：', ' '.join(need))
        subprocess.check_call([sys.executable, '-m', 'pip', 'install', *need])


def gen_spec():
    """让主程序自己生成 spec（会自动带上资源、图标）。"""
    print('生成 spec ...')
    subprocess.check_call([sys.executable, PY, '--make-spec'], cwd=HERE)


def run_pyinstaller():
    spec = os.path.join(HERE, '%s.spec' % NAME)
    if not os.path.exists(spec):
        raise SystemExit('没有找到 %s，先生成 spec 再说' % spec)
    print('调用 PyInstaller ...')
    cmd = [sys.executable, '-m', 'PyInstaller', spec, '--clean', '--noconfirm']
    subprocess.check_call(cmd, cwd=HERE)


def patch_icon_if_needed():
    """如果你想手动指定图标，直接改 spec 里的 icon= 那行。"""
    if not ICON:
        return
    spec = os.path.join(HERE, '%s.spec' % NAME)
    if not os.path.exists(spec):
        return
    with open(spec, 'r', encoding='utf-8') as f:
        txt = f.read()
    import re
    txt = re.sub(r"icon=r'[^']*'", "icon=r'%s'" % ICON.replace('\\', '/'), txt)
    with open(spec, 'w', encoding='utf-8') as f:
        f.write(txt)
    print('已把 spec 里的图标改成 %s' % ICON)


if __name__ == '__main__':
    if not os.path.exists(PY):
        raise SystemExit('找不到 %s，请把本脚本放在同一目录。' % PY)
    ensure_deps()
    gen_spec()
    patch_icon_if_needed()
    run_pyinstaller()
    out = os.path.join(HERE, 'dist', NAME, NAME + '.exe')
    print('\n打包完成：', out)
    if os.path.exists(out):
        print('双击即可运行，或把这个 dist\\%s 目录整个拷到别的机器。' % NAME)
