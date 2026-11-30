"""运费计算器（修复版）桌面启动入口示例（脱敏公开版）。

说明：
- 本仓库不包含第三方原始专有字节码（freight_core.pyc / freight_gui.pyc）。
- 实际使用时需自行提供原程序的字节码目录（通过环境变量 FREIGHT_VENDOR_DIR 指定，默认 ./vendor）。
"""
import marshal
import os
import sys
import types


def _base_dir():
    return getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))


def _load_pyc(name, path):
    mod = types.ModuleType(name)
    mod.__dict__['__name__'] = name
    mod.__dict__['__file__'] = path
    with open(path, 'rb') as f:
        exec(marshal.loads(f.read()), mod.__dict__)
    sys.modules[name] = mod
    return mod


def main():
    vendor = os.environ.get('FREIGHT_VENDOR_DIR') or os.path.join(_base_dir(), 'vendor')
    sys.path.insert(0, vendor)

    import PySide6.QtCore      # noqa: F401
    import PySide6.QtGui       # noqa: F401
    import PySide6.QtWidgets   # noqa: F401

    import core_patch

    core = core_patch.load_core(os.path.join(vendor, 'freight_core.pyc'))
    core_patch.apply(core)

    gui = _load_pyc('freight_gui', os.path.join(vendor, 'freight_gui.pyc'))
    gui.main()


if __name__ == '__main__':
    main()
