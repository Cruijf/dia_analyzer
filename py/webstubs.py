# -*- coding: utf-8 -*-
"""웹(브라우저)에서는 쓰지 않는 화면·그림 라이브러리를 빈 모듈로 대신 채운다."""
import sys, types, importlib.abc, importlib.machinery

STUB = ('tkinter', 'reportlab', 'PIL', 'pypdfium2', 'cryptography')


class _Dummy:
    def __init__(self, *a, **k): pass
    def __call__(self, *a, **k): return _Dummy()
    def __getattr__(self, n): return _Dummy()
    def __mro_entries__(self, bases): return (object,)


class _Finder(importlib.abc.MetaPathFinder, importlib.abc.Loader):
    def find_spec(self, name, path, target=None):
        if name.split('.')[0] in STUB:
            return importlib.machinery.ModuleSpec(name, self, is_package=True)
        return None

    def create_module(self, spec):
        m = types.ModuleType(spec.name); m.__path__ = []
        m.__getattr__ = lambda n: _Dummy
        return m

    def exec_module(self, m): pass


sys.meta_path.insert(0, _Finder())
