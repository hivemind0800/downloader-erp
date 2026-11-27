# -*- mode: python ; coding: utf-8 -*-
"""Script do PyInstaller. A versao vem de versao.py (fonte unica).

O recurso de versao do Windows e montado aqui em memoria, para o EXE mostrar
a mesma versao que o atualizador compara com a release do GitHub.
"""
import os
import re
import sys

from PyInstaller.utils.hooks import collect_all
from PyInstaller.utils.hooks import collect_submodules
from PyInstaller.utils.win32.versioninfo import (
    FixedFileInfo,
    StringFileInfo,
    StringStruct,
    StringTable,
    VarFileInfo,
    VarStruct,
    VSVersionInfo,
)

sys.path.insert(0, os.path.abspath(os.getcwd()))
try:
    import versao as _versao_mod
    VERSAO = _versao_mod.VERSAO
except Exception:
    VERSAO = "0.0.0"

_partes = [int(x) for x in re.findall(r"\d+", VERSAO)][:4]
while len(_partes) < 4:
    _partes.append(0)
_TUPLA = tuple(_partes)
_VERSAO_TXT = ".".join(str(x) for x in _partes)

versao_exe = VSVersionInfo(
    ffi=FixedFileInfo(
        filevers=_TUPLA,
        prodvers=_TUPLA,
        mask=0x3F,
        flags=0x0,
        OS=0x40004,
        fileType=0x1,
        subtype=0x0,
        date=(0, 0),
    ),
    kids=[
        StringFileInfo([
            StringTable(
                "041604B0",
                [
                    StringStruct("CompanyName", "Baixador XML"),
                    StringStruct("FileDescription", "Baixador XML - Adaptive Business"),
                    StringStruct("FileVersion", _VERSAO_TXT),
                    StringStruct("InternalName", "BaixadorXML"),
                    StringStruct("OriginalFilename", "BaixadorXML.exe"),
                    StringStruct("ProductName", "Baixador XML"),
                    StringStruct("ProductVersion", _VERSAO_TXT),
                ],
            )
        ]),
        VarFileInfo([VarStruct("Translation", [1046, 1200])]),
    ],
)

datas = [("ocr_dialogo.ps1", ".")]
binaries = []
hiddenimports = ["baixar_xml", "painel", "versao", "atualizacao"]
hiddenimports += [
    m for m in collect_submodules("comtypes")
    if not m.startswith("comtypes.test")
]
tmp_ret = collect_all("ttkbootstrap")
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all("uiautomation")
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all("openpyxl")
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]

a = Analysis(
    ["binario.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=["pyi_rth_uiautomation.py"],
    excludes=["pandas", "numpy", "pytest", "matplotlib", "jinja2", "IPython",
              "scipy", "comtypes.test"],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="BaixadorXML",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    uac_admin=True,
    version=versao_exe,
)
