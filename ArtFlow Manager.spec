# -*- mode: python ; coding: utf-8 -*-
#
# PyInstaller spec для ArtFlow Manager (главное приложение).
# Сборка:  pyinstaller --noconfirm --clean --distpath OUT "ArtFlow Manager.spec"
#
# Почему spec, а не «pyinstaller ArtFlow_Manager.py»: имя .exe содержит пробел
# («ArtFlow Manager.exe»), а опциональные библиотеки нужно упаковать внутрь
# вместе с их файлами данных. Всё это задаётся здесь и повторяется одинаково.
#
# Опциональные библиотеки упаковываются внутрь .exe. Если какая-то из них
# не установлена в сборочном окружении, сборка не падает — библиотека просто
# не попадает в архив (программа умеет работать без неё, см. флаги
# HAS_SEND2TRASH / HAS_OPENPYXL / HAS_DOCX / HAS_PIL в ArtFlow_Manager.py).
# PIL (Pillow) нужен для «Изменять размер изображений (PNG/JPG)».
#
# Практика из _exe/build перенесена сюда: collect_all() в try/except,
# console=False, upx=False (UPX ломает подпись и провоцирует ложные
# срабатывания антивирусов), абсолютный путь к точке входа через SPECPATH.
import os

from PyInstaller.utils.hooks import collect_all

# Точка входа: путь считается от папки самого spec-файла, поэтому сборку
# можно запускать из любого каталога.
SCRIPT = os.path.join(SPECPATH, 'ArtFlow_Manager.py')

# Иконка .exe: ключ --icon при сборке по spec-файлу PyInstaller игнорирует,
# поэтому путь задаётся здесь. Положите icon.ico (16/32/48/256) в папку icon/
# и пересоберите — иконка подхватится сама; без файла сборка идёт со
# стандартной иконкой PyInstaller.
ICON = os.path.join(SPECPATH, 'icon', 'icon.ico')
if not os.path.exists(ICON):
    ICON = None

datas = []
binaries = []
hiddenimports = []

# Модульные имена библиотек (python-docx импортируется как 'docx',
# Pillow — как 'PIL')
OPTIONAL_LIBS = ['send2trash', 'openpyxl', 'docx', 'PIL']

hiddenimports += OPTIONAL_LIBS

for _pkg in OPTIONAL_LIBS:
    try:
        tmp_ret = collect_all(_pkg)
        datas += tmp_ret[0]
        binaries += tmp_ret[1]
        hiddenimports += tmp_ret[2]
    except Exception as _e:  # библиотека не установлена — не критично
        print(f"[spec] collect_all('{_pkg}') пропущен: {_e}")


a = Analysis(
    [SCRIPT],
    pathex=[SPECPATH],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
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
    name='ArtFlow Manager',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=ICON,
)

