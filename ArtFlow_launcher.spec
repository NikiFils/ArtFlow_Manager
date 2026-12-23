# -*- mode: python ; coding: utf-8 -*-
#
# PyInstaller spec для ArtFlow_launcher (установщик зависимостей).
# Сборка:  pyinstaller --noconfirm --clean --distpath OUT "ArtFlow_launcher.spec"
#
# Лончер — оконное приложение (console=False): .pyw и в исходниках
# запускается без консоли. Список зависимостей он читает из
# ArtFlow_Manager.py через ast, поэтому приложение внутрь не упаковывается:
# .exe лончера остаётся маленьким и не тянет за собой openpyxl / docx.
#
# Рядом с ArtFlow_launcher.exe кладут ArtFlow Manager.exe (или исходник
# ArtFlow_Manager.py) — лончер ищет их в своей папке и в родительской.
# Если файлов нет, используется встроенный FALLBACK_PACKAGES.
import os

# Точка входа: путь считается от папки самого spec-файла.
SCRIPT = os.path.join(SPECPATH, 'ArtFlow_launcher.pyw')

# Иконка .exe: ключ --icon при сборке по spec-файлу PyInstaller игнорирует,
# поэтому путь задаётся здесь. Положите icon.ico (16/32/48/256) в папку icon/
# и пересоберите — иконка подхватится сама; без файла сборка идёт со
# стандартной иконкой PyInstaller.
ICON = os.path.join(SPECPATH, 'icon', 'icon.ico')
if not os.path.exists(ICON):
    ICON = None

# tkinter импортируется внутри LauncherWindow.__init__ (ленивая загрузка),
# поэтому его надёжнее указать явно.
#
# Pillow (PIL) в лончер НЕ упаковывается намеренно: сам лончер его не
# импортирует — он только ставит пакеты (список читается из
# REQUIRED_PACKAGES / FALLBACK_PACKAGES). В приложении PIL упакован —
# см. OPTIONAL_LIBS в «ArtFlow Manager.spec».
hiddenimports = ['tkinter']

a = Analysis(
    [SCRIPT],
    pathex=[SPECPATH],
    binaries=[],
    datas=[],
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
    name='ArtFlow_launcher',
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
