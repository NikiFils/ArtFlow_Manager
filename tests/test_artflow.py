"""Юнит-тесты ArtFlow Manager (unittest, только стандартная библиотека).

Запуск из корня проекта:

    python -m unittest discover -s tests -v

GUI не создаётся: `App` берётся через `App.__new__(App)` (без `__init__`
и без tkinter) — методы `_write_target_file` / `_process_file_item` /
`undo_last_operation` работают в потоке и от окна не зависят.
"""
import collections
import json
import os
import queue
import shutil
import sys
import tempfile
import unittest
from unittest import mock

# ArtFlow_Manager.py лежит в корне проекта (на уровень выше tests/)
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import ArtFlow_Manager as af  # noqa: E402


# ---------- вспомогательное ----------

def make_stat():
    """stat-словарь редактора: любой счётчик читается как 0."""
    return collections.defaultdict(int)


def make_journal():
    return {'files': [], 'folders': [], 'deleted': []}


def make_app():
    """App без GUI: только log_queue (его используют методы-исполнители)."""
    app = af.App.__new__(af.App)
    app.log_queue = queue.Queue()
    return app


def drain_log(app):
    """Все сообщения из log_queue одной строкой."""
    parts = []
    while True:
        try:
            item = app.log_queue.get_nowait()
        except queue.Empty:
            break
        if isinstance(item, tuple) and len(item) > 1 and isinstance(item[1], str):
            parts.append(item[1])
        else:
            parts.append(str(item))
    return "\n".join(parts)


def write_file(path, data=b"data"):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as f:
        f.write(data)
    return path


class TempDirCase(unittest.TestCase):
    """Общий setUp/tearDown: временный каталог под файлы теста."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="af_test_")
        self.src_dir = os.path.join(self.tmp, "src")
        self.dst_dir = os.path.join(self.tmp, "dst")
        os.makedirs(self.src_dir, exist_ok=True)
        os.makedirs(self.dst_dir, exist_ok=True)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

# ============================================================
#  1. Чистые функции
# ============================================================

class TestPureFunctions(unittest.TestCase):

    def test_split_numbered(self):
        self.assertEqual(af.split_numbered("19159_1", "19159"), (1, ""))
        self.assertEqual(af.split_numbered("32477_02_2", "32477"), (2, "_2"))
        self.assertIsNone(af.split_numbered("19159_pr", "19159"))
        self.assertIsNone(af.split_numbered("280", "271"))

    def test_normalize_filename(self):
        self.assertEqual(af.normalize_filename("19159_1.jpg", "19159"),
                         "19159_01.jpg")
        self.assertEqual(af.normalize_filename("19159_001.jpg", "19159"),
                         "19159_01.jpg")
        # номер уже правильный — имя не меняется
        self.assertEqual(af.normalize_filename("32477_02_2.jpg", "32477"),
                         "32477_02_2.jpg")
        # не разбирается как <папка>_<номер> — не трогаем
        self.assertIsNone(af.normalize_filename("19159_pr.jpg", "19159"))
        self.assertIsNone(af.normalize_filename("280.jpg", "271"))
        # «только №» — чужой номер пропускается
        self.assertIsNone(af.normalize_filename("19159_1.jpg", "19159",
                                                want_number=2))
        self.assertEqual(af.normalize_filename("19159_1.jpg", "19159",
                                               want_number=1), "19159_01.jpg")

    def test_matches_number_mask(self):
        self.assertTrue(af.matches_number_mask("67256_1", "67256", 1))
        self.assertTrue(af.matches_number_mask("67256_02", "67256", 2))
        self.assertFalse(af.matches_number_mask("67256_2", "67256", 1))
        self.assertFalse(af.matches_number_mask("67256_pr", "67256", 1))
        self.assertFalse(af.matches_number_mask("67256_1", "67256", None))

    def test_article_folder_name(self):
        # файл в папке-артикуле
        self.assertEqual(
            af.article_folder_name(r"C:\root\67256", "67256 1.PNG", "67256"),
            "67256")
        # файлы «в общей куче» — префикс имени
        self.assertEqual(af.article_folder_name(r"C:\root", "67256_pr.jpg", ""),
                         "67256")
        # имя файла противоречит папке — берётся префикс имени
        self.assertEqual(af.article_folder_name(r"C:\root\psd", "280.jpg", "psd"),
                         "280")

    def test_file_article(self):
        self.assertEqual(af.file_article("67256.PNG"), "67256")
        self.assertEqual(af.file_article("67256 1.PNG"), "67256")
        self.assertEqual(af.file_article("67256_pr.jpg"), "67256")
        self.assertEqual(af.file_article("_1.png", r"C:\root\777"), "777")

    def test_article_matches_list(self):
        lst = ["67243", "67244"]
        self.assertTrue(af.article_matches_list("67243", lst))
        self.assertTrue(af.article_matches_list("67243", [], "exact"))
        self.assertFalse(af.article_matches_list("99999", lst))
        self.assertTrue(af.article_matches_list("67243_01", lst, "contains"))

    def test_convert_helpers(self):
        self.assertEqual(af.normalize_convert_format("JPG"), "jpg")
        self.assertEqual(af.normalize_convert_format(".jpeg"), "jpg")
        self.assertEqual(af.normalize_convert_format("tif"), "tiff")
        self.assertEqual(af.normalize_convert_format("PNG"), "png")
        # неизвестный формат — jpg (значение по умолчанию)
        self.assertEqual(af.normalize_convert_format("gif"), "jpg")
        self.assertEqual(af.normalize_convert_format(None), "jpg")
        self.assertEqual(af.convert_target_ext("png"), ".png")
        self.assertEqual(af.convert_target_ext("tiff"), ".tiff")
        self.assertEqual(af.convert_quality_value("50"), 50)
        self.assertEqual(af.convert_quality_value("0"), 1)
        self.assertEqual(af.convert_quality_value("1000"), 100)
        self.assertEqual(af.convert_quality_value("abc", 80), 80)
        self.assertEqual(af.convert_quality_value(None, 90), 90)

    def test_zero_name_and_variants(self):
        self.assertEqual(af.zero_name_target("67256_1.PNG", "67256"),
                         "67256.PNG")
        self.assertEqual(af.zero_name_target("67256_pr.PNG", "67256"),
                         "67256.PNG")
        self.assertEqual(af.parse_variant_suffixes(" _01, _pr , ,"),
                         ["_01", "_pr"])
        self.assertEqual(af.variant_name("new_", "67246", "_01", ".png"),
                         "new_67246_01.png")
        self.assertEqual(af.variant_name("", "67246", "_pr", ".png"),
                         "67246_pr.png")

    def test_parse_date(self):
        ts, status = af.parse_date("2026-12-25")
        self.assertEqual(status, "ok")
        self.assertIsNotNone(ts)
        self.assertEqual(af.parse_date("25.12.2026")[0], ts)
        self.assertEqual(af.parse_date(""), (None, "empty"))
        self.assertEqual(af.parse_date("не дата"), (None, "invalid"))
        # слишком старый год — статус 'too_old' (timestamp при этом считается)
        old_ts, old_status = af.parse_date("1800-01-01")
        self.assertEqual(old_status, "too_old")
        self.assertIsNotNone(old_ts)

    def test_parse_px(self):
        self.assertEqual(af.parse_px("1024"), 1024)
        self.assertEqual(af.parse_px(""), 0)
        self.assertEqual(af.parse_px("abc"), 0)
        self.assertEqual(af.parse_px("-5"), 0)

    def test_long_path_and_strip(self):
        short = r"C:\Temp\a.txt"
        self.assertEqual(af.long_path(short), short)
        self.assertFalse(af.long_path_flag(short))

        long_p = "C:\\" + "a" * 250
        self.assertEqual(af.long_path(long_p),
                         "\\\\?\\" + os.path.abspath(long_p))
        self.assertTrue(af.long_path_flag(long_p))
        # уже с префиксом — не меняется
        self.assertEqual(af.long_path("\\\\?\\C:\\x"), "\\\\?\\C:\\x")
        # обратное преобразование
        self.assertEqual(af.strip_long_path("\\\\?\\C:\\x"), "C:\\x")
        self.assertEqual(af.strip_long_path("\\\\?\\UNC\\srv\\share\\x"),
                         "\\\\srv\\share\\x")

        unc = "\\\\srv\\share\\" + "b" * 250
        self.assertEqual(af.long_path(unc), "\\\\?\\UNC\\" + unc[2:])

    def test_is_long_path_error(self):
        self.assertTrue(af.is_long_path_error(OSError("WinError -2147024809")))
        self.assertFalse(af.is_long_path_error(OSError("нет доступа")))
        self.assertFalse(af.is_long_path_error(None))


# ============================================================
#  2. Битые файлы: Pillow их не прочитал → не копируем, в отчёт
# ============================================================

class TestConvertFallback(TempDirCase):

    def test_write_target_file_broken_file_not_copied(self):
        """Ошибка Pillow (битый файл) → НЕ копируем: ни .jpg, ни копии
        с исходным расширением не создано, исходник не тронут."""
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        target_jpg = os.path.join(self.dst_dir, "67256.jpg")
        app = make_app()
        with mock.patch.object(af, "convert_image_file",
                               return_value={"ok": False,
                                             "error": "cannot identify image file"}) as conv:
            res = app._write_target_file(src, target_jpg, "67256.PNG", ".PNG",
                                         "copy", q=app.log_queue,
                                         convert_fmt="jpg")
        # Pillow пытались вызвать с целевым .jpg
        self.assertTrue(conv.call_args[0][1].lower().endswith(".jpg"))
        # файл помечен как битый, запасной копии (fallback) больше нет
        self.assertTrue(res.get("broken"))
        self.assertEqual(res.get("error"), "cannot identify image file")
        self.assertNotIn("fallback_target", res)
        self.assertEqual(os.listdir(self.dst_dir), [])     # НИЧЕГО не создано
        self.assertFalse(os.path.exists(target_jpg))
        self.assertFalse(os.path.exists(os.path.join(self.dst_dir, "67256.PNG")))
        self.assertTrue(os.path.exists(src))               # исходник цел
        with open(src, "rb") as f:
            self.assertEqual(f.read(), b"PNGDATA")
        log = drain_log(app)
        self.assertIn("битый файл", log)
        self.assertIn("не читается Pillow", log)
        self.assertIn("cannot identify image file", log)

    def test_process_file_item_skips_broken_file(self):
        """Битый файл в _process_file_item: не files_ok, не в журнал,
        в отчёте — группа «Битые файлы» (не «Ошибки»), в логе «битый файл»."""
        write_file(os.path.join(self.src_dir, "67256.PNG"), b"not an image")
        journal = make_journal()
        stat = make_stat()
        entries = []
        app = make_app()
        with mock.patch.object(af, "convert_image_file",
                               return_value={"ok": False, "error": "boom"}):
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "copy", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None, convert_fmt="jpg", entries=entries)

        self.assertEqual(os.listdir(self.dst_dir), [])     # целевой файл не создан
        self.assertEqual(journal["files"], [])             # и откатывать нечего
        self.assertEqual(stat["errors"], 0)                # это НЕ «Ошибка»
        self.assertEqual(stat["convert_failed"], 1)
        self.assertEqual(stat["broken"], 1)
        self.assertEqual(stat["files_ok"], 0)
        self.assertEqual(len(entries), 1)
        self.assertTrue(entries[0].get("broken"))
        struct = af.build_editor_report(entries)
        keys = [g["key"] for g in struct["groups"]]
        self.assertIn("broken", keys)                      # группа «Битые файлы»
        self.assertNotIn("errors", keys)                   # отдельно от «Ошибки»
        self.assertEqual(struct["broken"], 1)
        lines = [t for t, _tag in af.report_structure_lines(struct)]
        self.assertIn("Битые файлы: 1", lines)
        log = drain_log(app)
        self.assertIn("битый файл", log)
        self.assertNotIn("ОШИБКА", log)


    def test_broken_file_same_folder_not_touched(self):
        """«В ту же папку» + битый PNG: файл остаётся на месте, .jpg не создан,
        копирования нет, ошибки нет, файл — в группе «Битые файлы»."""
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        journal = make_journal()
        stat = make_stat()
        entries = []
        app = make_app()
        with mock.patch.object(af, "convert_image_file",
                               return_value={"ok": False, "error": "boom"}), \
                mock.patch.object(af.shutil, "copy") as copy:
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "copy", "", "", "suffix",
                "same", self.dst_dir, True, False, False,
                journal, stat, None, convert_fmt="jpg", entries=entries)

        self.assertFalse(copy.called)            # shutil.copy не вызывался
        self.assertTrue(os.path.exists(src))     # файл цел и лежит на месте
        with open(src, "rb") as f:
            self.assertEqual(f.read(), b"PNGDATA")
        self.assertEqual(sorted(os.listdir(self.src_dir)), ["67256.PNG"])
        self.assertEqual(stat["errors"], 0)
        self.assertEqual(stat["convert_failed"], 1)
        self.assertEqual(stat["broken"], 1)
        self.assertEqual(stat["files_ok"], 0)
        self.assertEqual(journal["files"], [])
        self.assertEqual(len(entries), 1)
        self.assertTrue(entries[0].get("broken"))
        log = drain_log(app)
        self.assertNotIn("ОШИБКА", log)
        self.assertIn("битый файл", log)

    def test_broken_file_does_not_overwrite_existing(self):
        """Битый файл + «Пропускать существующие»: файл в цели не
        перезаписывается — вообще ничего не копируется."""
        write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        existing = write_file(os.path.join(self.dst_dir, "67256.PNG"), b"OLD")
        journal = make_journal()
        stat = make_stat()
        app = make_app()
        with mock.patch.object(af, "convert_image_file",
                               return_value={"ok": False, "error": "boom"}):
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "copy", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None, convert_fmt="jpg")

        with open(existing, "rb") as f:
            self.assertEqual(f.read(), b"OLD")   # не перезаписан
        self.assertEqual(sorted(os.listdir(self.dst_dir)), ["67256.PNG"])
        self.assertEqual(stat["errors"], 0)
        self.assertEqual(stat["broken"], 1)
        self.assertEqual(stat["files_ok"], 0)
        self.assertEqual(journal["files"], [])
        log = drain_log(app)
        self.assertIn("битый файл", log)
        self.assertNotIn("ОШИБКА", log)

    def test_broken_file_move_keeps_source(self):
        """«Переместить» + битый файл: исходник НЕ удаляется и не двигается."""
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        journal = make_journal()
        stat = make_stat()
        app = make_app()
        with mock.patch.object(af, "convert_image_file",
                               return_value={"ok": False, "error": "boom"}), \
                mock.patch.object(af, "safe_send2trash") as trash:
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "move", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None, convert_fmt="jpg", convert_delete_src=True)

        self.assertFalse(trash.called)                       # Корзина не тронута
        self.assertTrue(os.path.exists(src))                 # исходник на месте
        self.assertEqual(os.listdir(self.dst_dir), [])
        self.assertEqual(journal["files"], [])
        self.assertEqual(journal["deleted"], [])
        self.assertEqual(stat["broken"], 1)
        self.assertEqual(stat["errors"], 0)

    def test_broken_file_resize_not_copied(self):
        """То же для «Изменять размер»: битый PNG не копируется."""
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"not an image")
        journal = make_journal()
        stat = make_stat()
        entries = []
        app = make_app()
        with mock.patch.object(af, "resize_image_file",
                               return_value={"ok": False,
                                             "error": "cannot identify image file"}):
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "copy", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None, resize=True, resize_w=100, resize_h=100,
                entries=entries)

        self.assertEqual(os.listdir(self.dst_dir), [])
        self.assertTrue(os.path.exists(src))
        self.assertEqual(stat["resize_failed"], 1)
        self.assertEqual(stat["broken"], 1)
        self.assertEqual(stat["files_ok"], 0)
        self.assertEqual(journal["files"], [])
        self.assertTrue(entries[0].get("broken"))
        self.assertIn("битый файл", drain_log(app))

    def test_dup_variants_broken_file_not_duplicated(self):
        """«Дублировать с суффиксами» + ресайз + битый файл: копий нет."""
        write_file(os.path.join(self.src_dir, "67256.PNG"), b"not an image")
        journal = make_journal()
        stat = make_stat()
        entries = []
        app = make_app()
        with mock.patch.object(af, "resize_image_file",
                               return_value={"ok": False, "error": "boom"}):
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "copy", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None, dup_variants=True,
                variant_suffixes=["_01", "_pr"], resize=True,
                resize_w=100, resize_h=100, entries=entries)

        self.assertEqual(os.listdir(self.dst_dir), [])
        self.assertEqual(stat["variant_files"], 0)
        self.assertEqual(stat["broken"], 1)
        self.assertEqual(stat["files_ok"], 0)
        self.assertEqual(len(entries), 1)
        self.assertTrue(entries[0].get("broken"))
        self.assertNotIn("ОШИБКА", drain_log(app))

# ============================================================
#  2b. Группа «Битые файлы» в отчёте (отдельно от «Ошибки»)
# ============================================================

class TestBrokenReportGroup(TempDirCase):

    def _structure(self):
        entries = [
            af.make_report_entry("67256", "67256.PNG", "копировать", "", None,
                                 "cannot identify image file", broken=True),
            af.make_report_entry("67256", "67256_01.jpg", "копировать",
                                 os.path.join(self.dst_dir, "67256_01.jpg")),
            af.make_report_entry("67256", "67256_02.jpg", "копировать", "", None,
                                 "нет доступа"),
        ]
        return af.build_editor_report(entries)

    def test_broken_group_separate_from_errors(self):
        struct = self._structure()
        by_key = {g["key"]: g for g in struct["groups"]}
        self.assertEqual(by_key["broken"]["title"], "Битые файлы")
        self.assertEqual(by_key["errors"]["title"], "Ошибки")
        self.assertEqual([e["file"] for e in by_key["broken"]["items"]],
                         ["67256.PNG"])
        self.assertEqual([e["file"] for e in by_key["errors"]["items"]],
                         ["67256_02.jpg"])
        self.assertEqual(struct["broken"], 1)
        self.assertEqual(struct["errors"], 1)
        # битый файл не считается успешным (в «Одиночные» не попал)
        self.assertEqual([e["file"] for e in by_key["single"]["items"]],
                         ["67256_01.jpg"])
        # группа-предупреждение: файлов в целевой папке нет, кнопок действий нет
        self.assertEqual(by_key["broken"]["tag"], "duplicate")
        self.assertIn("broken", af.REPORT_NO_ACTION_GROUPS)

    def test_broken_block_in_report_text(self):
        struct = self._structure()
        texts = [t for t, _tag in af.report_structure_lines(struct)]
        self.assertIn("Битые файлы: 1", texts)
        self.assertTrue(any("67256.PNG — cannot identify image file" in t
                            for t in texts))
        self.assertIn("Ошибки: 1", texts)          # свой отдельный блок

    def test_broken_rows_in_csv(self):
        struct = self._structure()
        csv_path = os.path.join(self.tmp, "report.csv")
        rows = af.write_report_csv(struct, csv_path)
        self.assertEqual(rows, 3)
        with open(csv_path, "r", encoding="utf-8-sig") as f:
            text = f.read()
        self.assertIn("Битые файлы", text)
        self.assertIn("ошибка: cannot identify image file", text)


# ============================================================
#  2c. SameFileError без конвертации: цель = сам исходник
# ============================================================

class TestSamePathCopy(TempDirCase):

    def test_write_target_file_same_path_reports_same(self):
        """Цель совпала с исходником — копирования нет, res['same'] = True."""
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        app = make_app()
        res = app._write_target_file(src, src, "67256.PNG", ".PNG", "copy")
        self.assertTrue(res.get("same"))
        self.assertTrue(os.path.exists(src))
        with open(src, "rb") as f:
            self.assertEqual(f.read(), b"PNGDATA")

    def test_other_folder_same_dir_does_not_copy_onto_itself(self):
        """«В другую папку», целевая папка = папка-источник, имя не меняется:
        shutil.copy не вызывается (иначе SameFileError), ошибки нет."""
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        journal = make_journal()
        stat = make_stat()
        entries = []
        app = make_app()
        with mock.patch.object(af.shutil, "copy") as copy:
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "copy", "", "", "suffix",
                "other", self.src_dir, False, False, False,
                journal, stat, None, entries=entries)

        self.assertFalse(copy.called)                   # сам в себя не копируем
        self.assertEqual(sorted(os.listdir(self.src_dir)), ["67256.PNG"])
        self.assertTrue(os.path.exists(src))
        self.assertEqual(stat["errors"], 0)
        self.assertEqual(stat["files_ok"], 0)
        self.assertEqual(journal["files"], [])
        self.assertEqual(entries, [])
        log = drain_log(app)
        self.assertIn("Файл уже на месте", log)
        self.assertNotIn("ОШИБКА", log)


# ============================================================
#  3. Гипотеза 2: «Переместить» + ресайз/конвертация — исходник в Корзину
# ============================================================

class TestMoveViaTrash(TempDirCase):

    def test_write_target_file_move_convert_does_not_remove_source(self):
        """_write_target_file больше не удаляет исходник сам (нет os.remove)."""
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        target = os.path.join(self.dst_dir, "67256.jpg")

        def fake_convert(s, d, *a, **k):
            write_file(d, b"JPGDATA")
            return {"ok": True, "kind": "jpg", "orig": (10, 10),
                    "size": (10, 10), "padded": False}

        app = make_app()
        with mock.patch.object(af, "convert_image_file", side_effect=fake_convert):
            res = app._write_target_file(src, target, "67256.PNG", ".PNG",
                                         "move", convert_fmt="jpg")
        self.assertTrue(res.get("ok"))
        self.assertTrue(os.path.exists(target))
        # исходник остался — его отправит в Корзину _process_file_item
        self.assertTrue(os.path.exists(src))

    def test_write_target_file_move_resize_does_not_remove_source(self):
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        target = os.path.join(self.dst_dir, "67256.PNG")

        def fake_resize(s, d, *a, **k):
            write_file(d, b"RESIZED")
            return {"ok": True, "kind": "png", "orig": (10, 10),
                    "size": (10, 10), "padded": False}

        app = make_app()
        with mock.patch.object(af, "resize_image_file", side_effect=fake_resize):
            res = app._write_target_file(src, target, "67256.PNG", ".PNG",
                                         "move", resize=True,
                                         resize_w=100, resize_h=100)
        self.assertTrue(res.get("ok"))
        self.assertTrue(os.path.exists(target))
        self.assertTrue(os.path.exists(src))

    def test_process_file_item_move_resize_trashes_source(self):
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        trashed = []

        def fake_trash(path):
            trashed.append(path)
            if os.path.exists(path):
                os.remove(path)
            return {"ok": True, "via": "send2trash"}

        def fake_resize(s, d, *a, **k):
            write_file(d, b"RESIZED")
            return {"ok": True, "kind": "png", "orig": (10, 10),
                    "size": (10, 10), "padded": False}

        journal = make_journal()
        stat = make_stat()
        app = make_app()
        with mock.patch.object(af, "safe_send2trash", side_effect=fake_trash), \
                mock.patch.object(af, "resize_image_file", side_effect=fake_resize):
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "move", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None, resize=True, resize_w=100, resize_h=100)

        target = os.path.join(self.dst_dir, "67256.PNG")
        self.assertTrue(os.path.exists(target))
        self.assertEqual(trashed, [src])
        self.assertFalse(os.path.exists(src))
        # journal['deleted'] не трогаем — пара from→to уже описывает откат
        self.assertEqual(journal["deleted"], [])
        self.assertEqual(len(journal["files"]), 1)
        self.assertEqual(journal["files"][0]["to"], target)
        self.assertTrue(journal["files"][0].get("content_changed"))

    def test_process_file_item_move_convert_trashes_source(self):
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        trashed = []

        def fake_trash(path):
            trashed.append(path)
            if os.path.exists(path):
                os.remove(path)
            return {"ok": True, "via": "send2trash"}

        def fake_convert(s, d, *a, **k):
            write_file(d, b"JPGDATA")
            return {"ok": True, "kind": "jpg", "orig": (10, 10),
                    "size": (10, 10), "padded": False}

        journal = make_journal()
        stat = make_stat()
        app = make_app()
        with mock.patch.object(af, "safe_send2trash", side_effect=fake_trash), \
                mock.patch.object(af, "convert_image_file", side_effect=fake_convert):
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "move", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None, convert_fmt="jpg")

        target = os.path.join(self.dst_dir, "67256.jpg")
        self.assertTrue(os.path.exists(target))
        self.assertEqual(trashed, [src])
        self.assertFalse(os.path.exists(src))
        self.assertEqual(journal["deleted"], [])
        self.assertTrue(journal["files"][0].get("content_changed"))

    def test_process_file_item_move_plain_does_not_use_trash(self):
        """Обычное «Переместить» (без ресайза/конвертации) — как раньше."""
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        journal = make_journal()
        stat = make_stat()
        app = make_app()
        with mock.patch.object(af, "safe_send2trash") as trash:
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "move", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None)
        self.assertFalse(trash.called)
        self.assertFalse(os.path.exists(src))
        self.assertTrue(os.path.exists(os.path.join(self.dst_dir, "67256.PNG")))
        self.assertNotIn("content_changed", journal["files"][0])

    def test_process_file_item_copy_convert_marks_changed_without_trash(self):
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")

        def fake_convert(s, d, *a, **k):
            write_file(d, b"JPGDATA")
            return {"ok": True, "kind": "jpg", "orig": (10, 10),
                    "size": (10, 10), "padded": False}

        journal = make_journal()
        stat = make_stat()
        entries = []
        app = make_app()
        with mock.patch.object(af, "safe_send2trash") as trash, \
                mock.patch.object(af, "convert_image_file", side_effect=fake_convert):
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "copy", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None, convert_fmt="jpg", entries=entries)
        self.assertFalse(trash.called)
        self.assertTrue(os.path.exists(src))
        self.assertTrue(journal["files"][0].get("content_changed"))
        self.assertEqual(entries[0]["action"], "конвертировать")


# ============================================================
#  4. Гипотеза 3: content_changed в журнале + предупреждение отката
# ============================================================

class TestJournalContentChanged(TempDirCase):

    def test_save_and_load_keep_content_changed(self):
        jf = os.path.join(self.tmp, "last_operation.json")
        data = {
            "timestamp": "2026-12-30 10:00:00",
            "action": "copy",
            "files": [
                {"from": "C:\\a\\1.png", "to": "C:\\b\\1.jpg",
                 "content_changed": True},
                {"from": "C:\\a\\2.png", "to": "C:\\b\\2.png"},
            ],
            "folders": [],
            "deleted": [],
        }
        with mock.patch.object(af, "JOURNAL_FILE", jf):
            af.save_journal(data)
            with open(jf, "r", encoding="utf-8") as f:
                raw = json.load(f)
            self.assertTrue(raw["files"][0].get("content_changed"))
            self.assertNotIn("content_changed", raw["files"][1])
            loaded = af.load_journal()
        self.assertTrue(loaded["files"][0].get("content_changed"))
        self.assertNotIn("content_changed", loaded["files"][1])

    def test_legacy_journal_without_flag_loads_as_before(self):
        """Старый журнал без content_changed читается как раньше."""
        jf = os.path.join(self.tmp, "last_operation.json")
        with open(jf, "w", encoding="utf-8") as f:
            json.dump({"timestamp": "2026-01-01 00:00:00", "action": "copy",
                       "files": [{"from": "C:\\a\\1.png", "to": "C:\\b\\1.png"}],
                       "folders": [], "deleted": []}, f)
        with mock.patch.object(af, "JOURNAL_FILE", jf):
            loaded = af.load_journal()
        self.assertEqual(loaded["files"][0],
                         {"from": "C:\\a\\1.png", "to": "C:\\b\\1.png"})

    def _undo_text(self, journal):
        """Текст диалога отката: askyesno подменён и отвечает «Нет»."""
        app = af.App.__new__(af.App)
        app.is_processing = False
        captured = {}

        def fake_ask(title, text, *a, **k):
            captured["text"] = text
            return False            # «Нет» — дальше откат не идёт, GUI не нужен

        with mock.patch.object(af, "load_journal", return_value=journal), \
                mock.patch.object(af.messagebox, "askyesno",
                                  side_effect=fake_ask):
            app.undo_last_operation()
        return captured.get("text", "")

    def test_undo_warns_about_changed_content(self):
        journal = {
            "timestamp": "2026-12-30 10:00:00", "action": "copy",
            "files": [
                {"from": "a", "to": "b", "content_changed": True},
                {"from": "c", "to": "d"},
                {"from": "e", "to": "f", "content_changed": True},
            ],
            "folders": [], "deleted": [],
        }
        text = self._undo_text(journal)
        self.assertIn("С изменённым содержимым (ресайз/конвертация): 2", text)
        self.assertIn("ВНИМАНИЕ", text)
        self.assertIn("ИЗМЕНЁННЫМ содержимым", text)
        self.assertIn("Продолжить?", text)

    def test_undo_has_no_warning_for_old_journal(self):
        journal = {
            "timestamp": "2026-01-01 00:00:00", "action": "copy",
            "files": [{"from": "a", "to": "b"}],
            "folders": [], "deleted": [],
        }
        text = self._undo_text(journal)
        self.assertNotIn("ВНИМАНИЕ", text)
        self.assertIn("Продолжить?", text)


# ============================================================
#  5. Гипотеза 4: карта восстановления TEMP-ступени (restore_map.json)
# ============================================================

class TestSafeSend2Trash(TempDirCase):

    def test_restore_map_roundtrip(self):
        rm = os.path.join(self.tmp, "restore_map.json")
        with mock.patch.object(af, "RESTORE_MAP_FILE", rm):
            self.assertEqual(af.load_restore_map(), {})
            self.assertTrue(af.remember_restore_point("af_1_2.png",
                                                      "C:\\x\\a.png"))
            self.assertEqual(af.load_restore_map(),
                             {"af_1_2.png": "C:\\x\\a.png"})
            af.forget_restore_point("af_1_2.png")
            self.assertEqual(af.load_restore_map(), {})

    def test_temp_stage_writes_restore_map(self):
        """Ступень 3: файл ушёл в %TEMP%\\artflow_trash → запись в карте."""
        src = write_file(os.path.join(self.tmp, "67256.PNG"), b"PNGDATA")
        rm = os.path.join(self.tmp, "restore_map.json")
        trash_root = os.path.abspath(
            os.path.join(self.tmp, "artflow_trash")).lower()

        def fake_trash(p):
            # «Корзина» принимает только временную копию, исходный путь — отказ
            if os.path.abspath(p).lower().startswith(trash_root):
                os.remove(p)
                return
            raise OSError("shell refused")

        with mock.patch.object(af, "RESTORE_MAP_FILE", rm), \
                mock.patch.object(af, "send2trash", side_effect=fake_trash), \
                mock.patch.object(af, "short_path_83", return_value=None), \
                mock.patch.dict(os.environ, {"TEMP": self.tmp}):
            res = af.safe_send2trash(src)

        self.assertTrue(res)                        # совместимо с «истинностью»
        self.assertEqual(res.get("via"), "temp")
        self.assertTrue(res.get("ok"))
        tmp_dst = res.get("tmp")
        self.assertTrue(tmp_dst)
        self.assertTrue(os.path.basename(tmp_dst).startswith("af_"))
        self.assertTrue(os.path.basename(tmp_dst).endswith(".PNG"))
        self.assertFalse(os.path.exists(src))
        with open(rm, "r", encoding="utf-8") as f:
            data = json.load(f)
        self.assertEqual(data.get(os.path.basename(tmp_dst)), src)

    def test_temp_stage_failure_returns_file_and_clears_map(self):
        src = write_file(os.path.join(self.tmp, "67256.PNG"), b"PNGDATA")
        rm = os.path.join(self.tmp, "restore_map.json")
        with mock.patch.object(af, "RESTORE_MAP_FILE", rm), \
                mock.patch.object(af, "send2trash",
                                  side_effect=OSError("nope")), \
                mock.patch.object(af, "short_path_83", return_value=None), \
                mock.patch.dict(os.environ, {"TEMP": self.tmp}):
            with self.assertRaises(OSError):
                af.safe_send2trash(src)
            # файл вернули на место, запись из карты убрана
            self.assertTrue(os.path.exists(src))
            self.assertEqual(af.load_restore_map(), {})

    def test_delete_logs_original_path_for_temp_stage(self):
        """_process_file_item пишет в лог исходный путь при TEMP-ступени."""
        src = write_file(os.path.join(self.src_dir, "67256.PNG"), b"PNGDATA")
        journal = make_journal()
        stat = make_stat()
        app = make_app()

        def fake_trash(path):
            if os.path.exists(path):
                os.remove(path)
            return {"ok": True, "via": "temp",
                    "tmp": r"C:\Temp\artflow_trash\af_1_2.PNG"}

        with mock.patch.object(af, "HAS_SEND2TRASH", True), \
                mock.patch.object(af, "safe_send2trash", side_effect=fake_trash):
            app._process_file_item(
                self.src_dir, "", "67256.PNG", "delete", "", "", "suffix",
                "other", self.dst_dir, True, False, False,
                journal, stat, None)
        log = drain_log(app)
        self.assertIn("restore_map.json", log)
        self.assertIn(src, log)
        self.assertEqual(stat["deleted"], 1)
        self.assertEqual(journal["deleted"], [{"path": src}])


if __name__ == "__main__":
    unittest.main(verbosity=2)

