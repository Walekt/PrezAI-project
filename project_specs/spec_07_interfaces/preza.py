# -*- coding: utf-8 -*-
import os
import sys
import tempfile
import time
import shutil
from contextlib import contextmanager
from pathlib import Path
from typing import Dict, List, Optional
import json

from PyQt5 import uic
from PyQt5.QtCore import QThread, pyqtSignal
from PyQt5.QtWidgets import (
    QApplication,
    QDialog,
    QFileDialog,
    QLabel,
    QMainWindow,
    QMessageBox,
    QTextEdit,
    QVBoxLayout,
    QWidget,
    QAction,
)

from project_specs.spec_01_orchestration.prezAI import (
    cleanup_temp_images,
    create_presentation,
    create_presentation_from_docx,
    create_presentations_dual,
    enrich_existing_plan_from_docx,
    quick_template_summary,
    extract_images_from_docx,      # добавить
    extract_tables_from_docx,      # добавить
    distribute_images_by_markers,  # добавить
    distribute_tables_by_markers,  # добавить 
    _docx_sections,
    _build_image_anchor_infos_from_sections,
    _build_table_anchor_infos_from_sections, 
)
from project_specs.spec_02_ai_and_planning.AI import check_huggingface_connection


APP_TITLE = "PrezAI — генератор презентаций"
INSTRUCTION_TEXT = """1. Выберите режим создания.

• По файлу DOCX — классический режим. Программа сначала строит JSON-план через ИИ, затем собирает презентацию.
• По плану JSON — программа сразу создаёт презентацию по готовому плану, без обращения к ИИ.
• По алгоритму из презентации — режим пока не реализован.

2. Нажмите «Добавить файл» и загрузите исходный DOCX или JSON.
3. При необходимости загрузите образец презентации или выберите предустановленный шаблон.
4. Выберите место сохранения.
5. Нажмите «СОЗДАТЬ».

Режимы:
• ТОЛЬКО текст — картинки не помечаются маркерами, изображения не извлекаются, таблицы игнорируются.
• МИНИ-ПРЕЗА — включает экономию токенов для DOCX-режима.

Режим сохранения:
• PPTX — сохраняется только PPTX.
• PDF — программа создаёт PDF и удаляет промежуточный PPTX.
• PPTX + PDF — сохраняются оба формата.
"""


@contextmanager
def temporary_env(values: Dict[str, Optional[str]]):
    old_values: Dict[str, Optional[str]] = {}
    for key, value in values.items():
        old_values[key] = os.environ.get(key)
        if value is None:
            os.environ.pop(key, None)
        else:
            os.environ[key] = str(value)
    try:
        yield
    finally:
        for key, old in old_values.items():
            if old is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = old


class TemplatePickerDialog(QDialog):
    def __init__(self, templates_dir: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Выбор предустановленного шаблона")
        self.resize(700, 420)
        self.templates_dir = templates_dir
        self.selected_path: Optional[str] = None

        from PyQt5.QtWidgets import QHBoxLayout, QListWidget, QListWidgetItem, QPushButton

        layout = QVBoxLayout(self)
        info = QLabel("Выберите шаблон из папки templates/. Справа — краткая структура.")
        info.setWordWrap(True)
        layout.addWidget(info)

        row = QHBoxLayout()
        self.list = QListWidget()
        self.list.currentItemChanged.connect(self._on_change)
        row.addWidget(self.list, 2)

        self.preview = QTextEdit()
        self.preview.setReadOnly(True)
        row.addWidget(self.preview, 3)
        layout.addLayout(row)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.btn_ok = QPushButton("Выбрать")
        self.btn_ok.clicked.connect(self.accept)
        self.btn_cancel = QPushButton("Отмена")
        self.btn_cancel.clicked.connect(self.reject)
        btn_row.addWidget(self.btn_ok)
        btn_row.addWidget(self.btn_cancel)
        layout.addLayout(btn_row)

        self._load()

    def _load(self):
        from PyQt5.QtCore import Qt
        from PyQt5.QtWidgets import QListWidgetItem

        self.list.clear()
        tdir = Path(self.templates_dir)
        tdir.mkdir(exist_ok=True)
        for p in sorted(tdir.glob("*.pptx")):
            item = QListWidgetItem(p.name)
            item.setData(Qt.UserRole, str(p))
            self.list.addItem(item)
        if self.list.count() > 0:
            self.list.setCurrentRow(0)

    def _on_change(self, item):
        from PyQt5.QtCore import Qt

        if not item:
            return
        path = item.data(Qt.UserRole)
        self.selected_path = path
        try:
            self.preview.setPlainText(quick_template_summary(path))
        except Exception as e:
            self.preview.setPlainText(f"Не удалось прочитать шаблон: {e}")


class InstructionDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Инструкция")
        self.resize(760, 520)
        layout = QVBoxLayout(self)
        text = QTextEdit()
        text.setReadOnly(True)
        text.setPlainText(INSTRUCTION_TEXT)
        layout.addWidget(text)


class GenerationWorker(QThread):
    progress_signal = pyqtSignal(str)
    finished_signal = pyqtSignal(bool, str)

    def __init__(
        self,
        *,
        mode: str,
        source_path: str,
        output_base_path: str,
        template_path: str = "",
        templates_dir: str = "",
        font_family: str = "auto",
        save_mode: str = "PPTX",
        only_text: bool = False,
        mini_preza: bool = False,
        strict_analysis: bool = False,
        json_path=None,
        docx_path=None
    ):
        super().__init__()
        self.mode = mode
        self.source_path = source_path
        self.output_base_path = output_base_path
        self.template_path = template_path
        self.templates_dir = templates_dir
        self.font_family = font_family or "auto"
        self.save_mode = save_mode or "PPTX"
        self.only_text = bool(only_text)
        self.mini_preza = bool(mini_preza)
        self.strict_analysis = bool(strict_analysis)
        self.json_path = json_path
        self.docx_path = docx_path

    def _run_repeat_mode(self) -> None:
        """Повторное создание: JSON + опциональный DOCX без ИИ."""
        tmp_plan = None
        image_infos = []
        try:
            self.progress_signal.emit("📋 Загрузка JSON‑плана...")
            with open(self.json_path, "r", encoding="utf-8") as f:
                plan = json.load(f)
            slides = plan.get("slides", []) if isinstance(plan, dict) else plan
            if not slides:
                self.finished_signal.emit(False, "JSON не содержит слайдов.")
                return

            # В repeat DOCX хранится в source_path (из кнопки «Добавить DOCX (опционально)»).
            # self.docx_path оставлен для совместимости со старым вызовом воркера.
            repeat_docx = (self.docx_path or self.source_path or "").strip()

            self.progress_signal.emit("🔁 Подготовка JSON‑плана к пересозданию...")
            if repeat_docx and not self.only_text:
                self.progress_signal.emit("🖼️ Восстановление картинок и таблиц из DOCX...")
            plan, image_infos = enrich_existing_plan_from_docx(
                plan,
                repeat_docx if (repeat_docx and not self.only_text) else None,
                extract_images=bool(repeat_docx and not self.only_text),
                use_markers=bool(repeat_docx and not self.only_text),
                include_tables=bool(repeat_docx and not self.only_text),
                template_path=self.template_path if self.template_path else None,
            )

            # Сохраняем обогащённый план во временный JSON
            tmp_plan = os.path.join(tempfile.gettempdir(), f"enriched_plan_{int(time.time())}.json")
            with open(tmp_plan, "w", encoding="utf-8") as f:
                json.dump(plan, f, ensure_ascii=False, indent=2)

            self.progress_signal.emit("🎨 Создание презентации...")
            with temporary_env(self._env_for_save_mode()):
                result = create_presentations_dual(
                    plan_file_path=tmp_plan,
                    template_path=self.template_path if self.template_path else None,
                    output_pptx_path=self.output_base_path,
                    templates_dir=self.templates_dir,
                    auto_pick_template=False,
                    font_family=self.font_family,
                )

            ok = bool(result.get("ok"))
            outputs = result.get("outputs", {}) if isinstance(result, dict) else {}
            created_pptx = [v for v in outputs.values() if v]
            reported = self._postprocess_outputs(created_pptx)
            reported.extend(self._persist_plan_files(tmp_plan))
            if ok:
                self.finished_signal.emit(True, "\n".join(reported) if reported else "Готово")
            else:
                self.finished_signal.emit(False, "Ошибка при создании.\n" + "\n".join(reported))

            # Очистка временных изображений
            if image_infos:
                cleanup_temp_images(image_infos)

        except Exception as e:
            self.finished_signal.emit(False, f"Исключение: {e}")
        finally:
            try:
                if os.path.exists(tmp_plan):
                    os.remove(tmp_plan)
            except Exception:
                pass



    def _postprocess_outputs(self, pptx_outputs: List[str]) -> List[str]:
        reported: List[str] = []
        keep_pdf = self.save_mode in {"PDF", "PPTX + PDF"}
        keep_pptx = self.save_mode in {"PPTX", "PPTX + PDF"}

        for pptx in pptx_outputs:
            pptx_path = Path(pptx)
            pdf_path = pptx_path.with_suffix(".pdf")
            pdf_exists = pdf_path.exists()

            if keep_pptx and pptx_path.exists():
                reported.append(str(pptx_path))
            elif (not keep_pptx) and pptx_path.exists():
                try:
                    pptx_path.unlink()
                except Exception:
                    pass

            if keep_pdf:
                if pdf_exists:
                    reported.append(str(pdf_path))
                else:
                    reported.append(f"PDF не создан автоматически: {pdf_path}")
            elif pdf_exists:
                try:
                    pdf_path.unlink()
                except Exception:
                    pass

        return reported

    def _env_for_save_mode(self) -> Dict[str, str]:
        return {
            "PREZAI_POSTPROCESS": "1" if self.save_mode in {"PDF", "PPTX + PDF"} else "0",
            "PREZAI_FONT_FAMILY": self.font_family or "auto",
            "PREZAI_QA_VALIDATE": "1",
        }

    def _plan_output_paths(self) -> Dict[str, str]:
        base = Path(self.output_base_path)
        stem = base.with_suffix("")
        return {
            "json": str(stem.parent / f"{stem.name}_plan.json"),
            "txt": str(stem.parent / f"{stem.name}_plan.txt"),
        }

    def _persist_plan_files(self, plan_source: str) -> List[str]:
        if not plan_source or not os.path.exists(plan_source):
            return []
        targets = self._plan_output_paths()
        created: List[str] = []
        try:
            Path(targets["json"]).parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(plan_source, targets["json"])
            created.append(targets["json"])
        except Exception:
            pass
        try:
            with open(plan_source, "r", encoding="utf-8") as src:
                data = src.read()
            with open(targets["txt"], "w", encoding="utf-8") as dst:
                dst.write(data)
            created.append(targets["txt"])
        except Exception:
            pass
        return created

    def _run_docx_mode(self) -> None:
        plan_file = os.path.join(tempfile.gettempdir(), f"temp_plan_{int(time.time())}.json")
        image_infos: List[Dict[str, str]] = []
        try:
            self.progress_signal.emit("📋 Создание плана презентации из DOCX...")
            slides_data, image_infos = create_presentation_from_docx(
                self.source_path,
                plan_file,
                extract_images=not self.only_text,
                use_markers=not self.only_text,
                by_sections=self.mini_preza,
                section_filter="",
                include_tables=not self.only_text,
                strict_analysis=self.strict_analysis,
                template_path=self.template_path if self.template_path else None,
            )
            if not slides_data:
                self.finished_signal.emit(False, "Ошибка: не удалось создать JSON-план из DOCX.")
                return

            self.progress_signal.emit("🎨 Создание презентации...")
            with temporary_env(self._env_for_save_mode()):
                result = create_presentations_dual(
                    plan_file_path=plan_file,
                    template_path=self.template_path if self.template_path else None,
                    output_pptx_path=self.output_base_path,
                    templates_dir=self.templates_dir,
                    auto_pick_template=False,
                    font_family=self.font_family,
                )

            ok = bool(result.get("ok"))
            outputs = result.get("outputs", {}) if isinstance(result, dict) else {}
            created_pptx = [v for v in outputs.values() if v]
            reported = self._postprocess_outputs(created_pptx)
            reported.extend(self._persist_plan_files(plan_file))
            if ok:
                self.finished_signal.emit(True, "\n".join(reported) if reported else "Готово")
            else:
                self.finished_signal.emit(False, "Ошибка при создании презентации.\n" + "\n".join(reported))
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.finished_signal.emit(False, f"Исключение: {e}")
        finally:
            try:
                if os.path.exists(plan_file):
                    os.remove(plan_file)
            except Exception:
                pass
            try:
                if image_infos:
                    cleanup_temp_images(image_infos)
            except Exception:
                pass

    def _run_json_mode(self) -> None:
        try:
            self.progress_signal.emit("🧩 Создание презентации по готовому JSON-плану...")
            with temporary_env(self._env_for_save_mode()):
                result = create_presentations_dual(
                    plan_file_path=self.source_path,
                    template_path=self.template_path if self.template_path else None,
                    output_pptx_path=self.output_base_path,
                    templates_dir=self.templates_dir,
                    auto_pick_template=False,
                    font_family=self.font_family,
                )
            ok = bool(result.get("ok"))
            outputs = result.get("outputs", {}) if isinstance(result, dict) else {}
            created_pptx = [v for v in outputs.values() if v]
            reported = self._postprocess_outputs(created_pptx)
            reported.extend(self._persist_plan_files(self.source_path))
            if ok:
                self.finished_signal.emit(True, "\n".join(reported) if reported else "Готово")
            else:
                self.finished_signal.emit(False, "Ошибка при создании презентации.\n" + "\n".join(reported))
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.finished_signal.emit(False, f"Исключение: {e}")

    def run(self):
        if self.mode == "docx":
            self._run_docx_mode()
        elif self.mode == "repeat":
            self._run_repeat_mode()
        else:
            self.finished_signal.emit(False, "Режим не реализован.")

class Text_to_PPTX(QMainWindow):
    def __init__(self):
        super().__init__()
        self.source_path = ""
        self.manual_template_path = ""
        self.preset_template_path = ""
        self.output_path = str(Path.home() / "Documents" / "presentation.pptx")
        self.worker: Optional[GenerationWorker] = None
        self.json_path = ""                # путь к JSON‑плану
        self.docx_path_for_repeat = ""     # опциональный DOCX для режима «Повторное создание»

        ui_path = self._ui_path()
        uic.loadUi(str(ui_path), self)
        self.setWindowTitle(APP_TITLE)

        # Новый .ui использует checkBox как переключатель строгого анализа.
        # Для совместимости поддерживаем и старое имя checkBox_strict, если оно есть.
        self.checkBox_strict = getattr(self, "checkBox_strict", None) or getattr(self, "checkBox", None)

        self.file_name_label = self._mount_info_label(self.Chosen_file_name_is_here, "Файл не выбран")
        self.presentation_name_label = self._mount_info_label(self.Chosen_presentation_name_is_here, "Шаблон / образец не выбран")

        self.progressBar.setRange(0, 0)
        self.progressBar.setVisible(False)
        self.progressBar.setValue(0)

        self.radioButton_3.setChecked(True)
        self.pushButton.clicked.connect(self.choose_source_file)
        self.pushButton_3.clicked.connect(self.choose_template)
        self.pushButton_2.clicked.connect(self.pick_preset_dialog)
        self.pushButton_4.clicked.connect(self.choose_output_path)
        self.pushButton_5.clicked.connect(self.run_generation)
        self.pushButton_6.clicked.connect(self.choose_json_file)
        self.radioButton_3.toggled.connect(self._sync_mode_ui)
        self.radioButton_2.toggled.connect(self._sync_mode_ui)
        self.radioButton.toggled.connect(self._sync_mode_ui)
        if self.checkBox_strict is not None:
            self.checkBox_strict.toggled.connect(self._on_strict_toggled)

        # В __init__ после _install_menu_actions
        self._install_menu_actions()

        # Создаём json_label до первого вызова _sync_mode_ui
        self.json_label = QLabel("JSON не выбран", self.centralwidget)
        self.json_label.setGeometry(120, 345, 811, 21)
        self.json_label.setStyleSheet("color: #444;")
        self.json_label.setWordWrap(True)
        self.json_label.show()

        # Теперь можно синхронизировать интерфейс
        self._sync_mode_ui()
        self.check_api_connection()
        self._update_output_status()

        self._install_menu_actions()
        self._sync_mode_ui()
        self.check_api_connection()
        self._update_output_status()


    @staticmethod
    def _ui_path() -> Path:
        here = Path(__file__).resolve().parent
        ui_path = here / "ui" / "main_window.ui"
        if ui_path.exists():
            return ui_path
        raise FileNotFoundError(f"UI файл не найден: {ui_path}")

    @staticmethod
    def _templates_dir() -> str:
        return str((Path(__file__).resolve().parent / "templates").resolve())

    def _mount_info_label(self, container: QWidget, initial_text: str) -> QLabel:
        label = QLabel(initial_text, container)
        label.setWordWrap(True)
        label.setStyleSheet("color: #444; padding-left: 6px; padding-right: 6px;")
        label.setGeometry(container.rect())
        label.setMinimumSize(container.size())
        return label

    def resizeEvent(self, event):
        super().resizeEvent(event)
        for container, label in [
            (getattr(self, "Chosen_file_name_is_here", None), getattr(self, "file_name_label", None)),
            (getattr(self, "Chosen_presentation_name_is_here", None), getattr(self, "presentation_name_label", None)),
        ]:
            if container is not None and label is not None:
                label.setGeometry(container.rect())

    def _install_menu_actions(self) -> None:
        action_instruction = QAction("Открыть инструкцию", self)
        action_instruction.triggered.connect(self.show_instruction)
        self.menu.addAction(action_instruction)

        action_home = QAction("Сбросить форму", self)
        action_home.triggered.connect(self.reset_form)
        self.menuHome.addAction(action_home)

        action_about = QAction("О программе", self)
        action_about.triggered.connect(self.show_about)
        self.menu_3.addAction(action_about)

        action_ai = QAction("Проверить доступ к ИИ", self)
        action_ai.triggered.connect(self.check_api_connection)
        self.menu_2.addAction(action_ai)

    def current_mode(self) -> str:
        if self.radioButton_3.isChecked():
            return "docx"
        if self.radioButton_2.isChecked():
            return "repeat"       # новое имя режима
        return "algorithm"

    def _sync_mode_ui(self) -> None:
        mode = self.current_mode()
        is_docx = (mode == "docx")          # Режим ИИ
        is_repeat = (mode == "repeat")      # Повторное создание
        is_algorithm = (mode == "algorithm")

        # Кнопка "Добавить JSON" активна только в режиме Повторного создания
        self.pushButton_6.setEnabled(is_repeat)

        # Чекбоксы режима работы – только для ИИ
        self.checkBox.setEnabled(is_docx)
        self.checkBox_3.setEnabled(is_docx)
        self.checkBox_2.setEnabled(is_docx)
        if not is_docx:
            self.checkBox.setChecked(False)
            self.checkBox_3.setChecked(False)
            self.checkBox_2.setChecked(False)

        # Основная кнопка "Добавить Файл" – текст зависит от режима
        if is_docx:
            self.pushButton.setText("Добавить DOCX файл")
        elif is_repeat:
            self.pushButton.setText("Добавить DOCX (опционально)")
        elif is_algorithm:
            self.pushButton.setText("Добавить файл презентации")

        # Доступность кнопки "СОЗДАТЬ"
        self.pushButton_5.setEnabled(not is_algorithm)

        # Показывать/скрывать label для JSON
        self.json_label.setVisible(is_repeat)
        if not is_repeat:
            self.json_label.setText("JSON не выбран")


    def log_status(self, text: str) -> None:
        self.statusbar.showMessage(text, 10000)

    def _on_strict_toggled(self, checked: bool) -> None:
        if checked:
            self.statusbar.showMessage("Строгий анализ включён: разметка слайдов будет сохранена 1:1.", 10000)
        else:
            self.statusbar.showMessage("Строгий анализ выключен: используется обычная компоновка.", 10000)

    def check_api_connection(self):
        ok = check_huggingface_connection()
        self.log_status("✅ API доступен" if ok else "⚠️ API недоступен — проверь HF_API_KEY")

    def show_instruction(self):
        dlg = InstructionDialog(self)
        dlg.exec_()

    def show_about(self):
        QMessageBox.information(
            self,
            "О программе",
            "PrezAI — генератор презентаций.\n\nGUI переведён на новый дизайн из .ui и привязан к текущему пайплайну DOCX / JSON.",
        )

    def reset_form(self):
        self.source_path = ""
        self.manual_template_path = ""
        self.preset_template_path = ""
        self.output_path = str(Path.home() / "Documents" / "presentation.pptx")
        self.radioButton_3.setChecked(True)
        self.checkBox_3.setChecked(False)
        self.checkBox_2.setChecked(False)
        if self.checkBox_strict is not None:
            self.checkBox_strict.setChecked(False)
        self.comboBox.setCurrentIndex(0)
        self.json_path = ""
        self.docx_path_for_repeat = ""
        self.json_label.setText("JSON не выбран")
        self.json_label.setVisible(False)
        self.file_name_label.setText("Файл не выбран")
        self.presentation_name_label.setText("Шаблон / образец не выбран")
        self.fontComboBox.setCurrentFont(self.font())
        self.progressBar.setVisible(False)
        self.progressBar.setValue(0)
        self._update_output_status()
        self._sync_mode_ui()

    def _update_output_status(self) -> None:
        self.log_status(f"Путь сохранения: {self.output_path}")

    def choose_source_file(self):
        mode = self.current_mode()
        if mode == "docx":
            filter_text = "DOCX (*.docx)"
            title = "Выбрать DOCX"
        elif mode == "repeat":
            filter_text = "DOCX (*.docx)"
            title = "Выбрать DOCX (опционально)"
        else:
            filter_text = "PowerPoint (*.pptx *.ppt)"
            title = "Выбрать презентацию"

        path, _ = QFileDialog.getOpenFileName(self, title, str(Path.home()), filter_text)
        if path:
            if mode == "repeat":
                self.docx_path_for_repeat = path
                self.file_name_label.setText(f"DOCX (опц.): {Path(path).name}")
            else:
                self.source_path = path
                self.file_name_label.setText(Path(path).name)
            self.log_status(f"Выбран файл: {path}")

    def choose_template(self):
        path, _ = QFileDialog.getOpenFileName(self, "Выбрать образец презентации", str(Path.home()), "PPTX (*.pptx)")
        if path:
            self.manual_template_path = path
            self.preset_template_path = ""
            self.presentation_name_label.setText(f"Образец: {Path(path).name}")
            self.log_status(f"Выбран образец презентации: {path}")
    def choose_json_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "Выбрать JSON‑план", str(Path.home()), "JSON (*.json)")
        if path:
            self.json_path = path
            self.json_label.setText(f"JSON: {Path(path).name}")
            self.statusbar.showMessage(f"JSON загружен: {path}")

    def pick_preset_dialog(self):
        dlg = TemplatePickerDialog(self._templates_dir(), self)
        if dlg.exec_() == QDialog.Accepted and dlg.selected_path:
            self.preset_template_path = dlg.selected_path
            self.manual_template_path = ""
            self.presentation_name_label.setText(f"Предустановленный: {Path(dlg.selected_path).name}")
            self.log_status(f"Выбран предустановленный шаблон: {dlg.selected_path}")

    def choose_output_path(self):
        path, _ = QFileDialog.getSaveFileName(self, "Выбрать место сохранения", self.output_path, "PPTX (*.pptx)")
        if path:
            if not path.lower().endswith(".pptx"):
                path += ".pptx"
            self.output_path = path
            self._update_output_status()

    def _selected_template_path(self) -> str:
        return self.preset_template_path or self.manual_template_path

    def _selected_font_family(self) -> str:
        family = (self.fontComboBox.currentFont().family() or "").strip()
        return family or "auto"

    def run_generation(self):
        mode = self.current_mode()
        if mode == "algorithm":
            QMessageBox.information(self, "Пока недоступно", "Режим «по алгоритму из презентации» пока не реализован.")
            return

        if mode == "repeat" and not self.json_path:
            QMessageBox.warning(self, "Ошибка", "Сначала загрузите JSON‑план (кнопка «Добавить JSON»).")
            return
        if mode == "docx" and not self.source_path:
            QMessageBox.warning(self, "Ошибка", "Сначала выберите DOCX файл.")
            return

        self.progressBar.setVisible(True)
        self.btn_disable(True)

        self.worker = GenerationWorker(
            mode=mode,
            source_path=self.source_path if mode == "docx" else self.docx_path_for_repeat,
            json_path=self.json_path if mode == "repeat" else None,
            output_base_path=self.output_path,
            template_path=self._selected_template_path(),
            templates_dir=self._templates_dir(),
            font_family=self._selected_font_family(),
            save_mode=self.comboBox.currentText().strip(),
            only_text=self.checkBox_3.isChecked() if mode == "docx" else False,
            mini_preza=self.checkBox_2.isChecked() if mode == "docx" else False,
            strict_analysis=(self.checkBox_strict.isChecked() if self.checkBox_strict else False) if mode == "docx" else False,
        )
        self.worker.progress_signal.connect(self.log_status)
        self.worker.finished_signal.connect(self.on_finished)
        self.worker.start()

    def btn_disable(self, busy: bool) -> None:
        for widget in [
            self.pushButton,
            self.pushButton_2,
            self.pushButton_3,
            self.pushButton_4,
            self.pushButton_5,
            self.radioButton,
            self.radioButton_2,
            self.radioButton_3,
            self.checkBox_2,
            self.checkBox_3,
            self.comboBox,
            self.fontComboBox,
        ] + ([self.checkBox_strict] if self.checkBox_strict is not None else []):
            widget.setEnabled(not busy)
        if busy:
            self.progressBar.setRange(0, 0)
        else:
            self.progressBar.setRange(0, 100)
            self.progressBar.setValue(100)

    def on_finished(self, ok: bool, msg: str):
        self.progressBar.setVisible(False)
        self.btn_disable(False)
        self._sync_mode_ui()
        if ok:
            self.log_status("✅ Готово")
            QMessageBox.information(self, "Готово", f"Презентация создана:\n{msg}")
        else:
            self.log_status("❌ Ошибка")
            QMessageBox.critical(self, "Ошибка", msg)


def main():
    app = QApplication(sys.argv)
    w = Text_to_PPTX()
    w.show()
    return app.exec_()


if __name__ == "__main__":
    raise SystemExit(main())
