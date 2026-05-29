import sys
import os
from datetime import datetime
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PyQt6.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QLineEdit,
    QTextEdit,
    QPushButton,
    QListWidget,
    QDialog,
    QFormLayout,
    QMessageBox,
    QGroupBox,
    QSplitter,
)
from PyQt6.QtCore import Qt


class AttachmentDialog(QDialog):

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Данные нового приложения")
        self.setMinimumWidth(450)

        layout = QFormLayout(self)

        self.title_input = QLineEdit(self)
        self.title_input.setPlaceholderText("Например: Отчёт о проделанной работе")

        self.pages_input = QLineEdit(self)
        self.pages_input.setPlaceholderText("Например: 3")

        self.text_input = QTextEdit(self)
        self.text_input.setPlaceholderText("Введите произвольный текст приложения...")

        layout.addRow("Заголовок приложения *:", self.title_input)
        layout.addRow("Количество листов:", self.pages_input)
        layout.addRow("Текст приложения:", self.text_input)

        btn_layout = QHBoxLayout()
        self.save_btn = QPushButton("Добавить", self)
        self.save_btn.clicked.connect(self.validate_and_accept)
        self.cancel_btn = QPushButton("Отмена", self)
        self.cancel_btn.clicked.connect(self.reject)
        btn_layout.addWidget(self.save_btn)
        btn_layout.addWidget(self.cancel_btn)

        layout.addRow(btn_layout)

    def validate_and_accept(self):
        if not self.title_input.text().strip():
            QMessageBox.warning(self, "Валидация", "Заголовок приложения обязателен!")
            return
        self.accept()

    def get_data(self):
        try:
            pages = int(self.pages_input.text().strip())
        except ValueError:
            pages = 1
        return {
            "title": self.title_input.text().strip(),
            "pages": pages,
            "text": self.text_input.toPlainText().strip(),
        }


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Генератор писем по шаблону (Лабораторные 1-3)")
        self.setMinimumSize(1200, 750)

        self.attachments = []  # Список для хранения приложений
        self.init_ui()

    def init_ui(self):
        # Реализация Лабораторной 3 (Интерактивный Splitter: интерфейс/предпросмотр)
        main_splitter = QSplitter(Qt.Orientation.Horizontal)
        self.setCentralWidget(main_splitter)

        # Левая рабочая панель
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)

        # Лабораторная 3 (Группировка элементов управления по QGroupBox)
        # Группа 1: Адресат (Получатель)
        rec_box = QGroupBox("Информация о получателе письма")
        rec_form = QFormLayout(rec_box)
        self.rec_post = QLineEdit("Старосте")
        self.rec_org = QLineEdit('ООО "Станкин"')
        self.rec_name = QLineEdit("Петрову Петру Викторовичу")
        self.dear_name = QLineEdit("Петрову Петру Викторович")
        rec_form.addRow("Должность адресата:", self.rec_post)
        rec_form.addRow("Организация адресата:", self.rec_org)
        rec_form.addRow("ФИО адресата (в дат. падеже):", self.rec_name)
        rec_form.addRow("Имя/Отчество для обращения:", self.dear_name)
        left_layout.addWidget(rec_box)

        # Группа 2: Содержимое письма
        content_box = QGroupBox("Основное тело документа")
        content_form = QFormLayout(content_box)
        self.letter_topic = QLineEdit("О Лабе")
        self.letter_body = QTextEdit("Хочу сдать лабораторные на пятёрку")
        content_form.addRow("Тема письма *:", self.letter_topic)
        content_form.addRow("Текст сообщения:", self.letter_body)
        left_layout.addWidget(content_box)

        # Группа 3: Управление приложениями (Лабораторная 2)
        attach_box = QGroupBox("Динамические приложения к письму")
        attach_layout = QVBoxLayout(attach_box)
        self.attach_list_widget = QListWidget()
        attach_layout.addWidget(self.attach_list_widget)

        btn_attach_layout = QHBoxLayout()
        self.add_attach_btn = QPushButton("Добавить приложение")
        self.add_attach_btn.clicked.connect(self.add_attachment)
        self.del_attach_btn = QPushButton("Удалить выбранное")
        self.del_attach_btn.clicked.connect(self.delete_attachment)
        btn_attach_layout.addWidget(self.add_attach_btn)
        btn_attach_layout.addWidget(self.del_attach_btn)
        attach_layout.addLayout(btn_attach_layout)
        left_layout.addWidget(attach_box)

        # Главная кнопка действия
        self.generate_btn = QPushButton("Сгенерировать официальный DOCX")
        self.generate_btn.setStyleSheet(
            "background-color: #0078D4; color: white; font-weight: bold; height: 45px; font-size: 14px;"
        )
        self.generate_btn.clicked.connect(self.generate_docx)
        left_layout.addWidget(self.generate_btn)

        # Правая панель: Исправленный предпросмотр (Черный текст на белом фоне)
        right_box = QGroupBox("Живой предпросмотр структуры документа")
        right_layout = QVBoxLayout(right_box)
        self.preview_text = QTextEdit()
        self.preview_text.setReadOnly(True)
        # Жёстко задаем цвет фона (белый) и текста (чёрный) для защиты от тёмной темы Windows
        self.preview_text.setStyleSheet(
            "background-color: #FFFFFF; color: #000000; font-family: 'Courier New'; font-size: 13px;"
        )
        right_layout.addWidget(self.preview_text)

        # Связываем сигналы изменений
        for widget in [
            self.rec_post,
            self.rec_org,
            self.rec_name,
            self.dear_name,
            self.letter_topic,
        ]:
            widget.textChanged.connect(self.update_preview)
        self.letter_body.textChanged.connect(self.update_preview)

        main_splitter.addWidget(left_widget)
        main_splitter.addWidget(right_box)
        main_splitter.setSizes([550, 650])

        self.update_preview()

    # --- Логика Лабораторной №2 ---
    def add_attachment(self):
        dialog = AttachmentDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            data = dialog.get_data()
            self.attachments.append(data)
            self.attach_list_widget.addItem(f" {data['title']} (на {data['pages']} л.)")
            self.update_preview()

    def delete_attachment(self):
        current_row = self.attach_list_widget.currentRow()
        if current_row >= 0:
            self.attachments.pop(current_row)
            self.attach_list_widget.takeItem(current_row)
            self.update_preview()

    def build_attachments_string(self):
        if not self.attachments:
            return ""
        lines = ["\nПриложение:"]
        for idx, att in enumerate(self.attachments, 1):
            lines.append(f"{idx}. {att['title']} на {att['pages']} л.")
        return "\n".join(lines)

    # --- Логика Лабораторной №3 ---
    def validate_fields(self):
        if not self.letter_topic.text().strip():
            QMessageBox.warning(
                self,
                "Ошибка валидации",
                "Поле 'Тема письма' обязательно для заполнения!",
            )
            self.letter_topic.setFocus()
            return False
        return True

    def update_preview(self):
        attach_str = self.build_attachments_string()
        preview_content = (
            f"Кому: {self.rec_post.text()}\n"
            f"      {self.rec_org.text()}\n"
            f"      {self.rec_name.text()}\n"
            f"--------------------------------------------------\n"
            f"Тема: {self.letter_topic.text()}\n\n"
            f"Уважаемый {self.dear_name.text()},\n\n"
            f"{self.letter_body.toPlainText()}\n"
        )
        if attach_str:
            preview_content += f"{attach_str}\n"

        self.preview_text.setPlainText(preview_content)

    # --- Логика генерации Word (Лабораторная 1 и 2) ---
    def generate_docx(self):
        if not self.validate_fields():
            return

        script_dir = os.path.dirname(os.path.abspath(__file__))
        template_path = os.path.join(script_dir, "template.docx")

        # ЖЕСТКИЙ ПУТЬ: Теперь имя всегда одинаковое, новые файлы не создаются
        output_name = "Ready_Letter.docx"
        output_path = os.path.join(script_dir, output_name)

        if not os.path.exists(template_path):
            QMessageBox.critical(
                self,
                "Ошибка",
                f"Поместите ваш файл шаблона под именем 'template.docx' в папку:\n{script_dir}",
            )
            return

        # АВТО-ЗАКРЫТИЕ WORD: Если файл уже открыт, принудительно закрываем его процесс,
        # чтобы избежать ошибки [Errno 13] Permission denied при перезаписи
        if sys.platform == "win32":
            import subprocess

            # Команда taskkill закроет окна Word, освобождая файл для Python
            subprocess.run(
                f'taskkill /f /fi "WINDOWTITLE eq {output_name}*"',
                shell=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            # Дополнительно гасим общий процесс на случай скрытой блокировки
            subprocess.run(
                "taskkill /f /im winword.exe",
                shell=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )

        try:
            doc = Document(template_path)

            replacements = {
                "{RECIPIENT_POST}": self.rec_post.text(),
                "{RECIPIENT_ORG}": self.rec_org.text(),
                "{RECIPIENT_NAME}": self.rec_name.text(),
                "{LETTER_TOPIC}": self.letter_topic.text(),
                "{DEAR_NAME}": self.dear_name.text(),
                "{LETTER_BODY}": self.letter_body.toPlainText(),
                "{ATTACHMENTS_LIST}": self.build_attachments_string(),
            }

            def replace_in_paragraphs(paragraphs):
                for p in paragraphs:
                    for key, value in replacements.items():
                        if key in p.text:
                            for run in p.runs:
                                if key in run.text:
                                    run.text = run.text.replace(key, value)
                            if key in p.text:
                                p.text = p.text.replace(key, value)

            replace_in_paragraphs(doc.paragraphs)

            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        replace_in_paragraphs(cell.paragraphs)

            # --- ИСПРАВЛЕННЫЙ БЛОК: Генерация страниц приложений БЕЗ пустых листов ---
            if self.attachments:
                is_multiple = len(self.attachments) > 1
                for idx, att in enumerate(self.attachments, 1):

                    # 1. Справа сверху: "Приложение N"
                    p_top = doc.add_paragraph()
                    p_top.alignment = WD_ALIGN_PARAGRAPH.RIGHT

                    # ЖЕСТКОЕ РЕШЕНИЕ: Говорим первому параграфу Приложения: "Начнись строго с новой страницы!"
                    # Это полностью игнорирует неудаляемый пустой хвост после таблицы подписи шаблона.
                    p_top.paragraph_format.page_break_before = True

                    run_top = p_top.add_run(
                        f"Приложение {idx}" if is_multiple else "Приложение"
                    )
                    run_top.font.name = "Arial"
                    run_top.font.size = Pt(11)

                    # 2. По центру: Название приложения
                    p_title = doc.add_paragraph()
                    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run_title = p_title.add_run(att["title"])
                    run_title.bold = True
                    run_title.font.name = "Arial"
                    run_title.font.size = Pt(14)
                    p_title.paragraph_format.space_before = Pt(12)
                    p_title.paragraph_format.space_after = Pt(18)

                    # 3. Текст приложения по ширине
                    p_text = doc.add_paragraph()
                    p_text.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    run_text = p_text.add_run(att["text"])
                    run_text.font.name = "Arial"
                    run_text.font.size = Pt(12)

            doc.save(output_path)
            QMessageBox.information(self, "Успех", f"Документ успешно сохранен!")

            if sys.platform == "win32":
                os.startfile(output_path)
            elif sys.platform == "darwin":
                os.system(f"open {output_path}")
            else:
                os.system(f"xdg-open {output_path}")

        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Произошла ошибка:\n{str(e)}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
