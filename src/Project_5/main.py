import os
import datetime
import zipfile
import rarfile
from docx import Document
import argparse

parser = argparse.ArgumentParser(description="Анализатор логов")
parser.add_argument(
    # Полный ключ параметра
    "--path",
    # Краткое имя параметра
    "-p",
    # Тип параметра
    type=str,
    # Значение по умолчанию
    default="",
    # Комментарий (показывается по ключу --help)
    help="Путь к анализируемой папке",
)
parser.add_argument(
    "--report",
    "-d",
    type=str,
    default="",
    help="Путь к выгружаемому отчёту",
)

arg_val = parser.parse_args()
path = arg_val.path
report = arg_val.report

class Scann():
    """Сканирование директории.

    Сканирование директории и формирование отчёта вформата DOCX.
    """  

    def __init__(self, path, doc, paragraph, fullpath):
        self.__dir = path            # Путь к папке которая будет прочитана
        self.__doc = doc             # Документ Word
        self.__paragraph = paragraph # Ссылка на параграф
        self.__fullpath = fullpath   # Полное имя директории    


    def dir(self):
        """Сканирование директории.

        Считывание корневой директории.
        """

        # Сначала выведем спсиок файлов
        for unit in os.scandir(self.__dir):
            if unit.is_file(): self.for_file(unit)

        # Выведем список директорий
        for unit in os.scandir(self.__dir):
            if unit.is_dir(): self.for_dir(unit)

    def for_file(self, unit):
        """Список файлов.

        Вывод списка файлов.
        """

        #Если это ZIP то выведим его содержимое
        parts = unit.name.rsplit('.', 1)
        if parts[1].lower() == "zip":

            for zip_unit in zipfile.ZipFile(unit.path, 'r').infolist():

                # Преобразование timestamp в дату
                mod_datetime = f"{zip_unit.date_time[0]}-{zip_unit.date_time[1]}-{zip_unit.date_time[2]}"

                if self.__paragraph == '':
                    self.__paragraph = self.__doc.add_paragraph()
                    self.__paragraph.add_run( f"{zip_unit.filename}\t{zip_unit.file_size}\t{mod_datetime}" )

                else: 
                    self.__paragraph.add_run( f"\n{zip_unit.filename}\t{zip_unit.file_size}\t{mod_datetime}" ) 

        #Если это RAR то выведим его содержимое
        elif parts[1].lower() == "rar":

            for rar_unit in rarfile.RarFile(unit.path, 'r').infolist():

                # Преобразование timestamp в дату
                mod_datetime = f"{rar_unit.date_time[0]}-{rar_unit.date_time[1]}-{rar_unit.date_time[2]}"

                if self.__paragraph == '':
                    self.__paragraph = self.__doc.add_paragraph()
                    self.__paragraph.add_run( f"{rar_unit.filename}\t{rar_unit.file_size}\t{mod_datetime}" )

                else: 
                    self.__paragraph.add_run( f"\n{rar_unit.filename}\t{rar_unit.file_size}\t{mod_datetime}" ) 
        else:

            # Преобразование timestamp в дату
            mod_datetime = datetime.date.fromtimestamp(unit.stat().st_atime)

            if self.__paragraph == '':
                self.__paragraph = self.__doc.add_paragraph()
                self.__paragraph.add_run( f"{unit.name}\t{unit.stat().st_size}\t{mod_datetime}" )

            else: 
                self.__paragraph.add_run( f"\n{unit.name}\t{unit.stat().st_size}\t{mod_datetime}" )   

    def for_dir(self, unit):
        """Список Директори.

        Вывод списка директорий и считывание их содержимого.
        """        

        # Имя директории с учетом родительской директории
        fullpath = self.__fullpath + '/' + unit.name
        self.__paragraph = self.__doc.add_paragraph()
        self.__paragraph.add_run( fullpath ).font.bold = True

        # Рекурсия (считывание содержимого)
        in_scann = Scann(unit.path, self.__doc, self.__paragraph, fullpath)
        in_scann.dir()



parts = report.rsplit('.', 1)
if len(parts) == 1:
    print("Указан путь без имени файла")
elif parts[1].lower() == "docx":

    # Документ Word
    doc = Document()
    doc.add_heading("Сканирование директории", 0)

    # Сформируем содержимое документа
    scann = Scann(path , doc, '', '')
    scann.dir()

    # Сохраним документ
    doc.save(report)
else:
    print("Укажите файл формата DOCX")