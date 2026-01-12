import json
import os
from docx import Document
from docx.shared import Pt

# Создайте  json  файл  в  операционной  системе,  заполните  его  данными  с  сайта
# https://jsonplaceholder.typicode.com/todos/
# Прочитайте этот файл в массив python-словарей.
# Запишите каждый из этих словарей в отдельный json-файл.

# <----------ЧИТАЕМ ФАЙЛ JSON В PYTHON В МАССИВ СЛОВАРЕЙ-------------->

with open('data_from_site.json', "r", encoding="utf-8") as output:
    incoming_data = json.load(output)
    print(incoming_data)

# Создаю отдельную папку и меняю директорую для того, чтобы там создать отдельные файлы

os.makedirs('folder_for_dicts', exist_ok = True)
os.chdir('folder_for_dicts')

# #через цикл создаю отдельные файлы

for data in incoming_data:
    file_name = f'separate_file_{data['id']}.json'

    with open(file_name, "w", encoding="utf-8") as file:
        json.dump(data, file, indent=4, ensure_ascii=False)

# а) Создайте word файл в операционной системе, заполните его текстом «Hello Python».
# б) Прочитайте этот файл, только жирный текст в python-строку и выведите на экран.
# в) Создайте абзац с текстом и запишите это в новый word-файл, изменит шрифт и размер
# шрифта.

os.chdir('..')

my_doc = Document()
para = my_doc.add_paragraph()
para.add_run("Hello ")
bold_run = para.add_run("World")
bold_run.bold = True
my_doc.save("hello.docx")

read_doc = Document("hello.docx")

for text in read_doc.paragraphs:
    for run in text.runs:
        if run.bold:
            print(f'Жирный текст: {run.text}')

new_document = Document()
new_para = new_document.add_paragraph("Это новый текст обзаца. Меня зовут Руслан, я учусь программированию на Python")
style_for_text = new_para.runs[0]
style_for_text.bold = True
style_for_text.italic = True
style_for_text.name = "Arial"
style_for_text.size = Pt(16)
new_document.save("new_text.docx")



