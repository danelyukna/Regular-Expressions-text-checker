
import pandas as pd
from customtkinter import *
from PIL import Image
import fitz
import tkinter as tk
from tkinter import filedialog
import re
import comtypes.client


file_path = ""


def process_pdf_file(filepath):

    text_edit.delete("1.0", tk.END)
    text_edit.insert(tk.END, "Проверка")

    filepath_exp = os.path.dirname(filepath)
    new_filename = "Проверено_Стандартом.pdf"
    new_filename_xl = "Проверено_Стандартом.xlsx"
    output_pdf = os.path.join(filepath_exp, new_filename)
    output_xls = os.path.join(filepath_exp, new_filename_xl)

    doc = fitz.open(filepath)
    table_data = []

    # блок проверок
    for page_num in range(len(doc)):
        page = doc[page_num]
        text = page.get_text()

        text_count = 0
        patterns_count = 0

        # Пул паттернов. Убедитесь, что они покрывают все случаи
        start_1 = r'(?i:в(о|)|за|в\s+течени\w+|по\s+итог\w+)'
        year_1 = r'г(\.|г)'
        year_2 = r'год(а|у|ом|е|)'
        months = r'(январ\w*|феврал\w*|март\w*|апрел\w*|ма(я|е)|июн\w*|июл\w*|август\w*|сентяб\w*|октяб\w*|нояб\w*|декаб\w*)'
        quarter = r'(\d{1}|V|IV|I+)'
        dash = r'(-|–|—)'
        start_symbols = r'(?=\s|\b|\W)'
        end_symbols = r'(?=\s|\b)'

        # не все конструкции имеют вводный предлог и тд. посмотреть где добавить/оптимизировать
        patterns = [
            start_symbols + r'(?i:\d{1,2}|в|за)\s+' + months + r'\s+\d{4}\s+' + year_2 + end_symbols,
            start_symbols + start_1 + r'\s+\d{1,2}\s+(месяц\w*|полугод\w*|квартал\w*)\s+\d{4}\s+' + year_1 + end_symbols,
            start_symbols + start_1 + r'\s+\d{4}\s*' + dash + r'\s*\d{4}\s+' + year_1 + end_symbols,
            start_symbols + start_1 + r'\s+' + quarter + r'\s+(полугоди\w|квартал\w*)\s+\d{4}\s+' + year_2 + end_symbols,
            start_symbols + start_1 + r'\s+' + months + r'\s*' + dash + r'\s*' + months + r'\s+\d{4}\s+' + year_2 + end_symbols,
            start_symbols + quarter + dash + quarter + r'\s+кварталы\s+\d{4}\s+' + year_2 + end_symbols,
            start_symbols + start_1 + r'\s+\d{4}\s+' + year_1 + end_symbols,
            start_symbols + r'\d{2}\.\d{2}\.\d{4}\s+' + year_2 + end_symbols,
            start_symbols + r'(?i:с)\s+\d{4}\s+по\s+\d{4}\s+' + year_1 + end_symbols,
        ]

        # Поиск и выделение найденных паттернов желтым цветом
        for pattern in patterns:
            matches = re.finditer(pattern, text, re.MULTILINE)
            for match in matches:
                for rect in page.search_for(match.group()):
                    annot = page.add_highlight_annot(rect)
                    annot.set_colors(stroke=(1, 0.5, 0.5))
                    annot.update()

        for pattern in patterns:
            matches = re.finditer(pattern, text)
            patterns_count += len(list(matches))

        # продумать прерку на форамт тире,- -- и тд, возможно в паттернах
        patterns_abr = [r'\b(?i:ед)\b(?!\.)']

        # Поиск и выделение найденных паттернов желтым цветом
        for pattern in patterns_abr:
            matches = re.finditer(pattern, text, re.MULTILINE)
            for match in matches:
                for rect in page.search_for(match.group()):
                    annot = page.add_highlight_annot(rect)
                    annot.set_colors(stroke=(1, 1, 0.5))
                    annot.update()

        for pattern in patterns_abr:
            matches = re.finditer(pattern, text)
            text_count += len(list(matches))

        table_data.append([page_num + 1, text_count, patterns_count])

    doc.save(output_pdf)
    excelled = pd.DataFrame(table_data, columns=["Номер страницы", "Ошибки в сокращениях", "Ошибки в написании дат"])
    excelled.to_excel(output_xls)

    text_edit.delete("1.0", tk.END) # выводимый после проверки текст
    text_edit.insert(tk.END, "Проверка завершена, прверенный PDF находится в папке исходного файла")


def convert_pptx_to_pdf(pptx_filepath):
    text_edit.delete("1.0", tk.END)
    text_edit.insert(tk.END, "конвертация в PDF")
    pptx_file = comtypes.client.CreateObject("PowerPoint.Application")
    presentation = pptx_file.Presentations.Open(pptx_filepath)
    pdf_filepath = pptx_filepath.replace(".pptx", ".pdf")
    presentation.SaveAs(pdf_filepath, 32)
    presentation.Close()
    pptx_file.Quit()
    return pdf_filepath


def choose_file():
    global file_path
    file_path = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf"), ("PPTX files", "*.pptx")])

    if file_path.endswith(".pptx"):
        file_path = convert_pptx_to_pdf(file_path)

    text_edit.delete("1.0", tk.END)
    text_edit.insert(tk.END, file_path)


def start_processing():
    global file_path
    if not file_path:
        text_edit.delete("1.0", tk.END)
        text_edit.insert(tk.END, "Файл не выбран.")
        return

    process_pdf_file(file_path)
    # df = process_pdf_file(file_path)
    # print(df)


# блок визуализации
app = CTk()
app.title('Стандарт') # название приложения
app.geometry("600x480") #фиксируем размер окна
app.resizable(0, 0) #запрещаем ресазинг (тк фиксированная привязка элементов и размеры шрифтов)

# вызываем фото филлер дял левой стороны
side_img_data = Image.open("Robo.png")
Background_color = "#86BBD8"
txt_clr = "#2F4858"
side_img = CTkImage(dark_image=side_img_data, light_image=side_img_data, size=(300, 470))

# задаем общие параметры левого вложенного окна
CTkLabel(master=app, text="", image=side_img).pack(expand=False, side="left")
frame = CTkFrame(master=app, width=280, height=460, fg_color="#ffffff")
frame.pack_propagate(0)
frame.place(x=310, y=10)

# добавляем фиксированные текстовые элементы
CTkLabel(master=frame, text="Добро пожаловать              к помошнику «Стандарт»", wraplength=200,
         text_color=txt_clr, anchor='center', justify="center", font=("Montserrat", 15, 'bold')).pack(anchor="n", pady=(40, 0), padx=(0, 0))
CTkLabel(master=frame, text="Укажите PDF файл для обработки", wraplength=200,
         text_color=txt_clr, anchor='center', justify="center", font=("Montserrat", 13)).pack(anchor="n", pady=(20, 0), padx=(0, 0))

# кнопка выбора пути к файлу
choose_file_button = CTkButton(master=frame, text="Выбрать файл", fg_color="#2F4858", hover_color="#86BBD8",
                               font=("Montserrat", 12, 'bold'), text_color="#FFFFFF", width=225, command=choose_file) #command=choose_file ,бинд на функцию выбора
choose_file_button.pack(anchor="n", pady=(25, 0))

process_button = CTkButton(master=frame, text="Проверить", fg_color="#2F4858", hover_color="#86BBD8",
                           font=("Montserrat", 12, 'bold'), text_color="#FFFFFF", width=225, command=start_processing)
process_button.pack(anchor="n", pady=(20, 0))

text_edit = CTkTextbox(master=frame, width=225, height=100, fg_color="#EEEEEE", bg_color="#2F4858",
                       font=("Arial", 12), text_color=txt_clr, wrap=tk.WORD, border_color=txt_clr, border_width=2)
text_edit.pack(anchor="n", pady=(20, 0))

CTkLabel(master=frame, text="*Результат проверки сохранятеся в папку                   с исходным файлом  ", wraplength=250,
         text_color=txt_clr, anchor='center', justify="left", font=("Montserrat", 10, 'bold')).pack(anchor="w", pady=(30, 0), padx=(10, 0))
CTkLabel(master=frame, text="**Нашли ошибку в работе приложения?                  Сообщите о ней https://t.me/danelyuk_na !  ", wraplength=250,
         text_color=txt_clr, anchor='center', justify="left", font=("Montserrat", 10)).pack(anchor="w", pady=(1, 0), padx=(10, 0))
app.mainloop()
