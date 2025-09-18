# Импортируем модули для создания интерфейса и работы с Word-документами
import tkinter as tk
from tkinter import messagebox
from docx import Document

# Функция для извлечения нужных разделов из исходного .docx по ключевым словам
def extract_sections(doc, keywords):
    result = []              # Список для хранения найденных параграфов
    capture = False          # Флаг захвата текста
    current_keyword = None   # Текущий активный раздел

    # Перебираем все параграфы документа
    for para in doc.paragraphs:
        text = para.text.strip()  # Удаляем пробелы

        # Проверяем начало и конец каждого раздела по ключевым словам
        for keyword in keywords:
            if keyword in text and not text.endswith("конец"):
                capture = True
                current_keyword = keyword
                result.append((para, keyword))  # Сохраняем параграф
                break
            elif keyword in text and text.endswith("конец") and capture and current_keyword == keyword:
                result.append((para, keyword))  # Добавляем завершающий параграф
                capture = False
                current_keyword = None
                break
        else:
            if capture:
                result.append((para, current_keyword))  # Добавляем текст внутри секции

    return result  # Возвращаем список выбранных параграфов

# Функция создания нового документа из выбранных разделов
def generate_doc():
    try:
        src_doc = Document("исходный.docx")  # Загружаем исходный документ
        dst_doc = Document()                 # Создаем новый пустой документ


        # ПРАВИТЬ
        selected_keywords = []              # Список выбранных разделов
        if var_a1.get():
            selected_keywords.append("a1")
        if var_a2.get():
            selected_keywords.append("a2")
        if var_a3.get():
            selected_keywords.append("a3")
        if var_a4.get():
            selected_keywords.append("a4")
        if var_a5.get():
            selected_keywords.append("a5")
        if var_a6.get():
            selected_keywords.append("a6")
        if var_a7.get():
            selected_keywords.append("a7")
        if var_a8.get():
            selected_keywords.append("a8")
        if var_a9.get():
            selected_keywords.append("a9")
        if var_b1.get():
            selected_keywords.append("b1")
        if var_b2.get():
            selected_keywords.append("b2")
        if var_b3.get():
            selected_keywords.append("b3")


        if not selected_keywords:

            # Если ничего не выбрано — предупреждение
            messagebox.showwarning("Внимание", "Выберите хотя бы один раздел.")
            return

        # Извлекаем текст из выбранных разделов
        sections = extract_sections(src_doc, selected_keywords)

        # Копируем текст и стили из исходного в новый документ
        for para, _ in sections:
            new_para = dst_doc.add_paragraph()
            for run in para.runs:
                new_run = new_para.add_run(run.text)
                new_run.bold = run.bold
                new_run.italic = run.italic
                new_run.underline = run.underline
                new_run.font.name = run.font.name
                new_run.font.size = run.font.size
                new_run.font.color.rgb = run.font.color.rgb if run.font.color else None

        dst_doc.save("готовый.docx")  # Сохраняем итоговый файл
        messagebox.showinfo("Готово", "Файл 'готовый.docx' успешно создан.")
    except Exception as e:
        # Показываем сообщение об ошибке, если что-то пошло не так
        messagebox.showerror("Ошибка", str(e))


# === Создание интерфейса ===
root = tk.Tk()                    # Главное окно
root.title("Exert")  # Заголовок окна
root.geometry("600x500")         # Размер окна

# Верхняя рамка с прокруткой
top_frame = tk.Frame(root)
top_frame.pack(fill="both", expand=True)

canvas = tk.Canvas(top_frame)    # Область прокрутки
scrollbar = tk.Scrollbar(top_frame, orient="vertical", command=canvas.yview)
scrollable_frame = tk.Frame(canvas)

# Обновляем область прокрутки при изменении содержимого
scrollable_frame.bind(
    "<Configure>",
    lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
)

# Встраиваем прокручиваемый фрейм внутрь канваса
canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)

canvas.pack(side="left", fill="both", expand=True)  # Размещение канваса
scrollbar.pack(side="right", fill="y")              # Размещение ползунка

# === Поддержка прокрутки колесиком ===
def _on_mouse_wheel(event):
    # Для Windows и Mac
    canvas.yview_scroll(int(-1*(event.delta/120)), "units")

def _on_mouse_wheel_linux(event):
    if event.num == 4:
        canvas.yview_scroll(-1, "units")
    elif event.num == 5:
        canvas.yview_scroll(1, "units")

canvas.bind_all("<MouseWheel>", _on_mouse_wheel)      # Windows, Mac
canvas.bind_all("<Button-4>", _on_mouse_wheel_linux)  # Linux (scroll up)
canvas.bind_all("<Button-5>", _on_mouse_wheel_linux)  # Linux (scroll down)
# === конец добавки ===


# ПРАВИТЬ
# Переменные для чекбоксов
var_a1 = tk.BooleanVar()
var_a2 = tk.BooleanVar()
var_a3 = tk.BooleanVar()
var_a4 = tk.BooleanVar()
var_a5 = tk.BooleanVar()
var_a6 = tk.BooleanVar()
var_a7 = tk.BooleanVar()
var_a8 = tk.BooleanVar()
var_a9 = tk.BooleanVar()
var_b1 = tk.BooleanVar()
var_b2 = tk.BooleanVar()
var_b3 = tk.BooleanVar()


# ПРАВИТЬ
# Подпись и чекбоксы для выбора разделов
tk.Label(scrollable_frame, text="Выберите необходимые параметры:").pack(anchor="w", pady=(5, 5))
tk.Checkbutton(scrollable_frame, text="1. Для всех зданий. Ширина коридора с учётом открытых дверей", variable=var_a1).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="2. Для всех зданий. Коридоры длиной более 60м", variable=var_a2).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="3. Для зданий Ф1.1. Ширина коридора с учётом открытых дверей", variable=var_a3).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="4. Для зданий больниц Ф1.1. Коридоры длиной более 42м", variable=var_a4).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="5. Для жилых зданий Ф1.3 Коридоры длиной более 30м", variable=var_a5).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="6. Для жилых здания Ф1.3 Ширина коридора в зависимости от длины \n6.1	Длина коридора до 40м \n6.2	Длина коридора более 40м", variable=var_a6).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="7. Для зданий Ф2.1 и залов в других зданиях, \nв соответствии с разделом 7.3 СП1. Ширина горизонтальных проходов \n(за исключением проходов между креслами и скамьями), пандусов и лестниц на трибунах", variable=var_a7).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="8. Для зданий Ф2.1 и залов в других зданиях, \nв соответствии с разделом 7.3 СП1.  Ширина эвакуационных люков трибун", variable=var_a8).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="9. Для зданий Ф2.1 и залов в других зданиях, \nв соответствии с разделом 7.3 СП1. \nШирина проходов в кинотеатре вместимостью более 100чел", variable=var_a9).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="10. Для зданий и сооружений Ф2.3 трибуны (залы) на открытом воздухе.\nШирина путей эвакуации на трибунах в зависимости от числа людей на трибунах", variable=var_b1).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="11. Для зданий и сооружений Ф2.3 трибуны (залы) на открытом воздухе. \nШирина путей эвакуации \n11.1 Горизонтальных проходов, пандусов и лестниц на трибунах \n11.2 Эвакуационных люков трибун", variable=var_b2).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="12. Для всех зданий и/или этажей в которых есть МГН. Ширина коридора для МГН", variable=var_b3).pack(anchor="w")

# Нижняя рамка — кнопка запуска
bottom_frame = tk.Frame(root)
bottom_frame.pack(fill="x", pady=10)

# Кнопка создания нового документа
tk.Button(bottom_frame, text="Создать готовый.docx", command=generate_doc,
          height=2, font=("Arial", 11, "bold")).pack()

# Запуск графического интерфейса
root.mainloop()

# Напоминание:
# Чтобы встроить иконку в .exe, используй:

# pyinstaller --onefile --noconsole --icon=icon.ico main.py
