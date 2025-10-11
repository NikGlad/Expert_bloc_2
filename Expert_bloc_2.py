import tkinter as tk
from tkinter import messagebox
from docx import Document


# === Функция для извлечения нужных разделов из исходного документа ===
def extract_sections(doc, keywords):
    """
    doc      : объект Document из библиотеки python-docx
    keywords : список ключевых слов разделов, которые нужно выбрать

    Функция возвращает список кортежей (параграф, ключевое слово),
    включающих текст выбранных разделов.
    """
    result = []
    capture = False  # Флаг: захватываем ли текст раздела
    current_keyword = None  # Текущее ключевое слово раздела
    for para in doc.paragraphs:
        text = para.text.strip()  # Убираем пробелы в начале и конце
        for keyword in keywords:
            # Начало раздела
            if keyword in text and not text.endswith("конец"):
                capture = True
                current_keyword = keyword
                result.append((para, keyword))
                break
            # Конец раздела
            elif keyword in text and text.endswith("конец") and capture and current_keyword == keyword:
                result.append((para, keyword))
                capture = False
                current_keyword = None
                break
        else:
            # Текст внутри выбранного раздела
            if capture:
                result.append((para, current_keyword))
    return result


# === Функция для генерации нового документа ===
def generate_doc():
    try:
        # Загружаем исходный документ
        src_doc = Document("исходный.docx")
        dst_doc = Document()  # Новый пустой документ
        selected_keywords = []  # Список выбранных разделов

        # --- Проверяем выбранные разделы A ---
        if var_a1.get(): selected_keywords.append("a1")
        if var_a2.get(): selected_keywords.append("a2")
        if var_a3.get(): selected_keywords.append("a3")
        if var_a4.get(): selected_keywords.append("a4")
        if var_a5.get(): selected_keywords.append("a5")
        # Раздел A6 с подопциями 6.1/6.2
        if var_a6.get():
            if var_a61.get():
                selected_keywords.append("a61")
            if var_a62.get():
                selected_keywords.append("a62")
            if not (var_a61.get() or var_a62.get()):
                messagebox.showwarning("Внимание", "Выберите хотя бы одну подопцию для раздела 6.")
                return
        if var_a7.get(): selected_keywords.append("a7")
        if var_a8.get(): selected_keywords.append("a8")
        if var_a9.get(): selected_keywords.append("a9")

        # --- Проверяем выбранные разделы B ---
        if var_b1.get(): selected_keywords.append("b1")
        # Раздел B2 с подопциями B21/B22
        if var_b2.get():
            if var_b21.get():
                selected_keywords.append("b21")  # Ключ для поиска в docx
            if var_b22.get():
                selected_keywords.append("b22")
            if not (var_b21.get() or var_b22.get()):
                messagebox.showwarning("Внимание", "Выберите хотя бы одну подопцию для раздела 11.")
                return
        if var_b3.get(): selected_keywords.append("b3")

        # Если ничего не выбрано, предупреждаем пользователя
        if not selected_keywords:
            messagebox.showwarning("Внимание", "Выберите хотя бы один раздел.")
            return

        # Получаем все параграфы выбранных разделов
        sections = extract_sections(src_doc, selected_keywords)

        # Копируем текст и стили из исходного документа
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

        # Сохраняем итоговый документ
        dst_doc.save("готовый.docx")
        messagebox.showinfo("Готово", "Файл 'готовый.docx' успешно создан.")

    except Exception as e:
        # В случае ошибки показываем сообщение
        messagebox.showerror("Ошибка", str(e))


# === Создание интерфейса ===
root = tk.Tk()
root.title("Exert")
root.geometry("600x500")

# --- Верхняя область с прокруткой ---
top_frame = tk.Frame(root)
top_frame.pack(fill="both", expand=True)

canvas = tk.Canvas(top_frame)
scrollbar = tk.Scrollbar(top_frame, orient="vertical", command=canvas.yview)
scrollable_frame = tk.Frame(canvas)

# Обновляем область прокрутки при изменении содержимого
scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

# Встраиваем прокручиваемый фрейм внутрь canvas
canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)
canvas.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")


# --- Поддержка прокрутки колесиком мыши ---
def _on_mouse_wheel(event):
    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")


def _on_mouse_wheel_linux(event):
    if event.num == 4:
        canvas.yview_scroll(-1, "units")
    elif event.num == 5:
        canvas.yview_scroll(1, "units")


canvas.bind_all("<MouseWheel>", _on_mouse_wheel)
canvas.bind_all("<Button-4>", _on_mouse_wheel_linux)
canvas.bind_all("<Button-5>", _on_mouse_wheel_linux)

# === Переменные для чекбоксов ===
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
var_a61 = tk.BooleanVar()  # 6.1
var_a62 = tk.BooleanVar()  # 6.2
var_b21 = tk.BooleanVar()  # 11.1
var_b22 = tk.BooleanVar()  # 11.2

# === Чекбоксы A1-A5 ===
tk.Label(scrollable_frame, text="Выберите необходимые параметры:").pack(anchor="w", pady=(5, 5))
tk.Checkbutton(scrollable_frame, text="1. Для всех зданий. Ширина коридора с учётом открытых дверей",
               variable=var_a1).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="2. Для всех зданий. Коридоры длиной более 60м", variable=var_a2).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="3. Для зданий Ф1.1. Ширина коридора с учётом открытых дверей",
               variable=var_a3).pack(anchor="w")
tk.Checkbutton(scrollable_frame, text="4. Для зданий больниц Ф1.1. Коридоры длиной более 42м", variable=var_a4).pack(
    anchor="w")
tk.Checkbutton(scrollable_frame, text="5. Для жилых зданий Ф1.3 Коридоры длиной более 30м", variable=var_a5).pack(
    anchor="w")

# === Чекбокс A6 с подопциями 6.1/6.2 ===
check_a6 = tk.Checkbutton(scrollable_frame, text="6. Для жилых здания Ф1.3 Ширина коридора в зависимости от длины",
                          variable=var_a6)
check_a6.pack(anchor="w")

frame_a6_options = tk.Frame(scrollable_frame)
tk.Checkbutton(frame_a6_options, text="6.1 Длина коридора до 40м", variable=var_a61).pack(anchor="w")
tk.Checkbutton(frame_a6_options, text="6.2 Длина коридора более 40м", variable=var_a62).pack(anchor="w")
frame_a6_options.pack_forget()  # Скрываем по умолчанию


def toggle_a6_options():
    """Показываем или скрываем подопции для раздела 6"""
    if var_a6.get():
        frame_a6_options.pack(after=check_a6, anchor="w", padx=30, pady=(0, 5))
    else:
        frame_a6_options.pack_forget()
        var_a61.set(False)
        var_a62.set(False)


check_a6.config(command=toggle_a6_options)

# === Чекбоксы A7-A9 ===
tk.Checkbutton(scrollable_frame,
               text="7. Для зданий Ф2.1 и залов в других зданиях, \nв соответствии с разделом 7.3 СП1. Ширина горизонтальных проходов \n(за исключением проходов между креслами и скамьями), пандусов и лестниц на трибунах",
               variable=var_a7).pack(anchor="w")
tk.Checkbutton(scrollable_frame,
               text="8. Для зданий Ф2.1 и залов в других зданиях, \nв соответствии с разделом 7.3 СП1.  Ширина эвакуационных люков трибун",
               variable=var_a8).pack(anchor="w")
tk.Checkbutton(scrollable_frame,
               text="9. Для зданий Ф2.1 и залов в других зданиях, \nв соответствии с разделом 7.3 СП1. \nШирина проходов в кинотеатре вместимостью более 100чел",
               variable=var_a9).pack(anchor="w")

# === Чекбокс B1 ===
tk.Checkbutton(scrollable_frame,
               text="10. Для зданий и сооружений Ф2.3 трибуны (залы) на открытом воздухе.\nШирина путей эвакуации на трибунах в зависимости от числа людей на трибунах",
               variable=var_b1).pack(anchor="w")

# === Чекбокс B2 с подопциями B21/B22 ===
check_b2 = tk.Checkbutton(scrollable_frame,
                          text="11. Для зданий и сооружений Ф2.3 трибуны (залы) на открытом воздухе. \nШирина путей эвакуации",
                          variable=var_b2)
check_b2.pack(anchor="w")

frame_b2_options = tk.Frame(scrollable_frame)
tk.Checkbutton(frame_b2_options, text="11.1 Горизонтальных проходов, пандусов и лестниц на трибунах",
               variable=var_b21).pack(anchor="w")
tk.Checkbutton(frame_b2_options, text="11.2 Эвакуационных люков трибун", variable=var_b22).pack(anchor="w")
frame_b2_options.pack_forget()


def toggle_b2_options():
    """Показываем или скрываем подопции для раздела 11"""
    if var_b2.get():
        frame_b2_options.pack(after=check_b2, anchor="w", padx=30, pady=(0, 5))
    else:
        frame_b2_options.pack_forget()
        var_b21.set(False)
        var_b22.set(False)


check_b2.config(command=toggle_b2_options)

# === Чекбокс B3 ===
tk.Checkbutton(scrollable_frame, text="12. Для всех зданий и/или этажей в которых есть МГН. Ширина коридора для МГН",
               variable=var_b3).pack(anchor="w")

# === Кнопка генерации документа ===
bottom_frame = tk.Frame(root)
bottom_frame.pack(fill="x", pady=10)
tk.Button(bottom_frame, text="Создать готовый.docx", command=generate_doc, height=2, font=("Arial", 11, "bold")).pack()

# === Запуск интерфейса ===
root.mainloop()
