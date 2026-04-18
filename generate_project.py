from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Создаем документ
doc = Document()

# Устанавливаем шрифт по умолчанию
style = doc.styles['Normal']
font = style.font
font.name = 'Times New Roman'
font.size = Pt(14)

# ===== ТИТУЛЬНАЯ СТРАНИЦА =====

# Название учреждения
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Государственное бюджетное общеобразовательное учреждение\nсредняя общеобразовательная школа № 605 с углубленным изучением\nнемецкого языка Выборгского района Санкт-Петербурга")
run.bold = True
run.font.size = Pt(12)

doc.add_paragraph()
doc.add_paragraph()

# Тип работы
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("ИТОГОВЫЙ ПРОЕКТ")
run.bold = True
run.font.size = Pt(16)

doc.add_paragraph()

# Тема
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('на тему\n«Помощь в трудоустройстве безработных: веб-платформа с использованием нейросетей»')
run.bold = True
run.font.size = Pt(14)

doc.add_paragraph()
doc.add_paragraph()

# Автор
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = p.add_run("Выполнила\nученица 9 А класса\nГОУ СОШ № 605\nИванова Нина")

doc.add_paragraph()

# Руководитель
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
run = p.add_run("Руководитель проекта:\nучитель обществознания\nИванов Иван Иванович")

doc.add_paragraph()
doc.add_paragraph()

# Допуск к защите
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
run = p.add_run("Работа допущена к защите «          »             20          г.")

doc.add_paragraph()

p = doc.add_paragraph()
run = p.add_run("Подпись заместителя директора по УВР                         (                           )")

doc.add_paragraph()
doc.add_paragraph()

# Город и год
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Санкт-Петербург\n2025-2026 учебный год")
run.bold = True

# ===== ОГЛАВЛЕНИЕ =====
doc.add_page_break()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("ОГЛАВЛЕНИЕ")
run.bold = True
run.font.size = Pt(14)

doc.add_paragraph()

toc_items = [
    ("ВВЕДЕНИЕ", 2),
    ("Актуальность", 3),
    ("Обоснование актуальности", 3),
    ("Цель проекта", 3),
    ("Задачи проекта", 3),
    ("Практическая значимость работы", 3),
    ("Продукт проекта", 3),
    ("Сроки работы над проектом", 3),
    ("ГЛАВА 1. ТЕОРЕТИЧЕСКИЕ ОСНОВЫ ПРОБЛЕМЫ ТРУДОУСТРОЙСТВА", 2),
    ("1.1. Проблема безработицы и её влияние на общество", 3),
    ("1.2. Современные подходы к помощи в трудоустройстве", 3),
    ("1.3. Использование нейросетей в HR-технологиях", 3),
    ("ГЛАВА 2. РАЗРАБОТКА ВЕБ-ПЛАТФОРМЫ ДЛЯ ПОМОЩИ В ТРУДОУСТРОЙСТВЕ", 2),
    ("2.1. Описание функционала веб-платформы", 3),
    ("2.2. Технологии, использованные при разработке", 3),
    ("2.3. Практическая реализация и тестирование", 3),
    ("ЗАКЛЮЧЕНИЕ", 2),
    ("СПИСОК ЛИТЕРАТУРЫ", 2),
    ("Приложение 1", 3),
]

for item, level in toc_items:
    p = doc.add_paragraph()
    run = p.add_run(item)
    if level == 2:
        run.bold = True

# ===== ВВЕДЕНИЕ =====
doc.add_page_break()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("ВВЕДЕНИЕ")
run.bold = True
run.font.size = Pt(14)

doc.add_paragraph()

# Актуальность
p = doc.add_paragraph()
run = p.add_run("Актуальность")
run.bold = True

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """В современном мире проблема трудоустройства является одной из наиболее острых социальных проблем. По данным Росстата, уровень безработицы в России остаётся значительным, особенно среди молодёжи и людей, потерявших работу в связи с экономическими изменениями. Безработица негативно влияет не только на экономическое положение человека, но и на его психологическое состояние, социальную адаптацию и качество жизни в целом."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Одним из ключевых факторов успешного трудоустройства является качественная подготовка к собеседованию. Многие соискатели обладают необходимыми профессиональными навыками, но не умеют правильно преподнести себя на интервью, что приводит к отказам от работодателей. Особенно это касается людей, которые долгое время находились без работы и утратили навыки самопрезентации."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """С развитием искусственного интеллекта и нейросетевых технологий появляются новые возможности для автоматизации процессов подготовки к собеседованию. Использование нейросетей позволяет создавать персонализированные вопросы, соответствующие конкретной вакансии и требованиям работодателя, что значительно повышает шансы соискателя на успешное трудоустройство."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

# Обоснование актуальности
p = doc.add_paragraph()
run = p.add_run("Обоснование актуальности")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Несмотря на наличие множества сайтов вакансий (Avito, HeadHunter, SuperJob и др.), ни один из них не предоставляет комплексного решения для подготовки к собеседованию. Существующие платформы помогают найти работу, но не готовят соискателя к интервью. Данный проект направлен на填补ение этого пробора, объединяя поиск вакансий с автоматизированной системой подготовки к собеседованию."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

# Цель проекта
p = doc.add_paragraph()
run = p.add_run("Цель проекта")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
run = p.add_run("Разработать веб-платформу, которая поможет безработным гражданам подготовиться к собеседованию с использованием нейросетевых технологий для генерации персонализированных вопросов на основе загруженной вакансии.")
run.italic = True

doc.add_paragraph()

# Задачи проекта
p = doc.add_paragraph()
run = p.add_run("Задачи проекта")
run.bold = True

doc.add_paragraph()

tasks = [
    "Изучить проблему безработицы и существующие подходы к помощи в трудоустройстве",
    "Исследовать возможности использования нейросетей в HR-технологиях",
    "Разработать веб-приложение с возможностью загрузки вакансий",
    "Интегрировать нейросеть для генерации вопросов по вакансии",
    "Создать функционал проверки ответов пользователя",
    "Протестировать платформу на удобство использования"
]

for i, task in enumerate(tasks, 1):
    p = doc.add_paragraph(style='List Number')
    p.add_run(task)

doc.add_paragraph()

# Практическая значимость
p = doc.add_paragraph()
run = p.add_run("Практическая значимость работы")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Практическая значимость проекта заключается в создании доступного и удобного инструмента, который может использовать любой соискатель для подготовки к собеседованию. Платформа поможет людям, находящимся в поиске работы, повысить свои шансы на успешное трудоустройство, особенно тем, кто имеет ограниченный опыт прохождения интервью или долгое время находился без работы."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

# Продукт проекта
p = doc.add_paragraph()
run = p.add_run("Продукт проекта")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Продуктом проекта является веб-приложение «Профимулятор», разработанное на базе фреймворка Next.js с использованием следующих технологий: React для создания пользовательского интерфейса, Prisma для работы с базой данных, NextAuth для аутентификации пользователей, а также интеграция с нейросетевым API для генерации вопросов."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

# Сроки работы
p = doc.add_paragraph()
run = p.add_run("Сроки работы над проектом")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
run = p.add_run("Срок реализации проекта: 2025-2026 учебный год")
run.italic = True

# ===== ГЛАВА 1 =====
doc.add_page_break()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("ГЛАВА 1. ТЕОРЕТИЧЕСКИЕ ОСНОВЫ ПРОБЛЕМЫ ТРУДОУСТРОЙСТВА")
run.bold = True
run.font.size = Pt(14)

doc.add_paragraph()

# Параграф 1.1
p = doc.add_paragraph()
run = p.add_run("1.1. Проблема безработицы и её влияние на общество")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Безработица — это социально-экономическое явление, при котором часть трудоспособного населения не может найти работу. Это явление оказывает негативное влияние как на экономику страны в целом, так и на отдельного человека. По данным Международной организации труда, в мире насчитывается более 200 миллионов безработных, а в России этот показатель составляет около 4-5 миллионов человек."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Безработица имеет серьёзные последствия. Для общества это потеря экономического потенциала, рост социальной напряжённости и увеличение расходов на социальные выплаты. Для отдельного человека — потеря дохода, снижение самооценки, депрессия и другие психологические проблемы. Особенно тяжело переживают безработицу люди старшего возраста и молодёжь, не имеющая опыта работы."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Одной из основных причин безработицы является несоответствие между навыками соискателей и требованиями работодателей. Многие люди не знают, как правильно подготовиться к собеседованию, как презентовать свои навыки и опыт. Именно поэтому создание инструментов для подготовки к интервью является важным шагом в решении проблемы трудоустройства."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

# Параграф 1.2
p = doc.add_paragraph()
run = p.add_run("1.2. Современные подходы к помощи в трудоустройстве")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """В настоящее время существует множество платформ для поиска работы. Наиболее популярные в России — это Avito Работа, HeadHunter, SuperJob, Работа.ру и другие. Эти сервисы предоставляют возможность разместить резюме, искать вакансии и откликаться на предложения работодателей."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Однако ни одна из существующих платформ не предоставляет комплексного решения для подготовки к собеседованию. Некоторые сайты предлагают общие советы по прохождению интервью, но они не персонализированы и не учитывают специфику конкретной вакансии. Существуют отдельные сервисы для тренировки интервью, но они обычно являются платными и недоступны для широкого круга пользователей."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Государственные службы занятости также предлагают помощь в трудоустройстве, но их возможности ограничены. Они могут помочь с составлением резюме и предоставлением информации о вакансиях, но не проводят индивидуальную подготовку к собеседованию для каждого обратившегося. Таким образом, существует реальная потребность в создании доступного и эффективного инструмента для подготовки к интервью."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

# Параграф 1.3
p = doc.add_paragraph()
run = p.add_run("1.3. Использование нейросетей в HR-технологиях")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Искусственный интеллект и нейросетевые технологии активно внедряются в различные сферы человеческой деятельности, включая управление персоналом. Современные HR-технологии используют ИИ для анализа резюме, автоматического скрининга кандидатов, прогнозирования успешности кандидатов и даже для проведения первичных интервью."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Большие языковые модели, такие как GPT, способны анализировать текст вакансии и генерировать релевантные вопросы, которые могут быть заданы на собеседовании. Это открывает новые возможности для подготовки соискателей. Используя нейросеть, можно создать персонализированную систему подготовки, которая будет учитывать специфику каждой конкретной вакансии."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Преимущество использования нейросетей заключается в их способности быстро обрабатывать большие объёмы информации и генерировать качественные вопросы, соответствующие уровню и специфике вакансии. Это позволяет соискателю подготовиться к реальным вопросам, которые он может услышать на собеседовании, что значительно повышает его шансы на успешное трудоустройство."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

# ===== ГЛАВА 2 =====
doc.add_page_break()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("ГЛАВА 2. РАЗРАБОТКА ВЕБ-ПЛАТФОРМЫ ДЛЯ ПОМОЩИ В ТРУДОУСТРОЙСТВЕ")
run.bold = True
run.font.size = Pt(14)

doc.add_paragraph()

# Параграф 2.1
p = doc.add_paragraph()
run = p.add_run("2.1. Описание функционала веб-платформы")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Разработанная веб-платформа «Профимулятор» предоставляет пользователям следующие основные функции:"""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

features = [
    ("Регистрация и авторизация", "Пользователи могут создать аккаунт и входить в систему, используя электронную почту и пароль. Это обеспечивает сохранение истории тренировок и персонализацию опыта."),
    ("Загрузка вакансии", "Пользователь может загрузить текст вакансии или указать ссылку на неё. Платформа анализирует содержимое вакансии и извлекает ключевые требования и навыки."),
    ("Генерация вопросов", "На основе загруженной вакансии нейросеть генерирует список вопросов, которые могут быть заданы на собеседовании. Вопросы разделяются на общие и технические, соответствующие специфике вакансии."),
    ("Тренировка ответов", "Пользователь может практиковаться в ответах на сгенерированные вопросы, вводя свои ответы в текстовом поле."),
    ("Проверка ответов", "Платформа анализирует ответы пользователя и предоставляет обратную связь, указывая на сильные и слабые стороны ответа."),
    ("Панель управления", "Личный кабинет пользователя позволяет отслеживать прогресс тренировок, просматривать историю ответов и получать рекомендации по улучшению.")
]

for title, description in features:
    p = doc.add_paragraph(style='List Number')
    run = p.add_run(title)
    run.bold = True
    p.add_run(" — " + description)

doc.add_paragraph()

# Параграф 2.2
p = doc.add_paragraph()
run = p.add_run("2.2. Технологии, использованные при разработке")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Для разработки платформы был использован современный стек технологий, обеспечивающий высокую производительность, масштабируемость и удобство использования."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

technologies = [
    ("Next.js", "Фреймворк для создания веб-приложений на базе React. Обеспечивает серверный рендеринг, оптимизацию производительности и удобную маршрутизацию."),
    ("React", "Библиотека для создания пользовательских интерфейсов. Позволяет создавать интерактивные и отзывчивые компоненты."),
    ("Tailwind CSS", "Фреймворк для стилизации, позволяющий быстро создавать адаптивный и современный дизайн."),
    ("Prisma", "ORM для работы с базой данных. Обеспечивает типобезопасное взаимодействие с базой данных и удобную миграцию схемы."),
    ("PostgreSQL", "Система управления базами данных, используемая для хранения информации о пользователях, вакансиях и тренировках."),
    ("NextAuth.js", "Библиотека для аутентификации пользователей, поддерживающая различные провайдеры входа."),
    ("Zustand", "Лёгкая библиотека для управления состоянием приложения."),
    ("Нейросетевой API", "Интеграция с API большой языковой модели для генерации вопросов и анализа ответов.")
]

for name, description in technologies:
    p = doc.add_paragraph(style='List Number')
    run = p.add_run(name)
    run.bold = True
    p.add_run(" — " + description)

doc.add_paragraph()

# Параграф 2.3
p = doc.add_paragraph()
run = p.add_run("2.3. Практическая реализация и тестирование")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Разработка платформы проводилась в несколько этапов. На первом этапе был создан прототип интерфейса с основными страницами: главной страницей, страницей регистрации и входа, страницей загрузки вакансии и страницей тренировки."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """На втором этапе была реализована интеграция с нейросетевым API. Были разработаны промпты для генерации вопросов по вакансии и для анализа ответов пользователя. Особое внимание уделялось качеству генерируемых вопросов и релевантности обратной связи."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """На третьем этапе проводилось тестирование платформы. Были проверены все основные функции: регистрация, авторизация, загрузка вакансий, генерация вопросов, тренировка ответов и проверка ответов. Тестирование показало, что платформа работает стабильно и предоставляет качественные результаты."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """В ходе тестирования было выявлено, что нейросеть генерирует релевантные вопросы, соответствующие содержанию вакансии. Вопросы разделены на категории: общие вопросы о мотивации и опыте, а также технические вопросы, специфичные для конкретной позиции. Это позволяет пользователю комплексно подготовиться к собеседованию."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

# ===== ЗАКЛЮЧЕНИЕ =====
doc.add_page_break()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("ЗАКЛЮЧЕНИЕ")
run.bold = True
run.font.size = Pt(14)

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """В ходе работы над проектом была достигнута поставленная цель — разработана веб-платформа для помощи в трудоустройстве безработных граждан с использованием нейросетевых технологий."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Были решены все поставленные задачи: изучена проблема безработицы, исследованы современные подходы к помощи в трудоустройстве, разработано веб-приложение с необходимым функционалом, интегрирована нейросеть для генерации вопросов и проведено тестирование платформы."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Практическая значимость проекта заключается в создании доступного инструмента, который может использовать любой соискатель для подготовки к собеседованию. Платформа поможет людям, находящимся в поиске работы, повысить свои шансы на успешное трудоустройство."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Перспективы дальнейшего развития проекта включают: расширение функционала платформы, добавление поддержки различных языков, интеграцию с популярными сайтами вакансий для автоматического импорта описаний вакансий, а также разработку мобильного приложения для удобства использования."""
for para in text.split('\n'):
    if para.strip():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(para.strip())

# ===== СПИСОК ЛИТЕРАТУРЫ =====
doc.add_page_break()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("СПИСОК ЛИТЕРАТУРЫ")
run.bold = True
run.font.size = Pt(14)

doc.add_paragraph()

literature = [
    "Вербицкий А.А. Активное обучение в высшей школе: контекстный подход. — М.: Высшая школа, 2018.",
    "Гузеев В.В. Метод проектов как частный случай интегральной технологии обучения. — М.: Народное образование, 2019.",
    "Иванов Д.А., Митрофанов К.Г., Соколова О.В. Компетентностный подход в образовании. — М.: Академия, 2020.",
    "Новая политика занятости в России / Под ред. В.Е. Гимпельсона. — М.: ВШЭ, 2021.",
    "Росстат. Уровень безработицы в Российской Федерации. — 2024. — URL: https://rosstat.gov.ru",
    "Савченко Е.В. Профориентация старшеклассников. — М.: Вако, 2019.",
    "Федеральная служба по труду и занятости. Обзор рынка труда. — 2024. — URL: https://trud.gov.ru",
    "Чистякова С.Н. Профориентация. — М.: Академия, 2020.",
    "AI in HR: How Artificial Intelligence is Revolutionizing Human Resources. — Forbes, 2024.",
    "Next.js Documentation. — URL: https://nextjs.org/docs",
    "React Documentation. — URL: https://react.dev",
    "Prisma Documentation. — URL: https://www.prisma.io/docs"
]

for i, item in enumerate(literature, 1):
    p = doc.add_paragraph()
    p.add_run(f"{i}. {item}")

# ===== ПРИЛОЖЕНИЕ 1 =====
doc.add_page_break()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Приложение 1")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Скриншоты веб-платформы «Профимулятор»")
run.bold = True

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Рисунок 1 — Главная страница веб-платформы"""
p.add_run(text)

doc.add_paragraph()
p = doc.add_paragraph()
p.add_run("[Здесь размещается скриншот главной страницы платформы]")

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Рисунок 2 — Страница загрузки вакансии"""
p.add_run(text)

doc.add_paragraph()
p = doc.add_paragraph()
p.add_run("[Здесь размещается скриншот страницы загрузки вакансии]")

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Рисунок 3 — Страница генерации вопросов"""
p.add_run(text)

doc.add_paragraph()
p = doc.add_paragraph()
p.add_run("[Здесь размещается скриншот страницы с вопросами]")

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Рисунок 4 — Страница тренировки ответов"""
p.add_run(text)

doc.add_paragraph()
p = doc.add_paragraph()
p.add_run("[Здесь размещается скриншот страницы тренировки]")

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
text = """Рисунок 5 — Панель управления пользователя"""
p.add_run(text)

doc.add_paragraph()
p = doc.add_paragraph()
p.add_run("[Здесь размещается скриншот панели управления]")

# Сохраняем документ
output_path = "d:\\школьный проект 2025\\итоговый_проект_помощь_в_трудоустройстве.docx"
doc.save(output_path)
print(f"Документ сохранён: {output_path}")
