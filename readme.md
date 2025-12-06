# HSE Study Help Bot



**HSE Study Help** — это телеграм-бот, созданный для помощи студентам и сотрудникам НИУ ВШЭ. Бот использует генеративную и NLP модель для ответа на вопросы и поддерживает механизмы сохранения данных пользователей, логирования и сбора необходимых данных для работы с ИИ.

## 🔗 Ссылка на бота

[@hse\_stud\_help\_bot](https://t.me/hse_stud_help_bot)

## 🚀 Основные возможности

- Отправка запросов к генеративной модели и получение ответов
- Логирование взаимодействий
- Сохранение данных пользователей
- Гибкая настройка и адаптация под задачи студентов

## 🛠️ Технологический стек

- **Язык**: Python
- **Фреймворк**: aiogram 3.0
- **Логирование**: встроенные механизмы Python

## 📌 Установка и запуск

1. **Клонируйте репозиторий**

   ```bash
   git clone https://github.com/ekbatyaev/HSE_stud_bot.git
   cd HSE_stud_bot
   ```

2. **Создайте виртуальное окружение и установите зависимости**

   ```bash
   python -m venv venv
   source venv/bin/activate  # для Linux/macOS
   venv\Scripts\activate  # для Windows
   pip install -r requirements.txt
   ```

3. **Запустите бота**

   ```bash
   python bot.py
   ```

## 🏗 Структура проекта

```
HSE_stud_bot/
│── bot.py          # Основной файл запуска бота
│── logs/           # Логи работы бота
│── tokens.py       # Настройки бота
```

## 🤝 Контрибьюторам

Будем рады вашим улучшениям! Присылайте pull request'ы или создавайте issue в [репозитории](https://github.com/ekbatyaev/HSE_stud_bot).

---

📬 **Связь с автором:** [GitHub](https://github.com/ekbatyaev) | [Telegram](https://t.me/egorbatyaev)

