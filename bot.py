import re
import ast
import json
import logging
import asyncio
import datetime
import requests
import hmac
import hashlib
import base64
from zoneinfo import ZoneInfo
from types import NoneType
from typing import List, Tuple
from aiogram import Bot, Dispatcher
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import StateFilter
from aiogram.filters.command import Command
from aiogram.fsm.storage.memory import MemoryStorage
from openpyxl.styles import Font
from yandex_cloud_ml_sdk import AsyncYCloudML

from tokens import telegram_bot_token, ai_token, command_name, user_database_storage, \
    questions_excel_file_destination, RAG_URL, CLASSIFICATOR_URL, NOTIFICATION_IDS, CLASSIFICATOR_TOKEN, FOLDER_ID, \
    API_KEY_WITHOUT_RAG
from aiogram.fsm.context import FSMContext
from aiogram.filters.state import State, StatesGroup
from aiogram import Router, F
from aiogram.types import InlineKeyboardButton, InlineKeyboardMarkup, Message, CallbackQuery, FSInputFile
from aiogram.utils.chat_action import ChatActionSender
from openpyxl import Workbook


# Classes of States

class MainStates(StatesGroup):
    get_user_name_state = State()
    reversion_branches = State()


class CollectionStates(StatesGroup):
    role_choice = State()
    choice_campus = State()
    study_stage = State()
    add_to_exist_question = State()


class ChangeStates(StatesGroup):
    change_name = State()
    change_campus = State()
    change_study_level = State()


class ThemeStates(StatesGroup):
    get_theme = State()
    get_sub_theme = State()
    get_theme_choice = State()


# Клавиатуры

# Клавиатура для основного меню
def get_user_position():
    keyboard_list = [
        [InlineKeyboardButton(text='Cтудент 🧑‍🎓', callback_data='student_path')],
        [InlineKeyboardButton(text='Преподаватель 🧑‍🏫', callback_data='tutor_path')],
        [InlineKeyboardButton(text='Сотрудник 🧑‍💻', callback_data='worker_path')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


def get_campus():
    keyboard_list = [
        [InlineKeyboardButton(text='Москва 🏙', callback_data='msk_camp')],
        [InlineKeyboardButton(text='Нижний Новгород 🌉', callback_data='nn_camp')],
        [InlineKeyboardButton(text='Пермь 🏡', callback_data='perm_camp')],
        [InlineKeyboardButton(text='Санкт-Петербург 🌆', callback_data='spb_camp')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


def get_study_stage():
    keyboard_list = [
        [InlineKeyboardButton(text='Бакалавриат 📖', callback_data='baka_st')],
        [InlineKeyboardButton(text='Специалитет 🎓', callback_data='spec_st')],
        [InlineKeyboardButton(text='Магистратура 📚', callback_data='mag_st')],
        [InlineKeyboardButton(text='Аспирантура 🔬', callback_data='asp_st')],
        [InlineKeyboardButton(text='Назад 🔙', callback_data='back')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


def get_theme_keyboard():
    keyboard_list = [
        [InlineKeyboardButton(text='Учеба 📚', callback_data='item1')],
        [InlineKeyboardButton(text='Финансовые вопросы 💵', callback_data='item2')],
        [InlineKeyboardButton(text='Цифровые сервисы и Техподдержка 💻', callback_data='item3')],
        [InlineKeyboardButton(text='Обратная связь (в т.ч СОП) 📱', callback_data='item4')],
        [InlineKeyboardButton(text='Социальные вопросы 🙋', callback_data='item5')],
        [InlineKeyboardButton(text='Наука 🔬', callback_data='item6')],
        [InlineKeyboardButton(text='Военка 🎖', callback_data='item7')],
        [InlineKeyboardButton(text='Внеучебка 🎭', callback_data='item8')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


def get_study_keyboard():
    keyboard_list = [
        [InlineKeyboardButton(text='Учебный процесс 📚', callback_data='item1')],
        [InlineKeyboardButton(text='Практическая подготовка 🔧', callback_data='item2')],
        [InlineKeyboardButton(text='ГИА 🎓', callback_data='item3')],
        [InlineKeyboardButton(text='Траектории обучения 🛤️', callback_data='item4')],
        [InlineKeyboardButton(text='Английский язык 🇬🇧', callback_data='item5')],
        [InlineKeyboardButton(text='Цифровые компетенции 💻', callback_data='item6')],
        [InlineKeyboardButton(text='Перемещения/Изменение статуса студентов 🔄', callback_data='item7')],
        [InlineKeyboardButton(text='Онлайн-обучение 🌐', callback_data='item8')],
        [InlineKeyboardButton(text='Дополнительное образование 🎨', callback_data='item9')],
        [InlineKeyboardButton(text='ОВЗ ♿️', callback_data='item10')],
        [InlineKeyboardButton(text='Выпускникам 🎉', callback_data='item11')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


def get_theme_retrieval_keyboard():
    keyboard_list = [
        [InlineKeyboardButton(text='Подтвердить ✅', callback_data='confirm_theme')],
        [InlineKeyboardButton(text='Изменить 🔄', callback_data='change_theme')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


def get_social_keyboard():
    keyboard_list = [
        [InlineKeyboardButton(text="Социальные вопросы 🤝", callback_data="item1")],
        [InlineKeyboardButton(text="Безопасность 🔒", callback_data="item2")],
        [InlineKeyboardButton(text="Общежития 🏘️", callback_data="item3")],
    ]
    return InlineKeyboardMarkup(inline_keyboard=keyboard_list)


# Клавиатура вариантов действий пользователя после моделя получения вопроса

def ai_answer_feedback():
    keyboard_list = [
        [InlineKeyboardButton(text='Да 👍', callback_data='yes')],
        [InlineKeyboardButton(text='Нет 👎', callback_data='no')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


def another_option():
    keyboard_list = [
        [InlineKeyboardButton(text='Уточнить текущий вопрос 🔍', callback_data='add_to_exist_question')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


# Клавиатура для команды change

def change_option_for_student():
    keyboard_list = [
        [InlineKeyboardButton(text='Изменить имя 🙋‍♂️', callback_data='name')],
        [InlineKeyboardButton(text='Изменить кампус 🏢', callback_data='campus')],
        [InlineKeyboardButton(text='Изменить уровень образования 📖', callback_data='level_of_knowledge')],
        [InlineKeyboardButton(text='Перезаписать запись полностью 📁', callback_data='rewrite_all')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard

def change_option_for_staff():
    keyboard_list = [
        [InlineKeyboardButton(text='Изменить имя 🙋‍♂️', callback_data='name')],
        [InlineKeyboardButton(text='Изменить кампус 🏢', callback_data='campus')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard



def get_change_study_stage():
    keyboard_list = [
        [InlineKeyboardButton(text='Бакалавриат 📖', callback_data='baka_st')],
        [InlineKeyboardButton(text='Специалитет 🎓', callback_data='spec_st')],
        [InlineKeyboardButton(text='Магистратура 📚', callback_data='mag_st')],
        [InlineKeyboardButton(text='Аспирантура 🔬', callback_data='asp_st')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


def feedback_add_to_exist():
    keyboard_list = [
        [InlineKeyboardButton(text='Да 👍', callback_data='+')],
        [InlineKeyboardButton(text='Нет 👎', callback_data='-')]
    ]
    keyboard = InlineKeyboardMarkup(inline_keyboard=keyboard_list)
    return keyboard


# Логгер отправки запросов

logger = logging.getLogger(__name__)

# Словари тегов

item_theme_interpretation = \
    {
        'item1': "Учеба", 'item2': "Финансовые вопросы", 'item3': "Цифровые сервисы и Техподдержка",
        'item4': "Обратная связь (в т.ч СОП)", 'item5': "Социальные вопросы", 'item6': "Наука",
        'item7': "Военка", 'item8': "Внеучебка"
    }

categories = \
    {
        "Финансовые вопросы": "Деньги", "Цифровые сервисы и Техподдержка": "Цифровые системы",
        "Обратная связь (в т.ч СОП)": "Обратная связь",
        "Наука": "Наука", "Военка": "ВУЦ", "Внеучебка": "Внеучебка"
    }

study_categories = \
    {
        "item1": "Учебный процесс", "item2": "Практическая подготовка", "item3": "ГИА", "item4": "Траектории обучения",
        "item5": "Английский язык", "item6": "Цифровые компетенции",
        "item7": "Перемещения студентов / Изменения статусов студентов",
        "item8": "Онлайн-обучение", "item9": "Дополнительное образование", "item10": "ОВЗ", "item11": "Выпускникам"
    }

social_categories = \
    {
        "item1": "Социальные вопросы", "item2": "Безопасность", "item3": "Общежития"
    }

term_patterns = {
    "НЭ": [r'\bНЭ\b', r'\bнезависим[а-я]* экзамен[а-я]*\b'],
    "НЭ по англ": [r'\bНЭ по англ\b', r'\bнезависим[а-я]* экзамен[а-я]* по английск[а-я]* язык[а-я]*\b'],
    "НЭ по ЦГ": [r'\bНЭ по ЦГ\b', r'\bнезависим[а-я]* экзамен[а-я]* по цифров[а-я]* грамотност[а-я]*\b'],
    "ЦГ": [r'\bЦГ\b', r'\bцифров[а-я]* грамотност[а-я]*\b'],
    "АнДан": [r'\bАнДан\b', r'\bанализ[а-я]* данн[а-я]*\b'],
    "НЭ по АнДан": [r'\bНЭ по АнДан\b', r'\bнезависим[а-я]* экзамен[а-я]* по анализ[а-я]* данн[а-я]*\b'],
    "НЭ по питону": [r'\bНЭ по питону\b', r'\bнезависим[а-я]* экзамен[а-я]* по программировани[а-я]*\b'],
    "НЭ по проге": [r'\bНЭ по проге\b', r'\bнезависим[а-я]* экзамен[а-я]* по программировани[а-я]*\b'],
    "датакалче": [r'\bдатакалче\b', r'\bцифров[а-я]* компетенци[а-я]*\b'],
    "РУП": [r'\bРУП\b', r'\bрабоч[а-я]* учебн[а-я]* план[а-я]*\b'],
    "БУП": [r'\bБУП\b', r'\bбольш[а-я]* учебн[а-я]* план[а-я]*\b'],
    "ПУД": [r'\bПУД\b', r'\bпрограмм[а-я]* учебн[а-я]* дисциплин[а-я]*\b'],
    "ГИА": [r'\bГИА\b', r'\bгосударственн[а-я]* итогов[а-я]* аттестаци[а-я]*\b'],
    "ВКР": [r'\bВКР\b', r'\bвыпускн[а-я]* квалификационн[а-я]* работ[а-я]*\b'],
    "КР": [r'\bКР\b', r'\bкурсов[а-я]* работ[а-я]*\b'],
    "ИУП": [r'\bИУП\b', r'\bиндивидуальн[а-я]* учебн[а-я]* план[а-я]*\b'],
    "ДОЦ": [r'\bДОЦ\b', r'\bдисциплин[а-я]* общ[а-я]* цикл[а-я]*\b'],
    "ОУФ": [r'\bОУФ\b', r'\bобщеуниверситетск[а-я]* факультатив[а-я]*\b'],
    "РКИ": [r'\bРКИ\b', r'\bрусск[а-я]* язык[а-я]* как иностранн[а-я]*\b'],
    "ДПО": [r'\bДПО\b', r'\bдополнительн[а-я]* профессиональн[а-я]* образовани[а-я]*\b'],
    "КУД": [r'\bКУД\b', r'\bпоказател[а-я]* качеств[а-я]* учебн[а-я]* деятельност[а-я]*\b'],
    "ИИ": [r'\bИИ\b', r'\bискусственн[а-я]* интеллект[а-я]*\b'],
    "СОП": [r'\bСОП\b', r'\bстуденческ[а-я]* оценк[а-я]* преподавани[а-я]*\b'],
    "СОКУОП": [r'\bСОКУОП\b',
               r'\bстуденческ[а-я]* оценк[а-я]* качеств[а-я]* управлени[а-я]* образовательн[а-я]* программ[а-я]*\b'],
    "матпомощь": [r'\bматпомощь\b', r'\bматериальн[а-я]* помощ[а-я]*\b'],
    "ЭЦП": [r'\bЭЦП\b', r'\bэлектронн[а-я]* цифров[а-я]* подпись[а-я]*\b'],
    "Сервисный кредит": [r'\bсервисн[а-я]* кредит[а-я]*\b'],
    "накоп": [r'\bнакоп\b', r'\bнакопленн[а-я]* оценк[а-я]*\b'],
    "военка": [r'\bвоенка\b', r'\bвоенн[а-я]* подготовк[а-я]*\b'],
    "НИРС": [r'\bНИРС\b', r'\bконкурс[а-я]* научн[а-я]* исследовательск[а-я]* работ[а-я]* студент[а-я]*\b'],
    "НУЛ": [r'\bНУЛ\b'],
    "ПУЛ": [r'\bПУЛ\b'],
    "НОК": [r'\bНОК\b'],
    "прога": [r'\bпрога\b', r'\bпрограммировани[а-я]*\b'],
    "англ": [r'\bангл\b', r'\bанглийск[а-я]* язык[а-я]*\b'],
    "внутренний": [r'\bвнутренн[а-я]* экзамен[а-я]* по английск[а-я]* язык[а-я]*\b'],
    "экз": [r'\bэкз\b', r'\bэкзамен[а-я]*\b'],
    "ОП": [r'\bОП\b', r'\bобразовательн[а-я]* программ[а-я]*\b'],
    "АР": [r'\bАР\b', r'\bакадемическ[а-я]* руководител[а-я]*\b'],
    "учебка": [r'\bучебк[а-я]*\b', r'\bучебн[а-я]* офис[а-я]*\b'],
    "научник": [r'\bнаучник\b', r'\bнаучн[а-я]* руководител[а-я]*\b'],
    "академ": [r'\bакадем\b', r'\bакадемическ[а-я]* отпуск[а-я]*\b'],
    "социалка": [r'\bсоциалк[а-я]*\b', r'\bсоциальн[а-я]* транспортн[а-я]* карт[а-я]*\b'],
    "неуд": [r'\bнеуд\b', r'\bнеудовлетворительн[а-я]* оценк[а-я]*\b'],
    "КПВ": [r'\bКПВ\b', r'\bкампан[а-я]* по выбор[а-я]* курс[а-я]*\b'],
    "числануть": [r'\bчислануть\b', r'\bотчисл[а-я]*\b'],
    "долг": [r'\bдолг\b', r'\bакадемическ[а-я]* задолженн[а-я]*\b'],
    "микродигри": [r'\bмикродигри\b', r'\bmicrodegree\b'],
    "ВУЦ": [r'\bВУЦ\b', r'\bвоенн[а-я]* учебн[а-я]* центр[а-я]*\b'],
    "ВБМ": [r'\bВБМ\b', r'\bвакантн[а-я]* бюджетн[а-я]* мест[а-я]*\b'],
    "БЖД": [r'\bБЖД\b', r'\bбезопасн[а-я]* жизнедеятельност[а-я]*\b'],
    "МООК": [r'\bМООК\b', r'\bмассов[а-я]* открыт[а-я]* онлайн курс[а-я]*\b'],
    "РУЗ": [r'\bРУЗ\b', r'\bрасписани[а-я]* учебн[а-я]* занят[а-я]*\b'],
    "ЛМС": [r'\bЛМС\b', r'\blearning management system\b'],
    "LMS": [r'\bLMS\b', r'\blearning management system\b'],
    "SmartLMS": [r'\bSmartLMS\b', r'\bsmart learning management system\b'],
    "смарт лмс": [r'\bсмарт лмс\b', r'\bsmart learning management system\b'],
    "Smart LMS": [r'\bSmart LMS\b', r'\bsmart learning management system\b'],
    "ПГАС": [r'\bПГАС\b', r'\bповышенн[а-я]* государственн[а-я]* академическ[а-я]* стипенди[а-я]*\b'],
    "ГАС": [r'\bГАС\b', r'\bгосударственн[а-я]* академическ[а-я]* стипенди[а-я]*\b'],
    "ПОПАТКУС": [r'\bПОПАТКУС\b',
                 r'\bположени[а-я]* о промежуточн[а-я]* аттестаци[а-я]* и текущ[а-я]* контрол[а-я]* успеваемост[а-я]* студент[а-я]*\b'],
    "ПГСС": [r'\bПГСС\b', r'\bповышенн[а-я]* государственн[а-я]* социальн[а-я]* стипенди[а-я]*\b'],
    "ГСС": [r'\bГСС\b', r'\bгосударственн[а-я]* социальн[а-я]* стипенди[а-я]*\b'],
    "ЭПП": [r'\bЭПП\b', r'\bэлемент[а-я]* практическ[а-я]* подготовк[а-я]*\b'],
    "ЕЛК": [r'\bЕЛК\b', r'\bедин[а-я]* личн[а-я]* кабинет[а-я]*\b'],
    "СтЭП": [r'\bСтЭП\b', r'\bстуденческ[а-я]* электронн[а-я]* портфолио\b']
}

# Обработчик следования пользователя
user_router = Router()

# Логирование состояний
logging.basicConfig(level=logging.INFO)

# Объект бота
bot = Bot(token=telegram_bot_token)
# Диспетчер
dp = Dispatcher(storage=MemoryStorage())

# Регистрация маршрутизатора
dp.include_router(user_router)


# Уведомления разработчикам
async def notification(text):
    for ID in NOTIFICATION_IDS:
        await bot.send_message(ID, text)
    return


async def hide_and_fix(text: str) -> str:
    pattern_fix_link = r"[_*]?\[[_*]?(.+?)[_*]?\][_*]?"
    text = re.sub(pattern_fix_link, lambda m: "[" + m.group(1) + "]", text)

    pattern_hide_link = r"((?:по ссылке|на сайте))[\s.:,–-]*\s+(https?://\S+?)([.,!?;:–-])?(?=\s|$)"

    def repl(match: re.Match) -> str:
        prefix = match.group(1)
        url = match.group(2)
        trailing = match.group(3) or ""  # оставляем знак препинания, но не в ссылке
        return f"[{prefix}]({url}){trailing}"

    def escape_in_links(match):
        link = match.group(0)
        return link.replace('*', r'\*').replace('_', r'\_')

    # Экранируем символы {_, *}

    text = re.sub(r'https?://[^\s)]+', escape_in_links, text)

    # Маскируем ссылки
    text = re.sub(pattern_hide_link, repl, text)


    return text


async def parse_response(text: str) -> dict:
    pattern = re.compile(
        r'IS_RELEVANT:\s*(?P<is_relevant>[^\n\r]+).*?'
        r'REASONING:\s*>?\s*(?P<reasoning>.*?)'
        r'FINAL\s*ANSWER:\s*>?\s*(?P<final_answer>.*)',
        re.DOTALL | re.IGNORECASE
    )
    match = pattern.search(text)
    if not match:
        return {}
    result = match.groupdict()
    val = result['is_relevant'].strip().lower()
    if val in ("true", "yes", "да"):
        result['is_relevant'] = True
    elif val in ("false", "no", "нет"):
        result['is_relevant'] = False
    else:
        result['is_relevant'] = True
    for field in ['reasoning', 'final_answer']:
        result[field] = re.sub(r'\s+', ' ', result[field]).strip()

    return result


async def make_request(question: str, question_filters: List[str], user_filters: List[str], chat_history: dict,
                       user_id) -> Tuple[str, str]:
    async with ChatActionSender.typing(bot=bot, chat_id=user_id):
        '''
        Функция выполняет запрос к модели GigaChat
        :question - пользовательский вопрос
        :question_filters - категории вопроса
        :user_filters - информация о пользователе

        :return answer - ответ модели
        :return sources - источники ответа, метаданные документов
        '''
        print(question, question_filters, user_filters, chat_history)
        headers = {
            'Content-Type': 'application/json',
            'Authorization': ai_token
        }
        data = {
            "inputs": [
                {
                    "name": "question",
                    "datatype": "str",
                    "data": f"{question}",
                    "shape": 0
                },
                {
                    "name": "question_filters",
                    "datatype": "str",
                    "data": json.dumps(question_filters, ensure_ascii=False),
                    "shape": 0
                },
                {
                    "name": "user_filters",
                    "datatype": "str",
                    "data": json.dumps([user_filters[1]], ensure_ascii=False),
                    "shape": 0
                },
                {
                    "name": "campus_filters",
                    "datatype": "str",
                    "data": json.dumps([user_filters[0]], ensure_ascii=False),
                    "shape": 0
                },
                {
                    "name": "chat_history",
                    "datatype": "str",
                    "data": json.dumps({"old_contexts": chat_history["cleaned_contexts"],
                                        "old_questions": chat_history["old_questions"],
                                        "old_answers": chat_history["old_answers"]}, ensure_ascii=False),
                    "shape": 0
                }

            ],
            "output_fields": [
                {
                    "name": "answer",
                    "datatype": "str"
                },
                {
                    "name": "sources",
                    "datatype": "str"
                }
            ]
        }

        try:
            response = requests.post(RAG_URL, headers=headers, json=data)
            if response.status_code == 200:
                response_data = response.json()
                data_values = [item['data'] for item in response_data['outputs']]
                print(data_values)
                if data_values[1] is NoneType:
                    return data_values[0], 'Не найдены'
                else:
                    return data_values[0], data_values[1]
            else:
                await notification(f"Генеративная модель не работает.\nresponse_code: {response.status_code}"
                                   f"\nresponse_text: {response.text}")
                return "['Сервер не отвечает, пожалуйста, попробуйте позже.']", 'Сервер не работает'

        except requests.exceptions.RequestException:
            await notification(f"Генеративная модель не работает")
            return "['Сервер не отвечает, пожалуйста, попробуйте позже.']", 'Сервер не работает'

async def find_stip_forms(text: str) -> bool:
    pattern = r'\bстипенди[а-я]*\b'
    return bool(re.search(pattern, text, flags=re.IGNORECASE))

async def send_ai_thinking_message(user_id):
    async with ChatActionSender.typing(bot=bot, chat_id=user_id):
        await asyncio.sleep(0.5)
        """Отправка сообщения 'нейросеть думает...'"""
        return await bot.send_message(user_id, "_Нейросеть обрабатывает запрос..._", parse_mode="Markdown")

async def get_answer_without_rag(text):
    sdk = AsyncYCloudML(
        folder_id=FOLDER_ID,
        auth=API_KEY_WITHOUT_RAG
    )

    model = sdk.models.completions('yandexgpt', model_version='latest')
    try:
        result = await model.run([
            {'role': 'system', 'text': 'Ответь на вопрос пользователя об общеуниверситетских фактах, связанных с НИУ ВШЭ'},
            {'role': 'user', 'text': text}
        ])
        if "Я не могу обсуждать эту тему" in result[0].text:
            result[0].text = "Похоже, цензор не пропустил ваш вопрос. Попробуйте изменить его формулировку."
        return result[0].text
    except Exception as e:
        return "Я не смог найти ответ на ваш вопрос, пожалуйста, переформулируйте его и задайте снова."

async def update_user_logs(user_id, chat_history, user_filters, question_filters, start_time):
    """Обновление логов пользователя"""
    users_logs[user_id].update({
        "user_filters": user_filters,
        "question_filters": question_filters,
        "chat_history": chat_history,
        "Оценка пользователя": "Отсутствует",
        "Время ответа модели": (datetime.datetime.now() - start_time).total_seconds()
    })


async def process_model_answer(model_answer):
    """Парсинг ответа модели"""
    try:
        list_answers = ast.literal_eval(model_answer)
        list_answers[0] = await parse_response(list_answers[0])
    except Exception as e:
        logger.error(f"Ошибка парсинга ответа модели: {e}")
        list_answers = [{}]
    return list_answers


async def update_chat_history(chat_history, question, list_answers, resources_for_answer):
    """Обновляем историю диалога"""
    chat_history["old_contexts"].append(resources_for_answer)
    chat_history["old_questions"].append(question)
    chat_history["old_answers"].append(
        list_answers[0].get("final_answer", "Сервер не отвечает, пожалуйста, попробуйте позже.")
    )


async def handle_no_answer_case(ai_thinking_message, user_id, chat_history, user_filters, question_filters, start_time):
    async with ChatActionSender.typing(bot=bot, chat_id=user_id):
        await asyncio.sleep(0.5)
        chat_history["old_answers"][-1] = await hide_and_fix(chat_history["old_answers"][-1])
        answer_of_ai = await ai_thinking_message.edit_text(
            text=f"*Ответ нейросети: *\n\n{chat_history["old_answers"][-1]}", parse_mode="Markdown")
        chat_history["cleaned_contexts"].append("")
        await update_user_logs(user_id, chat_history, user_filters, question_filters, start_time)
        return answer_of_ai, chat_history


async def handle_censored_case(ai_thinking_message, user_id, chat_history, user_filters, question_filters, start_time):
    async with ChatActionSender.typing(bot=bot, chat_id=user_id):
        await asyncio.sleep(0.5)
        answer_text = "Похоже, цензор не пропустил ваш вопрос. Попробуйте изменить его формулировку."
        chat_history["old_answers"][-1] = await hide_and_fix(answer_text)
        answer_of_ai = await ai_thinking_message.edit_text(text=f"*Ответ нейросети: *\n\n{answer_text}",
                                                           parse_mode="Markdown")
        chat_history["cleaned_contexts"].append("")
        await update_user_logs(user_id, chat_history, user_filters, question_filters, start_time)
        return answer_of_ai, chat_history


async def handle_expand_to_moscow_case(ai_thinking_message, name, user_id, question, chat_history, model_answer,
                                       user_filters, question_filters):
    async with ChatActionSender.typing(bot=bot, chat_id=user_id):
        await ai_thinking_message.edit_text(
            text="*‼️ Провожу более широкий поиск по документам и онлайн-источникам.*\n\n_Ответ модели может быть не релевантен_",
            parse_mode="Markdown"
        )
        user_filters = ["Москва", users_logs[user_id]["Уровень образования"].lower()]
        addons_abb = await extract_terms_simple(question)
        question_filters = [users_logs[user_id]["Категория вопроса"]] + addons_abb
        return await request_to_ai_message(0, name, user_id, question, chat_history, question_filters, user_filters)


async def handle_no_info_case(ai_thinking_message, user_id, chat_history, user_filters, question_filters, start_time):
    async with ChatActionSender.typing(bot=bot, chat_id=user_id):
        await asyncio.sleep(0.5)
        question = chat_history["old_questions"][-1]
        try:
            answer_text = await get_answer_without_rag(question)
        except Exception as e:
            answer_text = (
                "К сожалению, в предоставленных текстах я не нашёл нужной информации. "
                "Рекомендую обратиться в учебный офис или на сайт университета.\n\n"
                "[Ссылка на портал НИУ ВШЭ](https://www.hse.ru)\n\n"
                "[Ссылка на справочник учебного процесса](https://www.hse.ru/studyspravka/handbook/studyspravka_std)"
            )
        answer_of_ai = await ai_thinking_message.edit_text(text=f"*Ответ нейросети: *\n\n{answer_text}",
                                                           parse_mode="Markdown")
        chat_history = {"old_contexts": ["Expanded model search (MSK campus and internet search)"], "old_questions": [question], "old_answers": [await hide_and_fix(answer_text)],
                        "cleaned_contexts": [""]}
        await update_user_logs(user_id, chat_history, user_filters, question_filters, start_time)
        return answer_of_ai, chat_history


async def enrich_answer_with_sources(chat_history, resources_for_answer, list_answers):
    chat_history["old_answers"][-1] += (
            "\n\nУпоминается в ссылках ниже:\n" +
            "\n".join(list_answers[1])
    )
    # добавляем очищенный контекст
    chat_history["cleaned_contexts"].append(
        "".join(await find_relevant_contexts(resources_for_answer, list_answers[1]))
    )


async def finalize_answer(ai_thinking_message, case, name, user_id, chat_history, user_filters, question_filters,
                          list_answers, start_time):
    async with ChatActionSender.typing(bot=bot, chat_id=user_id):
        await asyncio.sleep(0.5)
        chat_history['old_answers'][-1] = await hide_and_fix(chat_history['old_answers'][-1])
        if users_logs[user_id]["Выбранная роль"] == "Студент":
            text = f"*Ответ нейросети: *\n\n{chat_history['old_answers'][-1]}\n\n*{name}, *удовлетворен(а) ли ты полученным ответом?"
        else:
            text = f"*Ответ нейросети: *\n\n{chat_history['old_answers'][-1]}\n\n*{name}, *удовлетворены ли вы полученным ответом?"

        reply_markup = ai_answer_feedback() if not case else feedback_add_to_exist()
        try:
            print(text)
            if await find_stip_forms(text):
                text += "\n\n_Ответ может быть не релевантен, пожалуйста, максимально конкретизируйте свой вопрос_"
            answer_of_ai = await ai_thinking_message.edit_text(text=text, reply_markup=reply_markup,
                                                               parse_mode="Markdown")
        except TelegramBadRequest as e:
            chat_history['old_answers'][-1] = chat_history['old_answers'][-1].replace("*", "").replace("_", "\\_")
            if users_logs[user_id]["Выбранная роль"] == "Студент":
                text = f"*Ответ нейросети: *\n\n{chat_history['old_answers'][-1]}\n\n*{name}, *удовлетворен(а) ли ты полученным ответом?"
            else:
                text = f"*Ответ нейросети: *\n\n{chat_history['old_answers'][-1]}\n\n*{name}, *удовлетворены ли вы полученным ответом?"
            answer_of_ai = await ai_thinking_message.edit_text(text=text, reply_markup=reply_markup,
                                                               parse_mode="Markdown")
        except Exception as e:
            answer_text = "Я не смог найти ответ на ваш вопрос, пожалуйста, переформулируйте его и задайте снова."
            chat_history["old_answers"][-1] = await hide_and_fix(answer_text)
            text = f"*Ответ нейросети: *\n\n{chat_history['old_answers'][-1]}"
            answer_of_ai = await ai_thinking_message.edit_text(text=text,
                                                               parse_mode="Markdown")

        await update_user_logs(user_id, chat_history, user_filters, question_filters, start_time)
        users_logs[user_id]["Релевантность контекста"] = list_answers[0].get('is_relevant', None)
        users_logs[user_id]["Размышления модели"] = list_answers[0].get('reasoning', None)

        return answer_of_ai, chat_history


async def request_to_ai_message(case, name, user_id, question, chat_history, question_filters, user_filters):
    async with ChatActionSender.typing(bot=bot, chat_id=user_id):
        ai_thinking_message = await send_ai_thinking_message(user_id)
        start_time = datetime.datetime.now()

        logger.info("Отправка запроса")
        model_answer, resources_for_answer = await make_request(question, question_filters, user_filters, chat_history,
                                                                user_id)
        list_answers = await process_model_answer(model_answer)

        logger.info(f"Получение ответа: {(datetime.datetime.now() - start_time).total_seconds()} сек")
        await update_chat_history(chat_history, question, list_answers, resources_for_answer)

        users_logs[user_id]["user_id"] = await id_to_hash(str(user_id))
        # Сценарии

        if ((not list_answers[0] or "Сервер не отвечает" in chat_history["old_answers"][-1]) and
                (
                        "Я не могу обсуждать эту тему" not in model_answer and "Мне кажется, неуместно здесь это обсуждать" not in model_answer)):
            return await handle_no_answer_case(ai_thinking_message, user_id, chat_history, user_filters,
                                               question_filters, start_time)

        if "Я не могу обсуждать эту тему" in model_answer or "Мне кажется, неуместно здесь это обсуждать" in model_answer or "не относится к учёбе в НИУ ВШЭ" in model_answer:
            return await handle_censored_case(ai_thinking_message, user_id, chat_history, user_filters,
                                              question_filters, start_time)

        if "К сожалению" in model_answer and user_filters[0] != "Москва":
            return await handle_expand_to_moscow_case(ai_thinking_message, name, user_id, question, chat_history,
                                                      model_answer, user_filters, question_filters)

        if "К сожалению" in model_answer and user_filters[0] == "Москва":
            return await handle_no_info_case(ai_thinking_message, user_id, chat_history, user_filters, question_filters,
                                             start_time)

        # Если есть ссылки — добавляем
        if len(list_answers) > 1 and list_answers[1]:
            await enrich_answer_with_sources(chat_history, resources_for_answer, list_answers)

        return await finalize_answer(ai_thinking_message, case, name, user_id, chat_history, user_filters,
                                     question_filters, list_answers, start_time)


async def get_question_theme(question: str) -> tuple[str, str, float]:
    try:
        response = requests.post(
            f"{CLASSIFICATOR_URL}?token={CLASSIFICATOR_TOKEN}",
            json={"text": question},
            timeout=10  # добавляем таймаут на запрос
        )

        # Проверяем статус ответа
        response.raise_for_status()

        try:
            result = response.json()
            return result["question"], result["predicted_category"], result["confidence"]
        except ValueError as e:
            print(f"Ошибка декодирования JSON: {e}")
            print(f"Ответ сервера: {response.text}")

    except requests.exceptions.RequestException as e:
        await notification("Классификатор не работает")
        # Обрабатываем различные ошибки requests
        if isinstance(e, requests.exceptions.Timeout):
            print("Ошибка: Превышено время ожидания ответа от сервера")
        elif isinstance(e, requests.exceptions.ConnectionError):
            print("Ошибка соединения: Не удалось подключиться к серверу")
        elif isinstance(e, requests.exceptions.HTTPError):
            print(f"HTTP ошибка: {e}")
        else:
            print(f"Ошибка при выполнении запроса: {e}")
        return question, "Ошибка", 0


# async def get_question_theme(question: str)-> tuple[Any, Any, Any]:
#     '''
#     Функция выполняет запрос к модели rubert
#     :question - пользовательский вопрос
#     :question_filters - категории вопроса
#     :user_filters - информация о пользователе
#
#     :return answer - ответ модели
#     :return sources - источники ответа, метаданные документов
#     '''
#
#     headers = {
#         'Content-Type': 'application/json',
#         'Authorization': ai_token
#     }
#     data = {
#         "inputs": [
#             {
#                 "name": "question",
#                 "datatype": "str",
#                 "data": question,
#                 "shape": 0
#             }
#         ],
#         "output_fields": [
#             {
#                 "name": "question",
#                 "datatype": "str"
#             },
#             {
#                 "name": "predicted_category",
#                 "datatype": "str"
#             },
#             {
#                 "name": "confidence",
#                 "datatype": "FP64"
#             }
#         ]
#     }
#     try:
#         response = requests.post(CLASSIFICATOR_URL, headers=headers, json=data)
#         if response.status_code == 200:
#             response_data = response.json()
#             data_values = [item['data'] for item in response_data['outputs']]
#             question = data_values[0]
#             category = data_values[1]
#             confidence_level = data_values[2]
#             return question, category, confidence_level
#         else:
#             await notification(f"Классификатор не работает.\nresponse_code: {response.status_code}"
#                                f"\nresponse_text: {response.text}")
#             return question, "Ошибка", 0
#     except requests.exceptions.RequestException as e:
#         await notification("Классификатор не работает")
#         # Обрабатываем различные ошибки requests
#         if isinstance(e, requests.exceptions.Timeout):
#             print("Ошибка: Превышено время ожидания ответа от сервера")
#         elif isinstance(e, requests.exceptions.ConnectionError):
#             print("Ошибка соединения: Не удалось подключиться к серверу")
#         elif isinstance(e, requests.exceptions.HTTPError):
#             print(f"HTTP ошибка: {e}")
#         else:
#             print(f"Ошибка при выполнении запроса: {e}")
#         return question, "Ошибка", 0

# Команды и их блоки

# Команда старт

@user_router.message(Command("start"), StateFilter("*"))
async def start_process(message: Message, state: FSMContext):
    await state.clear()
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        await state.update_data(
            chat_history={"old_contexts": [], "old_questions": [], "old_answers": [], "cleaned_contexts": []})
        await memory_freeing(message.from_user.id)
        await put_log_user_id(message.from_user.id)
        if user_database.get(f"{message.from_user.id}") is None:
            await message.answer(f"*Привет!*👋" + "\n" + "Добро пожаловать в чат-бот НИУ ВШЭ!" +
                                 "\n\n" + "Я твой ИИ-помощник 🚀, готов помочь с учебными вопросами и не только." +
                                 "\n\n" + "Перед началом мне нужно задать тебе пару вопросов 🙏" + "\n\n" +
                                 f"*Как я могу к тебе обращаться?*😊" + "\n\n" + f"_Это тестовая версия телеграм-бота, "
                                                                                f"представляющая собой систему вопрос-ответ. Пожалуйста, строго придерживайтесь инструкций бота._",
                                 parse_mode="Markdown")
            await state.set_state(MainStates.get_user_name_state)
        else:
            user_id = str(message.from_user.id)
            nickname = user_database[user_id]["Никнэйм"]
            await state.update_data(name=nickname)
            users_logs[message.from_user.id]["Выбранная роль"] = user_database[user_id]["Выбранная роль"]
            users_logs[message.from_user.id]["Кампус"] = user_database[user_id]["Кампус"]
            users_logs[message.from_user.id]["Уровень образования"] = user_database[user_id]["Уровень образования"]
            if users_logs[message.from_user.id]["Выбранная роль"] == "Студент":
                await  message.answer(f"*{nickname}, *" +
                                  f"какой у тебя вопрос?", parse_mode="Markdown")
            else:
                await  message.answer(f"*{nickname}, *" +
                                      f"какой у вас вопрос?", parse_mode="Markdown")
            await state.set_state(ThemeStates.get_theme)


@user_router.message(F.text, MainStates.get_user_name_state)
async def capture_name(message: Message, state: FSMContext):
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        if not re.compile(r"^[A-Za-zА-Яа-яЁё\- ]{1,13}$").fullmatch(message.text):
            await message.answer(f"Пожалуйста, напишите мне *только имя*.", parse_mode="Markdown")
            await state.set_state(MainStates.get_user_name_state)
            return
        meeting_message = await message.answer(f"*Рад познакомиться, *" + f"*{message.text}*" + u"🤝" + "\n\n" +
                                               f"Пожалуйста, выберите свою позицию в университете"
                                               , reply_markup=get_user_position(), parse_mode="Markdown")
        await state.update_data(message_to_edit=meeting_message, name=message.text)
        await state.set_state(CollectionStates.role_choice)


@user_router.callback_query(F.data == 'student_path', CollectionStates.role_choice)
async def role_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    await message_to_edit.edit_text(text=f"Ты выбрал(а) роль *Студент*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    campus_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                f"из какого ты кампуса? ",
                                                reply_markup=get_campus(), parse_mode="Markdown")
    users_logs[call.from_user.id]["Выбранная роль"] = "Студент"
    await state.update_data(message_to_edit=campus_question)
    await state.set_state(CollectionStates.choice_campus)


@user_router.callback_query(F.data == 'tutor_path', CollectionStates.role_choice)
async def role_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    await message_to_edit.edit_text(text=f"Вы выбрали роль *Преподаватель*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    campus_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                f"из какого вы кампуса? ",
                                                reply_markup=get_campus(), parse_mode="Markdown")
    users_logs[call.from_user.id]["Выбранная роль"] = "Преподаватель"
    await state.update_data(message_to_edit=campus_question)
    await state.set_state(CollectionStates.choice_campus)


@user_router.callback_query(F.data == 'worker_path', CollectionStates.role_choice)
async def role_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    await message_to_edit.edit_text(text=f"Вы выбрали роль *Сотрудник*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    campus_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                f"из какого вы кампуса? ",
                                                reply_markup=get_campus(), parse_mode="Markdown")
    users_logs[call.from_user.id]["Выбранная роль"] = "Сотрудник"
    await state.update_data(message_to_edit=campus_question)
    await state.set_state(CollectionStates.choice_campus)


@user_router.message(F.text, CollectionStates.role_choice)
async def role_back(message: Message, state: FSMContext):
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        await message.answer("Пожалуйста, выбери свою позицию в университете выше.", parse_mode="Markdown")
        await state.set_state(CollectionStates.role_choice)


@user_router.callback_query(F.data == 'msk_camp', CollectionStates.choice_campus)
async def campus_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    users_logs[call.from_user.id]["Кампус"] = "Москва"
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await message_to_edit.edit_text(text=f"Ты выбрал(а) кампус *Москва*", parse_mode="Markdown")
        await asyncio.sleep(0.5)

        study_stage_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                         f"какой твой уровень образования?"
                                                         , reply_markup=get_study_stage(), parse_mode="Markdown")
        await state.update_data(message_to_edit=study_stage_question)
        await state.set_state(CollectionStates.study_stage)
        return
    else:
        await message_to_edit.edit_text(text=f"Вы выбрали кампус *Москва*", parse_mode="Markdown")
        await call.message.answer("Спасибо за ответы" + u"☺️" + "\n\n" + "Теперь вы можете задавать мне вопросы!",
                                  parse_mode="Markdown")
        await asyncio.sleep(1.0)
        users_logs[call.from_user.id]["Уровень образования"] = "Бакалавриат"
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у вас вопрос?", parse_mode="Markdown")
        await state.set_state(ThemeStates.get_theme)
        return


@user_router.callback_query(F.data == 'nn_camp', CollectionStates.choice_campus)
async def campus_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    users_logs[call.from_user.id]["Кампус"] = "Нижний Новгород"
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await message_to_edit.edit_text(text=f"Ты выбрал(а) кампус *Нижний Новгород*", parse_mode="Markdown")
        await asyncio.sleep(0.5)
        study_stage_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                         f"какой твой уровень образования?"
                                                         , reply_markup=get_study_stage(), parse_mode="Markdown")
        await state.update_data(message_to_edit=study_stage_question)
        await state.set_state(CollectionStates.study_stage)
        return
    else:
        await message_to_edit.edit_text(text=f"Вы выбрали кампус *Нижний Новгород*", parse_mode="Markdown")
        await call.message.answer("Спасибо за ответы" + u"☺️" + "\n\n" + "Теперь вы можете задавать мне вопросы!",
                                  parse_mode="Markdown")
        await asyncio.sleep(1.0)
        users_logs[call.from_user.id]["Уровень образования"] = "Бакалавриат"
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у вас вопрос?", parse_mode="Markdown")
        await state.set_state(ThemeStates.get_theme)
        return


@user_router.callback_query(F.data == 'perm_camp', CollectionStates.choice_campus)
async def campus_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    users_logs[call.from_user.id]["Кампус"] = "Пермь"
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await message_to_edit.edit_text(text=f"Ты выбрал(а) кампус *Пермь*", parse_mode="Markdown")
        await asyncio.sleep(0.5)
        study_stage_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                         f"какой твой уровень образования?"
                                                         , reply_markup=get_study_stage(), parse_mode="Markdown")
        await state.update_data(message_to_edit=study_stage_question)
        await state.set_state(CollectionStates.study_stage)
    else:
        await message_to_edit.edit_text(text=f"Вы выбрали кампус *Пермь*", parse_mode="Markdown")
        await call.message.answer("Спасибо за ответы" + u"☺️" + "\n\n" + "Теперь вы можете задавать мне вопросы!",
                                  parse_mode="Markdown")
        await asyncio.sleep(1.0)
        users_logs[call.from_user.id]["Уровень образования"] = "Бакалавриат"
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у вас вопрос?", parse_mode="Markdown")
        await state.set_state(ThemeStates.get_theme)
        return


@user_router.callback_query(F.data == 'spb_camp', CollectionStates.choice_campus)
async def campus_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    users_logs[call.from_user.id]["Кампус"] = "Санкт-Петербург"
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await message_to_edit.edit_text(text=f"Ты выбрал(а) кампус *Санкт-Петербург*", parse_mode="Markdown")
        await asyncio.sleep(0.5)
        study_stage_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                         f"какой твой уровень образования?"
                                                         , reply_markup=get_study_stage(), parse_mode="Markdown")
        await state.update_data(message_to_edit=study_stage_question)
        await state.set_state(CollectionStates.study_stage)
        return
    else:
        await message_to_edit.edit_text(text=f"Вы выбрали кампус *Санкт-Петербург*", parse_mode="Markdown")
        await call.message.answer("Спасибо за ответы" + u"☺️" + "\n\n" + "Теперь вы можете задавать мне вопросы!",
                                  parse_mode="Markdown")
        await asyncio.sleep(1.0)
        users_logs[call.from_user.id]["Уровень образования"] = "Бакалавриат"
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у вас вопрос?", parse_mode="Markdown")
        await state.set_state(ThemeStates.get_theme)
        return


@user_router.message(F.text, CollectionStates.choice_campus)
async def campus_back(message: Message, state: FSMContext):
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        if users_logs[message.from_user.id] == "Студент":
            await message.answer(f"Пожалуйста, выбери свой кампус выше.", parse_mode="Markdown")
        else:
            await message.answer(f"Пожалуйста, выберите свой кампус выше.", parse_mode="Markdown")
        await state.set_state(CollectionStates.choice_campus)


@user_router.callback_query(F.data == 'baka_st', CollectionStates.study_stage)
async def study_stage_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    await message_to_edit.edit_text(text=f"Ты выбрал(а) уровень образования *Бакалавриат*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    await call.message.answer("Спасибо за ответы" + u"☺️" + "\n\n" + "Теперь ты можешь задавать мне вопросы!",
                              parse_mode="Markdown")
    await asyncio.sleep(1.0)
    users_logs[call.from_user.id]["Уровень образования"] = "Бакалавриат"
    await call.message.answer(f"*{data.get("name")}, *" +
                              f"какой у тебя вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'spec_st', CollectionStates.study_stage)
async def study_stage_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    await message_to_edit.edit_text(text=f"Ты выбрал(а) уровень образования *Специалитет*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    await call.message.answer("Спасибо за ответы" + u"☺️" + "\n\n" + "Теперь ты можешь задавать мне вопросы!",
                              parse_mode="Markdown")
    await asyncio.sleep(1.0)
    users_logs[call.from_user.id]["Уровень образования"] = "Специалитет"
    await call.message.answer(f"*{data.get("name")}, *" +
                              f"какой у тебя вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'mag_st', CollectionStates.study_stage)
async def study_stage_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    await message_to_edit.edit_text(text=f"Ты выбрал(а) уровень образования *Магистратура*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    await call.message.answer("Спасибо за ответы" + u"☺️" + "\n\n" + "Теперь ты можешь задавать мне вопросы!",
                              parse_mode="Markdown")
    await asyncio.sleep(1.0)
    users_logs[call.from_user.id]["Уровень образования"] = "Магистратура"
    await call.message.answer(f"*{data.get("name")}, *" +
                              f"какой у тебя вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'asp_st', CollectionStates.study_stage)
async def study_stage_choice_process(call: CallbackQuery, state: FSMContext):
    await asyncio.sleep(0.5)
    await call.message.answer(f"*Аспирантура* находится в разработке, выбери другой уровень образования.",
                              parse_mode="Markdown")
    await state.set_state(CollectionStates.study_stage)


@user_router.message(F.text, CollectionStates.study_stage)
async def study_stage_back(message: Message, state: FSMContext):
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        if users_logs[message.from_user.id] == "Студент":
            await message.answer("Пожалуйста, выбери свой уровень образования выше.",
                             parse_mode="Markdown")
        else:
            await message.answer("Пожалуйста, выберите свой уровень образования выше.",
                                 parse_mode="Markdown")
        await state.set_state(CollectionStates.study_stage)


@user_router.callback_query(F.data == 'back', CollectionStates.study_stage)
async def study_stage_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    await bot.delete_message(chat_id=call.from_user.id,
                             message_id=message_to_edit.message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        campus_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                f"из какого ты кампуса? ",
                                                reply_markup=get_campus(), parse_mode="Markdown")
    else:
        campus_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                    f"из какого вы кампуса? ",
                                                    reply_markup=get_campus(), parse_mode="Markdown")
    await state.update_data(message_to_edit=campus_question)
    await state.set_state(CollectionStates.choice_campus)


# Команда statistics

@user_router.message(Command(command_name), StateFilter("*"))
async def statistics_process(message: Message, state: FSMContext):
    await state.clear()
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        wait_message = await message.answer(f"_Подготовка статистики..._", parse_mode="Markdown")
        approbation_logs = await load_data(0, await get_logs_name())
        normal_questions, bad_questions, unsure_questions = [], [], []
        categories_good_retrieval, categories_bad_retrieval, categories_unsure_retrieval, all_categories_retrieval = {}, {}, {}, {}

        for log in approbation_logs:
            all_categories_retrieval[
                log.get("Категория вопроса", log["question_filters"][0])] = all_categories_retrieval.get(
                log.get("Категория вопроса", log["question_filters"][0]), 0) + 1
            if log["chat_history"]["old_answers"][-1].count("Я могу ответить на ваш вопрос только частично"):
                categories_unsure_retrieval[
                    log.get("Категория вопроса", log["question_filters"][0])] = categories_unsure_retrieval.get(
                    log.get("Категория вопроса", log["question_filters"][0]), 0) + 1
                unsure_questions.append(log)
            elif log["chat_history"]["old_answers"][-1].count("Я не смог найти") or log["chat_history"]["old_answers"][
                -1].count("К сожалению") or log["chat_history"]["old_answers"][-1].count(
                    "Как у нейросетевой модели, у меня может не быть настроения. Может поговорим на другую тему?") or \
                    log["chat_history"]["old_answers"][-1].count("Сервер не отвечает"):
                categories_bad_retrieval[
                    log.get("Категория вопроса", log["question_filters"][0])] = categories_bad_retrieval.get(
                    log.get("Категория вопроса", log["question_filters"][0]), 0) + 1
                bad_questions.append(log)
            else:
                categories_good_retrieval[
                    log.get("Категория вопроса", log["question_filters"][0])] = categories_good_retrieval.get(
                    log.get("Категория вопроса", log["question_filters"][0]), 0) + 1
                normal_questions.append(log)

        excel_file = await create_excel_file(normal_questions, bad_questions, unsure_questions)
        categories_all_text_retrieval = "*Распределение всех вопросов по категориям: *\n"
        for category in all_categories_retrieval.keys():
            categories_all_text_retrieval += category + ": " + str(all_categories_retrieval[category]) + "\n"

        categories_good_text_retrieval = "*Распределение вопросов с полным ответом: *\n"
        for category in categories_good_retrieval.keys():
            categories_good_text_retrieval += category + ": " + str(categories_good_retrieval[category]) + "\n"

        categories_bad_text_retrieval = "*Распределение вопросов без ответа: *\n"
        for category in categories_bad_retrieval.keys():
            categories_bad_text_retrieval += category + ": " + str(categories_bad_retrieval[category]) + "\n"

        categories_unsure_text_retrieval = "*Распределение вопросов с частичным ответом: *\n"
        for category in categories_unsure_retrieval.keys():
            categories_unsure_text_retrieval += category + ": " + str(categories_unsure_retrieval[category]) + "\n"

        await asyncio.sleep(0.5)
        overall_statistics = f"*Статистика:*" + "\n" + f"Общее количество вопросов: " + str(
            len(approbation_logs)) + "\n" + f"Количество полных ответов: " + str(
            len(normal_questions)) + "\n" + f"Количество частичных ответов: " + str(
            len(unsure_questions)) + "\n" + f"Количество вопросов без ответа: " + str(len(bad_questions))
        if len(categories_all_text_retrieval):
            overall_statistics += "\n\n" + categories_all_text_retrieval
        await wait_message.edit_text(text=overall_statistics, parse_mode="Markdown")
        await asyncio.sleep(0.5)
        if len(categories_good_retrieval):
            await message.answer(categories_good_text_retrieval, parse_mode="Markdown")
        await asyncio.sleep(0.5)
        if len(categories_bad_retrieval):
            await message.answer(categories_bad_text_retrieval, parse_mode="Markdown")
        await asyncio.sleep(0.5)
        if len(categories_unsure_retrieval):
            await message.answer(categories_unsure_text_retrieval, parse_mode="Markdown")
        await asyncio.sleep(0.5)
        await message.answer_document(excel_file, caption="Таблица со всеми вопросами")
        await asyncio.sleep(0.5)
        await message.answer_document(FSInputFile(await get_logs_name()), caption="Логи в json формате")
        return


# Команда для получения ссылки на обратную связь

@user_router.message(Command("feedback"), StateFilter("*"))
async def get_feedback(message: Message, state: FSMContext):
    await state.clear()
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        await state.update_data(
            chat_history={"old_contexts": [], "old_questions": [], "old_answers": [], "cleaned_contexts": []})
        await put_log_user_id(message.from_user.id)
        if user_database.get(f"{message.from_user.id}") is None:
            await message.answer(f"_Данных о тебе не найдено, пожалуйста, пройди небольшую регистрацию._",
                                 parse_mode="Markdown")
            await state.update_data(user_database=user_database)
            await asyncio.sleep(0.5)
            first_message = await message.answer(f"*Привет!*👋" + "\n" + "Добро пожаловать в чат-бот НИУ ВШЭ!" +
                                                 "\n\n" + "Я твой ИИ-помощник 🚀, готов помочь с учебными вопросами и не только." +
                                                 "\n\n" + "Перед началом мне нужно задать тебе пару вопросов 🙏" + "\n\n" +
                                                 f"*Как я могу к тебе обращаться?*😊" + "\n\n" + f"_Это тестовая версия телеграм-бота, "
                                                                                                f"представляющая собой систему вопрос-ответ. Пожалуйста, строго придерживайтесь инструкций бота._",
                                                 parse_mode="Markdown")
            await state.update_data(last_message_id=first_message.message_id)
            await state.set_state(MainStates.get_user_name_state)
            return
        users_logs[message.from_user.id]["Выбранная роль"] = user_database[str(message.from_user.id)]["Выбранная роль"]
        users_logs[message.from_user.id]["Кампус"] = user_database[str(message.from_user.id)]["Кампус"]
        users_logs[message.from_user.id]["Уровень образования"] = user_database[str(message.from_user.id)][
            "Уровень образования"]
        await state.update_data(name=user_database[str(message.from_user.id)]["Никнэйм"])
        await message.answer(
            f"Буду признателен, если найдёшь минутку, чтобы заполнить форму обратной связи по ссылке. Это поможет мне стать лучше!😊" + "\n\n" + "https://forms.yandex.ru/cloud/688626ebeb614611471b4c22" + "\n\n" + "После заполнения формы можешь сразу задать мне новый вопрос!💬")
        await state.set_state(ThemeStates.get_theme)


# Команда change_info и ее блоки

@user_router.message(Command("change_info"), StateFilter("*"))
async def change_information(message: Message, state: FSMContext):
    await state.clear()
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        await state.update_data(
            chat_history={"old_contexts": [], "old_questions": [], "old_answers": [], "cleaned_contexts": []})
        await put_log_user_id(message.from_user.id)
        if user_database.get(f"{message.from_user.id}") is None:
            await message.answer(f"_Данных о тебе не найдено, пожалуйста, пройди небольшую регистрацию._",
                                 parse_mode="Markdown")
            await asyncio.sleep(0.5)
            first_message = await message.answer(f"*Привет!*👋" + "\n" + "Добро пожаловать в чат-бот НИУ ВШЭ!" +
                                                 "\n\n" + "Я твой ИИ-помощник 🚀, готов помочь с учебными вопросами и не только." +
                                                 "\n\n" + "Перед началом мне нужно задать тебе пару вопросов 🙏" + "\n\n" +
                                                 f"*Как я могу к тебе обращаться?*😊" + "\n\n" + f"_Это тестовая версия телеграм-бота, "
                                                                                                f"представляющая собой систему вопрос-ответ. Пожалуйста, строго придерживайтесь инструкций бота._",
                                                 parse_mode="Markdown")
            await state.update_data(last_message_id=first_message.message_id)
            await state.set_state(MainStates.get_user_name_state)
        else:
            users_logs[message.from_user.id]["Выбранная роль"] = user_database[str(message.from_user.id)][
                "Выбранная роль"]
            users_logs[message.from_user.id]["Кампус"] = user_database[str(message.from_user.id)]["Кампус"]
            users_logs[message.from_user.id]["Уровень образования"] = user_database[str(message.from_user.id)][
                "Уровень образования"]
            if users_logs[message.from_user.id]["Выбранная роль"] == "Студент":
                asking_info_for_change = await message.answer(
                    f"*{user_database[str(message.from_user.id)]["Никнэйм"]}, *" + "выбери нужную опцию",
                    reply_markup=change_option_for_student(), parse_mode="Markdown")
            else:
                asking_info_for_change = await message.answer(
                    f"*{user_database[str(message.from_user.id)]["Никнэйм"]}, *" + "выберите нужную опцию",
                    reply_markup=change_option_for_staff(), parse_mode="Markdown")
            await state.update_data(last_message_id=asking_info_for_change.message_id,
                                    name=user_database[str(message.from_user.id)]["Никнэйм"])
            await state.set_state(MainStates.reversion_branches)


@user_router.callback_query(F.data == 'name', MainStates.reversion_branches)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await call.message.answer("Напиши свое " + f"*новое имя*", parse_mode="Markdown")
    else:
        await call.message.answer("Напишите свое " + f"*новое имя*", parse_mode="Markdown")
    await state.set_state(ChangeStates.change_name)


@user_router.message(F.text, ChangeStates.change_name)
async def name_altering(message: Message, state: FSMContext):
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(1)
        if not re.compile(r"^[A-Za-zА-Яа-яЁё\- ]{1,20}$").fullmatch(message.text):
            check_message = await message.answer(f"Пожалуйста, не используй символы и цифры. Напишите имя ещё раз.",
                                                 parse_mode="Markdown")
            await state.update_data(last_message_id=check_message.message_id)
            await state.set_state(ChangeStates.change_name)
            return
        user_database[str(message.from_user.id)]["Никнэйм"] = message.text
        await save_data(user_database_storage, user_database)
        await message.answer(f"Имя успешно изменено" + u"😊", parse_mode="Markdown")
        await asyncio.sleep(0.5)
        if users_logs[message.from_user.id]["Выбранная роль"]  == "Студент":
            await message.answer(f"*{message.text}, *" +
                             f"какой у тебя вопрос?", parse_mode="Markdown")
        else:
            await message.answer(f"*{message.text}, *" +
                                 f"какой у вас вопрос?", parse_mode="Markdown")
        await state.update_data(name=message.text)
        await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'campus', MainStates.reversion_branches)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"]  == "Студент":
        campus_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                    f"из какого ты кампуса? ",
                                                    reply_markup=get_campus(), parse_mode="Markdown")
    else:
        campus_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                    f"из какого вы кампуса? ",
                                                    reply_markup=get_campus(), parse_mode="Markdown")
    await state.update_data(last_message_id=campus_question.message_id)
    await state.set_state(ChangeStates.change_campus)


@user_router.callback_query(F.data == 'level_of_knowledge', MainStates.reversion_branches)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    study_stage_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                     f"какой твой уровень образования?"
                                                     , reply_markup=get_change_study_stage(), parse_mode="Markdown")
    await state.update_data(last_message_id=study_stage_question.message_id)
    await state.set_state(ChangeStates.change_study_level)


@user_router.callback_query(F.data == 'rewrite_all', MainStates.reversion_branches)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    await call.message.answer("Данные успешно " + f"*удалены*", parse_mode="Markdown")
    del user_database[str(call.from_user.id)]
    await save_data(user_database_storage, user_database)
    await asyncio.sleep(0.5)
    first_message = await call.message.answer(f"*Привет!*👋" + "\n" + "Добро пожаловать в чат-бот НИУ ВШЭ!" +
                                              "\n\n" + "Я твой ИИ-помощник 🚀, готов помочь с учебными вопросами и не только." +
                                              "\n\n" + "Перед началом мне нужно задать тебе пару вопросов 🙏" + "\n\n" +
                                              f"*Как я могу к тебе обращаться?*😊" + "\n\n" + f"_Это тестовая версия телеграм-бота, "
                                                                                             f"представляющая собой систему вопрос-ответ. Пожалуйста, строго придерживайтесь инструкций бота._",
                                              parse_mode="Markdown")
    await state.update_data(last_message_id=first_message.message_id)
    await memory_freeing(call.from_user.id)
    await put_log_user_id(call.from_user.id)
    await state.set_state(MainStates.get_user_name_state)


@user_router.callback_query(F.data == 'msk_camp', ChangeStates.change_campus)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    user_database[str(call.from_user.id)]["Кампус"], users_logs[call.from_user.id]["Кампус"] = "Москва", "Москва"
    await save_data(user_database_storage, user_database)
    await call.message.answer("Данные изменены. Новый кампус: " + f"*Москва*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await call.message.answer(f"*{data.get("name")}, *" +
                              f"какой у тебя вопрос?", parse_mode="Markdown")
    else:
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у вас вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'nn_camp', ChangeStates.change_campus)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    user_database[str(call.from_user.id)]["Кампус"], users_logs[call.from_user.id][
        "Кампус"] = "Нижний Новгород", "Нижний Новгород"
    await save_data(user_database_storage, user_database)
    await call.message.answer("Данные изменены. Новый кампус: " + f"*Нижний Новгород*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у тебя вопрос?", parse_mode="Markdown")
    else:
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у вас вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'perm_camp', ChangeStates.change_campus)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    user_database[str(call.from_user.id)]["Кампус"], users_logs[call.from_user.id]["Кампус"] = "Пермь", "Пермь"
    await save_data(user_database_storage, user_database)
    await call.message.answer("Данные изменены. Новый кампус: " + f"*Пермь*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у тебя вопрос?", parse_mode="Markdown")
    else:
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у вас вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'spb_camp', ChangeStates.change_campus)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    user_database[str(call.from_user.id)]["Кампус"], users_logs[call.from_user.id][
        "Кампус"] = "Санкт-Петербург", "Санкт-Петербург"
    await save_data(user_database_storage, user_database)
    await call.message.answer("Данные изменены. Новый кампус: " + f"*Санкт-Петербург*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у тебя вопрос?", parse_mode="Markdown")
    else:
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у вас вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'baka_st', ChangeStates.change_study_level)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    user_database[str(call.from_user.id)]["Уровень образования"], users_logs[call.from_user.id][
        "Уровень образования"] = "Бакалавриат", "Бакалавриат"
    await save_data(user_database_storage, user_database)
    await call.message.answer("Данные изменены. Новый уровень образования: " + f"*Бакалавриат*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у тебя вопрос?", parse_mode="Markdown")
    else:
        await call.message.answer(f"*{data.get("name")}, *" +
                                  f"какой у вас вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'spec_st', ChangeStates.change_study_level)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    user_database[str(call.from_user.id)]["Уровень образования"], users_logs[call.from_user.id][
        "Уровень образования"] = "Специалитет", "Специалитет"
    await save_data(user_database_storage, user_database)
    await call.message.answer("Данные изменены. Новый уровень образования: " + f"*Специалитет*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    await call.message.answer(f"*{data.get("name")}, *" +
                              f"какой у тебя вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'mag_st', ChangeStates.change_study_level)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await asyncio.sleep(0.5)
    user_database[str(call.from_user.id)]["Уровень образования"], users_logs[call.from_user.id][
        "Уровень образования"] = "Магистратура", "Магистратура"
    await save_data(user_database_storage, user_database)
    await call.message.answer("Данные изменены. Новый уровень образования: " + f"*Магистратура*", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    await call.message.answer(f"*{data.get("name")}, *" +
                              f"какой у тебя вопрос?", parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'asp_st', ChangeStates.change_study_level)
async def alter_info_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_message_id")
    await asyncio.sleep(0.5)
    if last_message_id:
        await bot.delete_message(chat_id=call.from_user.id, message_id=last_message_id)  # Удаление последнего сообщения
    await call.message.answer(f"_Этот уровень образования находится в разработке_", parse_mode="Markdown")
    await asyncio.sleep(0.5)
    study_stage_question = await call.message.answer(f"*{data.get("name")}, *" +
                                                     f"какой твой уровень образования?"
                                                     , reply_markup=get_change_study_stage(), parse_mode="Markdown")
    await state.update_data(last_message_id=study_stage_question.message_id)
    await state.set_state(ChangeStates.change_study_level)
    # user_database[str(call.from_user.id)]["Уровень образования"],  users_logs[call.from_user.id]["Уровень образования"] =  "Аспирантура", "Аспирантура"
    # await save_data(user_database_storage, user_database)
    # await call.message.answer("Данные изменены. Новый уровень образования: " + f"*Аспирантура*", parse_mode="Markdown")
    # theme_question = await call.message.answer(f"*{data.get("name")}, *" +
    #                                            "выбери категорию твоего вопроса из списка ниже: "
    #                                            , reply_markup=get_theme_keyboard(), parse_mode="Markdown")
    # await state.update_data(last_message_id=theme_question.message_id)
    # await state.set_state(ThemeStates.get_theme)


# Блоки получения вопроса и взамодействия с ними

@user_router.message(F.text, ThemeStates.get_theme)
async def get_theme(message: Message, state: FSMContext):
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        data = await state.get_data()
        chat_history = data.get("chat_history")
        message_to_edit = data.get("message_to_edit")
        if message_to_edit is not None and len(chat_history["old_answers"]):
            await asyncio.sleep(0.5)
            try:
                await message_to_edit.edit_text(
                    text=f"*Ответ нейросети: *" + "\n\n" + f"{chat_history["old_answers"][-1]}",
                    reply_markup=None, parse_mode="Markdown")
            except TelegramBadRequest as e:
                if "message is not modified" not in str(e):
                    raise
            finally:
                chat_history = {"old_contexts": [], "old_questions": [], "old_answers": [], "cleaned_contexts": []}
                await state.update_data(chat_history={"old_contexts": [], "old_questions": [], "old_answers": [],
                                                      "cleaned_contexts": []})
        # Сохраняем в user_database информацию о пользователе
        if user_database.get(str(message.from_user.id)) is None:
            user_info = \
                {"Никнэйм": data.get("name"),
                 "Выбранная роль": users_logs[message.from_user.id]["Выбранная роль"],
                 "Кампус": users_logs[message.from_user.id]["Кампус"],
                 "Уровень образования": users_logs[message.from_user.id]["Уровень образования"]
                 }
            await add_user_info(user_database_storage, str(message.from_user.id), user_info)
        await asyncio.sleep(0.5)
        question, category, confidence_level = await get_question_theme(message.text)
        if 0.65 < confidence_level < 0.80 or category == "Ошибка":
            try:
                message_to_class_edit = data.get("message_to_class_edit")
                if users_logs[message.from_user.id]["Выбранная роль"] == "Студент":
                    await message_to_class_edit.edit_text(text="К сожалению, я не уверен в категории твоего вопроса.",
                                                          reply_markup=None, parse_mode="Markdown")
                else:
                    await message_to_class_edit.edit_text(text="К сожалению, я не уверен в категории вашего вопроса.",
                                                          reply_markup=None, parse_mode="Markdown")

            except TelegramBadRequest as e:
                if "message is not modified" not in str(e) or "NoneType" not in str(e):
                    raise
            finally:
                await asyncio.sleep(0.5)
                if users_logs[message.from_user.id]["Выбранная роль"] == "Студент":
                    another_question_message = await message.answer(
                        f"К сожалению, я не уверен в категории твоего вопроса.\n\nПожалуйста, выбери категорию ниже.",
                        reply_markup=get_theme_keyboard(),
                        parse_mode="Markdown")
                else:
                    another_question_message = await message.answer(
                        f"К сожалению, я не уверен в категории вашего вопроса.\n\nПожалуйста, выберите категорию ниже.",
                        reply_markup=get_theme_keyboard(),
                        parse_mode="Markdown")
                await state.update_data(question=message.text, message_to_class_edit=another_question_message)
                await state.set_state(ThemeStates.get_theme)
                return
        elif confidence_level < 0.65:
            try:
                message_to_class_edit = data.get("message_to_class_edit")
                await message_to_class_edit.edit_text(text="Извините, я не совсем понял ваш вопрос.", reply_markup=None,
                                                      parse_mode="Markdown")
            except TelegramBadRequest as e:
                if "message is not modified" not in str(e) or "NoneType" not in str(e):
                    raise
            finally:
                await asyncio.sleep(0.5)
                await message.answer(
                    f"Извините, я не совсем понял ваш вопрос.\n\nМожете, пожалуйста, переформулировать его?",
                    parse_mode="Markdown")
                await state.set_state(ThemeStates.get_theme)
                return

        await asyncio.sleep(0.5)
        users_logs[message.from_user.id]["Категория вопроса"] = categories.get(category, category)
        await asyncio.sleep(0.5)
        ask_theme_choice = await message.answer(
            f"Категория твоего вопроса:\n*{category}*", reply_markup=get_theme_retrieval_keyboard(),
            parse_mode="Markdown")
        await state.update_data(category_question=ask_theme_choice, question=message.text, chat_history=chat_history)
        await state.set_state(ThemeStates.get_theme_choice)


# Обработка выбора пользователем категории

@user_router.callback_query(F.data == 'confirm_theme', ThemeStates.get_theme_choice)
async def confirm_theme(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    chat_history = data.get("chat_history")
    category_question = data.get("category_question")
    question = data.get("question")
    name = data.get("name")
    await asyncio.sleep(0.5)
    await category_question.edit_text(
        text=f"Категория твоего вопроса:\n*{users_logs[call.from_user.id]["Категория вопроса"]}*",
        reply_markup=None, parse_mode="Markdown")
    user_filters = [users_logs[call.from_user.id]["Кампус"],
                    users_logs[call.from_user.id]["Уровень образования"].lower()]
    addons_abb = await extract_terms_simple(question)
    question_filters = [users_logs[call.from_user.id]["Категория вопроса"]] + addons_abb
    answer_of_ai, chat_history = await request_to_ai_message(0, name, call.from_user.id, question, chat_history,
                                                             question_filters, user_filters)
    await state.update_data(message_to_class_edit=None, message_to_edit=answer_of_ai, chat_history=chat_history)
    await add_data(0, users_logs[call.from_user.id])
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'change_theme', ThemeStates.get_theme_choice)
async def change_theme(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    await asyncio.sleep(0.5)
    category_question = data.get("category_question")
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        another_question_message = await category_question.edit_text(text="Пожалуйста, выбери категорию ниже.",
                                                                     reply_markup=get_theme_keyboard(),
                                                                     parse_mode="Markdown")
    else:
        another_question_message = await category_question.edit_text(text="Пожалуйста, выберите категорию ниже.",
                                                                     reply_markup=get_theme_keyboard(),
                                                                     parse_mode="Markdown")
    await state.update_data(message_to_class_edit=another_question_message)
    await state.set_state(ThemeStates.get_theme)


@user_router.message(F.text, ThemeStates.get_theme_choice)
async def outback_response(message: Message, state: FSMContext):
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        if users_logs[message.from_user.id]["Выбранная роль"] == "Студент":
            await message.answer(
                "Пожалуйста, выбери одну из опций выше." + "\n\n" + f"Если хочешь задать другой вопрос - нажми на /start 🚀",
                parse_mode="Markdown")
        else:
            await message.answer(
                "Пожалуйста, выберите одну из опций выше." + "\n\n" + f"Если хотите задать другой вопрос - нажмите на /start 🚀",
                parse_mode="Markdown")
        await state.set_state(ThemeStates.get_theme_choice)


# Обработка случая неопределения категории вопроса

@user_router.callback_query(F.data == 'yes', ThemeStates.get_theme)
async def last_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    chat_history = data.get("chat_history")
    message_to_edit = data.get("message_to_edit")
    await add_user_mark(users_logs[call.from_user.id], "+")
    await asyncio.sleep(0.5)
    await message_to_edit.edit_text(text=f"*Ответ нейросети: *" + "\n\n" + f"{chat_history["old_answers"][-1]}" + "\n\n"
                                         + "Спасибо за оценку, " + f"*{data.get("name")}*" + u"☺️",
                                    reply_markup=None, parse_mode="Markdown")
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == 'no', ThemeStates.get_theme)
async def last_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    chat_history = data.get("chat_history")
    message_to_edit = data.get("message_to_edit")
    await add_user_mark(users_logs[call.from_user.id], "-")
    await asyncio.sleep(0.5)
    answer_message = await message_to_edit.edit_text(
        text=f"*Ответ нейросети: *" + "\n\n" + f"{chat_history["old_answers"][-1]}" + "\n\n"
             + "Спасибо за оценку, " + f"*{data.get("name")}*" + u"☺️",
        reply_markup=another_option(), parse_mode="Markdown")
    await state.update_data(message_to_edit=answer_message)
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == '+', ThemeStates.get_theme)
async def last_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    chat_history = data.get("chat_history")
    message_to_edit = data.get("message_to_edit")
    await add_user_mark(users_logs[call.from_user.id], "+")
    await asyncio.sleep(0.5)
    answer_message = await message_to_edit.edit_text(
        text=f"*Ответ нейросети: *" + "\n\n" + f"{chat_history["old_answers"][-1]}" + "\n\n"
             + "Спасибо за оценку, " + f"*{data.get("name")}*" + u"☺️", parse_mode="Markdown")
    await state.update_data(message_to_edit=answer_message,
                            chat_history={"old_contexts": [], "old_questions": [], "old_answers": [],
                                          "cleaned_contexts": []})
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(F.data == '-', ThemeStates.get_theme)
async def last_choice_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    chat_history = data.get("chat_history")
    message_to_edit = data.get("message_to_edit")
    await add_user_mark(users_logs[call.from_user.id], "-")
    await asyncio.sleep(0.5)
    answer_message = await message_to_edit.edit_text(
        text=f"*Ответ нейросети: *" + "\n\n" + f"{chat_history["old_answers"][-1]}" + "\n\n"
             + "Спасибо за оценку, " + f"*{data.get("name")}*" + u"☺️", parse_mode="Markdown")
    await state.update_data(message_to_edit=answer_message,
                            chat_history={"old_contexts": [], "old_questions": [], "old_answers": [],
                                          "cleaned_contexts": []})
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(lambda callback: callback.data not in ['yes', 'no', 'add_to_exist_question', '+', '-'],
                            ThemeStates.get_theme)
async def get_theme(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    name = data.get("name")
    chat_history = data.get("chat_history")
    question = data.get("question")
    message_to_class_edit = data.get("message_to_class_edit")
    users_logs[call.from_user.id]["Категория вопроса"] = categories.get(item_theme_interpretation[call.data],
                                                                        item_theme_interpretation[call.data])
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        await message_to_class_edit.edit_text(
            text=f"Категория твоего вопроса: " + "\n" + f"*{users_logs[call.from_user.id]["Категория вопроса"]}*" + "\n\n" + f"Если хочешь задать другой вопрос - нажми на /start 🚀",
            parse_mode="Markdown")
    else:
        await message_to_class_edit.edit_text(
            text=f"Категория вашего вопроса: " + "\n" + f"*{users_logs[call.from_user.id]["Категория вопроса"]}*" + "\n\n" + f"Если хотите задать другой вопрос - нажмите на /start 🚀",
            parse_mode="Markdown")
    await asyncio.sleep(0.8)
    if users_logs[call.from_user.id]["Категория вопроса"] == "Учеба":
        if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
            choose_subcategory_message = await message_to_class_edit.edit_text(
                text=f"Категория твоего вопроса: *{users_logs[call.from_user.id]["Категория вопроса"]}*\nВыбери нужный раздел" + "\n\n" + f"Если хочешь задать другой вопрос - нажми на /start 🚀",
                reply_markup=get_study_keyboard(), parse_mode="Markdown")
        else:
            choose_subcategory_message = await message_to_class_edit.edit_text(
                text=f"Категория вашего вопроса: *{users_logs[call.from_user.id]["Категория вопроса"]}*\nВыберите нужный раздел" + "\n\n" + f"Если хотите задать другой вопрос - нажмите на /start 🚀",
                reply_markup=get_study_keyboard(), parse_mode="Markdown")
        await state.update_data(keyboard_case=1,
                                message_to_class_edit=choose_subcategory_message)
        await state.set_state(ThemeStates.get_sub_theme)
        return
    elif users_logs[call.from_user.id]["Категория вопроса"] == "Социальные вопросы":
        if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
            choose_subcategory_message = await message_to_class_edit.edit_text(
                text=f"Категория твоего вопроса: *{users_logs[call.from_user.id]["Категория вопроса"]}*\nВыбери нужный раздел" + "\n\n" + f"Если хочешь задать другой вопрос - нажми на /start 🚀",
                reply_markup=get_social_keyboard(), parse_mode="Markdown")
        else:
            choose_subcategory_message = await message_to_class_edit.edit_text(
                text=f"Категория вашего вопроса: *{users_logs[call.from_user.id]["Категория вопроса"]}*\nВыберите нужный раздел" + "\n\n" + f"Если хотите задать другой вопрос - нажмите на /start 🚀",
                reply_markup=get_social_keyboard(), parse_mode="Markdown")
        await state.update_data(keyboard_case=2,
                                message_to_class_edit=choose_subcategory_message)
        await state.set_state(ThemeStates.get_sub_theme)
        return
    await asyncio.sleep(0.5)
    user_filters = [users_logs[call.from_user.id]["Кампус"],
                    users_logs[call.from_user.id]["Уровень образования"].lower()]
    addons_abb = await extract_terms_simple(question)
    question_filters = [users_logs[call.from_user.id]["Категория вопроса"]] + addons_abb
    answer_of_ai, chat_history = await request_to_ai_message(0, name, call.from_user.id, question, chat_history,
                                                             question_filters, user_filters)
    await state.update_data(message_to_class_edit=None, message_to_edit=answer_of_ai, chat_history=chat_history,
                            last_message_id="")
    await add_data(0, users_logs[call.from_user.id])
    await state.set_state(ThemeStates.get_theme)


@user_router.callback_query(ThemeStates.get_sub_theme)
async def get_sub_theme(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    message_to_class_edit = data.get("message_to_class_edit")
    keyboard_case = data.get("keyboard_case")
    chat_history = data.get("chat_history")
    name = data.get("name")
    question = data.get("question")
    await asyncio.sleep(0.5)
    if keyboard_case == 1:
        if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
            await message_to_class_edit.edit_text(
                text=f"Категория твоего вопроса:\n*{users_logs[call.from_user.id]["Категория вопроса"]}*"
                     f"\nПодкатегория: *{study_categories[call.data]}*",
                reply_markup=None, parse_mode="Markdown")
        else:
            await message_to_class_edit.edit_text(
                text=f"Категория вашего вопроса:\n*{users_logs[call.from_user.id]["Категория вопроса"]}*"
                     f"\nПодкатегория: *{study_categories[call.data]}*",
                reply_markup=None, parse_mode="Markdown")
        users_logs[call.from_user.id]["Категория вопроса"] = study_categories[call.data]
    else:
        if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
            await message_to_class_edit.edit_text(
                text=f"Категория твоего вопроса:\n*{users_logs[call.from_user.id]["Категория вопроса"]}*"
                     f"\nПодкатегория: *{social_categories[call.data]}*",
                reply_markup=None, parse_mode="Markdown")
        else:
            await message_to_class_edit.edit_text(
                text=f"Категория вашего вопроса:\n*{users_logs[call.from_user.id]["Категория вопроса"]}*"
                     f"\nПодкатегория: *{social_categories[call.data]}*",
                reply_markup=None, parse_mode="Markdown")
        users_logs[call.from_user.id]["Категория вопроса"] = social_categories[call.data]
    await asyncio.sleep(0.5)
    user_filters = [users_logs[call.from_user.id]["Кампус"],
                    users_logs[call.from_user.id]["Уровень образования"].lower()]
    addons_abb = await extract_terms_simple(question)
    question_filters = [users_logs[call.from_user.id]["Категория вопроса"]] + addons_abb
    answer_of_ai, chat_history = await request_to_ai_message(0, name, call.from_user.id, question, chat_history,
                                                             question_filters, user_filters)
    await state.update_data(message_to_class_edit=None, message_to_edit=answer_of_ai, chat_history=chat_history,
                            last_message_id="")
    await add_data(0, users_logs[call.from_user.id])
    await state.set_state(ThemeStates.get_theme)


@user_router.message(F.text, ThemeStates.get_sub_theme)
async def outback_response(message: Message, state: FSMContext):
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        await asyncio.sleep(0.5)
        if users_logs[message.from_user.id]["Выбранная роль"] == "Студент":
            await message.answer("Пожалуйста, выбери категорию вопроса выше.")
        else:
            await message.answer("Пожалуйста, выберите категорию вопроса выше.")
        await state.set_state(ThemeStates.get_sub_theme)


# Блок работы с вопросом

@user_router.callback_query(F.data == 'add_to_exist_question', ThemeStates.get_theme)
async def add_to_question_process(call: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    chat_history = data.get("chat_history")
    message_to_edit = data.get("message_to_edit")
    await asyncio.sleep(0.5)
    await message_to_edit.edit_text(text=f"*Ответ нейросети: *" + "\n\n" + f"{chat_history["old_answers"][-1]}" + "\n\n"
                                         + "Спасибо за оценку, " + f"*{data.get("name")}*" + u"☺️",
                                    reply_markup=None, parse_mode="Markdown"),
    await asyncio.sleep(0.5)
    if users_logs[call.from_user.id]["Выбранная роль"] == "Студент":
        add_to_question_message = await call.message.answer(
            f"*{data.get("name")}, *" + f"попробуй дополнить свой вопрос: " + "\n\n" + chat_history["old_questions"][-1]
            , parse_mode="Markdown")
    else:
        add_to_question_message = await call.message.answer(
            f"*{data.get("name")}, *" + f"попробуйте дополнить ваш вопрос: " + "\n\n" + chat_history["old_questions"][-1]
            , parse_mode="Markdown")
    await state.update_data(message_to_edit=add_to_question_message)
    await state.set_state(CollectionStates.add_to_exist_question)


# Блок уточняющего вопроса

@user_router.message(F.text, CollectionStates.add_to_exist_question)
async def add_to_exist_question(message: Message, state: FSMContext):
    async with ChatActionSender.typing(bot=bot, chat_id=message.chat.id):
        data = await state.get_data()
        chat_history = data.get("chat_history")
        message_to_edit = data.get("message_to_edit")
        question = data.get("question")
        name = data.get("name")
        if users_logs[message.from_user.id]["Выбранная роль"] == "Студент":
            await message_to_edit.edit_text(text=f"*{name}*, твой вопрос: \n\n{question}" + " " + f"{message.text}",
                                            parse_mode="Markdown")
        else:
            await message_to_edit.edit_text(text=f"*{name}*, ваш вопрос: \n\n{question}" + " " + f"{message.text}",
                                            parse_mode="Markdown")
        user_filters = [users_logs[message.from_user.id]["Кампус"],
                        users_logs[message.from_user.id]["Уровень образования"].lower()]
        addons_abb = await extract_terms_simple(question)
        question_filters = [users_logs[message.from_user.id]["Категория вопроса"]] + addons_abb
        answer_of_ai, chat_history = await request_to_ai_message(1, name, message.from_user.id,
                                                                 question + " " + message.text,
                                                                 chat_history, question_filters, user_filters)
        await state.update_data(message_to_class_edit=None, message_to_edit=answer_of_ai, chat_history=chat_history,
                                last_message_id="")
        await add_data(1, users_logs[message.from_user.id])
        await state.set_state(ThemeStates.get_theme)


# Функции

# Функция добавления оценки пользователя к ответу

async def add_user_mark(log, mark):
    data = await load_data(0, await get_logs_name())
    for i in range(10):
        if data[len(data) - 1 - i] == log:
            data[len(data) - 1 - i]["Оценка пользователя"] = mark
            await save_data(await get_logs_name(), data)
            break


# Жирный тектс
async def make_headers_bold(ws):
    for cell in ws[1]:
        cell.font = Font(bold=True)


# Установка ширины колонок

async def set_manual_column_widths(ws):
    column_widths = {
        "A": 40,  # Вопрос
        "B": 50,  # Ответ AI
        "C": 20,  # Категория вопроса
        "D": 30,  # user_filters
        "E": 30,  # question_filters
        "F": 50,  # Очищенный контекст
        "G": 70  # metadata_ai
    }
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width


async def create_excel_file(normal_questions, bad_questions, unsure_questions,
                            filename=questions_excel_file_destination):
    wb = Workbook()
    headers = ["Вопрос", "Ответ AI", "Категория вопроса",
               "user_filters", "question_filters", "Очищенный контекст", "metadata_ai"]

    # Первый лист
    ws1 = wb.active
    ws1.title = "Вопросы с ответом"
    ws1.append(headers)
    await make_headers_bold(ws1)
    for case in normal_questions:
        ws1.append([case["chat_history"]["old_questions"][-1],
                    case["chat_history"]["old_answers"][-1],
                    case.get("Категория вопроса", case["question_filters"][0]), str(case["user_filters"]),
                    str(case["question_filters"]),
                    str(case["chat_history"]["cleaned_contexts"]),
                    str(case["chat_history"]["old_contexts"])])

    await set_manual_column_widths(ws1)

    # Второй лист
    ws2 = wb.create_sheet(title="Вопросы без ответа")
    ws2.append(headers)
    await make_headers_bold(ws2)
    for case in bad_questions:
        ws2.append([case["chat_history"]["old_questions"][-1],
                    case["chat_history"]["old_answers"][-1],
                    case.get("Категория вопроса", case["question_filters"][0]), str(case["user_filters"]),
                    str(case["question_filters"]),
                    str(case["chat_history"]["cleaned_contexts"]),
                    str(case["chat_history"]["old_contexts"])])

    await set_manual_column_widths(ws2)

    # Третий лист
    ws3 = wb.create_sheet(title="Частичный ответ")
    ws3.append(headers)
    await make_headers_bold(ws3)
    for case in unsure_questions:
        ws3.append([case["chat_history"]["old_questions"][-1],
                    case["chat_history"]["old_answers"][-1],
                    case.get("Категория вопроса", case["question_filters"][0]), str(case["user_filters"]),
                    str(case["question_filters"]),
                    str(case["chat_history"]["cleaned_contexts"]),
                    str(case["chat_history"]["old_contexts"])])

    await set_manual_column_widths(ws3)

    # Сохраняем
    wb.save(filename)
    return FSInputFile(filename)


# Функция хэширования id

async def id_to_hash(id_str: str, key: bytes = b"arcane", length: int = 32) -> str:
    # возвращает base64url-представление HMAC-SHA256, можно усечь до length байт (рекомендуется >=16)
    mac = hmac.new(key, id_str.encode('utf-8'), hashlib.sha256).digest()
    token = base64.urlsafe_b64encode(mac).rstrip(b"=").decode('ascii')
    return token[:length]


# Функция обработки текста

async def find_relevant_contexts(docs: str, urls: List):
    try:
        pattern = r"Document\(metadata=\{.*?'source': '(.*?)'.*?\}, page_content='(.*?)'\)"
        matches = re.findall(pattern, docs)

        # Удаляем <mark> и </mark> из page_content
        cleaned_matches = [(url, re.sub(r'</?mark>', '', page_content)) for url, page_content in matches]

        # Составляем словарь {url: очищенный page_content}
        result_dict = {url: content for url, content in cleaned_matches}

        # Фильтруем только те url, которые есть в urls
        filtered_dict = {url: content for url, content in result_dict.items() if url in urls}

        # Если значений нет, вернуть пустую строку
        if not filtered_dict.values():
            return ["Контексты плохо выделились"]

        # Возвращаем только тексты
        return filtered_dict.values()
    except Exception as e:
        print(e)
        return ["Контексты плохо выделились"]


# Freeing memory

async def memory_freeing(user_id):
    if users_logs.get(user_id) is not None:
        del users_logs[user_id]


# Users logs

users_logs = {}


async def put_log_user_id(user_id):
    global users_logs
    main_log = {}
    users_logs[user_id] = main_log


# Загрузка данных

async def load_data(case_num, data_file):
    try:
        with open(data_file, 'r', encoding='utf-8') as file:
            return json.load(file)
    except FileNotFoundError:
        return {} if case_num else []


# Сохранение данных

async def save_data(data_file, data):
    with open(data_file, 'w', encoding='utf-8') as file:
        json.dump(data, file, ensure_ascii=False, indent=4)


# Формирование логов

async def get_logs_name() -> str:
    now = datetime.datetime.now(ZoneInfo("Europe/Moscow"))
    month = now.strftime("%B").lower()
    file_name = f"logs/{month}_logs_{now.year}.json"
    return file_name


# Добавление данных логов

async def add_data(case, logs):
    file_name = await get_logs_name()
    data = await load_data(0, file_name)
    # Получаем текущее время
    current_time = datetime.datetime.now(ZoneInfo("Europe/Moscow")).strftime("%Y-%m-%d %H:%M:%S")
    # Форматируем текущее время в строку
    if case == 0:
        logs["Дата вопроса"] = current_time
    elif case == 1:
        logs["Дата уточняющего вопроса"] = current_time
    else:
        raise ValueError("Недопустимое значение case")
    data.append(logs)
    await save_data(file_name, data)


# Загрузка данных пользователей

user_database = {}


async def load_user_database():
    global user_database
    data = await load_data(1, user_database_storage)
    user_database = data


# Проверка на аббревеатуры

async def extract_terms_simple(text: str) -> List[str]:
    try:
        found_terms = []
        for term, patterns in term_patterns.items():
            for pattern in patterns:
                if re.search(pattern, text, re.IGNORECASE):
                    found_terms.append(term)
                    break
        return found_terms
    except Exception as e:
        print(f"Error extracting terms: {e}")
        return []


# Добавление пользовательских данных

async def add_user_info(file_name, chat_id, dict):
    user_database[chat_id] = dict
    await save_data(file_name, user_database)


# Запуск процесса поллинга новых апдейтов

async def main():
    await load_user_database()
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())