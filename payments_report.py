import functools
import json
import os
import platform
import shutil
import sys
import time
import traceback
from datetime import UTC, date, datetime

import gspread
import pandas as pd
from b24pysdk import BitrixWebhook, Client, Config
from b24pysdk.errors import (
    BitrixAPIError,
    BitrixAPIExpiredToken,
    BitrixAPIInsufficientScope,
    BitrixAPIInternalServerError,
    BitrixAPIOverloadLimit,
    BitrixAPIQueryLimitExceeded,
    BitrixAPITooManyRequests,
    BitrixRequestError,
    BitrixRequestTimeout,
    BitrixSDKException,
)
from google.oauth2.service_account import Credentials

# ============================================
# КОНФИГУРАЦИЯ
# ============================================

Config().configure(
    default_timeout=(15, 30),  # (connect_timeout, read_timeout)
    default_max_retries=3,
)


def get_client():
    """Ленивая инициализация Bitrix-клиента."""
    global client
    if client is None:
        domain = BITRIX_DOMAIN
        token = BITRIX_WEBHOOK_TOKEN

        if not domain:
            raise ValueError("BITRIX_DOMAIN не задан в .env")
        if not token:
            raise ValueError("BITRIX_WEBHOOK_TOKEN не задан в .env")

        try:
            # Создаёт клиент Bitrix SDK с токеном вебхука.
            bitrix_token = BitrixWebhook(
                domain=domain,
                webhook_token=token,
            )
            client = Client(bitrix_token)
            print(f"✅ Bitrix-клиент инициализирован: {domain}")
        except Exception as e:
            raise RuntimeError(f"Не удалось инициализировать Bitrix-клиент: {e}") from e
    return client


# Определяем путь к папке, где находится исполняемый файл
def get_base_dir():
    """Возвращает папку, содержащую .app (или папку со скриптом)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    else:
        # Если запущено как обычный Python-скрипт
        try:
            return os.path.dirname(os.path.abspath(__file__))
        except NameError:
            # Последнее средство — текущая директория
            return os.getcwd()


# Определяем путь к папке, где находится конфигурационный файл
def get_config_path(config_file: str) -> str:
    """
    Возвращает путь к JSON-конфигу.

    Ищет в порядке приоритета:
        1. Рядом с исполняемым файлом (для exe — папка с .exe,
           для скрипта — папка со скриптом). Позволяет редактировать
           конфиг без пересборки.
        2. Внутри sys._MEIPASS (для PyInstaller onefile — упакованный
           при сборке конфиг).
        3. В текущей рабочей директории (запуск из любой папки).

    Args:
        config_file (str): Имя файла конфига. По умолчанию "config.json".

    Returns:
        str: Путь к найденному файлу.

    Raises:
        FileNotFoundError: Если файл не найден ни в одном из мест.
    """
    candidates = []

    # 1. Рядом с исполняемым файлом (exe) или скриптом
    if getattr(sys, "frozen", False):
        # PyInstaller: папка с .exe
        candidates.append(os.path.join(os.path.dirname(sys.executable), config_file))
    else:
        # Обычный запуск: папка со скриптом
        try:
            candidates.append(
                os.path.join(os.path.dirname(os.path.abspath(__file__)), config_file)
            )
        except NameError:
            candidates.append(os.path.join(os.getcwd(), config_file))

    # 2. Внутри _MEIPASS (упакованный конфиг)
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(os.path.join(meipass, config_file))

    # 3. Текущая рабочая директория
    candidates.append(os.path.join(os.getcwd(), config_file))

    for candidate in candidates:
        if os.path.exists(candidate):
            return candidate

    raise FileNotFoundError(
        f"Не найден файл конфигурации: {config_file}\n"
        f"Искали в:\n" + "\n".join(f"  - {c}" for c in candidates)
    )


def load_config(config_path: str) -> dict:
    """Загружает JSON-конфиг."""
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def get_os():
    """Возвращает 'windows', 'macos' или 'linux'."""
    system = platform.system().lower()
    if system == "windows":
        return "windows"
    if system == "darwin":
        return "macos"
    if system == "linux":
        return "linux"
    return "unknown"


# Читаем переменные
BASE_DIR = get_base_dir()
CONFIG_FILE = "config.json"
CONFIG_PATH = get_config_path(CONFIG_FILE)
config = load_config(CONFIG_PATH)
BITRIX_WEBHOOK_TOKEN = config["BITRIX_WEBHOOK_TOKEN"]
GOOGLE_SHEET_ID = config["PAYMENTS_GOOGLE_SHEET_ID"]
BITRIX_DOMAIN = config["BITRIX_DOMAIN"]
BASE_URL = f"https://{BITRIX_DOMAIN}"

DEBUG_MODE = 0  # Расширяет вывод на печать, для диагностики
START = 0  # Начальный ID сделок, чтобы для тестов не загружать всё установите значение 73000 или больше (в зависимости от того какие номера сайчас последние)
google = 1  # Управляет загрузкой в гугл таблицу
excel = 1  # Управляет загрузкой в эксель таблицу

# Путь к папке data рядом с исполняемым файлом
DATA_DIR = os.path.join(BASE_DIR, "data/")
client = None
client = get_client()


# Комиссий платежных сервисов
COMMISSION_RULES = {
    "ВТБ": 0.0,
    "Терминал": 0.0,
    "Криптовалюта": 0.0,
    "Долями": 0.11,
    "Сплит": 0.12,
    "Плати частями": 0.13,
    "Фрешкредит": 0.14,
    "ОТП Банк": 0.15,
    "ТБанк 3 месяца": 0.16,
    "ТБанк 6 месяцев": 0.17,
    "ТБанк 10 месяцев": 0.18,
    "ТБанк 12 месяцев": 0.19,
    "Cloudpayments": 0.20,
    "Ресурс Развития": 0.21,
    "Терпей": 0.22,
}

# Правила переименования платежных сервисов для приведения их к единому виду
PAYMENT_MAPPING = {
    "Оплатить картой": "ВТБ",
    "Наличные через Терминал": "Терминал",
    "Купить в Сплит": "Сплит",
    "Оплатить частями": "Плати частями",
    "Dolyame": "Долями",
    "Купить Долями": "Долями",
    "РесурсРазвития": "Ресурс Развития",
    "Купить в рассрочку СНГ": "Ресурс Развития",
    "Оплатить иностранной картой (TerPay)": "Терпей",
    "Terpay": "Терпей",
    "Оплатить иностранной картой (Cloudpayments)": "Cloudpayments",
    "Оплатить иностранной картой": "Cloudpayments",
    "Купить в рассрочку до 12 месяцев (Фрешкредит)": "Фрешкредит",
    "FreshCredit": "Фрешкредит",
    "Криптовалюта название": "Криптовалюта",
    "Купить в рассрочку на 3 месяца (ТБанк)": "ТБанк 3 месяца",
    "Купить в рассрочку на 6 месяцев (ТБанк)": "ТБанк 6 месяцев",
    "Купить в рассрочку на 10 месяцев (ТБанк)": "ТБанк 10 месяцев",
    "Купить в рассрочку на 12 месяцев (ТБанк)": "ТБанк 12 месяцев",
    "Купить в рассрочку до 12 месяцев (ОТП Банк)": "ОТП Банк",
}

# Список платежных сервисов, которые в отчете считаются кредитными
CREDIT_LIST = [
    "Долями",
    "Фрешкредит",
    "Ресурс Развития",
    "Сплит",
    "ТБанк 3 месяца",
    "ТБанк 6 месяцев",
    "ТБанк 10 месяцев",
    "ТБанк 12 месяцев",
    "ОТП Банк",
    "Плати частями",
]

# Правила переименования столбцов отчета
RENAMED_COLUMNS = {
    "ID": "ID платежа",
    "Лид": "ID лида",
    "Контакт": "ID контакта",
    "accountNumber": "Номер платежа",
    "paid": "Оплачен",
    "datePaid": "Дата оплаты",
    "sum": "Сумма платежа",
    "paySystemName": "Способ оплаты",
    "dealId": "ID сделки",
    "createdTime": "Время создания",
    "leadId": "ID лида",
    "contactId": "ID контакта",
    "Название": "Название сделки",
    "Сумма": "Сумма сделки",
    "[О] Сумма оплат в Битриксе": "Оплачено по сделке",
    "UF_CRM_6AC6596E78C8F": "РФ/НЕ РФ (телефон)",
    "name": "Имя",
    "lastName": "Фамилия",
    "secondName": "Отчество",
    "email": "Почта",
    "phone": "Телефон",
    "TelegramUsername_WZ": "Telegram Username",
}

# Порядок столбцов итогового отчета
OUTPUT_ORDER = [
    "ID платежа",
    "Номер платежа",
    "Оплачен",
    "Дата оплаты",
    "Сумма платежа",
    "Сумма сделки",
    "Оплачено по сделке",
    "Сумма с комиссией",
    "Сумма комиссии",
    "Способ оплаты",
    "Тип платежа",
    "Тип оплаты",
    "Воронка",
    "Стадия",
    "Когда создана",
    "Название сделки",
    "Сделка закрыта",
    "Дата завершения",
    "Имя ответственного",
    "Имя",
    "Фамилия",
    "Отчество",
    "Почта",
    "Телефон",
    "Telegram Username",
    "[ГК] Заказ в ГК",
    "Ссылка на сделку",
    "Ссылка на лид",
    "Ссылка на контакт",
    "Продукты",
    "[О] Где оплатили (платформа оплаты)",
    "[О] Способ оплаты",
    "[О] Тип оплаты",
    "[О] Денег получено",
    "[ГК] Сумма оплат в ГК",
    "[О] РФ/НЕ РФ",
    "РФ/НЕ РФ (телефон)",
    "[О] Дата первого платежа",
    "[О] Дата второго платежа",
    "[О] Дата третьего платежа",
    "ID воронки",
    "ID платёжной системы",
    "ID сделки",
    "ID лида",
    "ID контакта",
    "ID ответственного",
]

# Список полей сделки, которые будут выгружены из битрикс
SELECT_PARAMS = [
    "id",
    "createdTime",
    "categoryId",
    "stageId",
    # "title",
    "closed",
    "closedate",
    "opportunity",
    "UF_CRM_1778079664051",  # [О] Сумма оплат в Битриксе
    "UF_CRM_1788961374",  # [О] Продукты
    "UF_CRM_1778049224",  # [О] Дата первого платежа
    "UF_CRM_1778049267",  # [О] Дата второго платежа
    "UF_CRM_1778049302",  # [О] Дата третьего платежа
    "UF_CRM_1781641125",  # [О] Где оплатили (платформа оплаты)
    "UF_CRM_1782979897",  # [О] Денег получено
    "UF_CRM_1790752494",  # [О] Способ оплаты
    "UF_CRM_1790752565",  # [О] Тип оплаты
    "UF_CRM_1790752707",  # [О] РФ/НЕ РФ
    "UF_CRM_6AC6596E78C8F",  # РФ/НЕ РФ
    "UF_CRM_GK_ORDER",  # Заказ в ГК
    "UF_CRM_1782833692",  # Сумма оплат в ГК
    "assignedById",
    "leadId",
    "contactId",
]

# Фильтры по которым будут выгружены сделки из битрикс
# Сумма оплат в битрикс >= 0 (чтобы не загружать все сдели, а только те по которым есть оплаты через битрикс)
FILTER_PARAMS = {">=ufCrm_1778079664051": 0, ">=id": START}


# ============================================
# Универсальный декоратор для повторных попыток выполнения функции.
# ============================================


def retry(
    max_attempts: int = 3,
    delay: float = 1.0,
    backoff: float = 2.0,
    exceptions: tuple[type[Exception], ...] = (Exception,),
):
    """
    Универсальный декоратор для повторных попыток выполнения функции.

    Args:
        max_attempts (int): Максимальное число попыток
        delay (float): Начальная задержка между попытками (сек)
        backoff (float): Множитель для увеличения задержки
        exceptions (tuple): Кортеж исключений, при которых делать повтор

    Returns:
        Callable: Декорированная функция

    Example:
        @retry(max_attempts=5, delay=2, backoff=1.5)
        def save_to_excel(sheets, filename):
            ...
    """
    if max_attempts < 1:
        raise ValueError("max_attempts должен быть не меньше 1")

    def decorator(func):
        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            current_delay = delay

            for attempt in range(1, max_attempts + 1):
                try:
                    return func(*args, **kwargs)
                except exceptions as e:
                    if attempt == max_attempts:
                        print(
                            f"\n❌ {func.__name__} не удалась после {max_attempts} попыток"
                        )
                        raise

                    print(
                        f"\n⚠️ Ошибка в {func.__name__} "
                        f"(попытка {attempt}/{max_attempts}): {e}"
                    )

                    # Подсказки для конкретных ошибок
                    if isinstance(e, BitrixAPITooManyRequests):
                        print(
                            "   💡 Превышен лимит запросов. "
                            "Рекомендуется увеличить задержку."
                        )
                    elif isinstance(e, BitrixAPIOverloadLimit):
                        print("   💡 Портал перегружен. Попробуйте позже.")
                    elif isinstance(e, BitrixAPIInsufficientScope):
                        print("   💡 Недостаточно прав. Проверьте scope токена.")
                    elif isinstance(e, BitrixAPIExpiredToken):
                        print(
                            "   💡 Токен истёк. SDK должен обновить его автоматически."
                        )
                    elif isinstance(e, BitrixRequestTimeout):
                        print("   💡 Таймаут. Увеличьте timeout в Config.")

                    print(f"   🔁 Повтор через {current_delay:.1f} сек...")
                    time.sleep(current_delay)
                    current_delay *= backoff

        return wrapper

    return decorator


def debug_print(*args, **kwargs) -> None:
    if DEBUG_MODE:
        print(*args, **kwargs)


def execute_with_retries(
    operation,
    context: str,
    max_attempts: int = 3,
):
    """
    Выполняет операцию с повторными попытками при ошибках Bitrix24.

    Использует правильную иерархию исключений SDK. Различает типы
    ошибок и применяет разную политику ретраев:
        - лимиты запросов → линейная задержка 5 * attempt секунд;
        - таймауты и сетевые ошибки → фиксированная задержка 2 секунды;
        - ошибки прав/токена → без повтора (бесполезно);
        - прочие API-ошибки → повтор только для retryable статусов/кодов;
        - ошибки SDK → фиксированная задержка 2 секунды;
        - прочие исключения → без повтора.

    Args:
        operation (Callable[[], Any]): Функция без аргументов,
            которую нужно выполнить. Обычно lambda, замыкающая
            параметры вызова. При каждом повторе вызывается заново.
        context (str): Описание операции для логов. Используется
            в сообщениях о повторных попытках и в финальном
            сообщении, если все попытки исчерпаны.
        max_attempts (int): Максимальное число попыток.
            По умолчанию 3.

    Returns:
        Any: Результат успешного вызова operation().

    Raises:
        BitrixAPITooManyRequests: Если все попытки исчерпаны,
            а последняя упала с этой ошибкой.
        BitrixAPIQueryLimitExceeded: То же для этой ошибки.
        BitrixAPIOverloadLimit: То же для этой ошибки.
        BitrixRequestTimeout: То же для таймаута.
        BitrixRequestError: То же для сетевой ошибки.
        BitrixAPIInsufficientScope: Пробрасывается сразу,
            без повторов (недостаточно прав).
        BitrixAPIExpiredToken: Пробрасывается сразу,
            без повторов (токен истёк, SDK обновляет сам).
        BitrixAPIError: Пробрасывается сразу для не-retryable
            статусов/кодов, либо после исчерпания попыток
            для retryable.
        BitrixSDKException: Пробрасывается после исчерпания попыток.
        Exception: Любое непредвиденное исключение пробрасывается
            сразу, без повторов.

    Notes:
        - Политика задержек между попытками:

          | Тип ошибки | Задержка |
          |------------|----------|
          | Лимиты запросов | 5 * attempt секунд (5, 10, 15) |
          | Таймауты и сетевые | 2 секунды |
          | Ошибки SDK | 2 секунды |
          | Retryable API-ошибки | 2 секунды |

        - Retryable API-ошибки определяются по константам
          RETRYABLE_STATUSES (HTTP-статусы) и RETRYABLE_CODES
          (коды ошибок Bitrix).
        - Ошибки BitrixAPIInsufficientScope и BitrixAPIExpiredToken
          не повторяются — повтор не изменит результат.
        - При исчерпании попыток выводится context, количество
          попыток и история всех возникших ошибок.
        - Если в процессе были успешные промежуточные состояния —
          они не сохраняются: операция либо успешна, либо нет.

    Examples:
        >>> result = execute_with_retries(
        ...     lambda: get_client().crm.item.update(
        ...         entity_type_id=1, bitrix_id=123, fields={"TITLE": "..."}
        ...     ),
        ...     context="обновления лида (id=123)",
        ...     max_attempts=3,
        ... )
    """

    RETRYABLE_STATUSES = {429, 500, 502, 503}
    RETRYABLE_CODES = {
        "QUERY_LIMIT_EXCEEDED",
        "OPERATION_TIME_LIMIT",
        "INTERNAL_SERVER_ERROR",
        "ERROR_UNEXPECTED_ANSWER",
    }
    last_error = None
    all_errors = []

    for attempt in range(1, max_attempts + 1):
        try:
            request = operation()
            response = request.response  # выполнение
            return response

        except (
            BitrixAPITooManyRequests,
            BitrixAPIQueryLimitExceeded,
            BitrixAPIOverloadLimit,
            BitrixAPIInternalServerError,
        ) as e:
            last_error = e
            all_errors.append(f"Попытка {attempt}: {type(e).__name__}: {e}")

            if attempt < max_attempts:
                wait_time = 5 * attempt  # 5, 10, 15 секунд
                print(
                    f"\n   ⏳ Превышен лимит запросов "
                    f"({context}, попытка {attempt}/{max_attempts})"
                )
                print(f"   🔁 Повтор через {wait_time} сек...")
                time.sleep(wait_time)
            else:
                print(
                    f"\n   ❌ Превышен лимит запросов после "
                    f"{max_attempts} попыток ({context})"
                )
                raise

        except (
            BitrixRequestTimeout,
            BitrixRequestError,
        ) as e:
            last_error = e
            all_errors.append(f"Попытка {attempt}: {type(e).__name__}: {e}")

            if attempt < max_attempts:
                print(f"\n   ⏰ Таймаут ({context}, попытка {attempt}/{max_attempts})")
                print("   🔁 Повтор через 2 сек...")
                time.sleep(2)
            else:
                print(f"\n   ❌ Таймаут после {max_attempts} попыток ({context})")
                raise

        except BitrixAPIInsufficientScope as e:
            # Недостаточно прав — повторять бесполезно
            last_error = e
            all_errors.append(f"Попытка {attempt}: {type(e).__name__}: {e}")
            print(f"\n   ❌ Недостаточно прав ({context}): {e}")
            print("   💡 Проверьте права доступа токена")
            raise

        except BitrixAPIExpiredToken as e:
            # Токен истёк — SDK должен обновить автоматически
            last_error = e
            all_errors.append(f"Попытка {attempt}: {type(e).__name__}: {e}")
            print(f"\n   ❌ Токен истёк ({context}): {e}")
            print("   💡 SDK должен обновить токен автоматически")
            raise

        except BitrixAPIError as e:
            last_error = e
            all_errors.append(f"Попытка {attempt}: {type(e).__name__}: {e}")

            # Безопасно достаём status_code, не падая на отсутствии .response
            status = getattr(e, "status_code", None)
            if status is None:
                response = getattr(e, "response", None)
                status = getattr(response, "status_code", None) if response else None

            code = getattr(e, "error", None)

            if status in RETRYABLE_STATUSES or code in RETRYABLE_CODES:
                if attempt < max_attempts:
                    print(
                        f"\n   🔁 API-ошибка ({context}, "
                        f"попытка {attempt}/{max_attempts}): "
                        f"status={status}, code={code}"
                    )
                    print("   🔁 Повтор через 2 сек...")
                    time.sleep(2)
                else:
                    print(
                        f"\n   ❌ API-ошибка после {max_attempts} попыток "
                        f"({context}): status={status}, code={code}"
                    )
                    raise
            else:
                # не-retryable — пробрасываем сразу
                print(
                    f"\n   ❌ Не-retryable API-ошибка ({context}): "
                    f"status={status}, code={code}"
                )
                raise

        except BitrixSDKException as e:
            last_error = e
            all_errors.append(f"Попытка {attempt}: {type(e).__name__}: {e}")

            if attempt < max_attempts:
                print(
                    f"\n   ⚠️ Ошибка SDK ({context}, попытка {attempt}/{max_attempts})"
                )
                print("   🔁 Повтор через 2 сек...")
                time.sleep(2)
            else:
                print(f"\n   ❌ Ошибка SDK после {max_attempts} попыток ({context})")
                raise

        except Exception as e:
            # Непредвиденная ошибка — не повторяем
            last_error = e
            all_errors.append(f"Попытка {attempt}: {type(e).__name__}: {e}")
            print(f"\n   ⚠️ Неизвестная ошибка ({context}): {e}")
            raise

    # Страховка: сюда не должны попадать, т.к. в каждом except есть raise.
    # Но если max_attempts=0 или цикл не выполнился — сообщаем.
    if last_error:
        print(f"\n❌ Операция '{context}' не удалась после {max_attempts} попыток")
        print("📄 История ошибок:")
        for err in all_errors:
            print(f"   • {err}")
        raise last_error

    raise RuntimeError(
        f"Операция '{context}' не выполнена: max_attempts={max_attempts}"
    )


def format_elapsed_time(elapsed):
    """
    Преобразует время в секундах в формат "X мин Y сек" или "X сек".
    """
    if elapsed < 60:
        return f"{elapsed:.1f} сек"

    minutes = int(elapsed // 60)
    seconds = int(elapsed % 60)

    return f"{minutes} мин {seconds} сек"


def normalize_uf_field(field_name, prefix="uf_crm"):
    """
    Приводит название поля к формату prefix_...

    Поддерживаемые входные форматы:
    - uf_crm_xxx
    - UF_CRM_xxx
    - UFCRM_xxx
    - ufCrm_xxx
    - ufcrm_xxx
    - другое поле

    Args:
        field_name (str): Название поля
        under (bool): Использовать "_" в префиксе или нет, по умолчанию True)

    Returns:
        str: Поле в формате "uf_crm_xxx" если prefix="uf_crm"
        или "ufcrm_xxx" если prefix="ufcrm"

    Notes:
        - Преобразует поле в верхний регистр, если prefix =  "UF_CRM" или "UFCRM", и в нижний регистр, если prefix =  "uf_crm" или "ufcrm"
    """

    if not field_name or not isinstance(field_name, str):
        return field_name

    lower = field_name.lower()

    # Все варианты префиксов в нижнем регистре
    prefixes_to_remove = ["uf_crm_", "ufcrm_"]

    for p in prefixes_to_remove:
        if lower.startswith(p):
            rest = lower[len(p) :]
            new_name = f"{prefix}_{rest}"

            if prefix in ["UF_CRM", "UFCRM"]:
                new_name = new_name.upper()
            elif prefix in ["uf_crm", "ufcrm"]:
                new_name = new_name.lower()

            return new_name

    return field_name


def normalize_id_int(items):
    """
    Преобразует список в список int, пропуская неподходящие значения.

    Args:
        items: Итерируемый объект с ID (int, str, None и т.д.).

    Returns:
        list[int]: Список успешно преобразованных ID.
            Некорректные значения пропускаются с предупреждением.

    Notes:
        - None пропускается без предупреждения.
        - Некорректные значения (не приводимые к int) пропускаются
          с печатью предупреждения.
        - Если пропущены значения — выводится их общее количество.
    """
    result = []
    skipped = []

    for item in items:
        if item is None:
            continue
        try:
            result.append(int(item))
        except (ValueError, TypeError):
            skipped.append(item)
            print(f"   ⚠️ Пропущен ID: {item!r} (тип: {type(item).__name__})")

    if skipped:
        print(f"   ⚠️ Всего пропущено ID: {len(skipped)}")

    return result


def build_dict(enum_items, key_field="ID", value_field="VALUE") -> dict:
    """
    Строит словарь из списка элементов перечисления Bitrix24.

    Используется для маппинга кодов enum на человекочитаемые значения.
    Типичный источник — поле "items" из crm.item.fields.

    Args:
        enum_items (list[dict]): Список элементов перечисления.
            Каждый элемент — словарь с полями (например,
            {"ID": "94", "VALUE": "Полная оплата"}).
        key_field (str): Имя поля для ключа. По умолчанию "ID".
        value_field (str): Имя поля для значения. По умолчанию "VALUE".

        - key_field="ID", value_field="VALUE" - для расшифровки
        - key_field="VALUE", value_field="ID" - для зашифровки

    Returns:
        dict: {значение_key_field: значение_value_field}.
            Например: {"94": "Полная оплата", "92": "Предоплата"}.
            Пустой словарь, если enum_items пуст или None.

    Notes:
        - Элементы, не являющиеся dict, пропускаются.
        - Элементы с отсутствующим key_field или key_field=None
          пропускаются (не создают мусорных ключей None).
        - Если value_field отсутствует — значение будет None.
        - Порядок ключей сохраняется как в исходном списке

    Examples:
        >>> items = [
        ...     {"ID": "94", "VALUE": "Полная оплата"},
        ...     {"ID": "92", "VALUE": "Предоплата"},
        ... ]
        >>> build_dict(items)
        {'94': 'Полная оплата', '92': 'Предоплата'}

        >>> # Кастомные поля
        >>> build_dict(items, key_field="VALUE", value_field="ID")
        {'Полная оплата': '94', 'Предоплата': '92'}
    """
    if not enum_items:
        return {}

    result = {}

    for item in enum_items:
        # Пропускаем не-dict
        if not isinstance(item, dict):
            continue

        # Пропускаем элементы без ключа или с ключом=None
        key = item.get(key_field)
        if key is None:
            continue

        # Значение может быть None, если value_field отсутствует
        result[key] = item.get(value_field)

    return result


# ============================================
# ПОЛУЧЕНИЕ ДАННЫХ
# ============================================

_progress_cache: dict[str, int | None] = {"line_length": None}


def print_progress(
    current,
    total,
    start_time=None,
    elapsed=None,
    operating=None,
):
    """
    Выводит прогресс-бар с ETA.

    Логика:
        1. Кеширует длину предыдущей строки (cached_line_length).
        2. Собирает текущую строку (без \\r).
        3. Если текущая строка короче предыдущей — дополняет пробелами
           до длины предыдущей. Пробелы перекрывают хвосты от предыдущей
           строки.
        4. Обрезает строку до ширины терминала, чтобы не было переноса.
        5. Обновляет кеш длиной текущей строки для следующего вызова.

    Args:
        current (int): Сколько единиц обработано.
        total (int): Сколько единиц всего.
        start_time (float | None): Время старта. Если None — берётся
            текущий момент.
        elapsed (float | None): Прошедшее время в секундах. Если None —
            вычисляется как time.time() - start_time.
        operating (float | None): Накопленное время выполнения метода
            по данным Битрикс (response.time.operating). Если передан —
            выводится в конце строки как "op=Ns".

    Returns:
        None: Печатает строку в stdout.

    Notes:
        - Ширина терминала берётся через shutil.get_terminal_size()
          на каждом вызове (актуальна при изменении размера окна).
        - Длина строки кешируется на функции (print_progress._cached_line_length).
        - \\r НЕ занимает колонку в терминале — обрезка идёт до width
        - После цикла вызовите print() для перевода строки.
    """
    if start_time is None:
        start_time = time.time()

    bar_length = 30

    percent = int(current / total * 100) if total > 0 else 0
    filled = int(bar_length * current / total) if total > 0 else 0
    filled = min(filled, bar_length)
    bar = "█" * filled + "░" * (bar_length - filled)

    if elapsed is None:
        elapsed = time.time() - start_time

    eta_str = ""
    if current > 0:
        per_unit = elapsed / current
        remaining = total - current
        eta = per_unit * remaining
        eta_str = f" | ~{format_elapsed_time(eta)}"

    op_str = f" | op={int(operating)}s" if operating is not None else ""

    line = (
        f"   [{bar}] {current}/{total} ({percent}%) "
        f"{format_elapsed_time(elapsed)}{eta_str}{op_str}"
    )

    # Кеш длины предыдущей строки (фиксируется при первом вызове)
    # if getattr(print_progress, "_cached_line_length", None) is None:
    #    print_progress._cached_line_length = len(line)

    # cached_line_length = print_progress._cached_line_length

    if _progress_cache["line_length"] is None:
        _progress_cache["line_length"] = len(line)

    cached_line_length = _progress_cache["line_length"]

    # Актуальная ширина терминала (fallback — 80, если не определяется)
    width = shutil.get_terminal_size(fallback=(80, 24)).columns

    if len(line) < cached_line_length:
        # Дополняем пробелами до длины предыдущей строки — перекрываем хвосты
        output = "\r" + line.ljust(cached_line_length)[:width]
    else:
        output = "\r" + line[:width]

    # Обновляем кеш длиной текущей строки для следующего вызова
    # print_progress._cached_line_length = len(line)
    _progress_cache["line_length"] = len(line)

    print(output, end="", flush=True)


def _get_operating(response):
    """Извлекает operating из response.time."""
    response_time = getattr(response, "time", None)
    if response_time:
        return getattr(response_time, "operating", None)
    return None


def _extract_items(response, entity_name):
    """
    Извлекает items из ответа crm.item.list.

    Args:
        response: Объект ответа Bitrix.
        entity_name (str): Название сущности для сообщений об ошибке.

    Returns:
        list[dict]: Список элементов. Пустой, если данных нет.

    Raises:
        RuntimeError: Если структура ответа неожиданная.
    """
    raw = getattr(response, "result", None)

    # Ожидаем {"items": [...]}
    if isinstance(raw, dict):
        items = raw.get("items")
        if items is None:
            # Нет ключа items — возможно, результат пуст или другая структура
            return []
        if not isinstance(items, list):
            raise TypeError(
                f"Bitrix вернул {type(items).__name__} вместо list "
                f"для items ({entity_name})"
            )
        return items

    # На случай, если SDK вернул уже список
    if isinstance(raw, list):
        return raw

    # None или другая структура
    if raw is None:
        return []

    raise RuntimeError(
        f"Bitrix вернул неожиданный тип result для {entity_name}: {type(raw).__name__}"
    )


def get_items(entity_type="lead", select_params=None, filter_params=None, start=0):
    """
    Получает лиды/сделки/контакты батчами с прогресс-баром.

    Загружает данные постранично через crm.item.list. Первый запрос
    определяет total (общее количество), затем страницы грузятся
    последовательно через next из ответа, пока не собраны все записи.

    Args:
        entity_type (str): "lead", "deal" или "contact".
        select_params (list[str] | None): Список полей для выборки.
            None или [] → ["*"] (все поля, включая fm — телефоны, email).
            UF-поля нормализуются через normalize_uf_field.
        filter_params (dict | None): Фильтр для crm.item.list.
        start (int): Начальная позиция пагинации. По умолчанию 0.

    Returns:
        list[dict]: Список загруженных записей.

    Raises:
        ValueError: Если entity_type не из списка.
        RuntimeError: Если Bitrix вернул None при загрузке страницы.

    Notes:
        - total берётся из первого ответа. Если данные изменились
          между запросами — total может быть неточным. Защита от
          зацикливания — break, когда next = None.
        - Пагинация через поле next из ответа Bitrix: это официальный
          механизм SDK. Если next отсутствует или None — страниц больше нет.
        - operating берётся из response.time каждой страницы
          и передаётся в print_progress.
        - select=["*"] возвращает все поля, включая fm (телефоны,
          email, мессенджеры), которые нельзя запросить явно.
    """
    start_time = time.time()

    entity_map = {
        "lead": (1, "лидов"),
        "deal": (2, "сделок"),
        "contact": (3, "контактов"),
    }
    if entity_type not in entity_map:
        raise ValueError(f"Неверно указан тип сущности: {entity_type}")

    entity_type_id, entity_name = entity_map[entity_type]

    all_items = []
    operating = None

    print(f"\n📊 Загрузка {entity_name}")
    print("-" * 40)

    select = [normalize_uf_field(f, prefix="ufCrm") for f in (select_params or [])]

    base_params = {
        "entity_type_id": entity_type_id,
        "select": select or ["*"],
        "filter": filter_params or {},
    }

    # Первый запрос
    first_response = execute_with_retries(
        lambda: get_client().crm.item.list(**base_params, start=start),
        f"запроса {entity_name}",
    )

    total = getattr(first_response, "total", 0) or 0
    if total == 0:
        print(f"   ⚠️  {entity_name} не найдено")
        return []

    print(f"   ✅ Найдено {entity_name}: {total}")

    # Первая страница
    operating = _get_operating(first_response)
    first_items = _extract_items(first_response, entity_name)
    if first_items:
        all_items.extend(first_items)
        print_progress(len(all_items), total, start_time, operating=operating)

    next_start = getattr(first_response, "next", None)

    while next_start is not None:
        response = execute_with_retries(
            lambda s=next_start: get_client().crm.item.list(**base_params, start=s),
            f"загрузки страницы {entity_name} (start={next_start})",
        )

        operating = _get_operating(response)
        items = _extract_items(response, entity_name)

        if not items:
            break

        all_items.extend(items)
        print_progress(len(all_items), total, start_time, operating=operating)

        next_start = getattr(response, "next", None)

    elapsed = time.time() - start_time
    print(
        f"\n   ✅ Загружено {entity_name}: {len(all_items)} за "
        f"{format_elapsed_time(elapsed)}"
    )
    return all_items


def get_all_payments(list_ids: list):
    """
    Получает платежи по списку сделок через batch-запросы.

    Разбивает список ID сделок на порции по 50 (лимит Bitrix для batch).
    Для каждой порции формирует команды crm.item.payment.list и выполняет
    их одним batch-запросом через execute_with_retries. Собирает все
    платежи в один список, добавляя каждому платежу поле dealId —
    ID сделки, к которой он относится.

    Args:
        list_ids (list): Список ID сделок (int, str или смешанный).
            Приводится к int через normalize_id_int.

    Returns:
        list[dict]: Список всех платежей. Каждый платёж — словарь
            с добавленным ключом dealId (ID сделки).

    Raises:
        RuntimeError: Если execute_with_retries вернул None
            (не удалось выполнить batch-запрос).

    Notes:
        - Лимит Bitrix на batch — 50 команд. Если сделок больше,
          они обрабатываются несколькими batch-запросами.
        - Ошибки отдельных команд batch (result_error) логируются
          первыми — как причина возможного несоответствия длины result.
        - operating берётся из response.time каждого batch-запроса
          и передаётся в print_progress.
        - Мутирует объекты платежей, добавляя ключ dealId.
          Исходные объекты result после этого не используются.
        - result — список списков: [[], [{}], [{}, {}], ...].
          Индекс соответствует batch_deals.
    """
    start_time = time.time()
    all_payments = []
    operating = None
    ids = normalize_id_int(list_ids)
    total = len(ids)
    batch_size = 50

    print("\n💳 Загрузка платежей")
    print("-" * 40)
    print(f"   Обработка {total} сделок...")

    for batch_start in range(0, total, batch_size):
        batch_end = min(batch_start + batch_size, total)
        batch_deals = ids[batch_start:batch_end]

        # Формируем список команд
        commands = []
        for deal_id in batch_deals:
            commands.append(
                get_client().crm.item.payment.list(entity_id=deal_id, entity_type_id=2)
            )

        response = execute_with_retries(
            lambda cmds=commands: get_client().call_batch(cmds),
            f"batch-запроса платежей (batch {batch_start // batch_size + 1})",
        )
        if response is None:
            raise RuntimeError(
                f"Bitrix вернул None при загрузке платежей "
                f"(batch {batch_start}:{batch_end})"
            )

        batch_result = getattr(response, "result", None)
        operating = _get_operating(response)

        if batch_result:
            # --- 1. Разбор result_error (сначала — причина) ---
            batch_errors = getattr(batch_result, "result_error", None)
            if batch_errors:
                print(f"   ⚠️ Ошибки batch-команд: {len(batch_errors)}")
                for key, error in batch_errors.items():
                    print(f"      key={key}: {error}")

            # --- 2. Разбор result ---
            result = getattr(batch_result, "result", None) or []

            if len(result) < len(batch_deals):
                print(
                    f"   ⚠️ Получено {len(result)} результатов "
                    f"на {len(batch_deals)} сделок"
                )

            # result — список списков: [[], [{}], [{}, {}], ...]
            # Индекс соответствует batch_deals.
            # Итерируемся по сделкам, payments берём из result по индексу.
            for idx, deal_id in enumerate(batch_deals):
                if idx >= len(result):
                    break

                payments = result[idx]

                if not payments:
                    continue

                for payment in payments:
                    # --- 3. Страховка: payment должен быть dict ---
                    if isinstance(payment, dict):
                        payment["dealId"] = deal_id
                        all_payments.append(payment)
                    else:
                        print(
                            f"   ⚠️ Платёж не dict: "
                            f"{type(payment).__name__} (dealId={deal_id})"
                        )
        else:
            # --- 4. Явное сообщение при пустом batch_result ---
            print("   ⚠️ batch_result пустой — пропускаем разбор")

        print_progress(batch_end, total, start_time, operating=operating)

    elapsed = time.time() - start_time
    print(
        f"\n   ✅ Всего платежей: {len(all_payments)} за {format_elapsed_time(elapsed)}"
    )
    return all_payments


@retry(exceptions=(BitrixRequestTimeout, BitrixAPIError))
def get_all_users():
    """Загружает всех сотрудников и возвращает словарь {ID: имя}."""
    # Нужен для подстановки имени ответственного в итоговый DataFrame.
    users = get_client().user.search(filter={"USER_TYPE": "employee"}).as_list().result

    if not isinstance(users, list):
        users = []

    user_cache = {}
    for user in users:
        user_id_value = user.get("ID")
        if user_id_value is None:
            continue
        try:
            user_id = int(user_id_value)
        except (TypeError, ValueError):
            continue
        first = user.get("NAME", "")
        last = user.get("LAST_NAME", "")
        name = f"{first} {last}".strip()
        if name:
            user_cache[user_id] = name
    return user_cache


@retry(exceptions=(BitrixSDKException, BitrixAPIError))
def get_status_field(entity_id: str = ""):
    """
    Получает статусы из Битрикс24, группирует по ENTITY_ID и ID.

    Args:
        entity_id (str, optional): Фильтр по ENTITY_ID
        (например, 'STATUS', 'SOURCE', 'DEAL_STAGE_12')

    Returns:
        dict: {ENTITY_ID: {STATUS_ID: {'ID':, 'NAME':, 'SORT':, 'CATEGORY_ID':}}}
    """
    filter_dict = {}

    if entity_id:
        filter_dict = {"ENTITY_ID": entity_id}
    try:
        # Получаем настройки поля
        response = execute_with_retries(
            lambda: get_client().crm.status.list(
                order={"ENTITY_ID": "ASC"}, filter=filter_dict
            ),
            f"загрузки стадии {filter_dict}",
        )
        result = getattr(response, "result", None)

        if not result:
            raise KeyError("crm.status.list вернул пустой result")

        # Извлекаем список значений {ID: NAME}
        # result = {item["STATUS_ID"]: item["NAME"] for item in result}
        # Группирует статусы и сортирует по SORT.
        fields = ["ID", "NAME", "SORT", "CATEGORY_ID"]
        result_dict = {}

        for item in result:
            entity = item.get("ENTITY_ID")
            status_id = item.get("STATUS_ID")
            if entity and status_id:
                if entity not in result_dict:
                    result_dict[entity] = {}

                result_dict[entity][status_id] = {
                    field: item.get(field) for field in fields
                }

        # Сортируем по SORT внутри каждого ENTITY_ID
        for entity, statuses in result_dict.items():
            # Сортируем ключи по SORT
            sorted_keys = sorted(
                statuses.keys(), key=lambda x: int(statuses[x].get("SORT", 0))
            )
            # Перестраиваем словарь в отсортированном порядке
            result_dict[entity] = {k: statuses[k] for k in sorted_keys}

        return result_dict

    except (TypeError, ValueError, KeyError) as error:
        print(f"Непредвиденная ошибка: {error}")
    return {}


@retry(exceptions=(BitrixSDKException, BitrixAPIError))
def get_all_fields_by_entity(entity_type: str):
    """
    Загружает метаданные всех полей сущности CRM из Bitrix24.

    Для указанного типа сущности (лид, сделка, контакт) получает
    справочник полей через crm.item.fields и возвращает упрощённый
    словарь: ключ — имя поля в нижнем регистре, значение — словарь
    с title, upperName и (если есть) items.

    Используется для:
        - применения справочников перечислений (items) к DataFrame;
        - переименования колонок в человекочитаемые title;
        - доступа к original UF-именам (upperName).

    Args:
        entity_type (str): Тип сущности: "lead", "deal" или "contact".

    Returns:
        dict: Словарь вида
        {field_namer: {
            "title": str | None,
            "upperName": str | None,
            "items": list[dict] | None,
        }}

        Ключи — имена полей (обычные поля в CamelCase, uf поля в UPPERCASE)
        Ключ "items" присутствует только у полей с перечислением (enum).

        Пример элемента для поля с перечислением:
            {
                "UF_CRM_1775025544": {
                    "title": "[А] Сколько денег потрачено на изучение",
                    "upperName": "UF_CRM_1775025544",
                    "items": [
                        {"ID": "974", "VALUE": "Меньше 10 000 рублей"},
                        {"ID": "972", "VALUE": "От 10 000 до 50 000 рублей"},
                        {"ID": "970", "VALUE": "От 50 000 до 100 000 рублей"},
                        {"ID": "5076", "VALUE": "Более 100 000 рублей"},
                    ],
                },
            }
    Raises:
        ValueError: Если entity_type не из списка "lead", "deal", "contact".
        TypeError: Если Bitrix вернул пустой справочник полей
            (fields_short пуст).

    Notes:
        - Запрос выполняется через execute_with_retries с повторами
          при ошибках сети/лимитов.
        - use_original_uf_names=True — чтобы получить оригинальные
          UF-имена (например, UF_CRM_123), а не нормализованные.
        - Поле "items" добавляется только если у поля есть перечисление (enum). Для обычных полей ключа "items" в словаре нет.
        - "upperName" сохраняется для случаев, когда нужно оригинальное имя поля (например, для update или фильтра).
    """

    entity_map = {
        "lead": (1, "лидов"),
        "deal": (2, "сделок"),
        "contact": (3, "контактов"),
    }
    if entity_type not in entity_map:
        raise ValueError(f"Неверно указан тип сущности: {entity_type}")

    entity_type_id, entity_name = entity_map[entity_type]

    # Получаем поля
    response = execute_with_retries(
        lambda: get_client().crm.item.fields(
            entity_type_id=entity_type_id, use_original_uf_names=True
        ),
        f"получения всех полей {entity_type}",
    )
    result = getattr(response, "result", None) or {}
    fields = result.get("fields")

    # Явная проверка типа fields
    if not isinstance(fields, dict):
        raise TypeError(
            f"Bitrix вернул fields как {type(fields).__name__}, "
            f"ожидался dict ({entity_name})"
        )

    fields_short = {}

    for k, v in fields.items():
        if not isinstance(v, dict):
            continue  # пропускаем некорректные записи

        key = str(k)
        title = v.get("title")
        items = v.get("items")
        upper_name = v.get("upperName")

        fields_short[key] = {
            "title": title,
            "upperName": upper_name,
        }

        if items:
            fields_short[key]["items"] = items

    if not fields_short:
        raise RuntimeError(f"Пустой справочник полей для {entity_name}")

    return fields_short


# ============================================
# ОБРАБОТКА ДАННЫХ
# ============================================


def auto_convert_types(df):
    """
    Автоматически преобразует типы данных в DataFrame.

    Проходит по колонкам и пытается привести их к «правильному» типу:
        1. Если имя колонки содержит date/time/created — пробует
           преобразовать в datetime:
           - если в данных есть время (T или :) — конвертирует в МСК
             (Bitrix отдаёт "2026-11-02T19:14:20+03:00");
           - если только дата ("01.11.2026") — оставляет 00:00:00
             без сдвига таймзоны.
        2. Иначе — пробует преобразовать в число:
           - Int32, если все значения целые и нет NaN;
           - Int64, если все целые, но есть NaN;
           - float64, если есть дробные;
           - колонка НЕ преобразуется, если есть нечисловые значения.
        3. Если ничего не подошло и колонка object — очищает строки.

    Уже числовые и datetime-колонки (любой точности) пропускаются.

    Args:
        df (pd.DataFrame): Исходный DataFrame.

    Returns:
        pd.DataFrame: Новый DataFrame с преобразованными типами.
            Исходный df не мутируется.

    Notes:
        - Даты с временем приводятся к МСК (Europe/Moscow) и лишаются
          таймзоны. Формат "01.11.2026" парсится с dayfirst=True.
        - Даты без времени остаются с 00:00:00 (без сдвига).
        - Невалидные даты → NaT.
        - Числа: Int32 (без NaN) / Int64 (с NaN) / float64 (дробные).
        - Смешанные колонки (числа + текст) НЕ преобразуются в числа.
        - Строки: None/NaN → "", list/dict остаются как есть,
          остальные → str + strip.
        - Пропуск уже числовых и datetime-колонок — через
          pd.api.types.is_integer_dtype / is_datetime64_any_dtype.
    """
    df = df.copy()
    date_keywords = ["date", "time", "created", "дата", "когда создана"]
    converted = []

    for col in df.columns:
        # Пропускаем уже числовые и datetime-колонки (любой точности)
        if pd.api.types.is_integer_dtype(
            df[col]
        ) or pd.api.types.is_datetime64_any_dtype(df[col]):
            continue

        series = df[col]
        is_date = any(keyword in col.lower() for keyword in date_keywords)

        # --- 1. Попытка преобразовать в дату ---
        if is_date:
            # Определяем, есть ли время в данных (T или :)
            sample = series.dropna().astype(str).head(10)
            has_time = sample.str.contains(r"[T:]", regex=True).any()

            if has_time:
                # Дата+время → МСК, без tz
                parsed = pd.to_datetime(
                    series, errors="coerce", utc=True, dayfirst=False
                )
                if parsed.notna().any():
                    df[col] = parsed.dt.tz_convert("Europe/Moscow").dt.tz_localize(None)
                    converted.append(col)
                    continue
            else:
                # Только дата → оставляем 00:00:00, без сдвига
                parsed = pd.to_datetime(series, errors="coerce", dayfirst=False)
                if parsed.notna().any():
                    df[col] = parsed
                    converted.append(col)
                    continue

        # --- 2. Попытка преобразовать в число ---
        numeric = pd.to_numeric(series, errors="coerce")

        if numeric.isna().sum() == series.isna().sum() and numeric.notna().any():
            has_nan = numeric.isna().any()
            is_all_int = (numeric.dropna() % 1 == 0).all()

            if is_all_int:
                df[col] = numeric.astype("Int64" if has_nan else "Int32")
            else:
                df[col] = numeric
            converted.append(col)
            continue

        # --- 3. Очистка строковых колонок ---
        if pd.api.types.is_object_dtype(df[col]):
            df[col] = series.apply(
                lambda value: (
                    ""
                    if value is None or (isinstance(value, float) and pd.isna(value))
                    else value
                    if isinstance(value, (list, dict))
                    else str(value).strip()
                )
            )

    if converted:
        cols_preview = f"{', '.join(converted)}"
        print(f"   🔄 Преобразованы колонки: {cols_preview}")

    return df


def build_bitrix_link(entity_id, entity_type: str) -> str:
    if pd.isna(entity_id) or entity_id in (None, 0, ""):
        return ""
    try:
        entity_id = int(entity_id)
    except (TypeError, ValueError):
        return ""
    return f"{BASE_URL}/crm/{entity_type}/details/{entity_id}/"


def rename_columns(df):
    """Переименовывает колонки в более понятные названия."""
    # Делает итоговый DataFrame понятнее для пользователя и для отчётов.
    rename_map = {
        key: value for key, value in RENAMED_COLUMNS.items() if key in df.columns
    }
    return df.rename(columns=rename_map)


def reorder_columns(df):
    """Приводит колонки к единообразному порядку."""
    # Гарантирует одинаковый порядок полей в итоговом наборе данных.
    available_columns = [col for col in OUTPUT_ORDER if col in df.columns]
    remaining_columns = [col for col in df.columns if col not in available_columns]
    return df[available_columns + remaining_columns]


def classify_payment_type(value):
    try:
        numeric_value = float(value)
    except (TypeError, ValueError):
        return "Обычный"
    return "Автооплата" if numeric_value < 1500 else "Обычный"


def normalize_id_str(x):
    """
    Нормализует ID к строке без хвоста '.0', пропуски — в pd.NA.

    Args:
        x: Значение ячейки (int, float, str, NaN, None).

    Returns:
        str | pd.NA: '304' для 304.0, pd.NA для пропуска, иначе str(x).
    """
    if pd.isna(x):
        return pd.NA

    if isinstance(x, float) and x.is_integer():
        return str(int(x))

    # Предупреждение для неожиданных типов (не int, не str)
    if not isinstance(x, (int, str)):
        print(f"   ⚠️ normalize_id_str: неожиданный тип {type(x).__name__}: {x!r}")

    return str(x)


def replace_enum_items(value, fields_map, separator=", "):
    """
    Подставляет значения справочника для одной ячейки поля.

    Поддерживает одиночные ID (4118) и списки ([4118, 4964]).
    Ненайденные ID остаются в исходном строковом виде.

    Args:
        value: Значение ячейки — ID, список ID или пропуск.
        fields_map (dict[str, str]): Справочник {ID: VALUE}.
        separator (str): Разделитель для списка значений.

    Returns:
        str | pd.NA: Склеенные значения, одно значение или pd.NA.
    """

    if isinstance(value, list):
        parts = [
            fields_map.get(normalize_id_str(v), normalize_id_str(v))
            for v in value
            if not pd.isna(v)
        ]

        return separator.join(str(p) for p in parts)

    key = normalize_id_str(value)
    if pd.isna(key):
        return pd.NA

    return fields_map.get(key, key)


def apply_enum_fields(df_items, entity_fields, separator=", "):
    """
    Применяет справочники перечислений к колонкам DataFrame.

    Для каждой колонки:
        1. Нормализует имя (normalize_uf_field).
        2. Ищет метаданные в entity_fields по нормализованному имени.
        3. Если метаданных нет — колонка остаётся без изменений.
        4. Если у поля есть items — заменяет коды на человекочитаемые
           значения (с учётом множественных через separator).
           Замена выполняется ВСЕГДА, независимо от занятости title.
        5. Переименовывает колонку в title — ТОЛЬКО если title свободен.
           Если title занят — колонка остаётся с исходным именем,
           но значения уже заменены.

    Args:
        df_items (pd.DataFrame): Таблица элементов Битрикс24.
            Колонки — ID полей (ufCrm_123, dealId, id и т.д.).
        entity_fields (dict): Метаданные полей из get_all_fields_by_entity().
            Ключи — нормализованные ID полей, значения — словари
            с ключами title, items и другими.
        separator (str): Разделитель для склейки множественных значений.
            По умолчанию ", ".

    Returns:
        pd.DataFrame: Новый DataFrame с применёнными справочниками.

    Notes:
        - Не мутирует исходный df_items — работает с копией.
        - Колонки без метаданных остаются без изменений.
        - Замена значений (при наличии items) выполняется всегда.
        - Переименование в title выполняется только если title свободен.
        - Если title отсутствует у поля — переименование пропускается,
          но замена значений (если есть items) всё равно выполняется.
    """
    df = df_items.copy()

    # Отслеживаем занятые названия колонок (для защиты от дублей)
    used_titles = set(df.columns)

    # Переименования: {исходное_имя: новое_имя}
    to_rename = {}
    converted = []

    for field_id in df_items.columns:
        # Нормализуем ID поля
        norm_field_id = normalize_uf_field(field_id, prefix="UF_CRM")

        # Ищем метаданные поля
        field = entity_fields.get(norm_field_id)
        if not field:
            continue

        field_items = field.get("items")
        field_name = field.get("title")

        # --- 1. Замена значений, если есть items ---
        if field_items:
            fields_map = build_dict(
                field_items,
                key_field="ID",
                value_field="VALUE",
            )

            df[field_id] = df[field_id].map(
                lambda v, fm=fields_map: replace_enum_items(v, fm, separator)
            )
            converted.append(str(field_name or field_id))

        if not field_name:
            print(f"   ⚠️ Нет title для поля {field_id}, преобразование пропущено")
            continue

        # --- 2. Переименование в title, если это безопасно ---
        if field_name in used_titles:
            print(
                f"   ⚠️ Дубликат title '{field_name}', поле {field_id} не переименовано"
            )
            continue

        used_titles.add(field_name)
        to_rename[field_id] = field_name

    # Применяем все переименования разом
    if to_rename:
        df = df.rename(columns=to_rename)
        parts = [f"{old} → {new}" for old, new in to_rename.items()]
        print(f"   ✅ Переименованы: {', '.join(parts)}")

    if converted:
        print(f"   ✅ Преобразованы: {', '.join(converted)}")

    return df


def map_category_name(col):
    """
    Преобразует ID воронки сделки в её название.

    Args:
        col (Series): Series с 'categoryId'

    Returns:
        Series: Серия с названиями воронок сделок

    Raises:
        ValueError: Если в Series отсутствую колонка 'categoryId'
    """
    if col is None or col.empty:
        raise ValueError("Не получилось переименовать воронки - список  пустой")

    try:
        response = execute_with_retries(
            lambda: get_client().crm.category.list(entity_type_id=2),
            "загрузки воронок",
        )
        result = getattr(response, "result", None)

        if not result:
            raise KeyError("crm.category.list вернул пустой result")

        categories = result.get("categories", [])

        category_map = {item.get("id", ""): item.get("name", "") for item in categories}

        return col.map(category_map)

    except (TypeError, ValueError, KeyError) as error:
        print(f"Непредвиденная ошибка: {error}")
    return {}


def map_stage_name(df):
    """
    Преобразует ID стадии сделки в её название.

    Args:
        df (DataFrame): DataFrame с колонками 'categoryId' и 'stageId'

    Returns:
        Series: Серия с названиями стадий сделок

    Raises:
        ValueError: Если в df отсутствуют колонки 'categoryId' или 'stageId'
    """
    df_copy = df.copy()
    # 1. Проверяем наличие колонок
    if "categoryId" in df_copy.columns:
        entity_type = "deal"
    else:
        entity_type = "lead"
    if "stageId" not in df_copy.columns:
        raise ValueError("В DataFrame отсутствует колонка 'stageId'")

    status_fields = get_status_field()

    def map_stage(row):
        try:
            if entity_type == "lead":
                entity_id = "STATUS"
            else:
                entity_id = f"DEAL_STAGE_{row['categoryId']}"
            entity_statuses = status_fields.get(entity_id, {})
            stage_id_str = str(row["stageId"])
            stage_info = entity_statuses.get(stage_id_str, {})
            return stage_info.get("NAME", "Неизвестно")
        except (KeyError, AttributeError) as e:
            print(f"Ошибка при получении имени стадии {e}")

    return df_copy.apply(map_stage, axis=1)


def _get_comission(row):
    amount = row["Сумма платежа"]
    rate = COMMISSION_RULES.get(row["Способ оплаты"], 0.0)
    if not amount or amount == 0:
        return 0.0, 0.0
    if rate > 0:
        comm = round(amount * rate, 2)
        return round(amount - comm, 2), comm
    return round(amount, 2), 0.0


def _get_payment_type(row):
    # Определяет, является ли оплата полной, кредитной или рассрочкой.
    if row["Сумма платежа"] == row["Сумма сделки"]:
        if row["Способ оплаты"] in CREDIT_LIST:
            return "Кредит"
        else:
            return "Полная оплата"
    else:
        return "Рассрочка"


def prepare_dataframe(df):
    """Добавляет расчётные поля и подготавливает данные для отчётов."""
    # Основная трансформация данных перед построением выходных таблиц.
    df = df.copy()

    print("\n🔢 Переименование и подготовка данных")
    print("-" * 40)
    # df = auto_convert_types(df)
    debug_print(df.columns)

    for col in ["paid", "closed"]:
        if col in df.columns:
            df[col] = df[col].map({"Y": "Да", "N": "Нет"})

    # Загружаем всех сотрудников
    user_cache = get_all_users()
    print(f"   ✅ Загружено сотрудников: {len(user_cache)}")
    # Имена ответственных
    df["Имя ответственного"] = df["assignedById"].map(user_cache).fillna("Нет")
    df = df.drop(columns=["assignedById"])
    print("   ✅ Ответственные переименованы")
    debug_print(df.columns)

    # Добавляем ссылки
    df["Ссылка на сделку"] = df["dealId"].apply(lambda x: build_bitrix_link(x, "deal"))
    # df["Ссылка на лид"] = df["leadId"].apply(
    #    lambda x: build_bitrix_link(x, "lead"))
    # df["Ссылка на контакт"] = df["contactId"].apply(
    #    lambda x: build_bitrix_link(x, "contact"))
    print("   ✅ Ссылки добавлены")
    debug_print(df.columns)

    # Обработка стадий
    df["Воронка"] = map_category_name(df["categoryId"])
    df["Стадия"] = map_stage_name(df[["stageId", "categoryId"]])
    df = df.drop(columns=["stageId", "categoryId"])
    print("   ✅ Стадии обработаны")
    debug_print(df.columns)

    # Обработка пользовательских полей
    deal_fields = get_all_fields_by_entity("deal")
    df = apply_enum_fields(df, deal_fields)
    print("   ✅ Обработаны пользовательские поля")
    debug_print(df.columns)

    # Переименование колонок
    df = rename_columns(df)
    print(f"   ✅ Переименовано колонок: {len(df.columns)}")
    debug_print(df.columns)

    df = auto_convert_types(df)

    # Добавление Типа платежа
    df["Тип платежа"] = df["Сумма платежа"].apply(classify_payment_type)
    print("   ✅ Добавлен Тип платежа")
    debug_print(df.columns)

    # Нормализация способов оплаты
    df["Способ оплаты"] = (
        df["Способ оплаты"].map(PAYMENT_MAPPING).fillna(df["Способ оплаты"])
    )
    print("   ✅ Способ оплаты нормализован")
    debug_print(df.columns)

    # Расчёт комиссий
    df[["Сумма с комиссией", "Сумма комиссии"]] = df.apply(
        lambda row: pd.Series(_get_comission(row)), axis=1
    )
    print("   ✅ Рассчитаны комиссии")
    debug_print(df.columns)

    # Определение типов оплаты
    df["Тип оплаты"] = df.apply(_get_payment_type, axis=1)
    print("   ✅ Добавлен Тип оплаты")
    debug_print(df.columns)

    # Сортировка
    df = reorder_columns(df)
    df = df.sort_values("Дата оплаты")
    print("   ✅ Платежи отсортированы")

    print(
        f"   ✅ Итоговая таблица: {len(df)} строк, ",
        f"{len(df.columns)} колонок",
    )
    print()
    if DEBUG_MODE:
        print(df.info())
    return df


# ============================================
# ОТЧЕТЫ
# ============================================


def build_pivot(df, indx, cols, vals):
    """
    Строит сводную таблицу по агрегированным данным.

    Данные группируются по ``indx`` и ``cols``, затем «разворачиваются»
    так, что значения ``cols`` становятся столбцами, а значения ``vals`` —
    метриками. Для каждой пары «тип х метрика» создаётся колонка
    ``"<тип> <метрика>"``; для числовых метрик дополнительно считается
    колонка ``"Итого <метрика>"``. Числовые пропуски заполняются нулями,
    строковые — пустой строкой; индексная колонка (``indx``) не трогается.

    Parameters
    ----------
    df : pandas.DataFrame
        Исходный DataFrame с платежами. Должен содержать колонки,
        перечисленные в ``indx``, ``cols``, ``vals``, а также колонку
        ``"Сумма платежа"`` (используется для подсчёта количества).
    indx : str
        Колонка, которая остаётся индексом сводной таблицы
        (например, ``"Дата оплаты"`` или ``"Способ оплаты"``). Её тип
        сохраняется без изменений — в частности, ``datetime64``
        не конвертируется в числа.
    cols : str
        Колонка, значения которой становятся столбцами сводной таблицы
        (например, ``"Тип платежа"``).
    vals : list[str]
        Список метрик для агрегации. Поддерживаются:
        * ``"Количество"`` — подсчёт строк (``count`` по ``"Сумма платежа"``);
        * ``"Способ оплаты"`` — уникальные значения, объединённые через
          запятую (без итоговой колонки);
        * любое другое имя — суммирование значений (``sum``).

    Returns
    -------
    pandas.DataFrame
        Сводная таблица с колонками:
        * ``indx`` — исходный индекс (тип сохраняется);
        * ``"<тип> <метрика>"`` — значения для каждого типа платежа;
        * ``"Итого <метрика>"`` — сумма по всем типам (только для
          числовых метрик; для ``"Способ оплаты"`` итог не считается).

    Raises
    ------
    ValueError
        Если количество сформированных имён колонок не совпадает с
        количеством фактических колонок pivot. На практике этого быть
        не должно, так как имена строятся в том же цикле, что и обход
        ``pivot.columns``; проверка оставлена как страховка от будущих
        правок.

    Notes
    -----

    * ``DataFrame.pivot`` возвращает ``MultiIndex`` в порядке
      **(metric, ptype)**: первый уровень — метрика (из ``values``),
      второй — тип платежа (из ``columns``). Поэтому распаковка идёт как
      ``metric, ptype = col``, а не наоборот. Индексная колонка после
      ``reset_index()`` выглядит как ``(indx, '')`` — второй уровень пустой.
    * Пропуски заполняются **по метрике**, а не по dtype столбца:
      колонки, где все значения ``NaN``, pandas типизирует как
      ``object``, и проверка ``is_numeric_dtype`` ошибочно отнесла бы
      их к строковым. Поэтому для всего, кроме ``"Способ оплаты"``,
      применяется ``pd.to_numeric(..., errors="coerce").fillna(0)`` —
      это заодно приводит к числу «грязные» данные (``""``, текст).
    * Колонка ``indx`` **исключается** из обработки пропусков:
      иначе ``to_numeric`` превратил бы ``datetime64`` в микросекунды
      с epoch (``int64``).
    * Имена колонок строятся **из фактического** ``MultiIndex`` в том же
      цикле, что и заполнение пропусков, поэтому рассинхрона между
      содержимым и именем быть не может.
    * Колонка ``"Способ оплаты"`` не попадает в ``metrics`` (там
      ``continue`` до ``metrics.append``), поэтому «Итого» для неё
      не считается — суммировать строки бессмысленно.
    * В конце колонки, содержащие ``"Количество"``, приводятся к ``int``.
      Это безопасно, потому что пропуски уже заполнены нулями.
    """

    agg_dict = {}
    metrics = []

    for val in vals:
        if val == "Количество":
            agg_dict[val] = ("Сумма платежа", "count")
        elif val == "Способ оплаты":
            agg_dict[val] = (val, lambda x: ", ".join(sorted(set(x))))
            continue
        else:
            agg_dict[val] = (val, "sum")
        metrics.append((val, f"Итого {val}"))

    grouped = df.groupby([indx, cols]).agg(**agg_dict).reset_index()
    payment_types = sorted(grouped[cols].unique())

    pivot = grouped.pivot(index=indx, columns=cols, values=vals).reset_index()

    new_columns = []
    for col in list(pivot.columns):
        if isinstance(col, tuple):
            metric, ptype = col

            # Формируем плоские имена колонок
            if metric == indx:
                new_columns.append(metric)
                continue  # для индекса пропуски не заполняем
            else:
                new_columns.append(f"{ptype} {metric}")

            # Заполняем пропуски по метрикам (индексную колонку не трогаем)
            if isinstance(metric, str) and "Способ оплаты" in metric:
                pivot[col] = pivot[col].fillna("")
            else:
                pivot[col] = pd.to_numeric(pivot[col], errors="coerce").fillna(0)
        else:
            new_columns.append(col)

    debug_print("ДО переименования:", list(pivot.columns))
    debug_print("new_columns:      ", new_columns)

    pivot.columns = new_columns

    if DEBUG_MODE:
        for col in pivot.columns:
            print(
                f"  {col!r}: dtype={pivot[col].dtype}, пример={pivot[col].head(3).tolist()}"
            )

    # Суммируем по каждому типу платежа
    for metric, target in metrics:
        total = pd.Series(0.0, index=pivot.index)
        for ptype in payment_types:
            col = f"{ptype} {metric}"
            if col in pivot.columns:
                total += pd.to_numeric(pivot[col], errors="coerce").fillna(0)
        pivot[target] = total

    # Приводим "Количество" к int
    for col in list(pivot.columns):
        if "Количество" in col:
            pivot[col] = pivot[col].astype(int)

    return pivot


def group_by_day(df):
    # Формирует отчет по суммам и количеству платежей по дням.
    if "Дата оплаты" not in df.columns:
        return pd.DataFrame()

    print("   📅 Группировка по дням...")

    indx = "Дата оплаты"
    cols = "Тип платежа"
    vals = [
        "Количество",
        "Сумма платежа",
        "Сумма комиссии",
        "Сумма с комиссией",
        "Способ оплаты",
    ]

    df_ = df.copy()
    df_ = df_[df_["Оплачен"] == "Да"]
    df_["Дата оплаты"] = df_["Дата оплаты"].dt.normalize()
    pivot = build_pivot(df_, indx, cols, vals)

    return pivot.sort_values("Дата оплаты")


def get_payment_method_summary(df):
    # Сводка по способам оплаты для анализа распределения платежей.
    if "Способ оплаты" not in df.columns:
        return pd.DataFrame()

    print("   📊 Сводка по способам оплаты...")

    indx = "Способ оплаты"
    cols = "Тип платежа"
    vals = ["Количество", "Сумма платежа", "Сумма комиссии", "Сумма с комиссией"]
    df_ = df.copy()
    df_ = df_[df_["Оплачен"] == "Да"]
    pivot = build_pivot(df_, indx, cols, vals)

    return pivot.sort_values("Итого Сумма платежа", ascending=False)


def get_payment_type_summary(df):
    # Сводка по типам оплаты: кредит/полная/рассрочка.
    if "Тип оплаты" not in df.columns or "Тип платежа" not in df.columns:
        return pd.DataFrame()

    print("   📊 Сводка по типам оплаты...")

    indx = "Тип оплаты"
    cols = "Тип платежа"
    vals = [
        "Количество",
        "Сумма платежа",
        "Сумма комиссии",
    ]
    df_ = df.copy()
    df_ = df_[df_["Оплачен"] == "Да"]
    pivot = build_pivot(df_, indx, cols, vals)

    for col in pivot.columns:
        if "Количество" in col:
            pivot[f"% {col}"] = (
                (pivot[col] / pivot[col].sum() * 100).round(2)
                if pivot[col].sum() > 0
                else 0
            )

    return pivot.sort_values("Итого Сумма платежа", ascending=False)


def build_report_sheets(df, builders):
    """Собирает словарь листов. Любая ошибка — исключение."""
    sheets = {}

    for sheet_name, builder in builders:
        data = builder(df)  # ошибка здесь → всплывёт наверх
        if isinstance(data, pd.DataFrame):
            if not data.empty or sheet_name == "Платежи":
                sheets[sheet_name] = data
        elif data is not None:
            sheets[sheet_name] = pd.DataFrame(data)

    if not sheets:
        raise RuntimeError("Не удалось построить ни одного листа")

    return sheets


# ============================================
# СОХРАНЕНИЕ
# ============================================


@retry(exceptions=(PermissionError, OSError))
def save_to_excel(sheets_dict, filename):
    """Сохраняет DataFrame в Excel-файл с разными листами."""
    # Экспорт в Excel для локального анализа и дальнейшей работы.

    os.makedirs(DATA_DIR, exist_ok=True)
    filepath = os.path.join(DATA_DIR, f"{filename}.xlsx")

    # Если передан один DataFrame, оборачиваем в словарь
    if isinstance(sheets_dict, pd.DataFrame):
        sheets_dict = {"Лист1": sheets_dict}

    if not sheets_dict:
        raise RuntimeError("Нет данных для сохранения")

    # Фильтруем пустые DataFrame
    sheets_to_save = {name: df for name, df in sheets_dict.items() if not df.empty}

    if not sheets_to_save:
        raise RuntimeError("Все листы пустые, сохранение отменено")

    max_attempts = 3
    attempt = 0

    while attempt < max_attempts:
        try:
            with pd.ExcelWriter(filepath, engine="xlsxwriter") as writer:
                for sheet_name, df in sheets_to_save.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)

            print(f"✅ Сохранено в {filepath}")
            print(f"   Листов: {len(sheets_to_save)}")
            for name, df in sheets_to_save.items():
                print(f"   - {name}: {len(df)} строк, {len(df.columns)} колонок")
            return filepath

        except PermissionError:
            attempt += 1
            if attempt < max_attempts:
                print(f"\n❌ Ошибка: Файл '{filename}.xlsx' открыт в другой программе.")
                print(
                    "   Пожалуйста, закройте файл и нажмите Enter, "
                    f"чтобы повторить попытку ({attempt}/{max_attempts})..."
                )
                input()
            else:
                print(
                    "Не удалось сохранить файл после "
                    f"{max_attempts} попыток. Закройте файл и "
                    "попробуйте запустить скрипт заново."
                )

        except (OSError, ValueError, ImportError) as e:
            print(f"Ошибка сохранения: {e}")

    print("Не удалось сохранить файл")


# ============================================
# ЗАГРУЗКА В GOOGLE SHEETS
# ============================================


def clean_from_nan(df):
    # Очищает DataFrame от NaN, Inf и других объектов, которые не подходят
    # для выгрузки в Google Sheets.

    def safe_str(value):
        if pd.isna(value):
            return ""
        if isinstance(value, (pd.Timestamp)):
            try:
                return value.strftime("%Y-%m-%d %H:%M:%S")
            except (AttributeError, ValueError, TypeError):
                return str(value)
        if isinstance(value, date):
            try:
                return value.strftime("%Y-%m-%d")
            except (AttributeError, ValueError, TypeError):
                return str(value)
        if isinstance(value, datetime):
            try:
                return value.strftime("%Y-%m-%d %H:%M:%S")
            except (AttributeError, ValueError, TypeError):
                return str(value)
        return value

    df_clean = df.copy()
    df_clean = df_clean.map(safe_str)
    df_clean = df_clean.fillna("")
    df_clean = df_clean.replace([float("inf"), float("-inf")], "")
    df_clean = df_clean.replace({pd.NA: "", "nan": "", "None": "", "null": ""})

    return df_clean


@retry(exceptions=(ConnectionError, TimeoutError, Exception))
def upload_sheets_to_google(sheets_dict):
    # Выгружает собранные листы в Google Sheets по одному листу за раз.

    try:
        creds = Credentials.from_service_account_file(
            CONFIG_PATH,
            scopes=[
                "https://www.googleapis.com/auth/spreadsheets",
                "https://www.googleapis.com/auth/drive",
            ],
        )
        gspread_client = gspread.authorize(creds)
        spreadsheet = gspread_client.open_by_key(GOOGLE_SHEET_ID)

        for sheet_name, df in sheets_dict.items():
            print(f"   📤 Загрузка листа '{sheet_name}'...")
            df_clean = clean_from_nan(df)
            headers = df_clean.columns.tolist()
            data = df_clean.values.tolist()
            all_data = [headers] + data

            try:
                worksheet = spreadsheet.worksheet(sheet_name)
            except (OSError, ValueError):
                worksheet = spreadsheet.add_worksheet(
                    title=sheet_name, rows=100, cols=20
                )

            worksheet.clear()
            worksheet.update(
                range_name="A1",
                values=all_data,
                value_input_option=gspread.utils.ValueInputOption.user_entered,
            )
            print(f"      ✅ Лист '{sheet_name}' обновлён ({len(df)} строк)")

        print(f"   ✅ Google Таблица обновлена: {spreadsheet.url}")
        return True
    except Exception as e:
        raise RuntimeError(f"Ошибка загрузки в Google Sheets: {e}") from e


# ============================================
# СБОРКА ОТЧЕТОВ
# ============================================


def build_dataframe_from_bitrix():
    """Собирает данные из Bitrix, подготавливает DataFrame и отчёты."""
    # --- Загрузка сделок ---
    deals = get_items(
        entity_type="deal",
        select_params=SELECT_PARAMS,
        filter_params=FILTER_PARAMS,
    )
    if not deals:
        raise RuntimeError(
            f"Не удалось получить сделки из Bitrix (filter={FILTER_PARAMS})"
        )

    df_deals = pd.DataFrame(deals).rename(columns={"id": "dealId"})
    deal_ids = df_deals["dealId"].dropna().unique().tolist()
    if DEBUG_MODE:
        print(df_deals.info())

    # --- Загрузка платежей (обязательны) ---
    if not deal_ids:
        raise RuntimeError("Нет dealId для загрузки платежей")

    payments = get_all_payments(deal_ids)
    if not payments:
        raise RuntimeError(f"Не найдены платежи по {len(deal_ids)} сделкам")

    df_payments = pd.DataFrame(payments).drop(
        columns=["empPaidId", "currency", "paySystemId"], errors="ignore"
    )
    if DEBUG_MODE:
        print(df_payments.info())

    # --- Объединение платежей и сделок ---
    print("\n💳 Объединение сделок и платежей")
    print("-" * 40)
    df_merged = df_payments.merge(df_deals, on="dealId", how="left")
    print("   ✅ Сделки добавлены к платежам")
    if DEBUG_MODE:
        print(df_merged.info())

    # --- Подготовка финального DataFrame ---
    df = prepare_dataframe(df_merged)

    print("\n📊 Формирование отчетов")
    print("-" * 40)

    builders = [
        ("Платежи", lambda d: d),
        ("Отчет по дням", group_by_day),
        ("Способы оплаты", get_payment_method_summary),
        ("Типы оплаты", get_payment_type_summary),
    ]

    sheets = build_report_sheets(df, builders)
    print(f"   ✅ Сформировано {len(sheets)} листов")
    return sheets


# ============================================
# ОСНОВНАЯ ФУНКЦИЯ
# ============================================


def main(google=1, excel=1):
    # Точка входа: выбирает сценарий и запускает нужную ветку.
    print("\n" + "=" * 30)
    print("📊 ВЫГРУЗКА ПЛАТЕЖЕЙ ИЗ БИТРИКС24")
    print(f"   Дата запуска: {datetime.now(tz=UTC):%Y-%m-%d %H:%M:%S}")
    print("=" * 30)

    start_time = time.time()

    print("🔄 Загрузка данных из Битрикс...")
    sheets = build_dataframe_from_bitrix()

    if excel:
        # Экспортирует листы в Excel.
        print("\n☁️   Схранение на диск")
        print("-" * 40)
        filename = f"payments_report_{datetime.now(tz=UTC).strftime('%Y-%m-%d')}"
        save_to_excel(sheets, filename)

    if google:
        # Экспортирует листы в Google Sheets.
        print("\n☁️   Загрузка в Google Sheets")
        print("-" * 40)
        upload_sheets_to_google(sheets)

    return time.time() - start_time


if __name__ == "__main__":
    try:
        elapsed = main(google=google, excel=excel)
        print(f"\n✅ Скрипт выполнен успешно за {format_elapsed_time(elapsed)}")
    except Exception as e:  # noqa: BLE001
        traceback.print_exc()
        print(f"\n❌ Скрипт завершился с ошибкой: {e}", file=sys.stderr)

    if get_os() == "windows":
        input("Нажмите Enter для выхода")

"""
Для Windows (создание .exe с JSON внутри):
pyinstaller --onefile --console --name "PaymentsReport" --add-data "bitrix24-reports-fda3e59b1ab4.json;." payments_report/payments_report.py

Для Macos
pyinstaller --onefile --console --name "PaymentsReport" --add-data "bitrix24-reports-fda3e59b1ab4.json:." payments_report/payments_report.py
chmod +x dist/PaymentsReport

--onefile           # Упаковывает всё в один .exe
--console           # Показывает консольное окно (для отладки)
--windowed          # Скрывает консоль (для GUI)
--debug=bootloader  # Отладка загрузчика
--debug=all
--debug=imports
--clean             # Удаляет временные файлы перед сборкой
--optimize 2        # Оптимизация байт-кода
0 — без оптимизации (по умолчанию),
1 — базовая оптимизация,
2 — полная оптимизация

"""
