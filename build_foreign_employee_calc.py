# -*- coding: utf-8 -*-
"""Годовой расчёт содержания иностранного сотрудника (Индия, квота, не ВКС).

Лист 1 «Год 1 — оформление»: первый год, оформление с нуля.
Лист 2 «Год 2 — продление»: сотрудник уже в РФ, приглашение/виза/билеты не нужны.
Лист 3 «Пояснения»: нормы, допущения, источники.
"""

import math
import os

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.page import PageMargins

NAVY = "1F3864"
BLUE = "2F5597"
MIDBLUE = "D9E2F3"
LIGHT = "EEF3FA"
YELLOW = "FFF2CC"
GREY = "F2F2F2"
GREEN = "E2EFDA"
ORANGE = "FCE4D6"
RED = "C00000"

F_TITLE = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
F_SUB = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
F_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
F_GRP = Font(name="Calibri", size=10, bold=True, color=NAVY)
F_HDR = Font(name="Calibri", size=10, bold=True, color=NAVY)
F_BODY = Font(name="Calibri", size=10)
F_BODY_B = Font(name="Calibri", size=10, bold=True)
F_INPUT = Font(name="Calibri", size=10, bold=True, color=RED)
F_NOTE = Font(name="Calibri", size=9, italic=True, color="595959")
F_TOT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
F_GRAND = Font(name="Calibri", size=12, bold=True, color="FFFFFF")

FILL_TITLE = PatternFill("solid", fgColor=NAVY)
FILL_SEC = PatternFill("solid", fgColor=BLUE)
FILL_GRP = PatternFill("solid", fgColor=MIDBLUE)
FILL_HDR = PatternFill("solid", fgColor=LIGHT)
FILL_IN = PatternFill("solid", fgColor=YELLOW)
FILL_TOTAL = PatternFill("solid", fgColor=GREEN)
FILL_GREY = PatternFill("solid", fgColor=GREY)
FILL_RED = PatternFill("solid", fgColor=RED)

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

MONEY = '#,##0.00" ₽"'
MONEY0 = '#,##0" ₽"'
PCT = '0.0%'
NUM = '#,##0.0000'

LAST = "H"
COLS = "ABCDEFGH"

WIDTHS = {"A": 5, "B": 34, "C": 52, "D": 24, "E": 15, "F": 9, "G": 15, "H": 58}


def fit_height(*texts_widths, base=20, cap=64, line=12.5):
    lines = 1
    for text, width in texts_widths:
        if not text:
            continue
        lines = max(lines, math.ceil(len(str(text)) / width))
    return max(base, min(cap, line * lines + 6))


# ======================================================= параметры и этапы
def params(e10_note):
    return [
        ("Официальная зарплата (оклад) в месяц, ₽", MONEY0,
         "Ставка по трудовому договору. Не ниже МРОТ 2026 — 27 093 ₽."),
        ("Целевая сумма «на руки» в месяц, ₽", MONEY0,
         "До этой суммы сотруднику доплачиваем наличными сверх карты."),
        ("Курс USD/₽ (ЦБ РФ на 28.11.2026)", NUM,
         "Для пересчёта консульского сбора. Меняйте на актуальный курс."),
        ("НДФЛ для нерезидента (до 183 дней в РФ), %", PCT,
         "п. 3 ст. 224 НК РФ — 30% для нерезидентов (кроме ЕАЭС, ВКС, беженцев)."),
        ("НДФЛ для резидента РФ (доход до 2,4 млн ₽/год), %", PCT,
         "п. 1 ст. 224 НК РФ, пятиступенчатая шкала 2026 года."),
        ("Сколько месяцев в году облагается по ставке нерезидента", '0', e10_note),
        ("Единый тариф страховых взносов, %", PCT,
         "ст. 425 НК РФ: 30% в пределах базы, 15,1% сверх."),
        ("Предельная база по взносам на 2026 год, ₽", MONEY0,
         "Постановление Правительства РФ от 31.10.2025 № 1705."),
        ("Тариф взносов сверх предельной базы, %", PCT, "ст. 425 НК РФ."),
        ("Взносы на травматизм (класс профриска), %", PCT,
         "ФЗ № 125-ФЗ. 0,2% — 1 класс (офис). Диапазон 0,2–8,5%."),
        ("МРОТ на 2026 год, ₽", MONEY0,
         "ФЗ от 28.11.2025 № 429-ФЗ. Контроль: оклад не может быть ниже."),
        ("НДФЛ для справки по официальной доплате, %", PCT,
         "Используется только в справочном блоке раздела 3."),
    ]


YEAR1_STAGES = [
    ("ЭТАП 1 — ДЕНЬ 0: ПОШЛИНА ЗА РАЗРЕШЕНИЕ НА ПРИВЛЕЧЕНИЕ (МВД России)", [
        ("День 0 — старт оформления, подача ходатайства в МВД",
         "Госпошлина за разрешение на привлечение и использование иностранных работников",
         "Работодатель", 15000, 1,
         "п. 1 ст. 333.28 НК РФ (ред. ФЗ от 26.06.2026 № 190-ФЗ), за каждого работника; было 12 000 ₽. "
         "Платится первой, до всех остальных платежей"),
    ]),
    ("ЭТАП 2 — ЧЕРЕЗ 30 ДНЕЙ: ПРИГЛАШЕНИЕ И РАЗРЕШЕНИЕ НА РАБОТУ ОДНОВРЕМЕННО, ЗАТЕМ КОНСУЛЬСТВО И ВЪЕЗД", [
        ("Через 30 дней после оплаты разрешения на привлечение — одновременно с РнР",
         "Госпошлина за выдачу приглашения на въезд в РФ",
         "Работодатель", 8000, 1,
         "п. 1 ст. 333.28 НК РФ, за каждого приглашённого; было 960 ₽"),
        ("Тот же день — одновременно с приглашением",
         "Госпошлина за выдачу разрешения на работу (РнР)",
         "Работодатель", 5000, 1,
         "п. 1 ст. 333.28 НК РФ, с 26.07.2026 (было 4 200 ₽). Оформляется до въезда, "
         "сотрудник получает его вместе с приглашением"),
        ("Параллельно, пока ждём приглашение и РнР (в Индии)",
         "Апостиль/легализация, перевод и нотариальное заверение документов (диплом, справка о несудимости)",
         "Сотрудник", 12000, 1,
         "Оценка. Требуется для подтверждения образования и для визы"),
        ("После получения приглашения и РнР — консульство РФ в Индии (Нью-Дели, Мумбаи, Ченнаи, Калькутта)",
         "Консульский сбор: обыкновенная рабочая однократная виза, срок 4–20 рабочих дней (100 USD)",
         "Работодатель / сотрудник", "=E7*100", 1,
         "ПП РФ от 11.11.2010 № 889, п. 7 подп. 1 (ред. от 02.10.2026). Срочно (3 дня) — 400 USD"),
        ("При подаче документов в визовый центр",
         "Сервисный сбор визового центра (VFS/BLS, Индия)",
         "Работодатель / сотрудник", 3000, 1,
         "Оценка. Зависит от города и пакета услуг центра"),
        ("Перед подачей на визу",
         "Медицинская страховка (ДМС) на срок действия визы",
         "Работодатель", 10000, 1,
         "Оценка. Полис — обязательное условие визы; далее продлевается ежегодно"),
        ("После получения визы",
         "Авиабилет Индия — Россия (однократно)",
         "Работодатель", 45000, 1,
         "Оценка. Поставьте 0, если проезд не компенсируется"),
    ]),
    ("ЭТАП 3 — ПО ПРИБЫТИИ В РФ (первые 30 дней со дня въезда)", [
        ("В течение 7 рабочих дней после въезда",
         "Постановка на миграционный учёт по месту пребывания",
         "Принимающая сторона", 0, 1,
         "ФЗ № 109-ФЗ. Госпошлиной не облагается, но штраф за просрочку — до 700 000 ₽ на юрлицо"),
        ("В течение 30 календарных дней со дня въезда (до начала работы)",
         "Медицинское освидетельствование, включая химико-токсикологическое исследование",
         "Сотрудник", 4000, 1,
         "ФЗ от 10.06.2026 № 162-ФЗ: срок сокращён с 90 до 30 дней. Цена по региону: 2 800–5 500 ₽"),
        ("При трудоустройстве",
         "Дактилоскопическая регистрация и фотографирование",
         "Сотрудник", 0, 1,
         "Госпошлина не взимается"),
        ("Не требуется",
         "Комплексный экзамен по русскому языку, истории и основам законодательства",
         "—", 0, 1,
         "Квотные работники освобождены от экзамена при получении РнР "
         "(ФЗ от 31.07.2025 № 329-ФЗ). Строка оставлена для контроля: платить не нужно"),
        ("В течение 30 дней после въезда",
         "Нотариальные переводы документов в РФ (паспорт, миграционная карта, договор)",
         "Работодатель", 2500, 1,
         "Оценка"),
    ]),
    ("ЭТАП 4 — ЕЖЕГОДНОЕ ПРОДЛЕНИЕ (к концу первого года, далее каждый год)", [
        ("За 2–3 мес. до окончания срока действия разрешения на привлечение — раз в год",
         "Госпошлина за продление разрешения на привлечение иностранных работников",
         "Работодатель", 15000, 1,
         "п. 1 ст. 333.28 НК РФ. Разрешение выдаётся на 1 год и продлевается ежегодно — "
         "это постоянный платёж, а не разовый"),
        ("За 1–2 мес. до окончания срока действия РнР — раз в год",
         "Госпошлина за продление срока действия разрешения на работу (РнР)",
         "Работодатель / сотрудник", 5000, 1,
         "п. 1 ст. 333.28 НК РФ, с 26.07.2026 — 5 000 ₽. Продлевается ежегодно"),
        ("Одновременно с продлением РнР — раз в год",
         "Госпошлина за продление рабочей визы (многократная, для пересечения границы)",
         "Работодатель / сотрудник", 6000, 1,
         "пп. 9 п. 1 ст. 333.28 НК РФ: продление визы для многократного пересечения границы — 6 000 ₽. "
         "Виза продлевается ежегодно вместе с РнР"),
        ("Через 12 мес. после предыдущего освидетельствования",
         "Повторное медицинское освидетельствование",
         "Сотрудник", 4000, 1,
         "Обязательная периодичность для работающих иностранцев"),
        ("За 1 мес. до окончания полиса",
         "ДМС / договор с медицинской организацией на следующий год",
         "Работодатель", 10000, 1,
         "Оценка. Продлевается ежегодно"),
    ]),
]

YEAR2_STAGES = [
    ("ЭТАП 1 — ЕЖЕГОДНОЕ ПРОДЛЕНИЕ: ПОШЛИНЫ ЗА ПРОДЛЕНИЕ РАЗРЕШЕНИЙ И ВИЗЫ (МВД России)", [
        ("За 2–3 мес. до окончания срока действия разрешения на привлечение",
         "Госпошлина за продление разрешения на привлечение иностранных работников",
         "Работодатель", 15000, 1,
         "п. 1 ст. 333.28 НК РФ (ред. ФЗ от 26.06.2026 № 190-ФЗ). Платится первой — без действующего "
         "разрешения РнР не продлят"),
        ("Одновременно или сразу после — за 2 мес. до окончания РнР",
         "Госпошлина за продление срока действия разрешения на работу (РнР)",
         "Работодатель", 5000, 1,
         "п. 1 ст. 333.28 НК РФ, с 26.07.2026 — 5 000 ₽"),
        ("Одновременно с продлением РнР — каждый год",
         "Госпошлина за продление рабочей визы (многократная, для пересечения границы)",
         "Работодатель / сотрудник", 6000, 1,
         "пп. 9 п. 1 ст. 333.28 НК РФ: продление визы для многократного пересечения границы — 6 000 ₽. "
         "Виза продлевается ежегодно, выезд в Индию не нужен"),
    ]),
    ("ЭТАП 2 — В ТЕЧЕНИЕ ГОДА: ОБЯЗАТЕЛЬНЫЕ ПЕРИОДИЧЕСКИЕ ПРОЦЕДУРЫ", [
        ("В течение 30 календарных дней со дня въезда — если сотрудник выезжал и вернулся",
         "Медицинское освидетельствование (при каждом въезде в РФ)",
         "Сотрудник", 4000, 1,
         "ФЗ от 10.06.2026 № 162-ФЗ. Если сотрудник весь год не выезжал — поставьте 0"),
        ("Через 12 мес. после предыдущего освидетельствования",
         "Повторное медицинское освидетельствование (периодичность)",
         "Сотрудник", 4000, 1,
         "Обязательная периодичность для работающих иностранцев"),
        ("Ежегодно, до окончания действующего полиса",
         "ДМС / договор с медицинской организацией на следующий год",
         "Работодатель", 10000, 1,
         "Оценка. Требование для временно пребывающих работников"),
        ("При изменении паспортных данных, должности или адреса",
         "Внесение изменений в сведения РнР / дубликат",
         "Работодатель", 0, 1,
         "п. 1 ст. 333.28 НК РФ — 5 000 ₽ за каждое обращение. По умолчанию 0: платим только по факту"),
        ("В течение 3 рабочих дней после изменений",
         "Уведомления в МВД (о заключении/изменении договора, об увольнении и т.п.)",
         "Работодатель", 0, 1,
         "Госпошлиной не облагается, но штраф за неподачу — до 1 000 000 ₽ на юрлицо (ст. 18.15 КоАП РФ)"),
    ]),
    ("ЭТАП 3 — ЧЕГО ВО ВТОРОЙ ГОД УЖЕ НЕ НУЖНО (для контроля: стоимость = 0)", [
        ("—", "Разрешение на привлечение (первичное) — уже есть", "—", 0, 1,
         "Платили в первом году. Во втором — только продление (этап 1)"),
        ("—", "Приглашение на въезд — не требуется", "—", 0, 1,
         "Сотрудник уже в РФ, приглашение оформлялось один раз при первом въезде"),
        ("—", "Консульский сбор и виза в Индии — не нужны", "—", 0, 1,
         "Виза продлевается в РФ (этап 1), выезд за новой визой не требуется"),
        ("—", "Авиабилет Индия — Россия — не нужен", "—", 0, 1,
         "Ставьте сумму, только если планируется поездка на родину за счёт работодателя"),
        ("—", "Апостиль и легализация документов — не нужны", "—", 0, 1,
         "Документы сданы при первом оформлении"),
        ("—", "Комплексный экзамен — не нужен", "—", 0, 1,
         "Сертификат действует 5 лет, квотные работники освобождены"),
        ("—", "Дактилоскопия и фотографирование — не нужны", "—", 0, 1,
         "Пройдены в первом году"),
        ("—", "Постановка на миграционный учёт при въезде — только при выезде/возврате", "—", 0, 1,
         "При непрерывном пребывании в РФ не требуется"),
    ]),
]

# ==================================================== тарифы ФГУП «ПВС» МВД России
# Точные тарифы филиала по СПб и ЛО — из Приложения № 1 к договору
# № 4825-МУ/47 от 26.01.2026. Позиции, которых в договоре нет (РНП, РнР,
# приглашение, виза), взяты из официального прайса pvsmvd.ru по минимальной
# границе вилки. Консультации в расчёт не включены — только услуги подачи.
DOG = "Договор № 4825-МУ/47 от 26.01.2026, прил. № 1 (тариф филиала СПб и ЛО)"

PVS_YEAR1 = [
    # (пункт, услуга, цена, когда, источник, кол-во)
    ("4.2", "Миграционный учёт: оформление уведомления о прибытии (для ЮЛ)", 2600,
     "В течение 7 рабочих дней после въезда", DOG + " — 2 600 ₽", 1),
    ("4.10", "Миграционный учёт: проверка готового комплекта и передача (для ЮЛ)", 2600,
     "Вместе с постановкой на учёт", DOG + " — 2 600 ₽", 1),
    ("8.2", "РНП: оформление заявления на разрешение на привлечение, передача в МВД", 1000,
     "День 0, до остальных платежей",
     "pvsmvd.ru, вилка 1 000–7 000 ₽. В договоре позиция не раскрыта", 2),
    ("8.8", "РНП: проверка готового комплекта и передача в МВД", 1000,
     "После готовности разрешения",
     "pvsmvd.ru, вилка 1 000–6 800 ₽. В договоре не раскрыта", 2),
    ("8.3", "РНР: оформление заявления на разрешение на работу, передача в МВД", 1000,
     "Через 30 дней, вместе с приглашением",
     "pvsmvd.ru, вилка 1 000–7 600 ₽. В договоре не раскрыта", 2),
    ("8.9", "РНР: проверка готового комплекта и передача в МВД", 1000,
     "После готовности РнР",
     "pvsmvd.ru, вилка 1 000–7 600 ₽. В договоре не раскрыта", 2),
    ("5.2", "Приглашение: оформление ходатайства и передача в МВД", 1000,
     "Через 30 дней, вместе с РнР",
     "pvsmvd.ru, вилка 1 000–5 900 ₽. В договоре не раскрыта", 1),
    ("5.8", "Приглашение: проверка готового и передача", 1000,
     "Перед выдачей приглашения",
     "pvsmvd.ru, вилка 1 000–5 900 ₽. В договоре не раскрыта", 1),
    ("6.2", "Виза: оформление визовой анкеты и передача в МВД", 1000,
     "Перед подачей в консульство",
     "pvsmvd.ru, вилка 1 000–5 900 ₽. В договоре не раскрыта", 1),
    ("6.8", "Виза: проверка готового и передача", 1000,
     "Перед выдачей визы",
     "pvsmvd.ru, вилка 1 000–6 000 ₽. В договоре не раскрыта", 1),
    ("9.2", "Уведомление о заключении трудового договора: оформление и передача", 1200,
     "В течение 3 рабочих дней после договора", DOG + " — 1 200 ₽", 1),
    ("9.5", "Уведомление о трудовом договоре: проверка готового и передача", 1200,
     "Перед подачей уведомления", DOG + " — 1 200 ₽", 1),
]

PVS_YEAR2 = [
    ("4.2", "Миграционный учёт: оформление уведомления о прибытии (для ЮЛ)", 2600,
     "При каждом въезде в РФ", DOG + " — 2 600 ₽", 1),
    ("4.10", "Миграционный учёт: проверка готового комплекта и передача (для ЮЛ)", 2600,
     "Вместе с постановкой на учёт", DOG + " — 2 600 ₽", 1),
    ("8.2", "РНП: оформление заявления на продление разрешения на привлечение", 1000,
     "За 2–3 мес. до окончания",
     "pvsmvd.ru, вилка 1 000–7 000 ₽. В договоре не раскрыта", 1),
    ("8.8", "РНП: проверка готового комплекта и передача в МВД", 1000,
     "После готовности продления",
     "pvsmvd.ru, вилка 1 000–6 800 ₽. В договоре не раскрыта", 1),
    ("8.3", "РНР: оформление заявления на продление разрешения на работу", 1000,
     "За 1–2 мес. до окончания РнР",
     "pvsmvd.ru, вилка 1 000–7 600 ₽. В договоре не раскрыта", 1),
    ("8.9", "РНР: проверка готового комплекта и передача в МВД", 1000,
     "После готовности продления",
     "pvsmvd.ru, вилка 1 000–7 600 ₽. В договоре не раскрыта", 1),
    ("9.2", "Уведомление о трудовом договоре: оформление и передача", 1200,
     "При продлении договора", DOG + " — 1 200 ₽", 1),
    ("9.5", "Уведомление о трудовом договоре: проверка готового и передача", 1200,
     "Перед подачей уведомления", DOG + " — 1 200 ₽", 1),
    ("4.5", "Миграционный учёт: изменение сведений об иностранце (для ЮЛ)", 0,
     "Только при изменении данных",
     DOG + " — 2 600 ₽. По умолчанию 0: платим по факту", 1),
    ("4.13", "Миграционный учёт: проверка изменённых сведений (для ЮЛ)", 0,
     "Вместе с изменением сведений",
     DOG + " — 2 600 ₽. По умолчанию 0: платим по факту", 1),
    ("8.6", "РнР/РНП: внесение изменений в сведения разрешения", 0,
     "Только при изменениях",
     "pvsmvd.ru, вилка 1 100–4 800 ₽. По умолчанию 0: платим по факту", 1),
]


def pvs_items(kind):
    """Строки раздела ПВС: только услуги подачи (подготовка, проверка, передача)."""
    return PVS_YEAR1 if kind == 1 else PVS_YEAR2


DEFAULTS = [33000, 70000, 82.2732, 0.30, 0.13, 6, 0.30, 2979000, 0.151, 0.002, 27093, 0.13]


def year_cfg(kind):
    if kind == 1:
        p = params("183 дня ≈ 6 месяцев. С месяца получения резидентства — 13%.")
        defaults = list(DEFAULTS)
    else:
        p = params("Второй год: сотрудник уже резидент — ставьте 0, иначе НДФЛ посчитается завышенным.")
        defaults = list(DEFAULTS)
        defaults[5] = 0
    values = {label: v for (label, _, _), v in zip(p, defaults)}
    if kind == 1:
        return {
            "title": "ГОД 1 — ОФОРМЛЕНИЕ: гражданин Индии, квота, не ВКС, 2026",
            "subtitle": ("Первый год: оформление с нуля — пошлина за привлечение, приглашение и РнР, консульство, "
                         "въезд, медосвидетельствование. Жёлтые ячейки — исходные данные, их можно менять."),
            "params": p,
            "values": values,
            "migr_title": "РАЗДЕЛ 1. МИГРАЦИОННЫЕ РАСХОДЫ ПО ЭТАПАМ: ДЕНЬ 0 → +30 ДНЕЙ → ПРИБЫТИЕ → ПРОДЛЕНИЯ",
            "stages": YEAR1_STAGES,
            "sum1_desc": "Пошлины, консульский сбор, легализация, ДМС, билет, медицина",
            "resident_default": False,
            "pvs_items": pvs_items(1),
            "footer": ("Все ставки и суммы — на 2026 год, проверены 30.11.2026. Источники и правовые оговорки — "
                       "на листе «Пояснения». Жёлтые ячейки можно менять: итоги пересчитаются автоматически."),
        }
    return {
        "title": "ГОД 2 — ПРОДЛЕНИЕ: сотрудник уже в РФ, 2026",
        "subtitle": ("Второй год: приглашение, виза в Индии, билеты и легализация документов не нужны. "
                     "Только продление разрешений, визы, медицина и ДМС. Жёлтые ячейки — исходные данные."),
        "params": p,
        "values": values,
        "migr_title": "РАЗДЕЛ 1. МИГРАЦИОННЫЕ РАСХОДЫ ВТОРОГО ГОДА: ПРОДЛЕНИЯ И ПЕРИОДИЧЕСКИЕ ПРОЦЕДУРЫ",
        "stages": YEAR2_STAGES,
        "sum1_desc": "Продление разрешений и визы, медицина, ДМС; приглашение и билеты — 0",
        "resident_default": True,
        "pvs_items": pvs_items(2),
        "footer": ("Сравните с листом «Год 1 — оформление»: экономия второго года — за счёт приглашения, визы, "
                   "билета и легализации документов. Жёлтые ячейки можно менять: итоги пересчитаются."),
    }


# ====================================================================== лист
def build_sheet(ws, cfg):
    ws.sheet_view.showGridLines = False
    for col, w in WIDTHS.items():
        ws.column_dimensions[col].width = w

    def paint(row, fill):
        for col in COLS:
            ws[f"{col}{row}"].fill = fill

    def section(row, text):
        ws.merge_cells(f"A{row}:{LAST}{row}")
        c = ws[f"A{row}"]
        c.value = text
        c.font = F_SEC
        c.fill = FILL_SEC
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        ws.row_dimensions[row].height = 24
        paint(row, FILL_SEC)

    def group(row, text):
        ws.merge_cells(f"A{row}:{LAST}{row}")
        c = ws[f"A{row}"]
        c.value = text
        c.font = F_GRP
        c.fill = FILL_GRP
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row].height = 20
        paint(row, FILL_GRP)

    def header(row, cells):
        for col, txt in cells:
            c = ws[f"{col}{row}"]
            c.value = txt
            c.font = F_HDR
            c.fill = FILL_HDR
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = BORDER
        ws.row_dimensions[row].height = 34

    # ------------------------------------------------------------ заголовок
    ws.merge_cells(f"A1:{LAST}1")
    c = ws["A1"]
    c.value = cfg["title"]
    c.font = F_TITLE
    c.fill = FILL_TITLE
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34

    ws.merge_cells(f"A2:{LAST}2")
    c = ws["A2"]
    c.value = cfg["subtitle"]
    c.font = F_SUB
    c.fill = FILL_TITLE
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # ------------------------------------------------------------ параметры
    r = 4
    section(r, "ИСХОДНЫЕ ДАННЫЕ (меняйте только жёлтые ячейки)")
    r += 1
    for label, fmt, note in cfg["params"]:
        ws.merge_cells(f"A{r}:D{r}")
        lc = ws[f"A{r}"]
        lc.value = label
        lc.font = F_BODY
        lc.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        for col in "ABCD":
            ws[f"{col}{r}"].border = BORDER
            ws[f"{col}{r}"].fill = FILL_HDR

        vc = ws[f"E{r}"]
        vc.value = cfg["values"][label]
        vc.number_format = fmt
        vc.font = F_INPUT
        vc.fill = FILL_IN
        vc.alignment = Alignment(horizontal="center", vertical="center")
        vc.border = BORDER

        ws.merge_cells(f"F{r}:H{r}")
        nc = ws[f"F{r}"]
        nc.value = note
        nc.font = F_NOTE
        nc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        for col in "FGH":
            ws[f"{col}{r}"].border = BORDER
        ws.row_dimensions[r].height = 18
        r += 1

    ws.merge_cells(f"A{r}:D{r}")
    c = ws[f"A{r}"]
    c.value = "Контроль: оклад не ниже МРОТ 2026"
    c.font = F_BODY_B
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in "ABCD":
        ws[f"{col}{r}"].border = BORDER
        ws[f"{col}{r}"].fill = FILL_GREY
    cc = ws[f"E{r}"]
    cc.value = '=IF(E5>=E15,"ок","НИЖЕ МРОТ")'
    cc.font = F_BODY_B
    cc.fill = FILL_GREY
    cc.alignment = Alignment(horizontal="center", vertical="center")
    cc.border = BORDER
    ws.merge_cells(f"F{r}:H{r}")
    nc = ws[f"F{r}"]
    nc.value = "Если «НИЖЕ МРОТ» — поднимите оклад: иначе нарушение ст. 133 ТК РФ."
    nc.font = F_NOTE
    nc.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    for col in "FGH":
        ws[f"{col}{r}"].border = BORDER
        ws[f"{col}{r}"].fill = FILL_GREY
    ws.row_dimensions[r].height = 18

    # ------------------------------------------------------------ РАЗДЕЛ 1
    r += 2
    section(r, cfg["migr_title"])
    r += 1
    header(r, [
        ("A", "№"), ("B", "Когда платим (этап)"), ("C", "Статья расхода"),
        ("D", "Кто платит"), ("E", "Сумма, ₽"), ("F", "Раз\nв год"),
        ("G", "За год, ₽"), ("H", "Основание / комментарий"),
    ])
    r += 1

    subtotal_cells = []
    n = 0
    for gtitle, items in cfg["stages"]:
        group(r, gtitle)
        r += 1
        first = r
        for when, what, who, amount, times, note in items:
            n += 1
            ws[f"A{r}"] = n
            ws[f"A{r}"].font = F_BODY
            ws[f"A{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws[f"B{r}"] = when
            ws[f"B{r}"].font = F_BODY
            ws[f"B{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

            ws[f"C{r}"] = what
            ws[f"C{r}"].font = F_BODY
            ws[f"C{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

            ws[f"D{r}"] = who
            ws[f"D{r}"].font = F_BODY
            ws[f"D{r}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            is_formula = isinstance(amount, str)
            ws[f"E{r}"] = amount
            ws[f"E{r}"].number_format = MONEY
            ws[f"E{r}"].font = F_BODY if is_formula else F_INPUT
            ws[f"E{r}"].fill = FILL_HDR if is_formula else FILL_IN
            ws[f"E{r}"].alignment = Alignment(horizontal="right", vertical="center")

            ws[f"F{r}"] = times
            ws[f"F{r}"].number_format = '0'
            ws[f"F{r}"].font = F_BODY
            ws[f"F{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws[f"G{r}"] = f"=E{r}*F{r}"
            ws[f"G{r}"].number_format = MONEY
            ws[f"G{r}"].font = F_BODY_B
            ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")

            ws[f"H{r}"] = note
            ws[f"H{r}"].font = F_NOTE
            ws[f"H{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

            for col in COLS:
                ws[f"{col}{r}"].border = BORDER
            ws.row_dimensions[r].height = fit_height((when, 30), (what, 46), (note, 58), (who, 22))
            r += 1

        ws.merge_cells(f"A{r}:F{r}")
        c = ws[f"A{r}"]
        c.value = f"ИТОГО {gtitle.split(' — ')[0]}:"
        c.font = F_BODY_B
        c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        for col in "ABCDEF":
            ws[f"{col}{r}"].fill = FILL_GREY
            ws[f"{col}{r}"].border = BORDER
        ws[f"G{r}"] = f"=SUM(G{first}:G{r-1})"
        ws[f"G{r}"].number_format = MONEY
        ws[f"G{r}"].font = F_BODY_B
        ws[f"G{r}"].fill = FILL_GREY
        ws[f"G{r}"].border = BORDER
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"H{r}"].fill = FILL_GREY
        ws[f"H{r}"].border = BORDER
        ws.row_dimensions[r].height = 20
        subtotal_cells.append(f"G{r}")
        r += 1

    ws.merge_cells(f"A{r}:F{r}")
    c = ws[f"A{r}"]
    c.value = "ИТОГО РАЗДЕЛ 1 (миграция за год):"
    c.font = F_TOT
    c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    for col in "ABCDEF":
        ws[f"{col}{r}"].fill = FILL_SEC
        ws[f"{col}{r}"].border = BORDER
    ws[f"G{r}"] = "=" + "+".join(subtotal_cells)
    ws[f"G{r}"].number_format = MONEY
    ws[f"G{r}"].font = F_TOT
    ws[f"G{r}"].fill = FILL_SEC
    ws[f"G{r}"].border = BORDER
    ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"H{r}"].fill = FILL_SEC
    ws[f"H{r}"].border = BORDER
    ws.row_dimensions[r].height = 24
    r1_total = f"G{r}"
    r += 2

    # ------------------------------------------------------------ РАЗДЕЛ 2
    section(r, "РАЗДЕЛ 2. НАЛОГИ И ВЗНОСЫ ПРИ ОФИЦИАЛЬНОЙ ЗАРПЛАТЕ (расчёт от жёлтой ячейки E5)")
    r += 1
    header(r, [
        ("A", "№"), ("B", "Периодичность"), ("C", "Показатель"),
        ("D", "Кто платит"), ("E", "В месяц, ₽"), ("F", ""),
        ("G", "За год, ₽"), ("H", "Основание / комментарий"),
    ])
    ws.merge_cells(f"E{r}:F{r}")
    r += 1

    def tax_line(num, period, name, payer, month_formula, year_formula, note,
                 bold=False, fill=None, fmt=MONEY):
        nonlocal r
        ws[f"A{r}"] = num
        ws[f"A{r}"].font = F_BODY
        ws[f"A{r}"].alignment = Alignment(horizontal="center", vertical="center")

        ws[f"B{r}"] = period
        ws[f"B{r}"].font = F_BODY
        ws[f"B{r}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws[f"C{r}"] = name
        ws[f"C{r}"].font = F_BODY_B if bold else F_BODY
        ws[f"C{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

        ws[f"D{r}"] = payer
        ws[f"D{r}"].font = F_BODY
        ws[f"D{r}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.merge_cells(f"E{r}:F{r}")
        ws[f"E{r}"] = f"=G{r}/12" if month_formula is None else month_formula
        ws[f"E{r}"].number_format = fmt
        ws[f"E{r}"].font = F_BODY
        ws[f"E{r}"].alignment = Alignment(horizontal="right", vertical="center")

        ws[f"G{r}"] = year_formula
        ws[f"G{r}"].number_format = fmt
        ws[f"G{r}"].font = F_BODY_B if bold else F_BODY
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")

        ws[f"H{r}"] = note
        ws[f"H{r}"].font = F_NOTE
        ws[f"H{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

        for col in COLS:
            ws[f"{col}{r}"].border = BORDER
            if fill:
                ws[f"{col}{r}"].fill = fill
        ws.row_dimensions[r].height = fit_height((name, 44), (note, 58), (payer, 22))
        r += 1

    group(r, "2.1. ЗАРПЛАТА (база расчёта)")
    r += 1
    tax_line("1", "Ежемесячно", "Начисленная зарплата (оклад)", "Работодатель",
             "=E5", "=E5*12", "Жёлтая ячейка E5 — меняйте оклад, всё пересчитается")
    tax_line("2", "Ежемесячно", "Зарплата «на руки» до налога — база для доплаты", "—",
             "=E5", "=E5*12", "Справочно")

    group(r, "2.2. НДФЛ (удерживается из зарплаты сотрудника, отдельным расходом работодателя не является)")
    r += 1
    tax_line("3", "Ежемесячно", "НДФЛ по ставке нерезидента (30%) — первые 183 дня",
             "Сотрудник (удерживает работодатель)",
             "=E5*E8", "=E5*E8*E10",
             "п. 3 ст. 224 НК РФ. Ставка действует, пока нет 183 дней в РФ за 12 мес.")
    ndfl_nr = f"G{r-1}"
    prog = ("=E9*MIN(E5*(12-E10),2400000)"
            "+0.15*MAX(0,MIN(E5*(12-E10),5000000)-2400000)"
            "+0.18*MAX(0,MIN(E5*(12-E10),20000000)-5000000)"
            "+0.2*MAX(0,MIN(E5*(12-E10),50000000)-20000000)"
            "+0.22*MAX(0,E5*(12-E10)-50000000)")
    tax_line("4", "Ежемесячно", "НДФЛ резидента (13% и прогрессия) — после 183 дней",
             "Сотрудник (удерживает работодатель)", None, prog,
             "п. 1 ст. 224 НК РФ: 13% до 2,4 млн; 15% 2,4–5 млн; 18% 5–20 млн; 20% 20–50 млн; 22% свыше 50 млн")
    ndfl_res = f"G{r-1}"
    ws[f"E{r-1}"] = f"={ndfl_res}/(12-E10)"
    tax_line("5", "За год", "НДФЛ за год с учётом смены статуса", "Сотрудник",
             None, f"={ndfl_nr}+{ndfl_res}",
             "Пересчёт при смене статуса — п. 1.1 ст. 231 НК РФ", bold=True, fill=FILL_GREY)
    ndfl_total = f"G{r-1}"

    group(r, "2.3. СТРАХОВЫЕ ВЗНОСЫ (расход работодателя сверх оклада)")
    r += 1
    tax_line("6", "Ежемесячно", "Страховые взносы по единому тарифу 30% (ОПС + ОМС + ВНиМ)", "Работодатель",
             None, "=MIN(E5*12,E12)*E11",
             "Ст. 425 НК РФ. Временно пребывающий иностранец застрахован с 2023 года; для ВКС не применяется")
    vzn = f"G{r-1}"
    tax_line("7", "Ежемесячно", "Страховые взносы сверх предельной базы (15,1%)", "Работодатель",
             None, "=MAX(0,E5*12-E12)*E13",
             "При окладе 33 000 ₽/мес. база 396 000 ₽ — лимит не достигается, строка = 0")
    vzn_over = f"G{r-1}"
    tax_line("8", "Ежемесячно", "Взносы на травматизм (0,2%, 1 класс профриска)", "Работодатель",
             "=E5*E14", "=E5*12*E14",
             "ФЗ № 125-ФЗ. Начисляются на выплаты любым иностранцам по трудовому договору")
    trav = f"G{r-1}"

    ws.merge_cells(f"A{r}:F{r}")
    c = ws[f"A{r}"]
    c.value = "ИТОГО РАЗДЕЛ 2 (НДФЛ + взносы за год):"
    c.font = F_TOT
    c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    for col in "ABCDEF":
        ws[f"{col}{r}"].fill = FILL_SEC
        ws[f"{col}{r}"].border = BORDER
    ws[f"G{r}"] = f"={ndfl_total}+{vzn}+{vzn_over}+{trav}"
    ws[f"G{r}"].number_format = MONEY
    ws[f"G{r}"].font = F_TOT
    ws[f"G{r}"].fill = FILL_SEC
    ws[f"G{r}"].border = BORDER
    ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"H{r}"].fill = FILL_SEC
    ws[f"H{r}"].border = BORDER
    ws.row_dimensions[r].height = 24
    r2_total = f"G{r}"
    r += 1

    r2_employer = f"G{r}"
    net_year = f"G{r+1}"
    for name, formula, note in [
        ("в т.ч. только расход работодателя (взносы + травматизм, без НДФЛ):",
         f"={vzn}+{vzn_over}+{trav}", "Дополнительно к окладу"),
        ("Сумма «на карту» за год (оклад минус НДФЛ):",
         f"=E5*12-{ndfl_total}", "Что реально приходит сотруднику"),
    ]:
        ws.merge_cells(f"A{r}:F{r}")
        c = ws[f"A{r}"]
        c.value = name
        c.font = F_BODY_B
        c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        for col in "ABCDEF":
            ws[f"{col}{r}"].fill = FILL_GREY
            ws[f"{col}{r}"].border = BORDER
        ws[f"G{r}"] = formula
        ws[f"G{r}"].number_format = MONEY
        ws[f"G{r}"].font = F_BODY_B
        ws[f"G{r}"].fill = FILL_GREY
        ws[f"G{r}"].border = BORDER
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"H{r}"] = note
        ws[f"H{r}"].font = F_NOTE
        ws[f"H{r}"].fill = FILL_GREY
        ws[f"H{r}"].border = BORDER
        r += 1
    r += 1

    # ------------------------------------------------------------ РАЗДЕЛ 3
    section(r, "РАЗДЕЛ 3. ДОПЛАТА НАЛИЧНЫМИ ДО ЦЕЛЕВОЙ СУММЫ (расчёт от жёлтой ячейки E6)")
    r += 1
    ws.merge_cells(f"A{r}:{LAST}{r}")
    c = ws[f"A{r}"]
    c.value = ("Логика: сотрудник должен получать на руки не меньше целевой суммы (E6). "
               "Наличными доплачиваем разницу между целью и тем, что реально приходит на карту после НДФЛ. "
               "В первые месяцы НДФЛ 30%, поэтому доплата больше; после 183 дней — меньше.")
    c.font = F_NOTE
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[r].height = 30
    r += 1

    header(r, [
        ("A", "Мес."), ("B", "Налоговый статус"), ("C", "Что это значит"),
        ("D", "Ставка\nНДФЛ"), ("E", "Оклад, ₽"), ("F", "НДФЛ, ₽"),
        ("G", "На карту, ₽"), ("H", "Доплата наличными, ₽"),
    ])
    r += 1
    month_first = r
    for m in range(1, 13):
        ws[f"A{r}"] = m
        ws[f"A{r}"].font = F_BODY
        ws[f"A{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"B{r}"] = f'=IF(A{r}<=E10,"нерезидент (30%)","резидент (13%)")'
        ws[f"B{r}"].font = F_BODY
        ws[f"B{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"C{r}"] = f'=IF(A{r}<=E10,"НДФЛ 30% — доплата максимальная","НДФЛ 13% — доплата меньше")'
        ws[f"C{r}"].font = F_BODY
        ws[f"C{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"D{r}"] = f"=IF(A{r}<=E10,E8,E9)"
        ws[f"D{r}"].number_format = PCT
        ws[f"D{r}"].font = F_BODY
        ws[f"D{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"E{r}"] = "=$E$5"
        ws[f"E{r}"].number_format = MONEY
        ws[f"E{r}"].font = F_BODY
        ws[f"E{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"F{r}"] = f"=IF(A{r}<=E10,E{r}*E8,{ndfl_res}/(12-E10))"
        ws[f"F{r}"].number_format = MONEY
        ws[f"F{r}"].font = F_BODY
        ws[f"F{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"G{r}"] = f"=E{r}-F{r}"
        ws[f"G{r}"].number_format = MONEY
        ws[f"G{r}"].font = F_BODY
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"H{r}"] = f"=MAX(0,$E$6-G{r})"
        ws[f"H{r}"].number_format = MONEY
        ws[f"H{r}"].font = F_BODY_B
        ws[f"H{r}"].alignment = Alignment(horizontal="right", vertical="center")
        for col in COLS:
            ws[f"{col}{r}"].border = BORDER
        ws.row_dimensions[r].height = 18
        r += 1
    month_last = r - 1

    ws.merge_cells(f"A{r}:G{r}")
    c = ws[f"A{r}"]
    c.value = "ИТОГО РАЗДЕЛ 3 (наличные за год):"
    c.font = F_TOT
    c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    for col in "ABCDEFG":
        ws[f"{col}{r}"].fill = FILL_SEC
        ws[f"{col}{r}"].border = BORDER
    ws[f"H{r}"] = f"=SUM(H{month_first}:H{month_last})"
    ws[f"H{r}"].number_format = MONEY
    ws[f"H{r}"].font = F_TOT
    ws[f"H{r}"].fill = FILL_SEC
    ws[f"H{r}"].border = BORDER
    ws[f"H{r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[r].height = 24
    r3_total = f"H{r}"
    r += 1

    for name, formula, note in [
        ("Средняя доплата наличными в месяц:", f"={r3_total}/12", "Для планирования выдачи"),
        ("Всего сотрудник получает на руки за год (карта + наличные):", f"={net_year}+{r3_total}",
         "Должно равняться цели E6 × 12"),
    ]:
        ws.merge_cells(f"A{r}:G{r}")
        c = ws[f"A{r}"]
        c.value = name
        c.font = F_BODY_B
        c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        for col in "ABCDEFG":
            ws[f"{col}{r}"].fill = FILL_GREY
            ws[f"{col}{r}"].border = BORDER
        ws[f"H{r}"] = formula
        ws[f"H{r}"].number_format = MONEY
        ws[f"H{r}"].font = F_BODY_B
        ws[f"H{r}"].fill = FILL_GREY
        ws[f"H{r}"].border = BORDER
        ws[f"H{r}"].alignment = Alignment(horizontal="right", vertical="center")
        r += 1
    total_in_hand = f"H{r-1}"
    r += 1

    if cfg["resident_default"]:
        ws.merge_cells(f"A{r}:{LAST}{r}")
        c = ws[f"A{r}"]
        c.value = ("Во втором году сотрудник, как правило, уже налоговый резидент: в ячейке E10 стоит 0, "
                   "поэтому НДФЛ — 13% с первого месяца и доплата наличными ровная. "
                   "Если он провёл вне РФ больше полугода, поставьте 6.")
        c.font = F_NOTE
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[r].height = 28
        r += 1

    group(r, "СПРАВОЧНО. Если доплату оформить официально (премией), а не наличными — во что это обойдётся")
    r += 1
    ref_first = r
    for name, formula, note in [
        ("Нужно начислить официально (чтобы после НДФЛ осталась та же сумма)",
         f"={r3_total}/(1-E16)", "Оклад + премия = гросс"),
        ("в т.ч. НДФЛ с этой доплаты", f"=G{ref_first}-{r3_total}", "Удерживается из начисленной суммы"),
        ("в т.ч. страховые взносы 30% на эту доплату", f"=G{ref_first}*E11", "Расход работодателя"),
        ("Итого дополнительный расход сверх «наличного» варианта",
         f"=G{ref_first+1}+G{ref_first+2}", "Разница между «в белую» и наличными"),
    ]:
        ws.merge_cells(f"A{r}:F{r}")
        c = ws[f"A{r}"]
        c.value = name
        c.font = F_BODY
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        for col in "ABCDEF":
            ws[f"{col}{r}"].border = BORDER
            ws[f"{col}{r}"].fill = FILL_HDR
        ws[f"G{r}"] = formula
        ws[f"G{r}"].number_format = MONEY
        ws[f"G{r}"].font = F_BODY_B
        ws[f"G{r}"].fill = FILL_HDR
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"G{r}"].border = BORDER
        ws[f"H{r}"] = note
        ws[f"H{r}"].font = F_NOTE
        ws[f"H{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws[f"H{r}"].border = BORDER
        ws.row_dimensions[r].height = 22
        r += 1
    r += 1

    # ------------------------------------------------------------ РАЗДЕЛ 5
    section(r, "РАЗДЕЛ 4. СВОДНЫЙ ИТОГ ЗА ГОД")
    r += 1
    header(r, [
        ("A", "№"), ("B", "Раздел"), ("C", "Что входит"),
        ("D", ""), ("E", ""), ("F", ""),
        ("G", "Сумма за год, ₽"), ("H", "Комментарий"),
    ])
    ws.merge_cells(f"C{r}:F{r}")
    r += 1
    sum_first = r
    for num, name, what, formula, note in [
        ("1", "Раздел 1. Миграция", cfg["sum1_desc"], f"={r1_total}",
         "Единовременно + продления в течение года"),
        ("2", "Раздел 2. Налоги и взносы", "НДФЛ 30%/13%, взносы 30%, травматизм 0,2%",
         f"={r2_total}", "НДФЛ удерживается из оклада, взносы платит работодатель"),
        ("3", "Раздел 3. Наличные", "Доплата до целевой суммы на руки",
         f"={r3_total}", "Выплачивается вне расчётного листа"),
    ]:
        ws[f"A{r}"] = num
        ws[f"A{r}"].font = F_BODY
        ws[f"A{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"B{r}"] = name
        ws[f"B{r}"].font = F_BODY_B
        ws[f"B{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.merge_cells(f"C{r}:F{r}")
        ws[f"C{r}"] = what
        ws[f"C{r}"].font = F_BODY
        ws[f"C{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws[f"G{r}"] = formula
        ws[f"G{r}"].number_format = MONEY
        ws[f"G{r}"].font = F_BODY_B
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"H{r}"] = note
        ws[f"H{r}"].font = F_NOTE
        ws[f"H{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        for col in COLS:
            ws[f"{col}{r}"].border = BORDER
        ws.row_dimensions[r].height = 26
        r += 1
    sum_last = r - 1

    ws.merge_cells(f"A{r}:F{r}")
    c = ws[f"A{r}"]
    c.value = "ВСЕГО ПО ТРЁМ РАЗДЕЛАМ ЗА ГОД:"
    c.font = F_GRAND
    c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    for col in "ABCDEF":
        ws[f"{col}{r}"].fill = FILL_RED
        ws[f"{col}{r}"].border = BORDER
    ws[f"G{r}"] = f"=SUM(G{sum_first}:G{sum_last})"
    ws[f"G{r}"].number_format = MONEY
    ws[f"G{r}"].font = F_GRAND
    ws[f"G{r}"].fill = FILL_RED
    ws[f"G{r}"].border = BORDER
    ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"H{r}"].fill = FILL_RED
    ws[f"H{r}"].border = BORDER
    ws.row_dimensions[r].height = 28
    r += 2

    group(r, "ДОПОЛНИТЕЛЬНЫЕ КОНТРОЛЬНЫЕ ПОКАЗАТЕЛИ")
    r += 1
    for name, formula, note in [
        ("Оклад за год (начислено)", "=E5*12", "База для НДФЛ и взносов"),
        ("НДФЛ за год (удержан из оклада)", f"={ndfl_total}", "Не является доп. расходом работодателя"),
        ("Страховые взносы + травматизм за год", f"={r2_employer}", "Расход работодателя сверх оклада"),
        ("Миграционные расходы за год", f"={r1_total}", "Раздел 1"),
        ("Наличные доплаты за год", f"={r3_total}", "Раздел 3"),
        ("РЕАЛЬНЫЙ РАСХОД РАБОТОДАТЕЛЯ ЗА ГОД",
         f"=E5*12+{r2_employer}+{r1_total}+{r3_total}",
         "Оклад + взносы + миграция + наличные. НДФЛ не прибавляем — он внутри оклада"),
        ("Стоимость сотрудника в месяц (в среднем)",
         f"=(E5*12+{r2_employer}+{r1_total}+{r3_total})/12", "Для планирования бюджета"),
        ("Сотрудник получает на руки за год", f"={total_in_hand}", "Карта + наличные"),
        ("Сотрудник получает на руки в месяц (в среднем)", f"={total_in_hand}/12",
         "Должно совпадать с целью E6"),
    ]:
        is_key = name.startswith("РЕАЛЬНЫЙ")
        ws.merge_cells(f"A{r}:F{r}")
        c = ws[f"A{r}"]
        c.value = name
        c.font = F_BODY_B if is_key else F_BODY
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        for col in "ABCDEF":
            ws[f"{col}{r}"].border = BORDER
            ws[f"{col}{r}"].fill = FILL_TOTAL if is_key else FILL_HDR
        ws[f"G{r}"] = formula
        ws[f"G{r}"].number_format = MONEY
        ws[f"G{r}"].font = Font(name="Calibri", size=11, bold=True) if is_key else F_BODY_B
        ws[f"G{r}"].fill = FILL_TOTAL if is_key else FILL_HDR
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"G{r}"].border = BORDER
        ws[f"H{r}"] = note
        ws[f"H{r}"].font = F_NOTE
        ws[f"H{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws[f"H{r}"].border = BORDER
        ws[f"H{r}"].fill = FILL_TOTAL if is_key else FILL_HDR
        ws.row_dimensions[r].height = 22
        r += 1

    r += 1
    ws.merge_cells(f"A{r}:{LAST}{r}")
    c = ws[f"A{r}"]
    c.value = cfg["footer"]
    c.font = F_NOTE
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[r].height = 32

    r += 2

    # ------------------------------------- ОТДЕЛЬНЫЙ БЛОК: УСЛУГИ ПВС (вне итогов)
    ws.merge_cells(f"A{r}:{LAST}{r}")
    c = ws[f"A{r}"]
    c.value = "ОТДЕЛЬНЫЙ РАСЧЁТ — ВЫШЕ ИТОГОВ, В НИХ НЕ ВХОДИТ"
    c.font = Font(name="Calibri", size=11, bold=True, color="7F6000")
    c.fill = PatternFill("solid", fgColor="FFE699")
    c.alignment = Alignment(horizontal="center", vertical="center")
    for col in COLS:
        ws[f"{col}{r}"].fill = PatternFill("solid", fgColor="FFE699")
    ws.row_dimensions[r].height = 24
    r += 1

    section(r, "РАЗДЕЛ 5. УСЛУГИ ФГУП «ПВС» МВД РОССИИ — ПОДАЧА ДОКУМЕНТОВ "
               "(Красного Текстильщика, СПб)")
    r += 1
    ws.merge_cells(f"A{r}:{LAST}{r}")
    c = ws[f"A{r}"]
    c.value = ("Только услуги подачи: подготовка, проверка и передача документов в МВД. Консультации не включены. "
               "Это не госпошлины: ПВС — подведомственное МВД предприятие, его услуги необязательны. "
               "Блок стоит после всех итогов и ни в один из них не включён — считайте его отдельно. "
               "Цены 4.2, 4.10, 9.2, 9.5 — из договора № 4825-МУ/47 (прил. № 1), остальные — минимальная граница "
               "вилки с pvsmvd.ru; подставьте счёт по факту.")
    c.font = F_NOTE
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[r].height = 44
    r += 1

    header(r, [
        ("A", "№"), ("B", "Пункт прайса"), ("C", "Услуга ФГУП «ПВС»"),
        ("D", "Когда нужна"), ("E", "Цена, ₽"), ("F", "Кол-во"),
        ("G", "Итого, ₽"), ("H", "Источник цены / комментарий"),
    ])
    r += 1

    pvs_first = r
    n_pvs = 0
    for item, name, price, when, note, qty in cfg["pvs_items"]:
        n_pvs += 1
        ws[f"A{r}"] = n_pvs
        ws[f"A{r}"].font = F_BODY
        ws[f"A{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"B{r}"] = item
        ws[f"B{r}"].font = F_BODY
        ws[f"B{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"C{r}"] = name
        ws[f"C{r}"].font = F_BODY
        ws[f"C{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws[f"D{r}"] = when
        ws[f"D{r}"].font = F_BODY
        ws[f"D{r}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws[f"E{r}"] = price
        ws[f"E{r}"].number_format = MONEY
        ws[f"E{r}"].font = F_INPUT
        ws[f"E{r}"].fill = FILL_IN
        ws[f"E{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"F{r}"] = qty
        ws[f"F{r}"].number_format = '0'
        ws[f"F{r}"].font = F_BODY
        ws[f"F{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"G{r}"] = f"=E{r}*F{r}"
        ws[f"G{r}"].number_format = MONEY
        ws[f"G{r}"].font = F_BODY_B
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"H{r}"] = note
        ws[f"H{r}"].font = F_NOTE
        ws[f"H{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        for col in COLS:
            ws[f"{col}{r}"].border = BORDER
        ws.row_dimensions[r].height = fit_height((name, 44), (note, 58), (when, 22))
        r += 1
    pvs_last = r - 1

    ws.merge_cells(f"A{r}:F{r}")
    c = ws[f"A{r}"]
    c.value = "ИТОГО ПО УСЛУГАМ ПВС ЗА ГОД (отдельная сумма):"
    c.font = F_TOT
    c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    for col in "ABCDEF":
        ws[f"{col}{r}"].fill = FILL_SEC
        ws[f"{col}{r}"].border = BORDER
    ws[f"G{r}"] = f"=SUM(G{pvs_first}:G{pvs_last})"
    ws[f"G{r}"].number_format = MONEY
    ws[f"G{r}"].font = F_TOT
    ws[f"G{r}"].fill = FILL_SEC
    ws[f"G{r}"].border = BORDER
    ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws[f"H{r}"].fill = FILL_SEC
    ws[f"H{r}"].border = BORDER
    ws.row_dimensions[r].height = 24
    r4_total = f"G{r}"
    r += 1

    for name, formula, note, key, fmt in [
        ("Справочно: миграционные расходы без ПВС (раздел 1)",
         f"={r1_total}", "Только пошлины, сборы и рыночные услуги", False, MONEY),
        ("Справочно: миграция + ПВС, если заказывать подачу через ПВС",
         f"={r1_total}+{r4_total}", "Сумма двух независимых блоков", True, MONEY),
        ("Наценка ПВС к миграционным расходам, %",
         f"=IF({r1_total}=0,0,{r4_total}/{r1_total})", "Доля услуг ПВС в миграционном бюджете", False, PCT),
    ]:
        ws.merge_cells(f"A{r}:F{r}")
        c = ws[f"A{r}"]
        c.value = name
        c.font = F_BODY_B if key else F_BODY
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        for col in "ABCDEF":
            ws[f"{col}{r}"].border = BORDER
            ws[f"{col}{r}"].fill = FILL_TOTAL if key else FILL_HDR
        ws[f"G{r}"] = formula
        ws[f"G{r}"].number_format = fmt
        ws[f"G{r}"].font = F_BODY_B
        ws[f"G{r}"].fill = FILL_TOTAL if key else FILL_HDR
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"G{r}"].border = BORDER
        ws[f"H{r}"] = note
        ws[f"H{r}"].font = F_NOTE
        ws[f"H{r}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws[f"H{r}"].border = BORDER
        ws[f"H{r}"].fill = FILL_TOTAL if key else FILL_HDR
        ws.row_dimensions[r].height = 22
        r += 1
    r += 1


    ws.freeze_panes = "A5"
    ws.print_title_rows = "1:2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.4, bottom=0.4)


# ================================================================= пояснения
def build_notes(ws):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 110

    ws.merge_cells("B1:C1")
    c = ws["B1"]
    c.value = "ПОЯСНЕНИЯ, ДОПУЩЕНИЯ И ИСТОЧНИКИ"
    c.font = F_TITLE
    c.fill = FILL_TITLE
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    notes = [
        ("H", "1. Кто сотрудник и какой режим оформления"),
        ("T", "Гражданин Индии, не ВКС, привлекается в счёт квоты. Индия — визовая страна, поэтому оформляются "
              "разрешение на привлечение, приглашение, рабочая виза и разрешение на работу (РнР). "
              "Патент не оформляется — он для безвизовых стран."),
        ("T", "Квота означает: экзамен по русскому языку, истории и основам законодательства при получении РнР "
              "не требуется (ФЗ от 31.07.2025 № 329-ФЗ). В расчёте строка экзамена оставлена с нулём для контроля."),
        ("T", "Порядок платежей первого года: пошлина за разрешение на привлечение (день 0) → через 30 дней "
              "приглашение и РнР одновременно → консульский сбор и виза → въезд → медосвидетельствование."),
        ("T", "Разрешение на привлечение, РнР и рабочая виза выдаются на 1 год и продлеваются ежегодно — "
              "это постоянные платежи, они учтены в этапе 4 первого года и в этапе 1 второго года."),

        ("H", "2. Второй год: что меняется"),
        ("T", "Сотрудник уже в РФ, поэтому не нужны: приглашение на въезд, консульский сбор и виза в Индии, "
              "авиабилет, апостиль и легализация документов, дактилоскопия, экзамен."),
        ("T", "Остаются: продление разрешения на привлечение (15 000 ₽), продление РнР (5 000 ₽), "
              "продление рабочей визы (6 000 ₽), медосвидетельствование, ДМС."),
        ("T", "Медосвидетельствование во втором году: если сотрудник выезжал из РФ и вернулся — 30 дней со дня "
              "въезда; плюс обязательная периодичность (раз в год). Если не выезжал — оставьте только периодичность."),

        ("H", "3. НДФЛ"),
        ("T", "До 183 календарных дней в течение 12 следующих подряд месяцев — нерезидент, ставка 30% "
              "(п. 3 ст. 224 НК РФ). После — резидент, прогрессивная шкала от 13% (п. 1 ст. 224 НК РФ)."),
        ("T", "Во втором году сотрудник, как правило, уже резидент весь год. Чтобы это учесть, в ячейке E10 стоит "
              "0 — тогда НДФЛ считается по 13% с первого месяца."),

        ("H", "4. Страховые взносы"),
        ("T", "С 2023 года временно пребывающие иностранцы (кроме ВКС) застрахованы по ОПС, ОМС и ВНиМ. "
              "Взносы — по единому тарифу 30% в пределах базы и 15,1% сверх (ст. 425 НК РФ)."),
        ("T", "Предельная база на 2026 год — 2 979 000 ₽ (постановление Правительства РФ от 31.10.2025 № 1705). "
              "При окладе 33 000 ₽/мес. база 396 000 ₽, лимит не достигается."),
        ("T", "Взносы на травматизм (ФЗ № 125-ФЗ) начисляются на выплаты любым иностранцам по трудовому договору, "
              "0,2–8,5% по классу профессионального риска. В расчёте — 0,2% (1 класс, офис)."),

        ("H", "5. Миграционные платежи"),
        ("T", "С 26.07.2026 действуют новые размеры госпошлин (ФЗ от 26.06.2026 № 190-ФЗ): разрешение на "
              "привлечение — 15 000 ₽, приглашение на въезд — 8 000 ₽, разрешение на работу — 5 000 ₽, "
              "продление РнР — 5 000 ₽, продление визы для многократного пересечения границы — 6 000 ₽."),
        ("T", "Консульский сбор за обыкновенную рабочую однократную визу — 100 USD при сроке 4–20 рабочих дней, "
              "400 USD при срочном оформлении за 3 дня (ПП РФ от 11.11.2010 № 889, п. 7 подп. 1 в ред. от 02.10.2026)."),
        ("T", "Медицинское освидетельствование, ДМС, переводы, авиабилет — рыночные оценки, а не тарифы. "
              "Они выделены жёлтым: подставьте свои фактические суммы."),
        ("T", "С 01.09.2026 медосвидетельствование проходится в течение 30 календарных дней со дня въезда "
              "(ФЗ от 10.06.2026 № 162-ФЗ, ранее было 90 дней). Уклонение — ст. 18.11.1 КоАП РФ."),

        ("H", "6. Услуги ФГУП «ПВС» МВД России (раздел 5 — отдельный расчёт вне итогов)"),
        ("T", "ФГУП «Паспортно-визовый сервис» МВД России — подведомственное МВД предприятие. С 23.06.2024 "
              "(ФЗ от 25.12.2023 № 648) оно готовит документы и принимает их для передачи в МВД по принципу "
              "«одного окна». Услуги платные и не заменяют госпошлины."),
        ("T", "Адреса в Санкт-Петербурге (филиал по СПб и ЛО, тел. 8-812-703-68-78): "
              "ул. Красного Текстильщика, д. 15, лит. А — основной филиал; "
              "д. 10-12, лит. Д (3 этаж), лит. В, лит. О, лит. Э — отделы приёма."),
        ("T", "Точные тарифы филиала взяты из Приложения № 1 к договору № 4825-МУ/47 от 26.01.2026: "
              "4.2 и 4.10 (миграционный учёт для ЮЛ) — по 2 600 ₽; 4.5 и 4.13 (изменение сведений) — по 2 600 ₽; "
              "9.2 и 9.5 (уведомление о трудовом договоре) — по 1 200 ₽."),
        ("T", "Позиций по РНП, РнР, приглашению и визе в приложении к договору нет — в договор включён только "
              "миграционный учёт и уведомления. Для них в таблице стоит минимальная граница официальной вилки "
              "с pvsmvd.ru: РНП 1 000–7 000 ₽, РнР 1 000–7 600 ₽, проверка готового 1 000–7 600 ₽, "
              "приглашение 1 000–5 900 ₽, виза 1 000–6 000 ₽."),
        ("T", "Если ПВС выставляет верхнюю границу вилки, стоимость услуг вырастет в 5–7 раз. Уточните фактические "
              "цены в филиале и подставьте в жёлтые ячейки колонки E раздела 5 — итог пересчитается."),
        ("T", "Консультации (пункты 8.1, 17.3 и подобные) в расчёт не включены — только услуги подачи: "
              "подготовка, проверка и передача документов."),
        ("T", "Раздел 5 стоит после всех итогов и ни в один из них не входит: это необязательные расходы. "
              "Считайте его отдельно; для сравнения в блоке есть строка «миграция + ПВС»."),

        ("H", "7. Доплата наличными — важные оговорки"),
        ("T", "Выплата зарплаты «в конверте» нарушает ст. 136 ТК РФ (письменное извещение о составных частях "
              "зарплаты) и создаёт риски по ст. 199.1 УК РФ, ст. 122 НК РФ и ст. 5.27 КоАП РФ."),
        ("T", "Наличные вне расчётного листа не облагаются НДФЛ и взносами только потому, что о них не известно "
              "налоговому органу. При проверке доначислят налог, взносы, пени и штрафы."),
        ("T", "Справочный блок в разделе 3 показывает, сколько стоил бы «белый» вариант: начислить премию так, "
              "чтобы после НДФЛ сотрудник получил ту же сумму. Разница — цена риска."),

        ("H", "8. Как пользоваться таблицей"),
        ("T", "Каждый лист самостоятелен: «Год 1 — оформление» и «Год 2 — продление» считаются независимо, "
              "у каждого свой блок исходных данных."),
        ("T", "Меняются только жёлтые ячейки: блок «Исходные данные» (E5–E16), суммы в разделе 1 и в разделе 5 (ПВС). "
              "Всё остальное — формулы."),
        ("T", "E5 — официальный оклад; E6 — сумма, до которой доплачиваем наличными; "
              "E10 — число месяцев по ставке 30% (для второго года 0)."),

        ("H", "9. Источники"),
        ("L", "https://www.nalog.gov.ru/rn28/news/activities_fts/16614940/"),
        ("T", "ФНС: предельная база 2 979 000 ₽ и тарифы взносов 2026 года"),
        ("L", "https://22.xn--b1aew.xn--p1ai/news/item/93281528/"),
        ("T", "МВД: новые госпошлины в сфере миграции с 26.07.2026 (ФЗ № 190-ФЗ)"),
        ("L", "https://mmc23.ru/news/s-27-iyulya-2026-g-novye-razmery-gosudarstvennyh-poshlin/"),
        ("T", "Многофункциональный миграционный центр: полный перечень пошлин"),
        ("L", "https://base.garant.ru/12180332/"),
        ("T", "ПП РФ № 889: ставки консульских сборов (визы — п. 7)"),
        ("L", "https://its.1c.ru/db/content/socsec23/src/090000_%d1%82_%d0%b2%d0%b7%d0%bd%d0%be%d1%81%d1%8b_%d0%b8%d0%bd%d0%be%d1%81%d1%82%d1%80%d0%b0%d0%bd%d1%86%d1%8b.htm"),
        ("T", "1С: страховые взносы с выплат иностранцам (кто застрахован, тарифы)"),
        ("L", "https://git41.rostrud.gov.ru/news/1565607.html"),
        ("T", "Роструд: МРОТ с 01.01.2026 — 27 093 ₽"),
        ("L", "https://www.cbr.ru/currency_base/dynamics/"),
        ("T", "ЦБ РФ: официальный курс USD (на 28.11.2026 — 82,2732 ₽)"),
        ("L", "https://mmc23.ru/news/federalnyj-zakon-ot-31-07-2025-n-329-fz-o-vnesenii-izmenenij-v-stati-15-1-i-18-federalnogo-zakona-o-pravovom-polozhenii-inostrannyh-grazhdan-v-rossijskoj-federaczii/"),
        ("T", "ФЗ № 329-ФЗ: квотные работники освобождены от экзамена"),
        ("L", "https://epp.genproc.gov.ru/ru/proc_24/activity/legal-education/explain/e8595270/"),
        ("T", "ФЗ № 162-ФЗ: медосвидетельствование в течение 30 дней со дня въезда"),
        ("L", "https://pvsmvd.ru/services"),
        ("T", "ФГУП «ПВС» МВД России: официальный перечень услуг и цены (разделы 4, 5, 6, 8, 9, 17 прайса)"),
        ("L", "https://pvsmvd.ru/branches/78"),
        ("T", "Филиал по Санкт-Петербургу и Ленинградской области: адреса на ул. Красного Текстильщика"),
    ]

    r = 3
    for kind, text in notes:
        if kind == "H":
            ws.merge_cells(f"B{r}:C{r}")
            c = ws[f"B{r}"]
            c.value = text
            c.font = F_SEC
            c.fill = FILL_SEC
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws.row_dimensions[r].height = 22
            r += 1
        elif kind == "T":
            ws.merge_cells(f"B{r}:C{r}")
            c = ws[f"B{r}"]
            c.value = text
            c.font = F_BODY
            c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
            ws.row_dimensions[r].height = max(16, 15 * (len(text) // 105 + 1))
            r += 1
        elif kind == "L":
            c = ws[f"C{r}"]
            c.value = text
            c.font = Font(name="Calibri", size=9, color="0563C1", underline="single")
            c.hyperlink = text
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            r += 1

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def main():
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Год 1 — оформление"
    build_sheet(ws1, year_cfg(1))

    ws2 = wb.create_sheet("Год 2 — продление")
    build_sheet(ws2, year_cfg(2))

    ws3 = wb.create_sheet("Пояснения")
    build_notes(ws3)

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.calcMode = "auto"

    out = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       "Расчёт_иностранный_сотрудник_Индия_2026.xlsx")
    wb.save(out)
    print("saved:", out)


if __name__ == "__main__":
    main()
