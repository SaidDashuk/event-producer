"""Build a new event workbook from UTF-8 JSON. Requires openpyxl 3.1+."""
import argparse
import json
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName

HEAD = {
    "Тайминг": "Код блока|Дата|Начало|Дата окончания|Окончание|Длительность|Площадка / зона|Блок|Содержание|Участники|Ответственный|Команды звук / свет / экран|Реквизит|Статус|Примечание|Контроль|Старт|Финиш",
    "Монтажный лист": "Код|Этап|Начало|Окончание|Длительность|Зона|Работа|Подрядчик|Ответственный|Оборудование|Условия доступа|Зависимость|Статус|Примечание",
    "Концепция": "Раздел|Описание|Статус согласования|Комментарий",
    "ЦА": "Код сегмента|Сегмент|Потребности|Мотивация|Ожидаемое количество|Особенности участия|Требования доступности|Каналы приглашения|Ценность мероприятия|Примечание",
    "Команда организаторов": "Код|ФИО|Роль|Направление ответственности|Телефон|Почта|Зона решений|Заместитель|Задач всего|Готово|Просрочено|Ближайший срок|Примечание",
    "Список участников и их данные": "Код|ФИО|Категория|Организация|Должность|Телефон|Почта|Регистрация|Подтверждение|Аккредитация|Пропуск|Посещение|Трансфер|Размещение|Питание|Особые потребности|Дата рождения|Тип документа|Серия|Номер|Кем выдан|Дата выдачи|Примечание|Контроль",
    "Инвентарь и реквизит": "Код|Наименование|Назначение|Количество|Единица|Владелец|Место хранения|Ответственный|Доставка|Выдача|Возврат|Состояние|Примечание|Контроль",
    "Закупка": "Код сметы|Предмет|Количество|Поставщик|Ссылка|Заказать до|Получить до|Ответственный|Статус|План|Факт|Оплачено|Контроль",
    "Аренда": "Код сметы|Предмет|Количество|Арендодатель|Контакты|Получение|Возврат|Условия|Комплектность|Ответственный|Статус|Стоимость|Залог|Контроль",
    "Риски": "Код|Риск|Причина|Вероятность 1–5|Влияние 1–5|Балл|Уровень|Профилактика|Признак наступления|План действий|Ответственный|Срок проверки|Статус|Примечание",
    "Артисты и спикеры": "Код участника|Имя / коллектив|Роль|Тема / номер|Длительность|Контакт представителя|Подтверждение|Репетиция|Технический райдер|Бытовой райдер|Материалы|Ответственный|Код сметы|Гонорар факт|Статус|Контроль",
    "Сайт": "Раздел|Ключевой тезис|Текст / материал|Необходимая функция|Ссылка на исходник|Ответственный|Срок|Статус подготовки|Статус публикации|Примечание",
    "Подготовка": "Код задачи|Этап|Задача|Результат|Ответственный|Приоритет|Начало|Дедлайн|Зависимость|Статус|Ссылка|Примечание|Контроль",
    "Дизайн-концепция": "Блок / носитель|Визуальная идея / назначение|Палитра|Шрифты|Изображения / референсы|Правила оформления|Размер / формат|Материал|Ответственный|Срок|Статус|Ссылка на макет|Примечание",
    "Смета": "Код|Категория|Статья|Поставщик|Единица|План: кол-во|План: цена|План: сумма|Факт: кол-во|Факт: цена|Факт: сумма|Отклонение|Оплачено|Остаток к оплате|Срок оплаты|Ответственный|Документ|Возвратный залог|Залог возвращён|Контроль|Прогноз|Залог в обороте",
    "Оборудование": "Код|Система|Позиция|Характеристики|Количество|Источник|Связанный код|Зона|Ответственный|Время проверки|Готовность|Резервное решение|Примечание|Контроль",
    "Взять": "Кто привозит|Предмет|Связанный код|Количество|Откуда забрать|Куда доставить|К какому времени|Получатель|Собрано|Взято|Передано|Возвращено|Примечание",
    "Доходы": "Код|Источник|Количество|Цена|План|Поступило|Возвраты|Чистые поступления|Контроль",
    "Итоги": "Показатель|Цель|Факт|Источник|Вывод|Что изменить|Ответственный",
}
FIELDS = "Название мероприятия|Формат|Цель|Начало|Окончание|Площадка|Адрес|Руководитель|План гостей|Лимит бюджета|Папка|Документы|Старт карты|Валюта|Резерв|Часовой пояс|Вместимость".split("|")
LISTS = [
    "Статусы подготовки|Не начато|В работе|Ожидает|Готово|Не требуется",
    "Приоритеты|Низкий|Средний|Высокий|Критический",
    "Статусы общие|Не начато|В работе|Ожидает|Готово|Не требуется|Отменено",
    "Категории сметы|Площадка|Техника|Персонал|Артисты и спикеры|Дизайн и полиграфия|Логистика|Питание|Прочее",
    "Тип участника|Гость|Спикер|Артист|Ведущий|Команда|Подрядчик",
    "Источники оборудования|Площадка|Своё|Закупка|Аренда",
    "Системы оборудования|Звук|Свет|Видео|Питание|Связь|Интернет",
    "Этапы монтажа|Заезд|Разгрузка|Монтаж|Проверка|Репетиция|Демонтаж|Вывоз",
    "Единицы|шт.|компл.|усл.|день|час|м|м²|кг",
    "Ответ|Да|Нет",
    "Риски|Открыт|В работе|Закрыт",
    "Оценка|1|2|3|4|5",
]
VALID = {1: {"N":3}, 2: {"B":8,"M":3}, 6: {"C":5,"I":10,"L":10},
         7: {"E":9}, 8: {"I":3}, 9: {"K":3}, 10: {"DE":12,"M":11},
         11: {"G":10,"O":3}, 12: {"HI":3}, 13: {"F":2,"J":1},
         14: {"K":3}, 15: {"E":9,"S":10}, 16: {"B":7,"F":6,"K":10},
         17: {"IJKL":10}}
DATES = {1:"BD", 8:"FG", 10:"L", 12:"G", 13:"GH", 14:"J", 15:"O"}
STAMP = {2:"CD", 9:"FG", 11:"H", 16:"J", 17:"G"}
MONEY = {8:"JKL", 9:"LM", 11:"N", 15:"GHJKLMNRUV", 18:"DEFGH"}
NUM = '#,##0.00;[Red](#,##0.00);0.00'
BRIEF = "Повод|Цель|Задачи|Главная идея|Ключевое сообщение|Формат|Механики взаимодействия|Путь гостя|Ожидаемый результат|Критерии успеха|Ограничения|Итоговое согласование"
DESIGN = "Визуальная идея|Палитра|Шрифты|Фотостиль|Правила оформления|Сайт|Полиграфия|Навигация|Сцена|Экраны"
BASE = """Стратегия|Собрать бриф|Цель, ограничения и критерий успеха
Стратегия|Утвердить концепцию|Согласован путь гостя
Стратегия|Разобрать аудиторию|Сегменты, доступность и прогноз явки
Площадка|Проверить площадку или платформу|Ёмкость, доступ, окна работ и условия отмены
Финансы|Сверить смету|Лимит, резерв и сроки оплат
Команда|Назначить руководителей|Контакты, полномочия и замены
Программа|Свести тайминг|Переходы, паузы и команды
Программа|Подтвердить выступающих|Райдеры, материалы и замены
Гости|Протестировать регистрацию|Пройден путь до подтверждения
Гости|Согласовать приглашения|Текст, каналы и сроки напоминаний
Гости|Проверить сайт|Форма и контакты проверены
Оформление|Принять макеты|Версии и размеры согласованы
Снабжение|Проверить закупки|Назначены приёмка и доставка
Снабжение|Забронировать аренду после согласования|Условия выдачи и возврата
Техника|Сверить спецификацию|Комплекты, совместимость и резерв
Гости|Выстроить логистику|Маршруты, размещение и питание
Техника|Свести монтаж|Согласованы окна и зависимости
Техника|Прогнать программу|Протокол проверки и устранения ошибок
Контроль|Проверить планы замены|Назначены принимающие решения
Событие|Провести смену|Журнал изменений и фактическая явка
Закрытие|Сдать площадку|Акт и фото состояния
Закрытие|Вернуть имущество|Подтверждение возвратов и залогов
Закрытие|Сверить расчёты|Закрывающие документы и задолженность
Закрытие|Провести разбор|Итоги, обратная связь и улучшения"""


def defaults(i):
    if i in (3, 14):
        return [[x] for x in (BRIEF if i == 3 else DESIGN).split("|")]
    if i == 13:
        return [[f"T-{n:03}", *line.split("|"), None, None, None, None, None, "Не начато"]
                for n, line in enumerate(BASE.splitlines(), 1)]
    return []


def formulas(i, r, end, budget, tasks):
    def rng(c):
        return f"${c}$4:${c}${end}"

    def cost(c, key="A"):
        ref = f"'Смета'!${c}$4:${c}${budget}"
        ids = f"'Смета'!$A$4:$A${budget}"
        lookup = f"INDEX({ref},MATCH({key}@,{ids},0))"
        return f'IF(OR({key}@="",COUNTIF({ids},{key}@)<>1),"",IF(ISBLANK({lookup}),"",{lookup}))'

    f = {}
    checks = [(f'COUNTIF({rng("A")},A@)>1', 'Дубликат кода')]
    if i == 1:
        f.update(Q='IF(COUNT(B@,C@)=2,B@+C@,"")',
                 R='IF(COUNT(B@,E@)=2,IF(D@="",B@,D@)+E@,"")',
                 F='IF(COUNT(Q@:R@)=2,R@-Q@,"")')
        checks += [('COUNT(Q@:R@)<2','Уточнить время'), ('F@<=0','Ошибка времени'), ('G@=""','Нет зоны')]
        for c, label in [('G','Занята зона'),('K','Занят ответственный')]:
            checks.append((f'AND({c}@<>"",COUNTIFS({rng(c)},{c}@,{rng("Q")},"<"&R@,{rng("R")},">"&Q@,{rng("F")},">0")>1)', label))
    if i == 2:
        f['E'] = 'IF(COUNT(C@:D@)=2,D@-C@,"")'
        checks += [('COUNT(C@:D@)<2','Уточнить время'),('E@<=0','Ошибка времени')]
    if i == 5:
        who = f"'Подготовка'!$E$4:$E${tasks},B@,"
        status = f"'Подготовка'!$J$4:$J${tasks}"
        active = who + status + ',"<>Не требуется"'
        due = f"'Подготовка'!$H$4:$H${tasks}"
        open_tasks = active + ',' + status + ',"<>Готово"'
        f.update(I=f'IF(B@="","",COUNTIFS({active}))',
                 J=f'IF(B@="","",COUNTIFS({who}{status},"Готово"))',
                 K=f'IF(B@="","",COUNTIFS({open_tasks},{due},">0",{due},"<"&TODAY()))',
                 L=f'IF(B@="","",IF(COUNTIFS({open_tasks},{due},">="&TODAY()),_xlfn.MINIFS({due},{open_tasks},{due},">="&TODAY()),""))')
    if i in (8,9,11):
        key = "M" if i == 11 else "A"
        checks.append((f'AND({key}@<>"",COUNTIF(\'Смета\'!$A$4:$A${budget},{key}@)<>1)','Проверить код сметы'))
        for dst, src in {8:"JH KK LM",9:"LK MR",11:"NK"}[i].split():
            f[dst] = cost(src, key)
    if i == 10:
        f.update(F='IF(COUNT(D@:E@)=2,D@*E@,"")',
                 G='IF(F@="","",IF(F@<=5,"Низкий",IF(F@<=14,"Средний","Высокий")))')
    if i == 13:
        checks += [('J@="Не требуется"',''), ('AND(I@<>"",OR(I@=A@,COUNTIF('+rng("A")+',I@)<>1))','Проверить зависимость'),
                   ('AND(G@<>"",H@<>"",G@>H@)','Ошибка дат'),('J@="Готово"',''),
                   ('AND(H@<>"",H@<TODAY())','Просрочено'),('E@=""','Назначить'),('H@=""','Нет срока')]
    if i == 15:
        f.update(H='IF(COUNT(F@:G@)=2,F@*G@,"")', K='IF(COUNT(I@:J@)=2,I@*J@,"")',
                 L='IF(COUNT(H@,K@)=2,K@-H@,"")', N='IF(K@="","",MAX(0,K@-M@))',
                 U='IF(K@="",IF(H@="","",H@),K@)', V='IF(OR(R@="",S@="Да"),"",R@)')
        checks += [('AND(K@<>"",M@>K@)','Переплата'),('H@=""','Нет плана'),('K@=""','Нет факта')]
    if i == 16:
        for source in ['Закупка','Аренда','Своё']:
            target = 'Инвентарь и реквизит' if source == 'Своё' else source
            checks.append((f'AND(F@="{source}",OR(G@="",COUNTIF(\'{target}\'!A:A,G@)<>1))','Проверить источник'))
    if i == 18:
        f.update(E='IF(COUNT(C@:D@)=2,C@*D@,"")', H='IF(F@="","",F@-G@)')
    if i in (1,2,5,6,7,8,9,10,11,13,15,16,18):
        expr = '""'
        for test, message in reversed(checks):
            expr = f'IF({test},"{message}",{expr})'
        f[CONTROL[i]] = f'IF(A@="",IF(B@="","","Нет кода"),{expr})'
    return {k: "="+v.replace("@",str(r)) for k,v in f.items()}


CONTROL = {}
for index, name in enumerate(HEAD, 1):
    if index in (2,5,10):
        HEAD[name] += "|Контроль"
    labels = HEAD[name].split("|")
    if "Контроль" in labels:
        CONTROL[index] = col(labels.index("Контроль")+1)



def fill(color):
    return PatternFill("solid", fgColor=color)


def frame(s, labels, subtitle):
    s.sheet_view.showGridLines = False
    s.freeze_panes = "B4"
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.page_setup.orientation = "landscape"
    s.page_setup.fitToHeight = 0
    s.page_setup.fitToWidth = 1
    s.print_title_rows = "1:3"
    s.sheet_properties.tabColor = "087E80"
    for n, (title, color) in enumerate([(s.title,"173454"),(subtitle,"286477")],1):
        s.merge_cells(start_row=n, end_row=n, start_column=1, end_column=min(6,len(labels)))
        c = s.cell(n,1,title)
        c.fill = fill(color)
        c.font = Font(size=15 if n==1 else 10, bold=n==1, color="FFFFFF")
        c.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
        s.row_dimensions[n].height = 32
    for j, title in enumerate(labels,1):
        c = s.cell(3,j,title)
        c.font = Font(color="FFFFFF", bold=True)
        c.fill = fill("087E80")
        c.alignment = Alignment(wrap_text=True, vertical="center")
        s.column_dimensions[col(j)].width = max(17,min(39,len(title)+8))
    s.row_dimensions[3].height = 34


def put(cell, value, kind=""):
    if value is None or value == "":
        return
    if kind:
        value = {"date":date,"time":time,"stamp":datetime}[kind].fromisoformat(value)
        if getattr(value,"tzinfo",None):
            raise ValueError("Use local time and set Часовой пояс")
    cell.value = value
    if isinstance(value,str):
        cell.data_type = "s"


def overview(s, info, ends):
    if set(info)-set(FIELDS):
        raise ValueError(set(info)-set(FIELDS))
    frame(s, ["Паспорт","Значение","","Контроль","Значение","","Перейти"],
          "Голубые поля рассчитываются автоматически. Суммы расходов вносите в смету. Резерв вводите долей.")
    for j,w in enumerate([27,40,4,32,20,4,38],1):
        s.column_dimensions[col(j)].width = w
    for r, key in enumerate(FIELDS,4):
        s.cell(r,1,key)
        c = s.cell(r,2)
        put(c,info.get(key),"stamp" if r in (7,8) else "date" if r==16 else "")
        if r==18:
            c.number_format="0%"
    for r, name in enumerate(HEAD,4):
        c = s.cell(r,7,name)
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{name}'!A1")
        c.style = "Hyperlink"
    def ref(i,letter):
        return f"'{list(HEAD)[i-1]}'!${letter}$4:${letter}${ends[i]}"
    a,h,j = [ref(13,c) for c in "AHJ"]
    active = f'{a},"<>",{j},"<>Не требуется"'
    pending = active + f',{j},"<>Готово"'
    metrics = [
        ("Готовность",f'IFERROR(COUNTIFS({a},"<>",{j},"Готово")/COUNTIFS({active}),0)'),
        ("Просрочено",f'COUNTIFS({pending},{h},">0",{h},"<"&TODAY())'),
        ("План расходов","SUM(Смета!H:H)"),
        ("Факт расходов","SUM(Смета!K:K)"),
        ("К оплате по факту","SUM(Смета!N:N)"),
        ("Без факта",f'COUNTA({ref(15,"A")})-COUNT({ref(15,"K")})'),
        ("Подтверждено",'COUNTIF(\'Список участников и их данные\'!I:I,"Да")'),
        ("Высокие риски",'COUNTIFS(Риски!G:G,"Высокий",Риски!M:M,"<>Закрыт")'),
        ("Ближайший срок",f'IF(COUNTIFS({pending},{h},">="&TODAY()),_xlfn.MINIFS({h},{pending},{h},">="&TODAY()),"")'),
        ("Прогноз без резерва","SUM(Смета!U:U)"),
        ("Прогноз с резервом",'IF(B18="","",E13*(1+B18))'),
        ("Запас лимита",'IF(COUNT(B13,E14)=2,B13-E14,"")'),
        ("Залоги к возврату","SUM(Смета!V:V)"),
        ("Оплачено","SUM(Смета!M:M)"),
        ("План доходов","SUM(Доходы!E:E)"),
        ("Чистые поступления","SUM(Доходы!H:H)"),
        ("Денежный поток","E19-E17-E16"),
        ("Прогноз на гостя",'IF(B12>0,E13/B12,"")'),
        ("Свободных мест",'IF(B20="","",B20-E10)'),
        ("Задачи без срока",f'COUNTIFS({pending},{h},"")'),
        ("Расходы без прогноза",f'COUNTA({ref(15,"A")})-COUNT({ref(15,"U")})'),
        ("Риски без оценки",f'COUNTA({ref(10,"A")})-COUNT({ref(10,"F")})'),
    ]
    for r,(label,formula) in enumerate(metrics,4):
        s.cell(r,4,label)
        for sheet in ("Смета","Доходы","Риски"):
            formula=formula.replace(sheet+"!", "'"+sheet+"'!")
        c=s.cell(r,5,"="+formula)
        c.number_format = {4:"0%",12:"dd.mm.yyyy"}.get(r,"0" if r in (5,9,10,11,22,23,24,25) else NUM)
        for k in "ABDEG":
            x=s[f"{k}{r}"]
            x.fill=fill("D8EEFA" if k=="E" else "EFF5F8" if r%2==0 else "FAFCFD")
            x.alignment=Alignment(vertical="center",wrap_text=True)
        s.row_dimensions[r].height=35
    for n in [5,11,15,22,23,24,25]:
        s.conditional_formatting.add(f"E{n}",FormulaRule(formula=[f'AND(ISNUMBER(E{n}),E{n}'+('<0)' if n in (15,22) else '>0)')],fill=fill("FFDAD1")))


def build(data,path):
    if set(data)-set(HEAD)-{"Обзор"}:
        raise ValueError(set(data)-set(HEAD)-{"Обзор"})
    wb=Workbook()
    wb.active.title="Обзор"
    lists=wb.create_sheet("Справочники")
    lists.sheet_state="hidden"
    for j,line in enumerate(LISTS,1):
        values=line.split("|")
        for r,v in enumerate(values,1):
            lists.cell(r,j,int(v) if v.isdigit() else v)
        wb.defined_names.add(DefinedName(f"choices_{j}",attr_text=f"'Справочники'!${col(j)}$2:${col(j)}${len(values)}"))
    ends={i:max(1003 if i==6 else 303,len(data.get(name,[]))+23) for i,name in enumerate(HEAD,1)}
    overview(wb.active,data.get("Обзор",{}),ends)
    for i,(name,line) in enumerate(HEAD.items(),1):
        s=wb.create_sheet(name)
        labels=line.split("|")
        end=ends[i]
        frame(s,labels,{6:"Доступ ограничен. Используйте коды гостей и только необходимые данные.",
                        13:"Задачи и сроки меняйте здесь. Справа 90 дней от даты в обзоре.",
                        15:"Оплачено без залога. Укажите только внесённые залоги. Факт имеет приоритет в прогнозе.",
                        1:"При переходе через полночь задайте дату окончания. Зону и ответственного пишите единообразно."
                        }.get(i,"Голубые ячейки содержат формулы. Для возврата нажмите название раздела."))
        s["A1"].hyperlink=Hyperlink(ref="A1",location="'Обзор'!A1")
        s.auto_filter.ref=f"A3:{col(len(labels))}{end}"
        for letters,n in VALID.get(i,{}).items():
            dv=DataValidation(type="list",formula1=f"choices_{n}",allow_blank=True,showErrorMessage=True)
            s.add_data_validation(dv)
            for letter in letters:
                dv.add(f"{letter}4:{letter}{end}")
        if i==13:
            s.freeze_panes="D4"
            s.column_dimensions["C"].width=42
            s.column_dimensions["D"].width=42
            for j in range(14,104):
                c=s.cell(3,j,"=IF('Обзор'!B16=\"\",TODAY(),'Обзор'!B16)" if j==14 else f"={col(j-1)}3+1")
                c.number_format="dd.mm"
                c.alignment=Alignment(textRotation=90)
                s.column_dimensions[col(j)].width=4
            s.row_dimensions[3].height=44
            s.conditional_formatting.add(f"N4:CY{end}",FormulaRule(
                formula=['AND(ISNUMBER($G4),ISNUMBER($H4),N$3>=$G4,N$3<=$H4,$J4<>"Не требуется")'],fill=fill("36B7A6")))
        if i==1:
            for k in "QR":
                s.column_dimensions[k].hidden=True
        if i in CONTROL:
            k=CONTROL[i]
            s.conditional_formatting.add(f"{k}4:{k}{end}",FormulaRule(formula=[f'{k}4<>""'],fill=fill("FFDAD1")))
        rows=data.get(name,defaults(i))
        for r in range(4,end+1):
            raw=rows[r-4] if r-4<len(rows) else []
            if isinstance(raw,dict):
                if set(raw)-set(labels):
                    raise ValueError((name,r,set(raw)-set(labels)))
                raw=[raw.get(k) for k in labels]
            if not isinstance(raw,list) or len(raw)>len(labels):
                raise ValueError((name,r))
            calc=formulas(i,r,end,ends[15],ends[13])
            if raw:
                s.row_dimensions[r].height=46
            for j in range(1,len(labels)+1):
                k=col(j)
                v=raw[j-1] if j<=len(raw) else None
                c=s.cell(r,j)
                kind="date" if k in DATES.get(i,"") else "stamp" if k in STAMP.get(i,"") else "time" if i==1 and k in "CE" else ""
                if k in calc:
                    if v is not None and v!="":
                        raise ValueError((name,c.coordinate,"formula"))
                    c.value=calc[k]
                    c.fill=fill("E0F2FC")
                else:
                    put(c,v,kind)
                    if r%2==0:
                        c.fill=fill("F0F6F8")
                if k in MONEY.get(i,""):
                    c.number_format=NUM
                if (i,k) in [(1,"F"),(2,"E")]:
                    c.number_format="[h]:mm"
                if (i,k)==(5,"L"):
                    c.number_format="dd.mm.yyyy"
                if raw:
                    c.alignment=Alignment(vertical="center",wrap_text=True)
    with path.open("xb") as stream:
        wb.save(stream)


if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("output",type=Path,nargs="?")
    parser.add_argument("--input",type=Path)
    parser.add_argument("--schema",action="store_true")
    args=parser.parse_args()
    if args.schema:
        print("Обзор", "|".join(FIELDS))
        for i,(name,line) in enumerate(HEAD.items(),1):
            calc=formulas(i,4,303,303,303)
            print(name, "|".join(v for j,v in enumerate(line.split("|"),1) if col(j) not in calc))
    elif args.output:
        build(json.loads(args.input.read_text(encoding="utf-8-sig")) if args.input else {},args.output)
    else:
        parser.error("Specify output.xlsx or --schema")

