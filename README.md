# Macro_Zona_Otvetstvennosty

VBA-макрос для Excel. Раскладывает выгрузку тикетов по листам гугл-таблицы «Зоны ответственности».

Макрос создаёт в файле выгрузки 8 листов (версия из `macros/MH_Zony_Otvetstvennosti.txt` — 10 листов). Названия листов и столбцы такие же, как в гугл-таблице, поэтому строки можно копировать туда как есть.

Файл макроса: [`ZonaOtvetstvennosti.bas`](ZonaOtvetstvennosti.bas).

## Установка

### Вариант 1. Один раз, для всех будущих выгрузок (рекомендуется)

1. Откройте Excel и нажмите `Alt+F11`, откроется редактор VBA.
2. Если в списке проектов слева нет `PERSONAL.XLSB`, создайте его:
   1. Закройте редактор.
   2. Выберите «Вид → Макросы → Запись макроса», в поле «Сохранить в» укажите «Личная книга макросов».
   3. Нажмите «ОК», затем «Остановить запись».
3. В редакторе VBA выделите `VBAProject (PERSONAL.XLSB)`.
4. Выберите «File → Import File…» и укажите `ZonaOtvetstvennosti.bas`.
5. Сохраните (`Ctrl+S`) и закройте редактор.

### Вариант 2. Разово, в конкретный файл

Откройте выгрузку, нажмите `Alt+F11`, выберите «File → Import File…» и укажите `ZonaOtvetstvennosti.bas`.

## Запуск

1. Откройте файл выгрузки, например `51279294749_20261111131020.xlsx`.
2. Нажмите `Alt+F8`, выберите `RazlozhitPoListam` и нажмите «Выполнить».
3. Через 10–30 секунд появится сводка: сколько тикетов попало на каждый лист.
4. На каждом листе выделите строки начиная со 2-й и скопируйте их. В гугл-таблице встаньте в ячейку `A2` соответствующего листа и вставьте **только значения** через `Ctrl+Shift+V`.

Повторный запуск пересоздаёт листы заново. Лист выгрузки `Report` макрос не изменяет.

## Перед первой вставкой в Google (один раз)

1. На каждом листе гугл-таблицы выделите столбец «Комментарий тикета» и выберите «Формат → Числа → Обычный текст». Иначе Google превращает комментарии из одних цифр в числа: у номеров телефонов пропадает ведущий ноль, а у чисел длиннее 15 цифр — последние цифры.
2. Вставляйте данные через `Ctrl+Shift+V`, а не `Ctrl+V`. Тогда формат столбцов в Google сохранится.
3. На листе «Operations B | BT M» в ячейке `A1` должно быть «Тип тикета».

Даты макрос выводит в формате `ГГГГ-ММ-ДД чч:мм:сс`. Google распознаёт его как дату при любых региональных настройках. Если нужен вид `ДД.ММ.ГГГГ`, задайте его для столбцов с датами в Google: «Формат → Числа → Пользовательские дата и время».

## Как считается время

- Момент выгрузки берётся из имени файла: `..._ГГГГММДДччммсс.xlsx`. Если в имени нет даты, берётся самая поздняя `Processing date` в выгрузке.
- «Время обработки (Часы)» — сколько полных часов прошло от `Processing date` до момента выгрузки, то есть сколько тикет висит в текущем статусе.
- «Критический 72ч+» — «Да», если тикет висит 72 часа и больше.
- Строки на листах отсортированы так, что дольше всего висящие тикеты стоят сверху.

## Сопоставление столбцов

| Гугл-таблица | Выгрузка |
|---|---|
| Тип тикета | `Ticket type` |
| Департамент | `Department` |
| ГЕО | `Country` |
| Реферал | `Referal` |
| TICKET ID | `Ticket ID` |
| USER ID | `User ID` |
| Внешний статус | `External Status` |
| Внутренний статус | `Status` |
| Дата создания (MSK) | `Date created` |
| Во внешем статусе с (МСК) | `Processing date` |
| Время обработки (Часы) | рассчитывается |
| Критический 72ч+ | рассчитывается |
| Статус обработки, Комментарий | пустые, заполняются вручную |
| Комментарий тикета | `Internal comment` |

## Правила отбора

Списки статусов и стран сравниваются без учёта регистра и без учёта хвоста `(M)`. Например, `Received (M)` (тип BT M) и `Received` (тип SMP M) считаются одним статусом.

**Статусы для всех гео:** Received, Approved, Create new transaction, Received (Fraud), Credited to another account, Revision needed.

**Статусы только для активных регионов:** Higher quality and resolution file, Not Received, Request a statement for deposit, Refund details needed, Request deposit screenshot, Returned to sender’s account, File does not match ticket.

**Активные регионы:** Afghanistan, Azerbaijan, Bolivia, Canada, Guatemala, Honduras, Iran, Jamaica, Kyrgyzstan, Nicaragua, Panama, Taiwan.

Листы перечислены в том же порядке, что и в гугл-таблице.

| Лист | Тип | Департамент | Статусы | Гео | Порог |
|---|---|---|---|---|---|
| **Operations B \| BT M** | BT M | MENA 1x | внешний: для всех гео + для активных регионов; без 300 тикетов, ушедших на T&A | см. статусы | 100+ ч |
| **T&A** | BT M | MENA 1x | 300 тикетов `Received (M)` с листа Operations B \| BT M, которые дольше всех висят в статусе (если меньше 300 — все) | см. статусы | 100+ ч |
| **T&A(Комментарий)** | любой | любой | внешний `In progress` / `In progress (M)` и в `Internal comment` есть «waiting for TA» или «waiting for T&A» | любые | нет |
| **OP (Комментарий)** | любой | любой | внешний `In progress` / `In progress (M)` и в `Internal comment` есть «waiting for OP» (если есть и метка T&A — тикет уходит на T&A(Комментарий)) | любые | нет |
| **Operations B \| PSP** | PSP | MENA 1x | внутренний: Customer provided additional info, New | Azerbaijan, Turkey, Kyrgyzstan, Somalia, Iran | 24+ ч |
| **Operations B \| SMP M** | SMP M | MENA 1x | внешний: для всех гео | любые | 24+ ч |
| **Operations A \| API** | API | MENA 1x | внутренний: In progress, Revising a pending request, Customer provided additional info, New, Awaiting response from PS | Algeria, Egypt, Morocco, Turkey | 24+ ч |
| **Operations B \| API** (группа 1) | API | MENA 1x | внутренний: In progress, Awaiting response from PS | Bahrain, Jordan, Iraq, Oman, Saudi Arabia, Tunisia | 24+ ч |
| **Operations B \| API** (группа 2) | API | MENA 1x | внутренний: Revising a pending request, Customer provided additional info, New, Awaiting response from PS (без In progress) | Azerbaijan, Somalia, Kyrgyzstan, Iran | 24+ ч |
| **QC \| Mena Leads 1x** | API, BT M, SMP M | Mena Leads 1x | внешний: для всех гео + для активных регионов | см. статусы | нет |
| **SMP без агента** | SMP, SMP M | любой | любой внешний (`SMP_NO_AGENT_STATUSES` пустой); Agent не SendMePay, в т.ч. пустой | любые | нет |

Тикеты, попавшие на лист **T&A(Комментарий)**, на другие листы не попадают. Тикет с пометкой «waiting for TA» в другом статусе считается обычным и распределяется по общим правилам. Реферал на всех листах любой.

**Тикеты BT M и SMP M — только депозиты.** Тикет типа BT M или SMP M попадает на листы только с темой (`Topic`) `Unsuccessful deposit` или `Deposit error`, в любом департаменте. Выводы этих типов (`I didn't receive my withdrawal`, `Error while withdrawing funds`) не попадают ни на один лист. Настройки: `DEPOSIT_ONLY_TYPES` и `DEPOSIT_TOPICS`.

Количество тикетов для T&A (300) и их статус задаются в настройках: `TA_TOP_COUNT` и `TA_TOP_STATUS`.

## Как поменять правила

Все пороги, списки статусов и стран собраны в блоке `НАСТРОЙКИ` в начале модуля. Элементы списков разделяются точкой с запятой. Например, чтобы поменять порог для листа BT M:

```vb
Private Const HOURS_BTM As Double = 100
```

Русский текст в коде записан кодами `\uXXXX` (функция `U`), поэтому модуль импортируется правильно при любых языковых настройках Windows.

## Папка `macros/`

Актуальные рабочие версии макросов в том виде, в каком они используются в Excel (UTF-8, вставляются в модуль как текст):

- `MH_Zony_Otvetstvennosti.txt` — раскладка выгрузки по листам гугл-таблицы (точка входа `MH_Zony_Otvetstvennosti`).
- `Monitoring_Nagruzka.txt` — Monitoring_Нагрузка (точка входа `Monitoring_Нагрузка`).

24.11.2026: API Turkey перенесена в Team B в обоих макросах. В MH — группа 2 листа Operations B | API (все статусы, кроме In progress); в мониторинге — API Team B без ограничений Referal/Agent, статусы как у Azerbaijan.

24.11.2026: в API Team B мониторинга добавлены Iraq, Tunisia (только Awaiting response from PS / In progress, как Bahrain) и Kyrgyzstan, Iran (все статусы, кроме In progress) — по тем же правилам, что в MH; Referal/Agent не ограничены.

25.11.2026: MH — новые правила Operations A | API: страны из списка мониторинга (по Country, иначе по валюте), кроме стран Team B; MENA 1x, 24+ ч, 5 статусов; исключены пары страна-реферал (зона L1), кроме дополнительных списков (Sudan/South Sudan/Afghanistan/Egypt: New/CPAI/Revising; Egypt/Algeria/Morocco/Mauritania: In progress). Настройки: API_A_GEO, API_A_EXCL_PAIRS, API_A_EXTRA, CURRENCY_GEO.

15.12.2026: в `macros/MH_Zony_Otvetstvennosti.txt` залита версия от коллег (MH-0021, release 11). Новое: листы «OP (Комментарий)» и «SMP без агента» (тикеты с листа OP убираются с остальных листов; SMP без агента не попадают на Operations B | SMP M), метка «waiting for T&A» для T&A(Комментарий), Paraguay убран из активных гео и команды A, в Operations A | API добавлен Awaiting response from PS для Egypt/Algeria/Morocco с любым рефералом и колонки Тема/Агент/Субагент, на листе T&A кнопки копирования «Все» и блоками по 100 строк. В выгрузке теперь обязательны столбцы `Agent` и `Subagent`. `ZonaOtvetstvennosti.bas` не обновлялся.
