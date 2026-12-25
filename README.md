# P6 Color WBS

[Русский](#русский) | [English](#english)

![P6 Color WBS — 15-level WBS color palette](wbs-palette.svg)

---

## Русский

**P6 Color WBS** (`P6_color_WBS_.xlam`) — это надстройка для Microsoft Excel (VBA), предназначенная для быстрого визуального оформления таблиц графиков, выгруженных или скопированных из **Oracle Primavera P6**.

Макрос автоматически распознаёт иерархию WBS (ИСР), раскрашивает строки по уровням вложенности, создаёт сворачиваемую группировку строк, добавляет границы таблицы и закрепляет шапку.

### Возможности

- **Автоматическое определение уровней WBS** — распознаёт строки WBS по пустому столбцу `B` и вычисляет уровень вложенности по количеству ведущих пробелов в столбце `A` (шаг — 2 пробела на уровень). Работы (строки с заполненным столбцом `B`) автоматически относятся на уровень ниже родительской WBS.
- **Цветовая раскраска до 15 уровней WBS** — применяет сдержанную цветовую палитру с контрастным белым шрифтом для верхних уровней (1–2) и мягкими пастельными оттенками с чёрным шрифтом для вложенных уровней (3–15). Строки работ (Activities) остаются без заливки.
- **Группировка строк (структура Excel)** — настраивает стандартную сворачиваемую группировку (`OutlineLevel`) до 8 уровней (максимум Excel), позволяя быстро сворачивать и разворачивать график по уровням ИСР.
- **Оформление таблицы** — рисует тонкие границы по всей используемой области листа и закрепляет первую строку (заголовок).
- **Чистота данных** — временные служебные столбцы (`WBS Level` и `WBS Color Level`) автоматически удаляются после завершения работы макроса.
- **Высокая скорость работы** — на время выполнения отключаются перерисовка экрана, события и автоматический пересчёт формул.

### Цветовая палитра по уровням WBS

В макросе заложены два варианта палитры: основная (`arrcol2` — используется по умолчанию при однострочной шапке) и чуть более светлая (`arrcol1` — если заголовок объединён в 2 строки). Строка заголовка и строки работ остаются без заливки (`xlNone`).

| Уровень | Оттенок | Шрифт | Основная (`arrcol2`) | 2-строчная шапка (`arrcol1`) |
| :---: | :--- | :---: | :--- | :--- |
| **1** | Тёмный серо-синий | Белый | `#5F6C7A` — `RGB(95, 108, 122)` | `#6C7A89` — `RGB(108, 122, 137)` |
| **2** | Серо-голубой | Белый | `#708494` — `RGB(112, 132, 148)` | `#7A91A3` — `RGB(122, 145, 163)` |
| **3** | Светло-голубой | Чёрный | `#D6E0E8` — `RGB(214, 224, 232)` | `#D9E3EB` — `RGB(217, 227, 235)` |
| **4** | Бледно-голубой | Чёрный | `#DFE7ED` — `RGB(223, 231, 237)` | `#E2E9EF` — `RGB(226, 233, 239)` |
| **5** | Очень светлый голубой | Чёрный | `#E8EDF2` — `RGB(232, 237, 242)` | `#EAEFF3` — `RGB(234, 239, 243)` |
| **6** | Светлый мятно-зелёный | Чёрный | `#DAE5DE` — `RGB(218, 229, 222)` | `#DDE8E2` — `RGB(221, 232, 226)` |
| **7** | Бледно-зелёный | Чёрный | `#E4EBE4` — `RGB(228, 235, 228)` | `#E6EDE6` — `RGB(230, 237, 230)` |
| **8** | Очень светлый зелёный | Чёрный | `#ECF0EA` — `RGB(236, 240, 234)` | `#EEF2EB` — `RGB(238, 242, 235)` |
| **9** | Светлый тёплый бежевый | Чёрный | `#F0E8E0` — `RGB(240, 232, 224)` | `#F2EAE3` — `RGB(242, 234, 227)` |
| **10** | Кремово-бежевый | Чёрный | `#F4ECE6` — `RGB(244, 236, 230)` | `#F5EEE9` — `RGB(245, 238, 233)` |
| **11** | Светло-лавандовый | Чёрный | `#ECE6EE` — `RGB(236, 230, 238)` | `#EEE8EF` — `RGB(238, 232, 239)` |
| **12** | Бледно-сиреневый | Чёрный | `#F1EDF3` — `RGB(241, 237, 243)` | `#F3EFF5` — `RGB(243, 239, 245)` |
| **13** | Светло-серый | Чёрный | `#EFEFEF` — `RGB(239, 239, 239)` | `#F1F1F1` — `RGB(241, 241, 241)` |
| **14** | Очень светлый серый | Чёрный | `#F4F4F4` — `RGB(244, 244, 244)` | `#F6F6F6` — `RGB(246, 246, 246)` |
| **15** | Почти белый | Чёрный | `#F8F8F8` — `RGB(248, 248, 248)` | `#FAFAFA` — `RGB(250, 250, 250)` |

### Требования к структуре выгрузки из Primavera P6

Для корректной работы макроса активный лист Excel должен иметь стандартную структуру выгрузки/копирования из P6:
1. **Строка 1** — заголовки столбцов.
2. **Столбец A** — идентификатор/наименование с ведущими пробелами у строк WBS (по 2 пробела на каждый уровень вложенности).
3. **Столбец B** — пустой для строк WBS и заполненный для строк работ (Activities).

### Установка и использование

1. Скачайте файл [`P6_color_WBS_.xlam`](P6_color_WBS_.xlam).
2. Подключите надстройку в Excel:
   - Откройте **Файл → Параметры → Надстройки** (`File → Options → Add-ins`).
   - Внизу выберите **Надстройки Excel** (`Excel Add-ins`) и нажмите **Перейти...** (`Go...`).
   - Нажмите **Обзор...** (`Browse...`), выберите `P6_color_WBS_.xlam` и поставьте галочку рядом с надстройкой.
3. Откройте лист с выгрузкой из Primavera P6.
4. Запустите макрос **`P6_Color_WBS`**:
   - Нажмите `Alt + F8`, введите `P6_Color_WBS` и нажмите **Выполнить** (`Run`), **или**
   - Вынесите макрос `P6_Color_WBS` на **Панель быстрого доступа** (Quick Access Toolbar) для запуска в один клик.

### Лицензия

Проект распространяется под лицензией [GNU General Public License v3.0](LICENSE).

---

## English

**P6 Color WBS** (`P6_color_WBS_.xlam`) is a Microsoft Excel VBA Add-in designed to automatically format and structure project schedules exported or copied from **Oracle Primavera P6**.

The macro detects the WBS hierarchy, applies level-based color coding, builds collapsible Excel row outlines, adds clean table borders, and freezes the header row.

### Features

- **Automatic WBS Hierarchy Detection** — identifies WBS summary rows where column `B` is empty and determines the nesting level from the number of leading spaces in column `A` (2 spaces per level). Activity rows (non-empty column `B`) are automatically placed one level below their parent WBS.
- **Color Coding for up to 15 WBS Levels** — applies a clean 15-level color palette with white text on top levels (1–2) and soft pastel fills with black text on deeper levels (3–15). Activity rows remain uncolored.
- **Collapsible Row Grouping (Outline)** — sets native Excel row outline levels (`OutlineLevel`) up to 8 levels (Excel's maximum), allowing you to collapse and expand the schedule by WBS level.
- **Table Formatting** — applies thin continuous borders to the entire used range and freezes the top header row.
- **Automatic Cleanup** — removes temporary helper columns (`WBS Level` and `WBS Color Level`) once formatting and grouping are complete.
- **Fast Execution** — temporarily disables screen updating, events, and automatic calculation while processing, restoring them cleanly on exit.

### WBS Color Palette by Level

The macro includes two closely related palettes: the primary palette (`arrcol2`, used by default for a single-row header) and a slightly lighter variant (`arrcol1`, used when the header spans 2 merged rows). Both the header row and activity rows have no fill (`xlNone`).

| Level | Tone | Font | Primary (`arrcol2`) | 2-Row Header (`arrcol1`) |
| :---: | :--- | :---: | :--- | :--- |
| **1** | Dark slate blue-grey | White | `#5F6C7A` — `RGB(95, 108, 122)` | `#6C7A89` — `RGB(108, 122, 137)` |
| **2** | Slate blue | White | `#708494` — `RGB(112, 132, 148)` | `#7A91A3` — `RGB(122, 145, 163)` |
| **3** | Light ice blue | Black | `#D6E0E8` — `RGB(214, 224, 232)` | `#D9E3EB` — `RGB(217, 227, 235)` |
| **4** | Pale blue | Black | `#DFE7ED` — `RGB(223, 231, 237)` | `#E2E9EF` — `RGB(226, 233, 239)` |
| **5** | Very light blue | Black | `#E8EDF2` — `RGB(232, 237, 242)` | `#EAEFF3` — `RGB(234, 239, 243)` |
| **6** | Soft mint green | Black | `#DAE5DE` — `RGB(218, 229, 222)` | `#DDE8E2` — `RGB(221, 232, 226)` |
| **7** | Pale sage green | Black | `#E4EBE4` — `RGB(228, 235, 228)` | `#E6EDE6` — `RGB(230, 237, 230)` |
| **8** | Very light green | Black | `#ECF0EA` — `RGB(236, 240, 234)` | `#EEF2EB` — `RGB(238, 242, 235)` |
| **9** | Warm sand beige | Black | `#F0E8E0` — `RGB(240, 232, 224)` | `#F2EAE3` — `RGB(242, 234, 227)` |
| **10** | Cream beige | Black | `#F4ECE6` — `RGB(244, 236, 230)` | `#F5EEE9` — `RGB(245, 238, 233)` |
| **11** | Soft lavender | Black | `#ECE6EE` — `RGB(236, 230, 238)` | `#EEE8EF` — `RGB(238, 232, 239)` |
| **12** | Pale lilac | Black | `#F1EDF3` — `RGB(241, 237, 243)` | `#F3EFF5` — `RGB(243, 239, 245)` |
| **13** | Light grey | Black | `#EFEFEF` — `RGB(239, 239, 239)` | `#F1F1F1` — `RGB(241, 241, 241)` |
| **14** | Very light grey | Black | `#F4F4F4` — `RGB(244, 244, 244)` | `#F6F6F6` — `RGB(246, 246, 246)` |
| **15** | Near white | Black | `#F8F8F8` — `RGB(248, 248, 248)` | `#FAFAFA` — `RGB(250, 250, 250)` |

### Expected P6 Export Format

Make sure the active worksheet follows the standard Primavera P6 export/copy layout:
1. **Row 1** — column headers.
2. **Column A** — Activity/WBS ID or name with leading spaces for WBS rows (2 spaces per nesting level).
3. **Column B** — blank for WBS rows and populated for activity rows.

### Installation & Usage

1. Download [`P6_color_WBS_.xlam`](P6_color_WBS_.xlam).
2. Install the add-in in Microsoft Excel:
   - Go to **File → Options → Add-ins**.
   - At the bottom, select **Excel Add-ins** and click **Go...**.
   - Click **Browse...**, select `P6_color_WBS_.xlam`, and ensure it is checked.
3. Open your worksheet containing the Primavera P6 export.
4. Run the **`P6_Color_WBS`** macro:
   - Press `Alt + F8`, type `P6_Color_WBS`, and click **Run**, **or**
   - Add the `P6_Color_WBS` macro to the **Quick Access Toolbar** for one-click access.

### License

This project is licensed under the [GNU General Public License v3.0](LICENSE).
