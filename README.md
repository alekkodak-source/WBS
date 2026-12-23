# P6 Color WBS

[Русский](#русский) | [English](#english)

---

## Русский

**P6 Color WBS** (`P6_color_WBS_.xlam`) — это надстройка для Microsoft Excel (VBA), предназначенная для быстрого визуального оформления таблиц графиков, выгруженных или скопированных из **Oracle Primavera P6**.

Макрос автоматически распознаёт иерархию WBS (ИСР), раскрашивает строки по уровням вложенности, создаёт сворачиваемую группировку строк, добавляет границы таблицы и закрепляет шапку.

### Возможности

- **Автоматическое определение уровней WBS** — распознаёт строки WBS по пустому столбцу `B` и вычисляет уровень вложенности по количеству ведущих пробелов в столбце `A` (шаг — 2 пробела на уровень). Работы (строки с заполненным столбцом `B`) автоматически относятся на уровень ниже родительской WBS.
- **Цветовая раскраска до 15 уровней WBS** — применяет сдержанную цветовую палитру с контрастным белым шрифтом для верхних уровней (1–2) и мягкими пастельными оттенками с чёрным шрифтом для вложенных уровней (3–15).
- **Группировка строк (структура Excel)** — настраивает стандартную сворачиваемую группировку (`OutlineLevel`) до 8 уровней (максимум Excel), позволяя быстро сворачивать и разворачивать график по уровням ИСР.
- **Оформление таблицы** — рисует тонкие границы по всей используемой области листа и закрепляет первую строку (заголовок).
- **Чистота данных** — временные служебные столбцы (`WBS Level` и `WBS Color Level`) автоматически удаляются после завершения работы макроса.
- **Высокая скорость работы** — на время выполнения отключаются перерисовка экрана, события и автоматический пересчёт формул.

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
- **Color Coding for up to 15 WBS Levels** — applies a clean 15-level color palette with white text on top levels (1–2) and soft pastel fills with black text on deeper levels (3–15).
- **Collapsible Row Grouping (Outline)** — sets native Excel row outline levels (`OutlineLevel`) up to 8 levels (Excel's maximum), allowing you to collapse and expand the schedule by WBS level.
- **Table Formatting** — applies thin continuous borders to the entire used range and freezes the top header row.
- **Automatic Cleanup** — removes temporary helper columns (`WBS Level` and `WBS Color Level`) once formatting and grouping are complete.
- **Fast Execution** — temporarily disables screen updating, events, and automatic calculation while processing, restoring them cleanly on exit.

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
