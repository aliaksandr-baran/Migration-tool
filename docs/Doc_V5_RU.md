# Инструмент миграции HTM → PDIX — Техническая документация, версия 5

**Версия:** 5.0  
**Платформа:** Microsoft Excel / VBA (Windows)  
**Дата:** 2026-05-30  
**Ветка:** `feature/v5-full-migration`

> Русская версия. Английский оригинал: [`Doc_V5_EN.md`](Doc_V5_EN.md) · Словацкая версия: [`Doc_V5_SK.md`](Doc_V5_SK.md)

---

## Содержание

1. [Обзор проекта](#1-обзор-проекта)
2. [Системные требования](#2-системные-требования)
3. [Архитектура и варианты сборки](#3-архитектура-и-варианты-сборки)
4. [Конвейер обработки](#4-конвейер-обработки)
5. [Определение типа элемента](#5-определение-типа-элемента)
6. [Наследование свойств](#6-наследование-свойств)
7. [Система координат](#7-система-координат)
8. [Модель вращения](#8-модель-вращения)
9. [Конвертация элементов](#9-конвертация-элементов)
10. [Реестр символов и именование](#10-реестр-символов-и-именование)
11. [Выходной формат](#11-выходной-формат)
12. [Листы отчёта](#12-листы-отчёта)
13. [Конфигурация](#13-конфигурация)
14. [Справочник констант](#14-справочник-констант)
15. [Известные ограничения](#15-известные-ограничения)

---

## 1. Обзор проекта

**Инструмент миграции HTM → PDIX** — это макрос VBA, работающий внутри `Experion.xlsm`,
который автоматизирует конвертацию операторских экранов **Honeywell Experion DCS** в формат
дисплеев **PI Vision**.

| Атрибут          | Значение                                                |
|------------------|---------------------------------------------------------|
| Входной формат   | Honeywell HTM (кодировка CP1250)                        |
| Выходной формат  | PI Vision `.pdix` (UTF-8 JSON)                          |
| Аудит-вывод      | `_Report.xlsx` с 4 листами отслеживания                 |
| Платформа        | Microsoft Excel + VBA (Windows)                        |
| Версия           | 5.0 — рекурсивная миграция «только листья» + group-and-rotate |

### Что изменилось по сравнению с V4

V4.3 рисовала каждый элемент (и контейнеры, и листья) и использовала плоскую модель
накопления. V5.0 вносит три фундаментальных улучшения:

1. **Рисование только листьев** — контейнеры никогда не рисуются; только листовые узлы
   (без DIV-потомков) создают символы PDIX. Это устраняет дублирующиеся контуры от
   родительских контейнеров.
2. **Group-and-rotate** — вращение обрабатывается путём оборачивания символов поддерева в
   PDIX-символ `group`, несущий угол вращения. Точно повторяет модель legacy ProcessBook SDK.
3. **Полное покрытие статических типов** — polygon, roundrect, wedge и statictext (с
   правильным именем типа и полями) теперь поддерживаются.

---

## 2. Системные требования

| Требование       | Детали                                                         |
|------------------|----------------------------------------------------------------|
| Microsoft Excel  | 2016 или новее (32/64-бит), макросы включены                  |
| ОС               | Windows (требуется MSHTML COM)                                |
| COM-объекты      | `ADODB.Stream`, `Scripting.Dictionary`, `htmlfile` (MSHTML)   |
| Книга-хост       | `Experion.xlsm` с листами: Inputs, Screens, Styles, HDX       |

---

## 3. Архитектура и варианты сборки

### Исходники vs. варианты сборки

Логика V5 существует один раз и поставляется в двух взаимозаменяемых упаковках **одних и
тех же 91 процедур**. Обе генерируются из одних исходников в `src/` и ведут себя идентично —
выберите одну для импорта.

| Слой             | Расположение                                 | Файлы | Назначение                       |
|------------------|----------------------------------------------|-------|----------------------------------|
| **Исходники**    | `src/MigrationTool_V5_FULL.bas` + `modConfig.bas` + `modInit_V4.bas` | 3 | Канонический движок V5 + компаньоны |
| **Combined**     | `src/combined/MigrationToolV5_AllInOne.bas`  | 1     | Слияние в 1 модуль — один *File → Import* |
| **Modular**      | `src/modular/*.bas`                          | 11    | Один модуль на задачу — для документирования/правок |

> ⚠️ Импортируйте **только одну** сборку. Combined и modular определяют одинаковые имена
> процедур; загрузка обеих сразу вызовет коллизию имён.

### Модульная сборка (11 модулей)

```
Experion.xlsm
├── modV5Globals     — общее Public-состояние + константы (все g_* и Const)
├── modV5Main        — RunMigration + конвейер из 13 шагов
├── modV5FileIO      — чтение HTM (CP1250) + запись PDIX (UTF-8)
├── modV5Dom         — PreParseBehaviors, MSHTML load, scale ratio
├── modV5Traversal   — TraverseNode, MergeProperties, EmitGroup
├── modV5Convert     — все конвертеры листьев ConvertXxxToSymbol
├── modV5Pdix        — построитель оболочки BuildPdix
├── modV5Report      — листы TreeView / Mapping / Errors / Summary
├── modV5Helpers     — приведение типов, JSON escape, цвета / HDX / CSS
├── modConfig        — загрузка конфигурации
└── modInit_V4       — выходная папка + создание книги Report
```

В модульной сборке состояние модуля повышено с `Private` до `Public` в `modV5Globals`, а
каждая процедура движка стала `Public`, чтобы вызовы работали между модулями. Сборка combined
оставляет состояние `Private`, так как всё в одном модуле.

### Поток данных

```
 Файл HTM (CP1250)
        │
        ▼
 ReadHtmFile()              ← ADODB.Stream, charset "Windows-1250"
        │
        ├──► PreParseBehaviors()    извлекает id→тип из BEHAVIOR: токенов
        │                           (до того, как MSHTML их удалит)
        ▼
 LoadHtmlDom()              ← CreateObject("htmlfile")
        ▼
 ParseScreenDom()           ← читает ширину, высоту, background-color холста
 CalculateScaleRatio()      ← scale = min(PIV_MAX_WIDTH/htmW, PIV_MAX_HEIGHT/htmH)
        ▼
 TraverseFromPage()         ← запускает рекурсию от id="Page"
        │
  TraverseNode()            ← Function As Collection (возвращает имена символов)
        ├─ КОНТЕЙНЕР (есть DIV-потомки)
        │    рекурсия в потомков со сбросом вращения в 0
        │    если у узла ненулевое вращение → EmitGroup(names, angle)
        └─ ЛИСТ (нет DIV-потомков)
             ConvertLeaf()  ← диспетчеризация по типу элемента
        ▼
 WritePdixFile()            ← BuildPdix() + WriteUtf8()
 Flush*Sheet() x4           ← массовая запись буферов отслеживания в Report
```

---

## 4. Конвейер обработки

`RunMigration()` выполняет **13 шагов**:

| Шаг  | Процедура                  | Описание                                                    |
|------|----------------------------|-------------------------------------------------------------|
| 0    | `InitGlobal`               | Сохранение настроек Excel; запуск таймера                  |
| 0b   | `LoadConfig`               | Чтение листов Inputs / Screens / Styles / HDX              |
| 1    | `PromptForHtmFile`         | Диалог открытия файла с фильтром `*.htm`                   |
| 2    | `InitScreen`               | Создание папки `Output_Migration_ГГГГ-ММ-ДД\`             |
| 3    | `ReadHtmFile`              | Чтение HTM как CP1250 через ADODB.Stream (запасной: FSO)   |
| 4    | `PreParseBehaviors`        | Линейное сканирование `BEHAVIOR:` → `g_dictBehaviors`      |
| 5    | `LoadHtmlDom`              | Построение MSHTML DOM                                       |
| 6    | `ParseScreenDom` + `CalculateScaleRatio` | Размеры холста + единый масштаб              |
| 7    | Выделение буферов          | `ReDim g_arrSymbols(8191)` и т.д.                         |
| 8    | `TraverseFromPage`         | Рекурсивный обход DOM + конвертация                        |
| 9    | `WritePdixFile`            | Сборка PDIX JSON; запись UTF-8                            |
| 10   | `Flush*Sheet` ×4           | Массовая запись буферов в книгу Report                     |
| 11   | Освобождение DOM           | `Set objDoc = Nothing`                                      |
| 12   | `FinalizeReport`           | `SaveAs` Report.xlsx; закрытие                            |
| 13   | `CleanupGlobal`            | Восстановление настроек Excel; итоговый `MsgBox`          |

---

## 5. Определение типа элемента

`DetectElementType()` использует **4-ступенчатый конвейер**:

| Ступень | Метод                       | Условие                                  | Пример                           |
|---------|-----------------------------|------------------------------------------|----------------------------------|
| 1       | поиск в `g_dictBehaviors`   | `id` найден в словаре PreParse           | `BEHAVIOR:#sha#rect)` → `"rect"` |
| 2       | inline `BEHAVIOR:` скан     | `BEHAVIOR:` уцелел в атрибуте style       | редко                            |
| 3       | эвристика префикса `id`     | `id` начинается с известного префикса    | `"polyline_02"` → `"polyline"`   |
| 4       | подсчёт точек-токенов       | `hdxproperties` содержит `points:`      | 4 токена → `"line"`, ≥6 → `"polyline"` |

### Сопоставление типов

| Константа         | Значение       | PDIX SymbolType            |
|-------------------|----------------|----------------------------|
| `TYPE_LINE`       | `"line"`       | `"line"`                   |
| `TYPE_POLYLINE`   | `"polyline"`   | `"polyline"`               |
| `TYPE_RECT`       | `"rect"`       | `"rectangle"`              |
| `TYPE_OVAL`       | `"oval"`       | `"ellipse"`                |
| `TYPE_TEXT`       | `"text"`       | `"statictext"`             |
| `TYPE_VALUE`      | `"value"`      | `"statictext"` (заглушка)  |
| `TYPE_POLYGON`    | `"polygon"`    | `"polygon"`                |
| `TYPE_ROUNDRECT`  | `"roundrect"`  | `"rectangle"`              |
| `TYPE_WEDGE`      | `"wedge"`      | `"polygon"` (аппроксимация)|

---

## 6. Наследование свойств

`MergeProperties(dictParent, dictOwn)` создаёт новый `dictRes`, копируя родителя и
накладывая собственные значения:

| Свойство                                | Правило           | Детали                                                |
|-----------------------------------------|-------------------|-------------------------------------------------------|
| `abs_left`, `abs_top`                   | Накопление        | `abs_left = parent.abs_left + own.left` (в px)        |
| `abs_width`, `abs_height`              | Замена            | Собственный размер заменяет родительский              |
| `rotation`                              | Своё (без наследования) | Каждый узел владеет своим углом; НЕ накапливается |
| `linecolor`, `fillcolor`               | Каскад            | Потомок переопределяет родителя, только если не пусто |
| `fontsize`, `fontcolor`                | Каскад            | Потомок переопределяет, если не ноль / не пусто       |
| `left`, `top`, `width`, `height`       | Своё              | Потомок переопределяет, если ненулевое                |

### Разрешение процентных координат

```
abs_left = parent.abs_left + (own.left_pct / 100) * parent.abs_width
abs_top  = parent.abs_top  + (own.top_pct  / 100) * parent.abs_height
abs_width  = (own.width_pct  / 100) * parent.abs_width
abs_height = (own.height_pct / 100) * parent.abs_height
```

---

## 7. Система координат

### Пространство DCS (HTM)
- Начало: левый верхний угол элемента `id="Background"`; единицы: пиксели
- Типичный холст: FCC3112 = 1704 × 976 px

### Пространство PIV (PDIX)
- Начало: `(PIV_LEFT=11.34, PIV_TOP=61.23)`
- Холст: `PIV_MAX_WIDTH=1667.68`, `PIV_MAX_HEIGHT=708.66`

### Формула преобразования

```
scaleRatio = Min(PIV_MAX_WIDTH / canvasW_px, PIV_MAX_HEIGHT / canvasH_px)
PIV_X = PIV_LEFT + abs_left_px * scaleRatio
PIV_Y = PIV_TOP  + abs_top_px  * scaleRatio
PIV_W = abs_width_px  * scaleRatio
PIV_H = abs_height_px * scaleRatio
```

`FmtDbl(d)` форматирует дробные числа с точкой (предотвращает словацкую/чешскую запятую в JSON).

---

## 8. Модель вращения

### Сопоставление DCS → PIV

PI Vision вращает по часовой стрелке; legacy ProcessBook SDK — против.

```
PIV_rotation = 360 − DCS_rotation        (в градусах)
```

Особые случаи:
- HDX `rotation: -1` — признак «не задано» → трактуется как 0
- `NormalizeRotation` приводит по модулю 360 и возвращает 0 для кратных

### Правило group-and-rotate

```
TraverseNode(container, dictParent):
    dictChildIn = clone(dictMerged)
    dictChildIn("rotation") = 0              ← сброс вращения для потомков
    Для каждого DIV-потомка:
        colSub = TraverseNode(child, dictChildIn)
        добавить имена из colSub в colNames
    dblRot = NormalizeRotation(dictMerged("rotation"))
    Если dblRot <> 0 И colNames.Count >= 1:
        groupName = EmitGroup(colNames, dblRot, ...)
        вернуть Collection([groupName])
    Иначе:
        вернуть colNames
```

**Вращение листа** — собственное ненулевое вращение листа применяется прямо к полю
`Rotation` символа; группа не создаётся.

---

## 9. Конвертация элементов

Все конвертеры разделяют контракт: вход `dictMerged`; пишут JSON-фрагмент в `g_arrSymbols`;
устанавливают `g_dblLastL/T/W/H` (PIV bbox); вызывают `RegisterSymbol`; имя читают из
`g_strCurName`.

- **Line / Polyline** — 4 токена → `"line"` (абсолютные точки), 6+ → `"polyline"` (относительные)
- **Rectangle** — `abs_*` → PIV; нулевой размер → пропуск
- **Oval / Ellipse** — делегирует rect; заменяет `"rectangle"` на `"ellipse"`
- **Polygon** — точки в нормализованном пространстве 0–100 → px → PIV; замкнутая фигура с `Fill`
- **Roundrect** — делегирует rect (в PDIX нет скруглённого прямоугольника)
- **Wedge** — аппроксимируется как polygon после удаления вырожденного второго сегмента `m`
- **Static text** — тип `"statictext"`, ключ `"StaticText"`, поля `FontSize`, `Align`,
  `SetTextFromLink`, `LinkURL`, `NewTab`; `Fill` = цвет глифа, `Stroke` = фон

### Нормализация цвета (`NormalizeColorToRgba`)

| Вход             | Выход                   |
|------------------|-------------------------|
| `rgba(r,g,b,a)`  | без изменений           |
| `rgb(r,g,b)`     | `rgba(r,g,b,1)`         |
| `#RRGGBB`        | `rgba(R,G,B,1)`         |
| именованный цвет | таблица (12 записей)    |
| `transparent`/`""` | `""` → по умолчанию    |

`ParseStyleColorBoundary()` — безопасный по границам разбор: `"color:"` совпадает, только
если перед ним `;`, пробел или таб (предотвращает совпадение внутри `"background-color:"`).

---

## 10. Реестр символов и именование

- Символы именуются `Symbol0`, `Symbol1`, … `Symbol0` — всегда фон
- `NextSymbolName()` инкрементирует `g_lngNameCtr` и возвращает следующее имя
- `RegisterSymbol()` хранит PIV bbox в `g_dictSymL/T/W/H` для расчёта объединения группы

### Эмиссия group-and-rotate (`EmitGroup`)

```json
{
  "Name": "SymbolN",
  "SymbolType": "group",
  "Configuration": {
    "Left": L, "Top": T, "Width": W, "Height": H,
    "HideThumbnail": true, "Fill": "rgba(0,0,0,0)",
    "Rotation": R, "Children": ["Symbol3", "Symbol4"]
  }
}
```

---

## 11. Выходной формат

### Структура PDIX верхнего уровня

```json
{
  "DatabaseID": "", "Identities": [], "Labels": [],
  "Display": {
    "Symbols": [ <Symbol0>, <Symbol1>, ... ],
    "Name": "<описание экрана>",
    "DisplayProperties": { "BackgroundColor": "rgba(...,1)" },
    "ProductVersion": "4.1.0.1"
  },
  "Symbols": null, "COG": null, "StorageTypeId": 0,
  "ParentId": 4411, "Attachments": []
}
```

**Примечание:** `"Symbols":null` на корневом уровне — поле метаданных PI Vision; оно
эмитируется ПОСЛЕ закрытия объекта `Display`. Реальный список символов — `Display.Symbols`.

---

## 12. Листы отчёта

### Лист Mapping (9 столбцов)

| Столбец | Заголовок  | Описание                                    |
|---------|------------|---------------------------------------------|
| A       | `HTM_ID`   | атрибут `id` элемента                       |
| B       | `Type`     | определённый тип                            |
| C       | `Role`     | `LEAF` или `CONTAINER`                      |
| D       | `Status`   | `MIGRATED / UNSUPPORTED / SKIPPED / ERROR / CONTAINER` |
| E       | `PDIX_Symbol` | назначенное имя символа                   |
| F       | `DCS_Tag`  | PI-тег из `hdxproperties`                   |
| G       | `Source_L` | абсолютная левая в DCS px                    |
| H       | `Source_T` | абсолютная верхняя в DCS px                  |
| I       | `Notes`    | причина пропуска/ошибки                      |

### Лист TreeView (17 столбцов)
Полная иерархия DOM со слитыми значениями свойств в каждом узле.

### Коды статуса

| Код           | Значение                                                       |
|---------------|----------------------------------------------------------------|
| `MIGRATED`    | символ записан в PDIX                                          |
| `CONTAINER`   | внутренний узел; передаёт свойства потомкам; не рисуется      |
| `UNSUPPORTED` | тип элемента не обработан ни одним конвертером                |
| `SKIPPED`     | конвертер вернул `""` (нулевой размер, пустой текст)         |
| `ERROR`       | runtime-ошибка VBA при конвертации                           |

---

## 13. Конфигурация

Параметры из листа **Inputs** в `Experion.xlsm` через `modConfig.LoadConfig()`.

| Ключ листа              | Переменная            | По умолчанию | Описание                             |
|-------------------------|-----------------------|--------------|--------------------------------------|
| `font size conv`        | `g_dblFontSizeConv`   | `0.386`      | масштаб pt → PIV размер шрифта        |
| `value space ratio`     | `g_dblValueSpaceRatio`| `1.8888`     | множитель ширины для value           |
| `pi prefix`             | `g_strPIPrefix`       | `\\spi_vds\` | UNC-префикс PI-сервера                |
| `unit prefix`           | `g_strUnitPrefixSK`   | `SFCC`       | префикс установки (SK)               |
| `line color def`        | `g_strDefaultLineColor`| `#000000`   | запасной цвет контура                |

---

## 14. Справочник констант

### Холст PI Vision

| Константа        | Значение   | Описание                       |
|------------------|------------|--------------------------------|
| `PIV_LEFT`       | `11.34`    | левое поле холста (PIV)       |
| `PIV_TOP`        | `61.23`    | верхнее поле холста (PIV)     |
| `PIV_MAX_WIDTH`  | `1667.68`  | ширина дисплея PI Vision      |
| `PIV_MAX_HEIGHT` | `708.66`   | высота дисплея PI Vision      |
| `PIV_PARENT_ID`  | `4411`     | ID родительской папки         |

### Цвета по умолчанию

| Константа            | Значение               | Когда используется        |
|----------------------|------------------------|---------------------------|
| `DEFAULT_BG_COLOR`   | `#c0c0c0`              | фон не найден в HTM       |
| `DEFAULT_LINE_COLOR` | `rgba(0,0,0,1)`        | контур не задан           |
| `TRANSPARENT_FILL`   | `rgba(255,255,255,0)`  | заливка не задана         |

---

## 15. Известные ограничения

| Проблема                    | Детали                                                                |
|-----------------------------|-----------------------------------------------------------------------|
| **Живые данные (value)**    | элементы `value` эмитируют заглушку statictext; DataSources не заполняются |
| **Vertical gauge**          | не реализовано; логируется как UNSUPPORTED                            |
| **Multistate**              | привязки цвета `ondatachange` не конвертируются в PDIX Multistates     |
| **Аппроксимация wedge**     | сложная дуга аппроксимируется как polygon                            |
| **Точность шрифта**         | масштаб `g_dblFontSizeConv = 0.386` может отклоняться от эталона      |
| **Режим одного файла**      | один HTM за запуск; без пакетного цикла                              |

---

*Конец документации — Инструмент миграции HTM → PDIX v5.0*
