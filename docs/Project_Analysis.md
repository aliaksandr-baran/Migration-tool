---
title: Семестральны праект — Аналіз
tags: [projekt, vba, analysis, #status/active]
type: analysis
created: 2026-05-14
updated: 2026-05-30
---

# 📋 Семестральны праект — Глыбокі аналіз

> [!success] Стан: V5.0 — актыўная распрацоўка (галіна `feature/v5-full-migration`)
> Рэкурсіўная міграцыя «толькі лісты» + group-and-rotate; падтрымка
> polygon / roundrect / wedge / statictext. Жывыя дадзеныя — адкладзена.

> [!note] V4.3 — захаваны baseline (Smoke-тэст ПРАЙШОЎ 2026-05-07)
> Выхад PDIX ідэнтычны рэферэнснаму файлу байт у байт (481 сімвал).
> Захоўваецца нязменна ў `src/MigrationTool_V4_FULL.bas`.

---

## Што робіць інструмент

Аўтаматычна канвертуе `.htm` экраны з **Honeywell Experion DCS** у фармат `.pdix` (JSON) для **OSIsoft PI Vision**.

**Уваход →** `.htm` (CP1250) + SHA-сімвалы + канфігурацыя ў `Experion.xlsm`  
**Выхад →** `.pdix` (UTF-8 JSON) + `_Report.xlsx` (4 лісты)

---

## Архітэктура кода (V5.0)

### Зыходныя модулі (`src/`)

| Модуль | Файл | Задача |
|--------|------|--------|
| `MigrationTool_V5_FULL` | `MigrationTool_V5_FULL.bas` | Рухавік — рэкурсія, канверсія, PDIX, справаздачы |
| `MigrationTool_V4_FULL` | `MigrationTool_V4_FULL.bas` | Захаваны baseline (не змяняць) |
| `modConfig` | `modConfig.bas` | Чытанне канфігурацыі з лістоў `Inputs/Screens/Styles/HDX` |
| `modInit_V4` | `modInit_V4.bas` | Ініцыялізацыя — выходная папка, Report.xlsx |

### Два варыянты зборкі (адны і тыя ж 91 працэдура)

| Зборка | Месца | Файлаў | Калі выкарыстоўваць |
|--------|-------|:------:|---------------------|
| **Combined** | `src/combined/MigrationToolV5_AllInOne.bas` | 1 | Адзін *File → Import*, разгортванне |
| **Modular** | `src/modular/*.bas` | 11 | Дакументаванне / рэдагаванне па частках |

> ⚠️ Імпартаваць **толькі адну** зборку — назвы працэдур супадаюць, інакш канфлікт.

Модулі modular-зборкі: `modV5Globals` (агульны Public-стан + канстанты),
`modV5Main`, `modV5FileIO`, `modV5Dom`, `modV5Traversal`, `modV5Convert`,
`modV5Pdix`, `modV5Report`, `modV5Helpers` + `modConfig`, `modInit_V4`.

### Ключавыя механізмы

**DOM-парсер:** `MSHTML` праз `CreateObject("htmlfile")` — in-process, без вонкавага COM

**`PreParseBehaviors()`** — выкарыстоўваецца ДА пабудовы DOM, захоплівае `BEHAVIOR`-токены з HTM

**`TraverseNode()`** — рэкурсіўны абход:
- 0 DIV-нашчадкаў → **ліст** → запісвае ў PDIX JSON
- 1+ DIV-нашчадкаў → **кантэйнер** → толькі наследуе ўласцівасці + рэкурсія

**Спадчыннасць уласцівасцей:**
- `LineColor`, `LineWidth`, `FillColor`, `FontSize`, `FontColor` — каскад (бацька → дзіця)
- `abs_left`, `abs_top`, `offset_left`, `offset_top` — акумуляцыя; `%` рэзалвіцца праз бацькоўскі `abs_width/abs_height`
- `Rotation` — **НЕ** наследуецца (V5): кожны вузел валодае ўласным вуглом

**Ротацыя (group-and-rotate, V5):**
- Кантэйнер з ротацыяй → абгортка нашчадкаў у PDIX-сімвал `group` з вуглом
- Адзіночны ліст з ротацыяй → вугал прама на сімвале
- DCS → PIV: `PIV_rot = 360 − DCS_rot`; HDX `-1` = «не зададзена» → 0

**Тыпы элементаў (V5):**
```
line | polyline | rect | oval | polygon | roundrect | wedge | text | value
```
roundrect → `rectangle`; wedge → апраксімуецца як `polygon`.

**Геаметрыя ліній:**
- 4 кропкі → `line`, 6+ кропак → `polyline`
- Bounding box = дыяпазон кропак ± маржа `stroke-width`

**Лакалізацыя:** `FmtDbl()` прымушае `.` як дзесятковы падзельнік (fix для SK/CZ Windows)

### Выходная структура

```
Output_Migration_YYYY-MM-DD\
├── <basename>.pdix          ← UTF-8 JSON для PI Vision
└── <basename>_Report.xlsx   ← 4 лісты: Summary, Errors, Mapping, TreeView
```

### Canvas PI Vision (reverse-engineered)

| Параметр | Значэнне |
|----------|----------|
| `PIV_LEFT` | 11.34 |
| `PIV_TOP` | 61.23 |
| `PIV_MAX_WIDTH` | 1667.68 |
| `PIV_MAX_HEIGHT` | 708.66 |
| `PIV_PARENT_ID` | 4411 |

---

## Вынікі smoke-тэсту — V4.3 baseline (vs рэферэнс)

> Табліца ніжэй — гэта вынік V4.3 (захаваны baseline). V5 пашырае ахоп:
> polygon / roundrect / wedge / statictext + ротацыя. Жывыя дадзеныя
> (`value` / `verticalgauge` з `DataSources`) пакуль адкладзены — гл. `ANALYSIS.md`.


| Тып сімвала | Рэферэнс | V4.3 выхад | Супадзенне |
|-------------|---------|-----------|:----------:|
| rectangle | 42 | 42 | ✅ |
| line | 95 | 95 | ✅ |
| polyline | 71 | 71 | ✅ |
| text | 269 | 269 | ✅ |
| ellipse | 4 | 4 | ✅ |
| **Усяго** | **481** | **481** | ✅ |

**Адзінае адрозненне:** `root.Display.Name` — V4.3 правільна выкарыстоўвае EN-апісанне з ліста `Screens` (`"FCC - 13R103 AND 13R101"` замест `"FCC3112"`). Гэта патрабаваная паводзіна.

---

## Тэставыя ўваходныя файлы

| Файл | Апісанне | Выхад |
|------|----------|-------|
| `FCC3112.htm` | FCC - 13R103 AND 13R101 | `FCC3112.pdix` ✅ |
| `FCC3201.htm` | Тэставы экран №2 | `FCC3201.pdix` ✅ |

---

## Гісторыя версій

| Версія | Файл | Апісанне |
|--------|------|----------|
| V1 | `Migracny_Nastroj.xlsm` | Першая спроба |
| V2 | `HTM2JSON.xlsm` | HTM2JSON канвертацыя |
| V4.3 | `src/MigrationTool_V4_FULL.bas` | Захаваны baseline — smoke-тэст прайшоў (481 сімвал) |
| **V5.0** | `src/MigrationTool_V5_FULL.bas` (+ `combined/`, `modular/`) | **Бягучая** — рэкурсія «толькі лісты», group-and-rotate, polygon/wedge/roundrect/statictext |

*(V3 прапушчана або зліта — гл. `archive/`)*

---

## Незакончаныя задачы

> [!todo] Што засталося
> - [ ] Адправіць код Каролу на тэсціраванне (з `dumki.md`)
> - [ ] Практыка ў Slovnaft — жнівень 2026 (працяг праекта)

---

## Дакументацыя

| Файл | Апісанне | Мова |
|------|----------|------|
| `docs/Doc_V5_EN.md` | **Тэхнічная дакументацыя V5** (бягучая) | EN |
| `docs/Doc_V4_EN.md` | Тэхнічная дакументацыя V4.3 (baseline) | EN |
| `src/combined/README.md` | Combined-зборка — апісанне | EN |
| `src/modular/README.md` | Modular-зборка — карта модуляў | EN |
| `ANALYSIS.md` | Статус, прабелы, прыярытэты | EN |

---

## Тэхнічныя кіраўніцтвы

| Файл | Мова | Апісанне |
|------|------|----------|
| [[comprehensive-guide-htm-pdix-migration\|Migration Guide EN]] | EN | Поўнае кіраўніцтва V4.3 — архітэктура, алгарытмы, канфігурацыя |
| [[comprehensive-guide-htm-pdix-migration-RU\|Migration Guide RU]] | RU | Тое ж кіраўніцтва па-руску |

---

## Звязаныя

- [[🔧 Semestralny Projekt - Guide]] — індэкс файлаў
- [[💻 Skripty - Guide]] — дапаможныя скрыпты (JS, Python)
- [[🏠 Home]]
