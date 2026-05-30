---
title: Семестральны праект — Аналіз
tags: [projekt, vba, analysis, #status/active]
type: analysis
created: 2026-05-14
updated: 2026-05-14
---

# 📋 Семестральны праект — Глыбокі аналіз

> [!success] Стан: V4.3 — Smoke-тэст ПРАЙШОЎ (2026-05-07)
> Выхад PDIX ідэнтычны рэферэнснаму файлу байт у байт.

---

## Што робіць інструмент

Аўтаматычна канвертуе `.htm` экраны з **Honeywell Experion DCS** у фармат `.pdix` (JSON) для **OSIsoft PI Vision**.

**Уваход →** `.htm` (CP1250) + SHA-сімвалы + канфігурацыя ў `Experion.xlsm`  
**Выхад →** `.pdix` (UTF-8 JSON) + `_Report.xlsx` (4 лісты)

---

## Архітэктура кода (V4.3)

### Модулі

| Модуль | Файл | Задача |
|--------|------|--------|
| `MigrationTool_V4_FULL` | `MigrationTool_V4_FULL.txt` | Галоўная логіка — парсінг HTM, генерацыя PDIX |
| `modConfig` | `modConfig.bas` | Чытанне канфігурацыі з лістоў `Inputs/Screens/Styles/HDX` |
| `modInit_V4` | `modInit_V4.txt` | Ініцыялізацыя — выходная папка, Report.xlsx |

### Ключавыя механізмы

**DOM-парсер:** `MSHTML` праз `CreateObject("htmlfile")` — in-process, без вонкавага COM

**`PreParseBehaviors()`** — выкарыстоўваецца ДА пабудовы DOM, захоплівае `BEHAVIOR`-токены з HTM

**`TraverseNode()`** — рэкурсіўны абход:
- 0 DIV-нашчадкаў → **ліст** → запісвае ў PDIX JSON
- 1+ DIV-нашчадкаў → **кантэйнер** → толькі наследуе ўласцівасці + рэкурсія

**Спадчыннасць уласцівасцей:**
- `LineColor`, `LineWidth`, `FillColor`, `FontSize` — каскад (бацька → дзіця)
- `Rotation`, `offset_left`, `offset_top` — акумуляцыя

**Тыпы элементаў:**
```
line | polyline | rect | oval | text | value | valve | indicator
```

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

## Вынікі smoke-тэсту (V4.3 vs рэферэнс)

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
| V4 | `version4.xlsm` | Бягучая — цалкам функцыянальная |
| **V4.3** | (у `version4.xlsm`) | Smoke-тэст прайшоў, датаваная выходная папка |

*(V3 прапушчана або зліта — гл. `05_Legacy/`)*

---

## Незакончаныя задачы

> [!todo] Што засталося
> - [ ] Адправіць код Каролу на тэсціраванне (з `dumki.md`)
> - [ ] Практыка ў Slovnaft — жнівень 2026 (працяг праекта)

---

## Дакументацыя

| Файл | Апісанне | Мова |
|------|----------|------|
| `Documentation_V4_EN.pdf` | Тэхнічная дакументацыя | EN |
| `Documentation_V4_Layman.pdf` | Дакументацыя для неспецыялістаў | EN |
| `SEMESTRAL_PROJECT_LS2026 Technical Documentation.pdf` | Заданне + тэхапісанне | SK |
| `MigrationTool_V4_FULL_commented_RU.txt` | Код з каментарыямі | RU |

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
