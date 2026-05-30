---
title: Семестральны праект — Даведнік
tags: [moc, guide, projekt, vba, #status/active]
type: moc
created: 2026-05-14
---

# 🔧 Семестральны праект — Даведнік

> [!note] Аб праекце
> Інструмент міграцыі HTM → PDIX (JSON) для Honeywell Experion → OSIsoft PI Vision.
> Заданне ад нафтаперапрацоўчага завода (Slovnaft). Працягваецца як летняя практыка.

---

## Што робіць інструмент

Аўтаматычна канвертуе `.htm` экраны з Honeywell Experion DCS у фармат `.pdix` (JSON) для PI Vision. Рэалізавана на VBA як макрас Excel.

---

## Галоўны інструмент (VBA)

| Файл | Апісанне |
|------|----------|
| `version4.xlsm` | **Бягучая версія** — запускальны інструмент Excel |
| `HTM2JSON.xlsm` | Папярэдняя версія |
| `Migracny_Nastroj.xlsm` | Старэйшая версія |
| `Experion.xlsx` | Даведачныя дадзеныя Experion (знаходзіцца ў `01_Vstupy/`) |

## VBA зыходны код

| Файл | Апісанне |
|------|----------|
| `MigrationTool_V4_FULL.txt` | Поўны код V4 |
| `MigrationTool_V4_FULL_commented_RU.txt` | V4 з каментарыямі (RU) |
| `modConfig.bas` | Канфігурацыйны модуль |
| `modConfig_commented_RU.txt` | modConfig з каментарыямі |
| `modInit_V4.txt` | Ініцыялізацыйны модуль V4 |
| `modInit_V4_commented_RU.txt` | modInit з каментарыямі |

## Зыходныя / тэставыя дадзеныя (HTM уваходы)

| Файл | Апісанне |
|------|----------|
| `FCC3112.htm` | Тэставы HTM экран №1 |
| `FCC3201.htm` | Тэставы HTM экран №2 |
| Папка з `.sha` файламі | Сімвалы Honeywell Experion |

## Выходныя PDIX файлы

| Файл | Апісанне |
|------|----------|
| `FCC3112.pdix` | Канонічны выхад для FCC3112 |
| `FCC3201.pdix` | Канонічны выхад для FCC3201 |
| `display_45873_2026_01_27.pdix` | Рэферэнсны PDIX |
| `display_46077.pdix` | Рэферэнсны PDIX (у `05_Legacy/`) |

> Тэставыя варыянты (`FCC3112_BARAN.pdix`, `FCC3112_Version2.pdix`, `display_46065.pdix`) перамешчаны ў `06_Archiv/`.

## Скрыпты (дапаможныя)

| Файл | Мова | Месца | Апісанне |
|------|------|-------|----------|
| `make_pptx3.js` | JS | `02_Aktualny_kod/v3/` | Генерацыя прэзентацыі v3 |
| `make_pptx4.js` | JS | `02_Aktualny_kod/v4/` | Генерацыя прэзентацыі v4 |
| `pptx_to_latex.py` | Python | `04_Dokumentacia/` | Канвертацыя pptx → LaTeX |

## Прэзентацыі (у `04_Dokumentacia/`)

| Файл | Версія |
|------|--------|
| `HTM_to_PDIX_Migration_Tool.pptx` | Ранняя базавая |
| `HTM_to_PDIX_Full_Presentation.pptx` | Поўная |
| `HTM_to_PDIX_Presentation_v4.pptx` | Версія 4 (бягучая) |

## Дакументацыя

| Файл | Апісанне |
|------|----------|
| `Documentation_V4_EN.pdf` | Тэхнічная дакументацыя EN |
| `Documentation_V4_Layman.pdf` | Дакументацыя для неспецыялістаў |
| `presentation_HTM_to_PDIX.pdf` | PDF прэзентацыя |
| `SEMESTRAL_PROJECT_LS2026 Slovak version.pdf` | SK версія задання |
| `SEMESTRAL_PROJECT_LS2026 Technical Documentation.pdf` | Тэхнічная дакументацыя |
| `Smoke_Test_Result.txt` | Вынік smoke-тэсту |

---

> [!tip] Працоўны парадак
> 1. Адкрыць `version4.xlsm`
> 2. Загрузіць уваходны `.htm` файл
> 3. Запусціць макрас → генеруе `.pdix`
> 4. Імпартаваць `.pdix` у PI Vision

---

## Звязаныя

- [[📋 Project Analysis]] — поўны аналіз архітэктуры кода
- [[🏠 Home]]
- [[💻 Skripty - Guide]]
