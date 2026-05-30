# Migračný nástroj HTM → PDIX — Technická dokumentácia, verzia 5

**Verzia:** 5.0  
**Platforma:** Microsoft Excel / VBA (Windows)  
**Dátum:** 2026-05-30  
**Vetva:** `feature/v5-full-migration`

> Slovenská verzia. Anglický originál: [`Doc_V5_EN.md`](Doc_V5_EN.md) · Ruská verzia: [`Doc_V5_RU.md`](Doc_V5_RU.md)

---

## Obsah

1. [Prehľad projektu](#1-prehľad-projektu)
2. [Systémové požiadavky](#2-systémové-požiadavky)
3. [Architektúra a varianty zostavenia](#3-architektúra-a-varianty-zostavenia)
4. [Spracovateľský reťazec](#4-spracovateľský-reťazec)
5. [Detekcia typu prvku](#5-detekcia-typu-prvku)
6. [Dedičnosť vlastností](#6-dedičnosť-vlastností)
7. [Súradnicový systém](#7-súradnicový-systém)
8. [Model rotácie](#8-model-rotácie)
9. [Konverzia prvkov](#9-konverzia-prvkov)
10. [Register symbolov a pomenovanie](#10-register-symbolov-a-pomenovanie)
11. [Výstupný formát](#11-výstupný-formát)
12. [Hárky reportu](#12-hárky-reportu)
13. [Konfigurácia](#13-konfigurácia)
14. [Referencia konštánt](#14-referencia-konštánt)
15. [Známe obmedzenia](#15-známe-obmedzenia)

---

## 1. Prehľad projektu

**Migračný nástroj HTM → PDIX** je makro VBA bežiace vnútri `Experion.xlsm`, ktoré
automatizuje konverziu operátorských obrazoviek **Honeywell Experion DCS** do formátu
displeja **PI Vision**.

| Atribút         | Hodnota                                                   |
|-----------------|-----------------------------------------------------------|
| Vstupný formát  | Honeywell HTM (kódovanie CP1250)                          |
| Výstupný formát | PI Vision `.pdix` (UTF-8 JSON)                            |
| Audit výstup    | `_Report.xlsx` so 4 sledovacími hárkami                   |
| Platforma       | Microsoft Excel + VBA (Windows)                          |
| Verzia          | 5.0 — rekurzívna migrácia „len listy“ + group-and-rotate  |

### Čo sa zmenilo oproti V4

V4.3 kreslila každý prvok (kontajnery aj listy) a používala plochý akumulačný model.
V5.0 prináša tri zásadné vylepšenia:

1. **Kreslenie len listov** — kontajnery sa nikdy nekreslia; iba listové uzly (bez DIV
   potomkov) generujú PDIX symboly. Eliminuje duplicitné obrysy z rodičovských kontajnerov.
2. **Group-and-rotate** — rotácia sa rieši zabalením symbolov podstromu do PDIX symbolu
   `group`, ktorý nesie uhol rotácie. Presne kopíruje model legacy ProcessBook SDK.
3. **Plné pokrytie statických typov** — polygon, roundrect, wedge a statictext (so správnym
   názvom typu a poľami) sú teraz podporované.

---

## 2. Systémové požiadavky

| Požiadavka      | Detail                                                          |
|-----------------|-----------------------------------------------------------------|
| Microsoft Excel | 2016 alebo novší (32/64-bit), povolené makrá                   |
| OS              | Windows (vyžaduje sa MSHTML COM)                               |
| COM objekty     | `ADODB.Stream`, `Scripting.Dictionary`, `htmlfile` (MSHTML)    |
| Hostiteľský zošit | `Experion.xlsm` s hárkami: Inputs, Screens, Styles, HDX       |

---

## 3. Architektúra a varianty zostavenia

### Zdroj vs. varianty zostavenia

Logika V5 existuje raz a dodáva sa v dvoch zameniteľných baleniach **rovnakých 91
procedúr**. Obe sú generované z rovnakých zdrojov v `src/` a správajú sa identicky —
vyberte si jedno na import.

| Vrstva           | Umiestnenie                                  | Súbory | Účel                              |
|------------------|----------------------------------------------|--------|-----------------------------------|
| **Zdroj**        | `src/MigrationTool_V5_FULL.bas` + `modConfig.bas` + `modInit_V4.bas` | 3 | Kanonický engine V5 + spoločníci |
| **Combined**     | `src/combined/MigrationToolV5_AllInOne.bas`  | 1      | Fúzia do 1 modulu — jeden *File → Import* |
| **Modular**      | `src/modular/*.bas`                          | 11     | Jeden modul na jednu oblasť — na dokumentovanie/úpravy |

> ⚠️ Importujte **iba jedno** zostavenie. Combined a modular definujú rovnaké názvy
> procedúr; načítanie oboch naraz spôsobí kolíziu názvov.

### Modulárne zostavenie (11 modulov)

```
Experion.xlsm
├── modV5Globals     — zdieľaný Public stav + konštanty (všetky g_* a Const)
├── modV5Main        — RunMigration + 13-krokový reťazec
├── modV5FileIO      — čítanie HTM (CP1250) + zápis PDIX (UTF-8)
├── modV5Dom         — PreParseBehaviors, MSHTML load, scale ratio
├── modV5Traversal   — TraverseNode, MergeProperties, EmitGroup
├── modV5Convert     — všetky konvertory listov ConvertXxxToSymbol
├── modV5Pdix        — builder obálky BuildPdix
├── modV5Report      — hárky TreeView / Mapping / Errors / Summary
├── modV5Helpers     — konverzie, JSON escape, farby / HDX / CSS parsing
├── modConfig        — načítanie konfigurácie
└── modInit_V4       — výstupný priečinok + tvorba Report zošita
```

V modulárnom zostavení bol stav modulu povýšený z `Private` na `Public` v `modV5Globals`
a každá procedúra enginu sa stala `Public`, aby volania fungovali medzi modulmi. Combined
zostavenie ponecháva stav `Private`, lebo všetko je v jednom module.

### Dátový tok

```
 HTM súbor (CP1250)
        │
        ▼
 ReadHtmFile()              ← ADODB.Stream, charset "Windows-1250"
        │
        ├──► PreParseBehaviors()    extrahuje id→typ z BEHAVIOR: tokenov
        │                           (musí bežať skôr, než ich MSHTML odstráni)
        ▼
 LoadHtmlDom()              ← CreateObject("htmlfile")
        ▼
 ParseScreenDom()           ← číta šírku, výšku, background-color plátna
 CalculateScaleRatio()      ← scale = min(PIV_MAX_WIDTH/htmW, PIV_MAX_HEIGHT/htmH)
        ▼
 TraverseFromPage()         ← spúšťa rekurziu od id="Page"
        │
  TraverseNode()            ← Function As Collection (vracia názvy symbolov)
        ├─ KONTAJNER (má DIV potomkov)
        │    rekurzia do potomkov s rotáciou nastavenou na 0
        │    ak má uzol nenulovú rotáciu → EmitGroup(names, angle)
        └─ LIST (bez DIV potomkov)
             ConvertLeaf()  ← dispatch podľa typu prvku
        ▼
 WritePdixFile()            ← BuildPdix() + WriteUtf8()
 Flush*Sheet() x4           ← hromadný zápis sledovacích bufferov do Reportu
```

---

## 4. Spracovateľský reťazec

`RunMigration()` vykoná **13 krokov**:

| Krok | Procedúra                  | Popis                                                       |
|------|----------------------------|-------------------------------------------------------------|
| 0    | `InitGlobal`               | Uloženie nastavení Excelu; štart časovača                  |
| 0b   | `LoadConfig`               | Načítanie hárkov Inputs / Screens / Styles / HDX           |
| 1    | `PromptForHtmFile`         | Dialóg otvorenia súboru filtrovaný na `*.htm`              |
| 2    | `InitScreen`               | Vytvorenie priečinka `Output_Migration_RRRR-MM-DD\`        |
| 3    | `ReadHtmFile`              | Čítanie HTM ako CP1250 cez ADODB.Stream (fallback: FSO)    |
| 4    | `PreParseBehaviors`        | Lineárne skenovanie `BEHAVIOR:` tokenov → `g_dictBehaviors`|
| 5    | `LoadHtmlDom`              | Zostavenie MSHTML DOM                                       |
| 6    | `ParseScreenDom` + `CalculateScaleRatio` | Rozmery plátna + jednotná mierka             |
| 7    | Alokácia bufferov          | `ReDim g_arrSymbols(8191)`, atď.                          |
| 8    | `TraverseFromPage`         | Rekurzívny prechod DOM + konverzia                         |
| 9    | `WritePdixFile`            | Zostavenie PDIX JSON; zápis UTF-8                          |
| 10   | `Flush*Sheet` ×4           | Hromadný zápis bufferov do Report zošita                   |
| 11   | Uvoľnenie DOM              | `Set objDoc = Nothing`                                      |
| 12   | `FinalizeReport`           | `SaveAs` Report.xlsx; zatvorenie                          |
| 13   | `CleanupGlobal`            | Obnova nastavení Excelu; výsledný `MsgBox`                |

---

## 5. Detekcia typu prvku

`DetectElementType()` používa **4-stupňový reťazec**:

| Stupeň | Metóda                       | Spúšťač                                  | Príklad                          |
|--------|------------------------------|------------------------------------------|----------------------------------|
| 1      | vyhľadanie v `g_dictBehaviors` | `id` nájdené v PreParse slovníku        | `BEHAVIOR:#sha#rect)` → `"rect"` |
| 2      | inline `BEHAVIOR:` sken      | `BEHAVIOR:` prežil v atribúte style      | zriedka                          |
| 3      | heuristika prefixu `id`      | `id` začína známym prefixom              | `"polyline_02"` → `"polyline"`   |
| 4      | počet bodových tokenov       | `hdxproperties` obsahuje `points:`      | 4 tokeny → `"line"`, ≥6 → `"polyline"` |

### Mapovanie typov

| Konštanta         | Hodnota        | PDIX SymbolType            |
|-------------------|----------------|----------------------------|
| `TYPE_LINE`       | `"line"`       | `"line"`                   |
| `TYPE_POLYLINE`   | `"polyline"`   | `"polyline"`               |
| `TYPE_RECT`       | `"rect"`       | `"rectangle"`              |
| `TYPE_OVAL`       | `"oval"`       | `"ellipse"`                |
| `TYPE_TEXT`       | `"text"`       | `"statictext"`             |
| `TYPE_VALUE`      | `"value"`      | `"statictext"` (zástupné)  |
| `TYPE_POLYGON`    | `"polygon"`    | `"polygon"`                |
| `TYPE_ROUNDRECT`  | `"roundrect"`  | `"rectangle"`              |
| `TYPE_WEDGE`      | `"wedge"`      | `"polygon"` (aproximácia)  |

---

## 6. Dedičnosť vlastností

`MergeProperties(dictParent, dictOwn)` vytvorí nový `dictRes` skopírovaním rodiča a
prekrytím vlastnými hodnotami:

| Vlastnosť                               | Pravidlo          | Detail                                                |
|-----------------------------------------|-------------------|-------------------------------------------------------|
| `abs_left`, `abs_top`                   | Akumulácia        | `abs_left = parent.abs_left + own.left` (v px)        |
| `abs_width`, `abs_height`              | Náhrada           | Vlastná veľkosť nahrádza rodičovskú                   |
| `rotation`                              | Vlastná (bez dedenia) | Každý uzol vlastní svoj uhol; NEakumuluje sa     |
| `linecolor`, `fillcolor`               | Kaskáda           | Dieťa prepíše rodiča iba ak nie je prázdne            |
| `fontsize`, `fontcolor`                | Kaskáda           | Dieťa prepíše ak nie je nula / prázdne                |
| `left`, `top`, `width`, `height`       | Vlastná           | Dieťa prepíše rodiča ak nenulové                      |

### Riešenie percentuálnych súradníc

```
abs_left = parent.abs_left + (own.left_pct / 100) * parent.abs_width
abs_top  = parent.abs_top  + (own.top_pct  / 100) * parent.abs_height
abs_width  = (own.width_pct  / 100) * parent.abs_width
abs_height = (own.height_pct / 100) * parent.abs_height
```

---

## 7. Súradnicový systém

### DCS (HTM) priestor
- Počiatok: ľavý horný roh prvku `id="Background"`; jednotky: pixely
- Typické plátno: FCC3112 = 1704 × 976 px

### PIV (PDIX) priestor
- Počiatok: `(PIV_LEFT=11.34, PIV_TOP=61.23)`
- Plátno: `PIV_MAX_WIDTH=1667.68`, `PIV_MAX_HEIGHT=708.66`

### Prevodný vzorec

```
scaleRatio = Min(PIV_MAX_WIDTH / canvasW_px, PIV_MAX_HEIGHT / canvasH_px)
PIV_X = PIV_LEFT + abs_left_px * scaleRatio
PIV_Y = PIV_TOP  + abs_top_px  * scaleRatio
PIV_W = abs_width_px  * scaleRatio
PIV_H = abs_height_px * scaleRatio
```

`FmtDbl(d)` formátuje desatinné čísla s bodkou (zabraňuje slovenskej/českej čiarke v JSON).

---

## 8. Model rotácie

### Mapovanie DCS → PIV

PI Vision rotuje v smere hodinových ručičiek; legacy ProcessBook SDK proti smeru.

```
PIV_rotation = 360 − DCS_rotation        (v stupňoch)
```

Špeciálne prípady:
- HDX `rotation: -1` je príznak „nenastavené“ → považuje sa za 0
- `NormalizeRotation` redukuje modulo 360 a vracia 0 pre násobky

### Pravidlo group-and-rotate

```
TraverseNode(container, dictParent):
    dictChildIn = clone(dictMerged)
    dictChildIn("rotation") = 0              ← reset rotácie pre potomkov
    Pre každého DIV potomka:
        colSub = TraverseNode(child, dictChildIn)
        pridaj názvy z colSub do colNames
    dblRot = NormalizeRotation(dictMerged("rotation"))
    Ak dblRot <> 0 A colNames.Count >= 1:
        groupName = EmitGroup(colNames, dblRot, ...)
        vráť Collection([groupName])
    Inak:
        vráť colNames
```

**Rotácia listu** — vlastná nenulová rotácia listu sa aplikuje priamo na pole `Rotation`
symbolu; žiadna skupina sa nevytvára.

---

## 9. Konverzia prvkov

Všetky konvertory zdieľajú zmluvu: vstup `dictMerged`; zapíšu JSON fragment do
`g_arrSymbols`; nastavia `g_dblLastL/T/W/H` (PIV bbox); zavolajú `RegisterSymbol`;
meno čítajú z `g_strCurName`.

- **Line / Polyline** — 4 tokeny → `"line"` (absolútne body), 6+ → `"polyline"` (relatívne)
- **Rectangle** — `abs_*` → PIV; nulová veľkosť → preskočiť
- **Oval / Ellipse** — deleguje na rect; nahradí `"rectangle"` za `"ellipse"`
- **Polygon** — body v normalizovanom priestore 0–100 → px → PIV; uzavretý tvar s `Fill`
- **Roundrect** — deleguje na rect (PDIX nemá zaoblený obdĺžnik)
- **Wedge** — aproximovaný ako polygon po odstránení degenerovaného druhého segmentu `m`
- **Static text** — typ `"statictext"`, kľúč `"StaticText"`, polia `FontSize`, `Align`,
  `SetTextFromLink`, `LinkURL`, `NewTab`; `Fill` = farba glyfu, `Stroke` = pozadie

### Normalizácia farieb (`NormalizeColorToRgba`)

| Vstup            | Výstup                  |
|------------------|-------------------------|
| `rgba(r,g,b,a)`  | bez zmeny               |
| `rgb(r,g,b)`     | `rgba(r,g,b,1)`         |
| `#RRGGBB`        | `rgba(R,G,B,1)`         |
| pomenovaná farba | tabuľka (12 položiek)   |
| `transparent`/`""` | `""` → predvolená      |

`ParseStyleColorBoundary()` — bezpečné parsovanie hraníc: `"color:"` sa zhoduje iba ak mu
predchádza `;`, medzera alebo tab (zabraňuje zhode vnútri `"background-color:"`).

---

## 10. Register symbolov a pomenovanie

- Symboly sú pomenované `Symbol0`, `Symbol1`, … `Symbol0` je vždy pozadie
- `NextSymbolName()` inkrementuje `g_lngNameCtr` a vráti ďalšie meno
- `RegisterSymbol()` ukladá PIV bbox do `g_dictSymL/T/W/H` pre výpočet zjednotenia skupiny

### Emisia group-and-rotate (`EmitGroup`)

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

## 11. Výstupný formát

### Štruktúra PDIX najvyššej úrovne

```json
{
  "DatabaseID": "", "Identities": [], "Labels": [],
  "Display": {
    "Symbols": [ <Symbol0>, <Symbol1>, ... ],
    "Name": "<popis obrazovky>",
    "DisplayProperties": { "BackgroundColor": "rgba(...,1)" },
    "ProductVersion": "4.1.0.1"
  },
  "Symbols": null, "COG": null, "StorageTypeId": 0,
  "ParentId": 4411, "Attachments": []
}
```

**Poznámka:** `"Symbols":null` na koreňovej úrovni je metadátové pole PI Vision; emituje sa
AŽ PO uzavretí objektu `Display`. Skutočný zoznam symbolov je `Display.Symbols`.

---

## 12. Hárky reportu

### Hárok Mapping (9 stĺpcov)

| Stĺpec | Hlavička   | Popis                                       |
|--------|------------|---------------------------------------------|
| A      | `HTM_ID`   | atribút `id` prvku                          |
| B      | `Type`     | detekovaný typ                              |
| C      | `Role`     | `LEAF` alebo `CONTAINER`                    |
| D      | `Status`   | `MIGRATED / UNSUPPORTED / SKIPPED / ERROR / CONTAINER` |
| E      | `PDIX_Symbol` | priradené meno symbolu                    |
| F      | `DCS_Tag`  | PI tag z `hdxproperties`                    |
| G      | `Source_L` | absolútna ľavá v DCS px                     |
| H      | `Source_T` | absolútna horná v DCS px                    |
| I      | `Notes`    | dôvod preskočenia/chyby                     |

### Hárok TreeView (17 stĺpcov)
Plná hierarchia DOM so zlúčenými hodnotami vlastností v každom uzle.

### Stavové kódy

| Kód           | Význam                                                         |
|---------------|----------------------------------------------------------------|
| `MIGRATED`    | symbol zapísaný do PDIX                                        |
| `CONTAINER`   | vnútorný uzol; posúva vlastnosti potomkom; nekreslí sa        |
| `UNSUPPORTED` | typ prvku nespracovaný žiadnym konvertorom                    |
| `SKIPPED`     | konvertor vrátil `""` (nulová veľkosť, prázdny text)         |
| `ERROR`       | runtime chyba VBA pri konverzii                               |

---

## 13. Konfigurácia

Parametre z hárku **Inputs** v `Experion.xlsm` cez `modConfig.LoadConfig()`.

| Kľúč hárku              | Premenná              | Predvolené   | Popis                                |
|-------------------------|-----------------------|--------------|--------------------------------------|
| `font size conv`        | `g_dblFontSizeConv`   | `0.386`      | mierka pt → PIV veľkosť písma         |
| `value space ratio`     | `g_dblValueSpaceRatio`| `1.8888`     | násobiteľ šírky pre value prvky      |
| `pi prefix`             | `g_strPIPrefix`       | `\\spi_vds\` | UNC prefix PI servera                |
| `unit prefix`           | `g_strUnitPrefixSK`   | `SFCC`       | prefix jednotky (SK)                 |
| `line color def`        | `g_strDefaultLineColor`| `#000000`   | záložná farba obrysu                 |

---

## 14. Referencia konštánt

### Plátno PI Vision

| Konštanta        | Hodnota    | Popis                          |
|------------------|------------|--------------------------------|
| `PIV_LEFT`       | `11.34`    | ľavý okraj plátna (PIV)       |
| `PIV_TOP`        | `61.23`    | horný okraj plátna (PIV)      |
| `PIV_MAX_WIDTH`  | `1667.68`  | šírka displeja PI Vision      |
| `PIV_MAX_HEIGHT` | `708.66`   | výška displeja PI Vision      |
| `PIV_PARENT_ID`  | `4411`     | ID rodičovského priečinka     |

### Predvolené farby

| Konštanta            | Hodnota                | Použitie                  |
|----------------------|------------------------|---------------------------|
| `DEFAULT_BG_COLOR`   | `#c0c0c0`              | pozadie sa nenašlo v HTM |
| `DEFAULT_LINE_COLOR` | `rgba(0,0,0,1)`        | obrys nezadaný            |
| `TRANSPARENT_FILL`   | `rgba(255,255,255,0)`  | výplň nezadaná            |

---

## 15. Známe obmedzenia

| Problém                     | Detail                                                                |
|-----------------------------|-----------------------------------------------------------------------|
| **Živé dáta (value)**       | `value` prvky emitujú zástupný statictext; DataSources sa neplnia     |
| **Vertical gauge**          | neimplementované; logované ako UNSUPPORTED                            |
| **Multistate**              | väzby farieb `ondatachange` sa nekonvertujú na PDIX Multistates       |
| **Aproximácia wedge**       | zložitý oblúk aproximovaný ako polygon                               |
| **Presnosť písma**          | mierka `g_dblFontSizeConv = 0.386` sa môže odchýliť od referencie    |
| **Režim jeden súbor**       | jeden HTM na spustenie; bez dávkovej slučky                          |

---

*Koniec dokumentácie — Migračný nástroj HTM → PDIX v5.0*
