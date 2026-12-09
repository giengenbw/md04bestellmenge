<p align="center">
  <img src="assets/logo.png" alt="md04bestellmenge" width="128" />
</p>

<h1 align="center">md04bestellmenge</h1>

<p align="center">Calculates how much of one BANF is really required by a cutoff date, from a German SAP MD04 Excel export.</p>

<p align="center">
  <a href="#readme-en"><img alt="English" src="https://img.shields.io/badge/English-EN-0F766E?style=for-the-badge" /></a>
  <a href="#readme-de"><img alt="Deutsch" src="https://img.shields.io/badge/Deutsch-DE-0F766E?style=for-the-badge" /></a>
  <a href="#readme-zh"><img alt="中文" src="https://img.shields.io/badge/%E4%B8%AD%E6%96%87-ZH-0F766E?style=for-the-badge" /></a>
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3-3776AB?style=flat-square&logo=python&logoColor=white" />
  <img alt="version" src="https://img.shields.io/badge/version-n%2Fa-0F172A?style=flat-square" />
  <img alt="status" src="https://img.shields.io/badge/status-internal-B45309?style=flat-square" />
</p>

<a id="readme-en"></a>

## English

### Overview

`md04_banf_realbedarf.py` reads an `.xlsx` export of SAP transaction MD04 and estimates the quantity of a selected purchase requisition (BANF) that is still required on or before a cutoff date. The calculation allows safety stock to cover demand. The program does not log on to SAP and does not change requisitions, orders, stock, or requirements.

### What it does

The script reads the first worksheet unless `--sheet` is set. It expects German MD04 column headers and accepts these alternatives:

| Role | Accepted headers |
|---|---|
| Planned date | `Plantermine`, `Plantermin` |
| MRP element | `Dispoel.`, `Dispoelement`, `MRP-Element` |
| Element data | `Daten zum DE`, `MRP-Elementdaten` |
| Receipt or requirement | `Zugang/Bedarf`, `Zugang / Bedarf` |
| Available quantity | `Verfügb. Menge`, `Verfuegbare Menge` (optional) |

Recognised elements, after spaces are removed and the text is upper-cased:

- BANF: `BS-Anf`, `BANF`, `PurRqs`
- Demand examples used only as type labels: `AR-Res`, `SekBed`, `Kund-B`, `Uml-Res`, `AB-Res`
- Opening stock: `BStand`
- Safety stock, shown but not counted as demand: `ShBest`

Opening stock is the `Verfügb. Menge` of the latest `BStand` row at or before the target BANF. If that cell is empty, the row quantity is used. Movements are rows after that `BStand` whose planned date is on or before the cutoff. Negative quantities other than `ShBest` are real demand. Positive quantities other than the target BANF are other receipts.

```text
real net requirement = max(0, real demand - opening stock - other receipts)
real BANF quantity   = min(max(0, original BANF quantity), real net requirement)
BANF excess          = max(0, original BANF quantity - real BANF quantity)
shortage if BANF kept in full = max(0, real net requirement - original BANF quantity)
```

`ShBest` is printed as `Sicherheitsbestand (Info)` and is excluded from real demand. If `--banf` is omitted, the script selects the BANF with planned date on or before the cutoff and the greatest `(planned date, Excel row)`. A supplied BANF must match `Daten zum DE` exactly after normalisation, including leading zeros, for example `0000000001/00010`.

Printed result fields: `BANF`, `BANF-Termin`, `BANF-Menge`, `Stichtag`, `Saldo ohne Ziel-BANF`, `Realer BANF-Bedarf`, `Ueberdeckung der BANF`, `Fehlmenge trotz voller BANF`, plus the control values `Anfangsbestand`, `Sonstige Zugaenge`, `Realer Bedarf`, `Sicherheitsbestand (Info)`, and `Bruttobedarf nach BANF`.

### Repository layout

```text
md04_banf_realbedarf.py
README.md
```

There is no `LICENSE` file. Do not commit real MD04 exports.

### Requirements

- Python 3.9 or newer. The script uses `from __future__ import annotations`.
- `openpyxl`, which reads `.xlsx` only, not legacy `.xls`.

```bash
python -m pip install openpyxl
```

### Quick start

Interactive:

```bash
python md04_banf_realbedarf.py
```

Prompts, in order: `Pfad zur MD04-Excel-Datei:`, `Stichtag (TT.MM.JJJJ):`, `BANF/Position (Enter = letzte BANF bis Stichtag):`. The Excel path must not be empty.

With arguments:

```bash
python md04_banf_realbedarf.py EXPORT.xlsx --stichtag 31.12.2026 --banf 0000000001/00010
python md04_banf_realbedarf.py EXPORT.xlsx --sheet Sheet1 --stichtag 2026-12-31 --banf 0000000001/00010
```

Accepted date forms are `TT.MM.JJJJ`, `YYYY-MM-DD`, `MM/DD/YYYY`, and `DD/MM/YYYY`. Quote a path or sheet name that contains spaces. `.\EXPORT.xlsx` is the current directory on Windows.

### Notes

- The program only evaluates rows present in the workbook. It does not judge whether other receipts will arrive, whether demand will move, whether the BANF has already become a purchase order, or whether using safety stock is allowed in the business case.
- Review the latest MD04, order status, supplier confirmation, production plan, and stock count before asking a supplier to reduce, postpone, or cancel a quantity.
- A missing `BStand` before the BANF raises `Kein BStand/Anfangsbestand vor der BANF gefunden.` An unknown date raises `Datum ungueltig`.
- `openpyxl` raises `InvalidFileException` if the path is empty, points at a folder, or is not a valid `.xlsx` file. Save old `.xls` files as `.xlsx` first.
- Customised SAP column titles must be added to the header candidates in the script. This tool is independent of SAP and is not an SAP product.
- `MM/DD/YYYY` and `DD/MM/YYYY` can be ambiguous. Prefer `31.12.2026` or `2026-12-31`.

<a id="readme-de"></a>

## Deutsch

### Überblick

`md04_banf_realbedarf.py` liest einen `.xlsx`-Export der SAP-Transaktion MD04 und schätzt, welche Menge einer ausgewählten Bestellanforderung (BANF) bis zu einem Stichtag tatsächlich benötigt wird. Die Rechnung erlaubt die Verwendung des Sicherheitsbestands. Das Programm meldet sich nicht an SAP an und ändert keine BANF, Bestellungen, Bestände oder Bedarfe.

### Funktion

Gelesen wird das erste Arbeitsblatt, sofern nicht `--sheet` gesetzt ist. Erwartet werden deutschsprachige MD04-Spalten; folgende Alternativen werden erkannt:

| Bedeutung | Akzeptierte Überschriften |
|---|---|
| Plantermin | `Plantermine`, `Plantermin` |
| Dispositionselement | `Dispoel.`, `Dispoelement`, `MRP-Element` |
| Elementdaten | `Daten zum DE`, `MRP-Elementdaten` |
| Zugang oder Bedarf | `Zugang/Bedarf`, `Zugang / Bedarf` |
| Verfügbare Menge | `Verfügb. Menge`, `Verfuegbare Menge` (optional) |

Erkannte Elemente, nachdem Leerzeichen entfernt und der Text in Großbuchstaben gesetzt wurde:

- BANF: `BS-Anf`, `BANF`, `PurRqs`
- Bedarfsbeispiele, nur als Elementart: `AR-Res`, `SekBed`, `Kund-B`, `Uml-Res`, `AB-Res`
- Anfangsbestand: `BStand`
- Sicherheitsbestand, angezeigt aber nicht als Bedarf gezählt: `ShBest`

Der Anfangsbestand ist die `Verfügb. Menge` der letzten `BStand`-Zeile an oder vor der Ziel-BANF. Ist diese Zelle leer, wird die Zeilenmenge verwendet. Bewegungen sind Zeilen nach diesem `BStand`, deren Plantermin am oder vor dem Stichtag liegt. Negative Mengen außer `ShBest` sind realer Bedarf. Positive Mengen außer der Ziel-BANF sind sonstige Zugänge.

```text
realer Nettobedarf = max(0, realer Bedarf - Anfangsbestand - sonstige Zugänge)
reale BANF-Menge   = min(max(0, ursprüngliche BANF-Menge), realer Nettobedarf)
BANF-Überdeckung   = max(0, ursprüngliche BANF-Menge - reale BANF-Menge)
Fehlmenge bei voller BANF = max(0, realer Nettobedarf - ursprüngliche BANF-Menge)
```

`ShBest` erscheint als `Sicherheitsbestand (Info)` und geht nicht in den realen Bedarf ein. Ohne `--banf` wählt das Programm die BANF mit Plantermin am oder vor dem Stichtag und dem größten Paar `(Plantermin, Excel-Zeile)`. Eine angegebene BANF muss `Daten zum DE` nach der Normalisierung exakt treffen, einschließlich führender Nullen, zum Beispiel `0000000001/00010`.

Ausgabefelder: `BANF`, `BANF-Termin`, `BANF-Menge`, `Stichtag`, `Saldo ohne Ziel-BANF`, `Realer BANF-Bedarf`, `Ueberdeckung der BANF`, `Fehlmenge trotz voller BANF`, dazu die Kontrollwerte `Anfangsbestand`, `Sonstige Zugaenge`, `Realer Bedarf`, `Sicherheitsbestand (Info)` und `Bruttobedarf nach BANF`.

### Verzeichnisstruktur

```text
md04_banf_realbedarf.py
README.md
```

Eine `LICENSE`-Datei ist nicht vorhanden. Echte MD04-Exporte nicht ins Repository stellen.

### Voraussetzungen

- Python 3.9 oder neuer. Das Skript verwendet `from __future__ import annotations`.
- `openpyxl`. Gelesen wird nur `.xlsx`, nicht das alte `.xls`.

```bash
python -m pip install openpyxl
```

### Schnellstart

Interaktiv:

```bash
python md04_banf_realbedarf.py
```

Abfragen in dieser Reihenfolge: `Pfad zur MD04-Excel-Datei:`, `Stichtag (TT.MM.JJJJ):`, `BANF/Position (Enter = letzte BANF bis Stichtag):`. Der Excel-Pfad darf nicht leer bleiben.

Mit Argumenten:

```bash
python md04_banf_realbedarf.py EXPORT.xlsx --stichtag 31.12.2026 --banf 0000000001/00010
python md04_banf_realbedarf.py EXPORT.xlsx --sheet Sheet1 --stichtag 2026-12-31 --banf 0000000001/00010
```

Zulässige Datumsformen: `TT.MM.JJJJ`, `YYYY-MM-DD`, `MM/DD/YYYY` und `DD/MM/YYYY`. Pfade und Blattnamen mit Leerzeichen in Anführungszeichen setzen. Unter Windows bezeichnet `.\EXPORT.xlsx` die aktuelle Ordnerebene.

### Hinweise

- Ausgewertet werden nur Zeilen in der Arbeitsmappe. Das Programm beurteilt nicht, ob andere Zugänge rechtzeitig eintreffen, ob Bedarfe verschoben werden, ob die BANF bereits eine Bestellung ist, oder ob der Sicherheitsbestand fachlich verwendet werden darf.
- Vor einer Mengenreduzierung, Verschiebung oder Stornierung beim Lieferanten den aktuellen MD04, den Bestellstatus, die Lieferbestätigung, den Produktionsplan und die Bestandsaufnahme prüfen.
- Fehlt `BStand` vor der BANF, erscheint `Kein BStand/Anfangsbestand vor der BANF gefunden.` Ein ungültiges Datum ergibt `Datum ungueltig`.
- `openpyxl` meldet `InvalidFileException`, wenn der Pfad leer ist, auf einen Ordner zeigt oder keine gültige `.xlsx`-Datei ist. Alte `.xls`-Dateien zuerst als `.xlsx` speichern.
- Angepasste SAP-Spaltentitel müssen in den Spaltenkandidaten des Skripts ergänzt werden. Das Werkzeug ist unabhängig von SAP und kein SAP-Produkt.
- `MM/DD/YYYY` und `DD/MM/YYYY` können mehrdeutig sein. `31.12.2026` oder `2026-12-31` verwenden.

<a id="readme-zh"></a>

## 中文

### 概述

`md04_banf_realbedarf.py` 读取 SAP 事务码 MD04 的 `.xlsx` 导出，估算所选采购申请（BANF）在截止日期当日及之前真正需要的数量。计算允许用安全库存满足需求。程序不登录 SAP，也不修改采购申请、采购订单、库存或需求。

### 功能

未指定 `--sheet` 时读取第一个工作表。程序期望德语版 MD04 列名，并接受下列别名：

| 含义 | 可识别表头 |
|---|---|
| 计划日期 | `Plantermine`, `Plantermin` |
| MRP 元素 | `Dispoel.`, `Dispoelement`, `MRP-Element` |
| 元素数据 | `Daten zum DE`, `MRP-Elementdaten` |
| 收货或需求 | `Zugang/Bedarf`, `Zugang / Bedarf` |
| 可用数量 | `Verfügb. Menge`, `Verfuegbare Menge`（可选） |

去掉空格并转为大写后，可识别的元素为：

- BANF：`BS-Anf`、`BANF`、`PurRqs`
- 仅作为元素类型的需求示例：`AR-Res`、`SekBed`、`Kund-B`、`Uml-Res`、`AB-Res`
- 初始库存：`BStand`
- 安全库存，只显示、不计入需求：`ShBest`

初始库存取目标 BANF 所在行之前（含同行位置规则中的最后一条）最近一条 `BStand` 的 `Verfügb. Menge`。该单元格为空时，改用该行数量。参与计算的移动是该 `BStand` 之后、计划日期不晚于截止日期的行。除 `ShBest` 以外的负数是实际需求。除目标 BANF 以外的正数是其他入库。

```text
真实净需求 = max(0, 实际需求 - 初始库存 - 其他入库)
BANF 真实需要量 = min(max(0, BANF 原始数量), 真实净需求)
BANF 超额数量 = max(0, BANF 原始数量 - BANF 真实需要量)
完整保留 BANF 后的缺口 = max(0, 真实净需求 - BANF 原始数量)
```

`ShBest` 打印为 `Sicherheitsbestand (Info)`，不进入实际需求。未提供 `--banf` 时，程序选择计划日期不晚于截止日期、且 `(计划日期, Excel 行号)` 最大的一张 BANF。手工指定的 BANF 在规范化后必须与 `Daten zum DE` 完全一致，并保留前导零，例如 `0000000001/00010`。

输出字段：`BANF`、`BANF-Termin`、`BANF-Menge`、`Stichtag`、`Saldo ohne Ziel-BANF`、`Realer BANF-Bedarf`、`Ueberdeckung der BANF`、`Fehlmenge trotz voller BANF`，以及控制值 `Anfangsbestand`、`Sonstige Zugaenge`、`Realer Bedarf`、`Sicherheitsbestand (Info)`、`Bruttobedarf nach BANF`。

### 仓库结构

```text
md04_banf_realbedarf.py
README.md
```

没有 `LICENSE` 文件。不要把真实 MD04 导出提交到仓库。

### 环境要求

- Python 3.9 或更高版本。脚本使用 `from __future__ import annotations`。
- `openpyxl`。只读取 `.xlsx`，不读取旧版 `.xls`。

```bash
python -m pip install openpyxl
```

### 快速开始

交互运行：

```bash
python md04_banf_realbedarf.py
```

依次提示：`Pfad zur MD04-Excel-Datei:`、`Stichtag (TT.MM.JJJJ):`、`BANF/Position (Enter = letzte BANF bis Stichtag):`。Excel 路径不能为空。

使用参数：

```bash
python md04_banf_realbedarf.py EXPORT.xlsx --stichtag 31.12.2026 --banf 0000000001/00010
python md04_banf_realbedarf.py EXPORT.xlsx --sheet Sheet1 --stichtag 2026-12-31 --banf 0000000001/00010
```

可接受的日期格式为 `TT.MM.JJJJ`、`YYYY-MM-DD`、`MM/DD/YYYY` 和 `DD/MM/YYYY`。路径或工作表名含空格时请加引号。在 Windows 上，`.\EXPORT.xlsx` 表示当前目录。

### 说明

- 程序只根据工作簿中已有的行计算。它不判断其他收货是否会按时到达、需求是否会变更、BANF 是否已转为采购订单，也不判断业务上是否允许动用安全库存。
- 在要求供应商减量、延期或取消之前，应对照最新 MD04、订单状态、供应商确认、生产计划和库存盘点复核。
- 目标 BANF 之前没有 `BStand` 时，会报 `Kein BStand/Anfangsbestand vor der BANF gefunden.` 日期无效时报 `Datum ungueltig`。
- 路径为空、指向文件夹或不是有效 `.xlsx` 时，`openpyxl` 会抛出 `InvalidFileException`。请先把旧 `.xls` 另存为 `.xlsx`。
- 若 SAP 列名经过定制，需要在脚本的列名候选项中补充。本工具与 SAP 无关，不是 SAP 产品。
- `MM/DD/YYYY` 与 `DD/MM/YYYY` 可能产生歧义。建议使用 `31.12.2026` 或 `2026-12-31`。
