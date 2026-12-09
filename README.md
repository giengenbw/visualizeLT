<p align="center">
  <img src="assets/logo.png" alt="Chassis Liefertermine Dashboard" width="128" />
</p>

<h1 align="center">Chassis Liefertermine Dashboard</h1>

<p align="center">Local HTML dashboard for chassis delivery dates and SOP dates read from an Excel workbook.</p>

<p align="center">
  <a href="#readme-en"><img alt="English" src="https://img.shields.io/badge/English-EN-0F766E?style=for-the-badge" /></a>
  <a href="#readme-de"><img alt="Deutsch" src="https://img.shields.io/badge/Deutsch-DE-0F766E?style=for-the-badge" /></a>
  <a href="#readme-zh"><img alt="中文" src="https://img.shields.io/badge/%E4%B8%AD%E6%96%87-ZH-0F766E?style=for-the-badge" /></a>
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3-3776AB?style=flat-square&logo=python&logoColor=white" />
  <img alt="version" src="https://img.shields.io/badge/version-V9-0F172A?style=flat-square" />
  <img alt="status" src="https://img.shields.io/badge/status-internal-B45309?style=flat-square" />
</p>

<a id="readme-en"></a>

## English

### Overview

The scripts read a local workbook of Liefertermine and SOP data and write one self-contained HTML file plus a data-quality workbook and a run log. The source workbook is opened read-only and is not modified. Plotly is embedded in the HTML, so the result opens from a `file:///` path without a web server and without sending the data off the machine.

Use `visualize_liefertermine_dashboard_v9_bilingual.py`. Its `APP_NAME` is `Chassis Liefertermine Dashboard V9`. Earlier copies remain in the tree (`v2` through `v8`, `v7_bilingual_fixed`, and the unversioned script). `repair_v7_bilingual.py` rewrites a broken V7 source; it is not the dashboard. There is no `LICENSE` file.

### What it does

V9 recognises header aliases for PSP (`psp element`, `projekt`, `projektnummer`), Liefertermin (`liefertermin`, `liefertermin azg`, `delivery date`), Hersteller (`hersteller`, `manufacturer`, `lieferant`), Auftrag, and delivered status. It looks for a header row in the first 30 rows. Named sheets in the script include the core chassis sheets plus `Review_NewProjects`, `SOP_Changes`, and `Automation_Log`. Other sheets are classified from their headers.

Liefertermin values can be Excel dates, `DD.MM.YYYY`, `DD/MM/YYYY`, `YYYY-MM-DD`, calendar weeks (`KW`), or the text `am Lager`. `am Lager` stays available in the detail filter and is excluded from the default KPI scope.

V9 risk classes, from `Differenz`, are mutually exclusive:

- missing value: `无法判断`
- `Differenz <= -14`: `严重延期`
- `-14 < Differenz <= 30`: `准时`
- `Differenz > 30`: `严重过早`

The German labels are applied in the page when the language is Deutsch. The HTML switch is `中文` or `Deutsch`.

The page filters Liefertermin scope (future, blank, `am Lager`, or combinations), Bestellung (`纯数字`, `Beistellung`, `其他/空白`), a Differenz range, and a Liefertermin date range. A date range drops blank dates and `am Lager`. KPI cards, charts, and tables follow the filter. Charts include sheet counts, Hersteller, monthly Liefertermin and SOP, Differenz, risk, a scatter of Liefertermin against SOP, a 12-month plan, and SOP change. Clicking a chart element lists the matching rows.

Default outputs, next to the chosen HTML path:

- `Liefertermine_Dashboard.html`
- `dashboard_data_quality.xlsx`
- `dashboard_run.log`

### Repository layout

```text
visualize_liefertermine_dashboard_v9_bilingual.py   current dashboard
visualize_liefertermine_dashboard_v8_bilingual.py   earlier bilingual copy
visualize_liefertermine_dashboard_v7_bilingual.py
visualize_liefertermine_dashboard_v7_bilingual_fixed.py
visualize_liefertermine_dashboard_v2.py … v6.py
visualize_liefertermine_dashboard.py
repair_v7_bilingual.py
requirements.txt
.gitignore
README.md
```

`.gitignore` excludes workbooks, CSV, PDF, HTML, logs, and names such as `Liefertermine*`, `dashboard_data_quality*`, and `dashboard_run*`. Business files must stay out of Git.

### Requirements

- Python 3 with the packages in `requirements.txt`: `pandas`, `plotly`, `openpyxl`, `xlsxwriter`. Versions are ranged, not pinned to one release.
- A current browser. The documented command style is Windows PowerShell (`py`).

```powershell
py -3 -m pip install -r requirements.txt
```

Install into the same interpreter that will run the script (`py -3 -m pip`, or `python -m pip` inside a virtual environment). A package installed for one Python version is not visible to another.

### Quick start

```powershell
py -3 .\visualize_liefertermine_dashboard_v9_bilingual.py ".\workbook.xlsx"
```

The optional positional argument defaults to `Liefertermine Fahrgestelle gesamt_updated.xlsx` when omitted. That default is only a file name in the script. Do not commit the workbook.

```powershell
py -3 .\visualize_liefertermine_dashboard_v9_bilingual.py ".\workbook.xlsx" --no-open
py -3 .\visualize_liefertermine_dashboard_v9_bilingual.py ".\workbook.xlsx" --html ".\Liefertermine_Dashboard.html" --quality ".\dashboard_data_quality.xlsx" --log ".\dashboard_run.log"
```

`--no-open` skips the browser. `--html`, `--quality`, and `--log` set the three output paths.

If Python reports `No module named 'plotly'`, the running interpreter is not the one that received `pip install`. Check with:

```powershell
py -3 -c "import sys; print(sys.executable)"
py -3 -c "import plotly, pandas, openpyxl; print('OK')"
```

### Notes

- Generated HTML contains the workbook rows. Treat the HTML, the quality workbook, and the log as business data.
- Before any share of the source, remove hard-coded paths, names, addresses, and internal identifiers if they are present. The scripts ship with sheet names and column aliases used by this chassis workbook.
- V9 is the script to run. Older files are kept for comparison and can disagree on filters and risk classes.
- No licence file is in the repository. Do not add one without the organisation's approval.
- The tool does not write back to SAP and does not change the source workbook.

<a id="readme-de"></a>

## Deutsch

### Überblick

Die Skripte lesen eine lokale Arbeitsmappe mit Liefertermin- und SOP-Daten und schreiben eine eigenständige HTML-Datei, eine Datenqualitätsmappe und ein Laufprotokoll. Die Quelldatei wird nur lesend geöffnet und nicht verändert. Plotly ist in die HTML-Datei eingebettet. Das Ergebnis lässt sich über einen `file:///`-Pfad öffnen, ohne Webserver und ohne die Daten vom Rechner zu senden.

Verwenden Sie `visualize_liefertermine_dashboard_v9_bilingual.py`. Der `APP_NAME` lautet `Chassis Liefertermine Dashboard V9`. Ältere Fassungen bleiben im Verzeichnis (`v2` bis `v8`, `v7_bilingual_fixed` und das Skript ohne Versionsnummer). `repair_v7_bilingual.py` schreibt eine beschädigte V7-Quelle um; es ist nicht das Dashboard. Eine `LICENSE`-Datei ist nicht vorhanden.

### Funktion

V9 erkennt Spaltenaliase für PSP (`psp element`, `projekt`, `projektnummer`), Liefertermin (`liefertermin`, `liefertermin azg`, `delivery date`), Hersteller (`hersteller`, `manufacturer`, `lieferant`), Auftrag und Lieferstatus. Die Kopfzeile wird in den ersten 30 Zeilen gesucht. Benannte Blätter im Skript umfassen die Kernblätter der Fahrgestelle sowie `Review_NewProjects`, `SOP_Changes` und `Automation_Log`. Weitere Blätter werden anhand der Überschriften eingeordnet.

Liefertermine können Excel-Daten, `TT.MM.JJJJ`, `TT/MM/JJJJ`, `JJJJ-MM-TT`, Kalenderwochen (`KW`) oder der Text `am Lager` sein. `am Lager` bleibt im Detailfilter verfügbar und ist im Standardumfang der KPI ausgeschlossen.

Die Risikoklassen in V9 sind anhand von `Differenz` gegenseitig ausschließend:

- fehlender Wert: `无法判断`
- `Differenz <= -14`: `严重延期`
- `-14 < Differenz <= 30`: `准时`
- `Differenz > 30`: `严重过早`

Bei Sprache Deutsch setzt die Seite die deutschen Bezeichnungen. Der Umschalter lautet `中文` oder `Deutsch`.

Die Seite filtert den Liefertermin-Umfang (Zukunft, leer, `am Lager` oder Kombinationen), Bestellung (`纯数字`, `Beistellung`, `其他/空白`), einen Differenzbereich und einen Datumsbereich. Ein Datumsbereich lässt leere Termine und `am Lager` entfallen. KPI, Diagramme und Tabellen folgen dem Filter. Diagramme: Blattanzahl, Hersteller, Liefertermin und SOP je Monat, Differenz, Risiko, Streuung Liefertermin gegen SOP, Plan der nächsten 12 Monate und SOP-Änderung. Ein Klick auf ein Diagrammelement listet die zugehörigen Zeilen.

Standardausgaben neben dem gewählten HTML-Pfad:

- `Liefertermine_Dashboard.html`
- `dashboard_data_quality.xlsx`
- `dashboard_run.log`

### Verzeichnisstruktur

```text
visualize_liefertermine_dashboard_v9_bilingual.py   aktuelles Dashboard
visualize_liefertermine_dashboard_v8_bilingual.py   frühere zweisprachige Fassung
visualize_liefertermine_dashboard_v7_bilingual.py
visualize_liefertermine_dashboard_v7_bilingual_fixed.py
visualize_liefertermine_dashboard_v2.py … v6.py
visualize_liefertermine_dashboard.py
repair_v7_bilingual.py
requirements.txt
.gitignore
README.md
```

`.gitignore` schließt Arbeitsmappen, CSV, PDF, HTML, Protokolle und Namen wie `Liefertermine*`, `dashboard_data_quality*` und `dashboard_run*` aus. Geschäftsdateien dürfen nicht nach Git.

### Voraussetzungen

- Python 3 mit den Paketen aus `requirements.txt`: `pandas`, `plotly`, `openpyxl`, `xlsxwriter`. Die Versionen sind als Bereich angegeben.
- Ein aktueller Browser. Die beschriebene Aufrufform ist Windows PowerShell (`py`).

```powershell
py -3 -m pip install -r requirements.txt
```

In denselben Interpreter installieren, mit dem das Skript startet (`py -3 -m pip` oder `python -m pip` in einer virtuellen Umgebung). Ein Paket einer anderen Python-Version ist dort nicht sichtbar.

### Schnellstart

```powershell
py -3 .\visualize_liefertermine_dashboard_v9_bilingual.py ".\workbook.xlsx"
```

Ohne Positionsargument lautet der Standarddateiname `Liefertermine Fahrgestelle gesamt_updated.xlsx`. Das ist nur ein Name im Skript. Die Arbeitsmappe nicht einchecken.

```powershell
py -3 .\visualize_liefertermine_dashboard_v9_bilingual.py ".\workbook.xlsx" --no-open
py -3 .\visualize_liefertermine_dashboard_v9_bilingual.py ".\workbook.xlsx" --html ".\Liefertermine_Dashboard.html" --quality ".\dashboard_data_quality.xlsx" --log ".\dashboard_run.log"
```

`--no-open` öffnet den Browser nicht. `--html`, `--quality` und `--log` setzen die drei Ausgabepfade.

Meldet Python `No module named 'plotly'`, ist der gestartete Interpreter nicht der, in den `pip install` installiert hat. Prüfung:

```powershell
py -3 -c "import sys; print(sys.executable)"
py -3 -c "import plotly, pandas, openpyxl; print('OK')"
```

### Hinweise

- Die erzeugte HTML-Datei enthält die Zeilen der Arbeitsmappe. HTML, Qualitätsmappe und Protokoll sind Geschäftsdaten.
- Vor einer Weitergabe des Quelltexts fest eingetragene Pfade, Namen, Adressen und interne Kennungen entfernen, soweit vorhanden. Die Skripte enthalten Blattnamen und Spaltenaliase dieser Fahrgestellmappe.
- Ausgeführt wird V9. Ältere Dateien dienen dem Vergleich und können bei Filtern und Risikoklassen abweichen.
- Im Repository liegt keine Lizenzdatei. Ohne Freigabe der Organisation keine hinzufügen.
- Das Werkzeug schreibt nicht nach SAP zurück und ändert die Quellarbeitsmappe nicht.

<a id="readme-zh"></a>

## 中文

### 概述

这些脚本读取本地 Excel 中的 Liefertermin 与 SOP 数据，并生成一份自包含的 HTML、一份数据质量工作簿和一份运行日志。源工作簿以只读方式打开，不会被修改。Plotly 被嵌入 HTML，因此可以通过 `file:///` 路径打开，不需要 Web 服务器，也不会把数据发送到本机以外。

请使用 `visualize_liefertermine_dashboard_v9_bilingual.py`。其 `APP_NAME` 为 `Chassis Liefertermine Dashboard V9`。目录中仍保留较早副本（`v2` 至 `v8`、`v7_bilingual_fixed` 以及无版本号脚本）。`repair_v7_bilingual.py` 用于改写损坏的 V7 源文件，它本身不是仪表板。仓库中没有 `LICENSE` 文件。

### 功能

V9 识别 PSP（`psp element`、`projekt`、`projektnummer`）、Liefertermin（`liefertermin`、`liefertermin azg`、`delivery date`）、Hersteller（`hersteller`、`manufacturer`、`lieferant`）、Auftrag 和已交付状态的列名别名。表头在前 30 行内查找。脚本中的命名工作表包括底盘核心表，以及 `Review_NewProjects`、`SOP_Changes` 和 `Automation_Log`。其他工作表按表头分类。

Liefertermin 可以是 Excel 日期、`DD.MM.YYYY`、`DD/MM/YYYY`、`YYYY-MM-DD`、日历周（`KW`）或文本 `am Lager`。`am Lager` 仍可在明细筛选中查看，默认不计入 KPI 范围。

V9 按 `Differenz` 划分且互斥的风险等级：

- 缺值：`无法判断`
- `Differenz <= -14`：`严重延期`
- `-14 < Differenz <= 30`：`准时`
- `Differenz > 30`：`严重过早`

页面语言为 Deutsch 时使用对应德文标签。语言开关为 `中文` 或 `Deutsch`。

页面可筛选 Liefertermin 范围（未来、空白、`am Lager` 或其组合）、Bestellung（`纯数字`、`Beistellung`、`其他/空白`）、Differenz 区间和 Liefertermin 日期区间。一旦设置日期区间，空白日期和 `am Lager` 会被排除。KPI、图表和表格随筛选更新。图表包括各工作表数量、Hersteller、Liefertermin 与 SOP 的月度分布、Differenz、风险、Liefertermin 与 SOP 散点、未来 12 个月计划，以及 SOP 变化。点击图表元素会列出对应行。

默认输出位于所选 HTML 路径旁：

- `Liefertermine_Dashboard.html`
- `dashboard_data_quality.xlsx`
- `dashboard_run.log`

### 仓库结构

```text
visualize_liefertermine_dashboard_v9_bilingual.py   当前仪表板
visualize_liefertermine_dashboard_v8_bilingual.py   较早的双语副本
visualize_liefertermine_dashboard_v7_bilingual.py
visualize_liefertermine_dashboard_v7_bilingual_fixed.py
visualize_liefertermine_dashboard_v2.py … v6.py
visualize_liefertermine_dashboard.py
repair_v7_bilingual.py
requirements.txt
.gitignore
README.md
```

`.gitignore` 排除工作簿、CSV、PDF、HTML、日志，以及 `Liefertermine*`、`dashboard_data_quality*`、`dashboard_run*` 等名称。业务文件不得进入 Git。

### 环境要求

- Python 3，以及 `requirements.txt` 中的包：`pandas`、`plotly`、`openpyxl`、`xlsxwriter`。版本以范围表示，没有固定到单一发行版。
- 现代浏览器。文档中的命令形式是 Windows PowerShell（`py`）。

```powershell
py -3 -m pip install -r requirements.txt
```

依赖必须安装到实际运行脚本的解释器中（`py -3 -m pip`，或虚拟环境内的 `python -m pip`）。安装到另一个 Python 版本的包，当前解释器看不到。

### 快速开始

```powershell
py -3 .\visualize_liefertermine_dashboard_v9_bilingual.py ".\workbook.xlsx"
```

省略位置参数时，默认文件名为 `Liefertermine Fahrgestelle gesamt_updated.xlsx`。这只是脚本中的文件名。不要提交该工作簿。

```powershell
py -3 .\visualize_liefertermine_dashboard_v9_bilingual.py ".\workbook.xlsx" --no-open
py -3 .\visualize_liefertermine_dashboard_v9_bilingual.py ".\workbook.xlsx" --html ".\Liefertermine_Dashboard.html" --quality ".\dashboard_data_quality.xlsx" --log ".\dashboard_run.log"
```

`--no-open` 不打开浏览器。`--html`、`--quality` 和 `--log` 分别指定三个输出路径。

若 Python 报告 `No module named 'plotly'`，说明运行脚本的解释器不是执行 `pip install` 的那个。可检查：

```powershell
py -3 -c "import sys; print(sys.executable)"
py -3 -c "import plotly, pandas, openpyxl; print('OK')"
```

### 说明

- 生成的 HTML 含有工作簿中的行。HTML、质量工作簿和日志都属于业务数据。
- 对外分享源代码之前，应删除其中硬编码的路径、姓名、地址和内部标识（如果存在）。脚本中带有该底盘工作簿使用的工作表名和列别名。
- 应运行 V9。旧文件仅供对照，筛选和风险分级可能不一致。
- 仓库中没有许可证文件。未经组织批准，不要自行添加。
- 本工具不回写 SAP，也不修改源工作簿。

---

### 旧版中文详细说明（保留）

## 中文

### 1. 项目用途

本程序使用 Python 读取本地 Excel 中的 Liefertermin 和 SOP 数据，并生成可在浏览器中打开的交互式 HTML 仪表板。源 Excel 采用只读方式打开，不会被修改，所有处理均在本机完成。

主要功能：

- 自动识别工作表、表头和真实数据范围
- 兼容 PSP、Liefertermin、SOP、Hersteller 等不同字段名称
- 避免读取因残留格式导致的约 104 万行空白区域
- 默认分析未来 Liefertermin 或 Liefertermin 空白的项目
- 可选择查看 `am Lager` 项目
- 顶部全局筛选 Liefertermin、Bestellung/Beistellung 和 Differenz
- KPI、图表和明细随筛选条件动态更新
- 图表下钻：点击柱形、饼图扇区、散点或直方图区间后显示对应项目
- 输出本地数据质量报告和运行日志

### 2. 数据安全和 Git 上传规则

以下内容**不得上传**到 Git：

- Excel、CSV、PDF 或其他业务数据
- 生成的 HTML 仪表板
- 运行日志和错误日志
- 备份文件和导出文件
- 包含 PSP、Auftrag、Bestellung、FIN、Liefertermin、供应商或联系人信息的文件
- 密码、Token、证书、密钥和本地配置

本仓库提供的 `.gitignore` 已默认排除上述文件类型和常见业务文件名。

每次上传前执行：

```powershell
git status --short
git diff --cached
```

建议只添加通用源代码和文档：

```powershell
git add .gitignore README.md requirements.txt visualize_liefertermine_dashboard_v7_bilingual.py
git status --short
```

如果敏感文件已经被 Git 跟踪，仅添加 `.gitignore` 不够。需要从 Git 索引中移除：

```powershell
git rm --cached "文件名.xlsx"
git commit -m "Remove local business data from repository"
```

如果敏感文件已经推送到远程仓库，还需要清理 Git 历史。如果泄露的是密码、Token 或密钥，应立即作废并更换。

### 3. 环境要求

推荐环境：

- Windows 10 或 Windows 11
- Python 3.13
- Microsoft Edge、Google Chrome 或其他现代浏览器

安装依赖：

```powershell
py -3.13 -m pip install -r requirements.txt
```

建议始终使用 `python -m pip` 或 `py -3.13 -m pip`。这样可以确保依赖安装到实际运行脚本的 Python 环境中。

检查 Python 路径：

```powershell
py -3.13 -c "import sys; print(sys.executable)"
py -3.13 -m pip show plotly
```

你遇到的情况是：

- `pip install plotly` 将 Plotly 安装到了 Python 3.13
- 第一次运行却明确调用了 `python3.12.exe`
- 因此 Python 3.12 找不到 Python 3.13 环境中的 Plotly

使用 `py -3.13` 后程序正常运行，说明代码和 Plotly 本身没有问题，问题来自 Python 解释器不一致。

### 4. 安装

```powershell
cd C:\visualizeLT
py -3.13 -m pip install -r requirements.txt
```

也可以使用独立虚拟环境：

```powershell
cd C:\visualizeLT
py -3.13 -m venv .venv
.\ .venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

### 5. 运行

推荐运行中德双语版本：

```powershell
py -3.13 .\visualize_liefertermine_dashboard_v7_bilingual.py `
  ".\Liefertermine Fahrgestelle gesamt_updated.xlsx"
```

使用虚拟环境时：

```powershell
python .\visualize_liefertermine_dashboard_v7_bilingual.py `
  ".\Liefertermine Fahrgestelle gesamt_updated.xlsx"
```

程序默认生成：

- `Liefertermine_Dashboard.html`
- `dashboard_data_quality.xlsx`
- `dashboard_run.log`

这些文件都已由 `.gitignore` 排除，不会被正常加入 Git。

只生成、不自动打开浏览器：

```powershell
py -3.13 .\visualize_liefertermine_dashboard_v7_bilingual.py `
  ".\Liefertermine Fahrgestelle gesamt_updated.xlsx" `
  --no-open
```

指定输出路径：

```powershell
py -3.13 .\visualize_liefertermine_dashboard_v7_bilingual.py `
  ".\Liefertermine Fahrgestelle gesamt_updated.xlsx" `
  --html ".\Liefertermine_Dashboard.html" `
  --quality ".\dashboard_data_quality.xlsx" `
  --log ".\dashboard_run.log"
```

### 6. `No module named 'plotly'` 的解决方法

安装依赖和运行脚本必须使用同一个 Python 版本：

```powershell
py -3.13 -m pip install plotly pandas openpyxl xlsxwriter
py -3.13 .\visualize_liefertermine_dashboard_v7_bilingual.py
```

检查环境：

```powershell
py -0p
py -3.13 -c "import sys; print(sys.executable)"
py -3.13 -c "import plotly, pandas, openpyxl; print('OK')"
```

不要混用：

```powershell
pip install plotly
C:\...\python3.12.exe script.py
```

因为 `pip` 可能属于 Python 3.13，而脚本却由 Python 3.12 执行。

### 7. 本地 HTML 说明

生成的 HTML 内嵌了数据和 Plotly 组件，不需要读取外部 JSON，不需要启动本地服务器，也不需要连接互联网。可以直接通过浏览器打开本地 `file:///` 路径。
