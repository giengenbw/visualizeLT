# Chassis Liefertermine Dashboard

> **Deutsch und 中文 | Lokales, interaktives Excel-Dashboard**

Dieses Repository enthält ausschließlich den **Programcode und die allgemeine Dokumentation** für ein lokal ausgeführtes Dashboard. Geschäftliche Excel-Dateien, generierte HTML-Berichte, Logs, Backups und andere Unternehmensdaten dürfen nicht in das Repository hochgeladen werden.

本仓库仅用于保存**程序源代码和通用文档**。业务 Excel、生成的 HTML 仪表板、日志、备份以及其他公司数据不得上传到 Git 仓库。

---

## Deutsch

### 1. Zweck

Das Python-Programm liest eine lokale Excel-Arbeitsmappe mit Liefertermin- und SOP-Daten ein und erzeugt ein interaktives HTML-Dashboard. Die Quelldatei wird nur gelesen und nicht verändert. Die Verarbeitung erfolgt vollständig lokal.

Wesentliche Funktionen:

- automatische Erkennung von Tabellenblättern, Kopfzeilen und tatsächlichen Datenbereichen
- Erkennung unterschiedlicher Bezeichnungen für PSP, Liefertermin, SOP und Hersteller
- Schutz vor formatierten Leerbereichen bis Zeile 1.048.576
- Auswertung von zukünftigem oder leerem Liefertermin
- optionale Anzeige von `am Lager`
- globale Filter für Liefertermin, Bestellung/Beistellung und Differenz
- dynamische Aktualisierung von KPI-Karten, Diagrammen und Detailtabellen
- Drill-down: Klick auf Balken, Kreisdiagramm-Segment, Punkt oder Histogramm-Bereich zeigt die zugehörigen Projekte
- lokale Ausgabe eines Datenqualitätsberichts und eines Laufzeitprotokolls

### 2. Datenschutz und Repository-Regeln

Folgende Dateien **dürfen nicht** in Git eingecheckt werden:

- Excel-, CSV-, PDF- oder sonstige Geschäftsdaten
- generierte HTML-Dashboards
- Laufzeitprotokolle und Fehlerlogs
- Backups und Exporte
- Dateien mit PSP, Auftrag, Bestellung, FIN, Liefertermin, Lieferant oder Ansprechpartner
- Zugangsdaten, Schlüssel, Tokens oder lokale Konfigurationen

Die mitgelieferte `.gitignore` sperrt diese Dateitypen und typische lokale Dateinamen standardmäßig.

Vor jedem Push prüfen:

```powershell
git status --short
git diff --cached
```

Nur allgemein verwendbaren Quellcode und Dokumentation hinzufügen, zum Beispiel:

```powershell
git add .gitignore README.md requirements.txt visualize_liefertermine_dashboard_v7_bilingual.py
git status --short
```

Falls eine sensible Datei bereits einmal zu Git hinzugefügt wurde, reicht `.gitignore` allein nicht aus. Die Datei muss aus dem Git-Index entfernt werden:

```powershell
git rm --cached "Dateiname.xlsx"
git commit -m "Remove local business data from repository"
```

Wenn die Datei bereits gepusht wurde, muss zusätzlich die Git-Historie bereinigt und gegebenenfalls ein Geheimnis oder Zugriffstoken ersetzt werden.

### 3. Voraussetzungen

Empfohlen:

- Windows 10 oder Windows 11
- Python 3.13
- Microsoft Edge, Google Chrome oder ein anderer moderner Browser

Abhängigkeiten installieren:

```powershell
py -3.13 -m pip install -r requirements.txt
```

Wichtig: Immer `python -m pip` beziehungsweise `py -3.13 -m pip` verwenden. Dadurch werden Pakete in genau die Python-Version installiert, mit der das Programm gestartet wird.

Beispiel für unterschiedliche Python-Versionen:

```powershell
py -3.13 -c "import sys; print(sys.executable)"
py -3.13 -m pip show plotly
```

Der Befehl `pip install plotly` kann ein Paket für Python 3.13 installieren, während ein direkter Aufruf von `python3.12.exe` Python 3.12 verwendet. In diesem Fall findet Python 3.12 das für Python 3.13 installierte Paket nicht.

### 4. Installation

```powershell
cd C:\visualizeLT
py -3.13 -m pip install -r requirements.txt
```

Optional kann eine virtuelle Umgebung verwendet werden:

```powershell
cd C:\visualizeLT
py -3.13 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

### 5. Ausführung

Beispiel mit der bilingualen Version:

```powershell
py -3.13 .\visualize_liefertermine_dashboard_v7_bilingual.py `
  ".\Liefertermine Fahrgestelle gesamt_updated.xlsx"
```

Bei Verwendung einer virtuellen Umgebung:

```powershell
python .\visualize_liefertermine_dashboard_v7_bilingual.py `
  ".\Liefertermine Fahrgestelle gesamt_updated.xlsx"
```

Das Programm erzeugt standardmäßig lokal:

- `Liefertermine_Dashboard.html`
- `dashboard_data_quality.xlsx`
- `dashboard_run.log`

Diese Ausgabedateien werden durch `.gitignore` ausgeschlossen.

Dashboard erzeugen, aber nicht automatisch öffnen:

```powershell
py -3.13 .\visualize_liefertermine_dashboard_v7_bilingual.py `
  ".\Liefertermine Fahrgestelle gesamt_updated.xlsx" `
  --no-open
```

Eigene Ausgabepfade:

```powershell
py -3.13 .\visualize_liefertermine_dashboard_v7_bilingual.py `
  ".\Liefertermine Fahrgestelle gesamt_updated.xlsx" `
  --html ".\Liefertermine_Dashboard.html" `
  --quality ".\dashboard_data_quality.xlsx" `
  --log ".\dashboard_run.log"
```

### 6. Fehlerbehebung: `ModuleNotFoundError: No module named 'plotly'`

Installiertes Paket und gestartete Python-Version müssen identisch sein.

Richtig:

```powershell
py -3.13 -m pip install plotly pandas openpyxl xlsxwriter
py -3.13 .\visualize_liefertermine_dashboard_v7_bilingual.py
```

Python-Interpreter prüfen:

```powershell
py -0p
py -3.13 -c "import sys; print(sys.executable)"
py -3.13 -c "import plotly, pandas, openpyxl; print('OK')"
```

Nicht empfohlen:

```powershell
pip install plotly
C:\...\python3.12.exe script.py
```

Dabei kann `pip` zu Python 3.13 gehören, während das Skript mit Python 3.12 gestartet wird.

### 7. Lokaler Betrieb

Das generierte Dashboard ist eine eigenständige HTML-Datei. Die Daten und Plotly-Komponenten werden in die HTML-Datei eingebettet. Das Dashboard kann daher direkt über einen lokalen `file:///`-Pfad geöffnet werden. Es ist kein Webserver und keine Datenübertragung erforderlich.

---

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
.\.venv\Scripts\Activate.ps1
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

---

## Repository-Inhalt / 仓库建议内容

建议公开或内部共享仓库中只保留：

```text
.gitignore
README.md
requirements.txt
visualize_liefertermine_dashboard_v7_bilingual.py
```

可选保留不含业务数据的历史代码版本，但建议只维护一个明确的主版本，避免误用旧脚本。

## Sicherheitshinweis / 安全提醒

Quellcode kann ebenfalls vertrauliche Bezeichnungen enthalten. Vor dem Upload müssen fest codierte Netzlaufwerke, Benutzernamen, E-Mail-Adressen, Lieferantennamen, Projektbezeichnungen und interne Identifikatoren entfernt oder durch neutrale Beispiele ersetzt werden.

源代码本身也可能包含敏感名称。上传前应检查并删除或替换硬编码的网络路径、用户名、邮箱、供应商名称、项目名称及内部编号。

## Lizenz / 许可证

Vor einer Veröffentlichung muss geklärt werden, welche Lizenz durch das Unternehmen erlaubt ist. Ohne Freigabe sollte keine öffentliche Open-Source-Lizenz hinzugefügt werden.

公开发布前应先确认公司允许使用的许可证。未经批准，不建议自行添加开源许可证。
