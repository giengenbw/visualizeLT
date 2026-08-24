#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Local interactive dashboard for Liefertermine Fahrgestelle workbooks.

The source workbook is opened read-only. No data is uploaded and the source file
is never modified. Outputs are written beside the selected HTML file.
"""
from __future__ import annotations

import argparse
import datetime as dt
import html
import logging
import json
import re
import sys
import webbrowser
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple
from xml.etree.ElementTree import iterparse

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from plotly.offline import plot, get_plotlyjs

APP_NAME = "Chassis Liefertermine Dashboard V7 Bilingual Fixed"
CORE_SHEETS = {"Liefertermine Fgst.", "München", "Koblenz BAAINBw", "69xLF10 BaWü"}
SPECIAL_SHEETS = {"Review_NewProjects", "SOP_Changes", "Automation_Log"}
FOCUS_SHEETS = CORE_SHEETS | SPECIAL_SHEETS
PSP_ALIASES = ["psp element", "pspelement", "projekt", "projektnummer"]
LT_ALIASES = ["liefertermin", "liefertermin azg", "liefertermine", "delivery date"]
HERSTELLER_ALIASES = ["hersteller", "manufacturer", "lieferant"]
AUFTRAG_ALIASES = ["auftrag", "auftragsnr", "auftragsnummer", "bestellung"]
DELIVERED_ALIASES = ["fahrgestell geliefert am", "geliefert am", "ausgeliefert", "lieferstatus"]
RISK_ORDER = ["严重延期", "较晚", "准时", "较早", "严重过早", "无法判断"]
RISK_COLORS = {"严重延期":"#b91c1c", "较晚":"#ef4444", "准时":"#22c55e", "较早":"#3b82f6", "严重过早":"#8b5cf6", "无法判断":"#94a3b8"}


def norm(v: Any) -> str:
    if v is None:
        return ""
    s = re.sub(r"\s+", " ", str(v).replace("\xa0", " ").replace("_", " ").replace("-", " ").strip().lower())
    return re.sub(r"[^0-9a-zäöüß /().]+", "", s)


def text(v: Any) -> str:
    return "" if v is None else re.sub(r"\s+", " ", str(v).replace("\xa0", " ").strip())


def unique_headers(values: Sequence[Any]) -> List[str]:
    out, seen = [], Counter()
    for i, v in enumerate(values, 1):
        base = text(v) or f"Unnamed_{i}"
        seen[base] += 1
        out.append(base if seen[base] == 1 else f"{base}__{seen[base]}")
    return out


def parse_header_date(value: Any) -> Optional[dt.date]:
    s = text(value)
    matches = re.findall(r"(?<!\d)(\d{1,2})[./-](\d{1,2})(?:[./-](\d{2,4}))?(?!\d)", s)
    if not matches:
        return None
    d, m, y = matches[-1]
    year = int(y) if y else dt.date.today().year
    if year < 100:
        year += 2000
    try:
        return dt.date(year, int(m), int(d))
    except ValueError:
        return None


def parse_date(value: Any) -> Tuple[Optional[pd.Timestamp], str]:
    if value is None or value == "":
        return None, "empty"
    if isinstance(value, pd.Timestamp):
        return value.normalize(), "date"
    if isinstance(value, dt.datetime):
        return pd.Timestamp(value.date()), "date"
    if isinstance(value, dt.date):
        return pd.Timestamp(value), "date"
    if isinstance(value, (int, float)) and 1 <= float(value) <= 80000:
        try:
            return pd.Timestamp("1899-12-30") + pd.to_timedelta(float(value), unit="D"), "excel_serial"
        except Exception:
            pass
    s = text(value)
    low = s.lower()
    if not s:
        return None, "empty"
    if "am lager" in low:
        return None, "am_lager"
    kw = re.search(r"\bkw\s*([0-5]?\d)\s*[./-]?\s*(20\d{2})\b", low)
    if kw:
        try:
            return pd.Timestamp(dt.date.fromisocalendar(int(kw.group(2)), int(kw.group(1)), 1)), "calendar_week"
        except ValueError:
            return None, "invalid_kw"
    patterns = [
        r"(?<!\d)(\d{1,2})[.]\s*(\d{1,2})[.]\s*(20\d{2})(?!\d)",
        r"(?<!\d)(\d{1,2})[/](\d{1,2})[/](20\d{2})(?!\d)",
        r"(?<!\d)(20\d{2})-(\d{1,2})-(\d{1,2})(?!\d)",
    ]
    for idx, pat in enumerate(patterns):
        m = re.search(pat, s)
        if m:
            try:
                if idx == 2:
                    y, mo, d = map(int, m.groups())
                else:
                    d, mo, y = map(int, m.groups())
                return pd.Timestamp(dt.date(y, mo, d)), "text_date" if m.group(0) == s else "date_with_note"
            except ValueError:
                return None, "invalid_date"
    if re.fullmatch(r"20\d{2}", s):
        return None, "year_only"
    return None, "unparsed"


def find_col(headers: Sequence[str], aliases: Iterable[str], contains: bool = True) -> Optional[int]:
    nh = [norm(h) for h in headers]
    na = [norm(a) for a in aliases]
    for alias in na:
        for i, h in enumerate(nh):
            if h == alias:
                return i
    if contains:
        for alias in na:
            for i, h in enumerate(nh):
                if alias and alias in h:
                    return i
    return None


def sop_columns(headers: Sequence[str]) -> List[Tuple[int, Optional[dt.date], str]]:
    cols = []
    for i, h in enumerate(headers):
        n = norm(h)
        if re.search(r"\bsop\b", n) or n.startswith("sop"):
            cols.append((i, parse_header_date(h), h))
    return cols


def select_sop(headers: Sequence[str]) -> Tuple[Optional[int], Optional[int], Optional[int], List[str]]:
    cols = sop_columns(headers)
    issues = []
    if not cols:
        return None, None, None, ["未识别到 SOP 列"]
    dated = sorted([x for x in cols if x[1]], key=lambda x: (x[1], x[0]), reverse=True)
    undated = sorted([x for x in cols if not x[1]], key=lambda x: x[0], reverse=True)
    ordered = dated + undated
    current = ordered[0][0]
    previous = ordered[1][0] if len(ordered) > 1 else None
    if undated:
        issues.append("存在无日期 SOP 表头: " + ", ".join(x[2] for x in undated))
    diff_candidates = [i for i, h in enumerate(headers) if "differenz" in norm(h)]
    right = [i for i in diff_candidates if i > current]
    diff = min(right, key=lambda i: i-current) if right else (diff_candidates[-1] if diff_candidates else None)
    return current, previous, diff, issues


def true_sheet_bounds(xlsx: Path) -> Dict[str, Tuple[int, int]]:
    """Read worksheet XML and determine last row/column with an actual value/formula."""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    relns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    pkgrel = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    bounds: Dict[str, Tuple[int, int]] = {}
    with zipfile.ZipFile(xlsx) as z:
        wb = __import__("xml.etree.ElementTree", fromlist=["ElementTree"]).parse(z.open("xl/workbook.xml")).getroot()
        relroot = __import__("xml.etree.ElementTree", fromlist=["ElementTree"]).parse(z.open("xl/_rels/workbook.xml.rels")).getroot()
        rels = {r.attrib["Id"]: r.attrib["Target"] for r in relroot.findall(pkgrel + "Relationship")}
        for sh in wb.find(ns + "sheets"):
            name = sh.attrib["name"]
            target = rels[sh.attrib[relns + "id"]]
            member = target.lstrip("/") if target.startswith("xl/") else "xl/" + target.lstrip("/")
            max_r = max_c = 0
            with z.open(member) as f:
                for event, elem in iterparse(f, events=("end",)):
                    if elem.tag == ns + "c":
                        has_value = elem.find(ns + "v") is not None or elem.find(ns + "f") is not None or elem.attrib.get("t") == "inlineStr"
                        if has_value:
                            ref = elem.attrib.get("r", "A1")
                            m = re.match(r"([A-Z]+)(\d+)", ref)
                            if m:
                                col = 0
                                for ch in m.group(1): col = col * 26 + ord(ch) - 64
                                max_c, max_r = max(max_c, col), max(max_r, int(m.group(2)))
                    elem.clear()
            bounds[name] = (max_r, max_c)
    return bounds


def choose_header(rows: List[List[Any]]) -> Tuple[int, List[str], float]:
    best = (0, [], -1.0)
    keywords = ["psp", "projekt", "liefertermin", "sop", "hersteller", "auftrag", "status", "zeitpunkt"]
    for ridx, row in enumerate(rows[:30]):
        vals = [text(x) for x in row]
        nonempty = sum(bool(x) for x in vals)
        hits = sum(any(k in norm(x) for k in keywords) for x in vals)
        score = hits * 5 + min(nonempty, 20) - ridx * 0.05
        if score > best[2]:
            best = (ridx, unique_headers(vals), score)
    return best


def classify_sheet(name: str, headers: Sequence[str]) -> str:
    if name in CORE_SHEETS: return "核心底盘表"
    if name == "Review_NewProjects": return "新项目复核"
    if name == "SOP_Changes": return "SOP 变化记录"
    if name == "Automation_Log": return "自动化日志"
    n = " ".join(norm(h) for h in headers)
    if ("psp" in n or "projekt" in n) and ("liefertermin" in n or "delivery date" in n): return "独立项目表"
    if "zeitpunkt" in n or "log" in name.lower(): return "日志/键值表"
    if "liefertermin" in n or "sop" in n: return "独立计划表"
    return "其他独立结构"


def risk(diff: Any) -> str:
    if pd.isna(diff): return "无法判断"
    d = float(diff)
    if d <= -14: return "严重延期"
    if d <= -1: return "较晚"
    if d <= 14: return "准时"
    if d <= 30: return "较早"
    return "严重过早"


def delivered_status(value: Any) -> bool:
    s = norm(value)
    if not s: return False
    if "nicht ausgeliefert" in s or "未交付" in s: return False
    return any(x in s for x in ["ausgeliefert", "geliefert", "erhalten am", "angeliefert"])


def make_table(df: pd.DataFrame, table_id: str, max_rows: int = 2000) -> str:
    if df.empty: return '<p class="empty">无数据</p>'
    view = df.head(max_rows).copy()
    for c in view.columns:
        view[c] = view[c].map(lambda x: "" if pd.isna(x) else str(x))
    raw = view.to_html(index=False, escape=True, table_id=table_id, classes="data-table")
    return f'<input class="search" placeholder="筛选表格..." onkeyup="filterTable(\'{table_id}\',this.value)">{raw}' + (f'<p>仅显示前 {max_rows} 行。</p>' if len(df)>max_rows else "")


def chart_div(fig, include_js=False) -> str:
    fig.update_layout(template="plotly_white", margin=dict(l=45,r=25,t=55,b=45), font=dict(family="Arial, Microsoft YaHei"))
    return plot(fig, output_type="div", include_plotlyjs=True if include_js else False, config={"responsive":True, "displaylogo":False})


def write_quality_xlsx(path: Path, quality: pd.DataFrame, recognition: pd.DataFrame, errors: pd.DataFrame) -> None:
    # XlsxWriter is used only for the new diagnostic workbook; the source is read by openpyxl.
    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        for name, df in [("Data_Quality", quality), ("Sheet_Recognition", recognition), ("Processing_Errors", errors)]:
            out = df if not df.empty else pd.DataFrame({"Info": ["Keine Daten"]})
            out.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            wb = writer.book
            header = wb.add_format({"bold": True, "font_color": "white", "bg_color": "#1F4E78", "text_wrap": True, "valign": "top"})
            body = wb.add_format({"text_wrap": True, "valign": "top"})
            for col, label in enumerate(out.columns):
                ws.write(0, col, label, header)
                sample = [len(text(x)) for x in out.iloc[:150, col]]
                width = min(60, max([12, len(str(label)) + 2] + sample))
                ws.set_column(col, col, width, body)
            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, len(out), len(out.columns) - 1)

def analyze(input_file: Path, output_html: Path, quality_xlsx: Path) -> Dict[str, Any]:
    bounds = true_sheet_bounds(input_file)
    wb = load_workbook(input_file, read_only=True, data_only=True, keep_links=False)
    projects, quality, recognition, errors = [], [], [], []
    specials: Dict[str,pd.DataFrame] = {}
    today = pd.Timestamp.today().normalize()
    try:
        for ws in wb.worksheets:
            try:
                max_r,max_c=bounds.get(ws.title,(0,0))
                if max_r==0 or max_c==0:
                    recognition.append({"Sheet":ws.title,"Kategorie":"空表","真实行数":0,"真实列数":0,"表头行":"","PSP":"","Liefertermin":"","当前SOP":"","上次SOP":"","Differenz":"","状态":"跳过"}); continue
                ws._max_row=max_r; ws._max_column=max_c
                preview=[list(r) for r in ws.iter_rows(min_row=1,max_row=min(max_r,30),max_col=max_c,values_only=True)]
                hrow,headers,score=choose_header(preview)
                data=[]
                for row in ws.iter_rows(min_row=hrow+2,max_row=max_r,max_col=max_c,values_only=True):
                    vals=list(row)
                    if any(v not in (None,"") for v in vals): data.append(vals)
                df=pd.DataFrame(data,columns=headers)
                cat=classify_sheet(ws.title,headers)
                psp_i=find_col(headers,PSP_ALIASES); lt_i=find_col(headers,LT_ALIASES); her_i=find_col(headers,HERSTELLER_ALIASES)
                order_i=find_col(headers,AUFTRAG_ALIASES); such_i=find_col(headers,["suchbegriff","suchbezeichnung","description"],True); bestellung_i=find_col(headers,["bestellung beistellung","bestellung"],True); delivered_i=find_col(headers,DELIVERED_ALIASES)
                sop_i,prev_i,diff_i,sop_issues=select_sop(headers)
                rec={"Sheet":ws.title,"Kategorie":cat,"真实行数":max_r,"真实列数":max_c,"表头行":hrow+1,
                     "PSP":headers[psp_i] if psp_i is not None else "","Liefertermin":headers[lt_i] if lt_i is not None else "",
                     "当前SOP":headers[sop_i] if sop_i is not None else "","上次SOP":headers[prev_i] if prev_i is not None else "",
                     "Differenz":headers[diff_i] if diff_i is not None else "","状态":"成功"}
                recognition.append(rec)
                for issue in sop_issues: quality.append({"Sheet":ws.title,"Excel_Row":hrow+1,"PSP":"","字段":"SOP表头","问题":issue,"原始值":""})
                if ws.title in SPECIAL_SHEETS:
                    specials[ws.title]=df.copy(); continue
                # Only project-like sheets feed overall project KPIs. Other structures remain independent.
                if psp_i is None or (lt_i is None and sop_i is None):
                    continue
                for j,row in df.iterrows():
                    psp=text(row.iloc[psp_i])
                    if not psp: continue
                    lt,lt_kind=parse_date(row.iloc[lt_i]) if lt_i is not None else (None,"missing_column")
                    sop,sop_kind=parse_date(row.iloc[sop_i]) if sop_i is not None else (None,"missing_column")
                    prev,prev_kind=parse_date(row.iloc[prev_i]) if prev_i is not None else (None,"missing_column")
                    d=(sop-lt).days if sop is not None and lt is not None else None
                    change=(sop-prev).days if sop is not None and prev is not None else None
                    for field,kind,raw in [("Liefertermin",lt_kind,row.iloc[lt_i] if lt_i is not None else ""),("SOP",sop_kind,row.iloc[sop_i] if sop_i is not None else "")]:
                        if kind not in ("date","excel_serial","text_date"):
                            quality.append({"Sheet":ws.title,"Excel_Row":j+hrow+2,"PSP":psp,"字段":field,"问题":kind,"原始值":text(raw)[:250]})
                    projects.append({"Sheet":ws.title,"类别":cat,"Excel_Row":j+hrow+2,"PSP":psp,
                        "Auftrag":text(row.iloc[order_i]) if order_i is not None else "",
                        "Suchbegriff":text(row.iloc[such_i]) if such_i is not None else "",
                        "Bestellung":text(row.iloc[bestellung_i]) if bestellung_i is not None else "",
                        "Bestellung类型":("纯数字" if bestellung_i is not None and re.fullmatch(r"\d+", text(row.iloc[bestellung_i])) else ("Beistellung" if bestellung_i is not None and "beistellung" in norm(row.iloc[bestellung_i]) else "其他/空白")),
                        "Hersteller":text(row.iloc[her_i]) or "未知" if her_i is not None else "未知",
                        "Liefertermin原始值":text(row.iloc[lt_i]) if lt_i is not None else "", "Liefertermin类型":lt_kind,
                        "Liefertermin":lt,"当前SOP":sop,"上次SOP":prev,"Differenz":d,"SOP变化天数":change,"风险等级":risk(d),
                        "已交付":delivered_status(row.iloc[delivered_i]) if delivered_i is not None else False})
            except Exception as exc:
                logging.exception("Sheet failed: %s",ws.title)
                errors.append({"Sheet":ws.title,"Error":repr(exc)})
                recognition.append({"Sheet":ws.title,"Kategorie":"处理失败","真实行数":bounds.get(ws.title,(0,0))[0],"真实列数":bounds.get(ws.title,(0,0))[1],"表头行":"","PSP":"","Liefertermin":"","当前SOP":"","上次SOP":"","Differenz":"","状态":repr(exc)})
    finally:
        wb.close()
    all_pdf=pd.DataFrame(projects); qdf=pd.DataFrame(quality); rdf=pd.DataFrame(recognition); edf=pd.DataFrame(errors)
    write_quality_xlsx(quality_xlsx,qdf,rdf,edf)
    if all_pdf.empty: raise RuntimeError("未能从工作簿中识别任何项目数据。请查看 dashboard_run.log 和数据质量文件。")
    for c in ["Liefertermin","当前SOP","上次SOP"]: all_pdf[c]=pd.to_datetime(all_pdf[c],errors="coerce")
    # V2 scope: KPIs/charts only use future Liefertermin or genuinely blank Liefertermin.
    # 'am Lager' is retained in the filterable detail table, but excluded from KPIs by default.
    all_pdf["Liefertermin筛选"] = all_pdf["Liefertermin类型"].map({"am_lager":"am Lager", "empty":"空白"}).fillna("其他/不可解析")
    all_pdf.loc[all_pdf["Liefertermin"].notna() & (all_pdf["Liefertermin"] > today), "Liefertermin筛选"] = "未来"
    all_pdf.loc[all_pdf["Liefertermin"].notna() & (all_pdf["Liefertermin"] <= today), "Liefertermin筛选"] = "过去/今天"
    pdf=all_pdf[all_pdf["Liefertermin筛选"].isin(["未来","空白"])].copy()
    am_lager_pdf=all_pdf[all_pdf["Liefertermin筛选"]=="am Lager"].copy()
    scope_detail=all_pdf[all_pdf["Liefertermin筛选"].isin(["未来","空白","am Lager"])].copy()
    display_cols=["Sheet","Excel_Row","PSP","Suchbegriff","Auftrag","Bestellung","Bestellung类型","Hersteller","Liefertermin原始值","Liefertermin筛选","Liefertermin","当前SOP","上次SOP","Differenz","SOP变化天数","风险等级","已交付"]
    records=[]
    for _,r in scope_detail.iterrows():
        records.append({
            "Sheet":text(r["Sheet"]),"Excel_Row":int(r["Excel_Row"]),"PSP":text(r["PSP"]),"Suchbegriff":text(r["Suchbegriff"]),"Auftrag":text(r["Auftrag"]),
            "Bestellung":text(r["Bestellung"]),"Bestellung类型":text(r["Bestellung类型"]),"Hersteller":text(r["Hersteller"]),
            "Liefertermin原始值":text(r["Liefertermin原始值"]),"Liefertermin筛选":text(r["Liefertermin筛选"]),
            "Liefertermin":r["Liefertermin"].strftime("%Y-%m-%d") if pd.notna(r["Liefertermin"]) else "",
            "当前SOP":r["当前SOP"].strftime("%Y-%m-%d") if pd.notna(r["当前SOP"]) else "",
            "上次SOP":r["上次SOP"].strftime("%Y-%m-%d") if pd.notna(r["上次SOP"]) else "",
            "Differenz":None if pd.isna(r["Differenz"]) else float(r["Differenz"]),
            "SOP变化天数":None if pd.isna(r["SOP变化天数"]) else float(r["SOP变化天数"]),
            "风险等级":text(r["风险等级"]),"已交付":bool(r["已交付"])
        })
    data_json=json.dumps(records,ensure_ascii=False).replace("</","<\\/")
    quality_html=make_table(qdf,"quality_table")
    recognition_html=make_table(rdf,"recognition_table")
    review_html=make_table(specials.get("Review_NewProjects",pd.DataFrame()),"review_table",1000)
    sop_html=make_table(specials.get("SOP_Changes",pd.DataFrame()),"sop_changes",1000)
    log_html=make_table(specials.get("Automation_Log",pd.DataFrame()),"automation_log",500)
    css="""
    .lang-switch{position:fixed;right:22px;top:14px;z-index:90;background:white;padding:8px 12px;border-radius:10px;box-shadow:0 2px 12px #0002}.lang-switch select{padding:7px;border:1px solid #cbd5e1;border-radius:6px}body{font-family:Arial,'Microsoft YaHei',sans-serif;background:#f3f6fa;color:#172033;margin:0}.wrap{max-width:1500px;margin:auto;padding:24px}h1{margin:0}.sub{color:#64748b}.global-filter{position:sticky;top:0;z-index:50;background:#fff;border-radius:14px;padding:16px;margin:16px 0;box-shadow:0 3px 16px #0002;border-top:5px solid #0f6cbd}.filterbar{display:flex;gap:12px;align-items:center;flex-wrap:wrap}.filterbar select,.filterbar input{padding:9px;border:1px solid #cbd5e1;border-radius:7px;background:white}.filterbar input[type=number]{width:105px}.filterbar button{padding:9px 14px;border:0;border-radius:7px;background:#0f6cbd;color:white;cursor:pointer}.filterbar button.secondary,.secondary{background:#64748b;color:white;border:0;border-radius:7px;padding:9px 14px;cursor:pointer}.drilldown{border-left:6px solid #0f6cbd}.drill-head{display:flex;justify-content:space-between;align-items:flex-start;gap:16px}.chart{cursor:pointer}.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(145px,1fr));gap:12px;margin:18px 0}.cards div{background:white;border-radius:12px;padding:16px;box-shadow:0 2px 10px #0000000d;border-top:4px solid #0f6cbd}.cards b{display:block;color:#64748b}.cards span{font-size:28px;font-weight:700}.section{background:white;border-radius:14px;padding:18px;margin:18px 0;box-shadow:0 2px 12px #0000000b}.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(520px,1fr));gap:16px}.chart{height:470px}.data-table{border-collapse:collapse;width:100%;font-size:12px;display:block;overflow:auto;max-height:650px}.data-table th{position:sticky;top:0;background:#1f4e78;color:white}.data-table th,.data-table td{padding:7px;border-bottom:1px solid #e2e8f0;white-space:nowrap}.data-table tr:hover{background:#eef6ff}.search{padding:9px;width:300px;max-width:90%;margin:0 0 10px;border:1px solid #cbd5e1;border-radius:7px}.empty{color:#94a3b8}@media(max-width:700px){.grid{grid-template-columns:1fr}.wrap{padding:10px}.global-filter{position:static}}
    """
    controls='''<div class="global-filter"><h2 id="filter_title">全局图表筛选</h2><div class="filterbar">
      <label><b id="lbl_lt">Liefertermin:</b></label><select id="g_lt" autocomplete="off"><option value="范围">未来 + 空白（默认）</option><option value="未来">仅未来</option><option value="空白">仅空白</option><option value="am Lager">仅 am Lager</option><option value="全部">未来 + 空白 + am Lager</option></select>
      <label><b id="lbl_best">Bestellung:</b></label><select id="g_best" autocomplete="off"><option value="">全部</option><option value="纯数字">纯数字</option><option value="Beistellung">Beistellung</option><option value="其他/空白">其他/空白</option></select>
      <label><b id="lbl_from">Differenz 从:</b></label><input id="g_min" autocomplete="off" type="number" step="1" placeholder="最小值">
      <label><b id="lbl_to">到:</b></label><input id="g_max" autocomplete="off" type="number" step="1" placeholder="最大值">
      <button id="btn_apply" onclick="applyGlobal()">应用到所有图表</button><button id="btn_reset" class="secondary" onclick="resetGlobal()">重置</button><span id="g_count" class="sub"></span>
    </div><p id="filter_help" class="sub">筛选会同步更新顶部 KPI、所有主要图表、项目明细和风险项目明细。Differenz 只填左侧表示 ≥，只填右侧表示 ≤。</p></div>'''
    cards='''<div class="cards"><div><b id="k_lbl_total">筛选后项目</b><span id="k_total">0</span></div><div><b id="k_lbl_future">未来 Liefertermin</b><span id="k_future">0</span></div><div><b id="k_lbl_blank">Liefertermin 空白</b><span id="k_blank">0</span></div><div><b id="k_lbl_lager">am Lager</b><span id="k_lager">0</span></div><div><b id="k_lbl_delay">延期</b><span id="k_delay">0</span></div><div><b id="k_lbl_severe">严重延期</b><span id="k_severe">0</span></div><div><b id="k_lbl_delivered">已交付</b><span id="k_delivered">0</span></div></div>'''
    chart_ids=[("c_sheet","各 Sheet 项目数量"),("c_maker","各 Hersteller 项目数量"),("c_ltmonth","Liefertermin 月度分布"),("c_sopmonth","SOP 月度分布"),("c_diff","Differenz 分布"),("c_risk","风险等级分布"),("c_scatter","Liefertermin 与 SOP"),("c_plan","未来 12 个月交付计划"),("c_change","当前 SOP 与上一次 SOP 的变化")]
    charts='<div class="grid">'+''.join(f'<div class="section"><div id="{i}" class="chart"></div></div>' for i,_ in chart_ids)+'</div>'
    dynamic_tables='''<div class="section drilldown" id="drill_section"><div class="drill-head"><div><h2 id="drill_title">图表点击明细</h2><p id="drill_hint" class="sub">点击任意饼图扇区、柱形、散点或直方图区间，即可在这里查看对应项目。</p></div><button id="btn_clear" class="secondary" onclick="clearDrilldown()">清除图表选择</button></div><div id="drill_table"><p class="empty">尚未选择图表数据。</p></div></div><div class="section"><h2 id="filtered_title">筛选后的项目明细</h2><div id="filtered_table"></div></div><div class="section"><h2 id="risk_title">筛选后的风险项目明细</h2><div id="risk_dynamic"></div></div>'''
    js=f"""
    const RAW={data_json};
    const RISK_ORDER={json.dumps(RISK_ORDER,ensure_ascii=False)};
    const RISK_COLORS={json.dumps(RISK_COLORS,ensure_ascii=False)};
    const CFG={{responsive:true,displaylogo:false}};
    const LAYOUT={{template:'plotly_white',margin:{{l:50,r:25,t:55,b:60}},font:{{family:'Arial, Microsoft YaHei'}},clickmode:'event+select'}};
    let CURRENT=[];
    let LANG='zh';
    const TR={{zh:{{filter:'全局图表筛选',from:'Differenz 从:',to:'到:',apply:'应用到所有图表',reset:'重置',help:'筛选会同步更新顶部 KPI、所有主要图表、项目明细和风险项目明细。Differenz 只填左侧表示 ≥，只填右侧表示 ≤。',current:'当前筛选',rows:'条',total:'筛选后项目',future:'未来 Liefertermin',blank:'Liefertermin 空白',lager:'am Lager',delay:'延期',severe:'严重延期',delivered:'已交付',drill:'图表点击明细',drillHelp:'点击任意饼图扇区、柱形、散点或直方图区间，即可在这里查看对应项目。',clear:'清除图表选择',filtered:'筛选后的项目明细',risk:'筛选后的风险项目明细',hit:'命中',projects:'个项目',basis:'结果基于当前顶部全局筛选。',none:'尚未选择图表数据。',count:'项目数',interval:'点击区间',days:'天数',unknown:'未知',sheet:'各 Sheet 项目数量',maker:'各 Hersteller 项目数量',ltmonth:'Liefertermin 月度分布',sopmonth:'SOP 月度分布',diff:'Differenz 分布',riskchart:'风险等级分布',scatter:'Liefertermin 与 SOP',plan:'未来 12 个月交付计划',change:'当前 SOP 与上一次 SOP 的变化'}},de:{{filter:'Globale Diagrammfilter',from:'Differenz von:',to:'bis:',apply:'Auf alle Diagramme anwenden',reset:'Zurücksetzen',help:'Die Filter aktualisieren KPIs, Diagramme, Projektdetails und Risikodetails. Nur von bedeutet ≥, nur bis bedeutet ≤.',current:'Aktuell gefiltert',rows:'Datensätze',total:'Gefilterte Projekte',future:'Zukünftiger Liefertermin',blank:'Liefertermin leer',lager:'am Lager',delay:'Verspätet',severe:'Stark verspätet',delivered:'Geliefert',drill:'Diagramm-Details',drillHelp:'Auf ein Segment, einen Balken, einen Punkt oder ein Histogramm-Intervall klicken, um die Projekte anzuzeigen.',clear:'Diagrammauswahl löschen',filtered:'Gefilterte Projektdetails',risk:'Gefilterte Risikoprojekte',hit:'Treffer:',projects:'Projekte',basis:'Das Ergebnis basiert auf dem aktuellen globalen Filter.',none:'Noch keine Diagrammdaten ausgewählt.',count:'Projektanzahl',interval:'Ausgewähltes Intervall',days:'Tage',unknown:'Unbekannt',sheet:'Projektanzahl je Sheet',maker:'Projektanzahl je Hersteller',ltmonth:'Monatliche Verteilung Liefertermin',sopmonth:'Monatliche Verteilung SOP',diff:'Verteilung Differenz',riskchart:'Risikoverteilung',scatter:'Liefertermin und SOP',plan:'Lieferplan der nächsten 12 Monate',change:'Änderung aktueller SOP zum vorherigen SOP'}}}};
    const RISK_DE={{'严重延期':'Stark verspätet','较晚':'Verspätet','准时':'Termingerecht','较早':'Früh','严重过早':'Deutlich zu früh','无法判断':'Nicht beurteilbar'}};
    const COL_DE={{'Sheet':'Sheet','Excel_Row':'Excel-Zeile','PSP':'PSP','Suchbegriff':'Suchbegriff','Auftrag':'Auftrag','Bestellung':'Bestellung','Bestellung类型':'Bestellart','Hersteller':'Hersteller','Liefertermin原始值':'Liefertermin Rohwert','Liefertermin筛选':'Liefertermin-Status','Liefertermin':'Liefertermin','当前SOP':'Aktueller SOP','上次SOP':'Vorheriger SOP','Differenz':'Differenz','SOP变化天数':'SOP-Änderung in Tagen','风险等级':'Risikoklasse','已交付':'Geliefert'}};
    function tr(k){{return TR[LANG][k]||k;}} function riskText(v){{return LANG==='de'?(RISK_DE[v]||v):v;}} function colText(v){{return LANG==='de'?(COL_DE[v]||v):v;}}
    function translateFilterOptions(){{
      const lt=document.getElementById('g_lt');
      const best=document.getElementById('g_best');
      if(!lt || !best) return;
      const ltZh=['未来 + 空白（默认）','仅未来','仅空白','仅 am Lager','未来 + 空白 + am Lager'];
      const ltDe=['Zukunft + leer (Standard)','Nur Zukunft','Nur leer','Nur am Lager','Zukunft + leer + am Lager'];
      const bestZh=['全部','纯数字','Beistellung','其他/空白'];
      const bestDe=['Alle','Nur numerisch','Beistellung','Sonstige/leer'];
      [...lt.options].forEach((o,i)=>o.text=LANG==='de'?ltDe[i]:ltZh[i]);
      [...best.options].forEach((o,i)=>o.text=LANG==='de'?bestDe[i]:bestZh[i]);
      document.getElementById('g_min').placeholder=LANG==='de'?'Minimum':'最小值';
      document.getElementById('g_max').placeholder=LANG==='de'?'Maximum':'最大值';
    }}
    function tx(id,key){{let e=document.getElementById(id);if(e)e.innerText=tr(key);}}
    function setLanguage(v){{LANG=v;document.documentElement.lang=v==='de'?'de':'zh-CN';tx('filter_title','filter');tx('lbl_from','from');tx('lbl_to','to');tx('btn_apply','apply');tx('btn_reset','reset');tx('filter_help','help');tx('k_lbl_total','total');tx('k_lbl_future','future');tx('k_lbl_blank','blank');tx('k_lbl_lager','lager');tx('k_lbl_delay','delay');tx('k_lbl_severe','severe');tx('k_lbl_delivered','delivered');tx('btn_clear','clear');tx('filtered_title','filtered');tx('risk_title','risk');translateFilterOptions();updateAll();}}
    function val(id){{return document.getElementById(id).value;}}
    function selected(){{let lt=val('g_lt'),b=val('g_best'),mn=val('g_min'),mx=val('g_max');return RAW.filter(r=>{{let ok=lt==='范围'?['未来','空白'].includes(r['Liefertermin筛选']):lt==='全部'||r['Liefertermin筛选']===lt;if(ok&&b)ok=r['Bestellung类型']===b;if(ok&&(mn!==''||mx!=='')){{ok=r.Differenz!==null;if(ok&&mn!=='')ok=r.Differenz>=Number(mn);if(ok&&mx!=='')ok=r.Differenz<=Number(mx);}}return ok;}});}}
    function countBy(a,key){{let m={{}};a.forEach(r=>{{let k=r[key]||tr('unknown');m[k]=(m[k]||0)+1;}});return m;}}
    function month(s){{return s?s.slice(0,7):'';}}
    function esc(v){{return String(v??'').replace(/[&<>"']/g,c=>({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}}[c]));}}
    function filterTable(id,q){{
      const table=document.getElementById(id);
      if(!table || !table.tBodies || !table.tBodies.length) return;
      const needle=String(q??'').toLowerCase();
      [...table.tBodies[0].rows].forEach(row=>{{
        row.style.display=row.innerText.toLowerCase().includes(needle)?'':'none';
      }});
    }}
    function bindClick(id,handler){{let el=document.getElementById(id);if(!el||!el.on)return;el.removeAllListeners('plotly_click');el.on('plotly_click',ev=>{{if(ev&&ev.points&&ev.points.length)handler(ev.points[0]);}});}}
    function showDrill(title,rows){{document.getElementById('drill_title').innerText=title;document.getElementById('drill_hint').innerText=tr('hit')+' '+rows.length+' '+tr('projects')+'。'+tr('basis');renderTable('drill_table',rows);document.getElementById('drill_section').scrollIntoView({{behavior:'smooth',block:'start'}});}}
    function clearDrilldown(){{document.getElementById('drill_title').innerText=tr('drill');document.getElementById('drill_hint').innerText=tr('drillHelp');document.getElementById('drill_table').innerHTML='<p class="empty">'+tr('none')+'</p>';['c_sheet','c_maker','c_ltmonth','c_sopmonth','c_diff','c_risk','c_scatter','c_plan','c_change'].forEach(id=>{{try{{Plotly.Fx.hover(id,[]);}}catch(e){{}}}});}}
    function bar(id,m,title,field,extractor){{let x=Object.keys(m).sort(),y=x.map(k=>m[k]);Plotly.react(id,[{{type:'bar',x,y,marker:{{color:'#5b67f1'}},hovertemplate:'%{{x}}<br>'+tr('count')+': %{{y}}<extra></extra>'}}],{{...LAYOUT,title}},CFG);bindClick(id,p=>{{let key=String(p.x);let rows=CURRENT.filter(r=>String(extractor?extractor(r):(r[field]||'未知'))===key);showDrill(title+' · '+key,rows);}});}}
    function histogram(id,rows,field,title,label){{let vals=rows.filter(r=>r[field]!==null&&r[field]!==''),x=vals.map(r=>Number(r[field]));Plotly.react(id,[{{type:'histogram',x,nbinsx:45,marker:{{color:'#5b67f1'}},hovertemplate:tr('interval')+': %{{x}}<br>'+tr('count')+': %{{y}}<extra></extra>'}}],{{...LAYOUT,title,xaxis:{{title:label}}}},CFG);bindClick(id,p=>{{let indexes=Array.isArray(p.pointNumbers)?p.pointNumbers:[];let hit=indexes.length?indexes.map(i=>vals[i]).filter(Boolean):vals.filter(r=>Number(r[field])===Number(p.x));showDrill(title+' · '+tr('interval'),hit);}});}}
    function renderTable(id,a){{let cols={json.dumps(display_cols,ensure_ascii=False)};let rows=a.map(r=>'<tr>'+cols.map(c=>'<td>'+esc(c==='风险等级'?riskText(r[c]):r[c])+'</td>').join('')+'</tr>').join('');document.getElementById(id).innerHTML='<p class="sub">'+a.length+' '+tr('rows')+'</p><table class="data-table"><thead><tr>'+cols.map(c=>'<th>'+esc(colText(c))+'</th>').join('')+'</tr></thead><tbody>'+rows+'</tbody></table>';}}
    function updateAll(){{let a=selected();CURRENT=a;clearDrilldown();document.getElementById('g_count').innerText=tr('current')+' '+a.length+' '+tr('rows');document.getElementById('k_total').innerText=a.length;document.getElementById('k_future').innerText=a.filter(r=>r['Liefertermin筛选']==='未来').length;document.getElementById('k_blank').innerText=a.filter(r=>r['Liefertermin筛选']==='空白').length;document.getElementById('k_lager').innerText=a.filter(r=>r['Liefertermin筛选']==='am Lager').length;document.getElementById('k_delay').innerText=a.filter(r=>['较晚','严重延期'].includes(r['风险等级'])).length;document.getElementById('k_severe').innerText=a.filter(r=>r['风险等级']==='严重延期').length;document.getElementById('k_delivered').innerText=a.filter(r=>r['已交付']).length;
      bar('c_sheet',countBy(a,'Sheet'),tr('sheet'),'Sheet');bar('c_maker',countBy(a,'Hersteller'),tr('maker'),'Hersteller');bar('c_ltmonth',countBy(a.filter(r=>r.Liefertermin).map(r=>({{月:month(r.Liefertermin)}})),'月'),tr('ltmonth'),null,r=>month(r.Liefertermin));bar('c_sopmonth',countBy(a.filter(r=>r['当前SOP']).map(r=>({{月:month(r['当前SOP'])}})),'月'),tr('sopmonth'),null,r=>month(r['当前SOP']));histogram('c_diff',a,'Differenz',tr('diff'),tr('days'));
      let rm=countBy(a,'风险等级'),riskCodes=RISK_ORDER.filter(k=>(rm[k]||0)>0),labels=riskCodes.map(riskText),rv=riskCodes.map(k=>rm[k]);Plotly.react('c_risk',[{{type:'pie',labels,values:rv,marker:{{colors:riskCodes.map(k=>RISK_COLORS[k])}},customdata:riskCodes,hovertemplate:'%{{label}}<br>'+tr('count')+': %{{value}}<br>%{{percent}}<extra></extra>'}}],{{...LAYOUT,title:tr('riskchart')}},CFG);bindClick('c_risk',p=>{{let key=String(p.customdata);showDrill(tr('riskchart')+' · '+riskText(key),a.filter(r=>r['风险等级']===key));}});
      let sc=a.filter(r=>r.Liefertermin&&r['当前SOP']);Plotly.react('c_scatter',[{{type:'scatter',mode:'markers',x:sc.map(r=>r.Liefertermin),y:sc.map(r=>r['当前SOP']),text:sc.map(r=>r.PSP),meta:sc.map(r=>r.Suchbegriff),customdata:sc.map(r=>r.PSP+'|'+r.Sheet+'|'+r.Excel_Row),hovertemplate:'PSP: %{{text}}<br>Suchbegriff: %{{meta}}<br>Liefertermin: %{{x}}<br>SOP: %{{y}}<extra></extra>',marker:{{color:sc.map(r=>RISK_COLORS[r['风险等级']]||'#888')}}}}],{{...LAYOUT,title:tr('scatter'),xaxis:{{title:'Liefertermin'}},yaxis:{{title:'SOP'}}}},CFG);bindClick('c_scatter',p=>{{let key=String(p.customdata);showDrill('Liefertermin 与 SOP · '+p.text,sc.filter(r=>r.PSP+'|'+r.Sheet+'|'+r.Excel_Row===key));}});
      let now=new Date(),end=new Date(now);end.setMonth(end.getMonth()+12);let planRows=a.filter(r=>r.Liefertermin&&new Date(r.Liefertermin)>=now&&new Date(r.Liefertermin)<end),planMap=countBy(planRows.map(r=>({{月:month(r.Liefertermin)}})),'月');bar('c_plan',planMap,tr('plan'),null,r=>month(r.Liefertermin));histogram('c_change',a,'SOP变化天数',tr('change'),tr('days'));renderTable('filtered_table',a);renderTable('risk_dynamic',a.filter(r=>['较晚','严重延期'].includes(r['风险等级'])));
    }}
    function applyGlobal(){{updateAll();}}function resetGlobal(){{document.getElementById('g_lt').value='范围';document.getElementById('g_best').value='';document.getElementById('g_min').value='';document.getElementById('g_max').value='';updateAll();}}function initDashboard(){{LANG='zh';document.getElementById('lang_select').value='zh';translateFilterOptions();resetGlobal();}}window.addEventListener('DOMContentLoaded',initDashboard);window.addEventListener('pageshow',e=>{{if(e.persisted)initDashboard();}});
    """
    parts=[f"<!doctype html><html><head><meta charset='utf-8'><title>{APP_NAME}</title><style>{css}</style><script>{get_plotlyjs()}</script></head><body><div class='wrap'>", "<div class='lang-switch'><label id='lang_label'>语言 / Sprache: </label><select id='lang_select' onchange='setLanguage(this.value)'><option value='zh'>中文</option><option value='de'>Deutsch</option></select></div>",
           f"<h1>{APP_NAME}</h1><p class='sub'>顶部全局筛选同步控制 KPI、图表和明细 | 本地文件: {html.escape(input_file.name)} | 生成时间: {dt.datetime.now():%Y-%m-%d %H:%M:%S}</p>",controls,cards,charts,dynamic_tables,
           "<div class='section'><h2>数据质量问题明细</h2>"+quality_html+"</div>","<div class='section'><h2>每个 Sheet 的识别结果</h2>"+recognition_html+"</div>","<div class='section'><h2>Review_NewProjects</h2>"+review_html+"</div>","<div class='section'><h2>SOP_Changes</h2>"+sop_html+"</div>","<div class='section'><h2>Automation_Log</h2>"+log_html+"</div>",f"<script>{js}</script></div></body></html>"]
    output_html.write_text("".join(parts),encoding="utf-8")
    return {"projects":len(pdf),"quality":len(qdf),"errors":len(edf),"sheets":len(rdf)}


def build_parser() -> argparse.ArgumentParser:
    p=argparse.ArgumentParser(description="读取 Liefertermine Excel 并生成完全本地的交互式 HTML 仪表板")
    p.add_argument("excel",nargs="?",default="Liefertermine Fahrgestelle gesamt_updated.xlsx",help="输入 Excel 文件")
    p.add_argument("--html",default="Liefertermine_Dashboard.html",help="输出 HTML")
    p.add_argument("--quality",default="dashboard_data_quality.xlsx",help="数据质量 Excel")
    p.add_argument("--log",default="dashboard_run.log",help="运行日志")
    p.add_argument("--no-open",action="store_true",help="生成后不自动打开浏览器")
    return p


def main() -> int:
    args=build_parser().parse_args(); excel=Path(args.excel).expanduser().resolve(); html_path=Path(args.html).expanduser().resolve(); quality=Path(args.quality).expanduser().resolve(); log=Path(args.log).expanduser().resolve()
    logging.basicConfig(filename=log,level=logging.INFO,encoding="utf-8",format="%(asctime)s %(levelname)s %(message)s",force=True)
    console=logging.StreamHandler(); console.setFormatter(logging.Formatter("%(levelname)s: %(message)s")); logging.getLogger().addHandler(console)
    try:
        if not excel.is_file(): raise FileNotFoundError(excel)
        if excel.suffix.lower() not in (".xlsx",".xlsm"): raise ValueError("仅支持 .xlsx/.xlsm")
        html_path.parent.mkdir(parents=True,exist_ok=True); quality.parent.mkdir(parents=True,exist_ok=True)
        logging.info("开始分析: %s",excel)
        summary=analyze(excel,html_path,quality)
        logging.info("完成: %s",summary)
        if not args.no_open: webbrowser.open(html_path.as_uri())
        print(f"完成: {html_path}\n数据质量: {quality}\n日志: {log}")
        return 0
    except Exception:
        logging.exception("程序失败")
        return 1

if __name__=="__main__": raise SystemExit(main())
