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
from plotly.offline import plot

APP_NAME = "Liefertermine Dashboard V3"
CORE_SHEETS = {"Liefertermine Fgst.", "München", "Koblenz BAAINBw", "69xLF10 BaWü"}
SPECIAL_SHEETS = {"Review_NewProjects", "SOP_Changes", "Automation_Log"}
FOCUS_SHEETS = CORE_SHEETS | SPECIAL_SHEETS
PSP_ALIASES = ["psp element", "pspelement", "projekt", "projektnummer"]
LT_ALIASES = ["liefertermin", "liefertermin azg", "liefertermine", "delivery date"]
HERSTELLER_ALIASES = ["hersteller", "manufacturer", "lieferant"]
AUFTRAG_ALIASES = ["auftrag", "auftragsnr", "auftragsnummer", "bestellung"]
DELIVERED_ALIASES = ["fahrgestell geliefert am", "geliefert am", "ausgeliefert", "lieferstatus"]
RISK_ORDER = ["严重延期", "延期", "准时", "较早", "过早", "无法判断"]
RISK_COLORS = {"严重延期":"#b91c1c", "延期":"#ef4444", "准时":"#22c55e", "较早":"#3b82f6", "过早":"#8b5cf6", "无法判断":"#94a3b8"}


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
    if d <= -30: return "严重延期"
    if d <= -1: return "延期"
    if d <= 14: return "准时"
    if d <= 30: return "较早"
    return "过早"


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
                order_i=find_col(headers,AUFTRAG_ALIASES); bestellung_i=find_col(headers,["bestellung"],False); delivered_i=find_col(headers,DELIVERED_ALIASES)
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
    total=len(pdf); delivered=int(pdf["已交付"].sum()); delayed=int(pdf["风险等级"].isin(["延期","严重延期"]).sum()); severe=int((pdf["风险等级"]=="严重延期").sum())
    cards=[("范围内项目",total),("未来 Liefertermin",int((pdf["Liefertermin筛选"]=="未来").sum())),("Liefertermin 空白",int((pdf["Liefertermin筛选"]=="空白").sum())),("am Lager（默认排除）",len(am_lager_pdf)),("延期",delayed),("严重延期",severe),("数据质量问题",len(qdf))]
    figures=[]
    figures.append(px.bar(pdf.groupby("Sheet").size().reset_index(name="数量"),x="Sheet",y="数量",title="各 Sheet 项目数量"))
    figures.append(px.bar(pdf.groupby("Hersteller").size().sort_values(ascending=False).head(20).reset_index(name="数量"),x="Hersteller",y="数量",title="各 Hersteller 项目数量"))
    for col,title in [("Liefertermin","Liefertermin 月度分布"),("当前SOP","SOP 月度分布")]:
        d=pdf.dropna(subset=[col]).assign(月=lambda x:x[col].dt.to_period("M").astype(str)).groupby("月").size().reset_index(name="数量")
        figures.append(px.bar(d,x="月",y="数量",title=title))
    figures.append(px.histogram(pdf.dropna(subset=["Differenz"]),x="Differenz",nbins=50,title="Differenz 分布",labels={"Differenz":"天数"}))
    rc=pdf["风险等级"].value_counts().reindex(RISK_ORDER,fill_value=0).reset_index(); rc.columns=["风险等级","数量"]
    figures.append(px.pie(rc,names="风险等级",values="数量",title="风险等级分布",color="风险等级",color_discrete_map=RISK_COLORS))
    scatter=pdf.dropna(subset=["Liefertermin","当前SOP"])
    figures.append(px.scatter(scatter,x="Liefertermin",y="当前SOP",color="风险等级",hover_data=["Sheet","PSP","Differenz"],title="Liefertermin 与 SOP",color_discrete_map=RISK_COLORS))
    future=pdf[(pdf["Liefertermin"]>=today)&(pdf["Liefertermin"]<today+pd.DateOffset(months=12))].assign(月=lambda x:x["Liefertermin"].dt.to_period("M").astype(str)).groupby(["月","Sheet"]).size().reset_index(name="数量")
    figures.append(px.bar(future,x="月",y="数量",color="Sheet",title="未来 12 个月交付计划",barmode="stack"))
    changes=pdf.dropna(subset=["SOP变化天数"])
    figures.append(px.histogram(changes,x="SOP变化天数",nbins=40,title="当前 SOP 与上一次 SOP 的变化"))
    review=specials.get("Review_NewProjects",pd.DataFrame()); sopchg=specials.get("SOP_Changes",pd.DataFrame()); autolog=specials.get("Automation_Log",pd.DataFrame())
    # Review analysis by semantic columns
    review_html="<p>未找到或无法读取。</p>"
    if not review.empty:
        ac=find_col(list(review.columns),["action","status"]); rp=find_col(list(review.columns),PSP_ALIASES); ra=find_col(list(review.columns),AUFTRAG_ALIASES); rs=find_col(list(review.columns),["sop"],True)
        stats=[]
        if ac is not None:
            vc=review.iloc[:,ac].fillna("").map(lambda x:text(x).upper()).value_counts(); stats += [("ADD",int(vc.get("ADD",0))),("NO",int(vc.get("NO",0))),("空白",int(vc.get("",0)))]
        stats += [("重复 PSP",int(review.iloc[:,rp].astype(str).duplicated(keep=False).sum()) if rp is not None else 0),("重复 Auftrag",int(review.iloc[:,ra].astype(str).duplicated(keep=False).sum()) if ra is not None else 0)]
        if rs is not None:
            has=review.iloc[:,rs].map(lambda x:parse_date(x)[0] is not None); stats += [("有 SOP",int(has.sum())),("无 SOP",int((~has).sum()))]
        review_html='<div class="mini-cards">'+''.join(f'<div><b>{html.escape(k)}</b><span>{v}</span></div>' for k,v in stats)+'</div>'+make_table(review,"review_table",1000)
    sop_html="<p>未找到或无法读取。</p>"
    if not sopchg.empty:
        st=find_col(list(sopchg.columns),["status"]); sh=find_col(list(sopchg.columns),["sheet"]); old=find_col(list(sopchg.columns),["alter sop","old sop"]); new=find_col(list(sopchg.columns),["neuer sop","new sop"])
        s=sopchg.copy();
        if st is not None: s["Status_norm"]=s.iloc[:,st].map(lambda x:text(x).upper())
        if old is not None and new is not None: s["新旧SOP相差天数"]=[(parse_date(n)[0]-parse_date(o)[0]).days if parse_date(n)[0] is not None and parse_date(o)[0] is not None else None for o,n in zip(s.iloc[:,old],s.iloc[:,new])]
        stats=[]
        if st is not None:
            vc=s["Status_norm"].value_counts(); stats=[("CHANGED",int(vc.get("CHANGED",0))),("UNCHANGED",int(vc.get("UNCHANGED",0)))]
        bysheet=s.groupby(s.columns[sh]).size().reset_index(name="数量") if sh is not None else pd.DataFrame()
        sop_html='<div class="mini-cards">'+''.join(f'<div><b>{k}</b><span>{v}</span></div>' for k,v in stats)+'</div>'+make_table(bysheet,"sop_by_sheet")+make_table(s,"sop_changes",1000)
    log_html=make_table(autolog,"automation_log",500)
    risk_detail=pdf[pdf["风险等级"].isin(["严重延期","延期"])].sort_values(["风险等级","Differenz"])
    display_cols=["Sheet","Excel_Row","PSP","Auftrag","Bestellung","Bestellung类型","Hersteller","Liefertermin原始值","Liefertermin筛选","Liefertermin","当前SOP","上次SOP","Differenz","SOP变化天数","风险等级","已交付"]
    css="""
    body{font-family:Arial,'Microsoft YaHei',sans-serif;background:#f3f6fa;color:#172033;margin:0}.wrap{max-width:1500px;margin:auto;padding:24px}h1{margin:0}.sub{color:#64748b}.cards,.mini-cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin:18px 0}.cards div,.mini-cards div{background:white;border-radius:12px;padding:16px;box-shadow:0 2px 10px #0000000d;border-top:4px solid #0f6cbd}.cards b,.mini-cards b{display:block;color:#64748b}.cards span,.mini-cards span{font-size:28px;font-weight:700}.section{background:white;border-radius:14px;padding:18px;margin:18px 0;box-shadow:0 2px 12px #0000000b}.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(520px,1fr));gap:16px}.data-table{border-collapse:collapse;width:100%;font-size:12px;display:block;overflow:auto;max-height:650px}.data-table th{position:sticky;top:0;background:#1f4e78;color:white}.data-table th,.data-table td{padding:7px;border-bottom:1px solid #e2e8f0;white-space:nowrap}.data-table tr:hover{background:#eef6ff}.filterbar{display:flex;gap:12px;align-items:center;flex-wrap:wrap;margin:12px 0}.filterbar select,.filterbar input{padding:9px;border:1px solid #cbd5e1;border-radius:7px;background:white}.filterbar input[type=number]{width:110px}.filterbar button{padding:9px 14px;border:0;border-radius:7px;background:#0f6cbd;color:white;cursor:pointer}.filterbar button.secondary{background:#64748b}.search{padding:9px;width:300px;max-width:90%;margin:0 0 10px;border:1px solid #cbd5e1;border-radius:7px}.empty{color:#94a3b8}@media(max-width:700px){.grid{grid-template-columns:1fr}.wrap{padding:10px}}
    """
    js="""
    const tableFilters={};
    function state(id){if(!tableFilters[id])tableFilters[id]={q:'',lt:'',bestellung:'',minDiff:'',maxDiff:''};return tableFilters[id];}
    function colIndex(t,name){let heads=[...t.tHead.rows[0].cells].map(x=>x.innerText.trim());return heads.indexOf(name);}
    function applyFilters(id){
      let t=document.getElementById(id);if(!t)return;let f=state(id);
      let iLt=colIndex(t,'Liefertermin筛选'),iB=colIndex(t,'Bestellung类型'),iD=colIndex(t,'Differenz');
      for(let r of t.tBodies[0].rows){
        let ok=!f.q||r.innerText.toLowerCase().includes(f.q);
        if(ok&&f.lt&&iLt>=0)ok=r.cells[iLt].innerText.trim()===f.lt;
        if(ok&&f.bestellung&&iB>=0)ok=r.cells[iB].innerText.trim()===f.bestellung;
        if(ok&&(f.minDiff!==''||f.maxDiff!=='')&&iD>=0){
          let raw=r.cells[iD].innerText.trim().replace(',','.');let val=Number(raw);
          ok=raw!==''&&!Number.isNaN(val);
          if(ok&&f.minDiff!=='')ok=val>=Number(f.minDiff);
          if(ok&&f.maxDiff!=='')ok=val<=Number(f.maxDiff);
        }
        r.style.display=ok?'':'none';
      }
      updateVisibleCount(id);
    }
    function filterTable(id,q){state(id).q=q.toLowerCase();applyFilters(id);}
    function filterLtStatus(id,value){state(id).lt=value;applyFilters(id);}
    function filterBestellung(id,value){state(id).bestellung=value;applyFilters(id);}
    function filterDiff(id){state(id).minDiff=document.getElementById(id+'_min').value;state(id).maxDiff=document.getElementById(id+'_max').value;applyFilters(id);}
    function resetAdvanced(id){let f=state(id);f.lt='';f.bestellung='';f.minDiff='';f.maxDiff='';document.getElementById(id+'_lt').value='';document.getElementById(id+'_best').value='';document.getElementById(id+'_min').value='';document.getElementById(id+'_max').value='';applyFilters(id);}
    function updateVisibleCount(id){let t=document.getElementById(id);if(!t)return;let visible=[...t.tBodies[0].rows].filter(r=>r.style.display!=='none').length;let el=document.getElementById(id+'_count');if(el)el.innerText='当前显示 '+visible+' 条';}
    window.addEventListener('DOMContentLoaded',()=>updateVisibleCount('scope_table'));
    """
    parts=[f"<!doctype html><html><head><meta charset='utf-8'><title>{APP_NAME}</title><style>{css}</style></head><body><div class='wrap'>",
           f"<h1>{APP_NAME}</h1><p class='sub'>分析范围: Liefertermin 在未来或空白；明细支持 am Lager、Bestellung 类型和 Differenz 上下限组合筛选 | 本地文件: {html.escape(input_file.name)} | 生成时间: {dt.datetime.now():%Y-%m-%d %H:%M:%S} | 数据仅在本机处理</p>",
           '<div class="cards">'+''.join(f'<div><b>{k}</b><span>{v}</span></div>' for k,v in cards)+'</div>',"<div class='grid'>"]
    for i,fig in enumerate(figures): parts.append("<div class='section'>"+chart_div(fig,include_js=(i==0))+"</div>")
    scope_detail=all_pdf[all_pdf["Liefertermin筛选"].isin(["未来","空白","am Lager"])].sort_values(["Liefertermin筛选","Liefertermin"],na_position="last")
    lt_filter='''<div class="filterbar">
      <label><b>Liefertermin:</b></label><select id="scope_table_lt" onchange="filterLtStatus('scope_table',this.value)"><option value="">全部（未来、空白、am Lager）</option><option value="未来">仅未来</option><option value="空白">仅空白</option><option value="am Lager">仅 am Lager</option></select>
      <label><b>Bestellung:</b></label><select id="scope_table_best" onchange="filterBestellung('scope_table',this.value)"><option value="">全部</option><option value="纯数字">纯数字</option><option value="Beistellung">Beistellung</option><option value="其他/空白">其他/空白</option></select>
      <label><b>Differenz 从:</b></label><input id="scope_table_min" type="number" step="1" placeholder="例如 -30">
      <label><b>到:</b></label><input id="scope_table_max" type="number" step="1" placeholder="例如 14">
      <button onclick="filterDiff('scope_table')">应用 Differenz</button><button class="secondary" onclick="resetAdvanced('scope_table')">重置筛选</button>
      <span id="scope_table_count" class="sub"></span>
      <span class="sub">Differenz 边界为包含关系：从值 ≤ Differenz ≤ 到值。只填一边即可筛选大于等于或小于等于。</span>
    </div>'''
    parts += ["</div>","<div class='section'><h2>V2 项目范围与 am Lager 筛选</h2>"+lt_filter+make_table(scope_detail[display_cols],"scope_table")+"</div>","<div class='section'><h2>风险项目明细（仅未来或空白 Liefertermin）</h2>"+make_table(risk_detail[display_cols],"risk_table")+"</div>",
              "<div class='section'><h2>数据质量问题明细</h2>"+make_table(qdf,"quality_table")+"</div>",
              "<div class='section'><h2>每个 Sheet 的识别结果</h2>"+make_table(rdf,"recognition_table")+"</div>",
              "<div class='section'><h2>Review_NewProjects</h2>"+review_html+"</div>",
              "<div class='section'><h2>SOP_Changes</h2>"+sop_html+"</div>",
              "<div class='section'><h2>Automation_Log</h2>"+log_html+"</div>",f"<script>{js}</script></div></body></html>"]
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
