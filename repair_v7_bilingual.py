#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Repair the broken bilingual JavaScript in the V7 dashboard source.

Usage:
    py -3.13 repair_v7_bilingual.py \
        visualize_liefertermine_dashboard_v7_bilingual.py

The source is not overwritten unless --in-place is provided.
"""
from __future__ import annotations

import argparse
from pathlib import Path


def replace_required(source: str, old: str, new: str, label: str) -> str:
    if old not in source:
        raise RuntimeError(
            f"Cannot find expected V7 block: {label}. "
            "Make sure the input is the V7 code shown in the conversation."
        )
    return source.replace(old, new, 1)


def repair(source: str) -> str:
    # Root cause: TR is referenced through tr() while TR itself is still being created.
    # This throws ReferenceError in the browser and aborts all dashboard initialization.
    replacements = {
        "drill:tr('drill')": "drill:'图表点击明细'",
        "drillHelp:tr('drillHelp')": "drillHelp:'点击任意饼图扇区、柱形、散点或直方图区间，即可在这里查看对应项目。'",
        "days:tr('days')": "days:'天数'",
        "sheet:tr('sheet')": "sheet:'各 Sheet 项目数量'",
        "maker:tr('maker')": "maker:'各 Hersteller 项目数量'",
        "ltmonth:tr('ltmonth')": "ltmonth:'Liefertermin 月度分布'",
        "sopmonth:tr('sopmonth')": "sopmonth:'SOP 月度分布'",
        "diff:tr('diff')": "diff:'Differenz 分布'",
        "riskchart:tr('riskchart')": "riskchart:'风险等级分布'",
        "scatter:tr('scatter')": "scatter:'Liefertermin 与 SOP'",
        "plan:tr('plan')": "plan:'未来 12 个月交付计划'",
        "change:tr('change')": "change:'当前 SOP 与上一次 SOP 的变化'",
    }
    for old, new in replacements.items():
        source = replace_required(source, old, new, old)

    # Add the missing function used by static pandas tables.
    marker = "    function bindClick(id,handler){{"
    filter_function = """    function filterTable(id,q){{
      const table=document.getElementById(id);
      if(!table || !table.tBodies || !table.tBodies.length) return;
      const needle=String(q??'').toLowerCase();
      [...table.tBodies[0].rows].forEach(row=>{{
        row.style.display=row.innerText.toLowerCase().includes(needle)?'':'none';
      }});
    }}
"""
    source = replace_required(source, marker, filter_function + marker, "bindClick insertion point")

    # Translate filter option labels while retaining stable internal values.
    tr_function = "    function tr(k){{return TR[LANG][k]||k;}} function riskText(v){{return LANG==='de'?(RISK_DE[v]||v):v;}} function colText(v){{return LANG==='de'?(COL_DE[v]||v):v;}}"
    translated_function = tr_function + """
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
    }}"""
    source = replace_required(source, tr_function, translated_function, "translation helper")

    old_set_language = "tx('btn_clear','clear');tx('filtered_title','filtered');tx('risk_title','risk');updateAll();}}"
    new_set_language = "tx('btn_clear','clear');tx('filtered_title','filtered');tx('risk_title','risk');translateFilterOptions();updateAll();}}"
    source = replace_required(source, old_set_language, new_set_language, "setLanguage update")

    # Translate risk values in dynamically generated tables, not only the header.
    old_cell = "cols.map(c=>'<td>'+esc(r[c])+'</td>')"
    new_cell = "cols.map(c=>'<td>'+esc(c==='风险等级'?riskText(r[c]):r[c])+'</td>')"
    source = replace_required(source, old_cell, new_cell, "dynamic table risk translation")

    # Initialize the language selector deterministically and avoid cached form state.
    old_init = "function initDashboard(){{resetGlobal();}}"
    new_init = "function initDashboard(){{LANG='zh';document.getElementById('lang_select').value='zh';translateFilterOptions();resetGlobal();}}"
    source = replace_required(source, old_init, new_init, "dashboard initialization")

    source = source.replace(
        'APP_NAME = "Chassis Liefertermine Dashboard V7"',
        'APP_NAME = "Chassis Liefertermine Dashboard V7 Bilingual Fixed"',
        1,
    )
    return source


def main() -> int:
    parser = argparse.ArgumentParser(description="Repair V7 bilingual dashboard source")
    parser.add_argument("source", type=Path, help="Path to the broken V7 Python file")
    parser.add_argument("--output", type=Path, default=None, help="Fixed output path")
    parser.add_argument("--in-place", action="store_true", help="Overwrite the source after creating a .bak copy")
    args = parser.parse_args()

    source_path = args.source.expanduser().resolve()
    if not source_path.is_file():
        raise FileNotFoundError(source_path)

    original = source_path.read_text(encoding="utf-8")
    fixed = repair(original)

    if args.in_place:
        backup = source_path.with_suffix(source_path.suffix + ".bak")
        backup.write_text(original, encoding="utf-8", newline="\n")
        output = source_path
    else:
        output = (args.output or source_path.with_name(source_path.stem + "_fixed.py")).resolve()

    output.write_text(fixed, encoding="utf-8", newline="\n")
    print(f"Fixed file: {output}")
    if args.in_place:
        print(f"Backup: {backup}")
    print("Next step:")
    print(f'  py -3.13 "{output}" --no-open')
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
