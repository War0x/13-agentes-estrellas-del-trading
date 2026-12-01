#!/usr/bin/env python3
"""
trader-reporter: Generador de Resumen Ejecutivo en Excel para Day Trader Swarm.
Lee los planes, ordenes de paper trading, ejecuciones y gestion de riesgo
y compila un libro de Excel (.xlsx) ejecutivo con KPIs y bitacora detallada.
"""

import os
import sys
import json
import argparse
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from trader.common import load_json_safe, save_workbook_atomic, write_json_atomic

TRADER_DIR = os.path.join(BASE_DIR, "trader")
DEFAULT_EXCEL_PATH = os.path.join(TRADER_DIR, "Resumen_Ejecutivo_Trading.xlsx")
DEFAULT_HISTORY_PATH = os.path.join(TRADER_DIR, "trade_history.json")
HISTORY_LOG_PATH = DEFAULT_HISTORY_PATH

load_json = load_json_safe


def _safe_float(value, default=0.0):
    if value is None or value == "":
        return default
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def _safe_str(value, default=""):
    if value is None:
        return default
    return str(value)


def ensure_history_updated(history_path=None, trader_dir=None):
    """Consolida las ordenes de orders.json, plan.json, risk.json y broker.json en trade_history.json."""
    tdir = trader_dir or TRADER_DIR
    hpath = history_path or os.path.join(tdir, "trade_history.json")
    if hpath == os.path.join(TRADER_DIR, "trade_history.json") and DEFAULT_HISTORY_PATH != HISTORY_LOG_PATH:
        hpath = DEFAULT_HISTORY_PATH
    os.makedirs(tdir, exist_ok=True)
    raw_history = load_json(hpath, default=[])
    history = list(raw_history) if isinstance(raw_history, list) else []

    plan = load_json(os.path.join(tdir, "plan.json"))
    orders_data = load_json(os.path.join(tdir, "orders.json"))
    risk_data = load_json(os.path.join(tdir, "state", "risk.json"))
    broker_data = load_json(os.path.join(tdir, "state", "broker.json"))
    config = load_json(os.path.join(tdir, "config.json")) or {}

    paper_mode = config.get("paper", True)
    mode_str = "PAPER TRADING" if paper_mode else "LIVE"

    # Procesar ordenes de orders.json
    if orders_data and "orders" in orders_data and orders_data["orders"]:
        created_at = orders_data.get("created_at", datetime.now().isoformat())
        for order in orders_data["orders"]:
            if not isinstance(order, dict):
                continue
            symbol = (_safe_str(order.get("symbol"), "N/A") or "N/A").upper()
            side = (_safe_str(order.get("side"), "buy") or "buy").upper()
            qty = _safe_float(order.get("qty"), 0.0)
            order_type = _safe_str(order.get("type"), "market") or "market"
            plan_info = order.get("plan") if isinstance(order.get("plan"), dict) else {}
            plan_dict = plan if isinstance(plan, dict) else {}
            entry = _safe_float(plan_info.get("entry"), _safe_float(plan_dict.get("entry"), 0.0))
            stop = _safe_float(plan_info.get("stop"), _safe_float(plan_dict.get("stop"), 0.0))
            target = _safe_float(plan_info.get("target"), _safe_float(plan_dict.get("target"), 0.0))
            risk_usd = _safe_float(plan_info.get("max_loss"), 0.0)
            setup = _safe_str(plan_info.get("setup"), _safe_str(plan_dict.get("setup"), "ORB")) or "ORB"
            why = _safe_str(order.get("why"), "")

            # Determinar estado segun riesgo y ejecucion de broker
            status = "PROPOSED (PAPER)" if paper_mode else "PROPOSED"
            if risk_data and "results" in risk_data:
                for r in risk_data["results"]:
                    if str(r.get("symbol", "")).upper() == symbol:
                        v = r.get("verdict", "")
                        if v == "PASS":
                            status = "RISK_PASS (PAPER)" if paper_mode else "RISK_PASS"
                        elif v == "BLOCK":
                            status = f"RISK_BLOCK: {r.get('reason', '')}"

            if broker_data and "orders" in broker_data:
                for b_order in broker_data["orders"]:
                    if str(b_order.get("symbol", "")).upper() == symbol:
                        b_status = b_order.get("status", "")
                        if b_status == "filled":
                            status = "FILLED (PAPER)" if paper_mode else "FILLED"
                        elif b_status in ["approved", "active"]:
                            status = "ACTIVE (PAPER)" if paper_mode else "ACTIVE"

            # Buscar si ya existe en historial para actualizar o insertar
            match = next((h for h in history if h.get("symbol") == symbol), None)
            if match:
                match["qty"] = qty
                match["entry"] = entry
                match["stop"] = stop
                match["target"] = target
                match["risk_usd"] = risk_usd
                match["setup"] = setup
                match["status"] = status
                match["mode"] = mode_str
                match["notes"] = why
                if not match.get("created_at"):
                    match["created_at"] = created_at
            else:
                history.append({
                    "created_at": created_at,
                    "symbol": symbol,
                    "side": side,
                    "qty": qty,
                    "type": order_type,
                    "entry": entry,
                    "stop": stop,
                    "target": target,
                    "risk_usd": risk_usd,
                    "setup": setup,
                    "status": status,
                    "mode": mode_str,
                    "notes": why
                })

    elif plan and isinstance(plan, dict) and "symbol" in plan:
        # Si aun no hay orders.json pero ya hay plan.json generado por exit.py
        symbol = (_safe_str(plan.get("symbol"), "N/A") or "N/A").upper()
        entry = _safe_float(plan.get("entry"), 0.0)
        stop = _safe_float(plan.get("stop"), 0.0)
        target = _safe_float(plan.get("target"), 0.0)
        risk_per_share = _safe_float(plan.get("risk_per_share"), 0.0)
        setup = _safe_str(plan.get("setup"), "ORB") or "ORB"
        entry_time = plan.get("entry_time") or datetime.now().isoformat()
        
        match = next((h for h in history if h.get("symbol") == symbol), None)
        if not match:
            history.append({
                "created_at": entry_time,
                "symbol": symbol,
                "side": "BUY",
                "qty": 0,
                "type": "bracket",
                "entry": entry,
                "stop": stop,
                "target": target,
                "risk_usd": risk_per_share,
                "setup": setup,
                "status": "PLAN_READY (PENDING SIZE)",
                "mode": mode_str,
                "notes": f"Plan configurado R:R {plan.get('reward_risk', '1.0')} (Esperando dimensionamiento)"
            })

    write_json_atomic(hpath, history)

    return history


def generate_excel(output_path=DEFAULT_EXCEL_PATH, history_path=None, trader_dir=None):
    tdir = trader_dir or TRADER_DIR
    history = ensure_history_updated(history_path=history_path, trader_dir=tdir)
    config = load_json(os.path.join(tdir, "config.json")) or {}

    wb = Workbook()
    
    # -------------------------------------------------------------
    # 1. Hoja: Resumen Ejecutivo
    # -------------------------------------------------------------
    ws_kpi = wb.active
    ws_kpi.title = "Resumen Ejecutivo"
    ws_kpi.views.sheetView[0].showGridLines = True

    # Paleta de Colores
    NAVY = "1B365D"
    WHITE = "FFFFFF"
    LIGHT_BLUE = "E8EEF5"
    GRAY_TEXT = "595959"
    ACCENT_GREEN = "2E7D32"
    LIGHT_GREEN = "E8F5E9"
    ACCENT_ORANGE = "E65100"
    LIGHT_ORANGE = "FFF3E0"

    # Fuentes
    title_font = Font(name="Segoe UI", size=18, bold=True, color=NAVY)
    subtitle_font = Font(name="Segoe UI", size=10, italic=True, color=GRAY_TEXT)
    card_title_font = Font(name="Segoe UI", size=9, bold=True, color=GRAY_TEXT)
    card_value_font = Font(name="Segoe UI", size=18, bold=True, color=NAVY)
    section_font = Font(name="Segoe UI", size=13, bold=True, color=NAVY)
    header_font = Font(name="Segoe UI", size=10, bold=True, color=WHITE)
    bold_cell_font = Font(name="Segoe UI", size=10, bold=True)
    regular_font = Font(name="Segoe UI", size=10)

    # Rellenos
    navy_fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    light_blue_fill = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
    green_card_fill = PatternFill(start_color=LIGHT_GREEN, end_color=LIGHT_GREEN, fill_type="solid")
    orange_card_fill = PatternFill(start_color=LIGHT_ORANGE, end_color=LIGHT_ORANGE, fill_type="solid")

    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    # Titulo Principal
    ws_kpi["A2"] = "DAY TRADER SWARM - RESUMEN EJECUTIVO"
    ws_kpi["A2"].font = title_font
    ws_kpi["A3"] = f"Generado el {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Modo: {'PAPER TRADING ACTIVO' if config.get('paper', True) else 'LIVE'}"
    ws_kpi["A3"].font = subtitle_font

    # Metricas Clave
    portfolio = load_json(os.path.join(tdir, "portfolio.json"))
    total_ops = len(history)
    total_risk = sum(_safe_float(h.get("risk_usd", 0)) for h in history if isinstance(h, dict))
    symbols = list(set(_safe_str(h.get("symbol")) for h in history if isinstance(h, dict) and h.get("symbol") not in (None, "", "N/A")))
    cash = _safe_float(portfolio.get("cash") if portfolio else None, _safe_float(config.get("budget", 5000), 5000.0))
    max_daily_loss = config.get("max_daily_loss_usd", 150)

    # Tarjetas KPI (Cards)
    cards = [
        ("B5", "C6", "PRESUPUESTO DISPONIBLE", f"${cash:,.2f}", light_blue_fill),
        ("D5", "E6", "TOTAL OPERACIONES", f"{total_ops}", light_blue_fill),
        ("F5", "G6", "RIESGO TOTAL PLANIFICADO", f"${total_risk:,.2f}", orange_card_fill),
        ("H5", "I6", "PERDIDA MAX DIARIA", f"${max_daily_loss:,.2f}", green_card_fill),
    ]

    for top_left, bot_right, label, val, fill in cards:
        ws_kpi.merge_cells(f"{top_left}:{bot_right}")
        cell = ws_kpi[top_left]
        cell.value = f"{label}\n{val}"
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.font = card_value_font
        cell.fill = fill
        
        # Borde
        start_col, start_row = top_left[0], int(top_left[1:])
        end_col, end_row = bot_right[0], int(bot_right[1:])
        col1_idx = ord(start_col) - ord('A') + 1
        col2_idx = ord(end_col) - ord('A') + 1
        for r in range(start_row, end_row + 1):
            for c in range(col1_idx, col2_idx + 1):
                ws_kpi.cell(row=r, column=c).border = thin_border

    # Seccion: Configuracion del Sistema & Reglas de Riesgo
    ws_kpi["B9"] = "Politicas de Riesgo y Parametros Activos"
    ws_kpi["B9"].font = section_font

    risk_rules = [
        ("Parametro de Riesgo", "Valor Actual", "Estado"),
        ("Modo de Ejecucion", "Paper Trading (Alpaca / Simulado)", "ACTIVO (SEGURO)"),
        ("Confirmacion Humana Obligatoria", "Requerida (Never execute without YES)", "HABILITADA"),
        ("Perdida Maxima por Trade", f"${config.get('max_loss_per_trade_usd', 50):,.2f}", "EN REGLA"),
        ("Perdida Maxima Diaria", f"${config.get('max_daily_loss_usd', 150):,.2f}", "EN REGLA"),
        ("Limite de Trades Diarios", f"{config.get('max_trades_per_day', 3)} trades", "MONITOREADO"),
        ("Horario de Entrada Permitido", f"{config.get('no_entries_before', '09:45')} - {config.get('no_entries_after', '15:30')} ET", "ACTIVO"),
        ("Hora Limite Cierre (Flat)", f"{config.get('flat_by', '15:55')} ET", "ACTIVO"),
        ("Filtro de Apertura (ORB)", "15 minutos (9:30 - 9:45 ET)", "CONFIGURADO")
    ]

    for idx, (param, val, status) in enumerate(risk_rules):
        row = 11 + idx
        ws_kpi[f"B{row}"] = param
        ws_kpi[f"C{row}"] = val
        ws_kpi[f"D{row}"] = status
        
        if idx == 0:
            ws_kpi[f"B{row}"].font = header_font
            ws_kpi[f"C{row}"].font = header_font
            ws_kpi[f"D{row}"].font = header_font
            ws_kpi[f"B{row}"].fill = navy_fill
            ws_kpi[f"C{row}"].fill = navy_fill
            ws_kpi[f"D{row}"].fill = navy_fill
        else:
            ws_kpi[f"B{row}"].font = bold_cell_font
            ws_kpi[f"C{row}"].font = regular_font
            ws_kpi[f"D{row}"].font = bold_cell_font
            if "ACTIVO" in status or "HABILITADA" in status or "EN REGLA" in status:
                ws_kpi[f"D{row}"].fill = green_card_fill

        ws_kpi[f"B{row}"].border = thin_border
        ws_kpi[f"C{row}"].border = thin_border
        ws_kpi[f"D{row}"].border = thin_border

    # Seccion: Tickers Monitoreados
    ws_kpi["F9"] = "Tickers Identificados por el Enjambre"
    ws_kpi["F9"].font = section_font
    
    ws_kpi["F11"] = "Ticker"
    ws_kpi["G11"] = "Frecuencia"
    ws_kpi["H11"] = "Ultimo Setup"
    ws_kpi["F11"].fill = navy_fill
    ws_kpi["G11"].fill = navy_fill
    ws_kpi["H11"].fill = navy_fill
    ws_kpi["F11"].font = header_font
    ws_kpi["G11"].font = header_font
    ws_kpi["H11"].font = header_font

    if symbols:
        for idx, sym in enumerate(symbols):
            r = 12 + idx
            count = sum(1 for h in history if h.get("symbol") == sym)
            last_setup = next((h.get("setup") for h in reversed(history) if h.get("symbol") == sym), "N/A")
            ws_kpi[f"F{r}"] = sym
            ws_kpi[f"G{r}"] = count
            ws_kpi[f"H{r}"] = _safe_str(last_setup, "N/A").upper()
            ws_kpi[f"F{r}"].font = bold_cell_font
            ws_kpi[f"G{r}"].font = regular_font
            ws_kpi[f"H{r}"].font = regular_font
            ws_kpi[f"F{r}"].border = thin_border
            ws_kpi[f"G{r}"].border = thin_border
            ws_kpi[f"H{r}"].border = thin_border
    else:
        ws_kpi["F12"] = "Sin operaciones aun"
        ws_kpi["G12"] = "-"
        ws_kpi["H12"] = "Esperando escaneo"
        ws_kpi["F12"].border = thin_border
        ws_kpi["G12"].border = thin_border
        ws_kpi["H12"].border = thin_border

    # -------------------------------------------------------------
    # 2. Hoja: Bitacora de Operaciones
    # -------------------------------------------------------------
    ws_ops = wb.create_sheet(title="Bitacora de Operaciones")
    ws_ops.views.sheetView[0].showGridLines = True

    headers = [
        "Fecha / Hora",
        "Ticker",
        "Lado (Side)",
        "Acciones (Qty)",
        "Entrada ($)",
        "Stop Loss ($)",
        "Target ($)",
        "Riesgo ($)",
        "Ratio R/R",
        "Setup",
        "Estado",
        "Modo",
        "Fundamento / Notas"
    ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws_ops.cell(row=2, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    row_start = 3
    for idx, h in enumerate(history):
        if not isinstance(h, dict):
            continue
        curr_row = row_start + idx
        entry = _safe_float(h.get("entry"), 0.0)
        stop = _safe_float(h.get("stop"), 0.0)
        target = _safe_float(h.get("target"), 0.0)
        rr = round((target - entry) / (entry - stop), 2) if (entry - stop) > 0 else 1.0

        vals = [
            _safe_str(h.get("created_at"), ""),
            _safe_str(h.get("symbol"), ""),
            _safe_str(h.get("side"), ""),
            _safe_float(h.get("qty"), 0.0),
            f"${entry:,.2f}" if entry else "-",
            f"${stop:,.2f}" if stop else "-",
            f"${target:,.2f}" if target else "-",
            f"${_safe_float(h.get('risk_usd'), 0.0):,.2f}",
            f"{rr}R",
            _safe_str(h.get("setup"), "").upper(),
            _safe_str(h.get("status"), ""),
            _safe_str(h.get("mode"), ""),
            _safe_str(h.get("notes"), "")
        ]

        row_fill = light_blue_fill if idx % 2 == 1 else None

        for col_idx, v in enumerate(vals, 1):
            cell = ws_ops.cell(row=curr_row, column=col_idx, value=v)
            cell.font = regular_font
            cell.border = thin_border
            if row_fill:
                cell.fill = row_fill
            if col_idx in [3, 4, 9, 10, 11, 12]:
                cell.alignment = Alignment(horizontal="center")
            elif col_idx in [5, 6, 7, 8]:
                cell.alignment = Alignment(horizontal="right")

    # Ajuste automatico de columnas
    for sheet in [ws_kpi, ws_ops]:
        for col in sheet.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or "")
                if "\n" in val_str:
                    lines = val_str.split("\n")
                    max_len = max(max_len, max(len(l) for l in lines))
                else:
                    max_len = max(max_len, len(val_str))
            sheet.column_dimensions[col_letter].width = max(max_len + 3, 12)

    written_path = save_workbook_atomic(wb, output_path)
    print(f"Resumen Ejecutivo generado exitosamente en: {written_path}")
    return written_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generador de informe ejecutivo Excel")
    parser.add_argument("--output", default=DEFAULT_EXCEL_PATH, help="Ruta del archivo Excel")
    args = parser.parse_args()
    generate_excel(args.output)
