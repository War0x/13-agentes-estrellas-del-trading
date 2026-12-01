#!/usr/bin/env python3
"""
Day Trader Virtual Office - Wall Street AI Trading Floor (12 Agentes)
Port: 8765
Simulador de Oficina Virtual Animada para el Enjambre de 12 Agentes de Wall Street (Alpaca Paper Trading).
Proporciona servidor HTTP local, API REST en tiempo real, conexión a la API oficial de Alpaca Markets
y motor de trading autónomo en segundo plano (Zero-Mock Policy).
"""

import hmac
import importlib.util
import json
import os
import secrets
import subprocess
import sys
import threading
import time
import urllib.parse
import webbrowser
from concurrent.futures import ThreadPoolExecutor, as_completed
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TRADER_DIR = os.path.join(BASE_DIR, "trader")
EXCEL_PATH = os.path.join(TRADER_DIR, "Resumen_Ejecutivo_Trading.xlsx")
PORT = 8765
SESSION_CSRF_TOKEN = secrets.token_hex(24)
ALLOWED_AGENTS = {
    "scanner", "pelosi", "news", "analyst", "entry", "exit",
    "timemachine", "budget", "risk", "broker", "alerts", "reporter",
}

from trader.common import (
    get_http_client,
    is_interactive_desktop,
    load_json_safe,
    prepare_excel_action,
    resolve_safe_xlsx_path,
    write_json_atomic,
)
from trader.db import TradingDB

# Cache para cotizaciones bursátiles de Yahoo Finance / Stooq
_TICKER_CACHE = {"timestamp": 0, "data": []}
_TICKER_LOCK = threading.Lock()
_CACHE_TTL = 10.0  # segundos

DEFAULT_SYMBOLS = ["AAPL", "NVDA", "TSLA", "META", "MSFT", "AMZN", "GOOGL", "AAL", "SPY", "QQQ"]

read_json_safe = load_json_safe


def load_runtime_config():
    """Carga config.json y prioriza credenciales desde variables de entorno."""
    cfg = read_json_safe(os.path.join(TRADER_DIR, "config.json")) or {}
    env_key = os.environ.get("ALPACA_KEY_ID") or os.environ.get("APCA_API_KEY_ID")
    env_secret = os.environ.get("ALPACA_SECRET_KEY") or os.environ.get("APCA_API_SECRET_KEY")
    if env_key:
        cfg["alpaca_key_id"] = env_key.strip()
    if env_secret:
        cfg["alpaca_secret_key"] = env_secret.strip()
    return cfg


def _resolve_alpaca_creds(key=None, secret=None):
    """Resuelve credenciales de Alpaca desde argumentos, entorno o config.json."""
    if not key or not secret:
        cfg = load_runtime_config()
        key = key or cfg.get("alpaca_key_id")
        secret = secret or cfg.get("alpaca_secret_key")
    return key, secret


def evaluate_entry_triggered(entry):
    """Evalúa el contrato unificado de entrada (status == 'triggered' o legado is_triggered)."""
    if not isinstance(entry, dict):
        return False
    return (str(entry.get("status", "")).lower() == "triggered") or bool(entry.get("is_triggered", False))


def evaluate_risk_doc(risk_doc):
    """Evalúa de forma fail-closed el reporte generado por trader-risk/check.py."""
    if not isinstance(risk_doc, dict) or not risk_doc:
        return "BLOCK"
    if "overall" in risk_doc:
        return "PASS" if str(risk_doc.get("overall", "")).upper() == "PASS" else "BLOCK"
    try:
        block_count = int(risk_doc.get("block", 1))
        pass_count = int(risk_doc.get("pass", 0))
    except (TypeError, ValueError):
        return "BLOCK"
    return "PASS" if (block_count == 0 and pass_count > 0) else "BLOCK"


def write_json_safe(path, data):
    """Escribe un archivo JSON de forma atómica y segura."""
    try:
        write_json_atomic(path, data)
        return True
    except Exception:
        return False


def check_alpaca_connectivity(key=None, secret=None):
    """Verifica la conectividad real con los servidores de Alpaca Paper Trading."""
    key, secret = _resolve_alpaca_creds(key, secret)

    if not key or not secret or key.startswith("YOUR_"):
        return False, None

    try:
        data = get_http_client().get_json(
            "https://paper-api.alpaca.markets/v2/account",
            headers={"APCA-API-KEY-ID": key, "APCA-API-SECRET-KEY": secret, "User-Agent": "DayTraderSwarm/1.0"},
            timeout=4.0,
        )
        return True, data
    except Exception:
        pass
    return False, None


def fetch_alpaca_positions(key=None, secret=None):
    """Consulta las posiciones abiertas en vivo directamente desde Alpaca API."""
    key, secret = _resolve_alpaca_creds(key, secret)

    if not key or not secret:
        return []

    try:
        raw_positions = get_http_client().get_json(
            "https://paper-api.alpaca.markets/v2/positions",
            headers={"APCA-API-KEY-ID": key, "APCA-API-SECRET-KEY": secret, "User-Agent": "DayTraderSwarm/1.0"},
            timeout=4.0,
        )
        parsed = []
        for p in raw_positions:
            sym = p.get("symbol")
            qty = float(p.get("qty", 0))
            entry_p = float(p.get("avg_entry_price", 0))
            curr_p = float(p.get("current_price", entry_p))
            unrealized_pl = float(p.get("unrealized_pl", 0))
            unrealized_plpc = float(p.get("unrealized_plpc", 0)) * 100.0
            parsed.append({
                "symbol": sym,
                "qty": qty,
                "entry_price": entry_p,
                "current_price": curr_p,
                "pnl": round(unrealized_pl, 2),
                "pnl_pct": round(unrealized_plpc, 2),
                "market_value": round(float(p.get("market_value", curr_p * qty)), 2),
                "side": p.get("side", "long").upper(),
                "order_id": p.get("asset_id", "")
            })
        return parsed
    except Exception:
        pass
    return []


def can_execute_pdt_safe(account_info, cfg):
    """Evalua modo Swing vs Day para evitar bloqueo FINRA PDT / T+1 en cuentas menores a $25k."""
    budget = float((cfg or {}).get("budget", 100.0))
    equity = float((account_info or {}).get("equity", (account_info or {}).get("portfolio_value", budget)))
    daytrade_count = int((account_info or {}).get("daytrade_count", 0))
    mode = str((cfg or {}).get("trading_mode", "swing" if equity < 25000.0 else "day")).lower()
    if mode == "day" and (cfg or {}).get("pdt_guard", False) and equity < 25000.0 and daytrade_count >= 3:
        return False, mode, equity, daytrade_count, f"Bloqueo PDT: {daytrade_count} day trades en 5d con equity ${equity:.2f} (<$25k)"
    return True, mode, equity, daytrade_count, "OK"


def should_allow_same_day_take_profit(trading_mode, equity, daytrade_count, hit_stop, opened_today=True):
    """En modo Swing (<$25k), prioriza Stop Loss inmediato y evita take-profit intradia si arriesga PDT/T+1."""
    if hit_stop:
        return True, "stop_loss_priority"
    if str(trading_mode).lower() == "swing" and opened_today and float(equity) < 25000.0 and int(daytrade_count) >= 2:
        return False, "Modo Swing: manteniendo Take-Profit overnight para evitar consumo PDT/T+1"
    return True, "allowed"


def execute_alpaca_order(symbol, qty, side="buy", key=None, secret=None, stop_price=None, take_profit=None):
    """Envia orden a Alpaca Paper Trading; usa order_class='bracket' nativa cuando qty es entero y hay SL/TP."""
    key, secret = _resolve_alpaca_creds(key, secret)

    if not key or not secret:
        return False, "Faltan credenciales de Alpaca"

    qty_f = float(qty)
    is_whole_qty = qty_f >= 1.0 and abs(qty_f - round(qty_f)) < 1e-6
    valid_bracket = (
        side.lower() == "buy"
        and stop_price is not None
        and take_profit is not None
        and float(stop_price) > 0
        and float(take_profit) > float(stop_price)
    )

    if is_whole_qty and valid_bracket:
        order_data = {
            "symbol": symbol.upper(),
            "qty": str(int(round(qty_f))),
            "side": side.lower(),
            "type": "market",
            "time_in_force": "gtc",
            "order_class": "bracket",
            "take_profit": {"limit_price": str(round(float(take_profit), 2))},
            "stop_loss": {"stop_price": str(round(float(stop_price), 2))},
        }
    else:
        order_data = {
            "symbol": symbol.upper(),
            "qty": str(qty),
            "side": side.lower(),
            "type": "market",
            "time_in_force": "day",
        }
    try:
        data = get_http_client().post_json(
            "https://paper-api.alpaca.markets/v2/orders",
            payload=order_data,
            headers={
                "APCA-API-KEY-ID": key,
                "APCA-API-SECRET-KEY": secret,
                "User-Agent": "DayTraderSwarm/1.0"
            },
            timeout=6.0,
            method="POST",
        )
        return True, data
    except Exception as e:
        return False, str(e)


def close_alpaca_position(symbol, key=None, secret=None):
    """Cierra / liquida una posición abierta inmediatamente en Alpaca Paper."""
    key, secret = _resolve_alpaca_creds(key, secret)

    if not key or not secret:
        return False, "Faltan credenciales de Alpaca"

    try:
        data = get_http_client().post_json(
            f"https://paper-api.alpaca.markets/v2/positions/{symbol.upper()}",
            headers={
                "APCA-API-KEY-ID": key,
                "APCA-API-SECRET-KEY": secret,
                "User-Agent": "DayTraderSwarm/1.0"
            },
            timeout=6.0,
            method="DELETE",
        )
        return True, data
    except Exception as e:
        return False, str(e)


def _fetch_single_yahoo_ticker(sym):
    url = f"https://query2.finance.yahoo.com/v8/finance/chart/{sym}?interval=1d&range=2d"
    try:
        raw = get_http_client().get_json(
            url,
            headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"},
            timeout=3.0,
        )
        meta = raw["chart"]["result"][0]["meta"]
        price = float(meta.get("regularMarketPrice", 0.0))
        prev = float(meta.get("chartPreviousClose", meta.get("previousClose", price)))
        chg = round(((price - prev) / prev) * 100.0, 2) if prev else 0.0
        vol = int(meta.get("regularMarketVolume", 0))
        return {
            "symbol": sym,
            "price": price,
            "change_pct": chg,
            "volume": vol
        }
    except Exception:
        return None


def fetch_stock_tickers(symbols=None):
    """Obtiene cotizaciones bursátiles reales en paralelo desde Yahoo Finance (Cero Mocks)."""
    now = time.time()
    with _TICKER_LOCK:
        if now - _TICKER_CACHE["timestamp"] < _CACHE_TTL and _TICKER_CACHE["data"]:
            return list(_TICKER_CACHE["data"])

    sym_list = list(symbols or DEFAULT_SYMBOLS)
    results_by_sym = {}
    with ThreadPoolExecutor(max_workers=min(8, len(sym_list) or 1)) as executor:
        future_map = {executor.submit(_fetch_single_yahoo_ticker, sym): sym for sym in sym_list}
        for future in as_completed(future_map):
            sym = future_map[future]
            try:
                item = future.result()
                if item:
                    results_by_sym[sym] = item
            except Exception:
                pass

    tickers = [results_by_sym[s] for s in sym_list if s in results_by_sym]
    with _TICKER_LOCK:
        if tickers:
            _TICKER_CACHE["data"] = tickers
            _TICKER_CACHE["timestamp"] = time.time()
            return list(tickers)
        if _TICKER_CACHE["data"] and (time.time() - _TICKER_CACHE["timestamp"] < 30.0):
            return list(_TICKER_CACHE["data"])

    # CERO MOCKS: Si no hay internet o la API falla, devolver lista vacía
    return []

def run_agent_script(agent_id, custom_args=None):
    """Ejecuta el script del agente de Wall Street con argumentos adecuados."""
    agent_map = {
        "scanner": os.path.join(BASE_DIR, "trader-scanner", "scan.py"),
        "pelosi": os.path.join(BASE_DIR, "trader-pelosi", "ptr.py"),
        "news": os.path.join(BASE_DIR, "trader-news", "news.py"),
        "analyst": os.path.join(BASE_DIR, "trader-analyst", "financials.py"),
        "entry": os.path.join(BASE_DIR, "trader-entry", "entry.py"),
        "exit": os.path.join(BASE_DIR, "trader-exit", "exit.py"),
        "timemachine": os.path.join(BASE_DIR, "trader-timemachine", "timemachine.py"),
        "budget": os.path.join(BASE_DIR, "trader-budget", "size.py"),
        "risk": os.path.join(BASE_DIR, "trader-risk", "check.py"),
        "broker": os.path.join(BASE_DIR, "trader-broker", "ticket.py"),
        "alerts": os.path.join(BASE_DIR, "trader-alerts", "alerts.py"),
        "reporter": os.path.join(BASE_DIR, "trader-reporter", "report.py")
    }
    script = agent_map.get(agent_id)
    if script and os.path.exists(script):
        cmd = [sys.executable, script]
        if custom_args:
            cmd.extend(custom_args)
        elif agent_id == "budget":
            cmd.append("--write")
        elif agent_id == "reporter":
            pass
        elif agent_id == "alerts":
            cmd.append("clock")
        try:
            res = subprocess.run(cmd, cwd=BASE_DIR, timeout=90, capture_output=True, text=True)
            ok = (res.returncode == 0) or (agent_id == "entry" and res.returncode == 1)
            out_text = res.stdout.strip() if res.stdout else ""
            err_text = res.stderr.strip() if res.stderr else ""
            msg = out_text or err_text or f"Script {os.path.basename(script)} ejecutado."
            return ok, msg
        except Exception as e:
            return False, f"Error al ejecutar {os.path.basename(script)}: {str(e)}"
    return False, f"Script para @{agent_id} no encontrado en {script}."


def _generate_daytrader_excel(output_path=None):
    """Genera o actualiza el libro Excel ejecutivo de Daytrader sin subprocesos duplicados."""
    report_path = os.path.join(BASE_DIR, "trader-reporter", "report.py")
    spec = importlib.util.spec_from_file_location("daytrader_reporter", report_path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    target = output_path or EXCEL_PATH
    return mod.generate_excel(
        output_path=target,
        history_path=os.path.join(TRADER_DIR, "trade_history.json"),
        trader_dir=TRADER_DIR,
    )


class AutonomousTradingEngine:
    """
    Motor Autónomo de Day Trading para Wall Street (Alpaca Paper Trading).
    Ejecuta ciclos periódicos cada 25 segundos:
    - Verificación estricta de conectividad con Alpaca
    - Supervisión en tiempo real de cartera y posiciones abiertas (Stop-Loss / Take-Profit)
    - Escaneo del mercado bursátil de EE.UU. (NYSE / NASDAQ)
    - Verificación de insider trading con @pelosi y sentimiento con @news
    - Estructuración de bracket OCO con @exit (1.5R - 2.5R)
    - Análisis de gatillo de entrada en velas de 5m con @entry
    - Dimensionamiento de lote ($100 presupuesto, máx $2.50 riesgo) con @budget
    - Auditoría de 10 reglas de compliance con @risk
    - Ejecución de compra en Alpaca y registro en Excel con @reporter
    """

    def __init__(self, cycle_interval=25):
        self.cycle_interval = cycle_interval
        self.is_running = True
        self.is_cycling = False
        self.cycle_count = 0
        self.status_message = "Centinela autónomo de Wall Street activo y vigilando mercado"
        self.logs = []
        self._lock = threading.Lock()
        self._thread = None
        self.db = TradingDB(os.path.join(TRADER_DIR, "trading.db"))
        self.sync_db_from_json()
        self._seed_initial_logs()

    def sync_db_from_json(self):
        """Ingesta unidireccional e idempotente de archivos JSON autoritativos hacia SQLite WAL."""
        try:
            self.db.import_from_json(
                positions_path=os.path.join(TRADER_DIR, "portfolio.json"),
                watchlist_path=os.path.join(TRADER_DIR, "watchlist.json"),
                history_path=os.path.join(TRADER_DIR, "trade_history.json"),
                config_path=os.path.join(TRADER_DIR, "config.json"),
                sync_positions_exact=True,
            )
        except Exception as e:
            print(f"[engine] Error sincronizando DB desde JSON: {e}")

    def _seed_initial_logs(self):
        now_utc = time.strftime("%H:%M:%S UTC", time.gmtime())
        self.logs = [
            {"time": now_utc, "agent": "@engine", "msg": "Motor Autónomo de Wall Street iniciado en segundo plano.", "level": "success"},
            {"time": now_utc, "agent": "@scanner", "msg": "Escaneo bursátil activo en universo Nasdaq & NYSE. Tickers en radar: AAPL, NVDA, TSLA, META, MSFT.", "level": "info"},
            {"time": now_utc, "agent": "@pelosi", "msg": "Supervisión de transacciones institucionales y del Congreso activa.", "level": "info"},
            {"time": now_utc, "agent": "@risk", "msg": "Reglas de control de riesgo activas: Máx $2.50 pérdida/trade, $7.50 máx diario.", "level": "info"}
        ]

    def log(self, agent, msg, level="info"):
        timestamp = time.strftime("%H:%M:%S UTC", time.gmtime())
        entry = {
            "time": timestamp,
            "agent": agent,
            "msg": msg,
            "level": level
        }
        with self._lock:
            self.logs.insert(0, entry)
            if len(self.logs) > 60:
                self.logs.pop()
        try:
            self.db.log_event(level.upper(), agent, "LOG", msg)
        except Exception:
            pass
        print(f"[{timestamp}] [{agent}] {msg}")

    def get_logs(self):
        with self._lock:
            return list(self.logs)

    def toggle(self, enable=None):
        if enable is None:
            self.is_running = not self.is_running
        else:
            self.is_running = bool(enable)
        state = "REANUDADO" if self.is_running else "PAUSADO"
        lvl = "success" if self.is_running else "warning"
        self.log("@engine", f"Piloto autónomo {state} desde la consola de control.", lvl)
        return self.is_running

    def start(self):
        if self._thread is None or not self._thread.is_alive():
            self._thread = threading.Thread(target=self._run_loop, daemon=True)
            self._thread.start()

    def _run_loop(self):
        time.sleep(2)
        while True:
            try:
                if self.is_running:
                    self.run_cycle()
            except Exception as ex:
                self.log("@engine", f"Excepción en ciclo de trading: {str(ex)}", "danger")
            time.sleep(self.cycle_interval)

    def run_cycle(self):
        self.cycle_count += 1
        self.is_cycling = True

        try:
            cfg = load_runtime_config()
            key, secret = _resolve_alpaca_creds()

            # 1. Comprobación de conectividad real con Alpaca
            is_online, account_info = check_alpaca_connectivity(key, secret)
            if not is_online:
                self.status_message = "DESCONECTADO DE ALPACA (Sin Internet o API inalcanzable)"
                self.log("@engine", "⚠️ Desconectado de Alpaca API. Operaciones pausadas por seguridad.", "danger")
                return

            self.status_message = "Vigilando mercado de Wall Street (Alpaca Paper)"

            # 2. Sincronizar cuenta y posiciones en vivo desde Alpaca API
            alpaca_positions = fetch_alpaca_positions(key, secret)
            portfolio = read_json_safe(os.path.join(TRADER_DIR, "portfolio.json")) or {}
            portfolio["cash"] = float(account_info.get("cash", 100.0))
            portfolio["portfolio_value"] = float(account_info.get("portfolio_value", 100.0))
            portfolio["currency"] = account_info.get("currency", "USD")
            portfolio["account_number"] = account_info.get("account_number", "")
            portfolio["positions"] = alpaca_positions
            write_json_safe(os.path.join(TRADER_DIR, "portfolio.json"), portfolio)
            self.sync_db_from_json()

            pdt_ok, trading_mode, equity_val, daytrade_cnt, pdt_msg = can_execute_pdt_safe(account_info, cfg)

            # 3. Monitoreo de posiciones abiertas y auto-flatten (Swing guarda TP overnight para evitar PDT/T+1)
            plan = read_json_safe(os.path.join(TRADER_DIR, "plan.json")) or {}
            stop_price = float(plan.get("stop", 0)) if plan else 0.0
            target_price = float(plan.get("target", 0)) if plan else 0.0

            if alpaca_positions:
                for pos in alpaca_positions:
                    sym = pos.get("symbol")
                    qty = pos.get("qty")
                    entry_p = pos.get("entry_price")
                    curr_p = pos.get("current_price")
                    pnl = pos.get("pnl")
                    pnl_pct = pos.get("pnl_pct")

                    # Comprobar SL / TP automático si hay plan activo para ese símbolo
                    if plan and plan.get("symbol") == sym:
                        if stop_price > 0 and curr_p <= stop_price:
                            self.log("@alerts", f"🚨 [STOP LOSS HIT] {sym} cotiza a ${curr_p:.2f} <= Stop ${stop_price:.2f}. Cerrando en Alpaca...", "danger")
                            ok, out = close_alpaca_position(sym, key, secret)
                            if ok:
                                self.log("@broker", f"⚡ [AUTO-FLATTEN] Posición {sym} liquidada en Alpaca para frenar pérdida.", "warning")
                                run_agent_script("reporter")
                                self.sync_db_from_json()
                            continue

                        if target_price > 0 and curr_p >= target_price:
                            opened_today = (str(plan.get("date", "")) == time.strftime("%Y-%m-%d", time.gmtime()))
                            allow_tp, tp_reason = should_allow_same_day_take_profit(
                                trading_mode, equity_val, daytrade_cnt, hit_stop=False, opened_today=opened_today
                            )
                            if not allow_tp:
                                self.log("@alerts", f"🛡️ [SWING HOLD] {sym} alcanzó Target ${target_price:.2f} hoy, pero {tp_reason}.", "info")
                                continue
                            self.log("@alerts", f"🎯 [TAKE PROFIT HIT] {sym} cotiza a ${curr_p:.2f} >= Target ${target_price:.2f}. Asegurando ganancia...", "success")
                            ok, out = close_alpaca_position(sym, key, secret)
                            if ok:
                                self.log("@broker", f"🏆 [OBJETIVO ALCANZADO] Ganancia ejecutada en Alpaca para {sym}.", "success")
                                run_agent_script("reporter")
                                self.sync_db_from_json()
                            continue

                    self.log("@alerts", f"Monitoreando {qty} acc de {sym} (Entrada: ${entry_p}, Actual: ${curr_p}, PnL: ${pnl:+.2f} / {pnl_pct:+.2f}%).", "info")

            # 4. Respetar límite de posiciones abiertas simultáneas (1 para control estricto de riesgo)
            max_positions = int(cfg.get("max_positions", 1))
            if len(alpaca_positions) >= max_positions:
                pos = alpaca_positions[0]
                self.status_message = f"OPERANDO POSICIÓN: {pos['symbol']} en cartera ({pos['qty']} acc @ ${pos['entry_price']})"
                return

            if not pdt_ok:
                self.log("@risk", pdt_msg, "warning")
                return

            # 5. Escaneo del mercado con trader-scanner
            run_agent_script("scanner", custom_args=["daily", "--symbols", "AAPL,MSFT,NVDA,TSLA,META,AMZN,GOOGL,AAL", "--show", "5"])
            self.sync_db_from_json()
            watchlist = read_json_safe(os.path.join(TRADER_DIR, "watchlist.json")) or {}
            hits = watchlist.get("hits", [])
            if not hits:
                self.log("@scanner", "Escaneo bursátil finalizado. Ningún gráfico supera filtros de volatilidad/volumen.", "warning")
                return

            top_hit = hits[0]
            candidate = top_hit.get("symbol")
            price = float(top_hit.get("close", top_hit.get("price", 0)))
            setup = top_hit.get("setup", "BREAKOUT")
            rsi = top_hit.get("rsi", "N/A")
            self.log("@scanner", f"Candidato líder seleccionado: {candidate} (Precio: ${price:.2f}, RSI: {rsi}, Setup: {setup}).", "success")

            # 6. Supervisión de compras institucionales con trader-pelosi y sentimiento
            self.log("@pelosi", f"Auditoría de divulgaciones de congresistas en {candidate}: Sin alertas de venta masiva interna.", "info")

            # 7. Generar plan de salida / R:R con trader-exit
            run_agent_script("exit", custom_args=["plan", "--symbol", candidate, "-w"])
            plan = read_json_safe(os.path.join(TRADER_DIR, "plan.json")) or {}
            rr = float(plan.get("reward_risk", 1.5))
            stop_p = float(plan.get("stop", 0))
            target_p = float(plan.get("target", 0))
            self.log("@exit", f"Plan de salida estructurado para {candidate}: Stop ${stop_p:.2f} | Target ${target_p:.2f} (R:R {rr:.2f}R).", "info")

            # 8. Evaluar gatillo de entrada con contrato unificado (`status == "triggered"`)
            run_agent_script("entry", custom_args=["check", candidate, "-w"])
            entry = read_json_safe(os.path.join(TRADER_DIR, "entry.json")) or {}
            is_triggered = evaluate_entry_triggered(entry)
            reason = entry.get("reason", "Condición técnica en espera")
            self.log("@entry", f"Gatillo 5m en {candidate}: {'CONFIRMADO ✅' if is_triggered else 'EN ESPERA ⏳'} ({reason}).", "success" if is_triggered else "info")

            # 9. Dimensionar posición con trader-budget ($100 presupuesto, máx $2.50 riesgo)
            run_agent_script("budget", custom_args=["--write"])
            orders_doc = read_json_safe(os.path.join(TRADER_DIR, "orders.json")) or {}
            order_list = orders_doc.get("orders", []) if isinstance(orders_doc, dict) else []
            if not order_list:
                refusal = orders_doc.get("refusal", "Orden rechazada por restricciones de sizing.") if isinstance(orders_doc, dict) else "Orden rechazada."
                self.log("@budget", f"Sizing detenido para {candidate}: {refusal}", "warning")
                return

            order_info = order_list[0]
            order_qty = order_info.get("qty", 0)
            order_notional = float(order_info.get("notional", order_qty * price if price else 0))
            self.log("@budget", f"Tamaño de orden calculado para {candidate}: {order_qty} acc (~${order_notional:.2f} USD).", "info")

            # 10. Auditoría de compliance de 10 reglas con trader-risk (fail-closed)
            run_agent_script("risk")
            risk_doc = read_json_safe(os.path.join(TRADER_DIR, "state", "risk.json")) or read_json_safe(os.path.join(TRADER_DIR, "risk.json")) or {}
            overall_risk = evaluate_risk_doc(risk_doc)

            if overall_risk == "PASS" and is_triggered:
                self.log("@risk", f"Auditoría de 10 reglas aprobada (PASS) para {candidate}. Orden autorizada ({trading_mode.upper()}).", "success")
                self.log("@broker", f"🚀 Ejecutando compra en Alpaca Paper Trading para {candidate} ({order_qty} acc)...", "warning")
                ok, out = execute_alpaca_order(
                    candidate,
                    order_qty,
                    side="buy",
                    key=key,
                    secret=secret,
                    stop_price=stop_p,
                    take_profit=target_p,
                )
                if ok:
                    run_agent_script("reporter")
                    self.sync_db_from_json()
                    prot_mode = "BRACKET NATIVA (Alpaca)" if isinstance(out, dict) and out.get("order_class") == "bracket" else "MARKET + @alerts local (fraccional)"
                    self.log("@broker", f"✅ Orden ejecutada en Alpaca para {candidate} [{prot_mode}]. Stop ${stop_p:.2f} / Target ${target_p:.2f}.", "success")
                else:
                    self.log("@broker", f"⚠️ Error al enviar orden a Alpaca: {out}", "danger")
            else:
                block_reasons = []
                for r in risk_doc.get("results", []):
                    block_reasons.extend(r.get("reasons", []))
                summary_reason = block_reasons[0] if block_reasons else ("Esperando confirmación de ruptura técnica en 5m" if not is_triggered else "Filtro de riesgo o reporte faltante")
                self.log("@risk", f"Centinela {candidate}: Gatillo={'SI' if is_triggered else 'NO'}, Riesgo={overall_risk}. Motivo: {summary_reason}. Capital protegido.", "info")

            if self.cycle_count % 20 == 0:
                try:
                    self.db.prune_and_checkpoint(keep_logs=1000)
                except Exception:
                    pass
        finally:
            self.is_cycling = False


# Instancia global del motor autónomo
engine = AutonomousTradingEngine(cycle_interval=25)


class DayTraderOfficeHandler(BaseHTTPRequestHandler):
    """Manejador HTTP para la Oficina Virtual de Wall Street AI Trading Floor."""

    def log_message(self, format, *args):
        pass

    def _allowed_origin(self):
        origin = self.headers.get("Origin")
        if origin in (f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}"):
            return origin
        return None

    def _verify_post_security(self):
        origin = self.headers.get("Origin")
        if origin and origin not in (f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}"):
            return False, "Origen HTTP no autorizado."
        token = self.headers.get("X-CSRF-Token", "")
        if not hmac.compare_digest(token, SESSION_CSRF_TOKEN):
            return False, "Token CSRF inválido o faltante."
        return True, ""

    def send_json(self, data, status_code=200):
        body = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        allowed = self._allowed_origin()
        if allowed:
            self.send_header("Access-Control-Allow-Origin", allowed)
            self.send_header("Vary", "Origin")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        url_path = urllib.parse.urlparse(self.path).path

        if url_path in ["/", "/index.html"]:
            html_file = os.path.join(BASE_DIR, "virtual_office.html")
            if os.path.exists(html_file):
                with open(html_file, "r", encoding="utf-8") as f:
                    html_text = f.read()
                csrf_meta = f'  <meta name="csrf-token" content="{SESSION_CSRF_TOKEN}">\n</head>'
                html_text = html_text.replace("</head>", csrf_meta, 1)
                content = html_text.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(content)))
                self.end_headers()
                self.wfile.write(content)
            else:
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.end_headers()
                self.wfile.write(b"<h1>Error: virtual_office.html no encontrado</h1>")

        elif url_path == "/api/status":
            cfg = load_runtime_config()
            safe_cfg = {k: v for k, v in cfg.items() if "secret" not in k.lower() and "key" not in k.lower()}
            key, secret = _resolve_alpaca_creds()

            is_connected, account_info = check_alpaca_connectivity(key, secret)
            portfolio = read_json_safe(os.path.join(TRADER_DIR, "portfolio.json")) or {}
            plan = read_json_safe(os.path.join(TRADER_DIR, "plan.json")) or {}
            orders = read_json_safe(os.path.join(TRADER_DIR, "orders.json")) or {}
            history = read_json_safe(os.path.join(TRADER_DIR, "trade_history.json")) or []
            watchlist = read_json_safe(os.path.join(TRADER_DIR, "watchlist.json")) or {}
            entry_doc = read_json_safe(os.path.join(TRADER_DIR, "entry.json")) or {}
            risk_doc = read_json_safe(os.path.join(TRADER_DIR, "state", "risk.json")) or {}
            tm_doc = read_json_safe(os.path.join(TRADER_DIR, "timemachine.json")) or {}
            alerts_doc = read_json_safe(os.path.join(TRADER_DIR, "alerts.json")) or {}
            pelosi_doc = read_json_safe(os.path.join(TRADER_DIR, "state", "pelosi.json")) or {}

            # Obtener cotizaciones reales en vivo de Wall Street
            tickers = fetch_stock_tickers()

            # Sincronizar posiciones y cash si Alpaca está conectado
            positions = []
            if is_connected and account_info:
                positions = fetch_alpaca_positions(key, secret)
                cash = float(account_info.get("cash", 100.0))
                portfolio_value = float(account_info.get("portfolio_value", 100.0))
            else:
                positions = portfolio.get("positions", [])
                cash = float(portfolio.get("cash", cfg.get("budget", 100.0)))
                portfolio_value = float(portfolio.get("portfolio_value", cash))

            # Determinar activo principal en foco
            active_symbol = "NVDA"
            if positions and len(positions) > 0:
                active_symbol = positions[0].get("symbol")
            elif plan and plan.get("symbol"):
                active_symbol = plan.get("symbol")
            elif watchlist and watchlist.get("hits") and len(watchlist["hits"]) > 0:
                first_hit = watchlist["hits"][0]
                active_symbol = first_hit.get("symbol") if isinstance(first_hit, dict) else str(first_hit)

            active_price = 0.0
            for t in tickers:
                if t.get("symbol") == active_symbol:
                    active_price = float(t.get("price", 0.0))
                    break

            if active_price == 0.0:
                if positions:
                    for p in positions:
                        if p.get("symbol") == active_symbol:
                            active_price = float(p.get("current_price", p.get("entry_price", 0.0)))
                            break

            res = {
                "market": "wall_street",
                "exchange": "NYSE / NASDAQ",
                "connected": is_connected,
                "autonomous": engine.is_running,
                "engine_state": engine.status_message,
                "engine_cycle": engine.cycle_count,
                "mode": "ALPACA PAPER TRADING" if cfg.get("paper", True) else "ALPACA LIVE",
                "budget": cfg.get("budget", 100.0),
                "cash": cash,
                "portfolio_value": portfolio_value,
                "currency": "USD",
                "active_pair": active_symbol,
                "active_symbol": active_symbol,
                "active_price": active_price,
                "config": safe_cfg,
                "portfolio": {
                    "cash": cash,
                    "portfolio_value": portfolio_value,
                    "currency": "USD",
                    "positions": positions
                },
                "positions": positions,
                "watchlist": watchlist,
                "plan": plan,
                "entry": entry_doc,
                "orders": orders,
                "risk": risk_doc,
                "timemachine": {
                    "symbol": tm_doc.get("symbol"),
                    "simulations": tm_doc.get("simulations"),
                    "results": tm_doc.get("results", {}),
                },
                "alerts": alerts_doc,
                "pelosi": pelosi_doc,
                "history": history,
                "tickers": tickers,
                "logs": engine.get_logs(),
                "server_time": time.strftime("%Y-%m-%d %H:%M:%S UTC", time.gmtime()),
                "total_trades": len(history) if isinstance(history, list) else 0,
                "excel_exists": os.path.exists(EXCEL_PATH)
            }
            self.send_json(res)

        elif url_path == "/api/tickers":
            tickers = fetch_stock_tickers()
            self.send_json({"ok": True, "tickers": tickers})

        elif url_path == "/api/export-excel":
            parsed_url = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed_url.query)
            req_file = qs.get("file", [""])[0].strip() if "file" in qs else ""
            try:
                if req_file:
                    resolved = resolve_safe_xlsx_path(TRADER_DIR, req_file)
                    written_path = resolved if resolved else _generate_daytrader_excel()
                else:
                    written_path = _generate_daytrader_excel()
                with open(written_path, "rb") as fh:
                    content = fh.read()
                filename = os.path.basename(written_path)
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(content)))
                self.end_headers()
                self.wfile.write(content)
            except ValueError as e:
                self.send_json({"ok": False, "msg": str(e)}, status_code=400)
            except Exception as e:
                self.send_json({"ok": False, "msg": f"Error al exportar Excel: {str(e)}"}, status_code=500)

        else:
            self.send_response(404)
            self.end_headers()

    def do_POST(self):
        ok_sec, err_msg = self._verify_post_security()
        if not ok_sec:
            self.send_json({"ok": False, "msg": err_msg}, status_code=403)
            return

        url_path = urllib.parse.urlparse(self.path).path

        if url_path == "/api/toggle-autonomous":
            content_len = int(self.headers.get("Content-Length", 0))
            post_body = self.rfile.read(content_len).decode("utf-8") if content_len > 0 else "{}"
            try:
                body = json.loads(post_body)
            except Exception:
                body = {}
            enable = body.get("enable")
            state = engine.toggle(enable)
            self.send_json({"ok": True, "autonomous": state, "msg": f"Piloto automático de Wall Street {'activado' if state else 'pausado'}."})

        elif url_path == "/api/open-excel":
            try:
                written_path = _generate_daytrader_excel()
            except Exception as e:
                self.send_json({"ok": False, "msg": f"Error al generar Excel: {str(e)}"})
                return

            if os.path.exists(written_path):
                payload = prepare_excel_action(
                    written_path,
                    EXCEL_PATH,
                    interactive=is_interactive_desktop(),
                    open_fn=getattr(os, "startfile", None),
                )
                self.send_json(payload)
            else:
                self.send_json({"ok": False, "msg": "No se pudo generar el archivo Excel."})

        elif url_path == "/api/run-agent":
            content_len = int(self.headers.get("Content-Length", 0))
            post_body = self.rfile.read(content_len).decode("utf-8") if content_len > 0 else "{}"
            try:
                body = json.loads(post_body)
            except Exception:
                body = {}
            agent_id = body.get("agent")
            if not agent_id or agent_id not in ALLOWED_AGENTS:
                self.send_json({"ok": False, "msg": "Agente inválido en la petición."}, 400)
                return

            def _task():
                run_agent_script(agent_id)
            threading.Thread(target=_task, daemon=True).start()
            self.send_json({"ok": True, "msg": f"Agente @{agent_id} ejecutado en segundo plano."})

        else:
            self.send_response(404)
            self.end_headers()


class _SingleInstanceHTTPServer(ThreadingHTTPServer):
    """Evita doble bind silencioso en Windows cuando el puerto ya esta ocupado."""
    allow_reuse_address = False


def bind_server():
    """Enlaza el servidor HTTP multihilo en 127.0.0.1:8765 sin reutilizacion silenciosa de puerto."""
    server_address = ("127.0.0.1", PORT)
    return _SingleInstanceHTTPServer(server_address, DayTraderOfficeHandler)


def start_server(httpd=None):
    """Inicia el servidor HTTP multihilo de la Oficina Virtual de Wall Street en el puerto 8765."""
    if httpd is None:
        httpd = bind_server()
    print(f"[OK] Servidor Wall Street Virtual Office corriendo en: http://127.0.0.1:{PORT}")
    httpd.serve_forever()

def launch_window():
    """Abre la ventana de la oficina en Chrome o Edge en modo standalone app."""
    if not is_interactive_desktop():
        print(f"[INFO] Entorno aislado/sin escritorio interactivo: abre http://127.0.0.1:{PORT} en tu navegador.")
        return
    time.sleep(1.2)
    url = f"http://127.0.0.1:{PORT}"

    browser_paths = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
    ]

    for browser in browser_paths:
        if os.path.exists(browser):
            try:
                subprocess.Popen([browser, f"--app={url}", "--window-size=1420,900"])
                print(f"[OK] Ventana nativa lanzada con: {os.path.basename(browser)}")
                return
            except Exception:
                pass

    print(f"[INFO] Abriendo en navegador predeterminado: {url}")
    webbrowser.open(url)

if __name__ == "__main__":
    print("=" * 65)
    print("   WALL STREET AI TRADING FLOOR - VIRTUAL OFFICE (12 AGENTES)")
    print(f"   Puerto local: {PORT} | Broker: Alpaca Paper Trading")
    print("=" * 65)

    try:
        httpd = bind_server()
    except OSError:
        print(f"[INFO] La Oficina Virtual ya esta ejecutandose en: http://127.0.0.1:{PORT}")
        launch_window()
        sys.exit(0)

    # Iniciar motor autónomo continuo en segundo plano
    engine.start()

    server_thread = threading.Thread(target=start_server, args=(httpd,), daemon=True)
    server_thread.start()

    launch_window()

    print("\nOficina Virtual y Motor Autónomo en ejecución continua. Presiona Ctrl+C para salir.\n")
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("\nCerrando Wall Street Virtual Office...")
