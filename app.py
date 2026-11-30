"""TRAZA+ - seguimiento de pedidos de grifería dentro del centro de distribución.

Modo predeterminado: sin datos hasta que se conecte SAP EWM o se importe un archivo Excel.
La conexión con SAP EWM solo se activa con endpoints y credenciales autorizados por TI.
La aplicación realiza consultas de lectura; no modifica pedidos ni ejecuta tareas en SAP.
"""
from __future__ import annotations

import logging
import os
from datetime import datetime, timezone
from threading import RLock
from typing import Any

from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request

from services.ewm_connector import EWMConnector, EWMConfigurationError, EWMConnectionError
from services.ai_service import AIService, AIConfigurationError, AIServiceError
from services.excel_importer import import_ewm_workbook

load_dotenv()

app = Flask(__name__)
app.config["JSON_AS_ASCII"] = False
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024
app.logger.setLevel(logging.INFO)

LOCK = RLock()
EWM = EWMConnector.from_environment()
AI = AIService.from_environment()


def utc_now() -> datetime:
    """Devuelve la fecha y hora actual en UTC."""
    return datetime.now(timezone.utc)


def iso(value: datetime) -> str:
    """Convierte una fecha a formato ISO 8601 terminado en Z cuando está en UTC."""
    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)
    return value.astimezone(timezone.utc).isoformat().replace("+00:00", "Z")


LIVE_ORDERS: list[dict[str, Any]] = []
LIVE_LAST_SYNC: str | None = None
LIVE_ERROR: str | None = None
IMPORTED_ORDERS: list[dict[str, Any]] = []
IMPORTED_META: dict[str, Any] | None = None
ACTIVE_SOURCE: str = "none"


def is_live_mode() -> bool:
    return ACTIVE_SOURCE == "sap_ewm" and bool(LIVE_ORDERS)


def is_excel_mode() -> bool:
    return ACTIVE_SOURCE == "excel" and bool(IMPORTED_ORDERS)


def current_data_mode() -> str:
    if is_live_mode():
        return "SAP EWM"
    if is_excel_mode():
        return "Archivo Excel"
    return "Sin datos"


def current_orders() -> list[dict[str, Any]]:
    # La fuente activa corresponde al último método que importó/recibió información.
    if is_live_mode():
        with LOCK:
            return list(LIVE_ORDERS)
    if is_excel_mode():
        with LOCK:
            return list(IMPORTED_ORDERS)
    return []


def parse_time(value: str | None) -> datetime | None:
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        return parsed
    except ValueError:
        return None


def elapsed_minutes(order: dict[str, Any]) -> int | None:
    start = parse_time(order.get("stage_started_at"))
    if not start:
        return None
    return max(0, int((utc_now() - start).total_seconds() // 60))


def thresholds() -> dict[str, int] | None:
    # El extracto Excel no contiene marcas de tiempo por cada etapa ni SLA aprobados.
    # Por ello no se calculan demoras sobre datos importados.
    if is_excel_mode() or not is_live_mode():
        return None
    raw = {
        "Picking": os.getenv("SLA_PICKING_MINUTES", "").strip(),
        "Empaque": os.getenv("SLA_EMPAQUE_MINUTES", "").strip(),
        "Zona de despacho": os.getenv("SLA_STAGING_MINUTES", "").strip(),
        "Cargue": os.getenv("SLA_LOADING_MINUTES", "").strip(),
    }
    if not any(raw.values()):
        return None
    try:
        return {k: int(v) for k, v in raw.items() if v}
    except ValueError:
        return None


def order_alert(order: dict[str, Any], limits: dict[str, int] | None) -> dict[str, Any] | None:
    if not limits:
        return None
    stage = order.get("stage", "")
    limit = limits.get(stage)
    elapsed = elapsed_minutes(order)
    if limit is None or elapsed is None or elapsed <= limit:
        return None
    return {
        "order_id": order.get("order_id"),
        "stage": stage,
        "location": order.get("location") or "Sin ubicación informada",
        "elapsed_minutes": elapsed,
        "limit_minutes": limit,
        "overdue_minutes": elapsed - limit,
        "level": "Demora",
        "note": "El tiempo registrado supera el límite configurado; requiere revisión operativa.",
    }


def all_alerts(orders: list[dict[str, Any]]) -> list[dict[str, Any]]:
    limits = thresholds()
    if not limits:
        return []
    alerts = [alert for order in orders if (alert := order_alert(order, limits))]
    return sorted(alerts, key=lambda x: x["overdue_minutes"], reverse=True)


def summary(orders: list[dict[str, Any]]) -> dict[str, Any]:
    stage_counts: dict[str, int] = {}
    status_counts = {
        "INICIADO": 0,
        "EN PROCESO": 0,
        "COMPLETADO": 0,
        "NO INFORMADO": 0,
    }

    for order in orders:
        stage = order.get("stage") or "Etapa no determinada"
        stage_counts[stage] = stage_counts.get(stage, 0) + 1

        status = str(order.get("status") or "NO INFORMADO").upper()
        if status not in status_counts:
            status = "NO INFORMADO"
        status_counts[status] += 1

    if is_excel_mode():
        meta = IMPORTED_META or {}
        source_statuses = [
            str(order.get("source_status") or "")
            for order in orders
        ]
        shipped_count = sum(value == "Despachado" for value in source_statuses)
        scheduled_count = sum(
            value == "Programado para despacho" for value in source_statuses
        )
        mixed_count = sum(
            value == "Fechas mixtas / revisar despacho" for value in source_statuses
        )

        return {
            "total_orders": len(orders),
            "active_orders": status_counts["INICIADO"] + status_counts["EN PROCESO"],
            "shipped_orders": shipped_count,
            "scheduled_orders": scheduled_count,
            "mixed_date_orders": mixed_count,
            "delayed_orders": None,
            "loading_orders": None,
            "total_documents": meta.get("unique_documents", 0),
            "total_products": meta.get("unique_products", 0),
            "total_transport_units": meta.get("unique_transport_units", 0),
            "total_ump": meta.get("unique_ump_ids", 0),
            "total_locations": meta.get("unique_locations", 0),
            "stage_counts": stage_counts,
            "simulation_counts": status_counts,
            "average_stage_minutes": None,
            "alerts_configured": False,
            "data_mode": "Archivo Excel",
            "last_sync": meta.get("loaded_at"),
            "warning": (
                f"Datos cargados desde {meta.get('file_name', 'archivo Excel')}. "
                "Las UPM, ubicaciones y fases identificadas como ficticias "
                "son datos de simulación. No se calculan demoras reales "
                "sin marcas de tiempo por etapa y SLA aprobados."
            ),
            "data_metrics": meta,
        }

    if not orders:
        return {
            "total_orders": 0,
            "active_orders": 0,
            "shipped_orders": 0,
            "scheduled_orders": 0,
            "delayed_orders": 0,
            "loading_orders": 0,
            "total_documents": 0,
            "total_products": 0,
            "total_transport_units": 0,
            "total_ump": 0,
            "total_locations": 0,
            "stage_counts": {},
            "simulation_counts": status_counts,
            "average_stage_minutes": None,
            "alerts_configured": False,
            "data_mode": "Sin datos",
            "last_sync": None,
            "warning": "No hay datos disponibles. Conecta SAP EWM o importa un extracto Excel.",
            "data_metrics": {},
        }

    alerts = all_alerts(orders)
    durations = [
        elapsed_minutes(order)
        for order in orders
        if elapsed_minutes(order) is not None
    ]
    return {
        "total_orders": len(orders),
        "active_orders": sum(1 for order in orders if order.get("stage") != "Despachado"),
        "shipped_orders": sum(1 for order in orders if order.get("stage") == "Despachado"),
        "scheduled_orders": 0,
        "delayed_orders": len(alerts),
        "loading_orders": sum(
            1 for order in orders
            if order.get("stage") in ("Cargue", "Puerta de embarque")
        ),
        "total_documents": 0,
        "total_products": 0,
        "total_transport_units": 0,
        "total_ump": 0,
        "total_locations": 0,
        "stage_counts": stage_counts,
        "simulation_counts": status_counts,
        "average_stage_minutes": (
            round(sum(durations) / len(durations)) if durations else None
        ),
        "alerts_configured": thresholds() is not None,
        "data_mode": "SAP EWM",
        "last_sync": LIVE_LAST_SYNC if is_live_mode() else None,
        "warning": LIVE_ERROR or "Información recibida desde la conexión SAP EWM.",
    }


def ai_context(orders: list[dict[str, Any]]) -> dict[str, Any]:
    """Minimiza los campos enviados al servicio IA; no incluye clientes ni nombres."""
    limits = thresholds()
    rows = []
    for o in orders[:100]:
        rows.append({
            "pedido": o.get("order_id"),
            "etapa": o.get("stage"),
            "estado": o.get("status"),
            "ubicacion_registrada": o.get("location"),
            "minutos_en_etapa": elapsed_minutes(o),
            "productos": [
                {"referencia": x.get("reference"), "cantidad": x.get("quantity")}
                for x in o.get("items", [])
            ],
            "eventos": [
                {"fecha_hora": e.get("event_time"), "evento": e.get("event"), "etapa": e.get("stage"), "ubicacion": e.get("location")}
                for e in o.get("events", [])
            ],
        })
    return {"origen": current_data_mode(), "pedidos": rows,
            "registros_limitados_a_100": len(orders) > 100,
            "alertas_calculadas": all_alerts(orders), "umbrales_minutos": limits}


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/api/health")
def api_health():
    mode = "sap_ewm" if is_live_mode() else ("excel" if is_excel_mode() else "no_data")
    return jsonify({"ok": True, "mode": mode, "orders": len(current_orders())})


@app.get("/api/import/status")
def api_import_status():
    return jsonify({"loaded": is_excel_mode(), "metadata": IMPORTED_META if is_excel_mode() else None,
                    "mode": current_data_mode()})


@app.post("/api/import/excel")
def api_import_excel():
    global IMPORTED_ORDERS, IMPORTED_META, ACTIVE_SOURCE
    uploaded = request.files.get("excel_file")
    if uploaded is None or not uploaded.filename:
        return jsonify({"error": "Selecciona un archivo Excel .xlsx para importar."}), 400
    filename = uploaded.filename
    if not filename.lower().endswith(".xlsx"):
        return jsonify({"error": "El formato permitido es .xlsx. Guarda el archivo como Libro de Excel (*.xlsx)."}), 400
    try:
        file_bytes = uploaded.read()
        orders, metadata = import_ewm_workbook(file_bytes, filename)
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        app.logger.exception("Fallo al importar archivo Excel")
        return jsonify({"error": "No fue posible procesar el archivo. Revisa su estructura y vuelve a intentarlo."}), 400
    with LOCK:
        IMPORTED_ORDERS = orders
        IMPORTED_META = metadata
        ACTIVE_SOURCE = "excel"
    return jsonify({"ok": True, "message": "Archivo importado correctamente. TRAZA+ utilizará estos datos hasta que se cargue otro archivo o se reinicie el servidor.",
                    "metadata": metadata, "total_orders": len(orders)})


@app.post("/api/import/clear")
def api_import_clear():
    global IMPORTED_ORDERS, IMPORTED_META, ACTIVE_SOURCE
    with LOCK:
        IMPORTED_ORDERS = []
        IMPORTED_META = None
        if ACTIVE_SOURCE == "excel":
            ACTIVE_SOURCE = "none"
    return jsonify({"ok": True, "message": "Se retiró el archivo importado. TRAZA+ quedó sin datos hasta conectar SAP EWM o importar otro Excel."})


@app.get("/api/filters")
def api_filters():
    orders = current_orders()
    stages = sorted({str(o.get("stage")) for o in orders if o.get("stage")})
    months = sorted({month for o in orders for month in o.get("goods_issue_months", [])})
    return jsonify({"stages": stages, "months": months, "mode": current_data_mode()})


@app.get("/api/summary")
def api_summary():
    return jsonify(summary(current_orders()))


@app.get("/api/orders")
def api_orders():
    orders = current_orders()
    query = request.args.get("q", "").strip().casefold()
    stage = request.args.get("stage", "").strip()
    status = request.args.get("status", "").strip()
    month = request.args.get("month", "").strip()
    result = []
    for order in orders:
        # Los extractos EWM pueden traer las unidades de transporte como
        # cadenas simples o como objetos normalizados. La búsqueda admite ambos.
        searchable = [order.get("order_id"), order.get("delivery_id"), order.get("customer_order")]
        for key in ("document_ids", "phases", "recipient_codes", "carriers", "itineraries"):
            values = order.get(key, []) or []
            searchable.extend(values if isinstance(values, list) else [values])
        searchable.extend(item.get("reference") for item in (order.get("items", []) or []) if isinstance(item, dict))
        searchable.extend(item.get("transport_unit") for item in (order.get("items", []) or []) if isinstance(item, dict))
        for key, fields in (("transport_units", ("transport_unit_id", "dt_id", "id")),
                            ("dt_units", ("transport_unit_id", "dt_id", "id")),
                            ("ump_units", ("ump_id", "id"))):
            for unit in order.get(key, []) or []:
                if isinstance(unit, dict):
                    searchable.extend(unit.get(field) for field in fields)
                else:
                    searchable.append(unit)
        if query and not any(query in str(value or "").casefold() for value in searchable):
            continue
        if stage and order.get("stage") != stage:
            continue
        if status and order.get("status") != status:
            continue
        if month and month not in order.get("goods_issue_months", []):
            continue
        result.append(order)
    total = len(result)
    # La tabla solo necesita campos de resumen. Las posiciones completas se
    # consultan bajo demanda en /api/orders/<id>, evitando respuestas JSON masivas.
    limit = min(max(request.args.get("limit", default=300, type=int) or 300, 1), 500)
    page = max(request.args.get("page", default=1, type=int) or 1, 1)
    start = (page - 1) * limit
    page_rows = result[start:start + limit]
    compact = []
    for order in page_rows:
        compact.append({
            "order_id": order.get("order_id"),
            "order_id_type": order.get("order_id_type"),
            "customer_order": order.get("customer_order"),
            "delivery_id": order.get("delivery_id"),
            "document_ids": order.get("document_ids", []),
            "order_id_type": order.get("order_id_type"),
            "stage": order.get("stage"),
            "location": order.get("location"),
            "status": order.get("status"),
            "elapsed_minutes": order.get("elapsed_minutes"),
            "stage_started_at": order.get("stage_started_at"),
            "last_goods_issue_date": order.get("last_goods_issue_date"),
            "position_count": len(order.get("items", [])),
            "unique_product_count": len({item.get("reference") for item in order.get("items", []) if item.get("reference")}),
            "goods_issue_months": order.get("goods_issue_months", []),
            "ump_ids": order.get("ump_ids", []),
            "ump_units": order.get("ump_units", []),
            "locations": order.get("locations", []),
            "phase_steps": order.get("phase_steps", []),
            "simulation": order.get("simulation", {}),
            "source_status": order.get("source_status"),
            "is_simulated": order.get("is_simulated", False),
        })
    return jsonify({"orders": compact, "total": total, "shown": len(compact), "page": page, "limit": limit,
                    "has_more": start + len(compact) < total, "mode": current_data_mode()})


@app.get("/api/orders/<order_id>")
def api_order_detail(order_id: str):
    order = next((o for o in current_orders() if str(o.get("order_id") or "").casefold() == order_id.casefold()), None)
    if not order:
        return jsonify({"error": "No se encontró el pedido en los registros disponibles."}), 404
    order = dict(order)
    order["elapsed_minutes"] = elapsed_minutes(order)
    order["alert"] = order_alert(order, thresholds())
    return jsonify(order)


@app.get("/api/alerts")
def api_alerts():
    orders = current_orders()

    if not orders:
        return jsonify({
            "alerts": [],
            "progress": [],
            "configured": False,
            "message": "No hay datos disponibles para generar alertas.",
        })

    if is_excel_mode():
        progress = []
        for order in orders:
            simulation = order.get("simulation") or {}
            steps = simulation.get("steps") or order.get("phase_steps") or []
            if not steps:
                continue

            progress.append({
                "order_id": order.get("order_id"),
                "status": simulation.get("status") or order.get("status"),
                "stage": simulation.get("stage") or order.get("stage"),
                "location": order.get("location"),
                "locations": order.get("locations", []),
                "ump_ids": order.get("ump_ids", []),
                "steps": steps,
                "is_simulated": True,
            })

        return jsonify({
            "alerts": [],
            "progress": progress,
            "configured": False,
            "message": (
                "Se muestra el avance de las fases simuladas. "
                "No se calculan demoras reales sin tiempos de inicio por etapa "
                "y límites operativos aprobados."
            ),
        })

    limits = thresholds()
    if not limits:
        return jsonify({
            "alerts": [],
            "progress": [],
            "configured": False,
            "message": (
                "Los tiempos objetivo para datos de SAP EWM "
                "aún no han sido definidos por Operaciones."
            ),
        })

    return jsonify({
        "alerts": all_alerts(orders),
        "progress": [],
        "configured": True,
        "message": "Alertas calculadas con los límites configurados por Operaciones.",
    })


@app.get("/api/integration/status")
def api_integration_status():
    return jsonify(EWM.status())


@app.post("/api/integration/check")
def api_integration_check():
    try:
        return jsonify(EWM.check())
    except (EWMConfigurationError, EWMConnectionError) as exc:
        return jsonify({"connected": False, "status": "error", "message": str(exc)}), 400


@app.post("/api/integration/refresh")
def api_integration_refresh():
    global LIVE_ORDERS, LIVE_LAST_SYNC, LIVE_ERROR, ACTIVE_SOURCE
    try:
        fetched = EWM.fetch_orders()
        with LOCK:
            LIVE_ORDERS = fetched
            LIVE_LAST_SYNC = iso(utc_now())
            LIVE_ERROR = None
            ACTIVE_SOURCE = "sap_ewm"
        return jsonify({"ok": True, "orders_received": len(fetched), "last_sync": LIVE_LAST_SYNC,
                        "message": "Consulta completada. Verifica que los campos correspondan con los registros de SAP EWM."})
    except (EWMConfigurationError, EWMConnectionError) as exc:
        with LOCK:
            LIVE_ERROR = str(exc)
        return jsonify({"ok": False, "message": str(exc)}), 400


@app.get("/api/ai/status")
def api_ai_status():
    return jsonify(AI.status())


def run_ai(kind: str, question: str | None = None):
    context = ai_context(current_orders())
    try:
        text = AI.generate(kind=kind, context=context, question=question)
        return jsonify({"ok": True, "text": text, "source": context["origen"], "generated_at": iso(utc_now())})
    except (AIConfigurationError, AIServiceError) as exc:
        return jsonify({"ok": False, "error": str(exc)}), 503


@app.post("/api/ai/report")
def api_ai_report():
    payload = request.get_json(silent=True) or {}
    report_type = str(payload.get("report_type", "general")).strip()[:40]
    return run_ai("report", f"Tipo de informe solicitado: {report_type}.")


@app.post("/api/ai/delays")
def api_ai_delays():
    return run_ai("delays")


@app.post("/api/ai/ask")
def api_ai_ask():
    payload = request.get_json(silent=True) or {}
    question = str(payload.get("question", "")).strip()
    if not question or len(question) > 500:
        return jsonify({"ok": False, "error": "Escribe una pregunta de máximo 500 caracteres."}), 400
    return run_ai("ask", question)


@app.errorhandler(413)
def request_too_large(_error):
    return jsonify({"error": "La solicitud supera el tamaño permitido."}), 413


if __name__ == "__main__":
    debug = os.getenv("FLASK_DEBUG", "false").lower() == "true"
    app.run(host="0.0.0.0", port=int(os.getenv("PORT", "5000")), debug=debug)
