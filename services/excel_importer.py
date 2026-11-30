"""Importador flexible de extractos SAP EWM para TRAZA+.

Lee el libro original sin modificarlo, detecta la fila de encabezados y asigna
los campos disponibles a la estructura interna de TRAZA+. No inventa ubicaciones,
etapas, tiempos ni eventos que no estén respaldados por el archivo.
"""
from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime
from io import BytesIO
import re
import unicodedata
from typing import Any

from openpyxl import load_workbook


MAX_ROWS = 100_000
REQUIRED_GROUPS = {
    "document": {"numero del documento", "documento", "delivery", "delivery number"},
    "position": {"posicion de documento", "posicion", "item"},
    "material": {"prod", "producto", "material", "material number"},
    "quantity": {"cantidad", "qty", "quantity"},
    "unit": {"unidad de medida", "unidad medida", "uom", "unit"},
}


def _norm(value: Any) -> str:
    text = "" if value is None else str(value).strip().lower()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[^a-z0-9]+", " ", text).strip()
    return re.sub(r"\s+", " ", text)


ALIASES = {
    "document": {"numero del documento", "numero documento", "documento", "delivery", "delivery number", "entrega"},
    "position": {"posicion de documento", "posicion documento", "posicion", "item", "delivery item"},
    "customer_order": {"pedido cliente", "pedido de cliente", "pedido", "orden cliente", "sales order", "customer order"},
    "material": {"prod", "producto", "material", "material number", "referencia"},
    "quantity": {"cantidad", "qty", "quantity"},
    "unit": {"unidad de medida", "unidad medida", "uom", "unit"},
    "requested_quantity": {"ctd total solicit", "cantidad total solicitada", "cantidad solicitada", "requested quantity"},
    "requested_unit": {"unidad de medida solicitada", "unidad medida solicitada", "requested unit"},
    "phase_id": {"fase"},
    "phase_position": {"posicion de fase"},
    "transport_unit": {"unidad de transporte", "transportistaut", "unidad transporte", "dt", "transport unit"},
    "carrier": {"transportista", "carrier"},
    "route": {"itinerario", "ruta", "route"},
    "recipient": {"destinatario mcia", "destinatario", "ship to", "recipient"},
    "goods_issue": {"fecha de salida de mercancias", "fecha salida mercancias", "goods issue date", "goods issue"},
    "batch": {"numero de lote", "lote", "batch"},
    "weight": {"peso", "weight"},
    "weight_unit": {"unidad de peso", "weight unit"},
    "volume": {"volumen", "volume"},
    "volume_unit": {"unidad de volumen", "volume unit"},
    "sim_status": {"estatus simulado traza"},
    "sim_stage": {"etapa simulada traza"},
    "sim_issue": {"incidencia simulada traza"},
    "sim_priority": {"prioridad simulada traza"},
    "sim_note": {"nota del escenario traza"},
    "ump": {"ump simulada traza", "unidad de manipulacion", "unidad manipulacion", "handling unit", "hu"},
}


def _parse_date(value: Any) -> str | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.isoformat()
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time()).isoformat()
    text = str(value).strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y%m%d"):
        try:
            return datetime.strptime(text[:10], fmt).isoformat()
        except ValueError:
            pass
    return text if text else None


def _clean(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    if not text or text.lower() in {"none", "nan", "nat"}:
        return None
    # Excel numeric identifiers often arrive as 12345.0; remove only the .0 suffix.
    if re.fullmatch(r"-?\d+\.0", text):
        text = text[:-2]
    return text


def _find_header(rows: list[tuple], max_scan: int = 30) -> tuple[int, dict[str, int], list[str]]:
    for row_index, row in enumerate(rows[:max_scan]):
        normalized = [_norm(v) for v in row]
        mapping: dict[str, int] = {}
        # Keep the first duplicate "Unidad de medida" as the actual quantity unit.
        for field, aliases in ALIASES.items():
            for col_index, header in enumerate(normalized):
                if header in aliases:
                    mapping.setdefault(field, col_index)
                    break
        # En el extracto EWM de referencia aparece dos veces el encabezado
        # "Unidad de medida": la primera corresponde a Cantidad y la segunda
        # a Ctd.total solicit. Se conserva cada posición por separado.
        unit_columns = [i for i, header in enumerate(normalized) if header == "unidad de medida"]
        if len(unit_columns) >= 2:
            mapping["unit"] = unit_columns[0]
            mapping["requested_unit"] = unit_columns[1]

        required_found = all(k in mapping for k in ("document", "position", "material", "quantity", "unit"))
        if required_found:
            labels = [str(v).strip() if v is not None else "" for v in row]
            return row_index, mapping, labels
    raise ValueError(
        "No pude identificar los encabezados del Excel. Se requieren columnas equivalentes a "
        "'Número del documento', 'Posición de documento', 'Prod.', 'Cantidad' y 'Unidad de medida'. "
        "No necesitas cambiar el orden ni renombrar columnas; revisa que el archivo sea un extracto EWM."
    )


def _value(row: tuple, mapping: dict[str, int], key: str) -> Any:
    idx = mapping.get(key)
    return row[idx] if idx is not None and idx < len(row) else None


def import_ewm_workbook(file_bytes: bytes, filename: str):
    if not file_bytes:
        raise ValueError("El archivo está vacío.")
    try:
        workbook = load_workbook(BytesIO(file_bytes), read_only=True, data_only=True)
    except Exception as exc:
        raise ValueError("No se pudo abrir el libro. Verifica que sea un archivo Excel .xlsx válido y que no esté protegido.") from exc

    all_rows: list[tuple] = []
    sheet_used = None
    header_index = None
    mapping = None
    headers = None

    try:
        for sheet in workbook.worksheets:
            candidate = list(sheet.iter_rows(values_only=True, max_row=MAX_ROWS + 30))
            try:
                idx, found, labels = _find_header(candidate)
                sheet_used, all_rows = sheet.title, candidate
                header_index, mapping, headers = idx, found, labels
                break
            except ValueError:
                continue
    finally:
        workbook.close()

    if mapping is None:
        raise ValueError("No encontré una hoja con la estructura de datos de SAP EWM.")

    records = []
    skipped = 0
    for row in all_rows[header_index + 1:]:
        if not row or not any(v not in (None, "") for v in row):
            continue
        document = _clean(_value(row, mapping, "document"))
        material = _clean(_value(row, mapping, "material"))
        quantity = _clean(_value(row, mapping, "quantity"))
        if not document and not material:
            skipped += 1
            continue
        if not document or not material or quantity is None:
            skipped += 1
            continue

        order = _clean(_value(row, mapping, "customer_order")) or document
        goods_issue = _parse_date(_value(row, mapping, "goods_issue"))
        phase_id = _clean(_value(row, mapping, "phase_id"))
        phase_position = _clean(_value(row, mapping, "phase_position"))
        sim_stage = _clean(_value(row, mapping, "sim_stage"))
        sim_status = _clean(_value(row, mapping, "sim_status"))
        transport_unit = _clean(_value(row, mapping, "transport_unit"))
        ump = _clean(_value(row, mapping, "ump"))

        item = {
            "reference": material,
            "material": material,
            "quantity": quantity,
            "unit": _clean(_value(row, mapping, "unit")),
            "requested_quantity": _clean(_value(row, mapping, "requested_quantity")),
            "requested_unit": _clean(_value(row, mapping, "requested_unit")),
            "document_id": document,
            "position": _clean(_value(row, mapping, "position")),
            "document_position": _clean(_value(row, mapping, "position")),
            "phase_id": phase_id,
            "phase_position": phase_position,
            "batch": _clean(_value(row, mapping, "batch")),
            "weight": _clean(_value(row, mapping, "weight")),
            "weight_unit": _clean(_value(row, mapping, "weight_unit")),
            "volume": _clean(_value(row, mapping, "volume")),
            "volume_unit": _clean(_value(row, mapping, "volume_unit")),
        }
        records.append({
            "order_id": order,
            "customer_order": _clean(_value(row, mapping, "customer_order")),
            "delivery_id": document,
            "client": _clean(_value(row, mapping, "recipient")) or "No informado",
            "phase_id": phase_id,
            "phase_position": phase_position,
            "sim_stage": sim_stage,
            "sim_status": sim_status,
            "sim_issue": _clean(_value(row, mapping, "sim_issue")),
            "sim_priority": _clean(_value(row, mapping, "sim_priority")),
            "sim_note": _clean(_value(row, mapping, "sim_note")),
            "goods_issue": goods_issue,
            "transport_unit": transport_unit,
            "ump": ump,
            "carrier": _clean(_value(row, mapping, "carrier")),
            "route": _clean(_value(row, mapping, "route")),
            "item": item,
        })

    if not records:
        raise ValueError("La hoja fue reconocida, pero no encontré filas válidas con documento, material y cantidad.")

    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for rec in records:
        grouped[rec["order_id"]].append(rec)

    orders = []
    for order_id, group in grouped.items():
        first = group[0]
        issue_dates = [r["goods_issue"] for r in group if r["goods_issue"]]
        # "Fase" en este archivo contiene identificadores numéricos de EWM,
        # no una descripción legible de la etapa logística. No se convierte
        # en estado. Solo se acepta una etapa si viene en una columna simulada.
        simulated_stages = list(dict.fromkeys(r["sim_stage"] for r in group if r["sim_stage"]))
        stage = simulated_stages[0] if simulated_stages else "Etapa no determinada"
        # La fecha de salida es programada si aún está en el futuro; si es hoy
        # o anterior, se considera salida realizada, según la regla confirmada.
        today = date.today()
        dated_values = []
        for value in issue_dates:
            try:
                dated_values.append(date.fromisoformat(value[:10]))
            except (TypeError, ValueError):
                continue
        if first["sim_status"]:
            status = first["sim_status"]
        elif dated_values and all(value <= today for value in dated_values):
            status = "Despachado"
        elif dated_values and all(value > today for value in dated_values):
            status = "Programado para despacho"
        elif dated_values:
            status = "Fechas mixtas / revisar despacho"
        else:
            status = "Estado no determinado"
        docs = list(dict.fromkeys(r["delivery_id"] for r in group if r["delivery_id"]))
        units = list(dict.fromkeys(r["transport_unit"] for r in group if r["transport_unit"]))
        handling_units = list(dict.fromkeys(r["ump"] for r in group if r["ump"]))
        # Estructuras que consume la vista de detalle de Excel.
        document_details = []
        for document_id in docs:
            doc_rows = [r for r in group if r["delivery_id"] == document_id]
            document_details.append({
                "document_id": document_id,
                "goods_issue_dates": list(dict.fromkeys(r["goods_issue"] for r in doc_rows if r["goods_issue"])),
                "transport_units": list(dict.fromkeys(r["transport_unit"] for r in doc_rows if r["transport_unit"])),
            })
        dt_units = []
        for unit_id in units:
            unit_rows = [r for r in group if r["transport_unit"] == unit_id]
            dt_units.append({
                "dt_id": unit_id,
                "transport_unit_id": unit_id,
                "carrier": next((r["carrier"] for r in unit_rows if r["carrier"]), None),
                "itinerary": next((r["route"] for r in unit_rows if r["route"]), None),
                "recipient_code": next((r["client"] for r in unit_rows if r["client"] and r["client"] != "No informado"), None),
            })
        ump_units = [{"ump_id": value, "contents": "No informado", "documents": docs,
                      "status": "Dato simulado" if "simulada" in str(value).lower() else "No informado",
                      "origin": "Excel SAP EWM"} for value in handling_units]
        events = []
        for stamp in sorted(set(issue_dates)):
            try:
                event_date = date.fromisoformat(stamp[:10])
                is_departed = event_date <= date.today()
            except (TypeError, ValueError):
                is_departed = False
            events.append({
                "event_time": stamp,
                "event": "Salida de mercancías realizada" if is_departed else "Salida de mercancías programada",
                "stage": "Despachado" if is_departed else "Programado para despacho",
                "location": None,
                "status": "Salida realizada según fecha registrada" if is_departed else "Fecha futura; salida pendiente",
                "source": "Excel SAP EWM",
            })
        orders.append({
            "order_id": order_id,
            "order_id_type": "Pedido cliente" if first.get("customer_order") else "Documento",
            "customer_order": first.get("customer_order"),
            "delivery_id": ", ".join(docs) if docs else None,
            "document_ids": docs,
            "documents": document_details,
            "phases": list(dict.fromkeys(r["phase_id"] for r in group if r["phase_id"])),
            "recipient_codes": list(dict.fromkeys(r["client"] for r in group if r["client"] and r["client"] != "No informado")),
            "carriers": list(dict.fromkeys(r["carrier"] for r in group if r["carrier"])),
            "itineraries": list(dict.fromkeys(r["route"] for r in group if r["route"])),
            "client": first["client"],
            "created_at": None,
            "source_mode": "excel",
            "data_origin": "Archivo Excel SAP EWM",
            "source_status": status,
            "last_goods_issue_date": max(issue_dates) if issue_dates else None,
            "status": status,
            "stage": stage,
            "phase_ids": list(dict.fromkeys(r["phase_id"] for r in group if r["phase_id"])),
            "phase_positions": list(dict.fromkeys(r["phase_position"] for r in group if r["phase_position"])),
            "stage_started_at": None,
            "stage_elapsed_minutes": None,
            "elapsed_minutes": None,
            "location": None,
            "priority": first["sim_priority"] or "No informada",
            "items": [r["item"] for r in group],
            "handling_units": [{"id": x, "source": "Unidad de transporte (DT)"} for x in units],
            "transport_units": dt_units,
            "dt_units": dt_units,
            "ump_units": ump_units,
            "ump_ids": handling_units,
            "events": events,
            "goods_issue_months": sorted({
                stamp[:7] for stamp in issue_dates if len(stamp) >= 7
            }),
            "carrier": first["carrier"],
            "route": first["route"],
            "source": "Excel SAP EWM",
            "simulation": bool(first["sim_stage"] or first["sim_status"]),
            "simulation_note": first["sim_note"],
            "incidence": first["sim_issue"],
        })

    metadata = {
        "file_name": filename,
        "sheet_name": sheet_used,
        "loaded_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "rows_imported": len(records),
        "rows_skipped": skipped,
        "unique_documents": len({r["delivery_id"] for r in records if r["delivery_id"]}),
        "unique_customer_orders": len({r["order_id"] for r in records if r["order_id"]}),
        "customer_orders_detected": len({_clean(_value(row, mapping, "customer_order")) for row in all_rows[header_index + 1:] if _clean(_value(row, mapping, "customer_order"))}),
        "rows_without_customer_order": sum(1 for row in all_rows[header_index + 1:] if any(v not in (None, "") for v in row) and not _clean(_value(row, mapping, "customer_order"))),
        "unique_products": len({r["item"]["reference"] for r in records if r["item"]["reference"]}),
        "unique_transport_units": len({r["transport_unit"] for r in records if r["transport_unit"]}),
        "unique_ump_ids": len({r["ump"] for r in records if r["ump"]}),
        "simulated_ump_ids": len({r["ump"] for r in records if r["ump"] and "simulada" in str(r["ump"]).lower()}),
        "month_counts": {},
        "notes": [
            "TRAZA+ detectó los encabezados y asignó automáticamente las columnas disponibles.",
            "No se modificó el archivo original ni fue necesario reorganizar sus columnas.",
            "La ubicación interna no se muestra cuando el extracto no la contiene.",
            "No se calculan demoras por etapa si el archivo no contiene marcas de tiempo de inicio y límites aprobados.",
            "La columna Fase se conserva como identificador EWM y no se interpreta como etapa logística.",
            "La fecha de salida de mercancías se interpreta como programada si es futura y como salida realizada si es de hoy o anterior.",
            "Las fechas futuras se consideran programadas y las fechas de hoy o anteriores se consideran salidas realizadas, según la regla operativa confirmada.",
            "Cuando Pedido cliente está vacío, se usa Número del documento como clave de seguimiento provisional.",
        ],
    }
    month_counts = defaultdict(int)
    for rec in records:
        stamp = rec["goods_issue"]
        if stamp and len(stamp) >= 7:
            month_counts[stamp[:7]] += 1
    metadata["month_counts"] = dict(sorted(month_counts.items()))
    return orders, metadata
