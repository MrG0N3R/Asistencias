"""Síntesis de asistencia en una página, a partir de las jornadas ya filtradas."""
from __future__ import annotations

import io
import re
from calendar import monthrange
from collections import Counter
from dataclasses import dataclass
from datetime import date, timedelta

import pandas as pd
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen.canvas import Canvas

from .attendance import period_start


APP_URL = "https://apps.ugrpg.org.mx/asistencias/"
MONTHS = (
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
)
AREA_NAMES = {
    "ADMINISTRACION": "Administración",
    "ALMACEN MATERIA PRIMA": "Alm. de materia prima",
    "ALMACEN PRODUCTO TERMINADO": "Alm. de producto terminado",
    "ALMACEN REFACCIONES": "Alm. de refacciones",
    "ASEGURAMIENTO DE CALIDAD": "Aseguramiento de calidad",
    "BASCULA": "Báscula",
    "PRODUCCION": "Producción",
    "PROEYCTOS": "Proyectos",
}


def _area_name(value: str) -> str:
    name = re.sub(r"^\d+\s+", "", " ".join(value.upper().split()))
    if not name:
        return "Sin departamento"
    return AREA_NAMES.get(name, name if len(name) <= 3 else name.capitalize())


@dataclass(frozen=True)
class AttendanceSummary:
    records: int
    employees: int
    person_days: int
    areas: list[tuple[str, int]]
    events: dict[str, int]
    affected: int
    double: int
    penalties: int
    penalized_employees: int
    weekly_rates: dict[date, float]


def summarize_attendance(attendance: pd.DataFrame, penalties: pd.DataFrame) -> AttendanceSummary:
    if attendance.empty:
        raise ValueError("No hay jornadas para el consolidado de asistencia.")

    # Una sola área por número de trabajador, incluso si cambió de área en el periodo.
    latest = attendance.sort_values("date", kind="stable").drop_duplicates("employee_id", keep="last")
    areas = Counter(_area_name(value) for value in latest["department"].fillna(""))

    # El estatus visible solo muestra una incidencia. Un retardo puede coincidir
    # con una jornada corta o con una salida faltante en el mismo registro.
    flags = attendance[["short_shift", "late", "missing_exit"]]
    per_record = flags.sum(axis=1)
    events = {
        "Jornada bajo el mínimo": int(flags["short_shift"].sum()),
        "Retardo": int(flags["late"].sum()),
        "Salida faltante": int(flags["missing_exit"].sum()),
    }
    if "exit_out_of_range" in attendance:
        outside = attendance["exit_out_of_range"] & ~flags["short_shift"] & ~flags["missing_exit"]
        if outside.any():
            events["Salida fuera de horario"] = int(outside.sum())
            per_record = per_record + outside

    weekly = attendance.groupby("period")["late"].mean()
    return AttendanceSummary(
        records=len(attendance),
        employees=len(latest),
        person_days=len(attendance.drop_duplicates(["employee_id", "date"])),
        areas=sorted(areas.items(), key=lambda item: (-item[1], item[0])),
        events=events,
        affected=int(per_record.gt(0).sum()),
        double=int(per_record.eq(2).sum()),
        penalties=len(penalties),
        penalized_employees=int(penalties["employee_id"].nunique()) if not penalties.empty else 0,
        weekly_rates={date.fromisoformat(period[:10]): float(rate) for period, rate in weekly.items()},
    )


def _date_label(start: date, end: date) -> str:
    if start == end:
        return start.strftime("%d/%m/%Y")
    if start.replace(day=1) == end.replace(day=1):
        month = MONTHS[start.month - 1]
        if start.day == 1 and end.day == monthrange(end.year, end.month)[1]:
            return f"{month.capitalize()} de {start.year}"
        return f"{start.day} al {end.day} de {month} de {start.year}"
    return f"{start:%d/%m/%Y} al {end:%d/%m/%Y}"


def _pct(rate: float) -> str:
    return f"{rate * 100:.1f} %"


# Coordenadas de diseño desde la esquina superior izquierda, en formato A4 horizontal.
PAGE = landscape(A4)
WIDTH = 900
HEIGHT = WIDTH * PAGE[1] / PAGE[0]
BACKGROUND, HEADER, PANEL, EDGE = "#091725", "#103556", "#14273B", "#314B62"
WHITE, MUTED, TRACK = "#F1F7FF", "#C1D6ED", "#263F56"
BLUE, SKY, GOLD, CORAL = "#6A91CC", "#50B6FF", "#F7B450", "#F68079"


def _text(c: Canvas, x, top, value, size=11, *, bold=False, color=WHITE, align="left", width=None):
    font = "Helvetica-Bold" if bold else "Helvetica"
    text = str(value)
    if width and c.stringWidth(text, font, size) > width:
        while text and c.stringWidth(text + "...", font, size) > width:
            text = text[:-1]
        text += "..."
    c.setFont(font, size)
    c.setFillColor(color)
    draw = {"left": c.drawString, "center": c.drawCentredString, "right": c.drawRightString}
    draw[align](x, HEIGHT - top, text)


def _panel(c: Canvas, x, top, width, height):
    c.setFillColor(PANEL)
    c.setStrokeColor(EDGE)
    c.setLineWidth(0.85)
    c.roundRect(x, HEIGHT - top - height, width, height, 10, fill=1, stroke=1)


def _header(c: Canvas, start: date, end: date, scope: str):
    c.setFillColor(BACKGROUND)
    c.rect(0, 0, WIDTH, HEIGHT, fill=1, stroke=0)
    c.setFillColor(HEADER)
    c.rect(0, HEIGHT - 75, WIDTH, 75, fill=1, stroke=0)
    c.setFillColor(EDGE)
    c.roundRect(20, HEIGHT - 57, 40, 40, 9, fill=1, stroke=0)
    c.setFillColor(WHITE)
    for i, h in enumerate((12, 19, 26)):
        c.roundRect(29 + i * 8, HEIGHT - 50, 5, h, 2, fill=1, stroke=0)
    _text(c, 73, 17, "R E C U R S O S   H U M A N O S", 9.5, bold=True, color=MUTED)
    _text(c, 72, 42, "Control de asistencia", 22, bold=True)
    x, top, size = 73, 61, 11.5
    baseline = HEIGHT - top
    right = x + c.stringWidth(APP_URL, "Helvetica", size)
    _text(c, x, top, APP_URL, size, color=SKY)
    c.setStrokeColor(SKY)
    c.setLineWidth(0.6)
    c.line(x, baseline - 2, right, baseline - 2)
    c.linkURL(APP_URL, (x, baseline - 4, right, baseline + size), relative=1, thickness=0)
    period = _date_label(start, end)
    _text(c, 878, 27, "Periodo", 11, color=MUTED, align="right")
    _text(c, 878, 52, period, 16, bold=True, align="right")
    lines = simpleSplit(scope, "Helvetica", 11, 280)
    for i, line in enumerate(lines[:3]):
        _text(c, 476, 42 + 14 * i - 7 * (min(3, len(lines)) - 1), line, 11,
              align="center", width=280, color=MUTED)


def _icon(c: Canvas, index: int, x: float, top: float):
    c.saveState()
    c.translate(x, HEIGHT - top)
    c.setStrokeColor(SKY)
    c.setLineWidth(1.5)
    c.setLineCap(1)
    if index == 0:
        for dx in (-4, 4):
            c.circle(dx, 4, 2.6)
            c.arc(dx - 4, -11, dx + 4, -1, 0, 180)
    elif index == 1:
        c.roundRect(-7, -7, 14, 13, 2)
        c.lines([(-7, 2, 7, 2), (-4, 8, -4, 4), (4, 8, 4, 4), (-3, -2, -1, -4), (-1, -4, 3, 0)])
    elif index == 2:
        c.circle(0, 0, 7.5)
        c.lines([(0, 4, 0, 0), (0, 0, 3, -2)])
    else:
        c.lines([(-2, 7, -7, 7), (-7, 7, -7, -7), (-7, -7, -2, -7),
                 (-2, 0, 8, 0), (4, 4, 8, 0), (4, -4, 8, 0)])
    c.restoreState()


def _metrics(c: Canvas, data: AttendanceSummary):
    late, missing = data.events["Retardo"], data.events["Salida faltante"]
    days = "1 día-persona" if data.person_days == 1 else f"{data.person_days:,} días-persona"
    items = [
        ("Personal con registro", data.employees, "Números de trabajador"),
        ("Registros de jornada", data.records, days),
        ("Retardos", late, f"{_pct(late / data.records)} de los registros"),
        ("Sin salida registrada", missing, f"{_pct(missing / data.records)} de los registros"),
    ]
    for i, (title, count, description) in enumerate(items):
        x = 14 + i * 220.5
        _panel(c, x, 87, 210.5, 112)
        _icon(c, i, x + 23, 112)
        _text(c, x + 39, 116, title, 12.2, bold=True)
        _text(c, x + 15, 155, f"{count:,}", 29, bold=True)
        _text(c, x + 15, 180, description, 11.5, color=MUTED)


def _areas(c: Canvas, data: AttendanceSummary):
    _panel(c, 14, 211, 277, 309)
    _text(c, 29, 241, "Personal por área", 15, bold=True)
    n = len(data.areas)
    _text(c, 29, 262, f"{n} {'área' if n == 1 else 'áreas'} · números de trabajador", color=MUTED)
    rows = data.areas[:5]
    if n > 5:
        rows.append(("Otras áreas", sum(count for _, count in data.areas[5:])))
    peak = max(count for _, count in rows)
    for i, (label, count) in enumerate(rows):
        y = 295 + i * 38
        if c.stringWidth(label, "Helvetica", 11.8) > 199:
            lines = simpleSplit(label, "Helvetica", 10.2, 199)
            _text(c, 29, y - 10, lines[0], 10.2, width=199)
            _text(c, 29, y + 2, " ".join(lines[1:]), 10.2, width=199)
        else:
            _text(c, 29, y, label, 11.8)
        _text(c, 276, y, f"{count:,}", 11.8, bold=True, align="right")
        c.setFillColor(TRACK)
        c.roundRect(29, HEIGHT - y - 15, 247, 6, 3, fill=1, stroke=0)
        c.setFillColor(BLUE if label == "Otras áreas" else SKY)
        w = 247 * count / peak
        c.roundRect(29, HEIGHT - y - 15, w, 6, min(3, w / 2), fill=1, stroke=0)


def _events(c: Canvas, data: AttendanceSummary):
    _panel(c, 301, 211, 260, 309)
    _text(c, 316, 241, "Incidencias por tipo", 15, bold=True)
    _text(c, 316, 262, "Eventos registrados", color=MUTED)
    total = sum(data.events.values())
    cx, cy = 431, HEIGHT - 350
    c.setFillColor(TRACK)
    c.circle(cx, cy, 67, stroke=0, fill=1)
    angle = 90
    for i, ((label, count), color) in enumerate(zip(data.events.items(), (BLUE, SKY, GOLD, CORAL))):
        c.setFillColor(color)
        if count:
            sweep = 360 * count / total
            c.wedge(cx - 67, cy - 67, cx + 67, cy + 67, angle - sweep, sweep, fill=1, stroke=0)
            angle -= sweep
        top = 445 + i * 24 if len(data.events) == 3 else 436 + i * 21
        c.roundRect(316, HEIGHT - top - 1, 9, 9, 2.5, fill=1, stroke=0)
        _text(c, 332, top, label, 11.5)
        _text(c, 546, top, f"{count:,}", 11.5, bold=True, align="right")
    c.setFillColor(PANEL)
    c.circle(cx, cy, 48, stroke=0, fill=1)
    _text(c, cx, 350, f"{total:,}", 21 if total < 100000 else 16, bold=True, align="center")
    _text(c, cx, 369, "incidencia" if total == 1 else "incidencias", color=MUTED, align="center")


def _trend(c: Canvas, data: AttendanceSummary, start: date, end: date):
    _panel(c, 571, 211, 315, 309)
    _text(c, 586, 241, "Jornadas con retardo", 15, bold=True)
    _text(c, 586, 262, "Porcentaje por periodo de corte", color=MUTED)
    same_month = start.replace(day=1) == end.replace(day=1)
    weeks = (period_start(end) - period_start(start)).days // 7 + 1
    rates = data.weekly_rates.values()
    padding = max((max(rates) - min(rates)) * 0.4, 0.01)
    lower, upper = max(0, min(rates) - padding), min(1, max(rates) + padding)
    dense = weeks > 6
    left, right = 602, 855
    bottom, top = (HEIGHT - 427, HEIGHT - 290) if dense else (HEIGHT - 450, HEIGHT - 311)
    c.setStrokeColor(EDGE)
    c.setDash(3, 3)
    for i in range(4):
        y = bottom + (top - bottom) * i / 3
        c.line(587, y, 870, y)
    c.setDash()
    # Conservar todos los puntos y dejar espacio entre los rótulos en rangos largos.
    limit = 6 if weeks <= 6 else 5
    labels = {round(i * (weeks - 1) / (limit - 1)) for i in range(limit)}
    previous = None
    for i in range(weeks):
        day = period_start(start) + timedelta(weeks=i)
        first, last = max(day, start), min(day + timedelta(days=6), end)
        x = left + (right - left) * (i / (weeks - 1) if weeks > 1 else 0.5)
        if i in labels:
            if same_month:
                label = str(first.day) if first == last else f"{first.day}-{last.day}"
            else:
                label = first.strftime("%d/%m")
            _text(c, x, 478, label, 10.5, align="center", color=MUTED)
        rate = data.weekly_rates.get(day)
        if i in labels and dense:
            _text(c, x, 456, _pct(rate) if rate is not None else "S/D", 11, bold=True, align="center")
        if rate is None:
            previous = None
            continue
        y = bottom + (rate - lower) * (top - bottom) / (upper - lower)
        if previous:
            c.setStrokeColor(SKY)
            c.setLineWidth(2.2)
            c.line(*previous, x, y)
        c.setFillColor(SKY)
        c.circle(x, y, 3.8 if weeks <= 12 else 1.7, stroke=0, fill=1)
        if not dense:
            neighbors = [data.weekly_rates.get(day + timedelta(weeks=k), rate) for k in (-1, 1)]
            valley = rate <= min(neighbors) and rate < max(neighbors)
            offset = 17 if valley else -12
            _text(c, x, HEIGHT - y + offset, _pct(rate), 11, bold=True, align="center")
        previous = x, y
    span = "Días de " + MONTHS[start.month - 1] if same_month else "Inicio de cada corte"
    _text(c, 586, 501, f"{span} · cortes de jueves a miércoles", 10.5, color=MUTED)


def _footer(c: Canvas, data: AttendanceSummary):
    _panel(c, 14, 532, 872, 91)
    c.line(456, HEIGHT - 548, 456, HEIGHT - 607)
    _text(c, 30, 557, "Jornadas con alguna incidencia", 12.3, bold=True)
    rate = _pct(data.affected / data.records)
    _text(c, 30, 584, f"{data.affected:,} de {data.records:,} · {rate}", 18, bold=True)
    plural = "registro" if data.double == 1 else "registros"
    _text(c, 30, 605, f"{data.double:,} {plural} con dos incidencias", 11.3, color=MUTED)
    _text(c, 475, 557, "Penalizaciones por dos o más retardos", 12.3, bold=True)
    cases = "caso" if data.penalties == 1 else "casos"
    people = "empleado" if data.penalized_employees == 1 else "empleados"
    _text(c, 475, 584, f"{data.penalties:,} {cases} · {data.penalized_employees:,} {people}", 18, bold=True)
    _text(c, 475, 605, "Una por número de trabajador y periodo semanal", 11.3, color=MUTED)


def export_attendance_pdf(
    attendance: pd.DataFrame, penalties: pd.DataFrame, start: date, end: date, *, scope: str = ""
) -> bytes:
    """Descarga agregada sin nombres ni números de trabajador individuales."""
    summary = summarize_attendance(attendance, penalties)
    stream = io.BytesIO()
    c = Canvas(stream, pagesize=PAGE, pageCompression=1)
    c.setTitle("Control de asistencia · " + _date_label(start, end))
    c.setAuthor("Recursos Humanos")
    c.scale(PAGE[0] / WIDTH, PAGE[0] / WIDTH)
    _header(c, start, end, scope)
    _metrics(c, summary)
    _areas(c, summary)
    _events(c, summary)
    _trend(c, summary, start, end)
    _footer(c, summary)
    c.showPage()
    c.save()
    return stream.getvalue()
