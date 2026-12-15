import io
import unittest
from datetime import date, datetime
from unittest.mock import patch

import pandas as pd
from openpyxl import Workbook
from streamlit.testing.v1 import AppTest

from hr_dashboard.attendance import period_label
from hr_dashboard.attendance_pdf import export_attendance_pdf, summarize_attendance
from hr_dashboard.dataframes import recalculate_period_penalties


def attendance_row(worker, day, department, *, late=False, missing=False, short=False):
    return {
        "employee_id": worker, "department": department, "date": day.isoformat(),
        "period": period_label(day), "late": late, "missing_exit": missing,
        "short_shift": short, "exit_out_of_range": short,
    }


class AttendancePdfTests(unittest.TestCase):
    def test_counts_distinguish_people_days_sessions_and_overlapping_events(self):
        first, second = date(2026, 8, 5), date(2026, 8, 6)
        rows = pd.DataFrame([
            attendance_row("1", first, "10 PRODUCCION", late=True, missing=True),
            attendance_row("1", first, "PRODUCCION", late=True, short=True),
            attendance_row("1", second, "PRODUCCION", late=True),
            attendance_row("1", second, "10 PRODUCCION", late=True),
            attendance_row("2", second, "10 PRODUCCION"),
        ])
        incidents = rows[rows["late"]].assign(incident_type="Retardo", name="Prueba", building="Planta")
        _, penalties = recalculate_period_penalties(incidents)
        report = summarize_attendance(rows, penalties)
        self.assertEqual((report.records, report.employees, report.person_days), (5, 2, 3))
        self.assertEqual(report.areas, [("Producción", 2)])
        self.assertEqual(report.events, {"Jornada bajo el mínimo": 1, "Retardo": 4, "Salida faltante": 1})
        self.assertEqual((report.affected, report.double), (4, 2))
        self.assertEqual((report.penalties, report.penalized_employees), (2, 1))
        self.assertEqual(report.weekly_rates, {date(2026, 7, 30): 1, second: 2 / 3})

    def test_single_day_no_incidents_or_penalties(self):
        day = date(2026, 8, 1)
        rows = pd.DataFrame([attendance_row("101", day, "")])
        report = summarize_attendance(rows, pd.DataFrame())
        self.assertEqual((sum(report.events.values()), report.affected, report.double), (0, 0, 0))
        self.assertEqual(report.areas, [("Sin departamento", 1)])
        content = export_attendance_pdf(rows, pd.DataFrame(), day, day)
        self.assertTrue(content.startswith(b"%PDF-"))
        self.assertIn(b"/Subtype /Link", content)
        self.assertIn(b"https://apps.ugrpg.org.mx/asistencias/", content)
        self.assertTrue(content.rstrip().endswith(b"%%EOF"))

    def test_worker_is_counted_in_last_area_only(self):
        rows = pd.DataFrame([
            attendance_row("1", date(2026, 9, 1), "FINANZAS"),
            attendance_row("1", date(2026, 8, 1), "COMPRAS"),
        ])
        self.assertEqual(summarize_attendance(rows, pd.DataFrame()).areas, [("Finanzas", 1)])

    def test_download_uses_filtered_rows_and_recalculated_penalties(self):
        wb = Workbook()
        ws = wb.active
        ws.append(["NO.TRAB", "NOMBRE", "FECHA", "DEPARTAMENTO", "RELOJ"])
        for day in (3, 4):
            for hour, minute in ((8, 15), (17, 15)):
                ws.append([101, "Ejemplo", datetime(2026, 8, day, hour, minute), "COMPRAS", "PLANTA"])
        uploaded = io.BytesIO()
        uploaded.name = "asistencias.xlsx"
        wb.save(uploaded)
        wb.close()
        app = AppTest.from_string(
            "import streamlit as st\n"
            "from hr_dashboard.views.attendance import render_attendance_view\n"
            "render_attendance_view(st)"
        )
        with (
            patch("streamlit.file_uploader", return_value=uploaded),
            patch("streamlit.download_button") as download,
            patch("hr_dashboard.views.attendance.load_saved_schedule_exceptions", return_value={}),
            patch("hr_dashboard.views.attendance.export_attendance_pdf", wraps=export_attendance_pdf) as export,
        ):
            app.run()
            self.assertFalse(app.exception)
            self.assertEqual(len(export.call_args.args[1]), 1)
            day = date(2026, 8, 4)
            app.sidebar.date_input[0].set_value((day, day)).run()
            self.assertFalse(app.exception)
            attendance, penalties, start, end = export.call_args.args
            self.assertEqual((len(attendance), len(penalties), start, end), (1, 0, day, day))
            args = download.call_args.kwargs
            self.assertEqual(args["mime"], "application/pdf")
            self.assertEqual(args["file_name"], "consolidado_asistencia_20260804_20260804.pdf")
            self.assertTrue(args["data"].startswith(b"%PDF-"))
            download.reset_mock()
            app.sidebar.text_input[0].set_value("sin coincidencia").run()
            self.assertFalse(app.exception)
            download.assert_not_called()
