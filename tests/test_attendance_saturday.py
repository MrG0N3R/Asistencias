import io
import unittest
from datetime import datetime

from openpyxl import Workbook, load_workbook

from hr_dashboard.attendance import analyze
from hr_dashboard.attendance_export import export_workbook
from hr_dashboard.config import (
    SCHEDULE_ADMINISTRATIVE,
    SCHEDULE_PRODUCTION,
    SCHEDULE_SECURITY_PLANT_1,
    SCHEDULE_SECURITY_PLANT_2,
)


def analyze_session(
    entry="08:00", exit_time="14:00", *, day=26, exit_day=None,
    clock="PLANTA", building=None, department="ADMINISTRACION", schedule=None,
):
    wb = Workbook()
    ws = wb.active
    ws.append(["NO.TRAB", "NOMBRE", "FECHA", "DEPARTAMENTO", "RELOJ", "EDIFICIO"])
    for mark_day, mark in ((day, entry), (exit_day or day, exit_time)):
        if mark is not None:
            timestamp = datetime.fromisoformat(f"2026-09-{mark_day:02d}T{mark}:00")
            ws.append([100, "Ana", timestamp, department, clock, building])
    data = io.BytesIO()
    wb.save(data)
    wb.close()
    return analyze(data.getvalue(), "sabado.xlsx", {"100": schedule} if schedule else None)


class PlantSaturdayTests(unittest.TestCase):
    def test_plant_administrative_saturday(self):
        for clock, building in (
            ("PLANTA", None), (" reloj planta 1 ", None), ("VIGILANCIA", None),
            (None, "Planta"), ("OFICINAS", "PLANTA"),
        ):
            with self.subTest(clock=clock, building=building):
                result = analyze_session(clock=clock, building=building)
                row, = result["attendance"]
                self.assertEqual(row["building"], "Planta")
                self.assertEqual(row["shift"], "Administrativo 08:00-14:00")
                self.assertEqual(row["scheduled_entry"], "08:00")
                self.assertEqual(row["scheduled_exit"], "14:00")
                self.assertEqual(row["worked_hours"], 6)
                self.assertEqual(row["status"], "Asistencia")
                self.assertEqual(result["incidents"], [])
                self.assertEqual(result["summary"]["short_shifts"], 0)
                self.assertEqual(result["weekly"][0]["short_shift_count"], 0)

    def test_tolerances_are_independent(self):
        self.assertEqual(analyze_session("08:10")["incidents"], [])
        late = analyze_session("08:11")
        self.assertEqual([i["incident_type"] for i in late["incidents"]], ["Retardo"])
        self.assertEqual(analyze_session(exit_time="13:42")["incidents"], [])
        short = analyze_session(exit_time="13:41")
        self.assertEqual(short["incidents"][0]["incident_type"], "Jornada menor a 5.7h")
        self.assertEqual(short["weekly"][0]["short_shift_count"], 1)
        missing = analyze_session(exit_time=None)
        self.assertEqual([i["incident_type"] for i in missing["incidents"]], ["Salida faltante"])

    def test_unknown_locations_and_other_buildings_keep_regular_hours(self):
        for clock, building, expected in (
            (None, None, "Sin especificar"), ("RELOJ 9", None, "Sin especificar"),
            ("SIN ESPECIFICAR", None, "Sin especificar"), ("OFICINAS", None, "Oficinas"),
            ("VIGILANCIA CEDIS", None, "CEDIS"), ("PLANTA", "OFICINAS", "Oficinas"),
        ):
            with self.subTest(clock=clock, building=building):
                result = analyze_session(clock=clock, building=building)
                row, = result["attendance"]
                self.assertEqual(row["building"], expected)
                self.assertEqual(row["scheduled_exit"], "17:00")
                self.assertEqual(result["incidents"][0]["incident_type"], "Jornada menor a 8.7h")

    def test_other_days_keep_their_schedules(self):
        for day, expected in ((24, "17:00"), (25, "16:30"), (27, "17:00")):
            with self.subTest(day=day):
                row, = analyze_session(day=day, exit_time=expected)["attendance"]
                self.assertEqual(row["scheduled_exit"], expected)
                self.assertEqual(row["status"], "Asistencia")

    def test_assigned_and_reclassified_administratives(self):
        assigned = analyze_session(department="PRODUCCION", schedule=SCHEDULE_ADMINISTRATIVE)
        self.assertEqual(assigned["attendance"][0]["scheduled_exit"], "14:00")
        self.assertEqual(assigned["incidents"], [])
        reclassified = analyze_session(exit_time="17:00", department="PRODUCCION")
        self.assertTrue(reclassified["attendance"][0]["reclassified_as_administrative"])
        self.assertEqual(reclassified["attendance"][0]["scheduled_exit"], "14:00")

    def test_special_and_overnight_shifts_keep_their_schedules(self):
        for dept, schedule, entry, end, exit_day in (
            ("PRODUCCION", None, "06:00", "14:00", 26),
            ("ALMACEN MATERIA PRIMA", None, "14:00", "22:00", 26),
            ("ADMINISTRACION", SCHEDULE_PRODUCTION, "22:00", "06:00", 27),
            ("ALMACEN PRODUCTO TERMINADO", None, "07:00", "16:30", 26),
            ("VIGILANCIA", SCHEDULE_SECURITY_PLANT_1, "19:00", "07:00", 27),
            ("VIGILANCIA", SCHEDULE_SECURITY_PLANT_2, "07:00", "17:30", 26),
        ):
            with self.subTest(dept=dept, schedule=schedule):
                result = analyze_session(entry, end, exit_day=exit_day, department=dept, schedule=schedule)
                row, = result["attendance"]
                self.assertEqual((row["scheduled_entry"], row["scheduled_exit"]), (entry, end))
                self.assertEqual(row["date"], "2026-09-26")
                self.assertEqual(result["incidents"], [])

    def test_export_reports_saturday_and_shift_specific_minimum(self):
        result = analyze_session()
        wb = load_workbook(io.BytesIO(export_workbook(result)), read_only=True)
        try:
            summary = dict(wb["Dashboard"].values)
            self.assertIn("08:00-14:00", summary["plant_saturday"])
            self.assertEqual(summary["Jornadas bajo el mínimo del turno"], 0)
            self.assertEqual(wb["Asistencias"]["K2"].value, "14:00")
            self.assertEqual(wb["Resumen semanal"]["D1"].value, "Jornadas bajo el mínimo del turno")
            self.assertEqual(wb["Resumen semanal"]["D2"].value, 0)
        finally:
            wb.close()
