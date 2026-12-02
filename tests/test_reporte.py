"""Dirección del cliente en el reporte.

Estructura de los datos verificada en vivo (2026-10-28); valores ficticios:
- delta.Activity[aid]["caddress"] de m=sync&a=write = el campo "Dirección"
  que muestra la pantalla de detalle.
- activitiesRows[i]["-78455"] de m=Grid&a=get = dirección + ciudad +
  provincia concatenadas (respaldo si caddress nunca llegó).
"""
import asyncio
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import ofsc_scraper as o  # noqa: E402


class FakeResp:
    def __init__(self, data, url="https://x/?m=sync&a=write"):
        self.url = url
        self._data = data

    async def json(self):
        return self._data


def _act(**kw):
    base = {"aid": "1000001", "tipo": "Instalaciones", "orden": "20000000000001",
            "cliente": "CLIENTE X", "estado": "finalizada", "ciudad": "GUAYAQUIL",
            "direccion": "CDLA. EJEMPLO MZ : 1 VILLA : 2"}
    base.update(kw)
    return base


def _item(movimiento="INSTALADO", **kw):
    base = {"movimiento": movimiento, "id_cambio": "", "tipo": "Equipos", "descripcion": "ONT",
            "modelo": "M1", "serie": "SN1", "id_inventario": "1", "codigo_sap": "", "cantidad": 1,
            "causa_mantenimiento": "", "obs_desinstalacion": ""}
    base.update(kw)
    return base


def _headers(ws):
    return [c.value for c in ws[1]]


class ExtractActivitiesRowsTest(unittest.TestCase):
    def test_grid_fallback_address_is_extracted(self):
        rows = o.extract_activities_rows({"activitiesRows": [
            {"aid": 1000001, "-78455": "CDLA. EJEMPLO MZ : 1 VILLA : 2  GUAYAQUIL GUAYAS "},
            {"aid": 5677705},
        ]})
        self.assertEqual(rows[0]["direccion"], "CDLA. EJEMPLO MZ : 1 VILLA : 2  GUAYAQUIL GUAYAS")
        self.assertEqual(rows[1]["direccion"], "")


class ActivityInfoCacheTest(unittest.TestCase):
    def test_caddress_from_sync_delta_activity(self):
        cache = o.ActivityInfoCache()
        cache.listener(FakeResp({"delta": {"Activity": {
            "1000001": {"aid": 1000001, "caddress": "CDLA. EJEMPLO MZ : 1 VILLA : 2 "}}}}))
        info = asyncio.run(cache.info_for("1000001"))
        self.assertEqual(info["direccion"], "CDLA. EJEMPLO MZ : 1 VILLA : 2")

    def test_ignores_other_endpoints_and_missing_data(self):
        cache = o.ActivityInfoCache()
        cache.listener(FakeResp({"delta": {"Activity": {"1": {"caddress": "NO"}}}}, url="https://x/?m=Grid&a=get"))
        cache.listener(FakeResp({"delta": {"Inventory": {}}}))
        cache.listener(FakeResp({"delta": {"Activity": {"2": {"caddress": ""}}}}))
        self.assertEqual(asyncio.run(cache.info_for("1")), {"direccion": "", "cod_cliente": "", "causas": []})
        self.assertEqual(asyncio.run(cache.info_for("2"))["direccion"], "")

    def test_empty_later_value_does_not_erase_known_data(self):
        cache = o.ActivityInfoCache()
        cache.listener(FakeResp({"delta": {"Activity": {"7": {
            "caddress": "CALLE 1", "customer_number": "1000000001", "296": "ONT_NO_ENCIENDE"}}}}))
        cache.listener(FakeResp({"delta": {"Activity": {"7": {"astatus": "complete", "296": ""}}}}))
        info = asyncio.run(cache.info_for("7"))
        self.assertEqual(info["direccion"], "CALLE 1")
        self.assertEqual(info["cod_cliente"], "1000000001")
        self.assertEqual(info["causas"], ["ONT_NO_ENCIENDE"])

    def test_customer_code_and_causes_internet_phone_tv(self):
        # 296/297/298 = Causas Internet / Telefonía / Televisión (AttributeDescription).
        cache = o.ActivityInfoCache()
        cache.listener(FakeResp({"delta": {"Activity": {"1000002": {
            "customer_number": "1000000001", "296": "ONT_NO_ENCIENDE", "298": "SIN_SENAL"}}}}))
        info = asyncio.run(cache.info_for("1000002"))
        self.assertEqual(info["cod_cliente"], "1000000001")
        self.assertEqual(info["causas"], ["ONT_NO_ENCIENDE", "SIN_SENAL"])


class InventoryItemTest(unittest.TestCase):
    def test_deinstall_item_keeps_maintenance_cause_and_removal_notes(self):
        # 216 = Causa Mantenimiento, 282 = Observaciones Desinstalación (ítem).
        it = o._parse_inventory_item("9000003", {
            "invid": 9000003, "invpool": "deinstall", "inv_aid": 1000003, "invtype": 1,
            "invsn": "SN000000000000003", "quantity": 1, "187": "TECHNICOLOR CGA2121 ",
            "200": "EMTA TECHNICOLOR 24X8 MODELO CGA2121", "282": "Migración ", "216": "EQUIPO_DANADO"})
        self.assertEqual(it["obs_desinstalacion"], "Migración")
        self.assertEqual(it["causa_mantenimiento"], "EQUIPO_DANADO")
        self.assertEqual(it["modelo"], "TECHNICOLOR CGA2121")


class DiagnosticoTest(unittest.TestCase):
    def test_joins_item_cause_activity_causes_and_notes_readably(self):
        it = _item("DESINSTALADO", causa_mantenimiento="EQUIPO_DANADO", obs_desinstalacion="Migración")
        self.assertEqual(o._diagnostico({"causas": ["ONT_NO_ENCIENDE"]}, it),
                         "EQUIPO DANADO / ONT NO ENCIENDE / Migración")

    def test_empty_and_duplicates(self):
        self.assertEqual(o._diagnostico({}, _item("DESINSTALADO")), "")
        it = _item("DESINSTALADO", causa_mantenimiento="ONT_NO_ENCIENDE")
        self.assertEqual(o._diagnostico({"causas": ["ONT_NO_ENCIENDE"]}, it), "ONT NO ENCIENDE")


class WorkbookTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = Path(self.tmp.name) / "r.xlsx"

    def tearDown(self):
        self.tmp.cleanup()

    def test_direccion_column_right_after_cliente_in_every_sheet(self):
        wb = o.init_workbook(self.path)
        for name in ["Consumo Detallado", "Resumen Actividades"]:
            h = _headers(wb[name])
            self.assertEqual(h[h.index("CLIENTE") + 1], "DIRECCION", name)

    def test_append_activity_writes_address_in_all_sheets(self):
        wb = o.init_workbook(self.path)
        o.append_activity(wb, "JPC-G009GPON", "2026-10-28", _act(),
                          [_item(), _item("DESINSTALADO", id_inventario="2", serie="OLD")])
        for name, colname in [("Consumo Detallado", "DIRECCION"), (o.DEINSTALL_SHEET, "Dirección de Cliente"),
                              ("Resumen Actividades", "DIRECCION")]:
            ws = wb[name]
            col = _headers(ws).index(colname)
            self.assertEqual(ws.cell(row=2, column=col + 1).value, "CDLA. EJEMPLO MZ : 1 VILLA : 2", name)
        summary = wb["Resumen Actividades"]
        h = _headers(summary)
        self.assertEqual(summary.cell(row=2, column=h.index("N_ITEMS_CONSUMIDOS") + 1).value, 1)
        self.assertEqual(summary.cell(row=2, column=h.index("N_ITEMS_DESINSTALADOS") + 1).value, 1)

    def test_deinstall_sheet_follows_warehouse_format(self):
        wb = o.init_workbook(self.path)
        self.assertEqual(_headers(wb[o.DEINSTALL_SHEET])[:13], [
            "Ciudad", "OT", "Fecha OT", "Tipo de OT", "Cód. Cliente", "Diagnóstico Canal de Ingreso",
            "Dirección de Cliente", "Nombre de Cliente", "Modelo de Equipo", "Serie1",
            "Fecha de Ingreso (Recuperado)", "Entrega Accesorio", "Antena Rota"])

    def test_deinstalled_row_has_warehouse_data(self):
        wb = o.init_workbook(self.path)
        act = _act(aid="1000002", orden="OT0000001", tipo="Mantenimiento",
                   cliente="PEREZ PEREZ JUAN", direccion="COOP. FICTICIA",
                   cod_cliente="1000000001", causas=["ONT_NO_ENCIENDE"])
        o.append_activity(wb, "JPC-G033GPON", "2026-10-28", act, [
            _item(id_inventario="9000001", serie="SN-NUEVO-0001", id_cambio="9000002"),
            _item("DESINSTALADO", id_inventario="9000002", serie="SN-VIEJO-0001",
                  modelo="HG8245W5-6T", id_cambio="9000001", obs_desinstalacion="")])
        ws = wb[o.DEINSTALL_SHEET]
        row = dict(zip(_headers(ws), [c.value for c in ws[2]]))
        self.assertEqual(row["Ciudad"], "GUAYAQUIL")
        self.assertEqual(row["OT"], "OT0000001")
        self.assertEqual(row["Fecha OT"].date(), date(2026, 10, 28))
        self.assertEqual(row["Tipo de OT"], "Mantenimiento")
        self.assertEqual(row["Cód. Cliente"], "1000000001")
        self.assertEqual(row["Diagnóstico Canal de Ingreso"], "ONT NO ENCIENDE")
        self.assertEqual(row["Dirección de Cliente"], "COOP. FICTICIA")
        self.assertEqual(row["Nombre de Cliente"], "PEREZ PEREZ JUAN")
        self.assertEqual(row["Modelo de Equipo"], "HG8245W5-6T")
        self.assertEqual(row["Serie1"], "SN-VIEJO-0001")
        # No existen en OFSC: los llena bodega.
        for col in ["Fecha de Ingreso (Recuperado)", "Entrega Accesorio", "Antena Rota"]:
            self.assertIsNone(row[col])
        self.assertEqual(row["CUADRILLA"], "JPC-G033GPON")
        self.assertEqual(row["ID_ACTIVIDAD"], "1000002")
        self.assertEqual(row["SERIE_INSTALADA_EN_REEMPLAZO"], "SN-NUEVO-0001")

    def test_resume_rebuilds_old_deinstall_sheet_into_warehouse_format(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Consumo Detallado"
        ws.append(o.DETAIL_COLS)
        d = wb.create_sheet(o.DEINSTALL_SHEET)
        d.append(["CUADRILLA", "FECHA", "ID_ACTIVIDAD", "ORDEN_TRABAJO", "CLIENTE", "DIRECCION", "CIUDAD",
                  "TIPO_ACTIVIDAD", "ESTADO_ACTIVIDAD", "TIPO_INVENTARIO", "DESCRIPCION", "MODELO",
                  "SERIE_DESINSTALADA", "ID_INVENTARIO", "CODIGO_SAP", "CANTIDAD",
                  "SERIE_INSTALADA_EN_REEMPLAZO"])
        d.append(["JPC-A", "2026-10-28", "9", "OT1", "CLI", "DIR", "GYE", "Mantenimiento", "finalizada",
                  "Equipos", "ONT", "HG1", "SN-OLD", "55", None, 1, "SN-NEW"])
        wb.create_sheet("Resumen Actividades").append(o.SUMMARY_COLS)
        wb.save(self.path)

        wb = o.init_workbook(self.path)
        ws = wb[o.DEINSTALL_SHEET]
        self.assertEqual(_headers(ws), o.DEINSTALL_COLS)
        row = dict(zip(_headers(ws), [c.value for c in ws[2]]))
        self.assertEqual((row["Ciudad"], row["OT"], row["Serie1"], row["Modelo de Equipo"],
                          row["Nombre de Cliente"], row["Dirección de Cliente"], row["Tipo de OT"],
                          row["CUADRILLA"], row["SERIE_INSTALADA_EN_REEMPLAZO"]),
                         ("GYE", "OT1", "SN-OLD", "HG1", "CLI", "DIR", "Mantenimiento", "JPC-A", "SN-NEW"))
        self.assertEqual(row["Fecha OT"].date(), date(2026, 10, 28))
        self.assertIsNone(row["Cód. Cliente"])

    def test_resume_on_previous_version_file_inserts_column_without_shifting_data(self):
        # Excel generado por la versión anterior (sin DIRECCION).
        old_detail = [c for c in o.DETAIL_COLS if c != "DIRECCION"]
        old_summary = [c for c in o.SUMMARY_COLS if c != "DIRECCION"]
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Consumo Detallado"
        ws.append(old_detail)
        wb.create_sheet(o.DEINSTALL_SHEET).append(o.DEINSTALL_COLS)
        s = wb.create_sheet("Resumen Actividades")
        s.append(old_summary)
        s.append(["JPC-A", "2026-10-28", "1", "OT", "CLI", "GYE", "Inst", "finalizada", 3, 0])
        wb.save(self.path)

        wb = o.init_workbook(self.path)
        for name, cols in [("Consumo Detallado", o.DETAIL_COLS), (o.DEINSTALL_SHEET, o.DEINSTALL_COLS),
                           ("Resumen Actividades", o.SUMMARY_COLS)]:
            self.assertEqual(_headers(wb[name]), cols, name)
        row = [c.value for c in wb["Resumen Actividades"][2]]
        self.assertEqual(row, ["JPC-A", "2026-10-28", "1", "OT", "CLI", None, "GYE", "Inst",
                               "finalizada", 3, 0])
        self.assertEqual(o.already_done_crews(wb), {"JPC-A"})

    def test_resume_on_oldest_file_without_deinstall_sheet(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Consumo Detallado"
        ws.append([c for c in o.DETAIL_COLS if c != "DIRECCION"])
        s = wb.create_sheet("Resumen Actividades")
        s.append(["CUADRILLA", "FECHA", "ID_ACTIVIDAD", "ORDEN_TRABAJO", "CLIENTE", "CIUDAD",
                  "TIPO_ACTIVIDAD", "ESTADO_ACTIVIDAD", "N_ITEMS_CONSUMIDOS"])
        wb.save(self.path)

        wb = o.init_workbook(self.path)
        self.assertEqual(_headers(wb[o.DEINSTALL_SHEET]), o.DEINSTALL_COLS)
        self.assertEqual(_headers(wb["Resumen Actividades"]), o.SUMMARY_COLS)
        self.assertEqual(_headers(wb["Consumo Detallado"]), o.DETAIL_COLS)

    def test_autosize_and_save_roundtrip(self):
        wb = o.init_workbook(self.path)
        o.append_activity(wb, "JPC-A", "2026-10-28", _act(), [_item()])
        o.autosize_and_save(wb, self.path)
        wb2 = openpyxl.load_workbook(self.path)
        self.assertEqual(_headers(wb2["Consumo Detallado"]), o.DETAIL_COLS)


if __name__ == "__main__":
    unittest.main()
