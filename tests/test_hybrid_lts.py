import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import numpy as np
import openpyxl
import pandas as pd

import process_php_csvs as tool


def hybrid_test(evap="01", dh=0, fan=0, date="20261218", mode="SS", **channels):
    name = f"{date}_HybridEvapPDM_LTS-{evap}_R1336mzzE_DH{dh}_FR60_Air_PFAN{fan}_{mode}.csv"
    meta = dict(tool.parse_file_name(name), source_file=name)
    data = pd.DataFrame({
        "RelTime": np.arange(100), "W_HEATER": 150., "T_CU_1": 42.,
        "T_AIR_IN": 22., "T_AIR_OUT": 26., "T_EVAP_IN": 26., "T_EVAP_OUT": 32.,
        "T_COND_IN": 31., "T_COND_OUT": 27., "Psat": 2.3, **channels,
    })
    tool.complete_nominal_conditions(meta, data)
    return dict(source_file=name, metadata=meta, data=data, steps=[data], t_cu_columns=["T_CU_1"])


def average(detail):
    return tool.calculate_step_result(detail["data"], detail["metadata"], detail["t_cu_columns"])


class HybridLtsTests(unittest.TestCase):
    def test_new_filename_and_labels(self):
        detail = hybrid_test(evap="A-01", dh="-12p5", fan=100)
        meta = detail["metadata"]
        self.assertEqual((meta["part_type"], meta["evaporator_name"], meta["fluid"]),
                         ("LTS", "A-01", "R1336mzzE"))
        self.assertEqual((meta["condition_value"], meta["dh_mm"], meta["fan_power_percent"]),
                         (60., -12.5, 100.))
        self.assertIsNone(meta["nominal_flow_rate"])
        self.assertIsNone(meta["nominal_temperature"])
        for text in [tool.report_source_name(detail), tool.report_test_selection_label(detail)]:
            self.assertNotIn("20261218", text)
            self.assertIn("A-01", text)
        self.assertTrue(detail["source_file"].startswith("20261218_"))
        for bad in (-1, 100.1, "bad"):
            with self.subTest(fan=bad), self.assertRaisesRegex(ValueError, "PFAN"):
                hybrid_test(fan=bad)

    def test_fan_setting_is_independent_of_airflow(self):
        for fan in [0, 100]:
            row = average(hybrid_test(fan=fan))
            self.assertEqual(row["PFAN [%]"], fan)
            self.assertTrue(np.isnan(row["Flow Rate"]))
            self.assertTrue(np.isnan(row["W_OUT [W]"]))
            self.assertEqual(row["DeltaT_CU [K]"], 20)
            self.assertEqual(row["Subcooling [K]"], 4)
        for channel, conversion in [("CFM", tool.cfm_to_m3_s), ("VFR_AIR", 1/60000)]:
            row = average(hybrid_test(fan=50, **{channel: 40.}))
            self.assertAlmostEqual(row["W_OUT [W]"], tool.air_density * tool.air_cp * 40 * conversion * 4)
        detail = hybrid_test(fan=80, CFM=20)
        detail["data"].drop(columns=["T_AIR_IN", "T_AIR_OUT"], inplace=True)
        row = average(detail)
        for metric in ["W_OUT [W]", "DeltaT_CU [K]", "Rth [K/W]"]:
            self.assertTrue(np.isnan(row[metric]))
        self.assertIn("T_CU_AVG [°C]", tool.summary_value_options([row], "LTS")[1])

    def test_comparisons_split_only_distinct_setpoints_and_ids(self):
        base = average(hybrid_test())
        repeat = average(hybrid_test(date="20261219", T_AIR_IN=22.5, mode="SS_check"))
        frame = pd.DataFrame([base, repeat])
        self.assertEqual(tool.find_performance_characterization_groups(frame), [])
        self.assertEqual(len(tool.find_repeated_test_groups(frame)[1]), 1)
        for changed in [hybrid_test(dh=200), hybrid_test(fan=50), hybrid_test(evap="02")]:
            frame = pd.DataFrame([base, repeat, average(changed)])
            primary = tool.primary_report_results(frame)
            self.assertEqual(len(primary), 2)
            self.assertEqual(len(tool.find_performance_characterization_groups(primary)), 1)
            self.assertEqual(primary.groupby(tool.filling_condition_columns(primary)).ngroups, 2)
            _, fixed, _, _ = tool.row_summary_payload(frame, [])
            self.assertEqual([c for c, _ in fixed if c in ("DH [mm]", "PFAN [%]", "Orientation",
                                                           "Nominal Flow Rate")], ["DH [mm]", "PFAN [%]"])

    def test_transient_metadata_stays_out_of_averages(self):
        detail = hybrid_test(dh=200, fan=50, mode="TR")
        campaign = tool.report_campaign_frame([], [detail])
        self.assertTrue(tool.is_hybrid_campaign(campaign))
        self.assertEqual(campaign["DH [mm]"].item(), 200)
        self.assertEqual(campaign["PFAN [%]"].item(), 50)
        self.assertTrue(tool.steady_campaign_rows(campaign).empty)

    def test_hybrid_lts_calculations_and_php_filtering(self):
        detail = hybrid_test()
        with patch.object(tool, "saturation_temperatures", return_value=(np.full(100, 29.), "test")):
            rows = tool.add_lts_psat_results([average(detail)], [detail], {})
        self.assertEqual(rows[0]["Superheating [K]"], 3.)
        self.assertTrue(tool.default_report_configuration(False, 0, [detail])["include_test_summary"])
        metrics = {"Subcooling [K]", "Superheating [K]", "T_SAT [°C]", "Psat [bar abs]",
                   *tool.lts_temperature_output_columns}
        self.assertTrue(metrics.issubset(tool.summary_value_options(rows, "LTS", [detail])[0]))
        # Even if a PHP logger retains thermosyphon channels they must stay out of setup.
        php = dict(detail, metadata=dict(detail["metadata"], part_type="PHP", flow_type="VFR"))
        self.assertTrue(metrics.isdisjoint(tool.summary_value_options(rows, "PHP", [php])[0]))
        defaults = tool.default_report_configuration(False, 0, [php])
        self.assertFalse(defaults["include_psat_comparison"] or defaults["include_superheating_subcooling"])

    def test_excel_and_correlation_preserve_conditions(self):
        rows = [average(detail) for detail in (hybrid_test(), hybrid_test(dh=200),
                                               hybrid_test(dh=200, fan=100), hybrid_test(evap="02"))]
        with TemporaryDirectory() as directory:
            path = Path(directory) / "averages.xlsx"
            tool.create_master_excel(rows, ["T_CU_1 [°C]"], "LTS", path)
            book = openpyxl.load_workbook(path)
            sheet = book.active
            headers = tool.correlation_headers(sheet)
            self.assertTrue({"EVAP", "DH [mm]", "PFAN [%]", "Subcooling [K]"} <= set(headers))
            self.assertFalse({"Orientation", "COND", "VFR [l/min]", "CFM", "Source File"} & set(headers))
            self.assertEqual(sheet.cell(2, headers["PFAN [%]"]).value, 0)
            self.assertIsNone(sheet.cell(2, headers["W_OUT [W]"]).value)
            simulation = dict(input_evap="01", input_dh=200, input_pfan="100%", input_fr=60,
                              input_fluid="R1336mzzE", input_q=150, Tevap=41.5)
            preset = tool.correlation_auto_mapping(sheet, 1, list(simulation))
            mappings = {h: ({"constant": p["constant"]} if p["column"] == "<constant>"
                            else {"column": p["column"]})
                        for h, p in preset.items() if p["role"] == "Condition"}
            title = sheet.title
            book.close()
            plan = tool.correlation_plan(path, title, 1, [(2, simulation)], mappings, ["Tevap"], "demo")
            self.assertEqual(plan["counts"], {"Matched": 1})
            self.assertEqual(plan["audit"][0]["reference_row"], 4)
            del mappings["DH [mm]"]
            with self.assertRaisesRegex(ValueError, "DH"):
                tool.correlation_plan(path, title, 1, [(2, simulation)], mappings, ["Tevap"], "demo")


if __name__ == "__main__":
    unittest.main()
