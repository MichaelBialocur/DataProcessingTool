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


class CoordinatePlateTests(unittest.TestCase):
    raw = "3-3 3-5 4-4 5-3 5-5 1-1 1-4 1-7 2-2 2-6 4-1 4-7 6-2 6-6 7-1 7-4 7-7".split()
    ordered = "1-1 1-4 1-7 2-2 2-6 3-3 3-5 4-1 4-4 4-7 5-3 5-5 6-2 6-6 7-1 7-4 7-7".split()
    pressures = {
        "P_COND_OUT [bar]": 2.314, "DP_COND [hPa]": 4.3,
        "P_EVAP_IN [bar]": 2.318, "DP_EVAP [hPa]": 0.025,
        "DP_ACC_IN [hPa]": -2.2, "DP_ACC_OUT [hPa]": 0.,
    }

    def fixture(self):
        detail = hybrid_test()
        step = detail["data"].drop(columns=["T_CU_1", "Psat"])
        for i, sensor in enumerate(self.raw):
            step["T_CU_" + sensor] = 30. + i
        for heading, value in self.pressures.items():
            step[heading.split()[0]] = value
        detail.update(data=step, steps=[step], t_cu_columns=tool.find_t_cu_columns(step))
        return detail

    def test_read_and_reorder_columns_with_data(self):
        data = self.fixture()["data"]
        data.insert(10, "FAN_RPM", 1200)
        with TemporaryDirectory() as directory:
            raw, output = Path(directory) / "raw.csv", Path(directory) / "clean.csv"
            data.to_csv(raw, sep=";", index=False)
            original = raw.read_bytes()
            cleaned = tool.create_cleaned_csv(raw, output)
            self.assertEqual(raw.read_bytes(), original)
            self.assertEqual(list(cleaned), list(pd.read_csv(output)))
            self.assertEqual([c for c in cleaned if c.startswith("T_CU_")],
                             ["T_CU_" + key for key in self.ordered])
            for col in data:
                np.testing.assert_array_equal(cleaned[col], data[col])
                if not col.startswith("T_CU_"):
                    self.assertEqual(cleaned.columns.get_loc(col), data.columns.get_loc(col))
        cols = ["T_CU_10-1", "T_CU_1-10", "T_CU_2-1", "T_CU_1-2"]
        self.assertEqual(tool.order_copper_columns(cols),
                         ["T_CU_1-2", "T_CU_1-10", "T_CU_2-1", "T_CU_10-1"])

    def test_grid_is_sparse_and_top_left_based(self):
        columns = ["T_CU_" + key for key in self.raw]
        layout, xlim, ylim = tool.t_cu_sensor_layout(columns)
        self.assertEqual((xlim, ylim), ((0, 7), (0, 7)))
        positions = {name: (x, y) for name, x, y, *_ in layout}
        self.assertEqual(len(positions), 17)
        for sensor in self.ordered:
            row, col = map(int, sensor.split("-"))
            self.assertEqual(positions["T_CU_" + sensor], (col - 1, 7 - row))
        self.assertNotIn((1, 6), positions.values())
        small, _, _ = tool.t_cu_sensor_layout(["T_CU_2-1", "T_CU_1-2", "T_CU_1-1 [°C]"])
        self.assertEqual([item[1:3] for item in small], [(0, 1), (1, 1), (0, 0)])
        legacy, _, _ = tool.t_cu_sensor_layout(["T_CU_L", "T_CU_MID", "T_CU_R"])
        self.assertEqual([item[1:3] for item in legacy], [(0., 0.), (1.05, 0.), (2.10, 0.)])

    def test_pressure_means_use_plateau_window_without_psat(self):
        detail = self.fixture()
        data = detail["data"]
        early = data.iloc[:10].copy()
        early["DP_EVAP"] = 999.
        data.loc[0, "DP_COND"] = 14.3
        full = pd.concat([early, data], ignore_index=True)
        detail["steps"] = tool.split_into_power_steps(full, "W_HEATER")
        detail["data"] = detail["steps"][0]
        row = average(detail)
        for key, value in self.pressures.items():
            self.assertAlmostEqual(row[key], 4.4 if key == "DP_COND [hPa]" else value)
            self.assertEqual(tool.correlation_role(key), "Experimental")
        self.assertEqual(tool.lts_ph_pressure_columns(detail), [])
        self.assertEqual(tool.psat_result_columns([*row]), [])
        options, defaults = tool.summary_value_options([row], "LTS", [detail])
        self.assertEqual([k for k in defaults if k in self.pressures], list(self.pressures))
        self.assertEqual([k for k in options if tool.copper_coordinates(k)],
                         ["T_CU_" + name + " [°C]" for name in self.ordered])
        self.assertTrue(set(self.pressures).isdisjoint(tool.summary_value_options([row], "PHP")[0]))

    def test_missing_channels_and_explicit_units(self):
        detail = self.fixture()
        data = detail["data"]
        data["T_CU_1-1"] = np.nan
        data["DP_ACC_OUT"] = np.nan
        data.drop(columns="P_EVAP_IN", inplace=True)
        data.rename(columns={"DP_EVAP": "DP_EVAP [Pa]"}, inplace=True)
        row = average(detail)
        self.assertNotIn("P_EVAP_IN [bar]", row)
        self.assertTrue(np.isnan(row["DP_ACC_OUT [hPa]"]))
        self.assertAlmostEqual(row["DP_EVAP [Pa]"], .025)
        self.assertAlmostEqual(row["T_CU_AVG [°C]"], (sum(range(30, 47)) - 35) / 16)
        self.assertTrue(np.isnan(tool.build_plateau_snapshots(detail)[0]["temperatures"]["T_CU_1-1"]))

    def test_workbook_keeps_sensor_ids_and_signed_values(self):
        row = average(self.fixture())
        with TemporaryDirectory() as directory:
            path = Path(directory) / "plate.xlsx"
            columns = ["T_CU_" + key + " [°C]" for key in self.raw]
            tool.create_master_excel([row], columns, "LTS", path)
            book = openpyxl.load_workbook(path)
            sheet = book.active
            headers = tool.correlation_headers(sheet)
            self.assertEqual([c for c in headers if tool.copper_coordinates(c)],
                             ["T_CU_" + key + " [°C]" for key in self.ordered])
            for index, key in enumerate(columns):
                self.assertEqual(sheet.cell(2, headers[key]).value, 30 + index)
            for key, value in self.pressures.items():
                self.assertAlmostEqual(sheet.cell(2, headers[key]).value, value)
            book.close()

    def test_many_plateaus_keep_all_maps(self):
        detail = self.fixture()
        detail["steps"] = [detail["data"].assign(W_HEATER=w) for w in (400, 200, 300, 100, 500)]
        parts = list(tool.colormap_page_details(detail, True))
        self.assertEqual([p["map_page"] for p in parts], ["1/2", "2/2"])
        self.assertEqual([s["power"] for p in parts for s in tool.build_plateau_snapshots(p)],
                         [100, 200, 300, 400, 500])


if __name__ == "__main__":
    unittest.main()
