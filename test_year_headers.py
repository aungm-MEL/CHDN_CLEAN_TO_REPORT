import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd

import chdn_epi_master as report


class YearHeaderTests(unittest.TestCase):
    def test_report_sheets_accept_year_and_legacy_period(self):
        for header in ("year", " Year ", "Period"):
            with self.subTest(header=header), tempfile.TemporaryDirectory() as temp_dir:
                source = Path(temp_dir) / "templates.xlsx"
                output = Path(temp_dir) / "report.xlsx"
                child = pd.DataFrame([{
                    "reporting_month": "2025-01-15", "source": "CHDN",
                    "age_at_dose": 5, "Age at first visit": 5, "Gender": "Male",
                    "IDP (Y/N)": "Yes", "children_code(T/C Code)": "child1",
                    "vaccine_dose": "Penta1", "completion_status": "U1 complete in Q1_2025",
                }])
                td = pd.DataFrame([{
                    "reporting_month": "2025-01-15", "source": "CHDN",
                    "Session Point": "Clinic", "Pregnance_code": "pregnancy1", "Doses": "Td2",
                }])
                with pd.ExcelWriter(output, engine="openpyxl") as writer:
                    child.to_excel(writer, sheet_name="EPI-Child-long", index=False)
                    td.to_excel(writer, sheet_name="Td", index=False)

                indicator = {header: 2025, "indicator": "Penta1 under 5-yr-old"}
                for quarter in range(1, 5):
                    for category in ("U1 Male", "U1 Female", "1-5 Male ", "1-5 Female"):
                        indicator[f"Q{quarter} {category}"] = 0
                idp_header = "Period " if header == "Period" else header
                idp = {idp_header: 2025, "Organization ": "CHDN", "Project Name": "Project",
                       "indicator": "Penta1"}
                for quarter in range(1, 5):
                    for category in ("IDP Male ", "IDP Female", "non-IDP Male ", "non-IDP Female"):
                        idp[f"Q{quarter} {category}"] = None
                td2 = {header: 2025}
                td2.update({f"Q{quarter} Achievement": 0 for quarter in range(1, 5)})
                with pd.ExcelWriter(source, engine="openpyxl") as writer:
                    pd.DataFrame([indicator]).to_excel(writer, sheet_name="indicators", index=False)
                    pd.DataFrame([{header: 2025}]).to_excel(writer, sheet_name="Td_ALOD", index=False)
                    pd.DataFrame([{header: 2025}]).to_excel(writer, sheet_name="ALOD_cummu", index=False)
                    pd.DataFrame([idp]).to_excel(writer, sheet_name="IDP", index=False)
                    pd.DataFrame([td2]).to_excel(writer, sheet_name="Td2_indicator", index=False)

                with patch.object(report, "OUTPUT_FILE", output), patch.object(
                    report, "resolve_sheet_path_and_name",
                    side_effect=lambda names, fuzzy_token=None: (source, names[0]),
                ), contextlib.redirect_stdout(io.StringIO()):
                    report.step_add_multi_year_indicators()
                    report.step_add_multi_year_td_alod()
                    report.step_add_multi_year_alod_cummu()
                    report.step_add_multi_year_idp()
                    report.step_add_multi_year_td2_indicator()

                sheets = pd.read_excel(output, sheet_name=None)
                expected = {
                    "indicators": ("Q1 U1 Male", 1),
                    "Td_ALOD": ("Annual Achievement", 1),
                    "ALOD_cummu": ("Annual U1 Male", 1),
                    "IDP": ("Q1 IDP Male ", 1),
                    "Td2_indicator": ("Q1 Achievement", 1),
                }
                for sheet, (metric, value) in expected.items():
                    year_header = idp_header if sheet == "IDP" else header
                    self.assertEqual(sheets[sheet].loc[0, year_header], 2025)
                    self.assertEqual(sheets[sheet].loc[0, metric], value)
                self.assertEqual(sheets["IDP_annual"].loc[0, "Period"], 2025)
                self.assertEqual(sheets["IDP_annual"].loc[0, "IDP Male"], 1)

    def test_missing_or_ambiguous_year_column_reports_sheet(self):
        for columns in (["other"], ["Year", "Period"]):
            with self.subTest(columns=columns):
                with self.assertRaisesRegex(ValueError, "IDP template must have exactly one"):
                    report.get_template_year_column(pd.DataFrame(columns=columns), "IDP")


if __name__ == "__main__":
    unittest.main()
