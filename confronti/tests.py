import os
from datetime import date
from io import BytesIO
from io import StringIO
import shutil
import tempfile
from unittest.mock import patch

from django import forms
from django.contrib.auth import get_user_model
from django.contrib.auth.models import Group
from django.core.files.storage import default_storage
from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.test import Client, SimpleTestCase, TestCase, override_settings
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .bill_parser import ParsedBill, parse_bill_text
from .forms import ConfrontoForm, CustomerInviteForm, session_to_service_data
from .models import ComparisonReport, CustomerArchiveFolder, InviteCode
from .roles import ILLUMIA_OPERATOR_GROUP
from . import services


def valid_payload(**overrides):
    data = {
        "nome_cliente": "Mario Rossi",
        "indirizzo_fornitura": "Via Roma 10, Chioggia VE",
        "pod_pdr": "IT001E12345678",
        "segmento": "RESIDENZIALE",
        "commodity": "EE",
        "bill_tariff_type": "VARIABILE",
        "tariff_selection_mode": "LATEST",
        "provider": "ILLUMIA",
        "providers": ["ILLUMIA"],
        "tax_primary_home": "SI",
        "tax_power_kw": "3",
        "tax_annual_consumption": "1200",
        "tax_region": "Veneto",
        "servizi_accessori_iva": "22%",
        "offer_var_choice": "",
        "offer_fix_choice": "",
        "offer_var_choice_illumia": "",
        "offer_fix_choice_illumia": "",
        "offer_var_choice_eon": "",
        "offer_fix_choice_eon": "",
        "offer_var_choice_cve": "",
        "offer_fix_choice_cve": "",
        "cve_over70": "",
        "bill_start": "2026-01",
        "bill_end": "2026-03",
        "consumo": "100",
        "b_vendita_consumo": "39.86",
        "b_rete_consumi": "8.47",
        "b_vendita_fissa": "3.70",
        "b_rete_fissa": "0.3967",
        "b_quota_potenza": "12.64",
        "b_sconti": "0",
        "b_ricalcoli": "0",
        "b_bonus_sociale": "21.60",
        "b_arrotondamenti": "0",
        "b_servizi_accessori": "0",
        "bill_offer_expiry": "2026-12-31",
        "b_accise_iva": "12.12",
        "action": "calculate",
    }
    data.update(overrides)
    if "provider" in overrides and "providers" not in overrides:
        data["providers"] = [data["provider"]]
    selected_provider = services.normalize_provider(data["providers"][0]) if data.get("providers") else "ILLUMIA"
    if "offer_var_choice" in overrides:
        data[f"offer_var_choice_{selected_provider.lower()}"] = data["offer_var_choice"]
    if "offer_fix_choice" in overrides:
        data[f"offer_fix_choice_{selected_provider.lower()}"] = data["offer_fix_choice"]
    return data


def service_data(**overrides):
    form = ConfrontoForm(valid_payload(**overrides))
    assert form.is_valid(), form.errors.as_json()
    return form.service_data()


def november_period_payload(**overrides):
    """Listino Illumia di novembre in modalità PERIOD (ha offerte con penale)."""
    payload = dict(
        providers=["ILLUMIA"],
        tariff_selection_mode="PERIOD",
        bill_start="2026-11",
        bill_end="2026-11",
        commodity="EE",
    )
    payload.update(overrides)
    return payload


class ServiceUtilityTests(SimpleTestCase):
    def test_parse_number_handles_italian_currency(self):
        self.assertEqual(services.parse_number("€ 1.234,56"), 1234.56)
        self.assertEqual(services.parse_number("-€ 21,60"), -21.6)
        self.assertEqual(services.parse_number(""), 0.0)

    def test_cve_over70_field_has_compact_checkbox_style(self):
        css = (services.BASE_DIR / "confronti/static/confronti/style.css").read_text()
        self.assertIn(".checkbox-field", css)
        self.assertIn("width: fit-content;", css)
        self.assertIn(".checkbox-field[hidden]", css)
        self.assertIn(".checkbox-field input", css)
        self.assertIn("height: 16px;", css)

    def test_power_fields_have_hide_style(self):
        css = (services.BASE_DIR / "confronti/static/confronti/style.css").read_text()
        self.assertIn("[data-power-field][hidden]", css)
        self.assertIn("display: none !important;", css)

    def test_billing_months_and_labels(self):
        self.assertEqual(services.billing_months_from_dates(date(2026, 1, 1), date(2026, 3, 31)), 3)
        self.assertEqual(services.billing_label_from_months(1), "MENSILE")
        self.assertEqual(services.billing_label_from_months(3), "TRIMESTRALE")
        self.assertEqual(services.bill_period_label(date(2026, 1, 1), date(2026, 3, 31)), "Gennaio 2026 - Marzo 2026")
        self.assertTrue(
            services.bill_period_outside_offer_validity(
                date(2026, 1, 1),
                date(2026, 3, 31),
                date(2026, 4, 1),
                date(2026, 4, 30),
            )
        )
        self.assertFalse(
            services.bill_period_outside_offer_validity(
                date(2026, 4, 1),
                date(2026, 4, 30),
                date(2026, 4, 1),
                date(2026, 4, 30),
            )
        )

    def test_select_indice_uses_latest_month_inside_bill_period(self):
        rows = [
            {"mese": "2026-01", "pun": 1, "psv": 10},
            {"mese": "2026-02", "pun": 2, "psv": 20},
            {"mese": "2026-03", "pun": 3, "psv": 30},
            {"mese": "2026-04", "pun": 4, "psv": 40},
        ]
        row, reason = services.select_indice_for_bill_period(rows, date(2026, 1, 1), date(2026, 3, 31))
        self.assertEqual(reason, "period")
        self.assertEqual(row["mese"], "2026-03")

    def test_build_comparison_values_keeps_bill_fixed_items_as_entered_and_copies_bonus(self):
        data = {
            "commodity": "EE",
            "segmento": "RESIDENZIALE",
            "consumo": 100,
            "tax_primary_home": "SI",
            "tax_power_kw": 3,
            "tax_annual_consumption": 1200,
            "tax_region": "Veneto",
            "b_vendita_consumo": 40,
            "b_vendita_fissa": 10,
            "b_rete_consumi": 8,
            "b_rete_fissa": 1,
            "b_quota_potenza": 12,
            "b_sconti": 0,
            "b_ricalcoli": 0,
            "b_bonus_sociale": 21.6,
            "b_arrotondamenti": 0,
            "b_servizi_accessori": 0,
            "b_accise_iva": 12,
            "servizi_accessori_iva": "22%",
            "ill_sconto_var": -3,
            "ill_sconto_fix": -3,
        }
        calc = {
            "billing_months": 3,
            "v_cons": 35,
            "v_fix": 15,
            "f_cons": 30,
            "f_fix": 18,
            "offer_var": "Variabile",
            "offer_fix": "Fissa",
        }
        values = services.build_comparison_values(data, calc)
        self.assertEqual(values["bolletta"]["vendita_fissa"], 10)
        self.assertEqual(values["bolletta"]["rete_fissa"], 1)
        self.assertEqual(values["bolletta"]["bonus_sociale"], -21.6)
        self.assertEqual(values["variabile"]["bonus_sociale"], -21.6)
        self.assertEqual(values["fissa"]["bonus_sociale"], -21.6)
        self.assertAlmostEqual(values["fissa"]["accise"], 0.0, places=6)
        self.assertAlmostEqual(values["fissa"]["iva"], 6.6, places=6)
        self.assertAlmostEqual(values["fissa"]["accise_iva"], 6.6, places=6)

    def test_accessory_services_stay_only_on_bill_column(self):
        data = {
            "commodity": "EE",
            "segmento": "RESIDENZIALE",
            "consumo": 100,
            "tax_primary_home": "SI",
            "tax_power_kw": 3,
            "tax_annual_consumption": 1200,
            "tax_region": "Veneto",
            "b_vendita_consumo": 40,
            "b_vendita_fissa": 10,
            "b_rete_consumi": 8,
            "b_rete_fissa": 1,
            "b_quota_potenza": 12,
            "b_sconti": 0,
            "b_ricalcoli": 0,
            "b_bonus_sociale": 21.6,
            "b_arrotondamenti": 0,
            "b_servizi_accessori": 5,
            "b_accise_iva": 12,
            "servizi_accessori_iva": "10%",
            "ill_sconto_var": -3,
            "ill_sconto_fix": -3,
        }
        calc = {
            "billing_months": 3,
            "v_cons": 35,
            "v_fix": 15,
            "f_cons": 30,
            "f_fix": 18,
            "offer_var": "Variabile",
            "offer_fix": "Fissa",
        }
        values = services.build_comparison_values(data, calc)
        self.assertEqual(values["bolletta"]["servizi_accessori"], 5)
        self.assertEqual(values["variabile"]["servizi_accessori"], 0)
        self.assertEqual(values["fissa"]["servizi_accessori"], 0)
        self.assertEqual(values["servizi_accessori_iva_label"], "10%")
        self.assertAlmostEqual(values["fissa"]["accise_iva"], 6.6, places=6)
        rows = services.build_comparison_table_rows(values)
        servizi_row = next(row for row in rows if row["voce"] == "Servizi accessori (IVA 10%)")
        self.assertEqual(servizi_row["cells"], ["€ 5,00", "€ 0,00", "€ 0,00"])

    def test_gas_annual_consumption_changes_accise_iva(self):
        data = {
            "commodity": "GAS",
            "segmento": "RESIDENZIALE",
            "consumo": 100,
            "tax_primary_home": "SI",
            "tax_power_kw": 0,
            "tax_annual_consumption": 1200,
            "tax_region": "Veneto",
            "b_vendita_consumo": 40,
            "b_vendita_fissa": 10,
            "b_rete_consumi": 8,
            "b_rete_fissa": 1,
            "b_quota_potenza": 0,
            "b_sconti": 0,
            "b_ricalcoli": 0,
            "b_bonus_sociale": 0,
            "b_arrotondamenti": 0,
            "b_servizi_accessori": 0,
            "b_accise_iva": 12,
            "servizi_accessori_iva": "22%",
            "ill_sconto_var": -3,
            "ill_sconto_fix": -3,
        }
        calc = {
            "billing_months": 1,
            "v_cons": 45,
            "v_fix": 6,
            "f_cons": 42,
            "f_fix": 7,
            "offer_var": "Variabile",
            "offer_fix": "Fissa",
        }
        offer_vals = {k: float(data.get(f"b_{k}", 0.0)) for k in services.KEYS}
        offer_vals["bonus_sociale"] = -abs(float(offer_vals.get("bonus_sociale", 0.0)))
        offer_vals["vendita_consumo"] = calc["f_cons"]
        offer_vals["vendita_fissa"] = calc["f_fix"]
        offer_vals["sconti"] = data["ill_sconto_fix"]
        offer_vals["ricalcoli"] = 0.0
        offer_vals["arrotondamenti"] = 0.0
        offer_vals["servizi_accessori"] = 0.0

        high_annual = services.calculate_tax_breakdown(data, calc, offer_vals, "GAS")["accise_iva"]
        low_annual = services.calculate_tax_breakdown(
            {**data, "tax_annual_consumption": 300},
            calc,
            offer_vals,
            "GAS",
        )["accise_iva"]
        self.assertNotEqual(round(high_annual, 6), round(low_annual, 6))

    def test_offer_tax_is_capped_to_bill_percentage_incidence(self):
        data = {
            "commodity": "GAS",
            "segmento": "RESIDENZIALE",
            "consumo": 100,
            "tax_primary_home": "SI",
            "tax_power_kw": 0,
            "tax_annual_consumption": 1200,
            "tax_region": "Veneto",
            "b_vendita_consumo": 40,
            "b_vendita_fissa": 10,
            "b_rete_consumi": 8,
            "b_rete_fissa": 1,
            "b_quota_potenza": 0,
            "b_sconti": 0,
            "b_ricalcoli": 0,
            "b_bonus_sociale": 0,
            "b_arrotondamenti": 0,
            "b_servizi_accessori": 0,
            "b_accise_iva": 5,
            "servizi_accessori_iva": "22%",
            "ill_sconto_var": -3,
            "ill_sconto_fix": -3,
        }
        calc = {
            "billing_months": 1,
            "v_cons": 45,
            "v_fix": 6,
            "f_cons": 42,
            "f_fix": 7,
            "offer_var": "Variabile",
            "offer_fix": "Fissa",
        }

        bill_vals = {k: float(data.get(f"b_{k}", 0.0)) for k in services.KEYS}
        bill_vals["bonus_sociale"] = -abs(float(bill_vals.get("bonus_sociale", 0.0)))
        bill_ratio = services.bill_tax_incidence_ratio(bill_vals, "GAS")

        uncapped_offer_vals = bill_vals.copy()
        uncapped_offer_vals["vendita_consumo"] = calc["f_cons"]
        uncapped_offer_vals["vendita_fissa"] = calc["f_fix"]
        uncapped_offer_vals["sconti"] = data["ill_sconto_fix"]
        uncapped_offer_vals["ricalcoli"] = 0.0
        uncapped_offer_vals["arrotondamenti"] = 0.0
        uncapped_offer_vals["servizi_accessori"] = 0.0
        uncapped_tax = services.calculate_tax_breakdown(data, calc, uncapped_offer_vals, "GAS")

        values = services.build_comparison_values(data, calc)
        capped_vals = values["fissa"]
        capped_total = services.comparison_subtotal(capped_vals, "GAS") * bill_ratio
        scale = capped_total / uncapped_tax["accise_iva"]
        fixed_column = next(column for column in values["offer_columns"] if column["offer_type"] == "FISSA")

        self.assertGreater(uncapped_tax["accise_iva"], capped_total)
        self.assertAlmostEqual(capped_vals["accise_iva"], capped_total, places=6)
        self.assertAlmostEqual(capped_vals["accise"], uncapped_tax["accise"] * scale, places=6)
        self.assertAlmostEqual(capped_vals["iva"], uncapped_tax["iva"] * scale, places=6)
        self.assertAlmostEqual(values["bill_tax_ratio"], bill_ratio, places=6)
        self.assertEqual(values["bill_tax_ratio_label"], "8,47%")
        self.assertTrue(fixed_column["tax_cap_applied"])
        self.assertEqual(fixed_column["tax_cap_status_label"], "Si")
        self.assertAlmostEqual(fixed_column["raw_tax_ratio"], uncapped_tax["accise_iva"] / services.comparison_subtotal(uncapped_offer_vals, "GAS"), places=6)
        self.assertAlmostEqual(fixed_column["tax_ratio"], bill_ratio, places=6)
        self.assertEqual(fixed_column["tax_ratio_label"], "8,47%")

    def test_table_marks_missing_illumia_offers_as_nd(self):
        data = service_data()
        calc = {
            "billing_months": 3,
            "v_cons": 0,
            "v_fix": 0,
            "f_cons": 0,
            "f_fix": 0,
            "offer_var": "",
            "offer_fix": "",
        }
        rows = services.build_comparison_table_rows(services.build_comparison_values(data, calc))
        self.assertTrue(all(row["variabile"] == "N.D." for row in rows))
        self.assertTrue(all(row["fissa"] == "N.D." for row in rows))

    def test_gas_comparison_table_hides_power_row(self):
        data = service_data(commodity="GAS", tax_power_kw="0", b_quota_potenza="0")
        calc = {
            "billing_months": 1,
            "v_cons": 45,
            "v_fix": 6,
            "f_cons": 42,
            "f_fix": 7,
            "offer_var": "Variabile",
            "offer_fix": "Fissa",
        }
        rows = services.build_comparison_table_rows(services.build_comparison_values(data, calc))
        labels = [row["voce"] for row in rows]
        self.assertNotIn("Vendita Fissa Luce", labels)
        self.assertNotIn("Quota Potenza", labels)
        self.assertIn("Vendita Fissa Gas", labels)

    def test_eon_offer_options_include_residential_and_business(self):
        options = services.offer_options_payload()
        self.assertIn("E.ON Flex Gas", options["EON|RESIDENZIALE|GAS"]["VARIABILE"])
        self.assertIn("E.ON Gas Tua", options["EON|RESIDENZIALE|GAS"]["FISSA"])
        self.assertIn("E.ON Gas Impresa CLSC", options["EON|MICROBUSINESS|GAS"]["VARIABILE"])
        self.assertIn("E.ON LuceDinamica ECO CLSE", options["EON|MICROBUSINESS|EE"]["VARIABILE"])
        self.assertIn("E.ON Profilo Dinamico Gas P", options["EON|BUSINESS|GAS"]["VARIABILE"])
        self.assertIn("E.ON Profilo Sicuro T", options["EON|BUSINESS|EE"]["FISSA"])

    def test_eon_business_latest_uses_latest_file_with_business_rows(self):
        for commodity in ("GAS", "EE"):
            latest = services.load_tariffe_file_for_segment("BUSINESS", "EON", "LATEST", commodity=commodity)
            self.assertIsNotNone(latest)
            rows = services.filter_rows_by_context(services.load_tariffe_from_path(latest), "EON", "BUSINESS")
            self.assertTrue(
                services.offer_names(rows, commodity, "VARIABILE") or services.offer_names(rows, commodity, "FISSA")
            )

    def test_eon_microbusiness_latest_uses_commodity_specific_file(self):
        for commodity in ("GAS", "EE"):
            latest = services.load_tariffe_file_for_segment("MICROBUSINESS", "EON", "LATEST", commodity=commodity)
            self.assertIsNotNone(latest)
            rows = services.filter_rows_by_context(services.load_tariffe_from_path(latest), "EON", "MICROBUSINESS")
            self.assertTrue(
                services.offer_names(rows, commodity, "VARIABILE") or services.offer_names(rows, commodity, "FISSA")
            )

    def test_cve_offer_options_include_residential_variable_tariffs_only(self):
        options = services.offer_options_payload()
        self.assertIn("CVE 1Casa Small Luce", options["CVE|RESIDENZIALE|EE"]["VARIABILE"])
        self.assertIn("CVE 1Casa Smart Luce", options["CVE|RESIDENZIALE|EE"]["VARIABILE"])
        self.assertIn("CVE 1Casa Big Gas", options["CVE|RESIDENZIALE|GAS"]["VARIABILE"])
        self.assertIn("CVE 1Casa Over 70 Gas", options["CVE|RESIDENZIALE|GAS"]["VARIABILE"])
        self.assertEqual(options["CVE|RESIDENZIALE|EE"]["FISSA"], [])
        self.assertEqual(options["CVE|RESIDENZIALE|GAS"]["FISSA"], [])

    def test_cve_annual_consumption_selects_small_smart_big_and_over70(self):
        ee_small = services.prepare_comparison(
            service_data(provider="CVE", providers=["CVE"], tax_annual_consumption="500")
        )
        ee_smart = services.prepare_comparison(
            service_data(provider="CVE", providers=["CVE"], tax_annual_consumption="1200")
        )
        ee_big = services.prepare_comparison(
            service_data(provider="CVE", providers=["CVE"], tax_annual_consumption="5000")
        )
        ee_over70 = services.prepare_comparison(
            service_data(provider="CVE", providers=["CVE"], tax_annual_consumption="1200", cve_over70="on")
        )
        self.assertEqual(ee_small["calc"]["offer_var"], "CVE 1Casa Small Luce")
        self.assertEqual(ee_smart["calc"]["offer_var"], "CVE 1Casa Smart Luce")
        self.assertEqual(ee_big["calc"]["offer_var"], "CVE 1Casa Big Luce")
        self.assertEqual(ee_over70["calc"]["offer_var"], "CVE 1Casa Over 70 Luce")
        self.assertEqual(ee_over70["calc"]["offer_fix"], "")

        gas_small = services.prepare_comparison(
            service_data(provider="CVE", providers=["CVE"], commodity="GAS", tax_annual_consumption="300", consumo="50")
        )
        gas_smart = services.prepare_comparison(
            service_data(provider="CVE", providers=["CVE"], commodity="GAS", tax_annual_consumption="800", consumo="50")
        )
        gas_big = services.prepare_comparison(
            service_data(provider="CVE", providers=["CVE"], commodity="GAS", tax_annual_consumption="2000", consumo="50")
        )
        gas_over70 = services.prepare_comparison(
            service_data(
                provider="CVE",
                providers=["CVE"],
                commodity="GAS",
                tax_annual_consumption="800",
                consumo="50",
                cve_over70="on",
            )
        )
        self.assertEqual(gas_small["calc"]["offer_var"], "CVE 1Casa Small Gas")
        self.assertEqual(gas_smart["calc"]["offer_var"], "CVE 1Casa Smart Gas")
        self.assertEqual(gas_big["calc"]["offer_var"], "CVE 1Casa Big Gas")
        self.assertEqual(gas_over70["calc"]["offer_var"], "CVE 1Casa Over 70 Gas")

    def test_cve_period_tariffe_requires_exact_month_while_latest_uses_available_file(self):
        latest = services.load_tariffe_file_for_segment("RESIDENZIALE", "CVE", "LATEST", "2026-06", commodity="EE")
        period_march = services.load_tariffe_file_for_segment("RESIDENZIALE", "CVE", "PERIOD", "2026-03", commodity="EE")
        period_june = services.load_tariffe_file_for_segment("RESIDENZIALE", "CVE", "PERIOD", "2026-06", commodity="EE")
        self.assertIn("cve_tariffe_2026-03.xlsx", str(latest))
        self.assertIn("cve_tariffe_2026-03.xlsx", str(period_march))
        self.assertIsNone(period_june)

    def test_missing_microbusiness_tariffe_falls_back_to_business(self):
        latest = services.load_tariffe_file_for_segment("MICROBUSINESS", "ILLUMIA", "LATEST", "2026-06")
        self.assertIn("/business/", str(latest))

        options = services.offer_options_payload()
        self.assertIn("GAS BUSINESS PREMIUM FLEX", options["ILLUMIA|MICROBUSINESS|GAS"]["VARIABILE"])

        prepared = services.prepare_comparison(
            service_data(
                segmento="MICROBUSINESS",
                provider="ILLUMIA",
                providers=["ILLUMIA"],
                commodity="GAS",
                tax_power_kw="0",
                b_quota_potenza="0",
            )
        )
        self.assertIn("/business/", prepared["calc"]["offer_file"])
        self.assertEqual(prepared["calc"]["provider_results"][0]["tariff_segment"], "BUSINESS")
        self.assertEqual(prepared["calc"]["offer_var"], "A MODO TUO GAS BUSINESS")

    def test_tariff_selection_can_use_bill_period_month(self):
        latest = services.load_tariffe_file_for_segment("RESIDENZIALE", "ILLUMIA", "LATEST", "2026-03")
        period = services.load_tariffe_file_for_segment("RESIDENZIALE", "ILLUMIA", "PERIOD", "2026-03")
        self.assertIsNotNone(latest)
        self.assertIn("2026-03", str(period))
        self.assertNotEqual(str(latest), str(period))
        self.assertIsNone(services.load_tariffe_file_for_segment("RESIDENZIALE", "EON", "PERIOD", "2026-03"))

    def test_prepare_comparison_uses_period_tariffe_when_selected(self):
        latest = services.prepare_comparison(service_data(tariff_selection_mode="LATEST"))
        period = services.prepare_comparison(service_data(tariff_selection_mode="PERIOD"))
        self.assertNotEqual(latest["calc"]["offer_file"], period["calc"]["offer_file"])
        self.assertIn("2026-03", period["calc"]["offer_file"])
        self.assertEqual(period["calc"]["tariff_selection_mode_label"], "Tariffe del periodo bolletta")
        self.assertEqual(period["calc"]["tariff_target_month"], "2026-03")

    def test_prepare_comparison_can_compare_illumia_eon_and_cve_together(self):
        prepared = services.prepare_comparison(
            service_data(
                providers=["ILLUMIA", "EON", "CVE"],
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
                tax_annual_consumption="1200",
            )
        )
        self.assertEqual(prepared["calc"]["providers_label"], "Illumia + E.ON + CVE")
        self.assertEqual(len(prepared["columns"]), 7)
        self.assertIn("CVE Variabile", [column["label"] for column in prepared["columns"]])
        cve = next(result for result in prepared["calc"]["provider_results"] if result["provider"] == "CVE")
        self.assertEqual(cve["offer_var"], "CVE 1Casa Smart Luce")
        self.assertEqual(cve["offer_fix"], "")

    def test_prepare_comparison_uses_selected_eon_fixed_gas_offer(self):
        data = service_data(
            provider="EON",
            commodity="GAS",
            offer_var_choice="E.ON Flex Gas",
            offer_fix_choice="E.ON Gas Protetta Per 24",
        )
        prepared = services.prepare_comparison(data)
        self.assertEqual(prepared["calc"]["provider_label"], "E.ON")
        self.assertEqual(prepared["calc"]["offer_var"], "E.ON Flex Gas")
        self.assertEqual(prepared["calc"]["offer_fix"], "E.ON Gas Protetta Per 24")
        self.assertEqual(prepared["calc"]["offer_valid_to"], date(2026, 12, 21))
        self.assertEqual(prepared["calc"]["bill_offer_expiry"], date(2026, 12, 31))
        self.assertEqual(prepared["calc"]["bill_offer_expiry_label"], "31/12/2026")
        self.assertEqual(prepared["calc"]["offer_expiry_label"], "31/12/2026")
        self.assertEqual(prepared["values"]["variabile"]["sconti"], 0)
        self.assertEqual(prepared["values"]["fissa"]["sconti"], 0)
        self.assertAlmostEqual(prepared["values"]["fissa"]["vendita_consumo"], 73.7, places=4)


class BillParserTests(SimpleTestCase):
    def test_parses_gas_bill_with_textual_months(self):
        parsed = parse_bill_text(
            """
            GAS NATURALE
            MERCATO LIBERO
            MASSIMO PASSARELLA
            VIA SIGNORIA 79
            Periodo oggetto di fatturazione: 1 ottobre 2025 - 31 ottobre 2025
            Consumo totale fatturato: 21,41202 Smc
            Consumo da inizio contratto (mc): 564
            Scadenza condizioni economiche: 30/09/2027
            SCONTRINO DELL'ENERGIA
            Codice PDR: 15351410010036
            QUOTA PER CONSUMI
            21,412020 Smc 0,714552 €/Smc 15,30
            di cui spesa per vendita gas naturale 0,487110 €/Smc 10,43
            di cui spesa per la rete e gli oneri generali di sistema 0,227442 €/Smc 4,87
            QUOTA FISSA
            1 mesi 16,330000 €/mese 16,33
            di cui spesa per vendita gas naturale 9,000000 €/mese 9,00
            di cui spesa per la rete e gli oneri generali di sistema 7,330000 €/mese 7,33
            Accise e IVA 12,07
            """
        )
        self.assertEqual(parsed.values["commodity"], "GAS")
        self.assertEqual(parsed.values["pod_pdr"], "15351410010036")
        self.assertEqual(parsed.values["indirizzo_fornitura"], "Via Signoria 79")
        self.assertEqual(parsed.values["bill_start"], date(2025, 10, 1))
        self.assertEqual(parsed.values["bill_end"], date(2025, 10, 31))
        self.assertAlmostEqual(parsed.values["b_rete_fissa"], 7.33)

    def test_parser_prefers_explicit_supply_address_over_customer_residence(self):
        parsed = parse_bill_text(
            """
            ENERGIA ELETTRICA
            MERCATO LIBERO
            MARIO ROSSI
            Residenza cliente
            Via Roma 10
            Luogo di fornitura
            Via Torino 44
            Periodo oggetto di fatturazione: 1 gennaio 2026 - 31 gennaio 2026
            Consumo totale fatturato: 120 kWh
            Consumo annuo: 1200 kWh
            Scadenza condizioni economiche: 31/12/2026
            SCONTRINO DELL'ENERGIA
            Codice POD IT001E12345678
            QUOTA PER CONSUMI
            120 kWh 0,300000 €/kWh 36,00
            di cui spesa per vendita energia elettrica 0,200000 €/kWh 24,00
            di cui spesa per la rete e gli oneri generali di sistema 0,100000 €/kWh 12,00
            QUOTA FISSA
            1 mesi 10,000000 €/mese 10,00
            di cui spesa per vendita energia elettrica 5,000000 €/mese 5,00
            di cui spesa per la rete e gli oneri generali di sistema 5,000000 €/mese 5,00
            Accise e IVA 9,00
            """
        )
        self.assertEqual(parsed.values["indirizzo_fornitura"], "Via Torino 44")

    def test_parser_does_not_guess_supply_address_when_multiple_addresses_are_ambiguous(self):
        parsed = parse_bill_text(
            """
            GAS NATURALE
            MERCATO LIBERO
            MARIO ROSSI
            VIA ROMA 10
            Altra sede
            VIA TORINO 44
            Periodo oggetto di fatturazione: 1 gennaio 2026 - 31 gennaio 2026
            Consumo totale fatturato: 100 Smc
            Consumo annuo: 1200 Smc
            Scadenza condizioni economiche: 31/12/2026
            SCONTRINO DELL'ENERGIA
            Codice PDR: 15351410010036
            QUOTA PER CONSUMI
            100 Smc 0,400000 €/Smc 40,00
            di cui spesa per vendita gas naturale 0,300000 €/Smc 30,00
            di cui spesa per la rete e gli oneri generali di sistema 0,100000 €/Smc 10,00
            QUOTA FISSA
            1 mesi 10,000000 €/mese 10,00
            di cui spesa per vendita gas naturale 4,000000 €/mese 4,00
            di cui spesa per la rete e gli oneri generali di sistema 6,000000 €/mese 6,00
            Accise e IVA 8,00
            """
        )
        self.assertNotIn("indirizzo_fornitura", parsed.values)
        self.assertIn("Indirizzo fornitura non riconosciuto: compilalo manualmente.", parsed.warnings)

    def test_parser_keeps_fixed_bill_amounts_for_multi_month_periods(self):
        parsed = parse_bill_text(
            """
            GAS NATURALE
            MERCATO LIBERO
            MARIO ROSSI
            VIA ROMA 10
            Periodo oggetto di fatturazione: 1 gennaio 2026 - 28 febbraio 2026
            Consumo totale fatturato: 100 Smc
            Consumo da inizio contratto (mc): 1200
            Scadenza condizioni economiche: 31/12/2026
            SCONTRINO DELL'ENERGIA
            Codice PDR: 15351410010036
            QUOTA PER CONSUMI
            100 Smc 0,400000 €/Smc 40,00
            di cui spesa per vendita gas naturale 0,250000 €/Smc 25,00
            di cui spesa per la rete e gli oneri generali di sistema 0,150000 €/Smc 15,00
            QUOTA FISSA
            2 mesi 5,000000 €/mese 10,00
            di cui spesa per vendita gas naturale 6,000000
            di cui spesa per la rete e gli oneri generali di sistema 4,000000
            Accise e IVA 12,07
            """
        )
        self.assertEqual(parsed.values["bill_start"], date(2026, 1, 1))
        self.assertEqual(parsed.values["bill_end"], date(2026, 2, 28))
        self.assertAlmostEqual(parsed.values["b_vendita_fissa"], 6.0)
        self.assertAlmostEqual(parsed.values["b_rete_fissa"], 4.0)


class ConfrontoFormTests(SimpleTestCase):
    def test_dashboard_context_fields_are_required_and_not_prefilled(self):
        form = ConfrontoForm()
        self.assertIsNone(form.fields["nome_cliente"].initial)
        self.assertIsNone(form.fields["indirizzo_fornitura"].initial)
        self.assertFalse(form.fields["pod_pdr"].required)
        self.assertEqual(form.fields["segmento"].choices[0], ("", "Seleziona segmento"))
        self.assertEqual(form.fields["commodity"].choices[0], ("", "Seleziona fornitura"))
        self.assertEqual(form.fields["bill_tariff_type"].choices[0], ("", "Seleziona tariffa"))
        self.assertEqual(form.fields["providers"].choices[0], ("ILLUMIA", "Illumia"))
        self.assertIn(("CVE", "CVE"), form.fields["providers"].choices)
        self.assertFalse(form.fields["cve_over70"].required)
        self.assertIsNone(form.fields["tariff_selection_mode"].initial)
        self.assertIsNone(form.fields["bill_start"].initial)
        self.assertIsNone(form.fields["bill_end"].initial)
        self.assertIsNone(form.fields["bill_offer_expiry"].initial)
        self.assertIsNone(form.fields["tax_annual_consumption"].initial)

        invalid = ConfrontoForm(
            valid_payload(
                nome_cliente="",
                indirizzo_fornitura="",
                segmento="",
                commodity="",
                bill_tariff_type="",
                tariff_selection_mode="",
                providers=[],
                tax_annual_consumption="",
                bill_start="",
                bill_end="",
                bill_offer_expiry="",
            )
        )
        self.assertFalse(invalid.is_valid())
        for field in [
            "nome_cliente",
            "indirizzo_fornitura",
            "segmento",
            "commodity",
            "bill_tariff_type",
            "tariff_selection_mode",
            "providers",
            "bill_start",
            "bill_offer_expiry",
            "tax_annual_consumption",
        ]:
            self.assertIn(field, invalid.errors)

    def test_month_fields_are_normalized_to_full_bill_period(self):
        form = ConfrontoForm(valid_payload())
        self.assertTrue(form.is_valid(), form.errors.as_data())
        self.assertEqual(form.cleaned_data["bill_start"], date(2026, 1, 1))
        self.assertEqual(form.cleaned_data["bill_end"], date(2026, 3, 31))
        self.assertEqual(form.cleaned_data["bill_offer_expiry"], date(2026, 12, 31))
        self.assertEqual(form.cleaned_data["tariff_selection_mode"], "LATEST")
        self.assertEqual(float(form.cleaned_data["b_bonus_sociale"]), -21.6)

    def test_missing_end_month_defaults_to_start_month(self):
        form = ConfrontoForm(valid_payload(bill_start="2026-02", bill_end=""))
        self.assertTrue(form.is_valid(), form.errors.as_data())
        self.assertEqual(form.cleaned_data["bill_start"], date(2026, 2, 1))
        self.assertEqual(form.cleaned_data["bill_end"], date(2026, 2, 28))

    def test_bonus_sociale_is_optional(self):
        form = ConfrontoForm(valid_payload(b_bonus_sociale=""))
        self.assertTrue(form.is_valid(), form.errors.as_data())
        self.assertEqual(form.cleaned_data["b_bonus_sociale"], 0)

    def test_customer_invite_form_normalizes_whatsapp_phone(self):
        form = CustomerInviteForm(
            {
                "customer_name": "Mario Rossi",
                "customer_phone": "333 123 4567",
                "whatsapp_ready": "on",
            }
        )
        self.assertTrue(form.is_valid(), form.errors.as_data())
        self.assertEqual(form.cleaned_data["customer_phone"], "393331234567")
        self.assertEqual(form.cleaned_data["customer_phone_display"], "+393331234567")

    def test_customer_invite_form_requires_whatsapp_confirmation(self):
        form = CustomerInviteForm({"customer_name": "Mario Rossi", "customer_phone": "333 123 4567"})
        self.assertFalse(form.is_valid())
        self.assertIn("whatsapp_ready", form.errors)

    def test_italian_decimal_commas_are_accepted(self):
        form = ConfrontoForm(
            valid_payload(
                b_vendita_consumo="85,520",
                b_rete_consumi="24,61",
                b_vendita_fissa="12,105",
                b_rete_fissa="1,9",
                b_accise_iva="23,97",
            )
        )
        self.assertTrue(form.is_valid(), form.errors.as_data())
        self.assertEqual(float(form.cleaned_data["b_vendita_consumo"]), 85.52)
        self.assertEqual(float(form.cleaned_data["b_rete_consumi"]), 24.61)

    def test_service_data_keeps_fixed_bill_amounts_as_entered(self):
        form = ConfrontoForm(
            valid_payload(
                bill_start="2026-01",
                bill_end="2026-02",
                b_vendita_fissa="10",
                b_rete_fissa="4",
            )
        )
        self.assertTrue(form.is_valid(), form.errors.as_data())
        data = form.service_data()
        self.assertEqual(data["b_vendita_fissa"], 10)
        self.assertEqual(data["b_rete_fissa"], 4)

    def test_gas_disables_and_zeros_power_fields(self):
        form = ConfrontoForm(
            valid_payload(
                commodity="GAS",
                tax_power_kw="9",
                b_quota_potenza="99",
            )
        )
        self.assertTrue(form.fields["tax_power_kw"].disabled)
        self.assertTrue(form.fields["b_quota_potenza"].disabled)
        self.assertTrue(form.is_valid(), form.errors.as_data())
        self.assertEqual(form.cleaned_data["tax_power_kw"], 0)
        self.assertEqual(form.cleaned_data["b_quota_potenza"], 0)

    def test_end_month_before_start_month_is_rejected(self):
        form = ConfrontoForm(valid_payload(bill_start="2026-03", bill_end="2026-01"))
        self.assertFalse(form.is_valid())
        self.assertIn("Il mese finale non può essere precedente al mese iniziale.", form.non_field_errors())

    def test_customer_mode_allows_blank_offer_expiry_and_keeps_contact_fields(self):
        form = ConfrontoForm(
            valid_payload(
                bill_offer_expiry="",
                email_cliente="mario@example.com",
                telefono_cliente="3331234567",
            ),
            customer_mode=True,
        )
        self.assertFalse(isinstance(form.fields["email_cliente"].widget, forms.HiddenInput))
        self.assertFalse(isinstance(form.fields["telefono_cliente"].widget, forms.HiddenInput))
        self.assertFalse(form.fields["bill_offer_expiry"].required)
        self.assertTrue(form.is_valid(), form.errors.as_data())
        self.assertIsNone(form.cleaned_data["bill_offer_expiry"])
        self.assertEqual(form.cleaned_data["email_cliente"], "mario@example.com")
        self.assertEqual(form.cleaned_data["telefono_cliente"], "3331234567")

    def test_customer_mode_forces_illumia_even_if_provider_is_tampered(self):
        form = ConfrontoForm(
            valid_payload(
                pod_pdr="IT001E99999999",
                providers=["CVE"],
                tariff_selection_mode="PERIOD",
                offer_var_choice_eon="Qualsiasi offerta",
                offer_fix_choice_eon="Qualsiasi offerta",
                offer_var_choice_cve="CVE 1Casa Smart Luce",
                offer_fix_choice_cve="Qualsiasi offerta",
                cve_over70="on",
            ),
            customer_mode=True,
        )
        self.assertTrue(form.is_valid(), form.errors.as_data())
        self.assertEqual(form.cleaned_data["pod_pdr"], "")
        self.assertEqual(form.cleaned_data["providers"], ["ILLUMIA"])
        self.assertEqual(form.cleaned_data["provider"], "ILLUMIA")
        self.assertEqual(form.cleaned_data["tariff_selection_mode"], "LATEST")
        self.assertEqual(form.cleaned_data["offer_var_choice_eon"], "")
        self.assertEqual(form.cleaned_data["offer_fix_choice_eon"], "")
        self.assertEqual(form.cleaned_data["offer_var_choice_cve"], "")
        self.assertEqual(form.cleaned_data["offer_fix_choice_cve"], "")
        self.assertFalse(form.cleaned_data["cve_over70"])


    def test_operator_mode_allows_illumia_and_eon_latest_but_keeps_pod(self):
        form = ConfrontoForm(
            valid_payload(
                pod_pdr="IT001E99999999",
                providers=["EON"],
                tariff_selection_mode="PERIOD",
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
                offer_var_choice_cve="CVE 1Casa Smart Luce",
                offer_fix_choice_cve="Qualsiasi offerta",
                cve_over70="on",
            ),
            operator_mode=True,
        )
        self.assertEqual(form.fields["providers"].choices, [("ILLUMIA", "Illumia"), ("EON", "E.ON")])
        self.assertTrue(isinstance(form.fields["tariff_selection_mode"].widget, forms.HiddenInput))
        self.assertTrue(form.is_valid(), form.errors.as_data())
        self.assertEqual(form.cleaned_data["pod_pdr"], "IT001E99999999")
        self.assertEqual(form.cleaned_data["providers"], ["EON"])
        self.assertEqual(form.cleaned_data["provider"], "EON")
        self.assertEqual(form.cleaned_data["tariff_selection_mode"], "LATEST")
        self.assertEqual(form.cleaned_data["offer_var_choice_cve"], "")
        self.assertEqual(form.cleaned_data["offer_fix_choice_cve"], "")
        self.assertFalse(form.cleaned_data["cve_over70"])


class InviteCommandTests(TestCase):
    def test_crea_invito_creates_single_code_with_label(self):
        output = StringIO()
        call_command("crea_invito", label="Cliente Mario", stdout=output)

        invites = list(InviteCode.objects.all())
        self.assertEqual(len(invites), 1)
        self.assertEqual(invites[0].label, "Cliente Mario")
        self.assertIn(invites[0].code, output.getvalue())

    def test_crea_invito_can_create_multiple_codes(self):
        output = StringIO()
        call_command("crea_invito", label="Campagna", count=3, stdout=output)

        invites = list(InviteCode.objects.order_by("created_at"))
        self.assertEqual(len(invites), 3)
        self.assertEqual([invite.label for invite in invites], ["Campagna 1", "Campagna 2", "Campagna 3"])
        lines = [line.strip() for line in output.getvalue().splitlines() if line.strip()]
        self.assertEqual(len(lines), 3)


    @patch.dict(
        os.environ,
        {
            "DJANGO_OPERATOR_USERNAME": "operatore.illumia@example.com",
            "DJANGO_OPERATOR_EMAIL": "operatore.illumia@example.com",
            "DJANGO_OPERATOR_PASSWORD": "OperatorTestPassword123!",
            "DJANGO_OPERATOR_FIRST_NAME": "Operatore",
            "DJANGO_OPERATOR_LAST_NAME": "Illumia",
        },
        clear=False,
    )
    def test_create_initial_superuser_can_create_illumia_operator(self):
        output = StringIO()
        call_command("create_initial_superuser", stdout=output)

        User = get_user_model()
        user = User.objects.get(username="operatore.illumia@example.com")
        self.assertEqual(user.email, "operatore.illumia@example.com")
        self.assertEqual(user.first_name, "Operatore")
        self.assertEqual(user.last_name, "Illumia")
        self.assertTrue(user.is_staff)
        self.assertFalse(user.is_superuser)
        self.assertTrue(user.check_password("OperatorTestPassword123!"))
        self.assertTrue(user.groups.filter(name=ILLUMIA_OPERATOR_GROUP).exists())
        self.assertIn("Initial Illumia operator created: operatore.illumia@example.com", output.getvalue())


    @patch.dict(
        os.environ,
        {
            "DJANGO_OPERATOR_USERNAME": "operatore.illumia@example.com",
            "DJANGO_OPERATOR_EMAIL": "operatore.illumia@example.com",
            "DJANGO_OPERATOR_PASSWORD": "OperatorTestPassword123!",
            "DJANGO_OPERATOR_FIRST_NAME": "Operatore",
            "DJANGO_OPERATOR_LAST_NAME": "Illumia",
        },
        clear=False,
    )
    def test_create_initial_superuser_updates_existing_illumia_operator_password(self):
        User = get_user_model()
        existing = User.objects.create_user(
            username="operatore.illumia@example.com",
            email="vecchia@example.com",
            password="OldPassword123!",
        )

        output = StringIO()
        call_command("create_initial_superuser", stdout=output)

        existing.refresh_from_db()
        self.assertEqual(existing.email, "operatore.illumia@example.com")
        self.assertEqual(existing.first_name, "Operatore")
        self.assertEqual(existing.last_name, "Illumia")
        self.assertTrue(existing.is_staff)
        self.assertFalse(existing.is_superuser)
        self.assertFalse(existing.check_password("OldPassword123!"))
        self.assertTrue(existing.check_password("OperatorTestPassword123!"))
        self.assertTrue(existing.groups.filter(name=ILLUMIA_OPERATOR_GROUP).exists())
        self.assertIn("Initial Illumia operator already exists: operatore.illumia@example.com", output.getvalue())

    def test_stato_clienti_lists_customers_and_invite_status(self):
        customer = get_user_model().objects.create_user(
            username="cliente@example.com",
            email="cliente@example.com",
            password="secret",
            first_name="Cliente",
            last_name="Uno",
        )
        get_user_model().objects.create_superuser(
            username="admin@example.com",
            email="admin@example.com",
            password="secret",
        )
        available = InviteCode.objects.create(code="DISPONIB1", label="Disponibile")
        used = InviteCode.objects.create(code="USATO12345", label="Usato")
        used.mark_used(customer)

        output = StringIO()
        call_command("stato_clienti", stdout=output)
        rendered = output.getvalue()

        self.assertIn("=== CLIENTI REGISTRATI ===", rendered)
        self.assertIn("cliente@example.com", rendered)
        self.assertNotIn("admin@example.com", rendered)
        self.assertIn("Totale clienti registrati: 1", rendered)
        self.assertIn("=== CODICI DISPONIBILI ===", rendered)
        self.assertIn(available.code, rendered)
        self.assertIn("Totale codici disponibili: 1", rendered)
        self.assertIn("=== CODICI USATI ===", rendered)
        self.assertIn(used.code, rendered)
        self.assertIn("usato_da=cliente@example.com", rendered)
        self.assertIn("Totale codici usati: 1", rendered)

    def test_stato_clienti_handles_empty_state(self):
        output = StringIO()
        call_command("stato_clienti", stdout=output)
        rendered = output.getvalue()

        self.assertIn("Totale clienti registrati: 0", rendered)
        self.assertIn("Totale codici disponibili: 0", rendered)
        self.assertIn("Totale codici usati: 0", rendered)


class ConfrontoViewTests(TestCase):
    def setUp(self):
        self.media_root = tempfile.mkdtemp(prefix="energia-solidale-test-media-")
        self.media_override = override_settings(MEDIA_ROOT=self.media_root)
        self.media_override.enable()
        User = get_user_model()
        self.staff_user = User.objects.create_user(
            username="staff@example.com",
            email="staff@example.com",
            password="secret",
            is_staff=True,
            is_superuser=True,
        )
        self.customer_user = User.objects.create_user(
            username="cliente-base@example.com",
            email="cliente-base@example.com",
            password="secret",
            first_name="Cliente",
            last_name="Base",
        )
        self.operator_user = User.objects.create_user(
            username="operatore@example.com",
            email="operatore@example.com",
            password="secret",
            is_staff=True,
        )
        operator_group = Group.objects.create(name=ILLUMIA_OPERATOR_GROUP)
        self.operator_user.groups.add(operator_group)
        self.client = Client()

    def tearDown(self):
        self.media_override.disable()
        shutil.rmtree(self.media_root, ignore_errors=True)
        super().tearDown()

    def login(self):
        self.assertTrue(self.client.login(username="staff@example.com", password="secret"))

    def login_customer(self):
        self.assertTrue(self.client.login(username="cliente-base@example.com", password="secret"))

    def login_operator(self):
        self.assertTrue(self.client.login(username="operatore@example.com", password="secret"))

    def test_root_shows_homepage_and_internal_login_for_anonymous_users(self):
        response = self.client.get("/")
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Energia Solidale")
        self.assertContains(response, "Piattaforma di confronto")
        self.assertContains(response, "Esegui confronto")
        self.assertContains(response, "Sunto Report")
        self.assertContains(response, "Clienti")
        self.assertContains(response, "Genera Codice Invito")
        self.assertContains(response, "Stato Clienti")
        self.assertContains(response, "Apri Dashboard")
        self.assertContains(response, "Apri Registrazione Cliente")
        self.assertContains(response, "/accounts/login/?next=")
        self.assertContains(response, 'href="/area-clienti/"')
        self.assertContains(response, 'href="/accounts/register/"')
        self.assertContains(response, 'href="/accounts/login/?next=%2F%3Fpanel%3Dstatus-clienti"')
        self.assertContains(response, 'href="/accounts/login/?next=%2F%3Fpanel%3Dgenera-codici"')
        self.assertContains(response, 'href="/accounts/login/?next=%2F%3Fpanel%3Dconfronto"')
        self.assertContains(response, 'href="/accounts/login/?next=%2F%3Fpanel%3Dsunto-report"')
        self.assertContains(response, 'data-home-primary-href="/accounts/login/?next=%2F%3Fpanel%3Dconfronto"')

    def test_internal_status_tab_opens_status_section_after_login(self):
        self.login()
        response = self.client.get("/?panel=status-clienti")
        self.assertEqual(response.status_code, 200)
        self.assertIsNotNone(response.context["customer_status"])
        self.assertContains(response, 'id="stato-clienti"')

    def test_customer_access_page_shows_public_access_choices_for_anonymous_users(self):
        response = self.client.get("/area-clienti/")
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'href="/area-clienti/"')
        self.assertContains(response, 'class="topbar-brand"')
        self.assertContains(response, "Accedi")
        self.assertContains(response, "Registrati con codice")
        self.assertContains(response, 'href="/accounts/login/"')
        self.assertContains(response, 'href="/accounts/register/"')

    def test_root_redirects_customer_users_to_customer_area(self):
        self.login_customer()
        response = self.client.get("/")
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/area-clienti/")

    def test_authenticated_staff_can_open_registration_page(self):
        self.login()
        response = self.client.get("/accounts/register/")
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Crea le tue credenziali")
        self.assertContains(response, 'href="/"')

    def test_customer_dashboard_logo_points_to_customer_area(self):
        self.login_customer()
        response = self.client.get("/area-clienti/")
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'class="topbar-brand"')
        self.assertContains(response, 'href="/area-clienti/"')
        self.assertNotContains(response, 'href="/"')

    def test_authenticated_customer_is_redirected_from_registration_page(self):
        self.login_customer()
        response = self.client.get("/accounts/register/")
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/area-clienti/")

    def test_customer_area_requires_login(self):
        response = self.client.get("/area-clienti/confronto-illumia/")
        self.assertEqual(response.status_code, 302)
        self.assertIn("/accounts/login/", response["Location"])

    def test_staff_login_redirects_to_internal_dashboard_by_default(self):
        response = self.client.post(
            "/accounts/login/",
            {
                "username": "staff@example.com",
                "password": "secret",
            },
        )
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/")

    def test_registration_creates_customer_and_redirects_to_reserved_area(self):
        invite = InviteCode.objects.create(code="INVITO1234", label="Cliente Luca")
        response = self.client.post(
            "/accounts/register/",
            {
                "invite_code": invite.code,
                "first_name": "Luca",
                "last_name": "Bianchi",
                "email": "luca@example.com",
                "password1": "PasswordSicura123!",
                "password2": "PasswordSicura123!",
            },
        )
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/area-clienti/")
        user = get_user_model().objects.get(username="luca@example.com")
        self.assertEqual(user.email, "luca@example.com")
        self.assertEqual(int(self.client.session["_auth_user_id"]), user.pk)
        invite.refresh_from_db()
        self.assertFalse(invite.is_active)
        self.assertEqual(invite.used_by, user)
        self.assertIsNotNone(invite.used_at)

    def test_staff_can_create_customer_from_registration_page_without_losing_admin_session(self):
        self.login()
        invite = InviteCode.objects.create(code="INVITO9999", label="Cliente Admin")
        response = self.client.post(
            "/accounts/register/",
            {
                "invite_code": invite.code,
                "first_name": "Giulia",
                "last_name": "Verdi",
                "email": "giulia@example.com",
                "password1": "PasswordSicura123!",
                "password2": "PasswordSicura123!",
            },
        )
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Account cliente creato per giulia@example.com")
        created_user = get_user_model().objects.get(username="giulia@example.com")
        self.assertEqual(int(self.client.session["_auth_user_id"]), self.staff_user.pk)
        invite.refresh_from_db()
        self.assertEqual(invite.used_by, created_user)
        self.assertFalse(invite.is_active)

    def test_registration_requires_valid_invite_code(self):
        response = self.client.post(
            "/accounts/register/",
            {
                "invite_code": "NONVALIDO",
                "first_name": "Luca",
                "last_name": "Bianchi",
                "email": "luca@example.com",
                "password1": "PasswordSicura123!",
                "password2": "PasswordSicura123!",
            },
        )
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Codice invito non valido.")
        self.assertFalse(get_user_model().objects.filter(username="luca@example.com").exists())

    def test_registration_rejects_already_used_invite_code(self):
        used_invite = InviteCode.objects.create(code="USATO1234", label="Invito usato")
        first_user = get_user_model().objects.create_user(username="usato@example.com", password="secret")
        used_invite.mark_used(first_user)
        response = self.client.post(
            "/accounts/register/",
            {
                "invite_code": used_invite.code,
                "first_name": "Nuovo",
                "last_name": "Cliente",
                "email": "nuovo@example.com",
                "password1": "PasswordSicura123!",
                "password2": "PasswordSicura123!",
            },
        )
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Questo codice invito e gia stato utilizzato.")
        self.assertFalse(get_user_model().objects.filter(username="nuovo@example.com").exists())

    def test_form_renders_month_selectors_and_reset_button(self):
        self.login()
        response = self.client.get("/")
        self.assertNotContains(response, 'type="month"')
        self.assertNotContains(response, "Build locale CAP-FISCALE 2026-06-06")
        self.assertContains(response, "Esegui confronto")
        self.assertContains(response, "Genera Codice Invito")
        self.assertContains(response, "Stato Clienti")
        self.assertContains(response, "Apri archivio file")
        self.assertContains(response, "Apri Dashboard")
        self.assertContains(response, "Apri Registrazione Cliente")
        self.assertContains(response, "Sunto Report")
        self.assertContains(response, 'href="/?panel=confronto#confronto-bollette-offerte"')
        self.assertContains(response, 'href="/?panel=genera-codici#genera-codici"')
        self.assertContains(response, 'href="/?panel=status-clienti#stato-clienti"')
        self.assertContains(response, 'href="/archivio-report/"')
        self.assertContains(response, 'href="/area-clienti/"')
        self.assertContains(response, 'href="/accounts/register/"')
        self.assertContains(response, 'href="/?panel=sunto-report#sunto-report"')
        self.assertContains(response, "Vendita fissa (totale bolletta)")
        self.assertContains(response, "Rete/oneri fissa (totale bolletta)")
        self.assertContains(response, 'data-month-field="bill_start"')
        self.assertContains(response, 'data-month-field="bill_end"')
        self.assertContains(response, 'data-month-part="year"')
        self.assertContains(response, 'type="date"')
        self.assertContains(response, "Nuova bolletta")
        self.assertContains(response, "Fornitori confronto")
        self.assertContains(response, 'data-power-field')
        self.assertContains(response, 'togglePowerFields')
        self.assertContains(response, 'commodity.value === "EE"')
        self.assertContains(response, 'data-cve-over70-field hidden')
        self.assertContains(response, "Tariffa CVE Over 70")
        self.assertContains(response, 'activeProviders.includes("CVE")')
        self.assertContains(response, "CVE - Offerta variabile")
        self.assertContains(response, "Importa bolletta PDF")

    def test_internal_invite_tab_shows_whatsapp_tools(self):
        self.login()
        response = self.client.get("/?panel=genera-codici")
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Genera Codice invito")
        self.assertContains(response, "Apri/Riapri WhatsApp Web")
        self.assertContains(response, "Il codice non verra creato finche non lo confermi")
        self.assertContains(response, "Genera codice e apri WhatsApp Web")
        self.assertContains(response, "3271044102")
        self.assertNotContains(response, "Importa bolletta PDF")


    def test_operator_dashboard_allows_illumia_and_eon_latest_tariffs_only(self):
        self.login_operator()
        response = self.client.get("/")
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Confronto bollette")
        self.assertContains(response, "Fornitori confronto")
        self.assertContains(response, "Illumia")
        self.assertContains(response, "E.ON")
        self.assertContains(response, "Illumia - Offerta variabile")
        self.assertContains(response, "Illumia - Offerta fissa")
        self.assertContains(response, "E.ON - Offerta variabile")
        self.assertContains(response, "E.ON - Offerta fissa")
        self.assertNotContains(response, "Fornitore abilitato")
        self.assertContains(response, "Sunto report")
        self.assertContains(response, 'href="/?panel=sunto-report#sunto-report"')
        self.assertNotContains(response, "Esegui confronto")
        self.assertNotContains(response, "Utenza operatore")
        self.assertNotContains(response, "Logica tariffe confronto")
        self.assertNotContains(response, "Tariffe del periodo bolletta")
        self.assertNotContains(response, "CVE - Offerta variabile")
        self.assertNotContains(response, "Tariffa CVE Over 70")
        self.assertNotContains(response, "Genera Codice invito")
        self.assertNotContains(response, "Stato clienti")
        self.assertNotContains(response, "Apri dashboard cliente")


    def test_operator_can_open_report_summary_panel_without_admin_tools(self):
        self.login_operator()
        response = self.client.get("/?panel=sunto-report")
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Sunto report confronti")
        self.assertContains(response, "Report confronto Excel")
        self.assertContains(response, "Crea sunto report")
        self.assertNotContains(response, "Genera Codice invito")
        self.assertNotContains(response, "Stato clienti")
        self.assertNotContains(response, "Apri dashboard cliente")
        self.assertNotContains(response, "Confronto Bollette/Offerte")
        self.assertNotContains(response, "Importa bolletta PDF")

    def test_operator_can_upload_and_download_report_summary(self):
        self.login()
        content = self._comparison_excel(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Roma 10")
        self.client.logout()
        self.login_operator()
        response = self.client.post(
            "/?panel=sunto-report",
            {
                "action": "build_report_summary",
                "report_files": [
                    SimpleUploadedFile("rossi.xlsx", content, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                ],
            },
        )
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Sunto creato per 1 report")
        self.assertContains(response, "Via Roma 10")
        response = self.client.get("/scarica-sunto-report/")
        self.assertEqual(response.status_code, 200)
        self.assertIn("sunto_report_confronti.xlsx", response["Content-Disposition"])

    def test_operator_post_can_compare_eon_but_uses_latest_and_excludes_cve(self):
        self.login_operator()
        response = self.client.post(
            "/",
            valid_payload(
                providers=["EON"],
                tariff_selection_mode="PERIOD",
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
                offer_var_choice_cve="CVE 1Casa Smart Luce",
                cve_over70="on",
            ),
        )
        self.assertEqual(response.status_code, 200)
        html = response.content.decode()
        self.assertIn("Fornitori confronto:</strong> E.ON", html)
        self.assertIn("E.ON Flex Luce Casa", html)
        self.assertIn("E.ON Luce Tua", html)
        self.assertIn("E.ON Variabile", html)
        self.assertIn("E.ON Fissa", html)
        self.assertNotIn("CVE Variabile", html)
        self.assertNotIn("Logica tariffe:</strong>", html)
        self.assertEqual(self.client.session["last_confronto"]["providers"], ["EON"])
        self.assertEqual(self.client.session["last_confronto"]["provider"], "EON")
        self.assertEqual(self.client.session["last_confronto"]["tariff_selection_mode"], "LATEST")

    def test_customer_page_hides_provider_picker_and_shows_illumia_lock(self):
        self.login()
        response = self.client.get("/area-clienti/")
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Confronto bolletta con Illumia")
        self.assertContains(response, "1. Carica la bolletta")
        self.assertContains(response, "2. Controlla i dati letti")
        self.assertContains(response, "3. Solo se manca in bolletta")
        self.assertContains(response, "4. Calcola confronto")
        self.assertContains(response, "Obbligatorio")
        self.assertNotContains(response, "Build locale CAP-FISCALE 2026-06-06")
        self.assertContains(response, "Indirizzo fornitura")
        self.assertContains(response, "Email")
        self.assertContains(response, "Telefono")
        self.assertNotContains(response, "Fornitore confronto")
        self.assertNotContains(response, "Codice POD/PDR")
        self.assertNotContains(response, "Logica tariffe confronto")
        self.assertNotContains(response, "E.ON - Offerta variabile")
        self.assertNotContains(response, "CVE - Offerta variabile")
        self.assertNotContains(response, "Fornitori confronto")
        self.assertNotContains(response, "Strumenti clienti")
        self.assertNotContains(response, "Stato clienti")
        self.assertNotContains(response, "Genera codice e apri WhatsApp Web")

    def test_legacy_customer_dashboard_url_redirects_to_customer_area(self):
        self.login_customer()
        response = self.client.get("/area-clienti/confronto-illumia/")
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/area-clienti/")

    def test_internal_dashboard_generates_whatsapp_web_invite(self):
        self.login()
        response = self.client.post(
            "/",
            {
                "action": "send_customer_invite",
                "customer_name": "Mario Rossi",
                "customer_phone": "3331234567",
                "whatsapp_ready": "on",
            },
        )
        self.assertEqual(response.status_code, 200)
        invite = InviteCode.objects.get()
        self.assertEqual(invite.label, "Mario Rossi")
        self.assertIn("+393331234567", invite.note)
        self.assertContains(response, "Codice creato:")
        self.assertContains(response, invite.code)
        self.assertContains(response, "https://web.whatsapp.com/send?phone=393331234567")
        self.assertContains(response, f"https://energia-solidale.onrender.com/accounts/register/?invite_code={invite.code}")

    def test_internal_dashboard_does_not_generate_invite_without_whatsapp_confirmation(self):
        self.login()
        response = self.client.post(
            "/",
            {
                "action": "send_customer_invite",
                "customer_name": "Mario Rossi",
                "customer_phone": "3331234567",
            },
        )
        self.assertEqual(response.status_code, 200)
        self.assertEqual(InviteCode.objects.count(), 0)
        self.assertContains(response, "Riapri WhatsApp Web e conferma prima di generare il codice.")

    def test_internal_dashboard_can_show_customer_status(self):
        self.login()
        customer = get_user_model().objects.create_user(
            username="cliente@example.com",
            email="cliente@example.com",
            password="secret",
            first_name="Cliente",
            last_name="Uno",
        )
        available_invite = InviteCode.objects.create(code="DISPONIB1", label="Disponibile")
        used_invite = InviteCode.objects.create(code="USATO12345", label="Usato")
        used_invite.mark_used(customer)

        response = self.client.post("/", {"action": "show_customer_status"})

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Clienti registrati")
        self.assertContains(response, "Codici disponibili")
        self.assertContains(response, "Codici usati")
        self.assertContains(response, "cliente@example.com")
        self.assertContains(response, available_invite.code)
        self.assertContains(response, used_invite.code)
        self.assertEqual(response.context["customer_status"]["user_count"], 2)
        self.assertEqual(response.context["customer_status"]["available_count"], 1)
        self.assertEqual(response.context["customer_status"]["used_count"], 1)
        self.assertContains(response, "Elimina cliente")

    def test_internal_dashboard_can_delete_single_customer_from_status_panel(self):
        self.login()
        User = get_user_model()
        customer = User.objects.create_user(
            username="cliente-da-eliminare@example.com",
            email="cliente-da-eliminare@example.com",
            password="secret",
            first_name="Cliente",
            last_name="Da Eliminare",
        )
        initial_count = User.objects.filter(is_staff=False, is_superuser=False).count()

        response = self.client.post(
            "/",
            {
                "action": "delete_customer_user",
                "customer_user_id": str(customer.pk),
            },
            follow=True,
        )

        self.assertEqual(response.status_code, 200)
        self.assertFalse(User.objects.filter(pk=customer.pk).exists())
        self.assertEqual(response.context["admin_focus_panel"], "status-clienti")
        self.assertEqual(response.context["customer_status"]["user_count"], initial_count - 1)
        self.assertContains(response, "Cliente registrato eliminato: cliente-da-eliminare@example.com.")
        self.assertNotIn(
            customer.email,
            [registered_user.email for registered_user in response.context["customer_status"]["users"]],
        )

    def test_archive_page_requires_internal_user(self):
        self.login_customer()
        response = self.client.get("/archivio-report/")
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/area-clienti/")

    def test_archive_page_requires_admin_even_for_operator(self):
        self.login_operator()
        response = self.client.get("/archivio-report/")
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/")

    def test_operator_can_archive_report_without_accessing_archive_dashboard(self):
        self.login_operator()
        comparison_response = self.client.post(
            "/",
            valid_payload(
                providers=["EON"],
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
            ),
        )
        self.assertContains(comparison_response, "Questo confronto e gia stato archiviato automaticamente")
        auto_report = ComparisonReport.objects.get()
        self.assertEqual(auto_report.created_by, self.operator_user)
        self.assertEqual(auto_report.providers_label, "E.ON")
        self.assertIsNone(auto_report.folder)

        response = self._archive_current_report()

        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/?panel=confronto")
        report = ComparisonReport.objects.get()
        self.assertEqual(report.created_by, self.operator_user)
        self.assertEqual(report.providers_label, "E.ON")
        self.assertIsNone(report.folder)

    def test_internal_dashboard_can_archive_current_report(self):
        self.login()
        response = self.client.post("/", valid_payload())
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Questo confronto e gia stato archiviato automaticamente")
        auto_report = ComparisonReport.objects.get()
        self.assertEqual(auto_report.created_by, self.staff_user)
        self.assertEqual(auto_report.providers_label, "Illumia")
        self.assertIsNone(auto_report.folder)
        self.assertEqual(CustomerArchiveFolder.objects.count(), 0)
        self.assertEqual(self.client.session["last_archived_report_id"], auto_report.pk)

        response = self._archive_current_report()

        self.assertEqual(response.status_code, 302)
        report = ComparisonReport.objects.get()
        self.assertEqual(response["Location"], "/archivio-report/")
        self.assertEqual(CustomerArchiveFolder.objects.count(), 0)
        self.assertIsNone(report.folder)
        self.assertEqual(report.providers_label, "Illumia")
        self.assertIn("confronto_illumia_Mario_Rossi_EE.xlsx", report.original_filename)
        self.assertTrue(report.report_file.name.startswith("report_archive/non-assegnati/"))
        self.assertEqual(report.comparison_data["customer_name"], "Mario Rossi")
        self.assertEqual(report.comparison_data["pod_pdr"], "IT001E12345678")
        with report.report_file.open("rb") as saved_file:
            self.assertEqual(saved_file.read(2), b"PK")

    def test_internal_dashboard_can_archive_current_report_into_new_folder(self):
        self.login()
        self.client.post("/", valid_payload())
        self.assertEqual(CustomerArchiveFolder.objects.count(), 0)
        self.assertIsNone(ComparisonReport.objects.get().folder)

        response = self._archive_current_report(new_folder_name="Mario Rossi Dossier")

        self.assertEqual(response.status_code, 302)
        folder = CustomerArchiveFolder.objects.get()
        report = ComparisonReport.objects.get()
        self.assertEqual(response["Location"], f"/archivio-report/cartella/{folder.pk}/")
        self.assertEqual(folder.customer_name, "Mario Rossi Dossier")
        self.assertRegex(folder.folder_name, r"^\d{4}-\d{2}-\d{2}__mario-rossi-dossier")
        self.assertEqual(report.folder, folder)
        self.assertIn(folder.folder_name, report.report_file.name)

    def test_archive_root_page_can_create_empty_folder(self):
        self.login()

        response = self.client.post(
            "/archivio-report/",
            {
                "action": "create_archive_folder",
                "create-folder-customer_name": "Dossier Carmela",
                "create-folder-customer_email": "carmela@example.com",
                "create-folder-customer_phone": "3331234567",
                "create-folder-notes": "Cartella creata manualmente",
            },
        )

        folder = CustomerArchiveFolder.objects.get()
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], f"/archivio-report/cartella/{folder.pk}/")
        self.assertEqual(folder.customer_name, "Dossier Carmela")
        self.assertEqual(folder.customer_email, "carmela@example.com")
        self.assertEqual(folder.customer_phone, "3331234567")
        self.assertEqual(folder.notes, "Cartella creata manualmente")

    def test_archive_root_page_keeps_selected_report_after_creating_folder(self):
        self.login()
        self.client.post("/", valid_payload(nome_cliente="Giulia Verdi", indirizzo_fornitura="Via Torino 44"))
        self._archive_current_report()
        report = ComparisonReport.objects.get(folder__isnull=True)

        response = self.client.post(
            "/archivio-report/",
            {
                "action": "create_archive_folder",
                "selected_report_id": str(report.pk),
                "create-folder-customer_name": "Cartella Giulia",
                "create-folder-customer_email": "giulia@example.com",
                "create-folder-customer_phone": "3331234567",
                "create-folder-notes": "Da compilare",
            },
        )

        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], f"/archivio-report/?report_id={report.pk}")
        folder = CustomerArchiveFolder.objects.get(customer_name="Cartella Giulia")
        self.assertEqual(folder.customer_email, "giulia@example.com")
        self.assertEqual(folder.customer_phone, "3331234567")
        self.assertEqual(folder.notes, "Da compilare")

    def test_archive_root_page_can_assign_unassigned_report_to_existing_folder(self):
        self.login()
        folder = self._create_archive_folder("Dossier Carmela")
        self.client.post("/", valid_payload(nome_cliente="Carmela Muglia"))
        self._archive_current_report()
        report = ComparisonReport.objects.get()
        old_name = report.report_file.name

        response = self.client.post(
            "/archivio-report/",
            {
                "action": "move_archive_report_global",
                "report_id": report.pk,
                f"move-report-{report.pk}-destination_folder": str(folder.pk),
            },
        )

        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], f"/archivio-report/cartella/{folder.pk}/")
        report.refresh_from_db()
        self.assertEqual(report.folder, folder)
        self.assertIn(folder.folder_name, report.report_file.name)
        self.assertFalse(default_storage.exists(old_name))

    def test_archive_page_can_remove_report_from_folder_without_deleting_it(self):
        self.login()
        folder = self._create_archive_folder("Dossier Carmela")
        self.client.post("/", valid_payload(nome_cliente="Carmela Muglia"))
        self._archive_current_report(existing_folder=folder)
        report = ComparisonReport.objects.get()
        old_name = report.report_file.name

        response = self.client.post(
            f"/archivio-report/cartella/{folder.pk}/",
            {
                "action": "move_archive_report",
                "report_id": report.pk,
                f"move-report-{report.pk}-destination_folder": "",
            },
        )

        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], f"/archivio-report/?report_id={report.pk}")
        report.refresh_from_db()
        self.assertIsNone(report.folder)
        self.assertIn("report_archive/non-assegnati/", report.report_file.name)
        self.assertFalse(default_storage.exists(old_name))

    def test_archive_page_lists_and_updates_saved_reports(self):
        self.login()
        folder = self._create_archive_folder("Mario Rossi Dossier")
        self.client.post("/", valid_payload())
        self._archive_current_report(existing_folder=folder)
        folder.refresh_from_db()
        report = ComparisonReport.objects.get()

        response = self.client.get(f"/archivio-report/cartella/{folder.pk}/")

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Archivio report")
        self.assertContains(response, folder.folder_name)
        self.assertContains(response, f"report_archive/{folder.folder_name}/")
        self.assertContains(response, "Report nella cartella")
        self.assertContains(response, "Seleziona questa cartella")
        self.assertContains(response, "La cartella resta evidenziata nella lista a sinistra.")
        self.assertContains(response, "cartelle selezionate")
        self.assertContains(response, "Crea sunto cartelle selezionate")
        self.assertContains(response, "Aggiungi file")
        self.assertContains(response, "Crea sunto dai selezionati")
        self.assertContains(response, "Seleziona tutti")
        self.assertContains(response, "Deseleziona tutti")
        self.assertContains(response, "file selezionati")
        self.assertContains(response, "Elimina cartella")
        self.assertContains(response, "Elimina cartella cliente")
        self.assertContains(response, "Dove sono i file")
        self.assertContains(response, "Percorso locale reale")
        self.assertContains(response, self.media_root)
        self.assertContains(response, "Apri cartella file")
        self.assertContains(response, "Unisci cartella")
        self.assertContains(response, "Non ci sono altre cartelle archivio da unire a questa.")
        self.assertContains(response, "Nome cliente:")
        self.assertContains(response, "Data esecuzione:")
        self.assertContains(response, "Fornitura:")
        self.assertContains(response, "POD / PDR:")
        self.assertContains(response, "Mario Rossi")
        self.assertContains(response, "Luce")
        self.assertContains(response, "IT001E12345678")
        self.assertContains(response, "Elimina file")
        self.assertContains(response, "Seleziona un confronto")
        self.assertNotContains(response, "Apri / scarica file")

        response = self.client.get(f"/archivio-report/cartella/{folder.pk}/?report_id={report.pk}")
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Dettaglio confronto")
        self.assertContains(response, "Sostituisci file")
        self.assertContains(response, "Elimina file")
        self.assertContains(response, "Sposta file")
        self.assertContains(response, "Apri / scarica file")
        self.assertContains(response, report.report_file.name)
        self.assertContains(response, "Via Roma 10, Chioggia VE")
        self.assertContains(response, "IT001E12345678")

        response = self.client.post(
            f"/archivio-report/cartella/{folder.pk}/",
            {
                "action": "update_archive_folder",
                "customer_name": "Mario Rossi SRL",
                "customer_email": "archivio@example.com",
                "customer_phone": "3331234567",
                "notes": "Cliente storico",
            },
        )
        self.assertEqual(response.status_code, 302)
        folder.refresh_from_db()
        self.assertEqual(folder.customer_name, "Mario Rossi SRL")
        self.assertEqual(folder.customer_email, "archivio@example.com")
        self.assertEqual(folder.customer_phone, "3331234567")
        self.assertEqual(folder.notes, "Cliente storico")

        response = self.client.post(
            f"/archivio-report/cartella/{folder.pk}/",
            {
                "action": "update_archive_report",
                "report_id": report.pk,
                f"report-{report.pk}-title": "Confronto giugno",
                f"report-{report.pk}-notes": "Ricontattare il cliente",
            },
        )
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], f"/archivio-report/cartella/{folder.pk}/?report_id={report.pk}")
        report.refresh_from_db()
        self.assertEqual(report.title, "Confronto giugno")
        self.assertEqual(report.notes, "Ricontattare il cliente")

        download_response = self.client.get(f"/archivio-report/report/{report.pk}/scarica/")
        self.assertEqual(download_response.status_code, 200)
        self.assertEqual(
            download_response["Content-Type"],
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    def test_archive_page_can_add_manual_report_file(self):
        self.login()
        folder = self._create_archive_folder("Mario Rossi Dossier")
        self.client.post("/", valid_payload())
        self._archive_current_report(existing_folder=folder)
        manual_content = self._comparison_excel(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Nuova 20")

        response = self.client.post(
            f"/archivio-report/cartella/{folder.pk}/",
            {
                "action": "add_archive_report",
                "add-report-title": "Confronto manuale luglio",
                "add-report-notes": "File caricato dall'archivio",
                "add-report-report_file": SimpleUploadedFile(
                    "manuale-luglio.xlsx",
                    manual_content,
                    content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                ),
            },
        )

        self.assertEqual(response.status_code, 302)
        self.assertEqual(ComparisonReport.objects.count(), 2)
        report = ComparisonReport.objects.get(original_filename="manuale-luglio.xlsx")
        self.assertEqual(report.folder, folder)
        self.assertEqual(report.title, "Confronto manuale luglio")
        self.assertEqual(report.notes, "File caricato dall'archivio")
        self.assertEqual(report.original_filename, "manuale-luglio.xlsx")
        self.assertEqual(report.created_by, self.staff_user)
        self.assertIn(folder.folder_name, report.report_file.name)
        with report.report_file.open("rb") as saved_file:
            self.assertEqual(saved_file.read(2), b"PK")

    def test_archive_page_can_build_summary_from_selected_reports(self):
        self.login()
        folder = self._create_archive_folder("Mario Rossi Dossier")
        self.client.post("/", valid_payload(indirizzo_fornitura="Via Roma 10"))
        self._archive_current_report(existing_folder=folder)
        self.client.post(
            "/",
            valid_payload(
                indirizzo_fornitura="Viale Milano 20",
                providers=["ILLUMIA", "EON"],
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
            ),
        )
        self._archive_current_report(existing_folder=folder)
        selected_report = folder.reports.order_by("created_at").first()

        response = self.client.post(
            f"/archivio-report/cartella/{folder.pk}/",
            {
                "action": "build_archive_report_summary",
                "selected_reports": [str(selected_report.pk)],
            },
        )

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Sunto creato per 1 report.")
        self.assertContains(response, "Scarica sunto Excel")
        self.assertContains(response, "Via Roma 10")
        self.assertContains(response, "POD / PDR:")
        self.assertContains(response, "IT001E12345678")
        self.assertEqual(self.client.session["last_report_summary"]["count"], 1)
        self.assertEqual(len(self.client.session["last_report_summary"]["rows"]), 1)
        self.assertEqual(self.client.session["last_report_summary"]["rows"][0]["Indirizzo fornitura"], "Via Roma 10")

    def test_archive_page_can_build_summary_from_selected_folders(self):
        self.login()
        first_folder = self._create_archive_folder("Mario Rossi")
        second_folder = self._create_archive_folder("Luigi Bianchi")
        self.client.post("/", valid_payload(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Roma 10"))
        self._archive_current_report(existing_folder=first_folder)
        self.client.post("/", valid_payload(nome_cliente="Luigi Bianchi", indirizzo_fornitura="Viale Milano 20"))
        self._archive_current_report(existing_folder=second_folder)
        folders = list(CustomerArchiveFolder.objects.order_by("customer_name"))

        response = self.client.post(
            "/archivio-report/",
            {
                "action": "build_archive_folder_summary",
                "selected_folder_ids": [str(folder.pk) for folder in folders],
            },
        )

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Sunto cartelle selezionate")
        self.assertContains(response, "Sunto creato per 2 report da 2 cartelle.")
        self.assertContains(response, "Mario Rossi")
        self.assertContains(response, "Luigi Bianchi")
        self.assertContains(response, "Via Roma 10")
        self.assertContains(response, "Viale Milano 20")
        self.assertContains(response, "Scarica sunto Excel")
        self.assertContains(response, "Tieni questa cartella")
        self.assertContains(response, "Unisci 2 cartelle selezionate")
        self.assertEqual(self.client.session["last_report_summary"]["count"], 2)

    def test_archive_page_can_merge_two_archive_folders(self):
        self.login()
        target_folder = self._create_archive_folder("Mario Rossi")
        source_folder = self._create_archive_folder("Luigi Bianchi")
        self.client.post("/", valid_payload(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Roma 10"))
        self._archive_current_report(existing_folder=target_folder)
        self.client.post("/", valid_payload(nome_cliente="Luigi Bianchi", indirizzo_fornitura="Viale Milano 20"))
        self._archive_current_report(existing_folder=source_folder)
        target_folder.notes = "Cartella principale"
        target_folder.save(update_fields=["notes"])
        source_folder.customer_email = "luigi@example.com"
        source_folder.customer_phone = "3331234567"
        source_folder.notes = "Storico da unire"
        source_folder.save(update_fields=["customer_email", "customer_phone", "notes"])
        source_report = source_folder.reports.get()
        source_stored_name = source_report.report_file.name
        source_folder_name = source_folder.folder_name

        response = self.client.post(
            f"/archivio-report/cartella/{target_folder.pk}/",
            {
                "action": "merge_archive_folder",
                "merge-folder-source_folder": str(source_folder.pk),
            },
            follow=True,
        )

        self.assertEqual(response.status_code, 200)
        self.assertContains(
            response,
            f"Cartella {source_folder_name} unita in {target_folder.folder_name} con 1 report spostati.",
        )
        self.assertFalse(CustomerArchiveFolder.objects.filter(pk=source_folder.pk).exists())
        target_folder.refresh_from_db()
        self.assertEqual(target_folder.customer_email, "luigi@example.com")
        self.assertEqual(target_folder.customer_phone, "3331234567")
        self.assertIn("Storico da unire", target_folder.notes)
        self.assertEqual(target_folder.reports.count(), 2)

        moved_report = ComparisonReport.objects.get(pk=source_report.pk)
        self.assertEqual(moved_report.folder_id, target_folder.pk)
        self.assertIn(target_folder.folder_name, moved_report.report_file.name)
        self.assertTrue(default_storage.exists(moved_report.report_file.name))
        self.assertFalse(default_storage.exists(source_stored_name))
        self.assertFalse(os.path.isdir(os.path.join(self.media_root, "report_archive", source_folder_name)))

    def test_archive_root_page_can_merge_two_selected_folders(self):
        self.login()
        target_folder = self._create_archive_folder("Mario Rossi")
        source_folder = self._create_archive_folder("Luigi Bianchi")
        self.client.post("/", valid_payload(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Roma 10"))
        self._archive_current_report(existing_folder=target_folder)
        self.client.post("/", valid_payload(nome_cliente="Luigi Bianchi", indirizzo_fornitura="Viale Milano 20"))
        self._archive_current_report(existing_folder=source_folder)
        source_report = source_folder.reports.get()
        source_stored_name = source_report.report_file.name
        source_folder_name = source_folder.folder_name

        response = self.client.post(
            "/archivio-report/",
            {
                "action": "merge_selected_archive_folders",
                "selected_folder_ids": [str(target_folder.pk), str(source_folder.pk)],
                "merge_target_folder_id": str(target_folder.pk),
            },
        )

        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], f"/archivio-report/cartella/{target_folder.pk}/")
        self.assertFalse(CustomerArchiveFolder.objects.filter(pk=source_folder.pk).exists())
        self.assertEqual(target_folder.reports.count(), 2)

        moved_report = ComparisonReport.objects.get(pk=source_report.pk)
        self.assertEqual(moved_report.folder_id, target_folder.pk)
        self.assertIn(target_folder.folder_name, moved_report.report_file.name)
        self.assertTrue(default_storage.exists(moved_report.report_file.name))
        self.assertFalse(default_storage.exists(source_stored_name))
        self.assertFalse(os.path.isdir(os.path.join(self.media_root, "report_archive", source_folder_name)))

    def test_archive_root_page_lists_all_archived_reports(self):
        self.login()
        folder = self._create_archive_folder("Mario Rossi")
        self.client.post("/", valid_payload(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Roma 10"))
        self._archive_current_report(existing_folder=folder)
        self.client.post(
            "/",
            valid_payload(
                nome_cliente="Mario Rossi",
                indirizzo_fornitura="Viale Milano 20",
                providers=["ILLUMIA", "EON"],
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
            ),
        )
        self._archive_current_report(existing_folder=folder)
        self.client.post(
            "/",
            valid_payload(
                nome_cliente="Giulia Verdi",
                indirizzo_fornitura="Via Torino 44",
                pod_pdr="00881906523889",
            ),
        )
        self._archive_current_report()

        self.assertEqual(CustomerArchiveFolder.objects.count(), 1)
        self.assertEqual(ComparisonReport.objects.count(), 3)
        response = self.client.get("/archivio-report/")
        content = response.content.decode()

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Cartelle create")
        self.assertContains(response, "Tutti i confronti archiviati")
        self.assertContains(response, "Elimina cartella")
        self.assertContains(response, "Crea cartella")
        self.assertContains(response, "Tieni questa cartella")
        self.assertContains(response, "Unisci 2 cartelle selezionate")
        self.assertContains(response, folder.customer_name)
        self.assertContains(response, folder.folder_name)
        self.assertContains(response, "Report archiviati")
        self.assertContains(response, "IT001E12345678")
        self.assertContains(response, "Giulia Verdi")
        self.assertContains(response, "00881906523889")
        self.assertContains(response, "Clicca un confronto per aprirne il dettaglio")
        self.assertContains(response, "Report senza cartella")
        self.assertLess(content.index("Cartelle create"), content.index("Tutti i confronti archiviati"))

    def test_archive_root_page_can_show_selected_unassigned_report_detail(self):
        self.login()
        self.client.post(
            "/",
            valid_payload(
                nome_cliente="Giulia Verdi",
                indirizzo_fornitura="Via Torino 44",
                pod_pdr="00881906523889",
            ),
        )
        self._archive_current_report()
        report = ComparisonReport.objects.get(folder__isnull=True)

        response = self.client.get(f"/archivio-report/?report_id={report.pk}")

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Giulia Verdi")
        self.assertContains(response, "00881906523889")
        self.assertContains(response, "Fornitura")
        self.assertContains(response, "Luce")
        self.assertContains(response, "Apri / scarica file")
        self.assertContains(response, "Metti in cartella")
        self.assertContains(response, "Sostituisci file")
        self.assertContains(response, "Aggiorna file")
        self.assertContains(response, "Elimina file")
        self.assertContains(response, report.report_file.name)

    def test_archive_root_page_can_update_selected_unassigned_report(self):
        self.login()
        self.client.post("/", valid_payload(nome_cliente="Giulia Verdi"))
        self._archive_current_report()
        report = ComparisonReport.objects.get(folder__isnull=True)

        response = self.client.post(
            "/archivio-report/",
            {
                "action": "update_archive_report_global",
                "report_id": report.pk,
                f"report-{report.pk}-title": "Confronto Giulia Verdi",
                f"report-{report.pk}-notes": "Cliente richiamare a settembre",
            },
        )

        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], f"/archivio-report/?report_id={report.pk}")
        report.refresh_from_db()
        self.assertEqual(report.title, "Confronto Giulia Verdi")
        self.assertEqual(report.notes, "Cliente richiamare a settembre")

    def test_archive_page_can_delete_archived_report(self):
        self.login()
        folder = self._create_archive_folder("Mario Rossi Dossier")
        self.client.post("/", valid_payload())
        self._archive_current_report(existing_folder=folder)
        report = ComparisonReport.objects.get()
        stored_name = report.report_file.name

        response = self.client.post(
            f"/archivio-report/cartella/{folder.pk}/",
            {
                "action": "delete_archive_report",
                "report_id": report.pk,
            },
        )

        self.assertEqual(response.status_code, 302)
        self.assertFalse(ComparisonReport.objects.filter(pk=report.pk).exists())
        self.assertFalse(default_storage.exists(stored_name))

    def test_archive_root_page_can_delete_archived_report(self):
        self.login()
        folder = self._create_archive_folder("Mario Rossi Dossier")
        self.client.post("/", valid_payload())
        self._archive_current_report(existing_folder=folder)
        report = ComparisonReport.objects.get()
        stored_name = report.report_file.name

        response = self.client.post(
            "/archivio-report/",
            {
                "action": "delete_archive_report_global",
                "report_id": report.pk,
            },
        )

        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/archivio-report/")
        self.assertFalse(ComparisonReport.objects.filter(pk=report.pk).exists())
        self.assertTrue(CustomerArchiveFolder.objects.filter(pk=folder.pk).exists())
        self.assertFalse(default_storage.exists(stored_name))

    def test_archive_page_can_delete_archive_folder_and_all_reports(self):
        self.login()
        folder = self._create_archive_folder("Mario Rossi Dossier")
        self.client.post("/", valid_payload(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Roma 10"))
        self._archive_current_report(existing_folder=folder)
        self.client.post(
            "/",
            valid_payload(
                nome_cliente="Mario Rossi",
                indirizzo_fornitura="Viale Milano 20",
                providers=["ILLUMIA", "EON"],
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
            ),
        )
        self._archive_current_report(existing_folder=folder)
        stored_names = list(ComparisonReport.objects.values_list("report_file", flat=True))

        response = self.client.post(
            f"/archivio-report/cartella/{folder.pk}/",
            {
                "action": "delete_archive_folder",
            },
        )

        self.assertEqual(response.status_code, 302)
        self.assertEqual(response["Location"], "/archivio-report/")
        self.assertFalse(CustomerArchiveFolder.objects.filter(pk=folder.pk).exists())
        self.assertEqual(ComparisonReport.objects.count(), 2)
        self.assertEqual(ComparisonReport.objects.filter(folder__isnull=True).count(), 2)
        for stored_name in stored_names:
            self.assertFalse(default_storage.exists(stored_name))

    @patch("confronti.views.helpers.subprocess.Popen")
    def test_archive_page_can_open_local_archive_folder(self, mock_popen):
        self.login()
        folder = self._create_archive_folder("Mario Rossi Dossier")
        self.client.post("/", valid_payload())
        self._archive_current_report(existing_folder=folder)

        response = self.client.post(f"/archivio-report/cartella/{folder.pk}/apri-cartella/")

        self.assertEqual(response.status_code, 302)
        mock_popen.assert_called_once()
        args = mock_popen.call_args[0][0]
        self.assertTrue(args)
        self.assertTrue(args[-1].endswith(folder.folder_name))

    def test_archive_page_can_replace_archived_report_file(self):
        self.login()
        folder = self._create_archive_folder("Mario Rossi Dossier")
        self.client.post("/", valid_payload())
        self._archive_current_report(existing_folder=folder)
        report = ComparisonReport.objects.get()
        old_name = report.report_file.name
        replacement_content = self._comparison_excel(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Milano 50")

        response = self.client.post(
            f"/archivio-report/cartella/{folder.pk}/",
            {
                "action": "replace_archive_report_file",
                "report_id": report.pk,
                f"replace-report-{report.pk}-report_file": SimpleUploadedFile(
                    "manuale-aggiornato.xlsx",
                    replacement_content,
                    content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                ),
            },
        )

        self.assertEqual(response.status_code, 302)
        report.refresh_from_db()
        self.assertEqual(report.original_filename, "manuale-aggiornato.xlsx")
        self.assertIn(folder.folder_name, report.report_file.name)
        self.assertIn("manuale-aggiornato", report.report_file.name)
        self.assertFalse(report.report_file.storage.exists(old_name))
        with report.report_file.open("rb") as saved_file:
            self.assertEqual(saved_file.read(2), b"PK")

    def test_registration_page_prefills_invite_code_from_query_string(self):
        response = self.client.get("/accounts/register/?invite_code=invito-1234")
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.context["form"]["invite_code"].value(), "INVITO1234")

    def test_invalid_form_renders_field_errors(self):
        self.login()
        response = self.client.post("/", valid_payload(tax_power_kw="0"))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Il confronto non è partito")
        self.assertContains(response, "Indica la potenza impegnata")
        self.assertNotContains(response, "Scarica Excel")

    def test_calculate_comparison_stores_session_and_renders_period(self):
        self.login()
        response = self.client.post("/", valid_payload())
        self.assertEqual(response.status_code, 200)
        html = response.content.decode()
        self.assertIn("Gennaio 2026 - Marzo 2026", html)
        self.assertIn("Cliente:</strong> Mario Rossi", html)
        self.assertIn("Codice POD/PDR:</strong> IT001E12345678", html)
        self.assertIn("Confronto eseguito:</strong>", html)
        self.assertIn("Tipo tariffa bolletta:</strong> Variabile", html)
        self.assertIn("Consumo annuo stimato:</strong> 1200 kWh/anno", html)
        self.assertIn("Scadenza offerta bolletta:</strong> 31/12/2026", html)
        self.assertIn("Logica tariffe:</strong> Ultime tariffe disponibili", html)
        self.assertNotIn("periodo bolletta NON rientra", html)
        self.assertIn("TRIMESTRALE", html)
        self.assertIn('data-download-excel', html)
        self.assertIn("Scarica Excel", html)
        self.assertIn("last_confronto", self.client.session)
        self.assertEqual(self.client.session["last_confronto"]["bill_start"], "2026-01-01")
        self.assertEqual(self.client.session["last_confronto"]["bill_end"], "2026-03-31")
        self.assertEqual(self.client.session["last_confronto"]["bill_offer_expiry"], "2026-12-31")
        self.assertEqual(self.client.session["last_confronto"]["tariff_selection_mode"], "LATEST")

    def test_calculate_keeps_multi_month_fixed_bill_fields_as_entered_in_form(self):
        self.login()
        response = self.client.post(
            "/",
            valid_payload(
                bill_start="2026-01",
                bill_end="2026-02",
                b_vendita_fissa="10",
                b_rete_fissa="4",
            ),
        )
        self.assertEqual(response.status_code, 200)
        form = response.context["form"]
        self.assertEqual(form["b_vendita_fissa"].value(), 10)
        self.assertEqual(form["b_rete_fissa"].value(), 4)

    def test_calculate_renders_tax_cap_summary_for_capped_offer(self):
        self.login()
        response = self.client.post(
            "/",
            valid_payload(
                commodity="GAS",
                bill_tariff_type="VARIABILE",
                tax_power_kw="0",
                tax_annual_consumption="1200",
                consumo="100",
                b_vendita_consumo="40",
                b_vendita_fissa="10",
                b_rete_consumi="8",
                b_rete_fissa="1",
                b_quota_potenza="0",
                b_sconti="0",
                b_ricalcoli="0",
                b_bonus_sociale="0",
                b_arrotondamenti="0",
                b_servizi_accessori="0",
                b_accise_iva="5",
            ),
        )
        self.assertEqual(response.status_code, 200)
        html = response.content.decode()
        self.assertIn("Incidenza fiscale bolletta:</strong> 8,47%", html)
        self.assertIn("Cap fiscale applicato:</strong> Si", html)
        self.assertIn("Incidenza teorica senza cap:</strong>", html)
        self.assertNotIn("Quota Potenza", [row["voce"] for row in response.context["rows"]])

    def test_calculate_can_compare_selected_eon_offer(self):
        self.login()
        response = self.client.post(
            "/",
            valid_payload(
                provider="EON",
                offer_var_choice="E.ON Flex Luce Casa",
                offer_fix_choice="E.ON Luce Tua",
            ),
        )
        self.assertEqual(response.status_code, 200)
        html = response.content.decode()
        self.assertIn("Fornitori confronto:</strong> E.ON", html)
        self.assertIn("E.ON Flex Luce Casa", html)
        self.assertIn("E.ON Luce Tua", html)
        self.assertIn("E.ON Variabile", html)
        self.assertEqual(self.client.session["last_confronto"]["provider"], "EON")

    def test_calculate_can_compare_illumia_and_eon_together(self):
        self.login()
        response = self.client.post(
            "/",
            valid_payload(
                providers=["ILLUMIA", "EON"],
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
            ),
        )
        self.assertEqual(response.status_code, 200)
        html = response.content.decode()
        self.assertIn("Fornitori confronto:</strong> Illumia + E.ON", html)
        self.assertIn("Illumia Variabile", html)
        self.assertIn("Illumia Fissa", html)
        self.assertIn("E.ON Variabile", html)
        self.assertIn("E.ON Fissa", html)
        self.assertEqual(response.context["prepared"]["columns"][0]["label"], "Bolletta")
        self.assertEqual(len(response.context["prepared"]["columns"]), 5)
        self.assertEqual(self.client.session["last_confronto"]["providers"], "ILLUMIA,EON")
        columns = response.context["prepared"]["columns"]
        self.assertEqual(columns[0]["offer_name"], "")
        self.assertEqual(columns[0]["penalty_label"], "")
        self.assertTrue(all(column["offer_name"] for column in columns[1:]))
        self.assertTrue(all(column["penalty_label"] == "Nessuna penale" for column in columns[1:]))
        self.assertIn("column-offer-name", html)
        self.assertIn("column-penalty", html)
        self.assertIn("Nessuna penale", html)
        self.assertIn(columns[1]["offer_name"], html)

    def test_calculate_can_compare_cve_with_annual_band(self):
        self.login()
        response = self.client.post("/", valid_payload(provider="CVE", providers=["CVE"], tax_annual_consumption="500"))
        self.assertEqual(response.status_code, 200)
        html = response.content.decode()
        self.assertIn("Fornitori confronto:</strong> CVE", html)
        self.assertIn("CVE Over 70:</strong> No", html)
        self.assertIn("CVE 1Casa Small Luce", html)
        self.assertIn("CVE Variabile", html)
        self.assertIn("CVE Fissa", html)
        self.assertEqual(self.client.session["last_confronto"]["providers"], "CVE")

    def test_customer_area_always_calculates_with_illumia_only(self):
        self.login()
        response = self.client.post(
            "/area-clienti/",
            valid_payload(
                email_cliente="mario@example.com",
                telefono_cliente="3331234567",
                pod_pdr="IT001E99999999",
                bill_offer_expiry="",
                providers=["CVE"],
                tariff_selection_mode="PERIOD",
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
                offer_var_choice_cve="CVE 1Casa Over 70 Luce",
                cve_over70="on",
            ),
        )
        self.assertEqual(response.status_code, 200)
        html = response.content.decode()
        self.assertIn("Fornitori confronto:</strong> Illumia", html)
        self.assertIn("Illumia Variabile", html)
        self.assertIn('value="mario@example.com"', html)
        self.assertIn('value="3331234567"', html)
        self.assertIn("Scadenza offerta bolletta:</strong> N.D.", html)
        self.assertIn("customer-optional-panel", html)
        self.assertNotIn("Build locale CAP-FISCALE 2026-06-06", html)
        self.assertNotIn("Incidenza fiscale bolletta:</strong>", html)
        self.assertNotIn("Cap fiscale applicato:</strong>", html)
        self.assertNotIn("Incidenza teorica senza cap:</strong>", html)
        self.assertNotIn("Codice POD/PDR", html)
        self.assertNotIn("Scelta offerta Illumia", html)
        self.assertNotIn("Offerta variabile Illumia", html)
        self.assertNotIn("Offerta fissa Illumia", html)
        self.assertNotIn("E.ON Variabile", html)
        self.assertNotIn("CVE Variabile", html)
        self.assertEqual(self.client.session["last_confronto_cliente_illumia"]["provider"], "ILLUMIA")
        self.assertEqual(self.client.session["last_confronto_cliente_illumia"]["providers"], ["ILLUMIA"])
        self.assertEqual(self.client.session["last_confronto_cliente_illumia"]["email_cliente"], "mario@example.com")
        self.assertEqual(self.client.session["last_confronto_cliente_illumia"]["telefono_cliente"], "3331234567")
        self.assertEqual(self.client.session["last_confronto_cliente_illumia"]["pod_pdr"], "")
        self.assertEqual(self.client.session["last_confronto_cliente_illumia"]["tariff_selection_mode"], "LATEST")
        report = ComparisonReport.objects.get()
        self.assertEqual(self.client.session["last_archived_report_id_cliente_illumia"], report.pk)
        self.assertEqual(report.created_by, self.staff_user)
        self.assertEqual(report.providers_label, "Illumia")
        self.assertIsNone(report.folder)
        self.assertEqual(CustomerArchiveFolder.objects.count(), 0)
        self.assertEqual(report.comparison_data["customer_email"], "mario@example.com")
        self.assertEqual(report.comparison_data["customer_phone"], "3331234567")

    def test_customer_page_hides_technical_fields_inside_optional_panel(self):
        self.login()
        response = self.client.get("/area-clienti/")
        html = response.content.decode()
        self.assertIn("Servizi extra", html)
        self.assertIn("Accise e IVA totali", html)
        self.assertIn("Quota potenza (solo luce)", html)
        self.assertIn("<details class=\"customer-optional-panel\"", html)
        self.assertNotIn("<details class=\"customer-optional-panel\" open", html)
    def test_change_bill_resets_bill_values_and_download_session(self):
        self.login()
        self.client.post("/", valid_payload())
        self.assertIn("last_confronto", self.client.session)
        session = self.client.session
        session["last_uploaded_bill_name"] = "bolletta.pdf"
        session.save()
        response = self.client.post(
            "/",
            valid_payload(action="reset_bill", b_vendita_consumo="999", tax_annual_consumption="9999"),
        )
        html = response.content.decode()
        self.assertEqual(response.status_code, 200)
        self.assertNotIn("last_confronto", self.client.session)
        self.assertNotIn("Scarica Excel", html)
        self.assertIn("Mario Rossi", html)
        self.assertNotIn("999", html)
        self.assertEqual(response.context["form"].initial["tax_annual_consumption"], "")
        self.assertNotIn("last_uploaded_bill_name", self.client.session)
        self.assertEqual(response.context["uploaded_bill_name"], "")

    @patch("confronti.views.comparison.parse_uploaded_bill")
    def test_pdf_upload_prefills_recognized_bill_values(self, mock_parse_uploaded_bill):
        mock_parse_uploaded_bill.return_value = ParsedBill(
            values={
                "nome_cliente": "Federico Boetto",
                "indirizzo_fornitura": "Via Roma 10",
                "pod_pdr": "00881906523889",
                "commodity": "GAS",
                "consumo": 83,
                "tax_annual_consumption": 83,
                "b_vendita_consumo": 37.81,
            },
            warnings=["Data fine offerta bolletta non riconosciuta: compilala manualmente."],
        )
        self.login()
        response = self.client.post(
            "/",
            {
                "action": "extract_bill",
                "bill_pdf": SimpleUploadedFile("bolletta.pdf", b"%PDF-test", content_type="application/pdf"),
            },
        )
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Ho riportato nella dashboard 7 valori riconosciuti")
        self.assertContains(response, "Federico Boetto")
        self.assertContains(response, "Via Roma 10")
        self.assertContains(response, "00881906523889")
        self.assertContains(response, "Data fine offerta bolletta non riconosciuta")
        self.assertContains(response, "File caricato: bolletta.pdf")
        self.assertEqual(response.context["uploaded_bill_name"], "bolletta.pdf")
        self.assertEqual(self.client.session["last_uploaded_bill_name"], "bolletta.pdf")

    def test_download_requires_a_previous_comparison(self):
        self.login()
        response = self.client.get("/scarica-excel/")
        self.assertEqual(response.status_code, 400)

    def test_customer_download_requires_a_previous_comparison(self):
        self.login()
        response = self.client.get("/area-clienti/scarica-excel/")
        self.assertEqual(response.status_code, 400)

    def test_excel_download_contains_expected_labels_values_and_formulas(self):
        self.login()
        self.client.post("/", valid_payload(b_servizi_accessori="5", servizi_accessori_iva="10%"))
        response = self.client.get("/scarica-excel/")
        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            response["Content-Type"],
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        self.assertIn("confronto_illumia_Mario_Rossi_EE.xlsx", response["Content-Disposition"])
        self.assertEqual(response.content[:2], b"PK")

        wb = load_workbook(BytesIO(response.content), data_only=False)
        ws = wb["Confronto"]
        self.assertEqual(ws["A1"].value, "Mario Rossi")
        self.assertEqual(ws["F3"].value, "Scadenza offerta bolletta: 31/12/2026")
        self.assertTrue(ws["F3"].font.bold)
        self.assertEqual(ws["F3"].font.color.rgb[-6:], "B3261E")
        self.assertNotIn("scadenza", ws["F2"].value.lower())
        self.assertEqual(ws["F6"].value, "Tipo tariffa bolletta: Variabile")
        self.assertTrue(str(ws["F7"].value).startswith("Confronto eseguito: "))
        self.assertEqual(ws["F8"].value, "IVA servizi accessori: 10%")
        self.assertEqual(ws["F9"].value, "Consumo annuo stimato: 1200 kWh/anno")
        self.assertTrue(str(ws["F10"].value).startswith("Parametri Accise/IVA: "))
        self.assertEqual(ws["F11"].value, "Logica tariffe: Ultime tariffe disponibili")
        self.assertEqual(ws["F12"].value, "Indirizzo fornitura: Via Roma 10, Chioggia VE")
        self.assertEqual(ws["F13"].value, "Codice POD/PDR: IT001E12345678")
        self.assertEqual(ws["F14"].value, "Fornitura: Luce")
        self.assertEqual(ws["F15"].value, "Periodo bolletta: Gennaio 2026 - Marzo 2026")
        self.assertEqual(ws["A13"].value, "Bonus Sociale")
        self.assertEqual(ws["A14"].value, "Arrotondamenti")
        self.assertEqual(ws["A15"].value, "Servizi accessori (IVA 10%)")
        self.assertEqual(ws["A16"].value, "Accise")
        self.assertEqual(ws["A17"].value, "Addizionale regionale")
        self.assertEqual(ws["A18"].value, "IVA")
        self.assertEqual(ws["A19"].value, "Accise e Iva")
        self.assertEqual(ws["A20"].value, "Totale")
        self.assertEqual(ws["B13"].value, -21.6)
        self.assertEqual(ws["C13"].value, -21.6)
        self.assertEqual(ws["D13"].value, -21.6)
        self.assertEqual(ws["B15"].value, 5)
        self.assertEqual(ws["B16"].value, "N.D.")
        self.assertEqual(ws["B17"].value, "N.D.")
        self.assertEqual(ws["B18"].value, "N.D.")
        self.assertEqual(ws["C19"].value, ws["C16"].value + ws["C17"].value + ws["C18"].value)
        self.assertEqual(ws["C15"].value, 0)
        self.assertEqual(ws["D15"].value, 0)
        self.assertAlmostEqual(ws["B6"].value, 3.7, places=4)
        self.assertAlmostEqual(ws["B9"].value, 0.3967, places=4)
        self.assertIsInstance(ws["C16"].value, (int, float))
        self.assertIsInstance(ws["D16"].value, (int, float))
        self.assertEqual(ws["B19"].value, 12.12)
        self.assertEqual(ws["B20"].value, "=SUM(B4:B15)+B19")
        self.assertEqual(ws["C1"].number_format, "#,##0.00")
        self.assertEqual(ws["B11"].number_format, "#,##0.00")
        self.assertEqual(ws["B20"].number_format, "#,##0.00")
        self.assertEqual(ws["D20"].number_format, "#,##0.00")

    def test_gas_excel_download_removes_luce_only_rows(self):
        self.login()
        self.client.post(
            "/",
            valid_payload(
                commodity="GAS",
                tax_power_kw="0",
                b_quota_potenza="0",
                tax_annual_consumption="1200",
                consumo="100",
            ),
        )
        response = self.client.get("/scarica-excel/")
        self.assertEqual(response.status_code, 200)
        self.assertIn("confronto_illumia_Mario_Rossi_GAS.xlsx", response["Content-Disposition"])

        wb = load_workbook(BytesIO(response.content), data_only=False)
        ws = wb["Confronto"]
        labels = [ws[f"A{row}"].value for row in range(1, ws.max_row + 1)]
        self.assertNotIn("Vendita Fissa Luce", labels)
        self.assertNotIn("Quota Potenza", labels)
        self.assertIn("Vendita Fissa Gas", labels)
        self.assertEqual(ws["F14"].value, "Fornitura: Gas")


    def _comparison_excel(self, **payload_overrides):
        form = ConfrontoForm(data=valid_payload(**payload_overrides))
        self.assertTrue(form.is_valid(), form.errors)
        data = form.service_data()
        prepared = services.prepare_comparison(data)
        return services.build_excel_bytes(data, prepared)

    def _create_archive_folder(self, customer_name="Mario Rossi", customer_email="", customer_phone="", notes=""):
        return CustomerArchiveFolder.objects.create(
            customer_name=customer_name,
            customer_email=customer_email,
            customer_phone=customer_phone,
            notes=notes,
            created_by=self.staff_user,
        )

    def _archive_current_report(self, existing_folder=None, new_folder_name=""):
        payload = {}
        if existing_folder is not None:
            payload["existing_folder"] = str(existing_folder.pk)
        if new_folder_name:
            payload["new_folder_name"] = new_folder_name
        return self.client.post("/archivio-report/salva/", payload)

    def test_internal_report_summary_uploads_multiple_comparison_excels(self):
        self.login()
        first = self._comparison_excel(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Roma 10")
        second = self._comparison_excel(
            nome_cliente="Luigi Bianchi",
            indirizzo_fornitura="Viale Milano 20",
            providers=["ILLUMIA", "EON"],
            offer_var_choice_eon="E.ON Flex Luce Casa",
            offer_fix_choice_eon="E.ON Luce Tua",
        )
        response = self.client.post(
            "/?panel=sunto-report",
            {
                "action": "build_report_summary",
                "report_files": [
                    SimpleUploadedFile("rossi.xlsx", first, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                    SimpleUploadedFile("bianchi.xlsx", second, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                ],
            },
        )
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Sunto report confronti")
        self.assertContains(response, "Sunto creato per 2 report")
        self.assertContains(response, "Via Roma 10")
        self.assertContains(response, "Viale Milano 20")
        self.assertContains(response, "Bolletta - Vendita Consumo")
        self.assertContains(response, "E.ON Fissa - Totale")
        summary = self.client.session["last_report_summary"]
        self.assertEqual(summary["count"], 2)
        self.assertIn("Indirizzo fornitura", summary["columns"])
        self.assertIn("Bolletta - Totale", summary["columns"])

    def test_report_summary_download_contains_rows(self):
        self.login()
        content = self._comparison_excel(nome_cliente="Mario Rossi", indirizzo_fornitura="Via Roma 10")
        self.client.post(
            "/?panel=sunto-report",
            {
                "action": "build_report_summary",
                "report_files": [
                    SimpleUploadedFile("rossi.xlsx", content, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                ],
            },
        )
        response = self.client.get("/scarica-sunto-report/")
        self.assertEqual(response.status_code, 200)
        self.assertIn("sunto_report_confronti.xlsx", response["Content-Disposition"])
        wb = load_workbook(BytesIO(response.content), data_only=False)
        ws = wb["Sunto Report"]
        headers = [cell.value for cell in ws[1]]
        self.assertIn("Indirizzo fornitura", headers)
        self.assertIn("Bolletta - Totale", headers)
        address_col = headers.index("Indirizzo fornitura") + 1
        detail_col = headers.index("Bolletta - Vendita Consumo") + 1
        total_col = headers.index("Bolletta - Totale") + 1
        consumption_col = headers.index("Consumo") + 1
        self.assertEqual(ws.cell(row=2, column=address_col).value, "Via Roma 10")
        self.assertTrue(ws.column_dimensions[get_column_letter(detail_col)].hidden)
        self.assertFalse(ws.column_dimensions[get_column_letter(total_col)].hidden)
        self.assertEqual(ws.cell(row=2, column=consumption_col).number_format, "#,##0.00")
        self.assertEqual(ws.cell(row=2, column=total_col).number_format, "#,##0.00")
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    self.assertEqual(cell.number_format, "#,##0.00")

    def test_report_summary_download_requires_previous_summary(self):
        self.login()
        response = self.client.get("/scarica-sunto-report/")
        self.assertEqual(response.status_code, 400)

    def test_excel_download_contains_both_provider_columns(self):
        self.login()
        self.client.post(
            "/",
            valid_payload(
                providers=["ILLUMIA", "EON"],
                offer_var_choice_eon="E.ON Flex Luce Casa",
                offer_fix_choice_eon="E.ON Luce Tua",
            ),
        )
        response = self.client.get("/scarica-excel/")
        self.assertEqual(response.status_code, 200)
        self.assertIn("confronto_illumia_eon_Mario_Rossi_EE.xlsx", response["Content-Disposition"])

        wb = load_workbook(BytesIO(response.content), data_only=False)
        ws = wb["Confronto"]
        self.assertEqual(ws["B3"].value, "Bolletta")
        self.assertEqual(ws["C3"].value, "Illumia Variabile")
        self.assertEqual(ws["D3"].value, "Illumia Fissa")
        self.assertEqual(ws["E3"].value, "E.ON Variabile")
        self.assertEqual(ws["F3"].value, "E.ON Fissa")
        self.assertEqual(ws["A2"].value, "Tariffa considerata")
        for col, name in (
            ("C", "A MODO TUO LUCE"),
            ("D", "ENERGIA SENZA PENSIERI 12"),
            ("E", "E.ON Flex Luce Casa"),
            ("F", "E.ON Luce Casa Per 24"),
        ):
            self.assertIn(name, ws[f"{col}2"].value)
            self.assertIn("Nessuna penale", ws[f"{col}2"].value)
        self.assertIn("Dettaglio", wb.sheetnames)
        self.assertIn("A MODO TUO", wb["Dettaglio"]["C3"].value)
        self.assertIn("Nessuna penale", wb["Dettaglio"]["C3"].value)
        self.assertEqual(ws["H1"].value, "Fornitori confronto: Illumia + E.ON")
        self.assertIn("Illumia:", ws["H2"].value)
        self.assertIn("E.ON:", ws["H2"].value)
        self.assertEqual(ws["F20"].value, "=SUM(F4:F15)+F19")

    @patch("confronti.services.comparison.load_tariffe_file_for_segment_with_effective_segment", return_value=(None, "RESIDENZIALE"))
    def test_missing_illumia_offer_keeps_bill_and_marks_offers_nd(self, _mock_load_file):
        self.login()
        response = self.client.post("/", valid_payload())
        rows = response.context["rows"]
        self.assertTrue(all(row["cells"][1] == "N.D." for row in rows))
        self.assertTrue(all(row["cells"][2] == "N.D." for row in rows))
        self.assertNotEqual(next(row for row in rows if row["voce"] == "Totale")["cells"][0], "N.D.")
        self.assertNotEqual(next(row for row in rows if row["voce"] == "Accise e Iva")["cells"][0], "N.D.")

    def test_penalty_status_is_shown_under_tariff_name(self):
        self.login()
        response = self.client.post(
            "/",
            valid_payload(
                **november_period_payload(offer_fix_choice_illumia="FUTURO SICURO PREMIUM 48")
            ),
        )
        self.assertEqual(response.status_code, 200)
        html = response.content.decode()
        self.assertIn("column-penalty has-penalty", html)
        self.assertIn("⚠ Penale recesso", html)
        self.assertIn("column-penalty no-penalty", html)
        self.assertIn("Nessuna penale", html)
        columns = response.context["prepared"]["columns"]
        fixed = next(column for column in columns if column["label"] == "Illumia Fissa")
        self.assertTrue(fixed["has_penalty"])
        self.assertIn("400 €", fixed["penalty_title"])

    def test_extra_service_warning_is_shown_in_result_page(self):
        self.login()
        response = self.client.post(
            "/",
            valid_payload(
                commodity="GAS",
                tax_power_kw="0",
                b_quota_potenza="0",
                tax_annual_consumption="362.16",
                consumo="91.3",
                b_bonus_sociale="0",
                offer_fix_choice_illumia="CALDAIA A MODO TUO FIX GAS 36",
            ),
        )
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Servizi extra obbligatori non presenti in bolletta")
        self.assertContains(response, "Contributo Caldaia")


class BillContractInfoTests(SimpleTestCase):
    def test_calc_espone_tipo_prezzo_scadenza_e_penale(self):
        calc = services.prepare_comparison(
            service_data(
                bill_tariff_type="FISSA",
                bill_offer_expiry="2026-12-31",
                bill_early_termination_penalty="300",
                bill_early_termination_note="300 € primo anno",
            )
        )["calc"]
        self.assertTrue(calc["bill_tariff_type_is_fixed"])
        self.assertEqual(calc["bill_tariff_type_label"], "Fissa")
        self.assertEqual(calc["bill_offer_expiry_label"], "31/12/2026")
        self.assertEqual(calc["bill_early_termination_penalty_label"], "€ 300,00")
        self.assertEqual(calc["bill_early_termination_note"], "300 € primo anno")
        self.assertTrue(calc["bill_early_termination_has_penalty"])

    def test_nessuna_penale_se_non_inserita(self):
        calc = services.prepare_comparison(service_data())["calc"]
        self.assertEqual(calc["bill_early_termination_penalty_label"], "Nessuna penale indicata")
        self.assertFalse(calc["bill_early_termination_has_penalty"])

    def test_segnala_discordanza_tra_bolletta_e_modulo(self):
        data = service_data(
            bill_tariff_type="FISSA",
            bill_tariff_type_detected="VARIABILE",
        )
        calc = services.prepare_comparison(data)["calc"]
        self.assertTrue(calc["bill_tariff_type_mismatch"])
        self.assertIn("La bolletta indica «variabile»", calc["bill_tariff_type_mismatch_message"])
        self.assertEqual(calc["bill_tariff_type_label"], "Fissa")
        wb = load_workbook(BytesIO(services.build_excel_bytes(data, services.prepare_comparison(data))), data_only=False)
        self.assertIn("Verifica tipo prezzo", str(wb["Confronto"]["F21"].value))

    def test_nessuna_discordanza_se_valori_coincidono(self):
        calc = services.prepare_comparison(
            service_data(bill_tariff_type="VARIABILE", bill_tariff_type_detected="VARIABILE")
        )["calc"]
        self.assertFalse(calc["bill_tariff_type_mismatch"])

    def test_parser_conserva_tipo_rilevato(self):
        parsed = parse_bill_text(
            "ENERGIA ELETTRICA. Mario Rossi. Via Roma 1. "
            "Tipologia di offerta: A prezzo variabile. "
            "Periodo: 01/11/2026 - 30/11/2026. Consumo totale fatturato: 100 kWh."
        )
        self.assertEqual(parsed.values["bill_tariff_type"], "VARIABILE")
        self.assertEqual(parsed.values["bill_tariff_type_detected"], "VARIABILE")

    def test_excel_esporta_penale_e_dettagli(self):
        data = service_data(
            bill_early_termination_penalty="300",
            bill_early_termination_note="300 € primo anno",
        )
        prepared = services.prepare_comparison(data)
        wb = load_workbook(BytesIO(services.build_excel_bytes(data, prepared)), data_only=False)
        ws = wb["Confronto"]
        self.assertEqual(ws["F17"].value, "Penale recesso anticipato: € 300,00")
        self.assertEqual(ws["F18"].value, "Dettagli penale: 300 € primo anno")

    def test_parser_legge_clausola_penale(self):
        parsed = parse_bill_text(
            "ENERGIA ELETTRICA. Periodo: 01/11/2026 - 30/11/2026. "
            "In caso di recesso anticipato e prevista una penale di 300,00 € per il primo anno. "
            "Consumo totale fatturato: 100 kWh."
        )
        self.assertIn("penale di 300,00 €", parsed.values["bill_early_termination_note"])

    def test_parser_legge_data_inizio_offerta(self):
        parsed = parse_bill_text(
            "ENERGIA ELETTRICA. Data attivazione fornitura: 15/06/2025. "
            "Periodo: 01/11/2026 - 30/11/2026. Consumo totale fatturato: 100 kWh."
        )
        self.assertEqual(parsed.values["bill_offer_start"], date(2025, 6, 15))


class OfferPenaltyTests(SimpleTestCase):
    def test_offerta_fissa_illumia_48_segnala_penale(self):
        calc = services.prepare_comparison(
            service_data(**november_period_payload(offer_fix_choice_illumia="FUTURO SICURO PREMIUM 48"))
        )["calc"]
        self.assertEqual(len(calc["offer_penalties"]), 1)
        self.assertIn("400 € 1° anno", calc["offer_penalties"][0]["text"])
        self.assertEqual(calc["offer_penalties"][0]["offer_type"], "Fissa")

    def test_offerta_senza_clausola_non_segnala_penali(self):
        calc = services.prepare_comparison(
            service_data(offer_fix_choice_illumia="ENERGIA SENZA PENSIERI 12")
        )["calc"]
        self.assertEqual(calc["offer_penalties"], [])

    def test_penale_offerta_entra_in_excel_e_sunto(self):
        data = service_data(**november_period_payload(offer_fix_choice_illumia="FUTURO SICURO PREMIUM 48"))
        prepared = services.prepare_comparison(data)
        content = services.build_excel_bytes(data, prepared)
        wb = load_workbook(BytesIO(content), data_only=False)
        self.assertIn("[PENALE RECESSO]", wb["Confronto"]["F2"].value)
        self.assertIn("Penali offerte confrontate", wb["Confronto"]["F22"].value)
        summary = services.build_reports_summary(
            [SimpleUploadedFile("x.xlsx", content, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")]
        )
        self.assertIn("Penali offerte confrontate", summary["columns"])
        self.assertIn("400 €", summary["rows"][0]["Penali offerte confrontate"])

    def test_penale_offerta_microbusiness_eon(self):
        calc = services.prepare_comparison(
            service_data(
                segmento="MICROBUSINESS",
                provider="EON",
                providers=["EON"],
                offer_fix_choice_eon="E.ON EnergiaChiara - ECO",
            )
        )["calc"]
        self.assertTrue(any("1.100 €" in p["text"] for p in calc["offer_penalties"]))


class EarlyTerminationEstimateTests(SimpleTestCase):
    OGGI = date(2026, 11, 27)
    CLAUSOLA = "300 € 1° anno, 200 € 2° anno, 100 € 3° anno"

    def _stima(self, start, note="", esplicito=None):
        return services.estimate_early_termination_penalty(start, note, esplicito, self.OGGI)

    def test_secondo_anno_di_fornitura(self):
        result = self._stima(date(2025, 6, 15), self.CLAUSOLA)
        self.assertEqual(result["source"], "computed")
        self.assertEqual(result["amount"], 200.0)
        self.assertEqual(result["year_index"], 2)
        self.assertIn("27/11/2026", result["message"])

    def test_primo_anno_e_anniversario(self):
        self.assertEqual(self._stima(date(2026, 6, 15), self.CLAUSOLA)["amount"], 300.0)
        # Il 26/11/2025 l'anniversario e' gia' passato: siamo nel 2° anno;
        # il 28/11/2025 non ancora: siamo ancora nel 1° anno.
        self.assertEqual(self._stima(date(2025, 11, 26), self.CLAUSOLA)["amount"], 200.0)
        self.assertEqual(self._stima(date(2025, 11, 28), self.CLAUSOLA)["amount"], 300.0)
        self.assertEqual(self._stima(date(2024, 6, 15), self.CLAUSOLA)["amount"], 100.0)

    def test_clausola_con_parole_e_ordine_inverso(self):
        self.assertEqual(
            self._stima(date(2025, 9, 1), "300 € nel primo anno, 200 € nel secondo anno")["amount"], 200.0
        )
        self.assertEqual(
            self._stima(date(2025, 9, 1), "1° anno: 300 €, 2° anno: 200 €")["amount"], 200.0
        )

    def test_importo_manuale_ha_priorita(self):
        result = self._stima(date(2025, 6, 15), self.CLAUSOLA, 175.0)
        self.assertEqual(result["source"], "manual")
        self.assertEqual(result["amount"], 175.0)

    def test_casi_da_confermare(self):
        for start, note in [
            (None, self.CLAUSOLA),
            (date(2025, 6, 15), ""),
            (date(2022, 1, 1), self.CLAUSOLA),
            (date(2025, 6, 15), "Nessuna penale di recesso anticipato"),
        ]:
            self.assertEqual(self._stima(start, note)["source"], "needs_confirmation")

    def test_calcolo_entra_nel_confronto_e_nellexport(self):
        data = service_data(
            bill_offer_start="2025-06-15",
            bill_early_termination_note=self.CLAUSOLA,
        )
        with patch("confronti.services.utils.timezone.localdate", return_value=self.OGGI):
            prepared = services.prepare_comparison(data)
            calc = prepared["calc"]
            self.assertEqual(calc["bill_early_termination_penalty_label"], "€ 200,00")
            self.assertEqual(calc["bill_early_termination_estimate_year"], 2)
            self.assertFalse(calc["bill_early_termination_needs_confirmation"])
            wb = load_workbook(BytesIO(services.build_excel_bytes(data, prepared)), data_only=False)
        self.assertEqual(wb["Confronto"]["F17"].value, "Penale recesso anticipato: € 200,00")
        self.assertEqual(wb["Confronto"]["F19"].value, "Data inizio offerta: 15/06/2025")


class BillTaxDetailTests(SimpleTestCase):
    """Ripartizione reale accise / addizionale regionale / IVA dal PDF."""

    GAS_BILL = """
        GAS NATURALE
        MERCATO LIBERO
        PERINI ILARIA
        VIA CA' PASQUA 94
        Periodo oggetto di fatturazione: 1 luglio 2026 - 31 ottobre 2026
        Consumo totale fatturato: 91,30 Smc
        Consumo annuo: 362,16 Smc
        Scadenza condizioni economiche: 31/10/2027
        SCONTRINO DELL'ENERGIA
        Codice PDR: 20030006432662
        QUOTA PER CONSUMI
        91,30 Smc 1,272500 €/Smc 116,19
        di cui spesa per vendita gas naturale 0,984300 €/Smc 89,87
        di cui spesa per la rete e gli oneri generali di sistema 0,288200 €/Smc 26,32
        QUOTA FISSA
        4 mesi 12,970000 €/mese 51,88
        di cui spesa per vendita gas naturale 9,000000 €/mese 36,00
        di cui spesa per la rete e gli oneri generali di sistema 3,970000 €/mese 15,88
        Accise e IVA 42,94
        Imposte
        Dettaglio imposte
        Addizionale regionale 91,300 2,12
        Accisa 91,300 15,98
        Totale Imposte 91,300 18,10
        Riepilogo IVA
        IVA 10% 134,29 13,43
        IVA 22% 51,88 11,41
        Totale IVA 24,84
        """

    EE_BILL = """
        ENERGIA ELETTRICA
        MERCATO LIBERO
        EVELIN VOLTOLINA
        VIA ROMA 1
        Periodo oggetto di fatturazione: 1 settembre 2026 - 31 ottobre 2026
        Consumo totale fatturato: 635,752 kWh
        Consumo annuo: 3800 kWh
        Scadenza condizioni economiche: 31/12/2026
        SCONTRINO DELL'ENERGIA
        Codice POD IT001E12345678
        QUOTA PER CONSUMI
        635,752 kWh 0,300000 €/kWh 190,73
        QUOTA FISSA
        2 mesi 4,000000 €/mese 8,00
        Accise e IVA 33,29
        Imposte
        Totale Imposte 12,03
        Riepilogo IVA
        10% - IVA 10% su imponibile 212,59 € 21,26
        Totale IVA 21,26
        Totale Imposte e IVA 33,29
        """

    def gas_data(self, **overrides):
        payload = dict(
            commodity="GAS",
            segmento="RESIDENZIALE",
            tax_power_kw="0",
            tax_annual_consumption="362.16",
            consumo="91.30",
            b_vendita_consumo="89.87",
            b_rete_consumi="26.32",
            b_vendita_fissa="36.00",
            b_rete_fissa="15.88",
            b_quota_potenza="0",
            b_arrotondamenti="-0.01",
            b_bonus_sociale="0",
            b_accise_iva="42.94",
            b_accise="15.98",
            b_addizionale_regionale="2.12",
            b_iva="24.84",
            bill_start="2026-07",
            bill_end="2026-10",
        )
        payload.update(overrides)
        return service_data(**payload)

    def test_parser_gas_reads_three_tax_components(self):
        values = parse_bill_text(self.GAS_BILL).values
        self.assertEqual(values["b_accise"], 15.98)
        self.assertEqual(values["b_addizionale_regionale"], 2.12)
        self.assertEqual(values["b_iva"], 24.84)
        self.assertEqual(values["b_accise_iva"], 42.94)

    def test_parser_ee_uses_zero_regional_additional(self):
        values = parse_bill_text(self.EE_BILL).values
        self.assertEqual(values["b_accise"], 12.03)
        self.assertEqual(values["b_addizionale_regionale"], 0.0)
        self.assertEqual(values["b_iva"], 21.26)
        self.assertEqual(values["b_accise_iva"], 33.29)

    def test_bill_tax_detail_rejects_missing_or_inconsistent_values(self):
        self.assertIsNone(services.bill_tax_detail_from_data({"b_accise_iva": 42.94}))
        self.assertIsNone(
            services.bill_tax_detail_from_data(
                {"b_accise_iva": 42.94, "b_accise": 1.0, "b_addizionale_regionale": 1.0, "b_iva": 1.0}
            )
        )
        detail = services.bill_tax_detail_from_data(
            {"b_accise_iva": 42.94, "b_accise": "15,98", "b_addizionale_regionale": "2,12", "b_iva": "24,84"}
        )
        self.assertEqual(detail["accise"], 15.98)

    def test_real_taxes_are_identical_on_offers_and_vat_is_recalculated(self):
        data = self.gas_data()
        calc = {
            "billing_months": 4,
            "provider_results": [
                {
                    "provider": "EON",
                    "provider_label": "E.ON",
                    "offer_var": "E.ON Flex Gas",
                    "offer_fix": "E.ON Gas Protetta Per 24",
                    "v_cons": 88.19,
                    "v_fix": 40.0,
                    "v_extra": 0.0,
                    "f_cons": 66.83,
                    "f_fix": 48.0,
                    "f_extra": 0.0,
                    "sconto_var": -10.0,
                    "sconto_fix": 0.0,
                }
            ],
        }
        values = services.build_comparison_values(data, calc)
        self.assertTrue(values["tax_detail_used"])
        bolletta = values["bolletta"]
        self.assertEqual(bolletta["accise"], 15.98)
        self.assertEqual(bolletta["addizionale_regionale"], 2.12)
        self.assertEqual(bolletta["iva"], 24.84)
        self.assertEqual(bolletta["accise_iva"], 42.94)
        self.assertAlmostEqual(services.comparison_total(bolletta, "GAS"), 211.0, places=2)
        self.assertGreater(len(values["offer_columns"]), 0)
        for column in values["offer_columns"]:
            vals = column["vals"]
            self.assertEqual(vals["accise"], 15.98)
            self.assertEqual(vals["addizionale_regionale"], 2.12)
            self.assertFalse(column["tax_cap_applied"])
            self.assertAlmostEqual(vals["accise_iva"], 15.98 + 2.12 + vals["iva"], places=6)
        self.assertNotEqual(values["offer_columns"][0]["vals"]["iva"], 24.84)

    def test_fallback_without_detail_keeps_estimated_taxes(self):
        data = self.gas_data(b_accise="", b_addizionale_regionale="", b_iva="")
        values = services.build_comparison_values(data, {"billing_months": 4})
        self.assertFalse(values["tax_detail_used"])
        self.assertIsNone(values["bolletta"]["accise"])
        self.assertIsNone(values["bolletta"]["addizionale_regionale"])
        self.assertIsNone(values["bolletta"]["iva"])

    def test_table_shows_separate_tax_rows_and_unit_details(self):
        values = services.build_comparison_values(self.gas_data(), {"billing_months": 4})
        rows = services.build_comparison_table_rows(values)
        labels = [row["voce"] for row in rows]
        for label in ("Accise", "Addizionale regionale", "IVA", "Accise e Iva", "Totale"):
            self.assertIn(label, labels)
        vendita = next(row for row in rows if row["voce"] == "Vendita Consumo")
        self.assertIn("Smc ×", vendita["details"][0])
        self.assertIn("€/Smc", vendita["details"][0])
        self.assertEqual(vendita["cells_with_details"][0][0], vendita["cells"][0])

    def test_excel_has_detail_sheet_and_real_tax_metadata(self):
        data = self.gas_data()
        prepared = services.prepare_comparison(data)
        wb = load_workbook(BytesIO(services.build_excel_bytes(data, prepared)), data_only=False)
        self.assertIn("Dettaglio", wb.sheetnames)
        ws = wb["Confronto"]
        labels = [ws.cell(row=r, column=1).value for r in range(1, ws.max_row + 1)]
        self.assertIn("Addizionale regionale", labels)
        self.assertIn("Accise", labels)
        metadata = " ".join(str(cell.value) for row in ws.iter_rows() for cell in row if cell.value)
        self.assertIn("valori REALI", metadata)
        self.assertIn("Addizionale regionale € 2,12", metadata)
        self.assertIn("91,30 Smc ×", str(wb["Dettaglio"]["B4"].value))

    def test_comparison_columns_carry_selected_tariff_names(self):
        data = self.gas_data()
        prepared = services.prepare_comparison(data)
        columns = prepared["columns"]
        self.assertEqual(columns[0]["label"], "Bolletta")
        self.assertEqual(columns[0]["offer_name"], "")
        self.assertEqual(columns[0]["penalty_label"], "")
        self.assertEqual(columns[1]["label"], "Illumia Variabile")
        self.assertEqual(columns[1]["offer_name"], "A MODO TUO GAS")
        self.assertEqual(columns[1]["penalty_label"], "Nessuna penale")
        self.assertEqual(columns[2]["label"], "Illumia Fissa")
        self.assertEqual(columns[2]["offer_name"], "A MODO TUO FIX GAS 36")
        self.assertEqual(columns[2]["penalty_label"], "Nessuna penale")
        wb = load_workbook(BytesIO(services.build_excel_bytes(data, prepared)), data_only=False)
        ws = wb["Confronto"]
        self.assertEqual(ws["A2"].value, "Tariffa considerata")
        self.assertIn("A MODO TUO GAS", ws["C2"].value)
        self.assertIn("Nessuna penale", ws["C2"].value)
        self.assertIn("A MODO TUO FIX GAS 36", ws["D2"].value)
        self.assertIn("Nessuna penale", ws["D2"].value)
        self.assertIn("A MODO TUO GAS", wb["Dettaglio"]["C3"].value)
        self.assertIn("Nessuna penale", wb["Dettaglio"]["C3"].value)

    def test_session_roundtrip_keeps_optional_tax_values(self):
        form = ConfrontoForm(valid_payload(**self.gas_data()))
        self.assertTrue(form.is_valid(), form.errors.as_json())
        session = form.session_data()
        restored = session_to_service_data(session)
        self.assertEqual(restored["b_accise"], 15.98)
        self.assertEqual(restored["b_addizionale_regionale"], 2.12)
        self.assertEqual(restored["b_iva"], 24.84)


class ExtraServiceSelectionTests(SimpleTestCase):
    """La selezione automatica non deve premiare le offerte con servizi extra."""

    NOVEMBER_GAS = "tariffe/2026-11/residenziale/tariffe_illumia_template.xlsx"

    def gas_rows(self):
        rows = services.load_tariffe_from_path(services.BASE_DIR / self.NOVEMBER_GAS)
        return services.filter_rows_by_context(rows, "ILLUMIA", "RESIDENZIALE")

    def gas_data(self, **overrides):
        payload = dict(
            commodity="GAS",
            tax_power_kw="0",
            b_quota_potenza="0",
            tax_annual_consumption="362.16",
            consumo="91.30",
            b_bonus_sociale="0",
        )
        payload.update(overrides)
        return service_data(**payload)

    def test_automatic_selection_skips_offer_with_mandatory_extra(self):
        self.assertEqual(
            services.select_offer_name(self.gas_rows(), "GAS", "FISSA", "RESIDENZIALE", ""),
            "A MODO TUO FIX GAS 36",
        )

    def test_explicit_choice_still_selects_caldaia_offer(self):
        self.assertEqual(
            services.select_offer_name(
                self.gas_rows(), "GAS", "FISSA", "RESIDENZIALE", "CALDAIA A MODO TUO FIX GAS 36"
            ),
            "CALDAIA A MODO TUO FIX GAS 36",
        )

    def test_caldaia_offer_remains_available_in_menu(self):
        self.assertIn("CALDAIA A MODO TUO FIX GAS 36", services.offer_names(self.gas_rows(), "GAS", "FISSA"))

    def test_automatic_comparison_has_no_extra_service_warning(self):
        prepared = services.prepare_comparison(self.gas_data())
        self.assertEqual(prepared["calc"]["extra_service_warnings"], [])
        column = next(
            c for c in prepared["values"]["offer_columns"]
            if c["provider"] == "ILLUMIA" and c["offer_type"] == "FISSA"
        )
        self.assertEqual(column["vals"]["vendita_extra"], 0.0)

    def test_penalty_status_in_excel_and_detail_sheet(self):
        data = service_data(**november_period_payload(offer_fix_choice_illumia="FUTURO SICURO PREMIUM 48"))
        prepared = services.prepare_comparison(data)
        columns = prepared["columns"]
        self.assertEqual(
            next(c for c in columns if c["label"] == "Illumia Fissa")["penalty_label"],
            "⚠ Penale recesso",
        )
        self.assertEqual(
            next(c for c in columns if c["label"] == "Illumia Variabile")["penalty_label"],
            "Nessuna penale",
        )
        wb = load_workbook(BytesIO(services.build_excel_bytes(data, prepared)), data_only=False)
        ws = wb["Confronto"]
        self.assertIn("FUTURO SICURO PREMIUM 48", ws["D2"].value)
        self.assertIn("⚠ Penale recesso", ws["D2"].value)
        self.assertIn("Nessuna penale", ws["C2"].value)
        self.assertIn("⚠ Penale recesso", wb["Dettaglio"]["D3"].value)

    def test_warning_in_calc_and_excel_when_caldaia_is_selected(self):
        data = self.gas_data(offer_fix_choice_illumia="CALDAIA A MODO TUO FIX GAS 36")
        prepared = services.prepare_comparison(data)
        warnings = prepared["calc"]["extra_service_warnings"]
        self.assertEqual(len(warnings), 1)
        self.assertIn("Contributo Caldaia", warnings[0]["message"])
        self.assertIn("CALDAIA A MODO TUO FIX GAS 36", warnings[0]["message"])
        self.assertGreater(warnings[0]["amount"], 0)
        wb = load_workbook(BytesIO(services.build_excel_bytes(data, prepared)), data_only=False)
        metadata = " ".join(
            str(cell.value) for row in wb["Confronto"].iter_rows() for cell in row if cell.value
        )
        self.assertIn("Servizi extra non in bolletta", metadata)


class DecemberIllumiaTariffTests(SimpleTestCase):
    """Offerte Illumia del listino dicembre 2026 (valido 12/12/2026 - 11/01/2027)."""

    def test_latest_uses_december_file_for_residential(self):
        for commodity in ("EE", "GAS"):
            path, segment = services.load_tariffe_file_for_segment_with_effective_segment(
                "RESIDENZIALE", "ILLUMIA", "LATEST", "", commodity
            )
            self.assertEqual(str(path).split("/")[-3:], ["2026-12", "residenziale", "tariffe_illumia_template.xlsx"])
            self.assertEqual(segment, "RESIDENZIALE")
            self.assertEqual(services.get_file_valid_range(path), (date(2026, 12, 12), date(2027, 1, 11)))

    def test_current_menus_show_only_december_offers(self):
        options = services.current_offer_options_payload()
        self.assertEqual(
            options["ILLUMIA|RESIDENZIALE|EE"]["VARIABILE"],
            ["COMBINATO ENERGIA 12", "A MODO TUO LUCE", "ENERGIA LIBERA FLEX"],
        )
        self.assertEqual(options["ILLUMIA|RESIDENZIALE|EE"]["FISSA"], ["ENERGIA SENZA PENSIERI 12"])
        self.assertEqual(options["ILLUMIA|RESIDENZIALE|GAS"]["VARIABILE"], ["A MODO TUO GAS"])
        self.assertEqual(
            options["ILLUMIA|RESIDENZIALE|GAS"]["FISSA"],
            ["CALDAIA A MODO TUO FIX GAS 36", "A MODO TUO FIX GAS 36", "ENERGIA LUNGA GAS SPECIAL"],
        )

    def test_automatic_selection_skips_mixed_and_extra_service_offers(self):
        data = service_data(providers=["ILLUMIA"], commodity="EE")
        prepared = services.prepare_comparison(data)
        self.assertEqual(prepared["calc"]["offer_var"], "A MODO TUO LUCE")
        self.assertEqual(prepared["calc"]["offer_fix"], "ENERGIA SENZA PENSIERI 12")
        gas = services.prepare_comparison(service_data(providers=["ILLUMIA"], commodity="GAS",
                                                      tax_power_kw="0", b_quota_potenza="0"))
        self.assertEqual(gas["calc"]["offer_fix"], "A MODO TUO FIX GAS 36")
        self.assertEqual(gas["calc"]["extra_service_warnings"], [])

    def test_mixed_offer_uses_half_pun_when_selected_explicitly(self):
        data = service_data(providers=["ILLUMIA"], commodity="EE",
                            offer_var_choice_illumia="COMBINATO ENERGIA 12")
        prepared = services.prepare_comparison(data)
        column = prepared["values"]["offer_columns"][0]
        self.assertEqual(column["offer_name"], "COMBINATO ENERGIA 12")
        # 50% PUN x 1,10 + 50% x (0,01000 + 0,22500) = 0,5 x PUN x 1,10 + 0,11750
        expected_unit = 0.5 * float(prepared["calc"]["pun"]) * 1.10 + 0.005 + 0.1125
        self.assertAlmostEqual(column["vals"]["vendita_consumo"], float(data["consumo"]) * expected_unit, places=6)

    def test_december_prices_and_no_penalties(self):
        data = service_data(providers=["ILLUMIA"], commodity="GAS",
                            tax_power_kw="0", b_quota_potenza="0")
        prepared = services.prepare_comparison(data)
        fixed = prepared["values"]["fissa"]
        self.assertAlmostEqual(fixed["vendita_consumo"], float(data["consumo"]) * 0.69, places=6)
        self.assertEqual(prepared["calc"]["offer_penalties"], [])
        self.assertTrue(all(c["penalty_label"] == "Nessuna penale" for c in prepared["columns"][1:]))


class DecemberEonTariffTests(SimpleTestCase):
    """Listino E.ON 6Z/6X di dicembre 2026 (EE, domestici e business)."""

    def test_latest_uses_new_december_file_for_ee_segments(self):
        for segment in ("RESIDENZIALE", "MICROBUSINESS", "BUSINESS"):
            path, effective = services.load_tariffe_file_for_segment_with_effective_segment(
                segment, "EON", "LATEST", "", "EE"
            )
            self.assertEqual(path.name, "eon_tariffe_2026-12_6Z6X.xlsx")
            self.assertEqual(effective, segment)

    def test_current_menus_show_only_december_ee_offers(self):
        options = services.current_offer_options_payload()
        self.assertEqual(
            options["EON|RESIDENZIALE|EE"]["VARIABILE"],
            ["E.ON Flex Luce", "E.ON Flex Luce Casa", "E.ON Flex Luce Per 24", "E.ON PLACET Variabile Luce Domestici"],
        )
        self.assertEqual(
            options["EON|RESIDENZIALE|EE"]["FISSA"],
            ["E.ON Luce Casa Per 24", "E.ON Luce Tua Per 24", "E.ON LuceVerde Casa", "E.ON PLACET Fissa Luce Domestici"],
        )
        self.assertIn("E.ON EnergiaChiara - ECO", options["EON|MICROBUSINESS|EE"]["FISSA"])
        self.assertIn("E.ON LuceDinamica ECO", options["EON|BUSINESS|EE"]["VARIABILE"])

    def test_december_prices_from_pdf(self):
        data = service_data(providers=["EON"], commodity="EE")
        prepared = services.prepare_comparison(data)
        self.assertAlmostEqual(prepared["values"]["fissa"]["vendita_consumo"], float(data["consumo"]) * 0.1794, places=6)
        expected_var = (float(prepared["calc"]["pun"]) * 1.10 + 0.0176) * float(data["consumo"])
        self.assertAlmostEqual(prepared["values"]["variabile"]["vendita_consumo"], expected_var, places=6)

    def test_december_business_penalties(self):
        data = service_data(
            segmento="MICROBUSINESS", provider="EON", providers=["EON"], commodity="EE",
            offer_fix_choice_eon="E.ON EnergiaChiara - ECO",
        )
        prepared = services.prepare_comparison(data)
        self.assertTrue(any("1.100 €" in p["text"] for p in prepared["calc"]["offer_penalties"]))
        fixed = next(c for c in prepared["columns"] if c["label"] == "E.ON Fissa")
        self.assertTrue(fixed["has_penalty"])
        self.assertEqual(fixed["penalty_label"], "⚠ Penale recesso")

    def test_period_december_uses_new_gas_offers(self):
        data = service_data(
            providers=["EON"], commodity="GAS", tariff_selection_mode="PERIOD",
            bill_start="2026-12", bill_end="2026-12", tax_power_kw="0", b_quota_potenza="0",
        )
        prepared = services.prepare_comparison(data)
        self.assertEqual(prepared["calc"]["offer_var"], "E.ON Flex Gas")
        self.assertEqual(prepared["calc"]["offer_fix"], "E.ON Gas Protetta Per 24")
        self.assertAlmostEqual(
            prepared["values"]["fissa"]["vendita_consumo"], float(data["consumo"]) * 0.737, places=6
        )

    def test_december_gas_menus_and_no_penalties(self):
        options = services.current_offer_options_payload()["EON|RESIDENZIALE|GAS"]
        self.assertEqual(
            options["VARIABILE"],
            ["E.ON Flex Gas", "E.ON Flex Gas Protetta", "E.ON PLACET Gas Variabile Domestici"],
        )
        self.assertEqual(
            options["FISSA"],
            ["E.ON Gas Protetta Per 24", "E.ON Gas Tua Per 24", "E.ON GasVerde Protetta", "E.ON PLACET Fissa Gas Domestici"],
        )
        prepared = services.prepare_comparison(
            service_data(providers=["EON"], commodity="GAS", tax_power_kw="0", b_quota_potenza="0")
        )
        self.assertEqual(prepared["calc"]["offer_penalties"], [])
        self.assertTrue(all(c["penalty_label"] == "Nessuna penale" for c in prepared["columns"][1:]))


class CondominioSegmentTests(SimpleTestCase):
    """Segmento Condominio: menu, listini e confronto."""

    def test_form_and_segments_include_condominio(self):
        self.assertIn("CONDOMINIO", services.SEGMENTS)
        choices = dict(ConfrontoForm().fields["segmento"].choices)
        self.assertEqual(choices["CONDOMINIO"], "Condominio")

    def test_condominio_menu_has_only_december_eon_variable_offers(self):
        options = services.current_offer_options_payload()
        self.assertEqual(len(options["EON|CONDOMINIO|EE"]["VARIABILE"]), 9)
        self.assertIn("E.ON Luce Gran Sasso", options["EON|CONDOMINIO|EE"]["VARIABILE"])
        self.assertIn("E.ON Luce 24 Everest", options["EON|CONDOMINIO|EE"]["VARIABILE"])
        self.assertEqual(options["EON|CONDOMINIO|EE"]["FISSA"], [])
        self.assertEqual(options["ILLUMIA|CONDOMINIO|EE"]["VARIABILE"], [])

    def test_residential_illumia_files_are_not_reused_for_condominio(self):
        candidates = services.tariff_file_candidates_for_segment("CONDOMINIO", "ILLUMIA")
        self.assertEqual(candidates, [])

    def test_condominio_comparison_uses_december_listino(self):
        data = service_data(providers=["EON"], segmento="CONDOMINIO", commodity="EE")
        prepared = services.prepare_comparison(data)
        self.assertEqual(prepared["calc"]["offer_file"].split("/")[-1], "eon_tariffe_2026-12_6Z6X.xlsx")
        self.assertIn(prepared["calc"]["offer_var"], services.current_offer_options_payload()["EON|CONDOMINIO|EE"]["VARIABILE"])
        self.assertEqual(prepared["calc"]["offer_fix"], "")
        self.assertEqual(prepared["columns"][2]["offer_name"], "N.D.")
        self.assertEqual(prepared["calc"]["offer_penalties"], [])
        self.assertEqual(prepared["calc"]["extra_service_warnings"], [])

    def test_condominio_fee_is_pun_plus_spread(self):
        data = service_data(
            providers=["EON"], segmento="CONDOMINIO", commodity="EE",
            offer_var_choice_eon="E.ON Luce Gran Sasso",
        )
        prepared = services.prepare_comparison(data)
        column = prepared["values"]["offer_columns"][0]
        self.assertEqual(column["offer_name"], "E.ON Luce Gran Sasso")
        expected = (float(prepared["calc"]["pun"]) * 1.10 + 0.0350) * float(data["consumo"])
        self.assertAlmostEqual(column["vals"]["vendita_consumo"], expected, places=6)
        self.assertAlmostEqual(column["vals"]["vendita_fissa"], 154 / 4, places=6)
