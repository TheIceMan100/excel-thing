from datetime import date
from decimal import Decimal
from io import BytesIO, StringIO
from pathlib import Path
import importlib
import os
import subprocess
import sys
from unittest.mock import patch

from django.contrib.auth import get_user_model
from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.contrib.staticfiles.management.commands.runserver import (
    Command as DjangoRunserverCommand,
)
from django.middleware.csrf import get_token
from django.test import RequestFactory, SimpleTestCase, TestCase, override_settings
from django.urls import reverse
from openpyxl import Workbook

from .models import DemandRecord, Inventory, LegacyInventory
from .views import index_view


def excel_upload(filename, headers, rows):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(headers)
    for row in rows:
        worksheet.append(row)

    content = BytesIO()
    workbook.save(content)
    return SimpleUploadedFile(
        filename,
        content.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
    )


def zss_upload(rows, filename="zss.xlsx"):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(["Supplier Demands"])
    worksheet.append([])
    worksheet.append(
        [
            "Material",
            "Description",
            "Unit of measure",
            "Calendar Day",
            "2026-02-03",
            "2026-02-04",
            "Overall Result",
        ]
    )
    for row in rows:
        worksheet.append(row)

    content = BytesIO()
    workbook.save(content)
    return SimpleUploadedFile(
        filename,
        content.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
    )


def sample_workbook_upload(filename, field_name):
    path = Path(__file__).resolve().parent.parent / filename
    return SimpleUploadedFile(
        path.name,
        path.read_bytes(),
        content_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
    )


class ExcelImportTests(TestCase):
    def setUp(self):
        self.demand = DemandRecord.objects.create(
            material="old-demand",
            record_type="old",
            calendar_day="2026-01-01",
            quantity=1,
        )
        self.inventory = Inventory.objects.create(
            item_class="OLD",
            item_number="old-inventory",
            revision="",
            description="Old inventory row",
            standard_cost="1.25",
            on_hand=5,
            non_conform=0,
        )

    @patch("excel_thing.views.render")
    def test_dashboard_view_provides_current_data_for_display(self, render_mock):
        request = RequestFactory().get(reverse("index"))

        index_view(request)

        context = render_mock.call_args.args[2]
        self.assertEqual(list(context["demand_records"]), [self.demand])
        self.assertEqual(list(context["inventory_items"]), [self.inventory])

    @patch("excel_thing.views.render")
    def test_dashboard_provides_all_demand_records_to_the_views(self, render_mock):
        DemandRecord.objects.bulk_create(
            [
                DemandRecord(
                    material=f"material-{index}",
                    record_type="Open Orders",
                    calendar_day=date(2026, 2, 3),
                    quantity=1,
                )
                for index in range(105)
            ]
        )

        index_view(RequestFactory().get(reverse("index")))

        context = render_mock.call_args.args[2]
        serialized_records = context["demand_data"]
        self.assertEqual(len(serialized_records), 106)
        self.assertIn(
            "material-104", [record["material"] for record in serialized_records]
        )
        self.assertEqual(
            set(serialized_records[0]),
            {
                "material",
                "description",
                "unit",
                "record_type",
                "work_center",
                "calendar_day",
                "quantity",
            },
        )

    def test_dashboard_uploads_submit_on_file_selection_without_extra_controls(self):
        template_path = (
            Path(__file__).parent
            / "templates"
            / "excel_thing"
            / "index.html"
        )
        content = template_path.read_text()

        self.assertIn('id="demandCenterFileInput"', content)
        self.assertIn('data-display-filename="demandCenterFileName"', content)
        self.assertIn('data-submit-on-change required', content)
        self.assertNotIn("ZSS Analysis", content)
        self.assertNotIn("zss_analysis_file", content)
        self.assertIn('id="inventoryFileInput"', content)
        self.assertIn('id="inventoryFileName"', content)
        self.assertIn('data-display-filename="inventoryFileName"', content)
        self.assertEqual(content.count("data-submit-on-change"), 2)
        self.assertNotIn("Import both demand files", content)
        self.assertNotIn("Replace demand data", content)
        self.assertNotIn("Replace inventory data", content)
        self.assertNotIn("Stored demand rows", content)
        self.assertNotIn("Stored inventory materials", content)
        self.assertNotIn("exportSqlBtn", content)
        self.assertNotIn("Export Data to SQL", content)
        self.assertIn("Net Demand", content)
        self.assertIn("Quantity Sum", content)

    def test_hidden_elements_are_forced_hidden_by_css(self):
        css_path = (
            Path(__file__).parent / "static" / "excel_thing" / "css" / "styles.css"
        )

        self.assertIn("[hidden]", css_path.read_text())
        self.assertIn("display: none !important", css_path.read_text())

    def test_demand_upload_replaces_demand_only(self):
        demand_upload = zss_upload(
            [
                [
                    "new-demand",
                    "New part",
                    "Piece",
                    "On-Hand\nStock",
                    5,
                    None,
                    5,
                ]
            ],
            filename="demand-by-work-center.xlsx",
        )

        response = self.client.post(
            reverse("upload_demand"),
            {"demand_center_file": demand_upload},
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertFalse(DemandRecord.objects.filter(pk=self.demand.pk).exists())
        self.assertEqual(DemandRecord.objects.count(), 1)
        self.assertEqual(
            set(DemandRecord.objects.values_list("material", flat=True)),
            {"new-demand"},
        )
        self.assertTrue(Inventory.objects.filter(pk=self.inventory.pk).exists())

    def test_https_localhost_origin_can_submit_demand_upload(self):
        client = self.client_class(enforce_csrf_checks=True)
        host = "localhost:8000"
        csrf_token = get_token(RequestFactory().get("/"))
        client.cookies["csrftoken"] = csrf_token
        demand_upload = zss_upload(
            [
                [
                    "new-demand",
                    "New part",
                    "Piece",
                    "On-Hand\nStock",
                    5,
                    None,
                    5,
                ]
            ]
        )

        response = client.post(
            reverse("upload_demand"),
            {
                "demand_center_file": demand_upload,
                "csrfmiddlewaretoken": csrf_token,
            },
            secure=True,
            HTTP_HOST=host,
            HTTP_ORIGIN=f"https://{host}",
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertEqual(
            set(DemandRecord.objects.values_list("material", flat=True)),
            {"new-demand"},
        )

    def test_inventory_upload_replaces_inventory_only(self):
        upload = excel_upload(
            "inventory.xlsx",
            [
                "Class",
                "Item Number",
                "Revision",
                "Description",
                "StandardCost",
                "On Hand",
                "Non Conform",
            ],
            [
                ["BL", "PART-1", None, "Part 1", 1.362287, 10, 0],
                ["FG", "PART-1", "A", "Part 1 revision A", 2.5, 20, 1],
                ["Total for Class BL", 30, 1, None, None, None, None],
                ["Grand Totals", 30, None, None, None, None, None],
                [r"Q:\IQWin32\Reports\Inv_Level.rpt", None, None, None, None, None, None],
                [None, None, None, None, None, None, None],
            ],
        )

        response = self.client.post(reverse("upload_inventory"), {"excel_file": upload})

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertFalse(Inventory.objects.filter(pk=self.inventory.pk).exists())
        self.assertEqual(Inventory.objects.count(), 2)
        imported = list(
            Inventory.objects.order_by("item_class", "revision")
        )
        self.assertEqual(
            [(item.item_class, item.item_number, item.revision) for item in imported],
            [("BL", "PART-1", ""), ("FG", "PART-1", "A")],
        )
        self.assertEqual(imported[0].standard_cost, Decimal("1.362287"))
        self.assertEqual(imported[0].description, "Part 1")
        self.assertEqual(imported[1].non_conform, Decimal("1.00"))
        self.assertTrue(DemandRecord.objects.filter(pk=self.demand.pk).exists())


    def test_invalid_demand_upload_preserves_existing_data(self):
        demand_upload = excel_upload(
            "bad-demand.xlsx", ["Material", "Quantity"], [["new", 2]]
        )

        response = self.client.post(
            reverse("upload_demand"),
            {"demand_center_file": demand_upload},
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertTrue(DemandRecord.objects.filter(pk=self.demand.pk).exists())
        self.assertTrue(Inventory.objects.filter(pk=self.inventory.pk).exists())

    def test_demand_import_includes_all_row_types_from_one_workbook(self):
        demand_upload = zss_upload(
            [
                [
                    "000541",
                    "CUSHION - CHAIR, LOUNGE",
                    "Piece",
                    "On-Hand\nStock",
                    90,
                    None,
                    90,
                ],
                [
                    "000541",
                    "CUSHION - CHAIR, LOUNGE",
                    "Piece",
                    "Actual\nRequirements",
                    -7,
                    -0.115,
                    -7.115,
                ],
                [
                    "000541",
                    "CUSHION - CHAIR, LOUNGE",
                    "Piece",
                    "Open\nOrders",
                    None,
                    36,
                    36,
                ],
            ]
        )

        response = self.client.post(
            reverse("upload_demand"),
            {"demand_center_file": demand_upload},
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        imported = list(
            DemandRecord.objects.order_by("record_type", "calendar_day")
        )
        self.assertEqual(len(imported), 4)
        self.assertEqual(
            {
                (record.record_type, record.calendar_day, record.quantity)
                for record in imported
            },
            {
                ("On-Hand Stock", date(2026, 2, 3), Decimal("90.00")),
                ("Actual Requirements", date(2026, 2, 3), Decimal("-7.00")),
                ("Actual Requirements", date(2026, 2, 4), Decimal("-0.115")),
                ("Open Orders", date(2026, 2, 4), Decimal("36.00")),
            },
        )
        self.assertTrue(all(record.work_center == "A20" for record in imported))

    def test_invalid_demand_workbook_preserves_existing_demand_data(self):
        invalid_demand_upload = excel_upload(
            "invalid-demand.xlsx", ["Material", "Quantity"], [["new", 2]]
        )

        response = self.client.post(
            reverse("upload_demand"),
            {
                "demand_center_file": invalid_demand_upload,
            },
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertTrue(DemandRecord.objects.filter(pk=self.demand.pk).exists())
        self.assertEqual(DemandRecord.objects.count(), 1)

    def test_inventory_upload_missing_required_column_preserves_existing_data(self):
        upload = excel_upload(
            "incomplete-inventory.xlsx",
            [
                "Class",
                "Item Number",
                "Rev",
                "Description",
                "Standard Cost",
                "On Hand",
            ],
            [["NEW", "new", "", "New item", 2, 2]],
        )

        response = self.client.post(reverse("upload_inventory"), {"excel_file": upload})

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertTrue(Inventory.objects.filter(pk=self.inventory.pk).exists())
        self.assertTrue(DemandRecord.objects.filter(pk=self.demand.pk).exists())

    def test_real_inventory_workbook_imports(self):
        upload = sample_workbook_upload(
            "InventoryLevel.xlsx", "excel_file"
        )

        response = self.client.post(reverse("upload_inventory"), {"excel_file": upload})

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertGreater(Inventory.objects.count(), 1000)
        self.assertFalse(
            Inventory.objects.filter(item_class__istartswith="Total for Class").exists()
        )
        self.assertEqual(
            Inventory.objects.get(item_number="WCHM00054").standard_cost,
            Decimal("1.362287"),
        )

    def test_real_demand_workbook_imports(self):
        upload = sample_workbook_upload(
            "ZSS_ANALYSIS_PATTERN - 2026-09-18T071333.127.xls.xlsx",
            "demand_center_file",
        )

        response = self.client.post(
            reverse("upload_demand"), {"demand_center_file": upload}
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertGreater(DemandRecord.objects.count(), 1000)
        self.assertEqual(
            set(DemandRecord.objects.values_list("record_type", flat=True)),
            {"On-Hand Stock", "Actual Requirements", "Open Orders"},
        )
        self.assertIn("A20", set(DemandRecord.objects.values_list("work_center", flat=True)))

    def test_inventory_table_paginates_large_imports(self):
        Inventory.objects.bulk_create(
            [
                Inventory(
                    item_class="PG",
                    item_number=f"page-{index}",
                    revision="",
                    description="",
                    standard_cost=1,
                    on_hand=0,
                    non_conform=0,
                )
                for index in range(105)
            ]
        )

        first_page = self.client.get(reverse("index"))
        self.assertEqual(len(first_page.context["inventory_items"]), 100)
        self.assertEqual(first_page.context["inventory_page"].paginator.count, 106)

        second_page = self.client.get(reverse("index"), {"inventory_page": 2})
        self.assertEqual(len(second_page.context["inventory_items"]), 6)
        self.assertContains(second_page, "Page 2 of 2")

    @override_settings(REQUIRE_UPLOAD_LOGIN=True)
    def test_upload_requires_login_when_enabled(self):
        upload = zss_upload([["secured", "Part", "Piece", "Open Orders", 1, None, 1]])

        response = self.client.post(
            reverse("upload_demand"), {"demand_center_file": upload}
        )

        self.assertEqual(response.status_code, 302)
        self.assertIn(reverse("admin:login"), response["Location"])
        self.assertTrue(DemandRecord.objects.filter(pk=self.demand.pk).exists())

    @override_settings(REQUIRE_UPLOAD_LOGIN=True)
    def test_authenticated_upload_allowed_when_login_required(self):
        user = get_user_model().objects.create_user(
            username="uploader", password="unused"
        )
        self.client.force_login(user)
        upload = zss_upload([["secured", "Part", "Piece", "Open Orders", 1, None, 1]])

        response = self.client.post(
            reverse("upload_demand"), {"demand_center_file": upload}
        )

        self.assertRedirects(
            response, reverse("index"), fetch_redirect_response=False
        )
        self.assertEqual(
            set(DemandRecord.objects.values_list("material", flat=True)), {"secured"}
        )

    @override_settings(REQUIRE_UPLOAD_LOGIN=True)
    def test_login_link_shown_when_upload_login_required(self):
        response = self.client.get(reverse("index"))

        self.assertContains(response, "Sign in to upload")

    def test_demand_form_error_is_rendered_without_field_label_markup(self):
        response = self.client.post(
            reverse("upload_demand"), {"demand_center_file": "not-a-file"}
        )

        messages = list(response.wsgi_request._messages)
        self.assertEqual(len(messages), 1)
        self.assertNotIn("* demand_center_file", str(messages[0]))


class ClearImportedDataCommandTests(TestCase):
    @override_settings(CLEAR_IMPORTED_DATA_ON_START=True)
    @patch.object(DjangoRunserverCommand, "handle")
    def test_runserver_startup_clears_imported_data_when_enabled(self, runserver_handle):
        DemandRecord.objects.create(
            material="startup-demand-marker",
            record_type="Open Orders",
            calendar_day="2026-02-03",
            quantity=1,
        )
        Inventory.objects.create(
            item_class="FG",
            item_number="startup-inventory-marker",
            standard_cost=1,
            on_hand=1,
            non_conform=0,
        )
        user = get_user_model().objects.create_user(
            username="kept-user", password="unused"
        )
        runserver_handle.return_value = ""

        call_command("runserver", verbosity=0)

        self.assertEqual(DemandRecord.objects.count(), 0)
        self.assertEqual(Inventory.objects.count(), 0)
        self.assertTrue(get_user_model().objects.filter(pk=user.pk).exists())
        runserver_handle.assert_called_once()

    @patch.object(DjangoRunserverCommand, "handle")
    def test_runserver_startup_preserves_imported_data_by_default(self, runserver_handle):
        DemandRecord.objects.create(
            material="startup-demand-marker",
            record_type="Open Orders",
            calendar_day="2026-02-03",
            quantity=1,
        )
        Inventory.objects.create(
            item_class="FG",
            item_number="startup-inventory-marker",
            standard_cost=1,
            on_hand=1,
            non_conform=0,
        )
        runserver_handle.return_value = ""

        call_command("runserver", verbosity=0)

        self.assertEqual(DemandRecord.objects.count(), 1)
        self.assertEqual(Inventory.objects.count(), 1)
        runserver_handle.assert_called_once()

    def test_command_clears_imported_tables_and_preserves_accounts(self):
        DemandRecord.objects.create(
            material="startup-demand-marker",
            record_type="Open Orders",
            calendar_day="2026-02-03",
            quantity=1,
        )
        Inventory.objects.create(
            item_class="FG",
            item_number="startup-inventory-marker",
            standard_cost=1,
            on_hand=1,
            non_conform=0,
        )
        LegacyInventory.objects.create(material="legacy", on_hand=1)
        user = get_user_model().objects.create_user(
            username="kept-user", password="unused"
        )
        output = StringIO()

        call_command("clear_imported_data", stdout=output)

        self.assertEqual(DemandRecord.objects.count(), 0)
        self.assertEqual(Inventory.objects.count(), 0)
        self.assertEqual(LegacyInventory.objects.count(), 0)
        self.assertTrue(get_user_model().objects.filter(pk=user.pk).exists())
        self.assertIn("Cleared 3 imported record(s).", output.getvalue())

        with patch("excel_thing.views.render") as render_mock:
            index_view(RequestFactory().get(reverse("index")))

        context = render_mock.call_args.args[2]
        self.assertEqual(list(context["demand_records"]), [])
        self.assertEqual(list(context["inventory_items"]), [])


class SettingsAndEntrypointTests(SimpleTestCase):
    def _render_environment(self, **overrides):
        env = dict(os.environ)
        for name in (
            "DEBUG",
            "ALLOWED_HOSTS",
            "CSRF_TRUSTED_ORIGINS",
            "REQUIRE_UPLOAD_LOGIN",
            "RENDER_EXTERNAL_URL",
        ):
            env.pop(name, None)
        env.update(
            {
                "RENDER": "true",
                "RENDER_EXTERNAL_HOSTNAME": "example.onrender.com",
                "SECRET_KEY": "x" * 50,
                "DJANGO_SETTINGS_MODULE": "mysite.settings",
            }
        )
        env.update(overrides)
        return env

    def test_render_environment_disables_debug_and_trusts_render_origin(self):
        code = "\n".join(
            [
                "from django.conf import settings",
                "print(settings.DEBUG)",
                "print(settings.REQUIRE_UPLOAD_LOGIN)",
                "print('*' in settings.ALLOWED_HOSTS)",
                "print(settings.CSRF_TRUSTED_ORIGINS)",
                "print(settings.SECURE_SSL_REDIRECT)",
                "print(settings.SECURE_PROXY_SSL_HEADER)",
            ]
        )
        output = subprocess.check_output(
            [sys.executable, "-c", code],
            cwd=Path(__file__).resolve().parent.parent,
            env=self._render_environment(),
            text=True,
        ).splitlines()

        self.assertEqual(output[0], "False")
        self.assertEqual(output[1], "True")
        self.assertEqual(output[2], "False")
        self.assertIn("https://example.onrender.com", output[3])
        self.assertEqual(output[4], "True")
        self.assertEqual(output[5], "('HTTP_X_FORWARDED_PROTO', 'https')")

    def test_production_requires_an_explicit_secret_key(self):
        env = self._render_environment()
        env.pop("SECRET_KEY")
        result = subprocess.run(
            [sys.executable, "-c", "from django.conf import settings; settings.SECRET_KEY"],
            cwd=Path(__file__).resolve().parent.parent,
            env=env,
            capture_output=True,
            text=True,
        )

        self.assertNotEqual(result.returncode, 0)
        self.assertIn("SECRET_KEY must be set", result.stderr)

    def test_asgi_module_exposes_application(self):
        module = importlib.import_module("mysite.asgi")

        self.assertTrue(callable(module.application))